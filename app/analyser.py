"""AI review of drawing revisions using Claude.

The deterministic comparison (pdf_tools) finds *where* sheets differ and the
exact text that changed. Claude then reviews the superseded sheet, the
revised sheet, the change overlay and high-resolution crops of every changed
region, and describes each change precisely.

If no Anthropic credentials are configured the app still runs, using a
rules-based description built from the text and pixel differences.
"""

from __future__ import annotations

import base64
import json
import logging
import os
import re

import anthropic

log = logging.getLogger(__name__)

MODEL = os.environ.get("DRAWING_COMPARER_MODEL", "claude-opus-5-5")
EFFORT = os.environ.get("DRAWING_COMPARER_EFFORT", "high")
FALLBACK_BETA = "server-side-fallback-2026-07-01"

_client: anthropic.Anthropic | None = None


def ai_enabled() -> bool:
    if os.environ.get("DRAWING_COMPARER_DISABLE_AI") == "1":
        return False
    return bool(os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN")
                or os.environ.get("ANTHROPIC_PROFILE")
                or os.path.isdir(os.path.expanduser("~/.config/anthropic")))


def client() -> anthropic.Anthropic:
    global _client
    if _client is None:
        _client = anthropic.Anthropic(max_retries=4, timeout=900.0)
    return _client


class AIError(RuntimeError):
    pass


def _image_block(jpeg: bytes) -> dict:
    return {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                        "data": base64.standard_b64encode(jpeg).decode()}}


def _call_json(system: str, content: list, schema: dict, effort: str = EFFORT,
               max_tokens: int = 64000) -> dict:
    """One streamed request with structured JSON output and refusal fallback."""
    try:
        with client().beta.messages.stream(
            model=MODEL,
            max_tokens=max_tokens,
            system=system,
            thinking={"type": "adaptive"},
            output_config={"effort": effort,
                           "format": {"type": "json_schema", "schema": schema}},
            betas=[FALLBACK_BETA],
            fallbacks="default",
            messages=[{"role": "user", "content": content}],
        ) as stream:
            msg = stream.get_final_message()
    except anthropic.RateLimitError as e:
        raise AIError(f"Rate limited by the Claude API: {e}") from e
    except anthropic.APIStatusError as e:
        raise AIError(f"Claude API error {e.status_code}: {e.message}") from e
    except anthropic.APIConnectionError as e:
        raise AIError(f"Could not reach the Claude API: {e}") from e

    if msg.stop_reason == "refusal":
        detail = getattr(msg, "stop_details", None)
        raise AIError(f"The model declined this sheet ({getattr(detail, 'category', None)}).")
    if msg.stop_reason == "max_tokens":
        raise AIError("The response was cut off (max_tokens). Try splitting the sheet.")
    text = "".join(b.text for b in msg.content if b.type == "text")
    try:
        return json.loads(text)
    except json.JSONDecodeError as e:
        raise AIError(f"Could not parse the model's response: {e}") from e


# --------------------------------------------------------------------------
# Sheet identification
# --------------------------------------------------------------------------

IDENTIFY_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["drawing_no", "revision", "title"],
    "properties": {
        "drawing_no": {"type": "string"},
        "revision": {"type": "string"},
        "title": {"type": "string"},
    },
}


def identify_sheet(title_block_jpeg: bytes) -> dict:
    content = [
        _image_block(title_block_jpeg),
        {"type": "text", "text": (
            "This is the title block area of a construction drawing. Return the drawing "
            "number, the current revision (the revision shown in the title block, or the "
            "latest entry in the revision/amendment table) and the drawing title, exactly "
            "as printed. Use an empty string for anything not legible.")},
    ]
    return _call_json("You read construction drawing title blocks accurately.",
                      content, IDENTIFY_SCHEMA, effort="low", max_tokens=8000)


# --------------------------------------------------------------------------
# Sheet comparison
# --------------------------------------------------------------------------

CATEGORIES = [
    "Dimension", "Level / RL", "Setout / gridline", "Geometry / layout", "Structure",
    "Services", "Architectural element", "Door / window / opening", "Finish / material",
    "Note / specification", "Annotation / tag", "Title block / revision", "Other",
]

COMPARE_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["superseded_review", "revision_note", "summary", "changes",
                 "clarifications", "overall_significance"],
    "properties": {
        "superseded_review": {"type": "string"},
        "revision_note": {"type": "string"},
        "summary": {"type": "string"},
        "overall_significance": {"type": "string", "enum": ["None", "Low", "Medium", "High"]},
        "changes": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["region", "location", "category", "change_type", "description",
                             "previous", "revised", "clouded", "significance", "impacts",
                             "confidence"],
                "properties": {
                    "region": {"type": "string"},
                    "location": {"type": "string"},
                    "category": {"type": "string", "enum": CATEGORIES},
                    "change_type": {"type": "string",
                                    "enum": ["Added", "Removed", "Modified", "Relocated"]},
                    "description": {"type": "string"},
                    "previous": {"type": "string"},
                    "revised": {"type": "string"},
                    "clouded": {"type": "string", "enum": ["Yes", "No", "Unclear"]},
                    "significance": {"type": "string", "enum": ["Low", "Medium", "High"]},
                    "impacts": {"type": "array", "items": {
                        "type": "string",
                        "enum": ["Cost", "Programme", "Design coordination", "Buildability",
                                 "Safety", "Compliance", "Trade package scope"]}},
                    "confidence": {"type": "string", "enum": ["High", "Medium", "Low"]},
                },
            },
        },
        "clarifications": {"type": "array", "items": {"type": "string"}},
    },
}

COMPARE_SYSTEM = """You are a senior design manager at ADCO, a construction company, reviewing a \
consultant's revised drawing against the superseded issue. Your review is used by project \
teams, estimators and trade partners, so it must be exact and complete.

How to work:
1. Review the superseded sheet in detail first: what it shows, its scale, grids, key \
dimensions, levels, notes, and the revision/amendment table.
2. Then compare the revised sheet against it. The overlay marks removed linework in red and \
added linework in blue; grey is unchanged. Numbered boxes (R1, R2, ...) are change regions, and \
you also receive a high-resolution superseded | revised crop of each region.
3. Use the extracted text differences as ground truth for exact wording and numbers. Quote \
previous and revised values verbatim (for example "3600" -> "3900", "FFL 12.450" -> \
"FFL 12.600").
4. Report every real change, one entry per distinct change. Include changes the consultant has \
not clouded and say so (clouded = "No"). Include title block and revision table updates as \
Low significance.
5. Ignore rendering noise: anti-aliasing, a sheet shifted as a whole, or identical text \
re-flowed. Do not invent changes you cannot see.
6. location: describe it so a reader can find it on the sheet: grid reference, room or element \
name, and the region id.
7. significance: High = likely cost, programme, structural or compliance effect; Medium = \
coordination or scope effect; Low = annotation, drafting or administrative.
8. clarifications: questions to raise with the consultant (ambiguous, inconsistent or \
unclouded changes), written as clear Request for Information (RFI) wording.

Write in Australian English, in plain, active voice, without contractions. Use sentence case."""


def compare_sheet(meta: dict, old_full: bytes, new_full: bytes, overlay: bytes,
                  region_crops: list[tuple[str, bytes]], text_changes: list[dict],
                  regions: list[dict]) -> dict:
    content: list = [
        {"type": "text", "text": (
            f"Drawing {meta.get('drawing_no') or '(number not read)'}: "
            f"{meta.get('title') or ''}\n"
            f"Superseded revision: {meta.get('old_rev') or 'unknown'}; "
            f"revised: {meta.get('new_rev') or 'unknown'}.\n"
            f"Project: {meta.get('project') or 'not stated'}. Discipline: "
            f"{meta.get('discipline') or 'not stated'}.")},
        {"type": "text", "text": "Image 1 - SUPERSEDED sheet (full):"},
        _image_block(old_full),
        {"type": "text", "text": "Image 2 - REVISED sheet (full):"},
        _image_block(new_full),
        {"type": "text", "text": "Image 3 - change overlay (red removed, blue added, boxes = regions):"},
        _image_block(overlay),
    ]
    for rid, jpeg in region_crops:
        content.append({"type": "text", "text": f"Region {rid} - superseded (left) | revised (right):"})
        content.append(_image_block(jpeg))

    region_lines = [
        f"{r['id']}: x {r['x0']:.2f}-{r['x1']:.2f}, y {r['y0']:.2f}-{r['y1']:.2f} of the sheet; "
        f"removed ink {r['removed_px']} px, added ink {r['added_px']} px"
        for r in regions
    ]
    tc_lines = [
        f"[{c['type']}] at ({c['x']:.2f}, {c['y']:.2f}): "
        + (f"{json.dumps(c['previous'])} moved to ({c['to_x']:.2f}, {c['to_y']:.2f})"
           if c["type"] == "relocated" else
           f"{json.dumps(c['previous'])} -> {json.dumps(c['revised'])}")
        for c in text_changes
    ]
    content.append({"type": "text", "text": (
        "Change regions (sheet fractions, origin top-left):\n"
        + ("\n".join(region_lines) or "None detected.")
        + "\n\nExtracted text differences (exact, from the PDF text layer):\n"
        + ("\n".join(tc_lines) or "None (the sheet may be scanned or text was unchanged).")
        + "\n\nProduce the structured review.")})
    return _call_json(COMPARE_SYSTEM, content, COMPARE_SCHEMA)


NEW_SHEET_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["description", "significance", "clarifications"],
    "properties": {
        "description": {"type": "string"},
        "significance": {"type": "string", "enum": ["Low", "Medium", "High"]},
        "clarifications": {"type": "array", "items": {"type": "string"}},
    },
}


def describe_new_sheet(meta: dict, full: bytes) -> dict:
    content = [
        _image_block(full),
        {"type": "text", "text": (
            f"This sheet ({meta.get('drawing_no') or 'number not read'} "
            f"{meta.get('title') or ''}, revision {meta.get('new_rev') or 'unknown'}) is new in the "
            "revised pack; it had no superseded equivalent. Describe what it shows and the scope "
            "it adds, in 3 to 6 sentences, and list any clarifications to raise.")},
    ]
    return _call_json(COMPARE_SYSTEM, content, NEW_SHEET_SCHEMA, effort="medium", max_tokens=16000)


SUMMARY_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["executive_summary", "key_risks", "recommended_actions"],
    "properties": {
        "executive_summary": {"type": "string"},
        "key_risks": {"type": "array", "items": {"type": "string"}},
        "recommended_actions": {"type": "array", "items": {"type": "string"}},
    },
}


def pack_summary(project: dict, digest: str) -> dict:
    content = [{"type": "text", "text": (
        f"Project: {project.get('project_name') or 'not stated'}. Consultant: "
        f"{project.get('consultant') or 'not stated'}. Discipline: "
        f"{project.get('discipline') or 'not stated'}.\n\n"
        "Below is the sheet-by-sheet record of changes between the superseded and revised "
        "drawing packs. Write an executive summary (2 to 4 short paragraphs) for the project "
        "team, the key risks (cost, programme, coordination), and recommended actions. Name "
        "drawing numbers when you refer to changes.\n\n" + digest)}]
    return _call_json(COMPARE_SYSTEM, content, SUMMARY_SCHEMA, effort="medium", max_tokens=32000)


# --------------------------------------------------------------------------
# Rules-based fallback (no AI credentials)
# --------------------------------------------------------------------------

def rules_based_review(text_changes: list[dict], regions: list[dict]) -> dict:
    changes = []
    covered = set()
    for r in regions:
        for c in r.get("text_changes", []):
            covered.add((c["previous"], c["revised"], c["x"], c["y"]))
            changes.append(_rule_change(r["id"], c))
        if not r.get("text_changes"):
            kind = ("Added" if r["added_px"] > 3 * r["removed_px"] else
                    "Removed" if r["removed_px"] > 3 * r["added_px"] else "Modified")
            changes.append({
                "region": r["id"], "location": f"Region {r['id']}", "category": "Geometry / layout",
                "change_type": kind,
                "description": f"Linework {kind.lower()} in region {r['id']}. Review the crop.",
                "previous": "", "revised": "", "clouded": "Unclear", "significance": "Medium",
                "impacts": [], "confidence": "Low",
            })
    for c in text_changes:
        if (c["previous"], c["revised"], c["x"], c["y"]) not in covered:
            changes.append(_rule_change("", c))
    return {
        "superseded_review": "",
        "revision_note": "",
        "summary": (f"Automated comparison found {len(regions)} changed region(s) and "
                    f"{len(text_changes)} text difference(s). AI review was not configured, "
                    "so descriptions are generated from the text layer and need checking."),
        "overall_significance": "Medium" if changes else "None",
        "changes": changes,
        "clarifications": [],
    }


def _rule_change(region: str, c: dict) -> dict:
    kind = {"modified": "Modified", "added": "Added", "removed": "Removed",
            "relocated": "Relocated"}[c["type"]]
    text = c["revised"] or c["previous"]
    level = bool(re.search(r"\b(RL|FFL|SSL|FL|TOS|TOC|USS)\b", text, re.I))
    numeric = bool(re.fullmatch(r"[\d.,]+\s*(mm|m)?", text.strip(), re.I))
    if c["type"] == "modified":
        desc = f'Text changed from "{c["previous"]}" to "{c["revised"]}".'
    elif c["type"] == "relocated":
        desc = f'"{c["previous"]}" relocated on the sheet.'
    elif c["type"] == "added":
        desc = f'Text added: "{c["revised"]}".'
    else:
        desc = f'Text removed: "{c["previous"]}".'
    return {
        "region": region,
        "location": f"Region {region}" if region else f"Sheet position x {c['x']:.2f}, y {c['y']:.2f}",
        "category": "Level / RL" if level else "Dimension" if numeric else "Note / specification",
        "change_type": kind, "description": desc,
        "previous": c["previous"], "revised": c["revised"], "clouded": "Unclear",
        "significance": "Medium" if (numeric or level) else "Low", "impacts": [], "confidence": "Medium",
    }
