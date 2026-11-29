"""PDF handling for drawing packs.

Splits packs into sheets, reads title block details, renders and aligns
sheet pairs, computes a pixel-level change map and extracts exact text
changes. Everything here is deterministic; the AI review sits on top of it
in analyser.py.
"""

from __future__ import annotations

import difflib
import io
import re
from collections import Counter, deque
from dataclasses import dataclass, field, asdict

import pymupdf as fitz
import numpy as np
from PIL import Image, ImageDraw, ImageFont

# --------------------------------------------------------------------------
# Sheet identification
# --------------------------------------------------------------------------

DWG_NO_RE = re.compile(r"^(?=.*\d)[A-Z0-9]{1,8}(?:[-_.][A-Z0-9]{1,8}){1,6}$")
REV_VALUE_RE = re.compile(r"^(?:[A-Z]{1,2}\d{0,2}|\d{1,3}|P\d{1,3}|T\d{1,3}|C\d{1,3})$")
DWG_LABEL_RE = re.compile(r"^(DRAWING|DWG|DRG|SHEET)\.?$", re.I)
NO_LABEL_RE = re.compile(r"^(NO|NO\.|NUMBER|NUM|#)\:?$", re.I)
REV_LABEL_RE = re.compile(r"^(REV|REV\.|REVISION|ISSUE)\:?$", re.I)
TITLE_LABEL_RE = re.compile(r"^(DRAWING\s+TITLE|TITLE|SHEET\s+TITLE)\:?$", re.I)
LABEL_WORDS_RE = re.compile(
    r"^(PROJECT|CLIENT|DRAWING\s+(NO|NUMBER)\.?|DRAWN|CHECKED|APPROVED|SCALE|DATE|STATUS|"
    r"SHEET|JOB\s+NO\.?|PROJECT\s+NO\.?|ARCHITECT|ENGINEER|CONSULTANT)\:?$", re.I)


@dataclass
class Sheet:
    pack: str               # "old" or "new"
    index: int              # index within the pack
    file_name: str
    page_no: int            # 0-based page number in its file
    width_pt: float
    height_pt: float
    drawing_no: str = ""
    revision: str = ""
    title: str = ""
    has_text: bool = True
    id_source: str = "heuristic"  # heuristic | ai | manual | none

    @property
    def key(self) -> str:
        return f"{self.pack}:{self.index}"

    def to_dict(self) -> dict:
        d = asdict(self)
        d["key"] = self.key
        return d


def _spans(page: fitz.Page):
    """Yield (text, size, bbox) for every text span on the page."""
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = span.get("text", "").strip()
                if text:
                    yield text, span.get("size", 0.0), fitz.Rect(span["bbox"])


def _in_title_zone(rect: fitz.Rect, page_rect: fitz.Rect) -> bool:
    """Title blocks sit bottom-right, or in a right-hand strip, on most sheets."""
    w, h = page_rect.width, page_rect.height
    right_strip = rect.x0 > page_rect.x0 + w * 0.70
    bottom_band = rect.y0 > page_rect.y0 + h * 0.78 and rect.x0 > page_rect.x0 + w * 0.35
    return right_strip or bottom_band


def _nearest_value(label: fitz.Rect, candidates, max_dist: float):
    """Pick the candidate closest below or to the right of a label."""
    best, best_d = None, max_dist
    for text, size, rect in candidates:
        dx = rect.x0 - label.x0
        dy = rect.y0 - label.y0
        if dx < -label.width or dy < -label.height * 0.5:
            continue  # must be right of or below the label
        d = (max(dx, 0) ** 2 + max(dy, 0) ** 2) ** 0.5
        if d < best_d:
            best, best_d = (text, size, rect), d
    return best


def identify_sheet(page: fitz.Page) -> tuple[str, str, str, bool]:
    """Best-effort read of drawing number, revision and title from a sheet.

    Returns (drawing_no, revision, title, has_text).
    """
    prect = page.rect
    spans = list(_spans(page))
    if len(spans) < 5:
        return "", "", "", False

    zone = [s for s in spans if _in_title_zone(s[2], prect)] or spans
    max_dist = max(prect.width, prect.height) * 0.08

    # Split spans into single tokens so "DWG NO." and "A-101" separate.
    tokens = []
    for text, size, rect in zone:
        for tok in text.split():
            tokens.append((tok.strip(":,;"), size, rect))

    dwg_candidates = [t for t in tokens if DWG_NO_RE.match(t[0].upper())]
    drawing_no = ""

    # 1. Value near a "DRAWING NO" style label.
    for i, (text, size, rect) in enumerate(zone):
        words = text.upper().split()
        if any(DWG_LABEL_RE.match(w) for w in words) and (
            any(NO_LABEL_RE.match(w) for w in words) or "NUMBER" in text.upper()
        ):
            inline = [w for w in words if DWG_NO_RE.match(w.strip(":"))]
            if inline:
                drawing_no = inline[0].strip(":")
                break
            hit = _nearest_value(rect, dwg_candidates, max_dist)
            if hit:
                drawing_no = hit[0].upper()
                break

    # 2. Otherwise the largest drawing-number-like token in the title zone.
    if not drawing_no and dwg_candidates:
        drawing_no = max(dwg_candidates, key=lambda t: (t[1], t[2].y1))[0].upper()

    # Revision: value near a REV label (in the title zone, lowest on sheet).
    revision = ""
    rev_values = [t for t in tokens if REV_VALUE_RE.match(t[0].upper())]
    rev_labels = [t for t in tokens if REV_LABEL_RE.match(t[0])]
    rev_labels.sort(key=lambda t: -t[2].y1)  # title block rev is usually lowest
    for _, _, rect in rev_labels:
        hit = _nearest_value(rect, rev_values, max_dist * 0.6)
        if hit:
            revision = hit[0].upper()
            break

    # Title: largest non-numeric text in the title zone that is not a label.
    title = ""
    title_like = [
        s for s in zone
        if len(s[0]) > 6 and not DWG_NO_RE.match(s[0].upper())
        and not REV_LABEL_RE.match(s[0]) and not TITLE_LABEL_RE.match(s[0])
        and not LABEL_WORDS_RE.match(s[0]) and sum(c.isalpha() for c in s[0]) > 4
    ]
    for text, size, rect in zone:
        if TITLE_LABEL_RE.match(text):
            hit = _nearest_value(rect, title_like, max_dist)
            if hit:
                title = hit[0]
                break
    if not title and title_like:
        title = max(title_like, key=lambda s: s[1])[0]

    return drawing_no, revision, title[:120], True


def load_pack(pack: str, files: list[tuple[str, bytes]]) -> list[Sheet]:
    """Split every PDF in a pack into individual sheets."""
    sheets: list[Sheet] = []
    for file_name, data in files:
        with fitz.open(stream=data, filetype="pdf") as doc:
            for page_no, page in enumerate(doc):
                dn, rev, title, has_text = identify_sheet(page)
                sheets.append(Sheet(
                    pack=pack, index=len(sheets), file_name=file_name,
                    page_no=page_no, width_pt=page.rect.width,
                    height_pt=page.rect.height, drawing_no=dn, revision=rev,
                    title=title, has_text=has_text,
                    id_source="heuristic" if dn else "none",
                ))
    return sheets


def normalise_dwg_no(value: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", (value or "").upper())


def match_sheets(old: list[Sheet], new: list[Sheet]) -> list[dict]:
    """Pair superseded and revised sheets by drawing number, then by order.

    Returns a list of pair dicts: {"old": key|None, "new": key|None, "basis": str}.
    """
    pairs: list[dict] = []
    used_old: set[str] = set()
    used_new: set[str] = set()

    old_by_no: dict[str, list[Sheet]] = {}
    for s in old:
        if s.drawing_no:
            old_by_no.setdefault(normalise_dwg_no(s.drawing_no), []).append(s)

    for s in new:
        n = normalise_dwg_no(s.drawing_no)
        if n and old_by_no.get(n):
            o = old_by_no[n].pop(0)
            pairs.append({"old": o.key, "new": s.key, "basis": "drawing number"})
            used_old.add(o.key)
            used_new.add(s.key)

    # Fall back to page order for sheets with no readable number, only when
    # both packs have the same number of such sheets (otherwise leave for review).
    rem_old = [s for s in old if s.key not in used_old and not s.drawing_no]
    rem_new = [s for s in new if s.key not in used_new and not s.drawing_no]
    if rem_old and len(rem_old) == len(rem_new):
        for o, n in zip(rem_old, rem_new):
            pairs.append({"old": o.key, "new": n.key, "basis": "sheet order"})
            used_old.add(o.key)
            used_new.add(n.key)

    for s in new:
        if s.key not in used_new:
            pairs.append({"old": None, "new": s.key, "basis": "new sheet"})
    for s in old:
        if s.key not in used_old:
            pairs.append({"old": s.key, "new": None, "basis": "withdrawn sheet"})

    order = {s.key: i for i, s in enumerate(new)}
    pairs.sort(key=lambda p: order.get(p["new"], 10_000 + int((p["old"] or "x:0").split(":")[1])))
    for i, p in enumerate(pairs):
        p["id"] = f"P{i + 1:03d}"
    return pairs


# --------------------------------------------------------------------------
# Rendering and alignment
# --------------------------------------------------------------------------

MAX_DIFF_EDGE = 5000      # pixels on the long edge for the change map


def render_gray(page: fitz.Page, dpi: float) -> np.ndarray:
    pix = page.get_pixmap(dpi=max(1, int(round(dpi))), colorspace=fitz.csGRAY, alpha=False)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width).copy()


def render_rgb(page: fitz.Page, dpi: float, clip: fitz.Rect | None = None) -> Image.Image:
    pix = page.get_pixmap(dpi=max(1, int(round(dpi))), clip=clip, alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def diff_dpi(page: fitz.Page) -> float:
    long_pt = max(page.rect.width, page.rect.height)
    return float(int(min(150.0, MAX_DIFF_EDGE * 72.0 / long_pt)))


def _fit(img: np.ndarray, shape: tuple[int, int]) -> np.ndarray:
    """Resize (if needed) and pad/crop a grey image to the target shape."""
    h, w = shape
    if img.shape != shape:
        ih, iw = img.shape
        if abs(ih - h) / h < 0.03 and abs(iw - w) / w < 0.03:
            img = np.asarray(Image.fromarray(img).resize((w, h), Image.BILINEAR))
        else:
            out = np.full(shape, 255, np.uint8)
            out[: min(h, ih), : min(w, iw)] = img[: min(h, ih), : min(w, iw)]
            img = out
    return img


def estimate_shift(a: np.ndarray, b: np.ndarray, factor: int = 4) -> tuple[int, int]:
    """Phase correlation on a downsampled copy; returns (dy, dx) to move b onto a."""
    sa = a[::factor, ::factor].astype(np.float32)
    sb = b[::factor, ::factor].astype(np.float32)
    sa = 255 - sa
    sb = 255 - sb
    fa, fb = np.fft.fft2(sa), np.fft.fft2(sb)
    r = fa * np.conj(fb)
    r /= np.abs(r) + 1e-9
    corr = np.fft.ifft2(r).real
    peak = np.unravel_index(np.argmax(corr), corr.shape)
    strength = corr[peak] / (corr.std() + 1e-9)
    dy, dx = peak
    if dy > sa.shape[0] // 2:
        dy -= sa.shape[0]
    if dx > sa.shape[1] // 2:
        dx -= sa.shape[1]
    dy, dx = int(dy * factor), int(dx * factor)
    limit = 0.03 * max(a.shape)
    if strength < 8 or abs(dy) > limit or abs(dx) > limit:
        return 0, 0
    return dy, dx


def shift_image(img: np.ndarray, dy: int, dx: int) -> np.ndarray:
    if dy == 0 and dx == 0:
        return img
    out = np.full_like(img, 255)
    h, w = img.shape
    ys, yd = (slice(0, h - dy), slice(dy, h)) if dy >= 0 else (slice(-dy, h), slice(0, h + dy))
    xs, xd = (slice(0, w - dx), slice(dx, w)) if dx >= 0 else (slice(-dx, w), slice(0, w + dx))
    out[yd, xd] = img[ys, xs]
    return out


def dilate(mask: np.ndarray, r: int) -> np.ndarray:
    """Binary square dilation without scipy (separable max filter)."""
    if r <= 0:
        return mask
    out = mask.copy()
    for s in range(1, r + 1):
        out[s:, :] |= mask[:-s, :]
        out[:-s, :] |= mask[s:, :]
    tmp = out.copy()
    for s in range(1, r + 1):
        out[:, s:] |= tmp[:, :-s]
        out[:, :-s] |= tmp[:, s:]
    return out


# --------------------------------------------------------------------------
# Change regions
# --------------------------------------------------------------------------

@dataclass
class Region:
    id: str
    x0: float  # fractions of the sheet (0..1), superseded sheet frame
    y0: float
    x1: float
    y1: float
    removed_px: int = 0
    added_px: int = 0
    text_changes: list = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


def _components(cells: np.ndarray) -> list[tuple[int, int, int, int]]:
    """4-connected components of a boolean grid; returns (r0, c0, r1, c1)."""
    seen = np.zeros_like(cells, dtype=bool)
    boxes = []
    rows, cols = cells.shape
    for r, c in zip(*np.nonzero(cells)):
        if seen[r, c]:
            continue
        q = deque([(r, c)])
        seen[r, c] = True
        r0 = r1 = r
        c0 = c1 = c
        while q:
            y, x = q.popleft()
            r0, r1, c0, c1 = min(r0, y), max(r1, y), min(c0, x), max(c1, x)
            for ny, nx in ((y + 1, x), (y - 1, x), (y, x + 1), (y, x - 1)):
                if 0 <= ny < rows and 0 <= nx < cols and cells[ny, nx] and not seen[ny, nx]:
                    seen[ny, nx] = True
                    q.append((ny, nx))
        boxes.append((r0, c0, r1 + 1, c1 + 1))
    return boxes


def _merge_boxes(boxes: list[list[int]]) -> list[list[int]]:
    merged = True
    while merged:
        merged = False
        out: list[list[int]] = []
        for b in boxes:
            for o in out:
                if b[0] <= o[2] and b[2] >= o[0] and b[1] <= o[3] and b[3] >= o[1]:
                    o[0], o[1] = min(o[0], b[0]), min(o[1], b[1])
                    o[2], o[3] = max(o[2], b[2]), max(o[3], b[3])
                    merged = True
                    break
            else:
                out.append(list(b))
        boxes = out
    return boxes


def find_regions(removed: np.ndarray, added: np.ndarray, max_regions: int = 18) -> list[Region]:
    h, w = removed.shape
    cell = max(12, int(max(h, w) / 220))
    gh, gw = h // cell, w // cell
    changed = removed | added

    def grid(mask):
        return mask[: gh * cell, : gw * cell].reshape(gh, cell, gw, cell).sum(axis=(1, 3))

    g_rem, g_add = grid(removed), grid(added)
    hot = (g_rem + g_add) >= max(4, cell // 3)
    if not hot.any():
        return []

    gap = 2
    boxes: list[list[int]] = []
    while True:
        joined = dilate(hot, gap)
        comps = _components(joined)
        boxes = []
        for r0, c0, r1, c1 in comps:
            sub = hot[r0:r1, c0:c1]
            rr, cc = np.nonzero(sub)
            boxes.append([r0 + rr.min(), c0 + cc.min(), r0 + rr.max() + 1, c0 + cc.max() + 1])
        boxes = _merge_boxes(boxes)
        if len(boxes) <= max_regions or gap > 24:
            break
        gap *= 2

    regions = []
    for r0, c0, r1, c1 in boxes:
        rem = int(g_rem[r0:r1, c0:c1].sum())
        add = int(g_add[r0:r1, c0:c1].sum())
        pad = 2
        r0, c0 = max(0, r0 - pad), max(0, c0 - pad)
        r1, c1 = min(gh, r1 + pad), min(gw, c1 + pad)
        regions.append(Region("", c0 * cell / w, r0 * cell / h, c1 * cell / w, r1 * cell / h, rem, add))

    # Largest changes first; keep the cap.
    regions.sort(key=lambda r: -(r.removed_px + r.added_px))
    regions = regions[:max_regions]
    # Number in reading order (top-left to bottom-right) for a tidy report.
    regions.sort(key=lambda r: (round(r.y0, 1), r.x0))
    for i, r in enumerate(regions):
        r.id = f"R{i + 1}"
    return regions


# --------------------------------------------------------------------------
# Text changes (vector PDFs)
# --------------------------------------------------------------------------

def _text_lines(page: fitz.Page) -> list[tuple[str, tuple[float, float]]]:
    """Text lines with their centre as sheet fractions."""
    W, H = page.rect.width, page.rect.height
    lines: dict[tuple[int, int], list] = {}
    for x0, y0, x1, y1, word, b, l, _ in page.get_text("words"):
        lines.setdefault((b, l), []).append((x0, y0, x1, y1, word))
    out = []
    for words in lines.values():
        words.sort(key=lambda t: t[0])
        text = " ".join(w[4] for w in words)
        cx = (min(w[0] for w in words) + max(w[2] for w in words)) / 2 / W
        cy = (min(w[1] for w in words) + max(w[3] for w in words)) / 2 / H
        out.append((text, (cx, cy)))
    return out


def text_changes(old_page: fitz.Page, new_page: fitz.Page, limit: int = 400) -> list[dict]:
    """Exact text added, removed or modified between two sheets."""
    old_lines = _text_lines(old_page)
    new_lines = _text_lines(new_page)
    old_count = Counter(t for t, _ in old_lines)
    new_count = Counter(t for t, _ in new_lines)

    removed, added = [], []
    oc, nc = old_count.copy(), new_count.copy()
    for text, pos in old_lines:
        if oc[text] > new_count.get(text, 0):
            removed.append((text, pos))
            oc[text] -= 1
    for text, pos in new_lines:
        if nc[text] > old_count.get(text, 0):
            added.append((text, pos))
            nc[text] -= 1

    changes = []
    used_added = set()
    # Pair a removed line with a nearby, similar added line = modification.
    for text, pos in removed:
        best, best_score = None, 0.0
        for j, (atext, apos) in enumerate(added):
            if j in used_added:
                continue
            dist = ((pos[0] - apos[0]) ** 2 + (pos[1] - apos[1]) ** 2) ** 0.5
            if dist > 0.03:
                continue
            sim = difflib.SequenceMatcher(None, text, atext).ratio()
            score = sim + (0.5 if dist < 0.005 else 0)
            if score > best_score and (sim > 0.3 or dist < 0.005):
                best, best_score = j, score
        if best is not None:
            used_added.add(best)
            changes.append({"type": "modified", "previous": text, "revised": added[best][0],
                            "x": round(pos[0], 4), "y": round(pos[1], 4)})
        else:
            changes.append({"type": "removed", "previous": text, "revised": "",
                            "x": round(pos[0], 4), "y": round(pos[1], 4)})
    for j, (text, pos) in enumerate(added):
        if j not in used_added:
            changes.append({"type": "added", "previous": "", "revised": text,
                            "x": round(pos[0], 4), "y": round(pos[1], 4)})

    # Identical text that has moved (for example a room name that follows a wall).
    new_by_text: dict[str, list] = {}
    for text, pos in new_lines:
        new_by_text.setdefault(text, []).append(pos)
    for text, pos in old_lines:
        cands = new_by_text.get(text)
        if not cands:
            continue
        k = min(range(len(cands)), key=lambda i: (cands[i][0] - pos[0]) ** 2 + (cands[i][1] - pos[1]) ** 2)
        npos = cands.pop(k)
        dist = ((npos[0] - pos[0]) ** 2 + (npos[1] - pos[1]) ** 2) ** 0.5
        if 0.004 < dist < 0.25 and len(text) > 1:
            changes.append({"type": "relocated", "previous": text, "revised": text,
                            "x": round(pos[0], 4), "y": round(pos[1], 4),
                            "to_x": round(npos[0], 4), "to_y": round(npos[1], 4)})
    changes.sort(key=lambda c: (round(c["y"], 2), c["x"]))
    return changes[:limit]


# --------------------------------------------------------------------------
# Sheet comparison
# --------------------------------------------------------------------------

@dataclass
class PairComparison:
    pair_id: str
    shift_px: tuple[int, int]
    dpi: float
    ink_old: int
    ink_new: int
    removed_px: int
    added_px: int
    regions: list[Region]
    text_changes: list[dict]
    identical: bool

    @property
    def change_ratio(self) -> float:
        return (self.removed_px + self.added_px) / max(1, self.ink_old + self.ink_new)


def compare_pages(pair_id: str, old_page: fitz.Page, new_page: fitz.Page, out_dir: str) -> PairComparison:
    """Pixel and text comparison of two sheets; writes overlay and crops."""
    dpi = diff_dpi(old_page)
    a = render_gray(old_page, dpi)
    b = _fit(render_gray(new_page, dpi), a.shape)
    dy, dx = estimate_shift(a, b)
    b = shift_image(b, dy, dx)

    ink_a = a < 200
    ink_b = b < 200
    tol = max(1, int(round(dpi / 75)))  # ~1 pt tolerance for anti-aliasing
    removed = ink_a & ~dilate(ink_b, tol)
    added = ink_b & ~dilate(ink_a, tol)

    # Isolated speckle is filtered out by the minimum cell count in find_regions.
    regions = find_regions(removed, added)
    tchanges = text_changes(old_page, new_page)
    for r in regions:
        r.text_changes = [c for c in tchanges if r.x0 <= c["x"] <= r.x1 and r.y0 <= c["y"] <= r.y1]

    # Overlay: unchanged grey, removed red, added ADCO blue.
    h, w = a.shape
    overlay = np.full((h, w, 3), 255, np.uint8)
    common = ink_a & ink_b
    faint = (ink_a | ink_b) & ~removed & ~added
    overlay[faint] = (190, 190, 190)
    overlay[common] = (150, 150, 150)
    overlay[dilate(removed, 1)] = (220, 30, 45)
    overlay[dilate(added, 1)] = (0, 71, 187)
    ov = Image.fromarray(overlay)
    draw = ImageDraw.Draw(ov)
    font = _font(max(18, w // 90))
    for r in regions:
        box = (r.x0 * w, r.y0 * h, r.x1 * w, r.y1 * h)
        draw.rectangle(box, outline=(239, 64, 98), width=max(3, w // 900))
        draw.text((box[0] + 6, box[1] + 4), r.id, fill=(239, 64, 98), font=font)
    ov.save(f"{out_dir}/{pair_id}_overlay.png", optimize=True)

    return PairComparison(
        pair_id=pair_id, shift_px=(dy, dx), dpi=dpi,
        ink_old=int(ink_a.sum()), ink_new=int(ink_b.sum()),
        removed_px=int(removed.sum()), added_px=int(added.sum()),
        regions=regions, text_changes=tchanges,
        identical=not removed.any() and not added.any() and not tchanges,
    )


_FONT_CACHE: dict[int, ImageFont.ImageFont] = {}


def _font(size: int):
    if size not in _FONT_CACHE:
        for name in ("DejaVuSans-Bold.ttf", "Arial Bold.ttf", "arialbd.ttf", "LiberationSans-Bold.ttf"):
            try:
                _FONT_CACHE[size] = ImageFont.truetype(name, size)
                break
            except OSError:
                continue
        else:
            _FONT_CACHE[size] = ImageFont.load_default()
    return _FONT_CACHE[size]


def region_composite(old_page: fitz.Page, new_page: fitz.Page, region: Region,
                     shift_px: tuple[int, int], diff_dpi_val: float,
                     panel_px: int = 1100) -> Image.Image:
    """Side-by-side crisp crop: superseded | revised, rendered straight from the PDF."""
    ow, oh = old_page.rect.width, old_page.rect.height
    nw, nh = new_page.rect.width, new_page.rect.height
    rect_old = fitz.Rect(region.x0 * ow, region.y0 * oh, region.x1 * ow, region.y1 * oh)
    # Give small regions surrounding context, and avoid very tall or wide slivers.
    min_side = max(ow, oh) * 0.12
    want_w = max(rect_old.width, min_side, rect_old.height * 0.75)
    want_h = max(rect_old.height, min_side * 0.7, rect_old.width * 0.45)
    cx, cy = (rect_old.x0 + rect_old.x1) / 2, (rect_old.y0 + rect_old.y1) / 2
    rect_old = fitz.Rect(cx - want_w / 2, cy - want_h / 2, cx + want_w / 2, cy + want_h / 2)
    # Keep it on the sheet.
    if rect_old.x0 < 0:
        rect_old.x1 -= rect_old.x0; rect_old.x0 = 0
    if rect_old.y0 < 0:
        rect_old.y1 -= rect_old.y0; rect_old.y0 = 0
    if rect_old.x1 > ow:
        rect_old.x0 = max(0, rect_old.x0 - (rect_old.x1 - ow)); rect_old.x1 = ow
    if rect_old.y1 > oh:
        rect_old.y0 = max(0, rect_old.y0 - (rect_old.y1 - oh)); rect_old.y1 = oh
    # Map into the revised sheet: scale for size, undo the alignment shift.
    sx, sy = nw / ow, nh / oh
    dy_pt = shift_px[0] * 72.0 / diff_dpi_val
    dx_pt = shift_px[1] * 72.0 / diff_dpi_val
    rect_new = fitz.Rect(rect_old.x0 * sx - dx_pt, rect_old.y0 * sy - dy_pt,
                         rect_old.x1 * sx - dx_pt, rect_old.y1 * sy - dy_pt)

    long_pt = max(rect_old.width, rect_old.height, 1)
    dpi = max(72.0, min(400.0, panel_px * 72.0 / long_pt))
    left = render_rgb(old_page, dpi, rect_old & old_page.rect)
    right = render_rgb(new_page, dpi, rect_new & new_page.rect)
    return _side_by_side(left, right, f"{region.id}  SUPERSEDED", f"{region.id}  REVISED")


def _side_by_side(left: Image.Image, right: Image.Image, l_label: str, r_label: str) -> Image.Image:
    head = 44
    gap = 16
    h = max(left.height, right.height)
    img = Image.new("RGB", (left.width + right.width + gap, h + head), "white")
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, left.width, head - 6), fill=(88, 89, 91))
    draw.rectangle((left.width + gap, 0, img.width, head - 6), fill=(0, 71, 187))
    font = _font(22)
    draw.text((10, 8), l_label, fill="white", font=font)
    draw.text((left.width + gap + 10, 8), r_label, fill="white", font=font)
    img.paste(left, (0, head))
    img.paste(right, (left.width + gap, head))
    draw.rectangle((0, head, left.width - 1, head + left.height - 1), outline=(88, 89, 91), width=2)
    draw.rectangle((left.width + gap, head, img.width - 1, head + right.height - 1), outline=(0, 71, 187), width=2)
    return img


def page_image(page: fitz.Page, long_edge: int = 2000) -> Image.Image:
    long_pt = max(page.rect.width, page.rect.height)
    return render_rgb(page, long_edge * 72.0 / long_pt)


def title_block_image(page: fitz.Page, long_edge: int = 1400) -> Image.Image:
    """Crop of the bottom-right title block area, for AI sheet identification."""
    r = page.rect
    if r.width >= r.height:
        clip = fitz.Rect(r.x0 + r.width * 0.62, r.y0 + r.height * 0.55, r.x1, r.y1)
    else:
        clip = fitz.Rect(r.x0 + r.width * 0.35, r.y0 + r.height * 0.72, r.x1, r.y1)
    long_pt = max(clip.width, clip.height)
    return render_rgb(page, min(300.0, long_edge * 72.0 / long_pt), clip)


def to_jpeg_bytes(img: Image.Image, quality: int = 85) -> bytes:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def to_png_bytes(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, "PNG", optimize=True)
    return buf.getvalue()
