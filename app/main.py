"""ADCO Drawing Comparer - web server.

Flow: upload two packs -> sheets are split and matched -> the user checks the
matching -> each pair is compared (pixel + text + AI review) -> an ADCO
report is generated (Word and PDF).
"""

from __future__ import annotations

import json
import logging
import os
import threading
import time
import traceback
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed

import pymupdf as fitz
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from PIL import Image
from pydantic import BaseModel

from . import analyser, pdf_tools, report

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("drawing-comparer")

BASE = os.path.dirname(__file__)
DATA = os.environ.get("DRAWING_COMPARER_DATA", os.path.join(os.path.dirname(BASE), "data", "jobs"))
WORKERS = int(os.environ.get("DRAWING_COMPARER_WORKERS", "4"))
MAX_UPLOAD_MB = int(os.environ.get("DRAWING_COMPARER_MAX_MB", "500"))
os.makedirs(DATA, exist_ok=True)

app = FastAPI(title="ADCO Drawing Comparer")

JOBS: dict[str, dict] = {}
LOCK = threading.RLock()
# PyMuPDF is not thread-safe: all PDF work runs under this lock, while the
# (slow, network-bound) AI calls run in parallel outside it.
FITZ_LOCK = threading.Lock()


# --------------------------------------------------------------------------
# Job helpers
# --------------------------------------------------------------------------

def job_dir(job_id: str) -> str:
    return os.path.join(DATA, job_id)


def save(job: dict):
    with LOCK:
        with open(os.path.join(job_dir(job["id"]), "job.json"), "w") as f:
            json.dump(job, f, indent=1, default=str)


def get_job(job_id: str) -> dict:
    with LOCK:
        job = JOBS.get(job_id)
        if job is None:
            path = os.path.join(job_dir(job_id), "job.json")
            if not os.path.exists(path) or not job_id.replace("-", "").isalnum():
                raise HTTPException(404, "Job not found")
            with open(path) as f:
                job = JOBS[job_id] = json.load(f)
        return job


def note(job: dict, msg: str):
    with LOCK:
        job["log"].append({"t": time.strftime("%H:%M:%S"), "msg": msg})
        job["log"] = job["log"][-300:]
    log.info("[%s] %s", job["id"][:8], msg)


def set_stage(job: dict, stage: str, progress: float | None = None):
    with LOCK:
        job["stage"] = stage
        if progress is not None:
            job["progress"] = progress
    save(job)


def pack_path(job: dict, pack: str, file_name: str) -> str:
    idx = job[f"{pack}_files"].index(file_name)
    return os.path.join(job_dir(job["id"]), pack, f"{idx:03d}.pdf")


def open_page(job: dict, sheet: dict) -> tuple[fitz.Document, fitz.Page]:
    doc = fitz.open(pack_path(job, sheet["pack"], sheet["file_name"]))
    return doc, doc[sheet["page_no"]]


def sheet_by_key(job: dict, key: str | None) -> dict | None:
    if not key:
        return None
    pack, idx = key.split(":")
    return job["sheets"][pack][int(idx)]


# --------------------------------------------------------------------------
# Ingest
# --------------------------------------------------------------------------

def ingest(job_id: str):
    job = get_job(job_id)
    try:
        set_stage(job, "ingesting", 0.02)
        sheets = {}
        for pack in ("old", "new"):
            files = []
            for name in job[f"{pack}_files"]:
                with open(pack_path(job, pack, name), "rb") as f:
                    files.append((name, f.read()))
            with FITZ_LOCK:
                found = pdf_tools.load_pack(pack, files)
            sheets[pack] = [s.to_dict() for s in found]
            note(job, f"{'Superseded' if pack == 'old' else 'Revised'} pack: {len(found)} sheet(s) "
                      f"from {len(files)} file(s).")

        # Thumbnails for the matching screen.
        thumbs = os.path.join(job_dir(job_id), "thumbs")
        os.makedirs(thumbs, exist_ok=True)
        for pack in ("old", "new"):
            for s in sheets[pack]:
                with FITZ_LOCK:
                    doc, page = open_page(job, s)
                    pdf_tools.page_image(page, 520).save(os.path.join(thumbs, f"{pack}_{s['index']}.jpg"), quality=80)
                    doc.close()

        # Use AI to read title blocks the heuristics could not.
        missing = [s for p in ("old", "new") for s in sheets[p] if not s["drawing_no"]]
        if missing and job["ai_enabled"]:
            note(job, f"Reading {len(missing)} title block(s) with AI.")
            def read(s):
                with FITZ_LOCK:
                    doc, page = open_page(job, s)
                    img = pdf_tools.to_jpeg_bytes(pdf_tools.title_block_image(page))
                    doc.close()
                return s, analyser.identify_sheet(img)
            with ThreadPoolExecutor(WORKERS) as ex:
                for fut in as_completed([ex.submit(read, s) for s in missing]):
                    try:
                        s, info = fut.result()
                        s.update({k: (info.get(k) or "").strip() for k in ("drawing_no", "revision", "title")})
                        s["id_source"] = "ai" if s["drawing_no"] else "none"
                    except Exception as e:  # keep going; user can fix in the matching screen
                        note(job, f"Title block read failed: {e}")

        job["sheets"] = sheets
        old = [pdf_tools.Sheet(**{k: v for k, v in s.items() if k != "key"}) for s in sheets["old"]]
        new = [pdf_tools.Sheet(**{k: v for k, v in s.items() if k != "key"}) for s in sheets["new"]]
        job["pairs"] = pdf_tools.match_sheets(old, new)
        matched = sum(1 for p in job["pairs"] if p["old"] and p["new"])
        note(job, f"Matched {matched} sheet pair(s). Check the matching, then run the comparison.")
        set_stage(job, "review", 0.1)
    except Exception as e:
        job["error"] = f"Could not read the drawing packs: {e}"
        note(job, job["error"])
        log.error(traceback.format_exc())
        set_stage(job, "error")


# --------------------------------------------------------------------------
# Comparison
# --------------------------------------------------------------------------

def compare_pair(job: dict, pair: dict) -> dict:
    jd = job_dir(job["id"])
    out = os.path.join(jd, "out")
    old_s, new_s = sheet_by_key(job, pair["old"]), sheet_by_key(job, pair["new"])
    ref = new_s or old_s
    res = {
        "pair_id": pair["id"],
        "drawing_no": ref.get("drawing_no", ""),
        "title": (new_s or old_s).get("title", ""),
        "old_rev": old_s.get("revision", "") if old_s else "",
        "new_rev": new_s.get("revision", "") if new_s else "",
        "old_key": pair["old"], "new_key": pair["new"],
    }
    meta = {"drawing_no": res["drawing_no"], "title": res["title"], "old_rev": res["old_rev"],
            "new_rev": res["new_rev"], "project": job["project"].get("project_name"),
            "discipline": job["project"].get("discipline")}

    if old_s and not new_s:
        res["status"] = "Withdrawn"
        return res

    if new_s and not old_s:
        res["status"] = "New"
        with FITZ_LOCK:
            doc, page = open_page(job, new_s)
            img = pdf_tools.page_image(page, 2000)
            doc.close()
        thumb = os.path.join(out, f"{pair['id']}_new.jpg")
        img.save(thumb, quality=85)
        res["thumb"] = thumb
        if job["ai_enabled"]:
            res["review"] = analyser.describe_new_sheet(meta, pdf_tools.to_jpeg_bytes(img))
        return res

    with FITZ_LOCK:
        odoc, opage = open_page(job, old_s)
        ndoc, npage = open_page(job, new_s)
        try:
            cmp = pdf_tools.compare_pages(pair["id"], opage, npage, out)
            crops, crop_bytes = {}, []
            if not cmp.identical:
                for r in cmp.regions:
                    img = pdf_tools.region_composite(opage, npage, r, cmp.shift_px, cmp.dpi)
                    p = os.path.join(out, f"{pair['id']}_{r.id}.jpg")
                    img.save(p, quality=88)
                    crops[r.id] = p
                    crop_bytes.append((r.id, pdf_tools.to_jpeg_bytes(img, 85)))
                old_full = pdf_tools.to_jpeg_bytes(pdf_tools.page_image(opage, 2000))
                new_full = pdf_tools.to_jpeg_bytes(pdf_tools.page_image(npage, 2000))
        finally:
            odoc.close()
            ndoc.close()

    res["regions"] = [r.to_dict() for r in cmp.regions]
    res["text_change_count"] = len(cmp.text_changes)
    res["change_ratio"] = round(cmp.change_ratio, 4)
    if cmp.identical:
        res["status"] = "Unchanged"
        res["review"] = {"changes": [], "overall_significance": "None",
                         "summary": "No differences detected."}
        return res

    ov = Image.open(os.path.join(out, f"{pair['id']}_overlay.png"))
    ov_small = ov.copy()
    ov_small.thumbnail((2400, 2400))
    small_path = os.path.join(out, f"{pair['id']}_overlay_small.jpg")
    ov_small.convert("RGB").save(small_path, quality=85)
    res["overlay_small"] = small_path
    res["crops"] = crops

    if job["ai_enabled"]:
        ov_ai = ov.copy()
        ov_ai.thumbnail((2000, 2000))
        res["review"] = analyser.compare_sheet(
            meta, old_full, new_full, pdf_tools.to_jpeg_bytes(ov_ai),
            crop_bytes, cmp.text_changes, res["regions"])
    else:
        res["review"] = analyser.rules_based_review(cmp.text_changes, res["regions"])

    n = len(res["review"].get("changes", []))
    res["status"] = "Revised" if n else "Unchanged"
    return res


def run_comparison(job_id: str):
    job = get_job(job_id)
    try:
        os.makedirs(os.path.join(job_dir(job_id), "out"), exist_ok=True)
        pairs = job["pairs"]
        set_stage(job, "comparing", 0.12)
        note(job, f"Comparing {len(pairs)} sheet(s)"
                  f"{' with AI review' if job['ai_enabled'] else ' (AI review not configured)'}.")
        results: dict[str, dict] = {}
        done = 0
        with ThreadPoolExecutor(WORKERS) as ex:
            futs = {ex.submit(compare_pair, job, p): p for p in pairs}
            for fut in as_completed(futs):
                p = futs[fut]
                try:
                    res = fut.result()
                except Exception as e:
                    log.error(traceback.format_exc())
                    s = sheet_by_key(job, p["new"]) or sheet_by_key(job, p["old"])
                    res = {"pair_id": p["id"], "status": "Error", "error": str(e),
                           "drawing_no": s.get("drawing_no", ""), "title": s.get("title", ""),
                           "old_key": p["old"], "new_key": p["new"]}
                results[p["id"]] = res
                done += 1
                n = len((res.get("review") or {}).get("changes", []) or [])
                note(job, f"{res.get('drawing_no') or p['id']}: {res['status']}"
                          f"{f' - {n} change(s)' if res['status'] == 'Revised' else ''}"
                          f"{' - ' + res['error'] if res.get('error') else ''}")
                with LOCK:
                    job["results"] = [results[q["id"]] for q in pairs if q["id"] in results]
                    job["progress"] = 0.12 + 0.75 * done / max(1, len(pairs))
                save(job)

        job["results"] = [results[p["id"]] for p in pairs]

        set_stage(job, "summarising", 0.9)
        if job["ai_enabled"] and any(r["status"] in ("Revised", "New", "Withdrawn") for r in job["results"]):
            note(job, "Writing the executive summary.")
            try:
                job["summary"] = analyser.pack_summary(job["project"], _digest(job["results"]))
            except Exception as e:
                note(job, f"Executive summary failed, using a standard summary: {e}")

        set_stage(job, "reporting", 0.95)
        note(job, "Building the ADCO report.")
        docx_path = os.path.join(job_dir(job_id), "out", _report_name(job) + ".docx")
        report.build_report(job, docx_path)
        job["report_docx"] = docx_path
        pdf = report.to_pdf(docx_path)
        job["report_pdf"] = pdf
        note(job, "Report ready." + ("" if pdf else " (PDF conversion unavailable; Word only.)"))
        set_stage(job, "complete", 1.0)
    except Exception as e:
        job["error"] = f"Comparison failed: {e}"
        note(job, job["error"])
        log.error(traceback.format_exc())
        set_stage(job, "error")


def _digest(results: list[dict]) -> str:
    lines = []
    for r in results:
        rv = r.get("review") or {}
        head = f"{r.get('drawing_no') or r['pair_id']} {r.get('title') or ''} " \
               f"[{r['status']}; rev {r.get('old_rev') or '-'} -> {r.get('new_rev') or '-'}]"
        lines.append(head)
        if rv.get("summary"):
            lines.append(f"  Summary: {rv['summary']}")
        if rv.get("description"):
            lines.append(f"  New sheet: {rv['description']}")
        for c in rv.get("changes", []) or []:
            lines.append(f"  - [{c.get('significance')}] {c.get('category')}: {c.get('description')} "
                         f"({c.get('previous') or '-'} -> {c.get('revised') or '-'})")
    return "\n".join(lines)


def _report_name(job: dict) -> str:
    base = job["project"].get("project_number") or job["project"].get("project_name") or "Drawings"
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in base)[:40]
    return f"{safe}_Drawing_Revision_Comparison_Report"


# --------------------------------------------------------------------------
# API
# --------------------------------------------------------------------------

@app.get("/api/config")
def config():
    return {"ai_enabled": analyser.ai_enabled(), "model": analyser.MODEL,
            "pdf_export": bool(report.shutil.which("soffice") or report.shutil.which("libreoffice"))}


@app.post("/api/jobs")
async def create_job(
    old_files: list[UploadFile] = File(...),
    new_files: list[UploadFile] = File(...),
    project: str = Form("{}"),
):
    try:
        proj = json.loads(project or "{}")
    except json.JSONDecodeError:
        raise HTTPException(400, "Invalid project details")
    job_id = uuid.uuid4().hex
    jd = job_dir(job_id)
    total = 0
    names: dict[str, list[str]] = {}
    for pack, files in (("old", old_files), ("new", new_files)):
        os.makedirs(os.path.join(jd, pack), exist_ok=True)
        names[pack] = []
        for i, f in enumerate(files):
            data = await f.read()
            total += len(data)
            if total > MAX_UPLOAD_MB * 1024 * 1024:
                raise HTTPException(413, f"Upload exceeds {MAX_UPLOAD_MB} MB")
            if not data.startswith(b"%PDF"):
                raise HTTPException(400, f"{f.filename} is not a PDF")
            name = os.path.basename(f.filename or f"{pack}_{i}.pdf")
            while name in names[pack]:
                name = "_" + name
            names[pack].append(name)
            with open(os.path.join(jd, pack, f"{i:03d}.pdf"), "wb") as out:
                out.write(data)
    job = {
        "id": job_id, "created": time.time(), "stage": "queued", "progress": 0.0,
        "project": {k: str(v)[:200] for k, v in proj.items()},
        "old_files": names["old"], "new_files": names["new"],
        "ai_enabled": analyser.ai_enabled(), "log": [], "sheets": {}, "pairs": [],
        "results": [], "summary": {}, "error": None,
    }
    with LOCK:
        JOBS[job_id] = job
    save(job)
    threading.Thread(target=ingest, args=(job_id,), daemon=True).start()
    return {"id": job_id}


@app.get("/api/jobs/{job_id}")
def job_status(job_id: str):
    job = get_job(job_id)
    with LOCK:
        public = {k: v for k, v in job.items() if k not in ("report_docx", "report_pdf")}
        public["has_docx"] = bool(job.get("report_docx"))
        public["has_pdf"] = bool(job.get("report_pdf"))
        return JSONResponse(json.loads(json.dumps(public, default=str)))


class PairsUpdate(BaseModel):
    pairs: list[dict]
    sheets: dict | None = None  # optional manual edits to drawing no / rev / title


@app.put("/api/jobs/{job_id}/pairs")
def update_pairs(job_id: str, body: PairsUpdate):
    job = get_job(job_id)
    if job["stage"] != "review":
        raise HTTPException(409, "Matching can only be changed before the comparison runs")
    valid = {s["key"] for p in ("old", "new") for s in job["sheets"].get(p, [])}
    seen = set()
    clean = []
    for i, p in enumerate(body.pairs):
        o, n = p.get("old") or None, p.get("new") or None
        if not o and not n:
            continue
        for k in (o, n):
            if k and (k not in valid or k in seen):
                raise HTTPException(400, f"Invalid or duplicate sheet {k}")
            if k:
                seen.add(k)
        clean.append({"id": f"P{len(clean) + 1:03d}", "old": o, "new": n,
                      "basis": p.get("basis") or "manual"})
    with LOCK:
        if body.sheets:
            for key, edits in body.sheets.items():
                if key in valid:
                    s = sheet_by_key(job, key)
                    for f in ("drawing_no", "revision", "title"):
                        if f in edits:
                            s[f] = str(edits[f])[:120]
                    s["id_source"] = "manual"
        job["pairs"] = clean
    save(job)
    return {"pairs": clean}


@app.post("/api/jobs/{job_id}/run")
def run(job_id: str):
    job = get_job(job_id)
    if job["stage"] != "review":
        raise HTTPException(409, f"Job is {job['stage']}")
    set_stage(job, "comparing", 0.12)
    threading.Thread(target=run_comparison, args=(job_id,), daemon=True).start()
    return {"ok": True}


def _safe_file(job_id: str, path: str | None) -> str:
    if not path:
        raise HTTPException(404, "Not available")
    real = os.path.realpath(path)
    if not real.startswith(os.path.realpath(job_dir(job_id))) or not os.path.exists(real):
        raise HTTPException(404, "Not available")
    return real


@app.get("/api/jobs/{job_id}/thumb/{pack}/{index}")
def thumb(job_id: str, pack: str, index: int):
    get_job(job_id)
    if pack not in ("old", "new"):
        raise HTTPException(404)
    return FileResponse(_safe_file(job_id, os.path.join(job_dir(job_id), "thumbs", f"{pack}_{index}.jpg")))


@app.get("/api/jobs/{job_id}/image/{pair_id}/{name}")
def pair_image(job_id: str, pair_id: str, name: str):
    get_job(job_id)
    if not (pair_id.isalnum() and name.replace("_", "").isalnum()):
        raise HTTPException(404)
    ext = ".jpg"
    path = os.path.join(job_dir(job_id), "out", f"{pair_id}_{name}{ext}")
    return FileResponse(_safe_file(job_id, path))


@app.get("/api/jobs/{job_id}/report.{fmt}")
def download(job_id: str, fmt: str):
    job = get_job(job_id)
    key = {"docx": "report_docx", "pdf": "report_pdf"}.get(fmt)
    if not key:
        raise HTTPException(404)
    path = _safe_file(job_id, job.get(key))
    return FileResponse(path, filename=os.path.basename(path))


app.mount("/", StaticFiles(directory=os.path.join(BASE, "static"), html=True), name="static")
