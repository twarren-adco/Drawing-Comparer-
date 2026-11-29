"""ADCO-branded drawing revision comparison report (Word, with PDF copy).

Brand rules applied (BRA-0024 / BRA-0052): ADCO Blue #0047BB as the main
colour, Arial, primary logo from the ADCO template, headings in sentence
case, Australian English, no contractions.

Set ADCO_REPORT_TEMPLATE to a .docx file to build the report on top of an
existing ADCO Word template (its styles, headers and footers are kept).
"""

from __future__ import annotations

import os
import shutil
import subprocess
from datetime import date

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

STATIC = os.path.join(os.path.dirname(__file__), "static")
LOGO = os.path.join(STATIC, "adco-logo.png")

ADCO_BLUE = RGBColor(0x00, 0x47, 0xBB)
CHARCOAL = RGBColor(0x58, 0x59, 0x5B)
BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEX_BLUE = "0047BB"
HEX_TINT_10 = "E6EDF8"
HEX_TINT_30 = "B1C8EA"
HEX_GREY = "B2B2B2"
HEX_WATERMELON = "EF4062"

SIG_FILL = {"High": HEX_WATERMELON, "Medium": HEX_TINT_30, "Low": "EDEDED", "None": "FFFFFF"}
STATUS_ORDER = {"Revised": 0, "New": 1, "Withdrawn": 2, "Unchanged": 3, "Error": 4}


# --------------------------------------------------------------------------
# Low-level helpers
# --------------------------------------------------------------------------

def _shade(cell, hex_fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def _repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def _no_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def _borders(table, color: str = HEX_GREY, size: int = 4):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:color"), color)
        borders.append(el)
    tbl_pr.append(borders)


def _field(paragraph, code: str):
    run = paragraph.add_run()
    for tag, text in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tag)
            run._r.append(el)
        else:
            if text == code:
                instr = OxmlElement("w:instrText")
                instr.set(qn("xml:space"), "preserve")
                instr.text = f" {code} "
                run._r.append(instr)
            else:
                t = OxmlElement("w:t")
                t.text = text
                run._r.append(t)
    return run


def _cell_text(cell, text: str, bold=False, color=None, size=9, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    if align:
        p.alignment = align
    run = p.add_run(text or "")
    run.bold = bold
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    return p


def _set_styles(doc: Document):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15
    for name, size, color in (("Title", 30, ADCO_BLUE), ("Heading 1", 18, ADCO_BLUE),
                              ("Heading 2", 13, ADCO_BLUE), ("Heading 3", 11, CHARCOAL)):
        st = styles[name]
        st.font.name = "Arial"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        rpr = st.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rfonts.set(qn(attr), "Arial")
        for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rfonts.get(qn(theme_attr)) is not None:
                del rfonts.attrib[qn(theme_attr)]
        st.paragraph_format.space_before = Pt(14 if name == "Heading 1" else 10)
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.keep_with_next = True
    for name in ("List Bullet", "List Number"):
        if name in styles:
            styles[name].font.name = "Arial"
            styles[name].font.size = Pt(10)


def _header_footer(section, project: dict, title: str):
    section.different_first_page_header_footer = False
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    table = header.add_table(1, 2, section.page_width - section.left_margin - section.right_margin)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    left, right = table.rows[0].cells
    p = left.paragraphs[0]
    r = p.add_run(title)
    r.font.size = Pt(8)
    r.font.color.rgb = CHARCOAL
    if project.get("project_name"):
        r2 = p.add_run(f"\n{project['project_name']}")
        r2.font.size = Pt(8)
        r2.bold = True
        r2.font.color.rgb = ADCO_BLUE
    rp = right.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp.add_run().add_picture(LOGO, height=Cm(1.3))

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    tab_stop = section.page_width - section.left_margin - section.right_margin
    fp.paragraph_format.tab_stops.add_tab_stop(tab_stop, alignment=2)  # right
    ref = project.get("report_ref") or ""
    r = fp.add_run(f"ADCO{(' | ' + ref) if ref else ''} | Uncontrolled when printed")
    r.font.size = Pt(8)
    r.font.color.rgb = CHARCOAL
    r = fp.add_run("\tPage ")
    r.font.size = Pt(8)
    r.font.color.rgb = CHARCOAL
    _field(fp, "PAGE").font.size = Pt(8)
    r = fp.add_run(" of ")
    r.font.size = Pt(8)
    r.font.color.rgb = CHARCOAL
    _field(fp, "NUMPAGES").font.size = Pt(8)


def _new_section(doc: Document, landscape: bool, project: dict, title: str):
    sec = doc.add_section()
    if landscape and sec.orientation != WD_ORIENT.LANDSCAPE:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
    if not landscape and sec.orientation != WD_ORIENT.PORTRAIT:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
    _header_footer(sec, project, title)
    return sec


def _usable_width(section):
    return section.page_width - section.left_margin - section.right_margin


def _table(doc, headers: list[str], widths_cm: list[float], rows: list[list], font_size=8.5,
           sig_col: int | None = None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _borders(table)
    hdr = table.rows[0]
    _repeat_header(hdr)
    for i, h in enumerate(headers):
        _shade(hdr.cells[i], HEX_BLUE)
        _cell_text(hdr.cells[i], h, bold=True, color=WHITE, size=font_size)
    for n, row in enumerate(rows):
        cells = table.add_row().cells
        _no_split(table.rows[-1])
        for i, val in enumerate(row):
            _cell_text(cells[i], str(val) if val is not None else "", size=font_size)
            if sig_col is not None and i == sig_col:
                _shade(cells[i], SIG_FILL.get(str(val), "FFFFFF"))
                if val == "High":
                    for run in cells[i].paragraphs[0].runs:
                        run.font.color.rgb = WHITE
                        run.bold = True
            elif n % 2 == 1:
                _shade(cells[i], HEX_TINT_10)
    for row in table.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)
    return table


def _picture(doc, path: str, max_w_cm: float, max_h_cm: float):
    """Add a picture scaled to fit inside the given box."""
    from PIL import Image as _Image
    with _Image.open(path) as im:
        w, h = im.size
    scale = min(max_w_cm / w, max_h_cm / h)
    doc.add_picture(path, width=Cm(w * scale))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


def _scaled_widths(widths: list[float], usable_cm: float) -> list[float]:
    total = sum(widths)
    return [w * usable_cm / total for w in widths]


# --------------------------------------------------------------------------
# Report
# --------------------------------------------------------------------------

REPORT_TITLE = "Drawing revision comparison report"


def build_report(job: dict, out_docx: str) -> str:
    project = job.get("project", {})
    results = job.get("results", [])
    summary = job.get("summary", {}) or {}
    ai_used = job.get("ai_enabled", False)

    template = os.environ.get("ADCO_REPORT_TEMPLATE")
    doc = Document(template) if template and os.path.exists(template) else Document()
    if template and os.path.exists(template):
        body = doc.element.body
        for child in list(body):
            if child.tag != qn("w:sectPr"):
                body.remove(child)
    _set_styles(doc)

    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.orientation = WD_ORIENT.PORTRAIT
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2.0)
        s.top_margin = Cm(2.2)
        s.bottom_margin = Cm(2.0)
    sec.different_first_page_header_footer = True
    _header_footer(sec, project, REPORT_TITLE)

    # ---------------- Cover ----------------
    p = doc.add_paragraph()
    p.add_run().add_picture(LOGO, width=Cm(4.2))
    p.paragraph_format.space_after = Pt(60)

    t = doc.add_paragraph(style="Title")
    t.add_run(REPORT_TITLE)
    sub = doc.add_paragraph()
    r = sub.add_run(project.get("project_name") or "Project name")
    r.font.size = Pt(18)
    r.bold = True
    r.font.color.rgb = CHARCOAL
    if project.get("discipline") or project.get("consultant"):
        sub2 = doc.add_paragraph()
        r = sub2.add_run(" | ".join(x for x in (project.get("discipline"), project.get("consultant")) if x))
        r.font.size = Pt(13)
        r.font.color.rgb = CHARCOAL
    doc.add_paragraph().paragraph_format.space_after = Pt(30)

    counts = _counts(results)
    issued = project.get("report_date") or date.today().strftime("%d %B %Y").lstrip("0")
    cover_rows = [
        ("Project number", project.get("project_number") or ""),
        ("Superseded pack", project.get("old_pack_ref") or ", ".join(job.get("old_files", []))),
        ("Revised pack", project.get("new_pack_ref") or ", ".join(job.get("new_files", []))),
        ("Sheets compared", f"{counts['compared']} ({counts['Revised']} revised, "
                            f"{counts['Unchanged']} unchanged, {counts['New']} new, "
                            f"{counts['Withdrawn']} withdrawn)"),
        ("Changes identified", f"{counts['changes']} ({counts['high']} high significance)"),
        ("Prepared by", project.get("prepared_by") or ""),
        ("Date", issued),
        ("Report reference", project.get("report_ref") or ""),
    ]
    ct = doc.add_table(rows=0, cols=2)
    _borders(ct, color="FFFFFF", size=0)
    for k, v in cover_rows:
        cells = ct.add_row().cells
        _shade(cells[0], HEX_BLUE)
        _cell_text(cells[0], k, bold=True, color=WHITE, size=10)
        _shade(cells[1], HEX_TINT_10)
        _cell_text(cells[1], v, size=10)
        cells[0].width, cells[1].width = Cm(5), Cm(12)

    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # ---------------- Document control ----------------
    doc.add_heading("Document control", level=1)
    _table(doc, ["Revision", "Date", "Description", "Prepared by", "Reviewed by"],
           [2, 3, 6, 3, 3],
           [["A", issued, "Issued for information", project.get("prepared_by") or "", ""]])
    doc.add_paragraph()

    # ---------------- 1 Introduction ----------------
    doc.add_heading("1. Introduction", level=1)
    doc.add_paragraph(
        f"This report records the changes between the superseded and revised issues of the "
        f"{(project.get('discipline') or '').lower() + ' ' if project.get('discipline') else ''}"
        f"drawing pack{' prepared by ' + project['consultant'] if project.get('consultant') else ''}"
        f"{' for ' + project['project_name'] if project.get('project_name') else ''}. "
        "It identifies each change sheet by sheet, quotes previous and revised values, and "
        "flags changes that may affect cost, programme or coordination.")
    doc.add_heading("Method", level=2)
    method = [
        "Split both packs into individual sheets and matched them by drawing number from the title block.",
        "Overlaid each superseded sheet on its revised sheet and mapped every change in linework.",
        "Extracted the exact text differences (dimensions, levels, notes and tags) from the PDF text layer.",
    ]
    if ai_used:
        method.append("Reviewed each superseded sheet in detail, then compared it with the revised sheet, "
                      "the change overlay and high-resolution crops of each changed region, using AI-assisted review.")
    method.append("Recorded each change with its location, category, significance and potential impact.")
    for i, m in enumerate(method):
        para = doc.add_paragraph(m, style="List Number")
    doc.add_heading("How to read the overlays", level=2)
    legend = doc.add_paragraph()
    for text, color in (("Red", RGBColor(220, 30, 45)), (" linework was removed, ", None),
                        ("blue", ADCO_BLUE), (" linework was added, and grey is unchanged. "
                                              "Numbered boxes (R1, R2 and so on) mark change regions, "
                                              "and each region is shown superseded (left) beside revised (right).", None)):
        run = legend.add_run(text)
        if color is not None:
            run.font.color.rgb = color
            run.bold = True

    # ---------------- 2 Executive summary ----------------
    doc.add_heading("2. Executive summary", level=1)
    if summary.get("executive_summary"):
        for para in summary["executive_summary"].split("\n"):
            if para.strip():
                doc.add_paragraph(para.strip())
    else:
        doc.add_paragraph(
            f"{counts['Revised']} of {counts['compared']} sheets changed, with "
            f"{counts['changes']} individual changes identified ({counts['high']} high significance). "
            f"{counts['New']} sheet(s) are new and {counts['Withdrawn']} sheet(s) were withdrawn.")
    if summary.get("key_risks"):
        doc.add_heading("Key risks", level=2)
        for k in summary["key_risks"]:
            doc.add_paragraph(k, style="List Bullet")
    if summary.get("recommended_actions"):
        doc.add_heading("Recommended actions", level=2)
        for k in summary["recommended_actions"]:
            doc.add_paragraph(k, style="List Bullet")

    # ---------------- 3 Register ----------------
    landscape = _new_section(doc, True, project, REPORT_TITLE)
    usable = _usable_width(landscape) / 360000  # EMU -> cm
    doc.add_heading("3. Drawing register comparison", level=1)
    reg_rows = []
    for res in sorted(results, key=lambda r: (STATUS_ORDER.get(r["status"], 9), r.get("drawing_no") or "")):
        review = res.get("review") or {}
        reg_rows.append([
            res.get("drawing_no") or "(not read)", res.get("title") or "",
            res.get("old_rev") or "-", res.get("new_rev") or "-", res["status"],
            str(len(review.get("changes", []))) if res["status"] == "Revised" else "-",
            review.get("overall_significance") or ("-" if res["status"] != "New" else review.get("significance", "-")),
        ])
    _table(doc, ["Drawing no.", "Title", "Superseded rev", "Revised rev", "Status", "Changes", "Significance"],
           _scaled_widths([3.2, 9, 2.4, 2.4, 2.4, 1.8, 2.6], usable), reg_rows, sig_col=6)

    # ---------------- 4 Detailed changes ----------------
    doc.add_heading("4. Detailed changes by drawing", level=1)
    revised = [r for r in results if r["status"] == "Revised"]
    if not revised:
        doc.add_paragraph("No revised sheets contained changes.")
    for n, res in enumerate(revised, start=1):
        _drawing_section(doc, res, n, usable)

    new_sheets = [r for r in results if r["status"] == "New"]
    withdrawn = [r for r in results if r["status"] == "Withdrawn"]
    errors = [r for r in results if r["status"] == "Error"]

    # ---------------- 5 New and withdrawn ----------------
    doc.add_heading("5. New and withdrawn sheets", level=1)
    if not new_sheets and not withdrawn:
        doc.add_paragraph("No sheets were added to or withdrawn from the pack.")
    for res in new_sheets:
        doc.add_heading(f"New: {res.get('drawing_no') or '(number not read)'} {res.get('title') or ''}".strip(), level=2)
        review = res.get("review") or {}
        doc.add_paragraph(review.get("description") or "New sheet in the revised pack. Review in full.")
        if res.get("thumb"):
            _picture(doc, res["thumb"], min(usable, 22), 13)
    if withdrawn:
        doc.add_heading("Withdrawn sheets", level=2)
        _table(doc, ["Drawing no.", "Title", "Last revision"], _scaled_widths([4, 14, 3], usable),
               [[r.get("drawing_no") or "(not read)", r.get("title") or "", r.get("old_rev") or ""]
                for r in withdrawn])

    # ---------------- 6 Clarifications ----------------
    doc.add_heading("6. Items for clarification", level=1)
    clar_rows = []
    for res in results:
        review = res.get("review") or {}
        for q in review.get("clarifications", []) or []:
            clar_rows.append([f"Q{len(clar_rows) + 1:02d}", res.get("drawing_no") or "", q, ""])
    if clar_rows:
        doc.add_paragraph("Raise these with the consultant as Requests for Information (RFIs) where required.")
        _table(doc, ["Ref", "Drawing no.", "Query", "Response / RFI no."],
               _scaled_widths([1.4, 3, 15, 4], usable), clar_rows)
    else:
        doc.add_paragraph("No items for clarification were identified.")

    if errors:
        doc.add_heading("Sheets not fully reviewed", level=2)
        _table(doc, ["Drawing no.", "Issue"], _scaled_widths([4, 18], usable),
               [[r.get("drawing_no") or "", r.get("error") or ""] for r in errors])

    # ---------------- Limitations ----------------
    doc.add_heading("7. Limitations", level=1)
    lims = [
        "This report supports, and does not replace, review of the revised drawings by the project team.",
        "Sheets are matched by drawing number read from the title block; check the register for any mismatch.",
        "Exact text values come from the PDF text layer. Scanned sheets rely on image comparison only.",
        "Changes to colour, line weight or hatching alone may not be detected.",
    ]
    if ai_used:
        lims.append("Change descriptions are AI-assisted. Verify high significance changes against the drawings before acting on them.")
    else:
        lims.append("AI review was not enabled for this report, so change descriptions are generated from text and linework differences only.")
    for l in lims:
        doc.add_paragraph(l, style="List Bullet")

    doc.save(out_docx)
    return out_docx


def _drawing_section(doc, res: dict, n: int, usable_cm: float):
    review = res.get("review") or {}
    dn = res.get("drawing_no") or "(number not read)"
    doc.add_heading(f"4.{n} {dn} {res.get('title') or ''}".strip(), level=2)
    meta = doc.add_paragraph()
    r = meta.add_run(f"Revision {res.get('old_rev') or '?'} superseded by revision {res.get('new_rev') or '?'}")
    r.bold = True
    r.font.color.rgb = CHARCOAL
    if review.get("overall_significance"):
        meta.add_run(f"   |   Overall significance: {review['overall_significance']}")
    if review.get("revision_note"):
        doc.add_paragraph(f"Consultant revision note: {review['revision_note']}")
    if review.get("summary"):
        doc.add_paragraph(review["summary"])
    if review.get("superseded_review"):
        doc.add_heading("Superseded sheet review", level=3)
        doc.add_paragraph(review["superseded_review"])

    changes = review.get("changes", [])
    doc.add_heading("Change schedule", level=3)
    if changes:
        rows = []
        for i, c in enumerate(changes, start=1):
            rows.append([
                f"{dn}/{i:02d}", c.get("location", ""), c.get("category", ""), c.get("change_type", ""),
                c.get("description", ""), c.get("previous", "") or "-", c.get("revised", "") or "-",
                c.get("clouded", ""), ", ".join(c.get("impacts", [])) or "-", c.get("significance", ""),
            ])
        _table(doc, ["Ref", "Location", "Category", "Type", "Description", "Previous", "Revised",
                     "Clouded", "Impact", "Significance"],
               _scaled_widths([2.2, 3, 2.2, 1.6, 6.4, 2.6, 2.6, 1.5, 2.2, 2], usable_cm), rows,
               font_size=7.5, sig_col=9)
    else:
        doc.add_paragraph("No changes identified on this sheet.")

    if res.get("overlay_small"):
        doc.add_heading("Change overlay", level=3)
        _picture(doc, res["overlay_small"], min(usable_cm, 24), 13.5)

    crops = res.get("crops") or {}
    if crops:
        doc.add_heading("Changed regions", level=3)
        for rid, path in crops.items():
            refs = [f"{dn}/{i:02d}" for i, c in enumerate(changes, start=1) if c.get("region") == rid]
            cap = doc.add_paragraph()
            run = cap.add_run(f"Region {rid}" + (f"  (changes {', '.join(refs)})" if refs else ""))
            run.bold = True
            run.font.color.rgb = ADCO_BLUE
            cap.paragraph_format.keep_with_next = True
            _picture(doc, path, min(usable_cm, 24), 7.6)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def _counts(results: list[dict]) -> dict:
    c = {"Revised": 0, "Unchanged": 0, "New": 0, "Withdrawn": 0, "Error": 0, "changes": 0, "high": 0}
    for r in results:
        c[r["status"]] = c.get(r["status"], 0) + 1
        for ch in (r.get("review") or {}).get("changes", []) or []:
            c["changes"] += 1
            if ch.get("significance") == "High":
                c["high"] += 1
    c["compared"] = len(results)
    return c


def to_pdf(docx_path: str) -> str | None:
    """Convert with LibreOffice if it is installed; returns the PDF path or None."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    out_dir = os.path.dirname(docx_path)
    try:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
                       check=True, timeout=300, capture_output=True)
    except (subprocess.SubprocessError, OSError):
        return None
    pdf = os.path.splitext(docx_path)[0] + ".pdf"
    return pdf if os.path.exists(pdf) else None
