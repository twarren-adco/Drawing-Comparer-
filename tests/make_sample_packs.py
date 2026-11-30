"""Generate two small sample drawing packs for testing the comparer.

    python tests/make_sample_packs.py samples/

Writes superseded.pdf (rev C) and revised.pdf (rev D) with known changes:
  A-101: room dimension 3600 -> 3900, wall moved, door added, note edited (clouded)
  A-102: unchanged apart from the revision in the title block
  A-201: renumbered to A-250 in the revised pack (title unchanged, one note added)
  A-301: new sheet (only in the revised pack)
  E-101: power layout, GPO added and circuit note changed (separate electrical PDFs)
  E-102: withdrawn (only in the superseded electrical pack)
"""

import os
import sys

from reportlab.lib.pagesizes import A3, landscape
from reportlab.pdfgen import canvas

W, H = landscape(A3)


def title_block(c, dwg, rev, title, revs, consultant="SAMPLE ARCHITECTS"):
    x0, y0 = W - 190 * 2.83 / 2, 15
    c.setLineWidth(1)
    c.rect(15, 15, W - 30, H - 30)
    c.rect(x0, y0, W - 15 - x0, 120)
    c.setFont("Helvetica", 7)
    c.drawString(x0 + 6, y0 + 108, "PROJECT")
    c.setFont("Helvetica-Bold", 10)
    c.drawString(x0 + 6, y0 + 96, "SAMPLE PROJECT - BUILDING 1")
    c.setFont("Helvetica", 6)
    c.drawString(x0 + 180, y0 + 108, consultant)
    c.setFont("Helvetica", 7)
    c.drawString(x0 + 6, y0 + 80, "DRAWING TITLE")
    c.setFont("Helvetica-Bold", 12)
    c.drawString(x0 + 6, y0 + 66, title)
    c.setFont("Helvetica", 7)
    c.drawString(x0 + 6, y0 + 40, "DRAWING NO.")
    c.drawString(x0 + 180, y0 + 40, "REV")
    c.setFont("Helvetica-Bold", 18)
    c.drawString(x0 + 6, y0 + 20, dwg)
    c.drawString(x0 + 180, y0 + 20, rev)
    # Revision table above the title block, boxed as on real sheets.
    c.rect(x0, y0 + 120, W - 15 - x0, 12 * (len(revs) + 1) + 14)
    ty = y0 + 130
    c.setFont("Helvetica", 7)
    for i, (r, d, desc) in enumerate(revs):
        c.drawString(x0 + 6, ty + 12 * i, r)
        c.drawString(x0 + 30, ty + 12 * i, d)
        c.drawString(x0 + 90, ty + 12 * i, desc)
    c.drawString(x0 + 6, ty + 12 * len(revs), "REV   DATE         DESCRIPTION")


def plan(c, revised: bool):
    c.setLineWidth(3)
    # External walls
    c.rect(80, 200, 600, 360)
    # Internal wall - moves 300 mm (scaled) in the revision
    x = 300 if not revised else 330
    c.line(x, 200, x, 560)
    c.line(80, 400, x, 400)
    c.setLineWidth(0.6)
    # Dimension string
    c.line(80, 590, x, 590)
    c.line(80, 585, 80, 595)
    c.line(x, 585, x, 595)
    c.setFont("Helvetica", 9)
    c.drawCentredString((80 + x) / 2, 595, "3900" if revised else "3600")
    c.drawCentredString((x + 680) / 2, 595, "6800" if revised else "7100")
    c.line(x, 590, 680, 590)
    c.line(680, 585, 680, 595)
    # Room names
    c.setFont("Helvetica-Bold", 9)
    c.drawCentredString((80 + x) / 2, 480, "OFFICE 01")
    c.drawCentredString((80 + x) / 2, 300, "STORE")
    c.drawCentredString((x + 680) / 2, 380, "OPEN PLAN")
    c.setFont("Helvetica", 8)
    c.drawCentredString((x + 680) / 2, 366, "FFL 12.450")
    # Door added in revision
    if revised:
        c.setLineWidth(1)
        c.line(x, 250, x + 40, 290)
        c.arc(x - 40, 210, x + 40, 290, 0, 45)
        c.setFont("Helvetica", 7)
        c.drawString(x + 8, 236, "D07")
    # Notes
    c.setFont("Helvetica-Bold", 8)
    c.drawString(760, 560, "NOTES")
    c.setFont("Helvetica", 7)
    c.drawString(760, 546, "1. ALL DIMENSIONS IN MILLIMETRES.")
    c.drawString(760, 534, "2. DO NOT SCALE FROM DRAWINGS.")
    c.drawString(760, 522, "3. PLASTERBOARD TO BE 13mm FIRE RATED."
                 if revised else "3. PLASTERBOARD TO BE 10mm STANDARD.")
    if revised:  # revision cloud around the note
        c.setLineWidth(0.8)
        c.setStrokeColorRGB(0.8, 0, 0)
        for i in range(12):
            c.circle(758 + i * 16, 518, 8, stroke=1, fill=0)
            c.circle(758 + i * 16, 532, 8, stroke=1, fill=0)
        c.setStrokeColorRGB(0, 0, 0)


def elevation(c):
    c.setLineWidth(2)
    c.rect(100, 220, 650, 280)
    for i in range(6):
        c.rect(130 + i * 100, 300, 60, 120)
    c.setFont("Helvetica", 8)
    c.drawString(760, 500, "RL 24.300 ROOF")
    c.drawString(760, 220, "RL 12.450 GROUND")


def make(path, revised):
    c = canvas.Canvas(path, pagesize=(W, H))
    revs = [("A", "01.07.26", "PRELIMINARY"), ("B", "15.08.26", "TENDER"), ("C", "01.10.26", "FOR COORDINATION")]
    if revised:
        revs.append(("D", "20.11.26", "FOR CONSTRUCTION"))
    rev = "D" if revised else "C"

    plan(c, revised)
    title_block(c, "A-101", rev, "GROUND FLOOR PLAN", revs)
    c.showPage()

    elevation(c)
    title_block(c, "A-102", rev, "NORTH ELEVATION", revs)
    c.showPage()

    c.setLineWidth(2)
    c.circle(400, 400, 120)
    c.setFont("Helvetica", 8)
    c.drawString(560, 400, "SLAB 200 THK")
    if revised:
        c.drawString(560, 386, "WATERPROOF MEMBRANE TO SLAB EDGE")
        title_block(c, "A-250", "D", "SECTION A-A", revs)
    else:
        title_block(c, "A-201", rev, "SECTION A-A", revs)
    c.showPage()

    if revised:
        c.setLineWidth(2)
        c.rect(150, 250, 300, 200)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(160, 460, "TYPICAL WALL DETAIL")
        title_block(c, "A-301", "A", "WALL DETAILS", [("A", "20.11.26", "FOR CONSTRUCTION")])
        c.showPage()
    c.save()


def electrical(path, revised):
    c = canvas.Canvas(path, pagesize=(W, H))
    revs = [("A", "15.08.26", "TENDER"), ("B", "01.10.26", "FOR COORDINATION")]
    if revised:
        revs.append(("C", "20.11.26", "FOR CONSTRUCTION"))
    rev = "C" if revised else "B"
    eng = "SAMPLE ELECTRICAL ENGINEERS"
    c.setLineWidth(1)
    c.rect(80, 200, 600, 360)
    gpos = [(120, 520), (260, 520), (400, 520)] + ([(540, 520)] if revised else [])
    c.setFont("Helvetica", 7)
    for x, y in gpos:
        c.circle(x, y, 8)
        c.drawString(x - 10, y - 18, "GPO")
    c.drawString(760, 546, "1. ALL GPOs 300mm AFL UNLESS NOTED.")
    c.drawString(760, 534, "2. CIRCUITS FROM DB-G1." if not revised else "2. CIRCUITS FROM DB-G2.")
    title_block(c, "E-101", rev, "GROUND FLOOR POWER LAYOUT", revs, eng)
    c.showPage()
    if not revised:
        c.rect(80, 200, 600, 360)
        for i in range(5):
            c.circle(140 + i * 110, 380, 12)
        title_block(c, "E-102", rev, "LEVEL 1 LIGHTING LAYOUT", revs, eng)
        c.showPage()
    c.save()


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "samples"
    os.makedirs(out, exist_ok=True)
    make(os.path.join(out, "superseded.pdf"), False)
    make(os.path.join(out, "revised.pdf"), True)
    electrical(os.path.join(out, "superseded_electrical.pdf"), False)
    electrical(os.path.join(out, "revised_electrical.pdf"), True)
    print(f"Wrote superseded.pdf, revised.pdf, superseded_electrical.pdf and revised_electrical.pdf to {out}/")
