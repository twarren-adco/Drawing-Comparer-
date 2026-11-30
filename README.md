# ADCO Drawing Comparer

A web app that compares a superseded drawing pack with a consultant's revised pack and issues an ADCO-branded report (Word and PDF) that records every change.

## What it does

1. **Upload**: drop in the superseded pack and the revised pack. Each pack can be one combined PDF or one PDF per sheet.
2. **Match sheets**: the app splits the packs into sheets, reads the drawing number, revision and title from each title block, and pairs the sheets. You check the pairs on screen and correct any that are wrong.
3. **Compare**: for each pair the app:
   - overlays the sheets (with automatic alignment) and maps every change in linework, red for removed and blue for added
   - groups the changes into numbered regions and renders high-resolution superseded and revised crops of each region
   - extracts the exact text differences (dimensions, levels, notes, tags, revision table) from the PDF text layer, including text that has moved
   - sends the superseded sheet, the revised sheet, the overlay, the region crops and the text differences to Claude, which reviews the superseded sheet in detail and then describes each change: location, category, previous and revised values, whether the change is clouded, significance, and its likely impact on cost, programme or coordination
4. **Report**: produces a landscape ADCO report that opens at the drawing register comparison, followed by a change schedule and images for each drawing, new and withdrawn sheets, items for clarification (draft RFI wording) and limitations. The executive summary is shown in the web app.

New sheets are described and withdrawn sheets are listed. Sheets with no differences are recorded as unchanged.

## Browser version (claude.ai artifact)

`artifact/` holds a version of the comparer that runs entirely in the browser as a claude.ai artifact, with no server or API key. It uses the viewer's claude.ai account for the Claude review and saves the Word report to their computer.

Edit `artifact/drawing-comparer.src.html`, then run `python3 artifact/build.py` to embed the ADCO logos and produce `artifact/adco-drawing-comparer.html`, which is the page that gets published. `artifact/drawing-comparer.html` is the earlier published version, kept unchanged. Comparisons are saved in the browser (IndexedDB), so reloading or updating the page offers to reopen the last one.

## Run the server version

```bash
pip install -r requirements.txt
```

```bash
export ANTHROPIC_API_KEY=your-key
```

```bash
./run.sh
```

Then open http://localhost:8000.

Without an API key the app still runs. It compares text and linework only, and the report says so.

To try it with sample packs that have known changes:

```bash
python3 tests/make_sample_packs.py samples
```

## Settings

| Variable | Default | Purpose |
|---|---|---|
| `ANTHROPIC_API_KEY` | none | Turns on the AI review |
| `DRAWING_COMPARER_MODEL` | `claude-opus-5-5` | Claude model used for the review |
| `DRAWING_COMPARER_EFFORT` | `high` | Review depth per sheet (`medium`, `high`, `xhigh`, `max`) |
| `DRAWING_COMPARER_WORKERS` | `4` | Sheets reviewed in parallel |
| `DRAWING_COMPARER_MAX_MB` | `500` | Upload limit for both packs combined |
| `DRAWING_COMPARER_DATA` | `data/jobs` | Where uploads, images and reports are stored |
| `ADCO_REPORT_TEMPLATE` | none | Path to an ADCO Word template (.docx); the report keeps its styles, headers and footers |

PDF export uses LibreOffice (`soffice`) if it is installed. Otherwise the report is Word only.

## Project layout

```
app/main.py        Web server, job pipeline and API
app/pdf_tools.py   Sheet splitting, title block reading, alignment, change regions, text differences
app/analyser.py    Claude review (structured output) and the rules-based fallback
app/report.py      ADCO report builder (python-docx) and PDF conversion
app/static/        Front end (HTML, CSS, JavaScript) and ADCO logos
tests/             Sample pack generator
```

## Data handling

Under the ADCO AI Acceptable Use Policy, Claude is approved for Public and Internal Use Only information. Do not upload drawings classified as Confidential. Check the Approved AI Tools Register if you are unsure.

Uploaded packs and generated reports are stored on the server under `DRAWING_COMPARER_DATA`. Delete job folders when they are no longer needed.

## Limitations

- The report supports, and does not replace, the project team's review of the revised drawings.
- Exact values come from the PDF text layer. Scanned sheets rely on image comparison and AI reading only.
- Changes to colour, line weight or hatching alone may not be detected.
- Verify high significance changes against the drawings before acting on them.
