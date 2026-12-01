# Exam Score Sheets: web app and Chrome extension

The same tool as `Generar hojas Word` and `Leer escaneos`, but in the browser. No Python is needed.
It runs on your computer only: the Excel and the key are never uploaded.

What it does:

1. It reads the score-sheet Excel (Setup tab, and the Key tab if it is filled).
2. It can import `versions-key.csv` into the Key tab and save the Excel.
3. It makes one Word file per version, one PDF with all score sheets, and the scan sheets PDF.
4. It reads the scans (bubble sheets, page 1 of exams with the answer grid, or the Word/PDF score sheets: student ID and version only) into the Grading tab.

The files and the results are the same as the Python tool's, so you can mix the two.

## Three ways to use it

**A. Open the page.** Double-click `index.html`. Chrome or Edge works best.
Other browsers work too, but they download a ZIP instead of writing to a folder.

**B. Chrome extension.**
1. Open `chrome://extensions` and turn on **Developer mode** (top right).
2. Click **Load unpacked** and choose this `web-app` folder.
3. Pin **Exam Score Sheets** to the toolbar. Click it to open the app in a tab.

**C. Online.** Put this folder on any static host (for example GitHub Pages). Share the link.
The files still stay on each user's computer.

## Try it

The `examples/` folder has `example-exam.xlsx` (3 versions, key filled in), `example-key.csv` and
`example-scans.pdf` (4 filled answer sheets). Choose the Excel in step 1 and the PDF in step 4.

## Steps in the app

1. **Choose the Excel.** The app shows the exam, the sections and the versions, so you can check them.
2. **Import the key** (optional). Choose `versions-key.csv`, then click **Save the Excel**.
   In Chrome or Edge this overwrites the file you chose; close it in Excel first.
   Other browsers download the new Excel, and you replace your copy with it.
3. **Make the sheets.** In Chrome or Edge you choose a folder, and the files go into a subfolder
   named after the Excel (like `output/<excel name>/`). Other browsers download one ZIP.

4. **Read the scans.** Choose the scanned PDFs or photos (several files at once is fine).
   The table shows each page: green = read cleanly, orange = check it. Below it are pictures of the
   pages to check (green circle = read as marked, orange = look at it).
   Then click **Write to the Excel** (Chrome or Edge write the file you chose; close it in Excel first).
   - `scan-report.csv`: one line per page, as in the Python tool.
   - `Check images (ZIP)`: the pictures of the pages to check.
   - `names.pdf`: for exam-grid pages, the name and ID row of each exam with its Grading row,
     so you can type the student IDs. Download it after writing, so the rows are filled in.

   Scan at 200–300 dpi, greyscale or black and white. Notes on the cells say what to check,
   like with `Leer escaneos`. One small difference: the notes use the question names from the Key tab
   (for example `A2`), not the question numbers.

## Files

| Path | What it is |
|---|---|
| `index.html`, `app.js`, `app.css` | The page |
| `core/xlsx.js` | Reads and edits the .xlsx in place (keeps styles and formulas) |
| `core/setup.js` | Setup and Key rules (same as `make_score_sheets.py` and `import_key.py`) |
| `core/logo.js` | IE School of Science & Technology logo (PNG as base64; same as `../assets/ie-sst-logo.png`) |
| `core/docx.js` | Word score sheets |
| `core/pdf.js` | Score sheets PDF and scan sheets (same geometry as `omr_sheets.py`) |
| `core/omr.js` | Reads one page: corner marks, QR, bubbles, exam grid (port of `read_scans.py` and `exam_grid.py`) |
| `core/grading.js` | Writes the Grading tab and its notes; `scan-report.csv` |
| `core/scanio.js` | PDF and photo pages to images (pdf.js), check pictures, `names.pdf` |
| `lib/` | JSZip 3.10.1, jsPDF 2.5.2, qrcode-generator 1.4.4, pdf.js 3.11.174, jsQR 1.4.0 (local copies, no internet needed) |
| `template/` | Copy of the empty template; `build_template.py` refreshes it |
| `manifest.json`, `background.js`, `icons/` | Chrome extension |

If you change the layout in the Python scripts, change `core/docx.js`, `core/pdf.js` or `core/omr.js` too
(`omr.js` holds a copy of the exam-grid numbers from `exam_grid.py`).
