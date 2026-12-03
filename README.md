# Transcript PDF → CSV (offline)

Reads transcript PDFs on your own computer and writes a CSV with these columns:
`Dept, Course Number & Course Name, Semester/Year, School, Credit Hours, Grade, Comments`.
Nothing is uploaded anywhere. It does not use AI or the internet.

## One-time setup
1. Install Python 3 from python.org. On Windows, tick **"Add Python to PATH"** during the install.
2. In PowerShell, in this folder, run:
   ```
   py -m pip install -r requirements.txt
   ```

## Use it (window)
Run `py .\transcript_to_csv.py` with no file names. A window opens:

1. **Add PDFs...** opens a file picker. Press it as many times as you like, from any folder.
   Ctrl+click picks several files at once. **Add folder...** adds every PDF in a folder and its subfolders.
2. Choose an output option:
   - **Combine ALL listed PDFs into one CSV**: one student who has several transcripts (e.g. NVC + St. Mary's).
   - **One CSV per folder**: many students at once, if each student has their own folder
     (e.g. `Articulations\Olivares, Rachel\`). Each folder gets `<folder name> - courses.csv`.
   - **One CSV per PDF**.
3. Click **Convert**. The box at the bottom says how many courses it found in each PDF.

## Use it (command line)
```
py .\transcript_to_csv.py "NWV Transcript.pdf" "StMU Transcript.pdf" -o "Olivares, Rachel.csv"
py .\transcript_to_csv.py "C:\...\Articulations" -r --group folder
```
Rows are sorted by grade (A, A-, B, …, IN PROGRESS, W), then by term.

## Scanned PDFs (OCR)
Some transcripts are just pictures of paper, with no text inside. To read those, install OCR once.
It also runs on your computer only:
1. Install Tesseract for Windows: https://github.com/UB-Mannheim/tesseract/wiki (use the default install folder).
2. In PowerShell, run `py -m pip install pytesseract`.

After that, the program uses OCR automatically when a PDF has no readable text.
The window says "OCR available" in the bottom-right corner once it's installed.
Always double-check OCR results against the PDF.

## If something comes out wrong
- In the window, select the PDF and click **Save extracted text**. It saves (and opens) a .txt file
  with exactly what the program reads from the PDF. From the command line, use `--dump-text`.
  - **The text file says "no text found"**: the PDF is scanned. See *Scanned PDFs* above.
  - **Text is there, but no courses were found**: the layout is new. Describe the shape of a course
    line, using made-up data, so the parser can be adjusted. Don't share the real file.
- Transcript printed in two side-by-side columns? Tick **2-column pages** (`--columns 2`).
- Wrong or blank school? Type it in **School override** (`--school "..."`). Putting a short name such as
  NWV, NVC, SAC or STMU in the PDF file name also works. Add more names in `SCHOOL_ALIASES`.
- Department codes: edit `DEPT_MAP` at the top of the script (for example `"PL": "PHIL"`).
- "Cannot write ... is it open in Excel?": close the CSV in Excel and convert again.
