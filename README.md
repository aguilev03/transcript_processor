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

3. For the Excel export, put the blank template `BSN_Articulation_Template.xlsx` in this folder.
   If it's somewhere else, the program asks you to locate it the first time and remembers where it is.

## Use it
Double-click **`Transcript Tool.bat`** in this folder. A window opens. No commands or options to remember.
Tip: right-click the .bat file, choose *Send to > Desktop (create shortcut)*, and you can start it from the desktop.
You can also drag PDF files onto the .bat file (or the shortcut) to open the window with them already listed.

1. **Add PDFs...** opens a file picker. Press it as many times as you like, from any folder.
   Ctrl+click picks several files at once. **Add folder...** adds every PDF in a folder and its subfolders.
   **Click a PDF in the list to preview it** on the right. Use < Page / Page > to look through it.
   Remove anything you don't want with **Remove selected** or the **Delete** key. The next file is then selected
   automatically, so you can go through the list quickly.
   - PDFs whose text says **"unofficial"** are labelled **UNOFFICIAL?** in red. **Remove UNOFFICIAL (n)** removes
     all of them at once. Always check with the preview: a transcript can mention the word without being unofficial.
   - **Unofficial processing:** tick **Unofficial processing (skip the UNOFFICIAL check)** when you're working
     with unofficial transcripts on purpose. The red labels and the Remove UNOFFICIAL button go away, and the window title
     says UNOFFICIAL PROCESSING. The setting is remembered next time; untick it to switch the check back on.
   - **[scanned]** (yellow) means the PDF is a picture with no text. It can only be checked by eye, and it needs OCR to be read.
2. Choose an output option:
   - **Combine ALL listed PDFs into one CSV**: one student who has several transcripts (e.g. NVC + St. Mary's).
   - **One CSV per folder**: many students at once, if each student has their own folder
     (e.g. `Articulations\Olivares, Rachel\`). Each folder gets `<folder name> - courses.csv`.
   - **One CSV per PDF**.
3. Click **Convert and preview**. The box at the bottom says how many courses it found in each PDF.
   Nothing is saved yet: a preview window opens.

### Preview window
This shows exactly what will go in the CSV. Check it and fix it here, then use the buttons at the bottom:
- **Save CSV**: saves the CSV.
- **Create Excel**: fills the BSN articulation template (see below).
- **Save CSV + Create Excel**: does both. The Excel file goes next to the CSV with the same name.

- **Left:** the courses as they will appear in the CSV. Rows highlighted **yellow** are missing information
  (term, school, hours, grade, …).
- **Right:** the transcript page. Click any row and the line it came from is **highlighted in red**.
- **Editing:** double-click a cell (or press Enter/F2) to type. Tab moves to the next cell, Esc cancels.
- **School for a whole PDF:** type a School in one row, and every other row from the same PDF that had the
  same old value (blank or wrong) changes too. The status bar says how many rows changed.
- **Right-click a cell** and choose *Copy … to all other rows from <file>.pdf* to copy that cell's value
  (e.g. a Term or Grade) to every row from the same PDF.
- **Re-read a PDF as 2 columns (or with OCR)** without starting over: click **Re-read a PDF ▾** and pick the
  PDF (the one on screen is listed first), or right-click any row from that PDF. Choose
  *as 2 columns (side-by-side pages)*, *as 1 column*, *with OCR* or *with OCR, 2 columns*.
  Only that PDF's rows are replaced. Rows from other PDFs, and your edits to them, are kept.
  A School you typed for that PDF is kept too. Use this when courses look merged together, e.g. a title that contains a
  second course code.
- **Duplicates (red rows):** the same course in the same term listed twice, e.g. the same transcript added twice
  ("…SAC.pdf" and "…SAC_1.pdf"). The Issue column says which row it duplicates ("Duplicate of #5").
  Click **Remove duplicates** to delete every red row and keep the first copy. You can also right-click a red row and choose
  *Delete this duplicate row* or *Not a duplicate - keep both*. If red rows are still there when you save, you're asked
  whether to remove them.
- **T grades (grey rows):** a grade with a T in front (TA, TB+, …) is transfer credit. If the same course is also
  listed without the T (same course number, or same title and hours), the T row is greyed out, marked
  "Ignored (T) - see #N", and left out of the CSV and Excel. Right-click it and choose *Keep this T-grade row anyway* to keep it.
  A T-grade course with no matching course is kept, with "Transfer grade TB" in Comments.
- **Next missing info** jumps to the next yellow row and opens the empty cell for typing.
- **Add row** / **Delete row(s)** / **Re-sort** (sorts by grade, then term).
- With one CSV per folder or per PDF, each CSV gets its own tab. The buttons work on the tab you're looking at,
  and **Save ALL CSVs** saves every tab.
- **UIW Requirement** column: the program suggests which UIW BSN requirement each course fills.
  Double-click the cell to pick a different one from the list, or "(none)".
  A 4-hour A&P or Microbiology course can fill both the lecture and lab rows ("... + Lab (4 hr lecture/lab)").
  If a requirement was attempted more than once, the latest attempt is used and the other attempt is
  noted in Comments (e.g. "Also taken: MATH 1342 (W, Fall 2024)").
- **GPA Sheet** column: which GPA sheet of the Excel file the course counts on:
  **Science GPA** (courses filling a science prerequisite row), **GPA** (every other graded course) or
  **Not counted** (W, IN PROGRESS, P, …). Double-click it to change.
  The status bar shows how many of the 14 UIW requirements are filled.
- **Auto-match requirements** re-suggests both columns for every course.
- **Create Excel** fills a copy of the BSN articulation template (the blank template is never changed):
  - *UIW BSN Requirement Review* sheet: the course, term, school, hours, grade and comments for each requirement row.
  - *Science GPA* and *GPA* sheets: one row per course, with its hours under its grade column. Hover over
    a number to see which course it is. Earlier attempts of science courses go in "2nd Grade?".
  - Excel recalculates Overall GPA and Prerequisite Science GPA when you open the file.
- PDF panel: Zoom -/+, Fit width, Ctrl + mouse wheel to zoom, < Page / Page > to browse,
  **Open PDF** to open it in your normal PDF reader. Drag the divider to resize the two sides.

## Batch mode (optional, advanced)
You never need this. It's for converting without the window:
```
py .\transcript_to_csv.py "NWV Transcript.pdf" "StMU Transcript.pdf" -o "Olivares, Rachel.csv"
py .\transcript_to_csv.py "C:\...\Articulations" -r --group folder
py .\transcript_to_csv.py "NWV Transcript.pdf" -o "Olivares, Rachel.csv" --excel   (also fills the Excel template)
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
