# Transcript PDF → CSV (offline)

Reads transcript PDFs on your own computer and writes a CSV with these columns:
`Dept, Course Number & Course Name, Semester/Year, School, Credit Hours, Grade, Comments`.
Nothing is uploaded anywhere. It does not use AI or the internet.

## One-time setup
1. Install Python 3 from python.org. On Windows, tick **"Add Python to PATH"** during the install.
2. Open a terminal (Command Prompt) and run:
   ```
   pip install -r requirements.txt
   ```

## Use it
- **Easiest:** double-click `transcript_to_csv.py`, or run `python transcript_to_csv.py`.
  Pick all of ONE student's transcript PDFs, then choose where to save the CSV.
- **Command line:**
  ```
  python transcript_to_csv.py nvc.pdf stmu.pdf -o jane_doe.csv
  python transcript_to_csv.py "C:\Transcripts\Jane Doe" -o jane_doe.csv
  python transcript_to_csv.py C:\Transcripts\*.pdf --separate      (one CSV per PDF)
  ```

Rows are sorted by grade (A, A-, B, …, IN PROGRESS, W), then by term.

## If something comes out wrong
- `python transcript_to_csv.py file.pdf --dump-text` prints the text the program reads from the PDF.
  Compare it with the CSV to see which line it missed.
- Transcript printed in two side-by-side columns? Add `--columns 2`.
- Wrong or blank school? Add `--school "St. Mary's University"`.
- Department codes: edit `DEPT_MAP` at the top of the script (for example `"PL": "PHIL"`).
- School abbreviations: edit `SCHOOL_ALIASES`.
- "No courses found" usually means the PDF is a scanned image with no text in it. Scanned PDFs
  need OCR first. Most PDF readers, such as Adobe Acrobat ("Recognize Text"), can do this on your computer.
