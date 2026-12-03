#!/usr/bin/env python3
"""
transcript_to_csv.py - Turn transcript PDFs into a course CSV.

Runs 100% locally. No internet, no AI service; nothing leaves your computer.

Usage
-----
  python transcript_to_csv.py                      # opens file pickers (no typing needed)
  python transcript_to_csv.py a.pdf b.pdf -o out.csv
  python transcript_to_csv.py C:\\Transcripts\\Jane -o jane.csv   # every PDF in a folder
  python transcript_to_csv.py a.pdf --dump-text    # show the raw text the program sees
  python transcript_to_csv.py a.pdf --columns 2    # transcripts printed in 2 side-by-side columns

All PDFs given in one run are combined into ONE csv (e.g. a student's community
college transcript + university transcript). Use --separate for one CSV per PDF.

Requires:  pip install pdfplumber
"""

import argparse
import csv
import re
import sys
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    sys.exit("Missing library. Install it with:\n    pip install pdfplumber")

# ---------------------------------------------------------------------------
# SETTINGS YOU CAN EDIT
# ---------------------------------------------------------------------------

# Course prefix on transcript -> value for the "Dept" column.
# Prefixes not listed here are used as-is (e.g. BIOL -> BIOL).
DEPT_MAP = {
    "AR": "ART", "ARTS": "ART",
    "BL": "BIOL", "BIO": "BIOL",
    "CH": "CHEM",
    "MT": "MATH", "MA": "MATH", "MTH": "MATH",
    "PL": "PHIL",
    "PS": "PSYC", "PSY": "PSYC",
    "TH": "THEO",
    "EN": "ENGL", "ENG": "ENGL",
    "HS": "HIST", "HI": "HIST",
    "PO": "GOVT", "POLS": "GOVT",
    "SO": "SOCI", "SOC": "SOCI",
    "CS": "COSC", "CSCI": "COSC",
    "SP": "SPAN", "SPN": "SPAN",
    "CM": "COMM", "SPCH": "COMM",
    "EC": "ECON", "ECO": "ECON",
}

# Optional: short names / abbreviations seen on transcripts -> full school name.
SCHOOL_ALIASES = {
    "NVC": "Northwest Vista College",
    "NORTHWEST VISTA": "Northwest Vista College",
    "STMU": "St. Mary's University",
    "ST MARY'S UNIVERSITY": "St. Mary's University",
    "SAINT MARY'S UNIVERSITY": "St. Mary's University",
}

# Order rows by grade (then by term). Anything not listed sorts at the end.
GRADE_ORDER = ["A+", "A", "A-", "B+", "B", "B-", "C+", "C", "C-", "D+", "D", "D-",
               "F", "P", "CR", "S", "IN PROGRESS", "I", "NC", "U", "NP",
               "W", "WP", "WF", "WX", "Q", "AU"]

# Words that mark a line as a summary/header line, never a course or title wrap.
NOISE_WORDS = re.compile(
    r"\b(GPA|TOTAL|TOTALS|CUMULATIVE|CUM|TERM|EHRS|QPTS|QUALITY|POINTS|ATTEMPTED|EARNED|"
    r"HOURS|STANDING|DEAN|HONOR|PAGE|TRANSCRIPT|STUDENT|BIRTH|DEGREE|MAJOR|MINOR|"
    r"PROGRAM|ADVISOR|ISSUED|OFFICIAL|REGISTRAR|SSN|ID\b|ADDRESS|PROBATION|SUSPENSION|"
    r"COURSE|TITLE|GRADE|CREDIT|CRED|UNITS|SUBJ|INSTITUTION|END OF|CONTINUED)\b", re.I)

# ---------------------------------------------------------------------------
# PARSING
# ---------------------------------------------------------------------------

SEASONS = {"FALL": "Fall", "FA": "Fall", "FL": "Fall",
           "SPRING": "Spring", "SP": "Spring", "SPR": "Spring",
           "SUMMER": "Summer", "SU": "Summer", "SUM": "Summer", "SM": "Summer",
           "SUMMER I": "Summer I", "SUMMER II": "Summer II",
           "WINTER": "Winter", "WI": "Winter", "WIN": "Winter",
           "MAYMESTER": "Maymester", "WINTERMESTER": "Wintermester"}
SEASON_RANK = {"Wintermester": 0, "Winter": 0, "Spring": 1, "Maymester": 2,
               "Summer": 3, "Summer I": 3, "Summer II": 4, "Fall": 5}

_season = r"(Wintermester|Maymester|Fall|Spring|Summer(?:\s+(?:II|I)\b)?|Winter)"
TERM_PATTERNS = [
    # Fall 2023 / Fall Semester 2023 / Fall Term, 2023 / Fall - 2023
    re.compile(_season + r"\s*(?:Semester|Term|Session|Quarter)?\s*[,:\-]?\s*((?:19|20)\d\d)\b", re.I),
    # 2023 Fall / 2023-Fall
    re.compile(r"\b((?:19|20)\d\d)\s*[\-/ ]?\s*" + _season + r"\b", re.I),
    # FA23 / FA 2023 / SP24 / 2023FA
    re.compile(r"\b(FA|FL|SP|SPR|SU|SUM|SM|WI|WIN)\s*'?((?:19|20)?\d\d)\b"),
    re.compile(r"\b((?:19|20)\d\d)(FA|SP|SU|WI)\b"),
]

GRADES = {"A+", "A", "A-", "B+", "B", "B-", "C+", "C", "C-", "D+", "D", "D-", "F",
          "W", "WP", "WF", "WX", "I", "IP", "P", "NP", "CR", "NC", "S", "U", "AU", "Q", "IN"}

# Course code at start of line, e.g. "BIOL 1406", "BL-1411", "ENGL1301.001", "PS 1301L"
COURSE_RE = re.compile(r"^\s*([A-Z]{2,5})\s*[-\s]?\s*(\d{3,5}[A-Z]?)(?:[.\-]\d{1,3})?\b\s*(.*)$")
NUM_RE = re.compile(r"^\d{1,2}(?:\.\d{1,3})?$|^\.\d{1,3}$")
SCHOOL_RE = re.compile(
    r"((?:(?:St\.|Saint|The|[A-Z][A-Za-z.'&\-]+)\s+){0,5}"
    r"(?:University|College|Institute|Academy)"
    r"(?:\s+of(?:\s+(?:the\s+)?[A-Z][A-Za-z.'&\-]+){1,4})?)")


def normalize_term(text):
    """Return (term string like 'Fall 2023', match) or (None, None)."""
    for i, pat in enumerate(TERM_PATTERNS):
        m = pat.search(text)
        if not m:
            continue
        a, b = m.group(1), m.group(2)
        if i in (1, 3):
            a, b = b, a                       # year came first
        season = SEASONS.get(re.sub(r"\s+", " ", a.upper()))
        if not season:
            continue
        year = b if len(b) == 4 else "20" + b[-2:]
        return f"{season} {year}", m
    return None, None


def term_key(term):
    if not term:
        return (9999, 9)
    season, _, year = term.rpartition(" ")
    return (int(year) if year.isdigit() else 9999, SEASON_RANK.get(season, 9))


def find_school(line):
    up = line.upper()
    for alias, full in SCHOOL_ALIASES.items():
        if re.search(r"\b" + re.escape(alias) + r"\b", up):
            return full
    m = SCHOOL_RE.search(line)
    if m:
        name = re.sub(r"^(?:The|From|At)\s+", "", m.group(1).strip(), flags=re.I)
        if len(name.split()) >= 2:
            return name
    return None


def is_grade(tok):
    return tok.upper() in GRADES


def parse_course(line):
    """Parse one course line. Returns dict or None."""
    m = COURSE_RE.match(line)
    if not m:
        return None
    prefix, number, rest = m.group(1), m.group(2), m.group(3)
    if prefix in ("GPA", "TERM", "PAGE", "CUM", "TOTAL"):
        return None

    rest = re.sub(r"\bIN\s+PROGRESS\b", "IP", rest, flags=re.I)
    tokens = rest.split()

    # Walk backwards over the trailing grade / number columns.
    grade, nums, comments = None, [], []
    i = len(tokens)
    while i > 0:
        tok = tokens[i - 1].strip("*#()[]")
        up = tok.upper()
        if NUM_RE.match(tok):
            nums.insert(0, tok)
        elif is_grade(up) and grade is None:
            grade = up
        elif re.fullmatch(r"T[ABCDP][+-]?", up) and grade is None:   # transfer grade, e.g. TA
            grade = up[1:]
            comments.append("Transfer")
        elif up in ("R", "E", "RPT", "REPEAT", "X", "TR", "T"):     # repeat/transfer flags
            comments.append({"R": "Repeated", "RPT": "Repeated", "REPEAT": "Repeated",
                             "E": "Excluded", "X": "Excluded",
                             "TR": "Transfer", "T": "Transfer"}[up])
        else:
            break
        i -= 1
    title_tokens = tokens[:i]

    # "Composition I 3.00" - a lone "I" right after the title is a Roman numeral, not Incomplete.
    if grade == "I" and i < len(tokens) and tokens[i].strip("*#()[]").upper() == "I" \
            and len(title_tokens) > 0:
        title_tokens.append(tokens[i])
        grade = None

    if not title_tokens and not nums:
        return None                      # just a code with nothing else: probably not a course
    if not nums and grade is None:
        return None                      # no credits and no grade: likely not a course row

    credits = ""
    for n in nums:                       # first number = credit hours attempted
        val = float(n)
        if 0 <= val <= 12:
            credits = f"{val:g}"
            break

    if grade in (None, "IP", "IN"):
        grade = "IN PROGRESS"

    return {
        "prefix": prefix,
        "code": f"{prefix} {number}",
        "title": " ".join(title_tokens).strip(" -:"),
        "credits": credits,
        "grade": grade,
        "comments": "; ".join(dict.fromkeys(comments)),
    }


def extract_lines(pdf_path, columns=1):
    """Yield (page_number, line_text) for each text line in the PDF."""
    with pdfplumber.open(pdf_path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            parts = [page]
            if columns > 1:
                w = page.width / columns
                parts = [page.crop((k * w, 0, (k + 1) * w, page.height)) for k in range(columns)]
            for part in parts:
                text = part.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
                for line in text.splitlines():
                    line = re.sub(r"\s+", " ", line).strip()
                    if line:
                        yield pno, line


def parse_pdf(pdf_path, columns=1, default_school=None):
    rows = []
    term = None
    school = default_school
    home_school = None
    page_seen_course = set()
    last = None
    lines_on_page = {}

    for pno, line in extract_lines(pdf_path, columns):
        lines_on_page[pno] = lines_on_page.get(pno, 0) + 1

        course = parse_course(line)
        if course is None:
            # A course line can be preceded by a term, e.g. "FA23 BIOL 1406 ..."
            t, m = normalize_term(line)
            if t and m.start() == 0:
                course = parse_course(line[m.end():])
                if course:
                    term = t

        if course:
            t, m = normalize_term(course["title"])
            if t:                                         # term printed on the same row
                term = t
                course["title"] = (course["title"][:m.start()] + course["title"][m.end():]).strip(" -:")
            course["term"] = term or ""
            course["school"] = school or ""
            rows.append(course)
            page_seen_course.add(pno)
            last = course
            continue

        # Not a course line: look for term headers and school names.
        t, _ = normalize_term(line)
        if t:
            term = t
            last = None
        s = find_school(line)
        if s and not default_school:
            repeated_header = (home_school and s == home_school and pno > 1
                               and pno not in page_seen_course and lines_on_page[pno] <= 10)
            if not repeated_header:
                school = s
                if home_school is None:
                    home_school = s
            last = None
        if t or s:
            continue

        # Wrapped long course title: plain words right after a course line.
        if (last is not None and re.fullmatch(r"[A-Za-z&,:'./\- ]+", line)
                and not NOISE_WORDS.search(line) and len(line) < 60):
            last["title"] = f"{last['title']} {line}".strip()
            last = None   # only one continuation line
        else:
            last = None
    return rows


def to_output(rows):
    out, seen = [], set()
    for r in rows:
        key = (r["code"], r["term"], r["school"], r["grade"])
        if key in seen:
            continue
        seen.add(key)
        out.append({
            "Dept": DEPT_MAP.get(r["prefix"], r["prefix"]),
            "Course Number & Course Name": f"{r['code']} {r['title']}".strip(),
            "Semester/Year": r["term"],
            "School": r["school"],
            "Credit Hours": r["credits"],
            "Grade": r["grade"],
            "Comments": r["comments"],
        })
    rank = {g: i for i, g in enumerate(GRADE_ORDER)}
    out.sort(key=lambda r: (rank.get(r["Grade"], 99), term_key(r["Semester/Year"]),
                            r["Course Number & Course Name"]))
    return out


FIELDS = ["Dept", "Course Number & Course Name", "Semester/Year", "School",
          "Credit Hours", "Grade", "Comments"]


def write_csv(rows, path):
    # utf-8-sig so Excel opens it with correct characters (e.g. St. Mary's)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        w.writerows(rows)


def collect_pdfs(paths):
    pdfs = []
    for p in map(Path, paths):
        if p.is_dir():
            pdfs += sorted(p.glob("*.pdf")) + sorted(p.glob("*.PDF"))
        elif p.suffix.lower() == ".pdf":
            pdfs.append(p)
        else:
            print(f"Skipping (not a PDF): {p}")
    return list(dict.fromkeys(pdfs))


def gui_pick():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root = tk.Tk()
    root.withdraw()
    files = filedialog.askopenfilenames(title="Select transcript PDF(s) for ONE student",
                                        filetypes=[("PDF files", "*.pdf")])
    if not files:
        return None, None, None
    out = filedialog.asksaveasfilename(title="Save CSV as", defaultextension=".csv",
                                       initialfile=Path(files[0]).stem + ".csv",
                                       filetypes=[("CSV", "*.csv")])
    return list(files), out, (root, messagebox)


def main():
    ap = argparse.ArgumentParser(description="Convert transcript PDFs to a course CSV (offline).")
    ap.add_argument("inputs", nargs="*", help="PDF files and/or folders of PDFs")
    ap.add_argument("-o", "--output", help="CSV file to write (default: next to first PDF)")
    ap.add_argument("--separate", action="store_true", help="write one CSV per PDF")
    ap.add_argument("--columns", type=int, default=1, help="text columns per page (default 1)")
    ap.add_argument("--school", help="force this school name for every row")
    ap.add_argument("--dump-text", action="store_true",
                    help="print the text extracted from the PDF (for troubleshooting)")
    args = ap.parse_args()

    gui = None
    if not args.inputs:
        files, out, gui = gui_pick()
        if not files:
            return
        args.inputs, args.output = files, out

    pdfs = collect_pdfs(args.inputs)
    if not pdfs:
        sys.exit("No PDF files found.")

    if args.dump_text:
        for pdf in pdfs:
            print(f"===== {pdf} =====")
            for pno, line in extract_lines(pdf, args.columns):
                print(f"[p{pno}] {line}")
        return

    jobs = [(pdf, [pdf]) for pdf in pdfs] if args.separate else [(pdfs[0], pdfs)]
    messages = []
    for first, group in jobs:
        rows = []
        for pdf in group:
            got = parse_pdf(pdf, args.columns, args.school)
            if not got:
                messages.append(f"WARNING: no courses found in {pdf.name}. It may be a scanned "
                                f"image (needs OCR) or an unusual layout - try --dump-text.")
            rows += got
        out_rows = to_output(rows)
        if args.output and not args.separate:
            out_path = Path(args.output)
        else:
            out_path = first.with_suffix(".csv")
        write_csv(out_rows, out_path)
        blanks = sum(1 for r in out_rows if not r["Semester/Year"] or not r["School"]
                     or not r["Credit Hours"])
        msg = f"Wrote {len(out_rows)} courses to {out_path}"
        if blanks:
            msg += f"  ({blanks} rows have a blank term/school/credits - please review)"
        messages.append(msg)

    print("\n".join(messages))
    if gui:
        root, messagebox = gui
        messagebox.showinfo("Transcript to CSV", "\n\n".join(messages))
        root.destroy()


if __name__ == "__main__":
    main()
