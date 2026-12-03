#!/usr/bin/env python3
"""
transcript_to_csv.py - Turn transcript PDFs into a course CSV.

Runs 100% locally. No internet, no AI service; nothing leaves your computer.

Usage
-----
  py transcript_to_csv.py                         # opens a window: add PDFs, click Convert
  py transcript_to_csv.py a.pdf b.pdf -o out.csv  # combine PDFs into one CSV
  py transcript_to_csv.py "C:\\Articulations" --group folder   # one CSV per student folder
  py transcript_to_csv.py a.pdf --dump-text       # show the text the program reads
  py transcript_to_csv.py a.pdf --ocr             # force OCR (scanned transcripts)

Requires:  pip install pdfplumber
Optional for scanned PDFs:  pip install pytesseract  + install Tesseract OCR (see README)
"""

import argparse
import csv
import os
import re
import shutil
import sys
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    sys.exit("Missing library. Install it with:\n    py -m pip install pdfplumber")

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

# Short names / abbreviations (on the transcript OR in the PDF file name) -> school name.
SCHOOL_ALIASES = {
    "NVC": "Northwest Vista College",
    "NWV": "Northwest Vista College",
    "NWVC": "Northwest Vista College",
    "NORTHWEST VISTA": "Northwest Vista College",
    "SAC": "San Antonio College",
    "SPC": "St. Philip's College",
    "PAC": "Palo Alto College",
    "NLC": "Northeast Lakeview College",
    "STMU": "St. Mary's University",
    "ST MARY'S UNIVERSITY": "St. Mary's University",
    "SAINT MARY'S UNIVERSITY": "St. Mary's University",
    "UIW": "University of the Incarnate Word",
    "UTSA": "The University of Texas at San Antonio",
}

# Order rows by grade (then by term). Anything not listed sorts at the end.
GRADE_ORDER = ["A+", "A", "A-", "B+", "B", "B-", "C+", "C", "C-", "D+", "D", "D-",
               "F", "P", "CR", "S", "IN PROGRESS", "I", "NC", "U", "NP",
               "W", "WP", "WF", "WX", "Q", "AU"]

# Words that mark a line as a summary/header line, never a wrapped course title.
NOISE_WORDS = re.compile(
    r"\b(GPA|TOTAL|TOTALS|CUMULATIVE|CUM|TERM|EHRS|QPTS|QUALITY|POINTS|ATTEMPTED|EARNED|"
    r"HOURS|STANDING|DEAN|HONOR|PAGE|TRANSCRIPT|STUDENT|BIRTH|DEGREE|MAJOR|MINOR|"
    r"PROGRAM|ADVISOR|ISSUED|OFFICIAL|REGISTRAR|SSN|ID|ADDRESS|PROBATION|SUSPENSION|"
    r"COURSE|TITLE|GRADE|CREDIT|CRED|UNITS|SUBJ|INSTITUTION|END OF|CONTINUED)\b", re.I)

# Common places Tesseract gets installed on Windows.
TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
    os.path.expandvars(r"%LOCALAPPDATA%\Tesseract-OCR\tesseract.exe"),
]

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
    re.compile(r"\b" + _season + r"\s*(?:Semester|Term|Session|Quarter)?\s*[,:\-]?\s*((?:19|20)\d\d)\b", re.I),
    # 2023 Fall / 2023-Fall
    re.compile(r"\b((?:19|20)\d\d)\s*[\-/ ]?\s*" + _season + r"\b", re.I),
    # FA23 / FA 2023 / SP24 / 2023FA
    re.compile(r"\b(FA|FL|SP|SPR|SU|SUM|SM|WI|WIN)\s*'?((?:19|20)?\d\d)\b"),
    re.compile(r"\b((?:19|20)\d\d)(FA|SP|SU|WI)\b"),
]

GRADES = {"A+", "A", "A-", "B+", "B", "B-", "C+", "C", "C-", "D+", "D", "D-", "F",
          "W", "WP", "WF", "WX", "I", "IP", "P", "NP", "CR", "NC", "S", "U", "AU", "Q", "IN"}

# Words that look like a course prefix but are not.
NOT_PREFIXES = {"GPA", "TERM", "PAGE", "CUM", "TOTAL", "FALL", "SPR", "SPRIN", "SUM", "WIN",
                "YEAR", "ZIP", "PO", "BOX", "SUITE", "STE", "TX", "DOB", "ID", "SSN", "PIDM",
                "HRS", "PTS"}
# Campus / level columns that some systems (e.g. Banner) print before the title.
LEVEL_COLS = re.compile(r"^(?:[A-Z0-9]{2,5}\s+)?(?:UG|GR|LD|UD|CE|CR|DE)\s+(?=\S)")

COURSE_RE = re.compile(r"([A-Z]{2,5})\s*[-\s]?\s*(\d{3,5}[A-Z]?)(?:[.\-]\d{1,3})?\b\s*(.*)$")
NUM_RE = re.compile(r"^\d{1,2}(?:\.\d{1,3})?$|^\.\d{1,3}$")
SCHOOL_RE = re.compile(
    r"((?:(?:St\.|Saint|The|[A-Z][A-Za-z.'&\-]+)\s+){0,5}"
    r"(?:University|College|Institute|Academy)\b"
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
        if re.search(r"(?<![A-Z])" + re.escape(alias) + r"(?![A-Z])", up):
            return full
    m = SCHOOL_RE.search(line)
    if m:
        name = re.sub(r"^(?:The|From|At)\s+", "", m.group(1).strip(), flags=re.I)
        if len(name.split()) >= 2:
            return name
    return None


def clean_line(line, ocr=False):
    line = line.replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
    if ocr:
        line = line.replace("|", " ").replace("_", " ")
        line = re.sub(r"(\d),(\d{2,3})\b", r"\1.\2", line)                  # 4,000 -> 4.000
        # 14O6 / 14l6 -> 1406 in course numbers
        line = re.sub(r"\b([A-Z]{2,5}\s*)([0-9OIl]{4})\b",
                      lambda m: m.group(1) + m.group(2).translate(str.maketrans("OIl", "011")),
                      line)
    return re.sub(r"\s+", " ", line).strip()


def parse_course(line):
    """Parse one course line. Returns dict or None."""
    m = COURSE_RE.match(line)
    if not m:
        # allow up to 2 short leading columns, e.g. "1 BIOL 1406 ..." or "NVC BIOL 1406 ..."
        m2 = re.match(r"^(?:\S{1,6}\s+){1,2}(?=[A-Z]{2,5}\s*[-\s]?\s*\d{3,5}\b)", line)
        if not m2:
            return None
        m = COURSE_RE.match(line[m2.end():])
        if not m:
            return None
    prefix, number, rest = m.group(1), m.group(2), m.group(3)
    if prefix in NOT_PREFIXES or prefix in SEASONS or re.fullmatch(r"(19|20)\d\d", number):
        return None

    rest = re.sub(r"\bIN\s+PROGRESS\b", "IP", rest, flags=re.I)
    rest = LEVEL_COLS.sub("", rest)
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
        elif up in ("R", "E", "RPT", "REPEAT", "X", "TR", "T", "*", ""):  # repeat/transfer flags
            label = {"R": "Repeated", "RPT": "Repeated", "REPEAT": "Repeated",
                     "E": "Excluded", "X": "Excluded", "TR": "Transfer", "T": "Transfer"}.get(up)
            if label:
                comments.append(label)
        else:
            break
        i -= 1
    title_tokens = tokens[:i]

    # "Composition I 3.00" - a lone "I" right after the title is a Roman numeral, not Incomplete.
    if grade == "I" and i < len(tokens) and tokens[i].strip("*#()[]").upper() == "I" \
            and len(title_tokens) > 0:
        title_tokens.append(tokens[i])
        grade = None

    if not title_tokens:
        return None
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


def is_grade(tok):
    return tok.upper() in GRADES


# ---------------------------------------------------------------------------
# TEXT EXTRACTION (several methods; the one that finds the most courses wins)
# ---------------------------------------------------------------------------

def find_tesseract():
    try:
        import pytesseract
    except ImportError:
        return None
    exe = shutil.which("tesseract") or next((p for p in TESSERACT_PATHS if os.path.isfile(p)), None)
    if not exe:
        return None
    pytesseract.pytesseract.tesseract_cmd = exe
    return pytesseract


OCR_DPI = 300


def ocr_lines(tess, part):
    """OCR one page (or page column). Returns [(text, (x0, top, x1, bottom))] in PDF points."""
    img = part.to_image(resolution=OCR_DPI).original
    d = tess.image_to_data(img, config="--psm 6", output_type=tess.Output.DICT)
    scale = 72 / OCR_DPI
    ox, oy = part.bbox[0], part.bbox[1]
    lines = {}
    for i, word in enumerate(d["text"]):
        if not word.strip():
            continue
        key = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
        x0, y0 = d["left"][i], d["top"][i]
        x1, y1 = x0 + d["width"][i], y0 + d["height"][i]
        if key in lines:
            words, b = lines[key]
            words.append(word)
            lines[key] = (words, (min(b[0], x0), min(b[1], y0), max(b[2], x1), max(b[3], y1)))
        else:
            lines[key] = ([word], (x0, y0, x1, y1))
    return [(" ".join(w), (ox + b[0] * scale, oy + b[1] * scale, ox + b[2] * scale, oy + b[3] * scale))
            for w, b in lines.values()]


def extract_lines(pdf_path, columns=1, method="text"):
    """Return list of (page_number, line_text, bbox). bbox = (x0, top, x1, bottom) in PDF points."""
    out = []
    tess = find_tesseract() if method == "ocr" else None
    with pdfplumber.open(pdf_path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            parts = [page]
            if columns > 1:
                w = page.width / columns
                parts = [page.crop((k * w, 0, (k + 1) * w, page.height)) for k in range(columns)]
            for part in parts:
                if method == "ocr":
                    found = ocr_lines(tess, part)
                else:
                    if method == "layout":
                        raw = part.extract_text_lines(layout=True, return_chars=False)
                    elif method == "tight":
                        raw = part.extract_text_lines(x_tolerance=1.5, y_tolerance=3, return_chars=False)
                    else:
                        raw = part.extract_text_lines(x_tolerance=3, y_tolerance=3, return_chars=False)
                    found = [(l["text"], (l["x0"], l["top"], l["x1"], l["bottom"])) for l in raw]
                for text, bbox in found:
                    line = clean_line(text, ocr=(method == "ocr"))
                    if line:
                        out.append((pno, line, bbox))
    return out


def union(a, b):
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def parse_lines(lines, default_school=None):
    rows = []
    term = None
    school = default_school
    home_school = None
    page_seen_course = set()
    last = None
    lines_on_page = {}

    for pno, line, bbox in lines:
        lines_on_page[pno] = lines_on_page.get(pno, 0) + 1

        course = None
        # A course line can start with a term, e.g. "FA23 BIOL 1406 ..." / "Fall 2023 BIOL 1406"
        t, m = normalize_term(line)
        if t and m.start() == 0:
            course = parse_course(line[m.end():].strip(" -:"))
            if course:
                term = t
        if course is None:
            course = parse_course(line)

        if course:
            t, m = normalize_term(course["title"])
            if t:                                         # term printed on the same row
                term = t
                course["title"] = (course["title"][:m.start()] + course["title"][m.end():]).strip(" -:")
            course["term"] = term or ""
            course["school"] = school or ""
            course["page"], course["bbox"] = pno, bbox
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
            if last["page"] == pno:
                last["bbox"] = union(last["bbox"], bbox)
        last = None
    return rows


def parse_pdf(pdf_path, columns=1, default_school=None, force_ocr=False, log=print):
    """Try several extraction methods and keep the one that finds the most courses."""
    pdf_path = Path(pdf_path)
    if default_school is None:                     # school from file name, e.g. "NWV Transcript.pdf"
        file_school = find_school(pdf_path.stem.replace("_", " "))
    else:
        file_school = default_school

    best, best_method, text_chars = [], None, 0
    methods = ["ocr"] if force_ocr else ["text", "layout", "tight"]
    for method in methods:
        try:
            lines = extract_lines(pdf_path, columns, method)
        except Exception as e:                      # damaged/encrypted PDF, OCR missing, ...
            log(f"  ({method} reading failed: {e})")
            continue
        text_chars = max(text_chars, sum(len(l) for _, l, _ in lines))
        rows = parse_lines(lines, default_school)
        if len(rows) > len(best):
            best, best_method = rows, method

    if not best and not force_ocr:
        if find_tesseract():
            log(f"  {pdf_path.name}: no readable course text, trying OCR (this can take a minute)...")
            lines = extract_lines(pdf_path, columns, "ocr")
            best, best_method = parse_lines(lines, default_school), "ocr"
        elif text_chars < 200:
            log(f"  {pdf_path.name}: this PDF has no text layer (it is a scanned image).\n"
                f"    Install OCR to read it - see 'Scanned PDFs' in README.md.")
        else:
            log(f"  {pdf_path.name}: text was found but no course lines were recognized.\n"
                f"    Use 'Save extracted text' (or --dump-text) to see what the program reads.")

    for r in best:
        if not r["school"] and file_school:
            r["school"] = file_school
        r["pdf"] = str(pdf_path)
    if best:
        log(f"  {pdf_path.name}: {len(best)} courses (read with: {best_method})")
    return best


# ---------------------------------------------------------------------------
# OUTPUT
# ---------------------------------------------------------------------------

FIELDS = ["Dept", "Course Number & Course Name", "Semester/Year", "School",
          "Credit Hours", "Grade", "Comments"]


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
            # where the row came from (not written to the CSV; used by the preview window)
            "_src": (r.get("pdf"), r.get("page"), r.get("bbox")),
        })
    return sort_rows(out)


def sort_rows(rows):
    rank = {g: i for i, g in enumerate(GRADE_ORDER)}
    return sorted(rows, key=lambda r: (rank.get(r["Grade"].strip().upper(), 99),
                                       term_key(r["Semester/Year"]),
                                       r["Course Number & Course Name"]))


REQUIRED = ["Dept", "Course Number & Course Name", "Semester/Year", "School", "Credit Hours", "Grade"]


def missing_fields(row):
    return [f for f in REQUIRED if not str(row.get(f, "")).strip()]


def write_csv(rows, path):
    # utf-8-sig so Excel opens it with correct characters (e.g. St. Mary's)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def collect_pdfs(paths, recursive=False):
    pdfs = []
    for p in map(Path, paths):
        if p.is_dir():
            found = p.rglob("*") if recursive else p.glob("*")
            pdfs += sorted(f for f in found if f.suffix.lower() == ".pdf")
        elif p.suffix.lower() == ".pdf":
            pdfs.append(p)
        else:
            print(f"Skipping (not a PDF): {p}")
    return list(dict.fromkeys(pdfs))


def make_jobs(pdfs, group, output=None):
    """group: 'all' (one CSV), 'pdf' (one per PDF), 'folder' (one per folder = per student)."""
    if group == "pdf":
        return [(p.with_suffix(".csv"), [p]) for p in pdfs]
    if group == "folder":
        by_dir = {}
        for p in pdfs:
            by_dir.setdefault(p.parent, []).append(p)
        return [(d / f"{d.name} - courses.csv", files) for d, files in by_dir.items()]
    out = Path(output) if output else pdfs[0].parent / f"{pdfs[0].parent.name} - courses.csv"
    return [(out, pdfs)]


def parse_jobs(jobs, columns=1, school=None, force_ocr=False, log=print):
    """Returns [(csv_path, output_rows)]."""
    results = []
    for out_path, group in jobs:
        rows = []
        for pdf in group:
            rows += parse_pdf(pdf, columns, school, force_ocr, log)
        results.append((out_path, to_output(rows)))
    return results


def run_jobs(jobs, columns=1, school=None, force_ocr=False, log=print):
    for out_path, out_rows in parse_jobs(jobs, columns, school, force_ocr, log):
        try:
            write_csv(out_rows, out_path)
        except PermissionError:
            log(f"ERROR: cannot write {out_path} - is it open in Excel? Close it and try again.")
            continue
        blanks = sum(1 for r in out_rows if not r["Semester/Year"] or not r["School"]
                     or not r["Credit Hours"])
        msg = f"Wrote {len(out_rows)} courses to {out_path}"
        if blanks:
            msg += f"\n  ({blanks} rows have a blank term/school/credits - please review)"
        log(msg + "\n")


def dump_text(pdf, columns, out=None, force_ocr=False):
    methods = ["ocr"] if force_ocr else ["text", "layout"]
    chunks = []
    for method in methods:
        lines = extract_lines(pdf, columns, method)
        chunks.append(f"===== {Path(pdf).name}  [method: {method}] =====")
        chunks += [f"[p{p}] {l}" for p, l, _ in lines] or ["(no text found - scanned image?)"]
    text = "\n".join(chunks) + "\n"
    if out:
        Path(out).write_text(text, encoding="utf-8")
    else:
        print(text)


# ---------------------------------------------------------------------------
# WINDOWS (open when the script is run with no arguments)
# ---------------------------------------------------------------------------

def open_review(root, results, log=print):
    """Review window: editable table on the left, source PDF with the row highlighted on the right."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from PIL import Image, ImageDraw, ImageTk

    win = tk.Toplevel(root)
    win.title("Review courses - click a row to see it in the PDF, double-click a cell to edit")
    win.geometry("1500x850")
    try:
        win.state("zoomed")              # maximized on Windows
    except tk.TclError:
        pass

    style = ttk.Style(win)
    style.configure("Review.Treeview", rowheight=24)

    paned = ttk.PanedWindow(win, orient="horizontal")
    paned.pack(fill="both", expand=True)
    left = ttk.Frame(paned, padding=4)
    right = ttk.Frame(paned, padding=4)
    paned.add(left, weight=1)
    paned.add(right, weight=1)

    # ---------------- PDF viewer ----------------
    view = {"pdf": None, "page": 1, "bbox": None, "zoom": 1.6, "pages": 1, "photo": None,
            "fit": True}
    cache, sizes = {}, {}

    title_lbl = ttk.Label(right, text="Click a course row to see where it came from")
    title_lbl.pack(fill="x")
    bar = ttk.Frame(right)
    bar.pack(fill="x", pady=(2, 0))
    canvas_frame = ttk.Frame(right)
    canvas_frame.pack(fill="both", expand=True, pady=(4, 0))
    canvas = tk.Canvas(canvas_frame, background="#808080", highlightthickness=0)
    vs = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
    hs = ttk.Scrollbar(canvas_frame, orient="horizontal", command=canvas.xview)
    canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
    canvas.grid(row=0, column=0, sticky="nsew")
    vs.grid(row=0, column=1, sticky="ns")
    hs.grid(row=1, column=0, sticky="ew")
    canvas_frame.rowconfigure(0, weight=1)
    canvas_frame.columnconfigure(0, weight=1)

    def page_size(pdf, page):
        if (pdf, page) not in sizes:
            with pdfplumber.open(pdf) as doc:
                view["pages"] = len(doc.pages)
                pg = doc.pages[page - 1]
                sizes[(pdf, page)] = (pg.width, pg.height, len(doc.pages))
        return sizes[(pdf, page)]

    def page_image(pdf, page, res):
        key = (pdf, page, res)
        if key not in cache:
            with pdfplumber.open(pdf) as doc:
                view["pages"] = len(doc.pages)
                cache[key] = doc.pages[page - 1].to_image(resolution=res).original.convert("RGB")
        return cache[key]

    def render(scroll=True):
        canvas.delete("all")
        if not view["pdf"]:
            canvas.create_text(20, 20, anchor="nw", fill="white",
                               text="This row was added by hand - there is no source line.")
            title_lbl.config(text="")
            return
        try:
            pw, _, view["pages"] = page_size(view["pdf"], view["page"])
            if view["fit"]:                                # fit page width to the panel
                canvas.update_idletasks()
                # never smaller than readable (1.2x); scroll sideways instead
                view["zoom"] = max(1.2, min(4.0, (canvas.winfo_width() - 6) / pw))
                if pw > 1500:                              # oversized scans: just fit
                    view["zoom"] = max(0.3, (canvas.winfo_width() - 6) / pw)
            res = int(72 * view["zoom"])
            view["zoom"] = res / 72
            img = page_image(view["pdf"], view["page"], res).copy()
        except Exception as e:
            canvas.create_text(20, 20, anchor="nw", fill="white", text=f"Cannot show PDF: {e}")
            return
        z = view["zoom"]
        bb = view["bbox"]
        if bb:
            overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
            d = ImageDraw.Draw(overlay)
            box = (bb[0] * z - 4, bb[1] * z - 3, bb[2] * z + 4, bb[3] * z + 3)
            d.rectangle(box, fill=(255, 220, 0, 90), outline=(230, 0, 0, 255), width=3)
            img = Image.alpha_composite(img.convert("RGBA"), overlay)
        view["photo"] = ImageTk.PhotoImage(img)
        canvas.create_image(0, 0, anchor="nw", image=view["photo"])
        canvas.configure(scrollregion=(0, 0, img.width, img.height))
        title_lbl.config(text=f"{Path(view['pdf']).name}   -   page {view['page']} of {view['pages']}")
        if scroll and bb:
            canvas.update_idletasks()
            ch = canvas.winfo_height()
            canvas.yview_moveto(max(0, (bb[1] * z - ch / 3) / img.height))
            canvas.xview_moveto(max(0, (bb[0] * z - 20) / img.width))

    def show_source(row):
        pdf, page, bbox = row.get("_src") or (None, None, None)
        if pdf != view["pdf"]:
            view["fit"] = True                             # new PDF: start at fit-width
        view.update(pdf=pdf, page=page or 1, bbox=bbox)
        render()

    def zoom(f):
        view["zoom"] = max(0.3, min(4.0, view["zoom"] * f))
        view["fit"] = False
        render()

    def fit():
        view["fit"] = True
        render()

    def flip(step):
        if view["pdf"]:
            view["page"] = max(1, min(view["pages"], view["page"] + step))
            view["bbox"] = None
            render()

    def open_pdf():
        if view["pdf"] and hasattr(os, "startfile"):
            os.startfile(view["pdf"])

    for txt, cmd in [("Zoom -", lambda: zoom(0.8)), ("Zoom +", lambda: zoom(1.25)),
                     ("Fit width", fit), ("< Page", lambda: flip(-1)), ("Page >", lambda: flip(1)),
                     ("Open PDF", open_pdf)]:
        ttk.Button(bar, text=txt, command=cmd, width=len(txt)).pack(side="left", padx=1)

    def on_wheel(e):
        if e.state & 0x4:                                  # Ctrl + wheel = zoom
            zoom(1.1 if e.delta > 0 else 0.9)
        else:
            canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")
    canvas.bind("<MouseWheel>", on_wheel)
    canvas.bind("<Button-4>", lambda e: canvas.yview_scroll(-3, "units"))   # Linux
    canvas.bind("<Button-5>", lambda e: canvas.yview_scroll(3, "units"))

    # ---------------- tables (one tab per CSV) ----------------
    nb = ttk.Notebook(left)
    nb.pack(fill="both", expand=True)
    tabs = []      # each: dict(path, rows, tree, items{iid: row}, dirty)
    widths = {"Dept": 50, "Course Number & Course Name": 290, "Semester/Year": 100, "School": 165,
              "Credit Hours": 55, "Grade": 95, "Comments": 100, "Source": 120}
    headings = {"Course Number & Course Name": "Course", "Semester/Year": "Term", "Credit Hours": "Hrs"}
    cols = FIELDS + ["Source"]
    status = ttk.Label(left, text="")

    def src_label(row):
        pdf, page, _ = row.get("_src") or (None, None, None)
        return f"{Path(pdf).name} p{page}" if pdf else "(added)"

    def fill(tab, keep=None):
        tree = tab["tree"]
        tree.delete(*tree.get_children())
        tab["items"] = {}
        for row in tab["rows"]:
            tags = ("missing",) if missing_fields(row) else ()
            iid = tree.insert("", "end", values=[row.get(f, "") for f in FIELDS] + [src_label(row)],
                              tags=tags)
            tab["items"][iid] = row
            if row is keep:
                tree.selection_set(iid)
                tree.see(iid)
        update_status()

    def current():
        return tabs[nb.index(nb.select())] if tabs else None

    def update_status():
        tab = current()
        if not tab:
            return
        miss = sum(1 for r in tab["rows"] if missing_fields(r))
        msg = f"{len(tab['rows'])} courses"
        if miss:
            msg += f"   |   {miss} rows highlighted yellow are missing information"
        if tab["dirty"]:
            msg += "   |   unsaved changes"
        status.config(text=msg)

    editor = {"w": None}

    def begin_edit(tab, iid, col):
        end_edit(tab, save=True)
        tree = tab["tree"]
        if col >= len(FIELDS):
            return                                         # Source column is not editable
        tree.see(iid)
        tree.update_idletasks()
        box = tree.bbox(iid, f"#{col + 1}")
        if not box:
            return
        x, y, w, h = box
        e = ttk.Entry(tree)
        e.insert(0, tab["items"][iid].get(FIELDS[col], ""))
        e.select_range(0, "end")
        e.place(x=x, y=y, width=max(w, 120), height=h)
        e.focus_set()
        editor.update(w=e, iid=iid, col=col)

        def tab_next(ev, step):
            end_edit(tab, save=True)
            begin_edit(tab, iid, (col + step) % len(FIELDS))
            return "break"

        e.bind("<Return>", lambda ev: end_edit(tab, save=True))
        e.bind("<KP_Enter>", lambda ev: end_edit(tab, save=True))
        e.bind("<Escape>", lambda ev: end_edit(tab, save=False))
        e.bind("<Tab>", lambda ev: tab_next(ev, 1))
        e.bind("<Shift-Tab>", lambda ev: tab_next(ev, -1))
        e.bind("<ISO_Left_Tab>", lambda ev: tab_next(ev, -1))
        e.bind("<FocusOut>", lambda ev: end_edit(tab, save=True))

    def end_edit(tab, save):
        e = editor.get("w")
        if not e:
            return
        editor["w"] = None
        iid, col = editor["iid"], editor["col"]
        if save and tab["tree"].exists(iid):
            value = e.get().strip()
            field = FIELDS[col]
            if field == "Grade":
                value = value.upper()
            row = tab["items"][iid]
            if row.get(field, "") != value:
                row[field] = value
                tab["dirty"] = True
                tab["tree"].set(iid, field, value)
                tab["tree"].item(iid, tags=("missing",) if missing_fields(row) else ())
        e.destroy()
        tab["tree"].focus_set()
        update_status()

    def add_row(tab):
        sel = tab["tree"].selection()
        base = tab["items"][sel[0]] if sel else {}
        row = {f: "" for f in FIELDS}
        row["School"] = base.get("School", "")          # handy defaults from the selected row
        row["Semester/Year"] = base.get("Semester/Year", "")
        row["_src"] = (None, None, None)
        tab["rows"].append(row)
        tab["dirty"] = True
        fill(tab, keep=row)
        iid = tab["tree"].selection()[0]
        begin_edit(tab, iid, 1)

    def delete_rows(tab):
        sel = tab["tree"].selection()
        if not sel:
            return
        if not messagebox.askyesno("Delete", f"Delete {len(sel)} selected row(s)?", parent=win):
            return
        doomed = {id(tab["items"][i]) for i in sel}
        tab["rows"] = [r for r in tab["rows"] if id(r) not in doomed]
        tab["dirty"] = True
        fill(tab)

    def resort(tab):
        sel = tab["tree"].selection()
        keep = tab["items"][sel[0]] if sel else None
        tab["rows"] = sort_rows(tab["rows"])
        fill(tab, keep)

    def next_missing(tab):
        tree = tab["tree"]
        kids = list(tree.get_children())
        sel = tree.selection()
        start = kids.index(sel[0]) + 1 if sel else 0
        for iid in kids[start:] + kids[:start]:
            row = tab["items"][iid]
            gaps = missing_fields(row)
            if gaps:
                tree.selection_set(iid)
                tree.see(iid)
                show_source(row)
                begin_edit(tab, iid, FIELDS.index(gaps[0]))
                return
        messagebox.showinfo("All filled", "No rows are missing information.", parent=win)

    def save(tab, ask=True):
        end_edit(tab, save=True)
        path = tab["path"]
        if ask:
            chosen = filedialog.asksaveasfilename(parent=win, title="Save CSV as", defaultextension=".csv",
                                                  initialdir=str(Path(path).parent),
                                                  initialfile=Path(path).name, filetypes=[("CSV", "*.csv")])
            if not chosen:
                return False
            path = tab["path"] = Path(chosen)
            nb.tab(tabs.index(tab), text=path.name)
        miss = sum(1 for r in tab["rows"] if missing_fields(r))
        try:
            write_csv(tab["rows"], path)
        except PermissionError:
            messagebox.showerror("Cannot save", f"{path}\n\nis open in another program (Excel?). "
                                                f"Close it and save again.", parent=win)
            return False
        tab["dirty"] = False
        update_status()
        note = f"  ({miss} rows still missing information)" if miss else ""
        log(f"Saved {len(tab['rows'])} courses to {path}{note}")
        status.config(text=f"Saved to {path}{note}")
        return True

    def save_all():
        for tab in tabs:
            if not save(tab, ask=False):
                return

    for out_path, rows in results:
        frame = ttk.Frame(nb)
        nb.add(frame, text=Path(out_path).name)
        tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="extended",
                            style="Review.Treeview")
        for c in cols:
            tree.heading(c, text=headings.get(c, c))
            tree.column(c, width=widths[c], minwidth=widths[c] if c != "Source" else 40,
                        stretch=(c == "Course Number & Course Name"))
        tree.tag_configure("missing", background="#fff3b0")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tab = {"path": Path(out_path), "rows": rows, "tree": tree, "items": {}, "dirty": False}
        tabs.append(tab)

        def on_select(e, tab=tab):
            sel = tab["tree"].selection()
            if len(sel) == 1:
                show_source(tab["items"][sel[0]])

        def on_double(e, tab=tab):
            tree = tab["tree"]
            if tree.identify_region(e.x, e.y) != "cell":
                return
            iid = tree.identify_row(e.y)
            col = int(tree.identify_column(e.x)[1:]) - 1
            if iid:
                begin_edit(tab, iid, col)

        def on_key_edit(e, tab=tab):
            sel = tab["tree"].selection()
            if sel:
                row = tab["items"][sel[0]]
                gaps = missing_fields(row)
                begin_edit(tab, sel[0], FIELDS.index(gaps[0]) if gaps else 1)
            return "break"

        tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", on_double)
        tree.bind("<Return>", on_key_edit)
        tree.bind("<F2>", on_key_edit)
        tree.bind("<Delete>", lambda e, tab=tab: delete_rows(tab))
        fill(tab)

    nb.bind("<<NotebookTabChanged>>", lambda e: update_status())

    status.pack(fill="x", pady=(4, 0))
    btns = ttk.Frame(left)
    btns.pack(fill="x", pady=4)
    ttk.Button(btns, text="Next missing info", command=lambda: next_missing(current())).pack(side="left")
    ttk.Button(btns, text="Add row", command=lambda: add_row(current())).pack(side="left", padx=4)
    ttk.Button(btns, text="Delete row(s)", command=lambda: delete_rows(current())).pack(side="left")
    ttk.Button(btns, text="Re-sort", command=lambda: resort(current())).pack(side="left", padx=4)
    if len(tabs) > 1:
        ttk.Button(btns, text="Save ALL CSVs", command=save_all).pack(side="right", padx=4)
    ttk.Button(btns, text="Save CSV...", command=lambda: save(current())).pack(side="right")
    ttk.Label(left, foreground="gray",
              text="Click a row: shows it in the PDF.  Double-click a cell, or press Enter/F2: edit.  "
                   "Tab: next cell.  Esc: cancel.  Ctrl+mouse wheel on the PDF: zoom.").pack(fill="x")

    def on_close():
        unsaved = [t for t in tabs if t["dirty"]]
        if unsaved:
            ans = messagebox.askyesnocancel(
                "Unsaved changes", f"{len(unsaved)} CSV(s) have unsaved changes. Save before closing?",
                parent=win)
            if ans is None:
                return
            if ans and not all(save(t, ask=False) for t in unsaved):
                return
        win.destroy()
    win.protocol("WM_DELETE_WINDOW", on_close)
    win.update_idletasks()
    paned.sashpos(0, int(win.winfo_width() * 0.55))        # table 55% / PDF 45%

    first = tabs[0] if tabs else None
    if first and first["tree"].get_children():
        iid = first["tree"].get_children()[0]
        first["tree"].selection_set(iid)
        first["tree"].focus(iid)
        first["tree"].focus_set()
    return win


def run_gui():
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Transcript PDF to CSV  (offline)")
    root.geometry("780x580")
    pdfs = []

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)

    ttk.Label(frm, text="Transcript PDFs:").grid(row=0, column=0, sticky="w")
    lb = tk.Listbox(frm, selectmode="extended", height=10)
    lb.grid(row=1, column=0, columnspan=4, sticky="nsew")

    def refresh():
        lb.delete(0, "end")
        for p in pdfs:
            lb.insert("end", str(p))

    last_dir = {"d": None}

    def add_files():
        files = filedialog.askopenfilenames(title="Add transcript PDFs (Ctrl+click to pick several)",
                                            initialdir=last_dir["d"],
                                            filetypes=[("PDF files", "*.pdf")])
        for f in files:
            p = Path(f)
            if p not in pdfs:
                pdfs.append(p)
        if files:
            last_dir["d"] = str(Path(files[0]).parent)
        refresh()

    def add_folder():
        d = filedialog.askdirectory(title="Add every PDF in a folder (and its subfolders)",
                                    initialdir=last_dir["d"])
        if d:
            last_dir["d"] = d
            for p in collect_pdfs([d], recursive=True):
                if p not in pdfs:
                    pdfs.append(p)
            refresh()

    def remove_sel():
        for i in reversed(lb.curselection()):
            pdfs.pop(i)
        refresh()

    def clear():
        pdfs.clear()
        refresh()

    btns = ttk.Frame(frm)
    btns.grid(row=2, column=0, columnspan=4, sticky="w", pady=4)
    ttk.Button(btns, text="Add PDFs...", command=add_files).pack(side="left")
    ttk.Button(btns, text="Add folder...", command=add_folder).pack(side="left", padx=4)
    ttk.Button(btns, text="Remove selected", command=remove_sel).pack(side="left")
    ttk.Button(btns, text="Clear list", command=clear).pack(side="left", padx=4)

    group = tk.StringVar(value="all")
    opts = ttk.LabelFrame(frm, text="Output", padding=6)
    opts.grid(row=3, column=0, columnspan=4, sticky="ew", pady=4)
    ttk.Radiobutton(opts, text="Combine ALL listed PDFs into one CSV (one student)",
                    variable=group, value="all").pack(anchor="w")
    ttk.Radiobutton(opts, text="One CSV per folder (each student's folder gets '<folder> - courses.csv')",
                    variable=group, value="folder").pack(anchor="w")
    ttk.Radiobutton(opts, text="One CSV per PDF", variable=group, value="pdf").pack(anchor="w")

    adv = ttk.Frame(frm)
    adv.grid(row=4, column=0, columnspan=4, sticky="w")
    ttk.Label(adv, text="School override (optional):").pack(side="left")
    school_var = tk.StringVar()
    ttk.Entry(adv, textvariable=school_var, width=28).pack(side="left", padx=4)
    two_col = tk.BooleanVar()
    ttk.Checkbutton(adv, text="2-column pages", variable=two_col).pack(side="left", padx=6)
    ocr_var = tk.BooleanVar()
    ttk.Checkbutton(adv, text="Force OCR", variable=ocr_var).pack(side="left")

    logbox = tk.Text(frm, height=10, wrap="word")
    logbox.grid(row=6, column=0, columnspan=4, sticky="nsew", pady=(6, 0))
    frm.rowconfigure(1, weight=1)
    frm.rowconfigure(6, weight=1)
    frm.columnconfigure(0, weight=1)

    def log(msg):
        root.after(0, lambda: (logbox.insert("end", msg + "\n"), logbox.see("end")))

    preview = tk.BooleanVar(value=True)

    def convert():
        if not pdfs:
            messagebox.showwarning("No PDFs", "Add at least one transcript PDF first.")
            return
        jobs = make_jobs(list(pdfs), group.get())
        conv_btn.state(["disabled"])
        cols = 2 if two_col.get() else 1
        school = school_var.get().strip() or None

        def work():
            try:
                if preview.get():
                    results = parse_jobs(jobs, cols, school, ocr_var.get(), log)
                    log("Opening the review window...")
                    root.after(0, lambda: open_review(root, results, log))
                else:
                    run_jobs(jobs, cols, school, ocr_var.get(), log)
                    log("Done.")
            except Exception as e:
                log(f"ERROR: {e}")
            root.after(0, lambda: conv_btn.state(["!disabled"]))

        threading.Thread(target=work, daemon=True).start()

    def save_text():
        sel = lb.curselection()
        if not sel:
            messagebox.showinfo("Save extracted text", "Select one PDF in the list first.")
            return
        pdf = pdfs[sel[0]]
        out = filedialog.asksaveasfilename(title="Save extracted text as",
                                           initialdir=str(pdf.parent),
                                           initialfile=pdf.stem + " - text.txt",
                                           defaultextension=".txt")
        if out:
            dump_text(pdf, 2 if two_col.get() else 1, out, ocr_var.get())
            log(f"Saved the text the program reads to {out}")
            if hasattr(os, "startfile"):
                os.startfile(out)

    act = ttk.Frame(frm)
    act.grid(row=5, column=0, columnspan=4, sticky="ew", pady=4)
    conv_btn = ttk.Button(act, text="Convert", command=convert)
    conv_btn.pack(side="left")
    ttk.Checkbutton(act, text="Review before saving", variable=preview).pack(side="left", padx=6)
    ttk.Button(act, text="Save extracted text (troubleshoot selected PDF)",
               command=save_text).pack(side="left", padx=6)
    ocr_ok = "OCR available" if find_tesseract() else "OCR not installed"
    ttk.Label(act, text=ocr_ok, foreground="gray").pack(side="right")

    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description="Convert transcript PDFs to a course CSV (offline).")
    ap.add_argument("inputs", nargs="*", help="PDF files and/or folders of PDFs")
    ap.add_argument("-o", "--output", help="CSV file to write when combining into one CSV")
    ap.add_argument("--group", choices=["all", "folder", "pdf"], default="all",
                    help="all = one combined CSV (default); folder = one CSV per folder; pdf = one per PDF")
    ap.add_argument("--separate", action="store_true", help="same as --group pdf")
    ap.add_argument("-r", "--recursive", action="store_true", help="also look in subfolders")
    ap.add_argument("--columns", type=int, default=1, help="text columns per page (default 1)")
    ap.add_argument("--school", help="force this school name for every row")
    ap.add_argument("--ocr", action="store_true", help="force OCR (for scanned PDFs)")
    ap.add_argument("--dump-text", action="store_true",
                    help="print the text extracted from the PDF (for troubleshooting)")
    args = ap.parse_args()

    if not args.inputs:
        run_gui()
        return

    pdfs = collect_pdfs(args.inputs, args.recursive)
    if not pdfs:
        sys.exit("No PDF files found.")

    if args.dump_text:
        for pdf in pdfs:
            dump_text(pdf, args.columns, force_ocr=args.ocr)
        return

    group = "pdf" if args.separate else args.group
    run_jobs(make_jobs(pdfs, group, args.output), args.columns, args.school, args.ocr)


if __name__ == "__main__":
    main()
