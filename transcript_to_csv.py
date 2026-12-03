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


def extract_lines(pdf_path, columns=1, method="text"):
    """Return list of (page_number, line_text)."""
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
                    img = part.to_image(resolution=300).original
                    text = tess.image_to_string(img, config="--psm 6")
                elif method == "layout":
                    text = part.extract_text(layout=True) or ""
                elif method == "tight":
                    text = part.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
                else:
                    text = part.extract_text(x_tolerance=3, y_tolerance=3) or ""
                for line in text.splitlines():
                    line = clean_line(line, ocr=(method == "ocr"))
                    if line:
                        out.append((pno, line))
    return out


def parse_lines(lines, default_school=None):
    rows = []
    term = None
    school = default_school
    home_school = None
    page_seen_course = set()
    last = None
    lines_on_page = {}

    for pno, line in lines:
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
        text_chars = max(text_chars, sum(len(l) for _, l in lines))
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
        })
    rank = {g: i for i, g in enumerate(GRADE_ORDER)}
    out.sort(key=lambda r: (rank.get(r["Grade"], 99), term_key(r["Semester/Year"]),
                            r["Course Number & Course Name"]))
    return out


def write_csv(rows, path):
    # utf-8-sig so Excel opens it with correct characters (e.g. St. Mary's)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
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


def run_jobs(jobs, columns=1, school=None, force_ocr=False, log=print):
    for out_path, group in jobs:
        rows = []
        for pdf in group:
            rows += parse_pdf(pdf, columns, school, force_ocr, log)
        out_rows = to_output(rows)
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
        chunks += [f"[p{p}] {l}" for p, l in lines] or ["(no text found - scanned image?)"]
    text = "\n".join(chunks) + "\n"
    if out:
        Path(out).write_text(text, encoding="utf-8")
    else:
        print(text)


# ---------------------------------------------------------------------------
# WINDOW (opens when the script is run with no arguments)
# ---------------------------------------------------------------------------

def run_gui():
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Transcript PDF to CSV  (offline)")
    root.geometry("760x560")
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

    def convert():
        if not pdfs:
            messagebox.showwarning("No PDFs", "Add at least one transcript PDF first.")
            return
        output = None
        if group.get() == "all":
            first = pdfs[0]
            output = filedialog.asksaveasfilename(
                title="Save CSV as", defaultextension=".csv",
                initialdir=str(first.parent), initialfile=f"{first.parent.name} - courses.csv",
                filetypes=[("CSV", "*.csv")])
            if not output:
                return
        jobs = make_jobs(list(pdfs), group.get(), output)
        conv_btn.state(["disabled"])

        def work():
            try:
                run_jobs(jobs, 2 if two_col.get() else 1, school_var.get().strip() or None,
                         ocr_var.get(), log)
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
            os.startfile(out) if hasattr(os, "startfile") else None

    act = ttk.Frame(frm)
    act.grid(row=5, column=0, columnspan=4, sticky="ew", pady=4)
    conv_btn = ttk.Button(act, text="Convert", command=convert)
    conv_btn.pack(side="left")
    ttk.Button(act, text="Save extracted text (troubleshoot selected PDF)",
               command=save_text).pack(side="left", padx=6)
    ocr_ok = "OCR available" if find_tesseract() else "OCR not installed (scanned PDFs can't be read)"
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
