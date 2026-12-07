#!/usr/bin/env python3
"""
transcript_to_csv.py - Turn transcript PDFs into a course CSV.

Runs 100% locally. No internet, no AI service; nothing leaves your computer.

Usage
-----
  Double-click "Transcript Tool.bat" (or drag PDFs onto it). Everything else is buttons:
  add PDFs -> "Convert and preview" -> check/edit -> "Save CSV" / "Create Excel".

  Optional batch mode (no window), for advanced use:
  py transcript_to_csv.py a.pdf b.pdf -o out.csv [--excel]
  py transcript_to_csv.py "C:\\Articulations" -r --group folder
  py transcript_to_csv.py a.pdf --dump-text       # show the text the program reads

Requires:  pip install pdfplumber openpyxl
Optional for scanned PDFs:  pip install pytesseract  + install Tesseract OCR (see README)
"""

import argparse
import csv
import json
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
    grade, nums, comments, transfer = None, [], [], False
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
            transfer = True
            comments.append(f"Transfer grade {up}")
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
        "transfer": transfer,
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


# ---------------------------------------------------------------------------
# TAUGHT LAYOUTS
# For a school whose transcripts the normal reader can't understand, you can teach the program
# once: draw a box around one course line in the PDF and say which part is the course number,
# title, hours and grade. The column positions are saved in transcript_layouts.json together
# with some text that is printed on every transcript from that school (e.g. the school name).
# Any PDF that contains that text is then read with the taught layout.
# Only positions and that text are saved - never a student's courses or name.
# ---------------------------------------------------------------------------

LAYOUTS_FILE = Path(__file__).with_name("transcript_layouts.json")
ROLES = ["Course number", "Dept", "Title", "Hours", "Grade", "Term", "School", "Ignore"]
LAYOUT_CODE_RE = re.compile(r"^([A-Za-z]{2,5})\s*[-.\s]?\s*(\d{1,5}[A-Za-z]{0,2})\b")
_match_text_cache = {}


def load_layouts():
    try:
        data = json.loads(LAYOUTS_FILE.read_text(encoding="utf-8"))
        return [l for l in data if isinstance(l, dict) and l.get("bands")]
    except Exception:
        return []


def save_layouts(layouts):
    LAYOUTS_FILE.write_text(json.dumps(layouts, indent=2), encoding="utf-8")
    _match_text_cache.clear()


def _squash(text):
    """Lower-case and drop all spaces, so 'Contra  Costa' matches 'ContraCosta'."""
    return re.sub(r"\s+", "", text or "").lower()


def ocr_words(tess, part):
    """OCR one page (or part of a page). Returns words like pdfplumber's extract_words."""
    img = part.to_image(resolution=OCR_DPI).original
    d = tess.image_to_data(img, config="--psm 6", output_type=tess.Output.DICT)
    scale = 72 / OCR_DPI
    ox, oy = part.bbox[0], part.bbox[1]
    out = []
    for i, word in enumerate(d["text"]):
        if word.strip():
            x0, y0 = d["left"][i], d["top"][i]
            out.append({"text": clean_line(word, ocr=True) or word,
                        "x0": ox + x0 * scale, "x1": ox + (x0 + d["width"][i]) * scale,
                        "top": oy + y0 * scale, "bottom": oy + (y0 + d["height"][i]) * scale})
    return out


def page_words(page, allow_ocr=True):
    """Words on a page with positions. Falls back to OCR for scanned pages (if installed)."""
    words = [{k: w[k] for k in ("text", "x0", "x1", "top", "bottom")}
             for w in page.extract_words(x_tolerance=1.5, y_tolerance=3)]
    if not words and allow_ocr:
        tess = find_tesseract()
        if tess:
            words = ocr_words(tess, page)
    for w in words:
        w["text"] = w["text"].replace("–", "-").replace("—", "-")
    return words


def group_lines(words, ytol=3.0):
    """Group words into lines (top to bottom), each line sorted left to right."""
    lines = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        mid = (w["top"] + w["bottom"]) / 2
        for ln in reversed(lines[-3:]):
            if abs(ln["mid"] - mid) <= ytol:
                ln["words"].append(w)
                break
        else:
            lines.append({"mid": mid, "words": [w]})
    out = []
    for ln in lines:
        ws = sorted(ln["words"], key=lambda w: w["x0"])
        out.append(ws)
    return out


def page_layout_data(page):
    """(page width, free words, table rows) for a page. A table row is a list of cells
    {'text', 'x0', 'x1', 'top', 'bottom'}; text that wraps inside a cell ('PSYC' / '2301') stays in that cell.
    Free words are the words that are not inside a table row."""
    words = page_words(page)
    rows = []
    try:
        tables = page.find_tables() if words else []
    except Exception:
        tables = []
    for tb in tables:
        for row in tb.rows:
            boxes = [c for c in row.cells if c]
            if len(boxes) < 2 or max(b[3] for b in boxes) - min(b[1] for b in boxes) > 90:
                continue                                  # not a normal table row (e.g. a whole-page frame)
            cells = []
            for b in boxes:
                inside = [w for w in words if b[0] <= (w["x0"] + w["x1"]) / 2 <= b[2]
                          and b[1] <= (w["top"] + w["bottom"]) / 2 <= b[3]]
                if inside:
                    cells.append({"text": " ".join(line_text(ws) for ws in group_lines(inside)),
                                  "x0": b[0], "x1": b[2], "top": b[1], "bottom": b[3], "words": inside})
            if len(cells) >= 2:
                rows.append(cells)
    used = {id(w) for r in rows for c in r for w in c["words"]}
    return page.width, [w for w in words if id(w) not in used], rows


def line_text(ws):
    return " ".join(w["text"] for w in ws)


def line_box(ws):
    return (min(w["x0"] for w in ws), min(w["top"] for w in ws),
            max(w["x1"] for w in ws), max(w["bottom"] for w in ws))


def chunk_words(ws):
    """Join words that belong together ('General Biology I') into chunks; columns stay apart."""
    chunks = []
    for w in sorted(ws, key=lambda w: w["x0"]):
        h = max(4.0, w["bottom"] - w["top"])
        if chunks and w["x0"] - chunks[-1]["x1"] <= 0.6 * h:
            c = chunks[-1]
            c["text"] += " " + w["text"]
            c["x1"] = max(c["x1"], w["x1"])
            c["top"], c["bottom"] = min(c["top"], w["top"]), max(c["bottom"], w["bottom"])
        else:
            chunks.append(dict(w))
    return chunks


def guess_role(text, taken):
    """First guess of what a chunk of a course line is (the user corrects it)."""
    t = text.strip("*#()[]")
    code = LAYOUT_CODE_RE.match(t)
    if "Course number" not in taken and code and code.group(1).upper() not in NOT_PREFIXES \
            and not normalize_term(t)[0]:
        return "Course number"
    if "Term" not in taken and normalize_term(t)[0]:
        return "Term"
    if "School" not in taken and find_school(t):
        return "School"
    if "Grade" not in taken and (is_grade(t) or re.fullmatch(r"T[ABCDP][+-]?", t.upper())
                                 or t.upper() in ("IN PROGRESS", "IP")):
        return "Grade"
    if "Dept" not in taken and "Course number" not in taken and re.fullmatch(r"[A-Z]{2,5}", t):
        return "Dept"
    if "Course number" not in taken and "Dept" in taken and re.fullmatch(r"\d{1,5}[A-Z]{0,2}", t):
        return "Course number"
    if "Hours" not in taken and NUM_RE.match(t):
        return "Hours"
    if "Title" not in taken and re.search(r"[A-Za-z]{3}", t):
        return "Title"
    return "Ignore"


def make_layout(name, school, fingerprint, chunks, roles, columns=1, col_offset=0.0,
                term_example=""):
    """Build a layout from the chunks of one taught course line and the role of each chunk."""
    bands = {}
    for c, role in zip(chunks, roles):
        b = bands.setdefault(role, [c["x0"], c["x1"]])
        b[0], b[1] = min(b[0], c["x0"]), max(b[1], c["x1"])
    layout = {"name": name, "school": school, "fingerprint": fingerprint, "columns": columns,
              "bands": [{"role": r, "x0": round(b[0] - col_offset, 1), "x1": round(b[1] - col_offset, 1)}
                        for r, b in sorted(bands.items(), key=lambda kv: kv[1][0])],
              "term_regex": ""}
    term_example = (term_example or "").strip()
    if term_example and not normalize_term(term_example)[0]:
        # a term heading the normal reader doesn't know: remember its shape (digits can change)
        layout["term_regex"] = re.sub(r"(\\\d)+|\d+", lambda m: r"\d+", re.escape(term_example))
    return layout


def layout_problems(layout):
    roles = {b["role"] for b in layout["bands"]}
    out = []
    if "Course number" not in roles:
        out.append("Course number")
    if "Hours" not in roles:
        out.append("Hours")
    return out


def _band_for(word, bands):
    """Which band a word belongs to. Text that runs on past a column (long titles) stays with the
    column on its left unless it reaches into the next column."""
    cx = (word["x0"] + word["x1"]) / 2
    for i, b in enumerate(bands):
        if b["x0"] <= cx <= b["x1"]:
            return b
    for i, b in enumerate(bands):
        slack = 6 + 0.3 * (b["x1"] - b["x0"])
        if word["x1"] >= b["x0"] - slack and word["x0"] <= b["x1"] + slack:
            if b["x0"] - slack <= cx <= b["x1"] + slack:
                return b
    left = [b for b in bands if b["x1"] < cx]
    if not left:
        return None
    b = left[-1]
    if b is bands[-1] and b["role"] != "Title" and word["x0"] - b["x1"] > 60:
        return None                                 # far right of the last column: page footer etc.
    return b


def _layout_course(parts, layout):
    """Turn the text of each band of one line into a course dict, or None."""
    code = parts.get("Course number", "").strip()
    dept = parts.get("Dept", "").strip()
    if dept:
        if not re.fullmatch(r"[A-Za-z]{2,5}", dept) or not re.fullmatch(r"\d{1,5}[A-Za-z]{0,2}\S*", code):
            return None
        prefix, number = dept.upper(), re.match(r"\d{1,5}[A-Za-z]{0,2}", code).group(0).upper()
    else:
        m = LAYOUT_CODE_RE.match(code)
        if not m:
            return None
        prefix, number = m.group(1).upper(), m.group(2).upper()
    if prefix in NOT_PREFIXES or prefix in SEASONS or re.fullmatch(r"(19|20)\d\d", number):
        return None

    credits = ""
    for n in re.findall(r"\d{1,2}(?:\.\d{1,3})?|\.\d{1,3}", parts.get("Hours", "")):
        if 0 <= float(n) <= 12:
            credits = f"{float(n):g}"
            break
    grade_txt = parts.get("Grade", "").strip()
    if not credits and not grade_txt:
        return None

    comments, transfer = [], False
    grade = grade_txt.split()[0].strip("*#()[]").upper() if grade_txt else ""
    if re.fullmatch(r"T[ABCDP][+-]?", grade):
        comments.append(f"Transfer grade {grade}")
        grade, transfer = grade[1:], True
    elif re.fullmatch(r"IN\s*PROGRESS|IP|IN|", grade_txt.upper()):
        grade = "IN PROGRESS"
    elif not is_grade(grade):
        grade = grade_txt                                   # keep what is printed; easy to fix by hand
    course = {"prefix": prefix, "code": f"{prefix} {number}",
              "title": re.sub(r"\s+", " ", parts.get("Title", "")).strip(" -:"),
              "credits": credits, "grade": grade, "comments": "; ".join(comments),
              "transfer": transfer, "term": ""}
    if parts.get("Term"):
        t, _ = normalize_term(parts["Term"])
        course["term"] = t or parts["Term"].strip()
    if parts.get("School"):
        course["school"] = find_school(parts["School"]) or parts["School"].strip()
    return course


def parse_with_layout(pdf_path, layout, default_school=None):
    """Read a PDF using a taught layout. Returns the same course dicts as parse_lines.
    Also tries the other page setting (1 or 2 columns), because one school can print both kinds."""
    taught = int(layout.get("columns") or 1)
    with pdfplumber.open(pdf_path) as pdf:
        pages = [page_layout_data(page) for page in pdf.pages]
    best = _parse_layout_pages(pages, layout, taught, default_school)
    other = _parse_layout_pages(pages, layout, 3 - taught, default_school)
    return other if len(other) > len(best) else best


def _parse_layout_pages(pages, layout, ncols, default_school=None):
    bands = sorted(layout["bands"], key=lambda b: b["x0"])
    term_re = re.compile(layout["term_regex"], re.I) if layout.get("term_regex") else None
    school = default_school or layout.get("school") or ""
    rows, term = [], ""
    for pno, (page_width, words, table_rows) in enumerate(pages, 1):
        w = page_width / ncols
        for k in range(ncols):
            off = k * w

            def in_half(x0, x1):
                return ncols == 1 or k * w <= (x0 + x1) / 2 < (k + 1) * w
            # text lines and table rows, top to bottom
            items = [(line_box(ws)[1], "line", ws) for ws in group_lines(
                [x for x in words if in_half(x["x0"], x["x1"])])]
            items += [(min(c["top"] for c in cells), "row", cells) for cells in table_rows
                      if in_half(min(c["x0"] for c in cells), max(c["x1"] for c in cells))]
            items.sort(key=lambda it: it[0])
            last = None
            for _, kind, ws in items:
                text = " ".join(x["text"] for x in ws)
                parts = {}
                for word in ws:                           # words of a line, or cells of a table row
                    rel = dict(word, x0=word["x0"] - off, x1=word["x1"] - off)
                    b = _band_for(rel, bands)
                    if b:
                        parts[b["role"]] = (parts.get(b["role"], "") + " " + word["text"]).strip()
                course = _layout_course(parts, layout)
                if course:
                    if course["term"]:
                        term = course["term"]
                    course.update(term=course["term"] or term, school=course.get("school") or school,
                                  page=pno, bbox=line_box(ws))
                    rows.append(course)
                    last = (course, ws) if kind == "line" else None
                    continue
                t = None
                if term_re:
                    m = term_re.search(text)
                    if m:
                        t = normalize_term(m.group(0))[0] or m.group(0).strip()
                if not t and kind == "line":
                    t, _ = normalize_term(text)
                if t:
                    term, last = t, None
                    continue
                # wrapped title: only title text, just below the course line
                if last and kind == "line" and set(parts) == {"Title"} and not NOISE_WORDS.search(text) \
                        and line_box(ws)[1] - line_box(last[1])[3] < 2 * (ws[0]["bottom"] - ws[0]["top"]) + 4:
                    c = last[0]
                    c["title"] = f"{c['title']} {parts['Title']}".strip()
                    c["bbox"] = union(c["bbox"], line_box(ws))
                last = None
    return rows


def match_text(pdf_path):
    """Text of the first two pages (or OCR of page 1 for a scan), for recognizing a school."""
    p = Path(pdf_path)
    try:
        key = (str(p), p.stat().st_mtime)
    except OSError:
        return ""
    if key not in _match_text_cache:
        text = ""
        try:
            with pdfplumber.open(p) as doc:
                text = " ".join((pg.extract_text() or "") for pg in doc.pages[:2])
                if len(text.strip()) < 30 and doc.pages and any(l.get("ocr") for l in load_layouts()):
                    tess = find_tesseract()
                    if tess:
                        text = " ".join(t for t, _ in ocr_lines(tess, doc.pages[0]))
        except Exception:
            pass
        _match_text_cache[key] = _squash(text)
    return _match_text_cache[key]


def find_layouts(pdf_path, layouts=None):
    """All taught layouts whose recognition text appears in this PDF (a school can have several,
    e.g. one for transfer credit and one for its own courses)."""
    layouts = load_layouts() if layouts is None else layouts
    if not layouts:
        return []
    text = match_text(pdf_path)
    hits = [l for l in layouts if _squash(l.get("fingerprint")) and _squash(l["fingerprint"]) in text]
    return sorted(hits, key=lambda l: -len(_squash(l["fingerprint"])))


def find_layout(pdf_path, layouts=None):
    hits = find_layouts(pdf_path, layouts)
    return hits[0] if hits else None


def layout_names(layouts):
    return ", ".join(f"'{l['name']}'" for l in layouts)


def _overlaps(a, b):
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def parse_with_layouts(pdf_path, layouts, default_school=None):
    rows = []
    for layout in layouts:
        for r in parse_with_layout(pdf_path, layout, default_school):
            if not any(o["page"] == r["page"] and _overlaps(o["bbox"], r["bbox"]) for o in rows):
                rows.append(r)
    rows.sort(key=lambda r: (r["page"], r["bbox"][1], r["bbox"][0]))
    return rows


def parse_pdf(pdf_path, columns=1, default_school=None, force_ocr=False, log=print,
              use_layout=True):
    """Try several extraction methods and keep the one that finds the most courses."""
    pdf_path = Path(pdf_path)
    if default_school is None:                     # school from file name, e.g. "NWV Transcript.pdf"
        file_school = find_school(pdf_path.stem.replace("_", " "))
    else:
        file_school = default_school

    best, best_method, text_chars = [], None, 0
    layouts = find_layouts(pdf_path) if use_layout else []
    if layouts:
        names = layout_names(layouts)
        try:
            best = parse_with_layouts(pdf_path, layouts, default_school)
            best_method = f"taught layout {names}"
        except Exception as e:
            log(f"  (taught layout {names} failed: {e})")
        if not best:
            log(f"  {pdf_path.name}: the taught layout {names} found no courses; using the normal reading.")
    methods = [] if best else ["ocr"] if force_ocr else ["text", "layout", "tight"]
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
    out = []
    for r in rows:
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
            "_transfer": r.get("transfer", False),
        })
    return sort_rows(out)


# ---------------------------------------------------------------------------
# DUPLICATES AND T (TRANSFER) GRADES
# ---------------------------------------------------------------------------

def course_key(row):
    """'BIOL 1406 Biology ...' -> 'BIOL1406'."""
    parts = row["Course Number & Course Name"].split(None, 2)
    return ("".join(parts[:2]) if len(parts) >= 2 else row["Course Number & Course Name"]).upper()


def title_key(row):
    parts = row["Course Number & Course Name"].split(None, 2)
    return re.sub(r"[^a-z0-9]", "", parts[2].lower()) if len(parts) > 2 else ""


def analyze_rows(rows):
    """Set row['Issue'] / row['_ignored'] for every row (row numbers = position in the list).

    - A course with a T grade (TA, TB+, ...) is ignored when the same course is also listed
      without a T (same course number, or same title and hours).
    - Two rows for the same course in the same term are duplicates; every copy after the first
      is marked "Duplicate of row N".
    Manual overrides: row['_include'] (keep a T row), row['_not_dup'] (not a duplicate).
    """
    for r in rows:
        r["Issue"], r["_ignored"] = "", False
    plain = [(n, r) for n, r in enumerate(rows, 1) if not r.get("_transfer")]
    for n, r in enumerate(rows, 1):
        if not r.get("_transfer"):
            continue
        if r.get("_include"):
            r["Issue"] = "T grade - kept"
            continue
        ck, tk = course_key(r), title_key(r)
        match = next((m for m, p in plain if course_key(p) == ck
                      or (tk and title_key(p) == tk and p["Credit Hours"] == r["Credit Hours"])), None)
        if match:
            r["_ignored"] = True
            r["Issue"] = f"Ignored (T) - see #{match}"
    seen = {}
    for n, r in enumerate(rows, 1):
        if r["_ignored"] or r.get("_not_dup"):
            continue
        term = r["Semester/Year"].strip()
        key = (course_key(r), term) if term else (course_key(r), r["Grade"].strip(), r["Credit Hours"])
        if key in seen:
            r["Issue"] = f"Duplicate of #{seen[key]}"
        else:
            seen[key] = n
    return rows


def is_duplicate(row):
    return row.get("Issue", "").startswith("Duplicate")


def active_rows(rows):
    """Rows that belong in the CSV/Excel: not ignored and not duplicates."""
    return [r for r in rows if not r.get("_ignored") and not is_duplicate(r)]


def suggest_active(rows):
    """Flag duplicates/T grades, then suggest UIW requirements using only the real courses."""
    analyze_rows(rows)
    act = active_rows(rows)
    suggest_requirements(act)
    keep = {id(r) for r in act}
    for r in rows:
        if id(r) not in keep:
            r["UIW Requirement"], r["GPA Sheet"] = "", "Not counted"
    return rows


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
        return [(d / f"{d.resolve().name or d.name} - courses.csv", files) for d, files in by_dir.items()]
    folder = pdfs[0].parent.resolve().name or pdfs[0].stem
    out = Path(output) if output else pdfs[0].parent / f"{folder} - courses.csv"
    return [(out, pdfs)]


def parse_jobs(jobs, columns=1, school=None, force_ocr=False, log=print):
    """Returns [(csv_path, output_rows)]."""
    results = []
    for out_path, group in jobs:
        rows = []
        for pdf in group:
            rows += parse_pdf(pdf, columns, school, force_ocr, log)
        results.append((out_path, suggest_active(to_output(rows))))
    return results


def excel_path_for(csv_path):
    p = Path(csv_path)
    stem = p.stem[:-len(" - courses")] if p.stem.endswith(" - courses") else p.stem
    return p.with_name(f"{stem} - BSN Articulation.xlsx")


def run_jobs(jobs, columns=1, school=None, force_ocr=False, log=print, template=None):
    for out_path, all_rows in parse_jobs(jobs, columns, school, force_ocr, log):
        out_rows = active_rows(all_rows)
        dups = sum(1 for r in all_rows if is_duplicate(r))
        ign = sum(1 for r in all_rows if r.get("_ignored"))
        if dups or ign:
            log(f"  left out {dups} duplicate row(s) and {ign} T-grade row(s) "
                f"(same course listed without T)")
        if template:
            xl = excel_path_for(out_path)
            try:
                for m in write_excel(out_rows, template, xl):
                    log("  note: " + m)
                log(f"Wrote {xl}")
            except PermissionError:
                log(f"ERROR: cannot write {xl} - is it open in Excel?")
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
# UIW BSN REQUIREMENTS + EXCEL TEMPLATE
# ---------------------------------------------------------------------------

TEMPLATE_NAME = "BSN_Articulation_Template.xlsx"
SETTINGS_FILE = Path(__file__).with_name("transcript_settings.json")
REQ_SHEET, SCI_SHEET, GPA_SHEET = "UIW BSN Requirement Review", "Science GPA", "GPA"

# Requirement rows on the "UIW BSN Requirement Review" sheet: row -> (label, science?)
REQUIREMENTS = {
    11: ("BIOL2321 Anatomy & Physiology I", True),
    12: ("BIOL2121 Anatomy & Physiology I Lab", True),
    13: ("BIOL 2322 Anatomy & Physiology II", True),
    14: ("BIOL 2122 Anatomy & Physiology II Lab", True),
    15: ("BIOL 2474 Introduction to Microbiology", True),
    16: ("BIOL 2474L Introduction to Microbiology Lab", True),
    17: ("CHEM 1320 Biological Chemistry", True),
    18: ("NUTR 2341 Introduction to Nutrition", True),
    19: ("PSYC 1301 Introduction to Psychology", False),
    20: ("PSYC 2356 Lifespan Development or PSYC 2370 and PSYC 3370 Child/Adolescent", False),
    21: ("ENGL 1311 Composition I", False),
    22: ("ENGL 1312 Composition II", False),
    23: ("DWHP 1200 Dim. Of Wellness (transfers) or FYES 1211 First Year Engagment (UIW)", False),
    24: ("MATH 2303 Intro to Probability/Statistics", False),
}
LAB_PAIRS = {11: 12, 13: 14, 15: 16}          # lecture row -> lab row

# Choices shown in the review window's "UIW Requirement" column -> template rows
REQ_OPTIONS = {"": []}
for _r, (_label, _sci) in REQUIREMENTS.items():
    if _r in LAB_PAIRS:
        _lab = LAB_PAIRS[_r]
        REQ_OPTIONS[f"{_label} + Lab (4 hr lecture/lab)"] = [_r, _lab]
    REQ_OPTIONS[_label] = [_r]
ROWS_TO_OPTION = {tuple(v): k for k, v in REQ_OPTIONS.items()}

GPA_CHOICES = ["Science GPA", "GPA", "Not counted"]
# grade -> column on the GPA sheets (row 9 headers A..L)
GRADE_COLUMN = {"A": "A", "A-": "B", "B+": "C", "B": "D", "B-": "E", "C+": "F", "C": "G",
                "C-": "H", "D+": "I", "D": "J", "D-": "K", "F": "L"}
GPA_FIRST_ROW, GPA_LAST_ROW = 10, 33


def _roman_level(text, number=""):
    t = text.lower()
    if re.search(r"\b(ii|2)\b", t):
        return 2
    if re.search(r"\b(i|1)\b", t):
        return 1
    # Texas common course numbers: BIOL 2401/2301/2101 = A&P I, 2402/2302/2102 = A&P II
    if number[-2:] in ("01", "11") and number[:1] == "2":
        return 1
    if number[-2:] in ("02", "12") and number[:1] == "2":
        return 2
    return None


def requirement_rows_for(row):
    """Rows of the template this course could fill (suggestion only)."""
    name = row["Course Number & Course Name"]
    parts = name.split(None, 2)
    number = parts[1] if len(parts) > 1 else ""
    title = parts[2] if len(parts) > 2 else name
    t = title.lower()
    dept = row["Dept"].upper()
    try:
        credits = float(row["Credit Hours"])
    except ValueError:
        credits = 0
    is_lab = bool(re.search(r"\blab(oratory)?\b", t)) or credits == 1

    def lecture_lab(lecture_row):
        lab_row = LAB_PAIRS[lecture_row]
        if is_lab:
            return [lab_row]
        if credits >= 4:
            return [lecture_row, lab_row]
        return [lecture_row]

    if ("anatomy" in t and "physiology" in t) or re.search(r"\ba\s*&\s*p\b", t):
        level = _roman_level(title, number)
        if level == 1:
            return lecture_lab(11)
        if level == 2:
            return lecture_lab(13)
        return []
    if "microbio" in t:
        return lecture_lab(15)
    if "nutrition" in t:
        return [18]
    if dept == "CHEM" and not re.search(r"\b(ii|organic)\b", t):
        return [17]
    if dept == "PSYC" and re.search(r"general psych|intro\w*\.? (to )?psych|principles of psych", t):
        return [19]
    if dept == "PSYC" and re.search(r"life ?span|development|human growth|child|adolescen", t):
        return [20]
    if dept == "ENGL" and re.search(r"composition|rhetoric|writing", t):
        level = _roman_level(title)
        return [22] if level == 2 else [21]
    if dept in ("FYE", "FYES", "DWHP") or re.search(r"first.year|wellness|learning framework", t):
        return [23]
    if re.search(r"statistic|probability", t):
        return [24]
    return []


def is_graded(grade):
    return grade.strip().upper() in GRADE_COLUMN


def suggest_requirements(rows):
    """Fill 'UIW Requirement' and 'GPA Sheet' for each row. Latest attempt wins; others noted."""
    candidates = {}                                    # template row -> [course rows]
    for row in rows:
        row["UIW Requirement"] = ""
        for r in requirement_rows_for(row):
            candidates.setdefault(r, []).append(row)

    won = {}                                           # id(course) -> [template rows]
    losers = {}                                        # template row -> [other attempts]
    for r, cands in candidates.items():
        cands = sorted(cands, key=lambda c: term_key(c["Semester/Year"]))
        best = cands[-1]
        won.setdefault(id(best), []).append(r)
        losers[r] = cands[:-1]

    science_ids = set()
    for row in rows:
        rws = tuple(sorted(won.get(id(row), [])))
        if not rws:
            continue
        row["UIW Requirement"] = ROWS_TO_OPTION.get(rws) or ROWS_TO_OPTION.get((rws[0],), "")
        notes = []
        for r in rws:
            for other in losers.get(r, []):
                if other is row:
                    continue
                note = (f"Also taken: {other['Course Number & Course Name'].split(None, 2)[0]} "
                        f"{other['Course Number & Course Name'].split(None, 2)[1]} "
                        f"({other['Grade']}, {other['Semester/Year']})")
                if note not in notes and note not in row["Comments"]:
                    notes.append(note)
                if REQUIREMENTS[r][1]:
                    science_ids.add(id(other))
            if REQUIREMENTS[r][1]:
                science_ids.add(id(row))
        if notes:
            row["Comments"] = "; ".join([c for c in [row["Comments"]] + notes if c])

    for row in rows:
        if not is_graded(row["Grade"]):
            row["GPA Sheet"] = "Not counted"
        elif id(row) in science_ids:
            row["GPA Sheet"] = "Science GPA"
        else:
            row["GPA Sheet"] = "GPA"
    return rows


def load_settings():
    import json
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_settings(**kw):
    import json
    s = load_settings()
    s.update(kw)
    try:
        SETTINGS_FILE.write_text(json.dumps(s, indent=2), encoding="utf-8")
    except OSError:
        pass


def find_template():
    for p in [load_settings().get("template"), Path(__file__).with_name(TEMPLATE_NAME),
              Path(__file__).parent / "templates" / TEMPLATE_NAME]:
        if p and Path(p).is_file():
            return Path(p)
    return None


def _restore_header_footer(template, out_path):
    """openpyxl drops headers/footers it cannot parse; copy them back from the template."""
    import zipfile

    def sheet_files(z):
        wbxml = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        targets = dict(re.findall(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
        targets.update({k: v for v, k in re.findall(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
        out = {}
        for name, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbxml):
            t = targets.get(rid, "")
            out[name] = t.lstrip("/") if t.startswith("/") else "xl/" + t
        return out

    with zipfile.ZipFile(template) as zt:
        src = {n: re.search(r"<headerFooter.*?</headerFooter>", zt.read(f).decode("utf-8"), re.S)
               for n, f in sheet_files(zt).items()}
    src = {n: m.group(0) for n, m in src.items() if m}
    if not src:
        return
    with zipfile.ZipFile(out_path) as zo:
        files = {i.filename: zo.read(i.filename) for i in zo.infolist()}
        targets = sheet_files(zo)
    changed = False
    for name, hf in src.items():
        f = targets.get(name)
        if not f or f not in files:
            continue
        xml = files[f].decode("utf-8")
        if "<headerFooter" in xml:
            continue
        m = re.search(r"<pageSetup[^>]*/>|<pageSetup.*?</pageSetup>", xml, re.S) or \
            re.search(r"<pageMargins[^>]*/>", xml)
        if not m:
            continue
        files[f] = (xml[:m.end()] + hf + xml[m.end():]).encode("utf-8")
        changed = True
    if changed:
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zo:
            for name, data in files.items():
                zo.writestr(name, data)


def write_excel(rows, template, out_path):
    """Fill a copy of the BSN articulation template. Returns a list of warnings."""
    import warnings
    try:
        import openpyxl
        from openpyxl.comments import Comment
    except ImportError:
        raise RuntimeError("Excel export needs openpyxl:  py -m pip install openpyxl")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(template)
    for name in (REQ_SHEET, SCI_SHEET, GPA_SHEET):
        if name not in wb.sheetnames:
            raise RuntimeError(f"The template has no sheet named '{name}'.")
    msgs = []

    # --- requirement review sheet ---
    ws = wb[REQ_SHEET]
    filled = {}
    for r in REQUIREMENTS:
        for col in "BCDEFG":
            ws[f"{col}{r}"].value = None
    for row in rows:
        rws = REQ_OPTIONS.get(row.get("UIW Requirement", ""), [])
        for r in rws:
            if r in filled:
                prev = ws[f"G{r}"].value or ""
                ws[f"G{r}"].value = "; ".join(x for x in [prev, "Also assigned: " +
                                                          row["Course Number & Course Name"]] if x)
                continue
            filled[r] = row
            ws[f"B{r}"].value = row["Course Number & Course Name"]
            ws[f"C{r}"].value = row["Semester/Year"]
            ws[f"D{r}"].value = row["School"]
            try:
                hrs = float(row["Credit Hours"])
                hrs = int(hrs) if hrs.is_integer() else hrs
            except ValueError:
                hrs = row["Credit Hours"] or None
            comment = row["Comments"]
            if len(rws) == 2 and r == rws[1]:              # lab row of a combined 4-hr course
                hrs = None
                comment = f"Lab included in {row['Course Number & Course Name'].split(None, 2)[0]} " \
                          f"{row['Course Number & Course Name'].split(None, 2)[1]} " \
                          f"({row['Credit Hours']} hrs, see row above)"
            ws[f"E{r}"].value = hrs
            ws[f"F{r}"].value = row["Grade"]
            ws[f"G{r}"].value = comment or None
    missing = [REQUIREMENTS[r][0] for r in REQUIREMENTS if r not in filled]
    if missing:
        msgs.append(f"{len(missing)} UIW requirement(s) have no course: " + "; ".join(missing))

    # "2nd Grade?" column on the Science GPA sheet (row T10 = requirement row 11)
    sci = wb[SCI_SHEET]
    for r, row in filled.items():
        if REQUIREMENTS[r][1]:
            others = re.findall(r"Also taken: [^;]*?\(([^,]+), ([^)]+)\)", row.get("Comments", ""))
            if others:
                sci[f"W{r - 1}"].value = ", ".join(f"{g} ({t})" for g, t in others)

    # --- GPA sheets: one row per course, hours under the grade column ---
    for sheet_name, which in ((SCI_SHEET, "Science GPA"), (GPA_SHEET, "GPA")):
        ws = wb[sheet_name]
        for rr in range(GPA_FIRST_ROW, GPA_LAST_ROW + 1):
            for col in GRADE_COLUMN.values():
                ws[f"{col}{rr}"].value = None
                ws[f"{col}{rr}"].comment = None
        rr, count = GPA_FIRST_ROW, 0
        for row in rows:
            if row.get("GPA Sheet") != which:
                continue
            grade = row["Grade"].strip().upper()
            if grade not in GRADE_COLUMN:
                msgs.append(f"{sheet_name}: skipped {row['Course Number & Course Name']} "
                            f"(grade '{row['Grade']}' has no grade points)")
                continue
            try:
                hrs = float(row["Credit Hours"])
            except ValueError:
                msgs.append(f"{sheet_name}: skipped {row['Course Number & Course Name']} (no credit hours)")
                continue
            hrs = int(hrs) if hrs.is_integer() else hrs
            cell = ws[f"{GRADE_COLUMN[grade]}{rr}"]
            label = f"{row['Course Number & Course Name']} - {row['Semester/Year']} ({grade}, {hrs} hrs)"
            if cell.value:                                  # past row 33: add into the last row
                cell.value = cell.value + hrs
                cell.comment = Comment(cell.comment.text + "\n" + label, "transcript_to_csv")
            else:
                cell.value = hrs
                cell.comment = Comment(label, "transcript_to_csv")
            count += 1
            if rr < GPA_LAST_ROW:
                rr += 1
            if count == GPA_LAST_ROW - GPA_FIRST_ROW + 2:
                msgs.append(f"{sheet_name}: more than {GPA_LAST_ROW - GPA_FIRST_ROW + 1} courses - "
                            f"extra courses were added into row {GPA_LAST_ROW}")

    wb.calculation.fullCalcOnLoad = True            # Excel recalculates the GPA formulas on open
    wb.save(out_path)
    _restore_header_footer(template, out_path)
    return msgs


# ---------------------------------------------------------------------------
# WINDOWS (open when the script is run with no arguments)
# ---------------------------------------------------------------------------

class PdfViewer:
    """Scrollable PDF page view with zoom / page buttons and an optional highlighted line."""

    def __init__(self, parent, hint="", empty_text="", min_fit_zoom=1.2, on_teach=None):
        import tkinter as tk
        from tkinter import ttk
        self.tk = tk
        self.view = {"pdf": None, "page": 1, "bbox": None, "zoom": 1.6, "pages": 1, "photo": None,
                     "fit": True}
        self.cache, self.sizes = {}, {}
        self.empty_text = empty_text
        self.min_fit_zoom = min_fit_zoom
        self.on_teach, self.teach = on_teach, None

        self.title_lbl = ttk.Label(parent, text=hint)
        self.title_lbl.pack(fill="x")
        bar = ttk.Frame(parent)
        bar.pack(fill="x", pady=(2, 0))
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, pady=(4, 0))
        c = self.canvas = tk.Canvas(frame, background="#808080", highlightthickness=0)
        vs = ttk.Scrollbar(frame, orient="vertical", command=c.yview)
        hs = ttk.Scrollbar(frame, orient="horizontal", command=c.xview)
        c.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        c.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        for txt, cmd in [("Zoom -", lambda: self.zoom(0.8)), ("Zoom +", lambda: self.zoom(1.25)),
                         ("Fit width", self.fit), ("< Page", lambda: self.flip(-1)),
                         ("Page >", lambda: self.flip(1)), ("Open PDF", self.open_pdf)]:
            ttk.Button(bar, text=txt, command=cmd, width=len(txt)).pack(side="left", padx=1)
        if on_teach:
            ttk.Button(bar, text="Teach layout...", command=self.start_teach).pack(side="left", padx=(8, 1))

        c.bind("<MouseWheel>", self._on_wheel)
        c.bind("<Button-4>", lambda e: c.yview_scroll(-3, "units"))   # Linux
        c.bind("<Button-5>", lambda e: c.yview_scroll(3, "units"))
        self._resize = {"id": None, "w": 0}
        c.bind("<Configure>", self._on_resize)
        if hint:
            c.create_text(20, 20, anchor="nw", fill="white", text=hint)

    # -- page loading (cached) --
    def _page_size(self, pdf, page):
        if (pdf, page) not in self.sizes:
            with pdfplumber.open(pdf) as doc:
                pg = doc.pages[page - 1]
                self.sizes[(pdf, page)] = (pg.width, pg.height, len(doc.pages))
        return self.sizes[(pdf, page)]

    def _page_image(self, pdf, page, res):
        key = (pdf, page, res)
        if key not in self.cache:
            if len(self.cache) > 40:                      # keep memory in check
                self.cache.clear()
            with pdfplumber.open(pdf) as doc:
                self.cache[key] = doc.pages[page - 1].to_image(resolution=res).original.convert("RGB")
        return self.cache[key]

    def render(self, scroll=True):
        from PIL import Image, ImageDraw, ImageTk
        v, c = self.view, self.canvas
        c.delete("all")
        if not v["pdf"]:
            c.create_text(20, 20, anchor="nw", fill="white", text=self.empty_text)
            self.title_lbl.config(text="")
            return
        try:
            pw, _, v["pages"] = self._page_size(v["pdf"], v["page"])
            if v["fit"]:                                   # fit page width to the panel
                c.update_idletasks()
                v["zoom"] = max(self.min_fit_zoom, min(4.0, (c.winfo_width() - 6) / pw))
                if pw > 1500:                              # oversized scans: just fit
                    v["zoom"] = max(0.3, (c.winfo_width() - 6) / pw)
            res = int(72 * v["zoom"])
            v["zoom"] = res / 72
            img = self._page_image(v["pdf"], v["page"], res).copy()
        except Exception as e:
            c.create_text(20, 20, anchor="nw", fill="white", text=f"Cannot show PDF: {e}")
            return
        z, bb = v["zoom"], v["bbox"]
        if bb:
            overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
            d = ImageDraw.Draw(overlay)
            box = (bb[0] * z - 4, bb[1] * z - 3, bb[2] * z + 4, bb[3] * z + 3)
            d.rectangle(box, fill=(255, 220, 0, 90), outline=(230, 0, 0, 255), width=3)
            img = Image.alpha_composite(img.convert("RGBA"), overlay)
        v["photo"] = ImageTk.PhotoImage(img)
        c.create_image(0, 0, anchor="nw", image=v["photo"])
        c.configure(scrollregion=(0, 0, img.width, img.height))
        if self.teach:
            self._draw_teach()
        else:
            self.title_lbl.config(text=f"{Path(v['pdf']).name}   -   page {v['page']} of {v['pages']}")
        if scroll and bb:
            c.update_idletasks()
            c.yview_moveto(max(0, (bb[1] * z - c.winfo_height() / 3) / img.height))
            c.xview_moveto(max(0, (bb[0] * z - 20) / img.width))
        elif scroll:
            c.yview_moveto(0)
            c.xview_moveto(0)

    def show(self, pdf, page=1, bbox=None):
        pdf = str(pdf) if pdf else None
        if self.teach and pdf != self.teach["pdf"]:
            self.end_teach()
        if pdf != self.view["pdf"]:
            self.view["fit"] = True                        # new PDF: start at fit-width
        self.view.update(pdf=pdf, page=page or 1, bbox=bbox)
        self.render()

    def zoom(self, f):
        self.view["zoom"] = max(0.3, min(4.0, self.view["zoom"] * f))
        self.view["fit"] = False
        self.render()

    def fit(self):
        self.view["fit"] = True
        self.render()

    def flip(self, step):
        v = self.view
        if v["pdf"]:
            v["page"] = max(1, min(v["pages"], v["page"] + step))
            v["bbox"] = None
            self.render()

    def open_pdf(self):
        if self.view["pdf"] and hasattr(os, "startfile"):
            os.startfile(self.view["pdf"])

    def _on_wheel(self, e):
        if e.state & 0x4:                                  # Ctrl + wheel = zoom
            self.zoom(1.1 if e.delta > 0 else 0.9)
        else:
            self.canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")

    # -- teaching a layout: drag a box around one course line, then say what each part is --
    ROLE_COLORS = {"Course number": "#d62728", "Dept": "#ff7f0e", "Title": "#1f77b4", "Hours": "#2ca02c",
                   "Grade": "#9467bd", "Term": "#8c564b", "School": "#e377c2", "Ignore": "#7f7f7f"}

    def _to_pdf(self, e):
        z = self.view["zoom"]
        return self.canvas.canvasx(e.x) / z, self.canvas.canvasy(e.y) / z

    def _teach_hint(self, text):
        self.title_lbl.config(text=text, foreground="#c00000")

    def start_teach(self):
        from tkinter import messagebox
        if not self.view["pdf"]:
            messagebox.showinfo("Teach a layout", "Show the PDF first (click it in the list), then click "
                                "Teach layout.", parent=self.canvas)
            return
        if self.teach:
            return
        self.teach = {"stage": "box", "start": None, "box": None, "pdf": self.view["pdf"],
                      "page": self.view["page"]}
        c = self.canvas
        c.config(cursor="crosshair")
        c.bind("<ButtonPress-1>", self._t_press)
        c.bind("<B1-Motion>", self._t_drag)
        c.bind("<ButtonRelease-1>", self._t_release)
        c.bind("<Escape>", lambda e: self.end_teach())
        c.focus_set()
        self.view["bbox"] = None
        self.render(scroll=False)
        self._teach_hint("TEACH A LAYOUT: drag a box around ONE course line (Esc = cancel)")

    def end_teach(self):
        t, self.teach = self.teach, None
        if not t:
            return
        if t.get("dlg") is not None:
            try:
                t["dlg"].destroy()
            except Exception:
                pass
        c = self.canvas
        for ev in ("<ButtonPress-1>", "<B1-Motion>", "<ButtonRelease-1>", "<Escape>"):
            c.unbind(ev)
        c.config(cursor="")
        self.title_lbl.config(foreground="")
        self.render(scroll=False)

    def _t_press(self, e):
        t = self.teach
        x, y = self._to_pdf(e)
        if t["stage"] == "box":
            t["start"], t["box"] = (x, y), None
        elif t.get("pick"):                               # picking a heading / school text line
            self._t_pick(x, y)
        else:                                             # click a part: next role
            for i, ch in enumerate(t.get("chunks", [])):
                if ch["x0"] - 2 <= x <= ch["x1"] + 2 and ch["top"] - 3 <= y <= ch["bottom"] + 3:
                    var = t["role_vars"][i]
                    var.set(ROLES[(ROLES.index(var.get()) + 1) % len(ROLES)])
                    break

    def _t_drag(self, e):
        t = self.teach
        if t["stage"] == "box" and t["start"]:
            x, y = self._to_pdf(e)
            t["box"] = (min(t["start"][0], x), min(t["start"][1], y),
                        max(t["start"][0], x), max(t["start"][1], y))
            self._draw_teach()

    def _t_release(self, e):
        from tkinter import messagebox
        t = self.teach
        if t["stage"] != "box" or not t.get("box"):
            return
        bx = t["box"]
        if bx[2] - bx[0] < 10 or bx[3] - bx[1] < 3:
            return
        t["page"] = self.view["page"]
        t["rows"] = []
        self.canvas.config(cursor="watch")
        self.canvas.update_idletasks()
        try:
            with pdfplumber.open(t["pdf"]) as doc:
                page = doc.pages[t["page"] - 1]
                t["page_w"] = page.width
                t["words"] = page_words(page)
                t["rows"] = page_layout_data(page)[2]
                t["ocr"] = not page.extract_words()
                if t["page"] != 1:
                    t["first_words"] = page_layout_data(doc.pages[0])[1]       # not table cells
                else:
                    t["first_words"] = page_layout_data(page)[1]
        except Exception as ex:
            messagebox.showerror("Teach a layout", f"Could not read this page:\n{ex}", parent=self.canvas)
            self.end_teach()
            return
        finally:
            self.canvas.config(cursor="crosshair")
        inside = [w for w in t["words"]
                  if bx[0] <= (w["x0"] + w["x1"]) / 2 <= bx[2] and bx[1] <= (w["top"] + w["bottom"]) / 2 <= bx[3]]
        if not inside:
            msg = ("There is no text in that box." if t["words"] else
                   "This page has no text (it is a scanned picture). Install OCR first - see README.md.")
            messagebox.showinfo("Teach a layout", msg + "\n\nDrag a box around one course line.",
                                parent=self.canvas)
            t["box"] = None
            self._draw_teach()
            if not t["words"]:
                self.end_teach()
            return
        row = self._t_table_row(bx)
        if row:                                           # a table row: one part per cell
            t["chunks"] = [{k: c[k] for k in ("text", "x0", "x1", "top", "bottom")} for c in row]
        else:
            line = max(group_lines(inside), key=len)      # several lines in the box: use the fullest
            t["chunks"] = chunk_words(line)
        t["stage"] = "assign"
        self._teach_dialog()

    def _t_table_row(self, bx):
        """The table row the box covers most (if the box is on a ruled table)."""
        best, best_cover = None, 0.0
        for cells in self.teach.get("rows", []):
            top, bottom = min(c["top"] for c in cells), max(c["bottom"] for c in cells)
            overlap = min(bottom, bx[3]) - max(top, bx[1])
            cover = overlap / max(1.0, min(bottom - top, bx[3] - bx[1]))
            if cover > 0.5 and cover > best_cover:
                best, best_cover = cells, cover
        return best

    def _t_lines(self, words):
        return [(line_text(ws), line_box(ws)) for ws in group_lines(words)]

    def _t_pick(self, x, y):
        t = self.teach
        var, what = t.pop("pick")
        words = t["words"] if self.view["page"] == t["page"] else []
        if self.view["page"] != t["page"]:
            try:
                with pdfplumber.open(t["pdf"]) as doc:
                    words = page_words(doc.pages[self.view["page"] - 1])
            except Exception:
                words = []
        for text, b in self._t_lines(words):
            if b[1] - 3 <= y <= b[3] + 3 and b[0] - 30 <= x <= b[2] + 30:
                # the words near the click (a heading line can also hold other columns)
                near = [w for ws in group_lines(words) if line_box(ws) == b for w in chunk_words(ws)
                        if w["x0"] - 30 <= x <= w["x1"] + 30]
                var.set(near[0]["text"] if near else text)
                break
        self._teach_hint("Now say what each coloured part is (or click a part on the PDF to change it).")
        t["dlg"].deiconify()
        t["dlg"].lift()

    def _draw_teach(self):
        c, t = self.canvas, self.teach
        c.delete("teach")
        if not t or self.view["pdf"] != t["pdf"] or self.view["page"] != t["page"]:
            return
        z = self.view["zoom"]
        if t["stage"] == "box" and t.get("box"):
            b = t["box"]
            c.create_rectangle(b[0] * z, b[1] * z, b[2] * z, b[3] * z, outline="#c00000", width=2,
                               dash=(5, 3), tags="teach")
        short = {"Course number": "No.", "Hours": "Hrs", "Ignore": "-"}
        for i, (ch, var) in enumerate(zip(t.get("chunks", []), t.get("role_vars", []))):
            col = self.ROLE_COLORS.get(var.get(), "#7f7f7f")
            c.create_rectangle(ch["x0"] * z - 2, ch["top"] * z - 2, ch["x1"] * z + 2, ch["bottom"] * z + 2,
                               outline=col, width=3, tags="teach")
            above = i % 2 == 0                            # alternate above / below so labels don't overlap
            c.create_text(ch["x0"] * z, (ch["top"] * z - 4) if above else (ch["bottom"] * z + 4),
                          anchor="sw" if above else "nw", text=short.get(var.get(), var.get()), fill=col,
                          font=("Segoe UI", 9, "bold"), tags="teach")

    def _teach_dialog(self):
        import tkinter as tk
        from tkinter import messagebox, ttk
        t = self.teach
        top = self.canvas.winfo_toplevel()
        dlg = t["dlg"] = tk.Toplevel(top)
        dlg.title("Teach a layout")
        dlg.transient(top)
        dlg.protocol("WM_DELETE_WINDOW", self.end_teach)
        dlg.bind("<Escape>", lambda e: self.end_teach())
        f = ttk.Frame(dlg, padding=10)
        f.pack(fill="both", expand=True)

        ttk.Label(f, text="1. What is each part of the course line?", font=("Segoe UI", 10, "bold")) \
            .grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(f, foreground="gray", text="Pick from the lists, or click a part on the PDF to change it. "
                  "Course number and Hours are needed.\nIf the department (BIOL) is printed in its own "
                  "column, mark it Dept. Mark extra columns (points, level, ...) Ignore.") \
            .grid(row=1, column=0, columnspan=3, sticky="w")
        taken, t["role_vars"] = set(), []
        r = 2
        for ch in t["chunks"]:
            role = guess_role(ch["text"], taken)
            if role != "Ignore":
                taken.add(role)
            var = tk.StringVar(value=role)
            t["role_vars"].append(var)
            sw = tk.Label(f, width=2, background=self.ROLE_COLORS[role])
            sw.grid(row=r, column=0, sticky="ns", pady=1)
            e = ttk.Entry(f, width=34)
            e.insert(0, ch["text"])
            e.state(["readonly"])
            e.grid(row=r, column=1, sticky="we", padx=4, pady=1)
            cb = ttk.Combobox(f, values=ROLES, textvariable=var, state="readonly", width=16)
            cb.grid(row=r, column=2, sticky="w", pady=1)
            var.trace_add("write", lambda *a, v=var, s=sw: (
                s.config(background=self.ROLE_COLORS.get(v.get(), "#7f7f7f")), self._draw_teach()))
            r += 1

        # term heading: nearest line above the box that looks like a term
        above = [(text, b) for text, b in self._t_lines(t["words"]) if b[3] <= t["chunks"][0]["top"] + 1]
        term_guess = ""
        for text, b in reversed(above):
            if normalize_term(text)[0] or (re.search(r"\b(term|semester|session|quarter)\b", text, re.I)
                                           and re.search(r"\d", text)):
                term_guess = text
                break
        # school + recognition text: first line on page 1 that names a school
        first_lines = [text for text, _ in self._t_lines(t["first_words"])]
        # only a confident guess (a short school-name line at the top); otherwise the user clicks it
        fp_guess = next((x for x in first_lines[:8] if find_school(x) and len(x.split()) <= 6), "")
        school_guess = find_school(fp_guess) or find_school(Path(t["pdf"]).stem.replace("_", " ")) or ""
        # side-by-side pages? (other text at the same height in the other half of the page)
        bx, half = t["box"], t["page_w"] / 2
        in_left = bx[2] <= half + 10
        in_right = bx[0] >= half - 10
        mid = (t["chunks"][0]["top"] + t["chunks"][0]["bottom"]) / 2
        other = [w for w in t["words"] if abs((w["top"] + w["bottom"]) / 2 - mid) < 3
                 and ((in_left and w["x0"] > half) or (in_right and w["x1"] < half))]
        two_guess = (in_left or in_right) and len(other) >= 2

        def pick(var, what):
            t["pick"] = (var, what)
            dlg.withdraw()
            self._teach_hint(f"Click the {what} on the PDF")

        term_var = tk.StringVar(value=term_guess)
        fp_var = tk.StringVar(value=fp_guess)
        school_var = tk.StringVar(value=school_guess)
        two_var = tk.BooleanVar(value=two_guess)

        ttk.Label(f, text="2. A term heading (e.g. 'Fall 2023'), if the term is not on the course line:",
                  font=("Segoe UI", 10, "bold")).grid(row=r, column=0, columnspan=3, sticky="w", pady=(10, 0))
        r += 1
        ttk.Entry(f, textvariable=term_var, width=34).grid(row=r, column=1, sticky="we", padx=4)
        ttk.Button(f, text="Click it on the PDF",
                   command=lambda: pick(term_var, "term heading")).grid(row=r, column=2, sticky="w")
        r += 1
        ttk.Label(f, text="3. Text printed on EVERY transcript from this school (used to recognize them):",
                  font=("Segoe UI", 10, "bold")).grid(row=r, column=0, columnspan=3, sticky="w", pady=(10, 0))
        r += 1
        ttk.Label(f, foreground="gray", text="For example the school name or address - NOT the student's "
                  "name or ID.").grid(row=r, column=0, columnspan=3, sticky="w")
        r += 1
        ttk.Entry(f, textvariable=fp_var, width=34).grid(row=r, column=1, sticky="we", padx=4)
        ttk.Button(f, text="Click it on the PDF",
                   command=lambda: pick(fp_var, "school name / header text")).grid(row=r, column=2, sticky="w")
        r += 1
        ttk.Label(f, text="School (goes in the School column):").grid(row=r, column=0, columnspan=2,
                                                                     sticky="w", pady=(10, 0))
        r += 1
        ttk.Entry(f, textvariable=school_var, width=34).grid(row=r, column=1, sticky="we", padx=4)
        r += 1
        ttk.Checkbutton(f, text="Pages are printed in 2 columns (side by side)", variable=two_var) \
            .grid(row=r, column=1, columnspan=2, sticky="w", pady=(6, 0))
        r += 1
        result = ttk.Label(f, text="", foreground="#1a5fb4", justify="left", wraplength=520)
        result.grid(row=r + 1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        def build():
            roles = [v.get() for v in t["role_vars"]]
            ncols = 2 if two_var.get() else 1
            off = half if (ncols == 2 and in_right) else 0.0
            school = school_var.get().strip()
            fp = re.sub(r"\s+", " ", fp_var.get()).strip()
            term_example = "" if "Term" in roles else term_var.get()
            layout = make_layout(school or fp[:40] or Path(t["pdf"]).stem, school, fp, t["chunks"], roles,
                                 columns=ncols, col_offset=off, term_example=term_example)
            layout["ocr"] = bool(t.get("ocr"))
            return layout

        def test():
            layout = build()
            missing = layout_problems(layout)
            if missing:
                result.config(text="Please mark: " + " and ".join(missing), foreground="#c00000")
                return None
            dlg.config(cursor="watch")
            dlg.update_idletasks()
            try:
                rows = parse_with_layout(t["pdf"], layout)
            except Exception as ex:
                result.config(text=f"Could not test: {ex}", foreground="#c00000")
                return None
            finally:
                dlg.config(cursor="")
            if not rows:
                result.config(text="This layout finds NO courses in this PDF. Check the parts above.",
                              foreground="#c00000")
                return layout
            sample = "\n".join(f"  {x['code']}  {x['title'][:30]}  |  {x['term'] or '(no term)'}  |  "
                               f"{x['credits'] or '?'} hrs  |  {x['grade']}" for x in rows[:4])
            result.config(text=f"This layout finds {len(rows)} courses in this PDF, e.g.:\n{sample}",
                          foreground="#1a5fb4")
            return layout

        def save():
            layout = test()
            if not layout:
                return
            fp = layout["fingerprint"]
            if len(_squash(fp)) < 5:
                messagebox.showwarning("Teach a layout", "Type (or click) text printed on every transcript "
                                       "from this school, e.g. the school name.", parent=dlg)
                return
            if _squash(fp) not in match_text(t["pdf"]):
                messagebox.showwarning("Teach a layout", f"'{fp}' is not found on the first pages of this "
                                       "PDF, so it can't be used to recognize it. Pick other text.", parent=dlg)
                return
            layouts = load_layouts()
            same = [l for l in layouts if l["name"].lower() == layout["name"].lower()
                    or _squash(l["fingerprint"]) == _squash(fp)]
            if same:
                ans = messagebox.askyesnocancel(
                    "Teach a layout", f"There is already a layout for these transcripts "
                    f"({layout_names(same)}).\n\nYES = keep it and ADD this one too (e.g. this is a different "
                    f"table on the same transcript, like transfer credit vs. the school's own courses)\n"
                    f"NO = REPLACE the old one with this one", parent=dlg)
                if ans is None:
                    return
                if ans:
                    names = {l["name"].lower() for l in layouts}
                    base, n = layout["name"], 2
                    while layout["name"].lower() in names:
                        layout["name"], n = f"{base} ({n})", n + 1
                    same = []
            layouts = [l for l in layouts if l not in same] + [layout]
            try:
                save_layouts(layouts)
            except OSError as ex:
                messagebox.showerror("Teach a layout", f"Could not save the layout:\n{ex}", parent=dlg)
                return
            pdf = t["pdf"]
            self.end_teach()
            if self.on_teach:
                self.on_teach(pdf, layout)

        btns = ttk.Frame(f)
        btns.grid(row=r, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Button(btns, text="Test", command=test).pack(side="left")
        ttk.Button(btns, text="Save layout", command=save).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", command=self.end_teach).pack(side="left")
        f.columnconfigure(1, weight=1)

        self._teach_hint("Now say what each coloured part is (or click a part on the PDF to change it).")
        self._draw_teach()
        dlg.update_idletasks()
        # put the dialog beside the PDF, not on top of it
        x = max(0, self.canvas.winfo_rootx() - dlg.winfo_reqwidth() - 10)
        dlg.geometry(f"+{x}+{max(0, self.canvas.winfo_rooty())}")

    def _on_resize(self, e):                               # re-fit the page when the panel changes size
        if abs(e.width - self._resize["w"]) < 20:
            return
        self._resize["w"] = e.width
        if self._resize["id"]:
            self.canvas.after_cancel(self._resize["id"])
        if self.view["fit"] and self.view["pdf"]:
            self._resize["id"] = self.canvas.after(250, self.render)


UNOFFICIAL_RE = re.compile(r"\bun-?official\b", re.I)


def pdf_flag(pdf):
    """Quick look at a PDF for the file list: 'unofficial', 'scanned' or ''."""
    try:
        with pdfplumber.open(pdf) as doc:
            text = " ".join((p.extract_text() or "") for p in doc.pages[:2])
    except Exception:
        return "unreadable"
    if len(text.strip()) < 30:
        return "scanned"
    return "unofficial" if UNOFFICIAL_RE.search(text) else ""


def open_review(root, results, log=print, pdf_lists=None):
    """Review window: editable table on the left, source PDF with the row highlighted on the right."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    win = tk.Toplevel(root)
    win.title("CSV preview - check and edit the courses, then Save CSV and/or Create Excel")
    win.geometry("1500x850")
    try:
        win.state("zoomed")              # maximized on Windows
    except tk.TclError:
        pass

    style = ttk.Style(win)
    style.configure("Review.Treeview", rowheight=24, background="white", fieldbackground="white",
                    bordercolor="#c0c0c0", borderwidth=1)
    style.configure("Review.Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#e8e8e8",
                    relief="raised")
    style.map("Review.Treeview", background=[("selected", "#cce4f7")], foreground=[("selected", "black")])

    # tk.PanedWindow (not ttk) so each side has a minimum width and can never collapse to nothing
    paned = tk.PanedWindow(win, orient="horizontal", sashwidth=8, sashrelief="raised",
                           background="#a0a0a0")
    paned.pack(fill="both", expand=True)
    left = ttk.Frame(paned, padding=4)
    right = ttk.Frame(paned, padding=4)
    paned.add(left, minsize=450, stretch="always")
    paned.add(right, minsize=300, stretch="always")

    # ---------------- PDF viewer ----------------
    pv = PdfViewer(right, hint="Click a course row to see where it came from",
                   empty_text="This row was added by hand - there is no source line.",
                   on_teach=lambda pdf, layout: after_teach(pdf, layout))
    view = pv.view

    def show_source(row):
        pdf, page, bbox = row.get("_src") or (None, None, None)
        pv.show(pdf, page or 1, bbox)

    # ---------------- tables (one tab per CSV) ----------------
    nb = ttk.Notebook(left)
    nb.pack(fill="both", expand=True)
    tabs = []      # each: dict(path, rows, tree, items{iid: row}, dirty)
    widths = {"Dept": 50, "Course Number & Course Name": 290, "Semester/Year": 100, "School": 165,
              "Credit Hours": 55, "Grade": 80, "Comments": 100, "Source": 120,
              "UIW Requirement": 230, "GPA Sheet": 90, "Issue": 150}
    headings = {"Course Number & Course Name": "Course", "Semester/Year": "Term", "Credit Hours": "Hrs",
                "UIW Requirement": "UIW Requirement (click)", "GPA Sheet": "GPA Sheet (click)"}
    menu_cols = {"UIW Requirement": list(REQ_OPTIONS), "GPA Sheet": GPA_CHOICES}
    cols = FIELDS + list(menu_cols) + ["Source", "#", "Issue"]
    display = ["#", "Dept", "Course Number & Course Name", "Semester/Year", "School", "Credit Hours",
               "Grade", "Issue", "UIW Requirement", "GPA Sheet", "Comments", "Source"]
    widths["#"] = 36

    def row_tags(row, index):
        if row.get("_ignored"):
            return ("ignored",)
        if is_duplicate(row):
            return ("dup",)
        if missing_fields(row):
            return ("missing",)
        return ("odd",) if index % 2 else ("even",)
    status = ttk.Label(left, text="")

    def src_label(row):
        pdf, page, _ = row.get("_src") or (None, None, None)
        return f"{Path(pdf).name} p{page}" if pdf else "(added)"

    def fill(tab, keep=None):
        tree = tab["tree"]
        tree.delete(*tree.get_children())
        tab["items"] = {}
        analyze_rows(tab["rows"])
        for n, row in enumerate(tab["rows"], 1):
            iid = tree.insert("", "end", values=[row.get(f, "") for f in FIELDS + list(menu_cols)]
                              + [src_label(row), n, row.get("Issue", "")], tags=row_tags(row, n))
            tab["items"][iid] = row
            if row is keep:
                tree.selection_set(iid)
                tree.see(iid)
        update_status()

    def current():
        return tabs[nb.index(nb.select())] if tabs else None

    def refresh_issues(tab):
        """Re-check duplicates / T grades after an edit, without rebuilding the table."""
        tree = tab["tree"]
        kids = tree.get_children()
        analyze_rows([tab["items"][i] for i in kids])
        for n, iid in enumerate(kids, 1):
            row = tab["items"][iid]
            tree.set(iid, "Issue", row.get("Issue", ""))
            tree.item(iid, tags=row_tags(row, n))
        update_status()

    def update_status():
        tab = current()
        if not tab:
            return
        act = active_rows(tab["rows"])
        miss = sum(1 for r in act if missing_fields(r))
        dups = sum(1 for r in tab["rows"] if is_duplicate(r))
        ign = sum(1 for r in tab["rows"] if r.get("_ignored"))
        msg = f"{len(act)} courses"
        if dups:
            msg += f"   |   {dups} DUPLICATE row(s) in red"
        if ign:
            msg += f"   |   {ign} T-grade row(s) ignored (grey)"
        if miss:
            msg += f"   |   {miss} rows in yellow are missing information"
        done = {r for row in act for r in REQ_OPTIONS.get(row.get("UIW Requirement", ""), [])}
        msg += f"   |   UIW requirements filled: {len(done)} of {len(REQUIREMENTS)}"
        if tab["dirty"]:
            msg += "   |   unsaved changes"
        status.config(text=msg)

    def auto_gpa_sheet(row):
        if not is_graded(row.get("Grade", "")):
            return "Not counted"
        rws = REQ_OPTIONS.get(row.get("UIW Requirement", ""), [])
        return "Science GPA" if any(REQUIREMENTS[r][1] for r in rws) else "GPA"

    # Typing one of these in a row also changes it in every other row from the same PDF
    # that had the same old value (e.g. a blank or wrong School).
    per_pdf_fields = ("School",)

    def same_pdf_rows(tab, iid):
        pdf = (tab["items"][iid].get("_src") or (None,))[0]
        if not pdf:
            return []
        return [i for i in tab["tree"].get_children()
                if i != iid and (tab["items"][i].get("_src") or (None,))[0] == pdf]

    def flash(msg):
        win.after(50, lambda: status.config(text=msg))     # after any pending status refresh
        win.after(6000, update_status)

    def set_value(tab, iid, field, value, spread=True):
        row = tab["items"][iid]
        old = row.get(field, "")
        if old == value:
            return
        row[field] = value
        if field in ("UIW Requirement", "Grade"):          # keep GPA Sheet in step
            row["GPA Sheet"] = auto_gpa_sheet(row)
            tab["tree"].set(iid, "GPA Sheet", row["GPA Sheet"])
        tab["dirty"] = True
        tab["tree"].set(iid, field, value)
        refresh_issues(tab)
        if spread and field in per_pdf_fields:
            others = [i for i in same_pdf_rows(tab, iid) if tab["items"][i].get(field, "") == old]
            for i in others:
                set_value(tab, i, field, value, spread=False)
            if others:
                pdf = Path(row["_src"][0]).name
                flash(f"{field} also changed on {len(others)} other row(s) from {pdf}")

    def copy_to_pdf(tab, iid, field):
        value = tab["items"][iid].get(field, "")
        others = same_pdf_rows(tab, iid)
        for i in others:
            set_value(tab, i, field, value, spread=False)
        flash(f"{headings.get(field, field)} set to '{value}' on {len(others)} other row(s)")

    def on_right_click(e, tab):
        tree = tab["tree"]
        iid = tree.identify_row(e.y)
        if not iid or tree.identify_region(e.x, e.y) != "cell":
            return
        field = display[int(tree.identify_column(e.x)[1:]) - 1]
        tree.selection_set(iid)
        tree.focus(iid)
        menu = tk.Menu(win, tearoff=0)
        if field in FIELDS or field in menu_cols:
            menu.add_command(label="Edit this cell",
                             command=lambda: begin_edit(tab, iid, cols.index(field)))
        others = same_pdf_rows(tab, iid)
        if field in FIELDS + list(menu_cols) and field != "Course Number & Course Name":
            value = tab["items"][iid].get(field, "")
            pdf = Path(tab["items"][iid]["_src"][0]).name if others else ""
            if others:
                menu.add_command(
                    label=f"Copy {headings.get(field, field)} '{value or '(blank)'}' to all "
                          f"{len(others)} other rows from {pdf}",
                    command=lambda: copy_to_pdf(tab, iid, field))
            else:
                menu.add_command(label="(no other rows from this PDF)", state="disabled")
        row = tab["items"][iid]

        def set_flag(key, val):
            row[key] = val
            if key in ("_include", "_not_dup") and val:
                row["GPA Sheet"] = auto_gpa_sheet(row)
                tab["tree"].set(iid, "GPA Sheet", row["GPA Sheet"])
            tab["dirty"] = True
            refresh_issues(tab)

        if row.get("_ignored"):
            menu.add_separator()
            menu.add_command(label="Keep this T-grade row anyway",
                             command=lambda: set_flag("_include", True))
        elif row.get("_transfer") and row.get("_include"):
            menu.add_separator()
            menu.add_command(label="Ignore this T-grade row again",
                             command=lambda: set_flag("_include", False))
        if is_duplicate(row):
            menu.add_separator()
            menu.add_command(label="Delete this duplicate row", command=lambda: delete_rows(tab))
            menu.add_command(label="Not a duplicate - keep both", command=lambda: set_flag("_not_dup", True))
        pdf = (row.get("_src") or (None,))[0]
        if pdf:
            menu.add_separator()
            add_reread_items(menu, tab, pdf, prefix=f"Re-read {Path(pdf).name} ")
            menu.add_command(label=f"Teach a layout from {Path(pdf).name}...",
                             command=lambda: teach_from(pdf))
        try:
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            menu.grab_release()

    # ---------------- re-read one PDF with different settings ----------------
    READ_MODES = [("as 1 column (normal)", 1, False), ("as 2 columns (side-by-side pages)", 2, False),
                  ("with OCR (scanned PDF)", 1, True), ("with OCR, 2 columns", 2, True)]
    busy = {"on": False}

    def add_reread_items(menu, tab, pdf, prefix="", extras=False):
        current_mode = tab["read_as"].get(str(pdf))           # only known after a re-read here
        layout = find_layouts(pdf)
        if layout:
            mark = "  (current)" if current_mode == "layout" else ""
            menu.add_command(label=f"{prefix}with the taught layout {layout_names(layout)}{mark}",
                             command=lambda: reread(tab, pdf, 1, False, True))
            menu.add_separator()
        for label, ncols, ocr in READ_MODES:
            mark = "  (current)" if (ncols, ocr) == current_mode else ""
            if layout:
                label += " - without the taught layout"
            menu.add_command(label=f"{prefix}{label}{mark}",
                             command=lambda n=ncols, o=ocr: reread(tab, pdf, n, o))
        if extras:
            menu.add_separator()
            menu.add_command(label="Show this PDF", command=lambda: pv.show(pdf, 1))
            menu.add_command(label="Teach a layout from this PDF...", command=lambda: teach_from(pdf))

    def teach_from(pdf):
        pv.show(pdf, view["page"] if view.get("pdf") == str(pdf) else 1)
        pv.start_teach()

    def after_teach(pdf, layout):
        tab = current()
        if tab and pdf not in tab["pdfs"]:
            tab = next((t for t in tabs if pdf in t["pdfs"]), tab)
        if not tab:
            return
        if messagebox.askyesno("Layout saved", f"Layout '{layout['name']}' is saved. PDFs that contain\n"
                               f"'{layout['fingerprint']}'\nare read with it from now on.\n\n"
                               f"Re-read {Path(pdf).name} with it now?", parent=win):
            if tab is not current():
                nb.select(tabs.index(tab))
            reread(tab, pdf, 1, False, True, confirm=False)

    def reread(tab, pdf, ncols, ocr, use_layout=False, confirm=True):
        if busy["on"]:
            messagebox.showinfo("Please wait", "Another PDF is still being read.", parent=win)
            return
        end_edit(tab, save=True)
        pdf = str(pdf)
        old = [r for r in tab["rows"] if (r.get("_src") or (None,))[0] == pdf]
        if use_layout:
            layout = find_layouts(pdf)
            how = f"with the taught layout {layout_names(layout)}" if layout else "with the taught layout"
        else:
            how = [lbl for lbl, n, o in READ_MODES if (n, o) == (ncols, ocr)][0]
        if confirm and old and not messagebox.askyesno(
                "Re-read PDF", f"Re-read {Path(pdf).name} {how}?\n\nIts {len(old)} row(s) in the preview "
                f"will be replaced. Changes you made to those rows are lost; other rows are kept.",
                parent=win):
            return
        if ocr and not find_tesseract():
            messagebox.showerror("OCR not installed", "OCR is not installed on this computer - see "
                                 "'Scanned PDFs (OCR)' in README.md.", parent=win)
            return
        busy["on"] = True
        status.config(text=f"Reading {Path(pdf).name} {how} ... please wait")
        notes = []

        def work():
            try:
                new = parse_pdf(pdf, ncols, None, ocr, log=notes.append, use_layout=use_layout)
                err = None
            except Exception as e:                     # damaged PDF, OCR problem, ...
                new, err = [], e
            win.after(0, lambda: finish(new, err))

        def finish(new, err):
            busy["on"] = False
            if err:
                messagebox.showerror("Re-read PDF", f"Could not read {Path(pdf).name}:\n{err}", parent=win)
                update_status()
                return
            if not new:
                detail = "\n".join(n.strip() for n in notes) or "No course lines were recognized."
                messagebox.showwarning("Re-read PDF", f"No courses found in {Path(pdf).name} {how}.\n\n"
                                       f"{detail}\n\nThe preview was not changed.", parent=win)
                update_status()
                return
            new_rows = to_output(new)
            # keep a School you typed for this PDF if the new read found none
            schools = {r["School"] for r in old if r["School"]}
            if len(schools) == 1:
                for r in new_rows:
                    if not r["School"]:
                        r["School"] = next(iter(schools))
            kept = [r for r in tab["rows"] if (r.get("_src") or (None,))[0] != pdf]
            # suggest requirements for the new rows only; leave the other rows as they are
            copies = [dict(r) for r in kept] + [dict(r) for r in new_rows]
            suggest_active(copies)
            for r, c in zip(new_rows, copies[len(kept):]):
                r.update({k: c[k] for k in ("UIW Requirement", "GPA Sheet", "Comments")})
            tab["rows"] = sort_rows(kept + new_rows)
            tab["read_as"][pdf] = "layout" if use_layout else (ncols, ocr)
            tab["dirty"] = True
            fill(tab, keep=new_rows[0])
            show_source(new_rows[0])
            msg = f"{Path(pdf).name} re-read {how}: {len(new_rows)} courses (was {len(old)})"
            log(msg)
            flash(msg)

        import threading
        threading.Thread(target=work, daemon=True).start()

    def choose(tab, iid, field):
        tree = tab["tree"]
        tree.see(iid)
        tree.update_idletasks()
        box = tree.bbox(iid, field)
        menu = tk.Menu(win, tearoff=0)
        cur = tab["items"][iid].get(field, "")
        for opt in menu_cols[field]:
            menu.add_radiobutton(label=opt or "(none)", value=opt,
                                 variable=tk.StringVar(win, value=cur),
                                 command=lambda o=opt: set_value(tab, iid, field, o))
        x = tree.winfo_rootx() + (box[0] if box else 0)
        y = tree.winfo_rooty() + (box[1] + box[3] if box else 0)
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    editor = {"w": None}

    def begin_edit(tab, iid, col):
        end_edit(tab, save=True)
        tree = tab["tree"]
        if col >= len(FIELDS):
            if col < len(cols) and cols[col] in menu_cols:
                choose(tab, iid, cols[col])
            return                                         # Source column is not editable
        tree.see(iid)
        tree.update_idletasks()
        box = tree.bbox(iid, cols[col])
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
            order = [cols.index(c) for c in display if c in FIELDS]
            begin_edit(tab, iid, order[(order.index(col) + step) % len(order)])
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
            set_value(tab, iid, field, value)
        e.destroy()
        tab["tree"].focus_set()
        update_status()

    def add_row(tab):
        sel = tab["tree"].selection()
        base = tab["items"][sel[0]] if sel else {}
        row = {f: "" for f in FIELDS}
        row["UIW Requirement"], row["GPA Sheet"] = "", "Not counted"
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
            gaps = missing_fields(row) if not row.get("_ignored") else []
            if gaps:
                tree.selection_set(iid)
                tree.see(iid)
                show_source(row)
                begin_edit(tab, iid, FIELDS.index(gaps[0]))
                return
        messagebox.showinfo("All filled", "No rows are missing information.", parent=win)

    def remove_duplicates(tab, confirm=True):
        dups = [r for r in tab["rows"] if is_duplicate(r)]
        if not dups:
            if confirm:
                messagebox.showinfo("Duplicates", "There are no duplicate rows.", parent=win)
            return
        if confirm and not messagebox.askyesno(
                "Remove duplicates", f"Delete the {len(dups)} duplicate row(s) marked in red?\n"
                "(The first copy of each course is kept.)", parent=win):
            return
        doomed = {id(r) for r in dups}
        tab["rows"] = [r for r in tab["rows"] if id(r) not in doomed]
        tab["dirty"] = True
        fill(tab)
        flash(f"Removed {len(dups)} duplicate row(s)")

    def check_duplicates(tab):
        """Before saving. Returns False if the user cancels."""
        dups = sum(1 for r in tab["rows"] if is_duplicate(r))
        if not dups:
            return True
        ans = messagebox.askyesnocancel(
            "Duplicates", f"{dups} row(s) are marked as DUPLICATES (red).\n\n"
            "Yes = remove them, then save\nNo = save them anyway\nCancel = go back and check",
            parent=win)
        if ans is None:
            return False
        if ans:
            remove_duplicates(tab, confirm=False)
        else:                                               # keep them: treat as not duplicates
            for r in tab["rows"]:
                if is_duplicate(r):
                    r["_not_dup"] = True
            fill(tab)
        return True

    def rows_to_write(tab):
        return [r for r in tab["rows"] if not r.get("_ignored")]

    def save(tab, ask=True):
        end_edit(tab, save=True)
        if not check_duplicates(tab):
            return False
        path = tab["path"]
        if ask:
            chosen = filedialog.asksaveasfilename(parent=win, title="Save CSV as", defaultextension=".csv",
                                                  initialdir=str(Path(path).parent),
                                                  initialfile=Path(path).name, filetypes=[("CSV", "*.csv")])
            if not chosen:
                return False
            path = tab["path"] = Path(chosen)
            nb.tab(tabs.index(tab), text=path.name)
        out_rows = rows_to_write(tab)
        miss = sum(1 for r in out_rows if missing_fields(r))
        try:
            write_csv(out_rows, path)
        except PermissionError:
            messagebox.showerror("Cannot save", f"{path}\n\nis open in another program (Excel?). "
                                                f"Close it and save again.", parent=win)
            return False
        tab["dirty"] = False
        update_status()
        note = f"  ({miss} rows still missing information)" if miss else ""
        ign = len(tab["rows"]) - len(out_rows)
        if ign:
            note += f"  ({ign} ignored T-grade row(s) left out)"
        log(f"Saved {len(out_rows)} courses to {path}{note}")
        status.config(text=f"Saved to {path}{note}")
        return True

    def rematch(tab):
        if not messagebox.askyesno("Auto-match", "Re-suggest the UIW Requirement and GPA Sheet for "
                                   "every course? Your manual choices in those two columns will be "
                                   "replaced.", parent=win):
            return
        suggest_active(tab["rows"])
        tab["dirty"] = True
        fill(tab)

    def save_excel(tab, out=None):
        end_edit(tab, save=True)
        if not check_duplicates(tab):
            return
        template = find_template()
        if not template:
            messagebox.showinfo("Excel template", f"Please locate the blank template "
                                f"({TEMPLATE_NAME}). It will be remembered next time.", parent=win)
            t = filedialog.askopenfilename(parent=win, title="Locate the BSN articulation template",
                                           filetypes=[("Excel", "*.xlsx")])
            if not t:
                return
            template = Path(t)
            save_settings(template=str(template))
        if out is None:
            default = excel_path_for(tab["path"])
            out = filedialog.asksaveasfilename(parent=win, title="Create Excel - save as",
                                               defaultextension=".xlsx", initialdir=str(default.parent),
                                               initialfile=default.name, filetypes=[("Excel", "*.xlsx")])
        if not out:
            return
        if Path(out).resolve() == Path(template).resolve():
            messagebox.showerror("Save Excel", "That is the blank template - choose another name.",
                                 parent=win)
            return
        try:
            msgs = write_excel(rows_to_write(tab), template, out)
        except PermissionError:
            messagebox.showerror("Cannot save", f"{out}\n\nis open in Excel. Close it and save again.",
                                 parent=win)
            return
        except Exception as e:
            messagebox.showerror("Save Excel", f"Could not fill the template:\n{e}", parent=win)
            return
        log(f"Saved Excel to {out}")
        for m in msgs:
            log("  note: " + m)
        text = f"Saved:\n{out}"
        if msgs:
            text += "\n\nNotes:\n- " + "\n- ".join(msgs)
        if hasattr(os, "startfile"):
            if messagebox.askyesno("Excel saved", text + "\n\nOpen it now?", parent=win):
                os.startfile(out)
        else:
            messagebox.showinfo("Excel saved", text, parent=win)

    def save_all():
        for tab in tabs:
            if not save(tab, ask=False):
                return

    for n_job, (out_path, rows) in enumerate(results):
        frame = ttk.Frame(nb)
        nb.add(frame, text=Path(out_path).name)
        tree = ttk.Treeview(frame, columns=cols, displaycolumns=display, show="headings",
                            selectmode="extended", style="Review.Treeview")
        for c in cols:
            tree.heading(c, text=headings.get(c, c))
            tree.column(c, width=widths[c], minwidth=widths[c] if c != "Source" else 40,
                        stretch=(c == "Course Number & Course Name"),
                        anchor="center" if c in ("#", "Credit Hours", "Grade") else "w")
        tree.tag_configure("even", background="white")
        tree.tag_configure("odd", background="#f2f6fb")
        tree.tag_configure("missing", background="#fff3b0")
        tree.tag_configure("dup", background="#f6c5c5")
        tree.tag_configure("ignored", background="#e9e9e9", foreground="#8c8c8c")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        pdf_list = [str(p) for p in pdf_lists[n_job]] if pdf_lists else \
            list(dict.fromkeys(r["_src"][0] for r in rows if r.get("_src") and r["_src"][0]))
        tab = {"path": Path(out_path), "rows": rows, "tree": tree, "items": {}, "dirty": False,
               "pdfs": pdf_list, "read_as": {}}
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
            col = cols.index(display[int(tree.identify_column(e.x)[1:]) - 1])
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
        tree.bind("<Button-3>", lambda e, tab=tab: on_right_click(e, tab))     # right-click
        tree.bind("<Button-2>", lambda e, tab=tab: on_right_click(e, tab))     # (Mac)
        fill(tab)

    nb.bind("<<NotebookTabChanged>>", lambda e: update_status())

    status.pack(fill="x", pady=(4, 0))
    btns = ttk.Frame(left)
    btns.pack(fill="x", pady=4)
    ttk.Button(btns, text="Next missing info", command=lambda: next_missing(current())).pack(side="left")
    ttk.Button(btns, text="Add row", command=lambda: add_row(current())).pack(side="left", padx=4)
    ttk.Button(btns, text="Delete row(s)", command=lambda: delete_rows(current())).pack(side="left")
    ttk.Button(btns, text="Re-sort", command=lambda: resort(current())).pack(side="left", padx=4)
    ttk.Button(btns, text="Remove duplicates",
               command=lambda: remove_duplicates(current())).pack(side="left", padx=(0, 4))
    ttk.Button(btns, text="Auto-match requirements",
               command=lambda: rematch(current())).pack(side="left")

    reread_btn = ttk.Menubutton(btns, text="Re-read / teach a PDF \u25be")
    reread_menu = tk.Menu(reread_btn, tearoff=0)
    reread_btn["menu"] = reread_menu

    def build_reread_menu():
        reread_menu.delete(0, "end")
        tab = current()
        if not tab:
            return
        shown = view.get("pdf")
        pdfs_here = sorted(tab["pdfs"], key=lambda p: p != shown)    # PDF on screen first
        if not pdfs_here:
            reread_menu.add_command(label="(no PDFs)", state="disabled")
        for p in pdfs_here:
            count = sum(1 for r in tab["rows"] if (r.get("_src") or (None,))[0] == p)
            sub = tk.Menu(reread_menu, tearoff=0)
            add_reread_items(sub, tab, p, extras=True)
            label = f"{Path(p).name}  ({count} courses)" + ("  - on screen" if p == shown else "")
            reread_menu.add_cascade(label=label, menu=sub)
    reread_menu.configure(postcommand=build_reread_menu)
    reread_btn.pack(side="left", padx=4)

    def save_both(tab):
        if save(tab):                                      # asks where to save the CSV
            save_excel(tab, out=str(excel_path_for(tab["path"])))

    style.configure("Big.TButton", font=("Segoe UI", 11, "bold"), padding=(14, 6))
    savebar = ttk.LabelFrame(left, text="When the preview looks right", padding=6)
    savebar.pack(fill="x", pady=(2, 4))
    ttk.Button(savebar, text="Save CSV", style="Big.TButton",
               command=lambda: save(current())).pack(side="left")
    ttk.Button(savebar, text="Create Excel", style="Big.TButton",
               command=lambda: save_excel(current())).pack(side="left", padx=8)
    ttk.Button(savebar, text="Save CSV + Create Excel", style="Big.TButton",
               command=lambda: save_both(current())).pack(side="left")
    if len(tabs) > 1:
        ttk.Button(savebar, text="Save ALL CSVs", command=save_all).pack(side="right")
    ttk.Label(left, foreground="gray",
              text="Click a row: shows it in the PDF.  Double-click a cell, or press Enter/F2: edit.  "
                   "Tab: next cell.  Esc: cancel.\nRed = duplicate, grey = ignored T grade (right-click for options).  Typing a School fills it in for the whole PDF.  "
                   "Right-click a cell to copy it to every row from the same PDF, or to re-read that PDF "
                   "as 2 columns.\nDouble-click UIW Requirement / GPA Sheet to pick from a list.  "
                   "Ctrl+mouse wheel on the PDF: zoom.", justify="left").pack(fill="x")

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
    def place_sash(tries=0):
        # wait until Windows has given the (maximized) window its real size
        w = win.winfo_width()
        if w < 600 and tries < 30:
            win.after(100, place_sash, tries + 1)
            return
        paned.sash_place(0, max(450, int(w * 0.58)), 1)   # table 58% / PDF 42%
    win.after(200, place_sash)

    first = tabs[0] if tabs else None
    if first and first["tree"].get_children():
        iid = first["tree"].get_children()[0]
        first["tree"].selection_set(iid)
        first["tree"].focus(iid)
        first["tree"].focus_set()
    return win


def run_gui(initial=None):
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Transcript PDF to CSV  (offline)")
    root.geometry("1400x780")
    pdfs = []
    flags = {}                        # Path -> "unofficial" / "scanned" / "unreadable" / "" / None(checking)

    paned = tk.PanedWindow(root, orient="horizontal", sashwidth=8, sashrelief="raised",
                           background="#a0a0a0")
    paned.pack(fill="both", expand=True)
    frm = ttk.Frame(paned, padding=10)
    viewer_frame = ttk.Frame(paned, padding=6)
    paned.add(frm, minsize=560, stretch="always")
    paned.add(viewer_frame, minsize=300, stretch="always")
    pv = PdfViewer(viewer_frame, hint="Click a PDF in the list to preview it here.", min_fit_zoom=0.3,
                   on_teach=lambda pdf, layout: after_teach(pdf, layout))
    layout_of = {}                    # Path -> name of the taught layout that reads it

    # "Unofficial processing" turns the UNOFFICIAL check off (remembered between runs)
    unofficial_mode = tk.BooleanVar(value=bool(load_settings().get("unofficial_mode", False)))
    header = ttk.Label(frm, text="")
    header.grid(row=0, column=0, columnspan=4, sticky="w")
    list_frame = ttk.Frame(frm)
    list_frame.grid(row=1, column=0, columnspan=4, sticky="nsew")
    lb = tk.Listbox(list_frame, selectmode="extended", height=10, activestyle="none",
                    exportselection=False, selectbackground="#9cc8f0", selectforeground="black")
    lb_scroll = ttk.Scrollbar(list_frame, orient="vertical", command=lb.yview)
    lb.configure(yscrollcommand=lb_scroll.set)
    lb.pack(side="left", fill="both", expand=True)
    lb_scroll.pack(side="right", fill="y")

    LABELS = {"unofficial": "UNOFFICIAL?  ", "scanned": "[scanned]  ", "unreadable": "[can't open]  ",
              None: "[checking...]  ", "": ""}
    COLORS = {"unofficial": ("#c00000", "#fde2e2"), "scanned": ("#7a5a00", "#fff6d6"),
              "unreadable": ("#c00000", "#fde2e2")}

    def refresh(keep=()):
        bypass = unofficial_mode.get()
        lb.delete(0, "end")
        for i, p in enumerate(pdfs):
            flag = flags.get(p)
            if bypass and flag == "unofficial":
                flag = ""                                  # unofficial processing: don't flag
            lay = f"[layout: {layout_of[p]}]  " if layout_of.get(p) else ""
            lb.insert("end", f"{LABELS.get(flag, '')}{lay}{p.name}      ({p.parent})")
            if flag in COLORS:
                lb.itemconfig(i, foreground=COLORS[flag][0], background=COLORS[flag][1])
            if p in keep:
                lb.selection_set(i)
        if bypass:
            unoff_btn.pack_forget()
            header.config(text="Transcript PDFs (click one to preview it)   -   UNOFFICIAL PROCESSING: "
                               "unofficial transcripts are accepted", foreground="#1a5fb4")
            root.title("Transcript PDF to CSV  (offline)  -  UNOFFICIAL PROCESSING")
        else:
            if not unoff_btn.winfo_ismapped():
                unoff_btn.pack(side="left", after=clear_btn, padx=(0, 4))
            n_unoff = sum(1 for p in pdfs if flags.get(p) == "unofficial")
            unoff_btn.config(text=f"Remove UNOFFICIAL ({n_unoff})")
            unoff_btn.state(["!disabled"] if n_unoff else ["disabled"])
            header.config(text="Transcript PDFs (click one to preview it; red = says UNOFFICIAL):",
                          foreground="")
            root.title("Transcript PDF to CSV  (offline)")

    def check_flags(new):
        """Look inside newly added PDFs (in the background) for the word 'unofficial'."""
        for p in new:
            flags.setdefault(p, None)

        def work():
            layouts = load_layouts()
            for p in new:
                if flags.get(p) is None:
                    flags[p] = pdf_flag(p)
                layout_of[p] = ", ".join(l["name"] for l in find_layouts(p, layouts))
            root.after(0, lambda: refresh(keep=[pdfs[i] for i in lb.curselection() if i < len(pdfs)]))
        threading.Thread(target=work, daemon=True).start()

    def recheck_layouts():
        layout_of.clear()
        check_flags(list(pdfs))

    def after_teach(pdf, layout):
        log(f"Saved layout '{layout['name']}': PDFs containing '{layout['fingerprint']}' are now read "
            f"with it. Click 'Convert and preview' to use it.")
        recheck_layouts()

    def manage_layouts():
        dlg = tk.Toplevel(root)
        dlg.title("Taught layouts")
        dlg.transient(root)
        f = ttk.Frame(dlg, padding=10)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="A PDF that contains a layout's text is read with that layout.\n"
                          "To teach a new one: click a PDF in the list, then 'Teach layout...' above the PDF.",
                  justify="left").pack(anchor="w")
        box = tk.Listbox(f, width=90, height=10, exportselection=False)
        box.pack(fill="both", expand=True, pady=6)

        def fill_box():
            box.delete(0, "end")
            for l in load_layouts():
                cols = ", 2 columns" if int(l.get("columns") or 1) == 2 else ""
                box.insert("end", f"{l['name']}   -   recognized by '{l['fingerprint']}'{cols}")
            if not box.size():
                box.insert("end", "(no layouts taught yet)")

        def delete():
            layouts = load_layouts()
            sel = box.curselection()
            if not sel or sel[0] >= len(layouts):
                return
            l = layouts[sel[0]]
            if messagebox.askyesno("Delete layout", f"Delete the layout '{l['name']}'?", parent=dlg):
                save_layouts([x for x in layouts if x is not l])
                fill_box()
                recheck_layouts()
        fill_box()
        b = ttk.Frame(f)
        b.pack(fill="x")
        ttk.Button(b, text="Delete selected", command=delete).pack(side="left")
        ttk.Button(b, text="Close", command=dlg.destroy).pack(side="right")

    def on_pick(e=None):
        sel = lb.curselection()
        if sel and sel[-1] < len(pdfs):
            pv.show(pdfs[sel[-1]])
    lb.bind("<<ListboxSelect>>", on_pick)

    last_dir = {"d": None}

    def add_files():
        files = filedialog.askopenfilenames(title="Add transcript PDFs (Ctrl+click to pick several)",
                                            initialdir=last_dir["d"],
                                            filetypes=[("PDF files", "*.pdf")])
        new = []
        for f in files:
            p = Path(f)
            if p not in pdfs:
                pdfs.append(p)
                new.append(p)
        if files:
            last_dir["d"] = str(Path(files[0]).parent)
        refresh()
        check_flags(new)

    def add_folder():
        d = filedialog.askdirectory(title="Add every PDF in a folder (and its subfolders)",
                                    initialdir=last_dir["d"])
        if d:
            last_dir["d"] = d
            new = [p for p in collect_pdfs([d], recursive=True) if p not in pdfs]
            pdfs.extend(new)
            refresh()
            check_flags(new)

    def remove_sel(e=None):
        sel = lb.curselection()
        if not sel:
            return
        for i in reversed(sel):
            pdfs.pop(i)
        refresh()
        if pdfs:                                   # select the next file so you can keep going
            nxt = min(sel[0], len(pdfs) - 1)
            lb.selection_set(nxt)
            lb.see(nxt)
            on_pick()
        else:
            pv.show(None)
    lb.bind("<Delete>", remove_sel)

    def remove_unofficial():
        bad = [p for p in pdfs if flags.get(p) == "unofficial"]
        if bad and messagebox.askyesno(
                "Remove unofficial", f"Remove these {len(bad)} PDF(s) from the list?\n\n"
                + "\n".join(p.name for p in bad[:15]) + ("\n..." if len(bad) > 15 else "")):
            pdfs[:] = [p for p in pdfs if p not in bad]
            refresh()
            pv.show(None)

    def clear():
        pdfs.clear()
        refresh()
        pv.show(None)

    btns = ttk.Frame(frm)
    btns.grid(row=2, column=0, columnspan=4, sticky="w", pady=4)
    ttk.Button(btns, text="Add PDFs...", command=add_files).pack(side="left")
    ttk.Button(btns, text="Add folder...", command=add_folder).pack(side="left", padx=4)
    ttk.Button(btns, text="Remove selected", command=remove_sel).pack(side="left")
    clear_btn = ttk.Button(btns, text="Clear list", command=clear)
    clear_btn.pack(side="left", padx=4)
    unoff_btn = ttk.Button(btns, text="Remove UNOFFICIAL (0)", command=remove_unofficial)
    unoff_btn.pack(side="left", padx=(0, 4))

    def toggle_unofficial():
        save_settings(unofficial_mode=unofficial_mode.get())
        refresh(keep=[pdfs[i] for i in lb.curselection() if i < len(pdfs)])
    ttk.Checkbutton(btns, text="Unofficial processing (skip the UNOFFICIAL check)",
                    variable=unofficial_mode, command=toggle_unofficial).pack(side="left", padx=(8, 0))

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
        jobs = make_jobs(list(pdfs), group.get())
        conv_btn.state(["disabled"])
        cols = 2 if two_col.get() else 1
        school = school_var.get().strip() or None

        def work():
            try:
                results = parse_jobs(jobs, cols, school, ocr_var.get(), log)
                log("Opening the preview...")
                root.after(0, lambda: open_review(root, results, log,
                                                  pdf_lists=[grp for _, grp in jobs]))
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
    ttk.Style(root).configure("Big.TButton", font=("Segoe UI", 11, "bold"), padding=(14, 6))
    conv_btn = ttk.Button(act, text="Convert and preview", style="Big.TButton", command=convert)
    conv_btn.pack(side="left")
    ttk.Button(act, text="Save extracted text (troubleshoot selected PDF)",
               command=save_text).pack(side="left", padx=6)
    ttk.Button(act, text="Taught layouts...", command=manage_layouts).pack(side="left")
    ocr_ok = "OCR available" if find_tesseract() else "OCR not installed"
    ttk.Label(act, text=ocr_ok, foreground="gray").pack(side="right")

    new = [p for p in collect_pdfs(initial or [], recursive=True) if p not in pdfs]   # dropped files
    pdfs.extend(new)
    refresh()
    check_flags(new)

    def place_sash(tries=0):
        w = root.winfo_width()
        if w < 600 and tries < 30:
            root.after(100, place_sash, tries + 1)
            return
        paned.sash_place(0, max(560, int(w * 0.5)), 1)
    root.after(200, place_sash)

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
    ap.add_argument("--excel", nargs="?", const="auto", metavar="TEMPLATE",
                    help="also fill the BSN articulation Excel template "
                         f"(default: {TEMPLATE_NAME} next to this script)")
    ap.add_argument("--dump-text", action="store_true",
                    help="print the text extracted from the PDF (for troubleshooting)")
    ap.add_argument("--batch", action="store_true",
                    help="no window: write the CSV straight away")
    args = ap.parse_args()

    # Without batch options, always open the window (any PDFs given are pre-loaded).
    batch = (args.batch or args.output or args.excel or args.dump_text or args.separate
             or args.group != "all")
    if not batch:
        run_gui(args.inputs)
        return

    pdfs = collect_pdfs(args.inputs, args.recursive)
    if not pdfs:
        sys.exit("No PDF files found.")

    if args.dump_text:
        for pdf in pdfs:
            dump_text(pdf, args.columns, force_ocr=args.ocr)
        return

    group = "pdf" if args.separate else args.group
    template = None
    if args.excel:
        template = find_template() if args.excel == "auto" else Path(args.excel)
        if not template or not template.is_file():
            sys.exit(f"Excel template not found. Put {TEMPLATE_NAME} next to this script "
                     f"or pass its path: --excel \"C:\\path\\to\\template.xlsx\"")
    run_jobs(make_jobs(pdfs, group, args.output), args.columns, args.school, args.ocr,
             template=template)


if __name__ == "__main__":
    main()
