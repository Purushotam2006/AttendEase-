"""Flexible reader for the student roster sheets (.xlsx / .xlsm / .csv).

It copes with: title rows above the header, any header wording (Name, Student Name, Name of the
Student, Candidate, ...), serial-number columns, Roll No./Department/Year/Email columns in any
order, several sheets in one workbook, sheets without a header row, and a Year column or sheet
names such as "2nd Year" (so one combined file can hold every year).
"""
import csv
import re

import openpyxl

YEAR_TOKENS = {
    "1": "1st Year", "1st": "1st Year", "i": "1st Year", "first": "1st Year",
    "2": "2nd Year", "2nd": "2nd Year", "ii": "2nd Year", "second": "2nd Year",
    "3": "3rd Year", "3rd": "3rd Year", "iii": "3rd Year", "third": "3rd Year",
    "4": "4th Year", "4th": "4th Year", "iv": "4th Year", "fourth": "4th Year",
}
DEPT_CODES = {"CSE", "CST", "CAI", "ECE", "CAM", "CSC", "CSD", "EEE", "CIVIL", "CAD"}
DEPT_ALIASES = {
    "AI": "CAI", "AIML": "CAM", "AI&ML": "CAM", "AI & ML": "CAM", "CS": "CSC", "DS": "CSD",
    "AI&DS": "CAD", "AI & DS": "CAD", "AIDS": "CAD", "CIV": "CIVIL",
    "COMPUTER SCIENCE AND ENGINEERING": "CSE", "COMPUTER SCIENCE & ENGINEERING": "CSE",
    "COMPUTER SCIENCE AND TECHNOLOGY": "CST", "COMPUTER SCIENCE & TECHNOLOGY": "CST",
    "ARTIFICIAL INTELLIGENCE": "CAI",
    "ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING": "CAM", "ARTIFICIAL INTELLIGENCE & MACHINE LEARNING": "CAM",
    "ARTIFICIAL INTELLIGENCE AND DATA SCIENCE": "CAD", "ARTIFICIAL INTELLIGENCE & DATA SCIENCE": "CAD",
    "COMPUTER SCIENCE": "CSC", "DATA SCIENCE": "CSD",
    "COMPUTER SCIENCE AND ENGINEERING (DATA SCIENCE)": "CSD",
    "ELECTRONICS AND COMMUNICATION ENGINEERING": "ECE", "ELECTRONICS & COMMUNICATION ENGINEERING": "ECE",
    "ELECTRICAL AND ELECTRONICS ENGINEERING": "EEE", "ELECTRICAL & ELECTRONICS ENGINEERING": "EEE",
    "CIVIL ENGINEERING": "CIVIL",
}
ROLL_HEADERS = {"roll no", "roll number", "rollno", "roll", "roll num", "regd no", "reg no", "regd", "registration number",
                "registration no", "hall ticket no", "hall ticket number", "htno", "admission no", "admission number",
                "id no", "student id", "enrollment no", "enrolment no"}
DEPT_HEADERS = {"department", "dept", "dept name", "department name", "branch", "dept code", "department code", "course",
                "specialization", "program", "programme"}
EMAIL_HEADERS = {"email", "email address", "student email", "student email address", "e mail", "mail id", "email id", "mail"}
NAME_HEADERS = {"name", "student name", "student full name", "full name", "student s name", "studentname", "name of student",
                "name of the student", "student names", "candidate name", "learner name", "student", "students", "names",
                "candidate", "learner", "volunteer name", "volunteer"}
SERIAL_HEADERS = {"s no", "sno", "sl no", "slno", "sr no", "serial no", "serial number", "s no."}
STATUS_HEADERS = {"status", "student status", "remarks"}
LEFT_WORDS = ("dropout", "drop out", "discontinued", "left college", "passed out", "passedout", "pass out", "passout", "alumni")
NOT_NAME_WORDS = ("father", "mother", "parent", "guardian", "college", "department", "dept", "event", "branch",
                  "user", "file", "sheet", "mentor", "faculty", "teacher", "class", "section")
NON_NAME_VALUES = {"name", "roll no", "roll number", "email", "s no", "sno", "sl no", "serial no", "id", "year", "class",
                   "branch", "department", "dept", "total", "present", "absent"}


def norm(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value if value is not None else "").strip().lower()).strip()


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.sub(r"\s+", " ", str(value)).strip()


def parse_year(value):
    """Map '2', '2nd Year', 'II', 'Second' ... to '2nd Year'; '' if not recognised."""
    for tok in re.findall(r"[a-z0-9]+", str(value or "").lower()):
        if tok in YEAR_TOKENS:
            return YEAR_TOKENS[tok]
    return ""


def normalize_dept(value):
    v = re.sub(r"\s+", " ", str(value or "")).strip().upper()
    if not v:
        return ""
    for cand in (v, v.replace(" ", ""), v.replace(".", "")):
        if cand in DEPT_CODES:
            return cand
        if cand in DEPT_ALIASES:
            return DEPT_ALIASES[cand]
    return v


def is_name_header(h):
    if not h:
        return False
    if h in NAME_HEADERS:
        return True
    return "name" in h and not any(w in h for w in NOT_NAME_WORDS)


def plausible_name(value):
    text = cell_text(value)
    if len(text) < 2 or "@" in text or re.fullmatch(r"[0-9.,/ \-]+", text):
        return False
    if norm(text) in NON_NAME_VALUES or norm(text) in NAME_HEADERS:
        return False
    if text.upper() in DEPT_CODES:
        return False
    return any(ch.isalpha() for ch in text)


def looks_like_roll(text):
    return bool(text) and "@" not in text and 5 <= len(text) <= 20 and any(c.isdigit() for c in text) \
        and re.fullmatch(r"[A-Za-z0-9\-/]+", text) is not None and text.upper() not in DEPT_CODES


def read_sheets(path):
    """Return [(sheet title, rows)] where rows are lists of raw cell values."""
    low = path.lower()
    if low.endswith((".docx", ".pdf")):                      # Final 22: Word / PDF tables
        import history_import
        return history_import.read_docx(path) if low.endswith(".docx") else history_import.read_pdf(path)
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
            return [("csv", [list(r) for r in csv.reader(fh)])]
    def load(data_only):
        try:
            wb = openpyxl.load_workbook(path, data_only=data_only)  # normal mode: copes with missing dimension records
        except Exception:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=data_only)
        out = []
        try:
            for ws in wb.worksheets:
                if ws.title.strip().lower() in ("read me", "readme", "instructions", "read me first") or "dropout" in ws.title.lower() or "passed out" in ws.title.lower() or "passedout" in ws.title.lower():
                    continue
                out.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
        finally:
            wb.close()
        return out

    return load(True)


def parse_sheet(title, rows, slot_year, lenient=False):
    """Parse one sheet. Returns (students, skipped, info) where students are dicts."""
    rows = [r for r in rows if r and any(cell_text(v) for v in r)]
    info = {"sheet": title, "header_row": None, "columns": {}, "first_rows": [[cell_text(v) for v in r][:8] for r in rows[:3]]}
    if not rows:
        return [], 0, info
    # 1. find the header row (a row with a name-like header and at least two filled cells if possible)
    candidates = []
    for ridx, row in enumerate(rows[:60]):
        heads = [norm(v) for v in row]
        col = next((i for i, h in enumerate(heads) if is_name_header(h)), None)
        if col is not None:
            filled = sum(1 for v in row if cell_text(v))
            candidates.append((ridx, col, filled))
    chosen = next((c for c in candidates if c[2] >= 2), candidates[0] if candidates else None)
    roll_col = dept_col = email_col = year_col = serial_col = status_col = None
    if chosen:
        hidx, name_col, _ = chosen
        heads = [norm(v) for v in rows[hidx]]
        info["header_row"] = hidx + 1
        roll_col = next((i for i, h in enumerate(heads) if i != name_col and (h in ROLL_HEADERS or "roll" in h)), None)
        dept_col = next((i for i, h in enumerate(heads) if i != name_col and (h in DEPT_HEADERS or "dept" in h or "department" in h)), None)
        email_col = next((i for i, h in enumerate(heads) if h in EMAIL_HEADERS or "email" in h or "e mail" in h), None)
        year_col = next((i for i, h in enumerate(heads) if h in ("year", "class", "year of study", "academic year", "study year")
                         or h.endswith(" year")), None)
        serial_col = next((i for i, h in enumerate(heads) if h in SERIAL_HEADERS), None)
        status_col = next((i for i, h in enumerate(heads) if h in STATUS_HEADERS), None)
        data = rows[hidx + 1:]
        info["columns"] = {"name": cell_text(rows[hidx][name_col])}
    else:
        # no header: pick the column that looks most like names
        width = max(len(r) for r in rows)
        check = (lambda v: len(cell_text(v)) >= 2 and "@" not in cell_text(v) and any(ch.isalpha() for ch in cell_text(v))) if lenient else plausible_name
        scores = [sum(1 for r in rows[:200] if c < len(r) and check(r[c])) for c in range(width)]
        if not scores or max(scores) == 0:
            return [], len(rows), info
        name_col = max(range(len(scores)), key=lambda c: scores[c])
        data = rows
        info["columns"] = {"name": f"column {name_col + 1} (no header found)"}
    for key, col in (("roll", roll_col), ("department", dept_col), ("email", email_col), ("year", year_col)):
        if col is not None:
            info["columns"][key] = cell_text(rows[info["header_row"] - 1][col]) if info["header_row"] else f"column {col + 1}"
    # 2. infer roll / department columns from values when headers are missing
    sample = [r for r in data[:200] if name_col < len(r) and plausible_name(r[name_col])]
    if roll_col is None and sample:
        width = max(len(r) for r in sample)
        best, best_n = None, 0
        for c in range(width):
            if c == name_col:
                continue
            n = sum(1 for r in sample if c < len(r) and looks_like_roll(cell_text(r[c])))
            if n > best_n:
                best, best_n = c, n
        if best is not None and best_n >= max(1, len(sample) // 2):
            roll_col = best
            info["columns"]["roll"] = f"column {best + 1} (guessed)"
    if dept_col is None and sample:
        width = max(len(r) for r in sample)
        best, best_n = None, 0
        for c in range(width):
            if c == name_col or c == roll_col:
                continue
            n = sum(1 for r in sample if c < len(r) and normalize_dept(r[c]) in DEPT_CODES)
            if n > best_n:
                best, best_n = c, n
        if best is not None and best_n >= max(1, len(sample) // 2):
            dept_col = best
            info["columns"]["department"] = f"column {best + 1} (guessed)"
    info["idx"] = {"name": name_col, "roll": roll_col, "dept": dept_col, "email": email_col, "year": year_col, "serial": serial_col}
    # 3. read the rows
    sheet_year = parse_year(title) if title else ""
    students, skipped = [], 0
    for r in data:
        name_val = r[name_col] if name_col < len(r) else None
        if not (plausible_name(name_val) or (lenient and len(cell_text(name_val)) >= 2 and "@" not in cell_text(name_val)
                                             and any(ch.isalpha() for ch in cell_text(name_val)) and norm(name_val) not in NON_NAME_VALUES)):
            skipped += 1
            continue

        def get(col):
            return cell_text(r[col]) if col is not None and col < len(r) else ""

        if status_col is not None and any(w in get(status_col).lower() for w in LEFT_WORDS):
            skipped += 1   # a row already marked as dropout in the sheet is not a current student
            continue

        email = get(email_col) or next((cell_text(v) for v in r if v is not None and "@" in str(v) and "." in str(v)), "")
        row_year = parse_year(get(year_col)) if year_col is not None else ""
        students.append({
            "name": cell_text(name_val), "roll_no": get(roll_col), "department": normalize_dept(get(dept_col)),
            "email": email, "year": row_year or sheet_year or slot_year,
        })
    return students, skipped, info


def read_roster(path, slot_year):
    """Return (students, skipped, infos). Duplicate (name, year) rows are merged.
    If the normal pass finds nobody, a lenient pass accepts any text column as the names."""
    sheets = read_sheets(path)
    for lenient in (False, True):
        students, skipped, infos = [], 0, []
        seen = set()
        for title, rows in sheets:
            sts, sk, info = parse_sheet(title, rows, slot_year, lenient=lenient)
            skipped += sk
            infos.append(info)
            for s in sts:
                key = (s["name"].casefold(), s["year"])
                if key in seen:
                    skipped += 1
                    continue
                seen.add(key)
                students.append(s)
        if students:
            break
    return students, skipped, infos
