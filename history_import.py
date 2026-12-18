"""Final 22 - read Word / PDF tables and import PAST event / meeting attendance from an uploaded report.

Supported layouts (Excel .xlsx/.csv, Word .docx, PDF):
  * the old Final 20 matrix:  Student Name | Year | <event columns>   with Date and Type rows under the event names
  * the new report layout:    Sl. No. | Student Name | Roll Number | Year | Mail | <event columns> | Remarks | % columns
    (in Word / PDF every event column header holds   name / date / Event|Meeting   on separate lines)
Every column whose cells are P / A / PM (or - for "not applicable") is an event column. Its name, date and type are
read from the header cells above it. A column without a readable date is skipped (it cannot be placed in order).
"""
import re
import secrets
from datetime import date, datetime

import roster_import as RI

STATUS = {"P": "P", "PRESENT": "P", "A": "A", "ABSENT": "A", "PM": "PM", "PERMISSION": "PM", "PERM": "PM"}
NA = {"", "-", "—", "–", "DO", "PO", "DROPOUT", "PASSED OUT", "PASSEDOUT", "N/A", "NA", "NONE"}


# ------------------------------------------------------------------ Word / PDF -> rows
def _is_header(row):
    return any(RI.is_name_header(RI.norm(v)) for v in row)


def _merge_tables(tables):
    """Tables of one document -> [(title, rows)]. A table that continues the previous one (same width, no header
    row of its own) is appended to it."""
    out = []
    for rows in tables:
        rows = [r for r in rows if r and any((c or "").strip() for c in r)]
        if not rows: continue
        width = max(len(r) for r in rows)
        if out and not _is_header(rows[0]) and max(len(r) for r in out[-1][1]) == width:
            out[-1][1].extend(rows)
        else:
            out.append((f"table {len(out) + 1}", list(rows)))
    return out


def _text_rows(lines):
    return [[p.strip() for p in re.split(r"\t|\s{2,}", ln) if p.strip()] for ln in lines if ln.strip()]


def read_docx(path):
    from docx import Document
    from docx.table import _Cell
    doc = Document(path)
    tables = []
    for t in doc.tables:
        rows = []
        for r in t.rows:
            seen, line = set(), []
            for tc in r._tr.tc_lst:
                if id(tc) in seen: continue
                seen.add(id(tc)); line.append(_Cell(tc, t).text.strip())
            rows.append(line)
        tables.append(rows)
    sheets = _merge_tables(tables)
    if not sheets:                                           # no tables: try plain text lines such as "1  Name  Roll"
        rows = _text_rows([p.text for p in doc.paragraphs])
        if rows: sheets = [("text", rows)]
    return sheets


def read_pdf(path):
    import pdfplumber
    tables, lines = [], []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for t in page.extract_tables() or []:
                tables.append([[(c or "").strip() for c in row] for row in t])
            if not tables:
                lines += (page.extract_text() or "").splitlines()
    sheets = _merge_tables(tables)
    if not sheets and lines:
        rows = _text_rows(lines)
        if rows: sheets = [("text", rows)]
    return sheets


# ------------------------------------------------------------------ header cells -> name / date / type
_DATE_PATTERNS = [(re.compile(r"\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b"), "ymd"),
                  (re.compile(r"\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\b"), "dmy"),
                  (re.compile(r"\b(\d{1,2})[\s-]([A-Za-z]{3,9})[\s,-]+(\d{4})\b"), "dMy")]


def _find_date(text):
    for rx, kind in _DATE_PATTERNS:
        m = rx.search(text)
        if not m: continue
        try:
            if kind == "ymd": d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            elif kind == "dmy": d = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            else: d = datetime.strptime(f"{m.group(1)} {m.group(2)[:3].title()} {m.group(3)}", "%d %b %Y").date()
        except ValueError:
            continue
        return d.isoformat(), (text[:m.start()] + " " + text[m.end():]).strip()
    return None, text


def _parse_header(cells):
    name, dt, typ = [], None, None
    for raw in cells:
        if raw is None: continue
        if isinstance(raw, (datetime, date)):
            dt = dt or (raw.date() if isinstance(raw, datetime) else raw).isoformat(); continue
        for line in re.split(r"[\n\r|·•]+", str(raw)):
            line = line.strip()
            if not line: continue
            d, line = _find_date(line)
            if d and not dt: dt = d
            line = line.strip(" -–—,:;")
            low = line.lower()
            if not line or low in ("date", "type", "event name"): continue
            if low in ("event", "meeting"): typ = low; continue
            name.append(line)
    return " ".join(name).strip(), dt, typ or "event"


def _cell_status(v):
    t = str(v if v is not None else "").strip().upper().replace(".", "")
    if t in STATUS: return STATUS[t]
    if t in NA: return None
    return "?"


# ------------------------------------------------------------------ sheet -> events
def parse_sheet_events(title, rows, slot_year):
    """Returns (events, warnings). events: [{name, date, type, rows:[[name, roll, year, status], ...]}]"""
    rows = [r for r in rows if r and any(RI.cell_text(v) for v in r)]
    students, _skipped, info = RI.parse_sheet(title, rows, slot_year)
    idx, hrow = info.get("idx"), info.get("header_row")
    if not idx or not hrow: return [], []
    hidx = hrow - 1; name_col = idx["name"]
    first = next((i for i in range(hidx + 1, len(rows)) if name_col < len(rows[i]) and RI.plausible_name(rows[i][name_col])), None)
    if first is None: return [], []
    data = [r for r in rows[first:] if name_col < len(r) and RI.plausible_name(r[name_col])]
    head_rows = rows[hidx:first]
    width = max(len(r) for r in rows[hidx:])
    fixed = {v for k, v in idx.items() if v is not None}
    sheet_year = RI.parse_year(title) if title else ""
    events, warnings = [], []
    for c in range(width):
        if c in fixed: continue
        head_cells = [r[c] if c < len(r) else None for r in head_rows]
        head_text = " ".join(str(h).lower() for h in head_cells if h is not None)
        if any(w in head_text for w in ("%", "percent", "remark", "total", "status")): continue
        cells = [(r, _cell_status(r[c] if c < len(r) else None)) for r in data]
        good = [s for _, s in cells if s in ("P", "A", "PM")]
        bad = [s for _, s in cells if s == "?"]
        if not good or len(bad) > 0.4 * (len(good) + len(bad)): continue
        name, dt, typ = _parse_header(head_cells)
        if not dt:
            warnings.append(f"column {c + 1} ({name or 'no name'}) has no readable date")
            continue
        if not name or re.fullmatch(r"E\d+", name, re.I): name = "Imported event" if not name else name
        ev_rows = []
        for r, st in cells:
            if st not in ("P", "A", "PM"): continue
            get = lambda col: RI.cell_text(r[col]) if col is not None and col < len(r) else ""
            roll = get(idx.get("roll"))
            year = (RI.parse_year(get(idx.get("year"))) if idx.get("year") is not None else "") or sheet_year or slot_year
            ev_rows.append([RI.cell_text(r[name_col]), roll if RI.looks_like_roll(roll) else "", year, st])
        events.append({"name": name, "date": dt, "type": typ, "rows": ev_rows})
    return events, warnings


def read_events(path, slot_year):
    """All past events found in an uploaded file, merged by (name, date, type)."""
    merged, warnings = {}, []
    for title, rows in RI.read_sheets(path):
        evs, warns = parse_sheet_events(title, rows, slot_year)
        warnings += warns
        for e in evs:
            key = (e["name"].casefold(), e["date"], e["type"])
            if key in merged: merged[key]["rows"] += e["rows"]
            else: merged[key] = e
    return sorted(merged.values(), key=lambda e: (e["date"], e["name"])), warnings


# ------------------------------------------------------------------ apply to the database
def apply_events(c, events, slot_year, add_missing=False):
    """Create the events (or reuse the same name+date+type) and add attendance rows that do not exist yet."""
    import roster_sync
    by_roll, by_name = {}, {}
    for s in c.execute("SELECT id,name,year,roll_no FROM students").fetchall():
        if s["roll_no"]: by_roll[s["roll_no"].strip().upper()] = s
        by_name.setdefault((s["name"].strip().casefold(), s["year"]), s)
    unmatched, new_events, merged_events, records, created = set(), 0, 0, 0, 0
    now = datetime.now().isoformat(timespec="seconds")
    for e in events:
        matched = []
        for name, roll, year, st in e["rows"]:
            s = by_roll.get(roll.strip().upper()) if roll else None
            s = s or by_name.get((name.strip().casefold(), year))
            if not s and add_missing:
                c.execute("INSERT INTO students(name,year,email,source_file,roll_no,department,active,sort_order) VALUES(?,?,?,?,?,?,1,?)",
                          (name, year, "", "history_import", roll, "", roster_sync.next_sort_order(c, year)))
                s = c.execute("SELECT id,name,year,roll_no FROM students WHERE id=last_insert_rowid()").fetchone()
                by_name[(name.strip().casefold(), year)] = s
                if roll: by_roll[roll.strip().upper()] = s
                created += 1
            if not s: unmatched.add(name); continue
            matched.append((s, st))
        if not matched: continue
        ev = c.execute("SELECT id FROM events WHERE lower(name)=lower(?) AND event_date=? AND COALESCE(type,'event')=?",
                       (e["name"], e["date"], e["type"])).fetchone()
        if ev: eid = ev["id"]; merged_events += 1
        else:
            years = {s["year"] for s, _ in matched}
            c.execute("INSERT INTO events(name,event_date,year,description,created_at,token,type,closed) VALUES(?,?,?,?,?,?,?,1)",
                      (e["name"], e["date"], years.pop() if len(years) == 1 else "All Years", "Imported from an uploaded report", now, secrets.token_urlsafe(10), e["type"]))
            eid = c.execute("SELECT last_insert_rowid() i").fetchone()["i"]; new_events += 1
        for s, st in matched:
            if c.execute("SELECT 1 FROM attendance WHERE event_id=? AND student_id=?", (eid, s["id"])).fetchone(): continue
            c.execute("INSERT INTO attendance(event_id,student_id,status,marked_at) VALUES(?,?,?,?)", (eid, s["id"], st, now)); records += 1
    return {"new_events": new_events, "merged_events": merged_events, "records": records,
            "unmatched": sorted(unmatched), "created_students": created}
