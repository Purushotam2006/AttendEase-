"""Final 21 - Report Center.

Every report can be downloaded as Excel (.xlsx), PDF (.pdf) and Word (.docx):

  * matrix   - Student x Event/Meeting grid (P / A / PM) + attendance % (events, meetings, both)
  * summary  - one row per student: name, year, mail, events/meetings conducted & attended,
               attendance % (events, meetings, both) and a Remarks column
               (New student / Dropout / Passed out)
  * event sheet - the college attendance sheet of ONE event (logo, EVENT NAME, Date, Venue, Timings,
               Sl. No. / Name / Roll Number of the students who attended, Total=N)

"With permission"    : permission (PM) counts are shown and an extra "% incl. permission" column is added.
"Without permission" : no permission columns; a PM is simply treated as not present.
Attendance % = Present / Conducted x 100.
"""
import io
import os
from datetime import date, datetime

from roster_sync import dropped_for_event

BASE = os.path.abspath(os.path.dirname(__file__))
LOGO = os.path.join(BASE, "static", "logo.png")
YEARS = ["1st Year", "2nd Year", "3rd Year", "4th Year"]
LOW = 75.0          # attendance below this % is highlighted red
CHUNK = 9           # event columns per table block in PDF / Word

MIME = {"xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "pdf": "application/pdf",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
FILL = {"P": "C6EFCE", "A": "FFC7CE", "PM": "E4D7F5", "Dropout": "FFEB9C", "Passed out": "DDEBF7", "LOW": "FFC7CE", "OK": "E2F0D9"}


# ------------------------------------------------------------------ small helpers
def format_timings(t_from, t_to):
    def one(v):
        try: return datetime.strptime(v, "%H:%M").strftime("%I:%M %p").lstrip("0")
        except ValueError: return v
    a, b = one(t_from), one(t_to)
    return f"{a} - {b}" if a and b else (a or b or "")


def fmt_date(iso):
    try: return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%m-%Y")
    except (TypeError, ValueError): return iso or ""


def pct(num, den):
    return None if not den else round(100.0 * num / den, 1)


def pct_text(v):
    return "-" if v is None else f"{v:.1f}%"


def safe_name(value):
    out = "".join("_" if ch in '\\/:*?"<>|' else ch for ch in str(value)).strip(" .")
    return out or "report"


# ------------------------------------------------------------------ data
def load(c, start="", end="", kind="both", year="", include_hidden=False, order="excel"):
    """Everything a report needs. Events are those already conducted (dated today or earlier, or holding attendance)."""
    today = date.today().isoformat()
    where, args = ["1=1"], []
    if start: where.append("e.event_date>=?"); args.append(start)
    if end: where.append("e.event_date<=?"); args.append(end)
    if kind == "events": where.append("COALESCE(e.type,'event')='event'")
    elif kind == "meetings": where.append("e.type='meeting'")
    if not include_hidden: where.append("COALESCE(e.report_hidden,0)=0")
    if year in YEARS: where.append("(e.year='All Years' OR e.year=?)"); args.append(year)
    events = c.execute(f"""SELECT e.*, COALESCE(e.type,'event') etype,
                           (SELECT COUNT(*) FROM attendance a WHERE a.event_id=e.id) n
                           FROM events e WHERE {' AND '.join(where)} ORDER BY e.event_date,e.id""", args).fetchall()
    events = [e for e in events if e["event_date"] <= today or e["n"] > 0]
    sargs, swhere = [], "1=1"
    if year in YEARS: swhere = "year=?"; sargs.append(year)
    studs = c.execute(f"SELECT * FROM students WHERE {swhere} ORDER BY year,COALESCE(active,1) DESC,COALESCE(sort_order,id),id", sargs).fetchall()
    att = {(r["student_id"], r["event_id"]): r["status"] for r in c.execute("SELECT student_id,event_id,status FROM attendance")}
    rows = [_student_row(s, events, att, start, end, today) for s in studs]
    rows = [r for r in rows if r["ev"]["c"] + r["mt"]["c"] > 0 or r["active"]]     # keep active students even when nothing was conducted
    if order in ("most", "least"):
        out = []
        for y in YEARS:
            grp = [r for r in rows if r["year"] == y]
            act = sorted([r for r in grp if r["active"]], key=lambda r: -r["all"]["p"] if order == "most" else r["all"]["p"])
            out += act + [r for r in grp if not r["active"]]
        rows = out
    return {"events": events, "rows": rows, "start": start, "end": end, "kind": kind, "year": year, "att": att}


def _student_row(s, events, att, start, end, today):
    active = 1 if s["active"] is None else s["active"]
    joined = s["joined_date"] if "joined_date" in s.keys() else None
    exit_type = (s["exit_type"] if "exit_type" in s.keys() else None) or "dropout"
    tot = {"event": {"c": 0, "p": 0, "pm": 0}, "meeting": {"c": 0, "p": 0, "pm": 0}}
    cells = []
    for e in events:
        st = att.get((s["id"], e["id"]))
        applies = e["year"] in ("All Years", s["year"])
        left = applies and not st and dropped_for_event(active, s["dropout_date"], e["event_date"])
        early = applies and not st and joined and e["event_date"] < joined        # event was held before the student joined
        if not applies or early:
            cells.append("-"); continue
        if left:
            cells.append("Passed out" if exit_type == "passedout" else "Dropout"); continue
        t = tot[e["etype"]]; t["c"] += 1
        if st == "P": t["p"] += 1
        elif st == "PM": t["pm"] += 1
        cells.append(st or "A")
    d = {"id": s["id"], "name": s["name"], "year": s["year"], "email": s["email"] or "", "roll": s["roll_no"] or "",
         "active": bool(active), "cells": cells}
    for key, k in (("ev", "event"), ("mt", "meeting")):
        t = tot[k]; d[key] = {"c": t["c"], "p": t["p"], "pm": t["pm"], "a": t["c"] - t["p"] - t["pm"],
                              "pct": pct(t["p"], t["c"]), "pct_pm": pct(t["p"] + t["pm"], t["c"])}
    c_all = d["ev"]["c"] + d["mt"]["c"]; p_all = d["ev"]["p"] + d["mt"]["p"]; pm_all = d["ev"]["pm"] + d["mt"]["pm"]
    d["all"] = {"c": c_all, "p": p_all, "pm": pm_all, "pct": pct(p_all, c_all), "pct_pm": pct(p_all + pm_all, c_all)}
    # Remarks: New student / Dropout / Passed out
    remark = ""
    if not active:
        remark = ("Passed out" if exit_type == "passedout" else "Dropout") + (f" ({fmt_date(s['dropout_date'])})" if s["dropout_date"] else "")
    elif joined:
        if start or end: is_new = (not start or joined >= start) and (not end or joined <= end)
        else: is_new = (date.fromisoformat(today) - date.fromisoformat(joined)).days <= 30
        if is_new: remark = "New student"
    d["remark"] = remark
    return d


# ------------------------------------------------------------------ report specs (table description shared by the 3 renderers)
def _scope_text(ds):
    kind = {"events": "Events only", "meetings": "Meetings only", "both": "Events & Meetings"}[ds["kind"]]
    rng = f"{fmt_date(ds['start']) or 'start'} to {fmt_date(ds['end']) or 'today'}" if (ds["start"] or ds["end"]) else "All dates"
    return f"{kind} | {ds['year'] or 'All Years'} | {rng}"


def _perm_note(perm):
    return ("Attendance % = Present / Conducted. '% incl. permission' counts Permission (PM) as attended too."
            if perm else "Permissions are not shown: a Permission (PM) is counted as not present. Attendance % = Present / Conducted.")


def _pct_pm(r, kind):
    return (r["ev"] if kind == "events" else r["mt"] if kind == "meetings" else r["all"])["pct_pm"]


def summary_spec(ds, perm=True, title=None, extra_subtitle=None):
    kind = ds["kind"]; show_ev = kind in ("events", "both"); show_mt = kind in ("meetings", "both")
    head = ["Sl. No.", "Student Name", "Roll Number", "Year", "Mail"]
    if show_ev: head += ["Events Conducted", "Events Attended"] + (["Events Permission"] if perm else [])
    if show_mt: head += ["Meetings Conducted", "Meetings Attended"] + (["Meetings Permission"] if perm else [])
    head += ["Remarks"]
    if show_ev: head += ["Events Attendance %"]
    if show_mt: head += ["Meetings Attendance %"]
    if show_ev and show_mt: head += ["Overall % (Events + Meetings)"]
    if perm: head += ["Overall % incl. Permission"]
    rows = []
    for i, r in enumerate(ds["rows"], 1):
        line = [i, r["name"], r["roll"], r["year"], r["email"]]
        if show_ev: line += [r["ev"]["c"], r["ev"]["p"]] + ([r["ev"]["pm"]] if perm else [])
        if show_mt: line += [r["mt"]["c"], r["mt"]["p"]] + ([r["mt"]["pm"]] if perm else [])
        line += [r["remark"]]
        if show_ev: line += [pct_text(r["ev"]["pct"])]
        if show_mt: line += [pct_text(r["mt"]["pct"])]
        if show_ev and show_mt: line += [pct_text(r["all"]["pct"])]
        if perm: line += [pct_text(_pct_pm(r, kind))]
        rows.append(line)
    title = title or ("Student Attendance Summary" + (" (With Permission)" if perm else " (Without Permission)"))
    return {"title": title, "subtitle": [_scope_text(ds)] + (extra_subtitle or []), "head": head, "rows": rows, "dyn": None,
            "notes": [_perm_note(perm), "Remarks: New student = added after the first roster; Dropout / Passed out = no longer on the roster (earlier attendance is kept)."],
            "left_cols": ("Student Name", "Mail", "Remarks"), "events": []}


def matrix_spec(ds, perm=True):
    """Sl. No. | Name | Roll Number | Year | Mail | one column per event/meeting (name, date, Event/Meeting on top; P / A / PM below) | Remarks | % columns"""
    kind = ds["kind"]; events = ds["events"]; show_ev = kind in ("events", "both"); show_mt = kind in ("meetings", "both")
    left = ["Sl. No.", "Student Name", "Roll Number", "Year", "Mail"]
    right = ["Remarks"]
    if show_ev: right += ["Events %"]
    if show_mt: right += ["Meetings %"]
    if show_ev and show_mt: right += ["Overall %"]
    if perm: right += ["% incl. Permission"]
    rows = []
    for i, r in enumerate(ds["rows"], 1):
        cells = [("A" if (not perm and v == "PM") else v) for v in r["cells"]]
        tail = [r["remark"]]
        if show_ev: tail += [pct_text(r["ev"]["pct"])]
        if show_mt: tail += [pct_text(r["mt"]["pct"])]
        if show_ev and show_mt: tail += [pct_text(r["all"]["pct"])]
        if perm: tail += [pct_text(_pct_pm(r, kind))]
        rows.append({"left": [i, r["name"], r["roll"], r["year"], r["email"]], "cells": cells, "tail": tail})
    dyn = [{"label": e["name"], "name": e["name"], "date": fmt_date(e["event_date"]), "type": "Meeting" if e["etype"] == "meeting" else "Event",
            "sub": fmt_date(e["event_date"]) + (" | Meeting" if e["etype"] == "meeting" else " | Event")} for e in events]
    title = "Attendance Report" + (" (With Permission)" if perm else " (Without Permission)")
    return {"title": title, "subtitle": [_scope_text(ds)], "left": left, "right": right, "dyn": dyn, "rows": rows,
            "notes": ["P = Present, A = Absent" + (", PM = Permission" if perm else "") + ", - = not applicable, DO = Dropout, PO = Passed out. Events are arranged in date order.", _perm_note(perm)],
            "left_cols": ("Student Name", "Mail", "Remarks"), "events": events}


def event_report_spec(c, e):
    """Full list of ONE event/meeting: every student of its year with Present / Absent / Permission, counts and %."""
    students = c.execute("SELECT * FROM students WHERE (?='All Years' OR year=?) ORDER BY year,COALESCE(active,1) DESC,COALESCE(sort_order,id),id", (e["year"], e["year"])).fetchall()
    att = {r["student_id"]: r["status"] for r in c.execute("SELECT student_id,status FROM attendance WHERE event_id=?", (e["id"],))}
    rows, cnt = [], {"P": 0, "A": 0, "PM": 0}
    for s in students:
        st = att.get(s["id"]); active = 1 if s["active"] is None else s["active"]
        joined = s["joined_date"] if "joined_date" in s.keys() else None
        exit_type = (s["exit_type"] if "exit_type" in s.keys() else None) or "dropout"
        if not st and joined and e["event_date"] < joined: continue
        if not st and dropped_for_event(active, s["dropout_date"], e["event_date"]):
            show = "Passed out" if exit_type == "passedout" else "Dropout"
        else:
            show = st or "A"; cnt[show] += 1
        rows.append([len(rows) + 1, s["name"], s["roll_no"] or "", s["year"], s["email"] or "", show])
    total = sum(cnt.values())
    kind = "Meeting" if (e["type"] if "type" in e.keys() else "event") == "meeting" else "Event"
    info = f"{kind} date: {fmt_date(e['event_date'])}" + (f" | Venue: {e['venue']}" if e["venue"] else "") + (f" | Timings: {e['timings']}" if e["timings"] else "")
    stats = f"Present: {cnt['P']} | Absent: {cnt['A']} | Permission: {cnt['PM']} | Attendance: {pct_text(pct(cnt['P'], total))}"
    return {"title": e["name"], "subtitle": [info, stats], "head": ["Sl. No.", "Student Name", "Roll Number", "Year", "Mail", "Status (P / A / PM)"],
            "rows": rows, "dyn": None, "notes": ["P = Present, A = Absent, PM = Permission."], "left_cols": ("Student Name", "Mail"), "events": []}


def roster_spec(c, year=None, scope="all", exit_year=None):
    """Student roster (Excel / PDF / Word): scope all = active + exited, active = without dropouts, dropout = exited only."""
    where, args = [], []
    if year in YEARS: where.append("year=?"); args.append(year)
    if scope == "active": where.append("COALESCE(active,1)=1")
    elif scope == "dropout": where.append("COALESCE(active,1)=0 AND COALESCE(exit_type,'dropout')<>'passedout'")
    elif scope == "passedout": where.append("COALESCE(active,1)=0 AND exit_type='passedout'")
    if exit_year and scope in ("dropout", "passedout"): where.append("substr(dropout_date,1,4)=?"); args.append(exit_year)
    sql = "SELECT * FROM students" + (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY year,COALESCE(active,1) DESC,roll_no,name"
    rows = []
    for i, s in enumerate(c.execute(sql, args).fetchall(), 1):
        act = 1 if s["active"] is None else s["active"]
        st = "Active" if act else ("Passed out" if (s["exit_type"] or "") == "passedout" else "Dropout")
        rows.append([i, s["name"], s["roll_no"] or "", s["department"] or "", s["year"], s["email"] or "", st, fmt_date(s["dropout_date"]) if not act else ""])
    title = {"all": "Student Roster", "active": "Active Students", "dropout": "Dropout Students", "passedout": "Passed Out Students"}[scope]
    if exit_year and scope in ("dropout", "passedout"): title += f" ({'left' if scope == 'dropout' else 'passed out'} in {exit_year})"
    return {"title": title, "subtitle": [year or "All Years"], "head": ["Sl. No.", "Student Name", "Roll Number", "Department", "Year", "Mail", "Status", "Exit Date"],
            "rows": rows, "dyn": None, "notes": [f"Total: {len(rows)}"], "left_cols": ("Student Name", "Mail"), "events": []}


def monthly_spec(rows, kind, label):
    """The monthly report (one row per event/meeting and student) for PDF / Word."""
    both = kind == "both"
    head = ["Event Name", "Event Date", "Student Name", "Year", "P", "A", "PM"] + (["Type"] if both else []) + ["Remarks"]
    out = []
    for r in rows:
        st = r["status"] or ""
        line = [r["event_name"], fmt_date(r["event_date"]), r["student_name"], r["year"], "P" if st == "P" else "", "A" if st == "A" else "", "PM" if st == "PM" else ""]
        if both: line.append("Meeting" if r["etype"] == "meeting" else "Event")
        line.append("Dropout" if (not st and dropped_for_event(r["active"], r["dropout_date"], r["event_date"])) else "")
        out.append(line)
    return {"title": f"Monthly Attendance - {label}", "subtitle": [{"events": "Events only", "meetings": "Meetings only", "both": "Events & Meetings"}[kind]],
            "head": head, "rows": out, "dyn": None, "notes": ["P = Present, A = Absent, PM = Permission."], "left_cols": ("Event Name", "Student Name", "Remarks"), "events": []}


def low_attendance(ds, below, basis="overall"):
    """Active students whose attendance % is BELOW the limit the user typed (lowest first).
    basis: overall (events + meetings), events or meetings."""
    key = {"events": "ev", "meetings": "mt"}.get(basis, "all")
    rows = [r for r in ds["rows"] if r["active"] and r[key]["pct"] is not None and r[key]["pct"] < below]
    rows.sort(key=lambda r: (r[key]["pct"], r["year"], r["name"]))
    out = dict(ds); out["rows"] = rows
    label = {"events": "events", "meetings": "meetings"}.get(basis, "events + meetings")
    return out, f"Low Attendance Students (below {below:g}%)", [f"Attendance % basis: {label} | {len(rows)} student{'s' if len(rows) != 1 else ''} below {below:g}%"]


def _flat(spec):
    """(header rows, data rows) for Excel. Event columns get 3 header rows: name / date / Event|Meeting."""
    if spec["dyn"] is None: return [spec["head"]], spec["rows"]
    n_l, n_r = len(spec["left"]), len(spec["right"])
    h1 = spec["left"] + [d["name"] for d in spec["dyn"]] + spec["right"]
    h2 = [""] * n_l + [d["date"] for d in spec["dyn"]] + [""] * n_r
    h3 = [""] * n_l + [d["type"] for d in spec["dyn"]] + [""] * n_r
    return [h1, h2, h3], [r["left"] + r["cells"] + r["tail"] for r in spec["rows"]]


# ------------------------------------------------------------------ Excel
def spec_xlsx(spec):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = spec["title"][:31].replace("/", "-")
    heads, rows = _flat(spec); head = heads[0]; ncol = len(head)
    thin = Side(style="thin", color="B7B7B7"); border = Border(left=thin, right=thin, top=thin, bottom=thin)
    navy = PatternFill("solid", fgColor="1F2A5C")
    ws.append([spec["title"]]); ws["A1"].font = Font(bold=True, size=14); ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(ncol, 2))
    for line in spec["subtitle"]:
        ws.append([line]); ws.cell(ws.max_row, 1).font = Font(italic=True, color="555555")
    ws.append([])
    hr = ws._current_row + 1                 # (max_row does not move for an empty appended row)
    for h in heads: ws.append(h)
    for r in range(hr, hr + len(heads)):
        for ci in range(1, ncol + 1):
            cell = ws.cell(r, ci); cell.fill = navy; cell.font = Font(bold=True, color="FFFFFF", size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); cell.border = border
    if spec["dyn"] is not None:                                     # fixed + tail headers span the 3 header rows
        n_l, n_r = len(spec["left"]), len(spec["right"])
        for ci in list(range(1, n_l + 1)) + list(range(ncol - n_r + 1, ncol + 1)):
            ws.merge_cells(start_row=hr, start_column=ci, end_row=hr + 2, end_column=ci)
    first_data = ws._current_row + 1
    for row in rows: ws.append(row)
    leftcols = {i + 1 for i, h in enumerate(head) if h in spec.get("left_cols", ())}
    for r in range(first_data, first_data + len(rows)):
        for ci in range(1, ncol + 1):
            cell = ws.cell(r, ci); cell.border = border; v = cell.value
            cell.alignment = Alignment(horizontal="left" if ci in leftcols else "center", vertical="center")
            fill = _fill_for(v)
            if fill: cell.fill = PatternFill("solid", fgColor=fill)
    ws.append([])
    for note in spec["notes"]:
        ws.append([note]); ws.cell(ws.max_row, 1).font = Font(italic=True, size=9, color="555555")
    for ci in range(1, ncol + 1):
        width = max([len(str(ws.cell(r, ci).value or "")) for r in range(first_data, first_data + min(len(rows), 60))] + [len(str(head[ci - 1])) * 0.7, 8])
        if spec["dyn"] is not None and spec["left"] and spec["left"][0] == "Sl. No." and ncol - len(spec["right"]) >= ci > len(spec["left"]): width = max(11, min(width, 16))
        ws.column_dimensions[get_column_letter(ci)].width = max(7, min(34, width + 2))
    ws.freeze_panes = ws.cell(first_data, 3)
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return bio


# ------------------------------------------------------------------ Word / PDF: shared layout of a spec in blocks
def _blocks(spec):
    """Yield (header, rows, label) blocks. Event columns (header = name / date / Event|Meeting) are split into groups of CHUNK."""
    if spec["dyn"] is None:
        yield spec["head"], spec["rows"], None; return
    heads = [f"{d['name']}\n{d['date']}\n{d['type']}" for d in spec["dyn"]]
    n = len(heads)
    parts = [(i, min(n, i + CHUNK)) for i in range(0, n, CHUNK)] or [(0, 0)]
    for bi, (a, b) in enumerate(parts):
        last = bi == len(parts) - 1
        head = spec["left"] + heads[a:b] + (spec["right"] if last else [])
        rows = [r["left"] + r["cells"][a:b] + (r["tail"] if last else []) for r in spec["rows"]]
        yield head, rows, (f"Events / meetings {a + 1}-{b} of {n}" if len(parts) > 1 else None)


def _short(v):
    return {"Dropout": "DO", "Passed out": "PO"}.get(v, v) if isinstance(v, str) else v


def _legend(spec):
    return []


# ------------------------------------------------------------------ Word
def _shade(cell, hex_fill):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill); tcPr.append(shd)


def _repeat_header(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    trPr = row._tr.get_or_add_trPr(); el = OxmlElement("w:tblHeader"); el.set(qn("w:val"), "true"); trPr.append(el)


def _no_split(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    trPr = row._tr.get_or_add_trPr(); trPr.append(OxmlElement("w:cantSplit"))


def _cell_text(cell, text, size, bold=False, color=None, align=None):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor
    p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
    if align == "center": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("" if text is None else str(text)); run.font.size = Pt(size); run.bold = bold; run.font.name = "Arial"
    if color: run.font.color.rgb = RGBColor.from_string(color)


def spec_docx(spec):
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Cm, Pt
    doc = Document(); sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE; sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    for m in ("left_margin", "right_margin"): setattr(sec, m, Cm(1.2))
    sec.top_margin = sec.bottom_margin = Cm(1.2)
    if os.path.exists(LOGO): doc.add_picture(LOGO, width=Cm(20)); doc.paragraphs[-1].alignment = 1
    h = doc.add_paragraph(); r = h.add_run(spec["title"]); r.bold = True; r.font.size = Pt(15); h.alignment = 1
    for line in spec["subtitle"]:
        p = doc.add_paragraph(); rr = p.add_run(line); rr.italic = True; rr.font.size = Pt(9); p.alignment = 1
    legend = _legend(spec)
    if legend:
        p = doc.add_paragraph(); rr = p.add_run("   |   ".join(legend)); rr.font.size = Pt(7)
    for head, rows, label in _blocks(spec):
        if label:
            p = doc.add_paragraph(); rr = p.add_run(label); rr.bold = True; rr.font.size = Pt(9)
        table = doc.add_table(rows=1, cols=len(head)); table.style = "Table Grid"; table.autofit = True
        for i, text in enumerate(head):
            _cell_text(table.rows[0].cells[i], text, 7, True, "FFFFFF", "center"); _shade(table.rows[0].cells[i], "1F2A5C")
        _repeat_header(table.rows[0])
        for row in rows:
            tr = table.add_row(); _no_split(tr)
            for i, v in enumerate(row):
                v = _short(v) if spec["dyn"] is not None and i >= len(spec["left"]) else v
                is_name = head[i] in spec.get("left_cols", ())
                _cell_text(tr.cells[i], v, 8, align=None if is_name else "center")
                fill = _fill_for(row[i])
                if fill: _shade(tr.cells[i], fill)
    for note in spec["notes"]:
        p = doc.add_paragraph(); rr = p.add_run(note); rr.italic = True; rr.font.size = Pt(8)
    bio = io.BytesIO(); doc.save(bio); bio.seek(0)
    return bio


def _fill_for(v):
    if v in ("P", "A", "PM", "Dropout", "Passed out"): return FILL[v]
    if v in ("DO",): return FILL["Dropout"]
    if v in ("PO",): return FILL["Passed out"]
    if v == "New student": return "DDEBF7"
    if isinstance(v, str) and v.endswith("%") and v != "-":
        try: return FILL["LOW"] if float(v[:-1]) < LOW else FILL["OK"]
        except ValueError: return None
    if isinstance(v, str) and v.startswith("Dropout"): return FILL["Dropout"]
    if isinstance(v, str) and v.startswith("Passed out"): return FILL["Passed out"]
    return None


# ------------------------------------------------------------------ PDF
def spec_pdf(spec):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    bio = io.BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=1 * cm, rightMargin=1 * cm, topMargin=1 * cm, bottomMargin=1.2 * cm, title=spec["title"])
    ss = getSampleStyleSheet()
    title = ParagraphStyle("t", parent=ss["Title"], fontSize=15, spaceAfter=2)
    small = ParagraphStyle("s", parent=ss["Normal"], fontSize=8, leading=10)
    cellp = ParagraphStyle("c", parent=ss["Normal"], fontSize=7.5, leading=9)
    headp = ParagraphStyle("h", parent=cellp, textColor=colors.white, alignment=1, fontName="Helvetica-Bold", fontSize=7, leading=8)
    story = []
    if os.path.exists(LOGO): story.append(Image(LOGO, width=17 * cm, height=17 * cm * 308 / 1632, hAlign="CENTER"))
    story += [Paragraph(spec["title"], title)] + [Paragraph(f"<i>{s}</i>", ParagraphStyle("sub", parent=small, alignment=1)) for s in spec["subtitle"]] + [Spacer(1, 6)]
    legend = _legend(spec)
    if legend: story += [Paragraph(" &nbsp;|&nbsp; ".join(_esc(x) for x in legend), ParagraphStyle("l", parent=small, fontSize=6.5, leading=8)), Spacer(1, 4)]
    avail = landscape(A4)[0] - 2 * cm
    for head, rows, label in _blocks(spec):
        if label: story.append(Paragraph(f"<b>{label}</b>", small))
        data = [[Paragraph(_esc(str(h)).replace("\n", "<br/>"), headp) for h in head]]
        styles = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F2A5C")), ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#9A9A9A")),
                  ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        for ri, row in enumerate(rows, 1):
            line = []
            for ci, v in enumerate(row):
                v = _short(v) if spec["dyn"] is not None and ci >= len(spec["left"]) else v
                line.append(Paragraph(_esc("" if v is None else str(v)), cellp))
                fill = _fill_for(row[ci])
                if fill: styles.append(("BACKGROUND", (ci, ri), (ci, ri), colors.HexColor("#" + fill)))
            data.append(line)
        widths = _pdf_widths(head, rows, avail)
        t = Table(data, colWidths=widths, repeatRows=1); t.setStyle(TableStyle(styles)); story += [t, Spacer(1, 8)]
    for note in spec["notes"]: story.append(Paragraph(f"<i>{_esc(note)}</i>", small))

    def footer(canvas, d):
        canvas.setFont("Helvetica", 7); canvas.drawRightString(landscape(A4)[0] - 1 * cm, 0.6 * cm, f"Page {d.page}")
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    bio.seek(0)
    return bio


def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _pdf_widths(head, rows, avail):
    weights = []
    for ci, h in enumerate(head):
        if "\n" in str(h): weights.append(9); continue            # event column: name / date / type
        longest = max([len(str(r[ci])) for r in rows[:80]] + [len(str(h)) * 0.6, 3])
        weights.append(9 if str(h) == "Remarks" else min(max(longest, 4), 28))
    total = sum(weights)
    return [avail * w / total for w in weights]


# ------------------------------------------------------------------ Event attendance sheet (image-2 layout)
def event_sheet_data(c, e, include_pm=False):
    statuses = ("P", "PM") if include_pm else ("P",)
    q = ",".join("?" * len(statuses))
    rows = c.execute(f"""SELECT s.name,s.year,s.roll_no,COALESCE(s.sort_order,s.id) so FROM attendance a JOIN students s ON s.id=a.student_id
                         WHERE a.event_id=? AND a.status IN ({q})""", (e["id"], *statuses)).fetchall()
    rows = sorted(rows, key=lambda r: (YEARS.index(r["year"]) if r["year"] in YEARS else 9, r["so"], r["name"]))
    return [(i, r["name"], r["roll_no"] or "") for i, r in enumerate(rows, 1)]


def sheet_docx(e, people):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.shared import Cm, Pt
    doc = Document(); sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.0); sec.top_margin = Cm(1.8); sec.bottom_margin = Cm(1.8)
    base = doc.styles["Normal"]; base.font.name = "Times New Roman"; base.font.size = Pt(11)
    if os.path.exists(LOGO): doc.add_picture(LOGO, width=Cm(17)); doc.paragraphs[-1].alignment = 1
    p = doc.add_paragraph(); p.alignment = 1; p.paragraph_format.space_before = Pt(8)
    r = p.add_run(e["name"]); r.bold = True; r.font.size = Pt(14)
    for label, val in (("Date", fmt_date(e["event_date"])), ("Venue", e["venue"] or ""), ("Timings", e["timings"] or "")):
        p = doc.add_paragraph(); p.paragraph_format.left_indent = Cm(2.2); p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(f"{label}\t:  "); r1.font.size = Pt(13); r2 = p.add_run(val); r2.font.size = Pt(13)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(4.6))
    p = doc.add_paragraph(); r = p.add_run("ATTENDANCE:"); r.bold = True; r.font.size = Pt(13); p.paragraph_format.space_before = Pt(8)
    table = doc.add_table(rows=1, cols=3); table.style = "Table Grid"; table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    for i, h in enumerate(("Sl. No.", "Name", "Roll Number")): _cell_text(table.rows[0].cells[i], h, 10, True)
    _repeat_header(table.rows[0])
    for sl, name, roll in people:
        tr = table.add_row(); _no_split(tr)
        for i, v in enumerate((sl, name, roll)): _cell_text(tr.cells[i], v, 10, align="center" if i == 0 else None)
    for col, w in zip(table.columns, (Cm(2.0), Cm(8.0), Cm(7.0))): col.width = w
    for row in table.rows:
        for cell, w in zip(row.cells, (Cm(2.0), Cm(8.0), Cm(7.0))): cell.width = w
    for row in table.rows:
        for cell in row.cells:
            for par in cell.paragraphs:
                for run in par.runs: run.font.name = "Times New Roman"
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(8); r = p.add_run(f"Total={len(people)}"); r.bold = True
    bio = io.BytesIO(); doc.save(bio); bio.seek(0)
    return bio


def sheet_pdf(e, people):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    bio = io.BytesIO(); ss = getSampleStyleSheet()
    doc = SimpleDocTemplate(bio, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm, title=e["name"])
    big = ParagraphStyle("b", parent=ss["Normal"], fontName="Times-Bold", fontSize=14, alignment=1, spaceBefore=8, spaceAfter=8, leading=17)
    line = ParagraphStyle("l", parent=ss["Normal"], fontName="Times-Roman", fontSize=13, leftIndent=2.2 * cm, leading=18)
    story = []
    if os.path.exists(LOGO): story.append(Image(LOGO, width=17 * cm, height=17 * cm * 308 / 1632))
    story.append(Paragraph(_esc(e["name"]), big))
    for label, val in (("Date", fmt_date(e["event_date"])), ("Venue", e["venue"] or ""), ("Timings", e["timings"] or "")):
        story.append(Paragraph(f"{label}&nbsp;&nbsp;&nbsp;&nbsp;:&nbsp;&nbsp;{_esc(val)}", line))
    story += [Spacer(1, 6), Paragraph("<b>ATTENDANCE:</b>", ParagraphStyle("a", parent=line, leftIndent=0, fontName="Times-Bold")), Spacer(1, 4)]
    cell = ParagraphStyle("c", parent=ss["Normal"], fontName="Times-Roman", fontSize=10, leading=12)
    hcell = ParagraphStyle("hc", parent=cell, fontName="Times-Bold")
    data = [[Paragraph("Sl. No.", hcell), Paragraph("Name", hcell), Paragraph("Roll Number", hcell)]]
    for sl, name, roll in people: data.append([Paragraph(str(sl), ParagraphStyle("n", parent=cell, alignment=1)), Paragraph(_esc(name), cell), Paragraph(_esc(roll), cell)])
    t = Table(data, colWidths=[2 * cm, 8 * cm, 7 * cm], repeatRows=1, hAlign="LEFT")
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.6, colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
    story += [t, Spacer(1, 8), Paragraph(f"<b>Total={len(people)}</b>", ParagraphStyle("tt", parent=cell, fontName="Times-Bold", fontSize=11))]
    doc.build(story); bio.seek(0)
    return bio


def sheet_xlsx(e, people):
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, Side
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Attendance"
    for col, w in zip("ABC", (9, 42, 22)): ws.column_dimensions[col].width = w
    if os.path.exists(LOGO):
        img = XLImage(LOGO); img.width, img.height = 640, int(640 * 308 / 1632); ws.add_image(img, "A1")
    base = 7
    ws.merge_cells(start_row=base, start_column=1, end_row=base, end_column=3)
    ws.cell(base, 1, e["name"]).font = Font(bold=True, size=14, name="Times New Roman"); ws.cell(base, 1).alignment = Alignment(horizontal="center")
    for i, (label, val) in enumerate((("Date", fmt_date(e["event_date"])), ("Venue", e["venue"] or ""), ("Timings", e["timings"] or "")), 1):
        ws.cell(base + i, 1, label).font = Font(size=12, name="Times New Roman"); ws.cell(base + i, 2, f":  {val}").font = Font(size=12, name="Times New Roman")
    ws.cell(base + 5, 1, "ATTENDANCE:").font = Font(bold=True, size=12, name="Times New Roman")
    thin = Side(style="thin"); border = Border(left=thin, right=thin, top=thin, bottom=thin)
    r0 = base + 6
    for i, h in enumerate(("Sl. No.", "Name", "Roll Number"), 1):
        c = ws.cell(r0, i, h); c.font = Font(bold=True, name="Times New Roman"); c.border = border
    for k, (sl, name, roll) in enumerate(people, 1):
        for i, v in enumerate((sl, name, roll), 1):
            c = ws.cell(r0 + k, i, v); c.border = border; c.font = Font(name="Times New Roman")
            if i == 1: c.alignment = Alignment(horizontal="center")
    ws.cell(r0 + len(people) + 2, 1, f"Total={len(people)}").font = Font(bold=True, name="Times New Roman")
    ws.page_setup.fitToWidth = 1
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return bio


SHEET = {"xlsx": sheet_xlsx, "pdf": sheet_pdf, "docx": sheet_docx}
SPEC = {"xlsx": spec_xlsx, "pdf": spec_pdf, "docx": spec_docx}
