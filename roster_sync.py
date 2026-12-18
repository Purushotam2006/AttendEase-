"""Keeps the student roster in sync with the Excel sheets.

* A newly uploaded sheet is the source of truth for the year(s) it contains:
  - students in the sheet are added / updated (matched by roll number first, then by name),
  - students that were on the roster but are missing from the new sheet are marked as DROPOUT.
* A dropout is removed from upcoming events/meetings (their attendance rows are deleted and they
  are no longer auto-marked absent); reports show "Dropout" for events held after the dropout date.
* New students can be added by hand; the student is also appended to the most recently uploaded
  Excel file of that year, and a current roster workbook can be downloaded at any time.
"""
import io
import os
import sqlite3
from copy import copy
from datetime import date

import openpyxl

import roster_import as R

YEAR_ORDER = ["1st Year", "2nd Year", "3rd Year", "4th Year"]


def dropped_for_event(active, dropout_date, event_date):
    """True if a student had already dropped out when the event/meeting took place."""
    return active == 0 and bool(dropout_date) and (event_date or "") >= dropout_date


def _key(value):
    return (value or "").strip().casefold()


def plan_roster(c, parsed):
    """Compare parsed sheet rows with the database. Nothing is written."""
    plan = {"years": {}}
    for year in sorted({s["year"] for s in parsed}, key=lambda y: YEAR_ORDER.index(y) if y in YEAR_ORDER else 9):
        incoming = [s for s in parsed if s["year"] == year]
        for pos, s in enumerate(incoming, start=1):
            s["pos"] = pos      # row position in the uploaded sheet -> used by "as per uploaded Excel" reports
        existing = c.execute("SELECT * FROM students WHERE year=?", (year,)).fetchall()
        by_roll, by_name = {}, {}
        for r in existing:
            if _key(r["roll_no"]):
                by_roll.setdefault(_key(r["roll_no"]), r)
            by_name[_key(r["name"])] = r
        matched_ids, new, matched, unchanged, orders = set(), [], [], 0, []
        for s in incoming:
            row = None
            if _key(s["roll_no"]) and by_roll.get(_key(s["roll_no"])) is not None and by_roll[_key(s["roll_no"])]["id"] not in matched_ids:
                row = by_roll[_key(s["roll_no"])]
            if row is None:
                cand = by_name.get(_key(s["name"]))
                if cand is not None and cand["id"] not in matched_ids:
                    row = cand
            if row is None:
                new.append(s)
                continue
            matched_ids.add(row["id"])
            orders.append((row["id"], s["pos"]))
            reactivate = row["active"] == 0
            changed = reactivate or any([
                s["name"] != row["name"],
                bool(s["roll_no"]) and s["roll_no"] != (row["roll_no"] or ""),
                bool(s["department"]) and s["department"] != (row["department"] or ""),
                bool(s["email"]) and s["email"] != (row["email"] or ""),
            ])
            if changed:
                matched.append({"row": row, "s": s, "reactivate": reactivate})
            else:
                unchanged += 1
        dropouts = [r for r in existing if r["active"] != 0 and r["id"] not in matched_ids]
        plan["years"][year] = {"had_existing": len(existing) > 0, "incoming": len(incoming), "new": new, "updated": [m for m in matched if not m["reactivate"]],
                               "reactivated": [m for m in matched if m["reactivate"]], "unchanged": unchanged, "dropouts": dropouts,
                               "orders": orders}
    plan["total_dropouts"] = sum(len(v["dropouts"]) for v in plan["years"].values())
    return plan


def mark_dropout(c, student_id, today=None, exit_type="dropout"):
    """exit_type: 'dropout' or 'passedout' (finished the course). Both leave the roster the same way."""
    today = today or date.today().isoformat()
    c.execute("UPDATE students SET active=0, dropout_date=?, exit_type=? WHERE id=?", (today, exit_type, student_id))
    # remove the student from upcoming events/meetings (and today's, if not yet conducted)
    c.execute("""DELETE FROM attendance WHERE student_id=? AND event_id IN
                 (SELECT id FROM events WHERE event_date>? OR (event_date=? AND closed=0))""", (student_id, today, today))


def apply_plan(c, plan, source_file, today=None):
    today = today or date.today().isoformat()
    out = {"new": 0, "updated": 0, "reactivated": 0, "unchanged": 0, "dropout": 0, "skipped": 0}
    for year, yp in plan["years"].items():
        out["unchanged"] += yp["unchanged"]
        for s in yp["new"]:
            try:
                # a student who appears in a LATER sheet (the year already had a roster) is a "New student" in reports
                c.execute("INSERT INTO students(name,year,email,source_file,roll_no,department,active,sort_order,joined_date) VALUES(?,?,?,?,?,?,1,?,?)",
                          (s["name"], year, s["email"], source_file, s["roll_no"], s["department"], s["pos"], today if yp.get("had_existing") else None))
                out["new"] += 1
            except sqlite3.IntegrityError:
                out["skipped"] += 1
        for m in yp["updated"] + yp["reactivated"]:
            row, s = m["row"], m["s"]
            c.execute("""UPDATE students SET roll_no=?, department=?, email=?, source_file=?, active=1, dropout_date=NULL, exit_type=NULL WHERE id=?""",
                      (s["roll_no"] or row["roll_no"] or "", s["department"] or row["department"] or "",
                       s["email"] or row["email"] or "", source_file, row["id"]))
            if s["name"] != row["name"]:
                try:
                    c.execute("UPDATE students SET name=? WHERE id=?", (s["name"], row["id"]))
                except sqlite3.IntegrityError:
                    pass
            out["reactivated" if m["reactivate"] else "updated"] += 1
        for sid, pos in yp["orders"]:
            c.execute("UPDATE students SET sort_order=? WHERE id=?", (pos, sid))
        for r in yp["dropouts"]:
            mark_dropout(c, r["id"], today)
            out["dropout"] += 1
    return out


def next_sort_order(c, year):
    """Position after the last student of a year (for a student added by hand)."""
    return c.execute("SELECT COALESCE(MAX(COALESCE(sort_order,id)),0)+1 n FROM students WHERE year=?", (year,)).fetchone()["n"]


def latest_source_file(c, year, upload_dir):
    """Most recently uploaded Excel file of a year that still exists on disk."""
    rows = c.execute("SELECT DISTINCT source_file FROM students WHERE year=? AND source_file GLOB '[0-9]*' ORDER BY source_file DESC", (year,)).fetchall()
    for r in rows:
        path = os.path.join(upload_dir, r["source_file"])
        if os.path.exists(path):
            return r["source_file"], path
    return None, None


def append_student_to_excel(path, student, year):
    """Append a new student row to an uploaded workbook, keeping its layout. Returns True on success."""
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    wb = openpyxl.load_workbook(path, keep_vba=path.lower().endswith(".xlsm"))
    for ws in wb.worksheets:
        if "dropout" in ws.title.lower():
            continue
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        sts, _, info = R.parse_sheet(ws.title, rows, year)
        idx = info.get("idx") or {}
        if idx.get("name") is None or not sts:
            continue
        last = 0
        for r in range(ws.max_row, 0, -1):
            if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
                last = r
                break
        new = last + 1
        for c in range(1, ws.max_column + 1):  # copy the look of the previous row
            src, dst = ws.cell(last, c), ws.cell(new, c)
            if src.has_style:
                dst.font, dst.fill, dst.border, dst.alignment, dst.number_format = copy(src.font), copy(src.fill), copy(src.border), copy(src.alignment), src.number_format
        values = {idx["name"]: student["name"], idx.get("roll"): student["roll_no"], idx.get("dept"): student["department"],
                  idx.get("email"): student["email"]}
        if idx.get("year") is not None:
            prev = ws.cell(last, idx["year"] + 1).value
            values[idx["year"]] = (int(year[0]) if isinstance(prev, int) else year)
        if idx.get("serial") is not None:
            prev = ws.cell(last, idx["serial"] + 1).value
            values[idx["serial"]] = (prev + 1) if isinstance(prev, (int, float)) else None
        for col, val in values.items():
            if col is not None and val is not None:
                ws.cell(new, col + 1).value = val
        wb.save(path)
        return True
    return False


def mark_dropout_in_excel(path, student, label="Dropout"):
    """Write 'Dropout' in the Status column of the student's row in an uploaded workbook (the column is
    created if the sheet has none). Returns True if the student's row was found and marked."""
    if not path.lower().endswith((".xlsx", ".xlsm")):
        return False
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.load_workbook(path, keep_vba=path.lower().endswith(".xlsm"))
    want_name = (student["name"] or "").strip().casefold()
    want_roll = (student["roll_no"] or "").strip().casefold()
    for ws in wb.worksheets:
        if "dropout" in ws.title.lower():
            continue
        grid = [[cell.value for cell in row] for row in ws.iter_rows()]
        # header row = first row that has a name-like header and at least two filled cells
        hdr = None
        for ridx, row in enumerate(grid[:60]):
            heads = [R.norm(v) for v in row]
            col = next((i for i, h in enumerate(heads) if R.is_name_header(h)), None)
            if col is not None and sum(1 for v in row if R.cell_text(v)) >= 2:
                hdr = (ridx, col, heads)
                break
        if hdr is None:
            continue
        hidx, name_col, heads = hdr
        roll_col = next((i for i, h in enumerate(heads) if i != name_col and (h in R.ROLL_HEADERS or "roll" in h)), None)
        target = None
        for ridx in range(hidx + 1, len(grid)):
            row = grid[ridx]
            if name_col >= len(row) or R.cell_text(row[name_col]).casefold() != want_name:
                continue
            if want_roll and roll_col is not None and roll_col < len(row) and R.cell_text(row[roll_col]).casefold() not in ("", want_roll):
                continue
            target = ridx
            break
        if target is None:
            continue
        status_col = next((i for i, h in enumerate(heads) if h in R.STATUS_HEADERS), None)
        if status_col is None:
            status_col = max(len(r) for r in grid)
            head_cell = ws.cell(hidx + 1, status_col + 1)
            head_cell.value = "Status"
            prev = ws.cell(hidx + 1, status_col)
            if prev.has_style:
                head_cell.font, head_cell.fill, head_cell.border, head_cell.alignment = copy(prev.font), copy(prev.fill), copy(prev.border), copy(prev.alignment)
        cell = ws.cell(target + 1, status_col + 1)
        cell.value = label
        cell.font = Font(bold=True, color="9C5700")
        cell.fill = PatternFill("solid", fgColor="FFEB9C")
        wb.save(path)
        return True
    return False


def build_roster_workbook(c, year=None, scope="all", exit_year=None):
    """Roster as an Excel workbook.
    scope='all'       : one sheet per year (active students) + a Dropouts sheet + a Passed out sheet
    scope='active'    : one sheet per year, WITHOUT dropouts / passed out
    scope='dropout'   : only the dropout students (sheet 'Dropouts')
    scope='passedout' : only the passed-out students (sheet 'Passed out')"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    head = ["Student Name", "Roll Number", "Department", "Email", "Year"]
    if scope in ("all", "active"):
        for y in YEAR_ORDER:
            if year and y != year:
                continue
            ws = wb.create_sheet(y)
            ws.append(head)
            for r in c.execute("SELECT name,roll_no,department,email,year FROM students WHERE year=? AND COALESCE(active,1)=1 ORDER BY roll_no,name", (y,)):
                ws.append([r["name"], r["roll_no"] or "", r["department"] or "", r["email"] or "", r["year"]])
    for kind, sheet, cond, label in (("dropout", "Dropouts", "COALESCE(exit_type,'dropout')<>'passedout'", "Dropout"), ("passedout", "Passed out", "exit_type='passedout'", "Passed out")):
        if scope not in ("all", kind):
            continue
        rows = c.execute("SELECT name,roll_no,department,email,year,dropout_date FROM students WHERE COALESCE(active,1)=0 AND " + cond +
                         (" AND year=?" if year else "") + (" AND substr(dropout_date,1,4)=?" if exit_year else "") + " ORDER BY dropout_date,year,name",
                         tuple(x for x in (year, exit_year) if x)).fetchall()
        if rows or scope == kind:
            ws = wb.create_sheet(sheet)
            ws.append(head + ["Exit Date", "Status"])
            for r in rows:
                ws.append([r["name"], r["roll_no"] or "", r["department"] or "", r["email"] or "", r["year"], r["dropout_date"], label])
    for ws in wb.worksheets:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(14, min(34, max(len(str(x.value or "")) for x in col) + 2))
        ws.freeze_panes = "A2"
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio
