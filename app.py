import os, io, re, sqlite3, secrets, string, threading, time, random, hashlib, hmac
from datetime import datetime, timedelta, date
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, abort, jsonify
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename
import openpyxl, qrcode
from apscheduler.schedulers.background import BackgroundScheduler
from email.message import EmailMessage
import smtplib
import zipfile, copy, json
import roster_import
import roster_sync
import letter_builder
import report_center
import history_import
import pdf_tools
from roster_sync import dropped_for_event
import urllib.request, urllib.parse, urllib.error, base64

BASE=os.path.abspath(os.path.dirname(__file__))

def _load_env_file(path):
    """Read KEY=VALUE lines from a .env file next to app.py (email / SMS settings etc.).
    Variables that are already set in the system environment are never overridden."""
    if not os.path.isfile(path): return
    with open(path,encoding="utf-8-sig") as fh:
        for raw in fh:
            line=raw.strip()
            if not line or line.startswith("#") or "=" not in line: continue
            key,_,value=line.partition("=")
            key=key.strip(); value=value.strip()
            if len(value)>=2 and value[0]==value[-1] and value[0] in "\"'": value=value[1:-1]
            if key and value: os.environ.setdefault(key,value)

_load_env_file(os.path.join(BASE,".env"))
# Keep the database beside this app unless DATABASE_PATH is explicitly configured.
# Resolve relative DATABASE_PATH values against BASE so launching Flask from another
# working directory cannot silently create/use a second database.
_configured_db = os.environ.get("DATABASE_PATH", "").strip()
DB_PATH = os.path.abspath(_configured_db if _configured_db and os.path.isabs(_configured_db)
                          else os.path.join(BASE, _configured_db or "attendease.db"))
UPLOAD_DIR=os.path.join(BASE,"uploads"); QR_DIR=os.path.join(BASE,"static","qr")
os.makedirs(UPLOAD_DIR,exist_ok=True); os.makedirs(QR_DIR,exist_ok=True)
app=Flask(__name__)
app.secret_key=os.environ.get("SECRET_KEY",secrets.token_hex(32))
app.config["MAX_CONTENT_LENGTH"]=12*1024*1024
YEARS=["1st Year","2nd Year","3rd Year","4th Year"]
# Standard departments of the letter: (name shown as "Dept. of <name>", code used in the Excel sheets)
STANDARD_DEPARTMENTS=[("CSE","CSE"),("CST","CST"),("CAI","CAI"),("CS","CSC"),("ECE","ECE"),("DS","CSD"),("AI&ML","CAM"),("EEE","EEE"),("CIVIL","CIVIL"),("AI&DS","CAD")]
STATUSES={"P":"Present","A":"Absent","PM":"Permission"}
# Department codes as they appear in the uploaded Excel sheets.
DEPT_CODES={"CSE","CST","CAI","ECE","CAM","CSC","CSD","EEE","CIVIL","CAD"}
DEPT_ALIASES={"AI":"CAI","AIML":"CAM","AI&ML":"CAM","AI & ML":"CAM","CS":"CSC","DS":"CSD","AI&DS":"CAD","AI & DS":"CAD","AIDS":"CAD","CIV":"CIVIL"}
ROLL_HEADERS={"roll no","roll number","rollno","roll","roll num","regd no","reg no","registration number","registration no","hall ticket no","hall ticket number","htno","admission no","admission number"}
DEPT_HEADERS={"department","dept","dept name","department name","branch","dept code","department code"}

def normalize_dept(value):
    return roster_import.normalize_dept(value)

def _old_normalize_dept(value):
    """Return the Excel department code (e.g. 'CSE','CAI') for a cell value, or '' if unknown."""
    v=re.sub(r"\s+"," ",str(value or "")).strip().upper()
    if not v: return ""
    if v in DEPT_CODES: return v
    if v in DEPT_ALIASES: return DEPT_ALIASES[v]
    v2=v.replace(" ","")
    if v2 in DEPT_CODES: return v2
    if v2 in DEPT_ALIASES: return DEPT_ALIASES[v2]
    return v

def download_filename(value):
    """Keep readable spaces in download names while removing unsafe characters."""
    value = re.sub(r'[\/:*?"<>|]', '_', str(value)).strip(' .')
    return value or "attendance_report.xlsx"

def connect():
    c=sqlite3.connect(DB_PATH,timeout=20); c.row_factory=sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    return c

def init_db():
    with connect() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS students(id INTEGER PRIMARY KEY, name TEXT NOT NULL, year TEXT NOT NULL, email TEXT, source_file TEXT, UNIQUE(name,year));
        CREATE TABLE IF NOT EXISTS events(id INTEGER PRIMARY KEY, name TEXT NOT NULL, event_date TEXT NOT NULL, year TEXT NOT NULL, description TEXT DEFAULT '', created_at TEXT NOT NULL, token TEXT UNIQUE, expires_at TEXT, closed INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS attendance(id INTEGER PRIMARY KEY, event_id INTEGER NOT NULL REFERENCES events(id) ON DELETE CASCADE, student_id INTEGER NOT NULL REFERENCES students(id), status TEXT NOT NULL CHECK(status IN ('P','A','PM')), marked_at TEXT, UNIQUE(event_id,student_id));
        CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, action TEXT, detail TEXT, created_at TEXT);
        """)
        # --- Final 11 safe migrations (only ADD columns; existing data is kept) ---
        def _add_column(table, column, ddl):
            cols=[r[1] for r in c.execute(f"PRAGMA table_info({table})").fetchall()]
            if column not in cols:
                c.execute(f"ALTER TABLE {table} ADD COLUMN {column} {ddl}")
        _add_column("students","roll_no","TEXT DEFAULT ''")
        _add_column("students","department","TEXT DEFAULT ''")
        _add_column("events","type","TEXT DEFAULT 'event'")
        _add_column("attendance","token","TEXT")
        _add_column("students","active","INTEGER DEFAULT 1")
        _add_column("students","dropout_date","TEXT")
        c.execute("UPDATE students SET active=1 WHERE active IS NULL")
        _add_column("users","phone","TEXT")
        _add_column("users","pin_hash","TEXT")                 # Final 21: quick-login PIN
        for col in ("q1","a1","q2","a2","q3","a3"): _add_column("users",col,"TEXT")
        _add_column("events","report_hidden","INTEGER DEFAULT 0")   # 1 = hidden from reports after "Reset reports"
        c.execute("""CREATE TABLE IF NOT EXISTS registration_otps(
                     id INTEGER PRIMARY KEY, token TEXT UNIQUE NOT NULL, username TEXT NOT NULL, contact TEXT NOT NULL,
                     contact_type TEXT NOT NULL, password_hash TEXT NOT NULL, otp_hash TEXT NOT NULL, expires_at TEXT NOT NULL,
                     attempts INTEGER DEFAULT 0, last_sent_at TEXT, created_at TEXT)""")
        _add_column("students","sort_order","INTEGER")    # row position in the uploaded Excel sheet
        c.execute("UPDATE students SET sort_order=id WHERE sort_order IS NULL")
        c.execute("""CREATE TABLE IF NOT EXISTS departments(id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE COLLATE NOCASE, code TEXT NOT NULL,
                     builtin INTEGER DEFAULT 0, enabled INTEGER DEFAULT 1, created_at TEXT)""")
        if not c.execute("SELECT 1 FROM departments LIMIT 1").fetchone():
            for _name,_code in STANDARD_DEPARTMENTS:
                c.execute("INSERT INTO departments(name,code,builtin,enabled,created_at) VALUES(?,?,1,1,?)",(_name,_code,datetime.now().isoformat(timespec="seconds")))
        _add_column("events","venue","TEXT DEFAULT ''")        # Final 21: shown on the event attendance sheet
        _add_column("events","timings","TEXT DEFAULT ''")
        _add_column("students","exit_type","TEXT")             # 'dropout' or 'passedout' (set together with active=0)
        _add_column("students","joined_date","TEXT")           # set only for students added AFTER the first roster -> "New student"
        c.execute("UPDATE students SET exit_type='dropout' WHERE COALESCE(active,1)=0 AND (exit_type IS NULL OR exit_type='')")
        c.execute("UPDATE events SET type='event' WHERE type IS NULL OR type=''")
        # Create default admin user if no user exists
        default_user = os.environ.get("ATTENDANCE_USER", "attendee")
        default_pass = os.environ.get("ATTENDANCE_PASSWORD", "ChangeMe123!")
        default_email = os.environ.get("ATTENDANCE_EMAIL", "admin@attendease.com")
        
        user = c.execute("SELECT * FROM users LIMIT 1").fetchone()
        if not user:
            c.execute("INSERT INTO users(username, email, password_hash) VALUES(?,?,?)",
                      (default_user, default_email, generate_password_hash(default_pass)))

init_db()

def send_otp_email(to_email, otp_code, purpose="Login"):
    host = os.environ.get("SMTP_HOST")
    user = os.environ.get("SMTP_USER")
    password = os.environ.get("SMTP_PASSWORD")
    if not all((host, user, password)):
        return False
    try:
        msg = EmailMessage()
        msg["Subject"] = f"AttendEase - Your OTP for {purpose}"
        msg["From"] = os.environ.get("SMTP_FROM", user)
        msg["To"] = to_email
        msg.set_content(f"Your OTP code for AttendEase ({purpose}) is: {otp_code}\\n\\nThis OTP is valid for 10 minutes.")
        with smtplib.SMTP(host, int(os.environ.get("SMTP_PORT", "587")), timeout=15) as server:
            server.starttls()
            server.login(user, password)
            server.send_message(msg)
        return True
    except Exception:
        app.logger.exception("Failed to send OTP email via SMTP")
        return False

def audit(action,detail):
    with connect() as c: c.execute("INSERT INTO audit(action,detail,created_at) VALUES(?,?,?)",(action,detail,datetime.now().isoformat(timespec="seconds")))

def login_required(fn):
    @wraps(fn)
    def wrap(*a,**kw):
        if not session.get("logged_in"): return redirect(url_for("login",next=request.path))
        return fn(*a,**kw)
    return wrap

def get_event(eid):
    with connect() as c: return c.execute("SELECT * FROM events WHERE id=?",(eid,)).fetchone()

@app.context_processor
def inject_globals():
    return {"YEARS": YEARS, "YEAR_CHOICES": YEARS+["All Years"]}

def item_label(e):
    """'Meeting' for meetings, otherwise 'Event'."""
    try: return "Meeting" if (e["type"] or "event")=="meeting" else "Event"
    except (KeyError, IndexError): return "Event"

app.jinja_env.globals["item_label"]=item_label

def kind_clause(kind, alias="e"):
    """SQL fragment that filters events/meetings. kind: events | meetings | both."""
    if kind=="events": return f"COALESCE({alias}.type,'event')='event'"
    if kind=="meetings": return f"{alias}.type='meeting'"
    return "1=1"

def clean_kind(value):
    return value if value in ("events","meetings","both") else "both"

def expire_events():
    now=datetime.now()
    expired=[]
    with connect() as c:
        events=c.execute("SELECT * FROM events WHERE closed=0 AND expires_at IS NOT NULL").fetchall()
        for e in events:
            if datetime.fromisoformat(e["expires_at"]) <= now:
                c.execute("""INSERT OR IGNORE INTO attendance(event_id,student_id,status,marked_at)
                    SELECT ?,s.id,'A',? FROM students s WHERE (?='All Years' OR s.year=?)
                    AND NOT (COALESCE(s.active,1)=0 AND COALESCE(s.dropout_date,'')<>'' AND s.dropout_date<=?)""",
                    (e["id"],now.isoformat(timespec="seconds"),e["year"],e["year"],e["event_date"]))
                c.execute("UPDATE events SET closed=1 WHERE id=?",(e["id"],))
                expired.append((e["id"],e["name"]))
    for eid,name in expired:
        audit("QR expired",f"Event {eid} ({name}) closed; roster absences filled")

@app.before_request
def periodic_expiry():
    try: expire_events()
    except Exception: app.logger.exception("Could not close expired QR sessions")

@app.route("/")
def home(): return redirect(url_for("dashboard") if session.get("logged_in") else url_for("login"))

@app.route("/login",methods=["GET","POST"])
def login():
    if request.method=="POST":
        identifier = request.form.get("username","").strip()
        password = request.form.get("password","")
        
        with connect() as c:
            user = c.execute("SELECT * FROM users WHERE username=?", (identifier,)).fetchone()
            
        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["logged_in"] = True
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["user_email"] = user["email"]
            return redirect(request.args.get("next") or url_for("dashboard"))
            
        flash("Invalid username or password.","error")
    return render_template("login.html")

PIN_FAILS={}   # (username) -> (failed attempts, locked-until timestamp)

@app.route("/login-pin", methods=["GET","POST"])
def login_pin():
    """Sign in with username + the 4-6 digit PIN set in Settings. Needs no email/SMS service.
    5 wrong PINs lock that username for 5 minutes."""
    if request.method=="POST":
        username=request.form.get("username","").strip(); pin=request.form.get("pin","").strip()
        fails,until=PIN_FAILS.get(username.lower(),(0,0))
        if until>time.time():
            flash("Too many wrong PIN attempts. Try again in a few minutes or use your password.","error")
            return render_template("login_pin.html")
        with connect() as c: user=c.execute("SELECT * FROM users WHERE username=?",(username,)).fetchone()
        if user and user["pin_hash"] and check_password_hash(user["pin_hash"],pin):
            PIN_FAILS.pop(username.lower(),None)
            session.clear(); session["logged_in"]=True; session["user_id"]=user["id"]
            session["username"]=user["username"]; session["user_email"]=user["email"]
            return redirect(url_for("dashboard"))
        fails+=1
        PIN_FAILS[username.lower()]=(fails,time.time()+300 if fails>=5 else 0)
        flash("Invalid username or PIN, or no PIN has been set for this account (set it in Settings after signing in with your password).","error")
    return render_template("login_pin.html")

@app.route("/logout")
def logout(): session.clear(); return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    with connect() as c:
        students=c.execute("SELECT COUNT(*) n FROM students WHERE COALESCE(active,1)=1").fetchone()["n"]
        events=c.execute("SELECT COUNT(*) n FROM events WHERE COALESCE(type,'event')='event'").fetchone()["n"]
        meetings=c.execute("SELECT COUNT(*) n FROM events WHERE type='meeting'").fetchone()["n"]
        latest=c.execute("SELECT * FROM events ORDER BY event_date DESC, id DESC LIMIT 1").fetchone()
        counts={k:0 for k in STATUSES}
        if latest:
            for k in STATUSES:
                counts[k]=c.execute("SELECT COUNT(*) n FROM attendance WHERE event_id=? AND status=?",(latest["id"],k)).fetchone()["n"]
        recent=c.execute("SELECT e.*, SUM(a.status='P') p, SUM(a.status='A') a, SUM(a.status='PM') pm FROM events e LEFT JOIN attendance a ON a.event_id=e.id GROUP BY e.id ORDER BY e.event_date DESC,e.id DESC").fetchall()
        uploads=c.execute("SELECT source_file,year,COUNT(*) n FROM students GROUP BY source_file,year ORDER BY source_file DESC LIMIT 6").fetchall()
        year_counts={r["year"]:r["n"] for r in c.execute("SELECT year,COUNT(*) n FROM students WHERE COALESCE(active,1)=1 GROUP BY year").fetchall()}
        dropout_counts={r["year"]:r["n"] for r in c.execute("SELECT year,COUNT(*) n FROM students WHERE COALESCE(active,1)=0 AND COALESCE(exit_type,'dropout')<>'passedout' GROUP BY year").fetchall()}
        passedout_counts={r["year"]:r["n"] for r in c.execute("SELECT year,COUNT(*) n FROM students WHERE COALESCE(active,1)=0 AND exit_type='passedout' GROUP BY year").fetchall()}
        uploaded_files=[dict(r) for r in c.execute("SELECT source_file f,GROUP_CONCAT(DISTINCT year) years,COUNT(*) n FROM students WHERE COALESCE(source_file,'') NOT IN ('','manual','history_import') GROUP BY source_file ORDER BY source_file DESC").fetchall()]
        last_upload=c.execute("SELECT action,detail,created_at FROM audit WHERE action IN ('Upload success','Upload error') ORDER BY id DESC LIMIT 1").fetchone()
    return render_template("dashboard.html",students=students,events=events,meetings=meetings,counts=counts,latest=latest,recent=recent,uploads=uploads,year_counts=year_counts,dropout_counts=dropout_counts,passedout_counts=passedout_counts,last_upload=last_upload,uploaded_files=uploaded_files)

def _create_item(kind):
    """Shared by Create Event and Create Meeting. kind: 'event' or 'meeting'."""
    label="Meeting" if kind=="meeting" else "Event"
    back=url_for("new_meeting") if kind=="meeting" else url_for("new_event")
    name=request.form.get("name","").strip(); dt=request.form.get("event_date","").strip()
    year=request.form.get("year","").strip(); desc=request.form.get("description","").strip()
    venue=request.form.get("venue","").strip()
    timings=report_center.format_timings(request.form.get("time_from","").strip(),request.form.get("time_to","").strip())
    if not name or not dt or year not in YEARS+["All Years"]:
        flash(f"Enter a {label.lower()} name, date, and valid year.","error"); return redirect(back)
    token=secrets.token_urlsafe(24)
    with connect() as c:
        cur=c.execute("INSERT INTO events(name,event_date,year,description,created_at,token,type,venue,timings) VALUES(?,?,?,?,?,?,?,?,?)",
            (name,dt,year,desc,datetime.now().isoformat(timespec="seconds"),token,kind,venue,timings))
        eid=cur.lastrowid
    audit(f"{label} created",f"{eid}: {name}")
    return redirect(url_for("event_detail",eid=eid))

@app.route("/events/new")
@login_required
def new_event():
    return render_template("create_item.html",kind="event")

@app.route("/meetings/new")
@login_required
def new_meeting():
    return render_template("create_item.html",kind="meeting")

@app.route("/events/create",methods=["POST"])
@login_required
def create_event():
    return _create_item("event")

@app.route("/meetings/create",methods=["POST"])
@login_required
def create_meeting():
    return _create_item("meeting")

@app.route("/events/<int:eid>/delete", methods=["POST"])
@login_required
def delete_event(eid):
    e = get_event(eid)
    if not e:
        flash("Event/meeting not found; it may already have been deleted.", "error")
        return redirect(url_for("dashboard"))
    with connect() as c:
        c.execute("DELETE FROM events WHERE id=?", (eid,))
    qr_path = os.path.join(QR_DIR, f"event_{eid}.png")
    try:
        if os.path.exists(qr_path):
            os.remove(qr_path)
    except OSError:
        app.logger.warning("Could not remove QR image for deleted event %s", eid)
    audit(f"{item_label(e)} deleted", f"{eid}: {e['name']}; related attendance records and QR session removed")
    flash(f'{item_label(e)} "{e["name"]}" was deleted.', "success")
    return redirect(url_for("dashboard"))

@app.route("/events/<int:eid>")
@login_required
def event_detail(eid):
    e=get_event(eid)
    if not e: abort(404)
    with connect() as c:
        roster=c.execute("SELECT s.id,s.name,s.year,a.status,a.marked_at FROM students s LEFT JOIN attendance a ON a.student_id=s.id AND a.event_id=? WHERE (?='All Years' OR s.year=?) AND NOT (COALESCE(s.active,1)=0 AND COALESCE(s.dropout_date,'')<>'' AND s.dropout_date<=?) ORDER BY s.year,s.name",(eid,e["year"],e["year"],e["event_date"])).fetchall()
        counts={k:c.execute("SELECT COUNT(*) n FROM attendance WHERE event_id=? AND status=?",(eid,k)).fetchone()["n"] for k in STATUSES}
    return render_template("event.html",event=e,roster=roster,counts=counts,now=datetime.now().isoformat(timespec="minutes"))

@app.route("/events/<int:eid>/generate-qr",methods=["POST"])
@login_required
def generate_qr(eid):
    e=get_event(eid)
    if not e: abort(404)
    token=secrets.token_urlsafe(24); expiry=datetime.now()+timedelta(minutes=5)
    with connect() as c: c.execute("UPDATE events SET token=?,expires_at=?,closed=0 WHERE id=?",(token,expiry.isoformat(timespec="seconds"),eid))
    public_base=os.environ.get("PUBLIC_BASE_URL","").rstrip("/")
    qr_url=(public_base+url_for("scan",token=token)) if public_base else (request.url_root.rstrip("/")+url_for("scan",token=token))
    img=qrcode.make(qr_url); path=os.path.join(QR_DIR,f"event_{eid}.png"); img.save(path)
    audit("QR generated",f"Event {eid}; expires {expiry.isoformat(timespec='minutes')}")
    flash("QR code generated. It expires in 5 minutes.","success")
    return redirect(url_for("event_detail",eid=eid))

@app.route("/events/<int:eid>/qr.png")
@login_required
def qr_image(eid):
    e=get_event(eid)
    if not e: abort(404)
    path=os.path.join(QR_DIR,f"event_{eid}.png")
    if not os.path.exists(path): abort(404)
    return send_file(path,mimetype="image/png")

@app.route("/check-in/<token>",methods=["GET","POST"])
def scan(token):
    with connect() as c: e=c.execute("SELECT * FROM events WHERE token=?",(token,)).fetchone()
    if not e: return render_template("scan.html",event=None,error="USER details not found!"),404
    expiry=datetime.fromisoformat(e["expires_at"]) if e["expires_at"] else None
    if e["closed"] or not expiry or datetime.now()>=expiry:
        expire_events()
        return render_template("scan.html",event=e,expired=True)
    if request.method=="POST":
        name=" ".join(request.form.get("student_name","").strip().split())
        year=request.form.get("year","").strip()
        status=request.form.get("status","P").strip().upper()
        if status not in STATUSES:
            return render_template("scan.html",event=e,error="Please select Present, Absent, or Permission.")
        if not name or year not in YEARS or (e["year"]!="All Years" and e["year"]!=year):
            return render_template("scan.html",event=e,error="Student details not found. Check the name and year in the uploaded roster.")
        with connect() as c:
            student=c.execute("SELECT * FROM students WHERE lower(trim(name))=lower(trim(?)) AND year=?",(name,year)).fetchone()
            if not student:
                return render_template("scan.html",event=e,error="Student details not found. Check the name and year in the uploaded roster.")
            if dropped_for_event(student["active"],student["dropout_date"],e["event_date"]):
                return render_template("scan.html",event=e,error="This student is marked as a dropout and is not on the roster for this event.")
            prior=c.execute("SELECT token FROM attendance WHERE event_id=? AND student_id=?",(e["id"],student["id"])).fetchone()
            if prior and prior["token"]==token:
                # Same student already submitted in this QR session -> block duplicate.
                return render_template("scan.html",event=e,duplicate=True)
            c.execute("INSERT INTO attendance(event_id,student_id,status,marked_at,token) VALUES(?,?,?,?,?) ON CONFLICT(event_id,student_id) DO UPDATE SET status=excluded.status,marked_at=excluded.marked_at,token=excluded.token",(e["id"],student["id"],status,datetime.now().isoformat(timespec="seconds"),token))
        audit("Attendance marked",f"Event {e['id']}; student {student['id']}; status={status}")
        return render_template("scan.html",event=e,success=True,name=student["name"],status=status,status_label=STATUSES[status])
    return render_template("scan.html",event=e)

@app.route("/events/<int:eid>/status/<status>")
@login_required
def status_list(eid,status):
    if status not in STATUSES: abort(404)
    e=get_event(eid)
    if not e: abort(404)
    with connect() as c:
        rows=c.execute("SELECT s.name,s.year,a.status,a.marked_at FROM attendance a JOIN students s ON s.id=a.student_id WHERE a.event_id=? AND a.status=? ORDER BY s.year,s.name",(eid,status)).fetchall()
    return render_template("status.html",event=e,status=status,label=STATUSES[status],rows=rows)

def get_departments():
    """All letter departments: the standard ones first, then the ones added with 'Add department'."""
    with connect() as c:
        return [dict(r) for r in c.execute("SELECT id,name,code,builtin,enabled FROM departments ORDER BY builtin DESC,id").fetchall()]

def resolve_department(value, departments=None):
    """Excel department value (code or name) -> department code, for the standard and the added departments."""
    code=roster_import.normalize_dept(value)
    for d in (get_departments() if departments is None else departments):
        if not d["builtin"] and (code==d["code"] or (value or "").strip().casefold()==d["name"].casefold()): return d["code"]
    return code

def dept_choices():
    """Department codes offered in the Add / Remove student forms (standard + added departments)."""
    return sorted(roster_import.DEPT_CODES)+[d["code"] for d in get_departments() if not d["builtin"]]

def upload_result(message, kind):
    """Show the upload result at the top of the page AND remember it for the status box in the upload section."""
    message=message[:900]
    flash(message, kind)
    audit("Upload success" if kind=="success" else "Upload error", message)

PENDING_DIR=os.path.join(UPLOAD_DIR,"pending"); os.makedirs(PENDING_DIR,exist_ok=True)

def _apply_roster(parsed, saved_name, filename):
    """Write a scanned sheet into the database: add/update students, mark missing ones as dropout."""
    depts=get_departments()
    for s_ in parsed:
        s_["department"]=resolve_department(s_["department"],depts) if s_["department"] else ""
    with connect() as c:
        plan=roster_sync.plan_roster(c,parsed)
        out=roster_sync.apply_plan(c,plan,saved_name)
        total=c.execute("SELECT COUNT(*) n FROM students WHERE COALESCE(active,1)=1").fetchone()["n"]
    years=", ".join(plan["years"].keys())
    msg=(f"Roster updated from {filename} ({years}): {out['new']} new, {out['updated']} updated, {out['unchanged']} unchanged, "
         f"{out['reactivated']} re-joined, {out['dropout']} marked as dropout. Total active students now: {total}.")
    if out["skipped"]: msg+=f" {out['skipped']} rows skipped (duplicate names)."
    return msg

def _apply_history(events, warnings, year, add_missing=False):
    """Past events/meetings found in an uploaded report are created (dated) and their attendance stored,
    so every report lists them in date order together with the other events."""
    if not events and not warnings: return ""
    out=""
    if events:
        with connect() as c: r=history_import.apply_events(c,events,year,add_missing)
        out=f" Past events read from the file: {r['new_events']} added, {r['merged_events']} already existed, {r['records']} attendance records stored (reports show them in date order)."
        if r["created_students"]: out+=f" {r['created_students']} students not on the roster were added."
        if r["unmatched"]: out+=f" {len(r['unmatched'])} student names did not match the roster and were skipped (e.g. {', '.join(r['unmatched'][:3])})."
        audit("Past events imported",out.strip())
    if warnings: out+=" Skipped: "+"; ".join(warnings[:3])+"."
    return out

@app.route("/upload",methods=["POST"])
@login_required
def upload():
    year = request.form.get("year", "").strip()
    f = request.files.get("file")
    # NOTE: redirect to the top of the dashboard (no #uploads anchor) so the result message is always visible.
    back = url_for("dashboard")
    if year not in YEARS:
        upload_result("Upload failed: choose a year before uploading.", "error")
        return redirect(back)
    if not f or not f.filename:
        upload_result(f"Upload failed for {year}: choose an Excel, Word or PDF file first.", "error")
        return redirect(back)
    if not f.filename.lower().endswith((".xlsx", ".xlsm", ".csv", ".docx", ".pdf")):
        upload_result("Upload failed: only Excel (.xlsx, .xlsm, .csv), Word (.docx) or PDF (.pdf) files are supported. Save .xls files as .xlsx and .doc files as .docx first.", "error")
        return redirect(back)

    filename = secure_filename(f.filename)
    saved = f"{datetime.now().strftime('%Y%m%d%H%M%S%f')}_{year.replace(' ','_')}_{filename}"
    path = os.path.join(UPLOAD_DIR, saved)
    try:
        f.save(path)
        parsed, skipped, infos = roster_import.read_roster(path, year)
        past_events, past_warn = history_import.read_events(path, year)      # past events/meetings inside an uploaded report
        add_missing = request.form.get("add_missing")=="1"
        if not parsed:
            seen = "; ".join(
                f"sheet '{i['sheet']}': " + (" | ".join(" , ".join(r) for r in i["first_rows"][:2]) or "empty")
                for i in infos) or "no readable sheets"
            upload_result(f"No students imported from {filename}. The sheet needs a column with student names (e.g. 'Student Name' or 'Name'). What was read -> {seen}", "error")
            return redirect(back)
        with connect() as c:
            plan=roster_sync.plan_roster(c,parsed)
        if plan["total_dropouts"]:
            # Students on the roster but missing from this sheet would become dropouts -> ask first.
            token=secrets.token_hex(8)
            with open(os.path.join(PENDING_DIR,token+".json"),"w",encoding="utf8") as fh:
                json.dump({"students":parsed,"saved":saved,"filename":filename,"slot":year,"events":past_events,"warn":past_warn,"add_missing":add_missing},fh)
            return redirect(url_for("upload_confirm",token=token))
        msg=_apply_roster(parsed,saved,filename)+_apply_history(past_events,past_warn,year,add_missing)
        cols=next((i["columns"] for i in infos if i["columns"]),{})
        used=", ".join(f"{k}: {v}" for k,v in cols.items())
        upload_result(f"{msg} Columns used -> {used}. {skipped} rows skipped.", "success")
        audit("Excel uploaded", f"{saved}; slot={year}; {msg}; db={DB_PATH}")
    except zipfile.BadZipFile:
        upload_result("Upload failed: this is not a real .xlsx file (it may be an old .xls file or a renamed file). Open it in Excel, choose File > Save As > Excel Workbook (.xlsx), and upload that.", "error")
    except Exception as ex:
        app.logger.exception("Excel import failed (database=%s)", DB_PATH)
        upload_result(f"Upload failed: could not read this workbook ({type(ex).__name__}: {ex}). Use a valid .xlsx/.xlsm/.csv file.", "error")
    return redirect(back)

def _load_pending(token):
    if not re.fullmatch(r"[0-9a-f]{16}",token or ""): return None
    path=os.path.join(PENDING_DIR,token+".json")
    if not os.path.exists(path): return None
    with open(path,encoding="utf8") as fh: return json.load(fh)

@app.route("/upload/confirm/<token>",methods=["GET","POST"])
@login_required
def upload_confirm(token):
    pending=_load_pending(token)
    if not pending:
        flash("This upload confirmation has expired. Please upload the sheet again.","error")
        return redirect(url_for("dashboard"))
    path=os.path.join(PENDING_DIR,token+".json")
    if request.method=="POST":
        if request.form.get("action")=="confirm":
            msg=_apply_roster(pending["students"],pending["saved"],pending["filename"])+_apply_history(pending.get("events",[]),pending.get("warn",[]),pending.get("slot",""),pending.get("add_missing",False))
            upload_result(msg,"success"); audit("Excel uploaded",f"{pending['saved']}; confirmed; {msg}")
        else:
            upload_result(f"Upload of {pending['filename']} was cancelled. No changes were made.","error")
        os.remove(path)
        return redirect(url_for("dashboard"))
    with connect() as c: plan=roster_sync.plan_roster(c,pending["students"])
    return render_template("upload_confirm.html",plan=plan,pending=pending,token=token)

@app.route("/students/add",methods=["GET","POST"])
@login_required
def add_student():
    form={k:request.form.get(k,"").strip() for k in ("name","roll_no","department","email","year")}
    if request.method=="POST":
        name=" ".join(form["name"].split()); roll=form["roll_no"].upper(); dept=resolve_department(form["department"]); mail=form["email"]
        if not (name and roll and dept and mail) or form["year"] not in YEARS:
            flash("Enter the student's name, roll number, department, email and year.","error")
        elif not EMAIL_RE.match(mail):
            flash("Enter a valid email address.","error")
        else:
            added=False; updated=False
            with connect() as c:
                clash=c.execute("SELECT name,year FROM students WHERE (name=? COLLATE NOCASE AND year=?) OR (upper(roll_no)=? AND roll_no<>'')",(name,form["year"],roll)).fetchone()
                if clash:
                    flash(f"{clash['name']} ({clash['year']}) is already on the roster with this name or roll number.","error")
                else:
                    src_name,src_path=roster_sync.latest_source_file(c,form["year"],UPLOAD_DIR)
                    c.execute("INSERT INTO students(name,year,email,source_file,roll_no,department,active,sort_order,joined_date) VALUES(?,?,?,?,?,?,1,?,?)",(name,form["year"],mail,src_name or "manual",roll,dept,roster_sync.next_sort_order(c,form["year"]),date.today().isoformat()))
                    added=True
            if added:
                if src_path:
                    try: updated=roster_sync.append_student_to_excel(src_path,{"name":name,"roll_no":roll,"department":dept,"email":mail},form["year"])
                    except Exception: app.logger.exception("Could not append student to Excel")
                audit("Student added",f"{name}; {roll}; {dept}; {form['year']}; excel_updated={updated}")
                flash(f"{name} was added to {form['year']}."+(" The uploaded Excel sheet was updated too." if updated else " Download the updated roster Excel from the Combined Sheet page."),"success")
                return redirect(url_for("roster_all",year=form["year"]))
    return render_template("add_student.html",form=form,dept_codes=dept_choices())

def hidden_report_count():
    with connect() as c: return c.execute("SELECT COUNT(*) n FROM events WHERE COALESCE(report_hidden,0)=1").fetchone()["n"]

def report_share_text(month_label, rows):
    """Plain-text summary of a month, used by the 'share from my own WhatsApp / email app' buttons."""
    lines=[f"AttendEase report - {month_label}"]
    if not rows: lines.append("No events or meetings this month.")
    for r in rows:
        lines.append(f"{r['event_date']} {r['name']} ({'Meeting' if r['type']=='meeting' else 'Event'}, {r['year']}): P {r['p'] or 0}, A {r['a'] or 0}, PM {r['pm'] or 0}")
    return "\n".join(lines)

@app.route("/reports/reset",methods=["POST"])
@login_required
def reset_reports():
    """Hide every existing event and meeting from the reports. Nothing is deleted; events created from now on appear normally."""
    with connect() as c:
        n=c.execute("UPDATE events SET report_hidden=1 WHERE COALESCE(report_hidden,0)=0").rowcount
    audit("Reports reset",f"{n} earlier events/meetings hidden from reports")
    flash(f"Reports were reset. {n} earlier event{'s' if n!=1 else ''}/meeting{'s' if n!=1 else ''} will no longer appear in reports and downloads. New events and meetings appear as usual.","success")
    return redirect(url_for("reports"))

@app.route("/reports/restore",methods=["POST"])
@login_required
def restore_reports():
    with connect() as c:
        n=c.execute("UPDATE events SET report_hidden=0 WHERE COALESCE(report_hidden,0)=1").rowcount
    audit("Reports restored",f"{n} earlier events/meetings shown in reports again")
    flash(f"{n} earlier event{'s' if n!=1 else ''}/meeting{'s' if n!=1 else ''} are shown in reports again.","success")
    return redirect(url_for("reports"))

# ---------------------------------------------------------------- Email / SMS setup help
def _smtp_send(to, subject, text):
    """Send one plain email with the configured SMTP settings (same settings as OTP emails and monthly reports)."""
    host=os.environ.get("SMTP_HOST"); user=os.environ.get("SMTP_USER"); password=os.environ.get("SMTP_PASSWORD")
    if not all((host,user,password)):
        raise NotConfigured("Email (SMTP) is not configured yet: SMTP_HOST, SMTP_USER and SMTP_PASSWORD are missing. Follow the steps below.")
    msg=EmailMessage(); msg["Subject"]=subject; msg["From"]=os.environ.get("SMTP_FROM",user); msg["To"]=to
    msg.set_content(text)
    with smtplib.SMTP(host,int(os.environ.get("SMTP_PORT","587")),timeout=20) as server:
        server.starttls(); server.login(user,password); server.send_message(msg)

def messaging_status():
    smtp={k:bool(os.environ.get(k)) for k in ("SMTP_HOST","SMTP_USER","SMTP_PASSWORD")}
    channel=os.environ.get("SMS_CHANNEL","sms").strip().lower()
    sms={k:bool(os.environ.get(k)) for k in ("TWILIO_ACCOUNT_SID","TWILIO_AUTH_TOKEN","TWILIO_WHATSAPP_FROM" if channel=="whatsapp" else "TWILIO_FROM")}
    return {"smtp":smtp,"smtp_ok":all(smtp.values()),"sms":sms,"sms_ok":all(sms.values()),"env_file":os.path.isfile(os.path.join(BASE,".env"))}

def friendly_mail_error(ex):
    if isinstance(ex,smtplib.SMTPAuthenticationError):
        return "The mail server rejected the login. For Gmail you must use a 16-character App Password (not your normal password) and 2-Step Verification must be ON. Check SMTP_USER and SMTP_PASSWORD."
    if isinstance(ex,(smtplib.SMTPConnectError,smtplib.SMTPServerDisconnected,ConnectionError,TimeoutError,OSError)):
        return "Could not reach the mail server. Check your internet connection and SMTP_HOST / SMTP_PORT (Gmail: smtp.gmail.com and 587)."
    if isinstance(ex,smtplib.SMTPRecipientsRefused):
        return "The mail server refused that recipient address. Check the address."
    return f"The mail server returned an error: {ex}"

@app.route("/messaging")
@login_required
def messaging():
    return render_template("messaging.html",status=messaging_status(),country_code=os.environ.get("DEFAULT_COUNTRY_CODE","+91"))

@app.route("/messaging/test-email",methods=["POST"])
@login_required
def messaging_test_email():
    to=request.form.get("to","").strip()
    if not EMAIL_RE.match(to):
        flash("Enter a valid email address to send the test to.","error"); return redirect(url_for("messaging"))
    try:
        _smtp_send(to,"AttendEase - test email","This is a test email from AttendEase. Email sending is working, so registration OTPs and monthly reports can be emailed.")
        flash(f"Test email sent to {to}. Check the inbox (and spam folder). Email is working.","success")
    except NotConfigured as ex:
        flash(str(ex),"error")
    except Exception as ex:
        app.logger.exception("Test email failed"); flash(friendly_mail_error(ex),"error")
    return redirect(url_for("messaging"))

@app.route("/messaging/test-sms",methods=["POST"])
@login_required
def messaging_test_sms():
    phone=request.form.get("to","").strip()
    if classify_recipient(phone)!="phone":
        flash("Enter a valid phone number to send the test to.","error"); return redirect(url_for("messaging"))
    try:
        send_sms_text(normalize_phone(phone),"AttendEase test message: SMS is working.")
        flash(f"Test message sent to {normalize_phone(phone)}. SMS is working.","success")
    except NotConfigured as ex:
        flash(str(ex),"error")
    except Exception as ex:
        app.logger.exception("Test SMS failed"); flash(f"The SMS provider returned an error: {ex}. With a Twilio trial account you can only send to numbers you have verified in the Twilio console.","error")
    return redirect(url_for("messaging"))

@app.route("/students/remove",methods=["GET","POST"])
@login_required
def remove_student():
    form={k:request.form.get(k,"").strip() for k in ("name","roll_no","department","reason")}
    reason="passedout" if form["reason"]=="passedout" else "dropout"; reason_label="Passed out" if reason=="passedout" else "Dropout"
    if request.method=="POST":
        name=" ".join(form["name"].split()); roll=form["roll_no"].upper(); dept=resolve_department(form["department"])
        if not (name and roll and dept):
            flash("Enter the student's name, roll number and department.","error")
        else:
            done=None; excel=False
            with connect() as c:
                row=c.execute("SELECT * FROM students WHERE name=? COLLATE NOCASE AND upper(roll_no)=? AND COALESCE(active,1)=1",(name,roll)).fetchone()
                if not row:
                    flash("No student on the list matches this name and roll number. Check the details and try again.","error")
                elif resolve_department(row["department"] or "")!=dept:
                    flash(f"The department does not match: {row['name']} is in {row['department'] or 'no department'} on the roster.","error")
                else:
                    roster_sync.mark_dropout(c,row["id"],exit_type=reason)
                    src_name,src_path=roster_sync.latest_source_file(c,row["year"],UPLOAD_DIR)
                    own=os.path.join(UPLOAD_DIR,row["source_file"] or "")
                    done=dict(row); done["path"]=own if row["source_file"] and os.path.isfile(own) else src_path
            if done:
                if done["path"]:
                    try: excel=roster_sync.mark_dropout_in_excel(done["path"],done,reason_label)
                    except Exception: app.logger.exception("Could not mark dropout in Excel")
                audit("Student removed",f"{done['name']}; {done['roll_no']}; {done['department']}; {done['year']}; reason={reason}; excel_marked={excel}")
                flash(f"{done['name']} ({done['roll_no']}) was removed and marked as {reason_label}"+(" in the Excel sheet." if excel else f". Reports and the roster Excel show {reason_label}.")+" They are also removed from upcoming events and meetings.","success")
                return redirect(url_for("roster_all",year=done["year"],show="active"))
    return render_template("remove_student.html",form=form,dept_codes=dept_choices())

@app.route("/students/passout",methods=["GET","POST"])
@login_required
def passout():
    """Mark a whole batch (normally 4th Year) as PASSED OUT. They leave the active roster like dropouts do
    (no future events/meetings, no auto-absent), earlier attendance is kept and reports show 'Passed out'."""
    year=request.values.get("year","4th Year"); year=year if year in YEARS else "4th Year"
    n=None; files={}; when=""
    with connect() as c:
        rows=c.execute("SELECT * FROM students WHERE year=? AND COALESCE(active,1)=1 ORDER BY COALESCE(sort_order,id)",(year,)).fetchall()
        counts={y:c.execute("SELECT COUNT(*) n FROM students WHERE year=? AND COALESCE(active,1)=1",(y,)).fetchone()["n"] for y in YEARS}
        if request.method=="POST" and request.form.get("confirm")=="yes":
            when=request.form.get("pass_date","").strip() or date.today().isoformat()
            for r in rows:
                roster_sync.mark_dropout(c,r["id"],when,exit_type="passedout")
                if r["source_file"]: files.setdefault(r["source_file"],[]).append(dict(r))
            n=len(rows)
    if n is not None:
        for f,studs in files.items():
            path=os.path.join(UPLOAD_DIR,f)
            if os.path.isfile(path):
                for st in studs:
                    try: roster_sync.mark_dropout_in_excel(path,st,"Passed out")
                    except Exception: app.logger.exception("Could not mark passed out in Excel")
        audit("Batch passed out",f"{year}: {n} students on {when}")
        flash(f"{n} student{'s' if n!=1 else ''} of {year} marked as Passed out. Their earlier attendance is kept and reports show 'Passed out'.","success")
        return redirect(url_for("roster_all",year=year,show="passedout"))
    return render_template("passout.html",year=year,rows=rows,counts=counts,today=date.today().isoformat())

# ---------------------------------------------------------------- Final 21: Report Center (Excel / PDF / Word)
def _rc_filters(src):
    start=src.get("from","").strip(); end=src.get("to","").strip()
    if start and end and start>end: start,end=end,start
    year=src.get("year",""); year=year if year in YEARS else ""
    kind=clean_kind(src.get("kind","both")); order=clean_order(src.get("order",""))
    perm=src.get("perm","1")!="0"; hidden=src.get("hidden")=="1"
    return start,end,year,kind,order,perm,hidden

@app.route("/reports/center")
@login_required
def report_center_page():
    with connect() as c:
        evs=c.execute("SELECT e.id,e.name,e.event_date,e.year,COALESCE(e.type,'event') type,COALESCE(e.venue,'') venue,COALESCE(e.timings,'') timings,COALESCE(e.report_hidden,0) hidden,(SELECT COUNT(*) FROM attendance a WHERE a.event_id=e.id AND a.status='P') p FROM events e ORDER BY e.event_date DESC,e.id DESC").fetchall()
    f=dict(zip(("start","end","year","kind","order","perm","hidden"),_rc_filters(request.args)))
    try: f["below"]=f"{min(100.0,max(0.0,float(request.args.get('below','75')))):g}"
    except ValueError: f["below"]="75"
    f["basis"]=request.args.get("basis","overall") if request.args.get("basis") in ("overall","events","meetings") else "overall"
    return render_template("report_center.html",events=evs,f=f,orders=REPORT_ORDERS,hidden_count=hidden_report_count())

@app.route("/reports/download.<fmt>")
@login_required
def report_download(fmt):
    if fmt not in report_center.SPEC: abort(404)
    rtype=request.args.get("type","summary"); rtype=rtype if rtype in ("summary","matrix") else "summary"
    start,end,year,kind,order,perm,hidden=_rc_filters(request.args)
    with connect() as c: ds=report_center.load(c,start,end,kind,year,hidden,order)
    if request.args.get("type")=="low":
        try: below=min(100.0,max(0.0,float(request.args.get("below","75"))))
        except ValueError: below=75.0
        basis=request.args.get("basis","overall"); basis=basis if basis in ("overall","events","meetings") else "overall"
        lds,ltitle,lsub=report_center.low_attendance(ds,below,basis)
        spec=report_center.summary_spec(lds,perm,ltitle,lsub)
        bio=report_center.SPEC[fmt](spec)
        return send_file(bio,as_attachment=True,download_name=report_center.safe_name(f"Low attendance below {below:g} percent - {year or 'All Years'} - {start or 'All Dates'} to {end or 'All Dates'}.{fmt}"),mimetype=report_center.MIME[fmt])
    spec=(report_center.summary_spec if rtype=="summary" else report_center.matrix_spec)(ds,perm)
    bio=report_center.SPEC[fmt](spec)
    kind_label={"events":"Events","meetings":"Meetings","both":"Events and Meetings"}[kind]
    name=f"{spec['title']} - {kind_label} - {year or 'All Years'} - {start or 'All Dates'} to {end or 'All Dates'}.{fmt}"
    return send_file(bio,as_attachment=True,download_name=report_center.safe_name(name),mimetype=report_center.MIME[fmt])

@app.route("/events/<int:eid>/sheet.<fmt>")
@login_required
def event_sheet(eid,fmt):
    """Attendance sheet of one event (logo, name, date, venue, timings, Sl.No./Name/Roll Number of those present, Total).
    Independent of 'Reset reports'."""
    if fmt not in report_center.SHEET: abort(404)
    e=get_event(eid)
    if not e: abort(404)
    with connect() as c: people=report_center.event_sheet_data(c,e,request.args.get("include_pm")=="1")
    bio=report_center.SHEET[fmt](e,people)
    return send_file(bio,as_attachment=True,download_name=report_center.safe_name(f"{e['name']} - Attendance.{fmt}"),mimetype=report_center.MIME[fmt])

# ---------------------------------------------------------------- Final 24: clear lists, restore, uploaded files, backup
EXIT_COND={"dropout":"COALESCE(active,1)=0 AND COALESCE(exit_type,'dropout')<>'passedout'","passedout":"COALESCE(active,1)=0 AND exit_type='passedout'"}

@app.route("/students/clear",methods=["GET","POST"])
@login_required
def clear_exited():
    """Permanently remove the dropout / passed-out list (all, or only those who left in one year). Names, details and
    their attendance disappear from the website and from all reports."""
    f=request.values; scope=f.get("scope","passedout"); scope=scope if scope in EXIT_COND else "passedout"
    eyear=f.get("eyear","").strip(); eyear=eyear if (eyear.isdigit() and len(eyear)==4) else ""
    year=f.get("year",""); year=year if year in YEARS else ""
    where=EXIT_COND[scope]+(" AND substr(dropout_date,1,4)=?" if eyear else "")+(" AND year=?" if year else ""); args=[x for x in (eyear,year) if x]
    with connect() as c:
        rows=c.execute(f"SELECT id,name,roll_no,year,department,dropout_date FROM students WHERE {where} ORDER BY year,name",args).fetchall()
        if request.method=="POST" and f.get("confirm","").strip().upper()=="CLEAR" and rows:
            ids=[r["id"] for r in rows]
            for i in range(0,len(ids),500):
                part=ids[i:i+500]; q=",".join("?"*len(part))
                c.execute(f"DELETE FROM attendance WHERE student_id IN ({q})",part); c.execute(f"DELETE FROM students WHERE id IN ({q})",part)
            n=len(ids)
        else: n=None
    label="passed-out" if scope=="passedout" else "dropout"
    if n is not None:
        audit("List cleared",f"{label} list cleared: {n} students (exit year={eyear or 'all'}, year={year or 'all'})")
        flash(f"{n} {label} student{'s' if n!=1 else ''} cleared. Their names and details are no longer on the website.","success")
        return redirect(url_for("roster_all",show=scope))
    if request.method=="POST" and rows: flash("Type CLEAR in the box to confirm.","error")
    return render_template("clear_exited.html",rows=rows,scope=scope,label=label,eyear=eyear,year=year)

@app.route("/students/<int:sid>/restore",methods=["POST"])
@login_required
def restore_student(sid):
    """Undo a dropout / pass-out: the student becomes active again."""
    with connect() as c:
        s_=c.execute("SELECT name,exit_type FROM students WHERE id=?",(sid,)).fetchone()
        if not s_: abort(404)
        c.execute("UPDATE students SET active=1,dropout_date=NULL,exit_type=NULL WHERE id=?",(sid,))
    audit("Student restored",f"{s_['name']} ({s_['exit_type'] or 'dropout'}) is active again")
    flash(f"{s_['name']} is active again.","success")
    return redirect(request.referrer or url_for("roster_all"))

@app.route("/uploads/remove",methods=["POST"])
@login_required
def remove_upload():
    """Remove an uploaded sheet (Excel / Word / PDF). Optionally also remove the students that came only from it."""
    name=os.path.basename(request.form.get("file","")); with_students=request.form.get("with_students")=="1"
    if not name or name in ("manual","history_import"): abort(400)
    removed=0
    with connect() as c:
        if with_students:
            ids=[r["id"] for r in c.execute("SELECT id FROM students WHERE source_file=?",(name,)).fetchall()]
            for i in range(0,len(ids),500):
                part=ids[i:i+500]; q=",".join("?"*len(part))
                c.execute(f"DELETE FROM attendance WHERE student_id IN ({q})",part); c.execute(f"DELETE FROM students WHERE id IN ({q})",part)
            removed=len(ids)
        else: c.execute("UPDATE students SET source_file='manual' WHERE source_file=?",(name,))
    path=os.path.join(UPLOAD_DIR,name)
    if os.path.isfile(path): os.remove(path)
    audit("Upload removed",f"{name}; students removed={removed}")
    flash(f"Removed {name}."+(f" {removed} students from this file were removed too." if with_students else " Students from this file were kept."),"success")
    return redirect(url_for("dashboard")+"#uploaded-files")

@app.route("/backup.db")
@login_required
def backup_db():
    """Download a consistent copy of the whole database (students, events, attendance)."""
    import tempfile
    tmp=os.path.join(tempfile.mkdtemp(),"attendease-backup.db")
    src=sqlite3.connect(DB_PATH); dst=sqlite3.connect(tmp); src.backup(dst); dst.close(); src.close()
    audit("Backup downloaded","database copy")
    return send_file(tmp,as_attachment=True,download_name=f"AttendEase-backup-{date.today().isoformat()}.db")

@app.route("/departments")
@login_required
def departments():
    return render_template("departments.html",departments=get_departments(),form={"name":"","code":""})

@app.route("/departments/add",methods=["GET","POST"])
@login_required
def add_department():
    if request.method=="GET": return redirect(url_for("departments"))
    form={k:request.form.get(k,"").strip() for k in ("name","code")}
    name=" ".join(form["name"].split())[:60]
    code=roster_import.normalize_dept(form["code"] or name)
    depts=get_departments()
    clash=next((d for d in depts if d["name"].casefold()==name.casefold() or d["code"]==code),None)
    if not name:
        flash("Enter the department name.","error")
    elif clash or name.upper().replace(" ","") in set(roster_import.DEPT_CODES)|set(roster_import.DEPT_ALIASES):
        flash(f"'{clash['name'] if clash else name}' is already in the department list.","error")
    else:
        with connect() as c:
            c.execute("INSERT INTO departments(name,code,builtin,enabled,created_at) VALUES(?,?,0,1,?)",(name,code,datetime.now().isoformat(timespec="seconds")))
        audit("Department added",f"{name}; excel code={code}")
        flash(f"Department '{name}' was added. It appears in the letter (HOD signatures and roll numbers, at the end) and in the Add / Remove student forms.","success")
        return redirect(url_for("departments"))
    return render_template("departments.html",departments=depts,form=form)

def save_department_selection(ids):
    with connect() as c:
        for d in c.execute("SELECT id FROM departments").fetchall():
            c.execute("UPDATE departments SET enabled=? WHERE id=?",(1 if str(d["id"]) in ids else 0,d["id"]))

@app.route("/departments/select",methods=["POST"])
@login_required
def select_departments():
    save_department_selection(set(request.form.getlist("dept")))
    flash("Departments selected for the letter were saved.","success")
    return redirect(url_for("departments"))

@app.route("/departments/<int:did>/delete",methods=["POST"])
@login_required
def delete_department(did):
    with connect() as c:
        row=c.execute("SELECT name,builtin FROM departments WHERE id=?",(did,)).fetchone()
        if row and not row["builtin"]: c.execute("DELETE FROM departments WHERE id=?",(did,))
    if row and not row["builtin"]:
        audit("Department removed",row["name"]); flash(f"Department '{row['name']}' was removed. It no longer appears in the letter. Students keep their department value.","success")
    else:
        flash("Standard departments cannot be deleted; untick them to leave them out of the letter.","error")
    return redirect(url_for("departments"))

@app.route("/students/roster.<fmt>")
@login_required
def roster_download(fmt):
    if fmt not in report_center.SPEC: abort(404)
    year=request.args.get("year","")
    year=year if year in YEARS else None
    scope=request.args.get("scope","all"); scope=scope if scope in ("all","active","dropout","passedout") else "all"
    eyear=request.args.get("eyear","").strip(); eyear=eyear if (eyear.isdigit() and len(eyear)==4) else None
    with connect() as c:
        bio=roster_sync.build_roster_workbook(c,year,scope,eyear) if fmt=="xlsx" else report_center.SPEC[fmt](report_center.roster_spec(c,year,scope,eyear))
    label={"all":f"Roster - {year or 'All Years'}","active":f"Students without dropouts - {year or 'All Years'}","dropout":f"Dropout students - {year or 'All Years'}","passedout":f"Passed out students - {year or 'All Years'}"}[scope]+(f" - {'left' if scope=='dropout' else 'passed out'} in {eyear}" if eyear and scope in ("dropout","passedout") else "")
    return send_file(bio,as_attachment=True,download_name=download_filename(label+"."+fmt),mimetype=report_center.MIME[fmt])

# ---- report ordering: as per the uploaded Excel sheet, or by number of Present marks
REPORT_ORDERS={"excel":"As per uploaded Excel sheet","most":"Most attendance first","least":"Least attendance first"}
EXCEL_ORDER_SQL="ORDER BY year,COALESCE(active,1) DESC,COALESCE(sort_order,id),id"

def clean_order(value): return value if value in REPORT_ORDERS else "excel"

def present_count(student, events, att):
    return sum(1 for e in events if att.get((student["id"],e["id"]))=="P")

def order_students(studs, order, events, att):
    """studs arrive in uploaded-Excel order. 'most' / 'least' sort each year group by the number of events and
    meetings attended (Present); ties keep the Excel order; students who dropped out always come last."""
    if order not in ("most","least"): return list(studs)
    out=[]
    for y in YEARS:
        grp=[s for s in studs if s["year"]==y]
        act=[s for s in grp if s["active"]]; gone=[s for s in grp if not s["active"]]
        act.sort(key=lambda s:-present_count(s,events,att) if order=="most" else present_count(s,events,att))
        out+=act+gone
    return out

def cell_status(att, student, event):
    """Status shown in a report cell: P/A/PM, 'Dropout' for events held after the student left, else '—'."""
    st=att.get((student["id"],event["id"]))
    if st: return st
    if event["year"] in ("All Years",student["year"]) and dropped_for_event(student["active"],student["dropout_date"],event["event_date"]):
        return "Dropout"
    return "—"

def compute_student_stats(c, students):
    """Per-student totals for events and meetings (conducted + P/A/PM)."""
    today=date.today().isoformat()
    evs=c.execute("SELECT e.id,e.year,e.event_date,COALESCE(e.type,'event') type,(SELECT COUNT(*) FROM attendance a WHERE a.event_id=e.id) n FROM events e").fetchall()
    counts={}
    for r in c.execute("SELECT a.student_id sid,COALESCE(e.type,'event') type,a.status,COUNT(*) n FROM attendance a JOIN events e ON e.id=a.event_id GROUP BY a.student_id,COALESCE(e.type,'event'),a.status").fetchall():
        counts[(r["sid"],r["type"],r["status"])]=r["n"]
    out=[]
    for s_ in students:
        d={"id":s_["id"],"name":s_["name"],"year":s_["year"],"roll_no":s_["roll_no"] or "","department":s_["department"] or "","active":s_["active"],"dropout_date":s_["dropout_date"],"exit_type":(s_["exit_type"] if "exit_type" in s_.keys() else None)}
        for kind,prefix in (("event","ev"),("meeting","mt")):
            # "Conducted" = created for the student's year (or All Years) and dated today or earlier, or already has attendance.
            d[prefix+"_total"]=sum(1 for e in evs if e["type"]==kind and e["year"] in ("All Years",s_["year"]) and (e["event_date"]<=today or e["n"]>0)
                                   and not dropped_for_event(s_["active"],s_["dropout_date"],e["event_date"]))
            for st in ("P","A","PM"):
                d[f"{prefix}_{st.lower()}"]=counts.get((s_["id"],kind,st),0)
        out.append(d)
    return out

@app.route("/students/all")
@login_required
def roster_all():
    """Students page. Three SEPARATE lists: Active students, Dropouts, Passed out (finished the course)."""
    q=request.args.get("q","").strip(); year=request.args.get("year","")
    show=request.args.get("show","active"); show=show if show in ("active","dropout","passedout") else "active"
    eyear=request.args.get("eyear","").strip(); eyear=eyear if (eyear.isdigit() and len(eyear)==4 and show!="active") else ""
    cond={"active":"COALESCE(active,1)=1",
          "dropout":"COALESCE(active,1)=0 AND COALESCE(exit_type,'dropout')<>'passedout'",
          "passedout":"COALESCE(active,1)=0 AND exit_type='passedout'"}
    base="SELECT id,name,year,email,roll_no,department,COALESCE(active,1) active,dropout_date,exit_type FROM students WHERE (name LIKE ? OR COALESCE(roll_no,'') LIKE ?)"
    args=[f"%{q}%",f"%{q}%"]
    if year in YEARS: base+=" AND year=?"; args.append(year)
    with connect() as c:
        rows=c.execute(base+" AND "+cond[show]+(" AND substr(dropout_date,1,4)=?" if eyear else "")+" ORDER BY "+("dropout_date DESC," if show!="active" else "")+"year,name",args+([eyear] if eyear else [])).fetchall()
        exit_years=sorted({str(date.today().year),str(date.today().year-1)}|{r[0] for r in c.execute("SELECT DISTINCT substr(dropout_date,1,4) FROM students WHERE "+cond["dropout" if show=="dropout" else "passedout"]+" AND COALESCE(dropout_date,'')<>''").fetchall() if r[0]},reverse=True)
        tab_counts={k:c.execute(base.replace("SELECT id,name,year,email,roll_no,department,COALESCE(active,1) active,dropout_date,exit_type","SELECT COUNT(*)")+" AND "+v,args).fetchone()[0] for k,v in cond.items()}
    return render_template("roster_all.html",rows=rows,q=q,year=year,years=YEARS,show=show,tab_counts=tab_counts,eyear=eyear,exit_years=exit_years,this_year=str(date.today().year))

@app.route("/students")
@login_required
def students():
    q=request.args.get("q","").strip(); year=request.args.get("year","")
    sql="SELECT id,name,year,email,roll_no,department,COALESCE(active,1) active,dropout_date,exit_type FROM students WHERE name LIKE ?"
    args=[f"%{q}%"]
    if year in YEARS: sql+=" AND year=?"; args.append(year)
    sql+=" ORDER BY year,name"
    with connect() as c:
        base=c.execute(sql,args).fetchall()
        rows=compute_student_stats(c,base)
    detail=None
    if q and rows:
        exact=[r for r in rows if r["name"].casefold()==q.casefold()]
        if len(rows)==1: detail=rows[0]
        elif exact: detail=exact[0]
    return render_template("students.html",rows=rows,q=q,year=year,years=YEARS,detail=detail)

@app.route("/students/<int:sid>")
@login_required
def student_detail(sid):
    with connect() as c:
        s_=c.execute("SELECT id,name,year,email,roll_no,department,COALESCE(active,1) active,dropout_date,exit_type FROM students WHERE id=?",(sid,)).fetchone()
        if not s_: abort(404)
        stats=compute_student_stats(c,[s_])[0]
        records=c.execute("SELECT e.id,e.name,e.event_date,e.year,COALESCE(e.type,'event') type,a.status,a.marked_at FROM attendance a JOIN events e ON e.id=a.event_id WHERE a.student_id=? ORDER BY e.event_date DESC,e.id DESC",(sid,)).fetchall()
    return render_template("student_detail.html",detail=stats,records=records)

@app.route("/reports")
@login_required
def reports():
    start=request.args.get("from",""); end=request.args.get("to",""); order=clean_order(request.args.get("order",""))
    with connect() as c:
        evs=c.execute("SELECT e.*,SUM(a.status='P') p,SUM(a.status='A') a,SUM(a.status='PM') pm FROM events e LEFT JOIN attendance a ON a.event_id=e.id WHERE (?='' OR e.event_date>=?) AND (?='' OR e.event_date<=?) AND COALESCE(e.report_hidden,0)=0 GROUP BY e.id ORDER BY e.event_date DESC,e.id DESC",(start,start,end,end)).fetchall()
        cols=c.execute("SELECT id,name,event_date,year,COALESCE(type,'event') type FROM events WHERE (?='' OR event_date>=?) AND (?='' OR event_date<=?) AND COALESCE(report_hidden,0)=0 ORDER BY event_date,id",(start,start,end,end)).fetchall()
        studs=c.execute("SELECT id,name,year,COALESCE(active,1) active,dropout_date FROM students "+EXCEL_ORDER_SQL).fetchall()
        att={(r["student_id"],r["event_id"]):r["status"] for r in c.execute("SELECT student_id,event_id,status FROM attendance").fetchall()}
    studs=order_students(studs,order,cols,att)
    matrix=[(s_["name"],s_["year"],[cell_status(att,s_,e) for e in cols]) for s_ in studs]
    return render_template("reports.html",events=evs,cols=cols,matrix=matrix,start=start,end=end,order=order,orders=REPORT_ORDERS,hidden=hidden_report_count())

@app.route("/reports/export.<fmt>")
@login_required
def export_report(fmt):
    """Combined report in the Final 22 layout: Sl. No. | Name | Roll Number | Year | Mail | one column per event/meeting
    (name, date, Event/Meeting on top; P / A / PM below, events in date order) | Remarks | attendance %. Excel, PDF or Word."""
    if fmt not in report_center.SPEC: abort(404)
    start=request.args.get("from","").strip(); end=request.args.get("to","").strip()
    kind=clean_kind(request.args.get("kind","both")); order=clean_order(request.args.get("order",""))
    year=request.args.get("year",""); year=year if year in YEARS else ""
    perm=request.args.get("perm","1")!="0"; hidden=request.args.get("hidden")=="1"
    if start and end and start>end: start,end=end,start
    with connect() as c: ds=report_center.load(c,start,end,kind,year,hidden,order)
    spec=report_center.matrix_spec(ds,perm)
    suffix={"events":"Events.","meetings":"Meetings.","both":"Events and Meetings."}[kind]
    tag={"most":"MostAttendanceFirst.","least":"LeastAttendanceFirst."}.get(order,"")
    filename=f"{start or 'All Dates'} to {end or 'All Dates'}.{tag}{suffix}Report.{fmt}"
    return send_file(report_center.SPEC[fmt](spec),as_attachment=True,download_name=download_filename(filename),mimetype=report_center.MIME[fmt])

@app.route("/reports/event/<int:eid>.<fmt>")
@login_required
def export_event(eid,fmt):
    """Full report of ONE event/meeting (every student of its year: Present / Absent / Permission + counts and %).
    Independent of 'Reset reports'."""
    if fmt not in report_center.SPEC: abort(404)
    e=get_event(eid)
    if not e: abort(404)
    with connect() as c: spec=report_center.event_report_spec(c,e)
    return send_file(report_center.SPEC[fmt](spec),as_attachment=True,download_name=download_filename(f"{e['name']}.Report.{fmt}"),mimetype=report_center.MIME[fmt])

def month_bounds(month):
    """Return (month 'YYYY-MM', first day, last day) for a month string; falls back to the current month."""
    try:
        month_start=date.fromisoformat(month+"-01")
    except ValueError:
        month_start=date.today().replace(day=1)
    next_month=(month_start.replace(day=28)+timedelta(days=4)).replace(day=1)
    return month_start.strftime("%Y-%m"),month_start,next_month-timedelta(days=1)

def monthly_rows(c,start,end,kind="both",order="excel"):
    """One row per (event/meeting, student). Students are listed as per the uploaded Excel sheet, or by the
    number of events/meetings attended in the month (most / least Present first)."""
    rows=[dict(r) for r in c.execute(f"""SELECT e.id event_id,e.name event_name,e.event_date,COALESCE(e.type,'event') etype,s.id student_id,s.name student_name,s.year,a.status status,COALESCE(s.active,1) active,s.dropout_date,COALESCE(s.sort_order,s.id) sort_order
        FROM events e JOIN students s ON (e.year='All Years' OR e.year=s.year)
        LEFT JOIN attendance a ON a.event_id=e.id AND a.student_id=s.id
        WHERE e.event_date BETWEEN ? AND ? AND {kind_clause(kind)} AND COALESCE(e.report_hidden,0)=0
        ORDER BY e.event_date,e.id,s.year,COALESCE(s.active,1) DESC,COALESCE(s.sort_order,s.id),s.id""",(start,end)).fetchall()]
    if order in ("most","least"):
        present={}
        for r in rows:
            if r["status"]=="P": present[r["student_id"]]=present.get(r["student_id"],0)+1
        people={r["student_id"]:r for r in rows}
        def key(sid):
            r=people[sid]; p=present.get(sid,0)
            return (YEARS.index(r["year"]) if r["year"] in YEARS else 9, 0 if r["active"] else 1, (-p if order=="most" else p), r["sort_order"], sid)
        rank={sid:i for i,sid in enumerate(sorted(people,key=key))}
        rows.sort(key=lambda r:(r["event_date"],r["event_id"],rank[r["student_id"]]))
    return rows

def monthly_workbook(rows,kind="both"):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Monthly Attendance"
    ws.append(["Event Name","Event Date","STUDENT NAME","Year","P","A","PM"]+(["Type"] if kind=="both" else [])+["Remarks"])
    for r in rows:
        status=r["status"] or ""
        line=[r["event_name"],r["event_date"],r["student_name"],r["year"],"P" if status=="P" else "","A" if status=="A" else "","PM" if status=="PM" else ""]
        if kind=="both": line.append("Meeting" if r["etype"]=="meeting" else "Event")
        line.append("Dropout" if (not status and dropped_for_event(r["active"],r["dropout_date"],r["event_date"])) else "")
        ws.append(line)
    bio=io.BytesIO(); wb.save(bio); bio.seek(0)
    return bio

EMAIL_RE=re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
def classify_recipient(value):
    """Return 'email', 'phone' or None for the single 'email or phone' input."""
    v=value.strip()
    if EMAIL_RE.match(v): return "email"
    digits=re.sub(r"[\s\-().]","",v)
    if re.fullmatch(r"\+?\d{8,15}",digits): return "phone"
    return None

class NotConfigured(RuntimeError):
    """Raised when email/SMS credentials are missing."""

@app.route("/reports/monthly",methods=["GET","POST"])
@login_required
def monthly_report():
    month,month_start,month_end=month_bounds(request.values.get("month",date.today().strftime("%Y-%m")))
    order=clean_order(request.values.get("order",""))
    if request.method=="POST":
        recipient=request.form.get("recipient","").strip()
        mode=classify_recipient(recipient)
        if not mode:
            flash("Enter a valid email address or phone number.","error")
            return redirect(url_for("monthly_report",month=month,order=order))
        try:
            if mode=="email":
                send_monthly_email(start=month_start.isoformat(),end=month_end.isoformat(),recipient_override=recipient,order=order)
                flash(f"Monthly report (events and meetings) emailed to {recipient}.","success")
            else:
                channel=send_monthly_sms(recipient,month_start.isoformat(),month_end.isoformat())
                flash(f"Monthly report summary sent to {recipient} by {channel}.","success")
        except NotConfigured as ex:
            flash(str(ex),"error")
        except Exception as ex:
            app.logger.exception("Monthly report sending failed")
            if mode=="email":
                flash("Email could not be sent. Check SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD and SMTP_FROM settings.","error")
            else:
                flash(f"Message could not be sent: {ex}","error")
        return redirect(url_for("monthly_report",month=month,order=order))
    with connect() as c:
        rows=c.execute("SELECT e.id,e.name,e.event_date,e.year,COALESCE(e.type,'event') type,SUM(a.status='P') p,SUM(a.status='A') a,SUM(a.status='PM') pm FROM events e LEFT JOIN attendance a ON a.event_id=e.id WHERE e.event_date BETWEEN ? AND ? AND COALESCE(e.report_hidden,0)=0 GROUP BY e.id ORDER BY e.event_date,e.id",(month_start.isoformat(),month_end.isoformat())).fetchall()
    return render_template("monthly_report.html",month=month,month_label=month_start.strftime("%B %Y"),rows=rows,start=month_start.isoformat(),end=month_end.isoformat(),order=order,orders=REPORT_ORDERS,hidden=hidden_report_count(),
                           share_text=report_share_text(month_start.strftime("%B %Y"),rows),country_code=os.environ.get("DEFAULT_COUNTRY_CODE","+91"))

@app.route("/reports/monthly.<fmt>")
@login_required
def export_monthly_report(fmt):
    if fmt not in report_center.SPEC: abort(404)
    month,month_start,month_end=month_bounds(request.args.get("month",date.today().strftime("%Y-%m")))
    kind=clean_kind(request.args.get("kind","both")); order=clean_order(request.args.get("order",""))
    with connect() as c:
        rows=monthly_rows(c,month_start.isoformat(),month_end.isoformat(),kind,order)
    suffix={"events":"Events.","meetings":"Meetings.","both":"Events and Meetings."}[kind]
    tag={"most":"MostAttendanceFirst.","least":"LeastAttendanceFirst."}.get(order,"")
    name=download_filename(f"{month}.Monthly.{tag}{suffix}Report.{fmt}")
    if fmt=="xlsx": return send_file(monthly_workbook(rows,kind),as_attachment=True,download_name=name,mimetype=report_center.MIME["xlsx"])
    spec=report_center.monthly_spec(rows,kind,month_start.strftime("%B %Y"))
    return send_file(report_center.SPEC[fmt](spec),as_attachment=True,download_name=name,mimetype=report_center.MIME[fmt])

@app.route("/settings",methods=["GET","POST"])
@login_required
def settings():
    user_id = session.get("user_id")
    with connect() as c:
        current_user = c.execute("SELECT * FROM users WHERE id=?", (user_id,)).fetchone()
        if not current_user:
            current_user = c.execute("SELECT * FROM users LIMIT 1").fetchone()

    if request.method=="POST":
        action = request.form.get("action")
        if action == "update_account":
            new_username = request.form.get("username", "").strip()
            new_password = request.form.get("password", "").strip()
            if not new_username:
                flash("Username cannot be empty.", "error"); return redirect(url_for("settings"))
            if new_password and len(new_password)<6:
                flash("Password must be at least 6 characters.", "error"); return redirect(url_for("settings"))
            with connect() as c:
                dup = c.execute("SELECT id FROM users WHERE lower(username)=lower(?) AND id!=?", (new_username, current_user["id"])).fetchone()
                if dup:
                    flash("That username is already taken by another account.", "error"); return redirect(url_for("settings"))
                if new_password:
                    c.execute("UPDATE users SET username=?, password_hash=? WHERE id=?", (new_username, generate_password_hash(new_password), current_user["id"]))
                else:
                    c.execute("UPDATE users SET username=? WHERE id=?", (new_username, current_user["id"]))
            session["username"] = new_username
            flash("Account details updated successfully!", "success")
            return redirect(url_for("settings"))

        elif action == "set_recovery":
            rec,err=_recovery_from_form(request.form)
            if err: flash(err,"error")
            else:
                with connect() as c: c.execute("UPDATE users SET q1=?,a1=?,q2=?,a2=?,q3=?,a3=? WHERE id=?",(rec[0][0],rec[0][1],rec[1][0],rec[1][1],rec[2][0],rec[2][1],current_user["id"]))
                flash("Recovery questions saved.","success")
            return redirect(url_for("settings"))

        elif action == "set_pin":
            pin=request.form.get("pin","").strip(); pin2=request.form.get("pin2","").strip()
            if request.form.get("remove")=="1":
                with connect() as c: c.execute("UPDATE users SET pin_hash=NULL WHERE id=?",(current_user["id"],))
                flash("Quick-login PIN removed.","success")
            elif not (pin.isdigit() and 4<=len(pin)<=6) or pin!=pin2:
                flash("Enter a 4 to 6 digit PIN twice (digits only, both entries must match).","error")
            else:
                with connect() as c: c.execute("UPDATE users SET pin_hash=? WHERE id=?",(generate_password_hash(pin),current_user["id"]))
                flash("Quick-login PIN saved. You can now use 'Login with PIN' on the sign-in page.","success")
            return redirect(url_for("settings"))

        else:
            session["theme"]=request.form.get("theme","navy")
            session["rows_per_page"]=request.form.get("rows_per_page","25")
            session["date_format"]=request.form.get("date_format","YYYY-MM-DD")
            flash("Personal preferences saved for this session.","success")
            return redirect(url_for("settings"))

    return render_template("settings.html", current_user=current_user, questions=RECOVERY_QUESTIONS)

def send_monthly_email(start=None,end=None,recipient_override=None,order="excel"):
    host=os.environ.get("SMTP_HOST"); user=os.environ.get("SMTP_USER"); password=os.environ.get("SMTP_PASSWORD")
    recipient=recipient_override or os.environ.get("REPORT_RECIPIENT")
    if not all((host,user,password,recipient)): raise NotConfigured("Email is not configured. Set SMTP_HOST, SMTP_USER and SMTP_PASSWORD on the server (see README.md).")
    if not start or not end:
        first=date.today().replace(day=1); previous=first-timedelta(days=1)
        start=previous.replace(day=1).isoformat(); end=previous.isoformat()
    with connect() as c:
        rows=monthly_rows(c,start,end,"both",order)
    body = f"AttendEase monthly attendance report (events and meetings): {start} to {end}\n\n"
    body += "\n".join(
        f"{r['event_date']} | {r['event_name']} ({'Meeting' if r['etype']=='meeting' else 'Event'}) | {r['student_name']} | {r['year']} | Status: {r['status'] or ('Dropout' if dropped_for_event(r['active'],r['dropout_date'],r['event_date']) else 'Not marked')}"
        for r in rows
    ) or "No events or meetings in this period."
    month_label=date.fromisoformat(start).strftime('%B %Y')
    excel=monthly_workbook(rows,"both")
    msg=EmailMessage(); msg["Subject"]=f"AttendEase attendance report — {month_label}"; msg["From"]=os.environ.get("SMTP_FROM",user); msg["To"]=recipient; msg.set_content(body)
    msg.add_attachment(excel.getvalue(), maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=download_filename(f"{start[:7]}.Monthly.Report.xlsx"))
    with smtplib.SMTP(host,int(os.environ.get("SMTP_PORT","587")),timeout=20) as server:
        server.starttls(); server.login(user,password); server.send_message(msg)
    audit("Monthly email sent",f"{recipient}; {start} to {end}")

def normalize_phone(value):
    """Digits with a leading +. A bare 10-digit number gets DEFAULT_COUNTRY_CODE (default +91)."""
    digits=re.sub(r"[^\d+]","",value)
    if digits.startswith("+"): return digits
    digits=digits.lstrip("0") if len(digits)>10 else digits
    if len(digits)==10: return os.environ.get("DEFAULT_COUNTRY_CODE","+91")+digits
    return "+"+digits

def send_monthly_sms(phone,start,end):
    """Send the month's events+meetings summary by SMS or WhatsApp through Twilio (credentials via environment variables)."""
    sid=os.environ.get("TWILIO_ACCOUNT_SID"); token=os.environ.get("TWILIO_AUTH_TOKEN")
    channel=os.environ.get("SMS_CHANNEL","sms").strip().lower()
    sender=os.environ.get("TWILIO_WHATSAPP_FROM") if channel=="whatsapp" else os.environ.get("TWILIO_FROM")
    if not (sid and token and sender):
        raise NotConfigured("Phone sending is not configured. Set TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN and TWILIO_FROM (or TWILIO_WHATSAPP_FROM with SMS_CHANNEL=whatsapp) on the server, or enter an email address instead.")
    with connect() as c:
        evs=c.execute("SELECT e.name,e.event_date,e.year,COALESCE(e.type,'event') type,SUM(a.status='P') p,SUM(a.status='A') a,SUM(a.status='PM') pm FROM events e LEFT JOIN attendance a ON a.event_id=e.id WHERE e.event_date BETWEEN ? AND ? AND COALESCE(e.report_hidden,0)=0 GROUP BY e.id ORDER BY e.event_date,e.id",(start,end)).fetchall()
    label=date.fromisoformat(start).strftime("%B %Y")
    lines=[f"AttendEase report - {label}"]
    if not evs: lines.append("No events or meetings this month.")
    for e in evs:
        lines.append(f"{e['event_date']} {e['name']} ({'Meeting' if e['type']=='meeting' else 'Event'}, {e['year']}): P {e['p'] or 0}, A {e['a'] or 0}, PM {e['pm'] or 0}")
    text="\n".join(lines)
    if len(text)>1500: text=text[:1480].rstrip()+"\n...(truncated)"
    to=normalize_phone(phone)
    data={"To":("whatsapp:"+to) if channel=="whatsapp" else to,"From":sender,"Body":text}
    if channel=="whatsapp" and not sender.startswith("whatsapp:"): data["From"]="whatsapp:"+sender
    req=urllib.request.Request(f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",data=urllib.parse.urlencode(data).encode(),method="POST")
    req.add_header("Authorization","Basic "+base64.b64encode(f"{sid}:{token}".encode()).decode())
    try:
        with urllib.request.urlopen(req,timeout=20) as resp: resp.read()
    except urllib.error.HTTPError as ex:
        detail=""
        try: detail=json.loads(ex.read().decode()).get("message","")
        except Exception: pass
        raise RuntimeError(detail or f"provider error {ex.code}")
    audit("Monthly SMS sent",f"{to}; {start} to {end}; channel={channel}")
    return "WhatsApp" if channel=="whatsapp" else "SMS"

def start_scheduler():
    if os.environ.get("DISABLE_SCHEDULER")=="1": return
    scheduler=BackgroundScheduler(daemon=True)
    scheduler.add_job(send_monthly_email,"cron",day=1,hour=8,minute=0,id="monthly_report",replace_existing=True)
    scheduler.start()
if os.environ.get("WERKZEUG_RUN_MAIN")=="true" or not app.debug:
    try: start_scheduler()
    except Exception: app.logger.exception("Scheduler did not start")


# ---------------------------------------------------------------- Registration (PIN + recovery questions) & password recovery
# No email / phone number, no OTP and no device check. A new user sets a password, a login PIN and 3 recovery questions.
# Forgot password = answer at least 2 of the 3 recovery questions correctly.
def send_sms_text(phone, text):
    """Send a text message through Twilio (credentials in environment variables, same as the monthly report)."""
    sid=os.environ.get("TWILIO_ACCOUNT_SID"); token=os.environ.get("TWILIO_AUTH_TOKEN")
    channel=os.environ.get("SMS_CHANNEL","sms").strip().lower()
    sender=os.environ.get("TWILIO_WHATSAPP_FROM") if channel=="whatsapp" else os.environ.get("TWILIO_FROM")
    if not (sid and token and sender):
        raise NotConfigured("SMS is not configured on the server (TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN and TWILIO_FROM), so the OTP cannot be sent to a phone number. Register with an email address instead, or ask the administrator to configure SMS.")
    data={"To":("whatsapp:"+phone) if channel=="whatsapp" else phone,"From":sender,"Body":text}
    if channel=="whatsapp" and not sender.startswith("whatsapp:"): data["From"]="whatsapp:"+sender
    req=urllib.request.Request(f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",data=urllib.parse.urlencode(data).encode(),method="POST")
    req.add_header("Authorization","Basic "+base64.b64encode(f"{sid}:{token}".encode()).decode())
    try:
        with urllib.request.urlopen(req,timeout=20) as resp: resp.read()
    except urllib.error.HTTPError as ex:
        detail=""
        try: detail=json.loads(ex.read().decode()).get("message","")
        except Exception: pass
        raise RuntimeError(detail or f"provider error {ex.code}")


RECOVERY_QUESTIONS=["What is your mother's first name?","What was the name of your first school?","What was your childhood nickname?",
    "What is the name of your favourite teacher?","In which city were you born?","What is your favourite movie?",
    "What was the name of your first pet?","What is your best friend's name?","What is your favourite food?","What was your first mobile phone brand?"]
FP_FAILS={}   # username -> (failed attempts, locked-until)

def norm_answer(v): return " ".join((v or "").lower().split())

def _recovery_from_form(form):
    """Returns (list of (question, answer_hash), error)."""
    qs=[form.get(f"q{i}","").strip() for i in (1,2,3)]; ans=[norm_answer(form.get(f"a{i}")) for i in (1,2,3)]
    if any(q not in RECOVERY_QUESTIONS for q in qs) or len(set(qs))<3: return None,"Choose 3 different recovery questions."
    if any(len(a)<2 for a in ans): return None,"Answer all 3 recovery questions (at least 2 characters each)."
    return [(q,generate_password_hash(a)) for q,a in zip(qs,ans)],None

def _valid_pin(pin,pin2): return pin.isdigit() and 4<=len(pin)<=6 and pin==pin2

@app.route("/register", methods=["GET", "POST"])
def register():
    if session.get("logged_in"): return redirect(url_for("dashboard"))
    def show(): return render_template("register.html",questions=RECOVERY_QUESTIONS,form=request.form)
    if request.method=="POST":
        f=request.form; username=f.get("username","").strip(); password=f.get("password","").strip()
        pin=f.get("pin","").strip(); pin2=f.get("pin2","").strip()
        if not username or not password: flash("Username and password are required.","error"); return show()
        if len(password)<6: flash("Password must be at least 6 characters.","error"); return show()
        if not _valid_pin(pin,pin2): flash("Set a 4 to 6 digit PIN and confirm it (digits only, both entries must match).","error"); return show()
        rec,err=_recovery_from_form(f)
        if err: flash(err,"error"); return show()
        with connect() as c:
            if c.execute("SELECT id FROM users WHERE lower(username)=lower(?)",(username,)).fetchone():
                flash("That username is already taken. Choose another or log in.","error"); return show()
        with connect() as c:
            c.execute("""INSERT INTO users(username,email,password_hash,pin_hash,q1,a1,q2,a2,q3,a3) VALUES(?,?,?,?,?,?,?,?,?,?)""",
                      (username,f"{username.lower()}@no-email.local",generate_password_hash(password),generate_password_hash(pin),
                       rec[0][0],rec[0][1],rec[1][0],rec[1][1],rec[2][0],rec[2][1]))
        flash("Account created. You can now log in with your password or your PIN.","success")
        return redirect(url_for("login"))
    return show()

@app.route("/forgot-password", methods=["GET","POST"])
def forgot_password():
    """Recover a password by answering the recovery questions - 2 out of 3 correct is enough."""
    stage="find"; questions=[]; action=request.form.get("action") if request.method=="POST" else ""
    def get_user(uid):
        with connect() as c: return c.execute("SELECT * FROM users WHERE id=?",(uid,)).fetchone()
    if action=="find":
        uname=request.form.get("username","").strip()
        with connect() as c: u=c.execute("SELECT * FROM users WHERE lower(username)=lower(?)",(uname,)).fetchone()
        if not u or not u["q1"]:
            flash("No recovery questions are set for that username. If you can still log in, set them in Settings; otherwise ask the administrator.","error")
        else: session["fp_user"]=u["id"]; session.pop("fp_ok",None); stage="answer"
    elif action=="answer":
        u=get_user(session.get("fp_user"))
        if not u: return redirect(url_for("forgot_password"))
        key=u["username"].lower(); fails,until=FP_FAILS.get(key,(0,0)); stage="answer"
        if until>time.time(): flash("Too many wrong attempts. Please try again after 15 minutes.","error")
        else:
            ok=sum(1 for i in (1,2,3) if check_password_hash(u[f"a{i}"],norm_answer(request.form.get(f"a{i}"))))
            if ok>=2: FP_FAILS.pop(key,None); session["fp_ok"]=u["id"]; session["fp_ok_until"]=time.time()+600; stage="reset"
            else:
                fails+=1; FP_FAILS[key]=(fails,time.time()+900 if fails>=5 else 0)
                flash("Not enough correct answers. At least 2 of the 3 must be correct.","error")
    elif action=="reset":
        uid=session.get("fp_ok")
        if not uid or session.get("fp_ok_until",0)<time.time(): flash("Session expired. Please start again.","error"); return redirect(url_for("forgot_password"))
        pw=request.form.get("password","").strip()
        if len(pw)<6 or pw!=request.form.get("password2","").strip(): flash("Password must be at least 6 characters and both entries must match.","error"); stage="reset"
        else:
            with connect() as c: c.execute("UPDATE users SET password_hash=? WHERE id=?",(generate_password_hash(pw),uid))
            for k in ("fp_user","fp_ok","fp_ok_until"): session.pop(k,None)
            flash("Password changed. Please log in with your new password.","success"); return redirect(url_for("login"))
    if stage=="answer":
        u=get_user(session.get("fp_user")); questions=[u["q1"],u["q2"],u["q3"]]
    return render_template("forgot_password.html",stage=stage,questions=questions)

# ---------------------------------------------------------------- Letter (Word .docx)
import letter_builder
LETTER_TEMPLATE=os.path.join(BASE,"letter_template","Letter.docx")
# Which attendance statuses are listed under each department in the letter.
# Change this constant (or the dropdown on the Letter page) to include Permission students too: ("P","PM").
LETTER_DEFAULT_STATUSES=("P",)
LETTER_STATUS_CHOICES={"P":("P",),"P+PM":("P","PM")}

def collect_rolls(event_id, statuses, selected=None):
    """Roll numbers of the event/meeting's students grouped by department code.
    Returns (rolls_by_code, names of students whose department is not part of the letter)."""
    rolls={}; unmapped=[]
    if not event_id: return rolls,unmapped
    marks=",".join("?"*len(statuses))
    with connect() as c:
        rows=c.execute(f"""SELECT s.name,s.roll_no,s.department FROM attendance a JOIN students s ON s.id=a.student_id
                           WHERE a.event_id=? AND a.status IN ({marks}) ORDER BY s.roll_no,s.name""",(event_id,*statuses)).fetchall()
    depts=get_departments()
    allowed={d["code"] for d in (depts if selected is None else selected)}
    for r in rows:
        code=resolve_department(r["department"],depts)
        label=(r["roll_no"] or "").strip() or r["name"]   # fall back to the name if no roll number was uploaded
        if code in allowed: rolls.setdefault(code,[]).append(label)
        else: unmapped.append(f"{r['name']} ({r['department'] or 'no department'})")
    return rolls,unmapped

def _letter_form_context(**extra):
    subject,body="",""   # subject and body start empty; they are typed in before generating each letter
    with connect() as c:
        items=c.execute("SELECT id,name,event_date,year,COALESCE(type,'event') type FROM events ORDER BY event_date DESC,id DESC").fetchall()
    depts=get_departments()
    ctx={"items":items,"subject":subject,"body":body,"event_id":"","include":"P","preview":None,"departments":depts,
         "checked":{str(d["id"]) for d in depts if d["enabled"]}}
    ctx.update(extra)
    return ctx

@app.route("/letter",methods=["GET","POST"])
@login_required
def letter():
    if request.method=="GET":
        return render_template("letter.html",**_letter_form_context())
    subject=request.form.get("subject","").strip()
    body_text=request.form.get("body","").strip()
    include=request.form.get("include","P"); statuses=LETTER_STATUS_CHOICES.get(include,LETTER_DEFAULT_STATUSES)
    eid=request.form.get("event_id","").strip()
    event=get_event(int(eid)) if eid.isdigit() else None
    checked=set(request.form.getlist("dept"))
    save_department_selection(checked)                       # remembered for the next letter
    if not subject or not body_text:
        flash("Enter both the subject and the body of the letter.","error")
        return render_template("letter.html",**_letter_form_context(subject=subject,body=body_text,event_id=eid,include=include,checked=checked))
    selected=[d for d in get_departments() if str(d["id"]) in checked]
    rolls,unmapped=collect_rolls(event["id"] if event else None,statuses,selected)
    if request.form.get("action")=="preview":
        names={d["code"]:d["name"] for d in selected}
        preview={"counts":[(names[d["code"]],len(rolls[d["code"]])) for d in selected if d["code"] in rolls],"unmapped":unmapped,"event":event["name"] if event else None}
        return render_template("letter.html",**_letter_form_context(subject=subject,body=body_text,event_id=eid,include=include,preview=preview,checked=checked))
    data,placed=letter_builder.build_letter(LETTER_TEMPLATE,subject,body_text,rolls,departments=selected)
    if request.form.get("action")=="generate_pdf":
        audit("Letter generated (PDF)",f"event={event['name'] if event else 'none'}; roll numbers placed={placed}")
        return send_file(pdf_tools.docx_to_pdf(data),as_attachment=True,download_name=download_filename(f"Letter - {event['name']}.pdf" if event else "Letter.pdf"),mimetype="application/pdf")
    audit("Letter generated",f"event={event['name'] if event else 'none'}; departments={len(selected)}; roll numbers placed={placed}")
    name=download_filename(f"Letter - {event['name']}.docx" if event else "Letter.docx")
    return send_file(io.BytesIO(data),as_attachment=True,download_name=name,mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.errorhandler(ImportError)
def missing_library(ex):
    """A PDF / Word library is not installed on this server: tell the user what to do instead of a blank error page."""
    app.logger.exception("Missing library")
    flash(f"This download needs a Python package that is not installed on the server ({ex.name or ex}). Run: pip install -r requirements.txt and restart the app.","error")
    return redirect(request.referrer or url_for("dashboard"))

if __name__=="__main__":
    app.run(host="0.0.0.0",port=int(os.environ.get("PORT","5000")),debug=False)
