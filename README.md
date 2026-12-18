# AttendEase — Flask Attendance Website

A navy-blue and purple Flask app for Excel roster uploads, event creation, event QR generation, 5-minute QR check-in, P/A/PM status views, student search, Excel exports, date-range reports, and configurable monthly email summaries.

## Run locally (Windows PowerShell)

```powershell
py -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
$env:SECRET_KEY="replace-with-a-long-random-secret"
$env:ATTENDANCE_USER="attendee"
$env:ATTENDANCE_PASSWORD="choose-a-strong-password"
python app.py
```

Open `http://127.0.0.1:5000`. If environment variables are not set, local testing defaults are username `attendee` and password `ChangeMe123!`. Change these before any deployment.

## Workflow
1. Sign in and upload .xlsx student rosters separately for 2nd, 3rd, and 4th Year.
2. Create an event and choose the applicable year or All Years.
3. Open the event and click **Generate / Regenerate 5-minute QR Code**. You may regenerate it whenever needed; on Render set `PUBLIC_BASE_URL` to your public HTTPS URL so phones open the correct site.
4. Students scan the QR, enter the name as listed in the uploaded roster, and choose their year. A successful submission displays `ATTENDANCE MARKED`; unregistered/mismatched names display `USER details not found!`.
5. Duplicate submissions are blocked. If an expired session marked a student `A`, scanning a newly regenerated QR can upgrade that student to `P`. After each session expires, roster students without a submission are marked `A`.
6. Open the event to view P/A/PM counts and click each count to see its student list. Event Excel files include event name/date plus student name/year/status and use `<Event Name>.Report.xlsx`. Combined date-range files use `<From Date> to <To Date>.Report.xlsx` and include each event name, date, and P/A/PM status.
7. Open **Monthly Report** from the navigation to select a month, download its Excel summary, or email the monthly summary to a recipient (SMTP settings required).

## Excel roster format
Use `.xlsx` files. Put student names in the first column; the first row may be a header named `Name` or `Student Name`. An email column is optional. Upload a separate file for each year. Duplicate names in the same year are updated instead of duplicated.

## Monthly email
The dashboard/navigation now includes a Monthly Report page with month selection, Excel download, and a form to email the summary to a chosen recipient. Set `SMTP_HOST`, `SMTP_PORT` (usually `587`), `SMTP_USER`, `SMTP_PASSWORD`, and `REPORT_RECIPIENT`. Optional `SMTP_FROM` controls the sender. A scheduler attempts to send the previous month's event summary on the first day of the month at 08:00 server time while the app process is running. For reliable production scheduling, use a dedicated worker/scheduled job and configure monitoring.

## Render
This repo includes `render.yaml`; set a strong `ATTENDANCE_PASSWORD`, `PUBLIC_BASE_URL` (your public Render URL, including `https://`), and SMTP environment variables in Render. Start command: `gunicorn app:app`.

**Important persistence note:** SQLite and uploaded files are local. On hosts with ephemeral storage, data can be lost on redeploy/restart. Use a persistent disk or migrate to managed PostgreSQL/object storage before real-world use. The QR code must be generated after `PUBLIC_BASE_URL` is configured, so students' phones can open the deployed website.

## Scope and production checklist
- This starter uses username/password login only. Email OTP login, forgot-password, per-user accounts, and registered-email verification are not implemented in this version.
- The UI has personal preferences, but they are session preferences rather than database-backed profiles.
- The report screen provides event counts and an attendance matrix; year-specific pie charts, a detailed student percentage report, and emailed Excel attachments need additional implementation.
- Protect student information, use HTTPS, set strong environment secrets, back up the database, and test QR expiry/email delivery before using with real student records.


### Delete events

Logged-in admins can delete an event from the Dashboard event list or from its Event Details page. The app asks for confirmation first. Deleting an event also deletes its attendance records and invalidates its QR session; this cannot be undone, so export any report you need before deleting.

---

## Final 11 — what's new (everything above still applies)

**Create Event / Create Meeting.** The dashboard header has two buttons. Each opens its own creation page (name, date, applicable year, description). Applicable year: 1st, 2nd, 3rd, 4th Year or All Years. Events and meetings share the same QR/check-in workflow and are told apart by a type label.

**1st Year roster + Combined Sheet.** A 1st Year upload slot was added. Besides the student name, the uploader reads **Roll Number** and **Department** columns (matched by header name, case-insensitive; e.g. `Roll No`, `Roll Number`, `Department`, `Dept`, `Branch`). If there is no roll header, the column right after the name is used. The **Combined Sheet — All Years** bar opens a page listing every student (name, year, roll number, department) with search and a year filter.

**Event / meeting page.** Same layout as before plus a Present / Absent / Permission pie chart (drawn with CSS, no extra library or internet needed). The check-in page now offers 1st Year as well, and a student cannot submit twice in the same QR session (regenerating the QR starts a new session).

**Reports.**
- *Student Details:* per student, events conducted, meetings conducted, and P / A / PM for events and for meetings. Click a name (or search for one) to see two pie charts, one for events and one for meetings. "Conducted" means created for the student's year (or All Years) and dated today or earlier, or already holding attendance.
- *Combined Reports:* date filters plus three downloads — Excel for Events, Excel for Meetings, Excel for Meetings & Events. Cells hold P / A / PM (`—` = no record). The Student × Event/Meeting matrix shows both, labelled.
- *Monthly Report & Share:* month picker (auto-refreshes when the month changes), events and meetings in the table, three Excel downloads, and one box that accepts an **email address or a phone number**.
- *User Settings:* unchanged.

**Sending the monthly report.** Email uses the existing SMTP settings and attaches the Excel (events and meetings). A phone number receives the P/A/PM summary as text through **Twilio** (the app cannot text a phone by itself). Set `TWILIO_ACCOUNT_SID`, `TWILIO_AUTH_TOKEN` and `TWILIO_FROM` for SMS, or `SMS_CHANNEL=whatsapp` with `TWILIO_WHATSAPP_FROM` (e.g. `whatsapp:+14155238886`) for WhatsApp. `DEFAULT_COUNTRY_CODE` (default `+91`) is added to bare 10-digit numbers. If anything is missing the page shows a clear error instead of failing silently.

**Letter (Word .docx).** Dashboard → Letter. Only **Subject** and **Body** are editable; everything else comes from `letter_template/Letter.docx` unchanged. Pick an event or meeting and the roll numbers of its students are placed under the matching department heading on pages 2 and 3, using the department column of the uploaded sheets:

| Heading in letter | Excel value |
|---|---|
| Dept. of CSE | CSE |
| Dept. of CST | CST |
| Dept. of CAI (AI) | CAI |
| Dept. of ECE | ECE |
| Dept. of AI&ML | CAM |
| Dept. of CS | CSC |
| Dept. of DS | CSD |
| Dept. of EEE | EEE |
| Dept. of CIVIL | CIVIL |
| Dept. of AI&DS | CAD |

By default only students marked **Present (P)** are listed; the Letter page has a dropdown for Present + Permission (the default lives in `LETTER_DEFAULT_STATUSES` in `app.py`). "Preview roll numbers" shows the count per department and any student whose department is missing or unknown. To use a different letter, replace `letter_template/Letter.docx` (keep the greeting, "Yours Obediently," and the "Dept. of …" headings).

**Upgrading from Final 7.** Start Final 11 on your existing `attendease.db`: new columns (roll number, department, event type, check-in token) are added automatically and existing events, students and attendance are kept. Existing students get their roll number and department when their Excel sheet is uploaded again. New dependency: `lxml` (`pip install -r requirements.txt`).


---

## Final 12 — roster upload fix

- **Flexible Excel reader** (`roster_import.py`): title rows above the header, any header wording (Name, Student Name, Name of the Student, Candidate, Full Name…), S.No columns, Roll No./Regd No./Department/Dept/Branch/Email/Year columns in any order, several sheets in one workbook, sheets with no header row (columns are guessed from the values), full department names (e.g. "Computer Science and Engineering" → CSE), and `.csv` files.
- **One combined file:** if the sheet has a Year column (1, 2nd Year, II, IV year…) or sheet names such as "2nd Year", each student goes to that year; otherwise the year slot you uploaded into is used.
- **Result is always visible:** after Upload the page now opens at the top of the dashboard and shows what was imported (count per year, which columns were used, total students). If nothing could be read, the red message shows the first rows that were found so the problem is easy to spot.

---

## Final 13 — upload result is always visible

- Each year card shows how many students are **stored** for that year, and a status box under "Combined Sheet" shows the result of the latest upload (what was imported and which columns were used, or exactly why nothing was imported). The result is also kept after you reload the page.
- Old `.xls` / renamed files now get a clear "Save As .xlsx" message.
- If no name column can be recognised, a last-resort pass treats the most text-like column as the student names.

---

## Final 14 — roster sync, dropouts, Add student, new letter template

**Re-uploading a sheet updates the roster.** Upload the new Excel for a year and it is scanned again: students are matched by roll number (then by name); new students are added and changed roll number / department / email / name are updated. Anyone on the roster who is **missing from the new sheet** is treated as a **dropout** — before anything changes you get a "Review changes" page listing exactly who will become a dropout (Confirm or Cancel). A sheet that has a Year column or sheets named "1st Year"… can update several years in one go. Students already marked "Dropout" in a Status column (or on a sheet named "Dropouts") are ignored.

**Dropouts.** A dropout is removed from upcoming events and meetings (their attendance for those is deleted, they are no longer auto-marked absent, and they cannot check in to events held after the dropout date). Their earlier attendance is kept. In the Combined Reports Excel and on screen the cells for events after the dropout date show **Dropout**; the Monthly Excel has a **Remarks** column with "Dropout"; the single-event report shows it too. If the student appears in a later sheet they are re-activated.

**Add student.** Dashboard (Upload section) or Combined Sheet → **＋ Add student**: name, roll number, department, email and year. The student is added to the roster **and appended as a new row to the most recently uploaded Excel file of that year** (same columns, same look). **Download roster Excel** on the Combined Sheet page gives the current roster (one sheet per year + a Dropouts sheet) — you can upload it back at any time without losing anything.

**Letter.** The letter template is now `letter_template/Letter.docx`. Subject and body start **empty** on the Letter page; only these two change in the generated Word file. Roll numbers of the students who were **Present** in the chosen event/meeting are filled below their departments on pages 2 and 3 (dropdown to include Permission as well). To change the layout of the letter, replace `letter_template/Letter.docx`.

Upgrading from Final 13: start Final 14 on the same `attendease.db` — two columns (`active`, `dropout_date`) are added automatically.

---

## Final 17 — choose the letter's departments, Add department, dropout downloads

*(Built on Final 14. Remove student is included because the Add/Remove student forms use the departments.)*

**Departments in the letter.** The Letter page now has a tick-list **Departments in the letter**: the 10 standard departments (CSE, CST, CAI, CS, ECE, DS, AI&ML, EEE, CIVIL, AI&DS) plus any departments you have added. Only the ticked departments appear in the generated letter — in the **Signatures of HOD** list on page 1 and in the roll-number pages. The tick-list is remembered for the next letter.
- All standard departments ticked → the letter is exactly the same as before; added departments are placed at the **end** of the HOD list and of the roll-number pages.
- Some standard departments unticked → the department sections are rebuilt for the ticked departments only.

**Add department** (button on the Letter page, dashboard, Combined Sheet page, Add student and Remove student pages → *Departments* page). Enter the department name (and the code used in the Excel sheets, if different). The department is then offered in the Add student / Remove student forms (and an Excel sheet that uses the name or code is matched automatically) and its present students' roll numbers are filled in the letter. **Remove** deletes an added department (it disappears from the letter); standard departments are un-ticked instead.

**Student list downloads** (Combined Sheet page): *Download Excel — without dropouts*, *Download dropout students list* and the original *Download roster Excel* (all, with a Dropouts sheet). They follow the year filter.

**Remove student** (dashboard, Combined Sheet page): name + roll number + department → the student becomes a Dropout, is removed from upcoming events/meetings and is marked **Dropout** in the uploaded Excel sheet.

Upgrading from Final 14: start Final 17 on the same `attendease.db` (the departments table is created and filled automatically).

---

## Final 18 — report download order (as per Excel / most attendance first)

Combined Reports and Monthly Report now have a **Student order in the report** option that applies to the on-screen matrix and to every Excel download (events, meetings, both; monthly and the emailed monthly report):
- **As per uploaded Excel sheet** (default) — students in the same row order as the latest uploaded Excel sheet of each year (students added by hand come at the end, dropouts last);
- **Most attendance first** — students who attended (Present) more events/meetings come first;
- **Least attendance first** — the reverse.
The years stay grouped (1st, 2nd, 3rd, 4th). Ties keep the Excel order and dropouts always come last. With an attendance order, the combined Excel gets a **Total Present** column. Everything else is unchanged from Final 17.

Upgrading from Final 17: start Final 18 on the same `attendease.db` (a `sort_order` column is added; existing students keep their current order until their year's sheet is uploaded again).

---

## Final 19 — registration with OTP verification

On the **Register** page, enter your username, an **email address or a phone number**, and a password, then click **Send OTP**. A 6-digit OTP is sent to that email/phone; the account is created **only after the correct OTP is entered** on the next screen, so a person cannot register with an address or number that isn't theirs.

- The OTP is valid for 10 minutes; 5 wrong attempts cancel the registration; *Resend OTP* has a 30-second wait; at most 5 OTPs per email/phone per hour. The OTP is never shown on screen and is stored only as a hash.
- **Email OTP** uses the same SMTP settings as the monthly report: `SMTP_HOST`, `SMTP_PORT` (587), `SMTP_USER`, `SMTP_PASSWORD`, `SMTP_FROM` (for Gmail use `smtp.gmail.com` and an *App Password*).
- **Phone OTP** is sent by SMS/WhatsApp through Twilio: `TWILIO_ACCOUNT_SID`, `TWILIO_AUTH_TOKEN`, `TWILIO_FROM` (or `SMS_CHANNEL=whatsapp` + `TWILIO_WHATSAPP_FROM`); `DEFAULT_COUNTRY_CODE` (default `+91`) is added to 10-digit numbers.
- If email/SMS is not configured, registration shows a clear error and creates nothing. For **local testing only** set `REGISTER_OTP_DEV_MODE=1` to have the OTP shown on the page instead of being sent.
- A person who registers with a phone number is stored with that phone number and a placeholder email; they sign in with their username and password (and can set a real email in Settings).

The login, forgot-password and email-OTP login pages are unchanged. Upgrading from Final 18: start Final 19 on the same `attendease.db` (a `phone` column and a pending-registrations table are added automatically).

---

## Final 20 — Reset reports, easier Email/SMS setup, share without setup

**Reset reports** (Reports page). The button hides every *existing* event and meeting from the reports: the Reports page and matrix, all Combined Excel downloads, the Monthly Report page and its downloads, and the monthly report sent by email/SMS. Nothing is deleted — event pages, the dashboard, Student Details and attendance data stay as they are — and events/meetings created *after* the reset appear normally. **Show earlier events & meetings again** undoes the reset.

**Email / SMS not configured? Three ways forward**
1. **`.env` file (no system settings needed).** Copy `.env.example` to `.env` next to `app.py`, fill in the values and restart. Free option for email: a Gmail account with 2-Step Verification and an *App Password* (https://myaccount.google.com/apppasswords) → `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=587`, `SMTP_USER`, `SMTP_PASSWORD`. Variables already set in the system are not overridden.
2. **Setup & test page** (`/messaging`, linked from the Monthly Report page): shows which settings are missing, a step-by-step Gmail guide, and *Send test email / SMS* buttons that explain exactly what is wrong (wrong password, no network, trial-account limits…).
3. **No server setup at all:** on the Monthly Report page, **Share on WhatsApp** and **Open in my email app** open *your own* WhatsApp / email app with the month's summary already typed in (download the Excel there to attach it).
Phone-number OTPs at registration and SMS reports do need an SMS provider (Twilio). If you can't get one, register with an email address.

---

## Final 21 — Report Center (Excel · PDF · Word), event sheets, pass-out

Everything from Final 20 is unchanged; these features are added.

- **Report Center** (nav → *Report Center*): Student summary and Attendance matrix, each as **Excel, PDF and Word**.
  Filters: dates, year, Events/Meetings/Both, **With / Without permission**, student order, and "include events hidden by Reset".
  - *Summary*: name, year, mail, events & meetings conducted/attended (+permission), attendance % for events, meetings and both, Remarks.
  - *Matrix*: P/A/PM per event + % columns. Attendance % = Present ÷ Conducted.
  - Without permission: no PM columns; a PM counts as not present.
- **Event attendance sheet** (event page and Report Center): college format — logo, event name, Date, Venue, Timings, Sl. No./Name/Roll Number of those Present, Total=N. Word, PDF, Excel. Not affected by *Reset reports*.
- **Venue & timings** fields on Create Event / Create Meeting. Replace `static/logo.png` with a high-resolution college letterhead for sharper output.
- **Remarks**: *New student* (added after the first roster / by Add student), *Dropout*, *Passed out*. New students are not charged for events held before they joined.
- **Pass out batch** (Dashboard): marks a whole year as Passed out (kept in reports, removed from future events, written to the Excel sheet). *Remove student* also has a Dropout / Passed out reason.
- **No email / phone / OTP anywhere.** Login = username + password, or username + PIN.
- **Registration**: username, password, PIN (set at registration), 3 recovery questions. No device verification.
- **Forgot password**: username -> answer the 3 recovery questions -> 2 correct is enough -> set a new password (5 wrong tries lock for 15 min).
- Older accounts: set recovery questions / PIN in **Settings**.

---

## Final 22

Everything from Final 21 is kept; these are added.

- **Reports (Reports page, Monthly page, Report Center, each event) download as Excel, PDF and Word.**
  Layout: Sl. No. | Student Name | Roll Number | Year | Mail | one column per event/meeting (name, date, Event/Meeting on top; only P / A / PM below) | Remarks | Events % | Meetings % | Overall % (| % incl. Permission). Events are always arranged by date.
- **Why PDF/Word did not download:** `requirements.txt` was missing `python-docx` and `reportlab`. They (and `pdfplumber`) are now listed - redeploy / `pip install -r requirements.txt`.
- **Upload students from Excel, Word (.docx) or PDF** (tables). 
- **Upload an old attendance report** (Excel/Word/PDF with event columns: name, date, Event/Meeting, P/A/PM, in the Final 20 or Final 22 layout): the past events/meetings are created with their dates and attendance, and every report merges them in date order. Existing events (same name + date + type) are reused; existing attendance is never overwritten. Tick "Add students found in a past report…" to also create students that are not on the roster yet.
- Each event page: full event report (all students, P/A/PM, counts, %) in Excel/PDF/Word.

### Final 22 – PDF everywhere
PDF **and** Word downloads now exist for: combined reports, monthly report, event reports, event attendance sheets, student roster (all / without dropouts / dropouts) and the Letter (PDF button). The Letter PDF uses LibreOffice when the server has it; otherwise a built-in renderer reproduces the text and tables (no letterhead image). If a PDF/Word package is missing on the server, the page now shows a message to run `pip install -r requirements.txt` instead of failing silently. Note: PDF output uses a Latin font - Telugu/Hindi names appear correctly in Word and Excel but not in PDF.

---

## Final 24

- **Students page** (`/students/all`) now has three separate lists (tabs): **Active students** (default), **Dropouts**, **Passed out**. Dropouts no longer appear in the active list.
- Passed-out students show the status **Passed out** (own blue badge) everywhere - students page, student details, reports, Excel/PDF/Word lists - never "Dropout".
- Each list has its own **Download ▾** (Excel / PDF / Word): active list, dropouts list, passed-out list, plus "Download everyone".
- **One Download button everywhere** instead of three: click `Download ▾` and pick Excel, PDF or Word (Reports, Monthly report, Event page, Report Center, Roster, Letter).

---

## Final 25

- **Passed-out / dropout lists by year**: on the Students page, the Dropouts and Passed out tabs have year chips (Total, this year, last year, earlier years). The Download ▾ (Excel/PDF/Word) follows the chip - e.g. only last year's passed-out students, or all of them.
- **Clear lists** (🗑 Clear this list…): permanently removes the dropout / passed-out list (all or one year) - names, details and attendance disappear from the website. Download first; type CLEAR to confirm. **↩ Restore** puts one student back as active.
- **Low-attendance list** (Report Center): type your own limit (%), choose events / meetings / both, and download only the students below it (Excel/PDF/Word), lowest first.
- **Uploads are optional and removable**: a chosen file shows with ✕ Remove before uploading; the dashboard lists uploaded sheets with ✕ Remove file (optionally removing its students too).
- **Backup**: Settings -> Download database backup.
