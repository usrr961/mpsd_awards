# Community Service Awards Manager

Desktop application for managing a public schools community Service Awards database, including service-hour imports, award calculations, Owl Pin selection, counselor requests, email notifications, exports, and a LAN web portal.

## Features

- PyQt6 desktop dashboard
- SQLite database with automatic initialization
- Import student rosters and service-hour submissions from CSV/XLSX
- Import counselor Owl Pin form responses
- Calculate cumulative awards:
  - First Year: 10 hours
  - Bronze: 20 hours
  - Silver: 30 hours
  - Gold: 40 hours
- Track pin history by academic year
- Select Owl Pin recipients using rubric scores
- Apply individual or batch award overrides
- Send counselor and student emails through SMTP
- Export Autocrat-compatible CSV files
- Export Word/Excel mail-merge packages
- Optional PIN-protected LAN web portal

## Requirements

- Python 3.9 or newer
- macOS, Windows, or Linux
- Dependencies listed in `requirements.txt`

## Setup

### macOS

Run:

```bash
./run/"Setup CSA.command"
```

Setup installs **CSA Awards.app** in `~/Applications`, where it can be launched directly or found with Spotlight. The `.command` launcher remains available in `run/`. Setup records the project folder so assets and the virtual environment can be found independently of the current working directory; rerun setup after moving the project folder.

Or manually:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

### Windows

Double-click:

```text
run\Setup CSA.bat
```

Setup adds **CSA Awards** to the current user's Start Menu search. The `.bat` launcher remains available in `run\`. The shortcut is rooted at the project folder; rerun setup after moving that folder.

Or manually:

```bat
py -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Launching

### macOS

```bash
./run/"Launch CSA.command"
```

### Windows

Double-click:

```text
run\Launch CSA.bat
```

### Linux or command line

```bash
.venv/bin/python app.py
```

Windows:

```bat
.venv\Scripts\python.exe app.py
```

## Main Workflow

1. Import the student roster from the **Data Imports** tab.
2. Import service-hour submissions.
3. Run **School-Year Rollover** when advancing to a new school year.
4. Review calculated awards in **Student Overview**.
5. Use **Award Stats** to review Gold students and simulate Owl selections.
6. Export counselor requests or send counselor emails.
7. Import completed counselor form responses.
8. Export student awards, counselor data, Owl rubric results, or pin history.
9. Use the **Email Center** for SMTP delivery or mail-merge exports.
10. Use **Document Settings** to edit invitation parameters and choose whether award emails use the supplied Word templates. Word templates are enabled by default; their source files can be opened from that tab.
11. Use **Data Imports** to export a full SQLite database backup or restore the application from one. Restoring replaces the current local dataset.

Award email actions use the Word source templates in `data/`: `GradeInvite_Template.docx` for grades 9-11, `SeniorInvite_Template.docx` for senior Service Pin invitations, and `MHS Awards Invite_Template.docx` for the separate senior MHS Awards Night invitation. The **Create Awards Names DOCX** action fills the names-only `CSA Pre-Built Text_Template.docx`; it creates a downloadable file and does not send it.

### Microsoft Graph Word Invitations

The **Email Center** has a separate Microsoft Graph section for sending the configured Grade, Senior Service Pin, or MHS Awards Word invitation. It creates a personalized copy of the `.docx` template, renders normalized letter-body text into the email, and attaches that personalized DOCX unchanged so its original Word layout, fonts, letterhead, images, and signature are preserved. The email body omits the Word letterhead and oversized duplicate signature. The send modal previews each individualized message, opens the exact Word letter for full-fidelity review, allows a test recipient address, and has an explicit checkbox to CC parent email addresses. Counselor Owl requests can also be sent through Graph using the same preview and test-recipient workflow. This sending path is separate from SMTP.

On send, the app checks for a cached Microsoft token and otherwise opens the default browser for interactive sign-in. In the Entra app registration, add `http://localhost` under **Authentication > Mobile and desktop applications** and enable **Allow public client flows** under **Authentication > Advanced settings**. The app reports these steps when Entra returns `AADSTS7000218`. Sign in with an account authorized to send mail in the configured Microsoft tenant. The modal can send the selected student's personalized first letter to the specified test address, or send to all listed recipients; no mail is sent before that choice. Microsoft tenant or administrator consent may be required for the `Mail.Send` permission. Microsoft Graph simple file attachments are limited to 3 MB; the app reports an error if the DOCX exceeds that limit.

### MS Cloud Sync

On the first **Data Imports** page, save the Microsoft Excel workbook's sharing URL, then choose **MS Cloud Sync: Import Sheet2**. The app reads the `Student Name`, `Student id`, `Hours Submitted`, and `File upload URL` columns using the signed-in Microsoft work or school account. Rows match by student ID or an unambiguous name. A file upload URL already stored on a submission is skipped on future syncs; the upload URL, not name, ID, or hours, identifies a previously imported response. The page also links to the Community Service Hours Submission form and provides **View Excel Workbook**.

The workbook sign-in uses delegated Microsoft access. In the existing Entra app registration, configure `http://localhost` under **Authentication > Mobile and desktop applications**, enable **Allow public client flows**, and add the delegated Microsoft Graph `Files.ReadWrite` permission. The Excel workbook API requires this permission even though the sync operation only reads data. Each signed-in user must have permission to the workbook; an anyone-with-the-link setting does not replace Microsoft sign-in for Graph access. Tenant policy may require admin consent.

In the shared LAN web dashboard, the **Hours** column can be edited per student. Saving a new cumulative total updates their recorded submissions and recalculates the current award; the change is recorded in recent activity.

Install the Python dependencies with:

```bash
python3 -m pip install -r requirements.txt
```

## Data Files

Templates and sample files are located in `data/`.

Supported input formats:

- CSV
- XLSX
- XLSM

Expected columns include:

### Roster

`Parent Email` is optional. Existing roster exports without that column remain compatible; when the column is present, its values are imported. A blank or omitted value does not erase a saved parent email.

```text
Email
Parent Email
Student ID
Full Name
Grade Level
Counselor Email
Graduation Year
Owl Rubric Score
```

For a CSV with the optional parent-email column, use this header row (the column may also be omitted for older roster exports):

```csv
Email,Parent Email,Student ID,Full Name,Grade Level,Counselor Email,Graduation Year,Owl Rubric Score
```

The **Data Imports** pane links directly to the Student Hours Form and its Google Sheet. Use **Export Full Backup** to create a complete, transaction-consistent copy of the local database (`.sqlite3`); **Import Backup** validates and restores that file, replacing the current local data.

### Service Hours

```text
Timestamp
Email
School Year
Hours Submitted
File Upload URL
```

`Hours Submitted` and at least one student identifier are required: `Email`, `Student ID`, or `Student Name`. Names must uniquely identify a student in the roster; rows with ambiguous or conflicting identifiers are skipped. Hours imports always use the current academic year; `Timestamp` and `School Year` are ignored, and `File Upload URL` is stored when present.

### 2027 Pin History

The Tab 1 import button also accepts the student-per-row pin-history export:

```text
Data Yr
Student ID
First
Last
Name
Grade 09 Pin
Grade 10 Pin
Grade 11 Pin
Grade 12 Pin
Count Years
Class Of
```

The importer uses `Student ID`, each grade's Pin column, and `Class Of` to record awards by academic year. It skips blank and `Hour<Req` pin cells.

### Counselor Responses

```text
Timestamp
Username
Student ID
Student Name
Owl Pin Blurb
JWT (DO NOT EDIT)
Confirm
```

## Command-Line Import

Import a roster and service-hour export without opening the GUI:

```bash
.venv/bin/python import_data.py roster.xlsx form_responses.csv
```

The command imports the records and recalculates awards.

## Configuration

Application settings are defined in `config.py`.

SMTP settings can be supplied through environment variables:

```bash
export CSA_SMTP_SERVER="smtp.example.com"
export CSA_SMTP_PORT="587"
export CSA_SMTP_USERNAME="username"
export CSA_SMTP_PASSWORD="password"
export CSA_SENDER_EMAIL="awards@example.com"
export CSA_SMTP_USE_TLS="true"
export CSA_SMTP_USE_SSL="false"
export CSA_SMTP_TIMEOUT="30"
```

Additional settings include:

- Award thresholds
- Owl selection percentage
- Counselor Google Form URL
- Dashboard dimensions
- Export metadata

Replace the default JWT secret in `config.py` before using the application outside a trusted local environment.

## Database

The application creates:

```text
csa_database.db
```

in the repository root.

The database stores:

- Students
- Service submissions
- Pin history
- Award overrides

Back up this file before making major changes. Deleting it removes all locally stored application data.

## LAN Web Portal

The desktop dashboard can start a shared portal for devices on the same local network.

From **Web Resources**:

1. Start the shared portal.
2. Share the displayed LAN URL and access PIN.
3. Users sign in with a display name and PIN.
4. Administrators can review students and apply award overrides.

The portal accepts LAN connections only and automatically expires sessions after 12 hours.

## Project Structure

```text
.
├── app.py                  # Desktop application entry point
├── pyqt_dashboard.py       # Main PyQt6 dashboard
├── web_server.py           # LAN web portal
├── database.py             # SQLAlchemy models and database setup
├── award_engine.py         # Award calculation logic
├── importer.py             # CSV/XLSX import functions
├── import_data.py          # Command-line import utility
├── email_dispatcher.py     # SMTP and counselor email helpers
├── google_contacts_sync.py # Google Contacts integration
├── config.py               # Application configuration
├── data/                   # Templates, samples, and message content
└── run/                    # Setup and launch scripts
```

## More Help

See [help1.md](help1.md) for the full workflow, including email, exports, rollover, backups, and the shared portal.

## License

Copyright © 2026 Rayan Nasir. All rights reserved.
