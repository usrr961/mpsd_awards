# Community Service Awards Manager

Track student service hours, awards, pin history, counselor requests, and invitations in one desktop app. For daily instructions, see [help.md](help.md).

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

## Quick Start

For the full workflow, open [help.md](help.md).

1. Import the current student roster in **Data Imports**.
2. Import service hours, then review students and awards.
3. Use **Counselor Owl Hub** to request and record counselor write-ups.
4. Preview emails before sending them from **Email Center**.
5. Export a database backup before restoring or making major changes.

Run **School-Year Rollover** once when starting a new school year. Import a complete roster: active students missing from the roster are marked as graduated.

## Data Files

Templates and sample files are located in `data/`.

Supported input formats:

- CSV
- XLSX
- XLSM

Expected columns include:

### Roster

Every roster needs `Email`. These columns are optional: `Student ID`, `Full Name`, `Grade Level`, `Parent Email`, `Counselor Email`, `Graduation Year`, and `Owl Rubric Score`. Parent and counselor addresses are imported when present; blank or omitted values keep saved addresses.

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

Use this header row as a starting point. Optional columns may be omitted, and column order does not matter:

```csv
Email,Parent Email,Student ID,Full Name,Grade Level,Counselor Email,Graduation Year,Owl Rubric Score
```

The **Data Imports** tab links to the Student Hours Form and its Google Sheet. Use **Export Full Backup** to save a copy of the database. **Import Backup** replaces the current data.

### Service Hours

```text
Timestamp
Email
School Year
Hours Submitted
File Upload URL
```

`Hours Submitted` and at least one of `Email`, `Student ID`, or `Student Name` are required. A name must uniquely match a student in the roster. `File Upload URL` is optional. `Timestamp` and `School Year` are ignored; imported hours are recorded in the current academic year.

### Pin History

The **Service Hours / Pin History** button also accepts pin-history files. Include `Student ID`, `Class Of`, and `Grade 09 Pin` through `Grade 12 Pin`. Blank and `Hour<Req` cells are skipped.

### Counselor Responses

Include `Student ID`, `Owl Pin Blurb`, and `Confirm` with a value containing `Nominate`. `JWT (DO NOT EDIT)` is optional; if present, leave it unchanged.

## More Help

See [help.md](help2.md) for the full workflow, including email, exports, rollover, backups, and the shared portal.

## License

Copyright © 2026 Rayan Nasir. All rights reserved.
