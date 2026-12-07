# CSA App Help

Use this guide for the normal school-year workflow. Student records are stored in the local `csa_database.db` file.

## Open the App

On Mac, open `run/Launch CSA.command`. On Windows, open `run/Launch CSA.bat`. First-time setup is in `README.md`.

## 1. Import Data

Open **Data Imports**. Files can be CSV, XLSX, or XLSM. Import the roster before hours so each submission can be matched to a student. The first page also links to the Community Service Hours Submission form and supports **MS Cloud Sync** from Sheet2 of a configured Microsoft Excel workbook.

Save the workbook sharing URL and choose **MS Cloud Sync: Import Sheet2** to import `Student Name`, `Student id`, `Hours Submitted`, and `File upload URL`. Existing upload URLs are skipped on subsequent syncs. Sign in with a Microsoft work or school account that has access to the workbook.

- **Roster:** `Email` is required. Optional columns: `Student ID`, `Full Name`, `Grade Level`, `Parent Email`, `Counselor Email`, `Graduation Year`, and `Owl Rubric Score`. Blank or omitted parent/counselor addresses leave saved addresses unchanged. Import the complete active roster; active students missing from it are marked graduated.
- **Service hours:** `Hours Submitted` and at least one of `Email`, `Student ID`, or `Student Name` are required. Names must uniquely match a student in the roster. `File Upload URL` is optional. `Timestamp` and `School Year` are ignored; hours are recorded in the current academic year.
- **Pin history:** Include `Student ID`, `Class Of`, and `Grade 09 Pin` through `Grade 12 Pin`. Blank and `Hour<Req` cells are skipped.
- **Counselor responses:** Include `Student ID`, `Owl Pin Blurb`, and `Confirm` with a value containing `Nominate`. `JWT (DO NOT EDIT)` is optional; if included, leave it unchanged.

At the start of a new school year, use **Run Rollover** with the new roster. It advances active students, graduates grade 12, and adds new students. Run it once per school-year change.

## 2. Student Overview

Search or filter the directory. Double-click a student to edit student, parent, or counselor email; total service hours; and award overrides. Changes are saved when you press **Save**. Use the Select boxes and batch controls to apply an override to several visible students.

## 3. Pin History

Review past awards by student and year. Use the filters to narrow the list or **Export Pin History CSV** to save it.

## 4. Counselor Owl Hub

Use **Export Counselor Autocrat CSV** to prepare counselor request data, or **Send Counselor Emails** to preview and send requests through the configured email account. After counselors submit the form, choose **Import Google Form CSV** to record their write-ups. The table shows whether a write-up is received or pending.

## 5. Award Stats

Awards are cumulative: First Year is 10 hours, Bronze 20, Silver 30, and Gold 40. Each pin after First Year requires the previous pin.

Filter the list and review rubric scores. Set the percentage of eligible Gold students for Owl consideration. **Simulate, reserve overrides** counts manual Owl awards within the target; **Simulate full slots** selects the target number from rubric scores in addition to manual awards. Checking an award column applies that override to the selected student rows and saves it. **Keep Current** clears the override and returns the student to the calculated award.

## 6. Email Center

- **SMTP email:** Choose a preset, review the rendered preview, then confirm before sending. Use **SMTP Account Settings** if the outgoing mail account needs to be changed.
- **Microsoft Graph Word letters:** Preview the message or open the full Word letter. Choose **Send Test to Address** or **Send All**; the test sends only the previewed student's letter to the address shown. Parent CC is optional. Word invitations include a read-only personalized DOCX attachment.
- **Create files:** Word + Excel buttons make mail-merge files; they do not send email. **Awards Names DOCX** creates a names document.

## 7. Document Settings

Choose whether award email text comes from the Word templates. Update the letter date, event details, RSVP information, and subjects here. Changes save automatically. Fill in any details used by the selected template before sending.

## Exports and Backups

Open **Web Resources** for Student Awards, Counselor Autocrat, and Owl Rubric CSV exports. Pin History has its own export button. Choose where to save each file.

Use **Export Full Backup** in **Data Imports** before major changes. **Import Backup** replaces the current local data with the selected backup.

The **About** window also has **Clear All Student Data** and **Load Current Sample Data**. Both replace or remove existing records; use them only when you intend to reset the local data.

## Shared Student Portal

Choose **Web Resources**, set a portal password, and select **Start Shared Portal**. Share the displayed link and password only with people on the same local network. The portal supports reviewing students and changing award overrides. It stops when the desktop app closes.
