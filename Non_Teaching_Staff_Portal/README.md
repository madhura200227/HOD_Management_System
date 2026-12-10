# Non-Teaching Staff Work Entry Portal

Staff self-entry version of the **HOD Work Distribution System** (`../HOD_Management_Portal`), for
**Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)**.

Same structure, same bilingual (English / मराठी) UI, same 6 work categories and activities —
but filled in by the staff member themselves.

## What is different from the HOD app

| HOD app (parent folder) | Staff portal (this folder) |
|---|---|
| Select HOD / Authority, then department | No HOD field |
| Search bar over all employees | **No search bar** — one dropdown lists **all staff** from `Employee_Master` as *Name [Department • Biometric No • Designation]*; the staff member picks **their own name** |
| Department chosen by HOD | **Department, Biometric No, Designation, In/Out time auto-filled** from the selected name |
| History of saved submissions for that HOD | No history list (staff cannot see others' entries) |
| Department PDF, department Excel, employee Excel | Only **"Download My PDF"** (their own report) + Print |
| Saves to `Work_Submissions` | Saves to **`Staff_Work_Submissions`** and **`Staff_Submission_Activity_Details`** (same Google Sheet, separate tabs) |

Other rules:
- The server re-checks the name, Biometric No, Designation and Department against `Employee_Master`.
- One entry per staff member per work period. A repeat attempt is blocked and offers
  "Download my saved PDF" instead.
- The PDF download needs both the Submission ID **and** the staff member's Biometric No,
  so nobody can fetch another person's PDF by guessing an ID.
- The PDF has blank signature lines for the employee and for HOD / Section Head verification.

## Files

```text
Non_Teaching_Staff_Portal/
├── appsscript.json     # Manifest (Asia/Kolkata, V8) — same as the HOD app
├── Code.gs             # doGet, data loading, submitStaffWorkEntry, exportMyWorkPdf
├── Setup.gs            # Creates the two Staff_* tabs; never resets shared tabs
├── Index.html          # Page layout
├── Stylesheet.html     # Same institutional styling as the HOD app
├── JavaScript.html     # Own name -> auto-fill -> hours -> submit -> own PDF
├── .claspignore        # Keeps dev/ and README out of a clasp push
└── dev/                # Local preview only (never deployed)
    ├── mock-gas.js
    └── preview-server.js
```

## Shared Google Sheet

Uses the same spreadsheet as the HOD app. It **reads** `Config`, `HOD_Department_Map`
(Marathi department names only), `Employee_Master` and `Work_Activities`. It **writes only** to
its own two `Staff_*` tabs. If a shared tab is missing it is created with the same seed data as
the HOD app; existing shared tabs are never changed.

## Deploy (separate Apps Script project)

1. Go to <https://script.google.com> → **New project** (standalone, not bound to the sheet,
   so it does not clash with the HOD app's `onOpen` menu).
2. Project Settings → tick **Show "appsscript.json" manifest file in editor**.
3. Create files with exactly these names and paste the contents:
   `appsscript.json`, `Code.gs`, `Setup.gs`, `Index` (HTML), `Stylesheet` (HTML), `JavaScript` (HTML).
4. In the editor, run once (choose the function from the toolbar, then Run):
   - `useTestSpreadsheet` — points the portal at the Test Sheet
     (or run `setTargetSpreadsheetId('<SHEET_ID>')` from a small helper for another sheet).
   - `setupSpreadsheet` — creates `Staff_Work_Submissions` and `Staff_Submission_Activity_Details`.
5. **Deploy → New deployment → Web app**. Execute as: *Me*. Who has access: as decided by the college.
6. Share the Web app URL with staff.

After any code change: **Deploy → Manage deployments → Edit → Version: New version**.

## Local preview (no Google account needed)

```powershell
node HOD_Management_System/Non_Teaching_Staff_Portal/dev/preview-server.js
```

Open <http://localhost:8787>. It runs the real `Code.gs` / `Setup.gs` against an in-memory sheet
seeded from `dev/test-sheet-responses.json` (real employee records exported from Test Sheet `Form responses 1`). Nothing is written back to Google Sheets. Because real PDF conversion
only exists inside Apps Script, the preview's "Download My PDF" gives an `.html` copy of the report.
