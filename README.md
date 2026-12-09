# Sir Parashurambhau College, Pune — Employee Work Distribution Management System

A bilingual (**Marathi + English**) Google Apps Script Web Application built for **Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)** to enable Heads of Departments (HODs) and Section Authorities to record, validate, and audit non-teaching employee work distributions directly into Google Sheets.

---

## Project Structure

```text
HOD_Management_System/
├── appsscript.json                 # Google Apps Script manifest (Asia/Kolkata, V8 runtime)
├── Code.gs                         # Server backend: doGet, caching, validation, LockService, Sheets persistence
├── Setup.gs                        # Spreadsheet schema initializer, admin menu, PDF seeders, Employee_Master sync
├── Index.html                      # Main Web App HTML layout (bilingual UI shell)
├── Stylesheet.html                 # Institutional CSS (Marathi Devanagari + Inter typography, responsive & print)
├── JavaScript.html                 # Client controller: i18n toggle, cascading dropdowns, live totals, validation
├── docs/
│   ├── REFERENCE_DATA.md           # Source PDFs reference (Marathi/English activities, HOD list, rules)
│   └── SPREADSHEET_STRUCTURE.md    # Detailed admin guide for every Google Sheets tab and column
└── README.md                       # Setup, deployment, configuration, and testing instructions
```

> **Note on Google Apps Script File Conventions:** Apps Script's `HtmlService` loads CSS and JavaScript partials via `<?!= include('Stylesheet'); ?>` and `<?!= include('JavaScript'); ?>`, which is why CSS lives in `Stylesheet.html` and JS lives in `JavaScript.html`.

---

## Key Features Implemented

1. **Cascading HOD/Department & Shared Employee Directory (`HOD -> Department`, `All Employees -> Biometric & Designation`)**
   - Populates HODs/Authorities and their mapped departments from `HOD_Department_Map` (seeded from the college HOD directory PDF + existing employee sheet sections).
   - Displays **all** active employees from `Employee_Master` uniformly for every HOD and department (so Vice Principals, Coordinators, and HODs can select any staff member without department lockouts).
   - Automatically populates and locks **Biometric Number**, **Designation**, **Mapped Work Category**, **Employment Type**, and **Sheet Department** from the database to prevent data-entry mismatches.
2. **Dynamic Work Activities for 6 Categories**
   - Maps each employee's designation + department into the 6 standard categories from the Work Distribution PDF:
     - `Office Peon` (`कार्यालय परिचर`) — 4 activities
     - `Lab Attendant` (`प्रयोगशाळा परिचर`) — 7 Regular + 4 Sessional/Annual activities
     - `Lab Assistant` (`प्रयोगशाळा सहाय्यक`) — 5 Regular + 4 Sessional/Annual activities
     - `Library Attendant` (`ग्रंथालय परिचर`) — 6 activities
     - `Library Clerk` (`ग्रंथालय लिपिक`) — 8 activities
     - `Office Clerk` (`कार्यालयीन लिपिक`) — 5 activities
   - For administrative designations outside the 6 categories (e.g., `Registrar`, `Office Superintendent`, `Estate Officer`, `System Administrator`, `Assistant Librarian`), displays a bilingual notice and hides irrelevant activities.
3. **Bilingual Interface & Activity Display**
   - Instant `English` / `मराठी` toggle across the entire UI using `Inter` and `Noto Sans Devanagari` fonts.
   - Every applicable work activity always displays **both Marathi and English** with a separate numeric hours input beside each item.
4. **Read-Only Auto-Calculated Totals (Client + Server)**
   - Live client-side subtotals (Regular & Sessional/Annual) and Grand Total update on every keystroke in read-only fields.
   - Server (`submitWorkDistribution`) ignores client-computed totals and recomputes all totals authoritatively before saving.
5. **Comprehensive Validation & Duplicate Prevention**
   - Required fields, finite non-negative numeric checks, configurable per-activity and total hour limits (`Config` tab), server-side verification against `HOD_Department_Map`, `Employee_Master`, and `Work_Activities`, `LockService` concurrency protection, and duplicate-submission prevention per `(Biometric, Employee, Department, Work Period)`.
6. **Append-Only Historical Storage & Audit Log**
   - Appends every submission to `Work_Submissions` (summary + JSON/text breakdown) and `Submission_Activity_Details` (normalized per-activity rows). Never overwrites existing records or `Form responses 1`.
7. **PDF Report & Excel (`.xlsx`) Export**
   - After submitting a complete form, displays an official bilingual report with **Download PDF Report**, **Print / Save PDF** (native Devanagari support), and **Download Excel (`.xlsx`)** buttons.
   - Includes **Export All to Excel (`.xlsx`)** in the committed history panel to export `Work_Submissions` and `Activity_Details` directly as a multi-sheet `.xlsx` workbook.

---

## Setup & Deployment Instructions

### Step 1: Open Your Test Google Sheet & Apps Script Editor
1. Open the **Test Sheet** Google Spreadsheet:
   `https://docs.google.com/spreadsheets/d/1oWtGmFqAMnUj6vnluD0GlavsOHEog6erT231p5nrmcg/edit`
   *(Production master responses sheet: `1b6vZ63VFrO3IM8wVk3Iq5OIKiKtSjcLDoitFBc3O9os`)*
2. Click **Extensions -> Apps Script** (this creates a container-bound Apps Script project linked directly to the workbook).
3. In Apps Script Project Settings (gear icon), check **"Show 'appsscript.json' manifest file in editor"**.

### Step 2: Add the Project Files
Create/replace the following files in the Apps Script editor using the exact names:
1. `appsscript.json` -> paste contents of [appsscript.json](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/appsscript.json)
2. `Code.gs` -> paste contents of [Code.gs](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/Code.gs)
3. `Setup.gs` -> paste contents of [Setup.gs](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/Setup.gs)
4. `Index.html` -> create HTML file `Index`, paste contents of [Index.html](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/Index.html)
5. `Stylesheet.html` -> create HTML file `Stylesheet`, paste contents of [Stylesheet.html](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/Stylesheet.html)
6. `JavaScript.html` -> create HTML file `JavaScript`, paste contents of [JavaScript.html](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/JavaScript.html)

*(Alternative: use `clasp push` if you have Google `clasp` CLI configured.)*

> **Standalone Deployment Note:** If you deploy Apps Script standalone (not bound to the spreadsheet), it defaults to Test Sheet `1oWtGmFqAMnUj6vnluD0GlavsOHEog6erT231p5nrmcg`, or you can call `setTargetSpreadsheetId('<SPREADSHEET_ID>')` once from the Apps Script editor.

### Step 3: Initialize the Admin Google Sheets Tabs
1. In the Apps Script editor, select **`setupSpreadsheet`** from the function dropdown and click **Run** (or reload your Google Sheet and click **SP College Admin -> Initialize / Verify All Sheets**).
2. Authorize the requested Google Sheets permissions when prompted.
3. Verify the following tabs are created alongside your untouched `Form responses 1` tab:
   - `Config`
   - `HOD_Department_Map`
   - `Employee_Master` (auto-populated dynamically from `Form responses 1`)
   - `Work_Activities`
   - `Work_Submissions`
   - `Submission_Activity_Details`
4. Review [SPREADSHEET_STRUCTURE.md](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/docs/SPREADSHEET_STRUCTURE.md) to adjust hour limits (`MAX_HOURS_PER_ACTIVITY`, `MAX_TOTAL_HOURS`) or add/update section heads (e.g., Library, Accounts, Administration Office).

### Step 4: Deploy as a Web App
1. In Apps Script, click **Deploy -> New deployment**.
2. Select type: **Web app**.
3. Configure:
   - **Description:** `SP College Work Distribution v1`
   - **Execute as:** `Me` (the spreadsheet owner/admin account)
   - **Who has access:** `Anyone` (or `Anyone within your organization` if all HODs log in via college Workspace accounts)
4. Click **Deploy** and share the resulting Web App URL (`/exec`) with HODs.

---

## Testing Checklist

1. **HOD List & Shared Employee Directory:**
   - Verify `Prof. Dr. Govind Dhulgande`, `Prof. Dr. Ramdas Gadage`, `Prof. Dr. Bharati Balte`, `Prof. Dr. Pravin Ransure (Economics)`, and `Prof. Dr. Nitin Pagar (C.O.E)` appear in the HOD dropdown, while the 4 excluded roles (`Vice Principal, Commerce Faculty`, `Vice Principal, Non-Grant`, `Management Council Member`, `IQAC Coordinator`) do **not**.
   - Use the **Employee Search Bar** to filter by name, biometric number, designation, or department.
   - Verify all active employees appear regardless of which HOD/Department is selected, and selecting any employee auto-populates **Biometric Number**, **Designation**, **In Time**, **Out Time**, **Mapped Work Category**, **Employment Type**, and **Sheet Department**.
2. **Category-Specific Activities (6 Categories):**
   - Select an `Office Peon` (e.g. `ANURADHA ANIL KADAM`) -> verify 4 Office Peon activities appear.
   - Select a `Lab Attendant` -> verify 7 Regular + 4 Sessional/Annual activities appear.
   - Select a `Lab Assistant` -> verify 5 Regular + 4 Sessional/Annual activities appear.
   - Select a `Library Attendant` -> verify 6 Library Attendant activities appear.
   - Select a `Library` clerk (e.g. `NIKHIL SUKHDEO SADAKALE`) -> verify 8 Library Clerk activities appear.
   - Select an `Accounts` / `Administration Office` clerk -> verify 5 Office Clerk activities appear.
   - Select `Registrar` or `Estate Officer` -> verify no irrelevant activities appear and the bilingual notice is shown.
3. **Live Total & Validation (Weekly 100h / Sessional Unlimited):**
   - Enter decimal hours (e.g., `4.5`, `3.5`) -> verify read-only total updates immediately (`8.00 hrs`).
   - Try entering `-5`, `105` on a Weekly activity, or omitting In/Out Time -> verify clear error message blocks submission.
   - Enter large Sessional hours (e.g., `150` hrs on a `Lab Attendant` sessional duty with valid weekly `<= 100` hrs) -> verify it succeeds (Sessional has no limit).
4. **Bilingual Switching:**
   - Toggle `English` <-> `मराठी` after entering hours -> verify UI translates cleanly while preserving selections and entered hours.
5. **Submission, Persistence, PDF Report & Excel Export:**
   - Submit valid hours -> verify the **Official Work Distribution Report** displays `Submission ID`, server-computed totals, remarks, signature lines, and a new row appears in `Work_Submissions` and `Submission_Activity_Details` plus the UI's Recent Submissions table.
   - Click **Download PDF Report** / **Print / Save PDF** and **Download Excel (`.xlsx`)** on the report, and **Export All to Excel (`.xlsx`)** in the history panel -> verify clean downloads.
   - Attempt to submit the exact same employee + department + period again -> verify duplicate prevention error appears with the existing `Submission ID`.
   - Change the Work Period (e.g. `Academic Term I (2026-27)`) and submit -> verify historical record is preserved and new row is appended.
