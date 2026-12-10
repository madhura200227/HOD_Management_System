# Sir Parashurambhau College, Pune — Work Distribution Portals

Bilingual (**Marathi + English**) Google Apps Script Web Applications for **Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)**, organized into two separate folders sharing the same Google Sheets master database:

## Repository Folders

1. **[HOD_Management_Portal/](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/HOD_Management_Portal/README.md)** — **HOD Work Distribution Management System**
   - For Heads of Departments (HODs) and Authorities to select an HOD/Department, search across all employees, auto-fill Biometric/Designation/In-Out times, assign Weekly (max 100 hrs) & Sessional (no limit) activity hours, view per-HOD saved submissions, and export multi-page Department PDF Reports & Excel (`.xlsx`) workbooks.
   - Writes to `Work_Submissions` and `Submission_Activity_Details`.
   - Includes [docs/REFERENCE_DATA.md](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/HOD_Management_Portal/docs/REFERENCE_DATA.md) and [docs/SPREADSHEET_STRUCTURE.md](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/HOD_Management_Portal/docs/SPREADSHEET_STRUCTURE.md).

2. **[Non_Teaching_Staff_Portal/](file:///e:/MADHURA/PROJECTS%20madhura/HOD_Management_System/Non_Teaching_Staff_Portal/README.md)** — **Non-Teaching Staff Work Entry Portal**
   - Self-entry portal for non-teaching staff members: select their own name to auto-fill Department, Biometric Number, Designation, and In/Out times, enter activity hours, prevent duplicate submissions, and download their own signed PDF report.
   - Writes to `Staff_Work_Submissions` and `Staff_Submission_Activity_Details`.
   - Includes a standalone `dev/preview-server.js` for local testing.
