# Google Sheets Admin Structure & Maintenance Guide

This workbook uses six structured tabs alongside your original `Form responses 1` tab. `Form responses 1` is **read-only source data** for syncing `Employee_Master` and is never modified or overwritten by the web app.

---

## 1. `Config`
Editable system-wide rules (changes take effect immediately after clicking **SP College Admin -> Refresh Web App Cache**, or automatically within 5 minutes).

| Key | Default | Meaning |
| --- | --- | --- |
| `INSTITUTION_NAME_EN` | `Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)` | English header |
| `INSTITUTION_NAME_MR` | `शिक्षण प्रसारक मंडळीचे सर परशुरामभाऊ महाविद्यालय, पुणे (अधिकारप्रदत्त स्वायत्त)` | Marathi header |
| `APP_TITLE_EN` | `Employee Work Distribution Management System` | English app subtitle |
| `APP_TITLE_MR` | `कर्मचारी कार्य वाटप व्यवस्थापन प्रणाली` | Marathi app subtitle |
| `SOURCE_RESPONSES_SHEET` | `Form responses 1` | Source sheet read by `syncEmployeesMenuAction` |
| `MAX_WEEKLY_HOURS` | `100` | Max allowed Weekly / Regular hours (per activity & total) |
| `MAX_SESSIONAL_HOURS` | `0` | Max allowed Sessional / Annual hours (`0` = No limit) |
| `MIN_TOTAL_HOURS` | `0.5` | Minimum total hours required to submit |
| `ALLOW_ZERO_ACTIVITY_HOURS` | `TRUE` | Allows `0` on activities not performed by that staff member |
| `DUPLICATE_CHECK_MODE` | `PER_PERIOD` | `PER_PERIOD` blocks duplicate `(Biometric + Employee + Dept + Period)`; `NONE` disables period check |
| `DEFAULT_WORK_PERIOD` | `Weekly / Regular Cycle` | Default selected period |
| `RECENT_SUBMISSIONS_LIMIT` | `25` | Max rows returned to the Recent Submissions table |

---

## 2. `HOD_Department_Map`
Maps every HOD / Authority to one or more canonical departments.

| Column | Purpose |
| --- | --- |
| `Mapping_ID` | Unique ID (`HOD-001`, etc.) |
| `Sr_No` | Reference number from HOD PDF |
| `HOD_Name` | Displayed in the HOD dropdown |
| `HOD_PINs` | 4-digit Access PIN shown directly beside `HOD_Name` (editable; synced with `HOD_Credentials`) |
| `HOD_Role_Designation` | Role/title (e.g., `HOD`, `Rector`, `Vice Principal, Science Faculty & HOD`) |
| `Department_Name` | Canonical English department name |
| `Department_Name_MR` | Marathi department label shown when Marathi UI is active |
| `Sheet_Department_Aliases` | Comma-separated raw spellings in `Form responses 1` (e.g., `Commerce,COMMERCE` or `Girls Hostel,Hostel Girls,Hostel`) |
| `Authority_Group` | Grouping tag |
| `Is_Active` | `TRUE` or `FALSE` |

> **Admin Tip:** For non-academic sections (`Library`, `Accounts`, `Administration Office`, `Principal Office`, `Vocational`, `Civil Service`, `Vice Principal Jr College office`), you can replace the placeholder `Section Head - ...` name directly in `HOD_Name` and refresh cache.

---

## 3. `Employee_Master`
Generated dynamically from `Form responses 1` via **SP College Admin -> Sync Employees from Form Responses**. Admins can also add/edit rows directly here.

| Column | Purpose |
| --- | --- |
| `Employee_Record_ID` | Unique employee row key (`EMP-001`, etc.) |
| `Employee_Name` | Full employee name |
| `Department` | Canonical department matching `HOD_Department_Map.Department_Name` |
| `Raw_Sheet_Department` | Original department string from `Form responses 1` |
| `Biometric_No` | Biometric / employee number (stored as text) |
| `Raw_Designation` | Original designation (`Peon`, `Junior Clerk`, `Lab Attendant`, `Lab Assistant`, `Library Attendant`, etc.) |
| `Work_Category` | One of the 6 PDF categories (`Office Peon`, `Lab Attendant`, `Lab Assistant`, `Library Attendant`, `Library Clerk`, `Office Clerk`) or `Other (Not Mapped)` |
| `Employment_Type` | `Permanent (Grant)`, `Permanent (NG)`, `Temporary`, `Consolidated` |
| `Gender` | Gender (if recorded) |
| `Email` | Email from source form |
| `In_Time` / `Out_Time` | Duty arrival & departure times from source form (`HH:mm`) |
| `Source_Row` | Original row number in `Form responses 1` |
| `Is_Active` | `TRUE` to show in dropdowns; `FALSE` to hide superseded/duplicate/retired entries |
| `Notes` | Audit notes (e.g., deduplication / superseded Nov 2026 test-entry notes) |

---

## 4. `Work_Activities`
Holds all bilingual activity items from the Work Distribution PDF.

| Column | Purpose |
| --- | --- |
| `Activity_ID` | Unique activity code (`OP-01`, `LA-01`, `LS-01`, `LIBA-01`, `LIBC-01`, `OC-01`, etc.) |
| `Work_Category` | Must match `Employee_Master.Work_Category` |
| `Work_Category_MR` | Marathi category title |
| `Section_Type` | `Regular` or `Sessional` |
| `Section_Label_EN` / `Section_Label_MR` | Section headers displayed above grouped activities |
| `Display_Order` | Numeric sort order |
| `Activity_EN` / `Activity_MR` | Bilingual activity description |
| `Session_Ref` | PDF reference (`Session 1`..`Session 6`) |
| `Is_Active` | `TRUE` or `FALSE` |

---

## 5. `Work_Submissions` (Append-Only)
Stores one master row per submission with server-calculated totals (`Regular_Hours_Total`, `Sessional_Hours_Total`, `Total_Working_Hours`), `In_Time` and `Out_Time` (cols 21–22), readable `Activity_Breakdown_Text`, machine-readable `Activity_Breakdown_JSON`, and `Status` (`SUBMITTED`). Set `Status` to `VOID` if an admin ever needs to allow a corrected re-submission for the same period without deleting history.

## 6. `Submission_Activity_Details` (Append-Only)
Stores one row per `(Submission_ID, Activity_ID)` (including `In_Time` and `Out_Time` in cols 16–17) for effortless pivot tables, department workload charts, and Excel/Sheets filtering.

---

## 7. `Department_Strength` (Append-Only Audit Log)
Stores all finalized consolidated student-strength entries (**Junior College:** `XI`, `XII` + **Senior College:** `FY`, `SY`, `TY`, `PG Part I`, `PG Part II` Grant & Non-Grant), optional practical batches, consolidated Non-Teaching Staff (`Staff_Available`, `Additional_Staff_Required`, `Total_Staff_Planned`), server-computed dual Student–Staff ratios (`Senior_Only_Ratio`, `Senior_Only_Ratio_After` for `FY..PG II`, and `Staff_Student_Ratio`, `Ratio_After_Additional_Staff` for `XI..PG II`), permanent lock flags (`Is_Locked`, `Locked_Timestamp`, `Locked_By_Hod`), partial/autosave drafts (`Status = DRAFT`, `Work_Draft_JSON`), `Academic_Year`, and `Department_Code`. Preserves historical rows (including legacy single-category Grant / Non-Grant rows) without overwriting.

## 8. `Department_Master_Summary` (Executive View)
Automatically maintained one-row-per-department administrative summary rebuilt cleanly from `HOD_Department_Map`, consolidated `Department_Strength` (merging legacy Grant + Non-Grant records where needed), and `Work_Submissions` (44 columns):
- `Dept_Code`, `Department`, `HOD_Name`, `Academic_Year`, `Submission_Status`, `Lock_Status`, `Last_Updated`
- `XI_Grant`, `XI_NonGrant`, `XI_Total`, `XII_Grant`, `XII_NonGrant`, `XII_Total`, `Junior_Total`
- `FY_Grant`, `FY_NonGrant`, `FY_Total` through `PG_Part_II_Grant`, `PG_Part_II_NonGrant`, `PG_Part_II_Total`, `Senior_Total`
- `Total_Grant_Students`, `Total_NonGrant_Students`, `Department_Grand_Total`
- `Has_Practicals`, `Total_Practical_Batches`
- `Staff_Available`, `Additional_Staff_Required`, `Total_Consolidated_Staff`
- `Senior_Only_Ratio`, `Senior_Only_Ratio_After`, `Junior_Plus_Senior_Ratio`, `Junior_Plus_Senior_Ratio_After`
- `Work_Submissions_Count`, `Total_Assigned_Hours`

## 9. `HOD_Credentials` (Per-HOD Authentication Directory)
Maintains unique per-HOD sign-in credentials (`Credential_ID`, `HOD_Name`, `HOD_Role`, `Departments`, `Access_PIN`, `Authorized_Email`, `Last_Login_At`, `Is_Active`) so each HOD can access only their own departmental data after proper login. Admins can edit PINs or add Google `Authorized_Email` addresses directly in this sheet.
