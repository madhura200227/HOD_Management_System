# Reference Data & Modification Specification

**Institution:** Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)  
**Marathi Title:** शिक्षण प्रसारक मंडळीचे सर परशुरामभाऊ महाविद्यालय, पुणे (अधिकारप्रदत्त स्वायत्त)

This document serves as the permanent reference for the two source PDFs, Google Spreadsheets, and all functional rules applied to the codebase (`Code.gs`, `Setup.gs`, `Index.html`, `Stylesheet.html`, `JavaScript.html`).

---

## 1. Linked Google Spreadsheets
- **Test Sheet (Active Default):** `https://docs.google.com/spreadsheets/d/1oWtGmFqAMnUj6vnluD0GlavsOHEog6erT231p5nrmcg/edit` (`DEFAULT_TEST_SPREADSHEET_ID` in `Code.gs`)
- **Original Employee Responses Sheet:** `https://docs.google.com/spreadsheets/d/1b6vZ63VFrO3IM8wVk3Iq5OIKiKtSjcLDoitFBc3O9os/edit`
- **Source Tab:** `Form responses 1` (126 rows including header: 125 submissions -> 119 active after deduplicating 1 exact duplicate and deactivating 5 superseded Nov 2026 test entries).

---

## 2. Applied Modifications & Functional Rules
1. **Shared Employee Directory Across All HODs:**
   - Do **not** filter or restrict employees to a specific HOD or department.
   - All active employees from `Employee_Master` are visible to **all** HODs in `#employeeSelect`.
   - Selecting any employee auto-populates their respective fields (**Biometric Number**, **Designation**, **Mapped Work Category**, **Employment Type**, **Sheet Department**, **Database ID**) and loads only the work activities matching their designation category.
   - Server validation (`findVerifiedEmployee_` in `Code.gs`) verifies `Employee_Record_ID`, `Employee_Name`, `Biometric_No`, and `Raw_Designation` against `Employee_Master` without rejecting cross-department selections.
2. **HOD & Authority Rules (Updated HOD PDF):**
   - **Included C.O.E:** `Prof. Dr. Nitin Pagar` — `C.O.E` (`Examination`) is included.
   - **Professor Title Updates:** `Prof. Dr. Govind Dhulgande` (`Botany`), `Prof. Dr. Ramdas Gadage` (`Business Economics and Banking`), and `Prof. Dr. Bharati Balte` (`Sanskrit`).
   - **New HOD Added from Updated PDF:** `Prof. Dr. Pravin Ransure` — `HOD` (`Economics`).
   - **Excluded Non-HOD Leadership Roles:**
     - `Dr. Mrunal Risbud` — `Vice Principal, Commerce Faculty` *(retained as `Vice Principal Commerce and Rector, Girls Hostel`)*
     - `Dr. Madhuri Deshpande` — `Vice Principal, Non-Grant`
     - `Dr. D. B. Pawar` — `Management Council Member`
     - `Dr. Nilesh Wagholikar` — `IQAC Coordinator`
3. **Searchable Karmachari Dropdown & In/Out Time:**
   - Live search bar above the employee dropdown filters by name, biometric number, designation, or department.
   - **In Time** and **Out Time** are captured everywhere (synced from `Form responses 1` into `Employee_Master`, pre-filled/editable on the form, saved to `Work_Submissions` & `Submission_Activity_Details`, and shown in the UI report, Recent Submissions table, PDF Report, and Excel exports).
4. **Hour Limits & Hidden Work Distribution Period:**
   - **Weekly / Regular Duties:** Maximum **100 hours** (`MAX_WEEKLY_HOURS = 100`).
   - **Sessional / Annual Duties:** **No upper limit** (`MAX_SESSIONAL_HOURS = 0`).
   - **Work Distribution Period:** Hidden from the UI form/tables and defaults silently to `DEFAULT_WORK_PERIOD` from `Config`.
5. **Per-HOD Privacy & Multi-Page Department PDF Report / Excel (`.xlsx`) Export:**
   - **Recent Saved Submissions** (`getRecentSubmissions` & `exportAllCommittedExcel`) are strictly scoped to the **selected HOD** so each HOD only sees and exports their own department's filled data.
   - **Department PDF Report** (`exportHodDepartmentPdf` & `printHodDepartmentReport`):
     - **Page 1:** Summary table of all saved employee submissions for that HOD's department(s) with totals and HOD signature.
     - **Pages 2..N+1:** Continues immediately with one dedicated single-page report for each submitted employee.
   - Single-employee receipts also support **Download Employee PDF**, **Print / Save PDF**, and **Download Excel (`.xlsx`)**.

---

## 3. Source PDF 1 — Work Distribution Activities (Sessions 1–6)

### 3.1 `Office Peon` — कार्यालय परिचर (Session 1 — 07/12/2026 11:00 am)
1. कार्यालय व वर्गखोल्या उघडणे / बंद करणे — *Opening and closing the office and classrooms*
2. कार्यालयातील टेबल, खुर्च्या स्वच्छता राखणे — *Maintaining cleanliness of office tables and chairs*
3. कार्यालयीन कामकाजात सहाय्य करणे — *Assisting in office work*
4. चहा व भोजना — *Tea and meal service*

### 3.2 `Lab Attendant` — प्रयोगशाळा परिचर (Session 2 & Session 2a — 07/12/2026 12:00 noon)
**Regular / Weekly Duties (Session 2):**
1. विभाग / प्रयोगशाळा उघडणे / बंद करणे — *Opening and closing the department / laboratory*
2. प्रात्यक्षिक प्रयोगांसाठी आवश्यक पूर्वतयारी करणे — *Carrying out necessary preparation for practical experiments*
3. उपकरणे व साहित्य विद्यार्थ्यांना वितरित करणे — *Distributing equipment and materials to students*
4. प्रात्यक्षिक दरम्यान सहाय्य करणे — *Assisting during practical sessions*
5. प्रयोगशाळेची स्वच्छता व नीटनेटकेपणा राखणे — *Maintaining cleanliness and neatness of the laboratory*
6. विभागाशी संबंधित कार्यालयीन कामकाज पार पाडणे — *Performing department-related office work*
7. चहा व भोजना — *Tea and meal service*

**Sessional / Annual Duties (Session 2a — सत्रनिहाय वार्षिक):**
8. प्रात्यक्षिक परीक्षांसाठी पूर्वतयारी व तांत्रिक सहाय्य — *Preparation and technical assistance for practical examinations*
9. प्रयोगशाळा साहित्य व साठा व्यवस्थापन (रसायने, काचसामान, उपकरणे व इतर साहित्याचा साठा व्यवस्थित ठेवणे) — *Laboratory material & stock management (organizing chemicals, glassware, equipment and other materials)*
10. प्रयोगशाळा सुरक्षा व देखभाल (रसायने व घातक कचऱ्याची निर्धारित कार्यपद्धतीनुसार सुरक्षित विल्हेवाट लावणे; प्रयोगशाळेतील उपकरणे व साहित्याची योग्य निगा राखणे) — *Laboratory safety & maintenance (safe disposal of chemicals and hazardous waste as per SOP; proper care of lab equipment and materials)*
11. कार्यालयीन व प्रशासकीय कामकाज (वार्षिक साठा पडताळणी व संबंधित नोंदी अद्ययावत करण्यास सहाय्य करणे; प्रयोगशाळेशी संबंधित आवश्यक कार्यालयीन कामकाज; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे) — *Office & administrative work (assisting in annual stock verification and updating records; lab-related office work; other academic and administrative duties assigned by HOD)*

### 3.3 `Lab Assistant` — प्रयोगशाळा सहाय्यक (Session 3 & Session 3a — 07/12/2026 1:30 pm)
**Regular / Weekly Duties (Session 3):**
1. प्रात्यक्षिकांची पूर्वतयारी व तांत्रिक सहाय्य (प्रात्यक्षिकांसाठी आवश्यक रसायने, द्रावणे, उपकरणे व साहित्य यांची पूर्वतयारी करणे; प्रात्यक्षिक सत्रादरम्यान शिक्षकांना आवश्यक तांत्रिक सहाय्य करणे; विद्यार्थ्यांना आवश्यक साहित्य उपलब्ध करून देणे) — *Practical preparation & technical assistance*
2. प्रयोगशाळा साहित्य व साठा व्यवस्थापन (रसायने, काचसामान, उपकरणे व इतर साहित्याचा साठा व्यवस्थित ठेवणे; साठा नोंदवही व संबंधित अभिलेख अद्ययावत ठेवणे; उपकरणांची देखभाल व सुस्थिती राखणे; खरेदीसाठी मागणीपत्र तयार करण्यास सहाय्य करणे) — *Laboratory material & stock management*
3. प्रयोगशाळा सुरक्षा, स्वच्छता व देखभाल (प्रयोगशाळेतील स्वच्छता व सुरक्षितता राखण्यास सहाय्य करणे; रसायने व घातक कचऱ्याची निर्धारित कार्यपद्धतीनुसार सुरक्षित विल्हेवाट लावणे; उपकरणे व साहित्याची योग्य निगा राखणे) — *Laboratory safety, cleanliness & maintenance*
4. कार्यालयीन व प्रशासकीय कामकाज (वार्षिक साठा पडताळणी व संबंधित नोंदी अद्ययावत करण्यास सहाय्य करणे; प्रयोगशाळेशी संबंधित आवश्यक कार्यालयीन कामकाज पार पाडणे; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे) — *Office & administrative work*
5. चहा व भोजना — *Tea and meal service*

**Sessional / Annual Duties (Session 3a — सत्रनिहाय वार्षिक तपशील):**
6. प्रात्यक्षिक परीक्षांसाठी पूर्वतयारी व तांत्रिक सहाय्य (सत्रनिहाय / वार्षिक) — *Preparation and technical assistance for practical examinations (Sessional / Annual)*
7. प्रयोगशाळा साहित्य व साठा व्यवस्थापन (सत्रनिहाय / वार्षिक) — *Laboratory material and stock management (Sessional / Annual)*
8. परीक्षा विषयक कामकाज — *Examination-related work*
9. कार्यालयीन व इतर अनुषंगिक कामे (रसायने, उपकरणे व साहित्याच्या खरेदीसंबंधी आवश्यक कागदपत्रे तयार करणे; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे पार पाडणे) — *Office & ancillary duties*

### 3.4 `Library Attendant` — ग्रंथालय परिचर (Session 4 — 07/12/2026 2:00 pm)
1. ग्रंथालय उघडणे व बंद करणे — *Opening and closing the library*
2. पुस्तकांची स्वच्छता करणे — *Cleaning and dusting books*
3. वाचन कक्षातील टेबल व खुर्च्यांची स्वच्छता करणे — *Cleaning tables and chairs in the reading room*
4. ग्रंथालयाच्या येणाऱ्या-जाणाऱ्या व्यक्तींची नोंद ठेवणे — *Maintaining entry/exit register of library visitors*
5. ओळखपत्रांचे (I-Card) वितरण करणे — *Distributing Identity Cards (I-Cards)*
6. कार्यालयीन कामकाजात सहाय्य करणे — *Assisting in office work*

### 3.5 `Library Clerk` — ग्रंथालय लिपिक (Session 5 — 07/12/2026 2:30 pm)
1. पुस्तकांची देवाणघेवाण करणे — *Issuing and returning books (circulation)*
2. ओळखपत्रे तयार करणे — *Preparing Identity Cards (I-Cards)*
3. ग्रंथालय सभासद कार्ड तयार करणे — *Preparing library membership cards*
4. संगणकीय प्रणालीमध्ये माहिती भरणे व आवश्यक नोंदी करणे — *Entering data and making required entries in the computer system*
5. आवक नोंदवहीमध्ये नवीन पुस्तकांची नोंद करणे — *Recording new books in the inward / accession register*
6. पुस्तकांचे वर्गीकरण व मांडणी करणे — *Classification and arrangement / shelving of books*
7. ग्रंथालयाशी संबंधित कार्यालयीन कामकाज पार पाडणे — *Performing library-related office work*
8. चहा व भोजना — *Tea and meal service*

### 3.6 `Office Clerk` — कार्यालयीन लिपिक (Session 6 — 07/12/2026 3:00 pm)
1. दैनंदिन कार्यालयीन कामकाज — *Day-to-day office work*
2. विद्यार्थी व प्रवेशासंबंधी कामकाज — *Student and admission-related work*
3. परीक्षा व शैक्षणिक कामकाज — *Examination and academic work*
4. अभिलेख, अहवाल व प्रशासकीय कामकाज — *Records, reports, and administrative work*
5. चहा व भोजना — *Tea and meal service*

---

## 4. Source PDF 2 — HOD & Department Directory

### Included Vice Principals & HODs (Active in `HOD_Department_Map`)
| Ref | Name | Role & Department(s) | Status |
| --- | --- | --- | --- |
| 1 | Dr. Ramdas Kolekar | Vice Principal, Arts Faculty & HOD — Marathi, Political Science, History, German | Active |
| 2 | Prof. Dr. Pravin Mhaske | Vice Principal, Science Faculty & HOD — Electronics | Active |
| 7 | Prof. Dr. Nitin Pagar | C.O.E — Examination | Active |
| HOD-1 | Prof. Dr. Vidya Avachat | HOD — Sociology | Active |
| HOD-2 | Prof. Dr. Gorakh Thorat | HOD — Hindi | Active |
| HOD-3 | Prof. Dr. Pravin Ransure | HOD — Economics | Active |
| HOD-4 | Prof. Dr. Bharati Balte | HOD — Sanskrit | Active |
| HOD-5 | Prof. Dr. Meenakshi Gokhale | HOD — Psychology | Active |
| HOD-6 | Dr. Smital Pawar | HOD — English | Active |
| HOD-7 | Shri. Ranjit Chamle | HOD — Physical Education | Active |
| HOD-8 | Dr. Rekha Sherkar | HOD — Philosophy | Active |
| HOD-9 | Prof. Dr. Sunita Jadhav | HOD — Zoology | Active |
| HOD-10 | Dr. Rasika Torane | HOD — Chemistry | Active |
| HOD-11 | Prof. Dr. Nitin Mundhe | HOD — Geography | Active |
| HOD-12 | Dr. Geetanjali Phatak | HOD — Mathematics | Active |
| HOD-13 | Prof. Dr. Anil Garje | HOD — Physics | Active |
| HOD-14 | Prof. Dr. Govind Dhulgande | HOD — Botany | Active |
| HOD-15 | Smt. Tai Turkunde | HOD — Statistics | Active |
| HOD-16 | Prof. Dr. Ramdas Gadage | HOD — Business Economics and Banking | Active |
| HOD-17 | Dr. Dipraj Sankla | HOD — Commerce | Active |
| HOD-18 | Shri. Pramod Chandanshive | HOD — Computer Science | Active |
| HOD-19 | Dr. Shilpa Kulkarni | HOD — B.B.A | Active |
| HOD-20 | Dr. Poojadevi Sharma | HOD — Biotechnology | Active |
| HOD-21 | Dr. Pallavi Umraji | HOD — Microbiology | Active |
| HOD-22 | Dr. Mrunal Risbud | Vice Principal Commerce and Rector — Girls Hostel | Active |
| HOD-23 | Shri. Nitin Rakh | Vice Principal Commerce and Rector — Boys Hostel | Active |

### Excluded Non-HOD Entries
- `Dr. Mrunal Risbud` (`Vice Principal, Commerce Faculty`)
- `Dr. Madhuri Deshpande` (`Vice Principal, Non-Grant`)
- `Dr. D. B. Pawar` (`Management Council Member`)
- `Dr. Nilesh Wagholikar` (`IQAC Coordinator`)
