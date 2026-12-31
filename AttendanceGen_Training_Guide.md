# AttendanceGen v3.7 — Step-by-Step Team Training & User Guide

Welcome to **AttendanceGen v3.7**, our all-in-one HR, Attendance, EFSR, Leave/Comp-OFF, Onboarding, Document Vault, and Salary Loan desktop application.

---

## 1. Getting Started & Login

1. **Launch**: Double-click **`AttendanceGen_3.7.exe`** (from Desktop, OneDrive Desktop, or `Nextcloud\HRD (2)`).
2. **Sign In**: Enter your assigned **Username** and **Password**.
   - You will **only see the tabs you are authorized to access**.
   - On launch, the app checks for newer releases in the shared database (`Check Updates`) and syncs safely with `attendance.db`.
3. **Top Header Controls**:
   - **Sync DB...**: Check Nextcloud sync status, archive conflicted copies, or run manual DB sync/backup.
   - **Check Updates**: Download and apply the latest `.exe` published by Admin.
   - **Dark Mode / Light Mode**: Switch theme anytime.
   - **Admin Only**: `App Users...` (create users, assign per-tab permissions, reset passwords), `Admin Logs...` (audit trail), and `Push Update...` (publish a new `.exe` to all users).

---

## 2. Weekly & Monthly Attendance Workflow (Quick Checklist)

1. **Week 1 / Day 1 to Current Date**:
   - Use **Tab `1. Generate`** (start of month) or **Tab `2. Update Finalised`** (weekly/daily updates from Form J + EFSR).
   - Monthly **Grace Late (`3/month`)** is tracked **strictly across the full month**—even when updating a partial week/day range, earlier grace marks are counted first before marking `LM`.
2. **Apply Leaves, WFH & Comp-OFFs**:
   - Use **Tab `4. Leave / WFH`** and **Tab `8. Comp-OFF Register`** before sending proof mails or finalising.
3. **Send Deviation Proofs & Track**:
   - Use **Tab `6. Send Mail`** and **Tab `7. Deviations`**.
4. **Upload, Review Comments & Lock Month**:
   - Use **Tab `9. Final Attendance`** to upload your Day 1–to-date (or full-month) Excel, review/edit daily comments in the Calendar View, export payroll/range sheets, and **Finalise & Lock Month** at month-end.

---

## 3. Tab-by-Tab Step-by-Step Guide

### Tab `0. Dashboard`
Executive overview of HR, Attendance, Reviews, Internships, and Salary Loans:
1. Select **Period (Month / Year)** and click **Refresh Dashboard**.
2. **Top KPI Cards** (click any card to jump to that module if authorized):
   - *Active Staff*, *LEFT Staff*, *Reviews & Conf. Due*, *Internships Due (30d)*, *Active Loans / Bal*, and *Payroll Month Status* (`LOCKED` / `UNLOCKED`).
3. **Interactive Charts**:
   - **Company-Wise Active Headcount & EFSR Mix**: Hover any slice/bar for EFSR vs Office breakdown; click a company to filter **5. Employee Master**.
   - **Monthly Attendance Health**: Hover for `%` breakdown; click a bar (`Absent`, `Open Check-In`, `Approved Leave`) to jump directly to Deviations/Leave/Final Attendance.
   - **6-Month Trend & Workforce/Loan Recovery**: Hover any month bar/point to inspect historical `Present %` and headcount.
4. **Action Queues**: Double-click any Review/Confirmation/Internship row or Loan Alert row to open its action window.

---

### Tab `1. Generate`
Create a brand-new monthly attendance register from Form J (and optional EFSR reports):
1. Click **Browse...** next to **Form J Report** and select the `.xls` / `.xlsx` / `.xlsm` file.
2. *(Optional)* Under **EFSR Reports**, click **Auto-Detect from Folder...** or **Portal Sync...** to load EFSR Attendance, Check-in/out, Tasks, Leave Approval, and Distance files.
3. Choose **Company** (`ALL` or specific company) and check **Exclude LEFT** / **Apply NJ & LEFT** as needed.
4. Click **Generate Attendance (.xlsx)** and save. Records and punch comments are automatically synced to `attendance.db`.

---

### Tab `2. Update Finalised`
Update an existing Final Attendance workbook week-by-week or from Day 1 to current date:
1. Select **Form J Report** and **Finalised File (.xlsx/.xlsm)** (a `_backup` copy is created automatically).
2. Set **Month**, **Year**, **From Day**, and **To Day** (or use **Month Range**).
3. *(Optional)* Load **EFSR Reports** and filter specific employees in the checklist below.
4. Click **Update Finalised File**.
   - **Monthly Grace Rule**: Grace marks used in earlier days of the month are preserved—once 3 grace marks are exhausted, later grace-range punches are marked **`LM`**.
   - **DOJ / LEFT Handling**: Days before DOJ are marked **`NJ`**; employees marked LEFT are marked **`LEFT`**.
   - Additional tools: **Rollback Last Update**, **Payroll Summary (.xlsx)**, **Lock / Unlock Month...**, **Review Records...**, and **Delete Selected Record(s)**.

---

### Tab `3. Rules & Lists`
Configure company-wide attendance rules (synced via DB):
1. **Late-Mark & Working Hours**: Set `Std IN` (`09:30`), `Grace Cut-off` (`09:45`), `Grace / Month` (`3`), `Full Day Hrs` (`08:30`), `EG <` (`06:00`), `HD <` (`03:30`), `WO/PH Full Hrs` (`07:00`). Click **Status Colors...** to customize Excel colors.
2. **Department / Type / Employee Rules**: Override timings, Saturday WO (`Default (2nd Sat)`, `Every Sat`, `No Sat`), or `No LM` for specific departments, types, or employees.
3. **Excluded Employee IDs** & **Public Holidays (`YYYY-MM-DD`)**: Add or remove entries.

---

### Tab `4. Leave / WFH`
Apply Leave (`L`), `WFH`, `CO`, `COHD`, `CIN`, `LWP`, etc.:
1. **Manual**: Load the Attendance File, search/check employees, enter **Days** (`5`, `5-7`, `5,8,10`), choose **Status**, add an optional **Comment**, and click **Apply to Selected Employee(s)**.
2. **Bulk Excel**:
   - Click **Download Bulk Template (.xlsx)** (includes Name dropdown with auto-populated Emp ID).
   - Fill **Status**, **Days**, **Month / Year / Comment**, save in Excel, and click **Bulk Upload (.xlsx)**.
3. **DB Leave & Date Range Export**: Filter by date range and click **Export Range (.xlsx)**.

---

### Tab `5. Employee Master`
Central HR Master, Onboarding, Reviews, Transfers, and Manpower Analytics:
1. **Search & Filter**: Filter by `Company`, `Type`, `Scheme`, `Status` (`All / Active / LEFT`), or **Analysis Date Match** (`DOB`, `DOJ`, `DOL`, `3M Review`, `6M Review`, etc.).
2. **+ Add New Employee / Edit Selected**:
   - Organized into tabs: **Basic Info**, **HR Job & Contact** (auto-fills *Reporting Manager* when *Region* is selected if blank), **Bank & Statutory**, **Addresses & Docs**, and **Family Details (up to 7 members)** with photo/Aadhar/PAN/Marriage Certificate uploads.
   - Selecting **Intern** enables `Paid` / `Unpaid` and `Stipend Amount`, and auto-calculates **Internship End Date** from DOJ.
3. **Onboarding & Forms**:
   - **Personal Data Form (.pdf)...**: Generate a pre-filled EPIF PDF from Master/Excel.
   - **Candidate Onboarding Link...**: Share an onboarding form via WhatsApp/Email and review/approve candidate submissions into the DB.
4. **HR Actions & Reports**:
   - **Reviews & Confirmations...**: Track 3M/6M reviews & confirmations, filter by **calendar date ranges** across all 4 tabs, attach review PDFs, and send reminder emails.
   - **Internship Alerts...**: View upcoming/overdue internship completions and send email alerts.
   - **Transfer Employee...**: Record transfers (Company/Dept/Location/Region/Manager/Designation) with history.
   - **Custom Report (.xlsx)...**: Build custom filtered Excel exports.
   - **Manpower by Region / Loc...**:
     - View **Region-wise Summary**, **Location-wise Summary**, and **Employee-wise Detail**.
     - Click **Assign Regional Managers...** (or double-click any Region) to map Regions to Managers and optionally sync directly to employees' **Reporting Manager**.
     - Click **Export Manpower (.xlsx)...** for a 3-sheet Excel report.
5. **Bulk Excel Tools**: **Download Bulk Template (.xlsx)** (all fields + dropdowns), **Bulk Upload (.xlsx)** (Safe Mode or Field-Selected Overwrite), **Export HR Master (.xlsx)**, **Download Master & LEFT (.xlsx)**.

---

### Tab `6. Send Mail`
Send attendance deviation proofs with Outlook or SMTP:
1. **Scan**: Click **Scan DB Proofs** (using **DB Months** / **Pick Months...**) or **Scan File** for a single Excel file.
2. **Filter**: Select statuses (`LM`, `EG`, `A`, `HD`, `CIN`, `LWP`, or `Extra`), **Days** (`1` to `31`), **Reporting Mgr**, or **Search**.
3. **Select & Edit**: Check target employees; double-click any row to edit their E-mail or attach individual files.
4. **Send**: Review **Subject**, **Mail Body Draft**, **Reporting Manager / Recipient** options, and **Attach Excel Proof (.xlsx)**, then click **Send Checked Emails** and confirm in the preview dialog.

---

### Tab `7. Deviations`
Track pending/completed attendance deviations, Comp-OFF allotments, and Salary Holds:
1. Select **Month (MM/YYYY)** / **Date Range** and click **Load** or **Sync from DB**.
2. Click **+ Mark Deviation** to log Deviation Days, Allot Comp-OFF, or Hold/Release Salary.
3. Double-click any row to **Add / Edit Note**, select rows and click **Mark Complete**, or **Export Deviations (.xlsx)**.

---

### Tab `8. Comp-OFF Register`
1. Grant Comp-OFF (`90`-day validity), view pending/consumed/expired balances, and run **Auto-Utilise CO** on attendance sheets.
2. Filter by **Date Range** and export via **Export Comp-OFF (.xlsx)**.

---

### Tab `9. Final Attendance`
Review, comment, upload, download, and lock monthly attendance:
1. Select **Month**, **Year**, **Company**, or **Search**.
2. **Quick-Filter Pills**: One-click filter for `All Staff`, `Has Absent (A)`, `Open Check-In`, `Late / Early`, `Leave / WFH`, **`Has Comments`**, or `NJ / LEFT`.
3. **Coverage Indicator**: Displays `Coverage: Days 1–X/Y` (ideal when uploading Day 1 to current date).
4. **View & Edit Daily Comments (Calendar View)**:
   - **Double-click any employee** (or select a row and click **View / Edit Comments...**) to open their **Attendance Calendar & Comments** window.
   - Days with comments show a blue border and **`💬`** badge; hover to preview.
   - **Click any day tile** (even blank `-` days) to view, edit, or clear (save blank) the comment in `attendance.db`.
5. **Upload / Download / Lock**:
   - **Upload Final Attendance (.xlsx/.xlsm)**: Imports Day 1–to-date (or full-month) statuses, multi-line Excel cell comments, and `Final SPP Entry` text.
   - **Download Final Attendance (.xlsx)**: Exports the latest live DB records (including edited comments) or snapshot, plus **Export Range (.xlsx)** for multi-month ranges.
   - **Finalise & Lock Month** (and **Unlock Month (Admin)** when needed).

---

### Tab `10. Companies`
1. Create custom companies, view company-wise headcounts, search `NONE`-company employees by partial ID/Name to assign them, and export/import Company Mapping Excel files.

---

### Tab `11. Employee Documents`
1. **Individual Upload**: Select an employee to upload, preview, download, or delete HR documents (Offer, Appointment, Confirmation, Experience, Relieving Letters, Aadhar, PAN, Marriage Certificate, Photo) stored securely in `attendance.db`.
2. **Bulk Upload**: Use **Bulk Upload Documents...** to upload multiple files at once, search employees by **partial Name/ID**, and bulk-assign documents to the matched employee(s).

---

### Tab `12. Salary Loan`
Manage employee salary loans/advances, schedules, EMIs, and recoveries:
1. **+ Add New Loan**: Enter employee, Principal, Interest % (`Flat` / `Reducing` / `No Interest`), Tenure, EMI, and Start Date.
2. **Edit & Recalculate Loans**:
   - Click **Edit Loan Details...** (inside **View / Schedule**) to edit any loan field with automatic recalculation of all payment splits and balances on save.
   - Click **Recalculate All Loans** on the Tab 12 toolbar to recompute splits and balances across every loan record.
3. **View / Schedule** (4 sub-tabs):
   - **`1. Payment History`**: Shows recorded payments (the `Interest` column is hidden automatically for interest-free loans or loans with no payments). Double-click a row or use **Edit Selected Payment...** / **Delete Selected Payment** to modify or remove a payment and automatically recalculate balances.
   - **`2. Repayment Schedule`**: Shows dynamic override-aware rows with a **`Status / Override`** column (`Standard`, `Override`, or `Skipped`). Double-click a month or use **Edit Selected Month EMI...**, **Delete / Skip Month**, and **Reset to Default** (stays synced two-way with **`3. Effective-Month EMI / Skip`**).
   - **`3. Effective-Month EMI / Skip`**: Manage moratorium/custom monthly EMIs (changes automatically refresh **`2. Repayment Schedule`**).
   - **`4. Agreements / Docs`**: View, download, and attach loan agreements and supporting documents.
4. **Month-wise Pending Deductions (`Month-wise Outstanding & EMI Due...`)**:
   - Defaults to the **previous month** during days `1–15` (e.g., Dec deductions while finalising Jan) with **`Only Pending (Unpaid in Month)`** checked.
   - Click the inline **`Push`** button in front of any employee row to immediately record that month's EMI deduction (or **Push All Due...** / **Edit EMI...** / **Download Excel (.xlsx)...**).
   - For manual/custom amounts, use **Record Payment** on Tab 12.
5. **Statements, NOC & Bulk Tools**:
   - **Foreclose / Settle**, **Undo Last Payment**, **Attach Agreement...**, **Alerts / Aging**, **By Employee**, **Generate NOC PDF...**, **Statement PDF...**, **Send Statement Mail**, **Monthwise Template / Import Monthwise**, **Export/Import Recovery**, and **Export Company PDF...**.

---

## 4. Quick Troubleshooting
- **Missing a tab after login**: Contact your Admin to grant that tab's permission in **App Users...**, then sign out and sign back in.
- **Conflicted DB copy or out-of-sync data**: Click **Sync DB...** in the top bar to archive Nextcloud conflicts and refresh the local mirror.
- **Outlook prompt when sending mail**: Ensure Microsoft Outlook desktop is open and signed in, or configure **SMTP Settings...**.
- **Excel template Emp IDs blank on upload**: Always save the `.xlsx` in Excel so dropdown/lookup formulas evaluate before uploading.
