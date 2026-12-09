# AttendanceGen — Team Training & User Guide

Welcome to **AttendanceGen**, our standalone desktop tool for attendance processing, leave/override management, deviation tracking, and email alerts.

---

## 1. Getting Started

1. Copy **`AttendanceGen.exe`** to your PC (e.g., Desktop).
2. Double-click **`AttendanceGen.exe`** to launch — no installation or server setup is required.
3. All rules, Master employee details/emails, attendance history, and deviations are stored locally on your PC under `%APPDATA%\AttenGen\`.

---

## 2. Tab-by-Tab Walkthrough

### Tab 1: `1. Generate`
Create a new monthly attendance register from a Form J report:
1. Click **Browse...** next to **Form J Report** and select the `.xls`, `.xlsx`, or `.xlsm` file.
2. Choose a **Company Filter** (`ALL`, `IESG`, `IAM`, or `KIAM`).
3. Click **Generate Attendance (.xlsx)**, choose the folder and file name in the Save dialog, and save.
   - The generated month is automatically synced to the shared Attendance Database.

---

### Tab 2: `2. Update Finalised`
Update an already-finalised monthly attendance register with a newer Form J report:
- Automatically creates a `_backup` copy before modifying the finalised file.
- Updates `WO`/`PH` worked status (`PW`/`HW`) and fills blank cells without overwriting manual overrides.

---

### Tab 3: `3. Rules & Lists`
Configure attendance & working-hour rules (shared across all users):
- **Late-Mark & Working Hours Policy**:
  - Defaults: `Std IN` = `09:30`, `Grace Cut-off` = `09:45`, `Grace / Month` = `3`, `Full Day Hrs` = `08:30`, `Early Going <` = `06:00`, `Half Day <` = `03:30`, `WO/PH Full Hrs` = `07:00`.
  - Click **Status Colors...** to customize Excel cell/conditional formatting colors.
- **Department & Type Rules** and **Employee Rules**:
  - Set overrides by **Department**, **Emp Type** (`ESSL`, `EFSR`, `ESSL+EFSR`, `CMS`, `RCP`), or **Employee** (supports partial name/ID search).
  - Criteria include `IN`, `Cut-off`, `Full Hrs`, `EG<`, `HD<`, `Sat WO` (`Default (2nd Sat)`, `Every Sat`, `No Sat`), and `No LM`.
  - Predefined `[Built-in]` rules and exceptions are displayed for reference; select any rule and click **Save / Update Rule** to customize.
- **Excluded Employee IDs** & **Public Holidays (`YYYY-MM-DD`)**: Add or remove entries with checkboxes.

---

### Tab 4: `4. Leave / WFH`
Apply Leave (`L`), Work From Home (`WFH`), Punch Missing (`CIN`), `LWP`, `CO`, `COHD`, etc.:
- **Manual Selection**: Load an Attendance File, search/check employees, enter Days (`5`, `5-7`, `5,8,10`), and click **Apply to Selected Employee(s)**.
- **Bulk Leave / Override (Excel)**:
  1. Click **Download Bulk Template (.xlsx)**.
  2. In `Leave_Updates`, select **Employee Name** from the dropdown — **Emp ID** auto-fills automatically.
  3. Fill **Status**, **Days**, and optional **Month / Year / Comment**, then save in Excel.
  4. Click **Bulk Upload (.xlsx)** to apply all rows and re-evaluate Sandwich Policy.

---

### Tab 5: `5. Employees & LEFT`
Manage Master employees, LEFT employees, and E-mail addresses:
- Search by ID, Name, Department, Company, or E-mail.
- **+ Add New Employee**: Add a new employee (with optional E-mail) to Master and optionally to an attendance sheet.
- **Edit Selected**:
  - **Single employee**: Highlight or check 1 row to edit all details and E-mail.
  - **Bulk update multiple employees**: Check **2 or more** rows and click **Edit Selected** to update Department, Company, Type, and/or E-mail (tip: enter `@company.com` to auto-generate `first.last@company.com`).
- **Mark Selected LEFT / Undo Custom LEFT**: Manage LEFT status.
- **Bulk Excel Tools**: Download `Bulk_Employee_Template.xlsx` (includes **E-mail** column), upload bulk changes, or export **Master & LEFT (.xlsx)**.

---

### Tab 6: `6. Send Mail`
Send attendance alert emails with multi-month proofs (never auto-sent):
1. **Load Data**:
   - **From DB (Multi-Month Proofs)**: Click **Import Register(s) to DB...** if you want to load historical `.xlsx` files, then enter **DB Months (MM/YYYY)** (or click **Pick Months...**) and click **Scan DB Proofs**.
   - **From Single File**: Browse an Attendance File and click **Scan File**.
2. **Filter**: Select statuses (`LM`, `EG`, `A`, `HD`, `CIN`, `LWP`, or **Extra** codes) and day range (`1` to `31`).
3. **Select Recipients**: All rows start **unchecked**. Check the employees you want to email. Double-click any row (or click **Edit Selected E-mail**) to add/update an email address.
4. **Draft & Configure**:
   - Edit **Subject** and **Mail Body Draft** directly on the tab (available placeholders: `{name}`, `{emp_id}`, `{dept}`, `{month_year}`, `{summary}`, `{details}`).
   - Choose **Outlook** (uses Outlook desktop on your PC) or **SMTP** (configure via **SMTP Settings...**).
   - Keep **Attach Excel Proof (.xlsx)** checked to attach a per-employee Excel proof sheet.
5. **Confirm & Send**: Click **Send Selected Emails**. A confirmation window lists every recipient and a sample preview — emails are sent only after you click **Confirm & Send**.

---

### Tab 7: `7. Deviations`
Track attendance deviations, Comp Off allotments, and Salary Holds by month and company:
1. Enter **Month (MM/YYYY)** and click **Load** (filter by **Company**, **Completion** `All / Pending / Complete`, or **Search**).
2. **Sync from DB**: Pulls `LM`, `EG`, `A`, `HD`, `CIN`, `LWP` records for that month into the deviations tracker.
3. **+ Mark Deviation**: Search employee by partial name or ID, then use one of the 3 tabs:
   - **Deviation & Days**: Record single or multiple days (`5`, `5-7`, `5,8,10`), status code, and note.
   - **Allot Comp Off**: Record worked days, Comp Off type (`CO` / `COHD`), allotted Comp Off days, and reason.
   - **Hold Salary**: Select **Hold Month (MM/YYYY)**, **Salary Status** (`HOLD` / `RELEASED`), and reason.
4. **Add / Edit Note** (or double-click a row) to update notes anytime.
5. **Mark Complete**: Check one or more rows and click **Mark Complete** — completion status becomes `Complete` and the **Completed At** date & time is recorded automatically.
6. **Export Deviations (.xlsx)** to save a formatted report for the selected month/company.

---

## 3. Quick Troubleshooting
- **Outlook prompt / error when sending mail**: Ensure Microsoft Outlook desktop is open and signed in on your PC, or switch to **SMTP** mode.
- **Dropdown Emp ID is blank on upload**: Always open and save `Bulk_Leave_Override_Template.xlsx` in Excel so formulas calculate, or ensure the exact Employee Name is in Column B.
