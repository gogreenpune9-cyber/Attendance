# AttendanceGen — Complete Changelog & Feature Documentation (v2.0 – v2.9)

## Overview
AttendanceGen is a standalone Windows desktop application (`AttendanceGen_2.9.exe`) for generating, updating, and managing monthly attendance registers across **IAM**, **KIAM**, and **IESG**, supporting **ESSL (Form J)**, **EFSR**, **ESSL+EFSR**, **Comp-OFF Register**, **Sandwich Policy**, **Deviations**, and **Mail Proofs**.

---

## Version History

### Version 2.9 (Current)
- **Comp-OFF Dashboard & KPI Cards** (`8. Comp-OFF Register` in [app.py](file:///c:/Users/SmartiAM/Attendance/app.py)):
  - Live KPI cards for **Total CO Allocated**, **CO Consumed**, **Pending (Active)**, and **Expired (>90 Days)**.
  - Two sub-views: **`Dashboard (Employee-wise)`** (per-employee Allocated, Consumed, Pending, Expired, Utilisation %) and **`CO Register (All Grants)`**.
- **Month / Year Filtering & Custom Qty**:
  - Maintain and filter Comp-OFF records and Dashboard metrics by **Month** (`All` or `1..12`), **Year**, **Status** (`All` / `Active` / `Used` / `Expired`), **Company**, and **Search**.
  - Free-form **CO Qty** input (`0.5`, `1`, `1.5`, `2`, `2.5`, `3`, etc.).
- **Individual & Full CO Register Downloads** (`export_comp_off_report` in [attendance_engine.py](file:///c:/Users/SmartiAM/Attendance/attendance_engine.py)):
  - **`Download Individual CO (.xlsx)`** exports the selected employee's `Comp_Off_Register` and `Employee_Summary` (optionally filtered by Month/Year).
  - **`Download All Records & Summary (.xlsx)`** exports all records + `Employee_Summary` with totals.
- **Checkbox Selection for Deleting & Utilising Comp-OFFs** ([app.py](file:///c:/Users/SmartiAM/Attendance/app.py)):
  - Checkbox column (`☐` / `☑`) in `CO Register (All Grants)` for single or multiple record deletion (`Delete Checked`).
  - **`Select Pending CO Dates...`** (`scan_pending_comp_off_targets`): scans Finalised Attendance and lists all employees with Pending CO and their eligible non-sandwich dates with checkboxes for single/multi-date selection before applying.
- **CO Applicability & Sandwich Exclusion** (`auto_utilise_comp_offs` in [attendance_engine.py](file:///c:/Users/SmartiAM/Attendance/attendance_engine.py)):
  - CO applies **only** to **`L`**, **`A`**, **`HD`**, **`WFH`**, and **`LWP`** cells, and **never** overwrites **Sandwich `WO`/`PH`** days.
- **Master `Base Location`, `Type`, & `CO Applicable` Checkbox**:
  - Added **`Base Location`**, **`Type`** (`ESSL`, `EFSR`, `ESSL+EFSR`, `CMS`, `RCP`), and **`CO Applicable`** checkbox (`Yes`/`No`) to Add/Edit Employee dialogs, Master table, `master_employees` SQLite table, and Bulk Employee Template/Upload (`Bulk_Employees`).
  - Entering **`Yes`** in `CO Applicable` during bulk upload automatically marks the employee's `CO Applicable` checkbox.
- **Version-Switch Data Preservation** ([config_store.py](file:///c:/Users/SmartiAM/Attendance/config_store.py), [attendance_db.py](file:///c:/Users/SmartiAM/Attendance/attendance_db.py)):
  - Shared `%APPDATA%\AttenGen\config.json` and `attendance.db` with legacy local fallback (`%LOCALAPPDATA%\AttenGen\` and `.exe` directory).
  - One-time pre-version backups in `%APPDATA%\AttenGen\backups\` (`config_pre_v2.9.json`, `attendance_pre_v2.9.db`).
  - Preserves unknown JSON keys and restores `Region` / `Base Location` / `CO Applicable` from `master_employees` if an older version re-saves `config.json`.

### Version 2.8
- Added **`8. Comp-OFF Register`** (`comp_off_register` table in [attendance_db.py](file:///c:/Users/SmartiAM/Attendance/attendance_db.py)) with automatic **90-day expiry** from `Earn Date`.
- Added Excel import (`import_comp_off_excel` matching `SR. NO.`, `EMP ID`, `COMPANY`, `EMPLOYEE NAME`, `EARN DATE`, `EXPIRY DATE`, `EARN QTY`, `FD/HD USED DATE - A`, `HD USED DATE - B`, `USED QTY`, `AVAILABLE QTY`, `STATUS` + Excel serial dates).
- Added FIFO auto-utilisation onto **Finalised Attendance** (`A` + `1.0` $\rightarrow$ `CO`, `A` + `0.5` $\rightarrow$ `COHD`, `HD` + `0.5` $\rightarrow$ `CO`) with usage comments and automatic `_backup`.

### Version 2.7
- Added **`Region`** column to Master (`merged_master`), Excel Register format (column 8, shifting day columns to start at column `9` / `I`), Bulk Employee Template/Upload, Master Export, and SQLite (`attendance_records`, `deviations`, `master_employees`).

### Version 2.6
- Upgraded GUI theme in [app.py](file:///c:/Users/SmartiAM/Attendance/app.py) to a colorful-shades palette (royal indigo header, multi-color accent ribbon, soft violet tabs, teal section labels, emerald progress bar).

### Version 2.5
- Suppressed EFSR cell comments on normal **`P`** days while keeping comments on **`PW`/`HW` (worked WO/PH)**, **`L`**, **`L_NA`**, **`CIN`**, **`P-NT`**, **`LM`**, **`EG`**, **`HD`**, and **Sandwiched `WO`/`PH`** cells.

### Version 2.4
- Mapped EFSR **`QD`** status to **`HD`** in `evaluate_efsr_day` ([efsr_engine.py](file:///c:/Users/SmartiAM/Attendance/efsr_engine.py)).

### Version 2.3
- Automatically executed **Sandwich Policy** (`apply_sandwich_to_row`) on every row in **1. Generate** and **2. Update Finalised** (across `L`, `A`, `WFH` surrounding `WO`/`PH`).
- Restricted `WO`/`PH` comments so non-working `WO`/`PH` cells have no comments.

### Version 2.2
- Placed **`Local`** / **`Outstation`** distance lines at the top left (first line) of cell comments.

### Version 2.1
- Centralized versioning in [version.py](file:///c:/Users/SmartiAM/Attendance/version.py) + [AttendanceGen.spec](file:///c:/Users/SmartiAM/Attendance/AttendanceGen.spec) (`AttendanceGen_<APP_VERSION>.exe`).
- Added **`Calculate till current date`** (caps current month at `today.day` so future days remain blank) and EFSR + PolicyConfig support in **2. Update Finalised** (`update_finalised_attendance`).

### Version 2.0
- Integrated all 5 **EFSR Excel exports** (`Attendance Report`, `User-wise Check-in Check-out Transactions`, `User-wise Tasks Worked on`, `HR - Leave Approval`, `HR - Distance Travelled by Employees`) via [efsr_engine.py](file:///c:/Users/SmartiAM/Attendance/efsr_engine.py):
  - `employee_id` + normalized-name bridge across all 5 files.
  - **`P-NT`** (`allocated > 0, performed == 0`) with `"No task check in and out found"` and `#FFD966` fill; **`NO_TASK_ALLOC_FILL`** (`#D9E1F2`) when `allocated == 0, performed == 0`.
  - **`CIN`** check-in time + `"Check out missing"`, **`L_NA`** / **`L`** leave approval comments, **`WO`/`PH`** worked tasks in comments.
  - Distance tracking: `> 160 km` $\rightarrow$ **`Outstation`** (`+0.5` extra day), `0 < km < 160` $\rightarrow$ **`Local`** (`+1.0` extra day), with **`P-NT`**, **`Outstation Days`**, and **`Extra Days`** summary columns.
- Multi-sheet Form J parsing, 3-sheet output (`IAM`, `KIAM`, `IESG`) for `ALL`, and partial name search across all tabs.

---

## Documentation Index
- [DEPLOYMENT_AND_SHARING_GUIDE.md](file:///c:/Users/SmartiAM/Attendance/DEPLOYMENT_AND_SHARING_GUIDE.md) — Standalone `.exe` sharing, system requirements, and data migration.
- [RELEASE_NOTES_v2.9.md](file:///c:/Users/SmartiAM/Attendance/RELEASE_NOTES_v2.9.md) — Complete v2.0 – v2.9 changelog and feature reference.
- [AttendanceGen_Training_Guide.md](file:///c:/Users/SmartiAM/Attendance/AttendanceGen_Training_Guide.md) — End-user training guide.
