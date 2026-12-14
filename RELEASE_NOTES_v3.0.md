# AttendanceGen v3.0 — Release Notes

## Version 3.0 (Current)
- **Shared Multi-PC Database & Hot Backup (`.zip`)**:
  - Automatically uses the current user's Nextcloud DB folder (`%USERPROFILE%\Nextcloud\HRD (2)\DB\attendance.db`) when accessible (including `D:\Shailesh Gaware\Official\DB` junction on primary PC) with safe fallback to `%APPDATA%\AttenGen\attendance.db`, plus **Set Shared DB Folder...**, **Use Local DB**, **Export DB Backup (.zip)**, and **Import DB Backup (.zip)** in **3. Rules & Lists**.
- **Month Payroll Lock**:
  - Lock or unlock `(month, year)` from **2. Update Finalised** (`Lock / Unlock Month...`) to prevent accidental overwrites, leave overrides, or Comp-OFF mutations after payroll sign-off.
- **Direct EFSR Portal Sync**:
  - Added **Portal Sync...** in the EFSR Reports section (Tabs 1 & 2) to open `efsr.iam-kiam.com` or fetch Excel exports directly using a Bearer token / session cookie.
- **Comp-OFF 15-Day Expiry Alerts**:
  - Added `Expiring <=15d` filter and amber row highlighting in **8. Comp-OFF Register** plus `expiring_soon` tracking in `get_comp_off_summary`.
- **Sent Email Audit Log & Duplicate Warning**:
  - Logs every sent HR notification in SQLite (`email_log`), warns before re-emailing an employee in the same month, and provides a **Sent History...** viewer in **6. Send Mail**.
- **Auto-Close Matching Deviations**:
  - Automatically marks matching `Pending` deviations as `Complete` when resolved via Comp-OFF utilisation or Leave/WFH override.
- **Employee Attendance & Comp-OFF Statement Export**:
  - Export a clean 1-page Excel Attendance & Comp-OFF Statement for any selected employee from **5. Employees & LEFT**.
- **GitHub Actions CI & In-App Update Check**:
  - Added `.github/workflows/ci.yml` to compile-check and run `test_engine.py` on every push/PR, plus a **Check Updates** button in the top header.
- **Application Users, Login Gate & Allotted Permissions (`App Users...`)**:
  - Enforced **Sign In** dialog on `.exe` launch with a pre-seeded default **`Test`** user (no password required, limited access to **7. Deviations** & **8. Comp-OFF Register**).
  - Added `app_users` table with salted PBKDF2-HMAC-SHA256 passwords, **Admin / HR / Viewer** roles, 9-permission checkbox allotment (`1. Generate` through `8. Comp-OFF Register` + `Manage App Users`), **Create User**, **Update Selected** (Edit), **Deactivate / Activate User**, **Delete User**, **Reset Password...**, and last-Admin lockout protection.
- **Admin-Only Audit Logs & Excel Export (`Admin Logs...`)**:
  - Added `admin_audit_log` SQLite table recording **CREATED / UPDATED / DELETED / ACTIVATED / DEACTIVATED / PASSWORD_RESET / LOCKED / UNLOCKED** events with exact `Date & Time`, `Admin User`, `Role`, `Record Type`, `Target Record`, and `Change Details`.
  - Accessible only to `Admin` users via **Admin Logs...** in the top header, with Action filtering and **Download Excel (.xlsx)** export (`Admin_Audit_Log`).
- **In-App Review & Edit Records Window (`Review Records...`)**:
  - Automatically opens after **1. Generate** or **2. Update Finalised** (and via **Review Records...** button) to inspect generated/updated records by Sheet, Status, and Search, and change selected record(s) status & comments directly (updating Excel, Sandwich Policy, `Changes_Log`, `attendance.db`, and `admin_audit_log`).
- **UI Layout, Auto-Fit Tables & Scrollbars**:
  - Added `_autofit_tree_columns` (auto-sizing headers & content without cropping), horizontal + vertical scrollbars on all main & dialog tables, wrapped wide toolbars across all 8 tabs, and pinned bottom action bars for both attached and maximized window sizes.
