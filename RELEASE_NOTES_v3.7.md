# AttendanceGen v3.7 Release Notes

## Highlights
- **Employee Master & HR Compliance**:
  - Expanded **5. Employee Master** with full HR Master fields (DOJ, DOB, Designation, Reporting Manager, Location, KYC, Bank, Address, 3M/6M Reviews, Confirmation Date, Documents, Exit Date), `DD-MMM-YYYY` date formatting, calendar date picker, and searchable dropdowns with `+` quick-add for Department, Designation, Scheme, Region, Base Location, and Reporting Manager.
  - **Active / LEFT Sorting & Reactivation Fix**: Added `All / Active / LEFT` filter buttons with live counts; deselecting **Mark Exit / LEFT** in **Edit Employee Record** properly reactivates employees (including built-in `LEFT_DATA` records) in both local config (`reactivated_ids`) and shared SQLite (`master_employees` & `hr_master_details`).
  - **Employee Transfer & Custom Reports**: Added employee transfer tracking and custom Employee Master Excel export by Region, Reporting Manager, or selected fields.
  - **Employee Documents Tab (`11. Employee Documents`)**: Store, search (partial name/ID), download, and delete Offer Letters, Appointment Letters, Confirmation Letters, Experience & Relieving Letters, and Review Forms in SQLite (with widened `265px` sidebar so labels never crop).
  - **Selective Bulk Upload**: Excel upload prompts for which fields to update so existing records are never overwritten without confirmation.
- **9. Final Attendance — Full Daily View**:
  - Displays complete day-by-day attendance (`1`–`31` columns auto-sized to the month) alongside `P, A, L, WO, PH, CO, LM, EG, HD, WFH, OT, Payable Days`, multi-word partial search, and double-click full-month calendar popup per employee.
- **HR Reviews, Monthly Confirmations & All Mail Tabs**:
  - Automated **3-Month & 6-Month Reviews Due** (excluding >8 months except `CMYKPY`) and **Monthly Due Confirmations** with `☑`/`☐` employee checkboxes, **Reporting Mgr** partial-search filter, **Export Excel...**, and **Send Individual / Mgr Mails...**.
  - **Individual / Reporting-Manager Mails**: Supports **Group by Reporting Manager** or **Individual Email per Employee**, dedicated **Reporting Mgr E-mail(s)** (saved per manager) and **To E-mail(s)** columns, multi-email (`;` / `,`) support across all tabs, custom per-row file attachments, automatic attachment of DB-stored forms (`hr_review_forms`), and auto-generated **Review Form PDF** (`Name`, `DOJ`, `3/6M From–To`, `Reporting Manager`).
  - **Tab 6 (`6. Send Mail`)**: Added **Reporting Manager** column, partial-search **Reporting Mgr** filter, **Group by Reporting Mgr** option, and multi-email (`;` / `,`) support.
  - **Desktop Outlook 365 & Office 2016**: Unified `_open_outlook_app()` + `_outlook_send_mail()` (`SendUsingAccount`, `Recipients.ResolveAll()`, `Save()`, `Send()`, `SendAndReceive(False)`) across all mail tabs, plus fixed `log_sent_email()`.
- **Nextcloud DB Conflict Protection, Partial Search & Auto-Update**:
  - Cloud-synced DBs (`Nextcloud`, `OneDrive`, `Dropbox`, `Google Drive`) automatically use `PRAGMA journal_mode=DELETE` with `PRAGMA synchronous=FULL` and `busy_timeout=30000`.
  - Added `Sync DB...` access across all tabs/dialogs, automatic conflict archiving (`backups/conflicts/`), and wait-on-busy `sync_db_safe(..., wait_seconds=30.0)`.
  - Live partial search (by Emp ID or Name) enabled across all dropdowns, lookup combos, and search bars.
  - Pure-Python `.xls` reading via `xlrd`, Updated Records day-column fix, PyInstaller `_MEIPASS2` cleanup on self-update restart, wait-on-busy **Push Update**, and periodic background auto-update detection after DB sync.

## Recent Updates (Dec 2026)
- **Salary Loan Enhancements (`12. Salary Loan`)**:
  - **Full Loan Editing & Recalculation**: All loan fields are editable in **Edit Loan Details...** with automatic recalculation on save, plus a **Recalculate All Loans** toolbar button.
  - **Payment History Editing (`1. Payment History`)**: Added **Edit Selected Payment...** (and double-click edit) and **Delete Selected Payment** with automatic principal/interest/remaining balance recalculation.
  - **Repayment Schedule Editing (`2. Repayment Schedule`)**: Added dynamic override-aware schedule display with **`Status / Override`** column (`Standard`, `Override`, `Skipped`), **Edit Selected Month EMI...**, **Delete / Skip Month**, and **Reset to Default**, synced two-way with **`3. Effective-Month EMI / Skip`**.
  - **Interest Display Fix**: The `Interest` column in Loan Details is now shown only when `interest_rate > 0` and payments exist.
- **Bulk Document Upload (`11. Employee Documents`)**: Added **Bulk Upload Documents...** with partial Name/ID search and bulk employee assignment.
- **HR Reviews Date Range Filters**: Added calendar date range pickers to all 4 tabs in **HR Reviews & Confirmations**.
- **Monthly Grace Limit Fix**: Enforced the monthly grace-late allowance (`3/month`) strictly across weekly and partial attendance updates before marking `LM`.
- **GUI & Security Hardening**:
  - Automatic DPI-scaled modal dialog sizing (`_auto_fit_dialog`) so sub-forms fit cleanly without clipping.
  - Security hardening: DPAPI-encrypted SMTP credentials, 600k-iteration PBKDF2 hashing with minimum 10-character passwords and login lockout, hardened onboarding server, SHA-256 updater integrity check, `cloudflared.exe` signature verification, and temp file cleanup.
