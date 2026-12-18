# AttendanceGen v3.7 Release Notes

## Highlights
- **Employee Master & HR Compliance**:
  - Expanded **5. Employee Master** with full HR Master fields (DOJ, DOB, Designation, Reporting Manager, Location, KYC, Bank, Address, 3M/6M Reviews, Confirmation Date, Documents, Exit Date), `DD-MMM-YYYY` date formatting, calendar date picker, and searchable dropdowns with `+` quick-add for Department, Designation, Scheme, Region, Base Location, and Reporting Manager.
  - **Active / LEFT Sorting & Reactivation Fix**: Added `All / Active / LEFT` filter buttons with live counts; deselecting **Mark Exit / LEFT** in **Edit Employee Record** properly reactivates employees (including built-in `LEFT_DATA` records) in both local config (`reactivated_ids`) and shared SQLite (`master_employees` & `hr_master_details`).
  - **Employee Transfer & Custom Reports**: Added employee transfer tracking (Department / Company / Region / Base Location / Designation / Reporting Manager) and custom Employee Master Excel export by Region, Reporting Manager, or selected fields.
  - **Employee Documents Tab**: Store, search (partial name/ID), download, and delete Offer Letters, Appointment Letters, Confirmation Letters, Experience & Relieving Letters, and Review Forms in SQLite.
  - **Selective Bulk Upload**: Excel upload prompts for which fields to update so existing records are never overwritten without confirmation.
- **HR Reviews, Monthly Confirmations & Mail**:
  - Automated **3-Month & 6-Month Reviews Due** (excluding employees >8 months except `CMYKPY`) and **Monthly Due Confirmations** dialog with internal team mail settings (`To` / `CC`), `Hold 1 Day` / `Hold 7 Days`, and **Export Excel...** on both due tabs.
  - **Desktop Outlook (Outlook 365 & Office 2016)**: Unified `_open_outlook_app()` COM + MAPI logon helper across `6. Send Mail` and HR Review/Confirmation digests, plus fixed `log_sent_email()` logging.
- **Nextcloud DB Conflict Protection & `Sync DB...`**:
  - Cloud-synced database paths (`Nextcloud`, `OneDrive`, `Dropbox`, `Google Drive`) automatically use `PRAGMA journal_mode=DELETE` with `PRAGMA synchronous=FULL` and `busy_timeout=30000` (preventing `-wal`/`-shm` sidecar conflict copies).
  - Added `Sync DB...` header dialog, automatic startup conflict archiving into `backups/conflicts/`, and safe `.backup()` + `quick_check` mirror syncing on close.
- **Performance, `.xls` & Review Fixes**:
  - Pure-Python `.xls` reading via `xlrd` (eliminating `CoInitialize` errors and Excel COM delays during **Update Finalised**), with COM fallback.
  - Fixed **Updated Records** & employee statement export day-column detection (`_first_day_col(ws)`).
  - Same-version (`v3.7`) SHA-256 auto-update detection so client PCs automatically pull updated `v3.7` builds from `attendance.db`.
