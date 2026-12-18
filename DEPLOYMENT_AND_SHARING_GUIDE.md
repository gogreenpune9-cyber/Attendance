# AttendanceGen v3.7 — Deployment, Sharing & Data Persistence Guide

## 1. Standalone Executable Overview
`AttendanceGen_3.7.exe` is a **single-file 64-bit Windows desktop application** packaged with PyInstaller (`AttendanceGen.spec`).  
It bundles Python 3.12, Tkinter, `openpyxl`, `xlrd`, `sqlite3`, and `pywin32`, so **the target PC does not need Python or any third-party libraries installed**.

### Minimum System Requirements
- **Operating System**: Windows 10 or Windows 11 (**64-bit**) *(not compatible with 32-bit Windows, macOS, or Linux)*.
- **Microsoft Excel**:
  - **Not required** for `.xlsx` / `.xlsm` files or standard `.xls` Form J reports (read directly in pure Python via `xlrd`).
  - **Optional fallback** only if an HTML/XML file is saved with a `.xls` extension.
- **Microsoft Outlook**: Required only if using **Outlook** mode in `6. Send Mail` or **HR Reviews & Confirmations** (supports **Classic Desktop Outlook 365** and **Office 2016**; **SMTP** mode works without Outlook).

---

## 2. Built-in Data vs. Local PC Data

| Data Type | Where It Lives | Included in `.exe`? |
| :--- | :--- | :--- |
| Built-in `MASTER_DATA` & `LEFT_DATA` | Bundled inside `AttendanceGen_3.7.exe` (`master_data.py`) | **Yes** |
| App Logic (Form J, EFSR, Sandwich, Comp-OFF, HR Master, Auth, DB Self-Updater) | Bundled inside `AttendanceGen_3.7.exe` | **Yes** |
| Custom / Edited Employees, Reactivated IDs, Rules, Holidays, Emails, Mail Settings | `%APPDATA%\AttenGen\config.json` | **No (Local PC)** |
| DB Folder & Mirror DB Settings | `%APPDATA%\AttenGen\db_location.json`, `db_mirror.txt` | **No (Local PC)** |
| Attendance History, HR Master, Documents, Reviews, Comp-OFFs, Deviations, Locked Months, Users, Audit Log, App Releases | `%USERPROFILE%\Nextcloud\HRD (2)\DB\attendance.db` (if writable) or `%APPDATA%\AttenGen\attendance.db` | **No (Shared/Local DB)** |

---

## 3. Sharing `AttendanceGen_3.7.exe`, Multi-User Sign In & DB Updates

### Option A: Clean Setup on Another PC
1. Copy `AttendanceGen_3.7.exe` from `Nextcloud\HRD (2)\AttendanceGen_3.7.exe` to the target Windows 10/11 PC.
2. Double-click `AttendanceGen_3.7.exe`.
3. If Windows SmartScreen displays *"Windows protected your PC"*, click **More info** $\rightarrow$ **Run anyway** (first launch only for unsigned executables).
4. On the **Sign In** screen:
   - Check the displayed `DB:` path. If Nextcloud is synced to a different folder on that PC, click **Set DB Folder...** right on the **Sign In** screen and select the synced `DB` folder containing `attendance.db`.
   - Sign in with the username & password created by Admin (or **`Test`** with a **blank password** for default limited access to **7. Deviations** & **8. Comp-OFF Register**).
   - Admin users see **App Users...**, **Admin Logs...**, and **Push Update...** (publishes `.exe` updates into `attendance.db`; all client PCs auto-update on launch or via **Check Updates**, including same-version SHA-256 updates).

### Option B: Nextcloud Conflict Protection & `Sync DB...`
- Cloud-synced DBs (`Nextcloud`, `OneDrive`, `Dropbox`, `Google Drive`) automatically run in `PRAGMA journal_mode=DELETE` with `PRAGMA synchronous=FULL` so no `-wal`/`-shm` sidecar files cause Nextcloud conflicted copies.
- Any existing Nextcloud conflict copies (`attendance_1.db`, etc.) are automatically archived to `<ActiveDBDir>\backups\conflicts\` on startup or via **Sync DB...** in the header.
- You can optionally configure a **Mirror DB Folder** in **Sync DB...**; the app safely mirrors `attendance.db` using SQLite `.backup()` + `quick_check` + atomic replace on clean exit.

### Option C: Transferring Data via `.zip` Backup
1. On the source PC, open **3. Rules & Lists** $\rightarrow$ **Export DB Backup (.zip)** (bundles `attendance.db` + `config.json`).
2. On the target PC, open **3. Rules & Lists** $\rightarrow$ **Import DB Backup (.zip)** and select the `.zip` file.

---

## 4. Switching Versions Safely
- Before writing config updates or applying schema migrations (`ALTER TABLE`), the app automatically creates a one-time backup in:
  - `%APPDATA%\AttenGen\backups\config_pre_v3.7.json`
  - `<ActiveDBDir>\backups\attendance_pre_v3.7.db`
- Unknown JSON keys from other versions are preserved across saves, and `Region`, `Base Location`, `CO Applicable`, and `Scheme` are restored from `master_employees` in `attendance.db` if needed.
