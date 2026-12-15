# AttendanceGen v3.3 — Deployment, Sharing & Data Persistence Guide

## 1. Standalone Executable Overview
`AttendanceGen_3.3.exe` is a **single-file 64-bit Windows desktop application** packaged with PyInstaller (`AttendanceGen.spec`).  
It bundles Python 3.12, Tkinter, `openpyxl`, `sqlite3`, and `pywin32`, so **the target PC does not need Python or any third-party libraries installed**.

### Minimum System Requirements
- **Operating System**: Windows 10 or Windows 11 (**64-bit**) *(not compatible with 32-bit Windows, macOS, or Linux)*.
- **Microsoft Excel**:
  - **Not required** for `.xlsx` / `.xlsm` files (Form J `.xlsx`, EFSR `.xlsx`, Comp-OFF `.xlsx`, Finalised Registers).
  - **Required** only if you open legacy binary **`.xls`** Form J files (converted via Excel COM automation).
- **Microsoft Outlook**: Required only if using **Outlook** mode in `6. Send Mail` (**SMTP** mode works without Outlook).

---

## 2. Built-in Data vs. Local PC Data

| Data Type | Where It Lives | Included in `.exe`? |
| :--- | :--- | :--- |
| Built-in `MASTER_DATA` & `LEFT_DATA` | Bundled inside `AttendanceGen_3.3.exe` (`master_data.py`) | **Yes** |
| App Logic (Form J, EFSR, Sandwich, Comp-OFF, Auth, DB Self-Updater) | Bundled inside `AttendanceGen_3.3.exe` | **Yes** |
| Custom / Edited Employees (`Region`, `Base Location`, `CO Applicable`), Rules, Public Holidays, Emails, Mail Settings | `%APPDATA%\AttenGen\config.json` | **No (Local PC)** |
| Comp-OFF Register, Attendance History, Deviations, Locked Months, Email Log, App Users, Admin Audit Log, App Releases, Synced Master Table | `%USERPROFILE%\Nextcloud\HRD (2)\DB\attendance.db` (if writable) or `%APPDATA%\AttenGen\attendance.db` | **No (Shared/Local DB)** |

---

## 3. Sharing `AttendanceGen_3.3.exe`, Multi-User Sign In & DB Updates

### Option A: Clean Setup on Another PC
1. Copy `AttendanceGen_3.3.exe` from `Nextcloud\HRD (2)\AttendanceGen_3.3.exe` to the target Windows 10/11 PC.
2. Double-click `AttendanceGen_3.3.exe`.
3. If Windows SmartScreen displays *"Windows protected your PC"*, click **More info** $\rightarrow$ **Run anyway** (first launch only for unsigned executables).
4. On the **Sign In** screen:
   - Check the displayed `DB:` path. If Nextcloud is synced to a different folder on that PC, click **Set DB Folder...** right on the **Sign In** screen and select the synced `DB` folder containing `attendance.db`.
   - Sign in with the username & password created by Admin (or **`Test`** with a **blank password** for default limited access to **7. Deviations** & **8. Comp-OFF Register**).
   - Admin users see **App Users...** (create/edit/delete/deactivate/allot permissions), **Admin Logs...** (view & export Excel audit logs), and **Push Update...** (publish future `.exe` updates directly into `attendance.db` so all client PCs auto-update on launch).

### Option B: Transferring Data via `.zip` Backup (Recommended in v3.0)
1. On the source PC, open **3. Rules & Lists** $\rightarrow$ **Export DB Backup (.zip)** (bundles `attendance.db` + `config.json`).
2. On the target PC, open **3. Rules & Lists** $\rightarrow$ **Import DB Backup (.zip)** and select the `.zip` file.

---

## 4. Switching Versions Safely
- All versions share `%APPDATA%\AttenGen\config.json` and `%APPDATA%\AttenGen\attendance.db`.
- Before v3.3 writes config updates or applies database schema migrations (`ALTER TABLE`), it automatically creates a one-time backup in:
  - `%APPDATA%\AttenGen\backups\config_pre_v3.3.json`
  - `<ActiveDBDir>\backups\attendance_pre_v3.3.db`
- Unknown JSON keys from other versions are preserved across saves, and if an older version re-saves `config.json` without `Region`, `Base Location`, or `CO Applicable`, v3.3 automatically restores them from `master_employees` in `attendance.db` on startup.
