# AttendanceGen v2.9 — Deployment, Sharing & Data Persistence Guide

## 1. Standalone Executable Overview
`AttendanceGen_2.9.exe` is a **single-file 64-bit Windows desktop application** packaged with PyInstaller (`AttendanceGen.spec`).  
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
| Built-in `MASTER_DATA` & `LEFT_DATA` | Bundled inside `AttendanceGen_2.9.exe` (`master_data.py`) | **Yes** |
| App Logic (Form J, EFSR, Sandwich, Comp-OFF) | Bundled inside `AttendanceGen_2.9.exe` | **Yes** |
| Custom / Edited Employees (`Region`, `Base Location`, `CO Applicable`), Rules, Public Holidays, Emails, Mail Settings | `%APPDATA%\AttenGen\config.json` | **No (Local PC)** |
| Comp-OFF Register, Attendance History, Deviations, Synced Master Table | `%APPDATA%\AttenGen\attendance.db` | **No (Local PC)** |

---

## 3. Sharing `AttendanceGen_2.9.exe` to Another Laptop / Desktop

### Option A: Clean Setup on Another PC
1. Copy `AttendanceGen_2.9.exe` to the target Windows 10/11 PC.
2. Double-click `AttendanceGen_2.9.exe`.
3. If Windows SmartScreen displays *"Windows protected your PC"*, click **More info** $\rightarrow$ **Run anyway** (first launch only for unsigned executables).
4. The app starts cleanly with all built-in `MASTER_DATA`, `LEFT_DATA`, and default policy rules, creating a fresh `config.json` and `attendance.db` under `%APPDATA%\AttenGen\`.

### Option B: Transferring Your Existing Local Data (Comp-OFFs, Custom Employees & Settings)
If you want the other PC to have your existing **Comp-OFF Register**, **custom/updated Master employees**, **holidays**, and **rules**:
1. Copy `config.json` and `attendance.db` from your PC's folder:
   `C:\Users\<YourUsername>\AppData\Roaming\AttenGen\`
2. Paste them into the same location on the target PC:
   `C:\Users\<TargetUsername>\AppData\Roaming\AttenGen\`
   *(Alternatively, place `config.json` and `attendance.db` in the same folder as `AttendanceGen_2.9.exe` before first launch — v2.9 will automatically import them into `%APPDATA%\AttenGen\`.)*

---

## 4. Switching Versions Safely
- All versions share `%APPDATA%\AttenGen\config.json` and `%APPDATA%\AttenGen\attendance.db`.
- Before v2.9 writes config updates or applies database schema migrations (`ALTER TABLE`), it automatically creates a one-time backup in:
  - `%APPDATA%\AttenGen\backups\config_pre_v2.9.json`
  - `%APPDATA%\AttenGen\backups\attendance_pre_v2.9.db`
- Unknown JSON keys from other versions are preserved across saves, and if an older version re-saves `config.json` without `Region`, `Base Location`, or `CO Applicable`, v2.9 automatically restores them from `master_employees` in `attendance.db` on startup.
