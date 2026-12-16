# AttendanceGen v3.5 Release Notes

## Highlights
- **New Tab — `9. Final Attendance`**:
  - View monthly DB attendance summary by Month, Year, Company, and live Search (with working `Clear` button).
  - **Upload Final Attendance (`.xlsx` / `.xlsm`)** before locking the month: imports daily records into `attendance_records` and stores the exact workbook snapshot in `final_attendance_snapshots` so DB uses it as the final attendance for the month.
  - **Download Final Attendance (`.xlsx`)**: downloads the uploaded final workbook snapshot when available (for `ALL`), or generates a multi-sheet attendance workbook directly from DB records.
  - **Finalise & Lock Month** (and Admin **Unlock Month**): locks finalised months so edits and re-uploads are blocked unless unlocked by an Admin.
- **New Tab — `10. Companies`**:
  - Create and manage custom companies in the shared database (available immediately across all tabs and dropdowns).
  - Filter Master employees with `NONE` / unassigned company or search all Master employees with **partial search** (by ID, Name, Department, Company, Type, Region) and assign their company & sync directly into `attendance.db`.
- **Scroll & GUI Fix Across All Tabs**:
  - Replaced mouse-wheel scrolling with global canvas scroll clamping (`_on_global_mousewheel` + `_sync_scroll`) so scrolling never gets stuck over nested widgets or scrolls into empty space.
