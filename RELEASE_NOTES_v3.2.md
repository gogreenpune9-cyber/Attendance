# AttendanceGen v3.2 — Release Notes

## Version 3.2 (Current)
- **Push Updates Directly Through Database (`app_releases`)**:
  - Added `app_releases` table in `attendance.db` storing the built `.exe` binary, version, SHA-256 checksum, release notes, and publisher.
  - Added **Push Update...** (Admin-only) in the top header so Admin can publish a new `.exe` directly into the shared database without manually copying `.exe` files to every user's PC.
  - Added automatic startup & **Check Updates** self-updater: client PCs detect newer versions in `attendance.db`, verify SHA-256, replace the running `.exe` cleanly, and restart automatically.
