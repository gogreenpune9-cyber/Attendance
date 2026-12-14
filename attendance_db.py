"""SQLite attendance management database for multi-month history and email proofs."""

from __future__ import annotations

import datetime as dt_mod
import os
import re
import shutil
import sqlite3
import sys
import threading
from pathlib import Path

from version import APP_VERSION

_DB_INIT_LOCK = threading.Lock()
_INITIALIZED_DBS: set[str] = set()


def db_path() -> Path:
    """Return the SQLite database path under %APPDATA%\\AttenGen\\attendance.db."""
    appdata = os.environ.get("APPDATA") or str(Path.home())
    return Path(appdata) / "AttenGen" / "attendance.db"


def _legacy_db_candidates() -> list[Path]:
    """Return possible legacy local attendance.db paths."""
    cands: list[Path] = []
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        cands.append(Path(local_app) / "AttenGen" / "attendance.db")
    if getattr(sys, "frozen", False):
        cands.append(Path(sys.executable).resolve().parent / "attendance.db")
    cands.append(Path(__file__).resolve().parent / "attendance.db")
    return cands


def get_connection(db_file: Path | None = None) -> sqlite3.Connection:
    """Open (and safely migrate/backup if needed) the SQLite attendance database."""
    target = db_file or db_path()
    try:
        cache_key = str(target.resolve())
    except Exception:
        cache_key = str(target)

    bkp_file = target.parent / "backups" / f"attendance_pre_v{APP_VERSION}.db"
    if cache_key in _INITIALIZED_DBS and target.exists() and bkp_file.exists():
        return sqlite3.connect(str(target), timeout=15.0)

    with _DB_INIT_LOCK:
        if cache_key in _INITIALIZED_DBS and target.exists() and bkp_file.exists():
            return sqlite3.connect(str(target), timeout=15.0)

        target.parent.mkdir(parents=True, exist_ok=True)
        if not target.exists() and db_file is None:
            for cand in _legacy_db_candidates():
                if cand != target and cand.exists():
                    try:
                        shutil.copy2(cand, target)
                        break
                    except Exception:
                        pass
        if target.exists():
            bkp_dir = target.parent / "backups"
            bkp_file = bkp_dir / f"attendance_pre_v{APP_VERSION}.db"
            if not bkp_file.exists():
                try:
                    bkp_dir.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(target, bkp_file)
                except Exception:
                    pass
        conn = sqlite3.connect(str(target), timeout=15.0)
        conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS attendance_records (
            emp_id TEXT NOT NULL,
            raw_emp_id TEXT NOT NULL,
            emp_name TEXT NOT NULL,
            dept TEXT NOT NULL DEFAULT '',
            company TEXT NOT NULL DEFAULT '',
            region TEXT NOT NULL DEFAULT '',
            scheme TEXT NOT NULL DEFAULT '',
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            day INTEGER NOT NULL,
            att_date TEXT NOT NULL,
            status TEXT NOT NULL,
            comment TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL,
            PRIMARY KEY (emp_id, year, month, day)
        )
        """
    )
    att_cols = {r[1] for r in conn.execute("PRAGMA table_info(attendance_records)").fetchall()}
    if "region" not in att_cols:
        conn.execute("ALTER TABLE attendance_records ADD COLUMN region TEXT NOT NULL DEFAULT ''")
    if "scheme" not in att_cols:
        conn.execute("ALTER TABLE attendance_records ADD COLUMN scheme TEXT NOT NULL DEFAULT ''")
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_att_ym_status ON attendance_records (year, month, status)"
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS master_employees (
            emp_id TEXT PRIMARY KEY,
            raw_emp_id TEXT NOT NULL DEFAULT '',
            mis_name TEXT NOT NULL DEFAULT '',
            dept TEXT NOT NULL DEFAULT '',
            essl_name TEXT NOT NULL DEFAULT '',
            company TEXT NOT NULL DEFAULT '',
            emp_type TEXT NOT NULL DEFAULT '',
            region TEXT NOT NULL DEFAULT '',
            base_location TEXT NOT NULL DEFAULT '',
            co_applicable TEXT NOT NULL DEFAULT '',
            scheme TEXT NOT NULL DEFAULT '',
            email TEXT NOT NULL DEFAULT '',
            is_left INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS deviations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            raw_emp_id TEXT NOT NULL,
            emp_name TEXT NOT NULL,
            dept TEXT NOT NULL DEFAULT '',
            company TEXT NOT NULL DEFAULT '',
            region TEXT NOT NULL DEFAULT '',
            scheme TEXT NOT NULL DEFAULT '',
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            att_date TEXT NOT NULL DEFAULT '',
            status TEXT NOT NULL DEFAULT '',
            note TEXT NOT NULL DEFAULT '',
            completion_status TEXT NOT NULL DEFAULT 'Pending',
            completed_at TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    mst_cols = {r[1] for r in conn.execute("PRAGMA table_info(master_employees)").fetchall()}
    if "base_location" not in mst_cols:
        conn.execute("ALTER TABLE master_employees ADD COLUMN base_location TEXT NOT NULL DEFAULT ''")
    if "co_applicable" not in mst_cols:
        conn.execute("ALTER TABLE master_employees ADD COLUMN co_applicable TEXT NOT NULL DEFAULT ''")
    if "scheme" not in mst_cols:
        conn.execute("ALTER TABLE master_employees ADD COLUMN scheme TEXT NOT NULL DEFAULT ''")
    cols = {r[1] for r in conn.execute("PRAGMA table_info(deviations)").fetchall()}
    if "company" not in cols:
        conn.execute("ALTER TABLE deviations ADD COLUMN company TEXT NOT NULL DEFAULT ''")
    if "days_count" not in cols:
        conn.execute("ALTER TABLE deviations ADD COLUMN days_count REAL NOT NULL DEFAULT 1")
    if "comp_off_days" not in cols:
        conn.execute("ALTER TABLE deviations ADD COLUMN comp_off_days REAL NOT NULL DEFAULT 0")
    if "region" not in cols:
        conn.execute("ALTER TABLE deviations ADD COLUMN region TEXT NOT NULL DEFAULT ''")
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_dev_ym ON deviations (year, month, completion_status)"
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS comp_off_register (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            raw_emp_id TEXT NOT NULL,
            company TEXT NOT NULL DEFAULT '',
            emp_name TEXT NOT NULL DEFAULT '',
            earn_date TEXT NOT NULL,
            expiry_date TEXT NOT NULL,
            earn_qty REAL NOT NULL,
            used_date_a TEXT NOT NULL DEFAULT '',
            used_date_b TEXT NOT NULL DEFAULT '',
            used_qty REAL NOT NULL DEFAULT 0.0,
            available_qty REAL NOT NULL,
            status TEXT NOT NULL DEFAULT 'Active',
            note TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_co_emp_status ON comp_off_register (emp_id, status, expiry_date)"
    )
    conn.commit()
    _INITIALIZED_DBS.add(cache_key)
    return conn


def snapshot_comp_off_state(db_file: Path | None = None) -> list[dict]:
    """Return a full snapshot of comp_off_register rows for rollback support."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute("SELECT * FROM comp_off_register ORDER BY id").fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def restore_comp_off_state(rows: list[dict], db_file: Path | None = None) -> int:
    """Restore comp_off_register from a snapshot captured before Auto-Utilise CO."""
    conn = get_connection(db_file)
    try:
        conn.execute("DELETE FROM comp_off_register")
        for r in rows:
            conn.execute(
                """
                INSERT INTO comp_off_register (
                    id, emp_id, raw_emp_id, company, emp_name, earn_date, expiry_date,
                    earn_qty, used_date_a, used_date_b, used_qty, available_qty,
                    status, note, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    r["id"], r["emp_id"], r["raw_emp_id"], r.get("company", ""),
                    r.get("emp_name", ""), r["earn_date"], r["expiry_date"],
                    r["earn_qty"], r.get("used_date_a", ""), r.get("used_date_b", ""),
                    r.get("used_qty", 0.0), r["available_qty"], r.get("status", "Active"),
                    r.get("note", ""), r.get("created_at", ""), r.get("updated_at", ""),
                ),
            )
        conn.commit()
        return len(rows)
    finally:
        conn.close()


def upsert_master_employees(
    rows: list[tuple],
    db_file: Path | None = None,
) -> int:
    """Insert or update master employee records (including Region, Base Location, CO Applicable, Scheme) in SQLite."""
    if not rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    payload = []
    for r in rows:
        if len(r) >= 13:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], now_iso))
        elif len(r) >= 12:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], "", r[10], r[11], now_iso))
        else:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], "", "", "", r[8], r[9], now_iso))
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO master_employees (
                emp_id, raw_emp_id, mis_name, dept, essl_name,
                company, emp_type, region, base_location, co_applicable, scheme,
                email, is_left, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id) DO UPDATE SET
                raw_emp_id = excluded.raw_emp_id,
                mis_name = excluded.mis_name,
                dept = excluded.dept,
                essl_name = excluded.essl_name,
                company = excluded.company,
                emp_type = excluded.emp_type,
                region = excluded.region,
                base_location = excluded.base_location,
                co_applicable = excluded.co_applicable,
                scheme = excluded.scheme,
                email = excluded.email,
                is_left = excluded.is_left,
                updated_at = excluded.updated_at
            """,
            payload,
        )
        conn.commit()
        return len(payload)
    finally:
        conn.close()


def load_master_extra_from_db(db_file: Path | None = None) -> dict[str, tuple[str, str, str, str]]:
    """Return {emp_id: (region, base_location, co_applicable, scheme)} saved in master_employees."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT emp_id, region, base_location, co_applicable, scheme
            FROM master_employees
            WHERE region <> '' OR base_location <> '' OR co_applicable <> '' OR scheme <> ''
            """
        ).fetchall()
        return {
            str(r[0]): (str(r[1] or ""), str(r[2] or ""), str(r[3] or ""), str(r[4] or ""))
            for r in rows
        }
    finally:
        conn.close()


def upsert_attendance_rows(
    rows: list[tuple],
    db_file: Path | None = None,
) -> int:
    """Insert or update daily attendance records with their proof comments, region, and scheme."""
    if not rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    payload = []
    for r in rows:
        if len(r) >= 13:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], now_iso))
        elif len(r) >= 12:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], "", r[6], r[7], r[8], r[9], r[10], r[11], now_iso))
        else:
            payload.append((r[0], r[1], r[2], r[3], r[4], "", "", r[5], r[6], r[7], r[8], r[9], r[10], now_iso))
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO attendance_records (
                emp_id, raw_emp_id, emp_name, dept, company, region, scheme,
                year, month, day, att_date, status, comment, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id, year, month, day) DO UPDATE SET
                raw_emp_id = excluded.raw_emp_id,
                emp_name = excluded.emp_name,
                dept = excluded.dept,
                company = excluded.company,
                region = CASE
                    WHEN excluded.region <> '' THEN excluded.region
                    ELSE attendance_records.region
                END,
                scheme = CASE
                    WHEN excluded.scheme <> '' THEN excluded.scheme
                    ELSE attendance_records.scheme
                END,
                att_date = excluded.att_date,
                status = excluded.status,
                comment = CASE
                    WHEN excluded.comment <> '' THEN excluded.comment
                    ELSE attendance_records.comment
                END,
                updated_at = excluded.updated_at
            """,
            payload,
        )
        conn.commit()
        return len(payload)
    finally:
        conn.close()


def list_available_months(db_file: Path | None = None) -> list[tuple[int, int]]:
    """Return distinct (year, month) pairs stored in the DB, newest first."""
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            "SELECT DISTINCT year, month FROM attendance_records ORDER BY year DESC, month DESC"
        )
        return [(int(y), int(m)) for y, m in cur.fetchall()]
    finally:
        conn.close()


def parse_months_input(raw: str) -> list[tuple[int, int]]:
    """Parse comma-separated months like '10/2026, 11/2026' or '2026-10, 2026-11'."""
    out: list[tuple[int, int]] = []
    seen: set[tuple[int, int]] = set()
    for token in re.split(r"[,;\n]+", raw or ""):
        t = token.strip()
        if not t:
            continue
        m_ym = re.match(r"^(\d{4})[-/](\d{1,2})$", t)
        m_my = re.match(r"^(\d{1,2})[-/](\d{4})$", t)
        if m_ym:
            yr, mo = int(m_ym.group(1)), int(m_ym.group(2))
        elif m_my:
            mo, yr = int(m_my.group(1)), int(m_my.group(2))
        else:
            raise ValueError(f"Invalid month format '{t}'. Use MM/YYYY (e.g. 11/2026) or YYYY-MM.")
        if not (1 <= mo <= 12) or yr < 2000:
            raise ValueError(f"Invalid month/year '{t}'.")
        if (yr, mo) not in seen:
            seen.add((yr, mo))
            out.append((yr, mo))
    return out


def query_proofs_for_months(
    months: list[tuple[int, int]],
    target_statuses: set[str] | list[str],
    day_from: int = 1,
    day_to: int = 31,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Query grouped employee issues & detailed proofs across the requested (year, month) list."""
    wanted = sorted({str(s).strip().upper() for s in target_statuses if str(s).strip()})
    if not months or not wanted:
        return []

    ym_clauses = " OR ".join(["(year = ? AND month = ?)"] * len(months))
    st_placeholders = ", ".join(["?"] * len(wanted))
    params: list[object] = []
    for yr, mo in months:
        params.extend([yr, mo])
    params.extend(wanted)
    params.extend([int(day_from), int(day_to)])

    sql = f"""
        SELECT emp_id, raw_emp_id, emp_name, dept, company, year, month, day, att_date, status, comment
        FROM attendance_records
        WHERE ({ym_clauses})
          AND UPPER(status) IN ({st_placeholders})
          AND day BETWEEN ? AND ?
        ORDER BY emp_name COLLATE NOCASE, emp_id, year, month, day
    """

    conn = get_connection(db_file)
    try:
        rows = conn.execute(sql, params).fetchall()
    finally:
        conn.close()

    by_emp: dict[str, dict[str, object]] = {}
    for emp_id, raw_id, name, dept, comp, yr, mo, day, att_date, st, cmt in rows:
        rec = by_emp.get(emp_id)
        if rec is None:
            rec = {
                "emp_id": raw_id or emp_id,
                "norm_id": emp_id,
                "name": name,
                "dept": dept,
                "company": comp,
                "counts": {},
                "proof_rows": [],
            }
            by_emp[emp_id] = rec
        counts: dict[str, int] = rec["counts"]  # type: ignore[assignment]
        st_u = str(st).strip().upper()
        counts[st_u] = counts.get(st_u, 0) + 1
        mo_lbl = f"{dt_mod.date(int(yr), int(mo), 1):%b %Y}"
        proof_rows: list[dict[str, str]] = rec["proof_rows"]  # type: ignore[assignment]
        proof_rows.append({
            "date": f"{int(day):02d}-{int(mo):02d}-{int(yr)}",
            "month": mo_lbl,
            "status": st_u,
            "proof": str(cmt or "").strip() or "No punch comment recorded",
        })

    out: list[dict[str, object]] = []
    for rec in by_emp.values():
        counts = rec["counts"]  # type: ignore[assignment]
        summary = ", ".join(f"{k}: {counts[k]}" for k in sorted(counts.keys()))
        proof_rows = rec["proof_rows"]  # type: ignore[assignment]
        lines = [
            f"  - {pr['date']} ({pr['month']}) | {pr['status']} | {pr['proof']}"
            for pr in proof_rows
        ]
        rec["summary"] = summary
        rec["details"] = "\n".join(lines)
        rec["total"] = sum(counts.values())
        out.append(rec)

    return out


def add_deviation(
    emp_id: str,
    raw_emp_id: str,
    emp_name: str,
    dept: str,
    year: int,
    month: int,
    att_date: str,
    status: str,
    note: str = "",
    company: str = "",
    days_count: float = 1.0,
    comp_off_days: float = 0.0,
    db_file: Path | None = None,
) -> int:
    """Insert a deviation or comp-off allotment record for an employee in a given month."""
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            """
            INSERT INTO deviations (
                emp_id, raw_emp_id, emp_name, dept, company, year, month,
                att_date, status, note, days_count, comp_off_days,
                completion_status, completed_at, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Pending', '', ?, ?)
            """,
            (
                emp_id.strip(),
                raw_emp_id.strip() or emp_id.strip(),
                emp_name.strip(),
                dept.strip(),
                company.strip().upper(),
                int(year),
                int(month),
                att_date.strip(),
                status.strip().upper(),
                note.strip(),
                float(days_count),
                float(comp_off_days),
                now_iso,
                now_iso,
            ),
        )
        conn.commit()
        return int(cur.lastrowid)
    finally:
        conn.close()


def sync_deviations_from_attendance(
    year: int,
    month: int,
    target_statuses: list[str] | set[str],
    db_file: Path | None = None,
) -> int:
    """Pull matching attendance deviations for (year, month) into deviations table if not already tracked."""
    wanted = sorted({str(s).strip().upper() for s in target_statuses if str(s).strip()})
    if not wanted:
        return 0
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    st_placeholders = ", ".join(["?"] * len(wanted))
    conn = get_connection(db_file)
    try:
        att_rows = conn.execute(
            f"""
            SELECT emp_id, raw_emp_id, emp_name, dept, company, att_date, status, comment
            FROM attendance_records
            WHERE year = ? AND month = ? AND UPPER(status) IN ({st_placeholders})
            ORDER BY company, emp_name COLLATE NOCASE, day
            """,
            [int(year), int(month), *wanted],
        ).fetchall()

        existing = {
            (str(r[0]), str(r[1]), str(r[2]).upper())
            for r in conn.execute(
                "SELECT emp_id, att_date, status FROM deviations WHERE year = ? AND month = ?",
                (int(year), int(month)),
            ).fetchall()
        }

        to_insert = []
        for emp_id, raw_id, name, dept, comp, att_date, st, cmt in att_rows:
            st_u = str(st).strip().upper()
            key = (str(emp_id), str(att_date), st_u)
            if key in existing:
                continue
            existing.add(key)
            to_insert.append((
                str(emp_id),
                str(raw_id or emp_id),
                str(name),
                str(dept),
                str(comp or "").strip().upper(),
                int(year),
                int(month),
                str(att_date),
                st_u,
                str(cmt or "").strip(),
                "Pending",
                "",
                now_iso,
                now_iso,
            ))
        if to_insert:
            conn.executemany(
                """
                INSERT INTO deviations (
                    emp_id, raw_emp_id, emp_name, dept, company, year, month,
                    att_date, status, note, completion_status, completed_at, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                to_insert,
            )
            conn.commit()
        return len(to_insert)
    finally:
        conn.close()


def list_deviations(
    year: int,
    month: int,
    completion_filter: str = "All",
    company_filter: str = "ALL",
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Return deviations for (year, month) optionally filtered by Pending/Complete and Company."""
    conn = get_connection(db_file)
    try:
        params: list[object] = [int(year), int(month)]
        where_extra = ""
        if completion_filter in ("Pending", "Complete"):
            where_extra += " AND completion_status = ?"
            params.append(completion_filter)
        comp_u = (company_filter or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            where_extra += " AND UPPER(company) = ?"
            params.append(comp_u)
        rows = conn.execute(
            f"""
            SELECT id, emp_id, raw_emp_id, emp_name, dept, company, year, month,
                   att_date, status, note, days_count, comp_off_days,
                   completion_status, completed_at, created_at, updated_at
            FROM deviations
            WHERE year = ? AND month = ? {where_extra}
            ORDER BY company, CASE WHEN completion_status = 'Pending' THEN 0 ELSE 1 END,
                     att_date, emp_name COLLATE NOCASE, id
            """,
            params,
        ).fetchall()
        return [
            {
                "id": int(r[0]),
                "emp_id": str(r[1]),
                "raw_emp_id": str(r[2]),
                "emp_name": str(r[3]),
                "dept": str(r[4]),
                "company": str(r[5]),
                "year": int(r[6]),
                "month": int(r[7]),
                "att_date": str(r[8]),
                "status": str(r[9]),
                "note": str(r[10]),
                "days_count": float(r[11] if r[11] is not None else 1.0),
                "comp_off_days": float(r[12] if r[12] is not None else 0.0),
                "completion_status": str(r[13]),
                "completed_at": str(r[14]),
                "created_at": str(r[15]),
                "updated_at": str(r[16]),
            }
            for r in rows
        ]
    finally:
        conn.close()


def update_deviation_note(dev_id: int, note: str, db_file: Path | None = None) -> None:
    """Update the deviation note for a given deviation ID."""
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "UPDATE deviations SET note = ?, updated_at = ? WHERE id = ?",
            (note.strip(), now_iso, int(dev_id)),
        )
        conn.commit()
    finally:
        conn.close()


def mark_deviations_complete(
    dev_ids: list[int],
    complete: bool = True,
    db_file: Path | None = None,
) -> int:
    """Mark deviations Complete (auto-recording date & time) or reopen to Pending."""
    if not dev_ids:
        return 0
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    status_val = "Complete" if complete else "Pending"
    completed_val = now_iso if complete else ""
    placeholders = ", ".join(["?"] * len(dev_ids))
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            f"UPDATE deviations SET completion_status = ?, completed_at = ?, updated_at = ? WHERE id IN ({placeholders})",
            [status_val, completed_val, now_iso, *[int(x) for x in dev_ids]],
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def delete_deviations(dev_ids: list[int], db_file: Path | None = None) -> int:
    """Delete deviation rows by ID."""
    if not dev_ids:
        return 0
    placeholders = ", ".join(["?"] * len(dev_ids))
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            f"DELETE FROM deviations WHERE id IN ({placeholders})",
            [int(x) for x in dev_ids],
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Comp-OFF Register (90-day expiry + FIFO auto-utilisation)
# ---------------------------------------------------------------------------

COMP_OFF_EXPIRY_DAYS = 90


def _compute_co_status(available_qty: float, expiry_date: str, ref_date: str) -> str:
    """Determine Comp-OFF status ('Used', 'Expired', or 'Active')."""
    if available_qty <= 1e-6:
        return "Used"
    if expiry_date and ref_date and expiry_date < ref_date:
        return "Expired"
    return "Active"


def add_comp_off(
    emp_id: str,
    raw_emp_id: str,
    company: str,
    emp_name: str,
    earn_date: str,
    earn_qty: float,
    note: str = "",
    expiry_date: str = "",
    used_date_a: str = "",
    used_date_b: str = "",
    used_qty: float = 0.0,
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> int:
    """Insert a Comp-OFF grant row with automatic 90-day expiry calculation."""
    ed = dt_mod.date.fromisoformat(earn_date.strip()[:10])
    exp = (
        dt_mod.date.fromisoformat(expiry_date.strip()[:10])
        if expiry_date and expiry_date.strip()
        else (ed + dt_mod.timedelta(days=COMP_OFF_EXPIRY_DAYS))
    )
    eq = round(max(0.0, float(earn_qty)), 2)
    uq = round(min(eq, max(0.0, float(used_qty))), 2)
    aq = round(max(0.0, eq - uq), 2)
    ref_s = ref_date or dt_mod.date.today().isoformat()
    st = _compute_co_status(aq, exp.isoformat(), ref_s)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")

    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            """
            INSERT INTO comp_off_register (
                emp_id, raw_emp_id, company, emp_name, earn_date, expiry_date,
                earn_qty, used_date_a, used_date_b, used_qty, available_qty,
                status, note, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                emp_id.strip(), raw_emp_id.strip(), company.strip().upper(), emp_name.strip(),
                ed.isoformat(), exp.isoformat(), eq, used_date_a.strip(), used_date_b.strip(),
                uq, aq, st, note.strip(), now_iso, now_iso,
            ),
        )
        conn.commit()
        return int(cur.lastrowid or 0)
    finally:
        conn.close()


def refresh_comp_off_expiry(
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> int:
    """Mark any Active Comp-OFFs past expiry_date as Expired (and Used if available <= 0)."""
    ref_s = ref_date or dt_mod.date.today().isoformat()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        c1 = conn.execute(
            """
            UPDATE comp_off_register
               SET status = 'Used', updated_at = ?
             WHERE available_qty <= 0.0001 AND status <> 'Used'
            """,
            (now_iso,),
        ).rowcount
        c2 = conn.execute(
            """
            UPDATE comp_off_register
               SET status = 'Expired', updated_at = ?
             WHERE available_qty > 0.0001 AND expiry_date < ? AND status = 'Active'
            """,
            (now_iso, ref_s),
        ).rowcount
        conn.commit()
        return int((c1 or 0) + (c2 or 0))
    finally:
        conn.close()


def list_comp_offs(
    status_filter: str = "All",
    company_filter: str = "ALL",
    emp_id: str | None = None,
    month: int | None = None,
    year: int | None = None,
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """List Comp-OFF register entries after refreshing 90-day expiry."""
    refresh_comp_off_expiry(ref_date=ref_date, db_file=db_file)
    conn = get_connection(db_file)
    try:
        clauses: list[str] = []
        params: list[object] = []
        sf = (status_filter or "All").strip()
        if sf in ("Active", "Used", "Expired"):
            clauses.append("status = ?")
            params.append(sf)
        cf = (company_filter or "ALL").strip().upper()
        if cf and cf != "ALL":
            clauses.append("UPPER(company) = ?")
            params.append(cf)
        if emp_id:
            clauses.append("emp_id = ?")
            params.append(emp_id.strip())
        if year and int(year) >= 2000:
            if month and 1 <= int(month) <= 12:
                clauses.append("earn_date LIKE ?")
                params.append(f"{int(year):04d}-{int(month):02d}-%")
            else:
                clauses.append("earn_date LIKE ?")
                params.append(f"{int(year):04d}-%")
        elif month and 1 <= int(month) <= 12:
            clauses.append("substr(earn_date, 6, 2) = ?")
            params.append(f"{int(month):02d}")
        where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        rows = conn.execute(
            f"""
            SELECT id, emp_id, raw_emp_id, company, emp_name, earn_date, expiry_date,
                   earn_qty, used_date_a, used_date_b, used_qty, available_qty,
                   status, note, created_at, updated_at
            FROM comp_off_register
            {where_sql}
            ORDER BY CASE WHEN status = 'Active' THEN 0 WHEN status = 'Used' THEN 1 ELSE 2 END,
                     expiry_date, earn_date, emp_name COLLATE NOCASE, id
            """,
            params,
        ).fetchall()
        return [
            {
                "id": int(r[0]),
                "emp_id": str(r[1]),
                "raw_emp_id": str(r[2]),
                "company": str(r[3]),
                "emp_name": str(r[4]),
                "earn_date": str(r[5]),
                "expiry_date": str(r[6]),
                "earn_qty": float(r[7]),
                "used_date_a": str(r[8]),
                "used_date_b": str(r[9]),
                "used_qty": float(r[10]),
                "available_qty": float(r[11]),
                "status": str(r[12]),
                "note": str(r[13]),
                "created_at": str(r[14]),
                "updated_at": str(r[15]),
            }
            for r in rows
        ]
    finally:
        conn.close()


def consume_comp_off_row(
    co_id: int,
    consume_qty: float,
    used_date: str,
    db_file: Path | None = None,
) -> dict[str, object] | None:
    """Deduct consume_qty (e.g. 0.5 or 1.0) from one Comp-OFF row and record usage date."""
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            """
            SELECT earn_qty, used_date_a, used_date_b, used_qty, available_qty
            FROM comp_off_register WHERE id = ?
            """,
            (int(co_id),),
        ).fetchone()
        if not row:
            return None
        earn_qty = float(row[0])
        uda = str(row[1] or "").strip()
        udb = str(row[2] or "").strip()
        uq = float(row[3] or 0.0)
        aq = float(row[4] or 0.0)
        take = round(min(aq, max(0.0, float(consume_qty))), 2)
        if take <= 0:
            return None
        new_uq = round(uq + take, 2)
        new_aq = round(max(0.0, earn_qty - new_uq), 2)
        if not uda:
            uda = used_date
        elif not udb:
            udb = used_date
        else:
            udb = f"{udb}, {used_date}"
        new_st = "Used" if new_aq <= 1e-6 else "Active"
        conn.execute(
            """
            UPDATE comp_off_register
               SET used_date_a = ?, used_date_b = ?, used_qty = ?,
                   available_qty = ?, status = ?, updated_at = ?
             WHERE id = ?
            """,
            (uda, udb, new_uq, new_aq, new_st, now_iso, int(co_id)),
        )
        conn.commit()
        return {"id": int(co_id), "consumed": take, "available_qty": new_aq, "status": new_st}
    finally:
        conn.close()


def delete_comp_offs(co_ids: list[int], db_file: Path | None = None) -> int:
    """Delete Comp-OFF register rows by ID."""
    if not co_ids:
        return 0
    placeholders = ", ".join(["?"] * len(co_ids))
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            f"DELETE FROM comp_off_register WHERE id IN ({placeholders})",
            [int(x) for x in co_ids],
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def get_comp_off_summary(
    company_filter: str = "ALL",
    emp_id: str | None = None,
    month: int | None = None,
    year: int | None = None,
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Return per-employee Comp-OFF totals: Total Allocated, Consumed, Pending (Active), Expired."""
    rows = list_comp_offs(
        status_filter="All", company_filter=company_filter, emp_id=emp_id,
        month=month, year=year, ref_date=ref_date, db_file=db_file,
    )
    by_emp: dict[str, dict[str, object]] = {}
    for r in rows:
        eid = str(r["emp_id"])
        entry = by_emp.setdefault(
            eid,
            {
                "emp_id": eid,
                "raw_emp_id": str(r["raw_emp_id"]),
                "company": str(r["company"]),
                "emp_name": str(r["emp_name"]),
                "total_allocated": 0.0,
                "consumed": 0.0,
                "pending": 0.0,
                "expired": 0.0,
            },
        )
        entry["total_allocated"] = round(float(entry["total_allocated"]) + float(r["earn_qty"]), 2)
        entry["consumed"] = round(float(entry["consumed"]) + float(r["used_qty"]), 2)
        if r["status"] == "Active":
            entry["pending"] = round(float(entry["pending"]) + float(r["available_qty"]), 2)
        elif r["status"] == "Expired":
            entry["expired"] = round(float(entry["expired"]) + float(r["available_qty"]), 2)
    return sorted(
        by_emp.values(),
        key=lambda x: (str(x["company"]).upper(), str(x["emp_name"]).upper(), str(x["emp_id"])),
    )
