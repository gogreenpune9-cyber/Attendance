"""SQLite attendance management database for multi-month history and email proofs."""

from __future__ import annotations

import datetime as dt_mod
import os
import re
import sqlite3
from pathlib import Path


def db_path() -> Path:
    """Return the SQLite database path under %APPDATA%\\AttenGen\\attendance.db."""
    appdata = os.environ.get("APPDATA") or str(Path.home())
    return Path(appdata) / "AttenGen" / "attendance.db"


def get_connection(db_file: Path | None = None) -> sqlite3.Connection:
    """Open (and initialize if needed) the SQLite attendance database."""
    target = db_file or db_path()
    target.parent.mkdir(parents=True, exist_ok=True)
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
    conn.commit()
    return conn


def upsert_master_employees(
    rows: list[tuple[str, str, str, str, str, str, str, str, str, int]],
    db_file: Path | None = None,
) -> int:
    """Insert or update master employee records (including Region) in SQLite."""
    if not rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    payload = [(*r, now_iso) for r in rows]
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO master_employees (
                emp_id, raw_emp_id, mis_name, dept, essl_name,
                company, emp_type, region, email, is_left, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id) DO UPDATE SET
                raw_emp_id = excluded.raw_emp_id,
                mis_name = excluded.mis_name,
                dept = excluded.dept,
                essl_name = excluded.essl_name,
                company = excluded.company,
                emp_type = excluded.emp_type,
                region = excluded.region,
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


def upsert_attendance_rows(
    rows: list[tuple],
    db_file: Path | None = None,
) -> int:
    """Insert or update daily attendance records with their proof comments and region."""
    if not rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    payload = []
    for r in rows:
        if len(r) >= 12:
            payload.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], now_iso))
        else:
            payload.append((r[0], r[1], r[2], r[3], r[4], "", r[5], r[6], r[7], r[8], r[9], r[10], now_iso))
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO attendance_records (
                emp_id, raw_emp_id, emp_name, dept, company, region,
                year, month, day, att_date, status, comment, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id, year, month, day) DO UPDATE SET
                raw_emp_id = excluded.raw_emp_id,
                emp_name = excluded.emp_name,
                dept = excluded.dept,
                company = excluded.company,
                region = CASE
                    WHEN excluded.region <> '' THEN excluded.region
                    ELSE attendance_records.region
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
