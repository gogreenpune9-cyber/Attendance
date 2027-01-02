"""SQLite attendance management database for multi-month history and email proofs."""

from __future__ import annotations

import datetime as dt_mod
import hashlib
import hmac
import json
import os
import re
import secrets
import shutil
import sqlite3
import sys
import threading
import time
import zipfile
from pathlib import Path

from version import APP_VERSION

_DB_INIT_LOCK = threading.Lock()
_INITIALIZED_DBS: set[str] = set()
DEFAULT_SHARED_DB_DIR = Path(r"C:\Users\SmartiAM\Nextcloud\HRD (2)\DB")


def _local_app_dir() -> Path:
    appdata = os.environ.get("APPDATA") or str(Path.home())
    return Path(appdata) / "AttenGen"


def _db_pointer_file() -> Path:
    return _local_app_dir() / "db_location.json"


def get_db_dir_setting() -> Path:
    """Return the active DB directory: db_location.json override, current user's Nextcloud DB if accessible, else local."""
    ptr = _db_pointer_file()
    try:
        if ptr.exists():
            data = json.loads(ptr.read_text(encoding="utf-8"))
            mode = str(data.get("mode", "")).strip().lower()
            custom_dir = str(data.get("db_dir", "")).strip()
            if mode == "local":
                return _local_app_dir()
            if custom_dir:
                return Path(custom_dir)
    except Exception:
        pass
    candidates = [Path.home() / "Nextcloud" / "HRD (2)" / "DB", DEFAULT_SHARED_DB_DIR]
    for cand in candidates:
        try:
            if cand.parent.exists() and os.access(cand if cand.exists() else cand.parent, os.W_OK):
                return cand
        except OSError:
            continue
    return _local_app_dir()


def set_db_dir_setting(new_dir: Path | None, migrate: bool = True) -> Path:
    """Persist a custom shared DB directory (or None to reset to local %APPDATA%\\AttenGen)."""
    old_db = db_path()
    ptr = _db_pointer_file()
    ptr.parent.mkdir(parents=True, exist_ok=True)
    if new_dir is None:
        ptr.write_text(json.dumps({"mode": "local", "db_dir": ""}, indent=2), encoding="utf-8")
        target_dir = _local_app_dir()
    else:
        target_dir = Path(new_dir)
        target_dir.mkdir(parents=True, exist_ok=True)
        ptr.write_text(json.dumps({"mode": "custom", "db_dir": str(target_dir)}, indent=2), encoding="utf-8")
    new_db = target_dir / "attendance.db"
    if migrate and old_db.exists() and old_db != new_db and not new_db.exists():
        src_conn = sqlite3.connect(str(old_db), timeout=15.0)
        dst_conn = sqlite3.connect(str(new_db), timeout=15.0)
        try:
            src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
            src_conn.close()
    _INITIALIZED_DBS.clear()
    return new_db


def _mirror_config_file() -> Path:
    return _local_app_dir() / "db_mirror.txt"


def get_mirror_db_setting() -> str:
    """Return configured local mirror DB folder (e.g. D:\\Shailesh Gaware\\Official\\DB) or empty string."""
    cfg = _mirror_config_file()
    if cfg.exists():
        try:
            return cfg.read_text(encoding="utf-8").strip()
        except Exception:
            pass
    default_mirror = Path(r"D:\Shailesh Gaware\Official\DB")
    if default_mirror.exists():
        return str(default_mirror)
    return ""


def set_mirror_db_setting(folder_path: str | Path | None) -> str:
    """Save or clear local mirror DB folder setting."""
    cfg = _mirror_config_file()
    cfg.parent.mkdir(parents=True, exist_ok=True)
    cleaned = str(folder_path).strip() if folder_path else ""
    if not cleaned:
        if cfg.exists():
            cfg.unlink()
        return ""
    cfg.write_text(cleaned, encoding="utf-8")
    return cleaned


def db_path() -> Path:
    """Return the active SQLite attendance.db path."""
    return get_db_dir_setting() / "attendance.db"


def _legacy_db_candidates() -> list[Path]:
    """Return possible legacy local attendance.db paths."""
    cands: list[Path] = [_local_app_dir() / "attendance.db"]
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        cands.append(Path(local_app) / "AttenGen" / "attendance.db")
    if getattr(sys, "frozen", False):
        cands.append(Path(sys.executable).resolve().parent / "attendance.db")
    cands.append(Path(__file__).resolve().parent / "attendance.db")
    return cands


def _is_cloud_synced_path(target: Path) -> bool:
    low = str(target).lower()
    return any(k in low for k in ("nextcloud", "onedrive", "dropbox", "google drive", "gdrive"))


def _open_tuned_conn(target: Path) -> sqlite3.Connection:
    conn = sqlite3.connect(str(target), timeout=30.0)
    conn.execute("PRAGMA busy_timeout=30000;")
    if _is_cloud_synced_path(target):
        conn.execute("PRAGMA synchronous=FULL;")
    else:
        conn.execute("PRAGMA synchronous=NORMAL;")
    conn.execute("PRAGMA temp_store=MEMORY;")
    conn.execute("PRAGMA cache_size=-16000;")
    return conn


def get_connection(db_file: Path | None = None) -> sqlite3.Connection:
    """Open (and safely migrate/backup if needed) the SQLite attendance database."""
    target = db_file or db_path()
    cache_key = str(target)
    if cache_key in _INITIALIZED_DBS:
        return _open_tuned_conn(target)

    with _DB_INIT_LOCK:
        if cache_key in _INITIALIZED_DBS:
            return _open_tuned_conn(target)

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
        conn = _open_tuned_conn(target)
        if _is_cloud_synced_path(target):
            try:
                cur_mode = str(conn.execute("PRAGMA journal_mode;").fetchone()[0]).lower()
                if cur_mode == "wal":
                    conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
                    conn.execute("PRAGMA journal_mode=DELETE;")
                elif cur_mode != "delete":
                    conn.execute("PRAGMA journal_mode=DELETE;")
            except Exception:
                pass
        else:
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
    if "exit_date" not in mst_cols:
        conn.execute("ALTER TABLE master_employees ADD COLUMN exit_date TEXT NOT NULL DEFAULT ''")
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
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS locked_months (
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            locked_by TEXT NOT NULL DEFAULT '',
            locked_at TEXT NOT NULL,
            note TEXT NOT NULL DEFAULT '',
            PRIMARY KEY (year, month)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS email_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            emp_id TEXT NOT NULL,
            emp_name TEXT NOT NULL DEFAULT '',
            email TEXT NOT NULL DEFAULT '',
            statuses TEXT NOT NULL DEFAULT '',
            subject TEXT NOT NULL DEFAULT '',
            send_mode TEXT NOT NULL DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Sent',
            sent_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_email_ym ON email_log (year, month, emp_id)"
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS app_users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            full_name TEXT NOT NULL DEFAULT '',
            role TEXT NOT NULL DEFAULT 'HR',
            password_hash TEXT NOT NULL,
            permissions TEXT NOT NULL DEFAULT '',
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    u_cols = {r[1] for r in conn.execute("PRAGMA table_info(app_users)").fetchall()}
    if "permissions" not in u_cols:
        conn.execute("ALTER TABLE app_users ADD COLUMN permissions TEXT NOT NULL DEFAULT ''")
    if conn.execute("SELECT 1 FROM app_users LIMIT 1").fetchone() is None:
        now_u = dt_mod.datetime.now().isoformat(timespec="seconds")
        conn.execute(
            """
            INSERT INTO app_users (username, full_name, role, password_hash, permissions, is_active, created_at, updated_at)
            VALUES ('test', 'Test User (Limited)', 'Viewer', '', 'deviations,comp_off', 1, ?, ?)
            """,
            (now_u, now_u),
        )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS admin_audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            logged_at TEXT NOT NULL,
            actor_username TEXT NOT NULL DEFAULT '',
            actor_role TEXT NOT NULL DEFAULT '',
            action TEXT NOT NULL,
            entity_type TEXT NOT NULL,
            target_record TEXT NOT NULL DEFAULT '',
            details TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_admin_log_dt ON admin_audit_log (logged_at DESC, action)"
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS app_releases (
            version TEXT PRIMARY KEY,
            exe_name TEXT NOT NULL,
            exe_blob BLOB NOT NULL,
            sha256 TEXT NOT NULL,
            file_size INTEGER NOT NULL,
            release_notes TEXT NOT NULL DEFAULT '',
            published_by TEXT NOT NULL DEFAULT '',
            published_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS final_attendance_snapshots (
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            file_name TEXT NOT NULL,
            file_blob BLOB NOT NULL,
            sha256 TEXT NOT NULL,
            file_size INTEGER NOT NULL,
            uploaded_by TEXT NOT NULL DEFAULT '',
            uploaded_at TEXT NOT NULL,
            note TEXT NOT NULL DEFAULT '',
            PRIMARY KEY (year, month)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS companies (
            code TEXT PRIMARY KEY,
            name TEXT NOT NULL DEFAULT '',
            created_by TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL
        )
        """
    )
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    for _c in ("IAM", "KIAM", "IESG"):
        conn.execute(
            "INSERT OR IGNORE INTO companies (code, name, created_by, created_at) VALUES (?, ?, 'system', ?)",
            (_c, _c, now_iso),
        )
    conn.execute("DELETE FROM companies WHERE code IN ('IHRD', 'ISDM', 'INOV') AND created_by = 'system'")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS skipped_generation_employees (
            emp_id TEXT PRIMARY KEY,
            raw_emp_id TEXT NOT NULL DEFAULT '',
            emp_name TEXT NOT NULL DEFAULT '',
            dept TEXT NOT NULL DEFAULT '',
            emp_type TEXT NOT NULL DEFAULT '',
            reason TEXT NOT NULL DEFAULT '',
            year INTEGER NOT NULL DEFAULT 0,
            month INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_master_details (
            emp_id TEXT PRIMARY KEY,
            raw_emp_id TEXT NOT NULL DEFAULT '',
            sr_no INTEGER NOT NULL DEFAULT 0,
            source_sheet TEXT NOT NULL DEFAULT '',
            company TEXT NOT NULL DEFAULT '',
            is_left INTEGER NOT NULL DEFAULT 0,
            commitment TEXT NOT NULL DEFAULT '',
            salary_type TEXT NOT NULL DEFAULT '',
            stipend_amount TEXT NOT NULL DEFAULT '',
            gmc_gpa TEXT NOT NULL DEFAULT '',
            scheme_other_status TEXT NOT NULL DEFAULT '',
            emp_name_aadhar TEXT NOT NULL DEFAULT '',
            father_husband_name TEXT NOT NULL DEFAULT '',
            gender TEXT NOT NULL DEFAULT '',
            dob TEXT NOT NULL DEFAULT '',
            marital_status TEXT NOT NULL DEFAULT '',
            doj TEXT NOT NULL DEFAULT '',
            date_of_exit TEXT NOT NULL DEFAULT '',
            location TEXT NOT NULL DEFAULT '',
            region TEXT NOT NULL DEFAULT '',
            department TEXT NOT NULL DEFAULT '',
            designation TEXT NOT NULL DEFAULT '',
            reporting_manager TEXT NOT NULL DEFAULT '',
            aadhar_no TEXT NOT NULL DEFAULT '',
            pan_no TEXT NOT NULL DEFAULT '',
            blood_group TEXT NOT NULL DEFAULT '',
            mobile_personal TEXT NOT NULL DEFAULT '',
            mobile_official TEXT NOT NULL DEFAULT '',
            email_personal TEXT NOT NULL DEFAULT '',
            email_official TEXT NOT NULL DEFAULT '',
            emergency_contact_name TEXT NOT NULL DEFAULT '',
            emergency_contact_relation TEXT NOT NULL DEFAULT '',
            emergency_contact_number TEXT NOT NULL DEFAULT '',
            family_details TEXT NOT NULL DEFAULT '',
            pf_applicable TEXT NOT NULL DEFAULT '',
            esic_applicable TEXT NOT NULL DEFAULT '',
            uan_no TEXT NOT NULL DEFAULT '',
            esic_no TEXT NOT NULL DEFAULT '',
            mlwf_lin_no TEXT NOT NULL DEFAULT '',
            highest_qualification TEXT NOT NULL DEFAULT '',
            educational_docs TEXT NOT NULL DEFAULT '',
            original_doc_submitted TEXT NOT NULL DEFAULT '',
            review_3m_date TEXT NOT NULL DEFAULT '',
            review_3m_conducted TEXT NOT NULL DEFAULT '',
            review_6m_date TEXT NOT NULL DEFAULT '',
            review_6m_conducted TEXT NOT NULL DEFAULT '',
            confirmation_date TEXT NOT NULL DEFAULT '',
            bank_name TEXT NOT NULL DEFAULT '',
            branch TEXT NOT NULL DEFAULT '',
            account_no TEXT NOT NULL DEFAULT '',
            ifsc_code TEXT NOT NULL DEFAULT '',
            new_bank_ac TEXT NOT NULL DEFAULT '',
            new_ifsc TEXT NOT NULL DEFAULT '',
            permanent_address TEXT NOT NULL DEFAULT '',
            present_address TEXT NOT NULL DEFAULT '',
            comm_address TEXT NOT NULL DEFAULT '',
            file_allocation TEXT NOT NULL DEFAULT '',
            old_emp_id TEXT NOT NULL DEFAULT '',
            validation_flags TEXT NOT NULL DEFAULT '',
            employee_category TEXT NOT NULL DEFAULT '',
            internship_end_date TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL DEFAULT '',
            updated_by TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_review_mail_actions (
            action_key TEXT PRIMARY KEY,
            mail_kind TEXT NOT NULL,
            status TEXT NOT NULL,
            hold_until TEXT NOT NULL DEFAULT '',
            item_count INTEGER NOT NULL DEFAULT 0,
            recipients TEXT NOT NULL DEFAULT '',
            actioned_by TEXT NOT NULL DEFAULT '',
            actioned_at TEXT NOT NULL,
            note TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_review_forms (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            review_type TEXT NOT NULL DEFAULT '',
            review_date TEXT NOT NULL DEFAULT '',
            file_name TEXT NOT NULL,
            file_ext TEXT NOT NULL DEFAULT '',
            file_size INTEGER NOT NULL DEFAULT 0,
            sha256 TEXT NOT NULL DEFAULT '',
            file_blob BLOB NOT NULL,
            remarks TEXT NOT NULL DEFAULT '',
            uploaded_by TEXT NOT NULL DEFAULT '',
            uploaded_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_employee_transfers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            raw_emp_id TEXT NOT NULL DEFAULT '',
            emp_name TEXT NOT NULL DEFAULT '',
            effective_date TEXT NOT NULL DEFAULT '',
            from_company TEXT NOT NULL DEFAULT '',
            to_company TEXT NOT NULL DEFAULT '',
            from_dept TEXT NOT NULL DEFAULT '',
            to_dept TEXT NOT NULL DEFAULT '',
            from_base_loc TEXT NOT NULL DEFAULT '',
            to_base_loc TEXT NOT NULL DEFAULT '',
            from_region TEXT NOT NULL DEFAULT '',
            to_region TEXT NOT NULL DEFAULT '',
            from_manager TEXT NOT NULL DEFAULT '',
            to_manager TEXT NOT NULL DEFAULT '',
            from_designation TEXT NOT NULL DEFAULT '',
            to_designation TEXT NOT NULL DEFAULT '',
            from_location_hr TEXT NOT NULL DEFAULT '',
            to_location_hr TEXT NOT NULL DEFAULT '',
            remarks TEXT NOT NULL DEFAULT '',
            transferred_by TEXT NOT NULL DEFAULT '',
            transferred_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_employee_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            doc_type TEXT NOT NULL DEFAULT '',
            doc_date TEXT NOT NULL DEFAULT '',
            file_name TEXT NOT NULL,
            file_ext TEXT NOT NULL DEFAULT '',
            file_size INTEGER NOT NULL DEFAULT 0,
            sha256 TEXT NOT NULL DEFAULT '',
            file_blob BLOB NOT NULL,
            remarks TEXT NOT NULL DEFAULT '',
            uploaded_by TEXT NOT NULL DEFAULT '',
            uploaded_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS hr_lookup_values (
            category TEXT NOT NULL,
            value TEXT NOT NULL,
            created_by TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            PRIMARY KEY (category, value)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS region_managers (
            region TEXT PRIMARY KEY,
            regional_manager TEXT NOT NULL DEFAULT '',
            updated_by TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS salary_loans (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL DEFAULT '',
            employee_name TEXT NOT NULL,
            company TEXT NOT NULL DEFAULT '',
            branch TEXT NOT NULL DEFAULT '',
            interest_type TEXT NOT NULL DEFAULT 'reducing',
            interest_rate REAL NOT NULL DEFAULT 12.0,
            principal REAL NOT NULL DEFAULT 0.0,
            tenure_months INTEGER NOT NULL DEFAULT 12,
            emi_amount REAL NOT NULL DEFAULT 0.0,
            start_date TEXT NOT NULL DEFAULT '',
            total_paid REAL NOT NULL DEFAULT 0.0,
            total_principal_paid REAL NOT NULL DEFAULT 0.0,
            total_interest_paid REAL NOT NULL DEFAULT 0.0,
            remaining_principal REAL NOT NULL DEFAULT 0.0,
            status TEXT NOT NULL DEFAULT 'Active',
            remarks TEXT NOT NULL DEFAULT '',
            created_by TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS salary_loan_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            loan_id INTEGER NOT NULL,
            month_number INTEGER NOT NULL,
            amount_paid REAL NOT NULL,
            date_received TEXT NOT NULL,
            interest_paid REAL NOT NULL DEFAULT 0.0,
            principal_paid REAL NOT NULL DEFAULT 0.0,
            remaining_principal REAL NOT NULL DEFAULT 0.0,
            remarks TEXT NOT NULL DEFAULT '',
            created_by TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            FOREIGN KEY(loan_id) REFERENCES salary_loans(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS salary_loan_emi_overrides (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            loan_id INTEGER NOT NULL,
            year_month TEXT NOT NULL,
            override_emi REAL NOT NULL,
            reason TEXT NOT NULL DEFAULT '',
            updated_by TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL,
            UNIQUE(loan_id, year_month),
            FOREIGN KEY(loan_id) REFERENCES salary_loans(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS app_locks (
            action_key TEXT PRIMARY KEY,
            locked_by TEXT NOT NULL,
            host_name TEXT NOT NULL DEFAULT '',
            locked_at TEXT NOT NULL,
            expires_at REAL NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS final_spp_entries (
            emp_id TEXT NOT NULL,
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            spp_entry TEXT NOT NULL DEFAULT '',
            updated_by TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL,
            PRIMARY KEY (emp_id, year, month)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS shift_master (
            shift_code TEXT PRIMARY KEY,
            shift_name TEXT NOT NULL DEFAULT '',
            std_in INTEGER NOT NULL DEFAULT 570,
            grace_upto INTEGER NOT NULL DEFAULT 585,
            std_out INTEGER NOT NULL DEFAULT 1080,
            full_day_mins INTEGER NOT NULL DEFAULT 510,
            early_going_mins INTEGER NOT NULL DEFAULT 360,
            half_day_mins INTEGER NOT NULL DEFAULT 210,
            wo_ph_full_day_mins INTEGER NOT NULL DEFAULT 420,
            is_night_shift INTEGER NOT NULL DEFAULT 0,
            no_late INTEGER NOT NULL DEFAULT 0,
            color_hex TEXT NOT NULL DEFAULT '',
            is_active INTEGER NOT NULL DEFAULT 1,
            updated_at TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS shift_roster (
            emp_id TEXT NOT NULL,
            roster_date TEXT NOT NULL,
            shift_code TEXT NOT NULL,
            remarks TEXT NOT NULL DEFAULT '',
            updated_by TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL DEFAULT '',
            PRIMARY KEY (emp_id, roster_date)
        )
        """
    )
    for idx_sql in (
        "CREATE INDEX IF NOT EXISTS idx_shift_roster_date ON shift_roster(roster_date, emp_id)",
        "CREATE INDEX IF NOT EXISTS idx_att_ym_comp ON attendance_records(year, month, company)",
        "CREATE INDEX IF NOT EXISTS idx_att_emp_ym ON attendance_records(emp_id, year, month)",
        "CREATE INDEX IF NOT EXISTS idx_mst_comp_left ON master_employees(company, is_left)",
        "CREATE INDEX IF NOT EXISTS idx_co_emp_status ON comp_off_register(emp_id, status)",
        "CREATE INDEX IF NOT EXISTS idx_dev_ym_status ON deviations(year, month, status)",
        "CREATE INDEX IF NOT EXISTS idx_hr_r3m ON hr_master_details(review_3m_date)",
        "CREATE INDEX IF NOT EXISTS idx_hr_r6m ON hr_master_details(review_6m_date)",
        "CREATE INDEX IF NOT EXISTS idx_hr_conf ON hr_master_details(confirmation_date)",
        "CREATE INDEX IF NOT EXISTS idx_hr_left ON hr_master_details(is_left)",
        "CREATE INDEX IF NOT EXISTS idx_hr_rev_forms_emp ON hr_review_forms(emp_id, review_type)",
        "CREATE INDEX IF NOT EXISTS idx_hr_transfers_emp ON hr_employee_transfers(emp_id, transferred_at)",
        "CREATE INDEX IF NOT EXISTS idx_hr_emp_docs_emp ON hr_employee_documents(emp_id, doc_type)",
        "CREATE INDEX IF NOT EXISTS idx_loan_emp_status ON salary_loans(emp_id, status)",
        "CREATE INDEX IF NOT EXISTS idx_loan_comp ON salary_loans(company)",
        "CREATE INDEX IF NOT EXISTS idx_loan_pay_lid ON salary_loan_payments(loan_id, month_number)",
        "CREATE INDEX IF NOT EXISTS idx_loan_ovr_lid_ym ON salary_loan_emi_overrides(loan_id, year_month)",
        "CREATE TABLE IF NOT EXISTS candidate_onboarding_submissions (\n"
        "    id INTEGER PRIMARY KEY AUTOINCREMENT,\n"
        "    token TEXT NOT NULL UNIQUE,\n"
        "    candidate_name TEXT NOT NULL DEFAULT '',\n"
        "    email TEXT NOT NULL DEFAULT '',\n"
        "    mobile TEXT NOT NULL DEFAULT '',\n"
        "    status TEXT NOT NULL DEFAULT 'Pending Link',\n"
        "    emp_id_assigned TEXT NOT NULL DEFAULT '',\n"
        "    payload_json TEXT NOT NULL DEFAULT '{}',\n"
        "    docs_json TEXT NOT NULL DEFAULT '[]',\n"
        "    created_by TEXT NOT NULL DEFAULT '',\n"
        "    created_at TEXT NOT NULL DEFAULT (datetime('now','localtime')),\n"
        "    submitted_at TEXT NOT NULL DEFAULT '',\n"
        "    reviewed_by TEXT NOT NULL DEFAULT '',\n"
        "    reviewed_at TEXT NOT NULL DEFAULT '',\n"
        "    remarks TEXT NOT NULL DEFAULT ''\n"
        ")",
        "CREATE INDEX IF NOT EXISTS idx_cand_onb_status ON candidate_onboarding_submissions(status)",
    ):
        conn.execute(idx_sql)
    # Safe column migrations for hr_master_details
    _hr_cols_now = {r[1] for r in conn.execute("PRAGMA table_info(hr_master_details)").fetchall()}
    for _col_n, _col_def in (
        ("employee_category", "TEXT NOT NULL DEFAULT ''"),
        ("internship_end_date", "TEXT NOT NULL DEFAULT ''"),
        ("stipend_amount", "TEXT NOT NULL DEFAULT ''"),
        ("form_date", "TEXT NOT NULL DEFAULT ''"),
        ("aadhar_address", "TEXT NOT NULL DEFAULT ''"),
        ("physical_disability", "TEXT NOT NULL DEFAULT ''"),
        ("education_details", "TEXT NOT NULL DEFAULT ''"),
        ("previous_employment", "TEXT NOT NULL DEFAULT ''"),
        ("training_details", "TEXT NOT NULL DEFAULT ''"),
        ("reference_details", "TEXT NOT NULL DEFAULT ''"),
        ("submitted_docs_checklist", "TEXT NOT NULL DEFAULT ''"),
    ):
        if _col_n not in _hr_cols_now:
            conn.execute(f"ALTER TABLE hr_master_details ADD COLUMN {_col_n} {_col_def}")
    conn.commit()
    _INITIALIZED_DBS.add(cache_key)
    try:
        migrate_scheme_to_employee_category(target)
    except Exception:
        pass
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


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    vals: set[str] = {str(x).strip() for x in (extra_defaults or []) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vals.add(str(v).strip())
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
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
    conn.row_factory = sqlite3.Row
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
    conn.row_factory = sqlite3.Row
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
    conn.row_factory = sqlite3.Row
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
    conn.row_factory = sqlite3.Row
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
    conn.row_factory = sqlite3.Row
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
        elif sf.startswith("Expiring"):
            ref_d = dt_mod.date.fromisoformat((ref_date or dt_mod.date.today().isoformat())[:10])
            soon_iso = (ref_d + dt_mod.timedelta(days=15)).isoformat()
            clauses.append("status = 'Active' AND expiry_date <= ?")
            params.append(soon_iso)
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
    conn.row_factory = sqlite3.Row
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
    """Return per-employee Comp-OFF totals: Total Allocated, Consumed, Pending (Active), Expired, Expiring Soon."""
    rows = list_comp_offs(
        status_filter="All", company_filter=company_filter, emp_id=emp_id,
        month=month, year=year, ref_date=ref_date, db_file=db_file,
    )
    ref_d = dt_mod.date.fromisoformat((ref_date or dt_mod.date.today().isoformat())[:10])
    soon_iso = (ref_d + dt_mod.timedelta(days=15)).isoformat()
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
                "expiring_soon": 0.0,
            },
        )
        entry["total_allocated"] = round(float(entry["total_allocated"]) + float(r["earn_qty"]), 2)
        entry["consumed"] = round(float(entry["consumed"]) + float(r["used_qty"]), 2)
        if r["status"] == "Active":
            entry["pending"] = round(float(entry["pending"]) + float(r["available_qty"]), 2)
            if str(r["expiry_date"]) <= soon_iso:
                entry["expiring_soon"] = round(float(entry["expiring_soon"]) + float(r["available_qty"]), 2)
        elif r["status"] == "Expired":
            entry["expired"] = round(float(entry["expired"]) + float(r["available_qty"]), 2)
    return sorted(
        by_emp.values(),
        key=lambda x: (str(x["company"]).upper(), str(x["emp_name"]).upper(), str(x["emp_id"])),
    )


def export_db_bundle(dest_zip: Path, config_file: Path | None = None, db_file: Path | None = None) -> Path:
    """Create a hot-backup .zip containing attendance.db and optional config.json."""
    src_db = db_file or db_path()
    dest = Path(dest_zip)
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp_db = dest.with_suffix(".tmp.db")
    if tmp_db.exists():
        tmp_db.unlink()
    conn = get_connection(src_db)
    dst_conn = sqlite3.connect(str(tmp_db), timeout=15.0)
    try:
        conn.backup(dst_conn)
    finally:
        dst_conn.close()
        conn.close()
    try:
        with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(tmp_db, arcname="attendance.db")
            cfg = config_file or (_local_app_dir() / "config.json")
            if cfg.exists():
                zf.write(cfg, arcname="config.json")
    finally:
        if tmp_db.exists():
            tmp_db.unlink()
    return dest


def import_db_bundle(src_zip: Path, config_file: Path | None = None, db_file: Path | None = None) -> list[str]:
    """Restore attendance.db (and optional config.json) from a backup .zip."""
    src = Path(src_zip)
    target_db = db_file or db_path()
    target_db.parent.mkdir(parents=True, exist_ok=True)
    restored: list[str] = []
    with zipfile.ZipFile(src, "r") as zf:
        names = set(zf.namelist())
        if "attendance.db" in names:
            tmp_db = target_db.with_suffix(".import.db")
            with zf.open("attendance.db") as fin, open(tmp_db, "wb") as fout:
                shutil.copyfileobj(fin, fout)
            src_conn = sqlite3.connect(str(tmp_db), timeout=15.0)
            dst_conn = sqlite3.connect(str(target_db), timeout=15.0)
            try:
                src_conn.backup(dst_conn)
            finally:
                dst_conn.close()
                src_conn.close()
            if tmp_db.exists():
                tmp_db.unlink()
            _INITIALIZED_DBS.clear()
            restored.append("attendance.db")
        if "config.json" in names:
            cfg = config_file or (_local_app_dir() / "config.json")
            cfg.parent.mkdir(parents=True, exist_ok=True)
            with zf.open("config.json") as fin, open(cfg, "wb") as fout:
                shutil.copyfileobj(fin, fout)
            restored.append("config.json")
    return restored


def is_month_locked(year: int, month: int, db_file: Path | None = None) -> dict[str, object] | None:
    """Return lock metadata dict if (year, month) is locked for payroll, else None."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute(
            "SELECT year, month, locked_by, locked_at, note FROM locked_months WHERE year = ? AND month = ?",
            (int(year), int(month)),
        ).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def lock_month(
    year: int, month: int, locked_by: str = "", note: str = "", db_file: Path | None = None
) -> None:
    """Lock (year, month) to prevent accidental attendance/CO overwrites."""
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO locked_months (year, month, locked_by, locked_at, note)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(year, month) DO UPDATE SET
                locked_by = excluded.locked_by,
                locked_at = excluded.locked_at,
                note = excluded.note
            """,
            (int(year), int(month), locked_by.strip() or os.environ.get("USERNAME", "HR"), now_iso, note.strip()),
        )
        conn.commit()
    finally:
        conn.close()


def unlock_month(year: int, month: int, db_file: Path | None = None) -> bool:
    """Unlock (year, month) and return True if a lock existed."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            "DELETE FROM locked_months WHERE year = ? AND month = ?",
            (int(year), int(month)),
        )
        conn.commit()
        return bool(cur.rowcount)
    finally:
        conn.close()


def list_locked_months(db_file: Path | None = None) -> list[dict[str, object]]:
    """Return all locked months newest-first."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT year, month, locked_by, locked_at, note FROM locked_months ORDER BY year DESC, month DESC"
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    vals: set[str] = {str(x).strip() for x in (extra_defaults or []) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vals.add(str(v).strip())
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()


def log_sent_email(
    year: int,
    month: int,
    emp_id: str,
    emp_name: str,
    email: str,
    statuses: str,
    subject: str,
    send_mode: str,
    status: str = "Sent",
    db_file: Path | None = None,
) -> int:
    """Record a sent HR notification email in email_log."""
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO email_log (year, month, emp_id, emp_name, email, statuses, subject, send_mode, status, sent_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (int(year), int(month), str(emp_id).strip(), emp_name.strip(), email.strip(),
             statuses.strip(), subject.strip(), send_mode.strip(), status.strip(), now_iso),
        )
        conn.commit()
        return int(cur.lastrowid or 0)
    finally:
        conn.close()


def list_sent_emails(
    year: int | None = None,
    month: int | None = None,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """List sent email audit log entries, optionally filtered by year/month."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        clauses: list[str] = []
        params: list[object] = []
        if year is not None:
            clauses.append("year = ?")
            params.append(int(year))
        if month is not None:
            clauses.append("month = ?")
            params.append(int(month))
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        rows = conn.execute(
            f"SELECT * FROM email_log {where} ORDER BY id DESC",
            params,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    vals: set[str] = {str(x).strip() for x in (extra_defaults or []) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vals.add(str(v).strip())
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()


def auto_close_matching_deviations(
    emp_id: str,
    att_dates: list[str],
    resolution_note: str = "",
    db_file: Path | None = None,
) -> int:
    """Mark Pending deviations for (emp_id, att_date) as Complete when resolved via CO/Leave."""
    eid = str(emp_id or "").strip()
    clean_dates = sorted({str(d).strip()[:10] for d in att_dates if str(d).strip()})
    if not eid or not clean_dates:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    placeholders = ", ".join(["?"] * len(clean_dates))
    conn = get_connection(db_file)
    try:
        if resolution_note.strip():
            cur = conn.execute(
                f"""
                UPDATE deviations
                   SET completion_status = 'Complete',
                       completed_at = ?,
                       note = CASE WHEN TRIM(note) = '' THEN ? ELSE note || ' | ' || ? END
                 WHERE emp_id = ? AND att_date IN ({placeholders}) AND completion_status = 'Pending'
                """,
                [now_iso, resolution_note.strip(), resolution_note.strip(), eid, *clean_dates],
            )
        else:
            cur = conn.execute(
                f"""
                UPDATE deviations
                   SET completion_status = 'Complete',
                       completed_at = ?
                 WHERE emp_id = ? AND att_date IN ({placeholders}) AND completion_status = 'Pending'
                """,
                [now_iso, eid, *clean_dates],
            )
        conn.commit()
        return int(cur.rowcount or 0)
    finally:
        conn.close()


ALL_APP_PERMISSIONS: list[tuple[str, str]] = [
    ("dashboard", "0. Dashboard"),
    ("generate", "1. Generate"),
    ("update", "2. Update Finalised"),
    ("rules", "3. Rules & Lists"),
    ("leave", "4. Leave / WFH"),
    ("employees", "5. Employee Master"),
    ("mail", "6. Send Mail"),
    ("deviations", "7. Deviations"),
    ("comp_off", "8. Comp-OFF Register"),
    ("final_att", "9. Final Attendance"),
    ("companies", "10. Companies"),
    ("salary_loan", "12. Salary Loan"),
    ("manage_users", "Manage App Users"),
]


def default_permissions_for_role(role: str) -> list[str]:
    """Return default permission keys for Admin, HR, or Viewer."""
    r = (role or "HR").strip()
    if r == "Admin":
        return [k for k, _ in ALL_APP_PERMISSIONS]
    if r == "Viewer":
        return ["deviations", "comp_off"]
    return [k for k, _ in ALL_APP_PERMISSIONS if k != "manage_users"]


def parse_permissions_str(perms_str: str, role: str = "HR") -> list[str]:
    """Parse stored comma-separated permissions, falling back to role defaults if empty."""
    valid = {k for k, _ in ALL_APP_PERMISSIONS}
    raw = [x.strip() for x in (perms_str or "").split(",") if x.strip() in valid]
    return raw if raw else default_permissions_for_role(role)


def _serialize_permissions(permissions: list[str] | str | None, role: str) -> str:
    valid = [k for k, _ in ALL_APP_PERMISSIONS]
    if permissions is None:
        chosen = default_permissions_for_role(role)
    elif isinstance(permissions, str):
        chosen = [x.strip() for x in permissions.split(",") if x.strip() in valid]
    else:
        chosen = [str(x).strip() for x in permissions if str(x).strip() in valid]
    ordered = [k for k in valid if k in set(chosen)]
    return ",".join(ordered)


_PBKDF2_ITERS = 600_000


def _hash_password(password: str, salt: str | None = None) -> str:
    """Return 'salt$rounds$pbkdf2_sha256_hex' for an app user password (empty if blank)."""
    if not password:
        return ""
    s = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), s.encode("utf-8"), _PBKDF2_ITERS).hex()
    return f"{s}${_PBKDF2_ITERS}${dk}"


def _verify_password(password: str, stored_hash: str) -> bool:
    """Verify a plaintext password against a stored salted PBKDF2 hash (supports legacy 100k and new 600k formats)."""
    if not stored_hash:
        return (password or "") == ""
    parts = stored_hash.split("$")
    if len(parts) == 3:
        salt, rounds_s, expected = parts
        try:
            rounds = int(rounds_s)
        except ValueError:
            return False
    elif len(parts) == 2:
        salt, expected = parts
        rounds = 100_000
    else:
        return False
    cand = hashlib.pbkdf2_hmac("sha256", (password or "").encode("utf-8"), salt.encode("utf-8"), rounds).hex()
    return hmac.compare_digest(cand, expected)


def has_app_users(db_file: Path | None = None) -> bool:
    """Return True if at least one user account exists in app_users."""
    conn = get_connection(db_file)
    try:
        row = conn.execute("SELECT 1 FROM app_users LIMIT 1").fetchone()
        return row is not None
    finally:
        conn.close()


def has_admin_user(db_file: Path | None = None) -> bool:
    """Return True if at least one Active Admin account exists."""
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT 1 FROM app_users WHERE role = 'Admin' AND is_active = 1 LIMIT 1"
        ).fetchone()
        return row is not None
    finally:
        conn.close()


def create_app_user(
    username: str,
    full_name: str,
    role: str,
    password: str,
    permissions: list[str] | str | None = None,
    is_active: bool = True,
    allow_empty_password: bool = False,
    db_file: Path | None = None,
) -> int:
    """Create a new application user account (Admin, HR, or Viewer)."""
    uname = (username or "").strip().lower()
    if not uname or len(uname) < 2:
        raise ValueError("Username must be at least 2 characters.")
    if not allow_empty_password and (not (password or "") or len(password) < 10):
        raise ValueError("Password must be at least 10 characters.")
    rl = (role or "HR").strip()
    if rl not in ("Admin", "HR", "Viewer"):
        rl = "HR"
    perm_s = _serialize_permissions(permissions, rl)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    pw_h = _hash_password(password or "")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO app_users (username, full_name, role, password_hash, permissions, is_active, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (uname, (full_name or "").strip(), rl, pw_h, perm_s, 1 if is_active else 0, now_iso, now_iso),
        )
        conn.commit()
        return int(cur.lastrowid or 0)
    except sqlite3.IntegrityError as exc:
        raise ValueError(f"Username '{uname}' already exists.") from exc
    finally:
        conn.close()


def list_app_users(db_file: Path | None = None) -> list[dict[str, object]]:
    """Return all application user accounts (without password hashes)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT id, username, full_name, role, permissions, is_active, created_at, updated_at FROM app_users ORDER BY username"
        ).fetchall()
        out: list[dict[str, object]] = []
        for r in rows:
            d = dict(r)
            d["permissions"] = ",".join(parse_permissions_str(str(d.get("permissions", "")), str(d.get("role", "HR"))))
            out.append(d)
        return out
    finally:
        conn.close()


def authenticate_app_user(
    username: str,
    password: str,
    db_file: Path | None = None,
) -> dict[str, object] | None:
    """Authenticate username/password; raises ValueError if account is deactivated, returns None if invalid."""
    uname = (username or "").strip().lower()
    if not uname:
        return None
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute(
            "SELECT id, username, full_name, role, password_hash, permissions, is_active FROM app_users WHERE username = ?",
            (uname,),
        ).fetchone()
        if not row or not _verify_password(password or "", str(row["password_hash"])):
            return None
        if int(row["is_active"]) == 0:
            raise ValueError(f"User '{uname}' is deactivated. Contact your Admin.")
        rl = str(row["role"])
        return {
            "id": int(row["id"]),
            "username": str(row["username"]),
            "full_name": str(row["full_name"]),
            "role": rl,
            "permissions": parse_permissions_str(str(row["permissions"] or ""), rl),
            "is_active": int(row["is_active"]),
        }
    finally:
        conn.close()


def update_app_user(
    username: str,
    full_name: str,
    role: str,
    permissions: list[str] | str | None = None,
    db_file: Path | None = None,
) -> bool:
    """Update an application user's full name, role, and allotted permissions."""
    uname = (username or "").strip().lower()
    if not uname:
        return False
    rl = (role or "HR").strip()
    if rl not in ("Admin", "HR", "Viewer"):
        rl = "HR"
    perm_s = _serialize_permissions(permissions, rl)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        if rl != "Admin":
            row = conn.execute(
                "SELECT role, is_active FROM app_users WHERE username = ?",
                (uname,),
            ).fetchone()
            if row and row[0] == "Admin" and int(row[1]) == 1:
                other_admins = conn.execute(
                    "SELECT COUNT(*) FROM app_users WHERE role = 'Admin' AND is_active = 1 AND username <> ?",
                    (uname,),
                ).fetchone()[0]
                if int(other_admins) == 0:
                    raise ValueError("Cannot demote the last remaining Active Admin account.")
        cur = conn.execute(
            "UPDATE app_users SET full_name = ?, role = ?, permissions = ?, updated_at = ? WHERE username = ?",
            ((full_name or "").strip(), rl, perm_s, now_iso, uname),
        )
        conn.commit()
        return bool(cur.rowcount)
    finally:
        conn.close()


def delete_app_user(username: str, db_file: Path | None = None) -> bool:
    """Delete an application user account (prevents deleting the last Active Admin)."""
    uname = (username or "").strip().lower()
    if not uname:
        return False
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT role, is_active FROM app_users WHERE username = ?",
            (uname,),
        ).fetchone()
        if row and row[0] == "Admin" and int(row[1]) == 1:
            other_admins = conn.execute(
                "SELECT COUNT(*) FROM app_users WHERE role = 'Admin' AND is_active = 1 AND username <> ?",
                (uname,),
            ).fetchone()[0]
            if int(other_admins) == 0:
                raise ValueError("Cannot delete the last remaining Active Admin account.")
        cur = conn.execute("DELETE FROM app_users WHERE username = ?", (uname,))
        conn.commit()
        return bool(cur.rowcount)
    finally:
        conn.close()


def set_app_user_active(
    username: str,
    is_active: bool,
    db_file: Path | None = None,
) -> bool:
    """Activate or deactivate an application user account (prevents deactivating the last active Admin)."""
    uname = (username or "").strip().lower()
    if not uname:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        if not is_active:
            row = conn.execute(
                "SELECT role, is_active FROM app_users WHERE username = ?",
                (uname,),
            ).fetchone()
            if row and row[0] == "Admin" and int(row[1]) == 1:
                other_admins = conn.execute(
                    "SELECT COUNT(*) FROM app_users WHERE role = 'Admin' AND is_active = 1 AND username <> ?",
                    (uname,),
                ).fetchone()[0]
                if int(other_admins) == 0:
                    raise ValueError("Cannot deactivate the last remaining Active Admin account.")
        cur = conn.execute(
            "UPDATE app_users SET is_active = ?, updated_at = ? WHERE username = ?",
            (1 if is_active else 0, now_iso, uname),
        )
        conn.commit()
        return bool(cur.rowcount)
    finally:
        conn.close()


def reset_app_user_password(
    username: str,
    new_password: str,
    db_file: Path | None = None,
) -> bool:
    """Reset an application user's password."""
    uname = (username or "").strip().lower()
    if not (new_password or "") or len(new_password) < 10:
        raise ValueError("New password must be at least 10 characters.")
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    pw_h = _hash_password(new_password)
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            "UPDATE app_users SET password_hash = ?, updated_at = ? WHERE LOWER(TRIM(username)) = ?",
            (pw_h, now_iso, uname),
        )
        conn.commit()
        return bool(cur.rowcount)
    finally:
        conn.close()


def log_admin_action(
    actor_username: str,
    actor_role: str,
    action: str,
    entity_type: str,
    target_record: str = "",
    details: str = "",
    db_file: Path | None = None,
) -> int:
    """Record an administrative create/update/delete/status change with timestamp."""
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO admin_audit_log (
                logged_at, actor_username, actor_role, action, entity_type, target_record, details
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                now_iso,
                (actor_username or os.environ.get("USERNAME", "Admin")).strip(),
                (actor_role or "Admin").strip(),
                (action or "UPDATED").strip().upper(),
                (entity_type or "").strip(),
                (target_record or "").strip(),
                (details or "").strip(),
            ),
        )
        conn.commit()
        return int(cur.lastrowid or 0)
    finally:
        conn.close()


def list_admin_audit_logs(
    action_filter: str = "ALL",
    limit: int = 1000,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Return admin audit log entries newest-first, optionally filtered by action."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        af = (action_filter or "ALL").strip().upper()
        if af != "ALL":
            rows = conn.execute(
                "SELECT * FROM admin_audit_log WHERE action = ? ORDER BY id DESC LIMIT ?",
                (af, int(limit)),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM admin_audit_log ORDER BY id DESC LIMIT ?",
                (int(limit),),
            ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    vals: set[str] = {str(x).strip() for x in (extra_defaults or []) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vals.add(str(v).strip())
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()


def version_tuple(ver_str: str) -> tuple[int, ...]:
    """Parse '3.1' or 'v3.1.0' into a comparable tuple of ints."""
    parts = re.findall(r"\d+", str(ver_str or ""))
    return tuple(int(p) for p in parts) if parts else (0,)


def publish_app_release_to_db(
    version: str,
    exe_path: Path,
    release_notes: str = "",
    published_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store a built .exe binary inside app_releases in attendance.db for automatic distribution."""
    ver = str(version or "").strip().lstrip("vV")
    if not ver or version_tuple(ver) == (0,):
        raise ValueError("Enter a valid numeric version (e.g. 3.2).")
    src = Path(exe_path)
    if not src.exists() or not src.is_file():
        raise ValueError(f"Executable not found: {exe_path}")
    blob = src.read_bytes()
    sha = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    pub_by = (published_by or os.environ.get("USERNAME", "Admin")).strip()

    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO app_releases (version, exe_name, exe_blob, sha256, file_size, release_notes, published_by, published_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(version) DO UPDATE SET
                exe_name = excluded.exe_name,
                exe_blob = excluded.exe_blob,
                sha256 = excluded.sha256,
                file_size = excluded.file_size,
                release_notes = excluded.release_notes,
                published_by = excluded.published_by,
                published_at = excluded.published_at
            """,
            (ver, src.name, sqlite3.Binary(blob), sha, len(blob), release_notes.strip(), pub_by, now_iso),
        )
        # Keep ONLY the latest release BLOB so Nextcloud DB stays small & fast to sync
        conn.execute("DELETE FROM app_releases WHERE version <> ?", (ver,))
        conn.commit()
        return {
            "version": ver,
            "exe_name": src.name,
            "sha256": sha,
            "file_size": len(blob),
            "published_at": now_iso,
        }
    finally:
        conn.close()


def get_latest_app_release_meta(db_file: Path | None = None) -> dict[str, object] | None:
    """Return metadata (without BLOB) for the highest version stored in app_releases."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT version, exe_name, sha256, file_size, release_notes, published_by, published_at FROM app_releases"
        ).fetchall()
        if not rows:
            return None
        best = max((dict(r) for r in rows), key=lambda x: version_tuple(str(x["version"])))
        return best
    finally:
        conn.close()


def extract_app_release_exe(version: str, dest_path: Path, db_file: Path | None = None) -> Path:
    """Extract the .exe binary for `version` from app_releases and verify its SHA-256."""
    ver = str(version or "").strip().lstrip("vV")
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT exe_blob, sha256 FROM app_releases WHERE version = ?",
            (ver,),
        ).fetchone()
        if not row:
            raise ValueError(f"Release v{ver} not found in database.")
        blob = bytes(row[0])
        expected_sha = str(row[1])
        actual_sha = hashlib.sha256(blob).hexdigest()
        if actual_sha != expected_sha:
            raise ValueError("Database release checksum mismatch (corrupted update).")
        out_p = Path(dest_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(blob)
        return out_p
    finally:
        conn.close()


def save_final_attendance_snapshot(
    year: int,
    month: int,
    file_path: Path,
    uploaded_by: str = "",
    note: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an uploaded/finalised Excel workbook for (year, month) in final_attendance_snapshots."""
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise ValueError(f"Final attendance file not found: {file_path}")
    blob = src.read_bytes()
    sha = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    up_by = (uploaded_by or os.environ.get("USERNAME", "Admin")).strip()
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO final_attendance_snapshots (
                year, month, file_name, file_blob, sha256, file_size, uploaded_by, uploaded_at, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(year, month) DO UPDATE SET
                file_name = excluded.file_name,
                file_blob = excluded.file_blob,
                sha256 = excluded.sha256,
                file_size = excluded.file_size,
                uploaded_by = excluded.uploaded_by,
                uploaded_at = excluded.uploaded_at,
                note = excluded.note
            """,
            (int(year), int(month), src.name, sqlite3.Binary(blob), sha, len(blob), up_by, now_iso, note.strip()),
        )
        conn.commit()
        return {"year": int(year), "month": int(month), "file_name": src.name, "file_size": len(blob), "uploaded_at": now_iso}
    finally:
        conn.close()


def get_final_attendance_snapshot_meta(
    year: int,
    month: int,
    db_file: Path | None = None,
) -> dict[str, object] | None:
    """Return metadata (without BLOB) for the stored Final Attendance workbook of (year, month)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute(
            """
            SELECT year, month, file_name, sha256, file_size, uploaded_by, uploaded_at, note
              FROM final_attendance_snapshots
             WHERE year = ? AND month = ?
            """,
            (int(year), int(month)),
        ).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def extract_final_attendance_snapshot(
    year: int,
    month: int,
    dest_path: Path,
    db_file: Path | None = None,
) -> Path:
    """Extract the stored Final Attendance workbook for (year, month) to dest_path."""
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT file_blob, sha256 FROM final_attendance_snapshots WHERE year = ? AND month = ?",
            (int(year), int(month)),
        ).fetchone()
        if not row:
            raise ValueError(f"No uploaded Final Attendance snapshot stored for {month:02d}/{year}.")
        blob = bytes(row[0])
        if hashlib.sha256(blob).hexdigest() != str(row[1]):
            raise ValueError("Final Attendance snapshot checksum mismatch.")
        out_p = Path(dest_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(blob)
        return out_p
    finally:
        conn.close()


def upsert_final_spp_entries(
    entries: dict[str, str],
    year: int,
    month: int,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Save text-format Final SPP Entry values (e.g. '-1+0.5') keyed by emp_id for (year, month)."""
    if not entries:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    yr, mo = int(year), int(month)
    payload = []
    for raw_eid, val in entries.items():
        eid = str(raw_eid or "").strip().upper()
        if not eid:
            continue
        payload.append((eid, yr, mo, str(val or "").strip(), (updated_by or "").strip(), now_iso))
    if not payload:
        return 0
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO final_spp_entries (emp_id, year, month, spp_entry, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id, year, month) DO UPDATE SET
                spp_entry = excluded.spp_entry,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
            """,
            payload,
        )
        conn.commit()
        return len(payload)
    finally:
        conn.close()


def get_final_spp_entries(
    year: int,
    month: int,
    db_file: Path | None = None,
) -> dict[str, str]:
    """Return {emp_id: spp_entry_text} for (year, month), keyed by raw upper and stripped-zero ID."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            "SELECT emp_id, spp_entry FROM final_spp_entries WHERE year = ? AND month = ?",
            (int(year), int(month)),
        ).fetchall()
        out: dict[str, str] = {}
        for eid_r, val_r in rows:
            k = str(eid_r or "").strip().upper()
            v = str(val_r or "").strip()
            if not k:
                continue
            out[k] = v
            nk = k.lstrip("0") or "0"
            if nk != k:
                out.setdefault(nk, v)
        return out
    finally:
        conn.close()


def query_final_attendance_summary(
    year: int,
    month: int,
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Aggregate attendance_records in DB per employee for (year, month) for the Final Attendance tab."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        master_map: dict[str, dict[str, str]] = {}
        for m in conn.execute(
            "SELECT emp_id, mis_name, essl_name, dept, company, emp_type, region, scheme FROM master_employees"
        ).fetchall():
            mid = str(m["emp_id"] or "").strip()
            if not mid:
                continue
            master_map[mid] = {
                "name": str(m["mis_name"] or m["essl_name"] or "").strip(),
                "department": str(m["dept"] or "").strip(),
                "company": str(m["company"] or "").strip().upper(),
                "type": str(m["emp_type"] or "").strip(),
                "scheme": str(m["scheme"] or "").strip(),
            }

        rows = conn.execute(
            """
            SELECT emp_id, raw_emp_id, emp_name, dept, company, scheme, day, status, comment, updated_at
              FROM attendance_records
             WHERE year = ? AND month = ?
             ORDER BY UPPER(emp_name), day
            """,
            (int(year), int(month)),
        ).fetchall()

        comp_f = (company or "ALL").strip().upper()
        by_emp: dict[str, dict[str, object]] = {}
        codes = ("P", "LM", "EG", "HD", "A", "L", "WFH", "CO", "COHD", "WO", "PH", "LWP", "OT")
        for r in rows:
            eid = str(r["emp_id"]).strip()
            m_info = master_map.get(eid, {})
            resolved_comp = (m_info.get("company") or str(r["company"] or "")).strip().upper()
            if comp_f != "ALL" and resolved_comp != comp_f:
                continue
            resolved_name = m_info.get("name") or str(r["emp_name"] or "").strip()
            resolved_dept = m_info.get("department") or str(r["dept"] or "").strip()
            resolved_type = m_info.get("type") or ""
            resolved_scheme = m_info.get("scheme") or str(r["scheme"] or "").strip()

            entry = by_emp.setdefault(
                eid,
                {
                    "emp_id": str(r["raw_emp_id"] or eid),
                    "norm_id": eid,
                    "name": resolved_name,
                    "dept": resolved_dept,
                    "department": resolved_dept,
                    "company": resolved_comp,
                    "type": resolved_type,
                    "scheme": resolved_scheme,
                    "updated_at": str(r["updated_at"]),
                    "days": {},
                    "comments": {},
                    **{c: 0 for c in codes},
                    "payable": 0.0,
                    "payable_days": 0.0,
                },
            )
            st = str(r["status"] or "").strip().upper()
            cmt_s = str(r["comment"] or "").strip()
            try:
                day_num = int(r["day"])
                if 1 <= day_num <= 31:
                    entry["days"][day_num] = st
                    if cmt_s:
                        entry["comments"][day_num] = cmt_s
            except Exception:
                pass
            if st in codes:
                entry[st] = int(entry[st]) + 1
            if st in ("P", "LM", "EG", "WFH", "CO", "WO", "PH", "PW", "HW"):
                entry["payable"] = round(float(entry["payable"]) + 1.0, 2)
                entry["payable_days"] = entry["payable"]
            elif st in ("HD", "COHD", "QD"):
                entry["payable"] = round(float(entry["payable"]) + 0.5, 2)
                entry["payable_days"] = entry["payable"]
            elif st == "L":
                entry["payable"] = round(float(entry["payable"]) + 1.0, 2)
                entry["payable_days"] = entry["payable"]
            if str(r["updated_at"]) > str(entry["updated_at"]):
                entry["updated_at"] = str(r["updated_at"])
        spp_map = get_final_spp_entries(int(year), int(month), db_file=db_file)
        for entry in by_emp.values():
            raw_u = str(entry.get("emp_id") or "").strip().upper()
            norm_u = str(entry.get("norm_id") or "").strip().upper()
            entry["spp_entry"] = spp_map.get(raw_u) or spp_map.get(raw_u.lstrip("0") or "0") or spp_map.get(norm_u) or ""
        out = list(by_emp.values())
        out.sort(key=lambda x: (str(x.get("company", "")), str(x.get("name", "")).upper()))
        return out
    finally:
        conn.close()


def update_attendance_comment(
    emp_id: str,
    year: int,
    month: int,
    day: int,
    comment: str,
    emp_name: str = "",
    dept: str = "",
    company: str = "",
    db_file: Path | None = None,
) -> bool:
    """Update (or insert if blank day) the daily comment in attendance_records."""
    raw = str(emp_id or "").strip()
    if not raw:
        return False
    nid = raw.upper().lstrip("0") or "0"
    now_s = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cmt_val = str(comment or "").strip()
    conn = get_connection(db_file)
    try:
        cur = conn.execute(
            """
            UPDATE attendance_records
               SET comment = ?, updated_at = ?
             WHERE (emp_id = ? OR emp_id = ? OR raw_emp_id = ?)
               AND year = ? AND month = ? AND day = ?
            """,
            (cmt_val, now_s, nid, raw, raw, int(year), int(month), int(day)),
        )
        if cur.rowcount == 0:
            att_dt = f"{int(year):04d}-{int(month):02d}-{int(day):02d}"
            conn.execute(
                """
                INSERT INTO attendance_records (
                    emp_id, raw_emp_id, emp_name, dept, company, region, scheme,
                    year, month, day, att_date, status, comment, updated_at
                ) VALUES (?, ?, ?, ?, ?, '', '', ?, ?, ?, ?, '', ?, ?)
                """,
                (nid, raw, emp_name, dept, company, int(year), int(month), int(day), att_dt, cmt_val, now_s),
            )
        conn.commit()
        return True
    finally:
        conn.close()


BUILTIN_COMPANIES: tuple[str, ...] = ("IAM", "KIAM", "IESG")


def list_companies(db_file: Path | None = None) -> list[dict[str, str]]:
    """Return all configured companies (built-in + custom) from DB."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT code, name, created_by, created_at FROM companies ORDER BY code"
        ).fetchall()
        order_idx = {c: i for i, c in enumerate(BUILTIN_COMPANIES)}
        res = [
            {
                "code": str(r["code"] or "").strip().upper(),
                "name": str(r["name"] or r["code"] or "").strip(),
                "created_by": str(r["created_by"] or ""),
                "created_at": str(r["created_at"] or ""),
            }
            for r in rows
            if str(r["code"] or "").strip()
        ]
        res.sort(key=lambda x: (0 if x["code"] in order_idx else 1, order_idx.get(x["code"], 999), x["code"]))
        return res
    finally:
        conn.close()


def get_company_codes(
    include_all: bool = False,
    include_none: bool = False,
    db_file: Path | None = None,
) -> list[str]:
    """Return list of company codes for dropdowns."""
    codes = [c["code"] for c in list_companies(db_file=db_file)]
    if include_all:
        codes = ["ALL"] + codes
    if include_none and "NONE" not in codes:
        codes.append("NONE")
    return codes


def create_company(
    code: str,
    name: str = "",
    created_by: str = "",
    db_file: Path | None = None,
) -> dict[str, str]:
    """Create or update a company in DB."""
    c_code = (code or "").strip().upper()
    if not c_code or c_code in ("ALL", "NONE"):
        raise ValueError("Company code must be non-empty and cannot be 'ALL' or 'NONE'.")
    if not all(ch.isalnum() or ch in ("_", "-", " ") for ch in c_code):
        raise ValueError("Company code may only contain letters, numbers, spaces, '-' or '_'.")
    c_name = (name or c_code).strip()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO companies (code, name, created_by, created_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(code) DO UPDATE SET name=excluded.name
            """,
            (c_code, c_name, (created_by or "").strip(), now_iso),
        )
        conn.commit()
    finally:
        conn.close()
    return {"code": c_code, "name": c_name, "created_by": (created_by or "").strip(), "created_at": now_iso}


def delete_company(code: str, db_file: Path | None = None) -> bool:
    """Delete a custom company from DB (built-in companies cannot be deleted)."""
    c_code = (code or "").strip().upper()
    if c_code in BUILTIN_COMPANIES:
        raise ValueError(f"Built-in company '{c_code}' cannot be deleted.")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM companies WHERE code = ?", (c_code,))
        conn.commit()
        return cur.rowcount > 0
    finally:
        conn.close()


def assign_company_in_master_db(
    emp_ids: list[str],
    company_code: str,
    db_file: Path | None = None,
) -> int:
    """Assign a company code to the given normalized employee IDs in master_employees (and fill missing attendance_records)."""
    c_code = (company_code or "").strip().upper()
    if not c_code:
        raise ValueError("Company code cannot be empty.")
    ids = [str(e).strip() for e in (emp_ids or []) if str(e).strip()]
    if not ids:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        placeholders = ",".join("?" for _ in ids)
        cur = conn.execute(
            f"UPDATE master_employees SET company = ?, updated_at = ? WHERE emp_id IN ({placeholders})",
            [c_code, now_iso, *ids],
        )
        conn.execute(
            f"""
            UPDATE attendance_records
               SET company = ?, updated_at = ?
             WHERE emp_id IN ({placeholders})
               AND (company IS NULL OR TRIM(company) = '' OR UPPER(TRIM(company)) = 'NONE')
            """,
            [c_code, now_iso, *ids],
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def save_skipped_generation_employees(
    rows: list[tuple[str, str, str, str, str, str, int, int]],
    db_file: Path | None = None,
) -> int:
    """Persist employees skipped during attendance generation (excluding LEFT) for Tab 10 assignment."""
    if not rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    payload = [
        (str(r[0]).strip(), str(r[1]).strip(), str(r[2]).strip(), str(r[3]).strip(),
         str(r[4]).strip(), str(r[5]).strip(), int(r[6]), int(r[7]), now_iso)
        for r in rows if str(r[0]).strip()
    ]
    if not payload:
        return 0
    conn = get_connection(db_file)
    try:
        conn.executemany(
            """
            INSERT INTO skipped_generation_employees
                (emp_id, raw_emp_id, emp_name, dept, emp_type, reason, year, month, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id) DO UPDATE SET
                raw_emp_id=excluded.raw_emp_id,
                emp_name=excluded.emp_name,
                dept=excluded.dept,
                emp_type=excluded.emp_type,
                reason=excluded.reason,
                year=excluded.year,
                month=excluded.month,
                updated_at=excluded.updated_at
            """,
            payload,
        )
        conn.commit()
        return len(payload)
    finally:
        conn.close()


def get_db_left_ids(db_file: Path | None = None) -> set[str]:
    """Return normalized emp_ids marked is_left=1 in master_employees."""
    conn = get_connection(db_file)
    try:
        return {
            str(r[0] or "").strip()
            for r in conn.execute("SELECT emp_id FROM master_employees WHERE is_left = 1").fetchall()
            if str(r[0] or "").strip()
        }
    finally:
        conn.close()


def list_skipped_generation_employees(db_file: Path | None = None) -> list[dict[str, object]]:
    """Return skipped generation employees + unassigned Not_in_Master attendance_records ordered by name."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        left_ids = {
            str(r[0] or "").strip()
            for r in conn.execute("SELECT emp_id FROM master_employees WHERE is_left = 1").fetchall()
            if str(r[0] or "").strip()
        }
        rows = conn.execute(
            """
            SELECT emp_id, raw_emp_id, emp_name, dept, emp_type, reason, year, month, updated_at
              FROM skipped_generation_employees
             ORDER BY UPPER(emp_name), emp_id
            """
        ).fetchall()
        by_id: dict[str, dict[str, object]] = {
            str(r["emp_id"]).strip(): dict(r)
            for r in rows
            if str(r["emp_id"]).strip() and str(r["emp_id"]).strip() not in left_ids
        }
        att_rows = conn.execute(
            """
            SELECT emp_id, MAX(raw_emp_id) AS raw_emp_id, MAX(emp_name) AS emp_name,
                   MAX(dept) AS dept, MAX(year) AS year, MAX(month) AS month, MAX(updated_at) AS updated_at
              FROM attendance_records
             WHERE TRIM(COALESCE(company, '')) = ''
                OR UPPER(TRIM(COALESCE(company, ''))) = 'NONE'
                OR LOWER(TRIM(COALESCE(dept, ''))) = 'not in master'
             GROUP BY emp_id
             ORDER BY UPPER(MAX(emp_name)), emp_id
            """
        ).fetchall()
        for ar in att_rows:
            eid = str(ar["emp_id"] or "").strip()
            if not eid or eid in by_id or eid in left_ids:
                continue
            by_id[eid] = {
                "emp_id": eid,
                "raw_emp_id": str(ar["raw_emp_id"] or eid).strip(),
                "emp_name": str(ar["emp_name"] or "").strip(),
                "dept": str(ar["dept"] or "Not in master").strip(),
                "emp_type": "ESSL",
                "reason": "Not in master (Register DB)",
                "year": int(ar["year"] or 0),
                "month": int(ar["month"] or 0),
                "updated_at": str(ar["updated_at"] or ""),
            }
        out = list(by_id.values())
        out.sort(key=lambda x: (str(x.get("emp_name") or "").upper(), str(x.get("emp_id") or "")))
        return out
    finally:
        conn.close()


def remove_skipped_generation_employees(emp_ids: list[str], db_file: Path | None = None) -> int:
    """Remove resolved employees from skipped_generation_employees."""
    ids = [str(e).strip() for e in (emp_ids or []) if str(e).strip()]
    if not ids:
        return 0
    conn = get_connection(db_file)
    try:
        placeholders = ",".join("?" for _ in ids)
        cur = conn.execute(
            f"DELETE FROM skipped_generation_employees WHERE emp_id IN ({placeholders})",
            ids,
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def mark_employee_left_db(
    emp_id: str,
    exit_date: str = "",
    db_file: Path | None = None,
) -> int:
    """Mark an employee as LEFT (is_left=1) with exit_date in master_employees and remove from skipped_generation_employees."""
    eid = str(emp_id or "").strip()
    if not eid:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    ex = (exit_date or "").strip()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            "UPDATE master_employees SET is_left = 1, exit_date = ?, updated_at = ? WHERE emp_id = ?",
            (ex, now_iso, eid),
        )
        conn.execute(
            "UPDATE hr_master_details SET is_left = 1, date_of_exit = CASE WHEN ? != '' THEN ? ELSE date_of_exit END, updated_at = ? WHERE emp_id = ?",
            (ex, ex, now_iso, eid),
        )
        conn.execute("DELETE FROM skipped_generation_employees WHERE emp_id = ?", (eid,))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def mark_employee_active_db(
    emp_id: str,
    db_file: Path | None = None,
) -> int:
    """Mark an employee as Active (is_left=0, clear exit_date) in master_employees and hr_master_details."""
    eid = str(emp_id or "").strip()
    if not eid:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            "UPDATE master_employees SET is_left = 0, exit_date = '', updated_at = ? WHERE emp_id = ?",
            (now_iso, eid),
        )
        conn.execute(
            "UPDATE hr_master_details SET is_left = 0, date_of_exit = '', updated_at = ? WHERE emp_id = ?",
            (now_iso, eid),
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


_HR_DETAIL_COLS = (
    "emp_id", "raw_emp_id", "sr_no", "source_sheet", "company", "is_left",
    "commitment", "salary_type", "gmc_gpa", "scheme_other_status",
    "emp_name_aadhar", "father_husband_name", "gender", "dob", "marital_status",
    "doj", "date_of_exit", "location", "region", "department", "designation",
    "reporting_manager", "aadhar_no", "pan_no", "blood_group",
    "mobile_personal", "mobile_official", "email_personal", "email_official",
    "emergency_contact_name", "emergency_contact_relation", "emergency_contact_number",
    "family_details", "pf_applicable", "esic_applicable", "uan_no", "esic_no",
    "mlwf_lin_no", "highest_qualification", "educational_docs", "original_doc_submitted",
    "review_3m_date", "review_3m_conducted", "review_6m_date", "review_6m_conducted",
    "confirmation_date", "bank_name", "branch", "account_no", "ifsc_code",
    "new_bank_ac", "new_ifsc", "permanent_address", "present_address", "comm_address",
    "file_allocation", "old_emp_id", "validation_flags",
    "employee_category", "internship_end_date", "stipend_amount",
    "form_date", "aadhar_address", "physical_disability", "education_details",
    "previous_employment", "training_details", "reference_details", "submitted_docs_checklist",
    "updated_at", "updated_by",
)


def backup_database_snapshot(reason: str = "manual", db_file: Path | None = None, keep: int = 15) -> Path | None:
    """Create a timestamped SQLite .backup() snapshot in <db_dir>/backups."""
    src = Path(db_file) if db_file is not None else db_path()
    if not src.exists():
        return None
    bdir = src.parent / "backups"
    bdir.mkdir(parents=True, exist_ok=True)
    safe_reason = re.sub(r"[^A-Za-z0-9_-]+", "_", (reason or "backup").strip()) or "backup"
    ts = dt_mod.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = bdir / f"attendance_{safe_reason}_{ts}.db"
    src_conn = sqlite3.connect(str(src), timeout=15.0)
    dst_conn = sqlite3.connect(str(dst), timeout=15.0)
    try:
        src_conn.backup(dst_conn)
    finally:
        dst_conn.close()
        src_conn.close()
    try:
        snaps = sorted(bdir.glob("attendance_*.db"), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in snaps[keep:]:
            old.unlink(missing_ok=True)
    except Exception:
        pass
    return dst


def mask_pii_value(val: str, kind: str = "generic", allow_unmasked: bool = False) -> str:
    """Mask sensitive PII (Aadhar, PAN, Bank A/C) for non-Admin/restricted roles."""
    s = str(val or "").strip()
    if not s or allow_unmasked:
        return s
    if kind == "aadhar":
        digits = re.sub(r"\D+", "", s)
        return f"XXXX-XXXX-{digits[-4:]}" if len(digits) >= 4 else "XXXX"
    if kind == "pan":
        return f"XXXXXX{s[-4:]}" if len(s) >= 4 else "XXXX"
    if kind == "account":
        return f"{'X' * max(4, len(s) - 4)}{s[-4:]}" if len(s) >= 4 else "XXXX"
    return s


def upsert_hr_master_details(
    records: list[dict],
    updated_by: str = "",
    db_file: Path | None = None,
) -> dict[str, int]:
    """Upsert full HR Master records into hr_master_details while preserving existing master_employees columns."""
    if not records:
        return {"inserted": 0, "updated": 0}
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        existing_ids = {
            r[0] for r in conn.execute("SELECT emp_id FROM hr_master_details").fetchall()
        }
        placeholders = ", ".join(["?"] * len(_HR_DETAIL_COLS))
        cols_sql = ", ".join(_HR_DETAIL_COLS)
        update_assigns = ", ".join(
            f"{c} = excluded.{c}" for c in _HR_DETAIL_COLS if c != "emp_id"
        )
        sql = (
            f"INSERT INTO hr_master_details ({cols_sql}) VALUES ({placeholders}) "
            f"ON CONFLICT(emp_id) DO UPDATE SET {update_assigns}"
        )
        params: list[tuple] = []
        ins, upd = 0, 0
        for rec in records:
            eid = str(rec.get("emp_id", "")).strip()
            if not eid:
                continue
            if eid in existing_ids:
                upd += 1
            else:
                ins += 1
                existing_ids.add(eid)
            row_vals = []
            for c in _HR_DETAIL_COLS:
                if c == "sr_no":
                    try:
                        row_vals.append(int(rec.get(c) or 0))
                    except (TypeError, ValueError):
                        row_vals.append(0)
                elif c == "is_left":
                    row_vals.append(1 if rec.get(c) else 0)
                elif c == "updated_at":
                    row_vals.append(str(rec.get(c) or now_iso))
                elif c == "updated_by":
                    row_vals.append(str(rec.get(c) or updated_by or ""))
                else:
                    row_vals.append(str(rec.get(c, "") or "").strip())
            params.append(tuple(row_vals))
        if params:
            conn.executemany(sql, params)
            conn.commit()
        return {"inserted": ins, "updated": upd}
    finally:
        conn.close()


def list_hr_master_details(
    search: str = "",
    company: str = "ALL",
    include_left: bool = True,
    db_file: Path | None = None,
) -> list[dict]:
    """Query hr_master_details with optional search/company/left filtering."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if not include_left:
            wheres.append("is_left = 0")
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(company) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(emp_id) LIKE ? OR LOWER(emp_name_aadhar) LIKE ? OR LOWER(department) LIKE ? "
                "OR LOWER(designation) LIKE ? OR LOWER(reporting_manager) LIKE ? OR LOWER(location) LIKE ?)"
            )
            args.extend([like, like, like, like, like, like])
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"SELECT * FROM hr_master_details {where_sql} ORDER BY is_left ASC, company ASC, sr_no ASC, emp_id ASC",
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    vals: set[str] = {str(x).strip() for x in (extra_defaults or []) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vals.add(str(v).strip())
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()


def get_hr_master_detail(emp_id: str, db_file: Path | None = None) -> dict | None:
    """Return a single employee's hr_master_details row."""
    eid = str(emp_id or "").strip()
    if not eid:
        return None
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_master_details WHERE emp_id = ?", (eid,)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def update_hr_review_status(
    emp_id: str,
    field_name: str,
    value: str,
    updated_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Update review_3m_conducted, review_6m_conducted, or original_doc_submitted for an employee."""
    allowed = {"review_3m_conducted", "review_6m_conducted", "original_doc_submitted"}
    if field_name not in allowed:
        raise ValueError(f"Unsupported HR review field: {field_name}")
    eid = str(emp_id or "").strip()
    if not eid:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            f"UPDATE hr_master_details SET {field_name} = ?, updated_at = ?, updated_by = ? WHERE emp_id = ?",
            ((value or "").strip(), now_iso, updated_by, eid),
        )
        conn.commit()
        return cur.rowcount > 0
    finally:
        conn.close()


def _is_review_pending(conducted_val: str) -> bool:
    v = str(conducted_val or "").strip().lower()
    if not v:
        return True
    return v in {"no", "pending", "due", "n", "na", "not conducted", "not done"}


def _add_months_db(d: dt_mod.date, months: int) -> dt_mod.date:
    import calendar
    total_m = (d.year * 12 + (d.month - 1)) + months
    ny, nm = divmod(total_m, 12)
    nm += 1
    return dt_mod.date(ny, nm, min(d.day, calendar.monthrange(ny, nm)[1]))


def get_due_reviews_and_confirmations(
    ref_date: dt_mod.date | None = None,
    db_file: Path | None = None,
) -> dict[str, list[dict]]:
    """Return active employees with auto-falling due 3M/6M reviews (<= ref_date, <=8M tenure except CMYKPY) and current-month confirmations."""
    today = ref_date or dt_mod.date.today()
    today_iso = today.isoformat()
    ym_prefix = today.strftime("%Y-%m")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            """
            SELECT h.emp_id, h.raw_emp_id, h.emp_name_aadhar,
                   COALESCE(NULLIF(m.company, ''), h.company) AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department) AS department,
                   h.designation, h.reporting_manager, h.location,
                   h.doj, h.review_3m_date, h.review_3m_conducted,
                   h.review_6m_date, h.review_6m_conducted, h.confirmation_date,
                   h.email_official, h.email_personal
            FROM hr_master_details h
            LEFT JOIN master_employees m ON m.emp_id = h.emp_id
            WHERE h.is_left = 0 AND COALESCE(m.is_left, 0) = 0
            ORDER BY company ASC, h.doj ASC, h.emp_name_aadhar ASC
            """
        ).fetchall()
        reviews_due: list[dict] = []
        confirmations_due: list[dict] = []
        for r in rows:
            d = dict(r)
            comp_u = str(d.get("company", "") or "").strip().upper()
            doj_s = str(d.get("doj", "") or "").strip()
            skip_review_8m = False
            if comp_u != "CMYKPY" and doj_s:
                try:
                    doj_dt = dt_mod.date.fromisoformat(doj_s)
                    if today > _add_months_db(doj_dt, 8):
                        skip_review_8m = True
                except ValueError:
                    pass
            if not skip_review_8m:
                for r_type, date_col, cond_col in (
                    ("3-Month Review", "review_3m_date", "review_3m_conducted"),
                    ("6-Month Review", "review_6m_date", "review_6m_conducted"),
                ):
                    due_s = str(d.get(date_col, "") or "").strip()
                    if due_s and due_s <= today_iso and _is_review_pending(d.get(cond_col, "")):
                        try:
                            due_dt = dt_mod.date.fromisoformat(due_s)
                            overdue_days = (today - due_dt).days
                        except ValueError:
                            overdue_days = 0
                        reviews_due.append({
                            **d,
                            "review_type": r_type,
                            "due_date": due_s,
                            "days_overdue": overdue_days,
                            "conducted_status": str(d.get(cond_col, "") or "Pending").strip() or "Pending",
                        })
            conf_s = str(d.get("confirmation_date", "") or "").strip()
            if conf_s.startswith(ym_prefix):
                confirmations_due.append({
                    **d,
                    "confirmation_month": today.strftime("%B %Y"),
                })
        reviews_due.sort(key=lambda x: (x.get("due_date", ""), x.get("company", ""), x.get("emp_name_aadhar", "")))
        confirmations_due.sort(key=lambda x: (x.get("confirmation_date", ""), x.get("company", ""), x.get("emp_name_aadhar", "")))
        return {"reviews_due": reviews_due, "confirmations_due": confirmations_due}
    finally:
        conn.close()


def get_hr_mail_action_state(action_key: str, db_file: Path | None = None) -> dict | None:
    """Return saved Sent/Held state for an HR review/confirmation mail prompt."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_review_mail_actions WHERE action_key = ?", (action_key,)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def set_hr_mail_action_state(
    action_key: str,
    mail_kind: str,
    status: str,
    hold_until: str = "",
    item_count: int = 0,
    recipients: str = "",
    actioned_by: str = "",
    note: str = "",
    db_file: Path | None = None,
) -> None:
    """Persist Sent or Held status for an HR review/confirmation mail prompt."""
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO hr_review_mail_actions (
                action_key, mail_kind, status, hold_until, item_count,
                recipients, actioned_by, actioned_at, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(action_key) DO UPDATE SET
                mail_kind = excluded.mail_kind,
                status = excluded.status,
                hold_until = excluded.hold_until,
                item_count = excluded.item_count,
                recipients = excluded.recipients,
                actioned_by = excluded.actioned_by,
                actioned_at = excluded.actioned_at,
                note = excluded.note
            """,
            (action_key, mail_kind, status, hold_until, int(item_count), recipients, actioned_by, now_iso, note),
        )
        conn.commit()
    finally:
        conn.close()


def save_hr_review_form(
    emp_id: str,
    review_type: str,
    file_path: str | Path,
    review_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an attached review/confirmation form file in SQLite for shared record keeping."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Review form file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_review_forms (
                emp_id, review_type, review_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (review_type or "Other").strip(),
                (review_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def get_hr_review_form_counts(db_file: Path | None = None) -> dict[tuple[str, str], int]:
    """Return {(emp_id, review_type): count} for quick badge display."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            "SELECT emp_id, review_type, COUNT(*) FROM hr_review_forms GROUP BY emp_id, review_type"
        ).fetchall()
        return {(str(r[0]), str(r[1])): int(r[2]) for r in rows}
    finally:
        conn.close()


def list_hr_review_forms(
    emp_id: str = "",
    search: str = "",
    review_type: str = "",
    db_file: Path | None = None,
) -> list[dict]:
    """List attached review forms (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("f.emp_id = ?")
            args.append(emp_id.strip())
        if (review_type or "").strip() and review_type.strip().upper() != "ALL":
            wheres.append("f.review_type = ?")
            args.append(review_type.strip())
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(f.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(f.file_name) LIKE ? OR LOWER(f.remarks) LIKE ?)"
            )
            args.extend([like, like, like, like])
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT f.id, f.emp_id, f.review_type, f.review_date, f.file_name, f.file_ext,
                   f.file_size, f.sha256, f.remarks, f.uploaded_by, f.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company
            FROM hr_review_forms f
            LEFT JOIN hr_master_details h ON h.emp_id = f.emp_id
            LEFT JOIN master_employees m ON m.emp_id = f.emp_id
            {where_sql}
            ORDER BY f.uploaded_at DESC, f.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def calc_internship_end_date(doj_iso: str, category: str) -> str:
    """Calculate Internship End Date = (DOJ + N months) - 1 day for 2/3/6 Month Intern categories."""
    s = str(doj_iso or "").strip()[:10]
    cat = str(category or "").strip().lower()
    if not s or len(s) < 10 or "intern" not in cat:
        return ""
    months = 0
    if "6" in cat:
        months = 6
    elif "3" in cat:
        months = 3
    elif "2" in cat:
        months = 2
    if months <= 0:
        return ""
    try:
        d = dt_mod.date.fromisoformat(s)
    except ValueError:
        return ""
    import calendar as _cal
    tot_m = d.month - 1 + months
    ny = d.year + tot_m // 12
    nm = tot_m % 12 + 1
    nd = min(d.day, _cal.monthrange(ny, nm)[1])
    end_d = dt_mod.date(ny, nm, nd) - dt_mod.timedelta(days=1)
    return end_d.isoformat()


_SCHEME_CANONICAL_ONLY = {"cmykpy", "trainee"}


def _normalize_emp_category(raw_val: str) -> str:
    s = (raw_val or "").strip()
    low = s.lower()
    if not s:
        return ""
    if "6" in low and "intern" in low:
        return "6 Month Intern"
    if "3" in low and "intern" in low:
        return "3 Month Intern"
    if "2" in low and "intern" in low:
        return "2 Month Intern"
    if "intern" in low:
        return "Intern"
    if "consultant" in low:
        return "Consultant"
    return s


def migrate_scheme_to_employee_category(db_file: Path | None = None) -> int:
    """One-time safe migration: move intern/consultant/legacy values out of Scheme into employee_category."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    moved = 0
    try:
        rows = conn.execute(
            "SELECT emp_id, doj, scheme_other_status, employee_category, internship_end_date FROM hr_master_details"
        ).fetchall()
        for r in rows:
            sch = str(r["scheme_other_status"] or "").strip()
            cat = str(r["employee_category"] or "").strip()
            end_d = str(r["internship_end_date"] or "").strip()
            if sch and sch.lower() not in _SCHEME_CANONICAL_ONLY:
                low = sch.lower()
                new_cat = cat
                if any(k in low for k in ("intern", "consultant")):
                    new_cat = _normalize_emp_category(sch)
                new_end = end_d or calc_internship_end_date(str(r["doj"] or ""), new_cat)
                conn.execute(
                    "UPDATE hr_master_details SET employee_category = ?, internship_end_date = ?, scheme_other_status = '' WHERE emp_id = ?",
                    (new_cat, new_end, r["emp_id"]),
                )
                moved += 1
            elif cat and not end_d:
                new_end = calc_internship_end_date(str(r["doj"] or ""), cat)
                if new_end:
                    conn.execute(
                        "UPDATE hr_master_details SET internship_end_date = ? WHERE emp_id = ?",
                        (new_end, r["emp_id"]),
                    )
        for mr in conn.execute("SELECT emp_id, scheme FROM master_employees WHERE scheme != ''").fetchall():
            ms = str(mr["scheme"] or "").strip()
            if ms.lower() not in _SCHEME_CANONICAL_ONLY and (
                any(k in ms.lower() for k in ("intern", "consultant", "hold", "transfer")) or ms.isdigit()
            ):
                conn.execute("UPDATE master_employees SET scheme = '' WHERE emp_id = ?", (mr["emp_id"],))
        for lv in conn.execute("SELECT value FROM hr_lookup_values WHERE category = 'scheme'").fetchall():
            v = str(lv["value"] or "").strip()
            if v.lower() not in _SCHEME_CANONICAL_ONLY and (
                any(k in v.lower() for k in ("intern", "consultant", "hold", "transfer")) or v.isdigit()
            ):
                conn.execute("DELETE FROM hr_lookup_values WHERE category = 'scheme' AND value = ?", (v,))
        conn.commit()
        return moved
    finally:
        conn.close()


def get_due_internship_completions(
    ref_date: dt_mod.date | None = None,
    within_days: int = 30,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Return active interns whose Internship End Date is overdue or due within `within_days`."""
    ref = ref_date or dt_mod.date.today()
    cutoff = (ref + dt_mod.timedelta(days=int(within_days))).isoformat()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            """
            SELECT h.emp_id, h.raw_emp_id, h.emp_name_aadhar, h.company, h.department,
                   h.designation, h.reporting_manager, h.doj, h.employee_category,
                   h.internship_end_date, h.email_official, h.email_personal
              FROM hr_master_details h
             WHERE COALESCE(h.is_left, 0) = 0
               AND (LOWER(h.employee_category) LIKE '%intern%' OR h.internship_end_date != '')
             ORDER BY h.internship_end_date ASC, h.emp_name_aadhar COLLATE NOCASE
            """
        ).fetchall()
        out: list[dict[str, object]] = []
        for r in rows:
            d = dict(r)
            end_s = str(d.get("internship_end_date") or "").strip()[:10]
            if not end_s:
                end_s = calc_internship_end_date(str(d.get("doj") or ""), str(d.get("employee_category") or ""))
            if not end_s:
                continue
            if end_s <= cutoff:
                try:
                    days_left = (dt_mod.date.fromisoformat(end_s) - ref).days
                except ValueError:
                    days_left = 0
                d["internship_end_date"] = end_s
                d["days_remaining"] = days_left
                d["status_label"] = f"Overdue ({abs(days_left)}d)" if days_left < 0 else ("Due Today" if days_left == 0 else f"Due in {days_left}d")
                out.append(d)
        return out
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    builtin_defaults = {
        "scheme": ["CMYKPY", "Trainee"],
        "employee_category": ["2 Month Intern", "3 Month Intern", "6 Month Intern", "Intern", "Consultant"],
        "salary_type": ["Consolidated", "On Roll"],
        "relation": ["Father", "Mother", "Spouse", "Brother", "Sister", "Son", "Daughter", "Guardian", "Friend", "Relative", "Other"],
    }.get(cat, [])
    vals: set[str] = {str(x).strip() for x in (list(builtin_defaults) + list(extra_defaults or [])) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "employee_category": [
                "SELECT DISTINCT employee_category FROM hr_master_details WHERE employee_category != ''",
            ],
            "salary_type": [
                "SELECT DISTINCT salary_type FROM hr_master_details WHERE salary_type != ''",
            ],
            "commitment": [
                "SELECT DISTINCT commitment FROM hr_master_details WHERE commitment != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vs = str(v).strip()
                    if cat == "scheme" and vs.lower() not in _SCHEME_CANONICAL_ONLY:
                        if any(k in vs.lower() for k in ("intern", "consultant", "hold", "transfer")) or vs.isdigit():
                            continue
                    vals.add(vs)
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()


def get_hr_review_form_blob(form_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_review_forms row including file_blob for opening or saving."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_review_forms WHERE id = ?", (int(form_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_review_form(form_id: int, db_file: Path | None = None) -> int:
    """Delete an attached review form record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_review_forms WHERE id = ?", (int(form_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def record_employee_transfer(
    transfer_rows: list[dict],
    transferred_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Log one or more employee transfers (department/base location/region/company/manager/designation)."""
    if not transfer_rows:
        return 0
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        params = [
            (
                str(r.get("emp_id", "")),
                str(r.get("raw_emp_id", "")),
                str(r.get("emp_name", "")),
                str(r.get("effective_date", "")),
                str(r.get("from_company", "")),
                str(r.get("to_company", "")),
                str(r.get("from_dept", "")),
                str(r.get("to_dept", "")),
                str(r.get("from_base_loc", "")),
                str(r.get("to_base_loc", "")),
                str(r.get("from_region", "")),
                str(r.get("to_region", "")),
                str(r.get("from_manager", "")),
                str(r.get("to_manager", "")),
                str(r.get("from_designation", "")),
                str(r.get("to_designation", "")),
                str(r.get("from_location_hr", "")),
                str(r.get("to_location_hr", "")),
                str(r.get("remarks", "")),
                transferred_by or str(r.get("transferred_by", "")),
                now_iso,
            )
            for r in transfer_rows
        ]
        conn.executemany(
            """
            INSERT INTO hr_employee_transfers (
                emp_id, raw_emp_id, emp_name, effective_date,
                from_company, to_company, from_dept, to_dept,
                from_base_loc, to_base_loc, from_region, to_region,
                from_manager, to_manager, from_designation, to_designation,
                from_location_hr, to_location_hr, remarks, transferred_by, transferred_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            params,
        )
        conn.commit()
        return len(params)
    finally:
        conn.close()


def list_employee_transfers(
    emp_id: str = "",
    search: str = "",
    db_file: Path | None = None,
) -> list[dict]:
    """Return recorded employee transfers ordered newest first."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("emp_id = ?")
            args.append(emp_id.strip())
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(emp_id) LIKE ? OR LOWER(emp_name) LIKE ? OR LOWER(from_dept) LIKE ? "
                "OR LOWER(to_dept) LIKE ? OR LOWER(from_base_loc) LIKE ? OR LOWER(to_base_loc) LIKE ? "
                "OR LOWER(from_region) LIKE ? OR LOWER(to_region) LIKE ?)"
            )
            args.extend([like] * 8)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"SELECT * FROM hr_employee_transfers {where_sql} ORDER BY transferred_at DESC, id DESC",
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


HR_DOCUMENT_TYPES = [
    "Offer Letter",
    "Appointment Letter",
    "Confirmation Letter",
    "Experience & Relieving Letter",
    "Increment / Appraisal Letter",
    "Transfer Letter",
    "KYC / ID Proof",
    "Educational Certificate",
    "Other",
]


def save_hr_employee_document(
    emp_id: str,
    doc_type: str,
    file_path: str | Path,
    doc_date: str = "",
    remarks: str = "",
    uploaded_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store an employee document (Offer/Appointment/Confirmation/Experience Letter, etc.) in SQLite."""
    eid = str(emp_id or "").strip()
    if not eid:
        raise ValueError("Employee ID is required.")
    src = Path(file_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Document file not found: {src}")
    blob = src.read_bytes()
    if not blob:
        raise ValueError("Selected file is empty.")
    digest = hashlib.sha256(blob).hexdigest()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO hr_employee_documents (
                emp_id, doc_type, doc_date, file_name, file_ext,
                file_size, sha256, file_blob, remarks, uploaded_by, uploaded_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                eid,
                (doc_type or "Other").strip(),
                (doc_date or "").strip(),
                src.name,
                src.suffix.lower(),
                len(blob),
                digest,
                sqlite3.Binary(blob),
                (remarks or "").strip(),
                (uploaded_by or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
        return {"id": int(cur.lastrowid), "emp_id": eid, "file_name": src.name, "file_size": len(blob)}
    finally:
        conn.close()


def list_hr_employee_documents(
    emp_id: str = "",
    search: str = "",
    doc_type: str = "",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict]:
    """List stored employee documents (metadata only, joined with employee name & company)."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if (emp_id or "").strip():
            wheres.append("d.emp_id = ?")
            args.append(emp_id.strip())
        if (doc_type or "").strip() and doc_type.strip().upper() != "ALL":
            wheres.append("d.doc_type = ?")
            args.append(doc_type.strip())
        comp_u = (company or "ALL").strip().upper()
        if comp_u and comp_u != "ALL":
            wheres.append("UPPER(COALESCE(NULLIF(m.company, ''), h.company, '')) = ?")
            args.append(comp_u)
        q = (search or "").strip().lower()
        if q:
            like = f"%{q}%"
            wheres.append(
                "(LOWER(d.emp_id) LIKE ? OR LOWER(COALESCE(h.emp_name_aadhar, m.mis_name, '')) LIKE ? "
                "OR LOWER(d.file_name) LIKE ? OR LOWER(d.doc_type) LIKE ? OR LOWER(d.remarks) LIKE ?)"
            )
            args.extend([like] * 5)
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"""
            SELECT d.id, d.emp_id, d.doc_type, d.doc_date, d.file_name, d.file_ext,
                   d.file_size, d.sha256, d.remarks, d.uploaded_by, d.uploaded_at,
                   COALESCE(NULLIF(h.emp_name_aadhar, ''), m.mis_name, '') AS emp_name,
                   COALESCE(NULLIF(m.company, ''), h.company, '') AS company,
                   COALESCE(NULLIF(m.dept, ''), h.department, '') AS department
            FROM hr_employee_documents d
            LEFT JOIN hr_master_details h ON h.emp_id = d.emp_id
            LEFT JOIN master_employees m ON m.emp_id = d.emp_id
            {where_sql}
            ORDER BY d.uploaded_at DESC, d.id DESC
            """,
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_hr_employee_document_blob(doc_id: int, db_file: Path | None = None) -> dict | None:
    """Return full hr_employee_documents row including file_blob for download/open."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM hr_employee_documents WHERE id = ?", (int(doc_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def delete_hr_employee_document(doc_id: int, db_file: Path | None = None) -> int:
    """Delete an employee document record by id."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute("DELETE FROM hr_employee_documents WHERE id = ?", (int(doc_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def add_hr_lookup_value(
    category: str,
    value: str,
    created_by: str = "",
    db_file: Path | None = None,
) -> bool:
    """Persist a new Department / Designation / Scheme / Region / Base Location option in shared DB."""
    cat = (category or "").strip().lower()
    val = (value or "").strip()
    if not cat or not val:
        return False
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES (?, ?, ?, ?)",
            (cat, val, created_by, now_iso),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def get_hr_lookup_options(
    category: str,
    extra_defaults: list[str] | None = None,
    db_file: Path | None = None,
) -> list[str]:
    """Return sorted distinct lookup values from hr_lookup_values + master_employees + hr_master_details."""
    cat = (category or "").strip().lower()
    builtin_defaults = {
        "scheme": ["CMYKPY", "Trainee"],
        "employee_category": ["2 Month Intern", "3 Month Intern", "6 Month Intern", "Intern", "Consultant"],
        "salary_type": ["Consolidated", "On Roll"],
        "relation": ["Father", "Mother", "Spouse", "Brother", "Sister", "Son", "Daughter", "Guardian", "Friend", "Relative", "Other"],
    }.get(cat, [])
    vals: set[str] = {str(x).strip() for x in (list(builtin_defaults) + list(extra_defaults or [])) if str(x).strip()}
    conn = get_connection(db_file)
    try:
        for (v,) in conn.execute("SELECT value FROM hr_lookup_values WHERE category = ?", (cat,)).fetchall():
            if v and str(v).strip():
                vals.add(str(v).strip())
        col_queries = {
            "department": [
                "SELECT DISTINCT dept FROM master_employees WHERE dept != ''",
                "SELECT DISTINCT department FROM hr_master_details WHERE department != ''",
            ],
            "designation": [
                "SELECT DISTINCT designation FROM hr_master_details WHERE designation != ''",
            ],
            "scheme": [
                "SELECT DISTINCT scheme FROM master_employees WHERE scheme != ''",
                "SELECT DISTINCT scheme_other_status FROM hr_master_details WHERE scheme_other_status != ''",
            ],
            "employee_category": [
                "SELECT DISTINCT employee_category FROM hr_master_details WHERE employee_category != ''",
            ],
            "salary_type": [
                "SELECT DISTINCT salary_type FROM hr_master_details WHERE salary_type != ''",
            ],
            "commitment": [
                "SELECT DISTINCT commitment FROM hr_master_details WHERE commitment != ''",
            ],
            "region": [
                "SELECT DISTINCT region FROM master_employees WHERE region != ''",
                "SELECT DISTINCT region FROM hr_master_details WHERE region != ''",
            ],
            "base_location": [
                "SELECT DISTINCT base_location FROM master_employees WHERE base_location != ''",
            ],
            "location": [
                "SELECT DISTINCT location FROM hr_master_details WHERE location != ''",
            ],
            "reporting_manager": [
                "SELECT DISTINCT reporting_manager FROM hr_master_details WHERE reporting_manager != ''",
                "SELECT DISTINCT regional_manager FROM region_managers WHERE regional_manager != ''",
            ],
        }.get(cat, [])
        for q in col_queries:
            for (v,) in conn.execute(q).fetchall():
                if v and str(v).strip():
                    vs = str(v).strip()
                    if cat == "scheme" and vs.lower() not in _SCHEME_CANONICAL_ONLY:
                        if any(k in vs.lower() for k in ("intern", "consultant", "hold", "transfer")) or vs.isdigit():
                            continue
                    vals.add(vs)
    finally:
        conn.close()
    return sorted(vals, key=lambda s: s.lower())


def list_region_managers(db_file: Path | None = None) -> dict[str, str]:
    """Return {REGION_UPPER: regional_manager} mapping from region_managers."""
    conn = get_connection(db_file)
    try:
        rows = conn.execute("SELECT region, regional_manager FROM region_managers").fetchall()
        out: dict[str, str] = {}
        for reg, mgr in rows:
            rk = str(reg or "").strip().upper()
            mv = str(mgr or "").strip()
            if rk and mv:
                out[rk] = mv
        return out
    finally:
        conn.close()


def set_region_manager(region: str, regional_manager: str, updated_by: str = "", db_file: Path | None = None) -> None:
    """Assign or clear the Regional Manager for a given Region."""
    rk = str(region or "").strip().upper()
    if not rk:
        return
    mv = str(regional_manager or "").strip()
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        if not mv:
            conn.execute("DELETE FROM region_managers WHERE upper(region) = ?", (rk,))
        else:
            conn.execute(
                """
                INSERT INTO region_managers (region, regional_manager, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(region) DO UPDATE SET
                    regional_manager = excluded.regional_manager,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (rk, mv, updated_by, now_s),
            )
            conn.execute(
                "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
                (mv, updated_by, now_s),
            )
        conn.commit()
    finally:
        conn.close()


def sync_regional_manager_to_employees(
    region: str,
    manager: str,
    overwrite_existing: bool = False,
    updated_by: str = "",
    db_file: Path | None = None,
) -> int:
    """Link Regional Manager to employees' Reporting Manager in hr_master_details for the given Region."""
    rk = str(region or "").strip().upper()
    mv = str(manager or "").strip()
    if not rk or not mv:
        return 0
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_connection(db_file)
    try:
        rows = conn.execute(
            """
            SELECT m.emp_id, COALESCE(NULLIF(trim(m.region), ''), trim(COALESCE(h.region, ''))) AS eff_reg,
                   COALESCE(trim(h.reporting_manager), '') AS cur_mgr
            FROM master_employees m
            LEFT JOIN hr_master_details h ON h.emp_id = m.emp_id
            """
        ).fetchall()
        targets = [
            str(eid)
            for eid, eff_reg, cur_mgr in rows
            if str(eff_reg or "").strip().upper() == rk and (overwrite_existing or not cur_mgr)
        ]
        if not targets:
            return 0
        for eid in targets:
            conn.execute(
                """
                INSERT INTO hr_master_details (emp_id, region, reporting_manager, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(emp_id) DO UPDATE SET
                    reporting_manager = excluded.reporting_manager,
                    updated_at = excluded.updated_at
                """,
                (eid, rk, mv, now_s),
            )
        conn.execute(
            "INSERT OR IGNORE INTO hr_lookup_values (category, value, created_by, created_at) VALUES ('reporting_manager', ?, ?, ?)",
            (mv, updated_by, now_s),
        )
        conn.commit()
        return len(targets)
    finally:
        conn.close()



def detect_nextcloud_db_conflicts(db_file: Path | None = None) -> list[Path]:
    """Find Nextcloud/cloud conflicted copies of the attendance DB (e.g. attendance_1.db, attendance (conflicted copy ...).db)."""
    target = Path(db_file) if db_file else db_path()
    parent = target.parent
    if not parent.exists():
        return []
    stem = target.stem
    suffix = target.suffix or ".db"
    conflicts: list[Path] = []
    pat_num = re.compile(rf"^{re.escape(stem)}_\d+{re.escape(suffix)}(-wal|-shm)?$", re.IGNORECASE)
    pat_nc = re.compile(rf"^{re.escape(stem)}\s*\(.*conflict.*\){re.escape(suffix)}(-wal|-shm)?$", re.IGNORECASE)
    for item in parent.iterdir():
        if not item.is_file():
            continue
        name = item.name
        if pat_num.match(name) or pat_nc.match(name):
            conflicts.append(item)
    return sorted(conflicts, key=lambda p: p.name.lower())


def merge_conflict_db_into_live(conflict_db: Path, live_db: Path | None = None) -> dict[str, int]:
    """Safely merge any missing/unique rows from a Nextcloud conflict copy into the live DB (never overwrites newer live rows)."""
    c_path = Path(conflict_db)
    l_path = Path(live_db) if live_db else db_path()
    stats: dict[str, int] = {}
    if not c_path.exists() or not l_path.exists():
        return stats
    try:
        if os.path.samefile(c_path, l_path):
            return stats
    except Exception:
        pass
    l_conn = _open_tuned_conn(l_path)
    c_conn = sqlite3.connect(str(c_path), timeout=30.0)
    try:
        c_tables = {r[0] for r in c_conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        l_tables = {r[0] for r in l_conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        for tbl in ("master_employees", "hr_master_details", "attendance_records", "comp_off_register", "companies", "salary_loans", "salary_loan_payments", "salary_loan_emi_overrides"):
            if tbl not in c_tables or tbl not in l_tables:
                continue
            l_cols = [r[1] for r in l_conn.execute(f'PRAGMA table_info("{tbl}")').fetchall()]
            c_cols = [r[1] for r in c_conn.execute(f'PRAGMA table_info("{tbl}")').fetchall()]
            common = [c for c in l_cols if c in c_cols]
            if not common:
                continue
            col_sql = ", ".join(f'"{c}"' for c in common)
            ph_sql = ", ".join("?" for _ in common)
            rows = c_conn.execute(f'SELECT {col_sql} FROM "{tbl}"').fetchall()
            if not rows:
                continue
            before = l_conn.total_changes
            l_conn.executemany(f'INSERT OR IGNORE INTO "{tbl}" ({col_sql}) VALUES ({ph_sql})', rows)
            added = l_conn.total_changes - before
            if added > 0:
                stats[tbl] = added
        l_conn.commit()
    except Exception as exc:
        log_app_error(f"merge_conflict_db_into_live({c_path.name})", exc)
    finally:
        c_conn.close()
        l_conn.close()
    return stats


def deduplicate_and_compact_db(
    db_file: Path | None = None,
    keep_latest_release: bool = True,
    vacuum: bool = True,
) -> dict[str, object]:
    """Deduplicate normalized records, purge stale app_releases BLOBs, and VACUUM to keep Nextcloud sync tiny & fast."""
    target = Path(db_file) if db_file else db_path()
    size_before = target.stat().st_size if target.exists() else 0
    report: dict[str, object] = {
        "db_path": str(target),
        "size_before_mb": round(size_before / 1_048_576, 2),
        "size_after_mb": round(size_before / 1_048_576, 2),
        "releases_pruned": 0,
        "dups_removed": {},
        "integrity": "",
        "vacuumed": False,
    }
    if not target.exists():
        return report

    conn = _open_tuned_conn(target)
    dups: dict[str, int] = {}
    try:
        tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        # 1. Prune obsolete app_releases BLOBs (keep ONLY the latest release)
        if keep_latest_release and "app_releases" in tables:
            latest_r = conn.execute(
                "SELECT version FROM app_releases ORDER BY published_at DESC LIMIT 1"
            ).fetchone()
            if latest_r:
                cur = conn.execute("DELETE FROM app_releases WHERE version <> ?", (latest_r[0],))
                report["releases_pruned"] = cur.rowcount

        # 2. Deduplicate attendance_records on (emp_id, year, month, day) keeping highest rowid
        if "attendance_records" in tables:
            cur = conn.execute(
                """
                DELETE FROM attendance_records
                 WHERE rowid NOT IN (
                    SELECT MAX(rowid) FROM attendance_records GROUP BY emp_id, year, month, day
                 )
                """
            )
            if cur.rowcount > 0:
                dups["attendance_records"] = cur.rowcount

        # 3. Deduplicate comp_off_register exact duplicates on (emp_id, earn_date, earn_qty) keeping MAX(id)
        if "comp_off_register" in tables:
            cur = conn.execute(
                """
                DELETE FROM comp_off_register
                 WHERE id NOT IN (
                    SELECT MAX(id) FROM comp_off_register GROUP BY UPPER(TRIM(emp_id)), earn_date, earn_qty
                 )
                """
            )
            if cur.rowcount > 0:
                dups["comp_off_register"] = cur.rowcount

        conn.commit()
        report["dups_removed"] = dups

        # 4. VACUUM to reclaim dead pages (huge win for Nextcloud sync speed)
        if vacuum:
            conn.execute("VACUUM;")
            report["vacuumed"] = True
        qc = conn.execute("PRAGMA quick_check;").fetchone()
        report["integrity"] = str(qc[0]) if qc else "unknown"
    finally:
        conn.close()

    size_after = target.stat().st_size if target.exists() else 0
    report["size_after_mb"] = round(size_after / 1_048_576, 2)
    return report


def archive_db_conflicts(db_file: Path | None = None, merge_first: bool = True) -> list[Path]:
    """Optionally merge unique rows from detected Nextcloud conflict DB copies, then move them into backups/conflicts/."""
    target = Path(db_file) if db_file else db_path()
    conflicts = detect_nextcloud_db_conflicts(target)
    if not conflicts:
        return []
    dest_dir = target.parent / "backups" / "conflicts"
    dest_dir.mkdir(parents=True, exist_ok=True)
    moved: list[Path] = []
    stamp = dt_mod.datetime.now().strftime("%Y%m%d_%H%M%S")
    for src in conflicts:
        if merge_first:
            try:
                merged = merge_conflict_db_into_live(src, target)
                if merged:
                    log_app_error(f"conflict_merged({src.name})", str(merged))
            except Exception as exc:
                log_app_error(f"conflict_merge_failed({src.name})", exc)
        dst = dest_dir / f"{src.stem}_{stamp}{src.suffix}"
        try:
            shutil.move(str(src), str(dst))
            moved.append(dst)
        except Exception:
            pass
    return moved


def sync_db_safe(
    source_db: Path | None = None,
    mirror_dir: Path | str | None = None,
    archive_conflicts: bool = True,
    wait_seconds: float = 30.0,
) -> dict:
    """Ensure cloud DB uses DELETE journal mode, archive conflict copies, check integrity, and safely backup to mirror DB.
    If DB or sync lock is currently in use, waits up to wait_seconds for it to finish."""
    src = Path(source_db) if source_db else db_path()
    result: dict = {
        "ok": False,
        "source_db": str(src),
        "journal_mode": "",
        "integrity": "",
        "conflicts_archived": [],
        "mirror_db": "",
        "mirror_synced": False,
        "mirror_size": 0,
        "error": "",
    }
    if not src.exists():
        result["error"] = f"Source DB not found: {src}"
        return result

    lock_file = src.parent / f"{src.stem}.synclock"
    deadline = time.monotonic() + max(0.0, float(wait_seconds))
    while True:
        try:
            if lock_file.exists():
                age = dt_mod.datetime.now().timestamp() - lock_file.stat().st_mtime
                if age < 120:
                    if time.monotonic() < deadline:
                        time.sleep(0.5)
                        continue
                    result["error"] = "Another DB sync is currently in progress (timed out waiting)."
                    return result
            lock_file.write_text(f"{os.getpid()}|{dt_mod.datetime.now().isoformat()}", encoding="utf-8")
            break
        except Exception:
            if time.monotonic() < deadline:
                time.sleep(0.5)
                continue
            break

    try:
        conn = _open_tuned_conn(src)
        try:
            cur_mode = str(conn.execute("PRAGMA journal_mode;").fetchone()[0]).lower()
            if _is_cloud_synced_path(src) and cur_mode != "delete":
                if cur_mode == "wal":
                    conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
                cur_mode = str(conn.execute("PRAGMA journal_mode=DELETE;").fetchone()[0]).lower()
            result["journal_mode"] = cur_mode
            qc = conn.execute("PRAGMA quick_check;").fetchone()
            result["integrity"] = str(qc[0]) if qc else "unknown"
        finally:
            conn.close()

        if archive_conflicts:
            archived = archive_db_conflicts(src)
            result["conflicts_archived"] = [str(p) for p in archived]

        m_setting = str(mirror_dir).strip() if mirror_dir is not None else get_mirror_db_setting()
        target_mirror: Path | None = None
        if m_setting:
            m_path = Path(m_setting)
            cand = m_path if m_path.suffix.lower() == ".db" else (m_path / src.name)
            same_phys = False
            try:
                if cand.exists() and src.exists():
                    same_phys = os.path.samefile(src, cand)
                else:
                    same_phys = cand.resolve() == src.resolve()
            except Exception:
                same_phys = cand.resolve() == src.resolve()
            if not same_phys:
                target_mirror = cand
            else:
                result["mirror_db"] = str(cand)
        if target_mirror is None:
            # Fallback to an independent non-cloud local backup directory
            local_base = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "AttendanceGen" / "Backups"
            target_mirror = local_base / src.name
            result["mirror_db"] = str(target_mirror)
        if target_mirror.resolve() != src.resolve():
            target_mirror.parent.mkdir(parents=True, exist_ok=True)
            tmp_mirror = target_mirror.with_suffix(".db.tmp")
            if tmp_mirror.exists():
                try:
                    tmp_mirror.unlink()
                except Exception:
                    pass
            s_conn = sqlite3.connect(str(src), timeout=30.0)
            d_conn = sqlite3.connect(str(tmp_mirror), timeout=30.0)
            try:
                s_conn.backup(d_conn)
                d_conn.commit()
                m_qc = d_conn.execute("PRAGMA quick_check;").fetchone()
                if not m_qc or str(m_qc[0]).lower() != "ok":
                    raise RuntimeError(f"Mirror integrity check failed: {m_qc}")
            finally:
                d_conn.close()
                s_conn.close()
            os.replace(str(tmp_mirror), str(target_mirror))
            result["mirror_synced"] = True
            result["mirror_size"] = target_mirror.stat().st_size

        result["ok"] = result["integrity"].lower() == "ok"
        return result
    except Exception as exc:
        result["error"] = str(exc)
        return result
    finally:
        try:
            if lock_file.exists():
                lock_file.unlink()
        except Exception:
            pass



# ------------------------------------------------------------------
# Salary Loan Register (shared inside attendance.db)
# ------------------------------------------------------------------
def calc_loan_emi(
    principal: float,
    annual_rate: float,
    tenure_months: int,
    interest_type: str = "reducing",
) -> float:
    """Compute monthly EMI for reducing balance, flat rate, or interest-free ('none') loans."""
    p = float(principal or 0.0)
    n = max(1, int(tenure_months or 1))
    r_ann = max(0.0, float(annual_rate or 0.0))
    itype = (interest_type or "reducing").strip().lower()
    if p <= 0:
        return 0.0
    if itype == "none" or r_ann <= 0:
        return round(p / n, 2)
    if itype == "flat":
        total_int = p * (r_ann / 100.0) * (n / 12.0)
        return round((p + total_int) / n, 2)
    # Reducing balance EMI
    mr = r_ann / 12.0 / 100.0
    factor = (1.0 + mr) ** n
    emi = p * mr * factor / (factor - 1.0)
    return round(emi, 2)


def calc_loan_payment_split(
    payment_received: float,
    remaining_before: float,
    original_principal: float,
    annual_rate: float,
    interest_type: str = "reducing",
) -> tuple[float, float, float]:
    """Return (interest_paid, principal_paid, remaining_after) for a loan installment."""
    pay = max(0.0, float(payment_received or 0.0))
    rem = max(0.0, float(remaining_before or 0.0))
    orig = max(0.0, float(original_principal or 0.0))
    r_ann = max(0.0, float(annual_rate or 0.0))
    itype = (interest_type or "reducing").strip().lower()
    mr = r_ann / 12.0 / 100.0
    if itype == "none" or r_ann <= 0:
        interest = 0.0
    elif itype == "flat":
        interest = round(orig * mr, 2)
    else:
        interest = round(rem * mr, 2)
    principal_paid = round(max(0.0, min(rem, pay - interest)), 2)
    remaining_after = round(max(0.0, rem - principal_paid), 2)
    return interest, principal_paid, remaining_after


def create_salary_loan(
    emp_id: str,
    employee_name: str,
    company: str,
    branch: str,
    principal: float,
    tenure_months: int,
    interest_rate: float = 0.0,
    interest_type: str = "reducing",
    start_date: str = "",
    remarks: str = "",
    created_by: str = "",
    emi_override: float | None = None,
    db_file: Path | None = None,
) -> int:
    """Create a new employee salary loan in the shared attendance database."""
    p = float(principal or 0.0)
    n = int(tenure_months or 0)
    nm = (employee_name or "").strip()
    if not nm:
        raise ValueError("Employee Name is required.")
    if p <= 0:
        raise ValueError("Principal amount must be greater than 0.")
    if n <= 0:
        raise ValueError("Tenure (months) must be greater than 0.")
    itype = (interest_type or "reducing").strip().lower()
    if itype not in ("reducing", "flat", "none"):
        itype = "reducing"
    rate = 0.0 if itype == "none" else max(0.0, float(interest_rate or 0.0))
    emi = round(float(emi_override), 2) if (emi_override is not None and float(emi_override) > 0) else calc_loan_emi(p, rate, n, itype)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    sd = (start_date or dt_mod.date.today().isoformat()).strip()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO salary_loans (
                emp_id, employee_name, company, branch, interest_type, interest_rate,
                principal, tenure_months, emi_amount, start_date,
                total_paid, total_principal_paid, total_interest_paid, remaining_principal,
                status, remarks, created_by, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, 0, ?, 'Active', ?, ?, ?, ?)
            """,
            (
                str(emp_id or "").strip(), nm, (company or "").strip().upper(), (branch or "").strip(),
                itype, rate, round(p, 2), n, emi, sd, round(p, 2),
                (remarks or "").strip(), (created_by or "").strip(), now_iso, now_iso,
            ),
        )
        conn.commit()
        return int(cur.lastrowid or 0)
    finally:
        conn.close()


def list_salary_loans(
    search: str = "",
    status: str = "ALL",
    company: str = "ALL",
    branch: str = "ALL",
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """List salary loans with live partial search across emp_id, name, company, and branch."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        st_f = (status or "ALL").strip()
        if st_f and st_f.upper() != "ALL":
            wheres.append("LOWER(status) = LOWER(?)")
            args.append(st_f)
        cp_f = (company or "ALL").strip().upper()
        if cp_f and cp_f != "ALL":
            wheres.append("UPPER(company) = ?")
            args.append(cp_f)
        br_f = (branch or "ALL").strip()
        if br_f and br_f.upper() != "ALL":
            wheres.append("LOWER(branch) = LOWER(?)")
            args.append(br_f)
        q_terms = (search or "").strip().lower().split()
        for t in q_terms:
            like = f"%{t}%"
            wheres.append("(LOWER(emp_id) LIKE ? OR LOWER(employee_name) LIKE ? OR LOWER(company) LIKE ? OR LOWER(branch) LIKE ? OR LOWER(remarks) LIKE ?)")
            args.extend([like, like, like, like, like])
        where_sql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"SELECT * FROM salary_loans {where_sql} ORDER BY CASE WHEN status='Active' THEN 0 ELSE 1 END, id DESC",
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_salary_loan(loan_id: int, db_file: Path | None = None) -> dict[str, object] | None:
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (int(loan_id),)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def list_salary_loan_payments(loan_id: int, db_file: Path | None = None) -> list[dict[str, object]]:
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT * FROM salary_loan_payments WHERE loan_id = ? ORDER BY month_number ASC, id ASC",
            (int(loan_id),),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def record_salary_loan_payment(
    loan_id: int,
    month_number: int,
    amount_paid: float,
    date_received: str = "",
    remarks: str = "",
    created_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Record a monthly loan installment using remaining_principal and update loan balance & status."""
    lid = int(loan_id)
    mo = int(month_number or 0)
    amt = float(amount_paid or 0.0)
    if mo < 1:
        raise ValueError("Month number must be >= 1.")
    if amt <= 0:
        raise ValueError("Payment amount must be greater than 0.")
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    dt_rec = (date_received or dt_mod.date.today().isoformat()).strip()

    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        if not loan:
            raise ValueError(f"Loan #{lid} not found.")
        dup = conn.execute(
            "SELECT 1 FROM salary_loan_payments WHERE loan_id = ? AND month_number = ?",
            (lid, mo),
        ).fetchone()
        if dup:
            raise ValueError(f"Installment for month #{mo} is already recorded for Loan #{lid}.")
        rem_before = float(loan["remaining_principal"])
        orig_pri = float(loan["principal"])
        rate = float(loan["interest_rate"])
        itype = str(loan["interest_type"])
        ip, pp, rem_after = calc_loan_payment_split(amt, rem_before, orig_pri, rate, itype)
        new_tot_paid = round(float(loan["total_paid"]) + amt, 2)
        new_prin_paid = round(float(loan["total_principal_paid"]) + pp, 2)
        new_int_paid = round(float(loan["total_interest_paid"]) + ip, 2)
        new_status = "Completed" if rem_after <= 0.01 else str(loan["status"] or "Active")

        conn.execute(
            """
            INSERT INTO salary_loan_payments (
                loan_id, month_number, amount_paid, date_received,
                interest_paid, principal_paid, remaining_principal,
                remarks, created_by, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (lid, mo, round(amt, 2), dt_rec, ip, pp, rem_after, (remarks or "").strip(), (created_by or "").strip(), now_iso),
        )
        conn.execute(
            """
            UPDATE salary_loans
               SET total_paid = ?, total_principal_paid = ?, total_interest_paid = ?,
                   remaining_principal = ?, status = ?, updated_at = ?
             WHERE id = ?
            """,
            (new_tot_paid, new_prin_paid, new_int_paid, rem_after, new_status, now_iso, lid),
        )
        conn.commit()
        return {
            "loan_id": lid,
            "month_number": mo,
            "interest_paid": ip,
            "principal_paid": pp,
            "remaining_principal": rem_after,
            "status": new_status,
        }
    finally:
        conn.close()


def _recalc_single_loan_conn(conn: sqlite3.Connection, loan_id: int) -> dict[str, object]:
    """Replay all payments for a single loan on an open connection and update summary columns."""
    lid = int(loan_id)
    loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
    if not loan:
        raise ValueError(f"Loan #{lid} not found.")
    pri = round(float(loan["principal"] or 0.0), 2)
    rate = round(max(0.0, float(loan["interest_rate"] or 0.0)), 4)
    itype = str(loan["interest_type"] or "none").strip().lower()
    if itype not in ("none", "flat", "reducing") or rate <= 0.0:
        rate = 0.0
        itype = "none"
    old_st = str(loan["status"] or "Active").strip()
    pays = conn.execute(
        "SELECT id, amount_paid FROM salary_loan_payments WHERE loan_id = ? ORDER BY month_number, id",
        (lid,),
    ).fetchall()
    rem_cur = pri
    tot_paid = 0.0
    tot_prin = 0.0
    tot_int = 0.0
    for p_row in pays:
        amt = float(p_row["amount_paid"] or 0.0)
        ip, pp, rem_after = calc_loan_payment_split(amt, rem_cur, pri, rate, itype)
        conn.execute(
            "UPDATE salary_loan_payments SET interest_paid = ?, principal_paid = ?, remaining_principal = ? WHERE id = ?",
            (ip, pp, rem_after, int(p_row["id"])),
        )
        tot_paid = round(tot_paid + amt, 2)
        tot_prin = round(tot_prin + pp, 2)
        tot_int = round(tot_int + ip, 2)
        rem_cur = rem_after
    rem_bal = round(max(0.0, rem_cur), 2)
    new_st = "Completed" if rem_bal <= 0.01 else ("Active" if old_st == "Completed" else old_st)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE salary_loans
           SET interest_type = ?, interest_rate = ?, total_paid = ?,
               total_principal_paid = ?, total_interest_paid = ?,
               remaining_principal = ?, status = ?, updated_at = ?
         WHERE id = ?
        """,
        (itype, rate, tot_paid, tot_prin, tot_int, rem_bal, new_st, now_iso, lid),
    )
    row = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
    return dict(row) if row else {}


def update_salary_loan_payment(
    payment_id: int,
    month_number: int,
    amount_paid: float,
    date_received: str,
    remarks: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Edit a recorded salary loan payment and recalculate the loan's splits & balances."""
    pid = int(payment_id)
    mo = int(month_number or 0)
    amt = round(float(amount_paid or 0.0), 2)
    if mo < 1:
        raise ValueError("Month number must be >= 1.")
    if amt <= 0:
        raise ValueError("Payment amount must be greater than 0.")
    dt_rec = (date_received or "").strip() or dt_mod.date.today().isoformat()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        prow = conn.execute("SELECT * FROM salary_loan_payments WHERE id = ?", (pid,)).fetchone()
        if not prow:
            raise ValueError(f"Payment #{pid} not found.")
        lid = int(prow["loan_id"])
        dup = conn.execute(
            "SELECT 1 FROM salary_loan_payments WHERE loan_id = ? AND month_number = ? AND id != ?",
            (lid, mo, pid),
        ).fetchone()
        if dup:
            raise ValueError(f"Month #{mo} already exists for Loan #{lid}. Choose a different Month #.")
        conn.execute(
            "UPDATE salary_loan_payments SET month_number = ?, amount_paid = ?, date_received = ?, remarks = ? WHERE id = ?",
            (mo, amt, dt_rec, (remarks or "").strip(), pid),
        )
        updated_loan = _recalc_single_loan_conn(conn, lid)
        conn.commit()
        return updated_loan
    finally:
        conn.close()


def delete_salary_loan_payment(payment_id: int, db_file: Path | None = None) -> dict[str, object]:
    """Delete a recorded salary loan payment and recalculate the loan's splits & balances."""
    pid = int(payment_id)
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        prow = conn.execute("SELECT loan_id FROM salary_loan_payments WHERE id = ?", (pid,)).fetchone()
        if not prow:
            raise ValueError(f"Payment #{pid} not found.")
        lid = int(prow["loan_id"])
        conn.execute("DELETE FROM salary_loan_payments WHERE id = ?", (pid,))
        updated_loan = _recalc_single_loan_conn(conn, lid)
        conn.commit()
        return updated_loan
    finally:
        conn.close()


def delete_salary_loan(loan_id: int, db_file: Path | None = None) -> int:
    conn = get_connection(db_file)
    try:
        conn.execute("DELETE FROM salary_loan_emi_overrides WHERE loan_id = ?", (int(loan_id),))
        conn.execute("DELETE FROM salary_loan_payments WHERE loan_id = ?", (int(loan_id),))
        cur = conn.execute("DELETE FROM salary_loans WHERE id = ?", (int(loan_id),))
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def update_salary_loan(
    loan_id: int,
    emp_id: str | None = None,
    employee_name: str | None = None,
    company: str | None = None,
    branch: str | None = None,
    principal: float | None = None,
    interest_type: str | None = None,
    interest_rate: float | None = None,
    tenure_months: int | None = None,
    start_date: str | None = None,
    emi_amount: float | None = None,
    status: str | None = None,
    remarks: str | None = None,
    recalculate: bool = True,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Update all editable fields on a salary loan and recalculate payment splits & balances."""
    lid = int(loan_id)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        if not loan:
            raise ValueError(f"Loan #{lid} not found.")

        new_eid = str(emp_id).strip() if emp_id is not None else str(loan["emp_id"] or "")
        new_name = str(employee_name).strip() if employee_name is not None else str(loan["employee_name"] or "")
        if not new_name:
            raise ValueError("Employee name is required.")
        new_comp = company.strip().upper() if company is not None else str(loan["company"] or "")
        new_br = branch.strip() if branch is not None else str(loan["branch"] or "")
        new_sd = start_date.strip() if (start_date is not None and start_date.strip()) else str(loan["start_date"] or "")
        new_pri = round(float(principal), 2) if principal is not None else float(loan["principal"] or 0.0)
        if new_pri <= 0:
            raise ValueError("Principal amount must be greater than 0.")
        new_itype = (interest_type.strip().lower() if interest_type is not None else str(loan["interest_type"] or "none"))
        if new_itype not in ("none", "flat", "reducing"):
            new_itype = "none"
        new_rate = round(max(0.0, float(interest_rate)), 4) if interest_rate is not None else float(loan["interest_rate"] or 0.0)
        if new_itype == "none" or new_rate <= 0.0:
            new_rate = 0.0
            if new_itype != "none" and interest_type is not None and interest_rate is not None and float(interest_rate) <= 0.0:
                new_itype = "none"
        new_ten = max(1, int(tenure_months)) if tenure_months is not None else max(1, int(loan["tenure_months"] or 1))
        if emi_amount is not None:
            new_emi = round(float(emi_amount), 2)
            if new_emi <= 0:
                new_emi = calc_loan_emi(new_pri, new_rate, new_ten, new_itype)
        else:
            new_emi = float(loan["emi_amount"] or 0.0)
        new_remk = remarks.strip() if remarks is not None else str(loan["remarks"] or "")
        req_status = status.strip() if (status is not None and status.strip() in ("Active", "Completed", "Closed")) else str(loan["status"] or "Active")

        tot_paid = float(loan["total_paid"] or 0.0)
        tot_prin = float(loan["total_principal_paid"] or 0.0)
        tot_int = float(loan["total_interest_paid"] or 0.0)
        rem_bal = float(loan["remaining_principal"] or 0.0)

        if recalculate:
            pays = conn.execute(
                "SELECT id, amount_paid FROM salary_loan_payments WHERE loan_id = ? ORDER BY month_number, id",
                (lid,),
            ).fetchall()
            rem_cur = new_pri
            tot_paid = 0.0
            tot_prin = 0.0
            tot_int = 0.0
            for p_row in pays:
                amt = float(p_row["amount_paid"] or 0.0)
                ip, pp, rem_after = calc_loan_payment_split(amt, rem_cur, new_pri, new_rate, new_itype)
                conn.execute(
                    "UPDATE salary_loan_payments SET interest_paid = ?, principal_paid = ?, remaining_principal = ? WHERE id = ?",
                    (ip, pp, rem_after, int(p_row["id"])),
                )
                tot_paid = round(tot_paid + amt, 2)
                tot_prin = round(tot_prin + pp, 2)
                tot_int = round(tot_int + ip, 2)
                rem_cur = rem_after
            rem_bal = round(max(0.0, rem_cur), 2)
            if rem_bal <= 0.01 and req_status == "Active":
                req_status = "Completed"
            elif rem_bal > 0.01 and req_status == "Completed" and status is None:
                req_status = "Active"

        conn.execute(
            """
            UPDATE salary_loans
               SET emp_id = ?, employee_name = ?, company = ?, branch = ?,
                   principal = ?, interest_type = ?, interest_rate = ?, tenure_months = ?,
                   emi_amount = ?, start_date = ?, total_paid = ?, total_principal_paid = ?,
                   total_interest_paid = ?, remaining_principal = ?, status = ?, remarks = ?, updated_at = ?
             WHERE id = ?
            """,
            (
                new_eid, new_name, new_comp, new_br,
                new_pri, new_itype, new_rate, new_ten,
                new_emi, new_sd, tot_paid, tot_prin,
                tot_int, rem_bal, req_status, new_remk, now_iso, lid,
            ),
        )
        conn.commit()
        row = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        return dict(row) if row else {}
    finally:
        conn.close()


def recalculate_all_salary_loans(db_file: Path | None = None) -> dict[str, object]:
    """Recalculate all salary loans: replay payment splits, normalize 0% interest, and update balances/statuses."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loans = conn.execute("SELECT * FROM salary_loans ORDER BY id").fetchall()
        now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
        tot_loans = 0
        tot_pays = 0
        bal_changed = 0
        completed_cnt = 0
        for loan in loans:
            lid = int(loan["id"])
            tot_loans += 1
            pri = round(float(loan["principal"] or 0.0), 2)
            rate = round(max(0.0, float(loan["interest_rate"] or 0.0)), 4)
            itype = str(loan["interest_type"] or "none").strip().lower()
            if itype not in ("none", "flat", "reducing") or rate <= 0.0:
                rate = 0.0
                itype = "none"
            old_rem = round(float(loan["remaining_principal"] or 0.0), 2)
            old_st = str(loan["status"] or "Active").strip()

            pays = conn.execute(
                "SELECT id, amount_paid FROM salary_loan_payments WHERE loan_id = ? ORDER BY month_number, id",
                (lid,),
            ).fetchall()
            rem_cur = pri
            tot_paid = 0.0
            tot_prin = 0.0
            tot_int = 0.0
            for p_row in pays:
                tot_pays += 1
                amt = float(p_row["amount_paid"] or 0.0)
                ip, pp, rem_after = calc_loan_payment_split(amt, rem_cur, pri, rate, itype)
                conn.execute(
                    "UPDATE salary_loan_payments SET interest_paid = ?, principal_paid = ?, remaining_principal = ? WHERE id = ?",
                    (ip, pp, rem_after, int(p_row["id"])),
                )
                tot_paid = round(tot_paid + amt, 2)
                tot_prin = round(tot_prin + pp, 2)
                tot_int = round(tot_int + ip, 2)
                rem_cur = rem_after
            rem_bal = round(max(0.0, rem_cur), 2)
            new_st = "Completed" if (rem_bal <= 0.01 and old_st == "Active") else old_st
            if new_st == "Completed" and old_st != "Completed":
                completed_cnt += 1
            if abs(rem_bal - old_rem) > 0.01:
                bal_changed += 1
            conn.execute(
                """
                UPDATE salary_loans
                   SET interest_type = ?, interest_rate = ?, total_paid = ?,
                       total_principal_paid = ?, total_interest_paid = ?,
                       remaining_principal = ?, status = ?, updated_at = ?
                 WHERE id = ?
                """,
                (itype, rate, tot_paid, tot_prin, tot_int, rem_bal, new_st, now_iso, lid),
            )
        conn.commit()
        return {
            "total_loans": tot_loans,
            "payments_recalculated": tot_pays,
            "balances_updated": bal_changed,
            "newly_completed": completed_cnt,
        }
    finally:
        conn.close()


def topup_or_reschedule_salary_loan(
    loan_id: int,
    topup_amount: float = 0.0,
    new_tenure_months: int | None = None,
    new_emi: float | None = None,
    reason: str = "",
    updated_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Add top-up principal and/or reschedule remaining tenure & EMI while keeping payment history."""
    lid = int(loan_id)
    topup = round(max(0.0, float(topup_amount or 0.0)), 2)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    today_s = dt_mod.date.today().isoformat()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        if not loan:
            raise ValueError(f"Loan #{lid} not found.")
        old_pri = float(loan["principal"] or 0.0)
        old_rem = float(loan["remaining_principal"] or 0.0)
        old_ten = int(loan["tenure_months"] or 12)
        rate = float(loan["interest_rate"] or 0.0)
        itype = str(loan["interest_type"] or "reducing")
        paid_cnt = int(conn.execute("SELECT COUNT(*) FROM salary_loan_payments WHERE loan_id = ?", (lid,)).fetchone()[0] or 0)

        new_pri = round(old_pri + topup, 2)
        new_rem = round(old_rem + topup, 2)
        ten_val = int(new_tenure_months) if (new_tenure_months is not None and int(new_tenure_months) > 0) else old_ten
        rem_months = max(1, ten_val - paid_cnt) if new_tenure_months is None else max(1, int(new_tenure_months))
        if new_emi is not None and float(new_emi) > 0:
            emi_val = round(float(new_emi), 2)
        else:
            emi_val = calc_loan_emi(new_rem, rate, rem_months, itype) if new_rem > 0 else float(loan["emi_amount"] or 0.0)

        audit_note = f"[{today_s} {(updated_by or 'HR')}]"
        if topup > 0:
            audit_note += f" TopUp +{topup:,.2f}"
        if new_tenure_months is not None:
            audit_note += f" Tenure->{ten_val}m"
        audit_note += f" NewEMI={emi_val:,.2f}"
        if reason.strip():
            audit_note += f" ({reason.strip()})"
        prev_remk = str(loan["remarks"] or "").strip()
        comb_remk = f"{prev_remk} | {audit_note}".strip(" |") if prev_remk else audit_note
        new_st = "Active" if new_rem > 0.01 else str(loan["status"] or "Completed")

        conn.execute(
            """
            UPDATE salary_loans
               SET principal = ?, remaining_principal = ?, tenure_months = ?,
                   emi_amount = ?, status = ?, remarks = ?, updated_at = ?
             WHERE id = ?
            """,
            (new_pri, new_rem, max(old_ten, ten_val) if topup > 0 else ten_val, emi_val, new_st, comb_remk, now_iso, lid),
        )
        conn.commit()
        return {
            "loan_id": lid,
            "new_principal": new_pri,
            "new_remaining": new_rem,
            "new_emi": emi_val,
            "tenure_months": max(old_ten, ten_val) if topup > 0 else ten_val,
            "status": new_st,
        }
    finally:
        conn.close()


def get_employee_loan_summary(
    status: str = "Active",
    company: str = "ALL",
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Aggregate loan counts, disbursed principal, paid, monthly EMI, and balance per employee."""
    loans = list_salary_loans(status=status, company=company, db_file=db_file)
    by_emp: dict[str, dict[str, object]] = {}
    for ln in loans:
        eid = str(ln.get("emp_id") or "").strip()
        nm = str(ln.get("employee_name") or "").strip()
        key = (eid.upper() if eid else nm.upper())
        agg = by_emp.setdefault(key, {
            "emp_id": eid,
            "employee_name": nm,
            "company": str(ln.get("company") or ""),
            "loan_count": 0,
            "total_principal": 0.0,
            "total_paid": 0.0,
            "total_emi": 0.0,
            "total_remaining": 0.0,
        })
        agg["loan_count"] = int(agg["loan_count"]) + 1
        agg["total_principal"] = round(float(agg["total_principal"]) + float(ln.get("principal") or 0.0), 2)
        agg["total_paid"] = round(float(agg["total_paid"]) + float(ln.get("total_paid") or 0.0), 2)
        if str(ln.get("status") or "") == "Active":
            agg["total_emi"] = round(float(agg["total_emi"]) + float(ln.get("emi_amount") or 0.0), 2)
        agg["total_remaining"] = round(float(agg["total_remaining"]) + float(ln.get("remaining_principal") or 0.0), 2)
    return sorted(by_emp.values(), key=lambda x: float(x["total_remaining"]), reverse=True)


def get_ff_settlement_checklist(emp_id: str, db_file: Path | None = None) -> dict[str, object]:
    """Return Full & Final (F&F) clearance summary for an employee."""
    eid = str(emp_id or "").strip()
    eid_norm = eid.upper().lstrip("0") or "0"
    active_loans = get_active_loans_for_employee(eid, db_file=db_file)
    if not active_loans and eid_norm != eid.upper():
        active_loans = get_active_loans_for_employee(eid_norm, db_file=db_file)
    loan_bal = round(sum(float(x.get("remaining_principal") or 0.0) for x in active_loans), 2)

    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        # Pending Comp-OFFs
        co_row = conn.execute(
            """
            SELECT COUNT(*), COALESCE(SUM(available_qty), 0)
              FROM comp_off_register
             WHERE (UPPER(TRIM(emp_id)) = ? OR LTRIM(UPPER(TRIM(emp_id)), '0') = ?)
               AND LOWER(status) IN ('active', 'pending', 'available')
            """,
            (eid.upper(), eid_norm),
        ).fetchone()
        co_cnt = int(co_row[0] or 0) if co_row else 0
        co_days = round(float(co_row[1] or 0.0), 2) if co_row else 0.0

        # Documents stored
        doc_rows = conn.execute(
            """
            SELECT doc_type, file_name
              FROM hr_employee_documents
             WHERE UPPER(TRIM(emp_id)) = ? OR LTRIM(UPPER(TRIM(emp_id)), '0') = ?
             ORDER BY uploaded_at DESC
            """,
            (eid.upper(), eid_norm),
        ).fetchall()
        doc_types = sorted({str(r["doc_type"]) for r in doc_rows})

        # Latest attendance month payable days
        ym_row = conn.execute(
            """
            SELECT year, month FROM attendance_records
             WHERE UPPER(TRIM(emp_id)) = ? OR LTRIM(UPPER(TRIM(emp_id)), '0') = ?
             ORDER BY year DESC, month DESC LIMIT 1
            """,
            (eid.upper(), eid_norm),
        ).fetchone()
        last_ym = ""
        last_payable = 0.0
        if ym_row:
            yr_l, mo_l = int(ym_row["year"]), int(ym_row["month"])
            last_ym = f"{yr_l:04d}-{mo_l:02d}"
            st_rows = conn.execute(
                """
                SELECT UPPER(TRIM(status)) AS st FROM attendance_records
                 WHERE (UPPER(TRIM(emp_id)) = ? OR LTRIM(UPPER(TRIM(emp_id)), '0') = ?)
                   AND year = ? AND month = ?
                """,
                (eid.upper(), eid_norm, yr_l, mo_l),
            ).fetchall()
            for sr in st_rows:
                st_c = str(sr["st"] or "")
                if st_c in ("P", "LM", "EG", "WFH", "CO", "WO", "PH", "PW", "HW", "L"):
                    last_payable += 1.0
                elif st_c in ("HD", "COHD", "QD"):
                    last_payable += 0.5
    finally:
        conn.close()

    return {
        "emp_id": eid,
        "active_loan_count": len(active_loans),
        "active_loan_balance": loan_bal,
        "active_loans": active_loans,
        "pending_comp_off_count": co_cnt,
        "pending_comp_off_days": co_days,
        "doc_count": len(doc_rows),
        "doc_types": doc_types,
        "last_att_ym": last_ym,
        "last_payable_days": round(last_payable, 2),
    }



def generate_loan_amortization_schedule(
    principal: float,
    annual_rate: float,
    tenure_months: int,
    interest_type: str = "reducing",
    start_date: str = "",
) -> list[dict[str, object]]:
    """Build a full month-by-month repayment schedule for a salary loan."""
    p = max(0.0, float(principal or 0.0))
    n = max(1, int(tenure_months or 1))
    r_ann = max(0.0, float(annual_rate or 0.0))
    itype = (interest_type or "reducing").strip().lower()
    emi = calc_loan_emi(p, r_ann, n, itype)
    mr = r_ann / 12.0 / 100.0
    try:
        base_dt = dt_mod.date.fromisoformat((start_date or "").strip()[:10])
    except Exception:
        base_dt = dt_mod.date.today()

    rem = p
    sched: list[dict[str, object]] = []
    for m in range(1, n + 1):
        # Advance month cleanly
        yr_m = base_dt.year + (base_dt.month - 1 + m - 1) // 12
        mo_m = (base_dt.month - 1 + m - 1) % 12 + 1
        due_dt = dt_mod.date(yr_m, mo_m, min(base_dt.day, 28)).isoformat()
        if itype == "none" or r_ann <= 0:
            ip = 0.0
        elif itype == "flat":
            ip = round(p * mr, 2)
        else:
            ip = round(rem * mr, 2)
        pp = round(min(rem, max(0.0, emi - ip)), 2) if m < n else round(rem, 2)
        pay_amt = round(pp + ip, 2)
        rem = round(max(0.0, rem - pp), 2)
        sched.append({
            "month_number": m,
            "due_date": due_dt,
            "emi": pay_amt,
            "interest": ip,
            "principal": pp,
            "remaining": rem,
        })
    return sched


def get_active_loans_for_employee(emp_id: str, db_file: Path | None = None) -> list[dict[str, object]]:
    eid = str(emp_id or "").strip()
    if not eid:
        return []
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT * FROM salary_loans WHERE emp_id = ? AND status = 'Active' AND remaining_principal > 0.01",
            (eid,),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def foreclose_salary_loan(
    loan_id: int,
    settlement_amount: float | None = None,
    settlement_date: str = "",
    remarks: str = "Foreclosed / Full Settlement",
    created_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Close an active loan in full (records final settlement payment and sets remaining=0, status='Completed')."""
    lid = int(loan_id)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    dt_rec = (settlement_date or dt_mod.date.today().isoformat()).strip()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        if not loan:
            raise ValueError(f"Loan #{lid} not found.")
        rem = round(float(loan["remaining_principal"] or 0.0), 2)
        if rem <= 0.01:
            raise ValueError(f"Loan #{lid} is already settled.")
        pay_amt = round(float(settlement_amount) if settlement_amount is not None else rem, 2)
        if pay_amt < rem:
            raise ValueError(f"Settlement amount ({pay_amt:,.2f}) cannot be less than remaining principal ({rem:,.2f}).")
        ip = round(max(0.0, pay_amt - rem), 2)
        pp = rem
        max_mo = int(conn.execute("SELECT COALESCE(MAX(month_number), 0) FROM salary_loan_payments WHERE loan_id = ?", (lid,)).fetchone()[0] or 0)
        mo = max_mo + 1
        conn.execute(
            """
            INSERT INTO salary_loan_payments (
                loan_id, month_number, amount_paid, date_received,
                interest_paid, principal_paid, remaining_principal,
                remarks, created_by, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, 0, ?, ?, ?)
            """,
            (lid, mo, pay_amt, dt_rec, ip, pp, (remarks or "Foreclosed").strip(), (created_by or "").strip(), now_iso),
        )
        conn.execute(
            """
            UPDATE salary_loans
               SET total_paid = total_paid + ?,
                   total_principal_paid = total_principal_paid + ?,
                   total_interest_paid = total_interest_paid + ?,
                   remaining_principal = 0,
                   status = 'Completed',
                   updated_at = ?
             WHERE id = ?
            """,
            (pay_amt, pp, ip, now_iso, lid),
        )
        conn.commit()
        return {"loan_id": lid, "settlement_amount": pay_amt, "interest_paid": ip, "principal_paid": pp, "status": "Completed"}
    finally:
        conn.close()


def undo_last_salary_loan_payment(loan_id: int, db_file: Path | None = None) -> dict[str, object]:
    """Reverse the latest payment for a loan and recalculate balances & status."""
    lid = int(loan_id)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loan = conn.execute("SELECT * FROM salary_loans WHERE id = ?", (lid,)).fetchone()
        if not loan:
            raise ValueError(f"Loan #{lid} not found.")
        last_p = conn.execute(
            "SELECT * FROM salary_loan_payments WHERE loan_id = ? ORDER BY month_number DESC, id DESC LIMIT 1",
            (lid,),
        ).fetchone()
        if not last_p:
            raise ValueError(f"No payments recorded for Loan #{lid}.")
        conn.execute("DELETE FROM salary_loan_payments WHERE id = ?", (int(last_p["id"]),))
        agg = conn.execute(
            """
            SELECT COALESCE(SUM(amount_paid), 0), COALESCE(SUM(principal_paid), 0), COALESCE(SUM(interest_paid), 0)
              FROM salary_loan_payments WHERE loan_id = ?
            """,
            (lid,),
        ).fetchone()
        tot_paid = round(float(agg[0] or 0.0), 2)
        tot_prin = round(float(agg[1] or 0.0), 2)
        tot_int = round(float(agg[2] or 0.0), 2)
        new_rem = round(max(0.0, float(loan["principal"] or 0.0) - tot_prin), 2)
        new_status = "Completed" if new_rem <= 0.01 else "Active"
        conn.execute(
            """
            UPDATE salary_loans
               SET total_paid = ?, total_principal_paid = ?, total_interest_paid = ?,
                   remaining_principal = ?, status = ?, updated_at = ?
             WHERE id = ?
            """,
            (tot_paid, tot_prin, tot_int, new_rem, new_status, now_iso, lid),
        )
        conn.commit()
        return {"loan_id": lid, "undone_month": int(last_p["month_number"]), "undone_amount": float(last_p["amount_paid"]), "remaining_principal": new_rem, "status": new_status}
    finally:
        conn.close()


def _norm_ym(val: str) -> str:
    """Normalize a date or year-month string to 'YYYY-MM'."""
    s = (val or "").strip()
    if len(s) >= 7 and s[4] == "-" and s[:4].isdigit() and s[5:7].isdigit():
        return f"{int(s[:4]):04d}-{int(s[5:7]):02d}"
    for fmt in ("%d-%b-%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%b-%Y", "%B %Y"):
        try:
            d = dt_mod.datetime.strptime(s, fmt)
            return f"{d.year:04d}-{d.month:02d}"
        except ValueError:
            pass
    today = dt_mod.date.today()
    return f"{today.year:04d}-{today.month:02d}"


def set_salary_loan_emi_override(
    loan_id: int,
    year_month: str,
    override_emi: float,
    reason: str = "",
    updated_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Save or update a per-month manual EMI override (0 = skip / moratorium)."""
    lid = int(loan_id)
    ym = _norm_ym(year_month)
    amt = round(max(0.0, float(override_emi)), 2)
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO salary_loan_emi_overrides (loan_id, year_month, override_emi, reason, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(loan_id, year_month) DO UPDATE SET
                override_emi = excluded.override_emi,
                reason = excluded.reason,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
            """,
            (lid, ym, amt, (reason or "").strip(), (updated_by or "").strip(), now_iso),
        )
        conn.commit()
        return {"loan_id": lid, "year_month": ym, "override_emi": amt, "reason": (reason or "").strip(), "updated_at": now_iso}
    finally:
        conn.close()


def delete_salary_loan_emi_override(
    loan_id: int,
    year_month: str,
    db_file: Path | None = None,
) -> int:
    """Remove a per-month EMI override so the loan reverts to its default EMI."""
    lid = int(loan_id)
    ym = _norm_ym(year_month)
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            "DELETE FROM salary_loan_emi_overrides WHERE loan_id = ? AND year_month = ?",
            (lid, ym),
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def list_salary_loan_emi_overrides(
    loan_id: int | None = None,
    year_month: str = "",
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """List saved per-month EMI overrides / skip months."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wheres: list[str] = []
        args: list[object] = []
        if loan_id is not None:
            wheres.append("loan_id = ?")
            args.append(int(loan_id))
        if year_month:
            wheres.append("year_month = ?")
            args.append(_norm_ym(year_month))
        wsql = f"WHERE {' AND '.join(wheres)}" if wheres else ""
        rows = conn.execute(
            f"SELECT * FROM salary_loan_emi_overrides {wsql} ORDER BY year_month ASC, loan_id ASC",
            args,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_effective_loan_emi(
    loan_row: dict[str, object],
    year_month: str,
    db_file: Path | None = None,
) -> tuple[float, bool, str]:
    """Return (effective_emi, is_override, reason) for a loan in the given YYYY-MM."""
    ym = _norm_ym(year_month)
    lid = int(loan_row["id"])
    rem = float(loan_row.get("remaining_principal") or 0.0)
    ovrs = list_salary_loan_emi_overrides(loan_id=lid, year_month=ym, db_file=db_file)
    if ovrs:
        amt = round(max(0.0, float(ovrs[0].get("override_emi") or 0.0)), 2)
        rsn = str(ovrs[0].get("reason") or "").strip()
        if amt > 0 and str(loan_row.get("interest_type") or "") == "none":
            amt = round(min(amt, rem), 2)
        return amt, True, rsn
    base_emi = float(loan_row.get("emi_amount") or 0.0)
    if str(loan_row.get("interest_type") or "") == "none":
        base_emi = round(min(base_emi, rem), 2)
    return round(max(0.0, base_emi), 2), False, ""


def get_employee_loan_deductions_for_month(
    year: int,
    month: int,
    db_file: Path | None = None,
) -> dict[str, float]:
    """Return {emp_id: total_loan_deduction} for (year, month).

    Uses actually posted payments in that YYYY-MM if present for a loan;
    otherwise uses the planned effective EMI (respecting per-month overrides / skip months)
    for Active loans whose start_date is on or before the end of that month.
    """
    ym = f"{int(year):04d}-{int(month):02d}"
    import calendar as _cal
    last_day = _cal.monthrange(int(year), int(month))[1]
    end_iso = f"{ym}-{last_day:02d}"

    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        loans = [dict(r) for r in conn.execute("SELECT * FROM salary_loans").fetchall()]
        pay_rows = conn.execute(
            "SELECT loan_id, amount_paid FROM salary_loan_payments WHERE substr(date_received, 1, 7) = ?",
            (ym,),
        ).fetchall()
        posted_by_loan: dict[int, float] = {}
        for pr in pay_rows:
            lid_p = int(pr["loan_id"])
            posted_by_loan[lid_p] = round(posted_by_loan.get(lid_p, 0.0) + float(pr["amount_paid"] or 0.0), 2)
        ovr_rows = conn.execute(
            "SELECT loan_id, override_emi FROM salary_loan_emi_overrides WHERE year_month = ?",
            (ym,),
        ).fetchall()
        ovr_by_loan = {int(r["loan_id"]): float(r["override_emi"] or 0.0) for r in ovr_rows}
    finally:
        conn.close()

    ded_map: dict[str, float] = {}
    for ln in loans:
        eid = str(ln.get("emp_id") or "").strip()
        if not eid:
            continue
        lid = int(ln["id"])
        amt = 0.0
        if lid in posted_by_loan:
            amt = posted_by_loan[lid]
        elif str(ln.get("status") or "") == "Active" and float(ln.get("remaining_principal") or 0.0) > 0.01:
            sd = str(ln.get("start_date") or "").strip()[:10]
            if sd and sd > end_iso:
                continue
            if lid in ovr_by_loan:
                amt = round(max(0.0, ovr_by_loan[lid]), 2)
            else:
                emi = float(ln.get("emi_amount") or 0.0)
                rem = float(ln.get("remaining_principal") or 0.0)
                amt = round(min(emi, rem) if str(ln.get("interest_type") or "") == "none" else emi, 2)
        if amt > 0:
            # Key by stripped raw ID and normalized stripped-leading-zero form
            key_u = eid.upper()
            ded_map[key_u] = round(ded_map.get(key_u, 0.0) + amt, 2)
            norm_k = key_u.lstrip("0") or "0"
            if norm_k != key_u:
                ded_map[norm_k] = round(ded_map.get(norm_k, 0.0) + amt, 2)
    return ded_map


def get_salary_loan_alerts(
    year: int | None = None,
    month: int | None = None,
    lwp_threshold: int = 5,
    db_file: Path | None = None,
) -> dict[str, list[dict[str, object]]]:
    """Compute aging & overdue alerts for Active salary loans:
    - missed: loans behind schedule relative to start_date (excluding explicit skip overrides)
    - lwp_leave: active loans whose employee has >= lwp_threshold A/L days in the target month
    - closing_soon: active loans with <= 2 remaining EMIs
    """
    today = dt_mod.date.today()
    t_yr = int(year or today.year)
    t_mo = int(month or today.month)

    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        active_loans = [
            dict(r) for r in conn.execute(
                "SELECT * FROM salary_loans WHERE status = 'Active' AND remaining_principal > 0.01 ORDER BY id DESC"
            ).fetchall()
        ]
        pays_by_loan: dict[int, list[dict[str, object]]] = {}
        for pr in conn.execute("SELECT * FROM salary_loan_payments ORDER BY month_number ASC").fetchall():
            pays_by_loan.setdefault(int(pr["loan_id"]), []).append(dict(pr))
        skips_by_loan: dict[int, set[str]] = {}
        for ov in conn.execute("SELECT loan_id, year_month FROM salary_loan_emi_overrides WHERE override_emi <= 0").fetchall():
            skips_by_loan.setdefault(int(ov["loan_id"]), set()).add(str(ov["year_month"]))

        # Find latest attendance month if not explicitly given
        if year is None or month is None:
            ym_row = conn.execute(
                "SELECT year, month FROM attendance_records ORDER BY year DESC, month DESC LIMIT 1"
            ).fetchone()
            if ym_row:
                t_yr, t_mo = int(ym_row["year"]), int(ym_row["month"])

        att_counts: dict[str, dict[str, int]] = {}
        for ar in conn.execute(
            """
            SELECT emp_id, UPPER(TRIM(status)) AS st, COUNT(*) AS cnt
              FROM attendance_records
             WHERE year = ? AND month = ? AND UPPER(TRIM(status)) IN ('A', 'L')
             GROUP BY emp_id, UPPER(TRIM(status))
            """,
            (t_yr, t_mo),
        ).fetchall():
            ek = str(ar["emp_id"] or "").strip().upper()
            d_c = att_counts.setdefault(ek, {"A": 0, "L": 0})
            d_c[str(ar["st"])] = int(ar["cnt"])
            nk = ek.lstrip("0") or "0"
            if nk != ek:
                att_counts[nk] = d_c
    finally:
        conn.close()

    missed: list[dict[str, object]] = []
    lwp_leave: list[dict[str, object]] = []
    closing_soon: list[dict[str, object]] = []

    for ln in active_loans:
        lid = int(ln["id"])
        eid = str(ln.get("emp_id") or "").strip()
        nm = str(ln.get("employee_name") or "")
        comp = str(ln.get("company") or "")
        rem = float(ln.get("remaining_principal") or 0.0)
        emi = float(ln.get("emi_amount") or 0.0)
        pays = pays_by_loan.get(lid, [])
        paid_cnt = len(pays)
        last_paid = str(pays[-1].get("date_received") or "") if pays else ""
        skips = skips_by_loan.get(lid, set())

        # 1. Missed / overdue months calculation
        sd_str = str(ln.get("start_date") or "").strip()[:10]
        try:
            sd = dt_mod.date.fromisoformat(sd_str)
        except ValueError:
            sd = today
        if sd <= today:
            months_elapsed = (today.year - sd.year) * 12 + (today.month - sd.month) + 1
            # Cap at tenure so completed-tenure overdue loans don't inflate endlessly
            months_elapsed = min(months_elapsed, max(1, int(ln.get("tenure_months") or months_elapsed)))
            # Count skip months within [sd, today]
            sd_ym = f"{sd.year:04d}-{sd.month:02d}"
            td_ym = f"{today.year:04d}-{today.month:02d}"
            skip_in_range = sum(1 for ym_s in skips if sd_ym <= ym_s <= td_ym)
            expected = max(0, months_elapsed - skip_in_range)
            if expected > paid_cnt:
                missed.append({
                    "id": lid, "emp_id": eid, "employee_name": nm, "company": comp,
                    "expected_months": expected, "paid_months": paid_cnt,
                    "skipped_months": skip_in_range, "missed_count": expected - paid_cnt,
                    "remaining_principal": round(rem, 2), "emi_amount": round(emi, 2),
                    "last_paid_date": last_paid,
                })

        # 2. Long Leave / Absent (LWP risk)
        ek = eid.upper()
        ac = att_counts.get(ek) or att_counts.get(ek.lstrip("0") or "0")
        if ac:
            tot_al = ac.get("A", 0) + ac.get("L", 0)
            if tot_al >= lwp_threshold:
                lwp_leave.append({
                    "id": lid, "emp_id": eid, "employee_name": nm, "company": comp,
                    "year_month": f"{t_yr:04d}-{t_mo:02d}",
                    "absent_days": ac.get("A", 0), "leave_days": ac.get("L", 0),
                    "total_al": tot_al, "remaining_principal": round(rem, 2), "emi_amount": round(emi, 2),
                })

        # 3. Closing soon (<= 2 EMIs remaining)
        if emi > 0:
            est_emis = round(rem / emi, 2)
            if est_emis <= 2.05:
                closing_soon.append({
                    "id": lid, "emp_id": eid, "employee_name": nm, "company": comp,
                    "remaining_principal": round(rem, 2), "emi_amount": round(emi, 2),
                    "est_emis_left": max(1, int(-(-rem // emi))) if rem > 0 else 0,
                    "paid_months": paid_cnt, "tenure_months": int(ln.get("tenure_months") or 0),
                })

    return {"missed": missed, "lwp_leave": lwp_leave, "closing_soon": closing_soon, "att_ym": f"{t_yr:04d}-{t_mo:02d}"}


def log_app_error(context: str, exc: BaseException | str) -> str:
    """Append an error entry to the rotating local error log (%LOCALAPPDATA%\\AttendanceGen\\error.log)."""
    try:
        log_dir = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "AttendanceGen"
        log_dir.mkdir(parents=True, exist_ok=True)
        log_file = log_dir / "error.log"
        if log_file.exists() and log_file.stat().st_size > 1_048_576:
            old_f = log_dir / "error.log.old"
            if old_f.exists():
                old_f.unlink()
            log_file.replace(old_f)
        ts = dt_mod.datetime.now().isoformat(timespec="seconds")
        entry = f"[{ts}] {context}: {exc}\n"
        with log_file.open("a", encoding="utf-8", errors="replace") as fh:
            fh.write(entry)
        return str(log_file)
    except Exception:
        return ""


def acquire_action_lock(
    action_key: str,
    user_name: str = "User",
    ttl_seconds: int = 300,
    db_file: Path | None = None,
) -> tuple[bool, str]:
    """Try to acquire a lightweight advisory lock in shared DB to warn on simultaneous Nextcloud edits."""
    import socket as _sock
    now_ts = time.time()
    now_iso = dt_mod.datetime.now().isoformat(timespec="seconds")
    host = _sock.gethostname()
    uname = (user_name or "User").strip()
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT locked_by, host_name, locked_at, expires_at FROM app_locks WHERE action_key = ?",
            (action_key,),
        ).fetchone()
        if row and float(row[3] or 0) > now_ts and not (str(row[0]) == uname and str(row[1]) == host):
            return False, f"Currently in use by {row[0]} ({row[1]}) since {row[2]}"
        conn.execute(
            """
            INSERT INTO app_locks (action_key, locked_by, host_name, locked_at, expires_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(action_key) DO UPDATE SET
                locked_by = excluded.locked_by,
                host_name = excluded.host_name,
                locked_at = excluded.locked_at,
                expires_at = excluded.expires_at
            """,
            (action_key, uname, host, now_iso, now_ts + max(30, int(ttl_seconds))),
        )
        conn.commit()
        return True, ""
    except Exception as exc:
        log_app_error(f"acquire_action_lock({action_key})", exc)
        return True, ""
    finally:
        conn.close()


def release_action_lock(action_key: str, user_name: str = "", db_file: Path | None = None) -> None:
    """Release an advisory action lock."""
    conn = get_connection(db_file)
    try:
        if user_name:
            conn.execute("DELETE FROM app_locks WHERE action_key = ? AND locked_by = ?", (action_key, user_name.strip()))
        else:
            conn.execute("DELETE FROM app_locks WHERE action_key = ?", (action_key,))
        conn.commit()
    except Exception as exc:
        log_app_error(f"release_action_lock({action_key})", exc)
    finally:
        conn.close()


def has_loan_payment_for_month(loan_id: int, year_month: str, db_file: Path | None = None) -> bool:
    """Return True if a payment is already recorded for (loan_id, YYYY-MM)."""
    ym = _norm_ym(year_month)
    conn = get_connection(db_file)
    try:
        row = conn.execute(
            "SELECT 1 FROM salary_loan_payments WHERE loan_id = ? AND substr(date_received, 1, 7) = ? LIMIT 1",
            (int(loan_id), ym),
        ).fetchone()
        return row is not None
    finally:
        conn.close()


def post_monthly_loan_deductions(
    date_received: str = "",
    company: str = "ALL",
    created_by: str = "",
    allow_duplicate_month: bool = False,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Post one EMI installment for every currently Active loan matching the company filter (respects per-month overrides/skips and duplicate YYYY-MM guard)."""
    dt_rec = (date_received or dt_mod.date.today().isoformat()).strip()
    ym = _norm_ym(dt_rec)
    loans = list_salary_loans(status="Active", company=company, db_file=db_file)
    posted = 0
    skipped = 0
    dup_skipped = 0
    total_amt = 0.0
    errors: list[str] = []
    for ln in loans:
        lid = int(ln["id"])
        rem = float(ln.get("remaining_principal") or 0.0)
        if rem <= 0.01:
            continue
        if not allow_duplicate_month and has_loan_payment_for_month(lid, ym, db_file=db_file):
            dup_skipped += 1
            continue
        pay_amt, is_ovr, rsn = get_effective_loan_emi(ln, ym, db_file=db_file)
        if pay_amt <= 0:
            skipped += 1
            continue
        pays = list_salary_loan_payments(lid, db_file=db_file)
        next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
        note = f"Monthly payroll deduction ({ym})"
        if is_ovr:
            note += f" [Override{': ' + rsn if rsn else ''}]"
        try:
            record_salary_loan_payment(
                loan_id=lid, month_number=next_mo, amount_paid=pay_amt,
                date_received=dt_rec, remarks=note,
                created_by=created_by, db_file=db_file,
            )
            posted += 1
            total_amt = round(total_amt + pay_amt, 2)
        except Exception as exc:
            errors.append(f"#{lid} ({ln.get('employee_name')}): {exc}")
    return {"posted": posted, "skipped": skipped, "dup_skipped": dup_skipped, "total_amount": total_amt, "errors": errors}


# ---------------------------------------------------------------------------
# Candidate Onboarding Link & Review Queue
# ---------------------------------------------------------------------------
def create_candidate_onboarding_invite(
    candidate_name: str = "",
    email: str = "",
    mobile: str = "",
    created_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Create a unique shareable candidate onboarding token."""
    import secrets
    token = secrets.token_urlsafe(24)
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(
            """
            INSERT INTO candidate_onboarding_submissions
                (token, candidate_name, email, mobile, status, created_by)
            VALUES (?, ?, ?, ?, 'Pending Link', ?)
            """,
            (token, (candidate_name or "").strip(), (email or "").strip(), (mobile or "").strip(), (created_by or "").strip()),
        )
        conn.commit()
        row = conn.execute("SELECT * FROM candidate_onboarding_submissions WHERE id = ?", (cur.lastrowid,)).fetchone()
        return dict(row) if row else {"id": cur.lastrowid, "token": token}
    finally:
        conn.close()


def get_candidate_onboarding_by_token(token: str, db_file: Path | None = None) -> dict[str, object] | None:
    """Fetch a candidate onboarding record by its shareable token."""
    tok = (token or "").strip()
    if not tok:
        return None
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM candidate_onboarding_submissions WHERE token = ?", (tok,)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def submit_candidate_onboarding(
    token: str,
    payload: dict[str, object],
    docs: list[dict[str, object]] | None = None,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Store candidate-submitted form JSON + optional uploaded docs for HR review."""
    tok = (token or "").strip()
    if not tok:
        raise ValueError("Missing onboarding token.")
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute(
            "SELECT id, status, created_at FROM candidate_onboarding_submissions WHERE token = ?",
            (tok,),
        ).fetchone()
        if not row:
            raise ValueError("Invalid or unrecognized onboarding link.")
        cur_status = str(row["status"] or "")
        if cur_status != "Pending Link":
            raise ValueError("This onboarding link has already been submitted.")
        created_s = str(row["created_at"] or "").strip()
        if created_s:
            try:
                created_dt = dt_mod.datetime.fromisoformat(created_s.replace(" ", "T")[:19])
                if (dt_mod.datetime.now() - created_dt).total_seconds() > 7 * 86400:
                    raise ValueError("This onboarding link has expired. Please request a new link from HR.")
            except ValueError as ve:
                if "expired" in str(ve).lower():
                    raise
        now_s = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cand_nm = str(payload.get("emp_name_aadhar") or payload.get("mis_name") or "").strip()
        cand_em = str(payload.get("email_personal") or payload.get("email_official") or payload.get("email") or "").strip()
        cand_mb = str(payload.get("mobile_personal") or payload.get("mobile_official") or "").strip()
        p_json = json.dumps(payload, ensure_ascii=False)
        d_json = json.dumps(docs or [], ensure_ascii=False)
        conn.execute(
            """
            UPDATE candidate_onboarding_submissions
            SET candidate_name = ?, email = ?, mobile = ?, status = 'Pending Review',
                payload_json = ?, docs_json = ?, submitted_at = ?
            WHERE token = ? AND status = 'Pending Link'
            """,
            (cand_nm, cand_em, cand_mb, p_json, d_json, now_s, tok),
        )
        conn.commit()
        out = conn.execute("SELECT * FROM candidate_onboarding_submissions WHERE token = ?", (tok,)).fetchone()
        return dict(out) if out else {"token": tok, "status": "Pending Review"}
    finally:
        conn.close()


def list_candidate_onboarding_submissions(status_filter: str = "ALL", db_file: Path | None = None) -> list[dict[str, object]]:
    """List candidate onboarding submissions ordered newest first."""
    sf = (status_filter or "ALL").strip()
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        if sf and sf.upper() != "ALL":
            rows = conn.execute(
                "SELECT * FROM candidate_onboarding_submissions WHERE status = ? ORDER BY id DESC",
                (sf,),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM candidate_onboarding_submissions ORDER BY id DESC").fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def mark_candidate_onboarding_status(
    sub_id: int,
    status: str,
    emp_id_assigned: str = "",
    reviewed_by: str = "",
    remarks: str = "",
    db_file: Path | None = None,
) -> None:
    """Update status (Approved / Rejected) of a candidate onboarding submission after HR review."""
    conn = get_connection(db_file)
    try:
        now_s = dt_mod.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn.execute(
            """
            UPDATE candidate_onboarding_submissions
            SET status = ?, emp_id_assigned = ?, reviewed_by = ?, reviewed_at = ?, remarks = ?
            WHERE id = ?
            """,
            (status, (emp_id_assigned or "").strip(), (reviewed_by or "").strip(), now_s, (remarks or "").strip(), int(sub_id)),
        )
        conn.commit()
    finally:
        conn.close()


def delete_candidate_onboarding_submission(sub_id: int, db_file: Path | None = None) -> None:
    """Delete a candidate onboarding submission."""
    conn = get_connection(db_file)
    try:
        conn.execute("DELETE FROM candidate_onboarding_submissions WHERE id = ?", (int(sub_id),))
        conn.commit()
    finally:
        conn.close()


def delete_master_employees_db(emp_ids: list[str], db_file: Path | None = None) -> int:
    """Permanently delete employee record(s) from master_employees and hr_master_details."""
    eids = [str(e).strip() for e in (emp_ids or []) if str(e).strip()]
    if not eids:
        return 0
    conn = get_connection(db_file)
    try:
        ph = ",".join("?" for _ in eids)
        c1 = conn.execute(f"DELETE FROM master_employees WHERE emp_id IN ({ph})", eids).rowcount
        c2 = conn.execute(f"DELETE FROM hr_master_details WHERE emp_id IN ({ph})", eids).rowcount
        conn.commit()
        return max(int(c1 or 0), int(c2 or 0))
    finally:
        conn.close()


# ------------------------------------------------------------------
# Shift / Time Slots & Roster
# ------------------------------------------------------------------
def seed_default_shift_definitions(db_file: Path | None = None) -> int:
    """Insert starter time slots if shift_master is currently empty."""
    conn = get_connection(db_file)
    try:
        cnt = int(conn.execute("SELECT COUNT(*) FROM shift_master").fetchone()[0] or 0)
        if cnt > 0:
            return 0
        now_s = dt_mod.datetime.now().isoformat(timespec="seconds")
        defaults = [
            ("TS1", "Morning 09:00 - 17:30", 540, 555, 1050, 510, 360, 210, 420, 0, 0, "#DCFCE7"),
            ("TS2", "General 09:30 - 18:00", 570, 585, 1080, 510, 360, 210, 420, 0, 0, "#DBEAFE"),
            ("TS3", "Late 10:00 - 18:30", 600, 615, 1110, 510, 360, 210, 420, 0, 0, "#FEF3C7"),
            ("TS4", "Afternoon 14:00 - 22:30", 840, 855, 1350, 510, 360, 210, 420, 0, 0, "#EDE9FE"),
            ("NIGHT", "Night 22:00 - 06:30", 1320, 1335, 390, 510, 360, 210, 420, 1, 0, "#E2E8F0"),
        ]
        conn.executemany(
            """
            INSERT OR IGNORE INTO shift_master (
                shift_code, shift_name, std_in, grace_upto, std_out,
                full_day_mins, early_going_mins, half_day_mins, wo_ph_full_day_mins,
                is_night_shift, no_late, color_hex, is_active, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
            """,
            [(*d, now_s) for d in defaults],
        )
        conn.commit()
        return len(defaults)
    finally:
        conn.close()


def list_shift_definitions(active_only: bool = False, db_file: Path | None = None) -> list[dict[str, object]]:
    """Return all shift/time-slot definitions ordered by shift_code."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        sql = "SELECT * FROM shift_master"
        if active_only:
            sql += " WHERE is_active = 1"
        sql += " ORDER BY shift_code"
        return [dict(r) for r in conn.execute(sql).fetchall()]
    finally:
        conn.close()


def upsert_shift_definition(
    shift_code: str,
    shift_name: str = "",
    std_in: int = 570,
    grace_upto: int = 585,
    std_out: int = 1080,
    full_day_mins: int = 510,
    early_going_mins: int = 360,
    half_day_mins: int = 210,
    wo_ph_full_day_mins: int = 420,
    is_night_shift: bool = False,
    no_late: bool = False,
    color_hex: str = "",
    is_active: bool = True,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Create or update a reusable shift/time-slot definition."""
    code = str(shift_code or "").strip().upper()
    if not code:
        raise ValueError("Shift / Time Slot Code is required.")
    if code == "WO":
        raise ValueError("'WO' is reserved for roster Weekly Off.")
    now_s = dt_mod.datetime.now().isoformat(timespec="seconds")
    conn = get_connection(db_file)
    try:
        conn.execute(
            """
            INSERT INTO shift_master (
                shift_code, shift_name, std_in, grace_upto, std_out,
                full_day_mins, early_going_mins, half_day_mins, wo_ph_full_day_mins,
                is_night_shift, no_late, color_hex, is_active, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(shift_code) DO UPDATE SET
                shift_name = excluded.shift_name,
                std_in = excluded.std_in,
                grace_upto = excluded.grace_upto,
                std_out = excluded.std_out,
                full_day_mins = excluded.full_day_mins,
                early_going_mins = excluded.early_going_mins,
                half_day_mins = excluded.half_day_mins,
                wo_ph_full_day_mins = excluded.wo_ph_full_day_mins,
                is_night_shift = excluded.is_night_shift,
                no_late = excluded.no_late,
                color_hex = excluded.color_hex,
                is_active = excluded.is_active,
                updated_at = excluded.updated_at
            """,
            (
                code, str(shift_name or "").strip(), int(std_in), int(grace_upto), int(std_out),
                int(full_day_mins), int(early_going_mins), int(half_day_mins), int(wo_ph_full_day_mins),
                1 if is_night_shift else 0, 1 if no_late else 0, str(color_hex or "").strip(),
                1 if is_active else 0, now_s,
            ),
        )
        conn.commit()
    finally:
        conn.close()
    return {
        "shift_code": code, "shift_name": str(shift_name or "").strip(),
        "std_in": int(std_in), "grace_upto": int(grace_upto), "std_out": int(std_out),
        "full_day_mins": int(full_day_mins), "early_going_mins": int(early_going_mins),
        "half_day_mins": int(half_day_mins), "wo_ph_full_day_mins": int(wo_ph_full_day_mins),
        "is_night_shift": bool(is_night_shift), "no_late": bool(no_late),
        "color_hex": str(color_hex or "").strip(), "is_active": bool(is_active),
    }


def delete_shift_definition(shift_code: str, db_file: Path | None = None) -> int:
    """Delete a shift definition by shift_code."""
    code = str(shift_code or "").strip().upper()
    if not code:
        return 0
    conn = get_connection(db_file)
    try:
        cnt = int(conn.execute("DELETE FROM shift_master WHERE shift_code = ?", (code,)).rowcount or 0)
        conn.commit()
        return cnt
    finally:
        conn.close()


def bulk_upsert_shift_roster(
    entries: list[dict[str, object]],
    overwrite: bool = True,
    updated_by: str = "",
    db_file: Path | None = None,
) -> dict[str, int]:
    """Bulk insert/update (emp_id, roster_date, shift_code) rows into shift_roster."""
    if not entries:
        return {"saved": 0, "skipped": 0}
    now_s = dt_mod.datetime.now().isoformat(timespec="seconds")
    by_s = str(updated_by or "").strip()
    saved = 0
    skipped = 0
    conn = get_connection(db_file)
    try:
        sql = (
            """
            INSERT INTO shift_roster (emp_id, roster_date, shift_code, remarks, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(emp_id, roster_date) DO UPDATE SET
                shift_code = excluded.shift_code,
                remarks = excluded.remarks,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
            """
            if overwrite
            else """
            INSERT OR IGNORE INTO shift_roster (emp_id, roster_date, shift_code, remarks, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """
        )
        for e in entries:
            eid = str(e.get("emp_id") or "").strip()
            rdate = str(e.get("roster_date") or "").strip()
            scode = str(e.get("shift_code") or "").strip().upper()
            rmk = str(e.get("remarks") or "").strip()
            if not eid or not rdate or not scode:
                skipped += 1
                continue
            cur = conn.execute(sql, (eid, rdate, scode, rmk, by_s, now_s))
            if int(cur.rowcount or 0) > 0:
                saved += 1
            else:
                skipped += 1
        conn.commit()
    finally:
        conn.close()
    return {"saved": saved, "skipped": skipped}


def delete_shift_roster_range(
    emp_ids: list[str] | None,
    from_date: str,
    to_date: str,
    db_file: Path | None = None,
) -> int:
    """Delete shift roster assignments in [from_date..to_date] (optionally filtered by emp_ids)."""
    conn = get_connection(db_file)
    try:
        eids = [str(e).strip() for e in (emp_ids or []) if str(e).strip()]
        if eids:
            ph = ",".join("?" for _ in eids)
            cur = conn.execute(
                f"DELETE FROM shift_roster WHERE roster_date BETWEEN ? AND ? AND emp_id IN ({ph})",
                [from_date, to_date, *eids],
            )
        else:
            cur = conn.execute(
                "DELETE FROM shift_roster WHERE roster_date BETWEEN ? AND ?",
                (from_date, to_date),
            )
        conn.commit()
        return int(cur.rowcount or 0)
    finally:
        conn.close()


def list_shift_roster(
    from_date: str | None = None,
    to_date: str | None = None,
    emp_ids: list[str] | None = None,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Query shift_roster rows filtered by date range and/or employee IDs."""
    conn = get_connection(db_file)
    conn.row_factory = sqlite3.Row
    try:
        wh: list[str] = []
        params: list[object] = []
        if from_date:
            wh.append("roster_date >= ?")
            params.append(from_date)
        if to_date:
            wh.append("roster_date <= ?")
            params.append(to_date)
        eids = [str(e).strip() for e in (emp_ids or []) if str(e).strip()]
        if eids:
            wh.append(f"emp_id IN ({','.join('?' for _ in eids)})")
            params.extend(eids)
        sql = "SELECT * FROM shift_roster"
        if wh:
            sql += " WHERE " + " AND ".join(wh)
        sql += " ORDER BY roster_date, emp_id"
        return [dict(r) for r in conn.execute(sql, params).fetchall()]
    finally:
        conn.close()


def load_shift_roster_map(
    from_date: str | None = None,
    to_date: str | None = None,
    db_file: Path | None = None,
) -> tuple[dict[str, dict[str, object]], dict[tuple[str, str], str]]:
    """Return (shift_defs_by_code, roster_map[(emp_id, YYYY-MM-DD) -> shift_code])."""
    try:
        defs = {str(d["shift_code"]).upper(): d for d in list_shift_definitions(active_only=False, db_file=db_file)}
        rows = list_shift_roster(from_date=from_date, to_date=to_date, db_file=db_file)
        rmap: dict[tuple[str, str], str] = {}
        for r in rows:
            eid = str(r.get("emp_id") or "").strip()
            rd = str(r.get("roster_date") or "").strip()
            sc = str(r.get("shift_code") or "").strip().upper()
            if eid and rd and sc:
                rmap[(eid, rd)] = sc
        return defs, rmap
    except Exception:
        return {}, {}
