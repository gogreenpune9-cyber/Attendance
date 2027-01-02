"""Core attendance calculation, Form J parsing, and Excel generation/update engine."""

from __future__ import annotations

import calendar
import datetime as dt_mod
import json
import os
import re
import shutil
import smtplib
import ssl
import tempfile
import urllib.error
import urllib.request
from email.message import EmailMessage
from pathlib import Path
from typing import Callable

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

try:
    import xlrd  # type: ignore
except ImportError:
    xlrd = None

from attendance_db import (
    add_comp_off,
    assign_company_in_master_db,
    auto_close_matching_deviations,
    backup_database_snapshot,
    consume_comp_off_row,
    create_company,
    extract_final_attendance_snapshot,
    get_comp_off_summary,
    get_company_codes,
    get_connection,
    get_db_left_ids,
    get_due_reviews_and_confirmations,
    get_employee_loan_deductions_for_month,
    get_final_attendance_snapshot_meta,
    get_final_spp_entries,
    is_month_locked,
    save_skipped_generation_employees,
    list_admin_audit_logs,
    list_available_months,
    list_comp_offs,
    list_hr_master_details,
    load_master_extra_from_db,
    log_sent_email,
    mask_pii_value,
    parse_months_input,
    query_proofs_for_months,
    remove_skipped_generation_employees,
    restore_comp_off_state,
    save_final_attendance_snapshot,
    set_hr_mail_action_state,
    snapshot_comp_off_state,
    upsert_attendance_rows,
    upsert_final_spp_entries,
    upsert_hr_master_details,
    upsert_master_employees,
)
from config_store import PolicyConfig
from efsr_engine import EFSRDataset, evaluate_efsr_day, load_efsr_dataset, time_str_to_mins
from master_data import LEFT_DATA, MASTER_DATA
from version import APP_VERSION

FULL_DAY = 510
EG_MIN = 360
HD_MIN = 210
EG_LATE_MIN = 420
POST_GRACE_LATE_MIN = 575   # 09:35
WO_PH_FULL_DAY = 420        # 7:00 hrs

MONTH_NAMES = [
    "january", "february", "march", "april", "may", "june",
    "july", "august", "september", "october", "november", "december",
]

STATUS_COLORS: dict[str, str] = {
    "P": "C6EFCE",
    "PW": "66B2FF",
    "HW": "FFA500",
    "LM": "FFEB9C",
    "EG": "FFCC99",
    "HD": "FF9999",
    "A": "FFC7CE",
    "WO": "D9D9D9",
    "PH": "CCE5FF",
    "L": "006400",
    "WFH": "90EE90",
    "CIN": "E6BEFF",
    "LWP": "FF6969",
    "CO": "B0E0E6",
    "COHD": "D2EBF0",
    "P-NT": "FFD966",
    "L_NA": "FCE4D6",
    "HD_NA": "F8CBAD",
    "QD": "FFF2CC",
    "LR": "F4CCCC",
    "NJ": "E2E8F0",
    "LEFT": "CBD5E1",
}

STATUS_FILLS: dict[str, PatternFill] = {
    code: PatternFill(start_color=hx, end_color=hx, fill_type="solid")
    for code, hx in STATUS_COLORS.items()
}
DEFAULT_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
NO_TASK_ALLOC_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")


def get_status_colors(policy: PolicyConfig | None = None) -> dict[str, str]:
    """Return effective status color map (defaults + user overrides)."""
    colors = dict(STATUS_COLORS)
    if policy is not None and policy.status_colors:
        for k, v in policy.status_colors.items():
            hx = str(v).strip().lstrip("#").upper()
            if len(hx) == 6:
                colors[k.strip().upper()] = hx
    return colors


def get_status_fills(policy: PolicyConfig | None = None) -> dict[str, PatternFill]:
    """Return PatternFill map for the effective status colors."""
    if policy is None or not policy.status_colors:
        return STATUS_FILLS
    return {
        code: PatternFill(start_color=hx, end_color=hx, fill_type="solid")
        for code, hx in get_status_colors(policy).items()
    }

ALL_STATUS_CODES = [
    "P", "LM", "EG", "HD", "A", "WO", "PW", "HW", "PH", "L", "WFH",
    "CIN", "LWP", "CO", "COHD", "P-NT", "L_NA", "HD_NA", "QD", "LR", "NJ", "LEFT",
]

RD_IDS: set[str] = {k for k, v in MASTER_DATA.items() if v[1].strip().lower() == "r & d"}
RCP_IDS: set[str] = {k for k, v in MASTER_DATA.items() if v[4].strip().lower() == "rcp"}


def norm_id(s: object) -> str:
    """Normalize an employee ID (trim, strip whitespace/NBSP, strip leading zeros)."""
    if s is None:
        return ""
    txt = str(s).strip()
    for ch in ("\xa0", "\n", "\r", "\t", " "):
        txt = txt.replace(ch, "")
    while len(txt) > 1 and txt.startswith("0"):
        txt = txt[1:]
    return txt


def key_id(s: object) -> str:
    """Canonical uppercase key for ID matching (strips trailing .0)."""
    txt = norm_id(s)
    if len(txt) > 2 and txt.endswith(".0"):
        txt = txt[:-2]
    return txt.upper()


def extract_id(s: object) -> str:
    """Extract ID after the last ':' in a Form J InTime label."""
    txt = str(s or "").strip()
    idx = txt.rfind(":")
    if idx >= 0:
        txt = txt[idx + 1:].strip()
    return txt


def is_left_id(emp_id: str, policy: PolicyConfig | None = None) -> bool:
    nid = norm_id(emp_id)
    if policy is not None and nid in policy.custom_left_ids:
        return True
    if policy is not None and nid in getattr(policy, "reactivated_ids", ()):
        return False
    if nid in LEFT_DATA:
        return True
    return False


ACTIVE_SCHEMES = ["CMYKPY"]


def _norm_co_flag(val: object) -> str:
    """Normalize CO Applicability flag to 'Yes', 'No', or ''."""
    s = str(val or "").strip().lower()
    if s in ("yes", "y", "true", "1"):
        return "Yes"
    if s in ("no", "n", "false", "0"):
        return "No"
    return ""


_DEPT_CANONICAL_MAP = {
    "r&d": "R & D",
    "service&support": "Service & Support",
    "logistic": "Logistics",
    "logistics": "Logistics",
}

_DESIG_EXACT_MAP = {
    "asst.tech.project manager": "Asst. Tech. Project Manager",
    "asst. tech.project manager": "Asst. Tech. Project Manager",
    "devops engineer": "DevOps Engineer",
    "fullstack developer": "Full Stack Developer",
    "house keeping": "House Keeping",
    "jr.tech support executive": "Jr. Tech Support Executive",
    "project manager": "Project Manager",
    "purchase manager": "Purchase Manager",
    "tech support": "Tech Support",
    "trainee- mis executive": "Trainee MIS Executive",
    "trainee-mis executive": "Trainee MIS Executive",
    "trainee mis executive": "Trainee MIS Executive",
    "accounts executive": "Account Executive",
    "embedded developer-intern": "Embedded Developer Intern",
    "intern r&d": "Intern - R&D",
    "project co-ordinator": "Project Coordinator",
    "service co-ordinator": "Service Coordinator",
}


def normalize_department(val: str) -> str:
    """Canonicalize Department spacing/casing variants (e.g. R&D / R &D -> R & D)."""
    s = re.sub(r"\s+", " ", str(val or "")).strip()
    if not s:
        return ""
    key = re.sub(r"\s+", "", s).lower()
    return _DEPT_CANONICAL_MAP.get(key, s)


def normalize_designation(val: str) -> str:
    """Canonicalize Designation spacing/casing/punctuation variants."""
    s = re.sub(r"\s+", " ", str(val or "")).strip()
    if not s:
        return ""
    s = re.sub(r"\bSr\.([A-Za-z])", r"Sr. \1", s)
    s = re.sub(r"\bJr\.([A-Za-z])", r"Jr. \1", s)
    s = re.sub(r"\bAsst\.([A-Za-z])", r"Asst. \1", s)
    s = re.sub(r"\bTech\.([A-Za-z])", r"Tech. \1", s)
    low = s.lower()
    return _DESIG_EXACT_MAP.get(low, s)


def _norm_master_rec(rec: tuple[str, ...]) -> tuple[str, str, str, str, str, str, str, str, str, str]:
    """Normalize a 6..10-tuple master record to include Region, Base Location, CO Applicable, and Scheme."""
    return (
        rec[0],
        normalize_department(rec[1]),
        rec[2],
        rec[3],
        rec[4],
        rec[5],
        rec[6] if len(rec) >= 7 else "",
        rec[7] if len(rec) >= 8 else "",
        _norm_co_flag(rec[8]) if len(rec) >= 9 else "",
        rec[9].strip() if len(rec) >= 10 else "",
    )


_MASTER_CACHE_SIG: tuple[int, int, int] | None = None
_MASTER_CACHE_DATA: dict[str, tuple[str, str, str, str, str, str, str, str, str, str]] | None = None


def invalidate_master_cache() -> None:
    """Clear the cached merged_master dictionary."""
    global _MASTER_CACHE_SIG, _MASTER_CACHE_DATA
    _MASTER_CACHE_SIG = None
    _MASTER_CACHE_DATA = None


def merged_master(policy: PolicyConfig | None = None) -> dict[str, tuple[str, str, str, str, str, str, str, str, str, str]]:
    """Return built-in MASTER_DATA merged with any custom employees (10-tuples including Scheme)."""
    global _MASTER_CACHE_SIG, _MASTER_CACHE_DATA
    if policy is not None and policy.custom_master:
        sig = (id(policy), len(policy.custom_master), hash(frozenset(policy.custom_master.items())))
    else:
        sig = (0, 0, 0)
    if _MASTER_CACHE_SIG == sig and _MASTER_CACHE_DATA is not None:
        return dict(_MASTER_CACHE_DATA)
    combined: dict[str, tuple[str, str, str, str, str, str, str, str, str, str]] = {
        k: _norm_master_rec(v) for k, v in MASTER_DATA.items()
    }
    if policy is not None and policy.custom_master:
        for k, v in policy.custom_master.items():
            combined[k] = _norm_master_rec(v)
    _MASTER_CACHE_SIG = sig
    _MASTER_CACHE_DATA = combined
    return dict(combined)


def sync_master_to_db(policy: PolicyConfig | None = None, db_file: Path | None = None) -> int:
    """Sync all merged master employees (including Region, Base Location, CO Applicable, Scheme) to SQLite."""
    m = merged_master(policy)
    rows: list[tuple] = []
    for nid, rec in m.items():
        email = get_employee_email(nid, policy) if policy is not None else ""
        left_flag = 1 if (policy is not None and is_left_id(nid, policy)) else 0
        rows.append((nid, rec[3], rec[0], rec[1], rec[2], rec[5], rec[4], rec[6], rec[7], rec[8], rec[9], email, left_flag))
    return upsert_master_employees(rows, db_file=db_file)


def restore_master_extra_from_db(policy: PolicyConfig, db_file: Path | None = None) -> int:
    """Backfill Region/Base Location/CO Applicable/Scheme from SQLite if an older version re-saved config.json."""
    extra = load_master_extra_from_db(db_file=db_file)
    if not extra:
        return 0
    m = merged_master(policy)
    restored = 0
    for nid, vals in extra.items():
        reg, base_loc, co_app = vals[0], vals[1], vals[2]
        sch = vals[3] if len(vals) >= 4 else ""
        rec = m.get(nid)
        if not rec:
            continue
        new_reg = rec[6] or reg
        new_base = rec[7] or base_loc
        new_co = rec[8] or co_app
        new_sch = rec[9] or sch
        if (new_reg, new_base, new_co, new_sch) != (rec[6], rec[7], rec[8], rec[9]):
            policy.custom_master[nid] = (
                rec[0], rec[1], rec[2], rec[3], rec[4], rec[5],
                new_reg, new_base, new_co, new_sch,
            )
            restored += 1
    return restored


def _first_day_col(ws) -> int:
    """Detect the first day-number column (8 legacy, 9 with Region, 10 with Region+Scheme)."""
    for c in range(8, min(ws.max_column, 20) + 1):
        v = ws.cell(row=4, column=c).value
        if v == 1 or str(v).strip() == "1":
            return c
    if _cell_text(ws, 4, 9).strip().lower() == "scheme":
        return 10
    return 9 if _cell_text(ws, 4, 8).strip().lower() == "region" else 8


def hm(mins: int) -> str:
    if mins < 0:
        return "--"
    return f"{mins // 60:02d}:{mins % 60:02d}"


def parse_hm(s: str) -> int:
    """Parse HH:MM, HH:MM:SS, or 12-hour AM/PM time string into minutes from midnight."""
    s = s.strip().upper()
    if not s or ":" not in s:
        return -1
    ampm = ""
    if s.endswith("AM") or s.endswith("PM"):
        ampm = s[-2:]
        s = s[:-2].strip()
    parts = s.split(":")
    if len(parts) < 2 or len(parts) > 3:
        return -1
    p0, p1 = parts[0].strip(), parts[1].strip()
    if not (p0.isdigit() and p1.isdigit()):
        return -1
    if len(parts) == 3 and not parts[2].strip().isdigit():
        return -1
    h, m = int(p0), int(p1)
    if ampm:
        if not (1 <= h <= 12 and 0 <= m <= 59):
            return -1
        if ampm == "AM":
            h = 0 if h == 12 else h
        else:
            h = 12 if h == 12 else h + 12
    elif not (0 <= h <= 23 and 0 <= m <= 59):
        return -1
    return h * 60 + m


def describe_punches(in_m: int, out_m: int) -> str:
    s = f"In: {hm(in_m) if in_m >= 0 else '--'} | Out: {hm(out_m) if out_m >= 0 else '--'}"
    if in_m >= 0 and out_m > in_m:
        s += f" | Total: {hm(out_m - in_m)}"
    return s


def to_minutes(v: object) -> int:
    """Convert Excel time/datetime/fraction/string to minutes from midnight (-1 if empty/invalid)."""
    if v is None or v == "":
        return -1
    if isinstance(v, dt_mod.datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, dt_mod.time):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        if 0 <= v < 1:
            return int(round(v * 1440))
        return -1
    if isinstance(v, str):
        m = parse_hm(v)
        if m >= 0:
            return m
    return -1


def is_weekly_off(d: dt_mod.date) -> bool:
    """Sunday or 2nd Saturday (day 8..14)."""
    if d.weekday() == 6:  # Sunday
        return True
    if d.weekday() == 5 and 8 <= d.day <= 14:  # 2nd Saturday
        return True
    return False


def get_employee_email(emp_id: str, policy: PolicyConfig | None) -> str:
    """Return configured email for an employee ID (normalized lookup)."""
    if policy is None or not policy.emp_emails:
        return ""
    nid = norm_id(emp_id)
    if nid in policy.emp_emails:
        return policy.emp_emails[nid].strip()
    raw = str(emp_id).strip()
    return policy.emp_emails.get(raw, "").strip()


def resolve_emp_rules(
    emp_code: str,
    policy: PolicyConfig | None,
    master_map: dict[str, tuple[str, str, str, str, str, str]] | None = None,
    dept_rules_map: dict[str, dict[str, object]] | None = None,
    type_rules_map: dict[str, dict[str, object]] | None = None,
    shift_def: dict[str, object] | None = None,
) -> dict[str, object]:
    """Resolve effective IN, grace, working-hour, and Saturday-WO rules for an employee."""
    cfg = policy or PolicyConfig()
    nid = norm_id(emp_code)
    if master_map is None:
        master_map = merged_master(cfg)
    if dept_rules_map is None:
        dept_rules_map = {k.strip().lower(): v for k, v in cfg.dept_rules.items()}
    if type_rules_map is None:
        type_rules_map = {k.strip().lower(): v for k, v in cfg.type_rules.items()}

    rec_m = master_map.get(nid)
    dept_key = rec_m[1].strip().lower() if rec_m else ""
    type_key = rec_m[4].strip().lower() if rec_m else ""
    is_rd = (nid in RD_IDS) or (dept_key == "r & d")
    is_rcp = (nid in RCP_IDS) or (type_key == "rcp")

    std_in = cfg.std_in
    grace_upto = cfg.grace_upto
    post_grace = POST_GRACE_LATE_MIN if (std_in == 570 and grace_upto == 585) else (
        std_in + 5 if grace_upto > std_in else std_in
    )
    no_late = nid == "1209"
    full_day = 420 if nid == "1124" else cfg.full_day_mins
    half_day = cfg.half_day_mins
    early_going = cfg.early_going_mins
    wo_ph_full = cfg.wo_ph_full_day_mins
    sat_wo_mode = "all_sat" if nid == "1679" else "default"

    if is_rcp:
        std_in = grace_upto = post_grace = 600
    if is_rd:
        std_in = grace_upto = post_grace = 615

    def _apply_layer(layer: dict[str, object] | None) -> None:
        nonlocal std_in, grace_upto, post_grace, no_late, full_day, half_day, early_going, sat_wo_mode
        if not layer:
            return
        if "std_in" in layer and layer["std_in"] is not None:
            std_in = int(layer["std_in"])
            grace_upto = int(layer.get("grace_upto", std_in))
            post_grace = std_in + 5 if grace_upto > std_in else std_in
        if "no_late" in layer:
            no_late = bool(layer["no_late"])
        if "full_day_mins" in layer and layer["full_day_mins"] is not None:
            full_day = int(layer["full_day_mins"])
        if "half_day_mins" in layer and layer["half_day_mins"] is not None:
            half_day = int(layer["half_day_mins"])
        if "early_going_mins" in layer and layer["early_going_mins"] is not None:
            early_going = int(layer["early_going_mins"])
        if "sat_wo_mode" in layer and str(layer["sat_wo_mode"]).strip():
            sat_wo_mode = str(layer["sat_wo_mode"]).strip().lower()

    if dept_key and dept_key in dept_rules_map:
        _apply_layer(dept_rules_map[dept_key])
    if type_key and type_key in type_rules_map:
        _apply_layer(type_rules_map[type_key])

    ovr = late_override_mins(emp_code)
    if ovr > 0:
        std_in = grace_upto = post_grace = ovr

    er = cfg.emp_rules.get(nid)
    if er is not None:
        _apply_layer(er)

    is_night_shift = False
    shift_code = ""
    if shift_def:
        shift_code = str(shift_def.get("shift_code") or "").strip().upper()
        if shift_def.get("std_in") is not None:
            std_in = int(shift_def["std_in"])
            grace_upto = int(shift_def.get("grace_upto", std_in))
            post_grace = std_in + 5 if grace_upto > std_in else std_in
        if "no_late" in shift_def:
            no_late = bool(int(shift_def["no_late"])) if isinstance(shift_def["no_late"], (int, str)) and str(shift_def["no_late"]).isdigit() else bool(shift_def["no_late"])
        if shift_def.get("full_day_mins") is not None:
            full_day = int(shift_def["full_day_mins"])
        if shift_def.get("half_day_mins") is not None:
            half_day = int(shift_def["half_day_mins"])
        if shift_def.get("early_going_mins") is not None:
            early_going = int(shift_def["early_going_mins"])
        if shift_def.get("wo_ph_full_day_mins") is not None:
            wo_ph_full = int(shift_def["wo_ph_full_day_mins"])
        is_night_shift = bool(int(shift_def.get("is_night_shift") or 0))

    return {
        "std_in": std_in,
        "grace_upto": grace_upto,
        "post_grace": post_grace,
        "no_late": no_late,
        "full_day_mins": full_day,
        "half_day_mins": half_day,
        "early_going_mins": early_going,
        "wo_ph_full_day_mins": wo_ph_full,
        "sat_wo_mode": sat_wo_mode,
        "is_night_shift": is_night_shift,
        "shift_code": shift_code,
    }


def is_wo_for_emp(
    emp_code: str,
    d: dt_mod.date,
    policy: PolicyConfig | None = None,
    master_map: dict[str, tuple[str, str, str, str, str, str]] | None = None,
    dept_rules_map: dict[str, dict[str, object]] | None = None,
    roster_code: str | None = None,
) -> bool:
    rc = str(roster_code or "").strip().upper()
    if rc == "WO":
        return True
    if rc:
        return False
    if d.weekday() == 6:  # Sunday
        return True
    if d.weekday() == 5:
        if policy is None:
            if 8 <= d.day <= 14:
                return True
            return norm_id(emp_code) == "1679"
        eff = resolve_emp_rules(emp_code, policy, master_map=master_map, dept_rules_map=dept_rules_map)
        mode = str(eff["sat_wo_mode"])
        if mode == "all_sat":
            return True
        if mode == "no_sat":
            return False
        return 8 <= d.day <= 14
    return False


def late_override_mins(emp_code: str) -> int:
    nid = norm_id(emp_code)
    if nid in ("1671", "1451", "1261"):
        return 660  # 11:00
    if nid in ("1360", "1283", "1502"):
        return 600  # 10:00
    return -1


def names_share_word(a: str, b: str) -> bool:
    def words(s: str) -> set[str]:
        cleaned = re.sub(r"[.,]", " ", s.lower()).split()
        return {w for w in cleaned if len(w) >= 3}

    wa, wb = words(a), words(b)
    if not wa or not wb:
        return True
    return bool(wa & wb)


def _open_workbook_with_xls_support(path: str, data_only: bool = True) -> tuple[openpyxl.Workbook, str | None]:
    """Open .xlsx/.xlsm directly, or read .xls via xlrd (fast pure-Python) with Excel COM fallback."""
    ext = Path(path).suffix.lower()
    if ext != ".xls":
        return openpyxl.load_workbook(path, data_only=data_only), None

    if xlrd is not None:
        try:
            book = xlrd.open_workbook(path, formatting_info=False)
            out_wb = openpyxl.Workbook()
            out_wb.remove(out_wb.active)
            for sh_name in book.sheet_names():
                src_sh = book.sheet_by_name(sh_name)
                dst_sh = out_wb.create_sheet(title=sh_name)
                for r in range(src_sh.nrows):
                    row_vals: list[object] = []
                    for c in range(src_sh.ncols):
                        ctype = src_sh.cell_type(r, c)
                        val = src_sh.cell_value(r, c)
                        if ctype == xlrd.XL_CELL_EMPTY:
                            row_vals.append(None)
                        elif ctype == xlrd.XL_CELL_DATE:
                            try:
                                row_vals.append(xlrd.xldate_as_datetime(val, book.datemode))
                            except Exception:
                                row_vals.append(val)
                        elif ctype == xlrd.XL_CELL_BOOLEAN:
                            row_vals.append(bool(val))
                        else:
                            row_vals.append(val)
                    dst_sh.append(row_vals)
            return out_wb, None
        except Exception:
            pass

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("Cannot read .xls files without pywin32/Excel installed.") from exc

    tmp_dir = tempfile.mkdtemp(prefix="attengen_")
    tmp_xlsx = os.path.join(tmp_dir, Path(path).stem + ".xlsx")
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
        wb.SaveAs(tmp_xlsx, FileFormat=51)  # xlOpenXMLWorkbook
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        wb = None
        excel = None
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
    return openpyxl.load_workbook(tmp_xlsx, data_only=data_only), tmp_dir


def _cell_text(ws, r: int, c: int) -> str:
    v = ws.cell(row=r, column=c).value
    return "" if v is None else str(v)


def find_month_year(ws, hdr_row: int) -> tuple[int, int] | None:
    # First pass: look for 'month ending'
    for r in range(1, hdr_row + 1):
        for c in range(1, min(ws.max_column, 150) + 1):
            t = _cell_text(ws, r, c).lower()
            if "month ending" in t:
                mo = 0
                for idx, mname in enumerate(MONTH_NAMES, start=1):
                    if mname in t:
                        mo = idx
                        break
                clean_t = t.replace("\xa0", " ")
                yr_m = re.search(r"(?<!\d)(\d{4})(?!\d)", clean_t)
                yr = int(yr_m.group(1)) if yr_m else 0
                if mo > 0 and yr > 0:
                    return mo, yr
    # Second pass: any header cell containing a month name + 4-digit year
    for r in range(1, hdr_row + 1):
        for c in range(1, min(ws.max_column, 150) + 1):
            t = _cell_text(ws, r, c).lower().replace("\xa0", " ")
            if not t:
                continue
            mo = 0
            for idx, mname in enumerate(MONTH_NAMES, start=1):
                if mname in t:
                    mo = idx
                    break
            if mo > 0:
                yr_m = re.search(r"(?<!\d)(20\d{2})(?!\d)", t)
                if yr_m:
                    return mo, int(yr_m.group(1))
    return None


def parse_report(
    ws,
    default_mo: int | None = None,
    default_yr: int | None = None,
) -> tuple[int, int, int, int, dict[int, int], int]:
    """Parse Form J header, month/year, employee column, and day columns."""
    hdr_row = 0
    for r in range(1, min(ws.max_row, 60) + 1):
        if _cell_text(ws, r, 1).strip().lower().startswith("sr no"):
            hdr_row = r
            break
    if hdr_row == 0:
        raise ValueError("Could not find the 'Sr No.' header row in Form J.")

    my = find_month_year(ws, hdr_row)
    if my:
        mo, yr = my
    elif default_mo and default_yr and 1 <= default_mo <= 12 and default_yr >= 2000:
        mo, yr = default_mo, default_yr
    else:
        raise ValueError("Could not read the month / year ('Month Ending ...') from Form J.")

    last_col = ws.max_column
    name_col = 4
    for c in range(1, last_col + 1):
        if "employee" in _cell_text(ws, hdr_row, c).lower():
            name_col = c
            break

    day_col: dict[int, int] = {}
    max_day = 0
    for c in range(name_col + 2, last_col + 1):
        t = _cell_text(ws, hdr_row, c).replace("\n", " ").replace("\r", " ").strip()
        if 0 < len(t) <= 8:
            tok = t.split(" ")[0]
            if tok.isdigit():
                d = int(tok)
                if 1 <= d <= 31:
                    day_col.setdefault(d, c)
                    if d > max_day:
                        max_day = d

    if max_day == 0:
        raise ValueError("No day columns (1..31) found in Form J.")
    return hdr_row, name_col, mo, yr, day_col, max_day


def read_block(ws, r: int, day_col: dict[int, int], max_day: int) -> tuple[dict[int, int], dict[int, int]]:
    in_a: dict[int, int] = {}
    out_a: dict[int, int] = {}
    for d in range(1, 32):
        if d <= max_day and d in day_col:
            col = day_col[d]
            in_a[d] = to_minutes(ws.cell(row=r + 1, column=col).value)
            out_a[d] = to_minutes(ws.cell(row=r + 2, column=col).value)
        else:
            in_a[d] = -1
            out_a[d] = -1
    return in_a, out_a


def evaluate_day(
    emp_code: str,
    d: dt_mod.date,
    in_m: int,
    out_m: int,
    late_used: int,
    policy: PolicyConfig,
    ph_set: set[str],
    master_map: dict[str, tuple[str, str, str, str, str, str]] | None = None,
    dept_rules_map: dict[str, dict[str, int]] | None = None,
    roster_shift_code: str = "",
    shift_def: dict[str, object] | None = None,
) -> tuple[str, str, int]:
    rc = str(roster_shift_code or "").strip().upper()
    eff_sdef = shift_def if (rc and rc != "WO") else None
    eff = resolve_emp_rules(emp_code, policy, master_map=master_map, dept_rules_map=dept_rules_map, shift_def=eff_sdef)
    late_std_in = int(eff["std_in"])
    late_cutoff = int(eff["grace_upto"])
    post_grace_late = int(eff["post_grace"])
    no_late = bool(eff["no_late"])
    p_threshold = int(eff["full_day_mins"])
    hd_min = int(eff["half_day_mins"])
    eg_min = int(eff["early_going_mins"])
    wo_ph_full = int(eff["wo_ph_full_day_mins"])
    is_night = bool(eff.get("is_night_shift", False))

    slot_tag = ""
    if rc == "WO":
        slot_tag = "[Slot: WO]"
    elif eff_sdef is not None:
        s_in_t = hm(int(eff_sdef.get("std_in", late_std_in)))
        s_out_t = hm(int(eff_sdef.get("std_out", 1080)))
        slot_tag = f"[Slot: {rc} {s_in_t}-{s_out_t}]"

    def _with_tag(msg: str) -> str:
        if not slot_tag:
            return msg
        return f"{slot_tag} {msg}".strip() if msg else slot_tag

    def _calc_dur(im: int, om: int) -> int:
        if im < 0 or om < 0:
            return -1
        if is_night and om <= im:
            return (om + 1440) - im
        return om - im

    is_ph = d.strftime("%Y-%m-%d") in ph_set

    if is_wo_for_emp(emp_code, d, policy=policy, master_map=master_map, dept_rules_map=dept_rules_map, roster_code=rc) or is_ph:
        kind = "Public Holiday" if is_ph else "Weekly Off"
        dur_wo = _calc_dur(in_m, out_m)
        if in_m >= 0 and dur_wo > 0:
            if dur_wo >= wo_ph_full:
                return "PW", _with_tag(f"Present (full day) on {kind}. {describe_punches(in_m, out_m)}"), late_used
            return "HW", _with_tag(f"Half day worked on {kind}. {describe_punches(in_m, out_m)}"), late_used
        if in_m >= 0 or out_m >= 0:
            return "HW", _with_tag(f"Punch missing on {kind}. {describe_punches(in_m, out_m)}"), late_used
        return ("PH" if is_ph else "WO"), _with_tag(""), late_used

    if in_m < 0 and out_m < 0:
        return "A", _with_tag(""), late_used
    if in_m < 0 or out_m < 0:
        return "HD", _with_tag(f"Punch missing. {describe_punches(in_m, out_m)}"), late_used

    dur = _calc_dur(in_m, out_m)
    if dur <= 0:
        return "HD", _with_tag(f"Invalid punches. {describe_punches(in_m, out_m)}"), late_used
    if dur < hd_min:
        return "A", _with_tag(f"Less than {hm(hd_min)} hrs worked. {describe_punches(in_m, out_m)}"), late_used
    if dur < eg_min:
        return "HD", _with_tag(describe_punches(in_m, out_m)), late_used

    note = ""
    if not no_late and in_m > late_std_in:
        if in_m <= late_cutoff:
            if in_m > post_grace_late:
                if late_used < policy.grace_max:
                    late_used += 1
                    note = f"Grace late {late_used}/{policy.grace_max}. {describe_punches(in_m, out_m)}"
                else:
                    return (
                        "LM",
                        _with_tag(f"Late mark (grace exhausted {policy.grace_max}/{policy.grace_max}). {describe_punches(in_m, out_m)}"),
                        late_used,
                    )
        else:
            if EG_LATE_MIN <= dur < p_threshold:
                return "EG", _with_tag(f"EG - {describe_punches(in_m, out_m)}"), late_used
            return "LM", _with_tag(f"Late mark. {describe_punches(in_m, out_m)}"), late_used

    if dur >= p_threshold:
        return "P", _with_tag(note), late_used
    return "EG", _with_tag(f"EG - {describe_punches(in_m, out_m)}" if not note else f"{note} | EG"), late_used


def compute_month(
    emp_code: str,
    yr: int,
    mo: int,
    max_day: int,
    day_col: dict[int, int],
    in_a: dict[int, int],
    out_a: dict[int, int],
    lo: int,
    hi: int,
    ext_st: dict[int, str],
    policy: PolicyConfig,
    ph_set: set[str],
    master_map: dict[str, tuple[str, str, str, str, str, str]] | None = None,
    dept_rules_map: dict[str, dict[str, int]] | None = None,
    initial_late_used: int = 0,
    shift_defs: dict[str, dict[str, object]] | None = None,
    shift_roster_map: dict[tuple[str, str], str] | None = None,
) -> tuple[dict[int, str], dict[int, str], int]:
    st_a: dict[int, str] = {}
    note_a: dict[int, str] = {}
    late_used = int(initial_late_used or 0)
    nid = norm_id(emp_code)
    sdefs = shift_defs or {}
    srmap = shift_roster_map or {}
    if master_map is None:
        master_map = merged_master(policy)
    if dept_rules_map is None:
        dept_rules_map = {k.strip().lower(): v for k, v in policy.dept_rules.items()}

    def _roster_for_day(day_num: int) -> str:
        if not srmap:
            return ""
        d_iso = dt_mod.date(yr, mo, day_num).strftime("%Y-%m-%d")
        return str(srmap.get((nid, d_iso)) or "").strip().upper()

    for d in range(1, max_day + 1):
        if d in day_col:
            rc = _roster_for_day(d)
            sdef = sdefs.get(rc) if (rc and rc != "WO") else None
            st, note, late_used = evaluate_day(
                emp_code, dt_mod.date(yr, mo, d), in_a[d], out_a[d], late_used, policy, ph_set,
                master_map=master_map, dept_rules_map=dept_rules_map,
                roster_shift_code=rc, shift_def=sdef,
            )
            st_a[d] = st
            note_a[d] = note

    def nbr(day_num: int) -> str:
        return st_a.get(day_num, "") if lo <= day_num <= hi else ext_st.get(day_num, "")

    for d in range(lo, hi + 1):
        if 1 <= d <= max_day:
            if st_a.get(d) == "WO" and in_a[d] < 0 and out_a[d] < 0:
                rc_d = _roster_for_day(d)
                if is_wo_for_emp(emp_code, dt_mod.date(yr, mo, d), policy=policy, master_map=master_map, dept_rules_map=dept_rules_map, roster_code=rc_d):
                    p = d - 1
                    while p >= 1 and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, p), policy=policy, master_map=master_map, dept_rules_map=dept_rules_map, roster_code=_roster_for_day(p)):
                        p -= 1
                    n = d + 1
                    while n <= max_day and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, n), policy=policy, master_map=master_map, dept_rules_map=dept_rules_map, roster_code=_roster_for_day(n)):
                        n += 1
                    if p >= 1 and n <= max_day:
                        if nbr(p) == "A" and nbr(n) == "A":
                            st_a[d] = "A"
                            p_str = dt_mod.date(yr, mo, p).strftime("%d-%b")
                            n_str = dt_mod.date(yr, mo, n).strftime("%d-%b")
                            note_a[d] = f"WO treated as Absent - absent on {p_str} and {n_str}"
    return st_a, note_a, late_used


def _apply_status_cell(
    cel,
    st: str,
    note: str,
    paint: bool = True,
    fills: dict[str, PatternFill] | None = None,
    custom_fill: PatternFill | None = None,
) -> None:
    cel.value = st
    if paint:
        if custom_fill is not None:
            cel.fill = custom_fill
        else:
            fmap = fills if fills is not None else STATUS_FILLS
            cel.fill = fmap.get(st.upper(), DEFAULT_FILL)
    if note:
        cel.comment = Comment(note, "AttendanceGen")
    else:
        cel.comment = None


def _write_summary_formulas(
    ws,
    r: int,
    first_day_col: int,
    last_day_col: int,
    col_sum: int,
    has_efsr: bool = False,
) -> None:
    rng = f"{get_column_letter(first_day_col)}{r}:{get_column_letter(last_day_col)}{r}"
    ws.cell(row=r, column=col_sum).value = f'=COUNTIF({rng},"P")+COUNTIF({rng},"PW")+COUNTIF({rng},"WFH")'
    ws.cell(row=r, column=col_sum + 1).value = f'=COUNTIF({rng},"LM")'
    ws.cell(row=r, column=col_sum + 2).value = f'=COUNTIF({rng},"EG")'
    ws.cell(row=r, column=col_sum + 3).value = f'=COUNTIF({rng},"HD")+COUNTIF({rng},"HW")'
    ws.cell(row=r, column=col_sum + 4).value = f'=COUNTIF({rng},"A")+COUNTIF({rng},"L")'
    ws.cell(row=r, column=col_sum + 5).value = f'=COUNTIF({rng},"WO")'
    ws.cell(row=r, column=col_sum + 7).value = f'=COUNTIF({rng},"PH")'
    ws.cell(row=r, column=col_sum + 8).value = f'=COUNTIF({rng},"L")'
    ws.cell(row=r, column=col_sum + 9).value = f'=COUNTIF({rng},"WFH")'
    if has_efsr:
        ws.cell(row=r, column=col_sum + 10).value = f'=COUNTIF({rng},"P-NT")'


def _iter_form_j_sheets(
    wb_src: openpyxl.Workbook,
    default_mo: int | None = None,
    default_yr: int | None = None,
    log_cb: Callable[[str], None] | None = None,
) -> tuple[int, int, dict[int, int], int, list[tuple[object, int, int, dict[int, int], int]]]:
    """Parse all Form J worksheets in a workbook."""
    mo = 0
    yr = 0
    all_day_col: dict[int, int] = {}
    max_day = 0
    parsed_sheets: list[tuple[object, int, int, dict[int, int], int]] = []
    first_err: ValueError | None = None

    for ws in wb_src.worksheets:
        try:
            hdr_row, name_col, s_mo, s_yr, s_day_col, s_max_day = parse_report(
                ws,
                default_mo=mo or default_mo,
                default_yr=yr or default_yr,
            )
        except ValueError as exc:
            if first_err is None:
                first_err = exc
            if log_cb:
                log_cb(f"Skipping sheet '{ws.title}': {exc}")
            continue

        if mo == 0:
            mo, yr = s_mo, s_yr
        all_day_col.update(s_day_col)
        if s_max_day > max_day:
            max_day = s_max_day
        parsed_sheets.append((ws, hdr_row, name_col, s_day_col, s_max_day))

    if not parsed_sheets:
        raise first_err or ValueError("No valid Form J worksheets found.")
    return mo, yr, all_day_col, max_day, parsed_sheets


def _combine_essl_efsr_punches(
    fj_in_m: int,
    fj_out_m: int,
    efsr_emp: EFSREmployeeData | None,
    dt_cur: dt_mod.date,
) -> tuple[int, int]:
    """Combine Form J and EFSR check-in/out times: earliest In and latest Out."""
    ef_ci_m = -1
    ef_co_m = -1
    if efsr_emp is not None and dt_cur in efsr_emp.checkins:
        ci_rec = efsr_emp.checkins[dt_cur]
        ef_ci_m = time_str_to_mins(ci_rec.get("in", ""))
        ef_co_m = time_str_to_mins(ci_rec.get("out", ""))
    ins = [t for t in (fj_in_m, ef_ci_m) if t >= 0]
    outs = [t for t in (fj_out_m, ef_co_m) if t >= 0]
    return (min(ins) if ins else -1), (max(outs) if outs else -1)


def _evaluate_efsr_day_with_policy(
    emp_code: str,
    dt_cur: dt_mod.date,
    efsr_emp,
    late_used: int,
    policy: PolicyConfig,
    ph_set: set[str],
    master_map: dict[str, tuple[str, str, str, str, str, str]],
    dept_rules_map: dict[str, dict[str, object]],
) -> tuple[str, str, PatternFill | None, int, bool, float]:
    """Evaluate one EFSR day with full PolicyConfig rules (LM/EG/HD/Grace/PW/HW)."""
    is_woph = (
        is_wo_for_emp(emp_code, dt_cur, policy=policy, master_map=master_map, dept_rules_map=dept_rules_map)
        or (dt_cur.strftime("%Y-%m-%d") in ph_set)
    )
    ef_res = evaluate_efsr_day(efsr_emp, dt_cur, is_wo_or_ph=is_woph)
    ef_in_m = time_str_to_mins(ef_res.check_in)
    ef_out_m = time_str_to_mins(ef_res.check_out)
    st = ef_res.status
    pol_note = ""
    if (ef_in_m >= 0 or ef_out_m >= 0) and st not in ("CIN", "L", "L_NA", "LR", "HD_NA", "QD"):
        pol_st, pol_note, late_used = evaluate_day(
            emp_code, dt_cur, ef_in_m, ef_out_m, late_used, policy, ph_set,
            master_map=master_map, dept_rules_map=dept_rules_map,
        )
        if st != "P-NT":
            st = pol_st
    ef_lines = [ln for ln in ef_res.comment.splitlines() if ln.strip()] if ef_res.comment else []
    top_lines = [ln for ln in ef_lines if ln.startswith(("Local ", "Outstation "))]
    rest_lines = [ln for ln in ef_lines if not ln.startswith(("Local ", "Outstation "))]
    note_parts = top_lines + ([pol_note] if pol_note else []) + rest_lines
    if st == "P":
        note = ""
    else:
        note = "\n".join(note_parts)
    c_fill = NO_TASK_ALLOC_FILL if (ef_res.no_task_allocated and st != "P-NT") else None
    return st, note, c_fill, late_used, ef_res.is_outstation, ef_res.extra_days


def _apply_wo_sandwich_to_map(
    emp_code: str,
    yr: int,
    mo: int,
    lo: int,
    hi: int,
    st_map: dict[int, str],
    note_map: dict[int, str],
    policy: PolicyConfig,
    master_map: dict[str, tuple[str, str, str, str, str, str]],
    dept_rules_map: dict[str, dict[str, object]],
) -> None:
    """Mark WO days between two Absent days (within 1..hi) as Absent."""
    for d in range(lo, hi + 1):
        if st_map.get(d) == "WO" and is_weekly_off(dt_mod.date(yr, mo, d)):
            p = d - 1
            while p >= 1 and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, p), policy=policy, master_map=master_map, dept_rules_map=dept_rules_map):
                p -= 1
            n = d + 1
            while n <= hi and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, n), policy=policy, master_map=master_map, dept_rules_map=dept_rules_map):
                n += 1
            if p >= 1 and n <= hi and st_map.get(p) == "A" and st_map.get(n) == "A":
                st_map[d] = "A"
                p_str = dt_mod.date(yr, mo, p).strftime("%d-%b")
                n_str = dt_mod.date(yr, mo, n).strftime("%d-%b")
                sw_note = f"WO treated as Absent - absent on {p_str} and {n_str}"
                note_map[d] = f"{sw_note}\n{note_map[d]}" if note_map.get(d) else sw_note


def _write_attendance_sheet(
    ws,
    sheet_blocks: list[dict[str, object]],
    comp_label: str,
    yr: int,
    mo: int,
    max_day: int,
    days_in_mo: int,
    day_col: dict[int, int],
    policy: PolicyConfig,
    ph_set: set[str],
    master_map: dict[str, tuple[str, str, str, str, str, str]],
    dept_rules_map: dict[str, dict[str, object]],
    fills: dict[str, PatternFill],
    not_in_master: list[str],
    efsr_ds: EFSRDataset | None = None,
    shift_defs: dict[str, dict[str, object]] | None = None,
    shift_roster_map: dict[tuple[str, str], str] | None = None,
) -> None:
    """Populate and format a single attendance register worksheet."""
    has_efsr = efsr_ds is not None
    sum_col_count = 13 if has_efsr else 10
    dt_first = dt_mod.date(yr, mo, 1)
    ws["A1"] = f"ATTENDANCE REGISTER - {comp_label} - {dt_first.strftime('%B %Y').upper()}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (
        f"Company: {comp_label} | IN {hm(policy.std_in)} | Grace up to {hm(policy.grace_upto)} "
        f"({policy.grace_max} times) | LM after 09:35 post-grace | R&D: 10:15 | RCP: 10:00 | "
        "WO = Sun + 2nd Sat | WO/PH work: full(>=7:00)=PW / partial=HW"
    )
    ws["A2"].font = Font(italic=True)

    headers = ["Sr No", "Emp ID", "Department", "MIS Name", "ESSL Name", "Company", "Type", "Region", "Scheme"]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=4, column=idx, value=h)

    first_day_col = 10
    last_day_col = 9 + days_in_mo
    for d in range(1, days_in_mo + 1):
        dt_cur = dt_mod.date(yr, mo, d)
        c_day = 9 + d
        ws.cell(row=4, column=c_day, value=d)
        ws.cell(row=5, column=c_day, value=dt_cur.strftime("%a"))
        if is_weekly_off(dt_cur):
            fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            ws.cell(row=4, column=c_day).fill = fill
            ws.cell(row=5, column=c_day).fill = fill
        elif dt_cur.strftime("%Y-%m-%d") in ph_set:
            fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
            ws.cell(row=4, column=c_day).fill = fill
            ws.cell(row=5, column=c_day).fill = fill

    col_sum = last_day_col + 1
    sum_headers = ["P", "LM", "EG", "HD", "A", "WO", "Grace Late Used", "PH", "L", "WFH"]
    if has_efsr:
        sum_headers.extend(["P-NT", "Outstation Days", "Extra Days"])
    for offset, sh in enumerate(sum_headers):
        ws.cell(row=4, column=col_sum + offset, value=sh)

    out_row = 6
    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for idx, b in enumerate(sheet_blocks, start=1):
        emp_code = str(b["code"])
        rec = b["rec"]
        emp_type = rec[4].strip().upper() if rec else ""
        efsr_emp = (
            efsr_ds.get_emp(
                emp_code,
                rec[0] if rec else str(b["name"]),
                rec[2] if rec else "",
            )
            if efsr_ds is not None
            else None
        )
        eff_in_a = dict(b["in_a"])
        eff_out_a = dict(b["out_a"])
        if emp_type == "ESSL+EFSR" and efsr_emp is not None:
            for d in range(1, max_day + 1):
                c_in, c_out = _combine_essl_efsr_punches(
                    eff_in_a.get(d, -1), eff_out_a.get(d, -1), efsr_emp, dt_mod.date(yr, mo, d),
                )
                eff_in_a[d] = c_in
                eff_out_a[d] = c_out

        st_a, note_a, late_used = compute_month(
            emp_code, yr, mo, max_day, day_col,
            eff_in_a, eff_out_a, 1, max_day, {}, policy, ph_set,
            master_map=master_map, dept_rules_map=dept_rules_map,
            shift_defs=shift_defs, shift_roster_map=shift_roster_map,
        )
        ws.cell(row=out_row, column=1, value=idx)
        id_cell = ws.cell(row=out_row, column=2, value=emp_code)
        id_cell.number_format = "@"

        if rec:
            ws.cell(row=out_row, column=3, value=rec[1])
            ws.cell(row=out_row, column=4, value=rec[0])
            ws.cell(row=out_row, column=5, value=rec[2])
            ws.cell(row=out_row, column=6, value=rec[5])
            ws.cell(row=out_row, column=7, value=rec[4])
            ws.cell(row=out_row, column=8, value=rec[6])
            ws.cell(row=out_row, column=9, value=rec[9])
        else:
            not_in_master.append(emp_code)
            ws.cell(row=out_row, column=3, value="Not in master")
            ws.cell(row=out_row, column=4, value="")
            ws.cell(row=out_row, column=5, value=str(b["name"]))
            ws.cell(row=out_row, column=6, value="")
            ws.cell(row=out_row, column=7, value="")
            ws.cell(row=out_row, column=8, value="")
            ws.cell(row=out_row, column=9, value="")

        outstation_days = 0
        extra_days_total = 0.0
        final_st: dict[int, str] = {}
        final_note: dict[int, str] = {}
        final_fill: dict[int, PatternFill | None] = {}
        efsr_applied = False

        for d in range(1, max_day + 1):
            dt_cur = dt_mod.date(yr, mo, d)
            st = st_a.get(d, "")
            note = note_a.get(d, "")
            c_fill: PatternFill | None = None

            if efsr_emp is not None and emp_type in ("EFSR", "ESSL+EFSR", ""):
                has_fj_punch = eff_in_a.get(d, -1) >= 0 or eff_out_a.get(d, -1) >= 0
                has_ef_day = (
                    dt_cur in efsr_emp.days
                    or dt_cur in efsr_emp.checkins
                    or dt_cur in efsr_emp.tasks
                    or dt_cur in efsr_emp.distances
                    or dt_cur in efsr_emp.leaves
                )
                if has_ef_day:
                    if emp_type == "ESSL+EFSR" and has_fj_punch and not (
                        dt_cur in efsr_emp.days and str(efsr_emp.days[dt_cur].get("actual", "")).strip().upper() in ("L", "L_NA")
                    ):
                        # Keep ESSL status; enrich comment and count distance extra days
                        ef_res = evaluate_efsr_day(
                            efsr_emp, dt_cur,
                            is_wo_or_ph=is_wo_for_emp(emp_code, dt_cur, policy=policy, master_map=master_map, dept_rules_map=dept_rules_map) or (dt_cur.strftime("%Y-%m-%d") in ph_set),
                        )
                        if st != "P" and ef_res.comment:
                            note = f"{note}\n[EFSR] {ef_res.comment}" if note else f"[EFSR] {ef_res.comment}"
                        if ef_res.is_outstation:
                            outstation_days += 1
                        extra_days_total += ef_res.extra_days
                    else:
                        efsr_applied = True
                        st, ef_note, c_fill, late_used, is_out, ex_d = _evaluate_efsr_day_with_policy(
                            emp_code, dt_cur, efsr_emp, late_used, policy, ph_set, master_map, dept_rules_map,
                        )
                        note = ef_note
                        if is_out:
                            outstation_days += 1
                        extra_days_total += ex_d

            final_st[d] = st
            final_note[d] = note
            final_fill[d] = c_fill

        # Apply WO sandwich rule across EFSR-evaluated days within 1..max_day
        if efsr_applied:
            _apply_wo_sandwich_to_map(
                emp_code, yr, mo, 1, max_day, final_st, final_note, policy, master_map, dept_rules_map,
            )

        for d in range(1, max_day + 1):
            st = final_st.get(d, "")
            if st:
                _apply_status_cell(
                    ws.cell(row=out_row, column=9 + d),
                    st,
                    final_note.get(d, ""),
                    paint=True,
                    fills=fills,
                    custom_fill=final_fill.get(d),
                )

        if max_day >= 1:
            apply_sandwich_to_row(
                ws, out_row, first_day_col, first_day_col + max_day - 1,
                yr, mo, ph_set, fills=fills, policy=policy, log_changes=False,
            )

        _write_summary_formulas(ws, out_row, first_day_col, last_day_col, col_sum, has_efsr=has_efsr)
        ws.cell(row=out_row, column=col_sum + 6, value=late_used)
        if has_efsr:
            ws.cell(row=out_row, column=col_sum + 11, value=outstation_days)
            ws.cell(row=out_row, column=col_sum + 12, value=extra_days_total)
        out_row += 1

    last_emp_row = out_row - 1
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    sum_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    center = Alignment(horizontal="center", vertical="center")

    for r in range(4, 6):
        for c in range(1, col_sum + sum_col_count):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(bold=True, color="FFFFFF" if (r == 4 and c <= 9) else "000000")
            cell.alignment = center
            if r == 4 and c <= 9:
                cell.fill = hdr_fill
            elif c >= col_sum:
                cell.fill = sum_fill

    for r in range(4, max(5, last_emp_row) + 1):
        for c in range(1, col_sum + sum_col_count):
            cell = ws.cell(row=r, column=c)
            cell.border = thin_border
            if r >= 6 and c >= first_day_col:
                cell.alignment = center

    if last_emp_row >= 6:
        rng_str = f"{get_column_letter(first_day_col)}6:{get_column_letter(last_day_col)}{last_emp_row}"
        for code in ALL_STATUS_CODES:
            ws.conditional_formatting.add(
                rng_str, CellIsRule(operator="equal", formula=[f'"{code}"'], fill=fills[code])
            )

        dv = DataValidation(type="list", formula1=f'"{",".join(ALL_STATUS_CODES)}"', allow_blank=True)
        dv.showErrorMessage = False
        ws.add_data_validation(dv)
        dv.add(rng_str)

    widths = {1: 6, 2: 9, 3: 20, 4: 28, 5: 28, 6: 10, 7: 12, 8: 14, 9: 12}
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w
    for c in range(first_day_col, last_day_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 4.5
    for c in range(col_sum, col_sum + 6):
        ws.column_dimensions[get_column_letter(c)].width = 5
    ws.column_dimensions[get_column_letter(col_sum + 6)].width = 15
    for c in range(col_sum + 7, col_sum + sum_col_count):
        ws.column_dimensions[get_column_letter(c)].width = 12 if c >= col_sum + 11 else 6

    ws.freeze_panes = "J6"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _write_out_sheets(
    wb_out: openpyxl.Workbook,
    blocks: list[dict[str, object]],
    company: str,
    yr: int,
    mo: int,
    max_day: int,
    days_in_mo: int,
    day_col: dict[int, int],
    policy: PolicyConfig,
    ph_set: set[str],
    master_map: dict[str, tuple[str, str, str, str, str, str]],
    dept_rules_map: dict[str, dict[str, object]],
    fills: dict[str, PatternFill],
    efsr_ds: EFSRDataset | None = None,
    shift_defs: dict[str, dict[str, object]] | None = None,
    shift_roster_map: dict[tuple[str, str], str] | None = None,
) -> list[str]:
    """Write company sheets for all available companies (from DB/Master) for ALL or a single sheet."""
    not_in_master: list[str] = []
    if company == "ALL":
        try:
            dyn_comps = [c.strip().upper() for c in (get_company_codes() or []) if c.strip() and c.strip().upper() != "NONE"]
        except Exception:
            dyn_comps = []
        company_order = dyn_comps or ["IAM", "KIAM", "IESG"]
        grouped: dict[str, list[dict[str, object]]] = {c: [] for c in company_order}
        extra: list[dict[str, object]] = []
        for b in blocks:
            rec = b["rec"]
            c_tag = rec[5].strip().upper() if rec else ""
            if c_tag and c_tag != "NONE":
                if c_tag not in grouped:
                    grouped[c_tag] = []
                    company_order.append(c_tag)
                grouped[c_tag].append(b)
            else:
                extra.append(b)

        for idx, comp_name in enumerate(company_order):
            ws = wb_out.active if idx == 0 else wb_out.create_sheet(comp_name)
            ws.title = comp_name
            _write_attendance_sheet(
                ws, grouped[comp_name], comp_name, yr, mo, max_day, days_in_mo,
                day_col, policy, ph_set, master_map, dept_rules_map, fills, not_in_master,
                efsr_ds=efsr_ds, shift_defs=shift_defs, shift_roster_map=shift_roster_map,
            )
        if extra:
            ws_extra = wb_out.create_sheet("NOT_IN_MASTER")
            _write_attendance_sheet(
                ws_extra, extra, "NOT_IN_MASTER", yr, mo, max_day, days_in_mo,
                day_col, policy, ph_set, master_map, dept_rules_map, fills, not_in_master,
                efsr_ds=efsr_ds, shift_defs=shift_defs, shift_roster_map=shift_roster_map,
            )
    else:
        dt_first = dt_mod.date(yr, mo, 1)
        ws = wb_out.active
        ws.title = f"Attendance {dt_first.strftime('%b-%Y')}"
        _write_attendance_sheet(
            ws, blocks, company, yr, mo, max_day, days_in_mo,
            day_col, policy, ph_set, master_map, dept_rules_map, fills, not_in_master,
            efsr_ds=efsr_ds, shift_defs=shift_defs, shift_roster_map=shift_roster_map,
        )
    return not_in_master


def generate_attendance(
    form_j_path: str,
    out_path: str,
    company: str,
    policy: PolicyConfig,
    log_cb: Callable[[str], None] | None = None,
    efsr_paths: dict[str, str] | None = None,
    till_current_date: bool = True,
    as_of_date: dt_mod.date | None = None,
    apply_shift_roster: bool = True,
) -> dict[str, object]:
    """Generate a formatted attendance register .xlsx from Form J and/or EFSR reports."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    ph_set = set(policy.public_holidays)
    excl_set = {norm_id(k) for k in policy.exclude_ids}
    company = company.upper().strip() or "ALL"
    master_map = merged_master(policy)
    dept_rules_map = {k.strip().lower(): v for k, v in policy.dept_rules.items()}
    fills = get_status_fills(policy)

    efsr_ds: EFSRDataset | None = None
    if efsr_paths and any(str(v).strip() for v in efsr_paths.values()):
        efsr_ds = load_efsr_dataset(efsr_paths, master_map, log_cb=log)

    has_form_j = bool(form_j_path and str(form_j_path).strip() and os.path.exists(form_j_path))
    if not has_form_j and efsr_ds is None:
        raise ValueError("Please provide a Form J report or EFSR export files.")

    wb_src = None
    tmp_dir = None
    try:
        blocks: list[dict[str, object]] = []
        seen_codes: set[str] = set()
        left_skipped = 0
        excl_skipped = 0
        comp_skipped = 0
        nim_empty_skipped = 0
        bad_blocks = 0
        form_j_comp_counts: dict[str, int] = {}
        skipped_for_db: list[tuple[str, str, str, str, str, str, int, int]] = []

        if has_form_j:
            log(f"Opening Form J: {form_j_path}")
            wb_src, tmp_dir = _open_workbook_with_xls_support(form_j_path, data_only=True)
            mo, yr, day_col, max_day, parsed_sheets = _iter_form_j_sheets(wb_src, log_cb=log)
            _assert_month_unlocked(yr, mo)
            days_in_mo = calendar.monthrange(yr, mo)[1]
            log(
                f"Parsed Form J for {dt_mod.date(yr, mo, 1).strftime('%B %Y')} "
                f"(days 1..{max_day}, {len(parsed_sheets)} sheet(s))."
            )

            for src, hdr_row, name_col, s_day_col, s_max_day in parsed_sheets:
                for r in range(hdr_row + 1, src.max_row + 1):
                    t = _cell_text(src, r, name_col).strip()
                    if t.lower().startswith("name:"):
                        in_lbl = _cell_text(src, r + 1, name_col + 1).strip().lower()
                        out_lbl = _cell_text(src, r + 2, name_col + 1).strip().lower()
                        if in_lbl != "intime" or out_lbl != "outtime":
                            bad_blocks += 1
                            continue
                        code = extract_id(_cell_text(src, r + 1, name_col))
                        nid = norm_id(code)
                        if nid in seen_codes:
                            continue
                        rec = master_map.get(nid)
                        if is_left_id(code, policy):
                            left_skipped += 1
                            continue
                        if company != "ALL":
                            if not rec or rec[5].upper() != company:
                                comp_skipped += 1
                                if not rec or (rec[5] or "").strip().upper() in ("", "NONE"):
                                    skipped_for_db.append((
                                        nid, code, t[5:].strip(),
                                        rec[1] if rec else "", rec[4] if rec else "ESSL",
                                        "Skipped (Not in Master / Unassigned)", yr, mo,
                                    ))
                                continue
                        if nid in excl_set:
                            excl_skipped += 1
                            if not rec or (rec[5] or "").strip().upper() in ("", "NONE"):
                                skipped_for_db.append((
                                    nid, code, t[5:].strip(),
                                    rec[1] if rec else "", rec[4] if rec else "ESSL",
                                    "Skipped (Excluded & Unassigned)", yr, mo,
                                ))
                            continue
                        in_a, out_a = read_block(src, r, s_day_col, s_max_day)
                        has_any_punch = any(in_a.get(d, -1) >= 0 or out_a.get(d, -1) >= 0 for d in range(1, s_max_day + 1))
                        if rec is None and not has_any_punch:
                            nim_empty_skipped += 1
                            skipped_for_db.append((
                                nid, code, t[5:].strip(), "", "ESSL",
                                "Skipped (Not in Master - 0 Punches)", yr, mo,
                            ))
                            continue
                        if rec is None:
                            skipped_for_db.append((
                                nid, code, t[5:].strip(), "", "ESSL",
                                "Not in Master (Form J)", yr, mo,
                            ))
                        elif (rec[5] or "").strip().upper() in ("", "NONE"):
                            skipped_for_db.append((
                                nid, code, rec[0] or t[5:].strip(), rec[1], rec[4],
                                "Unassigned Company (Form J)", yr, mo,
                            ))
                        c_tag = rec[5].upper() if rec else "NOT_IN_MASTER"
                        form_j_comp_counts[c_tag] = form_j_comp_counts.get(c_tag, 0) + 1
                        seen_codes.add(nid)
                        blocks.append({
                            "code": code,
                            "name": t[5:].strip(),
                            "in_a": in_a,
                            "out_a": out_a,
                            "rec": rec,
                        })
        else:
            if efsr_ds is None or not efsr_ds.year or not efsr_ds.month:
                raise ValueError("Could not determine month/year from EFSR files.")
            yr, mo = efsr_ds.year, efsr_ds.month
            _assert_month_unlocked(yr, mo)
            days_in_mo = calendar.monthrange(yr, mo)[1]
            max_day = days_in_mo
            day_col = {d: d for d in range(1, max_day + 1)}
            log(f"EFSR-only mode for {dt_mod.date(yr, mo, 1).strftime('%B %Y')} (days 1..{max_day}).")

        master_added_no_formj = 0
        for nid, rec in master_map.items():
            if nid not in seen_codes and nid not in excl_set and not is_left_id(nid, policy):
                if company == "ALL" or rec[5].upper() == company:
                    master_added_no_formj += 1
                    seen_codes.add(nid)
                    blocks.append({
                        "code": rec[3],
                        "name": rec[2] or rec[0],
                        "in_a": {d: -1 for d in range(1, 32)},
                        "out_a": {d: -1 for d in range(1, 32)},
                        "rec": rec,
                    })

        if efsr_ds is not None and company == "ALL":
            for e_key, e_emp in efsr_ds.employees.items():
                if e_key.startswith("NAME:") or e_key in seen_codes or e_key in excl_set or is_left_id(e_key, policy):
                    continue
                if e_emp.days or e_emp.checkins or e_emp.tasks:
                    seen_codes.add(e_key)
                    blocks.append({
                        "code": e_key,
                        "name": e_emp.emp_name or e_key,
                        "in_a": {d: -1 for d in range(1, 32)},
                        "out_a": {d: -1 for d in range(1, 32)},
                        "rec": master_map.get(e_key),
                    })

        fj_summary = ", ".join(f"{k}: {v}" for k, v in sorted(form_j_comp_counts.items())) or "none"
        log(
            f"Form J blocks -> {fj_summary} | Master not in Form J: {master_added_no_formj} | "
            f"Skipped LEFT: {left_skipped} | Skipped inactive Not-in-Master (0 punches): {nim_empty_skipped}"
        )

        if not blocks:
            raise ValueError(f"No active employees found for company: {company}")

        def sort_key(b: dict[str, object]) -> tuple[str, str]:
            rec = b["rec"]
            if rec:
                dept = rec[1].strip().upper()
                nm = (rec[0] or rec[2]).strip().upper()
            else:
                dept = "NOT IN MASTER"
                nm = str(b["name"]).strip().upper()
            return dept, nm

        blocks.sort(key=sort_key)

        calc_max_day = max_day
        if till_current_date:
            ref_dt = as_of_date or dt_mod.date.today()
            if (yr, mo) == (ref_dt.year, ref_dt.month):
                calc_max_day = min(max_day, ref_dt.day)
            elif (yr, mo) > (ref_dt.year, ref_dt.month):
                calc_max_day = 0
            log(f"Calculating attendance till current date: day 1..{calc_max_day} (as of {ref_dt.isoformat()})")

        shift_defs_g: dict[str, dict[str, object]] = {}
        shift_rmap_g: dict[tuple[str, str], str] = {}
        if apply_shift_roster:
            try:
                from attendance_db import load_shift_roster_map
                d_from = f"{yr:04d}-{mo:02d}-01"
                d_to = f"{yr:04d}-{mo:02d}-{days_in_mo:02d}"
                shift_defs_g, shift_rmap_g = load_shift_roster_map(d_from, d_to)
                if shift_rmap_g:
                    log(f"Loaded {len(shift_rmap_g)} shift/time-slot roster entries for {d_from}..{d_to}.")
            except Exception:
                shift_defs_g, shift_rmap_g = {}, {}

        wb_out = openpyxl.Workbook()
        not_in_master = _write_out_sheets(
            wb_out, blocks, company, yr, mo, calc_max_day, days_in_mo,
            day_col, policy, ph_set, master_map, dept_rules_map, fills,
            efsr_ds=efsr_ds, shift_defs=shift_defs_g, shift_roster_map=shift_rmap_g,
        )
        try:
            _apply_doj_and_left_to_wb(wb_out, yr, mo, calc_max_day, policy, fills)
        except Exception as exc:
            log(f"Warning: NJ/LEFT marking skipped ({exc})")

        wb_out.save(out_path)
        try:
            sync_master_to_db(policy)
            import_register_to_db(out_path, wb=wb_out)
            if skipped_for_db:
                save_skipped_generation_employees(skipped_for_db)
        except Exception as exc:
            log(f"Warning: DB sync skipped ({exc})")
        log(f"Saved attendance register to: {out_path}")
        return {
            "employees": len(blocks),
            "left_skipped": left_skipped,
            "excl_skipped": excl_skipped,
            "comp_skipped": comp_skipped,
            "not_in_master": not_in_master,
            "bad_blocks": bad_blocks,
            "out_path": out_path,
        }
    finally:
        if wb_src is not None:
            wb_src.close()
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)


def _find_day_header(ws, mo: int, yr: int) -> tuple[int, dict[int, int]] | None:
    for r in range(1, min(ws.max_row, 20) + 1):
        tmp: dict[int, int] = {}
        prev = 0
        inc = 0
        for c in range(1, min(ws.max_column, 150) + 1):
            v = ws.cell(row=r, column=c).value
            d = 0
            if isinstance(v, dt_mod.datetime) and v.month == mo and v.year == yr:
                d = v.day
            elif isinstance(v, (int, float)) and 1 <= v <= 31 and v == int(v):
                d = int(v)
            elif isinstance(v, str) and v.strip().isdigit():
                val = int(v.strip())
                if 1 <= val <= 31:
                    d = val
            if d > 0:
                tmp.setdefault(d, c)
                if d > prev:
                    inc += 1
                prev = d
        if inc >= 9:
            return r, tmp
    return None


def _sync_master_types_in_fin(
    wb_fin,
    row_map: dict[str, tuple[object, int, dict[int, int]]],
    type_col_map: dict[int, int],
    dup_keys: set[str],
    excl_set: set[str],
    target_set: set[str] | None,
    master_map: dict[str, tuple[str, ...]],
    policy: PolicyConfig,
    log: Callable[[str], None],
) -> tuple[int, set[str]]:
    """Sync Type column mismatches in finalised workbook from Database Master."""
    type_updated = 0
    type_changed_ids: set[str] = set()
    for k, (ws_fin, f_row, _f_day) in row_map.items():
        if k in dup_keys:
            continue
        t_col = type_col_map.get(id(ws_fin))
        if t_col is None:
            continue
        emp_code = _cell_text(ws_fin, f_row, 2).strip() or k
        nid = norm_id(emp_code)
        if nid in excl_set or is_left_id(emp_code, policy):
            continue
        if target_set is not None and nid not in target_set:
            continue
        rec = master_map.get(nid)
        if not rec:
            continue
        master_type = (rec[4] or "").strip()
        sheet_type = _cell_text(ws_fin, f_row, t_col).strip()
        if master_type and sheet_type.upper() != master_type.upper():
            ws_fin.cell(row=f_row, column=t_col, value=master_type)
            type_updated += 1
            type_changed_ids.add(nid)
            emp_nm = _cell_text(ws_fin, f_row, 4).strip() or rec[0] or emp_code
            _log_sheet_change(
                wb_fin, "Update Finalised (Master Sync)", emp_code, emp_nm,
                f"Type mismatch corrected: {sheet_type or '(Blank)'} -> {master_type}",
            )
            log(f"Synced Type for {emp_code} ({emp_nm}): {sheet_type or '(Blank)'} -> {master_type}")
    return type_updated, type_changed_ids


def update_finalised_attendance(
    form_j_path: str,
    finalised_path: str,
    lo: int,
    hi: int,
    policy: PolicyConfig,
    log_cb: Callable[[str], None] | None = None,
    month: int | None = None,
    year: int | None = None,
    efsr_paths: dict[str, str] | None = None,
    till_current_date: bool = True,
    as_of_date: dt_mod.date | None = None,
    target_emp_ids: set[str] | list[str] | None = None,
    overwrite_existing: bool = False,
    apply_shift_roster: bool = True,
) -> dict[str, object]:
    """Update a finalised .xlsx/.xlsm attendance sheet for day range [lo..hi] from Form J and/or EFSR.

    When target_emp_ids is provided (non-empty), only matching employee IDs are updated.
    When overwrite_existing is True (or an employee's Type was just synced from Master), existing cells in [lo..hi] are re-evaluated.
    """
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    fin_p = Path(finalised_path)
    if fin_p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Finalised file must be .xlsx or .xlsm.")

    ph_set = set(policy.public_holidays)
    excl_set = {norm_id(k) for k in policy.exclude_ids}
    target_set = {norm_id(str(x)) for x in target_emp_ids if str(x).strip()} if target_emp_ids else None
    if target_set is not None:
        log(f"Filtering update to {len(target_set)} selected employee(s).")
    master_map = merged_master(policy)
    dept_rules_map = {k.strip().lower(): v for k, v in policy.dept_rules.items()}
    fills = get_status_fills(policy)

    efsr_ds: EFSRDataset | None = None
    if efsr_paths and any(str(v).strip() for v in efsr_paths.values()):
        efsr_ds = load_efsr_dataset(efsr_paths, master_map, log_cb=log)

    has_form_j = bool(form_j_path and str(form_j_path).strip() and os.path.exists(form_j_path))
    if not has_form_j and efsr_ds is None:
        raise ValueError("Please provide a Form J report or EFSR export files.")

    wb_src = None
    tmp_dir = None
    try:
        parsed_sheets: list[tuple[object, int, int, dict[int, int], int]] = []
        if has_form_j:
            wb_src, tmp_dir = _open_workbook_with_xls_support(form_j_path, data_only=True)
            mo, yr, _, max_day, parsed_sheets = _iter_form_j_sheets(
                wb_src, default_mo=month, default_yr=year, log_cb=log
            )
            if month and year and 1 <= month <= 12 and year >= 2000:
                mo, yr = month, year
            days_in_mo = calendar.monthrange(yr, mo)[1]
        else:
            yr = int(year or (efsr_ds.year if efsr_ds else 0) or 0)
            mo = int(month or (efsr_ds.month if efsr_ds else 0) or 0)
            if not (1 <= mo <= 12) or yr < 2000:
                raise ValueError("Could not determine month/year from EFSR files.")
            days_in_mo = calendar.monthrange(yr, mo)[1]
            max_day = days_in_mo

        _assert_month_unlocked(yr, mo)
        eff_hi = min(hi, max_day, days_in_mo)
        if till_current_date:
            ref_dt = as_of_date or dt_mod.date.today()
            if (yr, mo) == (ref_dt.year, ref_dt.month):
                eff_hi = min(eff_hi, ref_dt.day)
            elif (yr, mo) > (ref_dt.year, ref_dt.month):
                eff_hi = 0
            log(f"Updating attendance till current date: day {lo}..{eff_hi} (as of {ref_dt.isoformat()})")

        if lo < 1 or hi < lo or hi > days_in_mo:
            raise ValueError(f"Invalid day range {lo}..{hi} for {mo}/{yr} (daysInMonth={days_in_mo}).")

        backup_path = _create_backup_snapshot(finalised_path)
        log(f"Backup saved: {backup_path}")

        keep_vba = fin_p.suffix.lower() == ".xlsm"
        wb_fin = openpyxl.load_workbook(finalised_path, keep_vba=keep_vba)
        fin_sheets: list[tuple[object, int, dict[int, int]]] = []
        for ws in wb_fin.worksheets:
            if ws.title.lower() == "change log":
                continue
            found_hdr = _find_day_header(ws, mo, yr)
            if found_hdr:
                fin_sheets.append((ws, found_hdr[0], found_hdr[1]))
        if not fin_sheets:
            raise ValueError("Could not find day header row in the finalised sheet.")

        row_map: dict[str, tuple[object, int, dict[int, int]]] = {}
        type_col_map: dict[int, int] = {}
        dup_keys: set[str] = set()
        for ws_fin, f_hdr, f_day in fin_sheets:
            f_code = 2
            f_type: int | None = None
            for r_chk in range(max(1, f_hdr - 1), f_hdr + 2):
                for c_chk in range(1, 13):
                    txt = _cell_text(ws_fin, r_chk, c_chk).strip().lower()
                    if txt == "id" or "code" in txt or ("emp" in txt and "id" in txt):
                        f_code = c_chk
                    elif txt == "type":
                        f_type = c_chk
            if f_type is not None:
                type_col_map[id(ws_fin)] = f_type

            for r in range(f_hdr + 1, ws_fin.max_row + 1):
                k = key_id(_cell_text(ws_fin, r, f_code))
                if k:
                    if k in row_map:
                        dup_keys.add(k)
                    else:
                        row_map[k] = (ws_fin, r, f_day)

        done_ids: set[str] = set()
        updated = 0
        off_updated = 0
        off_kept = 0
        filled_blank = 0
        skipped_existing = 0
        left_skipped = 0
        dup_skipped = 0
        type_updated = 0
        type_changed_ids: set[str] = set()
        fj_punched_days: dict[str, set[int]] = {}
        fj_filled_absent: dict[str, set[int]] = {}

        type_updated, type_changed_ids = _sync_master_types_in_fin(
            wb_fin, row_map, type_col_map, dup_keys, excl_set, target_set, master_map, policy, log,
        )

        # Auto-detect & add mapped employees (including newly created companies) if missing from wb_fin
        _sheet_by_comp: dict[str, tuple[object, dict[int, int], int]] = {}
        for _ws_f, _hdr_f, _fd_f in fin_sheets:
            _cs_f = 0
            for _cc in range(8, _ws_f.max_column + 1):
                if _cell_text(_ws_f, _hdr_f, _cc).strip() == "P":
                    _cs_f = _cc
                    break
            if _cs_f <= 0:
                _cs_f = (max(_fd_f.values()) + 1) if _fd_f else (10 + days_in_mo)
            _sheet_by_comp[_ws_f.title.strip().upper()] = (_ws_f, _fd_f, _cs_f)

        def _ensure_mapped_row_in_fin(emp_code_s: str) -> bool:
            _nid = norm_id(emp_code_s)
            _k = key_id(emp_code_s)
            if _k in row_map or _k in dup_keys:
                return _k in row_map
            _rec = master_map.get(_nid)
            if not _rec:
                return False
            _ctag = _rec[5].strip().upper()
            if not _ctag or _ctag == "NONE":
                return False
            if _ctag not in _sheet_by_comp:
                _new_ws = wb_fin.create_sheet(_ctag[:31])
                _write_attendance_sheet(
                    _new_ws, [], _ctag, yr, mo, eff_hi, days_in_mo,
                    {d: 10 + d for d in range(1, days_in_mo + 1)}, policy, ph_set, master_map, dept_rules_map, fills, [],
                    efsr_ds=efsr_ds,
                )
                _fd_n = _find_day_header(_new_ws, mo, yr)
                _cs_n = 10 + days_in_mo
                if _fd_n:
                    _sheet_by_comp[_ctag] = (_new_ws, _fd_n[1], _cs_n)
                    fin_sheets.append((_new_ws, 4, _fd_n[1]))
                    type_col_map[id(_new_ws)] = 7
                log(f"Auto-created sheet '{_ctag}' in finalised workbook for mapped employee(s).")
            if _ctag not in _sheet_by_comp:
                return False
            _ws_t, _f_day_t, _cs_t = _sheet_by_comp[_ctag]
            _fdc_t = min(_f_day_t.values()) if _f_day_t else 10
            _last_r = 5
            for _rr in range(6, _ws_t.max_row + 1):
                if _cell_text(_ws_t, _rr, 2).strip():
                    _last_r = _rr
            _nr = _last_r + 1
            _ws_t.cell(row=_nr, column=1, value=_nr - 5)
            _id_c = _ws_t.cell(row=_nr, column=2, value=_rec[3] or emp_code_s)
            _id_c.number_format = "@"
            _ws_t.cell(row=_nr, column=3, value=_rec[1])
            _ws_t.cell(row=_nr, column=4, value=_rec[0])
            _ws_t.cell(row=_nr, column=5, value=_rec[2])
            _ws_t.cell(row=_nr, column=6, value=_ctag)
            _ws_t.cell(row=_nr, column=7, value=_rec[4] or "ESSL")
            if _fdc_t >= 9:
                _ws_t.cell(row=_nr, column=8, value=_rec[6])
            if _fdc_t >= 10:
                _ws_t.cell(row=_nr, column=9, value=_rec[9])
            _write_summary_formulas(_ws_t, _nr, _fdc_t, _cs_t - 1, _cs_t)
            _ws_t.cell(row=_nr, column=_cs_t + 6, value=0)
            row_map[_k] = (_ws_t, _nr, _f_day_t)
            _log_sheet_change(wb_fin, "AUTO_ADD", emp_code_s, _rec[0], f"Auto-added mapped employee to {_ctag} row {_nr}")
            return True

        for src, hdr_row, name_col, s_day_col, s_max_day in parsed_sheets:
            for r in range(hdr_row + 1, src.max_row + 1):
                t = _cell_text(src, r, name_col).strip()
                if not t.lower().startswith("name:"):
                    continue
                in_lbl = _cell_text(src, r + 1, name_col + 1).strip().lower()
                out_lbl = _cell_text(src, r + 2, name_col + 1).strip().lower()
                if in_lbl != "intime" or out_lbl != "outtime":
                    continue
                code = extract_id(_cell_text(src, r + 1, name_col))
                nid = norm_id(code)
                k = key_id(code)

                if nid in excl_set or is_left_id(code, policy):
                    left_skipped += 1
                    continue
                if target_set is not None and nid not in target_set:
                    continue
                if k in dup_keys:
                    dup_skipped += 1
                    continue
                if k not in row_map:
                    if not _ensure_mapped_row_in_fin(code):
                        continue
                if k in done_ids:
                    continue

                done_ids.add(k)
                ws_fin, f_row, f_day = row_map[k]
                in_a, out_a = read_block(src, r, s_day_col, s_max_day)
                rec_u = master_map.get(nid)
                t_col_u = type_col_map.get(id(ws_fin), 7)
                emp_type_u = rec_u[4].strip().upper() if rec_u else _cell_text(ws_fin, f_row, t_col_u).strip().upper()
                eval_max = min(s_max_day, eff_hi)
                if emp_type_u == "ESSL+EFSR" and efsr_ds is not None:
                    mis_u = rec_u[0] if rec_u else _cell_text(ws_fin, f_row, 4).strip()
                    essl_u = rec_u[2] if rec_u else _cell_text(ws_fin, f_row, 5).strip()
                    ef_u = efsr_ds.get_emp(code, mis_u, essl_u)
                    if ef_u is not None:
                        eval_max = eff_hi
                        for d in range(1, days_in_mo + 1):
                            c_in, c_out = _combine_essl_efsr_punches(
                                in_a.get(d, -1), out_a.get(d, -1), ef_u, dt_mod.date(yr, mo, d),
                            )
                            in_a[d] = c_in
                            out_a[d] = c_out
                fj_punched_days[k] = {d for d in range(lo, eff_hi + 1) if in_a.get(d, -1) >= 0 or out_a.get(d, -1) >= 0}
                ext_st: dict[int, str] = {}
                for d in range(1, days_in_mo + 1):
                    if d in f_day:
                        ext_st[d] = _cell_text(ws_fin, f_row, f_day[d]).strip().upper()

                if eff_hi >= lo:
                    prior_grace = 0
                    for d_prev in range(1, lo):
                        if d_prev not in s_day_col and d_prev in f_day:
                            c_prev = ws_fin.cell(row=f_row, column=f_day[d_prev])
                            if c_prev.comment and "grace late" in (c_prev.comment.text or "").lower():
                                prior_grace += 1
                    shift_defs_u: dict[str, dict[str, object]] = {}
                    shift_rmap_u: dict[tuple[str, str], str] = {}
                    if apply_shift_roster:
                        try:
                            from attendance_db import load_shift_roster_map
                            shift_defs_u, shift_rmap_u = load_shift_roster_map(
                                f"{yr:04d}-{mo:02d}-01", f"{yr:04d}-{mo:02d}-{days_in_mo:02d}"
                            )
                        except Exception:
                            shift_defs_u, shift_rmap_u = {}, {}
                    st_a, note_a, _ = compute_month(
                        code, yr, mo, eval_max, s_day_col, in_a, out_a, lo, eff_hi, ext_st, policy, ph_set,
                        master_map=master_map, dept_rules_map=dept_rules_map,
                        initial_late_used=prior_grace,
                        shift_defs=shift_defs_u, shift_roster_map=shift_rmap_u,
                    )
                else:
                    st_a, note_a = {}, {}

                for d in range(lo, eff_hi + 1):
                    if d not in f_day:
                        continue
                    col_idx = f_day[d]
                    cel = ws_fin.cell(row=f_row, column=col_idx)
                    ex_val = _cell_text(ws_fin, f_row, col_idx).strip().upper()
                    if ex_val in ("WO", "PH"):
                        in_m, out_m = in_a[d], out_a[d]
                        kind = "Public Holiday" if ex_val == "PH" else "Weekly Off"
                        eff_r = resolve_emp_rules(code, policy, master_map=master_map, dept_rules_map=dept_rules_map)
                        woph_full = int(eff_r["wo_ph_full_day_mins"])
                        wk_st, wk_note = "", ""
                        if in_m >= 0 and out_m > in_m:
                            dur = out_m - in_m
                            wk_st = "PW" if dur >= woph_full else "HW"
                            lbl = "Present (full day)" if wk_st == "PW" else "Half day worked"
                            wk_note = f"{lbl} on {kind}. {describe_punches(in_m, out_m)}"
                        elif in_m >= 0 or out_m >= 0:
                            wk_st = "HW"
                            wk_note = f"Punch missing on {kind}. {describe_punches(in_m, out_m)}"
                        if wk_st:
                            _apply_status_cell(cel, wk_st, wk_note, paint=True, fills=fills)
                            off_updated += 1
                            dt_s = dt_mod.date(yr, mo, d).strftime("%d-%b-%Y")
                            emp_nm = _cell_text(ws_fin, f_row, 4).strip() or code
                            _log_sheet_change(
                                wb_fin, "Update Finalised (Form J)", code, emp_nm,
                                f"{dt_s}: {ex_val} -> {wk_st} | {wk_note}",
                            )
                        else:
                            off_kept += 1
                    elif ex_val == "" or overwrite_existing or (nid in type_changed_ids and ex_val not in ("L", "WFH", "CO", "LWP", "L_NA", "LR")):
                        st = st_a.get(d, "")
                        if st:
                            n_txt = note_a.get(d, "")
                            old_note = cel.comment.text if cel.comment else ""
                            if ex_val != st or old_note != n_txt:
                                _apply_status_cell(cel, st, n_txt, paint=True, fills=fills)
                                filled_blank += 1
                                dt_s = dt_mod.date(yr, mo, d).strftime("%d-%b-%Y")
                                emp_nm = _cell_text(ws_fin, f_row, 4).strip() or code
                                old_disp = ex_val if ex_val else "(Blank)"
                                _log_sheet_change(
                                    wb_fin, "Update Finalised (Form J)", code, emp_nm,
                                    f"{dt_s}: {old_disp} -> {st}" + (f" | {n_txt}" if n_txt else ""),
                                )
                            if st == "A" and d not in fj_punched_days[k]:
                                fj_filled_absent.setdefault(k, set()).add(d)
                    else:
                        skipped_existing += 1
                updated += 1

        # Apply EFSR updates for EFSR & ESSL+EFSR employees in row_map
        if efsr_ds is not None and eff_hi >= lo:
            for k, (ws_fin, f_row, f_day) in row_map.items():
                if k in dup_keys:
                    continue
                emp_code = _cell_text(ws_fin, f_row, 2).strip() or k
                nid = norm_id(emp_code)
                if nid in excl_set or is_left_id(emp_code, policy):
                    continue
                if target_set is not None and nid not in target_set:
                    continue
                rec = master_map.get(nid)
                emp_type = rec[4].strip().upper() if rec else _cell_text(ws_fin, f_row, type_col_map.get(id(ws_fin), 7)).strip().upper()
                if emp_type not in ("EFSR", "ESSL+EFSR", ""):
                    continue
                mis_nm = rec[0] if rec else _cell_text(ws_fin, f_row, 4).strip()
                essl_nm = rec[2] if rec else _cell_text(ws_fin, f_row, 5).strip()
                efsr_emp = efsr_ds.get_emp(emp_code, mis_nm, essl_nm)
                if efsr_emp is None:
                    continue

                punched_set = fj_punched_days.get(k, set())
                fj_abs_set = fj_filled_absent.get(k, set())
                late_used = 0
                ef_st_map: dict[int, str] = {}
                ef_note_map: dict[int, str] = {}
                ef_fill_map: dict[int, PatternFill | None] = {}
                outstation_days = 0
                extra_days_total = 0.0

                for d in range(1, eff_hi + 1):
                    dt_cur = dt_mod.date(yr, mo, d)
                    has_ef_day = (
                        dt_cur in efsr_emp.days
                        or dt_cur in efsr_emp.checkins
                        or dt_cur in efsr_emp.tasks
                        or dt_cur in efsr_emp.distances
                        or dt_cur in efsr_emp.leaves
                    )
                    if not has_ef_day:
                        if d in f_day:
                            c_ex = ws_fin.cell(row=f_row, column=f_day[d])
                            ef_st_map[d] = _cell_text(ws_fin, f_row, f_day[d]).strip().upper()
                            if d < lo and c_ex.comment and "grace late" in (c_ex.comment.text or "").lower():
                                late_used += 1
                        continue
                    st, note, c_fill, late_used, is_out, ex_d = _evaluate_efsr_day_with_policy(
                        emp_code, dt_cur, efsr_emp, late_used, policy, ph_set, master_map, dept_rules_map,
                    )
                    ef_st_map[d] = st
                    ef_note_map[d] = note
                    ef_fill_map[d] = c_fill
                    if is_out:
                        outstation_days += 1
                    extra_days_total += ex_d

                _apply_wo_sandwich_to_map(
                    emp_code, yr, mo, 1, eff_hi, ef_st_map, ef_note_map, policy, master_map, dept_rules_map,
                )

                emp_touched = False
                for d in range(lo, eff_hi + 1):
                    if d not in f_day or d not in ef_st_map:
                        continue
                    if d in punched_set and ef_st_map[d] not in ("L", "L_NA"):
                        continue
                    col_idx = f_day[d]
                    cel = ws_fin.cell(row=f_row, column=col_idx)
                    ex_val = _cell_text(ws_fin, f_row, col_idx).strip().upper()
                    new_st = ef_st_map[d]
                    new_note = ef_note_map.get(d, "")
                    new_fill = ef_fill_map.get(d)

                    if ex_val == "" or overwrite_existing or (nid in type_changed_ids and ex_val not in ("L", "WFH", "CO", "LWP", "L_NA", "LR")) or d in fj_abs_set or (ex_val in ("WO", "PH") and new_st in ("PW", "HW")) or new_st in ("L", "L_NA"):
                        if ex_val == new_st and _cell_text(ws_fin, f_row, col_idx).strip():
                            continue
                        _apply_status_cell(cel, new_st, new_note, paint=True, fills=fills, custom_fill=new_fill)
                        if ex_val == "":
                            filled_blank += 1
                        elif d not in fj_abs_set:
                            off_updated += 1
                        emp_touched = True
                        dt_s = dt_mod.date(yr, mo, d).strftime("%d-%b-%Y")
                        old_disp = ex_val if ex_val else "(Blank)"
                        note_line = new_note.replace("\n", " | ") if new_note else ""
                        _log_sheet_change(
                            wb_fin, "Update Finalised (EFSR)", emp_code, mis_nm or emp_code,
                            f"{dt_s}: {old_disp} -> {new_st}" + (f" | {note_line}" if note_line else ""),
                        )

                # Update Outstation Days / Extra Days summary columns if present on the sheet
                hdr_map = {
                    _cell_text(ws_fin, 4, c).strip().lower(): c
                    for c in range(1, ws_fin.max_column + 1)
                }
                if "outstation days" in hdr_map:
                    ws_fin.cell(row=f_row, column=hdr_map["outstation days"], value=outstation_days)
                if "extra days" in hdr_map:
                    ws_fin.cell(row=f_row, column=hdr_map["extra days"], value=extra_days_total)
                if emp_touched and k not in done_ids:
                    updated += 1

        # Re-evaluate Sandwich Policy (L / WFH / A across WO / PH) for all touched rows up to eff_hi
        if eff_hi >= 1:
            if efsr_ds is not None:
                efsr_keys = {
                    k for k, (ws_f, f_r, _) in row_map.items()
                    if target_set is None or norm_id(_cell_text(ws_f, f_r, 2).strip() or k) in target_set
                }
            else:
                efsr_keys = set()
            touched_keys = done_ids | efsr_keys
            for k in touched_keys:
                if k in dup_keys or k not in row_map:
                    continue
                ws_fin, f_row, f_day = row_map[k]
                day_cols = [f_day[d] for d in range(1, eff_hi + 1) if d in f_day]
                if day_cols:
                    apply_sandwich_to_row(
                        ws_fin, f_row, min(day_cols), max(day_cols),
                        yr, mo, ph_set, fills=fills, policy=policy,
                    )

        try:
            _apply_doj_and_left_to_wb(wb_fin, yr, mo, eff_hi, policy, fills, target_set=target_set)
        except Exception as exc:
            log(f"Warning: NJ/LEFT marking skipped ({exc})")

        wb_fin.save(finalised_path)
        try:
            import_register_to_db(finalised_path)
        except Exception as exc:
            log(f"Warning: DB sync skipped ({exc})")
        log(f"Updated finalised file: {finalised_path}")
        return {
            "updated": updated,
            "off_updated": off_updated,
            "off_kept": off_kept,
            "filled_blank": filled_blank,
            "skipped_existing": skipped_existing,
            "left_skipped": left_skipped,
            "dup_skipped": dup_skipped,
            "type_updated": type_updated,
            "backup_path": backup_path,
        }
    finally:
        if wb_src is not None:
            wb_src.close()
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)


def delete_employees_from_finalised_excel(
    finalised_path: str,
    target_emp_ids: set[str] | list[str],
) -> dict[str, object]:
    """Delete selected employee rows from a finalised attendance workbook (with automatic backup & Sr No renumbering)."""
    fin_p = Path(finalised_path)
    if not fin_p.exists() or fin_p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Selected Finalised File must be an existing .xlsx or .xlsm workbook.")
    target_set = {norm_id(str(x)) for x in (target_emp_ids or []) if str(x).strip()}
    if not target_set:
        raise ValueError("Select or check at least one employee to delete.")

    backup_p = _create_backup_snapshot(finalised_path)
    keep_vba = fin_p.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(finalised_path, keep_vba=keep_vba)
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            sheets = [_get_attendance_sheet(wb)]
        deleted_rows = 0
        touched_sheets: list[str] = []
        for ws, _, _ in sheets:
            mo, yr = _sheet_month_year(ws)
            _assert_month_unlocked(yr, mo)
            rows_to_del: list[tuple[int, str, str]] = []
            for r in range(6, ws.max_row + 1):
                raw_id = _cell_text(ws, r, 2).strip()
                nid = norm_id(raw_id)
                if nid and nid in target_set:
                    emp_nm = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
                    rows_to_del.append((r, raw_id, emp_nm))
            if not rows_to_del:
                continue
            touched_sheets.append(ws.title)
            for r_idx, raw_id, emp_nm in sorted(rows_to_del, key=lambda x: x[0], reverse=True):
                ws.delete_rows(r_idx, 1)
                deleted_rows += 1
                _log_sheet_change(wb, "DELETED_EMP", raw_id, emp_nm, f"Removed from {ws.title}")
            sr = 1
            for r in range(6, ws.max_row + 1):
                if _cell_text(ws, r, 2).strip() or _cell_text(ws, r, 4).strip():
                    ws.cell(row=r, column=1, value=sr)
                    sr += 1
        wb.save(finalised_path)
        return {"deleted": deleted_rows, "sheets": touched_sheets, "backup_path": backup_p}
    finally:
        wb.close()


def _parse_iso_or_dmy_date(val: object) -> dt_mod.date | None:
    if val is None:
        return None
    if isinstance(val, dt_mod.datetime):
        return val.date()
    if isinstance(val, dt_mod.date):
        return val
    s = str(val).strip()
    if not s:
        return None
    iso = parse_dmy_to_iso(s)
    for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return dt_mod.datetime.strptime(iso if fmt == "%Y-%m-%d" else s, fmt).date()
        except Exception:
            pass
    return None


def _apply_doj_and_left_to_wb(
    wb: openpyxl.Workbook,
    yr: int,
    mo: int,
    max_day: int,
    policy: PolicyConfig | None,
    fills: dict[str, PatternFill] | None = None,
    target_set: set[str] | None = None,
    db_file: Path | None = None,
) -> int:
    """Mark days before DOJ as 'NJ' and days after Exit Date (or full month if LEFT) as 'LEFT'."""
    if max_day < 1:
        return 0
    hr_map = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True, db_file=db_file)}
    db_left_ids = get_db_left_ids(db_file=db_file)
    mst_exit: dict[str, tuple[int, str]] = {}
    try:
        conn = get_connection(db_file)
        try:
            for r in conn.execute("SELECT emp_id, is_left, exit_date FROM master_employees WHERE is_left = 1 OR exit_date != ''").fetchall():
                mst_exit[str(r[0]).strip()] = (int(r[1] or 0), str(r[2] or "").strip())
        finally:
            conn.close()
    except Exception:
        pass

    eff_fills = fills if fills is not None else STATUS_FILLS
    days_in_mo = calendar.monthrange(yr, mo)[1]
    hi_d = min(max_day, days_in_mo)
    marked = 0

    sheets = _iter_attendance_sheets(wb)
    for ws, _, _ in sheets:
        fdc = _first_day_col(ws)
        for r in range(6, ws.max_row + 1):
            raw_id = _cell_text(ws, r, 2).strip()
            nid = norm_id(raw_id)
            if not nid:
                continue
            if target_set is not None and nid not in target_set:
                continue
            hr = hr_map.get(nid, {})
            m_left, m_exit = mst_exit.get(nid, (0, ""))

            # 1. Not Joined ('NJ') before DOJ
            doj_dt = _parse_iso_or_dmy_date(hr.get("doj"))
            if doj_dt is not None:
                if (doj_dt.year, doj_dt.month) == (yr, mo) and doj_dt.day > 1:
                    nj_end = min(hi_d, doj_dt.day - 1)
                    note_nj = f"Not Joined (DOJ: {doj_dt.strftime('%d-%b-%Y')})"
                    for d in range(1, nj_end + 1):
                        cel = ws.cell(row=r, column=fdc + d - 1)
                        _apply_status_cell(cel, "NJ", note_nj, paint=True, fills=eff_fills)
                        marked += 1
                elif (doj_dt.year, doj_dt.month) > (yr, mo):
                    note_nj = f"Not Joined (DOJ: {doj_dt.strftime('%d-%b-%Y')})"
                    for d in range(1, hi_d + 1):
                        cel = ws.cell(row=r, column=fdc + d - 1)
                        _apply_status_cell(cel, "NJ", note_nj, paint=True, fills=eff_fills)
                        marked += 1

            # 2. LEFT ('LEFT') after exit date (or entire month if marked LEFT without exit date in/after month)
            is_left_emp = (
                is_left_id(nid, policy)
                or (nid in db_left_ids)
                or bool(hr.get("is_left"))
                or bool(m_left)
            )
            if is_left_emp:
                exit_raw = str(hr.get("date_of_exit") or m_exit or "").strip()
                if not exit_raw and policy is not None:
                    lbl = str(policy.custom_left_ids.get(nid, ""))
                    if "(Exit:" in lbl:
                        exit_raw = lbl.split("(Exit:", 1)[1].rstrip(")").strip()
                exit_dt = _parse_iso_or_dmy_date(exit_raw)
                if exit_dt is not None:
                    if (exit_dt.year, exit_dt.month) == (yr, mo):
                        note_l = f"LEFT (Exit: {exit_dt.strftime('%d-%b-%Y')})"
                        for d in range(max(1, exit_dt.day + 1), hi_d + 1):
                            cel = ws.cell(row=r, column=fdc + d - 1)
                            _apply_status_cell(cel, "LEFT", note_l, paint=True, fills=eff_fills)
                            marked += 1
                    elif (exit_dt.year, exit_dt.month) < (yr, mo):
                        note_l = f"LEFT (Exit: {exit_dt.strftime('%d-%b-%Y')})"
                        for d in range(1, hi_d + 1):
                            cel = ws.cell(row=r, column=fdc + d - 1)
                            _apply_status_cell(cel, "LEFT", note_l, paint=True, fills=eff_fills)
                            marked += 1
                else:
                    for d in range(1, hi_d + 1):
                        cel = ws.cell(row=r, column=fdc + d - 1)
                        _apply_status_cell(cel, "LEFT", "LEFT", paint=True, fills=eff_fills)
                        marked += 1
    return marked


def parse_date_list(s: str, days_in_mo: int) -> list[int]:
    """Parse day list like '5', '5-10', '5,8,10', or '5-10,15,20-22' into sorted days."""
    days: set[int] = set()
    for raw_tok in s.split(","):
        tok = raw_tok.strip()
        if not tok:
            continue
        if "-" in tok:
            parts = tok.split("-", 1)
            if not (parts[0].strip().isdigit() and parts[1].strip().isdigit()):
                raise ValueError(f"Invalid range '{tok}'.")
            lo, hi = int(parts[0].strip()), int(parts[1].strip())
            if lo < 1 or hi > days_in_mo or hi < lo:
                raise ValueError(f"Day range '{tok}' out of bounds (1..{days_in_mo}).")
            for d in range(lo, hi + 1):
                days.add(d)
        else:
            if not tok.isdigit():
                raise ValueError(f"Invalid day '{tok}'.")
            d = int(tok)
            if d < 1 or d > days_in_mo:
                raise ValueError(f"Day '{d}' out of bounds (1..{days_in_mo}).")
            days.add(d)
    if not days:
        raise ValueError("No valid days specified.")
    return sorted(days)


def _sheet_month_year(ws) -> tuple[int, int]:
    """Extract (month, year) from cell A1 title ('... - NOVEMBER 2026')."""
    title = _cell_text(ws, 1, 1)
    if "- " in title:
        tail = title.rsplit("- ", 1)[-1].strip().lower()
        for idx, mname in enumerate(MONTH_NAMES, start=1):
            if mname in tail:
                yr_m = re.search(r"(\d{4})", tail)
                if yr_m:
                    return idx, int(yr_m.group(1))
    raise ValueError("Could not read month / year from sheet title (A1).")


def _iter_attendance_sheets(wb) -> list[tuple[object, int, int]]:
    """Find all attendance worksheets, header row (4), and P summary column."""
    found: list[tuple[object, int, int]] = []
    for ws in wb.worksheets:
        if _cell_text(ws, 4, 1).strip().lower() != "sr no":
            continue
        col_sum = 0
        for c in range(8, ws.max_column + 1):
            if _cell_text(ws, 4, c).strip() == "P":
                col_sum = c
                break
        if col_sum > 0:
            found.append((ws, 4, col_sum))
    return found


def _get_attendance_sheet(wb) -> tuple[object, int, int]:
    """Find the attendance worksheet, header row (4), and P summary column."""
    sheets = _iter_attendance_sheets(wb)
    for ws, hdr_r, col_sum in sheets:
        if ws.title.lower().startswith("attendance"):
            return ws, hdr_r, col_sum
    if sheets:
        return sheets[0]
    raise ValueError("Selected sheet does not look like an attendance register (missing 'Sr No' in A4).")


def _create_backup_snapshot(
    file_path: str,
    save_co_snapshot: bool = False,
    db_file: Path | None = None,
) -> str:
    """Save *_backup.<ext> plus a timestamped snapshot in _backups/ (and optional CO DB snapshot)."""
    src = Path(file_path)
    backup_p = src.with_name(f"{src.stem}_backup{src.suffix}")
    shutil.copy2(str(src), str(backup_p))
    ts = dt_mod.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    bkp_dir = src.parent / "_backups"
    ts_p = bkp_dir / f"{src.stem}_{ts}{src.suffix}"
    try:
        bkp_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(str(src), str(ts_p))
        existing = sorted(bkp_dir.glob(f"{src.stem}_*{src.suffix}"), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in existing[15:]:
            try:
                old.unlink()
                co_old = old.with_name(old.name + ".co.json")
                if co_old.exists():
                    co_old.unlink()
            except Exception:
                pass
    except Exception:
        pass
    if save_co_snapshot:
        try:
            co_rows = snapshot_comp_off_state(db_file=db_file)
            payload = json.dumps(co_rows)
            backup_p.with_name(backup_p.name + ".co.json").write_text(payload, encoding="utf-8")
            if ts_p.exists():
                ts_p.with_name(ts_p.name + ".co.json").write_text(payload, encoding="utf-8")
        except Exception:
            pass
    return str(backup_p)


def list_backup_snapshots(finalised_path: str) -> list[dict[str, str]]:
    """Return available backup snapshots (newest first) for a finalised workbook."""
    fin_p = Path(finalised_path)
    snaps: list[dict[str, str]] = []
    bkp_dir = fin_p.parent / "_backups"
    if bkp_dir.exists():
        files = sorted(bkp_dir.glob(f"{fin_p.stem}_*{fin_p.suffix}"), key=lambda p: p.stat().st_mtime, reverse=True)
        for p in files:
            ts_lbl = dt_mod.datetime.fromtimestamp(p.stat().st_mtime).strftime("%d-%b-%Y %H:%M:%S")
            has_co = " (with CO DB)" if p.with_name(p.name + ".co.json").exists() else ""
            snaps.append({"path": str(p), "label": f"{ts_lbl} — {p.name}{has_co}"})
    latest_p = fin_p.with_name(f"{fin_p.stem}_backup{fin_p.suffix}")
    if latest_p.exists():
        ts_lbl = dt_mod.datetime.fromtimestamp(latest_p.stat().st_mtime).strftime("%d-%b-%Y %H:%M:%S")
        has_co = " (with CO DB)" if latest_p.with_name(latest_p.name + ".co.json").exists() else ""
        snaps.append({"path": str(latest_p), "label": f"Latest Backup ({ts_lbl}) — {latest_p.name}{has_co}"})
    return snaps


def rollback_finalised_backup(
    finalised_path: str,
    snapshot_path: str | None = None,
    log_cb: Callable[[str], None] | None = None,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Restore a finalised Excel file from *_backup or a timestamped snapshot, syncing SQLite & CO DB."""
    fin_p = Path(finalised_path)
    if not finalised_path or not str(finalised_path).strip():
        raise ValueError("Please select a Finalised Attendance file first.")
    backup_p = Path(snapshot_path) if snapshot_path else fin_p.with_name(f"{fin_p.stem}_backup{fin_p.suffix}")
    if not backup_p.exists():
        raise FileNotFoundError(f"No backup file found to rollback: {backup_p}")
    shutil.copy2(str(backup_p), str(fin_p))
    try:
        import_register_to_db(str(fin_p), db_file=db_file)
    except Exception as exc:
        if log_cb:
            log_cb(f"Warning: DB sync skipped ({exc})")
    co_restored = False
    co_json_p = backup_p.with_name(backup_p.name + ".co.json")
    if co_json_p.exists():
        try:
            co_rows = json.loads(co_json_p.read_text(encoding="utf-8"))
            if isinstance(co_rows, list):
                restore_comp_off_state(co_rows, db_file=db_file)
                co_restored = True
        except Exception as exc:
            if log_cb:
                log_cb(f"Warning: Comp-OFF DB rollback skipped ({exc})")
    if log_cb:
        log_cb(f"Rolled back {fin_p.name} from {backup_p.name}" + (" (+ Comp-OFF DB restored)." if co_restored else "."))
    return {"restored_path": str(fin_p), "backup_path": str(backup_p), "co_restored": co_restored}


def _log_sheet_change(wb, action: str, emp_id: str, name: str, details: str) -> None:
    """Append an audit entry to the 'Change Log' worksheet."""
    import getpass

    if "Change Log" in wb.sheetnames:
        lg = wb["Change Log"]
    else:
        lg = wb.create_sheet("Change Log")
        lg.append(["Date / Time", "User", "Action", "Emp ID", "Name", "Details"])
        for c, w in enumerate((18, 14, 26, 12, 24, 68), start=1):
            lg.cell(row=1, column=c).font = Font(bold=True)
            lg.column_dimensions[get_column_letter(c)].width = w

    r = lg.max_row + 1
    dt_cell = lg.cell(row=r, column=1, value=dt_mod.datetime.now())
    dt_cell.number_format = "dd-mmm-yyyy hh:mm"
    lg.cell(row=r, column=2, value=getpass.getuser())
    lg.cell(row=r, column=3, value=action)
    id_cell = lg.cell(row=r, column=4, value=str(emp_id))
    id_cell.number_format = "@"
    lg.cell(row=r, column=5, value=name)
    lg.cell(row=r, column=6, value=details)


def apply_sandwich_to_row(
    ws,
    r: int,
    first_day_col: int,
    last_day_col: int,
    yr: int,
    mo: int,
    ph_set: set[str],
    fills: dict[str, PatternFill] | None = None,
    policy: PolicyConfig | None = None,
    log_changes: bool = True,
) -> None:
    """Re-evaluate Sandwich policy (L / WFH / A across WO / PH) for one row."""
    emp_code = _cell_text(ws, r, 2).strip()

    # Pass 1: revert previously sandwich-applied cells back to WO/PH
    for c in range(first_day_col, last_day_col + 1):
        d = c - first_day_col + 1
        dt_cur = dt_mod.date(yr, mo, d)
        cel = ws.cell(row=r, column=c)
        cmt_txt = cel.comment.text.lower() if cel.comment is not None else ""
        is_sand = ("sandwich policy" in cmt_txt) or ("wo treated as absent" in cmt_txt)
        if is_sand:
            if is_wo_for_emp(emp_code, dt_cur, policy=policy):
                _apply_status_cell(cel, "WO", "", paint=True, fills=fills)
            elif dt_cur.strftime("%Y-%m-%d") in ph_set:
                _apply_status_cell(cel, "PH", "", paint=True, fills=fills)
            else:
                cel.comment = None

    # Pass 2: re-apply sandwich where applicable
    for c in range(first_day_col, last_day_col + 1):
        d = c - first_day_col + 1
        dt_cur = dt_mod.date(yr, mo, d)
        cel = ws.cell(row=r, column=c)
        cell_val = _cell_text(ws, r, c).strip().upper()
        is_ph = dt_cur.strftime("%Y-%m-%d") in ph_set
        if (cell_val == "WO" and is_wo_for_emp(emp_code, dt_cur, policy=policy)) or (cell_val == "PH" and is_ph):
            left_val = ""
            for i in range(c - 1, first_day_col - 1, -1):
                lv = _cell_text(ws, r, i).strip().upper()
                if lv and lv not in ("WO", "PH"):
                    left_val = lv
                    break
            right_val = ""
            for j in range(c + 1, last_day_col + 1):
                rv = _cell_text(ws, r, j).strip().upper()
                if rv and rv not in ("WO", "PH"):
                    right_val = rv
                    break

            result_val = ""
            if left_val in ("L", "A", "WFH") and right_val in ("L", "A", "WFH"):
                if left_val == right_val:
                    result_val = left_val
                elif left_val == "A" or right_val == "A":
                    result_val = "A"

            if result_val:
                old_sw = _cell_text(ws, r, c).strip().upper()
                comments_map = {
                    "L": "EFSR Approved Leave (Sandwich policy)",
                    "WFH": "Mail Received with Approval (Sandwich policy)",
                    "A": "Absent (Sandwich policy)",
                }
                _apply_status_cell(cel, result_val, comments_map[result_val], paint=True, fills=fills)
                if log_changes and old_sw != result_val and getattr(ws, "parent", None) is not None:
                    emp_id_sw = _cell_text(ws, r, 2).strip()
                    emp_nm_sw = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip() or emp_id_sw
                    dt_sw = dt_cur.strftime("%d-%b-%Y")
                    _log_sheet_change(
                        ws.parent, "Sandwich Policy", emp_id_sw, emp_nm_sw,
                        f"{dt_sw}: {old_sw or '(Blank)'} -> {result_val} | {comments_map[result_val]}",
                    )


def load_sheet_employees_multi(sheet_path: str) -> list[tuple[str, int, str, str, str, str]]:
    """Return list of (sheet_title, row, emp_id, name, dept, company) across all attendance sheets."""
    wb = openpyxl.load_workbook(sheet_path, data_only=True)
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        rows: list[tuple[str, int, str, str, str, str]] = []
        for ws, _, _ in sheets:
            for r in range(6, ws.max_row + 1):
                emp_id = _cell_text(ws, r, 2).strip()
                if not emp_id:
                    continue
                name = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
                dept = _cell_text(ws, r, 3).strip()
                comp = _cell_text(ws, r, 6).strip() or ws.title
                rows.append((ws.title, r, emp_id, name, dept, comp))
        return rows
    finally:
        wb.close()


def load_sheet_employees(sheet_path: str) -> list[tuple[int, str, str, str]]:
    """Return list of (row, emp_id, name, dept) across all attendance sheets."""
    return [(r, emp_id, name, dept) for _, r, emp_id, name, dept, _ in load_sheet_employees_multi(sheet_path)]


def apply_leave_or_override(
    sheet_path: str,
    emp_rows: list[int | tuple[str, int]],
    status: str,
    day_list_str: str,
    comment: str,
    policy: PolicyConfig,
    log_cb: Callable[[str], None] | None = None,
    month: int | None = None,
    year: int | None = None,
) -> dict[str, object]:
    """Apply Leave / WFH / manual status across day_list_str for selected rows, with Sandwich & backup."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    p = Path(sheet_path)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Attendance file must be .xlsx or .xlsm.")
    status = status.strip().upper()
    if status not in ALL_STATUS_CODES:
        raise ValueError(f"Invalid status '{status}'.")
    if not emp_rows:
        raise ValueError("No employees selected.")

    backup_path = _create_backup_snapshot(sheet_path)
    log(f"Backup saved: {backup_path}")

    keep_vba = p.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(sheet_path, keep_vba=keep_vba)
    sheets = _iter_attendance_sheets(wb)
    if not sheets:
        _get_attendance_sheet(wb)
    sheet_map = {ws.title: (ws, col_sum) for ws, _, col_sum in sheets}
    default_ws, _, default_col_sum = _get_attendance_sheet(wb)

    if month and year and 1 <= month <= 12 and year >= 2000:
        mo, yr = month, year
    else:
        mo, yr = _sheet_month_year(default_ws)
    _assert_month_unlocked(yr, mo)
    days_in_mo = calendar.monthrange(yr, mo)[1]
    days = parse_date_list(day_list_str, days_in_mo)
    ph_set = set(policy.public_holidays)
    fills = get_status_fills(policy)

    updated_cells = 0
    for item in emp_rows:
        if isinstance(item, tuple):
            sh_title, r = item
            ws, col_sum = sheet_map.get(sh_title, (default_ws, default_col_sum))
        else:
            ws, col_sum, r = default_ws, default_col_sum, int(item)
        emp_id = _cell_text(ws, r, 2).strip()
        name = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
        fdc = _first_day_col(ws)
        for d in days:
            c = (fdc - 1) + d
            if c <= col_sum - 1:
                cel = ws.cell(row=r, column=c)
                old_st = _cell_text(ws, r, c).strip().upper()
                _apply_status_cell(cel, status, comment, paint=True, fills=fills)
                updated_cells += 1
                dt_s = dt_mod.date(yr, mo, d).strftime("%d-%b-%Y")
                _log_sheet_change(
                    wb, f"Leave / Override ({status})", emp_id, name,
                    f"{dt_s}: {old_st or '(Blank)'} -> {status}" + (f" | {comment}" if comment else ""),
                )
        apply_sandwich_to_row(ws, r, fdc, col_sum - 1, yr, mo, ph_set, fills=fills, policy=policy)

    wb.save(sheet_path)
    try:
        import_register_to_db(sheet_path)
    except Exception as exc:
        log(f"Warning: DB sync skipped ({exc})")
    if status in ("P", "L", "WFH", "CO", "COHD", "WO", "PH"):
        closed_dates = [dt_mod.date(yr, mo, d).isoformat() for d in days]
        for item in emp_rows:
            if isinstance(item, tuple):
                sh_n, r_n = item
                ws_n, _ = sheet_map.get(sh_n, (default_ws, default_col_sum))
            else:
                ws_n, r_n = default_ws, int(item)
            eid_n = norm_id(_cell_text(ws_n, r_n, 2).strip())
            if eid_n:
                try:
                    auto_close_matching_deviations(eid_n, closed_dates, f"Resolved via {status}")
                except Exception:
                    pass
    log(f"Updated {updated_cells} cell(s) across {len(emp_rows)} employee(s) -> {status}.")
    return {
        "updated_cells": updated_cells,
        "employees": len(emp_rows),
        "backup_path": backup_path,
    }


def mark_employees_left(
    emp_items: list[tuple[str, str]],
    policy: PolicyConfig,
    sheet_path: str | None = None,
    log_cb: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Mark employees as LEFT in config and optionally remove their rows from an attendance sheet."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    if not emp_items:
        raise ValueError("No employees selected to mark as LEFT.")

    for emp_id, name in emp_items:
        nid = norm_id(emp_id)
        if nid:
            policy.custom_left_ids[nid] = name or LEFT_DATA.get(nid, "")

    removed_rows = 0
    backup_path = ""
    if sheet_path and os.path.exists(sheet_path):
        p = Path(sheet_path)
        if p.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("Attendance file must be .xlsx or .xlsm.")
        backup_path = _create_backup_snapshot(sheet_path)
        log(f"Backup saved: {backup_path}")

        keep_vba = p.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(sheet_path, keep_vba=keep_vba)
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        target_keys = {key_id(eid) for eid, _ in emp_items if key_id(eid)}
        for ws, _, _ in sheets:
            rows_to_del = [
                r for r in range(6, ws.max_row + 1)
                if key_id(_cell_text(ws, r, 2)) in target_keys
            ]
            for r in sorted(rows_to_del, reverse=True):
                ws.delete_rows(r, 1)
                removed_rows += 1
            # Renumber Sr No
            sr = 0
            for r in range(6, ws.max_row + 1):
                if _cell_text(ws, r, 2).strip():
                    sr += 1
                    ws.cell(row=r, column=1, value=sr)
        for emp_id, name in emp_items:
            _log_sheet_change(wb, "LEFT", emp_id, name, "Marked LEFT via AttendanceGen")
        wb.save(sheet_path)
        log(f"Removed {removed_rows} row(s) from {sheet_path}.")

    return {
        "marked": len(emp_items),
        "removed_rows": removed_rows,
        "backup_path": backup_path,
    }


def add_employee_to_sheet(
    emp_id: str,
    mis_name: str,
    dept: str,
    essl_name: str,
    company: str,
    emp_type: str,
    policy: PolicyConfig,
    sheet_path: str | None = None,
    log_cb: Callable[[str], None] | None = None,
    region: str = "",
    base_location: str = "",
    co_applicable: str = "",
    scheme: str = "",
) -> dict[str, object]:
    """Add a new employee to custom master data and optionally append a row to an attendance sheet."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    raw_id = emp_id.strip()
    nid = norm_id(raw_id)
    if not nid:
        raise ValueError("Employee ID is required.")
    mis_name = mis_name.strip()
    if not mis_name:
        raise ValueError("MIS Name is required.")
    essl_name = essl_name.strip() or mis_name
    dept = dept.strip()
    company = company.strip().upper()
    emp_type = emp_type.strip().upper() or "ESSL"
    region = region.strip()
    base_location = base_location.strip()
    co_app = _norm_co_flag(co_applicable)
    scheme = scheme.strip()

    policy.custom_master[nid] = (mis_name, dept, essl_name, raw_id, emp_type, company, region, base_location, co_app, scheme)
    try:
        sync_master_to_db(policy)
    except Exception:
        pass
    log(f"Saved employee {raw_id} ({mis_name}) to custom master.")

    new_row = 0
    backup_path = ""
    if sheet_path and os.path.exists(sheet_path):
        p = Path(sheet_path)
        if p.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("Attendance file must be .xlsx or .xlsm.")
        backup_path = _create_backup_snapshot(sheet_path)
        log(f"Backup saved: {backup_path}")

        keep_vba = p.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(sheet_path, keep_vba=keep_vba)
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)

        target_key = key_id(raw_id)
        for s_ws, _, _ in sheets:
            for r in range(6, s_ws.max_row + 1):
                if key_id(_cell_text(s_ws, r, 2)) == target_key:
                    raise ValueError(f"Employee ID '{raw_id}' is already on sheet '{s_ws.title}' (row {r}).")

        ws, _, col_sum = sheets[0]
        for s_ws, _, s_col_sum in sheets:
            if s_ws.title.strip().upper() == company:
                ws, col_sum = s_ws, s_col_sum
                break

        last_emp_row = 5
        sr_count = 0
        for r in range(6, ws.max_row + 1):
            existing_id = _cell_text(ws, r, 2).strip()
            if existing_id:
                last_emp_row = r
                sr_count += 1

        new_row = last_emp_row + 1
        first_day_col = _first_day_col(ws)
        last_day_col = col_sum - 1
        thin_side = Side(style="thin", color="A6A6A6")
        thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        center = Alignment(horizontal="center", vertical="center")

        ws.cell(row=new_row, column=1, value=sr_count + 1)
        id_cell = ws.cell(row=new_row, column=2, value=raw_id)
        id_cell.number_format = "@"
        ws.cell(row=new_row, column=3, value=dept)
        ws.cell(row=new_row, column=4, value=mis_name)
        ws.cell(row=new_row, column=5, value=essl_name)
        ws.cell(row=new_row, column=6, value=company)
        ws.cell(row=new_row, column=7, value=emp_type)
        if first_day_col >= 9:
            ws.cell(row=new_row, column=8, value=region)
        if first_day_col >= 10:
            ws.cell(row=new_row, column=9, value=scheme)

        try:
            mo, yr = _sheet_month_year(ws)
            days_in_mo = calendar.monthrange(yr, mo)[1]
            ph_set = set(policy.public_holidays)
            for d in range(1, days_in_mo + 1):
                c = (first_day_col - 1) + d
                if c <= last_day_col:
                    dt_cur = dt_mod.date(yr, mo, d)
                    if is_wo_for_emp(raw_id, dt_cur, policy=policy):
                        _apply_status_cell(ws.cell(row=new_row, column=c), "WO", "", paint=True)
                    elif dt_cur.strftime("%Y-%m-%d") in ph_set:
                        _apply_status_cell(ws.cell(row=new_row, column=c), "PH", "", paint=True)
        except ValueError:
            pass

        _write_summary_formulas(ws, new_row, first_day_col, last_day_col, col_sum)
        ws.cell(row=new_row, column=col_sum + 6, value=0)

        for c in range(1, col_sum + 10):
            cel = ws.cell(row=new_row, column=c)
            cel.border = thin_border
            if c >= first_day_col:
                cel.alignment = center

        _log_sheet_change(wb, "ADD", raw_id, essl_name, f"Row {new_row}")
        wb.save(sheet_path)
        log(f"Added {raw_id} ({essl_name}) at row {new_row} in {sheet_path}.")

    return {
        "emp_id": raw_id,
        "name": mis_name,
        "new_row": new_row,
        "backup_path": backup_path,
    }


def update_employee_details(
    emp_id: str,
    mis_name: str,
    dept: str,
    essl_name: str,
    company: str,
    emp_type: str,
    policy: PolicyConfig,
    sheet_path: str | None = None,
    log_cb: Callable[[str], None] | None = None,
    region: str = "",
    base_location: str = "",
    co_applicable: str = "",
    scheme: str = "",
) -> dict[str, object]:
    """Update an existing employee's details in custom master and optionally on an attendance sheet."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    raw_id = emp_id.strip()
    nid = norm_id(raw_id)
    if not nid:
        raise ValueError("Employee ID is required.")
    mis_name = mis_name.strip()
    if not mis_name:
        raise ValueError("MIS Name is required.")
    essl_name = essl_name.strip() or mis_name
    dept = dept.strip()
    company = company.strip().upper()
    emp_type = emp_type.strip().upper() or "ESSL"
    region = region.strip()
    base_location = base_location.strip()
    co_app = _norm_co_flag(co_applicable)
    scheme = scheme.strip()

    policy.custom_master[nid] = (mis_name, dept, essl_name, raw_id, emp_type, company, region, base_location, co_app, scheme)
    try:
        sync_master_to_db(policy)
    except Exception:
        pass
    log(f"Updated master details for {raw_id} ({mis_name}).")

    updated_rows = 0
    backup_path = ""
    if sheet_path and os.path.exists(sheet_path):
        p = Path(sheet_path)
        if p.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("Attendance file must be .xlsx or .xlsm.")
        backup_path = _create_backup_snapshot(sheet_path)
        log(f"Backup saved: {backup_path}")

        keep_vba = p.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(sheet_path, keep_vba=keep_vba)
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        target_key = key_id(raw_id)
        for ws, _, _ in sheets:
            fdc = _first_day_col(ws)
            for r in range(6, ws.max_row + 1):
                if key_id(_cell_text(ws, r, 2)) == target_key:
                    ws.cell(row=r, column=3, value=dept)
                    ws.cell(row=r, column=4, value=mis_name)
                    ws.cell(row=r, column=5, value=essl_name)
                    ws.cell(row=r, column=6, value=company)
                    ws.cell(row=r, column=7, value=emp_type)
                    if fdc >= 9:
                        ws.cell(row=r, column=8, value=region)
                    if fdc >= 10:
                        ws.cell(row=r, column=9, value=scheme)
                    updated_rows += 1
        if updated_rows > 0:
            _log_sheet_change(wb, "EDIT_EMP", raw_id, essl_name, f"Dept={dept}, Comp={company}, Type={emp_type}")
            wb.save(sheet_path)
            log(f"Updated {updated_rows} row(s) for {raw_id} in {sheet_path}.")
        else:
            log(f"ID {raw_id} not found on {sheet_path}; saved to Master only.")

    return {
        "emp_id": raw_id,
        "name": mis_name,
        "updated_rows": updated_rows,
        "backup_path": backup_path,
    }


def attach_employee_dropdown_sheet(
    wb: openpyxl.Workbook,
    ws: openpyxl.worksheet.worksheet.Worksheet,
    name_col: int,
    emp_id_col: int,
    company_col: int = 0,
    branch_col: int = 0,
    policy: PolicyConfig | None = None,
    start_row: int = 2,
    end_row: int = 201,
    active_only: bool = True,
    populate_sheet: bool = True,
) -> int:
    """Attach an Employee_List sheet with dropdown on name_col and INDEX/MATCH auto-fill formulas for Emp ID/Company/Branch."""
    emp_sheet_name = "Employee_List"
    if populate_sheet or emp_sheet_name not in wb.sheetnames:
        mst = merged_master(policy)
        emp_rows: list[tuple[str, str, str, str]] = []
        for nid, rec in mst.items():
            if active_only and is_left_id(nid, policy):
                continue
            nm = str(rec[0] or rec[2] or "").strip()
            if not nm:
                continue
            emp_rows.append((nm, str(rec[3] or nid).strip(), str(rec[5] or "").strip(), str(rec[7] or "").strip()))
        if not emp_rows and active_only:
            for nid, rec in mst.items():
                nm = str(rec[0] or rec[2] or "").strip()
                if nm:
                    emp_rows.append((nm, str(rec[3] or nid).strip(), str(rec[5] or "").strip(), str(rec[7] or "").strip()))
        seen_nm: set[str] = set()
        uniq_emps: list[tuple[str, str, str, str]] = []
        for nm, raw_id, comp, br in sorted(emp_rows, key=lambda x: x[0].lower()):
            key = nm.lower()
            if key in seen_nm:
                nm_disp = f"{nm} ({raw_id})"
            else:
                nm_disp = nm
                seen_nm.add(key)
            uniq_emps.append((nm_disp, raw_id, comp, br))
        if emp_sheet_name in wb.sheetnames:
            ws_emp = wb[emp_sheet_name]
            ws_emp.delete_rows(1, ws_emp.max_row)
        else:
            ws_emp = wb.create_sheet(emp_sheet_name)
        hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        hdr_font = Font(bold=True, color="FFFFFF")
        ws_emp.append(["Employee Name", "Emp ID", "Company", "Branch"])
        for ci in range(1, 5):
            c = ws_emp.cell(row=1, column=ci)
            c.fill = hdr_fill
            c.font = hdr_font
        for er in uniq_emps:
            ws_emp.append(list(er))
        ws_emp.column_dimensions["A"].width = 28
        ws_emp.column_dimensions["B"].width = 12
        ws_emp.column_dimensions["C"].width = 12
        ws_emp.column_dimensions["D"].width = 18
        last_emp_r = max(2, len(uniq_emps) + 1)
        emp_count = len(uniq_emps)
    else:
        ws_emp = wb[emp_sheet_name]
        last_emp_r = max(2, ws_emp.max_row)
        emp_count = max(0, last_emp_r - 1)

    if end_row < start_row:
        return emp_count

    nm_l = get_column_letter(name_col)
    dv = DataValidation(
        type="list",
        formula1=f"='{emp_sheet_name}'!$A$2:$A${last_emp_r}",
        allow_blank=True,
    )
    dv.errorStyle = "information"
    dv.promptTitle = "Select Employee"
    dv.prompt = "Pick an Employee Name from the dropdown; Emp ID auto-fills."
    ws.add_data_validation(dv)
    dv.add(f"{nm_l}{start_row}:{nm_l}{end_row}")

    for r_i in range(start_row, end_row + 1):
        if emp_id_col > 0 and ws.cell(row=r_i, column=emp_id_col).value in (None, ""):
            ws.cell(
                row=r_i, column=emp_id_col,
                value=f'=IF({nm_l}{r_i}="","",IFERROR(INDEX({emp_sheet_name}!$B$2:$B${last_emp_r},MATCH({nm_l}{r_i},{emp_sheet_name}!$A$2:$A${last_emp_r},0)),""))',
            )
        if company_col > 0 and ws.cell(row=r_i, column=company_col).value in (None, ""):
            ws.cell(
                row=r_i, column=company_col,
                value=f'=IF({nm_l}{r_i}="","",IFERROR(INDEX({emp_sheet_name}!$C$2:$C${last_emp_r},MATCH({nm_l}{r_i},{emp_sheet_name}!$A$2:$A${last_emp_r},0)),""))',
            )
        if branch_col > 0 and ws.cell(row=r_i, column=branch_col).value in (None, ""):
            ws.cell(
                row=r_i, column=branch_col,
                value=f'=IF({nm_l}{r_i}="","",IFERROR(INDEX({emp_sheet_name}!$D$2:$D${last_emp_r},MATCH({nm_l}{r_i},{emp_sheet_name}!$A$2:$A${last_emp_r},0)),""))',
            )
    return emp_count


def download_bulk_employee_template(out_path: str, policy: PolicyConfig | None = None) -> str:
    """Create a formatted Excel bulk Add/Update/Left template with all Add New Employee fields, dropdowns, and instructions."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bulk_Employees"

    headers = [
        "Action", "Emp ID", "MIS Name", "Department", "ESSL Name",
        "Company", "Type", "Region", "Base Location", "CO Applicable", "Scheme", "E-mail", "Exit Date (DD-MMM-YYYY)",
        # Tab 2: HR Job & Contact
        "Designation", "Reporting Manager", "Location (HR)", "DOJ (DD-MMM-YYYY)", "DOB (DD-MMM-YYYY)",
        "Gender", "Marital Status", "Blood Group", "Father/Husband", "Commitment", "Salary Type", "GMC/GPA",
        "Mobile (Personal)", "Mobile (Official)", "E-mail (Personal)", "E-mail (Official)",
        "Emergency Name", "Emergency Relation", "Emergency No.",
        # Tab 3: KYC, Bank & Address
        "Aadhar (12 Digits)", "PAN (10 Chars)", "PF Applicable", "ESIC Applicable", "UAN No", "ESIC No", "MLWF LIN No",
        "Bank Name", "Branch", "Account No.", "IFSC Code", "New Bank A/C (Mar 26)", "New IFSC (Mar 26)",
        "Permanent Address", "Present Address", "Comm. Address", "Address as per Aadhar",
        # Tab 4 & 5: Reviews, Category, Docs, Form Details & Family Details
        "Employee Category", "Internship End Date (DD-MMM-YYYY)", "Stipend Amount",
        "3 Months Review (DD-MMM-YYYY)", "3M Conducted", "6 Months Review (DD-MMM-YYYY)", "6M Conducted",
        "Confirmation Date (DD-MMM-YYYY)", "Qualification", "Educational Docs",
        "Original Doc / Return", "File Allocation", "Old Emp ID", "Family Details",
        "Form Date (DD-MMM-YYYY)", "Physical Disability", "Education Details",
        "Previous Employment", "Training Details", "Reference Details", "Submitted Docs Checklist",
    ]
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")
    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for idx, title in enumerate(headers, start=1):
        cel = ws.cell(row=1, column=idx, value=title)
        cel.fill = hdr_fill
        cel.font = hdr_font
        cel.alignment = center
        cel.border = thin_border

    widths = {
        1: 12, 2: 14, 3: 26, 4: 22, 5: 26, 6: 12, 7: 14, 8: 14, 9: 18, 10: 14, 11: 16, 12: 28, 13: 22,
        14: 24, 15: 24, 16: 18, 17: 18, 18: 18, 19: 12, 20: 14, 21: 12, 22: 24, 23: 18, 24: 16, 25: 16,
        26: 18, 27: 18, 28: 26, 29: 26, 30: 22, 31: 18, 32: 18,
        33: 18, 34: 16, 35: 14, 36: 15, 37: 16, 38: 16, 39: 16,
        40: 22, 41: 18, 42: 20, 43: 16, 44: 22, 45: 16, 46: 32, 47: 32, 48: 32, 49: 32,
        50: 20, 51: 28, 52: 16, 53: 26, 54: 14, 55: 26, 56: 14, 57: 26, 58: 22, 59: 26, 60: 24, 61: 20, 62: 14, 63: 42,
        64: 20, 65: 24, 66: 44, 67: 44, 68: 44, 69: 44, 70: 36,
    }
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = "D2"

    # Format ID / phone / account / Aadhar columns as text for rows 2..500
    text_cols = (2, 26, 27, 32, 33, 37, 38, 42, 44, 62)
    for r in range(2, 501):
        for tc in text_cols:
            ws.cell(row=r, column=tc).number_format = "@"

    attach_employee_dropdown_sheet(
        wb, ws, name_col=3, emp_id_col=2, company_col=6, branch_col=9,
        policy=policy, start_row=2, end_row=201,
    )

    try:
        comp_csv = ",".join(get_company_codes(include_none=True) or ["IESG", "IAM", "KIAM"])
    except Exception:
        comp_csv = "IESG,IAM,KIAM,NONE"

    # Inline dropdowns for short static lists
    static_dvs = [
        ("A", "ADD,UPDATE,LEFT"),
        ("F", comp_csv),
        ("G", "ESSL,EFSR,ESSL+EFSR,Paid,Unpaid"),
        ("J", "Yes,No"),
        ("S", "Male,Female,Other"),
        ("T", "Single,Married,Widowed,Divorced"),
        ("U", "A+,A-,B+,B-,O+,O-,AB+,AB-"),
        ("AI", "YES,NO"),
        ("AJ", "YES,NO"),
        ("BB", "Pending,Yes,No"),
        ("BD", "Pending,Yes,No"),
    ]
    for col_ltr, csv_vals in static_dvs:
        dv = DataValidation(type="list", formula1=f'"{csv_vals}"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col_ltr}2:{col_ltr}500")

    # Hidden _Lookups sheet for dynamic HR lookup lists (avoids 255-char Excel formula limit)
    try:
        from attendance_db import get_hr_lookup_options
        ws_lk = wb.create_sheet("_Lookups")
        ws_lk.sheet_state = "hidden"
        lookup_cols = [
            (4, "department", None),
            (8, "region", None),
            (9, "base_location", None),
            (11, "scheme", list(ACTIVE_SCHEMES)),
            (14, "designation", None),
            (15, "reporting_manager", None),
            (16, "location", None),
            (23, "commitment", None),
            (24, "salary_type", None),
            (31, "relation", None),
            (50, "employee_category", None),
        ]
        for lk_idx, (target_col_idx, cat, extra_def) in enumerate(lookup_cols, start=1):
            opts = [str(x).strip() for x in (get_hr_lookup_options(cat, extra_defaults=extra_def) or []) if str(x).strip()]
            if not opts:
                continue
            ws_lk.cell(row=1, column=lk_idx, value=cat)
            for row_i, opt_val in enumerate(opts, start=2):
                ws_lk.cell(row=row_i, column=lk_idx, value=opt_val)
            lk_col_ltr = get_column_letter(lk_idx)
            tgt_col_ltr = get_column_letter(target_col_idx)
            dv_lk = DataValidation(
                type="list",
                formula1=f"=_Lookups!${lk_col_ltr}$2:${lk_col_ltr}${len(opts) + 1}",
                allow_blank=True,
            )
            ws.add_data_validation(dv_lk)
            dv_lk.add(f"{tgt_col_ltr}2:{tgt_col_ltr}500")
    except Exception:
        pass

    # Instructions & Examples sheet
    inst = wb.create_sheet("Instructions")
    inst["A1"] = "Bulk Employee Upload Instructions (All Add New Employee Fields)"
    inst["A1"].font = Font(bold=True, size=13, color="1F4E79")
    notes = [
        "1. Fill rows in the 'Bulk_Employees' sheet starting from Row 2.",
        "2. Action must be ADD, UPDATE, or LEFT.",
        "3. For ADD / UPDATE: Action, Emp ID, and MIS Name are required (ESSL Name defaults to MIS Name if blank).",
        "4. For LEFT: Only Action = LEFT and Emp ID are required (Exit Date optional, DD-MMM-YYYY).",
        "5. All fields from 'Add New Employee' (Tabs 1-4 & Family Details) are included and saved to HR Master DB.",
        "6. Dates should be in DD-MMM-YYYY format (e.g., 15-Jan-2026). Internship End / Review / Confirmation dates auto-calculate from DOJ if left blank on ADD.",
        "7. Family Details format: Name | Mobile | DD-MMM-YYYY | Relation | Aadhar | PAN ; ... (up to 7 members separated by ';').",
        "8. If an Attendance Sheet is selected in Tab 5, ADD appends rows, UPDATE edits rows, and LEFT removes rows.",
        "",
        "Example Rows (do NOT copy into Bulk_Employees unless needed):",
    ]
    for idx, line in enumerate(notes, start=3):
        inst.cell(row=idx, column=1, value=line)

    ex_row = 14
    for idx, title in enumerate(headers, start=1):
        c = inst.cell(row=ex_row, column=idx, value=title)
        c.fill = hdr_fill
        c.font = hdr_font
    examples = [
        ["ADD", "20050", "Rahul Sharma", "Service & Support", "Rahul Sharma", "KIAM", "ESSL", "West", "Pune", "Yes", "CMYKPY", "rahul.sharma@company.com", ""],
        ["UPDATE", "1062", "Akash Mohan Kumbhar", "R & D", "Akash Kumbhar", "IAM", "ESSL", "West", "Pune", "No", "", "akash.kumbhar@company.com", ""],
        ["LEFT", "1858", "Mahindra Kumar", "", "", "", "", "", "", "", "", "", "31-Dec-2026"],
    ]
    for offset, row_vals in enumerate(examples, start=1):
        for col_idx, val in enumerate(row_vals, start=1):
            inst.cell(row=ex_row + offset, column=col_idx, value=val)
    for col_idx, w in widths.items():
        inst.column_dimensions[get_column_letter(col_idx)].width = w
    inst.column_dimensions["A"].width = 14

    wb.save(out_path)
    return out_path


def process_bulk_employee_file(
    bulk_path: str,
    policy: PolicyConfig,
    sheet_path: str | None = None,
    log_cb: Callable[[str], None] | None = None,
    only_fill_blanks: bool = False,
    update_fields: set[str] | None = None,
) -> dict[str, object]:
    """Process a bulk ADD/UPDATE/LEFT Excel file against Master/LEFT config and optional sheet."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    wb_in = openpyxl.load_workbook(bulk_path, data_only=True, read_only=True)
    master_existing = merged_master(policy)
    ops: list[tuple[int, str, str, str, str, str, str, str, str, str, str, str, str, str, dict[str, str]]] = []
    _HR_BULK_COL_SPEC: list[tuple[str, tuple[str, ...], bool]] = [
        ("designation", ("designation",), False),
        ("reporting_manager", ("reporting manager",), False),
        ("location", ("location (hr)", "location"), False),
        ("doj", ("doj",), True),
        ("dob", ("dob",), True),
        ("gender", ("gender",), False),
        ("marital_status", ("marital status",), False),
        ("blood_group", ("blood group",), False),
        ("father_husband_name", ("father/husband", "father"), False),
        ("commitment", ("commitment",), False),
        ("salary_type", ("salary type",), False),
        ("gmc_gpa", ("gmc/gpa", "gmc"), False),
        ("mobile_personal", ("mobile (personal)",), False),
        ("mobile_official", ("mobile (official)",), False),
        ("email_personal", ("e-mail (personal)", "email (personal)"), False),
        ("email_official", ("e-mail (official)", "email (official)"), False),
        ("emergency_contact_name", ("emergency name",), False),
        ("emergency_contact_relation", ("emergency relation",), False),
        ("emergency_contact_number", ("emergency no",), False),
        ("aadhar_no", ("aadhar",), False),
        ("pan_no", ("pan (", "pan no"), False),
        ("pf_applicable", ("pf applicable",), False),
        ("esic_applicable", ("esic applicable",), False),
        ("uan_no", ("uan no", "uan"), False),
        ("esic_no", ("esic no",), False),
        ("mlwf_lin_no", ("mlwf",), False),
        ("bank_name", ("bank name",), False),
        ("branch", ("branch",), False),
        ("account_no", ("account no",), False),
        ("ifsc_code", ("ifsc code",), False),
        ("new_bank_ac", ("new bank a/c", "new bank"), False),
        ("new_ifsc", ("new ifsc",), False),
        ("permanent_address", ("permanent address",), False),
        ("present_address", ("present address",), False),
        ("comm_address", ("comm. address", "comm address"), False),
        ("aadhar_address", ("address as per aadhar", "aadhar address"), False),
        ("employee_category", ("employee category",), False),
        ("internship_end_date", ("internship end date",), True),
        ("stipend_amount", ("stipend amount", "stipend"), False),
        ("review_3m_date", ("3 months review",), True),
        ("review_3m_conducted", ("3m conducted",), False),
        ("review_6m_date", ("6 months review",), True),
        ("review_6m_conducted", ("6m conducted",), False),
        ("confirmation_date", ("confirmation date",), True),
        ("highest_qualification", ("qualification",), False),
        ("educational_docs", ("educational docs",), False),
        ("original_doc_submitted", ("original doc",), False),
        ("file_allocation", ("file allocation",), False),
        ("old_emp_id", ("old emp id",), False),
        ("family_details", ("family details",), False),
        ("form_date", ("form date",), True),
        ("physical_disability", ("physical disability",), False),
        ("education_details", ("education details",), False),
        ("previous_employment", ("previous employment",), False),
        ("training_details", ("training details",), False),
        ("reference_details", ("reference details",), False),
        ("submitted_docs_checklist", ("submitted docs checklist",), False),
    ]
    try:
        if "Bulk_Employees" in wb_in.sheetnames:
            target_sheets = [wb_in["Bulk_Employees"]]
        else:
            target_sheets = [
                ws for ws in wb_in.worksheets
                if ws.title.strip().lower() not in {"instructions", "summary", "emp count", "_lookups"}
            ] or [wb_in.worksheets[0]]

        for ws_in in target_sheets:
            max_hc = max(25, min(int(ws_in.max_column or 65), 80))
            hdrs_in = [_cell_text(ws_in, 1, cc).strip().lower() for cc in range(1, max_hc + 1)]
            col_act = next((i + 1 for i, h in enumerate(hdrs_in) if h == "action" or h.startswith("action")), 0)
            col_id = next((i + 1 for i, h in enumerate(hdrs_in) if "emp id" in h or "employee id" in h), 2)
            col_mis = next((i + 1 for i, h in enumerate(hdrs_in) if "mis name" in h or h == "name" or "employee name" in h), 3)
            col_dept = next((i + 1 for i, h in enumerate(hdrs_in) if "dept" in h or "department" in h), 4)
            col_essl = next((i + 1 for i, h in enumerate(hdrs_in) if "essl" in h), 5)
            col_comp = next((i + 1 for i, h in enumerate(hdrs_in) if "company" in h), 6)
            col_type = next((i + 1 for i, h in enumerate(hdrs_in) if h == "type" or "emp type" in h), 7)
            col_reg = next((i + 1 for i, h in enumerate(hdrs_in) if "region" in h), 0)
            col_base = next((i + 1 for i, h in enumerate(hdrs_in) if "base" in h), 0)
            col_co = next((i + 1 for i, h in enumerate(hdrs_in) if "co" in h and "comp" not in h and "conducted" not in h), 0)
            col_scheme = next((i + 1 for i, h in enumerate(hdrs_in) if "scheme" in h), 0)
            col_mail = next((i + 1 for i, h in enumerate(hdrs_in) if h in ("e-mail", "email", "e-mail (optional)")), 0)
            col_exit = next((i + 1 for i, h in enumerate(hdrs_in) if "exit" in h), 0)
            hr_col_map: list[tuple[str, int, bool]] = []
            for fld_k, pats, is_dt in _HR_BULK_COL_SPEC:
                c_idx = next(
                    (
                        i + 1 for i, h in enumerate(hdrs_in)
                        if any((h == p or h.startswith(p)) for p in pats) and "old emp id" not in ("" if fld_k == "old_emp_id" else h)
                    ),
                    0,
                )
                if c_idx:
                    hr_col_map.append((fld_k, c_idx, is_dt))
            is_left_sheet = "left" in ws_in.title.strip().lower()

            for r in range(2, ws_in.max_row + 1):
                raw_act = _cell_text(ws_in, r, col_act).strip().upper() if col_act else ""
                emp_id = _cell_text(ws_in, r, col_id).strip()
                if not raw_act and not emp_id:
                    continue
                if not emp_id:
                    continue
                mis_name = _cell_text(ws_in, r, col_mis).strip()
                dept = normalize_department(_cell_text(ws_in, r, col_dept).strip())
                essl_name = (_cell_text(ws_in, r, col_essl).strip() if col_essl else "") or mis_name
                comp = _cell_text(ws_in, r, col_comp).strip().upper() if col_comp else ""
                raw_type = (_cell_text(ws_in, r, col_type).strip() if col_type else "") or "ESSL"
                emp_type = {"PAID": "Paid", "UNPAID": "Unpaid"}.get(raw_type.upper(), raw_type.upper())
                emp_region = _cell_text(ws_in, r, col_reg).strip() if col_reg else ""
                emp_base = _cell_text(ws_in, r, col_base).strip() if col_base else ""
                emp_co = _norm_co_flag(_cell_text(ws_in, r, col_co)) if col_co else ""
                emp_scheme = _cell_text(ws_in, r, col_scheme).strip() if col_scheme else ""
                emp_email = _cell_text(ws_in, r, col_mail).strip() if col_mail else ""
                exit_dt = parse_dmy_to_iso(_cell_text(ws_in, r, col_exit).strip()) if col_exit else ""
                hr_vals: dict[str, str] = {}
                for fld_k, c_idx, is_dt in hr_col_map:
                    raw_v = _cell_text(ws_in, r, c_idx).strip()
                    if not raw_v:
                        continue
                    if is_dt:
                        raw_v = parse_dmy_to_iso(raw_v) or raw_v
                    elif fld_k == "pan_no":
                        raw_v = raw_v.upper()
                    hr_vals[fld_k] = raw_v
                if not emp_email:
                    emp_email = hr_vals.get("email_official") or hr_vals.get("email_personal") or ""

                if raw_act:
                    action = "LEFT" if raw_act in ("LEFT", "EXIT") else raw_act
                elif is_left_sheet:
                    action = "LEFT"
                else:
                    action = "UPDATE" if norm_id(emp_id) in master_existing else "ADD"

                ops.append((r, action, emp_id, mis_name, dept, essl_name, comp, emp_type, emp_region, emp_base, emp_co, emp_scheme, emp_email, exit_dt, hr_vals))
    finally:
        wb_in.close()

    if not ops:
        raise ValueError("No rows found in the bulk Excel file.")

    wb_sheet = None
    att_sheets: list[tuple[object, int, int]] = []
    backup_path = ""
    if sheet_path and os.path.exists(sheet_path):
        p = Path(sheet_path)
        if p.suffix.lower() in (".xlsx", ".xlsm"):
            try:
                wb_cand = openpyxl.load_workbook(sheet_path, keep_vba=(p.suffix.lower() == ".xlsm"))
                cand_sheets = _iter_attendance_sheets(wb_cand)
                if not cand_sheets:
                    _get_attendance_sheet(wb_cand)
                backup_path = _create_backup_snapshot(sheet_path)
                log(f"Backup saved: {backup_path}")
                wb_sheet = wb_cand
                att_sheets = cand_sheets
            except Exception as exc:
                log(f"Warning: Skipping optional attendance sheet ({p.name}): {exc}")
                wb_sheet = None
                att_sheets = []

    added = 0
    updated = 0
    left_marked = 0
    sheet_added = 0
    sheet_updated = 0
    sheet_removed = 0
    errors: list[str] = []

    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center = Alignment(horizontal="center", vertical="center")

    def find_sheet_rows(eid_key: str) -> list[tuple[object, int]]:
        hits: list[tuple[object, int]] = []
        for s_ws, _, _ in att_sheets:
            for rr in range(6, s_ws.max_row + 1):
                if key_id(_cell_text(s_ws, rr, 2)) == eid_key:
                    hits.append((s_ws, rr))
        return hits

    def pick_target_sheet(comp_name: str) -> tuple[object, int]:
        c_up = comp_name.strip().upper()
        for s_ws, _, s_col_sum in att_sheets:
            if s_ws.title.strip().upper() == c_up:
                return s_ws, s_col_sum
        return att_sheets[0][0], att_sheets[0][2]

    left_db_sync: list[tuple[str, str]] = []
    hr_upsert_rows: list[dict[str, object]] = []
    existing_hr_map: dict[str, dict[str, object]] = {}
    try:
        for _hr in list_hr_master_details():
            _k = norm_id(str(_hr.get("emp_id") or ""))
            if _k:
                existing_hr_map[_k] = _hr
    except Exception:
        pass
    try:
        from attendance_db import calc_internship_end_date
    except Exception:
        calc_internship_end_date = None  # type: ignore[assignment]

    for r_num, action, emp_id, mis_name, dept, essl_name, comp, emp_type, emp_region, emp_base, emp_co, emp_scheme, emp_email, exit_dt, hr_vals in ops:
        nid = norm_id(emp_id)
        eid_key = key_id(emp_id)
        if not nid:
            errors.append(f"Row {r_num}: Missing Emp ID.")
            continue

        if action == "ADD":
            if not mis_name:
                errors.append(f"Row {r_num} ({emp_id}): MIS Name is required for ADD.")
                continue
            policy.custom_left_ids.pop(nid, None)
            if nid in LEFT_DATA:
                policy.reactivated_ids.add(nid)
            policy.custom_master[nid] = (mis_name, dept, essl_name, emp_id, emp_type, comp, emp_region, emp_base, emp_co, emp_scheme)
            if emp_email:
                policy.emp_emails[nid] = emp_email
            if hr_vals or emp_email:
                hr_rec: dict[str, object] = {
                    "emp_id": nid,
                    "raw_emp_id": emp_id,
                    "company": comp,
                    "is_left": 0,
                    "emp_name_aadhar": mis_name,
                    "department": dept,
                    "region": emp_region,
                    "scheme_other_status": emp_scheme,
                }
                hr_rec.update(hr_vals)
                if emp_email and not hr_rec.get("email_official"):
                    hr_rec["email_official"] = emp_email
                if calc_internship_end_date and not hr_rec.get("internship_end_date") and hr_rec.get("doj") and hr_rec.get("employee_category"):
                    hr_rec["internship_end_date"] = calc_internship_end_date(str(hr_rec["doj"]), str(hr_rec["employee_category"]))
                if hr_rec.get("doj"):
                    try:
                        doj_dt = dt_mod.date.fromisoformat(str(hr_rec["doj"]))
                        if not hr_rec.get("review_3m_date"):
                            hr_rec["review_3m_date"] = _add_months_date(doj_dt, 3).isoformat()
                        if not hr_rec.get("review_6m_date"):
                            hr_rec["review_6m_date"] = _add_months_date(doj_dt, 6).isoformat()
                        if not hr_rec.get("confirmation_date"):
                            hr_rec["confirmation_date"] = (_add_months_date(doj_dt, 6) - dt_mod.timedelta(days=1)).isoformat()
                    except ValueError:
                        pass
                hr_upsert_rows.append(hr_rec)
            added += 1
            if att_sheets and wb_sheet is not None:
                if find_sheet_rows(eid_key):
                    errors.append(f"Row {r_num} ({emp_id}): Already on sheet (saved to Master only).")
                    continue
                ws_target, col_sum = pick_target_sheet(comp)
                fdc = _first_day_col(ws_target)
                last_r = 5
                for rr in range(6, ws_target.max_row + 1):
                    if _cell_text(ws_target, rr, 2).strip():
                        last_r = rr
                new_r = last_r + 1
                ws_target.cell(row=new_r, column=1, value=0)
                id_c = ws_target.cell(row=new_r, column=2, value=emp_id)
                id_c.number_format = "@"
                ws_target.cell(row=new_r, column=3, value=dept)
                ws_target.cell(row=new_r, column=4, value=mis_name)
                ws_target.cell(row=new_r, column=5, value=essl_name)
                ws_target.cell(row=new_r, column=6, value=comp)
                ws_target.cell(row=new_r, column=7, value=emp_type)
                if fdc >= 9:
                    ws_target.cell(row=new_r, column=8, value=emp_region)
                if fdc >= 10:
                    ws_target.cell(row=new_r, column=9, value=emp_scheme)
                try:
                    mo, yr = _sheet_month_year(ws_target)
                    days_in_mo = calendar.monthrange(yr, mo)[1]
                    ph_set = set(policy.public_holidays)
                    for d in range(1, days_in_mo + 1):
                        cc = (fdc - 1) + d
                        if cc <= col_sum - 1:
                            dt_cur = dt_mod.date(yr, mo, d)
                            if is_wo_for_emp(emp_id, dt_cur, policy=policy):
                                _apply_status_cell(ws_target.cell(row=new_r, column=cc), "WO", "", paint=True)
                            elif dt_cur.strftime("%Y-%m-%d") in ph_set:
                                _apply_status_cell(ws_target.cell(row=new_r, column=cc), "PH", "", paint=True)
                except ValueError:
                    pass
                _write_summary_formulas(ws_target, new_r, fdc, col_sum - 1, col_sum)
                ws_target.cell(row=new_r, column=col_sum + 6, value=0)
                for cc in range(1, col_sum + 10):
                    cel = ws_target.cell(row=new_r, column=cc)
                    cel.border = thin_border
                    if cc >= fdc:
                        cel.alignment = center
                _log_sheet_change(wb_sheet, "ADD", emp_id, essl_name, f"Bulk ADD row {new_r} ({ws_target.title})")
                sheet_added += 1

        elif action == "UPDATE":
            if not mis_name:
                errors.append(f"Row {r_num} ({emp_id}): MIS Name is required for UPDATE.")
                continue
            old_rec = merged_master(policy).get(nid)
            if old_rec:
                old_mis, old_dept, old_essl, old_raw, old_tp, old_cp, old_rg, old_bl, old_co, old_sc = old_rec
                def _pick_b(fk: str, old_v: str, new_v: str) -> str:
                    if only_fill_blanks:
                        return old_v if str(old_v or "").strip() else new_v
                    if update_fields is not None and fk not in update_fields:
                        return old_v
                    return new_v or old_v
                mis_name = _pick_b("name", old_mis, mis_name)
                dept = _pick_b("dept", old_dept, dept)
                essl_name = _pick_b("name", old_essl, essl_name)
                emp_type = _pick_b("emp_type", old_tp, emp_type)
                comp = _pick_b("company", old_cp, comp)
                emp_region = _pick_b("region", old_rg, emp_region)
                emp_base = _pick_b("base_location", old_bl, emp_base)
                emp_co = _pick_b("co_applicable", old_co, emp_co)
                emp_scheme = _pick_b("scheme", old_sc, emp_scheme)
                if only_fill_blanks and str(policy.emp_emails.get(nid, "")).strip():
                    emp_email = ""
                elif update_fields is not None and "email" not in update_fields:
                    emp_email = ""
            policy.custom_master[nid] = (mis_name, dept, essl_name, emp_id, emp_type, comp, emp_region, emp_base, emp_co, emp_scheme)
            invalidate_master_cache()
            if emp_email:
                policy.emp_emails[nid] = emp_email
            if hr_vals and (update_fields is None or "hr_details" in update_fields):
                ex_hr = existing_hr_map.get(nid, {})
                hr_rec_u: dict[str, object] = {
                    "emp_id": nid,
                    "raw_emp_id": emp_id,
                    "company": comp,
                    "emp_name_aadhar": mis_name,
                    "department": dept,
                    "region": emp_region,
                    "scheme_other_status": emp_scheme,
                }
                for fk, fv in hr_vals.items():
                    if only_fill_blanks and str(ex_hr.get(fk) or "").strip():
                        continue
                    hr_rec_u[fk] = fv
                if calc_internship_end_date and not hr_rec_u.get("internship_end_date") and not str(ex_hr.get("internship_end_date") or "").strip():
                    _doj_u = str(hr_rec_u.get("doj") or ex_hr.get("doj") or "")
                    _cat_u = str(hr_rec_u.get("employee_category") or ex_hr.get("employee_category") or "")
                    if _doj_u and _cat_u:
                        hr_rec_u["internship_end_date"] = calc_internship_end_date(_doj_u, _cat_u)
                hr_upsert_rows.append(hr_rec_u)
            updated += 1
            if att_sheets and wb_sheet is not None:
                hits = find_sheet_rows(eid_key)
                for s_ws, rr in hits:
                    fdc = _first_day_col(s_ws)
                    s_ws.cell(row=rr, column=3, value=dept)
                    s_ws.cell(row=rr, column=4, value=mis_name)
                    s_ws.cell(row=rr, column=5, value=essl_name)
                    s_ws.cell(row=rr, column=6, value=comp)
                    s_ws.cell(row=rr, column=7, value=emp_type)
                    if fdc >= 9:
                        s_ws.cell(row=rr, column=8, value=emp_region)
                    if fdc >= 10:
                        s_ws.cell(row=rr, column=9, value=emp_scheme)
                    sheet_updated += 1
                if hits:
                    _log_sheet_change(wb_sheet, "EDIT_EMP", emp_id, essl_name, "Bulk UPDATE")

        elif action == "LEFT":
            policy.reactivated_ids.discard(nid)
            policy.custom_left_ids[nid] = f"{mis_name} (Exit: {fmt_dmy(exit_dt)})" if (mis_name and exit_dt) else (mis_name or LEFT_DATA.get(nid, ""))
            left_db_sync.append((nid, exit_dt))
            left_marked += 1
            if att_sheets and wb_sheet is not None:
                hits = find_sheet_rows(eid_key)
                for s_ws, rr in sorted(hits, key=lambda x: x[1], reverse=True):
                    s_ws.delete_rows(rr, 1)
                    sheet_removed += 1
                if hits:
                    _log_sheet_change(wb_sheet, "LEFT", emp_id, mis_name, "Bulk LEFT")
        else:
            errors.append(f"Row {r_num} ({emp_id}): Invalid action '{action}'. Use ADD, UPDATE, or LEFT.")

    invalidate_master_cache()
    try:
        sync_master_to_db(policy)
        if hr_upsert_rows:
            upsert_hr_master_details(hr_upsert_rows, updated_by="bulk_upload")
        from attendance_db import mark_employee_left_db
        for l_nid, l_exit in left_db_sync:
            mark_employee_left_db(l_nid, exit_date=l_exit)
    except Exception as exc:
        log(f"Warning: DB sync skipped ({exc})")

    if att_sheets and wb_sheet is not None:
        for s_ws, _, _ in att_sheets:
            sr = 0
            for rr in range(6, s_ws.max_row + 1):
                if _cell_text(s_ws, rr, 2).strip():
                    sr += 1
                    s_ws.cell(row=rr, column=1, value=sr)
        wb_sheet.save(sheet_path)  # type: ignore[arg-type]

    log(f"Bulk complete: ADD={added}, UPDATE={updated}, LEFT={left_marked}, Errors={len(errors)}")
    return {
        "added": added,
        "updated": updated,
        "left_marked": left_marked,
        "sheet_added": sheet_added,
        "sheet_updated": sheet_updated,
        "sheet_removed": sheet_removed,
        "errors": errors,
        "backup_path": backup_path,
    }


def download_bulk_leave_template(
    out_path: str,
    default_mo: int | None = None,
    default_yr: int | None = None,
    policy: PolicyConfig | None = None,
) -> str:
    """Create a formatted Excel template for bulk Leave / WFH / Status updates."""
    today = dt_mod.date.today()
    mo = default_mo or today.month
    yr = default_yr or today.year

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Leave_Updates"

    headers = ["Emp ID", "Employee Name", "Status", "Month", "Year", "Days", "Comment"]
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")
    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for idx, title in enumerate(headers, start=1):
        cel = ws.cell(row=1, column=idx, value=title)
        cel.fill = hdr_fill
        cel.font = hdr_font
        cel.alignment = center
        cel.border = thin_border

    widths = {1: 14, 2: 28, 3: 12, 4: 10, 5: 10, 6: 18, 7: 34}
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = "A2"

    master_map = merged_master(policy)
    emp_entries: list[tuple[str, str]] = []
    seen_names: set[str] = set()
    for nid, rec in master_map.items():
        if is_left_id(nid, policy):
            continue
        eid = str(rec[3]).strip()
        name = str(rec[0]).strip()
        if name and eid and name.lower() not in seen_names:
            seen_names.add(name.lower())
            emp_entries.append((name, eid))
    emp_entries.sort(key=lambda x: x[0].lower())

    for r in range(2, 501):
        ws.cell(row=r, column=1).number_format = "@"
        ws.cell(row=r, column=6).number_format = "@"

    if emp_entries:
        last_ref_row = len(emp_entries) + 1
        dv_emp = DataValidation(
            type="list",
            formula1=f"=Employee_List!$A$2:$A${last_ref_row}",
            allow_blank=True,
        )
        ws.add_data_validation(dv_emp)
        dv_emp.add("B2:B500")
        for r in range(2, 501):
            ws.cell(row=r, column=1).value = (
                f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},Employee_List!$A$2:$B${last_ref_row},2,FALSE),""))'
            )

    dv_status = DataValidation(type="list", formula1=f'"{",".join(ALL_STATUS_CODES)}"', allow_blank=True)
    ws.add_data_validation(dv_status)
    dv_status.add("C2:C500")

    inst = wb.create_sheet("Instructions")
    inst["A1"] = "Bulk Leave / WFH / Status Upload Instructions"
    inst["A1"].font = Font(bold=True, size=13, color="1F4E79")
    notes = [
        "1. Fill rows in the 'Leave_Updates' sheet starting from Row 2.",
        "2. Select Employee Name from the dropdown (Emp ID auto-fills), then choose Status and Days.",
        f"3. Month (1-12) and Year are optional — if left blank, Tab 4's Month/Year ({mo}/{yr}) is used.",
        "4. Days format: single (5), range (5-10), list (5,8,10), or mixed (5-10,15).",
        "5. Comment is optional (defaults to 'EFSR Approved Leave' for L, 'Mail Received with Approval' for WFH).",
        "6. Sandwich Policy is automatically re-evaluated for every updated employee.",
        "",
        "Example Rows (do NOT copy into Leave_Updates unless needed):",
    ]
    for idx, line in enumerate(notes, start=3):
        inst.cell(row=idx, column=1, value=line)

    ex_row = 12
    for idx, title in enumerate(headers, start=1):
        c = inst.cell(row=ex_row, column=idx, value=title)
        c.fill = hdr_fill
        c.font = hdr_font
    examples = [
        ["1062", "Akash Mohan Kumbhar", "L", mo, yr, "5-7", "EFSR Approved Leave"],
        ["1060", "Hitesh Deepak Chemburkar", "WFH", mo, yr, "12,15", "Mail Received with Approval"],
        ["1096", "Bhavesh Dajiram Mote", "CIN", "", "", "8", "In / Out Punch Missing"],
    ]
    for offset, row_vals in enumerate(examples, start=1):
        for col_idx, val in enumerate(row_vals, start=1):
            inst.cell(row=ex_row + offset, column=col_idx, value=val)
    for col_idx, w in widths.items():
        inst.column_dimensions[get_column_letter(col_idx)].width = w
    inst.column_dimensions["A"].width = 16

    if emp_entries:
        ref_ws = wb.create_sheet("Employee_List")
        ref_ws.cell(row=1, column=1, value="Employee Name").font = hdr_font
        ref_ws.cell(row=1, column=1).fill = hdr_fill
        ref_ws.cell(row=1, column=2, value="Emp ID").font = hdr_font
        ref_ws.cell(row=1, column=2).fill = hdr_fill
        for idx, (name, eid) in enumerate(emp_entries, start=2):
            ref_ws.cell(row=idx, column=1, value=name)
            c_id = ref_ws.cell(row=idx, column=2, value=eid)
            c_id.number_format = "@"
        ref_ws.column_dimensions["A"].width = 32
        ref_ws.column_dimensions["B"].width = 14
        ref_ws.sheet_state = "hidden"

    wb.save(out_path)
    return out_path


def process_bulk_leave_file(
    bulk_path: str,
    sheet_path: str,
    policy: PolicyConfig,
    default_month: int,
    default_year: int,
    log_cb: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Process a bulk Leave / WFH / Status Excel file against an attendance register."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    p = Path(sheet_path)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Attendance file must be .xlsx or .xlsm.")

    name_to_id: dict[str, str] = {}
    name_entries: list[tuple[str, str]] = []
    for nid, rec in merged_master(policy).items():
        if is_left_id(nid, policy):
            continue
        eid = str(rec[3]).strip()
        for nm in (rec[0], rec[2]):
            k_nm = str(nm).strip().lower()
            if k_nm:
                if k_nm not in name_to_id:
                    name_to_id[k_nm] = eid
                name_entries.append((k_nm, eid))

    def _resolve_emp_id_by_name(raw_name: str) -> str:
        q = raw_name.strip().lower()
        if not q:
            return ""
        if q in name_to_id:
            return name_to_id[q]
        tokens = q.split()
        matches = {eid for nm_k, eid in name_entries if all(t in nm_k for t in tokens)}
        if len(matches) == 1:
            return next(iter(matches))
        return ""

    wb_in = openpyxl.load_workbook(bulk_path, data_only=True, read_only=True)
    try:
        ws_in = wb_in["Leave_Updates"] if "Leave_Updates" in wb_in.sheetnames else wb_in.worksheets[0]
        ops: list[tuple[int, str, str, str, str, str, str]] = []
        for r in range(2, ws_in.max_row + 1):
            emp_id = _cell_text(ws_in, r, 1).strip()
            emp_name_in = _cell_text(ws_in, r, 2).strip()
            status = _cell_text(ws_in, r, 3).strip().upper()
            if not emp_id and emp_name_in:
                emp_id = _resolve_emp_id_by_name(emp_name_in)
            if not emp_id and not emp_name_in and not status:
                continue
            mo_s = _cell_text(ws_in, r, 4).strip()
            yr_s = _cell_text(ws_in, r, 5).strip()
            days_s = _cell_text(ws_in, r, 6).strip()
            cmt = _cell_text(ws_in, r, 7).strip()
            ops.append((r, emp_id, status, mo_s, yr_s, days_s, cmt))
    finally:
        wb_in.close()

    if not ops:
        raise ValueError("No rows found in the bulk Leave/Override Excel file.")

    backup_path = _create_backup_snapshot(sheet_path)
    log(f"Backup saved: {backup_path}")

    wb = openpyxl.load_workbook(sheet_path, keep_vba=(p.suffix.lower() == ".xlsm"))
    sheets = _iter_attendance_sheets(wb)
    if not sheets:
        _get_attendance_sheet(wb)
    ph_set = set(policy.public_holidays)
    fills = get_status_fills(policy)

    id_to_target: dict[str, tuple[object, int, int]] = {}
    for ws, _, col_sum in sheets:
        for rr in range(6, ws.max_row + 1):
            k = key_id(_cell_text(ws, rr, 2))
            if k and k not in id_to_target:
                id_to_target[k] = (ws, col_sum, rr)

    updated_cells = 0
    touched_rows: dict[tuple[str, int], tuple[object, int, int, int]] = {}
    errors: list[str] = []

    for r_num, emp_id, status, mo_s, yr_s, days_s, cmt in ops:
        k = key_id(emp_id)
        if not k or k not in id_to_target:
            errors.append(f"Row {r_num} ({emp_id}): Employee ID not found on sheet.")
            continue
        if status not in ALL_STATUS_CODES:
            errors.append(f"Row {r_num} ({emp_id}): Invalid status '{status}'.")
            continue
        if not days_s:
            errors.append(f"Row {r_num} ({emp_id}): Days cannot be empty.")
            continue
        try:
            mo = int(float(mo_s)) if mo_s else default_month
            yr = int(float(yr_s)) if yr_s else default_year
            if not (1 <= mo <= 12) or yr < 2000:
                raise ValueError("Month must be 1-12 and Year >= 2000.")
            days_in_mo = calendar.monthrange(yr, mo)[1]
            days = parse_date_list(days_s, days_in_mo)
        except Exception as exc:
            errors.append(f"Row {r_num} ({emp_id}): {exc}")
            continue

        if not cmt:
            if status == "L":
                cmt = "EFSR Approved Leave"
            elif status == "WFH":
                cmt = "Mail Received with Approval"
            elif status == "CIN":
                cmt = "In / Out Punch Missing"

        ws, col_sum, target_r = id_to_target[k]
        fdc = _first_day_col(ws)
        emp_name = _cell_text(ws, target_r, 4).strip() or _cell_text(ws, target_r, 5).strip()
        for d in days:
            c = (fdc - 1) + d
            if c <= col_sum - 1:
                old_st = _cell_text(ws, target_r, c).strip().upper()
                _apply_status_cell(ws.cell(row=target_r, column=c), status, cmt, paint=True, fills=fills)
                updated_cells += 1
                dt_s = dt_mod.date(yr, mo, d).strftime("%d-%b-%Y")
                _log_sheet_change(
                    wb, f"Bulk Leave ({status})", emp_id, emp_name,
                    f"{dt_s}: {old_st or '(Blank)'} -> {status}" + (f" | {cmt}" if cmt else ""),
                )

        touched_rows[(ws.title, target_r)] = (ws, col_sum, yr, mo)

    for (_, target_r), (ws, col_sum, yr, mo) in touched_rows.items():
        apply_sandwich_to_row(ws, target_r, _first_day_col(ws), col_sum - 1, yr, mo, ph_set, fills=fills, policy=policy)

    wb.save(sheet_path)
    try:
        import_register_to_db(sheet_path)
    except Exception as exc:
        log(f"Warning: DB sync skipped ({exc})")
    log(f"Bulk Leave/Override: {updated_cells} cell(s) across {len(touched_rows)} employee(s), {len(errors)} error(s).")
    return {
        "updated_cells": updated_cells,
        "employees": len(touched_rows),
        "errors": errors,
        "backup_path": backup_path,
    }


def export_master_and_left(out_path: str, policy: PolicyConfig, status_filter: str = "ALL") -> dict[str, int]:
    """Export Master employees and/or LEFT employees into an Excel workbook (filtered by status_filter)."""
    st_f = (status_filter or "ALL").strip().upper()
    wb = openpyxl.Workbook()
    ws_mst = wb.active
    ws_mst.title = "Master_Employees"

    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    left_hdr_fill = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")
    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    mst_extra_specs = [
        ("Designation", "designation"), ("Reporting Manager", "reporting_manager"),
        ("Location (HR)", "location"), ("DOJ", "doj"), ("DOB", "dob"),
        ("Gender", "gender"), ("Marital Status", "marital_status"), ("Blood Group", "blood_group"),
        ("Father/Husband", "father_husband_name"), ("Commitment", "commitment"),
        ("Salary Type", "salary_type"), ("GMC/GPA", "gmc_gpa"),
        ("Mobile (Personal)", "mobile_personal"), ("Mobile (Official)", "mobile_official"),
        ("E-mail (Personal)", "email_personal"), ("E-mail (Official)", "email_official"),
        ("Emergency Name", "emergency_contact_name"), ("Emergency Relation", "emergency_contact_relation"),
        ("Emergency No.", "emergency_contact_number"), ("Aadhar No", "aadhar_no"), ("PAN No", "pan_no"),
        ("PF Applicable", "pf_applicable"), ("ESIC Applicable", "esic_applicable"),
        ("UAN No", "uan_no"), ("ESIC No", "esic_no"), ("MLWF LIN No", "mlwf_lin_no"),
        ("Bank Name", "bank_name"), ("Branch", "branch"), ("Account No.", "account_no"),
        ("IFSC Code", "ifsc_code"), ("New Bank A/C", "new_bank_ac"), ("New IFSC", "new_ifsc"),
        ("Permanent Address", "permanent_address"), ("Present Address", "present_address"),
        ("Comm. Address", "comm_address"), ("Address as per Aadhar", "aadhar_address"),
        ("Employee Category", "employee_category"), ("Internship End Date", "internship_end_date"),
        ("Stipend Amount", "stipend_amount"), ("3M Review", "review_3m_date"),
        ("3M Conducted", "review_3m_conducted"), ("6M Review", "review_6m_date"),
        ("6M Conducted", "review_6m_conducted"), ("Confirmation Date", "confirmation_date"),
        ("Qualification", "highest_qualification"), ("Educational Docs", "educational_docs"),
        ("Original Doc / Return", "original_doc_submitted"), ("File Allocation", "file_allocation"),
        ("Old Emp ID", "old_emp_id"), ("Family Details", "family_details"),
        ("Form Date", "form_date"), ("Physical Disability", "physical_disability"),
        ("Education Details", "education_details"), ("Previous Employment", "previous_employment"),
        ("Training Details", "training_details"), ("Reference Details", "reference_details"),
        ("Submitted Docs Checklist", "submitted_docs_checklist"),
    ]
    mst_headers = [
        "Sr No", "Emp ID", "MIS Name", "Department", "ESSL Name",
        "Company", "Type", "Region", "Base Location", "CO Applicable", "Scheme", "E-mail", "Status",
    ] + [h for h, _ in mst_extra_specs]
    hr_by_nid: dict[str, dict] = {}
    try:
        for _hr in list_hr_master_details(include_left=True):
            _hn = norm_id(str(_hr.get("emp_id") or ""))
            if _hn:
                hr_by_nid[_hn] = _hr
    except Exception:
        pass
    for idx, title in enumerate(mst_headers, start=1):
        c = ws_mst.cell(row=1, column=idx, value=title)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center
        c.border = thin_border

    master_map = merged_master(policy)
    excl_set = {norm_id(k) for k in policy.exclude_ids}
    mst_rows = []
    for nid, rec in master_map.items():
        if is_left_id(nid, policy):
            continue
        if nid in excl_set:
            st = "Excluded"
        elif nid in policy.custom_master:
            st = "Active (Updated)" if nid in MASTER_DATA else "Active (Custom)"
        else:
            st = "Active"
        mst_rows.append((rec[3], rec[0], rec[1], rec[2], rec[5], rec[4], rec[6], rec[7], rec[8], rec[9], get_employee_email(rec[3], policy), st))

    mst_rows.sort(key=lambda x: (x[4].upper(), x[2].upper(), x[1].upper()))

    for sr, (eid, mis_nm, dept, essl_nm, comp, typ, reg, base_loc, co_app, sch, email_addr, st) in enumerate(mst_rows, start=1):
        r = sr + 1
        ws_mst.cell(row=r, column=1, value=sr).alignment = center
        c_id = ws_mst.cell(row=r, column=2, value=eid)
        c_id.number_format = "@"
        ws_mst.cell(row=r, column=3, value=mis_nm)
        ws_mst.cell(row=r, column=4, value=dept)
        ws_mst.cell(row=r, column=5, value=essl_nm)
        ws_mst.cell(row=r, column=6, value=comp)
        ws_mst.cell(row=r, column=7, value=typ)
        ws_mst.cell(row=r, column=8, value=reg)
        ws_mst.cell(row=r, column=9, value=base_loc)
        ws_mst.cell(row=r, column=10, value=co_app)
        ws_mst.cell(row=r, column=11, value=sch)
        ws_mst.cell(row=r, column=12, value=email_addr)
        ws_mst.cell(row=r, column=13, value=st)
        hr_row = hr_by_nid.get(norm_id(eid), {})
        for e_off, (_, fk) in enumerate(mst_extra_specs, start=14):
            val_e = str(hr_row.get(fk) or "")
            if fk in ("doj", "dob", "internship_end_date", "review_3m_date", "review_6m_date", "confirmation_date", "form_date") and val_e:
                val_e = fmt_dmy(val_e) or val_e
            ws_mst.cell(row=r, column=e_off, value=val_e)
        for cc in range(1, len(mst_headers) + 1):
            ws_mst.cell(row=r, column=cc).border = thin_border

    mst_widths = {1: 8, 2: 12, 3: 30, 4: 22, 5: 28, 6: 12, 7: 14, 8: 16, 9: 18, 10: 14, 11: 14, 12: 30, 13: 16}
    for col_idx in range(1, len(mst_headers) + 1):
        ws_mst.column_dimensions[get_column_letter(col_idx)].width = mst_widths.get(col_idx, 20)
    ws_mst.freeze_panes = "D2"
    ws_mst.auto_filter.ref = f"A1:{get_column_letter(len(mst_headers))}{max(1, len(mst_rows) + 1)}"

    if st_f == "ACTIVE":
        wb.save(out_path)
        return {"master_count": len(mst_rows), "left_count": 0}

    # Second sheet: LEFT_Employees
    ws_left = wb.create_sheet("LEFT_Employees")
    if st_f == "LEFT":
        wb.remove(ws_mst)
        mst_rows = []
    left_headers = ["Sr No", "Emp ID", "Name", "Department", "Company", "Source"]
    for idx, title in enumerate(left_headers, start=1):
        c = ws_left.cell(row=1, column=idx, value=title)
        c.fill = left_hdr_fill
        c.font = hdr_font
        c.alignment = center
        c.border = thin_border

    merged_left: dict[str, tuple[str, str]] = {}
    for nid, nm in LEFT_DATA.items():
        merged_left[nid] = (nm, "Built-in")
    for nid, nm in policy.custom_left_ids.items():
        merged_left[nid] = (nm, "Custom")

    left_rows = []
    for nid, (nm, src) in merged_left.items():
        rec = master_map.get(nid)
        disp_id = rec[3] if rec else nid
        disp_nm = nm or (rec[0] if rec else "")
        dept = rec[1] if rec else "-"
        comp = rec[5] if rec else "-"
        left_rows.append((disp_id, disp_nm, dept, comp, src))

    left_rows.sort(key=lambda x: (int(x[0]) if x[0].isdigit() else 9999999, x[0]))

    for sr, (eid, nm, dept, comp, src) in enumerate(left_rows, start=1):
        r = sr + 1
        ws_left.cell(row=r, column=1, value=sr).alignment = center
        c_id = ws_left.cell(row=r, column=2, value=eid)
        c_id.number_format = "@"
        ws_left.cell(row=r, column=3, value=nm)
        ws_left.cell(row=r, column=4, value=dept)
        ws_left.cell(row=r, column=5, value=comp)
        ws_left.cell(row=r, column=6, value=src)
        for cc in range(1, 7):
            ws_left.cell(row=r, column=cc).border = thin_border

    left_widths = {1: 8, 2: 12, 3: 32, 4: 22, 5: 12, 6: 12}
    for col_idx, w in left_widths.items():
        ws_left.column_dimensions[get_column_letter(col_idx)].width = w
    ws_left.freeze_panes = "A2"
    ws_left.auto_filter.ref = f"A1:F{max(1, len(left_rows) + 1)}"

    wb.save(out_path)
    return {"master_count": len(mst_rows), "left_count": len(left_rows)}


def scan_attendance_for_emails(
    sheet_path: str,
    policy: PolicyConfig,
    target_statuses: list[str] | set[str],
    day_from: int = 1,
    day_to: int = 31,
) -> dict[str, object]:
    """Scan an attendance register for employees with matching statuses in the day range."""
    wanted = {str(s).strip().upper() for s in target_statuses if str(s).strip()}
    if not wanted:
        raise ValueError("Select at least one status code to scan.")

    wb = openpyxl.load_workbook(sheet_path, data_only=True)
    master_map = merged_master(policy)
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        results: list[dict[str, object]] = []
        month_label = "Current Month"
        for idx_s, (ws, _, col_sum) in enumerate(sheets):
            try:
                mo, yr = _sheet_month_year(ws)
                s_month_label = f"{dt_mod.date(yr, mo, 1):%B %Y}"
                days_in_mo = calendar.monthrange(yr, mo)[1]
            except ValueError:
                mo, yr = 0, 0
                s_month_label = "Current Month"
                days_in_mo = 31
            if idx_s == 0:
                month_label = s_month_label

            fdc = _first_day_col(ws)
            d_lo = max(1, int(day_from))
            d_hi = min(days_in_mo, int(day_to), max(1, col_sum - fdc))

            for r in range(6, ws.max_row + 1):
                emp_id = _cell_text(ws, r, 2).strip()
                if not emp_id:
                    continue
                dept = _cell_text(ws, r, 3).strip()
                name = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
                m_rec = master_map.get(norm_id(emp_id))
                if m_rec and (not name or "/" in name or name.upper() in ("PUNE", "MH", "MUMBAI")):
                    name = m_rec[0] or m_rec[2] or name
                if m_rec and not dept:
                    dept = m_rec[1]
                comp = _cell_text(ws, r, 6).strip() or ws.title

                counts: dict[str, int] = {}
                details_lines: list[str] = []
                proof_rows: list[dict[str, str]] = []
                for d in range(d_lo, d_hi + 1):
                    c = (fdc - 1) + d
                    st = _cell_text(ws, r, c).strip().upper()
                    if st in wanted:
                        counts[st] = counts.get(st, 0) + 1
                        dt_lbl = f"{d:02d}-{mo:02d}-{yr}" if mo and yr else f"Day {d}"
                        cel = ws.cell(row=r, column=c)
                        cmt = cel.comment.text.strip().splitlines()[0] if cel.comment and cel.comment.text else ""
                        details_lines.append(f"  - {dt_lbl}: {st}" + (f" ({cmt})" if cmt else ""))
                        proof_rows.append({
                            "date": dt_lbl,
                            "month": s_month_label,
                            "status": st,
                            "proof": cmt or "No punch comment recorded",
                        })

                if not counts:
                    continue
                summary = ", ".join(f"{k}: {counts[k]}" for k in sorted(counts.keys()))
                results.append({
                    "emp_id": emp_id,
                    "name": name,
                    "dept": dept,
                    "company": comp,
                    "email": get_employee_email(emp_id, policy),
                    "counts": counts,
                    "summary": summary,
                    "details": "\n".join(details_lines),
                    "proof_rows": proof_rows,
                    "total": sum(counts.values()),
                })
    finally:
        wb.close()

    return {"month_label": month_label, "rows": results}


def import_register_to_db(
    sheet_path: str,
    db_file: Path | None = None,
    log_cb: Callable[[str], None] | None = None,
    wb=None,
    policy: PolicyConfig | None = None,
) -> dict[str, object]:
    """Import all daily statuses and proof comments from an attendance register into SQLite."""
    owns_wb = wb is None
    if owns_wb:
        wb = openpyxl.load_workbook(sheet_path, data_only=True)
    if policy is None:
        try:
            from config_store import load_config as _lc
            policy = _lc()
        except Exception:
            policy = None
    master_map = merged_master(policy) if policy is not None else {}
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        db_rows: list[tuple] = []
        emp_count = 0
        mo, yr = 0, 0
        min_d, max_d_seen, cmt_seen = 99, 0, 0
        for ws, hdr_r, col_sum in sheets:
            s_mo, s_yr = _sheet_month_year(ws)
            if mo == 0:
                mo, yr = s_mo, s_yr
            days_in_mo = calendar.monthrange(s_yr, s_mo)[1]
            fdc = _first_day_col(ws)
            max_d = min(days_in_mo, max(1, col_sum - fdc))

            # Detect column positions from Row 4 headers so shifted sheets never corrupt DB
            hdr_map: dict[str, int] = {}
            for cc in range(1, max(12, fdc)):
                ht = _cell_text(ws, hdr_r, cc).strip().lower()
                if ht:
                    hdr_map[ht] = cc
            c_id = next((v for k, v in hdr_map.items() if "emp id" in k or k == "id"), 2)
            c_dept = next((v for k, v in hdr_map.items() if "dept" in k or "department" in k), 3)
            c_mis = next((v for k, v in hdr_map.items() if "mis name" in k or k == "name"), 4)
            c_essl = next((v for k, v in hdr_map.items() if "essl" in k), 5)
            c_comp = next((v for k, v in hdr_map.items() if "company" in k), 6)
            c_reg = next((v for k, v in hdr_map.items() if "region" in k), 8)
            c_sch = next((v for k, v in hdr_map.items() if "scheme" in k), 9)
            try:
                valid_comps = {c.strip().upper() for c in (get_company_codes() or []) if c.strip()}
            except Exception:
                valid_comps = {"IAM", "KIAM", "IESG", "AVS", "TAGID"}

            for r in range(6, ws.max_row + 1):
                raw_id = _cell_text(ws, r, c_id).strip()
                nid = norm_id(raw_id)
                if not nid:
                    continue
                emp_count += 1
                m_rec = master_map.get(nid)
                dept = _cell_text(ws, r, c_dept).strip() or (m_rec[1] if m_rec else "")
                name = _cell_text(ws, r, c_mis).strip() or _cell_text(ws, r, c_essl).strip()
                if m_rec and (not name or "/" in name or name.upper() in ("PUNE", "MH", "MUMBAI")):
                    name = m_rec[0] or m_rec[2] or name
                comp = _cell_text(ws, r, c_comp).strip().upper()
                if comp not in valid_comps:
                    if m_rec and m_rec[5].strip().upper() in valid_comps:
                        comp = m_rec[5].strip().upper()
                    elif ws.title.strip().upper() in valid_comps:
                        comp = ws.title.strip().upper()
                region = (_cell_text(ws, r, c_reg).strip() if fdc >= 9 else "") or (m_rec[6] if m_rec else "")
                scheme = (_cell_text(ws, r, c_sch).strip() if fdc >= 10 else "") or (m_rec[9] if m_rec else "")
                for d in range(1, max_d + 1):
                    c = (fdc - 1) + d
                    cel = ws.cell(row=r, column=c)
                    st = _cell_text(ws, r, c).strip().upper()
                    if not st:
                        continue
                    cmt = cel.comment.text.strip() if cel.comment and cel.comment.text else ""
                    if cmt:
                        cmt_seen += 1
                    if d < min_d:
                        min_d = d
                    if d > max_d_seen:
                        max_d_seen = d
                    att_date = f"{s_yr:04d}-{s_mo:02d}-{d:02d}"
                    db_rows.append((nid, raw_id, name, dept, comp, region, scheme, s_yr, s_mo, d, att_date, st, cmt))
    finally:
        wb.close()

    saved = upsert_attendance_rows(db_rows, db_file=db_file)
    if log_cb:
        log_cb(f"Synced {saved} record(s) ({emp_count} employee(s)) for {mo:02d}/{yr} into attendance DB.")
    return {
        "year": yr,
        "month": mo,
        "employees": emp_count,
        "records": saved,
        "day_from": min_d if max_d_seen else 0,
        "day_to": max_d_seen,
        "comments": cmt_seen,
    }


def query_db_for_emails(
    months: list[tuple[int, int]],
    policy: PolicyConfig,
    target_statuses: list[str] | set[str],
    day_from: int = 1,
    day_to: int = 31,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Query multi-month attendance proofs from SQLite and attach employee emails."""
    rows = query_proofs_for_months(
        months, target_statuses, day_from=day_from, day_to=day_to, db_file=db_file
    )
    for r in rows:
        r["email"] = get_employee_email(str(r["emp_id"]), policy)
    months_lbl = ", ".join(f"{dt_mod.date(yr, mo, 1):%b %Y}" for yr, mo in sorted(months))
    return {"month_label": months_lbl, "rows": rows}


def _build_proof_excel(rec: dict[str, object], out_path: str) -> str:
    """Create a formatted Excel proof workbook for one employee."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendance_Proof"
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    ws["A1"] = f"Attendance Proof - {rec.get('emp_id', '')} ({rec.get('name', '')})"
    ws["A1"].font = Font(bold=True, size=12, color="1F4E79")
    ws["A2"] = f"Department: {rec.get('dept', '')}   |   Summary: {rec.get('summary', '')}"
    headers = ["Date", "Month", "Status", "Proof / Punch Details"]
    for idx, title in enumerate(headers, start=1):
        c = ws.cell(row=4, column=idx, value=title)
        c.fill = hdr_fill
        c.font = hdr_font
    proof_rows = rec.get("proof_rows") or []
    for r_idx, pr in enumerate(proof_rows, start=5):
        ws.cell(row=r_idx, column=1, value=pr.get("date", ""))
        ws.cell(row=r_idx, column=2, value=pr.get("month", ""))
        ws.cell(row=r_idx, column=3, value=pr.get("status", ""))
        ws.cell(row=r_idx, column=4, value=pr.get("proof", ""))
    for col_idx, w in {1: 14, 2: 14, 3: 10, 4: 58}.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    wb.save(out_path)
    return out_path


def _open_outlook_app():
    """Connect to desktop Outlook (Office 2016 / Outlook 365 Classic) via COM and initialize MAPI."""
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("Outlook sending requires pywin32.") from exc

    outlook = None
    try:
        outlook = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        outlook = None
    if outlook is None:
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
        except Exception as exc:
            try:
                outlook = win32com.client.DispatchEx("Outlook.Application")
            except Exception:
                raise RuntimeError(
                    "Could not connect to Desktop Outlook (Office 2016 / Outlook 365). "
                    "Make sure Classic Desktop Outlook is installed and signed in."
                ) from exc
    try:
        ns = outlook.GetNamespace("MAPI")
        ns.Logon("", "", False, False)
    except Exception:
        pass
    return outlook


def _outlook_send_mail(outlook, mail) -> None:
    """Resolve recipients, bind default account (important for IMAP/Office 365), save, send, and flush Outbox."""
    try:
        ns = outlook.GetNamespace("MAPI")
        if getattr(mail, "SendUsingAccount", None) is None and ns.Accounts.Count >= 1:
            mail.SendUsingAccount = ns.Accounts.Item(1)
    except Exception:
        ns = None
    try:
        mail.Recipients.ResolveAll()
    except Exception:
        pass
    try:
        mail.Save()
    except Exception:
        pass
    mail.Send()
    if ns is not None:
        try:
            ns.SendAndReceive(False)
        except Exception:
            pass


def send_attendance_emails(
    recipients: list[dict[str, object]],
    month_label: str,
    subject_tpl: str,
    body_tpl: str,
    mode: str = "outlook",
    smtp_cfg: dict[str, object] | None = None,
    cc_emails: str = "",
    attach_proof_excel: bool = True,
    log_cb: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Send attendance alert emails via Outlook desktop or SMTP with optional Excel proof."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    if not recipients:
        raise ValueError("No recipients selected.")

    sent = 0
    errors: list[str] = []
    mode_norm = mode.strip().lower()
    cc_clean = "; ".join([x.strip() for x in re.split(r"[;,]", cc_emails or "") if x.strip()])
    tmp_dir = tempfile.mkdtemp(prefix="att_proof_")

    def _render(rec: dict[str, object]) -> tuple[str, str]:
        ctx = {
            "name": str(rec.get("name", "")),
            "emp_id": str(rec.get("emp_id", "")),
            "dept": str(rec.get("dept", "")),
            "month_year": month_label,
            "summary": str(rec.get("summary", "")),
            "details": str(rec.get("details", "")),
        }
        try:
            subj = subject_tpl.format(**ctx)
        except Exception:
            subj = subject_tpl
        try:
            body = body_tpl.format(**ctx)
        except Exception:
            body = body_tpl
        return subj, body

    def _make_attachment(rec: dict[str, object]) -> str | None:
        if not attach_proof_excel or not rec.get("proof_rows"):
            return None
        safe_id = re.sub(r"[^A-Za-z0-9_-]", "_", str(rec.get("emp_id", "emp")))
        p_out = os.path.join(tmp_dir, f"{safe_id}_Attendance_Proof.xlsx")
        return _build_proof_excel(rec, p_out)

    try:
        if mode_norm == "outlook":
            try:
                import pythoncom
            except ImportError as exc:
                raise RuntimeError("Outlook sending requires pywin32.") from exc

            pythoncom.CoInitialize()
            try:
                outlook = _open_outlook_app()
                for rec in recipients:
                    raw_to = str(rec.get("email", "")).strip()
                    to_list = [x.strip() for x in re.split(r"[;,]", raw_to) if x.strip()]
                    if not to_list:
                        errors.append(f"{rec.get('emp_id')} ({rec.get('name')}): Missing E-mail.")
                        continue
                    to_ol = "; ".join(to_list)
                    subj, body = _render(rec)
                    try:
                        mail = outlook.CreateItem(0)
                        mail.To = to_ol
                        if cc_clean:
                            mail.CC = cc_clean
                        mail.Subject = subj
                        mail.Body = body
                        att_path = _make_attachment(rec)
                        if att_path:
                            mail.Attachments.Add(os.path.abspath(att_path))
                        _outlook_send_mail(outlook, mail)
                        sent += 1
                        log(f"Outlook sent -> {to_ol} ({rec.get('name')})")
                    except Exception as exc:
                        errors.append(f"{to_ol}: {exc}")
            finally:
                pythoncom.CoUninitialize()
        elif mode_norm == "smtp":
            cfg = smtp_cfg or {}
            host = str(cfg.get("host", "")).strip()
            port = int(cfg.get("port", 587) or 587)
            user = str(cfg.get("user", "")).strip()
            password = str(cfg.get("password", ""))
            from_addr = str(cfg.get("from_email", "")).strip() or user
            use_tls = bool(cfg.get("use_tls", True))
            if not host or not from_addr:
                raise ValueError("SMTP Host and From/User Email are required.")

            cc_list = [x.strip() for x in re.split(r"[;,]", cc_emails or "") if x.strip()]
            ctx_ssl = ssl.create_default_context()
            server: smtplib.SMTP | smtplib.SMTP_SSL
            if port == 465 and not use_tls:
                server = smtplib.SMTP_SSL(host, port, context=ctx_ssl, timeout=20)
            else:
                server = smtplib.SMTP(host, port, timeout=20)
                if use_tls:
                    server.starttls(context=ctx_ssl)
            try:
                if user and password:
                    server.login(user, password)
                for rec in recipients:
                    raw_to = str(rec.get("email", "")).strip()
                    to_list = [x.strip() for x in re.split(r"[;,]", raw_to) if x.strip()]
                    if not to_list:
                        errors.append(f"{rec.get('emp_id')} ({rec.get('name')}): Missing E-mail.")
                        continue
                    to_smtp = ", ".join(to_list)
                    subj, body = _render(rec)
                    msg = EmailMessage()
                    msg["From"] = from_addr
                    msg["To"] = to_smtp
                    if cc_list:
                        msg["Cc"] = ", ".join(cc_list)
                    msg["Subject"] = subj
                    msg.set_content(body)
                    att_path = _make_attachment(rec)
                    if att_path:
                        with open(att_path, "rb") as f:
                            msg.add_attachment(
                                f.read(),
                                maintype="application",
                                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                filename=os.path.basename(att_path),
                            )
                    try:
                        server.send_message(msg)
                        sent += 1
                        log(f"SMTP sent -> {to_smtp} ({rec.get('name')})")
                    except Exception as exc:
                        errors.append(f"{to_smtp}: {exc}")
            finally:
                try:
                    server.quit()
                except Exception:
                    pass
        else:
            raise ValueError(f"Unknown mail mode: {mode}")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return {"sent": sent, "errors": errors}


# ---------------------------------------------------------------------------
# Comp-OFF Register Import, Auto-Utilisation & Export
# ---------------------------------------------------------------------------

def _parse_co_date(val: object) -> str:
    """Parse date cell (datetime, date, Excel serial int/float, or M/D/YYYY / YYYY-MM-DD) -> YYYY-MM-DD."""
    if val is None or val == "":
        return ""
    if isinstance(val, dt_mod.datetime):
        return val.date().isoformat()
    if isinstance(val, dt_mod.date):
        return val.isoformat()
    if isinstance(val, (int, float)) and 20000 <= float(val) <= 90000:
        d = dt_mod.date(1899, 12, 30) + dt_mod.timedelta(days=int(float(val)))
        return d.isoformat()
    txt = str(val).strip()
    if not txt:
        return ""
    if txt.isdigit() and 20000 <= int(txt) <= 90000:
        d = dt_mod.date(1899, 12, 30) + dt_mod.timedelta(days=int(txt))
        return d.isoformat()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%d-%m-%Y", "%d-%b-%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt_mod.datetime.strptime(txt[:19], fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def import_comp_off_excel(
    excel_path: str,
    policy: PolicyConfig,
    db_file: Path | None = None,
    log_cb: Callable[[str], None] | None = None,
) -> dict[str, int]:
    """Import Comp-OFF Register rows from an Excel workbook into SQLite (deduping identical grants)."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    master_map = merged_master(policy)
    existing = {
        (str(r["emp_id"]), str(r["earn_date"]), round(float(r["earn_qty"]), 2))
        for r in list_comp_offs(status_filter="All", db_file=db_file)
    }
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    imported = 0
    skipped_dup = 0
    skipped_bad = 0
    try:
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        try:
            raw_hdr = next(it)
        except StopIteration:
            return {"imported": 0, "skipped_dup": 0, "skipped_bad": 0}
        headers = [" ".join(str(c or "").split()).lower() for c in raw_hdr]

        def _col(*keys: str) -> int:
            for k in keys:
                for i, h in enumerate(headers):
                    if k in h:
                        return i
            return -1

        i_id = _col("emp id", "emp_id", "id")
        i_comp = _col("company")
        i_name = _col("employee name", "name")
        i_earn_dt = _col("earn date", "earn_date")
        i_exp_dt = _col("expiry date", "expiry_date")
        i_earn_qty = _col("earn qty", "earn_qty")
        i_used_a = _col("used date - a", "used_date_a", "date - a")
        i_used_b = _col("used date - b", "used_date_b", "date - b")
        i_used_qty = _col("used qty", "used_qty")

        for row in it:
            raw_id = str(row[i_id]).strip() if 0 <= i_id < len(row) and row[i_id] is not None else ""
            nid = norm_id(raw_id)
            earn_dt = _parse_co_date(row[i_earn_dt] if 0 <= i_earn_dt < len(row) else None)
            if not nid or not earn_dt:
                if raw_id or earn_dt:
                    skipped_bad += 1
                continue
            try:
                eq = round(float(row[i_earn_qty] if 0 <= i_earn_qty < len(row) and row[i_earn_qty] is not None else 1.0), 2)
            except (TypeError, ValueError):
                eq = 1.0
            if eq <= 0:
                skipped_bad += 1
                continue

            if (nid, earn_dt, eq) in existing:
                skipped_dup += 1
                continue

            rec = master_map.get(nid)
            comp = (str(row[i_comp]).strip().upper() if 0 <= i_comp < len(row) and row[i_comp] else "") or (rec[5] if rec else "")
            nm = (str(row[i_name]).strip() if 0 <= i_name < len(row) and row[i_name] else "") or (rec[0] if rec else "")
            exp_dt = _parse_co_date(row[i_exp_dt] if 0 <= i_exp_dt < len(row) else None)
            uda = _parse_co_date(row[i_used_a] if 0 <= i_used_a < len(row) else None)
            udb = _parse_co_date(row[i_used_b] if 0 <= i_used_b < len(row) else None)
            try:
                uq = round(float(row[i_used_qty] if 0 <= i_used_qty < len(row) and row[i_used_qty] is not None else 0.0), 2)
            except (TypeError, ValueError):
                uq = 0.0

            add_comp_off(
                emp_id=nid, raw_emp_id=raw_id, company=comp, emp_name=nm,
                earn_date=earn_dt, earn_qty=eq, expiry_date=exp_dt,
                used_date_a=uda, used_date_b=udb, used_qty=uq, db_file=db_file,
            )
            existing.add((nid, earn_dt, eq))
            imported += 1
    finally:
        wb.close()

    log(f"Imported {imported} Comp-OFF record(s) (skipped {skipped_dup} duplicate, {skipped_bad} invalid).")
    return {"imported": imported, "skipped_dup": skipped_dup, "skipped_bad": skipped_bad}


def _is_sandwich_or_woph(
    cel,
    emp_code: str,
    dt_cur: dt_mod.date,
    ph_set: set[str],
    policy: PolicyConfig,
) -> bool:
    """Return True if cell is a WO/PH day or was converted by Sandwich Policy."""
    cmt = cel.comment.text.lower() if cel.comment and cel.comment.text else ""
    if "sandwich policy" in cmt or "wo treated as absent" in cmt:
        return True
    if is_wo_for_emp(emp_code, dt_cur, policy=policy) or dt_cur.strftime("%Y-%m-%d") in ph_set:
        return True
    return False


_CO_ELIGIBLE_STATUSES = {"L", "A", "HD", "WFH", "LWP"}


def scan_pending_comp_off_targets(
    finalised_path: str,
    policy: PolicyConfig,
    day_from: int = 1,
    day_to: int = 31,
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> list[dict[str, object]]:
    """Scan Finalised Attendance for eligible non-sandwich dates of employees with Pending CO."""
    fin_p = Path(finalised_path)
    if not fin_p.exists() or fin_p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Finalised Attendance file must be an existing .xlsx or .xlsm.")

    ph_set = set(policy.public_holidays)
    master_map = merged_master(policy)
    ref_s = ref_date or dt_mod.date.today().isoformat()
    wb = openpyxl.load_workbook(finalised_path, data_only=True)
    results: list[dict[str, object]] = []
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            _get_attendance_sheet(wb)
        for ws, _, col_sum in sheets:
            mo, yr = _sheet_month_year(ws)
            days_in_mo = calendar.monthrange(yr, mo)[1]
            fdc = _first_day_col(ws)
            d_lo = max(1, int(day_from))
            d_hi = min(days_in_mo, int(day_to), max(1, col_sum - fdc))

            for r in range(6, ws.max_row + 1):
                raw_id = _cell_text(ws, r, 2).strip()
                nid = norm_id(raw_id)
                if not nid:
                    continue
                mrec = master_map.get(nid)
                if mrec and mrec[8] == "No":
                    continue
                grants = list_comp_offs(status_filter="Active", emp_id=nid, ref_date=ref_s, db_file=db_file)
                if not grants:
                    continue

                emp_name = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
                comp = _cell_text(ws, r, 6).strip() or ws.title
                for d in range(d_lo, d_hi + 1):
                    c = (fdc - 1) + d
                    cel = ws.cell(row=r, column=c)
                    cur_st = _cell_text(ws, r, c).strip().upper()
                    if cur_st not in _CO_ELIGIBLE_STATUSES:
                        continue
                    dt_cur = dt_mod.date(yr, mo, d)
                    if _is_sandwich_or_woph(cel, raw_id, dt_cur, ph_set, policy):
                        continue
                    att_date = dt_cur.isoformat()
                    valid_grants = [
                        g for g in grants
                        if float(g["available_qty"]) > 1e-6 and str(g["earn_date"]) <= att_date <= str(g["expiry_date"])
                    ]
                    if not valid_grants:
                        continue
                    avail_tot = round(sum(float(g["available_qty"]) for g in valid_grants), 2)
                    results.append({
                        "emp_id": nid,
                        "raw_emp_id": raw_id,
                        "emp_name": emp_name,
                        "company": comp,
                        "att_date": att_date,
                        "day": d,
                        "status": cur_st,
                        "available_co": avail_tot,
                        "earn_dates": ", ".join(str(g["earn_date"]) for g in valid_grants[:3]),
                        "exp_dates": ", ".join(str(g["expiry_date"]) for g in valid_grants[:3]),
                    })
    finally:
        wb.close()
    return results


def auto_utilise_comp_offs(
    finalised_path: str,
    policy: PolicyConfig,
    include_leave: bool = True,
    day_from: int = 1,
    day_to: int = 31,
    ref_date: str | None = None,
    selected_dates: set[tuple[str, str]] | None = None,
    db_file: Path | None = None,
    log_cb: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Auto-utilise pending Active Comp-OFFs (L/A/HD/WFH/LWP, never sandwich WO/PH) onto Finalised Attendance."""
    def log(msg: str) -> None:
        if log_cb:
            log_cb(msg)

    fin_p = Path(finalised_path)
    if not fin_p.exists() or fin_p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Finalised Attendance file must be an existing .xlsx or .xlsm.")

    backup_path = _create_backup_snapshot(finalised_path, save_co_snapshot=True, db_file=db_file)
    log(f"Backup saved: {backup_path}")

    ph_set = set(policy.public_holidays)
    fills = get_status_fills(policy)
    master_map = merged_master(policy)
    eligible_full = {"L", "A", "WFH", "LWP"} if include_leave else {"A", "WFH"}
    ref_s = ref_date or dt_mod.date.today().isoformat()

    keep_vba = fin_p.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(finalised_path, keep_vba=keep_vba)
    sheets = _iter_attendance_sheets(wb)
    if not sheets:
        _get_attendance_sheet(wb)

    cells_updated = 0
    qty_consumed = 0.0
    employees_updated = 0

    for ws, _, col_sum in sheets:
        mo, yr = _sheet_month_year(ws)
        _assert_month_unlocked(yr, mo, db_file=db_file)
        days_in_mo = calendar.monthrange(yr, mo)[1]
        fdc = _first_day_col(ws)
        d_lo = max(1, int(day_from))
        d_hi = min(days_in_mo, int(day_to), max(1, col_sum - fdc))

        for r in range(6, ws.max_row + 1):
            raw_id = _cell_text(ws, r, 2).strip()
            nid = norm_id(raw_id)
            if not nid:
                continue
            mrec = master_map.get(nid)
            if mrec and mrec[8] == "No" and selected_dates is None:
                continue

            grants = list_comp_offs(status_filter="Active", emp_id=nid, ref_date=ref_s, db_file=db_file)
            if not grants:
                continue

            emp_touched = False
            for d in range(d_lo, d_hi + 1):
                c = (fdc - 1) + d
                cel = ws.cell(row=r, column=c)
                cur_st = _cell_text(ws, r, c).strip().upper()
                if cur_st in eligible_full:
                    needed = 1.0
                elif cur_st == "HD":
                    needed = 0.5
                else:
                    continue

                dt_cur = dt_mod.date(yr, mo, d)
                if _is_sandwich_or_woph(cel, raw_id, dt_cur, ph_set, policy):
                    continue

                att_date = dt_cur.isoformat()
                if selected_dates is not None and (nid, att_date) not in selected_dates:
                    continue

                # Find valid non-expired grants earned on or before att_date
                taken_parts: list[str] = []
                total_taken = 0.0
                for g in grants:
                    if total_taken >= needed - 1e-6:
                        break
                    avail = float(g["available_qty"])
                    if avail <= 1e-6:
                        continue
                    if not (str(g["earn_date"]) <= att_date <= str(g["expiry_date"])):
                        continue
                    want = round(min(needed - total_taken, avail), 2)
                    if want <= 0:
                        continue
                    res_c = consume_comp_off_row(int(g["id"]), want, att_date, db_file=db_file)
                    if res_c:
                        g["available_qty"] = res_c["available_qty"]
                        total_taken = round(total_taken + res_c["consumed"], 2)
                        taken_parts.append(
                            f"{res_c['consumed']:g}d from Earn {g['earn_date']} (Exp {g['expiry_date']})"
                        )

                if total_taken <= 0:
                    continue

                if cur_st == "HD":
                    new_st = "CO"
                    cmt = f"Comp-Off utilised ({total_taken:g}d to cover HD): " + "; ".join(taken_parts)
                elif total_taken >= 1.0 - 1e-6:
                    new_st = "CO"
                    cmt = f"Comp-Off utilised ({total_taken:g}d): " + "; ".join(taken_parts)
                else:
                    new_st = "COHD"
                    cmt = f"Half-Day Comp-Off utilised ({total_taken:g}d): " + "; ".join(taken_parts)

                prev_cmt = cel.comment.text.strip() if cel.comment and cel.comment.text else ""
                full_cmt = f"{cmt}\n{prev_cmt}" if prev_cmt else cmt
                _apply_status_cell(cel, new_st, full_cmt, paint=True, fills=fills)
                emp_name_co = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip() or (mrec[0] if mrec else raw_id)
                _log_sheet_change(
                    wb, f"Comp-OFF ({new_st})", raw_id, emp_name_co,
                    f"{dt_cur.strftime('%d-%b-%Y')}: {cur_st} -> {new_st} | {cmt}",
                )
                cells_updated += 1
                qty_consumed = round(qty_consumed + total_taken, 2)
                emp_touched = True
                try:
                    auto_close_matching_deviations(
                        nid, [att_date], f"Resolved via {new_st} ({total_taken:g}d)", db_file=db_file,
                    )
                except Exception:
                    pass

            if emp_touched:
                employees_updated += 1

    wb.save(finalised_path)
    try:
        import_register_to_db(finalised_path, db_file=db_file)
    except Exception as exc:
        log(f"Warning: DB sync skipped ({exc})")
    log(
        f"Auto-utilised {qty_consumed:g} Comp-OFF day(s) across {cells_updated} cell(s) "
        f"({employees_updated} employee(s)) in {finalised_path}."
    )
    return {
        "cells_updated": cells_updated,
        "qty_consumed": qty_consumed,
        "employees_updated": employees_updated,
        "backup_path": backup_path,
    }


def export_comp_off_report(
    out_path: str,
    company_filter: str = "ALL",
    emp_id: str | None = None,
    month: int | None = None,
    year: int | None = None,
    ref_date: str | None = None,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Export Comp-OFF Register rows + per-employee Allocated vs Consumed/Pending/Expired summary."""
    nid = norm_id(emp_id) if emp_id else None
    records = list_comp_offs(
        status_filter="All", company_filter=company_filter, emp_id=nid,
        month=month, year=year, ref_date=ref_date, db_file=db_file,
    )
    summary = get_comp_off_summary(
        company_filter=company_filter, emp_id=nid,
        month=month, year=year, ref_date=ref_date, db_file=db_file,
    )

    wb = openpyxl.Workbook()
    hdr_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")
    thin_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    st_fills = {
        "Active": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
        "Used": PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
        "Expired": PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
    }

    # Sheet 1: Full Register
    ws1 = wb.active
    ws1.title = "Comp_Off_Register"
    reg_headers = [
        "SR. NO.", "EMP ID", "COMPANY", "EMPLOYEE NAME", "EARN DATE", "EXPIRY DATE",
        "EARN QTY", "FD/HD USED DATE - A", "HD USED DATE - B", "USED QTY", "AVAILABLE QTY", "STATUS",
    ]
    for c_i, h in enumerate(reg_headers, start=1):
        cel = ws1.cell(row=1, column=c_i, value=h)
        cel.fill = hdr_fill
        cel.font = hdr_font
        cel.alignment = center
        cel.border = thin_border

    for idx, rec in enumerate(records, start=1):
        r = idx + 1
        vals = [
            idx, rec["raw_emp_id"], rec["company"], rec["emp_name"],
            rec["earn_date"], rec["expiry_date"], rec["earn_qty"],
            rec["used_date_a"], rec["used_date_b"], rec["used_qty"],
            rec["available_qty"], rec["status"],
        ]
        for c_i, v in enumerate(vals, start=1):
            cel = ws1.cell(row=r, column=c_i, value=v)
            cel.border = thin_border
            if c_i == 2:
                cel.number_format = "@"
            if c_i in (1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 12):
                cel.alignment = center
            if c_i == 12 and str(v) in st_fills:
                cel.fill = st_fills[str(v)]

    reg_widths = {1: 9, 2: 11, 3: 11, 4: 28, 5: 14, 6: 14, 7: 11, 8: 18, 9: 16, 10: 11, 11: 14, 12: 12}
    for c_i, w in reg_widths.items():
        ws1.column_dimensions[get_column_letter(c_i)].width = w
    ws1.freeze_panes = "A2"

    # Sheet 2: Employee Summary (Total Allocated vs Consumed / Pending / Expired)
    ws2 = wb.create_sheet("Employee_Summary")
    sum_headers = [
        "Sr No", "Emp ID", "Company", "Employee Name",
        "Total CO Allocated", "CO Consumed", "Pending (Active)", "Expired",
    ]
    for c_i, h in enumerate(sum_headers, start=1):
        cel = ws2.cell(row=1, column=c_i, value=h)
        cel.fill = hdr_fill
        cel.font = hdr_font
        cel.alignment = center
        cel.border = thin_border

    tot_alloc = tot_cons = tot_pend = tot_exp = 0.0
    for idx, s in enumerate(summary, start=1):
        r = idx + 1
        tot_alloc = round(tot_alloc + float(s["total_allocated"]), 2)
        tot_cons = round(tot_cons + float(s["consumed"]), 2)
        tot_pend = round(tot_pend + float(s["pending"]), 2)
        tot_exp = round(tot_exp + float(s["expired"]), 2)
        vals = [
            idx, s["raw_emp_id"], s["company"], s["emp_name"],
            s["total_allocated"], s["consumed"], s["pending"], s["expired"],
        ]
        for c_i, v in enumerate(vals, start=1):
            cel = ws2.cell(row=r, column=c_i, value=v)
            cel.border = thin_border
            if c_i == 2:
                cel.number_format = "@"
            if c_i in (1, 2, 3, 5, 6, 7, 8):
                cel.alignment = center

    tot_row = len(summary) + 2
    tot_fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
    tot_vals = ["", "", "", "TOTAL", tot_alloc, tot_cons, tot_pend, tot_exp]
    for c_i, v in enumerate(tot_vals, start=1):
        cel = ws2.cell(row=tot_row, column=c_i, value=v)
        cel.fill = tot_fill
        cel.font = Font(bold=True)
        cel.border = thin_border
        if c_i >= 5:
            cel.alignment = center

    sum_widths = {1: 8, 2: 12, 3: 12, 4: 28, 5: 18, 6: 15, 7: 17, 8: 12}
    for c_i, w in sum_widths.items():
        ws2.column_dimensions[get_column_letter(c_i)].width = w
    ws2.freeze_panes = "A2"

    wb.save(out_path)
    return {
        "records": len(records),
        "employees": len(summary),
        "total_allocated": tot_alloc,
        "consumed": tot_cons,
        "pending": tot_pend,
        "expired": tot_exp,
        "out_path": out_path,
    }


def run_preflight_check(
    form_j_path: str,
    efsr_paths: dict[str, str] | None,
    policy: PolicyConfig,
    month: int | None = None,
    year: int | None = None,
) -> dict[str, object]:
    """Validate Form J vs EFSR month/year alignment and detect unmatched EFSR names before running."""
    warnings: list[str] = []
    fj_ym: tuple[int, int] | None = None
    ef_ym: tuple[int, int] | None = None
    unmatched_efsr: list[str] = []

    has_fj = bool(form_j_path and str(form_j_path).strip() and os.path.exists(form_j_path))
    if has_fj:
        wb_src = None
        tmp_dir = None
        try:
            wb_src, tmp_dir = _open_workbook_with_xls_support(form_j_path, data_only=True)
            mo_fj, yr_fj, _, _, _ = _iter_form_j_sheets(wb_src)
            fj_ym = (yr_fj, mo_fj)
        except Exception as exc:
            warnings.append(f"Form J header check failed: {exc}")
        finally:
            if wb_src is not None:
                wb_src.close()
            if tmp_dir and os.path.isdir(tmp_dir):
                shutil.rmtree(tmp_dir, ignore_errors=True)

    master_map = merged_master(policy)
    if efsr_paths and any(str(v).strip() for v in efsr_paths.values()):
        try:
            ds = load_efsr_dataset(efsr_paths, master_map)
            if ds.year and ds.month:
                ef_ym = (ds.year, ds.month)
            unmatched_efsr = sorted(
                emp.emp_name or k[5:]
                for k, emp in ds.employees.items()
                if k.startswith("NAME:")
            )
            if unmatched_efsr:
                preview = ", ".join(unmatched_efsr[:6])
                extra = f" (+{len(unmatched_efsr) - 6} more)" if len(unmatched_efsr) > 6 else ""
                warnings.append(f"{len(unmatched_efsr)} EFSR name(s) not matched in Master: {preview}{extra}")
        except Exception as exc:
            warnings.append(f"EFSR pre-flight check failed: {exc}")

    if fj_ym and ef_ym and fj_ym != ef_ym:
        warnings.append(
            f"Month/Year mismatch: Form J is {fj_ym[1]:02d}/{fj_ym[0]}, while EFSR is {ef_ym[1]:02d}/{ef_ym[0]}."
        )
    if month and year:
        req_ym = (int(year), int(month))
        if fj_ym and fj_ym != req_ym:
            warnings.append(f"Selected Month/Year ({month:02d}/{year}) differs from Form J ({fj_ym[1]:02d}/{fj_ym[0]}).")
        if ef_ym and ef_ym != req_ym:
            warnings.append(f"Selected Month/Year ({month:02d}/{year}) differs from EFSR ({ef_ym[1]:02d}/{ef_ym[0]}).")

    return {
        "warnings": warnings,
        "fj_ym": fj_ym,
        "ef_ym": ef_ym,
        "unmatched_efsr": unmatched_efsr,
    }


def generate_payroll_summary(register_path: str, out_path: str | None = None, db_file: Path | None = None) -> dict[str, object]:
    """Compute company-wise and employee-wise monthly payroll summary from a Finalised Attendance workbook."""
    if not register_path or not os.path.exists(register_path):
        raise FileNotFoundError(f"Attendance file not found: {register_path}")

    wb = openpyxl.load_workbook(register_path, data_only=True)
    try:
        sheets = _iter_attendance_sheets(wb)
        if not sheets:
            raise ValueError("No valid attendance sheets found in workbook.")

        # Detect (year, month) for effective loan deduction lookup
        yr_p, mo_p = dt_mod.date.today().year, dt_mod.date.today().month
        for ws_t, _, _ in sheets:
            title_txt = " ".join(_cell_text(ws_t, rr, 1) for rr in (1, 2)).strip()
            yr_found, mo_found = _parse_month_year_from_text(title_txt) if "_parse_month_year_from_text" in globals() else (0, 0)
            if not (yr_found and mo_found):
                m_ym = re.search(
                    r"\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s*[-/]?\s*(20\d{2})\b",
                    title_txt,
                    re.I,
                )
                if m_ym:
                    mon_k = m_ym.group(1)[:3].lower()
                    mon_list = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
                    if mon_k in mon_list:
                        mo_found = mon_list.index(mon_k) + 1
                        yr_found = int(m_ym.group(2))
            if yr_found and mo_found:
                yr_p, mo_p = yr_found, mo_found
                break

        try:
            loan_ded_map = get_employee_loan_deductions_for_month(yr_p, mo_p, db_file=db_file)
        except Exception:
            loan_ded_map = {}
        try:
            spp_map = get_final_spp_entries(yr_p, mo_p, db_file=db_file)
        except Exception:
            spp_map = {}

        emp_rows: list[dict[str, object]] = []
        comp_totals: dict[str, dict[str, float]] = {}
        codes = ("P", "LM", "EG", "HD", "A", "WO", "PH", "L", "WFH", "CO", "COHD", "PW", "HW", "P-NT")

        for ws, _, col_sum in sheets:
            fdc = _first_day_col(ws)
            last_day_c = col_sum - 1
            hdr_map = {
                _cell_text(ws, 4, c).strip().lower(): c
                for c in range(1, ws.max_column + 1)
            }
            c_out = hdr_map.get("outstation days")
            c_ext = hdr_map.get("extra days")

            for r in range(6, ws.max_row + 1):
                eid = _cell_text(ws, r, 2).strip()
                if not eid:
                    continue
                comp = _cell_text(ws, r, 6).strip() or ws.title
                name = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
                dept = _cell_text(ws, r, 3).strip()
                emp_type = _cell_text(ws, r, 7).strip()
                scheme = _cell_text(ws, r, 9).strip() if fdc >= 10 else ""

                counts = {k: 0 for k in codes}
                for c in range(fdc, last_day_c + 1):
                    st = _cell_text(ws, r, c).strip().upper()
                    if st in counts:
                        counts[st] += 1

                try:
                    out_d = float(ws.cell(row=r, column=c_out).value or 0) if c_out else 0.0
                except (TypeError, ValueError):
                    out_d = 0.0
                try:
                    ext_d = float(ws.cell(row=r, column=c_ext).value or 0) if c_ext else 0.0
                except (TypeError, ValueError):
                    ext_d = 0.0

                payable = (
                    counts["P"] + counts["LM"] + counts["EG"] + counts["WO"] + counts["PH"]
                    + counts["L"] + counts["WFH"] + counts["CO"] + counts["PW"] + counts["P-NT"]
                    + 0.5 * (counts["HD"] + counts["COHD"] + counts["HW"])
                    + ext_d
                )
                eid_u = eid.upper()
                loan_ded = round(float(loan_ded_map.get(eid_u) or loan_ded_map.get(eid_u.lstrip("0") or "0") or 0.0), 2)
                spp_txt = spp_map.get(eid_u) or spp_map.get(eid_u.lstrip("0") or "0") or ""
                row_d = {
                    "emp_id": eid, "name": name, "dept": dept, "company": comp,
                    "type": emp_type, "scheme": scheme, **counts,
                    "outstation_days": out_d, "extra_days": ext_d, "payable_days": round(payable, 2),
                    "spp_entry": spp_txt,
                    "loan_deduction": loan_ded,
                }
                emp_rows.append(row_d)

                ct = comp_totals.setdefault(comp, {**{k: 0.0 for k in codes}, "employees": 0.0, "outstation_days": 0.0, "extra_days": 0.0, "payable_days": 0.0, "loan_deduction": 0.0})
                ct["employees"] += 1
                for k in codes:
                    ct[k] += counts[k]
                ct["outstation_days"] += out_d
                ct["extra_days"] += ext_d
                ct["payable_days"] += payable
                ct["loan_deduction"] = round(ct["loan_deduction"] + loan_ded, 2)
    finally:
        wb.close()

    if out_path:
        out_wb = openpyxl.Workbook()
        ws_c = out_wb.active
        ws_c.title = "Company_Summary"
        thin = Side(style="thin", color="CBD5E1")
        bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
        hdr_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
        hdr_font = Font(color="FFFFFF", bold=True)
        center = Alignment(horizontal="center", vertical="center")

        c_headers = ["Company", "Employees", "P", "LM", "EG", "HD", "A", "WO", "PH", "L", "WFH", "CO", "COHD", "PW", "HW", "P-NT", "Outstation Days", "Extra Days", "Payable Days", "Loan Deduction"]
        ws_c.append(c_headers)
        for ci in range(1, len(c_headers) + 1):
            cel = ws_c.cell(row=1, column=ci)
            cel.fill = hdr_fill
            cel.font = hdr_font
            cel.alignment = center
            cel.border = bdr

        for comp, ct in sorted(comp_totals.items()):
            vals = [comp, int(ct["employees"]), *(int(ct[k]) for k in codes), round(ct["outstation_days"], 2), round(ct["extra_days"], 2), round(ct["payable_days"], 2), round(ct["loan_deduction"], 2)]
            ws_c.append(vals)
            for ci in range(1, len(c_headers) + 1):
                cel = ws_c.cell(row=ws_c.max_row, column=ci)
                cel.border = bdr
                if ci >= 2:
                    cel.alignment = center

        ws_e = out_wb.create_sheet("Employee_Payroll_Summary")
        e_headers = ["Emp ID", "Name", "Department", "Company", "Type", "Scheme", *codes, "Outstation Days", "Extra Days", "Payable Days", "Final SPP Entry", "Loan Deduction"]
        ws_e.append(e_headers)
        for ci in range(1, len(e_headers) + 1):
            cel = ws_e.cell(row=1, column=ci)
            cel.fill = hdr_fill
            cel.font = hdr_font
            cel.alignment = center
            cel.border = bdr
        spp_col_e = len(e_headers) - 1
        for er in emp_rows:
            vals = [er["emp_id"], er["name"], er["dept"], er["company"], er["type"], er["scheme"], *(er[k] for k in codes), er["outstation_days"], er["extra_days"], er["payable_days"], er.get("spp_entry", ""), er["loan_deduction"]]
            ws_e.append(vals)
            for ci in range(1, len(e_headers) + 1):
                cel = ws_e.cell(row=ws_e.max_row, column=ci)
                cel.border = bdr
                if ci in (1, spp_col_e):
                    cel.number_format = "@"
                if ci >= 7:
                    cel.alignment = center

        for ws_x in (ws_c, ws_e):
            ws_x.freeze_panes = "A2"
            for ci in range(1, ws_x.max_column + 1):
                ws_x.column_dimensions[get_column_letter(ci)].width = 16 if ci <= 4 or ci == ws_x.max_column else 11
        out_wb.save(out_path)

    return {
        "employees": len(emp_rows),
        "companies": comp_totals,
        "rows": emp_rows,
        "out_path": out_path or "",
        "loan_month": f"{yr_p:04d}-{mo_p:02d}",
    }


def _assert_month_unlocked(year: int, month: int, db_file: Path | None = None) -> None:
    """Raise ValueError if (year, month) is locked for payroll."""
    try:
        lk = is_month_locked(year, month, db_file=db_file)
    except Exception:
        if db_file is not None:
            raise
        return
    if lk:
        raise ValueError(
            f"Month {month:02d}/{year} is LOCKED for payroll (by {lk.get('locked_by', 'HR')} at {lk.get('locked_at', '')}). "
            "Unlock it first if you need to make changes."
        )


def export_employee_statement(
    register_path: str,
    emp_id_or_name: str,
    out_path: str,
    policy: PolicyConfig | None = None,
    db_file: Path | None = None,
) -> Path:
    """Export a clean 1-page Excel Attendance & Comp-OFF Statement for one employee."""
    p = Path(register_path)
    if not p.exists():
        raise ValueError("Finalised register file not found.")
    q = (emp_id_or_name or "").strip().lower()
    qn = norm_id(q)
    wb = openpyxl.load_workbook(register_path, data_only=True)
    sheets = _iter_attendance_sheets(wb)
    if not sheets:
        sheets = [_get_attendance_sheet(wb)]

    found = None
    for ws, _, col_sum in sheets:
        fdc = _first_day_col(ws)
        mo, yr = _sheet_month_year(ws)
        days_in_mo = calendar.monthrange(yr, mo)[1]
        for r in range(4, ws.max_row + 1):
            eid = _cell_text(ws, r, 2).strip()
            nm = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
            if not eid and not nm:
                continue
            if (qn and norm_id(eid) == qn) or (q and q in nm.lower()):
                found = (ws, r, fdc, col_sum, mo, yr, days_in_mo, eid, nm)
                break
        if found:
            break
    if not found:
        raise ValueError(f"Employee '{emp_id_or_name}' not found in {p.name}.")

    ws, r, fdc, col_sum, mo, yr, days_in_mo, eid, nm = found
    dept = _cell_text(ws, r, 3).strip()
    comp = _cell_text(ws, r, 6).strip()
    typ = _cell_text(ws, r, 7).strip()
    scheme = _cell_text(ws, r, 8).strip()

    out_wb = openpyxl.Workbook()
    sws = out_wb.active
    sws.title = "Employee_Statement"
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    sec_fill = PatternFill("solid", fgColor="E2E8F0")
    bold_f = Font(bold=True, size=10)
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    sws.merge_cells("A1:D1")
    sws["A1"] = f"Attendance & Comp-OFF Statement — {dt_mod.date(yr, mo, 1).strftime('%B %Y')}"
    sws["A1"].fill = hdr_fill
    sws["A1"].font = hdr_font
    sws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sws.row_dimensions[1].height = 26

    info_rows = [
        ("Employee ID", eid, "Name", nm),
        ("Department", dept, "Company", comp),
        ("Type", typ, "Scheme", scheme or "-"),
    ]
    for idx_i, (k1, v1, k2, v2) in enumerate(info_rows, start=2):
        sws.cell(row=idx_i, column=1, value=k1).font = bold_f
        sws.cell(row=idx_i, column=2, value=v1)
        sws.cell(row=idx_i, column=3, value=k2).font = bold_f
        sws.cell(row=idx_i, column=4, value=v2)
        for c_i in range(1, 5):
            sws.cell(row=idx_i, column=c_i).border = bdr

    row_ptr = 6
    for ci, ttl in enumerate(["Date", "Day", "Status", "Comment / Remarks"], start=1):
        c = sws.cell(row=row_ptr, column=ci, value=ttl)
        c.fill = sec_fill
        c.font = bold_f
        c.border = bdr
    row_ptr += 1

    counts: dict[str, int] = {}
    for d in range(1, days_in_mo + 1):
        c_idx = fdc + d - 1
        if c_idx >= col_sum:
            break
        cel = ws.cell(row=r, column=c_idx)
        st = _cell_text(ws, r, c_idx).strip().upper()
        cmt = cel.comment.text.strip() if cel.comment and cel.comment.text else ""
        if st:
            counts[st] = counts.get(st, 0) + 1
        dt_obj = dt_mod.date(yr, mo, d)
        vals = [dt_obj.isoformat(), dt_obj.strftime("%a"), st or "-", cmt]
        for ci, val in enumerate(vals, start=1):
            c = sws.cell(row=row_ptr, column=ci, value=val)
            c.border = bdr
            if ci in (1, 2, 3):
                c.alignment = Alignment(horizontal="center")
        row_ptr += 1

    row_ptr += 1
    sws.cell(row=row_ptr, column=1, value="Monthly Summary").font = bold_f
    row_ptr += 1
    summary_text = ", ".join(f"{k}: {v}" for k, v in sorted(counts.items()))
    sws.cell(row=row_ptr, column=1, value="Status Counts").font = bold_f
    sws.merge_cells(start_row=row_ptr, start_column=2, end_row=row_ptr, end_column=4)
    sws.cell(row=row_ptr, column=2, value=summary_text or "-")
    row_ptr += 2

    nid = norm_id(eid)
    co_rows = list_comp_offs(status_filter="All", emp_id=nid, db_file=db_file)
    sws.cell(row=row_ptr, column=1, value="Comp-OFF Register (DB)").font = bold_f
    row_ptr += 1
    for ci, ttl in enumerate(["Earn Date", "Expiry Date", "Earned / Used / Avail", "Status"], start=1):
        c = sws.cell(row=row_ptr, column=ci, value=ttl)
        c.fill = sec_fill
        c.font = bold_f
        c.border = bdr
    row_ptr += 1
    for g in co_rows:
        vals = [
            g["earn_date"],
            g["expiry_date"],
            f"{float(g['earn_qty']):g} / {float(g['used_qty']):g} / {float(g['available_qty']):g}",
            g["status"],
        ]
        for ci, val in enumerate(vals, start=1):
            c = sws.cell(row=row_ptr, column=ci, value=val)
            c.border = bdr
            c.alignment = Alignment(horizontal="center")
        row_ptr += 1

    for ci, w in enumerate([16, 14, 24, 52], start=1):
        sws.column_dimensions[get_column_letter(ci)].width = w
    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(out_p)
    return out_p


def fetch_efsr_from_portal(
    base_url: str,
    auth_token: str,
    dest_dir: str,
    month: int,
    year: int,
    client_id: int = 0,
) -> dict[str, object]:
    """Attempt to download EFSR Excel exports from the EFSR portal into dest_dir."""
    base = (base_url or "https://efsr.iam-kiam.com").strip().rstrip("/")
    tok = (auth_token or "").strip()
    out_dir = Path(dest_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    headers = {"User-Agent": f"AttendanceGen/{APP_VERSION}"}
    if tok:
        if "=" in tok and not tok.lower().startswith("bearer "):
            headers["Cookie"] = tok
        else:
            headers["Authorization"] = tok if tok.lower().startswith("bearer ") else f"Bearer {tok}"

    endpoints = {
        "attendance": f"{base}/api/attendance/export?clientId={client_id}&month={month}&year={year}",
        "checkin": f"{base}/api/checkin-checkout/export?clientId={client_id}&month={month}&year={year}",
        "tasks": f"{base}/api/tasks-worked/export?clientId={client_id}&month={month}&year={year}",
        "leave": f"{base}/api/leave-approval/export?clientId={client_id}&month={month}&year={year}",
        "distance": f"{base}/api/distance-travelled/export?clientId={client_id}&month={month}&year={year}",
    }
    filenames = {
        "attendance": f"Attendance Report-{dt_mod.date(year, month, 1).strftime('%b %Y')}.xlsx",
        "checkin": "User-wise Check-in Check-out Transactions.xlsx",
        "tasks": "User-wise Tasks Worked on.xlsx",
        "leave": "HR - Leave Approval.xlsx",
        "distance": "HR - Distance Travelled by Employees.xlsx",
    }
    downloaded: dict[str, str] = {}
    errors: list[str] = []
    for key, url in endpoints.items():
        req = urllib.request.Request(url, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = resp.read()
                ctype = (resp.headers.get("Content-Type") or "").lower()
                if data[:2] == b"PK" or "spreadsheet" in ctype or "excel" in ctype or "octet-stream" in ctype:
                    fp = out_dir / filenames[key]
                    fp.write_bytes(data)
                    downloaded[key] = str(fp)
                else:
                    errors.append(f"{key}: Portal returned non-Excel response ({ctype or 'html/json'}).")
        except urllib.error.HTTPError as exc:
            errors.append(f"{key}: HTTP {exc.code}")
        except Exception as exc:
            errors.append(f"{key}: {exc}")

    return {"downloaded": downloaded, "errors": errors, "dest_dir": str(out_dir)}


def export_admin_audit_logs_excel(
    out_path: str,
    action_filter: str = "ALL",
    limit: int = 5000,
    db_file: Path | None = None,
) -> Path:
    """Export Admin Audit Logs (date/time, user, action, record type, target, details) to .xlsx."""
    rows = list_admin_audit_logs(action_filter=action_filter, limit=limit, db_file=db_file)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Admin_Audit_Log"

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    alt_fill = PatternFill("solid", fgColor="F8FAFC")
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Log ID", "Date & Time", "Admin User", "Role", "Action", "Record Type", "Target Record", "Change Details"]
    ws.append(headers)
    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=ci)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4, 5) else "left", vertical="center")
        c.border = bdr
    ws.row_dimensions[1].height = 24

    for idx_r, r in enumerate(rows, start=2):
        vals = [
            int(r["id"]),
            str(r["logged_at"]),
            str(r["actor_username"]),
            str(r["actor_role"]),
            str(r["action"]),
            str(r["entity_type"]),
            str(r["target_record"]),
            str(r["details"]),
        ]
        ws.append(vals)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=idx_r, column=ci)
            c.border = bdr
            if idx_r % 2 == 1:
                c.fill = alt_fill
            if ci in (1, 2, 4, 5):
                c.alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{max(1, ws.max_row)}"
    for ci, w in enumerate([10, 20, 16, 12, 16, 18, 26, 54], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_p)
    return out_p


def read_register_records_for_review(
    register_path: str,
    day_from: int = 1,
    day_to: int = 31,
    target_emp_ids: set[str] | list[str] | None = None,
) -> dict[str, object]:
    """Read daily attendance records from a generated/updated register for in-app review & editing."""
    p = Path(register_path)
    if not p.exists():
        raise ValueError(f"Register file not found: {register_path}")
    wb = openpyxl.load_workbook(register_path, data_only=True)
    sheets = _iter_attendance_sheets(wb)
    if not sheets:
        sheets = [_get_attendance_sheet(wb)]
    target_set = {norm_id(str(x)) for x in target_emp_ids if str(x).strip()} if target_emp_ids else None

    rows: list[dict[str, object]] = []
    sheet_names: list[str] = []
    mo_out, yr_out = 0, 0
    for ws, _, col_sum in sheets:
        fdc = _first_day_col(ws)
        mo, yr = _sheet_month_year(ws)
        if not mo_out:
            mo_out, yr_out = mo, yr
        sheet_names.append(ws.title)
        days_in_mo = calendar.monthrange(yr, mo)[1]
        d_lo = max(1, int(day_from))
        d_hi = min(days_in_mo, int(day_to), max(1, col_sum - fdc))
        for r in range(6, ws.max_row + 1):
            eid = _cell_text(ws, r, 2).strip()
            nm = _cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip()
            if not eid and not nm:
                continue
            if target_set is not None and norm_id(eid) not in target_set:
                continue
            comp = _cell_text(ws, r, 6).strip() or ws.title
            for d in range(d_lo, d_hi + 1):
                c_idx = fdc + d - 1
                cel = ws.cell(row=r, column=c_idx)
                st = _cell_text(ws, r, c_idx).strip().upper()
                if not st:
                    continue
                cmt = cel.comment.text.strip() if cel.comment and cel.comment.text else ""
                rows.append({
                    "sheet": ws.title,
                    "row": r,
                    "emp_id": eid,
                    "name": nm,
                    "company": comp,
                    "year": yr,
                    "month": mo,
                    "day": d,
                    "date": dt_mod.date(yr, mo, d).isoformat(),
                    "status": st,
                    "comment": cmt,
                })
    wb.close()
    return {"month": mo_out, "year": yr_out, "sheets": sheet_names, "rows": rows}


def upload_final_attendance_to_db(
    sheet_path: str,
    year: int | None = None,
    month: int | None = None,
    uploaded_by: str = "",
    note: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Upload a final Excel register into DB (before month lock) so DB uses it as final attendance."""
    p = Path(sheet_path)
    if not p.exists() or p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Final attendance file must be an existing .xlsx or .xlsm workbook.")
    wb = openpyxl.load_workbook(sheet_path, data_only=True)
    try:
        ws, _, _ = _get_attendance_sheet(wb)
        det_mo, det_yr = _sheet_month_year(ws)
    finally:
        wb.close()
    mo = int(month or det_mo)
    yr = int(year or det_yr)
    _assert_month_unlocked(yr, mo, db_file=db_file)
    imp_res = import_register_to_db(sheet_path, db_file=db_file)
    # Extract optional "Final SPP Entry" text column verbatim (data_only=False keeps literal text like "-1+0.5")
    spp_found: dict[str, str] = {}
    wb_spp = openpyxl.load_workbook(sheet_path, data_only=False)
    try:
        for ws_s in wb_spp.worksheets:
            if ws_s.title.strip().lower() in ("summary", "change log", "changes", "master", "employee_list"):
                continue
            hdr_r, c_eid, c_spp = None, None, None
            for rr in range(1, min(10, ws_s.max_row + 1)):
                row_vals = {
                    str(ws_s.cell(rr, cc).value or "").strip().lower(): cc
                    for cc in range(1, ws_s.max_column + 1)
                }
                if "emp id" in row_vals and ("final spp entry" in row_vals or "final spp" in row_vals or "spp entry" in row_vals):
                    hdr_r = rr
                    c_eid = row_vals["emp id"]
                    c_spp = row_vals.get("final spp entry") or row_vals.get("final spp") or row_vals.get("spp entry")
                    break
            if hdr_r and c_eid and c_spp:
                for rr in range(hdr_r + 1, ws_s.max_row + 1):
                    eid_v = str(ws_s.cell(rr, c_eid).value or "").strip()
                    if not eid_v:
                        continue
                    raw_spp = ws_s.cell(rr, c_spp).value
                    if raw_spp is None:
                        continue
                    txt_spp = str(raw_spp).strip()
                    if txt_spp.startswith("'"):
                        txt_spp = txt_spp[1:]
                    if txt_spp.startswith("="):
                        txt_spp = txt_spp[1:]
                    if txt_spp:
                        spp_found[eid_v] = txt_spp
    finally:
        wb_spp.close()
    spp_cnt = upsert_final_spp_entries(spp_found, yr, mo, updated_by=uploaded_by, db_file=db_file) if spp_found else 0

    snap = save_final_attendance_snapshot(yr, mo, p, uploaded_by=uploaded_by, note=note, db_file=db_file)
    return {
        "year": yr,
        "month": mo,
        "records": imp_res.get("records", 0),
        "employees": imp_res.get("employees", 0),
        "day_from": imp_res.get("day_from", 0),
        "day_to": imp_res.get("day_to", 0),
        "comments": imp_res.get("comments", 0),
        "spp_entries": spp_cnt,
        "file_name": snap["file_name"],
        "uploaded_at": snap["uploaded_at"],
    }


def export_final_attendance_from_db(
    year: int,
    month: int,
    out_path: str,
    company: str = "ALL",
    policy: PolicyConfig | None = None,
    prefer_snapshot: bool = True,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Download Final Attendance (.xlsx) from uploaded DB snapshot or generated directly from DB records."""
    comp_f = (company or "ALL").strip().upper()
    out_p = Path(out_path)
    if prefer_snapshot and comp_f == "ALL":
        meta = get_final_attendance_snapshot_meta(year, month, db_file=db_file)
        if meta is not None:
            snap_ts = str(meta.get("uploaded_at") or "")
            conn_chk = get_connection(db_file)
            try:
                max_row = conn_chk.execute(
                    "SELECT MAX(updated_at) FROM attendance_records WHERE year = ? AND month = ?",
                    (int(year), int(month)),
                ).fetchone()
                max_db_ts = str((max_row[0] if max_row else "") or "")
            finally:
                conn_chk.close()
            if not max_db_ts or max_db_ts <= snap_ts:
                extract_final_attendance_snapshot(year, month, out_p, db_file=db_file)
                return {"source": "uploaded_snapshot", "out_path": str(out_p), "employees": 0}

    conn = get_connection(db_file)
    try:
        if comp_f != "ALL":
            rows = conn.execute(
                """
                SELECT emp_id, raw_emp_id, emp_name, dept, company, region, scheme, day, status, comment
                  FROM attendance_records
                 WHERE year = ? AND month = ? AND UPPER(company) = ?
                 ORDER BY UPPER(company), UPPER(emp_name), day
                """,
                (int(year), int(month), comp_f),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT emp_id, raw_emp_id, emp_name, dept, company, region, scheme, day, status, comment
                  FROM attendance_records
                 WHERE year = ? AND month = ?
                 ORDER BY UPPER(company), UPPER(emp_name), day
                """,
                (int(year), int(month)),
            ).fetchall()
    finally:
        conn.close()

    if not rows:
        raise ValueError(f"No attendance records found in database for {month:02d}/{year}.")

    days_in_mo = calendar.monthrange(int(year), int(month))[1]
    by_comp: dict[str, dict[str, dict[str, object]]] = {}
    for eid, raw_id, nm, dept, comp, reg, scheme, d, st, cmt in rows:
        c_key = (comp or "OTHER").strip().upper()
        emp_map = by_comp.setdefault(c_key, {})
        erec = emp_map.setdefault(
            str(eid),
            {
                "raw_id": str(raw_id or eid),
                "name": str(nm),
                "dept": str(dept),
                "company": c_key,
                "region": str(reg),
                "scheme": str(scheme),
                "days": {},
            },
        )
        erec["days"][int(d)] = (str(st or ""), str(cmt or ""))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fills = get_status_fills(policy)
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    mo_lbl = dt_mod.date(int(year), int(month), 1).strftime("%B %Y")

    try:
        loan_ded_map = get_employee_loan_deductions_for_month(int(year), int(month), db_file=db_file)
    except Exception:
        loan_ded_map = {}
    try:
        spp_map = get_final_spp_entries(int(year), int(month), db_file=db_file)
    except Exception:
        spp_map = {}

    total_emps = 0
    for c_name in sorted(by_comp.keys()):
        ws = wb.create_sheet(c_name)
        ws["A1"] = f"{c_name} — Final Attendance — {mo_lbl}"
        ws["A1"].font = Font(bold=True, size=12)
        headers = ["Sr", "Emp ID", "Department", "Name", "ESSL Name", "Company", "Type", "Scheme", "Region"]
        headers.extend(str(d) for d in range(1, days_in_mo + 1))
        headers.extend(["Payable Days", "Final SPP Entry", "Loan Deduction"])
        for ci, h in enumerate(headers, start=1):
            cel = ws.cell(row=5, column=ci, value=h)
            cel.fill = hdr_fill
            cel.font = hdr_font
            cel.alignment = Alignment(horizontal="center")
            cel.border = bdr
        r_idx = 6
        for sr_i, erec in enumerate(sorted(by_comp[c_name].values(), key=lambda x: str(x["name"]).upper()), start=1):
            total_emps += 1
            ws.cell(row=r_idx, column=1, value=sr_i).border = bdr
            ws.cell(row=r_idx, column=2, value=erec["raw_id"]).border = bdr
            ws.cell(row=r_idx, column=3, value=erec["dept"]).border = bdr
            ws.cell(row=r_idx, column=4, value=erec["name"]).border = bdr
            ws.cell(row=r_idx, column=5, value=erec["name"]).border = bdr
            ws.cell(row=r_idx, column=6, value=erec["company"]).border = bdr
            ws.cell(row=r_idx, column=7, value="").border = bdr
            ws.cell(row=r_idx, column=8, value=erec["scheme"]).border = bdr
            ws.cell(row=r_idx, column=9, value=erec["region"]).border = bdr
            pay = 0.0
            for d in range(1, days_in_mo + 1):
                st, cmt = erec["days"].get(d, ("", ""))
                cel = ws.cell(row=r_idx, column=9 + d, value=st)
                cel.border = bdr
                cel.alignment = Alignment(horizontal="center")
                if st in fills:
                    cel.fill = fills[st]
                if cmt:
                    cel.comment = Comment(cmt, "AttendanceGen")
                if st in ("P", "LM", "EG", "WFH", "CO", "WO", "PH", "PW", "HW", "L"):
                    pay += 1.0
                elif st in ("HD", "COHD", "QD"):
                    pay += 0.5
            p_cel = ws.cell(row=r_idx, column=10 + days_in_mo, value=round(pay, 2))
            p_cel.border = bdr
            p_cel.alignment = Alignment(horizontal="center")
            raw_u = str(erec["raw_id"] or "").strip().upper()
            spp_txt = spp_map.get(raw_u) or spp_map.get(raw_u.lstrip("0") or "0") or ""
            sp_cel = ws.cell(row=r_idx, column=11 + days_in_mo, value=spp_txt)
            sp_cel.number_format = "@"
            sp_cel.border = bdr
            sp_cel.alignment = Alignment(horizontal="center")
            l_ded = round(float(loan_ded_map.get(raw_u) or loan_ded_map.get(raw_u.lstrip("0") or "0") or 0.0), 2)
            ld_cel = ws.cell(row=r_idx, column=12 + days_in_mo, value=l_ded)
            ld_cel.border = bdr
            ld_cel.alignment = Alignment(horizontal="right")
            r_idx += 1
        ws.freeze_panes = "E6"
        for ci in range(1, 10):
            ws.column_dimensions[get_column_letter(ci)].width = 16 if ci in (3, 4, 5) else 10
        for d in range(1, days_in_mo + 1):
            ws.column_dimensions[get_column_letter(9 + d)].width = 6
        ws.column_dimensions[get_column_letter(10 + days_in_mo)].width = 13
        ws.column_dimensions[get_column_letter(11 + days_in_mo)].width = 16
        ws.column_dimensions[get_column_letter(12 + days_in_mo)].width = 15

    out_p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_p)
    return {"source": "db_generated", "out_path": str(out_p), "employees": total_emps}


def scan_form_j_unassigned(
    form_j_path: str,
    policy: PolicyConfig | None = None,
    db_file: Path | None = None,
) -> int:
    """Scan a Detailed Form J or Generated Attendance Register (Not_in_Master) for non-LEFT unassigned employees."""
    master_map = merged_master(policy)
    wb_src, tmp_dir = _open_workbook_with_xls_support(form_j_path, data_only=True)
    found: list[tuple[str, str, str, str, str, str, int, int]] = []
    seen: set[str] = set()
    try:
        # Check if this is a generated Attendance Register (e.g. has Not_in_Master or register headers)
        has_reg = any(
            ws.title.strip().lower() == "not_in_master"
            or _cell_text(ws, 4, 2).strip().lower() == "emp id"
            for ws in wb_src.worksheets
        )
        if has_reg:
            for ws in wb_src.worksheets:
                if ws.title.strip().lower() in ("summary", "change log", "changes", "master"):
                    continue
                hdr_r = None
                for rr in range(1, min(10, ws.max_row + 1)):
                    if _cell_text(ws, rr, 2).strip().lower() == "emp id":
                        hdr_r = rr
                        break
                if hdr_r is None:
                    continue
                yr, mo = 0, 0
                try:
                    mo, yr = _sheet_month_year(ws)
                except Exception:
                    pass
                for r in range(hdr_r + 1, ws.max_row + 1):
                    raw_id = _cell_text(ws, r, 2).strip()
                    if not raw_id or raw_id.lower() in ("emp id", "total"):
                        continue
                    nid = norm_id(raw_id)
                    if not nid or nid in seen or is_left_id(raw_id, policy):
                        continue
                    dept = _cell_text(ws, r, 3).strip()
                    name = (_cell_text(ws, r, 4).strip() or _cell_text(ws, r, 5).strip())
                    comp = _cell_text(ws, r, 6).strip().upper()
                    typ = _cell_text(ws, r, 7).strip() or "ESSL"
                    rec = master_map.get(nid)
                    if rec is None or ws.title.strip().lower() == "not_in_master" or comp in ("", "NONE"):
                        if rec is not None and (rec[5] or "").strip().upper() not in ("", "NONE"):
                            continue
                        seen.add(nid)
                        found.append((
                            nid, raw_id, name or (rec[0] if rec else raw_id),
                            dept if dept.lower() != "not in master" else "",
                            rec[4] if rec else typ,
                            f"Not in Master ({ws.title})", yr, mo,
                        ))
        else:
            mo, yr, _dc, _md, parsed_sheets = _iter_form_j_sheets(wb_src)
            for src, hdr_row, name_col, _sdc, _smd in parsed_sheets:
                for r in range(hdr_row + 1, src.max_row + 1):
                    t = _cell_text(src, r, name_col).strip()
                    if not t.lower().startswith("name:"):
                        continue
                    in_lbl = _cell_text(src, r + 1, name_col + 1).strip().lower()
                    out_lbl = _cell_text(src, r + 2, name_col + 1).strip().lower()
                    if in_lbl != "intime" or out_lbl != "outtime":
                        continue
                    code = extract_id(_cell_text(src, r + 1, name_col))
                    nid = norm_id(code)
                    if not nid or nid in seen or is_left_id(code, policy):
                        continue
                    seen.add(nid)
                    rec = master_map.get(nid)
                    if rec is None:
                        found.append((nid, code, t[5:].strip(), "", "ESSL", "Not in Master (Form J)", yr, mo))
                    elif (rec[5] or "").strip().upper() in ("", "NONE"):
                        found.append((
                            nid, code, rec[0] or t[5:].strip(), rec[1], rec[4],
                            "Unassigned Company (Form J)", yr, mo,
                        ))
    finally:
        wb_src.close()
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    if found:
        save_skipped_generation_employees(found, db_file=db_file)
    return len(found)


def export_company_mapping_excel(
    rows: list[tuple[str, str, str, str, str, str, str, str]],
    out_path: str,
    policy: PolicyConfig | None = None,
) -> int:
    """Export Company Mapping rows [(emp_id, name, dept, company, type, region, scheme, status), ...] to Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Employee_Company_Mapping"
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    headers = ["Emp ID", "Employee Name", "Department", "Company", "Type", "Region", "Scheme", "Master Status"]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, row in enumerate(rows, start=2):
        for ci, val in enumerate(row[:8], start=1):
            ws.cell(row=r_idx, column=ci, value=val)
    next_r = len(rows) + 2
    attach_employee_dropdown_sheet(
        wb, ws, name_col=2, emp_id_col=1, company_col=4,
        policy=policy, start_row=next_r, end_row=next_r + 199,
    )
    ws.freeze_panes = "A2"
    widths = (12, 28, 22, 14, 14, 14, 14, 24)
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_p)
    return len(rows)


def import_company_mapping_excel(
    sheet_path: str,
    policy: PolicyConfig,
    created_by: str = "",
    db_file: Path | None = None,
) -> dict[str, int]:
    """Import Employee Company Mapping (.xlsx/.xlsm) into Master & DB."""
    wb, tmp_dir = _open_workbook_with_xls_support(sheet_path, data_only=True)
    master_map = merged_master(policy)
    existing_comps = set(get_company_codes(db_file=db_file))
    by_comp: dict[str, list[str]] = {}
    updated_ids: list[str] = []
    skipped = 0
    try:
        ws = wb.active
        hdr_map: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            k = _cell_text(ws, 1, c).strip().lower()
            if k:
                hdr_map[k] = c
        c_id = hdr_map.get("emp id", 1)
        c_nm = hdr_map.get("employee name", 2)
        c_dp = hdr_map.get("department", 3)
        c_cp = hdr_map.get("company", 4)
        c_tp = hdr_map.get("type", 5)
        c_rg = hdr_map.get("region", 6)
        c_sc = hdr_map.get("scheme", 7)

        for r in range(2, ws.max_row + 1):
            raw_id = _cell_text(ws, r, c_id).strip()
            if not raw_id:
                continue
            nid = norm_id(raw_id)
            if not nid:
                continue
            comp = _cell_text(ws, r, c_cp).strip().upper()
            if not comp or comp in ("NONE", "ALL"):
                skipped += 1
                continue
            if comp not in existing_comps:
                create_company(comp, name=comp, created_by=created_by, db_file=db_file)
                existing_comps.add(comp)

            base = list(master_map.get(nid, ("", "", "", raw_id, "ESSL", comp, "", "", "No", "")))
            while len(base) < 10:
                base.append("")
            nm = _cell_text(ws, r, c_nm).strip() or base[0] or raw_id
            dp = _cell_text(ws, r, c_dp).strip() or base[1]
            tp = _cell_text(ws, r, c_tp).strip() or base[4] or "ESSL"
            rg = _cell_text(ws, r, c_rg).strip() or base[6]
            sc = _cell_text(ws, r, c_sc).strip() or base[9]
            base[0] = nm
            base[1] = dp
            base[2] = base[2] or nm
            base[3] = base[3] or raw_id
            base[4] = tp
            base[5] = comp
            base[6] = rg
            base[9] = sc
            policy.custom_master[nid] = tuple(base)
            updated_ids.append(nid)
            by_comp.setdefault(comp, []).append(nid)
    finally:
        wb.close()
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    if updated_ids:
        sync_master_to_db(policy, db_file=db_file)
        for comp, ids in by_comp.items():
            assign_company_in_master_db(ids, comp, db_file=db_file)
        remove_skipped_generation_employees(updated_ids, db_file=db_file)
        invalidate_master_cache()
    return {"updated": len(updated_ids), "skipped": skipped}


def _add_months_date(d: dt_mod.date, months: int) -> dt_mod.date:
    """Add calendar months like Excel EDATE(d, months)."""
    total_m = (d.year * 12 + (d.month - 1)) + months
    ny, nm = divmod(total_m, 12)
    nm += 1
    max_day = calendar.monthrange(ny, nm)[1]
    return dt_mod.date(ny, nm, min(d.day, max_day))


def fmt_dmy(val: object) -> str:
    """Format an ISO YYYY-MM-DD (or date/datetime) string as DD-MMM-YYYY (e.g. 17-Dec-2026)."""
    if val is None:
        return ""
    if isinstance(val, dt_mod.datetime):
        return val.strftime("%d-%b-%Y") if val.year > 1901 else ""
    if isinstance(val, dt_mod.date):
        return val.strftime("%d-%b-%Y") if val.year > 1901 else ""
    s = str(val).strip()
    if not s:
        return ""
    iso = _parse_excel_date_str(s)
    if not iso:
        return s
    try:
        return dt_mod.date.fromisoformat(iso).strftime("%d-%b-%Y")
    except ValueError:
        return s


def parse_dmy_to_iso(val: object) -> str:
    """Parse DD-MMM-YYYY (or YYYY-MM-DD / DD-MM-YYYY / DD/MM/YYYY) into ISO YYYY-MM-DD."""
    iso = _parse_excel_date_str(val)
    return iso if iso else str(val or "").strip()


def _parse_excel_date_str(val: object) -> str:
    """Parse Excel date/datetime/string into YYYY-MM-DD, or '' if blank/invalid."""
    if val is None:
        return ""
    if isinstance(val, dt_mod.datetime):
        if val.year <= 1901:
            return ""
        return val.date().isoformat()
    if isinstance(val, dt_mod.date):
        if val.year <= 1901:
            return ""
        return val.isoformat()
    s = str(val).strip()
    if not s or s.startswith("=") or s.startswith("#") or s.lower() in {"na", "n/a", "nil", "-"}:
        return ""
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%m/%d/%Y", "%Y/%m/%d", "%d-%b-%Y", "%d %b %Y"):
        try:
            dt_v = dt_mod.datetime.strptime(s[:10] if fmt == "%Y-%m-%d" and len(s) >= 10 and s[4] == "-" else s, fmt).date()
            if dt_v.year > 1901:
                return dt_v.isoformat()
        except ValueError:
            continue
    return ""


def _clean_hr_cell_str(val: object, strip_na: bool = False) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        s = str(int(val))
    else:
        s = str(val).strip()
    s = re.sub(r"[\r\n]+", " ", s).strip()
    if s.startswith("="):
        return ""
    if strip_na and s.upper() in {"#N/A", "#REF!", "#NAME?", "#VALUE!", "N/A", "NA"}:
        return ""
    return s


def _norm_hr_header(h: object) -> str:
    s = re.sub(r"\s+", " ", str(h or "")).strip().lower()
    return s


def _map_hr_header_to_field(norm_h: str) -> str:
    """Map any HR Master Excel column header variation to a canonical hr_master_details field."""
    if not norm_h:
        return ""
    if norm_h.startswith("sr. no") or norm_h.startswith("sr no"):
        return "sr_no"
    if norm_h == "company":
        return "excel_company"
    if norm_h == "action":
        return "action"
    if norm_h == "commitment":
        return "commitment"
    if "salary type" in norm_h:
        return "salary_type"
    if "gmc" in norm_h:
        return "gmc_gpa"
    if "scheme" in norm_h or norm_h == "other status":
        return "scheme_other_status"
    if "old emp id" in norm_h:
        return "old_emp_id"
    if "employee id" in norm_h or norm_h == "emp id":
        return "raw_emp_id"
    if "employee name" in norm_h or norm_h in ("mis name", "name"):
        return "emp_name_aadhar"
    if "father" in norm_h or "husband" in norm_h:
        return "father_husband_name"
    if norm_h == "gender":
        return "gender"
    if "date of birth" in norm_h or norm_h == "dob" or norm_h.startswith("dob "):
        return "dob"
    if norm_h == "marital status":
        return "marital_status"
    if "date of joining" in norm_h or norm_h == "doj" or norm_h.startswith("doj "):
        return "doj"
    if "date of exit" in norm_h or norm_h.startswith("exit date"):
        return "date_of_exit"
    if norm_h in ("location", "location (hr)", "base location"):
        return "location"
    if "region" in norm_h:
        return "region"
    if norm_h == "department":
        return "department"
    if norm_h == "designation":
        return "designation"
    if "reporting manager" in norm_h:
        return "reporting_manager"
    if norm_h in ("e-mail", "email", "e-mail (optional)"):
        return "email_official"
    if "permanent address" in norm_h:
        return "permanent_address"
    if "present address" in norm_h:
        return "present_address"
    if "address for communication" in norm_h:
        return "comm_address"
    if "aadhar no" in norm_h or ("aadhar" in norm_h and "address" not in norm_h and "name" not in norm_h):
        return "aadhar_no"
    if "pan no" in norm_h or norm_h == "pan":
        return "pan_no"
    if "blood group" in norm_h:
        return "blood_group"
    if "mobile" in norm_h and "personal" in norm_h:
        return "mobile_personal"
    if "mobile" in norm_h and "official" in norm_h:
        return "mobile_official"
    if "e-mail" in norm_h and "personal" in norm_h:
        return "email_personal"
    if "e-mail" in norm_h and "official" in norm_h:
        return "email_official"
    if "emergency contact name" in norm_h:
        return "emergency_contact_name"
    if "emergency contact relation" in norm_h:
        return "emergency_contact_relation"
    if "emergency contact number" in norm_h:
        return "emergency_contact_number"
    if "family details" in norm_h:
        return "family_details"
    if "pf applicable" in norm_h:
        return "pf_applicable"
    if "esic applicable" in norm_h:
        return "esic_applicable"
    if "uan" in norm_h:
        return "uan_no"
    if "esic no" in norm_h:
        return "esic_no"
    if "mlwf" in norm_h:
        return "mlwf_lin_no"
    if "highest qualification" in norm_h:
        return "highest_qualification"
    if "educational submitted" in norm_h:
        return "educational_docs"
    if "origional doc" in norm_h or "original doc" in norm_h:
        return "original_doc_submitted"
    if "3 months review" in norm_h:
        return "review_3m_date"
    if "6 months review" in norm_h:
        return "review_6m_date"
    if "confirmation date" in norm_h:
        return "confirmation_date"
    if "bank name" in norm_h:
        return "bank_name"
    if norm_h == "branch":
        return "branch"
    if norm_h == "account no." or norm_h == "account no":
        return "account_no"
    if norm_h == "ifsc code":
        return "ifsc_code"
    if "new bank" in norm_h:
        return "new_bank_ac"
    if "new ifsc" in norm_h:
        return "new_ifsc"
    if "permanent address" in norm_h:
        return "permanent_address"
    if "present address" in norm_h:
        return "present_address"
    if "address for communication" in norm_h:
        return "comm_address"
    if "file allocation" in norm_h:
        return "file_allocation"
    if "employee category" in norm_h:
        return "employee_category"
    if "internship end" in norm_h:
        return "internship_end_date"
    if "stipend" in norm_h:
        return "stipend_amount"
    if "form date" in norm_h:
        return "form_date"
    if "address as per aadhar" in norm_h or "aadhar address" in norm_h:
        return "aadhar_address"
    if "physical disability" in norm_h:
        return "physical_disability"
    if "education details" in norm_h:
        return "education_details"
    if "previous employment" in norm_h:
        return "previous_employment"
    if "training details" in norm_h:
        return "training_details"
    if "reference details" in norm_h:
        return "reference_details"
    if "submitted docs checklist" in norm_h:
        return "submitted_docs_checklist"
    return ""


def _validate_hr_record(rec: dict) -> list[str]:
    flags: list[str] = []
    aadhar = re.sub(r"\s+", "", str(rec.get("aadhar_no", "") or ""))
    if aadhar and not re.fullmatch(r"\d{12}", aadhar):
        flags.append("Invalid Aadhar (need 12 digits)")
    pan = re.sub(r"\s+", "", str(rec.get("pan_no", "") or "")).upper()
    if pan and not re.fullmatch(r"[A-Z]{5}\d{4}[A-Z]", pan):
        flags.append("Invalid PAN format")
    for ifsc_k, lbl in (("ifsc_code", "IFSC"), ("new_ifsc", "New IFSC")):
        iv = re.sub(r"\s+", "", str(rec.get(ifsc_k, "") or "")).upper()
        if iv and not re.fullmatch(r"[A-Z]{4}0[A-Z0-9]{6}", iv):
            flags.append(f"Invalid {lbl} ({iv})")
    if not str(rec.get("dob", "") or "").strip():
        flags.append("Missing DOB")
    return flags


def import_hr_master_workbook(
    excel_path: str,
    policy: PolicyConfig | None = None,
    updated_by: str = "",
    db_file: Path | None = None,
    only_fill_blanks: bool = False,
    update_fields: set[str] | None = None,
) -> dict[str, object]:
    """Import full multi-sheet HR Master workbook into hr_master_details while preserving existing DB columns."""
    backup_database_snapshot("pre_hr_import", db_file=db_file)
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    sheet_company_map = {
        "IAM": ("IAM", 0),
        "IAM LEFT": ("IAM", 1),
        "KIAM": ("KIAM", 0),
        "KIAM LEFT": ("KIAM", 1),
        "IESG": ("IESG", 0),
        "IESG LEFT": ("IESG", 1),
        "TAG ID": ("TAG ID", 0),
        "TAGID": ("TAG ID", 0),
        "TAGID LEFT": ("TAG ID", 1),
        "CMYKPY": ("CMYKPY", 0),
        "CMYKPY LEFT": ("CMYKPY", 1),
        "BULK_EMPLOYEES": ("", 0),
        "MASTER_EMPLOYEES": ("", 0),
        "LEFT_EMPLOYEES": ("", 1),
    }
    try:
        for _dc in (get_company_codes(db_file=db_file) or []):
            _dcu = _dc.strip().upper()
            if _dcu and _dcu != "NONE":
                sheet_company_map.setdefault(_dcu, (_dcu, 0))
                sheet_company_map.setdefault(f"{_dcu} LEFT", (_dcu, 1))
    except Exception:
        pass
    _skip_sheets = {"EMP COUNT", "INSTRUCTIONS", "SUMMARY", "_LOOKUPS", "EMPLOYEE_LIST"}

    records: list[dict] = []
    seen_aadhar: dict[str, str] = {}
    validation_issues = 0
    rehire_links = 0
    sheets_read: list[str] = []

    try:
        for sname in wb.sheetnames:
            su = sname.strip().upper()
            if su in _skip_sheets or su not in sheet_company_map:
                continue
            comp_default, is_left_flag = sheet_company_map[su]
            ws = wb[sname]
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                continue
            sheets_read.append(sname)

            col_map: dict[int, str] = {}
            cond3_col = -1
            cond6_col = -1
            for idx, hval in enumerate(header_row):
                nh = _norm_hr_header(hval)
                if nh == "conducted":
                    if cond3_col < 0:
                        cond3_col = idx
                    elif cond6_col < 0:
                        cond6_col = idx
                    continue
                mapped = _map_hr_header_to_field(nh)
                if mapped:
                    col_map[idx] = mapped

            seq = 0
            for row_vals in rows_iter:
                if not row_vals:
                    continue
                raw_id = ""
                emp_name = ""
                row_dict: dict[str, object] = {
                    "source_sheet": sname,
                    "is_left": is_left_flag,
                    "company": comp_default,
                }
                for idx, fld in col_map.items():
                    if idx >= len(row_vals):
                        continue
                    v = row_vals[idx]
                    if fld in ("dob", "doj", "date_of_exit", "review_3m_date", "review_6m_date", "confirmation_date", "form_date", "internship_end_date"):
                        row_dict[fld] = _parse_excel_date_str(v)
                    elif fld in ("account_no", "ifsc_code", "new_bank_ac", "new_ifsc", "aadhar_no", "pan_no", "uan_no", "esic_no"):
                        row_dict[fld] = _clean_hr_cell_str(v, strip_na=True)
                    elif fld == "sr_no":
                        continue
                    else:
                        row_dict[fld] = _clean_hr_cell_str(v, strip_na=False)
                if 0 <= cond3_col < len(row_vals):
                    row_dict["review_3m_conducted"] = _clean_hr_cell_str(row_vals[cond3_col], strip_na=True)
                if 0 <= cond6_col < len(row_vals):
                    row_dict["review_6m_conducted"] = _clean_hr_cell_str(row_vals[cond6_col], strip_na=True)

                raw_id = str(row_dict.get("raw_emp_id", "") or "").strip()
                emp_name = str(row_dict.get("emp_name_aadhar", "") or "").strip()
                if not raw_id and not emp_name:
                    continue
                if raw_id.isdigit() and emp_name.isdigit() and int(raw_id) < 100 and int(emp_name) < 100:
                    continue
                nid = norm_id(raw_id) or re.sub(r"\s+", "_", emp_name.upper())
                if not nid or nid.lower() in {"employee_id", "emp_id"}:
                    continue
                seq += 1
                row_dict["sr_no"] = seq
                row_dict["emp_id"] = nid
                row_dict["raw_emp_id"] = raw_id or nid

                ex_comp = str(row_dict.pop("excel_company", "") or "").strip().upper()
                if ex_comp:
                    row_dict["company"] = ex_comp
                act_v = str(row_dict.pop("action", "") or "").strip().upper()
                if act_v in ("LEFT", "EXIT"):
                    row_dict["is_left"] = 1
                if str(row_dict.get("company") or "").strip().upper() == "TAGID":
                    row_dict["company"] = "TAG ID"
                if row_dict.get("department"):
                    row_dict["department"] = normalize_department(str(row_dict["department"]))
                if row_dict.get("designation"):
                    row_dict["designation"] = normalize_designation(str(row_dict["designation"]))
                if row_dict.get("gender"):
                    g_s = str(row_dict["gender"]).strip().lower()
                    row_dict["gender"] = "Male" if g_s == "male" else ("Female" if g_s == "female" else str(row_dict["gender"]).strip())
                if row_dict.get("marital_status"):
                    m_s = str(row_dict["marital_status"]).strip().lower()
                    row_dict["marital_status"] = {"married": "Married", "unmarried": "Unmarried", "single": "Single", "divorced": "Divorced"}.get(m_s, str(row_dict["marital_status"]).strip())
                if row_dict.get("blood_group"):
                    bg_s = re.sub(r"\s+", "", str(row_dict["blood_group"]).strip()).upper()
                    if re.fullmatch(r"[A-Z]{5}\d{4}[A-Z]", bg_s):
                        if not row_dict.get("pan_no"):
                            row_dict["pan_no"] = bg_s
                        row_dict["blood_group"] = ""
                    else:
                        row_dict["blood_group"] = bg_s if bg_s != "DON'TKNOW" else "Don't Know"
                for app_k in ("pf_applicable", "esic_applicable"):
                    av = str(row_dict.get(app_k) or "").strip()
                    if av.lower() in ("yes", "no", "na"):
                        row_dict[app_k] = av.upper()
                if row_dict.get("reporting_manager"):
                    rm_s = re.sub(r"\s+", " ", str(row_dict["reporting_manager"])).strip()
                    _RM_CASE = {
                        "akshay kadhane": "Akshay Kadhane",
                        "arvind abhonkar": "Arvind Abhonkar",
                        "bala s": "Bala S",
                        "jitendra wagh": "Jitendra Wagh",
                        "kiran kadam": "Kiran Kadam",
                        "nathuram kavar": "Nathuram Kavar",
                        "satyam prakash": "Satyam Prakash",
                        "shekhar khatal": "Shekhar Khatal",
                    }
                    row_dict["reporting_manager"] = _RM_CASE.get(rm_s.lower(), rm_s)

                # Auto-calculate 3M, 6M, and Confirmation dates from DOJ if missing
                doj_s = str(row_dict.get("doj", "") or "").strip()
                if doj_s:
                    try:
                        doj_dt = dt_mod.date.fromisoformat(doj_s)
                        if not row_dict.get("review_3m_date"):
                            row_dict["review_3m_date"] = _add_months_date(doj_dt, 3).isoformat()
                        if not row_dict.get("review_6m_date"):
                            row_dict["review_6m_date"] = _add_months_date(doj_dt, 6).isoformat()
                        if not row_dict.get("confirmation_date"):
                            row_dict["confirmation_date"] = (_add_months_date(doj_dt, 6) - dt_mod.timedelta(days=1)).isoformat()
                    except ValueError:
                        pass

                # Detect Old Emp Id / Transfer note in commitment/status/name
                old_id_hit = ""
                for chk_fld in ("commitment", "scheme_other_status", "emp_name_aadhar"):
                    m_old = re.search(r"(?:old\s*emp\s*id[-:\s]*|transfer[-:\s]*)(\d+)", str(row_dict.get(chk_fld, "") or ""), re.I)
                    if m_old:
                        old_id_hit = m_old.group(1)
                        break

                flags = _validate_hr_record(row_dict)
                aadhar_clean = re.sub(r"\D+", "", str(row_dict.get("aadhar_no", "") or ""))
                if len(aadhar_clean) == 12:
                    if aadhar_clean in seen_aadhar and seen_aadhar[aadhar_clean] != nid:
                        prev_id = seen_aadhar[aadhar_clean]
                        if not old_id_hit:
                            old_id_hit = prev_id
                        flags.append(f"Duplicate Aadhar (prev ID: {prev_id})")
                        rehire_links += 1
                    else:
                        seen_aadhar[aadhar_clean] = nid
                row_dict["old_emp_id"] = old_id_hit
                row_dict["validation_flags"] = "; ".join(flags)
                if flags:
                    validation_issues += 1
                records.append(row_dict)
    finally:
        wb.close()

    # Preserve overlapping columns in master_employees / policy.custom_master
    if policy is not None and records:
        master_map = merged_master(policy)
        added_to_master = 0
        for rec in records:
            nid = str(rec["emp_id"])
            comp = str(rec.get("company") or "IAM").upper()
            dept = str(rec.get("department") or "")
            reg = str(rec.get("region") or "")
            sch = str(rec.get("scheme_other_status") or "")
            loc = str(rec.get("location") or "")  # Preserved untouched!
            email = str(rec.get("email_official") or rec.get("email_personal") or "")
            nm = str(rec.get("emp_name_aadhar") or nid)
            if nid not in master_map:
                policy.custom_master[nid] = (
                    nm, dept, nm, str(rec.get("raw_emp_id") or nid), "ESSL", comp, reg, loc, "No", sch,
                )
                added_to_master += 1
            if email and nid not in policy.emp_emails:
                policy.emp_emails[nid] = email
            if rec.get("is_left") and nid not in policy.custom_left_ids:
                policy.custom_left_ids[nid] = nm
        if added_to_master:
            invalidate_master_cache()
        sync_master_to_db(policy, db_file=db_file)

    # Merge safely against existing hr_master_details so existing records are never overwritten unintentionally
    if records and (only_fill_blanks or update_fields is not None):
        existing_hr = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True, db_file=db_file)}
        merged_records: list[dict] = []
        skip_merge_keys = {"emp_id", "raw_emp_id", "updated_at", "updated_by"}
        for rec in records:
            old = existing_hr.get(str(rec.get("emp_id", "")))
            if not old:
                merged_records.append(rec)
                continue
            new_rec = dict(old)
            for k, v in rec.items():
                if k in skip_merge_keys:
                    continue
                if only_fill_blanks:
                    if not str(old.get(k, "") or "").strip() and str(v or "").strip():
                        new_rec[k] = v
                elif update_fields is not None:
                    if k in update_fields:
                        new_rec[k] = v
            merged_records.append(new_rec)
        records = merged_records

    db_res = upsert_hr_master_details(records, updated_by=updated_by, db_file=db_file)
    return {
        "sheets": sheets_read,
        "total_rows": len(records),
        "inserted": db_res["inserted"],
        "updated": db_res["updated"],
        "validation_issues": validation_issues,
        "rehire_links": rehire_links,
    }


_HR_EXPORT_HEADERS = [
    "Sr. No.", "Commitment", "Salary Type", "GMC GPA Applicability", "Scheme/\nOther Status",
    "Employee ID", "Employee Name As per Aadhar", "Father's Name/Husband Name", "Gender",
    "Date Of Birth", "Age", "Marital Status", "Date Of Joining", "Date Of Exit", "Location",
    "Region As per Reporting Manager", "Department", "Designation", "Reporting Manager",
    "Aadhar No(12 Digits)", "PAN No(10 Digits)", "Blood Group", "Mobile No.\n(Personal)",
    "Mobile No.\n(Official)", "E-Mail(Personal)", "E-Mail(Official)", "Emergency Contact Name",
    "Emergency Contact Relation", "Emergency Contact Number",
    "Family Details \n(Name|Mobile|DOB|Relation|Aadhar|PAN|Occupation)", "PF Applicable", "ESIC Applicable",
    "UAN No", "ESIC No", "MLWF LIN No", "Highest Qualification", "Educational Submitted Documents",
    "Origional doc submitted and (Return Date)", "3 Months Review", "Conducted",
    "6 Months Review", "Conducted", "Confirmation Date", "Bank Name", "Branch",
    "Account No.", "IFSC Code", "New bank A/C no. (Mar 26)", "New IFSC (Mar.26)",
    "Permanent Address As per Aadhar(Pin Code Mandatory)", "Present Address\n(Pin Code Mandatory)",
    "Address for Communication\n(Pin Code Mandatory)", "File Allocation", "Age in Organisation",
    "Employee Category", "Internship End Date", "Stipend Amount", "Form Date",
    "Address as per Aadhar", "Physical Disability", "Education Details",
    "Previous Employment", "Training Details", "Reference Details", "Submitted Docs Checklist",
]


def export_hr_master_workbook(
    out_path: str,
    db_file: Path | None = None,
    status_filter: str = "ALL",
) -> dict[str, object]:
    """Export full 54-column multi-sheet HR Master workbook with dynamic Excel formulas and EMP Count."""
    st_f = (status_filter or "ALL").strip().upper()
    rows = list_hr_master_details(include_left=(st_f != "ACTIVE"), db_file=db_file)
    if st_f == "LEFT":
        rows = [r for r in rows if r.get("is_left")]
    if not rows:
        raise ValueError("No HR Master records found for the selected filter.")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    grouped: dict[str, list[dict]] = {}
    for r in rows:
        sname = str(r.get("source_sheet") or "").strip()
        if not sname:
            comp = str(r.get("company") or "IAM").strip().upper()
            sname = f"{comp} Left" if r.get("is_left") else comp
        grouped.setdefault(sname, []).append(r)

    def _dt_or_blank(s: str):
        s = (s or "").strip()
        if not s:
            return ""
        try:
            return dt_mod.date.fromisoformat(s)
        except ValueError:
            return s

    sheet_order = ["IAM", "IAM Left", "KIAM", "KIAM Left", "IESG", "IESG Left", "TAG ID", "TagID Left", "CMYKPY", "CMYKPY Left"]
    ordered_names = [s for s in sheet_order if s in grouped] + [s for s in sorted(grouped) if s not in sheet_order]

    for sname in ordered_names:
        ws = wb.create_sheet(title=sname[:31])
        ws.freeze_panes = "G2"
        for c_idx, h_txt in enumerate(_HR_EXPORT_HEADERS, start=1):
            cell = ws.cell(row=1, column=c_idx, value=h_txt)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[1].height = 30

        for idx, rec in enumerate(grouped[sname], start=2):
            dob_v = _dt_or_blank(str(rec.get("dob") or ""))
            doj_v = _dt_or_blank(str(rec.get("doj") or ""))
            doe_v = _dt_or_blank(str(rec.get("date_of_exit") or ""))
            vals = [
                idx - 1,
                rec.get("commitment", ""),
                rec.get("salary_type", ""),
                rec.get("gmc_gpa", ""),
                rec.get("scheme_other_status", ""),
                rec.get("raw_emp_id") or rec.get("emp_id", ""),
                rec.get("emp_name_aadhar", ""),
                rec.get("father_husband_name", ""),
                rec.get("gender", ""),
                dob_v,
                f'=IF(J{idx}="","",DATEDIF(J{idx},TODAY(),"Y"))',
                rec.get("marital_status", ""),
                doj_v,
                doe_v,
                rec.get("location", ""),
                rec.get("region", ""),
                rec.get("department", ""),
                rec.get("designation", ""),
                rec.get("reporting_manager", ""),
                rec.get("aadhar_no", ""),
                rec.get("pan_no", ""),
                rec.get("blood_group", ""),
                rec.get("mobile_personal", ""),
                rec.get("mobile_official", ""),
                rec.get("email_personal", ""),
                rec.get("email_official", ""),
                rec.get("emergency_contact_name", ""),
                rec.get("emergency_contact_relation", ""),
                rec.get("emergency_contact_number", ""),
                rec.get("family_details", ""),
                rec.get("pf_applicable", ""),
                rec.get("esic_applicable", ""),
                rec.get("uan_no", ""),
                rec.get("esic_no", ""),
                rec.get("mlwf_lin_no", ""),
                rec.get("highest_qualification", ""),
                rec.get("educational_docs", ""),
                rec.get("original_doc_submitted", ""),
                f'=IF(M{idx}="","",EDATE(M{idx},3))',
                rec.get("review_3m_conducted", ""),
                f'=IF(M{idx}="","",EDATE(M{idx},6))',
                rec.get("review_6m_conducted", ""),
                f'=IF(M{idx}="","",EDATE(M{idx},6)-1)',
                rec.get("bank_name", ""),
                rec.get("branch", ""),
                rec.get("account_no", ""),
                rec.get("ifsc_code", ""),
                rec.get("new_bank_ac", ""),
                rec.get("new_ifsc", ""),
                rec.get("permanent_address", ""),
                rec.get("present_address", ""),
                rec.get("comm_address", ""),
                rec.get("file_allocation", ""),
                f'=IF(M{idx}="","",DATEDIF(M{idx},IF(N{idx}="",TODAY(),N{idx}),"Y")&"Y "&DATEDIF(M{idx},IF(N{idx}="",TODAY(),N{idx}),"YM")&"M")',
                rec.get("employee_category", ""),
                _dt_or_blank(str(rec.get("internship_end_date") or "")),
                rec.get("stipend_amount", ""),
                _dt_or_blank(str(rec.get("form_date") or "")),
                rec.get("aadhar_address", ""),
                rec.get("physical_disability", ""),
                rec.get("education_details", ""),
                rec.get("previous_employment", ""),
                rec.get("training_details", ""),
                rec.get("reference_details", ""),
                rec.get("submitted_docs_checklist", ""),
            ]
            for c_idx, val in enumerate(vals, start=1):
                c = ws.cell(row=idx, column=c_idx, value=val)
                c.font = body_font
                c.border = border
                if c_idx in (10, 13, 14, 39, 41, 43) and val != "":
                    c.number_format = "dd-mmm-yyyy"

        for c_idx in range(1, len(_HR_EXPORT_HEADERS) + 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = 18

    # EMP Count summary sheet with dynamic COUNTA formulas
    ws_cnt = wb.create_sheet(title="EMP Count")
    for c_idx, h_txt in enumerate(("Sheet / Entity", "Active / Left", "Headcount (Formula)"), start=1):
        c = ws_cnt.cell(row=1, column=c_idx, value=h_txt)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
    r_i = 2
    for sname in ordered_names:
        is_l = "Left" if "left" in sname.lower() else "Active"
        ws_cnt.cell(row=r_i, column=1, value=sname).border = border
        ws_cnt.cell(row=r_i, column=2, value=is_l).border = border
        f_cell = ws_cnt.cell(row=r_i, column=3, value=f"=COUNTA('{sname}'!F2:F5000)")
        f_cell.border = border
        r_i += 1
    ws_cnt.cell(row=r_i, column=1, value="Total").font = Font(bold=True)
    ws_cnt.cell(row=r_i, column=3, value=f"=SUM(C2:C{r_i - 1})").font = Font(bold=True)
    for col_l, w in (("A", 22), ("B", 16), ("C", 22)):
        ws_cnt.column_dimensions[col_l].width = w

    wb.save(out_path)
    return {"out_path": out_path, "sheets": len(ordered_names), "rows": len(rows)}


def export_hr_master_template(out_path: str, policy: PolicyConfig | None = None) -> str:
    """Export a blank 54-column multi-sheet HR Master Excel format/template with dynamic formulas and Employee dropdown."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    first_sheet = True
    for sname in ("IAM", "IAM Left", "KIAM", "KIAM Left", "IESG", "IESG Left", "TAG ID", "TagID Left", "CMYKPY", "CMYKPY Left"):
        ws = wb.create_sheet(title=sname)
        ws.freeze_panes = "G2"
        for c_idx, h_txt in enumerate(_HR_EXPORT_HEADERS, start=1):
            c = ws.cell(row=1, column=c_idx, value=h_txt)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
            ws.column_dimensions[get_column_letter(c_idx)].width = 18
        ws.row_dimensions[1].height = 30
        ws.cell(row=2, column=1, value=1)
        ws.cell(row=2, column=11, value='=IF(J2="","",DATEDIF(J2,TODAY(),"Y"))')
        ws.cell(row=2, column=39, value='=IF(M2="","",EDATE(M2,3))')
        ws.cell(row=2, column=41, value='=IF(M2="","",EDATE(M2,6))')
        ws.cell(row=2, column=43, value='=IF(M2="","",EDATE(M2,6)-1)')
        ws.cell(row=2, column=54, value='=IF(M2="","",DATEDIF(M2,IF(N2="",TODAY(),N2),"Y")&"Y "&DATEDIF(M2,IF(N2="",TODAY(),N2),"YM")&"M")')
        attach_employee_dropdown_sheet(
            wb, ws, name_col=7, emp_id_col=6,
            policy=policy, start_row=2, end_row=201,
            active_only=("Left" not in sname),
            populate_sheet=first_sheet,
        )
        first_sheet = False
    wb.save(out_path)
    return out_path


def build_review_due_email(
    reviews_due: list[dict],
    ref_date: dt_mod.date | None = None,
) -> tuple[str, str, str]:
    """Return (subject, plain_body, html_body) for 3-Month & 6-Month Probation Reviews auto-falling due."""
    today = ref_date or dt_mod.date.today()
    today_s = today.strftime("%d-%b-%Y")
    c3 = sum(1 for r in reviews_due if r.get("review_type") == "3-Month Review")
    c6 = sum(1 for r in reviews_due if r.get("review_type") == "6-Month Review")
    subject = f"Action Required: 3-Month & 6-Month Reviews Due ({len(reviews_due)} Pending) — {today_s}"

    lines = [
        f"Dear Internal HR & Reporting Team,",
        "",
        f"As of {today_s}, the following {len(reviews_due)} employee probation/performance review(s) have fallen due and are pending completion:",
        f"  - 3-Month Reviews Due: {c3}",
        f"  - 6-Month Reviews Due: {c6}",
        "",
        "Emp ID | Name | Company | Department | Designation | Reporting Manager | DOJ | Review Type | Due Date | Overdue (Days)",
        "-" * 110,
    ]
    rows_html = []
    for i, r in enumerate(reviews_due, start=1):
        eid = r.get("raw_emp_id") or r.get("emp_id", "")
        nm = r.get("emp_name_aadhar", "")
        comp = r.get("company", "")
        dept = r.get("department", "")
        desig = r.get("designation", "")
        mgr = r.get("reporting_manager", "")
        doj = fmt_dmy(r.get("doj", ""))
        rtype = r.get("review_type", "")
        due_d = fmt_dmy(r.get("due_date", ""))
        ovd = r.get("days_overdue", 0)
        lines.append(f"{eid} | {nm} | {comp} | {dept} | {desig} | {mgr} | {doj} | {rtype} | {due_d} | {ovd}")
        bg = "#F8FAFC" if i % 2 else "#FFFFFF"
        ovd_clr = "#B91C1C" if int(ovd or 0) > 0 else "#0F766E"
        rows_html.append(
            f"<tr style='background:{bg};'>"
            f"<td>{i}</td><td>{eid}</td><td><b>{nm}</b></td><td>{comp}</td><td>{dept}</td>"
            f"<td>{desig}</td><td>{mgr}</td><td>{doj}</td><td><b>{rtype}</b></td>"
            f"<td>{due_d}</td><td style='color:{ovd_clr};font-weight:bold;'>{ovd}d</td></tr>"
        )
    lines.extend(["", "Kindly complete the reviews and share the conducted status with HR.", "", "Regards,", "HR Operations"])

    html = (
        "<html><body style='font-family:Segoe UI,Arial,sans-serif;color:#1E293B;font-size:13px;'>"
        f"<h3 style='color:#1E3A8A;margin-bottom:6px;'>3-Month &amp; 6-Month Probation Reviews Due ({today_s})</h3>"
        f"<p>Dear Internal Team,</p>"
        f"<p>The following <b>{len(reviews_due)}</b> review(s) have fallen due (<b>3-Month:</b> {c3} | <b>6-Month:</b> {c6}). "
        "Please coordinate with the respective Reporting Managers and update the Conducted status.</p>"
        "<table border='1' cellspacing='0' cellpadding='6' style='border-collapse:collapse;border-color:#CBD5E1;font-size:12px;'>"
        "<tr style='background:#1E3A8A;color:#FFFFFF;'>"
        "<th>Sr</th><th>Emp ID</th><th>Employee Name</th><th>Company</th><th>Department</th>"
        "<th>Designation</th><th>Reporting Manager</th><th>DOJ</th><th>Review Type</th><th>Due Date</th><th>Overdue</th></tr>"
        + "".join(rows_html)
        + "</table>"
        "<p style='margin-top:12px;'>Regards,<br><b>HR Operations</b></p></body></html>"
    )
    return subject, "\n".join(lines), html


def build_confirmation_list_email(
    confirmations_due: list[dict],
    ref_date: dt_mod.date | None = None,
) -> tuple[str, str, str]:
    """Return (subject, plain_body, html_body) for the Current Month Due Confirmation List."""
    today = ref_date or dt_mod.date.today()
    mo_lbl = today.strftime("%B %Y")
    subject = f"Monthly Due Confirmation List — {mo_lbl} ({len(confirmations_due)} Employees)"

    lines = [
        f"Dear Internal Team,",
        "",
        f"Please find below the Due Confirmation List for {mo_lbl} ({len(confirmations_due)} active employees):",
        "",
        "Emp ID | Name | Company | Department | Designation | Reporting Manager | DOJ | Confirmation Date | 3M Status | 6M Status",
        "-" * 115,
    ]
    rows_html = []
    for i, r in enumerate(confirmations_due, start=1):
        eid = r.get("raw_emp_id") or r.get("emp_id", "")
        nm = r.get("emp_name_aadhar", "")
        comp = r.get("company", "")
        dept = r.get("department", "")
        desig = r.get("designation", "")
        mgr = r.get("reporting_manager", "")
        doj = fmt_dmy(r.get("doj", ""))
        cdate = fmt_dmy(r.get("confirmation_date", ""))
        r3 = str(r.get("review_3m_conducted", "") or "Pending").strip() or "Pending"
        r6 = str(r.get("review_6m_conducted", "") or "Pending").strip() or "Pending"
        lines.append(f"{eid} | {nm} | {comp} | {dept} | {desig} | {mgr} | {doj} | {cdate} | {r3} | {r6}")
        bg = "#F8FAFC" if i % 2 else "#FFFFFF"
        rows_html.append(
            f"<tr style='background:{bg};'>"
            f"<td>{i}</td><td>{eid}</td><td><b>{nm}</b></td><td>{comp}</td><td>{dept}</td>"
            f"<td>{desig}</td><td>{mgr}</td><td>{doj}</td><td><b>{cdate}</b></td>"
            f"<td>{r3}</td><td>{r6}</td></tr>"
        )
    lines.extend(["", "Kindly review and confirm suitability for confirmation.", "", "Regards,", "HR Operations"])

    html = (
        "<html><body style='font-family:Segoe UI,Arial,sans-serif;color:#1E293B;font-size:13px;'>"
        f"<h3 style='color:#0F766E;margin-bottom:6px;'>Due Confirmation List — {mo_lbl}</h3>"
        f"<p>Dear Internal Team,</p>"
        f"<p>Please find below the list of <b>{len(confirmations_due)}</b> employee(s) due for confirmation in <b>{mo_lbl}</b>:</p>"
        "<table border='1' cellspacing='0' cellpadding='6' style='border-collapse:collapse;border-color:#CBD5E1;font-size:12px;'>"
        "<tr style='background:#0F766E;color:#FFFFFF;'>"
        "<th>Sr</th><th>Emp ID</th><th>Employee Name</th><th>Company</th><th>Department</th>"
        "<th>Designation</th><th>Reporting Manager</th><th>DOJ</th><th>Confirmation Date</th><th>3M Review</th><th>6M Review</th></tr>"
        + "".join(rows_html)
        + "</table>"
        "<p style='margin-top:12px;'>Regards,<br><b>HR Operations</b></p></body></html>"
    )
    return subject, "\n".join(lines), html


def export_hr_due_list_excel(
    rows_for_excel: list[dict],
    out_path: str,
    sheet_title: str = "Due List",
) -> str:
    """Export HR 3M/6M due reviews or due confirmations list to an Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] or "Due List"
    cols = [
        ("Emp ID", "raw_emp_id"), ("Employee Name", "emp_name_aadhar"),
        ("Company", "company"), ("Department", "department"),
        ("Designation", "designation"), ("Reporting Manager", "reporting_manager"),
        ("Location", "location"), ("DOJ", "doj"),
        ("Review / Type", "review_type"), ("Due Date", "due_date"),
        ("Confirmation Date", "confirmation_date"),
        ("3M Conducted", "review_3m_conducted"), ("6M Conducted", "review_6m_conducted"),
    ]
    for ci, (hdr, _) in enumerate(cols, start=1):
        c = ws.cell(row=1, column=ci, value=hdr)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E3A8A")
    for ri, rec in enumerate(rows_for_excel, start=2):
        for ci, (_, key) in enumerate(cols, start=1):
            v = rec.get(key, "")
            if key == "raw_emp_id" and not v:
                v = rec.get("emp_id", "")
            elif key in ("doj", "due_date", "confirmation_date"):
                v = fmt_dmy(v)
            ws.cell(row=ri, column=ci, value=v)
    for ci in range(1, len(cols) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 18
    wb.save(out_path)
    return out_path


def _pdf_esc(text: object) -> str:
    s = str(text or "").encode("latin-1", "replace").decode("latin-1")
    return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def generate_hr_review_form_pdf(
    rec: dict,
    out_path: str,
    kind: str = "review_due",
    today: dt_mod.date | None = None,
) -> str:
    """Generate a pre-filled A4 Probation / Confirmation Review Form PDF (Name, DOJ, From-To, Reporting Manager)."""
    ref = today or dt_mod.date.today()
    emp_id = str(rec.get("raw_emp_id") or rec.get("emp_id") or "").strip()
    emp_name = str(rec.get("emp_name_aadhar") or emp_id).strip()
    company = str(rec.get("company") or "").strip()
    dept = str(rec.get("department") or "").strip()
    desig = str(rec.get("designation") or "").strip()
    loc = str(rec.get("location") or "").strip()
    mgr = str(rec.get("reporting_manager") or "").strip()
    doj_iso = str(rec.get("doj") or "").strip()
    doj_disp = fmt_dmy(doj_iso) if doj_iso else "-"

    rtype = str(rec.get("review_type") or "").strip()
    if not rtype:
        rtype = "Confirmation Review" if kind == "confirmation_monthly" else "3/6-Month Review"

    to_iso = ""
    if "3" in rtype:
        to_iso = str(rec.get("review_3m_date") or rec.get("due_date") or "").strip()
    elif "6" in rtype:
        to_iso = str(rec.get("review_6m_date") or rec.get("due_date") or rec.get("confirmation_date") or "").strip()
    else:
        to_iso = str(rec.get("confirmation_date") or rec.get("due_date") or rec.get("review_6m_date") or "").strip()
    to_disp = fmt_dmy(to_iso) if to_iso else "-"

    title_txt = (
        "PROBATION CONFIRMATION ASSESSMENT FORM"
        if kind == "confirmation_monthly"
        else f"EMPLOYEE {rtype.upper()} FORM"
    )

    cmds: list[str] = []
    # Header banner
    cmds.append("0.12 0.23 0.54 rg 36 758 523 48 re f")
    cmds.append("1 1 1 rg BT /F2 13 Tf 48 784 Td (" + _pdf_esc(title_txt) + ") Tj ET")
    cmds.append("0.85 0.90 1 rg BT /F1 9 Tf 48 768 Td (" + _pdf_esc(f"Company: {company or 'N/A'}   |   Generated: {fmt_dmy(ref.isoformat())}") + ") Tj ET")

    # Employee & Review Period Box
    cmds.append("0.15 0.15 0.15 RG 0.8 w 36 620 523 126 re S")
    cmds.append("0.94 0.96 0.99 rg 37 724 521 21 re f")
    cmds.append("0.12 0.23 0.54 rg BT /F2 10 Tf 46 731 Td (EMPLOYEE & REVIEW PERIOD DETAILS) Tj ET")

    info_rows = [
        ("Employee Name:", f"{emp_name}  (Emp ID: {emp_id})", "Date of Joining (DOJ):", doj_disp),
        ("Department:", dept or "-", "Designation:", desig or "-"),
        ("Review Type:", rtype, "Location:", loc or "-"),
        ("Review Period From:", doj_disp, "Review Period To (Completion):", to_disp),
        ("Reporting Manager:", mgr or "-", "Confirmation Date:", fmt_dmy(str(rec.get("confirmation_date") or "")) or "-"),
    ]
    y = 706
    for l1, v1, l2, v2 in info_rows:
        cmds.append("0.35 0.35 0.35 rg BT /F2 9 Tf 46 " + str(y) + " Td (" + _pdf_esc(l1) + ") Tj ET")
        cmds.append("0.05 0.05 0.05 rg BT /F1 9 Tf 150 " + str(y) + " Td (" + _pdf_esc(v1[:34]) + ") Tj ET")
        cmds.append("0.35 0.35 0.35 rg BT /F2 9 Tf 315 " + str(y) + " Td (" + _pdf_esc(l2) + ") Tj ET")
        cmds.append("0.05 0.05 0.05 rg BT /F1 9 Tf 455 " + str(y) + " Td (" + _pdf_esc(v2[:24]) + ") Tj ET")
        y -= 18

    # Evaluation Table
    cmds.append("0.15 0.15 0.15 RG 0.8 w 36 330 523 276 re S")
    cmds.append("0.94 0.96 0.99 rg 37 584 521 21 re f")
    cmds.append("0.12 0.23 0.54 rg BT /F2 10 Tf 46 591 Td (PERFORMANCE EVALUATION (TO BE FILLED BY REPORTING MANAGER)) Tj ET")
    criteria = [
        "1. Job Knowledge & Technical / Functional Competence",
        "2. Quality, Accuracy & Timeliness of Deliverables",
        "3. Initiative, Ownership & Problem Solving",
        "4. Communication, Collaboration & Team Conduct",
        "5. Attendance, Punctuality & Discipline",
        "6. Overall Performance Rating (Exceeds / Meets / Needs Improvement)",
    ]
    cy = 560
    for crit in criteria:
        cmds.append("0.10 0.10 0.10 rg BT /F1 9.5 Tf 46 " + str(cy) + " Td (" + _pdf_esc(crit) + ") Tj ET")
        cmds.append("0.65 0.65 0.65 RG 0.5 w 390 " + str(cy - 4) + " 155 16 re S")
        cmds.append("0.75 0.75 0.75 RG 0.4 w 46 " + str(cy - 10) + " m 545 " + str(cy - 10) + " l S")
        cy -= 36

    # Recommendation & Sign-off
    cmds.append("0.15 0.15 0.15 RG 0.8 w 36 160 523 156 re S")
    cmds.append("0.94 0.96 0.99 rg 37 294 521 21 re f")
    cmds.append("0.12 0.23 0.54 rg BT /F2 10 Tf 46 301 Td (RECOMMENDATION & SIGN-OFF) Tj ET")
    cmds.append("0.10 0.10 0.10 rg BT /F1 9.5 Tf 46 274 Td ([  ] Confirm Employment    [  ] Extend Probation by ___ Months    [  ] Other / PIP) Tj ET")
    cmds.append("0.10 0.10 0.10 rg BT /F1 9 Tf 46 248 Td (Manager Remarks:) Tj ET")
    cmds.append("0.70 0.70 0.70 RG 0.5 w 46 205 500 36 re S")
    cmds.append("0.10 0.10 0.10 rg BT /F2 9 Tf 46 176 Td (" + _pdf_esc(f"Reporting Manager ({mgr or '________'}): ___________________   Date: __________") + ") Tj ET")
    cmds.append("0.10 0.10 0.10 rg BT /F2 9 Tf 360 176 Td (HR Approval: _______________) Tj ET")

    stream = "\n".join(cmds).encode("latin-1", "replace")
    objs = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>\nendobj\n",
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj\n",
        f"6 0 obj\n<< /Length {len(stream)} >>\nstream\n".encode("ascii") + stream + b"\nendstream\nendobj\n",
    ]
    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(pdf))
        pdf.extend(obj)
    xref_pos = len(pdf)
    pdf.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        pdf.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    pdf.extend(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))
    Path(out_path).write_bytes(bytes(pdf))
    return out_path


def send_hr_digest_email(
    to_emails: str,
    cc_emails: str,
    subject: str,
    plain_body: str,
    html_body: str,
    rows_for_excel: list[dict] | None = None,
    excel_filename: str = "HR_Due_List.xlsx",
    extra_attachments: list[str] | None = None,
    mode: str = "outlook",
    smtp_cfg: dict[str, object] | None = None,
    action_key: str = "",
    mail_kind: str = "",
    actioned_by: str = "",
    db_file: Path | None = None,
) -> dict[str, object]:
    """Send a 3M/6M Review or Monthly Confirmation digest email via Outlook or SMTP and log action."""
    to_list = [x.strip() for x in re.split(r"[;,]", to_emails or "") if x.strip()]
    if not to_list:
        raise ValueError("Please enter at least one internal team recipient email (To).")
    cc_list = [x.strip() for x in re.split(r"[;,]", cc_emails or "") if x.strip()]

    tmp_dir = tempfile.mkdtemp(prefix="hr_mail_")
    att_path = ""
    try:
        if rows_for_excel:
            att_path = export_hr_due_list_excel(
                rows_for_excel,
                os.path.join(tmp_dir, excel_filename),
                sheet_title="Due List",
            )

        all_atts: list[str] = []
        if att_path and os.path.exists(att_path):
            all_atts.append(att_path)
        for ea in (extra_attachments or []):
            if ea and os.path.exists(str(ea)):
                all_atts.append(str(ea))

        mode_norm = (mode or "outlook").strip().lower()
        if mode_norm == "outlook":
            try:
                import pythoncom
            except ImportError as exc:
                raise RuntimeError("pywin32 is required for Outlook sending. Use SMTP mode or install pywin32.") from exc
            pythoncom.CoInitialize()
            try:
                outlook = _open_outlook_app()
                mail = outlook.CreateItem(0)
                mail.To = "; ".join(to_list)
                if cc_list:
                    mail.CC = "; ".join(cc_list)
                mail.Subject = subject
                mail.HTMLBody = html_body
                for ap in all_atts:
                    mail.Attachments.Add(os.path.abspath(ap))
                _outlook_send_mail(outlook, mail)
            finally:
                pythoncom.CoUninitialize()
        elif mode_norm == "smtp":
            cfg = smtp_cfg or {}
            host = str(cfg.get("host", "")).strip()
            port = int(cfg.get("port", 587) or 587)
            user = str(cfg.get("user", "")).strip()
            password = str(cfg.get("password", ""))
            from_addr = str(cfg.get("from_email", "")).strip() or user
            use_tls = bool(cfg.get("use_tls", True))
            if not host or not from_addr:
                raise ValueError("SMTP Host and From/User Email are required.")
            msg = EmailMessage()
            msg["From"] = from_addr
            msg["To"] = ", ".join(to_list)
            if cc_list:
                msg["Cc"] = ", ".join(cc_list)
            msg["Subject"] = subject
            msg.set_content(plain_body)
            msg.add_alternative(html_body, subtype="html")
            for ap in all_atts:
                ext_a = Path(ap).suffix.lower()
                sub_a = "pdf" if ext_a == ".pdf" else ("vnd.openxmlformats-officedocument.spreadsheetml.sheet" if ext_a == ".xlsx" else "octet-stream")
                with open(ap, "rb") as f:
                    msg.add_attachment(
                        f.read(),
                        maintype="application",
                        subtype=sub_a,
                        filename=os.path.basename(ap),
                    )
            ctx_ssl = ssl.create_default_context()
            if port == 465 and not use_tls:
                server = smtplib.SMTP_SSL(host, port, context=ctx_ssl, timeout=20)
            else:
                server = smtplib.SMTP(host, port, timeout=20)
                if use_tls:
                    server.starttls(context=ctx_ssl)
            try:
                if user and password:
                    server.login(user, password)
                server.send_message(msg)
            finally:
                try:
                    server.quit()
                except Exception:
                    pass
        else:
            raise ValueError(f"Unknown mail mode: {mode}")

        now_dt = dt_mod.date.today()
        log_sent_email(
            year=now_dt.year,
            month=now_dt.month,
            emp_id="INTERNAL_TEAM",
            emp_name=mail_kind or "HR Digest",
            email=", ".join(to_list),
            statuses=f"CC:{', '.join(cc_list)}" if cc_list else (mail_kind or "HR Digest"),
            subject=subject,
            send_mode=mode_norm.upper(),
            status="Sent",
            db_file=db_file,
        )
        if action_key:
            set_hr_mail_action_state(
                action_key=action_key,
                mail_kind=mail_kind or "review_due",
                status="sent",
                item_count=len(rows_for_excel or []),
                recipients=", ".join(to_list),
                actioned_by=actioned_by,
                db_file=db_file,
            )
        return {"sent": 1, "to": to_list}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


CUSTOM_EMP_REPORT_FIELDS: list[tuple[str, str, bool]] = [
    ("raw_emp_id", "Emp ID", True),
    ("name", "Employee Name", True),
    ("company", "Company", True),
    ("department", "Department", True),
    ("designation", "Designation", True),
    ("reporting_manager", "Reporting Manager", True),
    ("region", "Region", True),
    ("base_location", "Base Location", True),
    ("location_hr", "Location (HR)", False),
    ("emp_type", "Type", True),
    ("scheme", "Scheme", False),
    ("co_applicable", "CO Applicable", False),
    ("doj", "DOJ", True),
    ("dob", "DOB", False),
    ("gender", "Gender", False),
    ("marital_status", "Marital Status", False),
    ("blood_group", "Blood Group", False),
    ("mobile_personal", "Mobile (Personal)", True),
    ("mobile_official", "Mobile (Official)", False),
    ("email_official", "Official Email", True),
    ("email_personal", "Personal Email", False),
    ("aadhar_no", "Aadhar No", False),
    ("pan_no", "PAN No", False),
    ("uan_no", "UAN No", False),
    ("esic_no", "ESIC No", False),
    ("bank_name", "Bank Name", False),
    ("branch", "Branch", False),
    ("account_no", "Account No.", False),
    ("ifsc_code", "IFSC Code", False),
    ("new_bank_ac", "New Bank A/C (Mar 26)", False),
    ("new_ifsc", "New IFSC (Mar 26)", False),
    ("review_3m_date", "3M Review Date", False),
    ("review_3m_conducted", "3M Conducted", False),
    ("review_6m_date", "6M Review Date", False),
    ("review_6m_conducted", "6M Conducted", False),
    ("confirmation_date", "Confirmation Date", False),
    ("original_doc_submitted", "Original Doc / Return", False),
    ("highest_qualification", "Highest Qualification", False),
    ("permanent_address", "Permanent Address", False),
    ("present_address", "Present Address", False),
    ("date_of_exit", "Exit Date", False),
    ("status", "Status", True),
]


def export_custom_employee_master_report(
    out_path: str,
    policy: PolicyConfig | None,
    selected_fields: list[str],
    company: str = "ALL",
    region: str = "ALL",
    reporting_manager: str = "ALL",
    status_filter: str = "Active Only",
    allow_unmasked_pii: bool = True,
    db_file: Path | None = None,
) -> dict[str, object]:
    """Export a filtered Employee Master Excel report (Region-wise, Reporting Manager-wise, or selected fields)."""
    if not selected_fields:
        raise ValueError("Select at least one Employee Master field to export.")

    label_map = {k: lbl for k, lbl, _ in CUSTOM_EMP_REPORT_FIELDS}
    cols = [(k, label_map[k]) for k in selected_fields if k in label_map]
    if not cols:
        raise ValueError("No valid fields selected.")

    hr_map = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True, db_file=db_file)}
    master_map = merged_master(policy)
    left_ids = set(LEFT_DATA.keys())
    custom_left = dict(policy.custom_left_ids) if policy is not None else {}

    unified: list[dict[str, str]] = []
    seen: set[str] = set()

    def _build_row(nid: str, raw_id: str, nm: str, dept: str, comp: str, typ: str, reg: str, base_loc: str, co_app: str, sch: str, st: str) -> dict[str, str]:
        hr = hr_map.get(nid, {})
        em_off = str(hr.get("email_official") or (get_employee_email(raw_id, policy) if policy else "") or "")
        return {
            "raw_emp_id": raw_id or nid,
            "name": nm or str(hr.get("emp_name_aadhar") or nid),
            "company": comp or str(hr.get("company") or ""),
            "department": dept or str(hr.get("department") or ""),
            "designation": str(hr.get("designation") or ""),
            "reporting_manager": str(hr.get("reporting_manager") or ""),
            "region": reg or str(hr.get("region") or ""),
            "base_location": base_loc,
            "location_hr": str(hr.get("location") or ""),
            "emp_type": typ,
            "scheme": sch or str(hr.get("scheme_other_status") or ""),
            "co_applicable": co_app,
            "doj": fmt_dmy(hr.get("doj") or ""),
            "dob": fmt_dmy(hr.get("dob") or ""),
            "gender": str(hr.get("gender") or ""),
            "marital_status": str(hr.get("marital_status") or ""),
            "blood_group": str(hr.get("blood_group") or ""),
            "mobile_personal": str(hr.get("mobile_personal") or ""),
            "mobile_official": str(hr.get("mobile_official") or ""),
            "email_official": em_off,
            "email_personal": str(hr.get("email_personal") or ""),
            "aadhar_no": mask_pii_value(str(hr.get("aadhar_no") or ""), "aadhar", allow_unmasked=allow_unmasked_pii),
            "pan_no": mask_pii_value(str(hr.get("pan_no") or ""), "pan", allow_unmasked=allow_unmasked_pii),
            "uan_no": str(hr.get("uan_no") or ""),
            "esic_no": str(hr.get("esic_no") or ""),
            "bank_name": str(hr.get("bank_name") or ""),
            "branch": str(hr.get("branch") or ""),
            "account_no": mask_pii_value(str(hr.get("account_no") or ""), "account", allow_unmasked=allow_unmasked_pii),
            "ifsc_code": str(hr.get("ifsc_code") or ""),
            "new_bank_ac": mask_pii_value(str(hr.get("new_bank_ac") or ""), "account", allow_unmasked=allow_unmasked_pii),
            "new_ifsc": str(hr.get("new_ifsc") or ""),
            "review_3m_date": fmt_dmy(hr.get("review_3m_date") or ""),
            "review_3m_conducted": str(hr.get("review_3m_conducted") or ""),
            "review_6m_date": fmt_dmy(hr.get("review_6m_date") or ""),
            "review_6m_conducted": str(hr.get("review_6m_conducted") or ""),
            "confirmation_date": fmt_dmy(hr.get("confirmation_date") or ""),
            "original_doc_submitted": str(hr.get("original_doc_submitted") or ""),
            "highest_qualification": str(hr.get("highest_qualification") or ""),
            "permanent_address": str(hr.get("permanent_address") or ""),
            "present_address": str(hr.get("present_address") or ""),
            "date_of_exit": fmt_dmy(hr.get("date_of_exit") or ""),
            "status": st,
        }

    for nid, rec in master_map.items():
        seen.add(nid)
        is_l = nid in left_ids or nid in custom_left or bool(hr_map.get(nid, {}).get("is_left"))
        st = "LEFT" if is_l else "Active"
        unified.append(_build_row(nid, rec[3], rec[0] or rec[2], rec[1], rec[5], rec[4], rec[6], rec[7], rec[8], rec[9], st))
    for nid, hr in hr_map.items():
        if nid in seen:
            continue
        seen.add(nid)
        st = "LEFT" if hr.get("is_left") else "Active"
        unified.append(_build_row(
            nid, str(hr.get("raw_emp_id") or nid), str(hr.get("emp_name_aadhar") or nid),
            str(hr.get("department") or ""), str(hr.get("company") or ""), "ESSL",
            str(hr.get("region") or ""), str(hr.get("location") or ""), "No", str(hr.get("scheme_other_status") or ""), st,
        ))

    comp_f = (company or "ALL").strip().upper()
    reg_f = (region or "ALL").strip().upper()
    mgr_f = (reporting_manager or "ALL").strip().upper()
    st_f = (status_filter or "Active Only").strip()

    filtered: list[dict[str, str]] = []
    for row in unified:
        if st_f == "Active Only" and row["status"] != "Active":
            continue
        if st_f == "LEFT Only" and row["status"] != "LEFT":
            continue
        if comp_f != "ALL" and (row["company"].strip().upper() or "NONE") != comp_f:
            continue
        if reg_f != "ALL" and row["region"].strip().upper() != reg_f:
            continue
        if mgr_f != "ALL" and row["reporting_manager"].strip().upper() != mgr_f:
            continue
        filtered.append(row)

    filtered.sort(key=lambda r: (r["company"], r["region"], r["reporting_manager"], r["name"]))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Employee Master Report"
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(row=1, column=1, value=f"Employee Master Report — {dt_mod.date.today().strftime('%d-%b-%Y')}").font = Font(name="Calibri", size=12, bold=True, color="1E3A8A")
    ws.cell(row=2, column=1, value=f"Filters: Company={company} | Region={region} | Reporting Manager={reporting_manager} | Status={status_filter} | Rows={len(filtered)}").font = Font(name="Calibri", size=9, italic=True, color="475569")

    for ci, (_, lbl) in enumerate(cols, start=1):
        c = ws.cell(row=4, column=ci, value=lbl)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[4].height = 24
    ws.freeze_panes = "A5"

    for ri, row in enumerate(filtered, start=5):
        for ci, (fk, _) in enumerate(cols, start=1):
            c = ws.cell(row=ri, column=ci, value=row.get(fk, ""))
            c.font = body_font
            c.border = border

    for ci, (fk, lbl) in enumerate(cols, start=1):
        max_len = max([len(lbl)] + [len(str(r.get(fk, ""))) for r in filtered[:200]])
        ws.column_dimensions[get_column_letter(ci)].width = min(max(max_len + 4, 12), 42)

    # Summary sheet by Region and Reporting Manager
    ws_sum = wb.create_sheet("Summary")
    ws_sum.cell(row=1, column=1, value="Region-wise Headcount").font = Font(bold=True, color="1E3A8A")
    ws_sum.cell(row=2, column=1, value="Region").font = Font(bold=True)
    ws_sum.cell(row=2, column=2, value="Count").font = Font(bold=True)
    reg_cnt: dict[str, int] = {}
    mgr_cnt: dict[str, int] = {}
    for r in filtered:
        rk = r["region"].strip() or "(Blank)"
        mk = r["reporting_manager"].strip() or "(Blank)"
        reg_cnt[rk] = reg_cnt.get(rk, 0) + 1
        mgr_cnt[mk] = mgr_cnt.get(mk, 0) + 1
    for i, (k, v) in enumerate(sorted(reg_cnt.items()), start=3):
        ws_sum.cell(row=i, column=1, value=k)
        ws_sum.cell(row=i, column=2, value=v)
    ws_sum.cell(row=1, column=4, value="Reporting Manager-wise Headcount").font = Font(bold=True, color="1E3A8A")
    ws_sum.cell(row=2, column=4, value="Reporting Manager").font = Font(bold=True)
    ws_sum.cell(row=2, column=5, value="Count").font = Font(bold=True)
    for i, (k, v) in enumerate(sorted(mgr_cnt.items()), start=3):
        ws_sum.cell(row=i, column=4, value=k)
        ws_sum.cell(row=i, column=5, value=v)
    for col_l, w in (("A", 24), ("B", 12), ("D", 28), ("E", 12)):
        ws_sum.column_dimensions[col_l].width = w

    wb.save(out_path)
    return {"out_path": out_path, "rows": len(filtered), "fields": len(cols)}


# ---------------------------------------------------------------------------
# Employee Personal Data Form PDF Generator (iAm/HR/F-08/26022026, 4 Pages)
# ---------------------------------------------------------------------------
def _pdf_esc_str(txt: str) -> str:
    s = str(txt or "").replace("\r", " ").replace("\n", " ")
    s = s.encode("latin-1", "replace").decode("latin-1")
    return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _build_multipage_pdf(pages_cmds: list[list[str]], out_path: str) -> str:
    """Write a multi-page A4 (595x842) PDF using Helvetica (/F1) & Helvetica-Bold (/F2)."""
    objs: list[bytes] = []
    n_pages = len(pages_cmds)
    # 1: Catalog, 2: Pages, 3: F1, 4: F2, then pairs of (Page, Content)
    page_ids = [5 + i * 2 for i in range(n_pages)]
    kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
    objs.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objs.append(f"<< /Type /Pages /Kids [{kids_str}] /Count {n_pages} >>".encode("ascii"))
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")

    for i, cmds in enumerate(pages_cmds):
        p_id = 5 + i * 2
        c_id = p_id + 1
        stream_bytes = "\n".join(cmds).encode("latin-1", "replace")
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
            f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {c_id} 0 R >>".encode("ascii")
        )
        objs.append(
            f"<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii")
            + stream_bytes
            + b"\nendstream"
        )

    buf = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = [0]
    for idx, body in enumerate(objs, start=1):
        offsets.append(len(buf))
        buf.extend(f"{idx} 0 obj\n".encode("ascii"))
        buf.extend(body)
        buf.extend(b"\nendobj\n")
    xref_pos = len(buf)
    buf.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        buf.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    buf.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    Path(out_path).write_bytes(bytes(buf))
    return out_path


def _parse_pipe_rows(raw: str, max_rows: int, n_cols: int) -> list[list[str]]:
    out: list[list[str]] = []
    for ln in [x.strip() for x in re.split(r"[;\n]+", raw or "") if x.strip()][:max_rows]:
        parts = [p.strip() for p in ln.split("|")]
        while len(parts) < n_cols:
            parts.append("")
        out.append(parts[:n_cols])
    return out


_FAM_REL_RE = re.compile(
    r"\b(Grand\s*Mother|Grand\s*Father|Father|Mother|Husband|Wife|Spouse|Son|Daughter|Brother|Sister|Uncle|Aunt|Child)\b",
    re.IGNORECASE,
)


def parse_family_details_rows(raw: str, max_rows: int = 7) -> list[list[str]]:
    """Parse both structured 'Name|Mob|DOB|Rel|Aadhar|PAN|Occ ; ...' and legacy single-cell family strings."""
    s = str(raw or "").strip()
    if not s:
        return []
    if "|" in s:
        return _parse_pipe_rows(s, max_rows, 7)

    # Split legacy single-cell formats: newlines/semicolons, numbered '1. ... 2. ...' or '1) ...', commas, or ') Name'
    chunks = [c.strip() for c in re.split(r"[;\n]+", s) if c.strip()]
    expanded: list[str] = []
    for ch in chunks:
        sub = [x.strip() for x in re.split(r"(?:^|\s+)(?=\d{1,2}\s*[.)]\s*[A-Za-z])", ch) if x.strip()]
        for x in sub:
            if "," in x:
                expanded.extend([p.strip() for p in x.split(",") if p.strip()])
            elif len(re.findall(r"\([^)]+\)", x)) >= 2:
                expanded.extend([p.strip() for p in re.split(r"(?<=\))\s+(?=[A-Za-z])", x) if p.strip()])
            else:
                expanded.append(x)

    out: list[list[str]] = []
    for item in expanded[:max_rows]:
        t = re.sub(r"^\d{1,2}\s*[.)]\s*", "", item).strip().rstrip(".")
        if not t:
            continue
        mob = ""
        m_mob = re.search(r"\b(\d{10,12})\b", t)
        if m_mob:
            mob = m_mob.group(1)
            t = (t[:m_mob.start()] + " " + t[m_mob.end():]).strip()

        dob = ""
        m_dob = re.search(r"\b(\d{4}-\d{2}-\d{2}|\d{1,2}[-/][A-Za-z0-9]{2,3}[-/]\d{2,4})\b", t)
        if m_dob:
            dob = m_dob.group(1)
            t = (t[:m_dob.start()] + " " + t[m_dob.end():]).strip()

        rel = ""
        m_rel = _FAM_REL_RE.search(t)
        if m_rel:
            rel = m_rel.group(1).strip().title()
            t = (t[:m_rel.start()] + " " + t[m_rel.end():]).strip()

        # Remove empty parentheses, standalone age numbers (e.g. '- 49'), and trailing dashes
        t = re.sub(r"\(\s*\)", " ", t)
        t = re.sub(r"(?:^|[\s-])\d{1,2}(?:$|[\s-])", " ", t)
        t = re.sub(r"[-–—]+", " ", t)
        nm = re.sub(r"\s{2,}", " ", t).strip(" ,.-()")
        if any((nm, mob, dob, rel)):
            out.append([nm, mob, dob, rel, "", "", ""])
    return out


def generate_personal_data_form_pdf(rec: dict[str, object], out_path: str) -> str:
    """Generate the 4-page Employee Personal Data Form (iAm/HR/F-08/26022026) PDF in exact format."""
    def _g(k: str, default: str = "") -> str:
        return str(rec.get(k) or default).strip()

    def _draw_rect(cmds: list[str], x: float, y: float, w: float, h: float, fill_rgb: tuple[float, float, float] | None = None) -> None:
        if fill_rgb:
            r, g, b = fill_rgb
            cmds.append(f"{r:.2f} {g:.2f} {b:.2f} rg {x:.1f} {y:.1f} {w:.1f} {h:.1f} re f")
        cmds.append(f"0 0 0 RG 0.6 w {x:.1f} {y:.1f} {w:.1f} {h:.1f} re S")

    def _draw_txt(cmds: list[str], x: float, y: float, txt: str, size: float = 8.0, bold: bool = False, max_ch: int = 85) -> None:
        t = _g_str = str(txt or "")[:max_ch]
        fn = "/F2" if bold else "/F1"
        cmds.append(f"0 0 0 rg BT {fn} {size:.1f} Tf {x:.1f} {y:.1f} Td ({_pdf_esc_str(t)}) Tj ET")

    def _draw_company_header(cmds: list[str], page_no: int) -> None:
        y_top = 758.0
        h_box = 56.0
        col_w = 543.0 / 3.0
        blocks = [
            ("Integrated Active Monitoring Pvt. Ltd.", "1st Floor, Block No: 27,", "Electronic Co-Operative Estate Ltd,", "Opp City Pride, Pune-Satara Road, Pune - 411 009"),
            ("KIAM Intl Pvt. Ltd.", "1st Floor, Block No: 27,", "Electronic Co-Operative Estate Ltd,", "Opp City Pride, Pune-Satara Road, Pune - 411 009"),
            ("IESG Labs Pvt. Ltd." if page_no < 4 else "TagID Solutions Pvt. Ltd.",
             "2nd Floor, Block No: 27," if page_no < 4 else "5th Floor, Flat No 21, Orion Building,",
             "Electronic Co-Operative Estate Ltd," if page_no < 4 else "Omer Park, Bhulabhai Desai Road,",
             "Opp City Pride, Pune-Satara Road, Pune - 411 009" if page_no < 4 else "August Kranti Marg, Mumbai - 400036"),
        ]
        for idx_b, (nm, l1, l2, l3) in enumerate(blocks):
            bx = 26.0 + idx_b * col_w
            _draw_rect(cmds, bx, y_top, col_w, h_box)
            _draw_txt(cmds, bx + 5, y_top + 43, nm, size=7.5, bold=True, max_ch=38)
            _draw_txt(cmds, bx + 5, y_top + 32, l1, size=6.8, max_ch=40)
            _draw_txt(cmds, bx + 5, y_top + 22, l2, size=6.8, max_ch=40)
            _draw_txt(cmds, bx + 5, y_top + 12, l3, size=6.5, max_ch=44)
        _draw_txt(cmds, 28, 30, f"Page {page_no} of 4", size=7.5)
        _draw_txt(cmds, 445, 30, "iAm/HR/F-08/26022026", size=7.5)

    # Calculate age if DOB is available
    dob_iso = parse_dmy_to_iso(_g("dob")) or _g("dob")
    dob_disp = fmt_dmy(dob_iso) or _g("dob")
    age_s = ""
    if dob_iso:
        try:
            d_b = dt_mod.date.fromisoformat(dob_iso)
            td = dt_mod.date.today()
            age_y = td.year - d_b.year - ((td.month, td.day) < (d_b.month, d_b.day))
            age_s = f"{age_y} Yrs"
        except ValueError:
            pass
    doj_disp = fmt_dmy(_g("doj")) or _g("doj")
    form_dt_disp = fmt_dmy(_g("form_date")) or _g("form_date") or dt_mod.date.today().strftime("%d-%b-%Y")

    # ---------------- PAGE 1 ----------------
    p1: list[str] = []
    _draw_company_header(p1, 1)
    _draw_txt(p1, 225, 742, "Employee Personal Data Form", size=10.5, bold=True)
    _draw_rect(p1, 26, 722, 543, 15, (0.85, 0.85, 0.85))
    _draw_txt(p1, 238, 726, "PERSONAL INFORMATION", size=9.0, bold=True)
    _draw_rect(p1, 26, 706, 543, 15, (0.93, 0.93, 0.93))
    _draw_txt(p1, 255, 710, "Office Use Only", size=8.5, bold=True)

    office_rows = [
        ("Company", _g("company"), "Emp ID", _g("raw_emp_id") or _g("emp_id")),
        ("Department", _g("department"), "Location", _g("location") or _g("base_location")),
        ("Designation", _g("designation"), "", ""),
        ("Reporting Manager", _g("reporting_manager"), "", ""),
        ("PF Applicability", _g("pf_applicable"), "", ""),
        ("ESIC Applicability", _g("esic_applicable"), "", ""),
    ]
    y = 691.0
    for l1, v1, l2, v2 in office_rows:
        _draw_rect(p1, 26, y, 105, 15)
        _draw_rect(p1, 131, y, 175, 15)
        _draw_rect(p1, 306, y, 85, 15)
        _draw_rect(p1, 391, y, 178, 15)
        _draw_txt(p1, 30, y + 4, l1, size=7.5, bold=True)
        _draw_txt(p1, 135, y + 4, v1, size=7.8, max_ch=32)
        _draw_txt(p1, 310, y + 4, l2, size=7.5, bold=True)
        _draw_txt(p1, 395, y + 4, v2, size=7.8, max_ch=32)
        y -= 15.0

    # Form Date + Applicant Info
    y -= 4.0
    _draw_rect(p1, 26, y, 240, 15)
    _draw_rect(p1, 266, y, 90, 15, (1.0, 1.0, 0.45))
    _draw_rect(p1, 356, y, 213, 15)
    _draw_txt(p1, 270, y + 4, "Date", size=7.5, bold=True)
    _draw_txt(p1, 360, y + 4, form_dt_disp, size=7.8)
    y -= 15.0

    for lbl, val in (
        ("Name of the Applicant (As per Aadhar)", _g("emp_name_aadhar") or _g("mis_name")),
        ("Father's Name/Husband Name ( For Nomination )", _g("father_husband_name")),
        ("Date of Birth & Age", f"{dob_disp}  ({age_s})" if age_s else dob_disp),
    ):
        _draw_rect(p1, 26, y, 240, 15)
        _draw_rect(p1, 266, y, 303, 15)
        _draw_txt(p1, 30, y + 4, lbl, size=7.2, bold=True)
        _draw_txt(p1, 270, y + 4, val, size=7.8, max_ch=52)
        y -= 15.0

    for l1, v1, l2, v2 in (
        ("E-Mail", _g("email_personal") or _g("email_official"), "Contact No", _g("mobile_personal") or _g("mobile_official")),
        ("Joining Date", doj_disp, "Marital Status", _g("marital_status")),
    ):
        _draw_rect(p1, 26, y, 105, 15)
        _draw_rect(p1, 131, y, 135, 15)
        _draw_rect(p1, 266, y, 90, 15)
        _draw_rect(p1, 356, y, 213, 15)
        _draw_txt(p1, 30, y + 4, l1, size=7.5, bold=True)
        _draw_txt(p1, 135, y + 4, v1, size=7.5, max_ch=24)
        _draw_txt(p1, 270, y + 4, l2, size=7.5, bold=True)
        _draw_txt(p1, 360, y + 4, v2, size=7.5, max_ch=34)
        y -= 15.0

    # Permanent & Communication Address
    y -= 36.0
    _draw_rect(p1, 26, y, 240, 36)
    _draw_rect(p1, 266, y, 303, 36)
    _draw_txt(p1, 30, y + 26, "Permanent Address:", size=7.2, bold=True)
    _draw_txt(p1, 30, y + 14, _g("permanent_address")[:48], size=7.2, max_ch=48)
    _draw_txt(p1, 30, y + 4, _g("permanent_address")[48:96], size=7.2, max_ch=48)
    _draw_txt(p1, 270, y + 26, "Communication Address:", size=7.2, bold=True)
    _draw_txt(p1, 270, y + 14, (_g("comm_address") or _g("present_address"))[:55], size=7.2, max_ch=55)
    _draw_txt(p1, 270, y + 4, (_g("comm_address") or _g("present_address"))[55:110], size=7.2, max_ch=55)

    # Address as per Aadhar + Aadhar/PAN/UAN/ESIC
    y -= 58.0
    _draw_rect(p1, 26, y, 240, 58)
    _draw_rect(p1, 266, y, 303, 58)
    _draw_txt(p1, 30, y + 48, "Address as per Aadhar:", size=7.2, bold=True)
    aa_addr = _g("aadhar_address") or _g("permanent_address")
    _draw_txt(p1, 30, y + 34, aa_addr[:48], size=7.2, max_ch=48)
    _draw_txt(p1, 30, y + 22, aa_addr[48:96], size=7.2, max_ch=48)
    _draw_txt(p1, 270, y + 45, f"Aadhar No :  {_g('aadhar_no')}", size=7.5, bold=True, max_ch=45)
    _draw_txt(p1, 270, y + 32, f"PAN No    :  {_g('pan_no')}", size=7.5, bold=True, max_ch=45)
    _draw_txt(p1, 270, y + 19, f"UAN No    :  {_g('uan_no')}", size=7.5, bold=True, max_ch=45)
    _draw_txt(p1, 270, y + 6, f"ESIC No   :  {_g('esic_no')}", size=7.5, bold=True, max_ch=45)

    # Gender/Blood/Disability/Emergency + Bank
    for l1, v1, l2, v2 in (
        ("Gender", _g("gender"), "Bank Name :", _g("bank_name")),
        ("Blood Group", _g("blood_group"), "Bank Account No :", _g("account_no")),
        ("Physical disability (if any):", _g("physical_disability") or "None", "IFSC Code :", _g("ifsc_code")),
        ("Emergency Contact Name", _g("emergency_contact_name"), "Bank Branch :", _g("branch")),
        ("Emergency Contact Relation", _g("emergency_contact_relation"), "Emergency Contact Number", _g("emergency_contact_number")),
    ):
        y -= 15.0
        _draw_rect(p1, 26, y, 112, 15)
        _draw_rect(p1, 138, y, 128, 15)
        _draw_rect(p1, 266, y, 108, 15)
        _draw_rect(p1, 374, y, 195, 15)
        _draw_txt(p1, 30, y + 4, l1, size=6.8, bold=True)
        _draw_txt(p1, 142, y + 4, v1, size=7.4, max_ch=23)
        _draw_txt(p1, 270, y + 4, l2, size=6.8, bold=True)
        _draw_txt(p1, 378, y + 4, v2, size=7.4, max_ch=32)

    # EDUCATIONAL INFORMATION (5 rows)
    y -= 20.0
    _draw_rect(p1, 26, y, 543, 15, (0.85, 0.85, 0.85))
    _draw_txt(p1, 232, y + 4, "EDUCATIONAL INFORMATION", size=8.5, bold=True)
    edu_cols = [("Course", 100), ("Institute Name", 165), ("Place", 95), ("Year Of Passing", 85), ("Percentage / Grade", 98)]
    y -= 16.0
    cx = 26.0
    for h_t, cw in edu_cols:
        _draw_rect(p1, cx, y, cw, 16, (0.93, 0.93, 0.93))
        _draw_txt(p1, cx + 4, y + 5, h_t, size=7.5, bold=True)
        cx += cw
    edu_rows = _parse_pipe_rows(_g("education_details"), 5, 5)
    if not edu_rows and _g("highest_qualification"):
        edu_rows = [[_g("highest_qualification"), "", "", "", ""]]
    for ri in range(5):
        y -= 15.0
        vals = edu_rows[ri] if ri < len(edu_rows) else ["", "", "", "", ""]
        cx = 26.0
        for ci, (_, cw) in enumerate(edu_cols):
            _draw_rect(p1, cx, y, cw, 15)
            _draw_txt(p1, cx + 4, y + 4, vals[ci], size=7.2, max_ch=int(cw / 4.5))
            cx += cw

    # ---------------- PAGE 2 ----------------
    p2: list[str] = []
    _draw_company_header(p2, 2)
    y = 720.0
    _draw_rect(p2, 26, y, 543, 16, (0.85, 0.85, 0.85))
    _draw_txt(p2, 222, y + 4, "PREVIOUS EMPLOYMENT DETAILS", size=8.5, bold=True)
    emp_cols = [("Company Name", 190), ("Designation", 155), ("Years of Experience", 98), ("Salary Drawn", 100)]
    y -= 18.0
    cx = 26.0
    for h_t, cw in emp_cols:
        _draw_rect(p2, cx, y, cw, 18, (0.93, 0.93, 0.93))
        _draw_txt(p2, cx + 4, y + 5, h_t, size=7.8, bold=True)
        cx += cw
    prev_rows = _parse_pipe_rows(_g("previous_employment"), 7, 4)
    for ri in range(7):
        y -= 24.0
        vals = prev_rows[ri] if ri < len(prev_rows) else ["", "", "", ""]
        cx = 26.0
        for ci, (_, cw) in enumerate(emp_cols):
            _draw_rect(p2, cx, y, cw, 24)
            _draw_txt(p2, cx + 4, y + 8, vals[ci], size=7.5, max_ch=int(cw / 4.5))
            cx += cw

    y -= 30.0
    _draw_rect(p2, 26, y, 543, 16, (0.85, 0.85, 0.85))
    _draw_txt(p2, 224, y + 4, "TRAINING PROGRAM ATTENDED", size=8.5, bold=True)
    trn_cols = [("Training Topic", 260), ("Duration", 120), ("Certificate No (If any)", 163)]
    y -= 18.0
    cx = 26.0
    for h_t, cw in trn_cols:
        _draw_rect(p2, cx, y, cw, 18, (0.93, 0.93, 0.93))
        _draw_txt(p2, cx + 4, y + 5, h_t, size=7.8, bold=True)
        cx += cw
    trn_rows = _parse_pipe_rows(_g("training_details"), 7, 3)
    for ri in range(7):
        y -= 24.0
        vals = trn_rows[ri] if ri < len(trn_rows) else ["", "", ""]
        cx = 26.0
        for ci, (_, cw) in enumerate(trn_cols):
            _draw_rect(p2, cx, y, cw, 24)
            _draw_txt(p2, cx + 4, y + 8, vals[ci], size=7.5, max_ch=int(cw / 4.5))
            cx += cw

    # ---------------- PAGE 3 ----------------
    p3: list[str] = []
    _draw_company_header(p3, 3)
    _draw_txt(p3, 28, 738, "References quote along with Designation & contact number-:", size=8.0, bold=True)
    ref_rows = _parse_pipe_rows(_g("reference_details"), 4, 5)
    ref_titles = ("HR Manager", "Reporting Manager", "Colleague 1", "Colleague 2")
    ref_map: dict[str, list[str]] = {}
    for idx_r, rr in enumerate(ref_rows):
        key = rr[0] if rr[0] in ref_titles else ref_titles[idx_r]
        ref_map[key] = rr[1:5] if rr[0] in ref_titles else rr[:4]

    positions = [(26.0, 646.0, "HR Manager"), (306.0, 646.0, "Reporting Manager"), (26.0, 548.0, "Colleague 1"), (306.0, 548.0, "Colleague 2")]
    for rx, ry, r_title in positions:
        _draw_rect(p3, rx, ry + 64, 263, 16, (0.35, 0.72, 0.78))
        _draw_txt(p3, rx + 85, ry + 68, r_title, size=8.0, bold=True)
        r_vals = ref_map.get(r_title, ["", "", "", ""])
        for fi, f_lbl in enumerate(("Name:", "Designation:", "E-Mail:", "Contact No:")):
            fy = ry + 48 - fi * 16
            _draw_rect(p3, rx, fy, 75, 16)
            _draw_rect(p3, rx + 75, fy, 188, 16)
            _draw_txt(p3, rx + 4, fy + 4, f_lbl, size=7.2, bold=True)
            _draw_txt(p3, rx + 79, fy + 4, r_vals[fi] if fi < len(r_vals) else "", size=7.3, max_ch=34)

    app_nm = _g("emp_name_aadhar") or _g("mis_name") or "__________________________"
    _draw_txt(p3, 28, 510, f"I, {app_nm}, am joining Integrated Active Monitoring Pvt. Ltd./ KIAM Intl Pvt. Ltd/IESG Labs Pvt. Ltd./TagID Pvt. Ltd.", size=7.8, bold=True, max_ch=110)
    _draw_txt(p3, 28, 494, f"from {doj_disp or '___ / ___ / ____'}. I have agreed to the terms of training/employment/contract discussed. I have furnished all information above to the best of", size=7.5, max_ch=120)
    _draw_txt(p3, 235, 480, "my knowledge and ability.", size=7.5, bold=True)

    for cx, cw, h_t, v_t in ((26, 181, "Applicant Name", app_nm), (207, 181, "Applicant Signature", ""), (388, 181, "Date", form_dt_disp)):
        _draw_rect(p3, cx, 446, cw, 16, (0.93, 0.93, 0.93))
        _draw_rect(p3, cx, 418, cw, 28)
        _draw_txt(p3, cx + 45, 450, h_t, size=7.8, bold=True)
        _draw_txt(p3, cx + 8, 428, v_t, size=7.8, max_ch=30)

    _draw_rect(p3, 26, 384, 543, 14, (0.93, 0.93, 0.93))
    _draw_txt(p3, 175, 387, "FAMILY DETAILS ((Parents/ brother/ sister/ spouse/ children):", size=7.8, bold=True)
    fam_cols = [("Sr. No", 42), ("Name As per Aadhar", 145), ("Contact Number", 95), ("DOB As per Aadhar", 85), ("Relationship", 85), ("Occupation", 91)]
    fy = 364.0
    cx = 26.0
    for h_t, cw in fam_cols:
        _draw_rect(p3, cx, fy, cw, 20, (0.95, 0.95, 0.95))
        _draw_txt(p3, cx + 4, fy + 6, h_t, size=7.2, bold=True)
        cx += cw
    fam_rows = parse_family_details_rows(_g("family_details"), 7)
    for ri in range(7):
        fy -= 22.0
        fr = fam_rows[ri] if ri < len(fam_rows) else ["", "", "", "", "", "", ""]
        disp_fr = [str(ri + 1), fr[0], fr[1], fmt_dmy(fr[2]) or fr[2], fr[3], fr[6] if len(fr) > 6 else ""]
        cx = 26.0
        for ci, (_, cw) in enumerate(fam_cols):
            _draw_rect(p3, cx, fy, cw, 22)
            _draw_txt(p3, cx + 4, fy + 7, disp_fr[ci], size=7.2, max_ch=int(cw / 4.5))
            cx += cw

    # ---------------- PAGE 4 ----------------
    p4: list[str] = []
    _draw_company_header(p4, 4)
    _draw_txt(p4, 28, 732, "Please submit the following documents-", size=8.5, bold=True)
    chk_raw = _g("submitted_docs_checklist").lower()
    checklist_items = [
        "Latest updated CV",
        "Address Proof [MSEB bill/ Ration card/Passport]",
        "Photo identity proof [License/ Passport]",
        "Birth date certificate",
        "PAN Xerox",
        "Graduation/ Diploma certificate",
        "HSC",
        "SSC",
        "Certificate of any other courses done",
        "Last salary slip from previous employer",
        "Experience & Relieving letter from previous employer",
        "2 color passport size photos",
    ]
    cy = 716.0
    for item in checklist_items:
        checked = item.lower().split("[")[0].strip() in chk_raw or any(w in chk_raw for w in item.lower().split() if len(w) > 3)
        mark = "[X]" if (chk_raw and checked) else "[ ]"
        _draw_txt(p4, 34, cy, f"{mark}  {item}", size=8.0, max_ch=75)
        cy -= 13.5

    cy -= 14.0
    _draw_rect(p4, 26, cy, 543, 18, (0.85, 0.85, 0.85))
    _draw_txt(p4, 210, cy + 5, "DOCUMENT TO BE SUBMITTED BY APPLICANT", size=8.2, bold=True)
    sub_rows = [
        ("Copy of Educational Certificate", _g("educational_docs")),
        ("Address Proof", _g("aadhar_address") or _g("permanent_address")),
        ("Copy of Experience Certificate", _g("original_doc_submitted")),
        ("", ""),
        ("", ""),
    ]
    for l_t, v_t in sub_rows:
        cy -= 18.0
        _draw_rect(p4, 26, cy, 271.5, 18)
        _draw_rect(p4, 297.5, cy, 271.5, 18)
        _draw_txt(p4, 30, cy + 5, l_t, size=7.5, bold=True)
        _draw_txt(p4, 302, cy + 5, v_t, size=7.5, max_ch=50)

    return _build_multipage_pdf([p1, p2, p3, p4], out_path)


def generate_personal_data_forms_from_excel(excel_path: str, out_dir: str) -> dict[str, object]:
    """Read an Excel workbook (HR Master or Bulk format) and generate 4-page Personal Data Form PDFs."""
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    out_p = Path(out_dir)
    out_p.mkdir(parents=True, exist_ok=True)
    generated: list[str] = []
    try:
        for ws in wb.worksheets:
            if ws.title.strip().lower() in {"instructions", "summary", "emp count", "_lookups", "employee_list"}:
                continue
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                continue
            col_map: dict[int, str] = {}
            for idx, hv in enumerate(header_row):
                nh = _norm_hr_header(hv)
                fld = _map_hr_header_to_field(nh)
                if not fld:
                    if nh in ("mis name", "name"):
                        fld = "emp_name_aadhar"
                    elif nh in ("e-mail", "email"):
                        fld = "email_official"
                    elif nh == "base location":
                        fld = "location"
                if fld:
                    col_map[idx] = fld
            if "raw_emp_id" not in col_map.values() and "emp_name_aadhar" not in col_map.values():
                continue
            for r_vals in rows_iter:
                if not r_vals:
                    continue
                rec: dict[str, object] = {}
                for ci, fk in col_map.items():
                    if ci < len(r_vals) and r_vals[ci] is not None:
                        v = r_vals[ci]
                        if fk in ("dob", "doj", "date_of_exit", "form_date"):
                            rec[fk] = _parse_excel_date_str(v)
                        else:
                            rec[fk] = str(v).strip()
                if "excel_company" in rec and not rec.get("company"):
                    rec["company"] = rec.pop("excel_company")
                eid = str(rec.get("raw_emp_id") or "").strip()
                nm = str(rec.get("emp_name_aadhar") or "").strip()
                if not eid and not nm:
                    continue
                safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{eid}_{nm}").strip("_") or f"emp_{len(generated)+1}"
                pdf_file = str(out_p / f"Personal_Data_Form_{safe_name}.pdf")
                generate_personal_data_form_pdf(rec, pdf_file)
                generated.append(pdf_file)
    finally:
        wb.close()
    if not generated:
        raise ValueError("No employee rows found in the selected Excel file.")
    return {"count": len(generated), "out_dir": str(out_p), "files": generated}


# ------------------------------------------------------------------
# Shift / Time Slot Roster Excel Template & Parser (Format A & B)
# ------------------------------------------------------------------
def export_shift_roster_template(
    out_path: str,
    fmt: str = "range",
    year: int | None = None,
    month: int | None = None,
    employees: list[tuple[str, str, str]] | None = None,
    shift_defs: list[dict[str, object]] | None = None,
) -> str:
    """Create Shift/Time-Slot Roster Excel template ('range' Format A or 'matrix' Format B)."""
    from openpyxl.worksheet.datavalidation import DataValidation

    today = dt_mod.date.today()
    yr = int(year or today.year)
    mo = int(month or today.month)
    days_in_mo = calendar.monthrange(yr, mo)[1]
    emps = employees or []
    sdefs = shift_defs or []
    slot_codes = [str(s["shift_code"]).upper() for s in sdefs if int(s.get("is_active", 1))] + ["WO"]
    code_list_str = ",".join(dict.fromkeys(slot_codes)) if slot_codes else "TS1,TS2,TS3,WO"

    wb = openpyxl.Workbook()
    ws = wb.active
    hdr_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True)

    # Reference sheet listing available codes
    ws_ref = wb.create_sheet("Time_Slot_Codes")
    ws_ref.append(["Slot Code", "Slot Name", "Std IN", "Grace Cut-off", "Std OUT", "Full Day", "EG <", "HD <", "Night Shift"])
    for c_i in range(1, 10):
        cell = ws_ref.cell(row=1, column=c_i)
        cell.fill = hdr_fill
        cell.font = hdr_font
    for s in sdefs:
        ws_ref.append([
            str(s.get("shift_code") or "").upper(),
            str(s.get("shift_name") or ""),
            hm(int(s.get("std_in") or 570)),
            hm(int(s.get("grace_upto") or 585)),
            hm(int(s.get("std_out") or 1080)),
            hm(int(s.get("full_day_mins") or 510)),
            hm(int(s.get("early_going_mins") or 360)),
            hm(int(s.get("half_day_mins") or 210)),
            "Yes" if int(s.get("is_night_shift") or 0) else "No",
        ])
    ws_ref.append(["WO", "Weekly Off (Overrides default Sun/2nd Sat)", "-", "-", "-", "-", "-", "-", "No"])
    for col_l, w in zip("ABCDEFGHI", (12, 28, 10, 13, 10, 10, 8, 8, 11)):
        ws_ref.column_dimensions[col_l].width = w

    if str(fmt).lower() == "matrix":
        ws.title = "Roster_Matrix"
        headers = ["Emp ID", "Employee Name", "Department"] + [
            dt_mod.date(yr, mo, d).strftime("%d-%b-%Y") for d in range(1, days_in_mo + 1)
        ]
        ws.append(headers)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=ci)
            c.fill = hdr_fill
            c.font = hdr_font
        for eid, nm, dept in emps:
            ws.append([str(eid), str(nm), str(dept)] + [""] * days_in_mo)
        ws.column_dimensions["A"].width = 11
        ws.column_dimensions["B"].width = 26
        ws.column_dimensions["C"].width = 18
        for d in range(days_in_mo):
            col_l = openpyxl.utils.get_column_letter(4 + d)
            ws.column_dimensions[col_l].width = 11
        max_r = max(50, len(emps) + 20)
        first_l = openpyxl.utils.get_column_letter(4)
        last_l = openpyxl.utils.get_column_letter(3 + days_in_mo)
        dv = DataValidation(type="list", formula1=f"=Time_Slot_Codes!$A$2:$A${len(sdefs) + 2}", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{first_l}2:{last_l}{max_r}")
    else:
        ws.title = "Roster_Date_Range"
        headers = ["Emp ID", "Employee Name", "From Date", "To Date", "Time Slot Code", "Weekly Off Day", "Remarks"]
        ws.append(headers)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=ci)
            c.fill = hdr_fill
            c.font = hdr_font
        d1 = dt_mod.date(yr, mo, 1).strftime("%d-%b-%Y")
        d2 = dt_mod.date(yr, mo, days_in_mo).strftime("%d-%b-%Y")
        for eid, nm, _dept in emps:
            ws.append([str(eid), str(nm), d1, d2, "", "", ""])
        for col_l, w in zip("ABCDEFG", (12, 26, 14, 14, 16, 16, 26)):
            ws.column_dimensions[col_l].width = w
        max_r = max(200, len(emps) + 50)
        dv_slot = DataValidation(type="list", formula1=f"=Time_Slot_Codes!$A$2:$A${len(sdefs) + 2}", allow_blank=True)
        ws.add_data_validation(dv_slot)
        dv_slot.add(f"E2:E{max_r}")
        dv_wo = DataValidation(type="list", formula1='"None,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday"', allow_blank=True)
        ws.add_data_validation(dv_wo)
        dv_wo.add(f"F2:F{max_r}")

    wb.save(out_path)
    return out_path


def _parse_roster_date(val) -> dt_mod.date | None:
    if isinstance(val, dt_mod.datetime):
        return val.date()
    if isinstance(val, dt_mod.date):
        return val
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%y", "%d-%B-%Y"):
        try:
            return dt_mod.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parse_shift_roster_excel(
    xlsx_path: str,
    valid_emp_ids: set[str] | None = None,
    valid_shift_codes: set[str] | None = None,
) -> dict[str, object]:
    """Auto-detect Format A (Date-Range) or Format B (Monthly Matrix) and parse roster rows."""
    wb, tmp_dir = _open_workbook_with_xls_support(xlsx_path, data_only=True)
    entries: list[dict[str, object]] = []
    errors: list[str] = []
    skipped_blanks = 0
    fmt_detected = "unknown"
    v_eids = {norm_id(e) for e in (valid_emp_ids or set())} if valid_emp_ids is not None else None
    v_codes = {str(c).strip().upper() for c in (valid_shift_codes or set())} | {"WO"} if valid_shift_codes is not None else None
    wd_map = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3, "friday": 4, "saturday": 5, "sunday": 6}

    try:
        ws = wb[wb.sheetnames[0]]
        for sname in wb.sheetnames:
            if sname.lower().startswith("roster"):
                ws = wb[sname]
                break
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            raise ValueError("Excel sheet is empty.")
        hdr = [str(c or "").strip() for c in rows[0]]
        hdr_l = [h.lower() for h in hdr]

        if "from date" in hdr_l and "to date" in hdr_l:
            fmt_detected = "range"
            ci_id = hdr_l.index("emp id") if "emp id" in hdr_l else 0
            ci_f = hdr_l.index("from date")
            ci_t = hdr_l.index("to date")
            ci_sc = next((i for i, h in enumerate(hdr_l) if "slot" in h or "shift" in h), 4)
            ci_wo = next((i for i, h in enumerate(hdr_l) if "weekly off" in h or h == "wo day"), -1)
            ci_rmk = next((i for i, h in enumerate(hdr_l) if "remark" in h), -1)

            for r_no, rv in enumerate(rows[1:], start=2):
                if not rv or len(rv) <= ci_id:
                    continue
                eid = norm_id(str(rv[ci_id] or ""))
                if not eid:
                    continue
                scode = str(rv[ci_sc] or "").strip().upper() if ci_sc < len(rv) else ""
                if not scode:
                    skipped_blanks += 1
                    continue
                d_from = _parse_roster_date(rv[ci_f]) if ci_f < len(rv) else None
                d_to = _parse_roster_date(rv[ci_t]) if ci_t < len(rv) else None
                if not d_from or not d_to or d_to < d_from:
                    errors.append(f"Row {r_no}: Invalid From/To date for Emp {eid}.")
                    continue
                if v_eids is not None and eid not in v_eids:
                    errors.append(f"Row {r_no}: Unknown Emp ID '{eid}'.")
                    continue
                if v_codes is not None and scode not in v_codes:
                    errors.append(f"Row {r_no}: Unknown Time Slot code '{scode}'.")
                    continue
                wo_raw = str(rv[ci_wo] or "").strip().lower() if (ci_wo >= 0 and ci_wo < len(rv)) else ""
                wo_wd = wd_map.get(wo_raw)
                rmk = str(rv[ci_rmk] or "").strip() if (ci_rmk >= 0 and ci_rmk < len(rv)) else ""
                cur_d = d_from
                while cur_d <= d_to:
                    eff_sc = "WO" if (wo_wd is not None and cur_d.weekday() == wo_wd) else scode
                    entries.append({
                        "emp_id": eid,
                        "roster_date": cur_d.strftime("%Y-%m-%d"),
                        "shift_code": eff_sc,
                        "remarks": rmk,
                    })
                    cur_d += dt_mod.timedelta(days=1)
        else:
            fmt_detected = "matrix"
            ci_id = hdr_l.index("emp id") if "emp id" in hdr_l else 0
            date_cols: list[tuple[int, dt_mod.date]] = []
            for ci, hval in enumerate(rows[0]):
                dt_c = _parse_roster_date(hval)
                if dt_c is not None:
                    date_cols.append((ci, dt_c))
            if not date_cols:
                raise ValueError("Could not detect Format A ('From Date'/'To Date') or Format B (date columns).")
            for r_no, rv in enumerate(rows[1:], start=2):
                if not rv or len(rv) <= ci_id:
                    continue
                eid = norm_id(str(rv[ci_id] or ""))
                if not eid:
                    continue
                if v_eids is not None and eid not in v_eids:
                    errors.append(f"Row {r_no}: Unknown Emp ID '{eid}'.")
                    continue
                for ci, dt_c in date_cols:
                    val = str(rv[ci] or "").strip().upper() if ci < len(rv) else ""
                    if not val:
                        skipped_blanks += 1
                        continue
                    if v_codes is not None and val not in v_codes:
                        errors.append(f"Row {r_no} ({dt_c.strftime('%d-%b')}): Invalid slot '{val}' for Emp {eid}.")
                        continue
                    entries.append({
                        "emp_id": eid,
                        "roster_date": dt_c.strftime("%Y-%m-%d"),
                        "shift_code": val,
                        "remarks": "Matrix upload",
                    })
    finally:
        wb.close()
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    return {
        "format_detected": fmt_detected,
        "entries": entries,
        "errors": errors,
        "skipped_blanks": skipped_blanks,
    }
