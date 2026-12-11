"""EFSR Excel ingestion, name/ID bridging, and attendance rule evaluation."""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

import openpyxl


_DATE_COL_RE = re.compile(r"^(\d{1,2}-[A-Za-z]{3}-\d{4})\s+(Auto|Actual|Task)$", re.IGNORECASE)
_KM_RE = re.compile(r"([-+]?\d+(?:\.\d+)?)")


def norm_name(s: object) -> str:
    """Normalize an employee name for case-insensitive matching."""
    if s is None:
        return ""
    return " ".join(str(s).strip().lower().split())


def _norm_id(s: object) -> str:
    """Normalize an employee ID (trim, strip whitespace, strip leading zeros)."""
    if s is None:
        return ""
    txt = str(s).strip()
    for ch in ("\xa0", "\n", "\r", "\t", " "):
        txt = txt.replace(ch, "")
    return txt.lstrip("0") or txt


def time_str_to_mins(t: str) -> int:
    """Convert 'HH:MM[:SS]' string to minutes since midnight, or -1 if empty/invalid."""
    if not t:
        return -1
    parts = str(t).strip().split(":")
    if len(parts) < 2:
        return -1
    try:
        hh = int(parts[0])
        mm = int(parts[1])
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return hh * 60 + mm
    except ValueError:
        pass
    return -1


def _parse_date(val: object) -> dt.date | None:
    """Parse a date cell (datetime, date, or YYYY-MM-DD / DD-MMM-YYYY string)."""
    if val is None:
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    txt = str(val).strip()
    if not txt:
        return None
    for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(txt[:19], fmt).date()
        except ValueError:
            continue
    return None


def _parse_int(val: object) -> int:
    """Parse an integer count from a cell, defaulting to 0."""
    if val is None or val == "":
        return 0
    try:
        return int(float(str(val).strip()))
    except (TypeError, ValueError):
        return 0


def _parse_km(val: object) -> float:
    """Parse numeric kilometers from e.g. '185.140 km'."""
    if val is None or val == "":
        return 0.0
    txt = str(val).replace(",", "").strip()
    m = _KM_RE.search(txt)
    return float(m.group(1)) if m else 0.0


def _fmt_time(val: object) -> str:
    """Format a time/datetime/string cell cleanly as HH:MM:SS."""
    if val is None or val == "":
        return ""
    if isinstance(val, dt.datetime):
        return val.strftime("%H:%M:%S")
    if isinstance(val, dt.time):
        return val.strftime("%H:%M:%S")
    return str(val).strip()


def _iter_rows(path: str | Path) -> tuple[list[str], list[tuple[object, ...]]]:
    """Read header row and data rows from the first sheet of an xlsx workbook."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        try:
            raw_hdr = next(it)
        except StopIteration:
            return [], []
        headers = [str(c).strip() if c is not None else "" for c in raw_hdr]
        rows = [row for row in it if any(c is not None and str(c).strip() != "" for c in row)]
        return headers, rows
    finally:
        wb.close()


@dataclass
class EFSRDayResult:
    """Evaluated EFSR day result for one employee on one date."""

    status: str
    raw_actual: str = ""
    allocated: int = 0
    performed: int = 0
    no_task_allocated: bool = False
    comment: str = ""
    check_in: str = ""
    check_out: str = ""
    tasks: list[str] = field(default_factory=list)
    distance_km: float = 0.0
    is_outstation: bool = False
    extra_days: float = 0.0


@dataclass
class EFSREmployeeData:
    """Aggregated EFSR data for a single employee."""

    emp_key: str
    emp_name: str = ""
    manager: str = ""
    days: dict[dt.date, dict[str, object]] = field(default_factory=dict)
    checkins: dict[dt.date, dict[str, str]] = field(default_factory=dict)
    tasks: dict[dt.date, list[str]] = field(default_factory=dict)
    leaves: dict[dt.date, dict[str, str]] = field(default_factory=dict)
    distances: dict[dt.date, float] = field(default_factory=dict)


@dataclass
class EFSRDataset:
    """Parsed and bridged data across all 5 EFSR Excel exports."""

    employees: dict[str, EFSREmployeeData] = field(default_factory=dict)
    year: int | None = None
    month: int | None = None
    name_to_key: dict[str, str] = field(default_factory=dict)

    def get_emp(self, emp_id: str, emp_name: str = "", essl_name: str = "") -> EFSREmployeeData | None:
        """Look up EFSR employee data by Master ID or normalized name (exact or first+last fallback)."""
        nid = _norm_id(emp_id)
        if nid and nid in self.employees:
            return self.employees[nid]
        for nm in (emp_name, essl_name):
            nn = norm_name(nm)
            if nn and nn in self.name_to_key:
                return self.employees.get(self.name_to_key[nn])
        for nm in (emp_name, essl_name):
            fl = _first_last_key(nm)
            if fl and fl in self.name_to_key:
                return self.employees.get(self.name_to_key[fl])
        return None


def _first_last_key(name: object) -> str:
    """Return 'first last' normalized key when a name has 2+ words."""
    parts = norm_name(name).split()
    return f"{parts[0]} {parts[-1]}" if len(parts) >= 2 else ""


def _build_master_name_map(
    master_map: dict[str, tuple[str, ...]],
) -> dict[str, str]:
    """Map normalized MIS and ESSL names (plus unambiguous first+last aliases) to Master Emp ID."""
    out: dict[str, str] = {}
    fl_candidates: dict[str, set[str]] = {}
    for eid, info in master_map.items():
        mis_name, _dept, essl_name = info[0], info[1], info[2]
        for nm in (mis_name, essl_name):
            nn = norm_name(nm)
            if nn and nn not in out:
                out[nn] = eid
            fl = _first_last_key(nm)
            if fl:
                fl_candidates.setdefault(fl, set()).add(eid)
    for fl, eids in fl_candidates.items():
        if len(eids) == 1 and fl not in out:
            out[fl] = next(iter(eids))
    return out


def load_efsr_dataset(
    efsr_paths: dict[str, str],
    master_map: dict[str, tuple[str, str, str, str, str, str]],
    log_cb: Callable[[str], None] | None = None,
) -> EFSRDataset:
    """Load and bridge up to 5 EFSR Excel export files into an EFSRDataset."""
    ds = EFSRDataset()
    master_name_to_id = _build_master_name_map(master_map)
    efsr_name_to_id: dict[str, str] = {}

    def _resolve_key(raw_id: object, name: object) -> str:
        nid = _norm_id(raw_id)
        nn = norm_name(name)
        if nid and nid in master_map:
            if nn:
                efsr_name_to_id[nn] = nid
            return nid
        if nn:
            if nn in efsr_name_to_id:
                return efsr_name_to_id[nn]
            if nn in master_name_to_id:
                return master_name_to_id[nn]
            return f"NAME:{nn}"
        return nid or "UNKNOWN"

    def _ensure_emp(key: str, name: str = "", manager: str = "") -> EFSREmployeeData:
        emp = ds.employees.get(key)
        if emp is None:
            emp = EFSREmployeeData(emp_key=key, emp_name=name, manager=manager)
            ds.employees[key] = emp
        else:
            if name and not emp.emp_name:
                emp.emp_name = name
            if manager and not emp.manager:
                emp.manager = manager
        nn = norm_name(name)
        if nn and nn not in ds.name_to_key:
            ds.name_to_key[nn] = key
        return emp

    # 1. Check-in / Check-out Transactions first (provides real Master employee_id bridge)
    ci_path = (efsr_paths.get("checkin") or "").strip()
    if ci_path and Path(ci_path).exists():
        headers, rows = _iter_rows(ci_path)
        idx = {h.lower(): i for i, h in enumerate(headers)}
        i_eid = idx.get("employee_id", -1)
        i_name = idx.get("name", -1)
        i_dt = idx.get("attendance_date", -1)
        i_in = idx.get("check_in_time", -1)
        i_out = idx.get("check_out_time", -1)
        i_dur = idx.get("duration", -1)
        i_mgr = idx.get("reporting_manager", -1)

        count = 0
        for row in rows:
            raw_eid = row[i_eid] if 0 <= i_eid < len(row) else None
            raw_name = str(row[i_name]).strip() if 0 <= i_name < len(row) and row[i_name] else ""
            d = _parse_date(row[i_dt] if 0 <= i_dt < len(row) else None)
            if not d:
                continue
            key = _resolve_key(raw_eid, raw_name)
            mgr = str(row[i_mgr]).strip() if 0 <= i_mgr < len(row) and row[i_mgr] else ""
            emp = _ensure_emp(key, raw_name, mgr)
            ci = _fmt_time(row[i_in] if 0 <= i_in < len(row) else None)
            co = _fmt_time(row[i_out] if 0 <= i_out < len(row) else None)
            dur = str(row[i_dur]).strip() if 0 <= i_dur < len(row) and row[i_dur] else ""

            prev = emp.checkins.get(d)
            if prev is None:
                emp.checkins[d] = {"in": ci, "out": co, "duration": dur}
            else:
                if ci and (not prev["in"] or ci < prev["in"]):
                    prev["in"] = ci
                if co and (not prev["out"] or co > prev["out"]):
                    prev["out"] = co
                if dur and not prev["duration"]:
                    prev["duration"] = dur
            count += 1
        if log_cb:
            log_cb(f"EFSR Check-in/Out loaded: {count} transaction(s)")

    # 2. Attendance Report (Actual / Auto / Task)
    att_path = (efsr_paths.get("attendance") or "").strip()
    if att_path and Path(att_path).exists():
        headers, rows = _iter_rows(att_path)
        idx = {h.lower(): i for i, h in enumerate(headers)}
        i_emp = idx.get("employee", 1 if len(headers) > 1 else -1)
        i_mgr = idx.get("reporting manager", 2 if len(headers) > 2 else -1)
        i_type = idx.get("type", 3 if len(headers) > 3 else -1)

        date_cols: list[tuple[int, dt.date, str]] = []
        for col_i, h in enumerate(headers):
            m = _DATE_COL_RE.match(h.strip())
            if m:
                d = _parse_date(m.group(1))
                if d:
                    date_cols.append((col_i, d, m.group(2).lower()))
                    if ds.year is None:
                        ds.year, ds.month = d.year, d.month

        emp_rows = 0
        for row in rows:
            emp_name = str(row[i_emp]).strip() if 0 <= i_emp < len(row) and row[i_emp] else ""
            if not emp_name:
                continue
            row_type = str(row[i_type]).strip().lower() if 0 <= i_type < len(row) and row[i_type] else ""
            mgr = str(row[i_mgr]).strip() if 0 <= i_mgr < len(row) and row[i_mgr] else ""
            key = _resolve_key("", emp_name)
            emp = _ensure_emp(key, emp_name, mgr)
            emp_rows += 1

            for col_i, d, kind in date_cols:
                if col_i >= len(row):
                    continue
                val = row[col_i]
                day_info = emp.days.setdefault(d, {"actual": "", "allocated": 0, "performed": 0})
                if row_type == "attendance":
                    if kind == "actual" and val is not None:
                        day_info["actual"] = str(val).strip()
                    elif kind == "task":
                        day_info["performed"] = _parse_int(val)
                elif row_type == "planning":
                    if kind == "auto":
                        day_info["allocated"] = _parse_int(val)
        if log_cb:
            log_cb(f"EFSR Attendance Report loaded: {emp_rows} row(s), {len(date_cols)//3} date(s)")

    # 3. User-wise Tasks Worked on
    tasks_path = (efsr_paths.get("tasks") or "").strip()
    if tasks_path and Path(tasks_path).exists():
        headers, rows = _iter_rows(tasks_path)
        idx = {h.lower(): i for i, h in enumerate(headers)}
        i_by = idx.get("worked_by", -1)
        i_dt = idx.get("worked_on_date", -1)
        i_name = idx.get("task_name", -1)
        i_type = idx.get("m_task_type", -1)
        i_stat = idx.get("m_task_status", -1)
        i_store = idx.get("store_name", -1)
        i_rem = idx.get("remark", -1)

        t_count = 0
        for row in rows:
            emp_name = str(row[i_by]).strip() if 0 <= i_by < len(row) and row[i_by] else ""
            d = _parse_date(row[i_dt] if 0 <= i_dt < len(row) else None)
            if not emp_name or not d:
                continue
            key = _resolve_key("", emp_name)
            emp = _ensure_emp(key, emp_name)
            t_name = str(row[i_name]).strip() if 0 <= i_name < len(row) and row[i_name] else ""
            t_type = str(row[i_type]).strip() if 0 <= i_type < len(row) and row[i_type] else ""
            t_stat = str(row[i_stat]).strip() if 0 <= i_stat < len(row) and row[i_stat] else ""
            store = str(row[i_store]).strip() if 0 <= i_store < len(row) and row[i_store] else ""
            rem = str(row[i_rem]).strip() if 0 <= i_rem < len(row) and row[i_rem] else ""

            parts = [p for p in (t_name or t_type, store, t_stat) if p]
            desc = " - ".join(parts) if parts else "Task"
            if rem:
                desc += f" ({rem})"
            emp.tasks.setdefault(d, []).append(desc)
            t_count += 1
        if log_cb:
            log_cb(f"EFSR Tasks loaded: {t_count} task record(s)")

    # 4. HR - Leave Approval
    leave_path = (efsr_paths.get("leave") or "").strip()
    if leave_path and Path(leave_path).exists():
        headers, rows = _iter_rows(leave_path)
        idx = {h.lower(): i for i, h in enumerate(headers)}
        i_emp = idx.get("employee_name", -1)
        i_dt = idx.get("leave_applied_date", -1)
        i_type = idx.get("attendance_type", -1)
        i_stat = idx.get("approval_status", -1)
        i_rem = idx.get("remark", -1)
        i_rsn = idx.get("reason", -1)
        i_mgr = idx.get("manager_name", -1)

        l_count = 0
        for row in rows:
            emp_name = str(row[i_emp]).strip() if 0 <= i_emp < len(row) and row[i_emp] else ""
            d = _parse_date(row[i_dt] if 0 <= i_dt < len(row) else None)
            if not emp_name or not d:
                continue
            key = _resolve_key("", emp_name)
            emp = _ensure_emp(key, emp_name)
            emp.leaves[d] = {
                "type": str(row[i_type]).strip() if 0 <= i_type < len(row) and row[i_type] else "",
                "status": str(row[i_stat]).strip() if 0 <= i_stat < len(row) and row[i_stat] else "",
                "remark": str(row[i_rem]).strip() if 0 <= i_rem < len(row) and row[i_rem] else "",
                "reason": str(row[i_rsn]).strip() if 0 <= i_rsn < len(row) and row[i_rsn] else "",
                "manager": str(row[i_mgr]).strip() if 0 <= i_mgr < len(row) and row[i_mgr] else "",
            }
            l_count += 1
        if log_cb:
            log_cb(f"EFSR Leave Approvals loaded: {l_count} record(s)")

    # 5. HR - Distance Travelled by Employees
    dist_path = (efsr_paths.get("distance") or "").strip()
    if dist_path and Path(dist_path).exists():
        headers, rows = _iter_rows(dist_path)
        idx = {h.lower(): i for i, h in enumerate(headers)}
        i_emp = idx.get("user_name", -1)
        i_dt = idx.get("date", -1)
        i_dist = idx.get("total_distance", -1)

        d_count = 0
        for row in rows:
            emp_name = str(row[i_emp]).strip() if 0 <= i_emp < len(row) and row[i_emp] else ""
            d = _parse_date(row[i_dt] if 0 <= i_dt < len(row) else None)
            if not emp_name or not d:
                continue
            key = _resolve_key("", emp_name)
            emp = _ensure_emp(key, emp_name)
            km = _parse_km(row[i_dist] if 0 <= i_dist < len(row) else 0)
            emp.distances[d] = emp.distances.get(d, 0.0) + km
            d_count += 1
        if log_cb:
            log_cb(f"EFSR Distance records loaded: {d_count} record(s)")

    return ds


def evaluate_efsr_day(
    emp_data: EFSREmployeeData,
    d: dt.date,
    is_wo_or_ph: bool = False,
) -> EFSRDayResult:
    """Evaluate all EFSR rules for one employee on one date."""
    day_info = emp_data.days.get(d, {})
    raw_actual = str(day_info.get("actual", "") or "").strip()
    allocated = int(day_info.get("allocated", 0) or 0)
    performed = int(day_info.get("performed", 0) or 0)

    # Normalize trailing '*' (e.g. P* -> P, HD* -> HD, A* -> A) and map QD -> HD
    clean_actual = raw_actual.rstrip("*").strip().upper()
    if clean_actual == "QD":
        clean_actual = "HD"
    if not clean_actual:
        clean_actual = "A"

    ci_info = emp_data.checkins.get(d, {})
    ci = ci_info.get("in", "")
    co = ci_info.get("out", "")
    leave_info = emp_data.leaves.get(d, {})
    tasks = list(emp_data.tasks.get(d, []))
    km = emp_data.distances.get(d, 0.0)

    status = clean_actual
    no_task_alloc = False
    notes: list[str] = []

    # Rule 10: Distance Travelled (>160 km => Outstation +0.5 extra day, 0<km<160 => Local +1.0 extra day)
    # Placed first so Local / Outstation appears at the top left of the comment.
    is_outstation = False
    extra_days = 0.0
    if km > 160.0:
        is_outstation = True
        extra_days = 0.5
        notes.append(f"Outstation ({km:.2f} km > 160 km: +0.5 extra day)")
    elif 0.0 < km < 160.0:
        extra_days = 1.0
        notes.append(f"Local ({km:.2f} km < 160 km: +1.0 extra day)")
    elif km == 160.0:
        notes.append("Local (160.00 km)")

    if ci or co:
        time_parts = []
        if ci:
            time_parts.append(f"In: {ci}")
        if co:
            time_parts.append(f"Out: {co}")
        notes.append(" | ".join(time_parts))

    # Rule 6: CIN -> Check Out missing comment required with check-in time
    if status == "CIN":
        if ci:
            notes.append(f"Check out missing (Check-in: {ci})")
        else:
            notes.append("Check out missing")

    # Rule 5 & 7: L_NA (Leave approval pending) & L (EFSR Approved Leave)
    if status == "L_NA":
        l_parts = ["Leave approval pending"]
        if leave_info:
            for k in ("reason", "remark", "manager"):
                if leave_info.get(k):
                    l_parts.append(f"{k.title()}: {leave_info[k]}")
        notes.append(" | ".join(l_parts))
    elif status == "L":
        l_parts = ["EFSR Approved Leave"]
        if leave_info:
            for k in ("reason", "remark", "manager"):
                if leave_info.get(k):
                    l_parts.append(f"{k.title()}: {leave_info[k]}")
        notes.append(" | ".join(l_parts))

    # Rule 3 & 4: Task allocation vs task performed
    non_task_statuses = {"A", "WO", "PH", "L", "L_NA", "LR", "HD_NA", "CIN"}
    if status not in non_task_statuses:
        if allocated > 0 and performed == 0:
            status = "P-NT"
            notes.append(f"No task check in and out found (Allocated: {allocated}, Performed: 0)")
        elif allocated == 0 and performed == 0:
            no_task_alloc = True
            notes.append("No task allocated")

    # Rule 9: Working on PH / WO -> put all tasks in comment;
    # if NOT working on WO/PH (no check-in/out and no tasks), keep WO/PH comment empty.
    is_woph_day = is_wo_or_ph or clean_actual in ("WO", "PH")
    if is_woph_day:
        if tasks:
            notes.append("WO/PH Tasks: " + "; ".join(tasks))
        elif not ci and not co and status in ("WO", "PH"):
            notes.clear()
    elif tasks:
        notes.append(f"Tasks ({len(tasks)}): " + "; ".join(tasks[:5]) + (" ..." if len(tasks) > 5 else ""))

    return EFSRDayResult(
        status=status,
        raw_actual=raw_actual,
        allocated=allocated,
        performed=performed,
        no_task_allocated=no_task_alloc,
        comment="\n".join(notes),
        check_in=ci,
        check_out=co,
        tasks=tasks,
        distance_km=km,
        is_outstation=is_outstation,
        extra_days=extra_days,
    )
