"""Persistent JSON configuration for AttendanceGen (policy, exclusions, public holidays)."""

from __future__ import annotations

import base64
import ctypes
import ctypes.wintypes as wintypes
import json
import os
import shutil
import sys
from dataclasses import dataclass, field
from pathlib import Path

from version import APP_VERSION


def _dpapi_protect(plain: str) -> str:
    """Encrypt a secret string using Windows DPAPI (CurrentUser scope). Returns 'dpapi:<b64>'."""
    if not plain:
        return ""
    if plain.startswith("dpapi:"):
        return plain
    if os.name != "nt":
        return plain
    try:
        class _BLOB(ctypes.Structure):
            _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

        raw = plain.encode("utf-8")
        buf = ctypes.create_string_buffer(raw, len(raw))
        in_blob = _BLOB(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
        out_blob = _BLOB()
        if ctypes.windll.crypt32.CryptProtectData(ctypes.byref(in_blob), "AttendanceGen", None, None, None, 0, ctypes.byref(out_blob)):
            try:
                enc = ctypes.string_at(out_blob.pbData, out_blob.cbData)
                return "dpapi:" + base64.b64encode(enc).decode("ascii")
            finally:
                ctypes.windll.kernel32.LocalFree(out_blob.pbData)
    except Exception:
        pass
    return plain


def _dpapi_unprotect(stored: str) -> str:
    """Decrypt a 'dpapi:<b64>' secret string using Windows DPAPI."""
    if not stored or not stored.startswith("dpapi:"):
        return stored or ""
    if os.name != "nt":
        return ""
    try:
        class _BLOB(ctypes.Structure):
            _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

        enc = base64.b64decode(stored[6:].encode("ascii"))
        buf = ctypes.create_string_buffer(enc, len(enc))
        in_blob = _BLOB(len(enc), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
        out_blob = _BLOB()
        if ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(in_blob), None, None, None, None, 0, ctypes.byref(out_blob)):
            try:
                return ctypes.string_at(out_blob.pbData, out_blob.cbData).decode("utf-8")
            finally:
                ctypes.windll.kernel32.LocalFree(out_blob.pbData)
    except Exception:
        return ""
    return ""


@dataclass
class PolicyConfig:
    """Late-mark, working-hours, and mail policy with persistent lists."""

    std_in: int = 570        # 09:30
    grace_upto: int = 585    # 09:45
    grace_max: int = 3
    full_day_mins: int = 510       # 08:30
    half_day_mins: int = 210       # 03:30 (below -> Absent)
    early_going_mins: int = 360    # 06:00 (below -> Half Day)
    wo_ph_full_day_mins: int = 420 # 07:00
    exclude_ids: dict[str, str] = field(default_factory=dict)
    dept_rules: dict[str, dict[str, object]] = field(default_factory=dict)
    type_rules: dict[str, dict[str, object]] = field(default_factory=dict)
    emp_rules: dict[str, dict[str, object]] = field(default_factory=dict)
    custom_left_ids: dict[str, str] = field(default_factory=dict)
    reactivated_ids: set[str] = field(default_factory=set)
    custom_master: dict[str, tuple[str, ...]] = field(default_factory=dict)
    emp_emails: dict[str, str] = field(default_factory=dict)
    public_holidays: list[str] = field(default_factory=list)  # YYYY-MM-DD
    status_colors: dict[str, str] = field(default_factory=dict)  # code -> RRGGBB hex
    mail_settings: dict[str, object] = field(default_factory=dict)
    last_session: dict[str, object] = field(default_factory=dict)
    extra_json: dict[str, object] = field(default_factory=dict)


def _parse_rule_dict(raw: object) -> dict[str, dict[str, object]]:
    """Parse dept/type/employee rule mappings from JSON."""
    parsed: dict[str, dict[str, object]] = {}
    if not isinstance(raw, dict):
        return parsed
    for key, vals in raw.items():
        k_str = str(key).strip()
        if not k_str or not isinstance(vals, dict):
            continue
        entry: dict[str, object] = {}
        if "std_in" in vals and vals["std_in"] is not None:
            s_in = int(vals["std_in"])
            g_up = int(vals.get("grace_upto", s_in))
            if 1 <= s_in <= 1439 and s_in <= g_up <= 1439:
                entry["std_in"] = s_in
                entry["grace_upto"] = g_up
        if "no_late" in vals:
            entry["no_late"] = bool(vals.get("no_late", False))
        for fld in ("full_day_mins", "half_day_mins", "early_going_mins"):
            if fld in vals and vals[fld] is not None:
                v = int(vals[fld])
                if 30 <= v <= 1440:
                    entry[fld] = v
        sat_mode = str(vals.get("sat_wo_mode", "")).strip().lower()
        if sat_mode in ("default", "all_sat", "no_sat"):
            entry["sat_wo_mode"] = sat_mode
        if entry:
            parsed[k_str] = entry
    return parsed


def config_path() -> Path:
    """Return the user config file path under %APPDATA%\\AttenGen."""
    appdata = os.environ.get("APPDATA") or str(Path.home())
    return Path(appdata) / "AttenGen" / "config.json"


def _legacy_config_candidates() -> list[Path]:
    """Return possible legacy local config.json paths (LocalAppData, exe dir, cwd)."""
    cands: list[Path] = []
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        cands.append(Path(local_app) / "AttenGen" / "config.json")
    if getattr(sys, "frozen", False):
        cands.append(Path(sys.executable).resolve().parent / "config.json")
    cands.append(Path(__file__).resolve().parent / "config.json")
    return cands


def policy_from_dict(data: object) -> PolicyConfig:
    """Build a PolicyConfig from a JSON-compatible dictionary."""
    cfg = PolicyConfig()
    if not isinstance(data, dict):
        return cfg
    try:
        std_in = int(data.get("std_in", 570))
        grace_upto = int(data.get("grace_upto", 585))
        grace_max = int(data.get("grace_max", 3))
        if 1 <= std_in <= 1439:
            cfg.std_in = std_in
        if cfg.std_in <= grace_upto <= 1439:
            cfg.grace_upto = grace_upto
        else:
            cfg.grace_upto = max(cfg.std_in, 585)
        if 0 <= grace_max <= 31:
            cfg.grace_max = grace_max

        fd = int(data.get("full_day_mins", 510))
        hd = int(data.get("half_day_mins", 210))
        eg = int(data.get("early_going_mins", 360))
        woph = int(data.get("wo_ph_full_day_mins", 420))
        if 60 <= fd <= 1440:
            cfg.full_day_mins = fd
        if 30 <= hd <= cfg.full_day_mins:
            cfg.half_day_mins = hd
        if cfg.half_day_mins <= eg <= cfg.full_day_mins:
            cfg.early_going_mins = eg
        if 60 <= woph <= 1440:
            cfg.wo_ph_full_day_mins = woph

        excl = data.get("exclude_ids", {})
        if isinstance(excl, dict):
            cfg.exclude_ids = {str(k): str(v) for k, v in excl.items() if str(k).strip()}

        cfg.dept_rules = _parse_rule_dict(data.get("dept_rules", {}))
        cfg.type_rules = _parse_rule_dict(data.get("type_rules", {}))
        cfg.emp_rules = _parse_rule_dict(data.get("emp_rules", {}))

        c_left = data.get("custom_left_ids", {})
        if isinstance(c_left, dict):
            cfg.custom_left_ids = {str(k): str(v) for k, v in c_left.items() if str(k).strip()}
        c_mst = data.get("custom_master", {})
        if isinstance(c_mst, dict):
            parsed_mst: dict[str, tuple[str, ...]] = {}
            for k, v in c_mst.items():
                if isinstance(v, (list, tuple)) and len(v) >= 6:
                    reg = str(v[6]).strip() if len(v) >= 7 else ""
                    base_loc = str(v[7]).strip() if len(v) >= 8 else ""
                    co_app = str(v[8]).strip() if len(v) >= 9 else ""
                    scheme = str(v[9]).strip() if len(v) >= 10 else ""
                    parsed_mst[str(k)] = (
                        str(v[0]), str(v[1]), str(v[2]), str(v[3]), str(v[4]), str(v[5]),
                        reg, base_loc, co_app, scheme,
                    )
            cfg.custom_master = parsed_mst

        emails = data.get("emp_emails", {})
        if isinstance(emails, dict):
            cfg.emp_emails = {str(k).strip(): str(v).strip() for k, v in emails.items() if str(k).strip() and str(v).strip()}

        phs = data.get("public_holidays", [])
        if isinstance(phs, list):
            cfg.public_holidays = sorted({str(x).strip() for x in phs if str(x).strip()})
        sc = data.get("status_colors", {})
        if isinstance(sc, dict):
            parsed_sc: dict[str, str] = {}
            for k, v in sc.items():
                hx = str(v).strip().lstrip("#").upper()
                if len(hx) == 6 and all(ch in "0123456789ABCDEF" for ch in hx):
                    parsed_sc[str(k).strip().upper()] = hx
            cfg.status_colors = parsed_sc
        ms = data.get("mail_settings", {})
        if isinstance(ms, dict):
            cfg.mail_settings = dict(ms)
        ls = data.get("last_session", {})
        if isinstance(ls, dict):
            cfg.last_session = dict(ls)
        known_keys = {
            "std_in", "grace_upto", "grace_max", "full_day_mins", "half_day_mins",
            "early_going_mins", "wo_ph_full_day_mins", "exclude_ids", "dept_rules",
            "type_rules", "emp_rules", "custom_left_ids", "reactivated_ids", "custom_master",
            "emp_emails", "public_holidays", "status_colors", "mail_settings", "last_session",
        }
        r_ids = data.get("reactivated_ids", [])
        if isinstance(r_ids, list):
            cfg.reactivated_ids = {str(x).strip().upper() for x in r_ids if str(x).strip()}
        cfg.extra_json = {k: v for k, v in data.items() if k not in known_keys}
    except Exception:
        return PolicyConfig()
    return cfg


def policy_to_dict(cfg: PolicyConfig) -> dict[str, object]:
    """Serialize a PolicyConfig to a JSON-compatible dictionary, preserving unknown keys and encrypting SMTP password."""
    mail_out = dict(cfg.mail_settings) if isinstance(cfg.mail_settings, dict) else {}
    if mail_out.get("password"):
        mail_out["password_dpapi"] = _dpapi_protect(str(mail_out["password"]))
        mail_out.pop("password", None)
    out: dict[str, object] = dict(cfg.extra_json) if cfg.extra_json else {}
    out.update({
        "std_in": cfg.std_in,
        "grace_upto": cfg.grace_upto,
        "grace_max": cfg.grace_max,
        "full_day_mins": cfg.full_day_mins,
        "half_day_mins": cfg.half_day_mins,
        "early_going_mins": cfg.early_going_mins,
        "wo_ph_full_day_mins": cfg.wo_ph_full_day_mins,
        "exclude_ids": cfg.exclude_ids,
        "dept_rules": cfg.dept_rules,
        "type_rules": cfg.type_rules,
        "emp_rules": cfg.emp_rules,
        "custom_left_ids": cfg.custom_left_ids,
        "reactivated_ids": sorted(cfg.reactivated_ids),
        "custom_master": {k: list(v) for k, v in cfg.custom_master.items()},
        "emp_emails": cfg.emp_emails,
        "public_holidays": sorted(set(cfg.public_holidays)),
        "status_colors": cfg.status_colors,
        "mail_settings": mail_out,
        "last_session": cfg.last_session,
    })
    return out


def load_config(cfg_file: Path | None = None) -> PolicyConfig:
    """Load config from %APPDATA%\\AttenGen\\config.json, migrating from legacy local paths if needed."""
    p = cfg_file or config_path()
    try:
        if not p.exists() and cfg_file is None:
            for cand in _legacy_config_candidates():
                if cand != p and cand.exists():
                    p.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(cand, p)
                    break
        if not p.exists():
            return PolicyConfig()
        data = json.loads(p.read_text(encoding="utf-8"))
        cfg = policy_from_dict(data)
        if isinstance(cfg.mail_settings, dict):
            dp = str(cfg.mail_settings.get("password_dpapi") or "")
            if dp:
                cfg.mail_settings["password"] = _dpapi_unprotect(dp)
                cfg.mail_settings.pop("password_dpapi", None)
        return cfg
    except Exception:
        return PolicyConfig()


def save_config(cfg: PolicyConfig, cfg_file: Path | None = None) -> None:
    """Persist config to %APPDATA%\\AttenGen\\config.json with one-time pre-version backup."""
    payload = policy_to_dict(cfg)
    p = cfg_file or config_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    if p.exists():
        bkp_dir = p.parent / "backups"
        bkp_file = bkp_dir / f"config_pre_v{APP_VERSION}.json"
        if not bkp_file.exists():
            try:
                bkp_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(p, bkp_file)
            except Exception:
                pass
    p.write_text(json.dumps(payload, indent=2), encoding="utf-8")
