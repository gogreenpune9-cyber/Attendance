"""Desktop GUI for AttendanceGen (standalone .exe)."""

from __future__ import annotations

import calendar
import ctypes
import datetime as dt_mod
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import urllib.request
import webbrowser
from pathlib import Path
from tkinter import colorchooser, filedialog, font as tkfont, messagebox, scrolledtext, ttk

from version import APP_VERSION

from attendance_db import (
    ALL_APP_PERMISSIONS,
    acquire_action_lock,
    add_comp_off,
    add_deviation,
    add_hr_lookup_value,
    archive_db_conflicts,
    assign_company_in_master_db,
    authenticate_app_user,
    calc_loan_emi,
    create_app_user,
    create_candidate_onboarding_invite,
    create_company,
    create_salary_loan,
    db_path,
    default_permissions_for_role,
    delete_app_user,
    delete_candidate_onboarding_submission,
    delete_company,
    delete_comp_offs,
    delete_deviations,
    delete_hr_employee_document,
    delete_hr_review_form,
    delete_master_employees_db,
    delete_salary_loan,
    delete_salary_loan_payment,
    detect_nextcloud_db_conflicts,
    export_db_bundle,
    extract_app_release_exe,
    foreclose_salary_loan,
    generate_loan_amortization_schedule,
    backup_database_snapshot,
    calc_internship_end_date,
    delete_salary_loan_emi_override,
    get_active_loans_for_employee,
    get_candidate_onboarding_by_token,
    get_comp_off_summary,
    get_company_codes,
    get_db_dir_setting,
    get_db_left_ids,
    get_due_internship_completions,
    get_due_reviews_and_confirmations,
    get_effective_loan_emi,
    get_employee_loan_summary,
    get_ff_settlement_checklist,
    get_final_attendance_snapshot_meta,
    get_hr_employee_document_blob,
    get_hr_lookup_options,
    get_hr_mail_action_state,
    get_hr_master_detail,
    get_hr_review_form_blob,
    get_hr_review_form_counts,
    get_latest_app_release_meta,
    get_mirror_db_setting,
    get_salary_loan,
    get_salary_loan_alerts,
    HR_DOCUMENT_TYPES,
    has_admin_user,
    has_app_users,
    has_loan_payment_for_month,
    import_db_bundle,
    is_month_locked,
    list_admin_audit_logs,
    list_app_users,
    list_candidate_onboarding_submissions,
    mark_candidate_onboarding_status,
    submit_candidate_onboarding,
    list_companies,
    list_comp_offs,
    list_deviations,
    list_employee_transfers,
    list_hr_employee_documents,
    list_hr_master_details,
    list_hr_review_forms,
    list_locked_months,
    list_salary_loan_emi_overrides,
    list_salary_loan_payments,
    list_salary_loans,
    list_sent_emails,
    list_skipped_generation_employees,
    lock_month,
    log_admin_action,
    log_app_error,
    log_sent_email,
    mark_deviations_complete,
    mark_employee_active_db,
    mark_employee_left_db,
    mask_pii_value,
    parse_permissions_str,
    post_monthly_loan_deductions,
    publish_app_release_to_db,
    query_final_attendance_summary,
    recalculate_all_salary_loans,
    record_employee_transfer,
    record_salary_loan_payment,
    release_action_lock,
    remove_skipped_generation_employees,
    reset_app_user_password,
    save_hr_employee_document,
    save_hr_review_form,
    set_app_user_active,
    set_db_dir_setting,
    set_hr_mail_action_state,
    list_region_managers,
    set_mirror_db_setting,
    set_region_manager,
    set_salary_loan_emi_override,
    sync_regional_manager_to_employees,
    topup_or_reschedule_salary_loan,
    update_salary_loan,
    update_salary_loan_payment,
    sync_db_safe,
    sync_deviations_from_attendance,
    undo_last_salary_loan_payment,
    unlock_month,
    update_app_user,
    update_attendance_comment,
    update_deviation_note,
    update_hr_review_status,
    bulk_upsert_shift_roster,
    delete_shift_definition,
    delete_shift_roster_range,
    list_shift_definitions,
    list_shift_roster,
    seed_default_shift_definitions,
    upsert_shift_definition,
    upsert_hr_master_details,
    version_tuple,
)
from attendance_engine import (
    ACTIVE_SCHEMES,
    ALL_STATUS_CODES,
    CUSTOM_EMP_REPORT_FIELDS,
    STATUS_COLORS,
    add_employee_to_sheet,
    apply_leave_or_override,
    attach_employee_dropdown_sheet,
    auto_utilise_comp_offs,
    build_confirmation_list_email,
    build_review_due_email,
    delete_employees_from_finalised_excel,
    download_bulk_employee_template,
    download_bulk_leave_template,
    export_admin_audit_logs_excel,
    export_shift_roster_template,
    parse_shift_roster_excel,
    export_comp_off_report,
    export_company_mapping_excel,
    export_custom_employee_master_report,
    export_employee_statement,
    export_final_attendance_from_db,
    export_hr_due_list_excel,
    export_hr_master_template,
    export_hr_master_workbook,
    export_master_and_left,
    fetch_efsr_from_portal,
    fmt_dmy,
    generate_attendance,
    generate_hr_review_form_pdf,
    generate_payroll_summary,
    generate_personal_data_form_pdf,
    generate_personal_data_forms_from_excel,
    get_employee_email,
    get_status_colors,
    hm,
    import_comp_off_excel,
    import_company_mapping_excel,
    import_hr_master_workbook,
    import_register_to_db,
    invalidate_master_cache,
    is_left_id,
    list_available_months,
    list_backup_snapshots,
    load_sheet_employees,
    load_sheet_employees_multi,
    mark_employees_left,
    merged_master,
    norm_id,
    parse_date_list,
    parse_dmy_to_iso,
    parse_family_details_rows,
    parse_hm,
    parse_months_input,
    process_bulk_employee_file,
    process_bulk_leave_file,
    query_db_for_emails,
    read_register_records_for_review,
    restore_master_extra_from_db,
    rollback_finalised_backup,
    run_preflight_check,
    scan_attendance_for_emails,
    scan_form_j_unassigned,
    scan_pending_comp_off_targets,
    send_attendance_emails,
    send_hr_digest_email,
    sync_master_to_db,
    update_employee_details,
    update_finalised_attendance,
    upload_final_attendance_to_db,
)
from config_store import PolicyConfig, load_config, save_config
from master_data import LEFT_DATA

THEMES: dict[str, dict[str, str]] = {
    "light": {
        "bg_app": "#F8FAFC",
        "bg_card": "#FFFFFF",
        "bg_header": "#FFFFFF",
        "bg_sidebar": "#0F172A",
        "bg_sidebar_hover": "#1E293B",
        "border": "#E2E8F0",
        "text_main": "#0F172A",
        "text_muted": "#64748B",
        "sec_bg": "#F1F5F9",
        "sec_hover": "#E2E8F0",
        "tree_head": "#F1F5F9",
        "tree_head_fg": "#334155",
        "entry_bg": "#FFFFFF",
        "kpi_bg": "#FFFFFF",
    },
    "dark": {
        "bg_app": "#0B1120",
        "bg_card": "#111827",
        "bg_header": "#111827",
        "bg_sidebar": "#070B14",
        "bg_sidebar_hover": "#1E293B",
        "border": "#1F2937",
        "text_main": "#F1F5F9",
        "text_muted": "#94A3B8",
        "sec_bg": "#1E293B",
        "sec_hover": "#334155",
        "tree_head": "#1E293B",
        "tree_head_fg": "#E2E8F0",
        "entry_bg": "#0F172A",
        "kpi_bg": "#111827",
    },
}

# Modern SaaS Slate + Indigo Palette (defaults to Light; dynamically updated by theme toggle)
BG_APP = THEMES["light"]["bg_app"]
BG_CARD = THEMES["light"]["bg_card"]
BG_HEADER = THEMES["light"]["bg_header"]
BG_SIDEBAR = THEMES["light"]["bg_sidebar"]
BG_SIDEBAR_HOVER = THEMES["light"]["bg_sidebar_hover"]
BORDER_COL = THEMES["light"]["border"]
TEXT_MAIN = THEMES["light"]["text_main"]
TEXT_MUTED = THEMES["light"]["text_muted"]
ACCENT = "#4F46E5"
ACCENT_HOVER = "#4338CA"
SEC_BG = THEMES["light"]["sec_bg"]
SEC_HOVER = THEMES["light"]["sec_hover"]
DANGER = "#E11D48"
DANGER_HOVER = "#BE123C"
TEAL_ACCENT = "#0F766E"
EMERALD_ACCENT = "#10B981"


CHECK_ON = "\u2611"
CHECK_OFF = "\u2610"


def _enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
    except Exception:
        pass


class AttendanceApp(tk.Tk):
    def __init__(self) -> None:
        _enable_dpi_awareness()
        super().__init__()
        try:
            _run_exe = Path(sys.executable) if getattr(sys, "frozen", False) else Path(__file__).resolve()
            _bld_dt = dt_mod.datetime.fromtimestamp(_run_exe.stat().st_mtime).strftime("%d-%b-%Y")
            _src_tag = f"{_run_exe.parent.name} • {_bld_dt}"
        except Exception:
            _src_tag = ""
        self.title(f"AttendanceGen v{APP_VERSION}" + (f"  [{_src_tag}]" if _src_tag else ""))
        self.geometry("1180x760")
        self.minsize(1050, 680)
        self.configure(bg=BG_APP)
        try:
            self.state("zoomed")
        except tk.TclError:
            pass

        self.policy: PolicyConfig = load_config()
        try:
            if restore_master_extra_from_db(self.policy) > 0:
                save_config(self.policy)
            sync_master_to_db(self.policy)
        except Exception:
            pass
        self.sheet_employees: list[tuple[str, int, str, str, str, str]] = []
        self.filtered_sheet_employees: list[tuple[str, int, str, str, str, str]] = []
        self.lv_checked_rows: set[str] = set()
        self.mst_checked_ids: set[str] = set()
        self.co_checked_ids: set[int] = set()
        self._lv_search_after: str | None = None
        self._mst_search_after: str | None = None
        self._mail_search_after: str | None = None
        self._active_modal: tk.Toplevel | None = None
        self.bind("<Unmap>", self._on_root_unmap)
        self.bind("<Map>", self._on_root_map)

        self.theme_mode: str = str((self.policy.last_session or {}).get("theme") or "light").lower()
        if self.theme_mode not in THEMES:
            self.theme_mode = "light"
        self._themed_canvases: list[tk.Canvas] = []
        self._themed_shells: list[tk.Frame] = []
        self._themed_headers: list[tk.Frame] = []
        self._themed_borders: list[tk.Frame] = []
        self._themed_hdr_labels: list[tuple[tk.Label, str]] = []
        self._kpi_widgets: list[tuple[tk.Frame, tk.Frame, tk.Label, tk.Label]] = []
        self._setup_styles()
        self.current_user: dict[str, object] | None = None
        self._login_aborted = False
        if has_app_users():
            self.withdraw()
            if not self._prompt_login_gate():
                self._login_aborted = True
                self.destroy()
                return
            self.deiconify()
        self._build_ui()
        self._is_busy = False
        self._dismissed_update_sig: tuple[str, str] | None = None
        self.protocol("WM_DELETE_WINDOW", self._on_app_close)
        self.after(2500, self._startup_archive_db_conflicts)
        self.after(180000, self._periodic_update_sync_poll)

    def _cur_theme(self) -> dict[str, str]:
        return THEMES.get(self.theme_mode, THEMES["light"])

    def _setup_styles(self) -> None:
        th = self._cur_theme()
        bg_app = th["bg_app"]
        bg_card = th["bg_card"]
        border = th["border"]
        fg_main = th["text_main"]
        fg_muted = th["text_muted"]
        sec_bg = th["sec_bg"]
        sec_hover = th["sec_hover"]
        entry_bg = th["entry_bg"]

        self.configure(bg=bg_app)
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure(".", font=("Segoe UI", 9), background=bg_app, foreground=fg_main)
        style.configure("TFrame", background=bg_app)
        style.configure("Card.TFrame", background=bg_card)
        style.configure("TLabel", background=bg_app, foreground=fg_main)
        style.configure("Card.TLabel", background=bg_card, foreground=fg_main)
        style.configure("Muted.TLabel", background=bg_card, foreground=fg_muted, font=("Segoe UI", 8))
        style.configure("Card.TCheckbutton", background=bg_card, foreground=fg_main)
        style.configure("TCheckbutton", background=bg_card, foreground=fg_main)
        style.map(
            "Card.TCheckbutton",
            background=[("active", bg_card), ("disabled", bg_card)],
            foreground=[("disabled", "#64748B")],
        )

        style.configure(
            "TLabelframe",
            background=bg_card,
            bordercolor=border,
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label",
            background=bg_card,
            foreground="#818CF8" if self.theme_mode == "dark" else "#4338CA",
            font=("Segoe UI", 9, "bold"),
        )
        style.configure(
            "Card.TLabelframe",
            background=bg_card,
            bordercolor=border,
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "Card.TLabelframe.Label",
            background=bg_card,
            foreground="#2DD4BF" if self.theme_mode == "dark" else TEAL_ACCENT,
            font=("Segoe UI", 9, "bold"),
        )

        # Notebook (tab strip hidden; driven by modern left sidebar)
        style.configure("Hidden.TNotebook", background=bg_app, borderwidth=0)
        style.layout("Hidden.TNotebook.Tab", [])
        style.configure("TNotebook", background=bg_app, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background=sec_bg,
            foreground=fg_muted,
            padding=(12, 6),
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", bg_card), ("active", sec_hover)],
            foreground=[("selected", "#818CF8" if self.theme_mode == "dark" else ACCENT), ("active", fg_main)],
        )

        # Buttons
        style.configure(
            "Primary.TButton",
            background=ACCENT,
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(14, 8),
            borderwidth=0,
        )
        style.map("Primary.TButton", background=[("active", ACCENT_HOVER), ("disabled", "#64748B")])

        style.configure(
            "Secondary.TButton",
            background=sec_bg,
            foreground=fg_main,
            font=("Segoe UI", 9, "bold"),
            padding=(11, 7),
            borderwidth=0,
        )
        style.map("Secondary.TButton", background=[("active", sec_hover), ("disabled", border)])

        style.configure(
            "Danger.TButton",
            background=DANGER,
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(11, 7),
            borderwidth=0,
        )
        style.map("Danger.TButton", background=[("active", DANGER_HOVER), ("disabled", "#FCA5A5")])

        # Inputs
        style.configure("TEntry", fieldbackground=entry_bg, foreground=fg_main, bordercolor=border, insertcolor=fg_main, padding=5)
        style.configure("TCombobox", fieldbackground=entry_bg, foreground=fg_main, background=sec_bg, bordercolor=border, padding=4)
        style.map("TCombobox", fieldbackground=[("readonly", entry_bg)], foreground=[("readonly", fg_main)])

        # Treeview with fine light gridlines & borders (clam theme)
        grid_line = "#E2E8F0" if self.theme_mode == "light" else "#334155"
        style.configure(
            "Modern.Treeview",
            background=bg_card,
            fieldbackground=bg_card,
            foreground=fg_main,
            rowheight=26,
            bordercolor=grid_line,
            lightcolor=grid_line,
            darkcolor=grid_line,
            borderwidth=1,
            relief="solid",
        )
        style.configure(
            "Modern.Treeview.Heading",
            background=th["tree_head"],
            foreground=th["tree_head_fg"],
            font=("Segoe UI", 9, "bold"),
            relief="solid",
            bordercolor=grid_line,
            borderwidth=1,
            padding=(8, 6),
        )
        style.map("Modern.Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        self._grid_even_bg = "#F1F5F9" if self.theme_mode == "light" else "#1E293B"
        self._grid_odd_bg = bg_card

        # Progressbar
        style.configure("Modern.Horizontal.TProgressbar", troughcolor=border, background=EMERALD_ACCENT, thickness=6)

    def _toggle_theme(self) -> None:
        self.theme_mode = "dark" if self.theme_mode == "light" else "light"
        th = self._cur_theme()
        self._setup_styles()
        for f in self._themed_shells:
            f.configure(bg=th["bg_app"])
        for f in self._themed_headers:
            f.configure(bg=th["bg_header"])
        for f in self._themed_borders:
            f.configure(bg=th["border"])
        for lbl, role in self._themed_hdr_labels:
            lbl.configure(bg=th["bg_header"], fg=th["text_main"] if role == "main" else th["text_muted"])
        for c in self._themed_canvases:
            c.configure(bg=th["bg_card"])
        for card_f, inner_f, val_l, ttl_l in self._kpi_widgets:
            card_f.configure(bg=th["kpi_bg"], highlightbackground=th["border"])
            inner_f.configure(bg=th["kpi_bg"])
            val_l.configure(bg=th["kpi_bg"], fg=th["text_main"])
            ttl_l.configure(bg=th["kpi_bg"], fg=th["text_muted"])
        if hasattr(self, "log_box"):
            self.log_box.configure(bg=th["entry_bg"], fg=th["text_main"])
        if hasattr(self, "theme_btn"):
            self.theme_btn.configure(text="\u2600 Light Mode" if self.theme_mode == "dark" else "\u263E Dark Mode")
        self._apply_tree_tag_colors()
        ls = dict(self.policy.last_session) if isinstance(self.policy.last_session, dict) else {}
        ls["theme"] = self.theme_mode
        self.policy.last_session = ls
        try:
            save_config(self.policy)
        except Exception:
            pass

    def _build_ui(self) -> None:
        th = self._cur_theme()
        # Modern Left Sidebar + Main Workspace Layout
        shell = tk.Frame(self, bg=th["bg_app"])
        shell.pack(fill="both", expand=True)
        self._themed_shells.append(shell)

        sidebar = tk.Frame(shell, bg=BG_SIDEBAR, width=265)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        brand = tk.Frame(sidebar, bg=BG_SIDEBAR, pady=18, padx=16)
        brand.pack(fill="x")
        tk.Label(
            brand, text="AttendanceGen", bg=BG_SIDEBAR, fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x")
        tk.Label(
            brand, text=f"v{APP_VERSION}  \u2022  HR & EFSR Suite", bg=BG_SIDEBAR, fg="#94A3B8",
            font=("Segoe UI", 8, "bold"), anchor="w",
        ).pack(fill="x", pady=(2, 0))
        tk.Frame(sidebar, bg="#1E293B", height=1).pack(fill="x", padx=14, pady=(0, 10))

        nav_host = tk.Frame(sidebar, bg=BG_SIDEBAR)
        nav_host.pack(fill="both", expand=True, padx=10)

        # Sidebar footer stats card
        sb_foot = tk.Frame(sidebar, bg="#1E293B", padx=12, pady=10)
        sb_foot.pack(fill="x", side="bottom", padx=12, pady=14)
        tk.Label(
            sb_foot, text="DATABASE", bg="#1E293B", fg="#94A3B8",
            font=("Segoe UI", 7, "bold"), anchor="w",
        ).pack(fill="x")
        self.stats_lbl = tk.Label(
            sb_foot, text=self._stats_text(), bg="#1E293B", fg="#E2E8F0",
            font=("Segoe UI", 9, "bold"), anchor="w",
        )
        self.stats_lbl.pack(fill="x", pady=(2, 0))
        if self.current_user:
            tk.Label(
                sb_foot,
                text=f"User: {self.current_user['username']} ({self.current_user['role']})",
                bg="#1E293B", fg="#93C5FD", font=("Segoe UI", 8, "bold"), anchor="w",
            ).pack(fill="x", pady=(4, 0))

        # Right main area: Top header + KPI Strip + Notebook + Status + Log
        main_area = tk.Frame(shell, bg=th["bg_app"])
        main_area.pack(side="left", fill="both", expand=True)
        main_area.pack_propagate(False)
        self._themed_shells.append(main_area)

        header = tk.Frame(main_area, bg=th["bg_header"])
        header.pack(fill="x")
        self._themed_headers.append(header)
        self.page_title_var = tk.StringVar(value="Generate Attendance")
        self.page_sub_var = tk.StringVar(value="Create a new monthly attendance register from Form J and/or EFSR")
        hdr_txt = tk.Frame(header, bg=th["bg_header"])
        hdr_txt.pack(side="left", padx=20, pady=10)
        self._themed_headers.append(hdr_txt)
        l_title = tk.Label(
            hdr_txt, textvariable=self.page_title_var, bg=th["bg_header"], fg=th["text_main"],
            font=("Segoe UI", 12, "bold"), anchor="w",
        )
        l_title.pack(anchor="w")
        l_sub = tk.Label(
            hdr_txt, textvariable=self.page_sub_var, bg=th["bg_header"], fg=th["text_muted"],
            font=("Segoe UI", 8), anchor="w",
        )
        l_sub.pack(anchor="w")
        self._themed_hdr_labels.extend([(l_title, "main"), (l_sub, "muted")])

        self.theme_btn = ttk.Button(
            header,
            text="\u2600 Light Mode" if self.theme_mode == "dark" else "\u263E Dark Mode",
            style="Secondary.TButton",
            command=self._toggle_theme,
        )
        self.theme_btn.pack(side="right", padx=(2, 10))
        ttk.Button(
            header,
            text="Check Updates",
            style="Secondary.TButton",
            command=self._check_for_updates,
        ).pack(side="right", padx=(0, 4))
        if not self.current_user or not has_admin_user() or str(self.current_user.get("role", "")) == "Admin" or self._has_perm("manage_users"):
            ttk.Button(
                header,
                text="App Users...",
                style="Secondary.TButton",
                command=self._open_app_users_dialog,
            ).pack(side="right", padx=(0, 4))
        if not self.current_user or str(self.current_user.get("role", "")) == "Admin":
            ttk.Button(
                header,
                text="Admin Logs...",
                style="Secondary.TButton",
                command=self._open_admin_logs_dialog,
            ).pack(side="right", padx=(0, 4))
            ttk.Button(
                header,
                text="Push Update...",
                style="Secondary.TButton",
                command=self._open_push_update_dialog,
            ).pack(side="right", padx=(0, 4))
        ttk.Button(
            header,
            text="Sync DB...",
            style="Secondary.TButton",
            command=self._open_sync_db_dialog,
        ).pack(side="right", padx=(0, 4))

        b_hdr = tk.Frame(main_area, bg=th["border"], height=1)
        b_hdr.pack(fill="x")
        self._themed_borders.append(b_hdr)

        # Compact Live KPI Summary Cards Strip
        kpi_strip = tk.Frame(main_area, bg=th["bg_app"])
        kpi_strip.pack(fill="x", padx=16, pady=(10, 2))
        self._themed_shells.append(kpi_strip)
        self._kpi_vars: dict[str, tk.StringVar] = {
            "active": tk.StringVar(value="0"),
            "left": tk.StringVar(value="0"),
            "efsr": tk.StringVar(value="0"),
            "devs": tk.StringVar(value="0"),
            "co": tk.StringVar(value="0"),
        }
        kpi_specs = [
            ("active", "Active Employees", "#4F46E5", 5),
            ("left", "LEFT Employees", "#DC2626", 5),
            ("efsr", "EFSR / Hybrid Staff", "#06B6D4", 1),
            ("devs", "Pending Deviations", "#F59E0B", 7),
            ("co", "Active Comp-OFFs", "#10B981", 8),
        ]
        for idx_k, (k_key, k_title, k_col, target_tab) in enumerate(kpi_specs):
            kpi_strip.columnconfigure(idx_k, weight=1)
            card_f = tk.Frame(
                kpi_strip, bg=th["kpi_bg"], highlightthickness=1,
                highlightbackground=th["border"], cursor="hand2",
            )
            card_f.grid(row=0, column=idx_k, sticky="ew", padx=(0 if idx_k == 0 else 6, 0))
            tk.Frame(card_f, bg=k_col, height=3).pack(fill="x")
            inner_f = tk.Frame(card_f, bg=th["kpi_bg"], padx=12, pady=6)
            inner_f.pack(fill="both", expand=True)
            val_l = tk.Label(
                inner_f, textvariable=self._kpi_vars[k_key], bg=th["kpi_bg"], fg=th["text_main"],
                font=("Segoe UI", 14, "bold"), anchor="w", cursor="hand2",
            )
            val_l.pack(anchor="w")
            ttl_l = tk.Label(
                inner_f, text=k_title, bg=th["kpi_bg"], fg=th["text_muted"],
                font=("Segoe UI", 8), anchor="w", cursor="hand2",
            )
            ttl_l.pack(anchor="w")
            self._kpi_widgets.append((card_f, inner_f, val_l, ttl_l))
            def _on_kpi_click(_e, ti=target_tab, kk=k_key) -> None:
                self.nb.select(self.nb.tabs()[ti])
                if kk == "active" and hasattr(self, "_set_mst_status_filter"):
                    self._set_mst_status_filter("ACTIVE")
                elif kk == "left" and hasattr(self, "_set_mst_status_filter"):
                    self._set_mst_status_filter("LEFT")
            for w_clk in (card_f, inner_f, val_l, ttl_l):
                w_clk.bind("<Button-1>", _on_kpi_click)

        # Notebook (tab strip hidden; driven by sidebar)
        self.nb = ttk.Notebook(main_area, style="Hidden.TNotebook")
        self.nb.pack(fill="both", expand=True, padx=16, pady=(8, 6))

        self._company_cb_specs: list[tuple[ttk.Combobox, bool, bool, bool]] = []
        self._build_dashboard_tab()
        self._build_generate_tab()
        self._build_update_tab()
        self._build_settings_tab()
        self._build_leave_tab()
        self._build_left_manager_tab()
        self._build_mail_tab()
        self._build_deviations_tab()
        self._build_comp_off_tab()
        self._build_final_attendance_tab()
        self._build_companies_tab()
        self._build_employee_documents_tab()
        self._build_salary_loan_tab()

        nav_meta = [
            ("\U0001F4CA  0. Dashboard", "0. Dashboard", "Executive HR, Attendance, Reviews, Internships & Salary Loan Overview"),
            ("\u26A1  1. Generate", "1. Generate", "Create new monthly attendance register from Form J / EFSR"),
            ("\u21BB  2. Update Finalised", "2. Update Finalised", "Sync dates, Master Type & employee updates into existing Excel"),
            ("\u2699  3. Rules & Lists", "3. Rules & Lists", "Configure timings, grace limits, holidays, exclusions & colors"),
            ("\U0001F4C5  4. Leave / WFH", "4. Leave / WFH", "Apply Leave, WFH, CO, or bulk overrides with Sandwich Policy"),
            ("\U0001F465  5. Employee Master", "5. Employee Master", "Manage Employee Master, Transfers, Reports, Bulk upload & LEFT"),
            ("\u2709  6. Send Mail", "6. Send Mail", "Scan register deviations and send proof emails via Outlook/SMTP"),
            ("\u26A0  7. Deviations", "7. Deviations", "Track pending/completed attendance deviations in SQLite"),
            ("\U0001F381  8. Comp-OFF Register", "8. Comp-OFF Register", "Track 90-day Comp-OFF grants, dashboard & auto-utilisation"),
            ("\U0001F4CB  9. Final Attendance", "9. Final Attendance", "Review DB final attendance, upload final sheet, download & lock month"),
            ("\U0001F3E2  10. Companies", "10. Companies", "Create companies, assign NONE in Master & partial-search add to DB"),
            ("\U0001F4C1  11. Employee Documents", "11. Employee Documents", "Store & download Offer, Appointment, Confirmation, Experience & Relieving Letters"),
            ("\U0001F4B0  12. Salary Loan", "12. Salary Loan", "Manage employee salary loans, EMI, payments, Excel & company PDF reports"),
        ]
        self._nav_buttons_map: dict[int, tuple[tk.Button, str, str]] = {}
        tab_ids = self.nb.tabs()
        tab_perm_keys = ["dashboard", "generate", "update", "rules", "leave", "employees", "mail", "deviations", "comp_off", "final_att", "companies", "employees", "salary_loan"]
        self._tab_perm_keys = tab_perm_keys

        def _select_tab(idx: int) -> None:
            if 0 <= idx < len(tab_ids):
                pk = tab_perm_keys[idx] if idx < len(tab_perm_keys) else ""
                if pk and not self._has_perm(pk):
                    return
                self.nb.select(tab_ids[idx])

        def _refresh_nav(_e=None) -> None:
            try:
                cur_tid = self.nb.select()
                cur = list(tab_ids).index(cur_tid) if cur_tid in tab_ids else -1
            except Exception:
                cur = -1
            for idx_b, (btn, title_s, sub_s) in self._nav_buttons_map.items():
                if idx_b == cur:
                    btn.configure(bg=ACCENT, fg="#FFFFFF", activebackground=ACCENT_HOVER, activeforeground="#FFFFFF")
                    self.page_title_var.set(title_s)
                    self.page_sub_var.set(sub_s)
                else:
                    btn.configure(bg=BG_SIDEBAR, fg="#CBD5E1", activebackground=BG_SIDEBAR_HOVER, activeforeground="#FFFFFF")

        for idx_t, _tid in enumerate(tab_ids):
            nav_lbl, t_lbl, t_sub = nav_meta[idx_t] if idx_t < len(nav_meta) else (self.nb.tab(_tid, "text"), self.nb.tab(_tid, "text"), "")
            pk = tab_perm_keys[idx_t] if idx_t < len(tab_perm_keys) else ""
            allowed = (not pk) or self._has_perm(pk)
            if not allowed:
                try:
                    self.nb.hide(_tid)
                except Exception:
                    pass
                continue
            btn = tk.Button(
                nav_host,
                text=f"  {nav_lbl}",
                anchor="w",
                bd=0,
                relief="flat",
                cursor="hand2",
                font=("Segoe UI", 9, "bold"),
                padx=10,
                pady=9,
                bg=BG_SIDEBAR,
                fg="#CBD5E1",
                activebackground=BG_SIDEBAR_HOVER,
                activeforeground="#FFFFFF",
                command=lambda i=idx_t: _select_tab(i),
            )
            btn.pack(fill="x", pady=2)
            self._nav_buttons_map[idx_t] = (btn, t_lbl, t_sub)

        first_ok = next((i for i, pk in enumerate(tab_perm_keys) if self._has_perm(pk)), None)
        if first_ok is not None and 0 <= first_ok < len(tab_ids):
            self.nb.select(tab_ids[first_ok])
        self.nb.bind("<<NotebookTabChanged>>", _refresh_nav)
        _refresh_nav()
        self.after(1500, lambda: self._check_for_updates(silent_if_latest=True))
        self.after(2300, self._check_hr_review_mail_prompts)

        # Status + Progress bar + Collapsible Log Toggle
        status_frm = ttk.Frame(main_area)
        status_frm.pack(fill="x", padx=16, pady=(0, 8))
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(status_frm, textvariable=self.status_var).pack(side="left")
        self.log_visible = False
        self.log_toggle_btn = ttk.Button(
            status_frm, text="Show Log", style="Secondary.TButton", command=self._toggle_log_panel,
        )
        self.log_toggle_btn.pack(side="right", padx=(8, 0))
        self.progress = ttk.Progressbar(status_frm, style="Modern.Horizontal.TProgressbar", mode="indeterminate", length=200)
        self.progress.pack(side="right")

        # Activity Log (collapsed by default for more workspace; auto-shows on errors)
        self.log_frame = ttk.LabelFrame(main_area, text="Activity Log", style="Card.TLabelframe")
        self.log_box = scrolledtext.ScrolledText(
            self.log_frame, height=6, state="disabled", font=("Consolas", 9),
            bg=th["entry_bg"], fg=th["text_main"], relief="flat", borderwidth=0,
        )
        self.log_box.pack(fill="both", expand=True, padx=8, pady=6)
        self._syncing_session = False
        self._restore_last_session()
        self._apply_tree_tag_colors()
        self._refresh_kpi_cards()

    def _apply_tree_tag_colors(self) -> None:
        is_dark = self.theme_mode == "dark"
        odd_bg = "#1E293B" if is_dark else "#F8FAFC"
        even_bg = "#111827" if is_dark else "#FFFFFF"
        left_fg = "#FCA5A5" if is_dark else "#B91C1C"
        for attr in ("upd_tree", "mst_tree", "co_dash_tree"):
            tr = getattr(self, attr, None)
            if tr is not None:
                tr.tag_configure("odd", background=odd_bg)
                tr.tag_configure("even", background=even_bg)
                if attr == "mst_tree":
                    tr.tag_configure("left_row", foreground=left_fg)
        co_tr = getattr(self, "co_tree", None)
        if co_tr is not None:
            if is_dark:
                co_tr.tag_configure("Active", background="#064E3B", foreground="#A7F3D0")
                co_tr.tag_configure("ExpiringSoon", background="#78350F", foreground="#FDE68A")
                co_tr.tag_configure("Used", background="#1E3A8A", foreground="#BFDBFE")
                co_tr.tag_configure("Expired", background="#7F1D1D", foreground="#FECACA")
            else:
                co_tr.tag_configure("Active", background="#ECFDF5", foreground="#065F46")
                co_tr.tag_configure("ExpiringSoon", background="#FEF3C7", foreground="#92400E")
                co_tr.tag_configure("Used", background="#EFF6FF", foreground="#1E3A8A")
                co_tr.tag_configure("Expired", background="#FEF2F2", foreground="#991B1B")

    def _autofit_tree_columns(
        self,
        tree: ttk.Treeview,
        min_widths: dict[str, int] | None = None,
        max_col_width: int = 340,
    ) -> None:
        """Auto-size each Treeview column to fit its header and content without cropping."""
        try:
            cols = list(tree["columns"])
            if not cols:
                return
            if not hasattr(self, "_tv_cell_font"):
                self._tv_cell_font = tkfont.Font(family="Segoe UI", size=9)
                self._tv_hdr_font = tkfont.Font(family="Segoe UI", size=9, weight="bold")
            cf, hf = self._tv_cell_font, self._tv_hdr_font
            mins = min_widths or {}
            items = tree.get_children()[:120]
            longest: list[str] = ["" for _ in cols]
            for iid in items:
                vals = tree.item(iid, "values")
                for idx in range(min(len(cols), len(vals))):
                    txt = str(vals[idx] if vals[idx] is not None else "")
                    if len(txt) > len(longest[idx]):
                        longest[idx] = txt
            for idx, col in enumerate(cols):
                hdr_txt = str(tree.heading(col, "text") or "")
                hdr_w = hf.measure(hdr_txt) + 20
                if col == "sel":
                    hdr_w = max(hdr_w, 36)
                floor_w = max(hdr_w, mins.get(col, 0))
                cw = (cf.measure(longest[idx]) + 18) if longest[idx] else floor_w
                best_w = min(max(cw, floor_w), max_col_width)
                tree.column(col, width=best_w, minwidth=floor_w, stretch=False)
            self._apply_tree_grid_stripes(tree)
        except Exception:
            pass

    @staticmethod
    def _friendly_error(exc: Exception) -> str:
        if isinstance(exc, PermissionError):
            fn = getattr(exc, "filename", None) or "the target Excel file"
            return (
                f"Cannot access {fn} because it is currently open in Excel or locked by OneDrive.\n\n"
                "Please close the file in Excel and try again."
            )
        return str(exc)

    def _refresh_kpi_cards(self) -> None:
        try:
            mst = merged_master(self.policy)
            db_left = get_db_left_ids()
            hr_rows = list_hr_master_details(include_left=True)
            all_ids: set[str] = set(mst.keys()) | set(LEFT_DATA.keys()) | set(self.policy.custom_left_ids.keys()) | {str(r["emp_id"]) for r in hr_rows}
            hr_left = {str(r["emp_id"]) for r in hr_rows if r.get("is_left")}
            left_set = set(LEFT_DATA.keys()) | set(self.policy.custom_left_ids.keys()) | db_left | hr_left
            left_cnt = len(all_ids & left_set)
            active_cnt = len(all_ids - left_set - set(self.policy.exclude_ids))
            efsr_cnt = sum(
                1 for nid, rec in mst.items()
                if nid not in left_set and nid not in self.policy.exclude_ids
                and (rec[4] or "").strip().upper() in ("EFSR", "ESSL+EFSR")
            )
            self._kpi_vars["active"].set(str(active_cnt))
            self._kpi_vars["left"].set(str(left_cnt))
            self._kpi_vars["efsr"].set(str(efsr_cnt))
        except Exception:
            pass
        try:
            today = dt_mod.date.today()
            yr = int(self.dev_yr_var.get().strip()) if hasattr(self, "dev_yr_var") and self.dev_yr_var.get().strip().isdigit() else today.year
            mo = int(self.dev_mo_var.get().strip()) if hasattr(self, "dev_mo_var") and self.dev_mo_var.get().strip().isdigit() else today.month
            dev_cnt = len(list_deviations(yr, mo, completion_filter="Pending"))
            self._kpi_vars["devs"].set(str(dev_cnt))
        except Exception:
            pass
        try:
            co_rows = list_comp_offs(status_filter="Active")
            co_qty = sum(float(r["available_qty"]) for r in co_rows)
            self._kpi_vars["co"].set(f"{co_qty:g}d")
        except Exception:
            pass

    def _toggle_log_panel(self, force: bool | None = None) -> None:
        show = (not self.log_visible) if force is None else bool(force)
        if show == self.log_visible:
            return
        self.log_visible = show
        if show:
            self.log_frame.pack(fill="both", expand=False, padx=16, pady=(0, 10))
            self.log_toggle_btn.configure(text="Hide Log")
        else:
            self.log_frame.pack_forget()
            self.log_toggle_btn.configure(text="Show Log")

    def _sync_last_session(
        self,
        *,
        form_j: str | None = None,
        finalised: str | None = None,
        efsr_map: dict[str, tk.StringVar] | None = None,
        month: str | None = None,
        year: str | None = None,
    ) -> None:
        if getattr(self, "_syncing_session", False):
            return
        self._syncing_session = True
        try:
            ls = dict(self.policy.last_session) if isinstance(self.policy.last_session, dict) else {}
            if form_j is not None:
                val = form_j.strip()
                ls["form_j_path"] = val
                if val:
                    rec_fj = [x for x in ls.get("recent_form_j", []) if isinstance(x, str) and x != val]
                    ls["recent_form_j"] = [val] + rec_fj[:7]
                    for cb_nm in ("gen_src_cb", "upd_src_cb"):
                        cb = getattr(self, cb_nm, None)
                        if cb is not None:
                            cb.configure(values=ls["recent_form_j"])
                for v in (self.gen_src_var, self.upd_src_var):
                    if v.get().strip() != val:
                        v.set(val)
            if finalised is not None:
                val = finalised.strip()
                ls["finalised_path"] = val
                if val:
                    rec_fin = [x for x in ls.get("recent_finalised", []) if isinstance(x, str) and x != val]
                    ls["recent_finalised"] = [val] + rec_fin[:7]
                    cb_f = getattr(self, "upd_fin_cb", None)
                    if cb_f is not None:
                        cb_f.configure(values=ls["recent_finalised"])
                for v in (self.upd_fin_var, self.lv_file_var, self.mst_sheet_var, self.mail_sheet_var, self.co_fin_var):
                    if v.get().strip() != val:
                        v.set(val)
                if val and os.path.exists(val):
                    self._load_upd_employees(silent=True)
                    try:
                        self.sheet_employees = load_sheet_employees_multi(val)
                        self.lv_checked_rows.clear()
                        self._filter_lv_employees()
                    except Exception:
                        pass
            if efsr_map is not None:
                ef_dict = {k: v.get().strip() for k, v in efsr_map.items()}
                ls["efsr"] = ef_dict
                for target_map in (self.efsr_vars, self.upd_efsr_vars):
                    for k, val in ef_dict.items():
                        if k in target_map and target_map[k].get().strip() != val:
                            target_map[k].set(val)
            if month is not None and month.strip():
                ls["month"] = month.strip()
                for v in (self.upd_mo_var, self.lv_mo_var):
                    if v.get().strip() != ls["month"]:
                        v.set(str(ls["month"]))
            if year is not None and year.strip():
                ls["year"] = year.strip()
                for v in (self.upd_yr_var, self.lv_yr_var, self.co_yr_var):
                    if v.get().strip() != ls["year"]:
                        v.set(str(ls["year"]))
            self.policy.last_session = ls
            save_config(self.policy)
        finally:
            self._syncing_session = False

    def _restore_last_session(self) -> None:
        ls = self.policy.last_session if isinstance(self.policy.last_session, dict) else {}
        if not ls:
            return
        self._syncing_session = True
        try:
            fj = str(ls.get("form_j_path") or "").strip()
            rec_fj = [x for x in ls.get("recent_form_j", []) if isinstance(x, str) and x.strip()]
            if fj and fj not in rec_fj:
                rec_fj.insert(0, fj)
            for cb_nm in ("gen_src_cb", "upd_src_cb"):
                cb = getattr(self, cb_nm, None)
                if cb is not None and rec_fj:
                    cb.configure(values=rec_fj)
            if fj:
                self.gen_src_var.set(fj)
                self.upd_src_var.set(fj)
            fin = str(ls.get("finalised_path") or "").strip()
            rec_fin = [x for x in ls.get("recent_finalised", []) if isinstance(x, str) and x.strip()]
            if fin and fin not in rec_fin:
                rec_fin.insert(0, fin)
            cb_f = getattr(self, "upd_fin_cb", None)
            if cb_f is not None and rec_fin:
                cb_f.configure(values=rec_fin)
            if fin:
                self.upd_fin_var.set(fin)
                self.lv_file_var.set(fin)
                self.mst_sheet_var.set(fin)
                self.mail_sheet_var.set(fin)
                self.co_fin_var.set(fin)
                if os.path.exists(fin):
                    self._load_upd_employees(silent=True)
                    try:
                        self.sheet_employees = load_sheet_employees_multi(fin)
                        self._filter_lv_employees()
                    except Exception:
                        pass
            ef = ls.get("efsr")
            if isinstance(ef, dict):
                for target_map in (self.efsr_vars, self.upd_efsr_vars):
                    for k, val in ef.items():
                        if k in target_map and str(val or "").strip():
                            target_map[k].set(str(val).strip())
            mo = str(ls.get("month") or "").strip()
            yr = str(ls.get("year") or "").strip()
            if mo.isdigit():
                self.upd_mo_var.set(mo)
                self.lv_mo_var.set(mo)
            if yr.isdigit():
                self.upd_yr_var.set(yr)
                self.lv_yr_var.set(yr)
                self.co_yr_var.set(yr)
        finally:
            self._syncing_session = False

    def _rollback_sheet(self, path_var: tk.StringVar, after_cb=None) -> None:
        fin = path_var.get().strip()
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Select a valid Finalised Attendance file first.")
            return
        fin_p = Path(fin)
        snaps = list_backup_snapshots(fin)
        if not snaps:
            messagebox.showwarning("No Backup Found", f"No backup snapshots found for:\n{fin_p.name}")
            return

        chosen_snap = snaps[0]["path"]
        if len(snaps) > 1:
            dlg = tk.Toplevel(self)
            dlg.title(f"Rollback History - {fin_p.name}")
            dlg.geometry("620x340")
            self._setup_modal_dialog(dlg)
            frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
            frm.pack(fill="both", expand=True)
            ttk.Label(frm, text=f"Select backup snapshot to restore into {fin_p.name}:", style="Card.TLabel").pack(anchor="w", pady=(0, 8))
            lb = tk.Listbox(
                frm, font=("Segoe UI", 9), height=10,
                bg=self._cur_theme()["entry_bg"], fg=self._cur_theme()["text_main"],
                selectbackground=ACCENT, selectforeground="#FFFFFF",
            )
            for s in snaps:
                lb.insert("end", s["label"])
            lb.selection_set(0)
            lb.pack(fill="both", expand=True, pady=4)
            picked = {"path": ""}

            def _ok() -> None:
                sel = lb.curselection()
                if sel:
                    picked["path"] = snaps[sel[0]]["path"]
                dlg.destroy()

            btns = ttk.Frame(frm, style="Card.TFrame")
            btns.pack(fill="x", pady=(8, 0))
            ttk.Button(btns, text="Restore Selected", style="Primary.TButton", command=_ok).pack(side="right", padx=(6, 0))
            ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
            dlg.wait_window()
            if not picked["path"]:
                return
            chosen_snap = picked["path"]
        else:
            if not messagebox.askyesno(
                "Confirm Rollback Last Update",
                f"Restore:\n{fin_p.name}\n\nfrom backup:\n{Path(chosen_snap).name}?",
            ):
                return

        try:
            res = rollback_finalised_backup(fin, snapshot_path=chosen_snap, log_cb=self._log)
            if after_cb:
                after_cb()
            self._refresh_kpi_cards()
            extra = "\n\nComp-OFF Register DB was also restored to its pre-update state." if res.get("co_restored") else ""
            messagebox.showinfo(
                "Rollback Complete",
                f"Restored:\n{res['restored_path']}\n\nfrom:\n{res['backup_path']}{extra}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Rollback Error", self._friendly_error(exc))

    def _open_payroll_summary_dialog(self, path_var: tk.StringVar) -> None:
        fin = path_var.get().strip()
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Select a valid Attendance Register (.xlsx/.xlsm) first.")
            return
        try:
            res = generate_payroll_summary(fin)
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Payroll Summary Error", self._friendly_error(exc))
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"Monthly Payroll Summary - {Path(fin).name}")
        dlg.geometry("980x420")
        self._setup_modal_dialog(dlg)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(
            frm, text=f"Company-wise Summary ({res['employees']} employees) — Source: {Path(fin).name}",
            style="Card.TLabel", font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", pady=(0, 8))

        cols = ("comp", "emp", "P", "LM", "EG", "HD", "A", "L", "WFH", "CO", "ext", "pay")
        tr = ttk.Treeview(frm, columns=cols, show="headings", style="Modern.Treeview", height=8)
        for col, ttl, w in (
            ("comp", "Company", 85), ("emp", "Emps", 60), ("P", "P", 52), ("LM", "LM", 52),
            ("EG", "EG", 52), ("HD", "HD", 52), ("A", "A", 52), ("L", "L", 52),
            ("WFH", "WFH", 55), ("CO", "CO", 52), ("ext", "Extra", 62), ("pay", "Payable Days", 105),
        ):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, anchor="center", stretch=(col == "comp"))
        for comp, ct in sorted(res["companies"].items()):
            tr.insert("", "end", values=(
                comp, int(ct["employees"]), int(ct["P"]), int(ct["LM"]), int(ct["EG"]),
                int(ct["HD"]), int(ct["A"]), int(ct["L"]), int(ct["WFH"]), int(ct["CO"]),
                f"{ct['extra_days']:g}", f"{ct['payable_days']:g}",
            ))
        self._autofit_tree_columns(tr)
        tr.pack(fill="both", expand=True, pady=4)

        def _export_xl() -> None:
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title="Export Payroll Summary",
                initialdir=str(Path(fin).parent),
                initialfile=f"Payroll_Summary_{Path(fin).stem}.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                generate_payroll_summary(fin, out_path=out_p)
                messagebox.showinfo("Exported", f"Saved Payroll Summary to:\n{out_p}", parent=dlg)
            except Exception as exc2:
                messagebox.showerror("Export Error", self._friendly_error(exc2), parent=dlg)

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(fill="x", pady=(8, 0))
        ttk.Button(btns, text="Export Full Payroll Summary (.xlsx)", style="Primary.TButton", command=_export_xl).pack(side="left")
        ttk.Button(btns, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")

    def _stats_text(self) -> str:
        total_mst = len(merged_master(self.policy))
        total_left = len(LEFT_DATA) + len(self.policy.custom_left_ids)
        return f"Master: {total_mst}  |  Left: {total_left}"

    def _set_busy(self, busy: bool, status: str) -> None:
        self._is_busy = bool(busy)
        def _apply() -> None:
            self.status_var.set(status)
            if busy:
                self.progress.start(12)
            else:
                self.progress.stop()
                if hasattr(self, "_kpi_vars"):
                    self._refresh_kpi_cards()
        self.after(0, _apply)

    def _log(self, msg: str) -> None:
        def _append() -> None:
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
            if msg.startswith("ERROR:") and not self.log_visible:
                self._toggle_log_panel(force=True)
        self.after(0, _append)

    def _on_global_mousewheel(self, event) -> str | None:
        if not event.delta:
            return None
        try:
            under = self.winfo_containing(event.x_root, event.y_root)
            if isinstance(under, (ttk.Treeview, tk.Text, scrolledtext.ScrolledText)):
                return None
        except Exception:
            pass
        for canvas, card in getattr(self, "_scroll_canvases", []):
            try:
                if not canvas.winfo_ismapped():
                    continue
                if card.winfo_reqheight() > canvas.winfo_height() + 2:
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
                    return "break"
            except Exception:
                continue
        return None

    def _make_scrollable_card(self, tab: ttk.Frame, padding: int = 16) -> ttk.Frame:
        """Create a vertically scrollable card frame that stretches to the tab width without empty-space overshoot."""
        canvas = tk.Canvas(tab, bg=self._cur_theme()["bg_card"], highlightthickness=0, borderwidth=0)
        self._themed_canvases.append(canvas)
        vsb = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        card = ttk.Frame(canvas, style="Card.TFrame", padding=padding)
        win_id = canvas.create_window((0, 0), window=card, anchor="nw")
        if not hasattr(self, "_scroll_canvases"):
            self._scroll_canvases: list[tuple[tk.Canvas, ttk.Frame]] = []
            self.bind_all("<MouseWheel>", self._on_global_mousewheel)
        self._scroll_canvases.append((canvas, card))

        last_sr: list[tuple[int, int]] = [(0, 0)]

        def _sync_scroll(_e=None) -> None:
            cw = max(1, canvas.winfo_width())
            ch = max(1, canvas.winfo_height())
            req_h = card.winfo_reqheight()
            h = max(req_h, ch)
            if last_sr[0] != (cw, h):
                last_sr[0] = (cw, h)
                canvas.configure(scrollregion=(0, 0, cw, h))
            if req_h <= ch:
                canvas.yview_moveto(0.0)

        def _on_canvas_cfg(event) -> None:
            canvas.itemconfigure(win_id, width=event.width)
            _sync_scroll()

        card.bind("<Configure>", _sync_scroll)
        canvas.bind("<Configure>", _on_canvas_cfg)
        return card

    def _open_path(self, path: str, folder_only: bool = False) -> None:
        p = Path(path)
        target = p.parent if folder_only else p
        if not target.exists():
            messagebox.showwarning("Not Found", f"Path does not exist:\n{target}")
            return
        os.startfile(str(target))  # type: ignore[attr-defined]

    def _make_card(self, parent: ttk.Frame, title: str | None = None) -> ttk.Frame:
        outer = ttk.Frame(parent, style="Card.TFrame", padding=14)
        outer.configure(relief="solid", borderwidth=1)
        outer.pack(fill="both", expand=True, padx=6, pady=6)
        if title:
            ttk.Label(outer, text=title, style="Card.TLabel", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 10))
        return outer

    def _build_dashboard_tab(self) -> None:
        """Build 0. Dashboard — executive HR, Attendance, Reviews, Internships & Salary Loan command center."""
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="0. Dashboard")
        wrap = self._make_scrollable_card(tab, padding=14)

        today = dt_mod.date.today()
        self.dash_mo_var = tk.StringVar(value=str(today.month))
        self.dash_yr_var = tk.StringVar(value=str(today.year))
        self.dash_updated_var = tk.StringVar(value="Loading...")

        # Top Control & Quick-Actions Bar
        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 10))
        ttk.Label(top, text="Period:", style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(side="left")
        cb_m = ttk.Combobox(top, textvariable=self.dash_mo_var, values=[str(m) for m in range(1, 13)], state="readonly", width=4)
        cb_m.pack(side="left", padx=(6, 4))
        cb_m.bind("<<ComboboxSelected>>", lambda _e: self._refresh_dashboard())
        cb_y = ttk.Combobox(top, textvariable=self.dash_yr_var, values=[str(y) for y in range(2024, today.year + 2)], state="readonly", width=6)
        cb_y.pack(side="left", padx=(0, 8))
        cb_y.bind("<<ComboboxSelected>>", lambda _e: self._refresh_dashboard())
        ttk.Button(top, text="Refresh Dashboard", style="Primary.TButton", command=self._refresh_dashboard).pack(side="left", padx=(0, 10))
        ttk.Label(top, textvariable=self.dash_updated_var, style="Muted.TLabel").pack(side="left")

        def _dash_jump(tab_idx: int, perm_key: str, after_fn=None) -> None:
            if perm_key and not self._has_perm(perm_key):
                return
            try:
                self.nb.select(self.nb.tabs()[tab_idx])
                if after_fn:
                    after_fn()
            except Exception:
                pass

        # Quick Jump Pills (shown only if authorized)
        if self._has_perm("salary_loan"):
            ttk.Button(top, text="Salary Loans", style="Secondary.TButton", command=lambda: _dash_jump(12, "salary_loan")).pack(side="right", padx=(4, 0))
        if self._has_perm("final_att"):
            ttk.Button(top, text="Final Attendance", style="Secondary.TButton", command=lambda: _dash_jump(9, "final_att")).pack(side="right", padx=(4, 0))
        if self._has_perm("employees"):
            ttk.Button(top, text="Internship Alerts", style="Secondary.TButton", command=self._open_internship_alerts_dialog).pack(side="right", padx=(4, 0))
            ttk.Button(top, text="Reviews Due", style="Secondary.TButton", command=self._open_hr_reviews_confirmations_dialog).pack(side="right", padx=(4, 0))
            ttk.Button(top, text="+ Add Employee", style="Secondary.TButton", command=self._open_add_employee_dialog).pack(side="right", padx=(4, 0))

        # Row 1: 6 Interactive Executive Metric Cards
        cards_row = ttk.Frame(wrap, style="Card.TFrame")
        cards_row.pack(fill="x", pady=(0, 10))
        self._dash_cards: dict[str, tuple[tk.StringVar, tk.StringVar]] = {}
        card_defs = [
            ("active", "Active Staff", "#4F46E5", lambda: _dash_jump(5, "employees", lambda: self._set_mst_status_filter("ACTIVE"))),
            ("left", "LEFT Staff", "#E11D48", lambda: _dash_jump(5, "employees", lambda: self._set_mst_status_filter("LEFT"))),
            ("reviews", "Reviews & Conf. Due", "#D97706", lambda: self._open_hr_reviews_confirmations_dialog() if self._has_perm("employees") else None),
            ("interns", "Internships Due (30d)", "#0D9488", lambda: self._open_internship_alerts_dialog() if self._has_perm("employees") else None),
            ("loans", "Active Loans / Bal", "#7C3AED", lambda: _dash_jump(12, "salary_loan")),
            ("lock", "Payroll Month Status", "#059669", lambda: _dash_jump(9, "final_att")),
        ]
        for idx_c, (ck, ctitle, ccol, c_cmd) in enumerate(card_defs):
            cards_row.columnconfigure(idx_c, weight=1)
            cf = tk.Frame(cards_row, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", cursor="hand2")
            cf.grid(row=0, column=idx_c, sticky="ew", padx=(0 if idx_c == 0 else 6, 0))
            tk.Frame(cf, bg=ccol, height=4).pack(fill="x")
            inn = tk.Frame(cf, bg="#FFFFFF", padx=10, pady=8)
            inn.pack(fill="both", expand=True)
            v_main = tk.StringVar(value="-")
            v_sub = tk.StringVar(value="")
            self._dash_cards[ck] = (v_main, v_sub)
            l_ttl = tk.Label(inn, text=ctitle, bg="#FFFFFF", fg="#64748B", font=("Segoe UI", 8, "bold"), anchor="w", cursor="hand2")
            l_ttl.pack(anchor="w")
            l_val = tk.Label(inn, textvariable=v_main, bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 14, "bold"), anchor="w", cursor="hand2")
            l_val.pack(anchor="w", pady=(2, 0))
            l_sub = tk.Label(inn, textvariable=v_sub, bg="#FFFFFF", fg=ccol, font=("Segoe UI", 8), anchor="w", cursor="hand2")
            l_sub.pack(anchor="w")

            def _hover_card(enter: bool, f_box=cf, f_in=inn, labels=(l_ttl, l_val, l_sub), ac=ccol) -> None:
                bg_h = "#F8FAFC" if enter else "#FFFFFF"
                f_box.configure(highlightbackground=ac if enter else "#E2E8F0")
                f_in.configure(bg=bg_h)
                for lb in labels:
                    lb.configure(bg=bg_h)

            for w_c in (cf, inn, l_ttl, l_val, l_sub):
                w_c.bind("<Button-1>", lambda _e, fn=c_cmd: fn())
                w_c.bind("<Enter>", lambda _e, fn=_hover_card: fn(True))
                w_c.bind("<Leave>", lambda _e, fn=_hover_card: fn(False))

        # Row 2: Two Interactive Donut + Bar Canvas Charts
        charts_row = ttk.Frame(wrap, style="Card.TFrame")
        charts_row.pack(fill="x", pady=(0, 10))
        charts_row.columnconfigure(0, weight=1)
        charts_row.columnconfigure(1, weight=1)

        lf_comp = ttk.LabelFrame(charts_row, text="Company-Wise Active Headcount & EFSR Mix (Hover / Click to Filter)", style="Card.TLabelframe", padding=8)
        lf_comp.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        self.dash_comp_canvas = tk.Canvas(lf_comp, height=212, bg="#FFFFFF", highlightthickness=0)
        self.dash_comp_canvas.pack(fill="both", expand=True)

        lf_att = ttk.LabelFrame(charts_row, text="Monthly Attendance Health & Exceptions (Hover / Click to Open)", style="Card.TLabelframe", padding=8)
        lf_att.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.dash_att_canvas = tk.Canvas(lf_att, height=212, bg="#FFFFFF", highlightthickness=0)
        self.dash_att_canvas.pack(fill="both", expand=True)

        # Row 3: 6-Month Attendance Trend + Workforce & Loan Recovery Visuals
        trends_row = ttk.Frame(wrap, style="Card.TFrame")
        trends_row.pack(fill="x", pady=(0, 10))
        trends_row.columnconfigure(0, weight=1)
        trends_row.columnconfigure(1, weight=1)

        lf_tr = ttk.LabelFrame(trends_row, text="6-Month Attendance Present % & Headcount Trend", style="Card.TLabelframe", padding=8)
        lf_tr.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        self.dash_trend_canvas = tk.Canvas(lf_tr, height=188, bg="#FFFFFF", highlightthickness=0)
        self.dash_trend_canvas.pack(fill="both", expand=True)

        lf_mix = ttk.LabelFrame(trends_row, text="Workforce Composition & Salary Loan Recovery", style="Card.TLabelframe", padding=8)
        lf_mix.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.dash_mix_canvas = tk.Canvas(lf_mix, height=188, bg="#FFFFFF", highlightthickness=0)
        self.dash_mix_canvas.pack(fill="both", expand=True)

        # Row 4: Two Live Actionable Queues
        queues_row = ttk.Frame(wrap, style="Card.TFrame")
        queues_row.pack(fill="both", expand=True)
        queues_row.columnconfigure(0, weight=1)
        queues_row.columnconfigure(1, weight=1)
        queues_row.rowconfigure(0, weight=1)

        lf_hr = ttk.LabelFrame(queues_row, text="Action Needed — Reviews, Confirmations & Internships Due (Double-Click to Open)", style="Card.TLabelframe", padding=6)
        lf_hr.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        lf_hr.rowconfigure(0, weight=1)
        lf_hr.columnconfigure(0, weight=1)
        self.dash_hr_tree = ttk.Treeview(lf_hr, columns=("kind", "eid", "name", "comp", "due", "st"), show="headings", style="Modern.Treeview", height=7)
        for c, h, w in (("kind", "Type", 98), ("eid", "Emp ID", 62), ("name", "Employee", 150), ("comp", "Comp", 58), ("due", "Due Date", 86), ("st", "Status", 95)):
            self.dash_hr_tree.heading(c, text=h)
            self.dash_hr_tree.column(c, width=w, anchor="center" if c in ("eid", "comp", "due") else "w")
        self.dash_hr_tree.grid(row=0, column=0, sticky="nsew")
        sb_hr = ttk.Scrollbar(lf_hr, orient="vertical", command=self.dash_hr_tree.yview)
        self.dash_hr_tree.configure(yscrollcommand=sb_hr.set)
        sb_hr.grid(row=0, column=1, sticky="ns")
        def _on_hr_q_dbl(_e=None) -> None:
            if not self._has_perm("employees"):
                return
            sel = self.dash_hr_tree.selection()
            if not sel:
                return
            vals = self.dash_hr_tree.item(sel[0], "values")
            if vals and "Intern" in str(vals[0]):
                self._open_internship_alerts_dialog()
            else:
                self._open_hr_reviews_confirmations_dialog()
        self.dash_hr_tree.bind("<Double-1>", _on_hr_q_dbl)

        lf_act = ttk.LabelFrame(queues_row, text="Salary Loan Alerts & Recent Admin Activity (Double-Click to Open)", style="Card.TLabelframe", padding=6)
        lf_act.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        lf_act.rowconfigure(0, weight=1)
        lf_act.columnconfigure(0, weight=1)
        self.dash_act_tree = ttk.Treeview(lf_act, columns=("cat", "target", "detail", "when"), show="headings", style="Modern.Treeview", height=7)
        for c, h, w in (("cat", "Category", 105), ("target", "Target", 120), ("detail", "Details", 190), ("when", "Time / Info", 115)):
            self.dash_act_tree.heading(c, text=h)
            self.dash_act_tree.column(c, width=w, anchor="w")
        self.dash_act_tree.grid(row=0, column=0, sticky="nsew")
        sb_act = ttk.Scrollbar(lf_act, orient="vertical", command=self.dash_act_tree.yview)
        self.dash_act_tree.configure(yscrollcommand=sb_act.set)
        sb_act.grid(row=0, column=1, sticky="ns")
        def _on_act_q_dbl(_e=None) -> None:
            sel = self.dash_act_tree.selection()
            if not sel:
                return
            vals = self.dash_act_tree.item(sel[0], "values")
            if vals and str(vals[0]).startswith("Loan") and self._has_perm("salary_loan"):
                self._open_salary_loan_alerts_dialog()
            elif not self.current_user or str(self.current_user.get("role", "")) == "Admin":
                self._open_admin_logs_dialog()
        self.dash_act_tree.bind("<Double-1>", _on_act_q_dbl)

        if self._has_perm("dashboard"):
            self.after(220, self._refresh_dashboard)

    def _refresh_dashboard(self) -> None:
        """Populate 0. Dashboard cards, canvas charts, and action queues from live DB."""
        if not hasattr(self, "dash_comp_canvas"):
            return
        try:
            mo = int(self.dash_mo_var.get())
            yr = int(self.dash_yr_var.get())
        except Exception:
            today = dt_mod.date.today()
            mo, yr = today.month, today.year

        mst = merged_master(self.policy)
        db_left = get_db_left_ids()
        act_cnt = left_cnt = efsr_cnt = 0
        comp_counts: dict[str, list[int]] = {}
        for nid, rec in mst.items():
            is_l = (nid in db_left) or is_left_id(nid, self.policy)
            if is_l:
                left_cnt += 1
                continue
            act_cnt += 1
            cp = (rec[5] or "NONE").strip().upper() or "NONE"
            tp = (rec[4] or "").strip().upper()
            is_ef = "EFSR" in tp
            if is_ef:
                efsr_cnt += 1
            pair = comp_counts.setdefault(cp, [0, 0])
            pair[0] += 1
            if is_ef:
                pair[1] += 1

        try:
            rc = get_due_reviews_and_confirmations()
            revs = rc.get("reviews", [])
            confs = rc.get("confirmations", [])
        except Exception:
            revs, confs = [], []
        try:
            interns = get_due_internship_completions(within_days=30)
        except Exception:
            interns = []
        try:
            loans_act = list_salary_loans(status="Active")
            loan_bal = sum(float(x.get("remaining_principal") or 0.0) for x in loans_act)
            loan_al = get_salary_loan_alerts()
        except Exception:
            loans_act, loan_bal, loan_al = [], 0.0, {"missed": [], "lwp_leave": [], "closing_soon": []}

        lk = is_month_locked(yr, mo)
        att_rows = query_final_attendance_summary(yr, mo, company="ALL")
        devs = list_deviations(yr, mo, completion_filter="Pending", company_filter="ALL")
        try:
            co_sum = get_comp_off_summary()
            if isinstance(co_sum, dict):
                co_pending_days = float(co_sum.get("pending_days") or 0)
            else:
                co_pending_days = sum(float(s.get("pending") or 0) for s in (co_sum or []))
        except Exception:
            co_pending_days = 0.0

        self._dash_cards["active"][0].set(f"{act_cnt}")
        self._dash_cards["active"][1].set(f"{efsr_cnt} EFSR / Hybrid")
        self._dash_cards["left"][0].set(f"{left_cnt}")
        self._dash_cards["left"][1].set(f"{len(mst)} total in Master")
        self._dash_cards["reviews"][0].set(f"{len(revs) + len(confs)}")
        self._dash_cards["reviews"][1].set(f"{len(revs)} Reviews | {len(confs)} Conf.")
        self._dash_cards["interns"][0].set(f"{len(interns)}")
        ov_int = sum(1 for x in interns if int(x.get("days_remaining") or 0) < 0)
        self._dash_cards["interns"][1].set(f"{ov_int} Overdue" if ov_int else "Within 30 days")
        self._dash_cards["loans"][0].set(f"{len(loans_act)}  ({loan_bal:,.0f})")
        self._dash_cards["loans"][1].set(f"{len(loan_al['missed'])} Missed | {len(loan_al['closing_soon'])} Closing")
        self._dash_cards["lock"][0].set("LOCKED" if lk else "UNLOCKED")
        self._dash_cards["lock"][1].set(f"{len(att_rows)} emps | {len(devs)} pending dev")

        c1 = self.dash_comp_canvas
        c1.delete("all")
        top_comps = sorted(comp_counts.items(), key=lambda x: x[1][0], reverse=True)[:6]
        max_c = max((v[0] for _, v in top_comps), default=1)
        palette = ["#4F46E5", "#0EA5E9", "#0D9488", "#8B5CF6", "#F59E0B", "#64748B"]
        palette_lt = ["#C7D2FE", "#BAE6FD", "#99F6E4", "#DDD6FE", "#FDE68A", "#CBD5E1"]

        # Interactive Donut Chart on left of c1
        cx1, cy1, r1 = 78, 92, 62
        start_ang = 90.0
        comp_tip_id = c1.create_text(10, 198, text="Hover slice/bar for mix • Click company to view in Employee Master", anchor="w", font=("Segoe UI", 8), fill="#64748B")
        for idx_b, (cp, (tot_c, ef_c)) in enumerate(top_comps):
            col_b = palette[idx_b % len(palette)]
            col_lt = palette_lt[idx_b % len(palette_lt)]
            ext = (tot_c / max(1, act_cnt)) * 360.0
            tag_c = f"comp_{idx_b}"
            if ext >= 359.5:
                c1.create_oval(cx1 - r1, cy1 - r1, cx1 + r1, cy1 + r1, fill=col_b, outline="#FFFFFF", width=2, tags=(tag_c,))
            elif ext > 0:
                c1.create_arc(cx1 - r1, cy1 - r1, cx1 + r1, cy1 + r1, start=start_ang, extent=-ext, fill=col_b, outline="#FFFFFF", width=2, style="pieslice", tags=(tag_c,))
            start_ang -= ext

            # Stacked EFSR + Office bar on right of c1
            y_pos = 14 + idx_b * 28
            bx0, bar_max_w = 225, 195
            w_tot = max(6, int((tot_c / max_c) * bar_max_w)) if max_c else 6
            w_ef = int((ef_c / max(1, tot_c)) * w_tot)
            c1.create_text(158, y_pos + 9, text=cp[:8], anchor="w", font=("Segoe UI", 8, "bold"), fill="#1E293B", tags=(tag_c,))
            c1.create_rectangle(bx0, y_pos + 2, bx0 + bar_max_w, y_pos + 16, fill="#F1F5F9", outline="", tags=(tag_c,))
            if w_tot > 0:
                c1.create_rectangle(bx0, y_pos + 2, bx0 + w_tot, y_pos + 16, fill=col_lt, outline="", tags=(tag_c,))
            if w_ef > 0:
                c1.create_rectangle(bx0, y_pos + 2, bx0 + w_ef, y_pos + 16, fill=col_b, outline="", tags=(tag_c,))
            pct = round((tot_c / max(1, act_cnt)) * 100)
            c1.create_text(bx0 + bar_max_w + 8, y_pos + 9, text=f"{tot_c} ({pct}%) [{ef_c} EFSR]", anchor="w", font=("Segoe UI", 8), fill="#475569", tags=(tag_c,))

            off_c = max(0, tot_c - ef_c)
            tip_s = f"{cp}: {tot_c} Active ({pct}%) — {ef_c} EFSR / Hybrid  |  {off_c} Office/ESSL"
            c1.tag_bind(tag_c, "<Enter>", lambda _e, s=tip_s, cb=col_b: c1.itemconfigure(comp_tip_id, text=s, fill=cb))
            c1.tag_bind(tag_c, "<Leave>", lambda _e: c1.itemconfigure(comp_tip_id, text="Hover slice/bar for mix • Click company to view in Employee Master", fill="#64748B"))
            if self._has_perm("employees"):
                def _open_comp_mst(_e=None, c_code=cp) -> None:
                    try:
                        self.nb.select(self.nb.tabs()[5])
                        self._set_mst_status_filter("ACTIVE")
                        if hasattr(self, "mst_comp_var"):
                            self.mst_comp_var.set(c_code)
                            self._refresh_master_tree()
                    except Exception:
                        pass
                c1.tag_bind(tag_c, "<Button-1>", _open_comp_mst)

        # Donut inner cutout
        c1.create_oval(cx1 - 34, cy1 - 34, cx1 + 34, cy1 + 34, fill="#FFFFFF", outline="")
        c1.create_text(cx1, cy1 - 6, text=f"{act_cnt}", font=("Segoe UI", 13, "bold"), fill="#0F172A")
        c1.create_text(cx1, cy1 + 10, text="Active", font=("Segoe UI", 8), fill="#64748B")

        c2 = self.dash_att_canvas
        c2.delete("all")
        tot_p = sum(int(r.get("P", 0)) + int(r.get("LM", 0)) + int(r.get("EG", 0)) + int(r.get("WFH", 0)) for r in att_rows)
        tot_wo = sum(int(r.get("WO", 0)) + int(r.get("PH", 0)) for r in att_rows)
        tot_l = sum(int(r.get("L", 0)) for r in att_rows)
        tot_hd = sum(int(r.get("HD", 0)) for r in att_rows)
        tot_a = sum(int(r.get("A", 0)) for r in att_rows)
        tot_cin = sum(sum(1 for v in (r.get("days") or {}).values() if v == "CIN") for r in att_rows)
        tot_all_days = max(1, tot_p + tot_wo + tot_l + tot_hd + tot_a + tot_cin)
        pres_rate = ((tot_p + tot_wo + (0.5 * tot_hd)) / tot_all_days) * 100.0 if att_rows else 0.0

        # Attendance Rate Donut Gauge on left of c2
        cx2, cy2, r2 = 76, 88, 58
        c2.create_oval(cx2 - r2, cy2 - r2, cx2 + r2, cy2 + r2, fill="#E2E8F0", outline="")
        ring_col = "#10B981" if pres_rate >= 80 else ("#F59E0B" if pres_rate >= 60 else "#EF4444")
        if pres_rate >= 99.5:
            c2.create_oval(cx2 - r2, cy2 - r2, cx2 + r2, cy2 + r2, fill=ring_col, outline="")
        elif pres_rate > 0:
            c2.create_arc(cx2 - r2, cy2 - r2, cx2 + r2, cy2 + r2, start=90, extent=-(pres_rate / 100.0) * 360.0, fill=ring_col, outline="")
        c2.create_oval(cx2 - 36, cy2 - 36, cx2 + 36, cy2 + 36, fill="#FFFFFF", outline="")
        c2.create_text(cx2, cy2 - 6, text=f"{pres_rate:.0f}%", font=("Segoe UI", 13, "bold"), fill="#0F172A")
        c2.create_text(cx2, cy2 + 10, text="Present+WO", font=("Segoe UI", 7), fill="#64748B")

        att_bars = [
            ("Present (P/LM/EG)", tot_p, "#10B981", 9, "final_att"),
            ("WO / Holiday", tot_wo, "#0EA5E9", 9, "final_att"),
            ("Approved Leave", tot_l, "#6366F1", 4, "leave"),
            ("Half Days (HD)", tot_hd, "#F59E0B", 9, "final_att"),
            ("Absent (A)", tot_a, "#EF4444", 7, "deviations"),
            ("Open Check-In (CIN)", tot_cin, "#EC4899", 7, "deviations"),
        ]
        max_a = max((v for _, v, _, _, _ in att_bars), default=1) or 1
        att_tip_id = c2.create_text(
            10, 198,
            text=f"Active Comp-OFFs: {co_pending_days:g}d  |  Pending Deviations: {len(devs)} (Click bar to open)",
            anchor="w", font=("Segoe UI", 8, "bold"), fill="#0F172A",
        )
        for idx_a, (lbl_a, val_a, col_a, t_idx, p_key) in enumerate(att_bars):
            y_a = 12 + idx_a * 28
            tag_a = f"att_{idx_a}"
            w_a = max(4, int((val_a / max_a) * 165)) if val_a > 0 else 2
            c2.create_text(150, y_a + 8, text=lbl_a, anchor="w", font=("Segoe UI", 8, "bold"), fill="#1E293B", tags=(tag_a,))
            c2.create_rectangle(272, y_a + 1, 272 + 165, y_a + 15, fill="#F1F5F9", outline="", tags=(tag_a,))
            c2.create_rectangle(272, y_a + 1, 272 + w_a, y_a + 15, fill=col_a, outline="", tags=(tag_a,))
            pct_a = (val_a / tot_all_days) * 100.0 if att_rows else 0.0
            c2.create_text(444, y_a + 8, text=f"{val_a:,} ({pct_a:.1f}%)", anchor="w", font=("Segoe UI", 8), fill="#475569", tags=(tag_a,))
            c2.tag_bind(tag_a, "<Enter>", lambda _e, la=lbl_a, va=val_a, pa=pct_a, ca=col_a: c2.itemconfigure(att_tip_id, text=f"{la}: {va:,} day-marks ({pa:.1f}% of month)", fill=ca))
            c2.tag_bind(tag_a, "<Leave>", lambda _e: c2.itemconfigure(att_tip_id, text=f"Active Comp-OFFs: {co_pending_days:g}d  |  Pending Deviations: {len(devs)} (Click bar to open)", fill="#0F172A"))
            if self._has_perm(p_key):
                c2.tag_bind(tag_a, "<Button-1>", lambda _e, ti=t_idx: self.nb.select(self.nb.tabs()[ti]))

        # Row 3 Left: 6-Month Attendance Present % & Headcount Trend
        if hasattr(self, "dash_trend_canvas"):
            c3 = self.dash_trend_canvas
            c3.delete("all")
            trend_pts: list[tuple[str, float, int]] = []
            for back in range(5, -1, -1):
                m_t = mo - back
                y_t = yr
                while m_t <= 0:
                    m_t += 12
                    y_t -= 1
                rows_t = att_rows if back == 0 else query_final_attendance_summary(y_t, m_t, company="ALL")
                tp_t = sum(int(r.get("P", 0)) + int(r.get("LM", 0)) + int(r.get("EG", 0)) + int(r.get("WFH", 0)) + int(r.get("WO", 0)) + int(r.get("PH", 0)) for r in rows_t)
                th_t = sum(int(r.get("HD", 0)) for r in rows_t)
                ta_t = sum(int(r.get("A", 0)) + int(r.get("L", 0)) for r in rows_t)
                td_t = tp_t + th_t + ta_t
                pct_t = ((tp_t + 0.5 * th_t) / td_t) * 100.0 if td_t > 0 else 0.0
                lbl_t = dt_mod.date(y_t, m_t, 1).strftime("%b %y")
                trend_pts.append((lbl_t, pct_t, len(rows_t)))

            tr_tip = c3.create_text(12, 174, text="Hover any month bar/point to inspect Present % & Headcount", anchor="w", font=("Segoe UI", 8), fill="#64748B")
            gx0, gy0, gx1, gy1 = 42, 18, 490, 142
            for pct_g in (25, 50, 75, 100):
                yg = gy1 - int((pct_g / 100.0) * (gy1 - gy0))
                c3.create_line(gx0, yg, gx1, yg, fill="#E2E8F0", dash=(2, 2))
                c3.create_text(gx0 - 6, yg, text=f"{pct_g}%", anchor="e", font=("Segoe UI", 7), fill="#94A3B8")
            step_x = (gx1 - gx0) / 6.0
            line_coords: list[float] = []
            for idx_t, (lbl_t, pct_t, ec_t) in enumerate(trend_pts):
                xc = gx0 + (idx_t + 0.5) * step_x
                bh = int((pct_t / 100.0) * (gy1 - gy0)) if pct_t > 0 else 0
                yt = gy1 - bh
                tag_tr = f"tr_{idx_t}"
                bar_col = "#C7D2FE" if idx_t < 5 else "#818CF8"
                if bh > 0:
                    c3.create_rectangle(xc - 16, yt, xc + 16, gy1, fill=bar_col, outline="", tags=(tag_tr,))
                c3.create_text(xc, gy1 + 12, text=lbl_t, font=("Segoe UI", 8, "bold" if idx_t == 5 else "normal"), fill="#1E293B", tags=(tag_tr,))
                if pct_t > 0:
                    c3.create_text(xc, max(10, yt - 9), text=f"{pct_t:.0f}%", font=("Segoe UI", 7, "bold"), fill="#4338CA", tags=(tag_tr,))
                line_coords.extend([xc, yt])
                c3.tag_bind(tag_tr, "<Enter>", lambda _e, lt=lbl_t, pt=pct_t, et=ec_t: c3.itemconfigure(tr_tip, text=f"{lt}: {pt:.1f}% Present+WO  |  {et} Employees in Final Attendance", fill="#4338CA"))
                c3.tag_bind(tag_tr, "<Leave>", lambda _e: c3.itemconfigure(tr_tip, text="Hover any month bar/point to inspect Present % & Headcount", fill="#64748B"))
            if len(line_coords) >= 4:
                c3.create_line(*line_coords, fill="#4F46E5", width=2.5, smooth=True)
            for idx_t in range(0, len(line_coords), 2):
                px, py = line_coords[idx_t], line_coords[idx_t + 1]
                c3.create_oval(px - 4, py - 4, px + 4, py + 4, fill="#4F46E5", outline="#FFFFFF", width=1.5)

        # Row 3 Right: Workforce Composition & Salary Loan Recovery
        if hasattr(self, "dash_mix_canvas"):
            c4 = self.dash_mix_canvas
            c4.delete("all")
            hr_all = {norm_id(str(r.get("emp_id") or "")): r for r in list_hr_master_details(include_left=False)}
            on_roll_c = cons_c = other_sal_c = 0
            for nid, rec in mst.items():
                if (nid in db_left) or is_left_id(nid, self.policy):
                    continue
                st_v = str((hr_all.get(nid) or {}).get("salary_type") or "").strip().lower()
                if "roll" in st_v:
                    on_roll_c += 1
                elif "consol" in st_v:
                    cons_c += 1
                else:
                    other_sal_c += 1
            off_cnt = max(0, act_cnt - efsr_cnt)
            tot_disb_all = sum(float(x.get("principal") or 0.0) for x in loans_act)
            tot_paid_all = sum(float(x.get("total_paid") or 0.0) for x in loans_act)
            rec_pct = (tot_paid_all / tot_disb_all) * 100.0 if tot_disb_all > 0 else 0.0

            def _draw_stacked_pill(yc: int, title_s: str, segs: list[tuple[str, int, str]], click_fn=None) -> None:
                c4.create_text(10, yc, text=title_s, anchor="w", font=("Segoe UI", 8, "bold"), fill="#1E293B")
                tot_s = max(1, sum(v for _, v, _ in segs))
                bx, bw = 10, 465
                cur_x = bx
                leg_x = bx
                for slbl, sval, scol in segs:
                    sw = int((sval / tot_s) * bw) if sval > 0 else 0
                    if sw > 0:
                        rid = c4.create_rectangle(cur_x, yc + 10, cur_x + sw, yc + 26, fill=scol, outline="#FFFFFF", width=1)
                        if click_fn:
                            c4.tag_bind(rid, "<Button-1>", lambda _e, fn=click_fn: fn())
                        cur_x += sw
                    c4.create_rectangle(leg_x, yc + 32, leg_x + 8, yc + 40, fill=scol, outline="")
                    c4.create_text(leg_x + 12, yc + 36, text=f"{slbl}: {sval:,}", anchor="w", font=("Segoe UI", 7), fill="#475569")
                    leg_x += 155
                if cur_x == bx:
                    c4.create_rectangle(bx, yc + 10, bx + bw, yc + 26, fill="#F1F5F9", outline="")

            _draw_stacked_pill(
                14, "Staff Mode Mix (EFSR / Hybrid vs Office ESSL)",
                [("EFSR / Hybrid", efsr_cnt, "#0EA5E9"), ("Office / ESSL", off_cnt, "#4F46E5")],
                click_fn=(lambda: self.nb.select(self.nb.tabs()[5])) if self._has_perm("employees") else None,
            )
            _draw_stacked_pill(
                70, "Salary Type Breakdown (Active Staff)",
                [("On Roll", on_roll_c, "#10B981"), ("Consolidated", cons_c, "#F59E0B"), ("Other / Unset", other_sal_c, "#94A3B8")],
                click_fn=(lambda: self.nb.select(self.nb.tabs()[5])) if self._has_perm("employees") else None,
            )
            c4.create_text(10, 128, text=f"Active Loan Recovery Progress ({rec_pct:.1f}% Recovered)", anchor="w", font=("Segoe UI", 8, "bold"), fill="#1E293B")
            bx_l, bw_l = 10, 465
            c4.create_rectangle(bx_l, 138, bx_l + bw_l, 154, fill="#EDE9FE", outline="")
            w_rec = int((min(100.0, rec_pct) / 100.0) * bw_l) if tot_disb_all > 0 else 0
            if w_rec > 0:
                rid_l = c4.create_rectangle(bx_l, 138, bx_l + w_rec, 154, fill="#7C3AED", outline="")
                if self._has_perm("salary_loan"):
                    c4.tag_bind(rid_l, "<Button-1>", lambda _e: self.nb.select(self.nb.tabs()[12]))
            c4.create_text(
                10, 168,
                text=f"Disbursed: {tot_disb_all:,.0f}  |  Recovered: {tot_paid_all:,.0f}  |  Outstanding: {loan_bal:,.0f}",
                anchor="w", font=("Segoe UI", 8), fill="#475569",
            )

        for iid in self.dash_hr_tree.get_children():
            self.dash_hr_tree.delete(iid)
        for it in interns[:15]:
            self.dash_hr_tree.insert("", "end", values=(
                f"Intern ({it.get('employee_category', '')})",
                it.get("raw_emp_id") or it.get("emp_id", ""),
                it.get("emp_name_aadhar", ""),
                it.get("company", ""),
                fmt_dmy(str(it.get("internship_end_date") or "")),
                it.get("status_label", ""),
            ))
        for rv in revs[:20]:
            self.dash_hr_tree.insert("", "end", values=(
                rv.get("review_type", "Review"),
                rv.get("raw_emp_id") or rv.get("emp_id", ""),
                rv.get("emp_name", ""),
                rv.get("company", ""),
                fmt_dmy(str(rv.get("due_date") or "")),
                rv.get("status_label", "Due"),
            ))
        for cf in confs[:15]:
            self.dash_hr_tree.insert("", "end", values=(
                "Confirmation",
                cf.get("raw_emp_id") or cf.get("emp_id", ""),
                cf.get("emp_name", ""),
                cf.get("company", ""),
                fmt_dmy(str(cf.get("confirmation_date") or "")),
                cf.get("status_label", "Due"),
            ))
        self._apply_tree_grid_stripes(self.dash_hr_tree)

        for iid in self.dash_act_tree.get_children():
            self.dash_act_tree.delete(iid)
        for m in loan_al.get("missed", [])[:5]:
            self.dash_act_tree.insert("", "end", values=(
                "Loan Missed",
                f"#{m['id']} {m['employee_name']}",
                f"{m['missed_count']} mo missed | Bal {m['remaining_principal']:,.0f}",
                m.get("company", ""),
            ))
        for cs in loan_al.get("closing_soon", [])[:4]:
            self.dash_act_tree.insert("", "end", values=(
                "Loan Closing",
                f"#{cs['id']} {cs['employee_name']}",
                f"{cs['est_emis_left']} EMI left | Bal {cs['remaining_principal']:,.0f}",
                cs.get("company", ""),
            ))
        for lg in list_admin_audit_logs(limit=12):
            rec_tp = lg.get("entity_type") or lg.get("record_type") or ""
            det_s = lg.get("details") or lg.get("change_details") or ""
            ts_s = lg.get("logged_at") or lg.get("timestamp") or ""
            self.dash_act_tree.insert("", "end", values=(
                f"{lg.get('action', '')}",
                f"{rec_tp}: {lg.get('target_record', '')}" if rec_tp else str(lg.get("target_record", "")),
                str(det_s)[:45],
                str(ts_s).replace("T", " ")[:16],
            ))
        self._apply_tree_grid_stripes(self.dash_act_tree)
        self.dash_updated_var.set(f"Updated: {dt_mod.datetime.now().strftime('%d-%b-%Y %H:%M:%S')}")

    # ------------------------------------------------------------------
    # Tab 1: Generate Attendance
    # ------------------------------------------------------------------
    def _build_generate_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="1. Generate")

        self.gen_src_var = tk.StringVar()
        self.gen_out_var = tk.StringVar()
        self.gen_comp_var = tk.StringVar(value="ALL")
        self.gen_till_today_var = tk.BooleanVar(value=True)
        self.gen_apply_roster_var = tk.BooleanVar(value=True)
        self.efsr_vars: dict[str, tk.StringVar] = {
            "attendance": tk.StringVar(),
            "checkin": tk.StringVar(),
            "tasks": tk.StringVar(),
            "leave": tk.StringVar(),
            "distance": tk.StringVar(),
        }

        card = self._make_scrollable_card(tab, padding=16)
        card.columnconfigure(1, weight=1)

        ttk.Label(
            card, text="Generate a new monthly attendance register from Form J and/or EFSR reports.",
            style="Muted.TLabel",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))

        ttk.Label(card, text="Form J Report:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=5)
        self.gen_src_cb = ttk.Combobox(card, textvariable=self.gen_src_var, values=[])
        self.gen_src_cb.grid(row=1, column=1, sticky="ew", padx=10)
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._pick_gen_src).grid(row=1, column=2)

        ttk.Label(card, text="Company Filter:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=5)
        comp_row = ttk.Frame(card, style="Card.TFrame")
        comp_row.grid(row=2, column=1, columnspan=2, sticky="w", padx=10)
        gen_comp_cb = ttk.Combobox(
            comp_row, textvariable=self.gen_comp_var,
            values=get_company_codes(include_all=True),
            state="readonly", width=18,
        )
        gen_comp_cb.pack(side="left")
        self._register_company_cb(gen_comp_cb, include_all=True)
        ttk.Checkbutton(
            comp_row, text="Calculate till current date", variable=self.gen_till_today_var,
        ).pack(side="left", padx=(18, 0))
        ttk.Checkbutton(
            comp_row, text="Apply Time Slots / Roster", variable=self.gen_apply_roster_var,
        ).pack(side="left", padx=(14, 0))

        ttk.Label(card, text="Save Output As:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=5)
        ttk.Entry(card, textvariable=self.gen_out_var).grid(row=3, column=1, sticky="ew", padx=10)
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._pick_gen_out).grid(row=3, column=2)

        efsr_box = self._build_efsr_picker_box(card, self.efsr_vars, row=4, on_attendance_pick=self._on_gen_att_pick)

        btn_frm = ttk.Frame(card, style="Card.TFrame")
        btn_frm.grid(row=5, column=0, columnspan=3, sticky="w", pady=(14, 0))
        self.gen_btn = ttk.Button(btn_frm, text="Generate Attendance (.xlsx)", style="Primary.TButton", command=self._run_generate)
        self.gen_btn.pack(side="left")

        self.open_file_btn = ttk.Button(
            btn_frm, text="Open Output File", style="Secondary.TButton", state="disabled",
            command=lambda: self._open_path(self.gen_out_var.get().strip(), folder_only=False),
        )
        self.open_file_btn.pack(side="left", padx=(12, 6))

        self.open_dir_btn = ttk.Button(
            btn_frm, text="Open Folder", style="Secondary.TButton", state="disabled",
            command=lambda: self._open_path(self.gen_out_var.get().strip(), folder_only=True),
        )
        self.open_dir_btn.pack(side="left")
        ttk.Button(
            btn_frm, text="Payroll Summary (.xlsx)", style="Secondary.TButton",
            command=lambda: self._open_payroll_summary_dialog(self.gen_out_var),
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_frm, text="Review Records...", style="Secondary.TButton",
            command=lambda: self._open_review_records_dialog(self.gen_out_var.get().strip(), title_prefix="Generated Records"),
        ).pack(side="left", padx=(8, 0))

    def _on_gen_att_pick(self, path: str) -> None:
        if not self.gen_out_var.get() and path:
            p = Path(path)
            self.gen_out_var.set(str(p.with_name(f"Attendance_{p.stem}.xlsx")))

    def _build_efsr_picker_box(
        self,
        parent: ttk.Frame,
        vars_map: dict[str, tk.StringVar],
        row: int,
        on_attendance_pick=None,
    ) -> ttk.LabelFrame:
        efsr_box = ttk.LabelFrame(parent, text=" EFSR Reports (Optional — for EFSR & ESSL+EFSR employees) ", padding=10)
        efsr_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(10, 4))
        efsr_box.columnconfigure(0, weight=1)

        top_bar = ttk.Frame(efsr_box, style="Card.TFrame")
        top_bar.grid(row=0, column=0, sticky="ew")
        ttk.Button(
            top_bar, text="Auto-Detect from Folder...", style="Secondary.TButton",
            command=lambda: self._auto_detect_efsr_folder(vars_map=vars_map, on_att=on_attendance_pick),
        ).pack(side="left")
        ttk.Button(
            top_bar, text="Portal Sync...", style="Secondary.TButton",
            command=lambda: self._open_efsr_portal_sync_dialog(vars_map=vars_map, on_att=on_attendance_pick),
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            top_bar, text="Clear EFSR", style="Secondary.TButton",
            command=lambda: ([v.set("") for v in vars_map.values()], self._sync_last_session(efsr_map=vars_map)),
        ).pack(side="left", padx=(6, 0))

        status_lbl = ttk.Label(top_bar, text="0/5 EFSR files loaded", style="Muted.TLabel")
        status_lbl.pack(side="left", padx=(14, 0))

        files_frm = ttk.Frame(efsr_box, style="Card.TFrame")
        files_frm.columnconfigure(1, weight=1)
        efsr_labels = [
            ("attendance", "Attendance Report:"),
            ("checkin", "Check-in / Check-out:"),
            ("tasks", "Tasks Worked On:"),
            ("leave", "Leave Approval:"),
            ("distance", "Distance Travelled:"),
        ]
        for idx_r, (ekey, elbl) in enumerate(efsr_labels):
            ttk.Label(files_frm, text=elbl, style="Card.TLabel").grid(row=idx_r, column=0, sticky="w", pady=3)
            ttk.Entry(files_frm, textvariable=vars_map[ekey]).grid(row=idx_r, column=1, sticky="ew", padx=8)
            ttk.Button(
                files_frm, text="Browse...", style="Secondary.TButton",
                command=lambda k=ekey, l=elbl: self._pick_efsr_file(k, l, vars_map=vars_map, on_att=on_attendance_pick),
            ).grid(row=idx_r, column=2, pady=2)

        expanded = {"val": False}
        toggle_btn = ttk.Button(top_bar, text="Show Files", style="Secondary.TButton")
        toggle_btn.pack(side="right")

        def _toggle_files() -> None:
            expanded["val"] = not expanded["val"]
            if expanded["val"]:
                files_frm.grid(row=1, column=0, sticky="ew", pady=(8, 0))
                toggle_btn.configure(text="Hide Files")
            else:
                files_frm.grid_forget()
                toggle_btn.configure(text="Show Files")

        toggle_btn.configure(command=_toggle_files)

        def _update_count(*_args) -> None:
            cnt = sum(1 for v in vars_map.values() if v.get().strip())
            status_lbl.configure(
                text=f"{cnt}/5 EFSR files loaded" if cnt else "0/5 EFSR files loaded",
                foreground="#059669" if cnt else TEXT_MUTED,
            )

        for v in vars_map.values():
            v.trace_add("write", _update_count)
        _update_count()
        return efsr_box

    def _pick_efsr_file(
        self,
        key: str,
        label: str,
        vars_map: dict[str, tk.StringVar] | None = None,
        on_att=None,
    ) -> None:
        vmap = vars_map or self.efsr_vars
        path = filedialog.askopenfilename(
            title=f"Select EFSR {label.rstrip(':')}",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if path:
            vmap[key].set(path)
            if key == "attendance" and on_att:
                on_att(path)
            self._sync_last_session(efsr_map=vmap)

    def _auto_detect_efsr_folder(
        self,
        vars_map: dict[str, tk.StringVar] | None = None,
        on_att=None,
    ) -> None:
        vmap = vars_map or self.efsr_vars
        folder = filedialog.askdirectory(title="Select Folder Containing EFSR Excel Exports")
        if not folder:
            return
        patterns = {
            "attendance": ("attendance_report", "attendance report"),
            "checkin": ("check-in", "check_in", "checkin"),
            "tasks": ("tasks_worked", "tasks worked", "task"),
            "leave": ("leave_approval", "leave approval", "leave"),
            "distance": ("distance_travelled", "distance travelled", "distance"),
        }
        matched = 0
        for f in sorted(Path(folder).glob("*.xlsx")):
            low = f.name.lower()
            for key, pats in patterns.items():
                if not vmap[key].get().strip() and any(p in low for p in pats):
                    vmap[key].set(str(f))
                    matched += 1
                    break
        if matched and on_att:
            att_p = vmap["attendance"].get().strip()
            if att_p:
                on_att(att_p)
        if matched:
            self._sync_last_session(efsr_map=vmap)
        self._log(f"EFSR auto-detect matched {matched} file(s) from {folder}")

    def _pick_gen_src(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Form J Report",
            filetypes=[("Excel files", "*.xls *.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.gen_src_var.set(path)
            if not self.gen_out_var.get():
                p = Path(path)
                self.gen_out_var.set(str(p.with_name(f"Attendance_{p.stem}.xlsx")))
            self._sync_last_session(form_j=path)

    def _pick_gen_out(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save Attendance Register",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if path:
            self.gen_out_var.set(path)

    def _run_generate(self) -> None:
        src = self.gen_src_var.get().strip()
        comp = self.gen_comp_var.get().strip() or "ALL"
        till_today = bool(self.gen_till_today_var.get())
        apply_roster = bool(self.gen_apply_roster_var.get())
        efsr_paths = {k: v.get().strip() for k, v in self.efsr_vars.items() if v.get().strip()}
        has_src = bool(src and os.path.exists(src))
        if not has_src and not efsr_paths.get("attendance"):
            messagebox.showwarning(
                "Missing File",
                "Please select a valid Form J report or at least the EFSR Attendance Report.",
            )
            return

        pf = run_preflight_check(src, efsr_paths or None, self.policy)
        if pf["warnings"]:
            warn_txt = "\n• ".join(pf["warnings"])
            if not messagebox.askyesno(
                "Pre-Flight Check Warning",
                f"Potential issues detected:\n\n• {warn_txt}\n\nDo you want to continue anyway?",
            ):
                return

        cur_out = self.gen_out_var.get().strip()
        base_src = src if has_src else efsr_paths.get("attendance", "")
        if cur_out:
            cur_p = Path(cur_out)
            init_dir = str(cur_p.parent) if cur_p.parent else str(Path(base_src).parent)
            init_file = cur_p.name
        else:
            src_p = Path(base_src)
            init_dir = str(src_p.parent)
            init_file = f"Attendance_{src_p.stem}.xlsx"

        out = filedialog.asksaveasfilename(
            title="Save Attendance Register As",
            initialdir=init_dir,
            initialfile=init_file,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out:
            return
        self.gen_out_var.set(out)

        self.gen_btn.configure(state="disabled")
        self._set_busy(True, "Generating attendance...")
        self._log(f"--- Generating attendance ({comp}) ---")

        def worker() -> None:
            try:
                res = generate_attendance(
                    src, out, comp, self.policy, log_cb=self._log,
                    efsr_paths=efsr_paths or None,
                    till_current_date=till_today,
                    apply_shift_roster=apply_roster,
                )
                nim = res["not_in_master"]
                msg = (
                    f"Generated attendance for {res['employees']} employee(s).\n"
                    f"LEFT skipped: {res['left_skipped']} | Excluded: {res['excl_skipped']} | "
                    f"Other company: {res['comp_skipped']}\n"
                    f"Not in master: {len(nim)}\n\nSaved to:\n{res['out_path']}"
                )
                self.after(0, lambda: self.open_file_btn.configure(state="normal"))
                self.after(0, lambda: self.open_dir_btn.configure(state="normal"))
                self.after(0, lambda: self._sync_last_session(form_j=src, finalised=str(res["out_path"]), efsr_map=self.efsr_vars))
                self.after(0, self._refresh_comp_assign_tree)
                out_saved = str(res["out_path"])
                self.after(0, lambda m=msg, p=out_saved: (messagebox.showinfo("Success", m), self._open_review_records_dialog(p, title_prefix="Generated Records")))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.gen_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()





    # ------------------------------------------------------------------
    # Tab 2: Update Finalised File
    # ------------------------------------------------------------------
    def _build_update_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="2. Update Finalised")

        today = dt_mod.date.today()
        self.upd_src_var = tk.StringVar()
        self.upd_fin_var = tk.StringVar()
        self.upd_mo_var = tk.StringVar(value=str(today.month))
        self.upd_yr_var = tk.StringVar(value=str(today.year))
        self.upd_lo_var = tk.StringVar(value="1")
        self.upd_hi_var = tk.StringVar(value="31")
        self.upd_till_today_var = tk.BooleanVar(value=True)
        self.upd_apply_roster_var = tk.BooleanVar(value=True)
        self.upd_overwrite_var = tk.BooleanVar(value=False)
        self.upd_efsr_vars: dict[str, tk.StringVar] = {
            "attendance": tk.StringVar(),
            "checkin": tk.StringVar(),
            "tasks": tk.StringVar(),
            "leave": tk.StringVar(),
            "distance": tk.StringVar(),
        }

        card = self._make_scrollable_card(tab, padding=16)
        card.columnconfigure(1, weight=1)
        card.rowconfigure(5, weight=1)

        ttk.Label(
            card, text="Sync a date range from Form J and/or EFSR into an existing finalised file (creates _backup automatically).",
            style="Muted.TLabel",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

        ttk.Label(card, text="Form J Report:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        self.upd_src_cb = ttk.Combobox(card, textvariable=self.upd_src_var, values=[])
        self.upd_src_cb.grid(row=1, column=1, sticky="ew", padx=10)
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._pick_upd_src).grid(row=1, column=2)

        ttk.Label(card, text="Finalised File (.xlsx/.xlsm):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        self.upd_fin_cb = ttk.Combobox(card, textvariable=self.upd_fin_var, values=[])
        self.upd_fin_cb.grid(row=2, column=1, sticky="ew", padx=10)
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._pick_upd_fin).grid(row=2, column=2)

        rng_frm = ttk.Frame(card, style="Card.TFrame")
        rng_frm.grid(row=3, column=1, columnspan=2, sticky="w", padx=10, pady=4)
        ttk.Label(card, text="Date Range:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        rng_r1 = ttk.Frame(rng_frm, style="Card.TFrame")
        rng_r1.pack(fill="x", anchor="w")
        ttk.Label(rng_r1, text="Month (1-12):", style="Card.TLabel").pack(side="left")
        ttk.Entry(rng_r1, textvariable=self.upd_mo_var, width=5).pack(side="left", padx=(6, 14))
        ttk.Label(rng_r1, text="Year:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rng_r1, textvariable=self.upd_yr_var, width=7).pack(side="left", padx=(6, 14))
        self.upd_from_var = tk.StringVar()
        self.upd_to_var = tk.StringVar()
        self._make_month_range_bar(
            rng_frm, self.upd_from_var, self.upd_to_var,
            on_apply=lambda: self._apply_quick_month_to_vars(self.upd_from_var, self.upd_to_var, self.upd_mo_var, self.upd_yr_var),
            on_export=lambda: self._export_db_month_range_excel(self.upd_from_var, self.upd_to_var, "Update_Finalised_Range"),
            label="Month Range:",
        ).pack(fill="x", anchor="w", pady=(4, 0))
        ttk.Label(rng_r1, text="From Day:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rng_r1, textvariable=self.upd_lo_var, width=5).pack(side="left", padx=(6, 14))
        ttk.Label(rng_r1, text="To Day:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rng_r1, textvariable=self.upd_hi_var, width=5).pack(side="left", padx=6)
        rng_r2 = ttk.Frame(rng_frm, style="Card.TFrame")
        rng_r2.pack(fill="x", anchor="w", pady=(4, 0))
        ttk.Checkbutton(
            rng_r2, text="Calculate till current date", variable=self.upd_till_today_var,
        ).pack(side="left")
        ttk.Checkbutton(
            rng_r2, text="Overwrite existing cells", variable=self.upd_overwrite_var,
        ).pack(side="left", padx=(16, 0))
        ttk.Checkbutton(
            rng_r2, text="Apply Time Slots / Roster", variable=self.upd_apply_roster_var,
        ).pack(side="left", padx=(16, 0))

        self._build_efsr_picker_box(card, self.upd_efsr_vars, row=4)

        self.upd_employees: list[tuple[str, int, str, str, str, str]] = []
        self.upd_checked_ids: set[str] = set()
        self._upd_search_after: str | None = None
        self.upd_search_var = tk.StringVar()
        self.upd_comp_flt = tk.StringVar(value="ALL")
        self.upd_type_flt = tk.StringVar(value="ALL")
        self.upd_scheme_flt = tk.StringVar(value="ALL")

        emp_box = ttk.LabelFrame(
            card,
            text=" Filter Employees (Optional — leave unchecked to update ALL, or search & check 1+ employees) ",
            padding=8,
        )
        emp_box.grid(row=5, column=0, columnspan=3, sticky="nsew", pady=(8, 4))
        emp_box.rowconfigure(2, weight=1)
        emp_box.columnconfigure(0, weight=1)

        eflt = ttk.Frame(emp_box, style="Card.TFrame")
        eflt.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Label(eflt, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(eflt, textvariable=self.upd_search_var, width=22).pack(side="left", padx=6)
        self.upd_search_var.trace_add("write", lambda *_: self._schedule_upd_filter())
        self.upd_sel_lbl = ttk.Label(eflt, text="Checked: 0 (All)", style="Muted.TLabel")
        self.upd_sel_lbl.pack(side="left", padx=(4, 6))
        ttk.Button(
            eflt, text="Load from File", style="Secondary.TButton",
            command=lambda: self._load_upd_employees(silent=False),
        ).pack(side="right")
        def _clear_upd_all() -> None:
            self.upd_search_var.set("")
            self.upd_comp_flt.set("ALL")
            self.upd_type_flt.set("ALL")
            self.upd_scheme_flt.set("ALL")
            self._toggle_all_upd(False)
            self._filter_upd_employees()

        ttk.Button(
            eflt, text="Clear", style="Secondary.TButton",
            command=_clear_upd_all,
        ).pack(side="right", padx=(0, 4))
        ttk.Button(
            eflt, text="Select All (Filtered)", style="Secondary.TButton",
            command=lambda: self._toggle_all_upd(True),
        ).pack(side="right", padx=(0, 4))

        eflt2 = ttk.Frame(emp_box, style="Card.TFrame")
        eflt2.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        for flt_lbl, flt_var, flt_vals, w in (
            ("Company:", self.upd_comp_flt, get_company_codes(include_all=True, include_none=True), 8),
            ("Type:", self.upd_type_flt, ["ALL", "ESSL", "EFSR", "ESSL+EFSR"], 10),
            ("Scheme:", self.upd_scheme_flt, ["ALL"] + ACTIVE_SCHEMES, 9),
        ):
            ttk.Label(eflt2, text=flt_lbl, style="Card.TLabel").pack(side="left", padx=(0, 4))
            cb_u = ttk.Combobox(eflt2, textvariable=flt_var, values=flt_vals, state="readonly", width=w)
            cb_u.pack(side="left", padx=(0, 10))
            cb_u.bind("<<ComboboxSelected>>", lambda _e: self._filter_upd_employees())
            if flt_lbl == "Company:":
                self._register_company_cb(cb_u, include_all=True, include_none=True)

        self.upd_tree = ttk.Treeview(
            emp_box,
            columns=("sel", "id", "name", "dept", "comp", "scheme"),
            show="headings",
            style="Modern.Treeview",
            selectmode="browse",
            height=6,
        )
        for col, title, w, anc in (
            ("sel", CHECK_OFF, 36, "center"),
            ("id", "Emp ID", 72, "w"),
            ("name", "Name", 210, "w"),
            ("dept", "Department", 130, "w"),
            ("comp", "Company", 75, "center"),
            ("scheme", "Scheme", 80, "center"),
        ):
            self.upd_tree.heading(col, text=title)
            self.upd_tree.column(col, width=w, minwidth=w, anchor=anc, stretch=False)
        self.upd_tree.tag_configure("odd", background="#F8FAFC")
        self.upd_tree.tag_configure("even", background="#FFFFFF")
        usb = ttk.Scrollbar(emp_box, orient="vertical", command=self.upd_tree.yview)
        usb_x = ttk.Scrollbar(emp_box, orient="horizontal", command=self.upd_tree.xview)
        self.upd_tree.configure(yscrollcommand=usb.set, xscrollcommand=usb_x.set)
        self.upd_tree.grid(row=2, column=0, sticky="nsew")
        usb.grid(row=2, column=1, sticky="ns")
        usb_x.grid(row=3, column=0, sticky="ew")
        self.upd_tree.bind("<Button-1>", self._on_upd_tree_click)

        btn_frm = ttk.Frame(card, style="Card.TFrame")
        btn_frm.grid(row=6, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.upd_btn = ttk.Button(btn_frm, text="Update Finalised File", style="Primary.TButton", command=self._run_update)
        self.upd_btn.pack(side="left")
        ttk.Button(
            btn_frm, text="Rollback Last Update", style="Secondary.TButton",
            command=lambda: self._rollback_sheet(self.upd_fin_var, lambda: self._load_upd_employees(silent=True)),
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_frm, text="Payroll Summary (.xlsx)", style="Secondary.TButton",
            command=lambda: self._open_payroll_summary_dialog(self.upd_fin_var),
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_frm, text="Lock / Unlock Month...", style="Secondary.TButton",
            command=lambda: self._open_month_lock_dialog(self.upd_mo_var.get(), self.upd_yr_var.get()),
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_frm, text="Review Records...", style="Secondary.TButton",
            command=lambda: self._open_review_records_dialog(
                self.upd_fin_var.get().strip(),
                day_from=int(self.upd_lo_var.get() or 1),
                day_to=int(self.upd_hi_var.get() or 31),
                target_emp_ids=sorted(self.upd_checked_ids) if self.upd_checked_ids else None,
                title_prefix="Updated Records",
            ),
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_frm, text="Delete Selected Record(s)", style="Danger.TButton",
            command=self._delete_selected_from_final_excel,
        ).pack(side="left", padx=(8, 0))

    def _delete_selected_from_final_excel(self) -> None:
        fin = self.upd_fin_var.get().strip()
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Please select a valid Finalised File (.xlsx/.xlsm) first.")
            return
        target_ids = {str(x) for x in self.upd_checked_ids if str(x).strip()}
        if not target_ids:
            sel = self.upd_tree.selection()
            if sel:
                vals = self.upd_tree.item(sel[0], "values")
                if vals and len(vals) > 1 and str(vals[1]).strip():
                    target_ids.add(norm_id(str(vals[1]).strip()))
        if not target_ids:
            messagebox.showwarning("No Selection", "Check (☑) or select one or more employee(s) to delete from the Finalised Attendance Excel.")
            return
        if not messagebox.askyesno(
            "Confirm Delete",
            f"Delete {len(target_ids)} selected employee record(s) from:\n{fin}\n\n"
            "(An automatic backup will be saved before deleting.)",
        ):
            return
        try:
            res = delete_employees_from_finalised_excel(fin, target_ids)
            self._audit("DELETED_FINAL_EXCEL", Path(fin).name, f"{len(target_ids)} emp(s)", f"deleted_rows={res['deleted']}")
            self._log(f"Deleted {res['deleted']} row(s) from {Path(fin).name} (Backup: {res['backup_path']}).")
            self._load_upd_employees(silent=True)
            messagebox.showinfo(
                "Deleted",
                f"Deleted {res['deleted']} row(s) from {Path(fin).name}.\nBackup saved: {res['backup_path']}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Delete Error", self._friendly_error(exc))

    def _pick_upd_src(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Form J Report",
            filetypes=[("Excel files", "*.xls *.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.upd_src_var.set(path)
            self._sync_last_session(form_j=path)

    def _pick_upd_fin(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Finalised Attendance File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.upd_fin_var.set(path)
            self._sync_last_session(finalised=path)

    def _load_upd_employees(self, silent: bool = False) -> None:
        path = self.upd_fin_var.get().strip()
        if not path or not os.path.exists(path):
            if not silent:
                messagebox.showwarning("Missing File", "Please select a valid Finalised File first.")
            return
        try:
            self.upd_employees = load_sheet_employees_multi(path)
            self.upd_checked_ids.clear()
            self._filter_upd_employees()
            self._log(f"Loaded {len(self.upd_employees)} employee(s) for Update Finalised filter.")
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            if not silent:
                messagebox.showerror("Error", self._friendly_error(exc))

    def _schedule_upd_filter(self) -> None:
        if self._upd_search_after is not None:
            self.after_cancel(self._upd_search_after)
        self._upd_search_after = self.after(120, self._filter_upd_employees)

    def _filter_upd_employees(self) -> None:
        self._upd_search_after = None
        for item in self.upd_tree.get_children():
            self.upd_tree.delete(item)
        term = self.upd_search_var.get().strip().lower().split()
        c_flt = self.upd_comp_flt.get().strip().upper()
        t_flt = self.upd_type_flt.get().strip().upper()
        s_flt = self.upd_scheme_flt.get().strip().upper()
        mst = merged_master(self.policy)
        row_idx = 0
        for sh_title, row, emp_id, name, dept, comp in self.upd_employees:
            nid = norm_id(emp_id)
            rec_m = mst.get(nid)
            scheme = (rec_m[9] if rec_m else "") or ""
            emp_t = (rec_m[4] if rec_m else "") or ""
            comp_eff = (comp or sh_title).strip().upper()
            if c_flt != "ALL" and comp_eff != c_flt:
                continue
            if t_flt != "ALL" and emp_t.strip().upper() != t_flt:
                continue
            if s_flt != "ALL" and scheme.strip().upper() != s_flt:
                continue
            hay = f"{emp_id} {name} {dept} {comp} {scheme} {sh_title}".lower()
            if all(w in hay for w in term):
                iid = f"{sh_title}::{row}::{nid}"
                chk = CHECK_ON if nid in self.upd_checked_ids else CHECK_OFF
                tag = "odd" if row_idx % 2 else "even"
                self.upd_tree.insert(
                    "", "end", iid=iid,
                    values=(chk, emp_id, name, dept, comp or sh_title, scheme or "-"),
                    tags=(tag,),
                )
                row_idx += 1
        self._update_upd_sel_label()
        self._autofit_tree_columns(self.upd_tree)

    def _update_upd_sel_label(self) -> None:
        n = len(self.upd_checked_ids)
        self.upd_sel_lbl.configure(
            text=f"Checked: {n} (Selected only)" if n else "Checked: 0 (All)"
        )
        items = self.upd_tree.get_children()
        all_on = bool(items) and all(self.upd_tree.item(i, "values")[0] == CHECK_ON for i in items)
        self.upd_tree.heading("sel", text=CHECK_ON if all_on else CHECK_OFF)

    def _on_upd_tree_click(self, event) -> str | None:
        region = self.upd_tree.identify("region", event.x, event.y)
        if region == "heading" and self.upd_tree.identify_column(event.x) == "#1":
            items = self.upd_tree.get_children()
            all_on = bool(items) and all(self.upd_tree.item(i, "values")[0] == CHECK_ON for i in items)
            self._toggle_all_upd(not all_on)
            return "break"
        iid = self.upd_tree.identify_row(event.y)
        if not iid:
            return None
        vals = list(self.upd_tree.item(iid, "values"))
        nid = norm_id(vals[1])
        if nid in self.upd_checked_ids:
            self.upd_checked_ids.discard(nid)
            vals[0] = CHECK_OFF
        else:
            self.upd_checked_ids.add(nid)
            vals[0] = CHECK_ON
        self.upd_tree.item(iid, values=vals)
        self.upd_tree.selection_set(iid)
        self._update_upd_sel_label()
        return "break"

    def _toggle_all_upd(self, state: bool) -> None:
        for iid in self.upd_tree.get_children():
            vals = list(self.upd_tree.item(iid, "values"))
            nid = norm_id(vals[1])
            if state:
                self.upd_checked_ids.add(nid)
                vals[0] = CHECK_ON
            else:
                self.upd_checked_ids.discard(nid)
                vals[0] = CHECK_OFF
            self.upd_tree.item(iid, values=vals)
        self._update_upd_sel_label()

    def _run_update(self) -> None:
        src = self.upd_src_var.get().strip()
        fin = self.upd_fin_var.get().strip()
        till_today = bool(self.upd_till_today_var.get())
        apply_roster = bool(self.upd_apply_roster_var.get())
        overwrite_ex = bool(self.upd_overwrite_var.get())
        efsr_paths = {k: v.get().strip() for k, v in self.upd_efsr_vars.items() if v.get().strip()}
        has_src = bool(src and os.path.exists(src))
        if not has_src and not efsr_paths.get("attendance"):
            messagebox.showwarning("Missing File", "Please select a valid Form J report or EFSR Attendance Report.")
            return
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Please select a valid finalised .xlsx/.xlsm file.")
            return
        try:
            mo = int(self.upd_mo_var.get().strip())
            yr = int(self.upd_yr_var.get().strip())
            lo = int(self.upd_lo_var.get().strip())
            hi = int(self.upd_hi_var.get().strip())
            if not (1 <= mo <= 12) or yr < 2000:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid Date", "Enter valid Month (1-12), Year (e.g. 2026), and From/To days (1-31).")
            return

        pf = run_preflight_check(src, efsr_paths or None, self.policy, month=mo, year=yr)
        if pf["warnings"]:
            warn_txt = "\n• ".join(pf["warnings"])
            if not messagebox.askyesno(
                "Pre-Flight Check Warning",
                f"Potential issues detected:\n\n• {warn_txt}\n\nDo you want to continue anyway?",
            ):
                return

        target_ids = set(self.upd_checked_ids) if self.upd_checked_ids else None
        scope_txt = f"{len(target_ids)} selected employee(s)" if target_ids else "ALL employees"

        self.upd_btn.configure(state="disabled")
        self._set_busy(True, f"Updating {mo:02d}/{yr} days {lo}..{hi} ({scope_txt})...")
        self._log(f"--- Updating finalised file for {mo:02d}/{yr} days {lo}..{hi} ({scope_txt}) ---")

        def worker() -> None:
            _com_init = False
            try:
                import pythoncom
                pythoncom.CoInitialize()
                _com_init = True
            except Exception:
                pass
            try:
                res = update_finalised_attendance(
                    src, fin, lo, hi, self.policy, log_cb=self._log, month=mo, year=yr,
                    efsr_paths=efsr_paths or None,
                    till_current_date=till_today,
                    target_emp_ids=target_ids,
                    overwrite_existing=overwrite_ex,
                    apply_shift_roster=apply_roster,
                )
                msg = (
                    f"Updated {res['updated']} employee(s).\n"
                    f"WO/PH -> PW/HW: {res['off_updated']} | WO/PH kept: {res['off_kept']}\n"
                    f"Blank cells filled: {res['filled_blank']} | Existing kept: {res['skipped_existing']}\n"
                    f"Type mismatches synced from Master: {res.get('type_updated', 0)}\n"
                    f"Backup: {res['backup_path']}"
                )
                self.after(0, lambda: self._sync_last_session(
                    form_j=src, finalised=fin, efsr_map=self.upd_efsr_vars,
                    month=str(mo), year=str(yr),
                ))
                self.after(0, lambda m=msg, p=fin, d1=lo, d2=hi, tids=target_ids: (
                    messagebox.showinfo("Update Complete", m),
                    self._open_review_records_dialog(p, day_from=d1, day_to=d2, target_emp_ids=tids, title_prefix="Updated Records"),
                ))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                if _com_init:
                    try:
                        import pythoncom
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.upd_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()





    # ------------------------------------------------------------------
    # Tab 3: Rules & Lists (with proper Add/Remove listboxes)
    # ------------------------------------------------------------------
    def _build_settings_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="3. Rules & Lists")

        wrap = self._make_scrollable_card(tab, padding=14)

        pol_frm = ttk.LabelFrame(wrap, text="Late-Mark & Working Hours Policy", style="Card.TLabelframe")
        pol_frm.pack(fill="x", pady=(0, 10))

        self.std_in_var = tk.StringVar(value=hm(self.policy.std_in))
        self.grace_upto_var = tk.StringVar(value=hm(self.policy.grace_upto))
        self.grace_max_var = tk.StringVar(value=str(self.policy.grace_max))
        self.full_day_var = tk.StringVar(value=hm(self.policy.full_day_mins))
        self.eg_min_var = tk.StringVar(value=hm(self.policy.early_going_mins))
        self.hd_min_var = tk.StringVar(value=hm(self.policy.half_day_mins))
        self.woph_full_var = tk.StringVar(value=hm(self.policy.wo_ph_full_day_mins))

        ttk.Label(pol_frm, text="Std IN (HH:MM):", style="Card.TLabel").grid(row=0, column=0, padx=(10, 4), pady=(8, 4), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.std_in_var, width=7).grid(row=0, column=1, padx=4, pady=(8, 4), sticky="w")
        ttk.Label(pol_frm, text="Grace Cut-off:", style="Card.TLabel").grid(row=0, column=2, padx=(10, 4), pady=(8, 4), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.grace_upto_var, width=7).grid(row=0, column=3, padx=4, pady=(8, 4), sticky="w")
        ttk.Label(pol_frm, text="Grace / Month:", style="Card.TLabel").grid(row=0, column=4, padx=(10, 4), pady=(8, 4), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.grace_max_var, width=5).grid(row=0, column=5, padx=4, pady=(8, 4), sticky="w")

        ttk.Label(pol_frm, text="Full Day Hrs:", style="Card.TLabel").grid(row=1, column=0, padx=(10, 4), pady=(0, 6), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.full_day_var, width=7).grid(row=1, column=1, padx=4, pady=(0, 6), sticky="w")
        ttk.Label(pol_frm, text="Early Going <:", style="Card.TLabel").grid(row=1, column=2, padx=(10, 4), pady=(0, 6), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.eg_min_var, width=7).grid(row=1, column=3, padx=4, pady=(0, 6), sticky="w")
        ttk.Label(pol_frm, text="Half Day <:", style="Card.TLabel").grid(row=1, column=4, padx=(10, 4), pady=(0, 6), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.hd_min_var, width=5).grid(row=1, column=5, padx=4, pady=(0, 6), sticky="w")
        ttk.Label(pol_frm, text="WO/PH Full Hrs:", style="Card.TLabel").grid(row=1, column=6, padx=(10, 4), pady=(0, 6), sticky="w")
        ttk.Entry(pol_frm, textvariable=self.woph_full_var, width=7).grid(row=1, column=7, padx=(4, 10), pady=(0, 6), sticky="w")

        pol_btns = ttk.Frame(pol_frm, style="Card.TFrame")
        pol_btns.grid(row=2, column=0, columnspan=8, sticky="w", padx=10, pady=(0, 8))
        ttk.Button(pol_btns, text="Save Rules", style="Primary.TButton", command=self._save_rules).pack(side="left", padx=(0, 6))
        ttk.Button(pol_btns, text="Reset Default", style="Secondary.TButton", command=self._reset_global_rules).pack(side="left", padx=(0, 6))
        ttk.Button(pol_btns, text="Status Colors...", style="Secondary.TButton", command=self._open_status_colors_dialog).pack(side="left", padx=(0, 6))
        ttk.Button(pol_btns, text="Shift / Time Slots & Roster...", style="Primary.TButton", command=self._open_shift_roster_dialog).pack(side="left")

        lists_frm = ttk.Frame(wrap, style="Card.TFrame")
        lists_frm.pack(fill="both", expand=True)
        lists_frm.columnconfigure(0, weight=1)
        lists_frm.columnconfigure(1, weight=1)
        lists_frm.rowconfigure(0, weight=1)
        lists_frm.rowconfigure(1, weight=1)

        # Row 0, Col 0: Department / Type Rules card
        dep_frm = ttk.LabelFrame(lists_frm, text="Department & Type Rules (Time / Working Hrs / Sat WO)", style="Card.TLabelframe")
        dep_frm.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 6))
        dep_top = ttk.Frame(dep_frm, style="Card.TFrame")
        dep_top.pack(fill="x", padx=8, pady=(6, 4))
        dep_top.columnconfigure(5, weight=1)
        self.dep_scope_var = tk.StringVar(value="Department")
        self.dep_name_var = tk.StringVar()
        self.dep_in_var = tk.StringVar(value="10:00")
        self.dep_cut_var = tk.StringVar(value="10:15")
        self.dep_fd_var = tk.StringVar()
        self.dep_eg_var = tk.StringVar()
        self.dep_hd_var = tk.StringVar()
        self.dep_sat_var = tk.StringVar(value="Default (2nd Sat)")
        all_depts = sorted({rec[1].strip() for rec in merged_master(self.policy).values() if rec[1].strip()})
        all_types = ["ESSL", "EFSR", "ESSL+EFSR"]

        ttk.Label(dep_top, text="Criteria:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        dep_scope_cb = ttk.Combobox(
            dep_top, textvariable=self.dep_scope_var, values=["Department", "Emp Type"], state="readonly", width=11,
        )
        dep_scope_cb.grid(row=0, column=1, sticky="w", padx=(4, 6), pady=(0, 4))
        self.dep_target_cb = ttk.Combobox(dep_top, textvariable=self.dep_name_var, values=all_depts)
        self.dep_target_cb.grid(row=0, column=2, columnspan=4, sticky="ew", pady=(0, 4))
        self._bind_combobox_partial_search(self.dep_target_cb, all_depts)

        def _on_dep_scope_change(_e=None) -> None:
            vals = all_types if self.dep_scope_var.get() == "Emp Type" else all_depts
            self.dep_target_cb.configure(values=vals)
            self._bind_combobox_partial_search(self.dep_target_cb, vals)

        dep_scope_cb.bind("<<ComboboxSelected>>", _on_dep_scope_change)

        ttk.Label(dep_top, text="IN:", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        ttk.Entry(dep_top, textvariable=self.dep_in_var, width=6).grid(row=1, column=1, sticky="w", padx=(4, 6))
        ttk.Label(dep_top, text="Cut-off:", style="Card.TLabel").grid(row=1, column=2, sticky="w")
        ttk.Entry(dep_top, textvariable=self.dep_cut_var, width=6).grid(row=1, column=3, sticky="w", padx=(4, 6))
        ttk.Label(dep_top, text="Full Hrs:", style="Card.TLabel").grid(row=1, column=4, sticky="w")
        ttk.Entry(dep_top, textvariable=self.dep_fd_var, width=6).grid(row=1, column=5, sticky="w", padx=4)

        ttk.Label(dep_top, text="EG<:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=(3, 0))
        ttk.Entry(dep_top, textvariable=self.dep_eg_var, width=6).grid(row=2, column=1, sticky="w", padx=(4, 6), pady=(3, 0))
        ttk.Label(dep_top, text="HD<:", style="Card.TLabel").grid(row=2, column=2, sticky="w", pady=(3, 0))
        ttk.Entry(dep_top, textvariable=self.dep_hd_var, width=6).grid(row=2, column=3, sticky="w", padx=(4, 6), pady=(3, 0))
        ttk.Label(dep_top, text="Sat WO:", style="Card.TLabel").grid(row=2, column=4, sticky="w", pady=(3, 0))
        ttk.Combobox(
            dep_top, textvariable=self.dep_sat_var,
            values=["Default (2nd Sat)", "Every Sat", "No Sat"], state="readonly", width=12,
        ).grid(row=2, column=5, sticky="w", padx=4, pady=(3, 0))

        dep_btns = ttk.Frame(dep_frm, style="Card.TFrame")
        dep_btns.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Button(dep_btns, text="Save / Update Rule", style="Secondary.TButton", command=self._save_dept_rule).pack(side="left", padx=(0, 4))
        ttk.Button(dep_btns, text="Delete Checked", style="Danger.TButton", command=self._remove_dept_rule).pack(side="left")

        dep_tf = ttk.Frame(dep_frm, style="Card.TFrame")
        dep_tf.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        dep_tf.rowconfigure(0, weight=1)
        dep_tf.columnconfigure(0, weight=1)
        self.dep_tree = ttk.Treeview(
            dep_tf, columns=("sel", "rule"), show="headings", height=5, style="Modern.Treeview", selectmode="browse",
        )
        self.dep_tree.heading("sel", text=CHECK_OFF)
        self.dep_tree.heading("rule", text="Department / Type Rule")
        self.dep_tree.column("sel", width=36, minwidth=36, anchor="center", stretch=False)
        self.dep_tree.column("rule", width=260, minwidth=180, anchor="w", stretch=False)
        dep_vsb = ttk.Scrollbar(dep_tf, orient="vertical", command=self.dep_tree.yview)
        dep_hsb = ttk.Scrollbar(dep_tf, orient="horizontal", command=self.dep_tree.xview)
        self.dep_tree.configure(yscrollcommand=dep_vsb.set, xscrollcommand=dep_hsb.set)
        self.dep_tree.grid(row=0, column=0, sticky="nsew")
        dep_vsb.grid(row=0, column=1, sticky="ns")
        dep_hsb.grid(row=1, column=0, sticky="ew")
        self.dep_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.dep_tree, self._on_dept_rule_select))

        # Row 0, Col 1: Employee Time Rules card
        emp_frm = ttk.LabelFrame(lists_frm, text="Employee Rules (Time / Working Hrs / Sat WO)", style="Card.TLabelframe")
        emp_frm.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 6))
        emp_top = ttk.Frame(emp_frm, style="Card.TFrame")
        emp_top.pack(fill="x", padx=8, pady=(6, 4))
        emp_top.columnconfigure(5, weight=1)
        self.emp_rule_id_var = tk.StringVar()
        self.emp_rule_in_var = tk.StringVar(value="10:00")
        self.emp_rule_cut_var = tk.StringVar(value="10:15")
        self.emp_rule_fd_var = tk.StringVar()
        self.emp_rule_eg_var = tk.StringVar()
        self.emp_rule_hd_var = tk.StringVar()
        self.emp_rule_sat_var = tk.StringVar(value="Default (2nd Sat)")
        self.emp_rule_nolm_var = tk.BooleanVar(value=False)
        emp_choices = sorted(
            f"{rec[3]} - {rec[0] or rec[2]}" for rec in merged_master(self.policy).values()
        )
        ttk.Label(emp_top, text="Emp:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        emp_rule_cb = ttk.Combobox(emp_top, textvariable=self.emp_rule_id_var, values=emp_choices)
        emp_rule_cb.grid(
            row=0, column=1, columnspan=5, sticky="ew", padx=(4, 0), pady=(0, 4)
        )
        self._bind_combobox_partial_search(emp_rule_cb, emp_choices)
        ttk.Label(emp_top, text="IN:", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        ttk.Entry(emp_top, textvariable=self.emp_rule_in_var, width=6).grid(row=1, column=1, sticky="w", padx=(4, 6))
        ttk.Label(emp_top, text="Cut-off:", style="Card.TLabel").grid(row=1, column=2, sticky="w")
        ttk.Entry(emp_top, textvariable=self.emp_rule_cut_var, width=6).grid(row=1, column=3, sticky="w", padx=(4, 6))
        ttk.Label(emp_top, text="Full Hrs:", style="Card.TLabel").grid(row=1, column=4, sticky="w")
        ttk.Entry(emp_top, textvariable=self.emp_rule_fd_var, width=6).grid(row=1, column=5, sticky="w", padx=4)

        ttk.Label(emp_top, text="EG<:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=(3, 0))
        ttk.Entry(emp_top, textvariable=self.emp_rule_eg_var, width=6).grid(row=2, column=1, sticky="w", padx=(4, 6), pady=(3, 0))
        ttk.Label(emp_top, text="HD<:", style="Card.TLabel").grid(row=2, column=2, sticky="w", pady=(3, 0))
        ttk.Entry(emp_top, textvariable=self.emp_rule_hd_var, width=6).grid(row=2, column=3, sticky="w", padx=(4, 6), pady=(3, 0))
        ttk.Combobox(
            emp_top, textvariable=self.emp_rule_sat_var,
            values=["Default (2nd Sat)", "Every Sat", "No Sat"], state="readonly", width=13,
        ).grid(row=2, column=4, sticky="w", padx=2, pady=(3, 0))
        ttk.Checkbutton(
            emp_top, text="No LM", variable=self.emp_rule_nolm_var, style="Card.TCheckbutton"
        ).grid(row=2, column=5, sticky="w", padx=(4, 0), pady=(3, 0))

        emp_btns = ttk.Frame(emp_frm, style="Card.TFrame")
        emp_btns.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Button(emp_btns, text="Save / Update Rule", style="Secondary.TButton", command=self._save_emp_rule).pack(side="left", padx=(0, 4))
        ttk.Button(emp_btns, text="Delete Checked", style="Danger.TButton", command=self._remove_emp_rule).pack(side="left")

        emp_tf = ttk.Frame(emp_frm, style="Card.TFrame")
        emp_tf.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        emp_tf.rowconfigure(0, weight=1)
        emp_tf.columnconfigure(0, weight=1)
        self.emp_rule_tree = ttk.Treeview(
            emp_tf, columns=("sel", "rule"), show="headings", height=5, style="Modern.Treeview", selectmode="browse",
        )
        self.emp_rule_tree.heading("sel", text=CHECK_OFF)
        self.emp_rule_tree.heading("rule", text="Employee Rule")
        self.emp_rule_tree.column("sel", width=36, minwidth=36, anchor="center", stretch=False)
        self.emp_rule_tree.column("rule", width=260, minwidth=180, anchor="w", stretch=False)
        emp_vsb = ttk.Scrollbar(emp_tf, orient="vertical", command=self.emp_rule_tree.yview)
        emp_hsb = ttk.Scrollbar(emp_tf, orient="horizontal", command=self.emp_rule_tree.xview)
        self.emp_rule_tree.configure(yscrollcommand=emp_vsb.set, xscrollcommand=emp_hsb.set)
        self.emp_rule_tree.grid(row=0, column=0, sticky="nsew")
        emp_vsb.grid(row=0, column=1, sticky="ns")
        emp_hsb.grid(row=1, column=0, sticky="ew")
        self.emp_rule_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.emp_rule_tree, self._on_emp_rule_select))

        # Row 1, Col 0: Exclusions card
        ex_frm = ttk.LabelFrame(lists_frm, text="Excluded Employee IDs", style="Card.TLabelframe")
        ex_frm.grid(row=1, column=0, sticky="nsew", padx=(0, 6), pady=(4, 0))
        ex_top = ttk.Frame(ex_frm, style="Card.TFrame")
        ex_top.pack(fill="x", padx=8, pady=6)
        self.ex_add_var = tk.StringVar()
        ttk.Entry(ex_top, textvariable=self.ex_add_var, width=12).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(ex_top, text="+ Add", style="Secondary.TButton", command=self._add_exclusion).pack(side="left", padx=(0, 4))
        ttk.Button(ex_top, text="Remove Checked", style="Secondary.TButton", command=self._remove_exclusion).pack(side="left")

        ex_tf = ttk.Frame(ex_frm, style="Card.TFrame")
        ex_tf.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        ex_tf.rowconfigure(0, weight=1)
        ex_tf.columnconfigure(0, weight=1)
        self.ex_tree = ttk.Treeview(
            ex_tf, columns=("sel", "val"), show="headings", height=5, style="Modern.Treeview", selectmode="browse",
        )
        self.ex_tree.heading("sel", text=CHECK_OFF)
        self.ex_tree.heading("val", text="Employee ID")
        self.ex_tree.column("sel", width=36, minwidth=36, anchor="center", stretch=False)
        self.ex_tree.column("val", width=220, minwidth=150, anchor="w", stretch=False)
        ex_vsb = ttk.Scrollbar(ex_tf, orient="vertical", command=self.ex_tree.yview)
        ex_hsb = ttk.Scrollbar(ex_tf, orient="horizontal", command=self.ex_tree.xview)
        self.ex_tree.configure(yscrollcommand=ex_vsb.set, xscrollcommand=ex_hsb.set)
        self.ex_tree.grid(row=0, column=0, sticky="nsew")
        ex_vsb.grid(row=0, column=1, sticky="ns")
        ex_hsb.grid(row=1, column=0, sticky="ew")
        self.ex_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.ex_tree))

        # Row 1, Col 1: Holidays card
        ph_frm = ttk.LabelFrame(lists_frm, text="Public Holidays (YYYY-MM-DD)", style="Card.TLabelframe")
        ph_frm.grid(row=1, column=1, sticky="nsew", padx=(6, 0), pady=(4, 0))
        ph_top = ttk.Frame(ph_frm, style="Card.TFrame")
        ph_top.pack(fill="x", padx=8, pady=6)
        self.ph_add_var = tk.StringVar()
        ttk.Entry(ph_top, textvariable=self.ph_add_var, width=12).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(ph_top, text="+ Add", style="Secondary.TButton", command=self._add_holiday).pack(side="left", padx=(0, 4))
        ttk.Button(ph_top, text="Remove Checked", style="Secondary.TButton", command=self._remove_holiday).pack(side="left")

        ph_tf = ttk.Frame(ph_frm, style="Card.TFrame")
        ph_tf.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        ph_tf.rowconfigure(0, weight=1)
        ph_tf.columnconfigure(0, weight=1)
        self.ph_tree = ttk.Treeview(
            ph_tf, columns=("sel", "val"), show="headings", height=5, style="Modern.Treeview", selectmode="browse",
        )
        self.ph_tree.heading("sel", text=CHECK_OFF)
        self.ph_tree.heading("val", text="Holiday Date")
        self.ph_tree.column("sel", width=36, minwidth=36, anchor="center", stretch=False)
        self.ph_tree.column("val", width=220, minwidth=150, anchor="w", stretch=False)
        ph_vsb = ttk.Scrollbar(ph_tf, orient="vertical", command=self.ph_tree.yview)
        ph_hsb = ttk.Scrollbar(ph_tf, orient="horizontal", command=self.ph_tree.xview)
        self.ph_tree.configure(yscrollcommand=ph_vsb.set, xscrollcommand=ph_hsb.set)
        self.ph_tree.grid(row=0, column=0, sticky="nsew")
        ph_vsb.grid(row=0, column=1, sticky="ns")
        ph_hsb.grid(row=1, column=0, sticky="ew")
        self.ph_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.ph_tree))

        # Database & Multi-PC Sync Card
        db_frm = ttk.LabelFrame(wrap, text="Database & Multi-PC Sync", style="Card.TLabelframe", padding=8)
        db_frm.pack(fill="x", pady=(10, 0))
        self.db_path_lbl_var = tk.StringVar(value=f"Active DB: {db_path()}")
        ttk.Label(db_frm, textvariable=self.db_path_lbl_var, style="Muted.TLabel").pack(anchor="w", pady=(0, 6))
        db_btns = ttk.Frame(db_frm, style="Card.TFrame")
        db_btns.pack(fill="x")
        ttk.Button(db_btns, text="Set Shared DB Folder...", style="Secondary.TButton", command=self._set_shared_db_folder).pack(side="left", padx=(0, 6))
        ttk.Button(db_btns, text="Use Local DB", style="Secondary.TButton", command=self._reset_local_db_folder).pack(side="left", padx=(0, 6))
        ttk.Button(db_btns, text="Export DB Backup (.zip)", style="Secondary.TButton", command=self._export_db_zip).pack(side="left", padx=(0, 6))
        ttk.Button(db_btns, text="Import DB Backup (.zip)", style="Secondary.TButton", command=self._import_db_zip).pack(side="left", padx=(0, 6))
        ttk.Button(db_btns, text="Sync DB...", style="Secondary.TButton", command=self._open_sync_db_dialog).pack(side="left")

        self._refresh_settings_lists()

    def _on_check_tree_click(self, event, tree: ttk.Treeview, on_row_click=None) -> str | None:
        region = tree.identify("region", event.x, event.y)
        if region == "heading" and tree.identify_column(event.x) == "#1":
            items = tree.get_children()
            all_checked = items and all(tree.item(i, "values")[0] == CHECK_ON for i in items)
            new_chk = CHECK_OFF if all_checked else CHECK_ON
            for i in items:
                vals = list(tree.item(i, "values"))
                vals[0] = new_chk
                tree.item(i, values=vals)
            tree.heading("sel", text=new_chk)
            return "break"
        iid = tree.identify_row(event.y)
        if not iid:
            return None
        col = tree.identify_column(event.x)
        if col == "#1" or on_row_click is None:
            vals = list(tree.item(iid, "values"))
            vals[0] = CHECK_OFF if vals[0] == CHECK_ON else CHECK_ON
            tree.item(iid, values=vals)
            if on_row_click is not None:
                tree.selection_set(iid)
                on_row_click(iid)
            return "break"
        tree.selection_set(iid)
        on_row_click(iid)
        return None

    def _checked_tree_values(self, tree: ttk.Treeview, col_idx: int = 1) -> list[str]:
        out: list[str] = []
        for iid in tree.get_children():
            vals = tree.item(iid, "values")
            if vals and vals[0] == CHECK_ON:
                out.append(str(vals[col_idx]))
        return out

    @staticmethod
    def _sat_label_to_mode(lbl: str) -> str:
        if lbl == "Every Sat":
            return "all_sat"
        if lbl == "No Sat":
            return "no_sat"
        return "default"

    @staticmethod
    def _sat_mode_to_label(mode: str) -> str:
        if mode == "all_sat":
            return "Every Sat"
        if mode == "no_sat":
            return "No Sat"
        return "Default (2nd Sat)"

    @staticmethod
    def _format_rule_summary(r: dict[str, object]) -> str:
        parts: list[str] = []
        if "std_in" in r and r["std_in"] is not None:
            parts.append(f"IN {hm(int(r['std_in']))}")
            parts.append(f"Cut-off {hm(int(r.get('grace_upto', r['std_in'])))}")
        if "full_day_mins" in r and r["full_day_mins"] is not None:
            parts.append(f"FD {hm(int(r['full_day_mins']))}")
        if "early_going_mins" in r and r["early_going_mins"] is not None:
            parts.append(f"EG<{hm(int(r['early_going_mins']))}")
        if "half_day_mins" in r and r["half_day_mins"] is not None:
            parts.append(f"HD<{hm(int(r['half_day_mins']))}")
        sat_m = str(r.get("sat_wo_mode", "default")).lower()
        if sat_m == "all_sat":
            parts.append("Every Sat WO")
        elif sat_m == "no_sat":
            parts.append("No Sat WO")
        if r.get("no_late"):
            parts.append("No LM")
        return " | ".join(parts)

    def _parse_rule_fields(
        self,
        in_s: str,
        cut_s: str,
        fd_s: str,
        eg_s: str,
        hd_s: str,
        sat_lbl: str,
        no_late: bool | None = None,
    ) -> dict[str, object] | None:
        entry: dict[str, object] = {}
        in_t, cut_t = in_s.strip(), cut_s.strip()
        if in_t or cut_t:
            s_in = parse_hm(in_t)
            g_up = parse_hm(cut_t) if cut_t else s_in
            if s_in < 0 or g_up < s_in:
                messagebox.showwarning("Invalid Time", "Enter valid HH:MM times (Cut-off >= IN).")
                return None
            entry["std_in"] = s_in
            entry["grace_upto"] = g_up

        for label, raw, key in (
            ("Full Day Hrs", fd_s.strip(), "full_day_mins"),
            ("Early Going <", eg_s.strip(), "early_going_mins"),
            ("Half Day <", hd_s.strip(), "half_day_mins"),
        ):
            if raw:
                mins = parse_hm(raw)
                if mins < 30:
                    messagebox.showwarning("Invalid Hours", f"Enter valid HH:MM for {label} (e.g. 08:30).")
                    return None
                entry[key] = mins

        sat_mode = self._sat_label_to_mode(sat_lbl)
        if sat_mode != "default":
            entry["sat_wo_mode"] = sat_mode
        if no_late:
            entry["no_late"] = True
        if not entry:
            messagebox.showwarning("Empty Rule", "Enter at least one rule criteria (IN/Cut-off, Working Hours, Sat WO, or No LM).")
            return None
        return entry

    def _refresh_settings_lists(self) -> None:
        for t in (self.ex_tree, self.dep_tree, self.emp_rule_tree, self.ph_tree):
            for item in t.get_children():
                t.delete(item)
            t.heading("sel", text=CHECK_OFF)

        for eid in sorted(self.policy.exclude_ids.keys()):
            self.ex_tree.insert("", "end", values=(CHECK_OFF, eid))

        for dep in sorted(self.policy.dept_rules.keys()):
            r = self.policy.dept_rules[dep]
            self.dep_tree.insert("", "end", values=(CHECK_OFF, f"{dep} -> {self._format_rule_summary(r)}"))
        for typ in sorted(self.policy.type_rules.keys()):
            r = self.policy.type_rules[typ]
            self.dep_tree.insert("", "end", values=(CHECK_OFF, f"Type: {typ} -> {self._format_rule_summary(r)}"))

        # Predefined (built-in) department / type rules
        dept_keys_lower = {k.strip().lower() for k in self.policy.dept_rules.keys()}
        type_keys_lower = {k.strip().lower() for k in self.policy.type_rules.keys()}
        if "r & d" not in dept_keys_lower:
            self.dep_tree.insert("", "end", values=(CHECK_OFF, "R & D -> IN 10:15 | Cut-off 10:15 [Built-in]"))
        if "rcp" not in type_keys_lower:
            self.dep_tree.insert("", "end", values=(CHECK_OFF, "Type: RCP -> IN 10:00 | Cut-off 10:00 [Built-in]"))

        mst = merged_master(self.policy)
        for eid in sorted(self.policy.emp_rules.keys()):
            er = self.policy.emp_rules[eid]
            rec = mst.get(eid)
            nm = f" ({rec[0] or rec[2]})" if rec else ""
            self.emp_rule_tree.insert(
                "", "end",
                values=(CHECK_OFF, f"{eid}{nm} -> {self._format_rule_summary(er)}"),
            )

        # Predefined (built-in) employee rules & exceptions
        builtin_emp_rules = [
            ("1261", "IN 11:00 | Cut-off 11:00 [Built-in]"),
            ("1451", "IN 11:00 | Cut-off 11:00 [Built-in]"),
            ("1671", "IN 11:00 | Cut-off 11:00 [Built-in]"),
            ("1283", "IN 10:00 | Cut-off 10:00 [Built-in]"),
            ("1360", "IN 10:00 | Cut-off 10:00 [Built-in]"),
            ("1502", "IN 10:00 | Cut-off 10:00 [Built-in]"),
            ("1209", "No Late Mark [Built-in]"),
            ("1124", "FD 07:00 [Built-in]"),
            ("1679", "Every Sat WO [Built-in]"),
        ]
        for eid, desc in builtin_emp_rules:
            if eid in self.policy.emp_rules and eid not in ("1124", "1679"):
                continue
            rec = mst.get(eid)
            nm = f" ({rec[0] or rec[2]})" if rec else ""
            self.emp_rule_tree.insert("", "end", values=(CHECK_OFF, f"{eid}{nm} -> {desc}"))

        for ph in sorted(self.policy.public_holidays):
            self.ph_tree.insert("", "end", values=(CHECK_OFF, ph))

        for t in (self.dep_tree, self.emp_rule_tree, self.ex_tree, self.ph_tree):
            self._autofit_tree_columns(t, max_col_width=520)

    def _on_emp_rule_select(self, iid: str) -> None:
        vals = self.emp_rule_tree.item(iid, "values")
        if not vals:
            return
        line = str(vals[1])
        left_part = line.split(" -> ", 1)[0].strip()
        eid = norm_id(left_part.split(" (", 1)[0].strip())
        er = self.policy.emp_rules.get(eid)
        if er:
            self.emp_rule_id_var.set(left_part.replace(" (", " - ").rstrip(")"))
            self.emp_rule_in_var.set(hm(int(er["std_in"])) if er.get("std_in") is not None else "")
            self.emp_rule_cut_var.set(hm(int(er["grace_upto"])) if er.get("grace_upto") is not None else "")
            self.emp_rule_fd_var.set(hm(int(er["full_day_mins"])) if er.get("full_day_mins") is not None else "")
            self.emp_rule_eg_var.set(hm(int(er["early_going_mins"])) if er.get("early_going_mins") is not None else "")
            self.emp_rule_hd_var.set(hm(int(er["half_day_mins"])) if er.get("half_day_mins") is not None else "")
            self.emp_rule_sat_var.set(self._sat_mode_to_label(str(er.get("sat_wo_mode", "default"))))
            self.emp_rule_nolm_var.set(bool(er.get("no_late", False)))
        elif "[Built-in]" in line:
            self.emp_rule_id_var.set(left_part.replace(" (", " - ").rstrip(")"))
            self.emp_rule_fd_var.set("07:00" if eid == "1124" else "")
            self.emp_rule_eg_var.set("")
            self.emp_rule_hd_var.set("")
            self.emp_rule_sat_var.set("Every Sat" if eid == "1679" else "Default (2nd Sat)")
            if eid in ("1261", "1451", "1671"):
                self.emp_rule_in_var.set("11:00")
                self.emp_rule_cut_var.set("11:00")
                self.emp_rule_nolm_var.set(False)
            elif eid in ("1283", "1360", "1502"):
                self.emp_rule_in_var.set("10:00")
                self.emp_rule_cut_var.set("10:00")
                self.emp_rule_nolm_var.set(False)
            elif eid == "1209":
                self.emp_rule_in_var.set(hm(self.policy.std_in))
                self.emp_rule_cut_var.set(hm(self.policy.grace_upto))
                self.emp_rule_nolm_var.set(True)
            else:
                self.emp_rule_in_var.set("")
                self.emp_rule_cut_var.set("")
                self.emp_rule_nolm_var.set(False)

    def _save_emp_rule(self) -> None:
        raw = self.emp_rule_id_var.get().strip()
        eid = norm_id(raw.split(" - ", 1)[0].strip())
        if not eid:
            messagebox.showwarning("Emp ID Required", "Select or enter an Employee ID.")
            return
        entry = self._parse_rule_fields(
            self.emp_rule_in_var.get(),
            self.emp_rule_cut_var.get(),
            self.emp_rule_fd_var.get(),
            self.emp_rule_eg_var.get(),
            self.emp_rule_hd_var.get(),
            self.emp_rule_sat_var.get(),
            no_late=bool(self.emp_rule_nolm_var.get()),
        )
        if entry is None:
            return
        existed = eid in self.policy.emp_rules
        self.policy.emp_rules[eid] = entry
        save_config(self.policy)
        self._refresh_settings_lists()
        action = "Updated" if existed else "Saved"
        self._log(f"{action} emp rule: {eid} -> {self._format_rule_summary(entry)}")

    def _remove_emp_rule(self) -> None:
        checked = self._checked_tree_values(self.emp_rule_tree)
        if not checked:
            messagebox.showwarning("No Selection", "Check one or more employee rules to delete.")
            return
        custom_checked = [line for line in checked if "[Built-in]" not in line]
        if not custom_checked:
            messagebox.showinfo(
                "Built-in Rule",
                "Built-in rules and exceptions cannot be deleted.\nTo change an employee's rule, select them and click 'Save / Update Rule'.",
            )
            return
        if not messagebox.askyesno("Delete Rule(s)", f"Delete {len(custom_checked)} checked custom employee rule(s)?"):
            return
        for line in custom_checked:
            left_part = line.split(" -> ", 1)[0].strip()
            eid = norm_id(left_part.split(" (", 1)[0].strip())
            self.policy.emp_rules.pop(eid, None)
        save_config(self.policy)
        self._refresh_settings_lists()
        self._log(f"Deleted {len(custom_checked)} employee time rule(s).")

    def _on_dept_rule_select(self, iid: str) -> None:
        vals = self.dep_tree.item(iid, "values")
        if not vals:
            return
        line = str(vals[1])
        target = line.split(" -> ", 1)[0].strip()
        is_type = target.startswith("Type:")
        key = target.replace("Type:", "", 1).strip() if is_type else target
        rule = self.policy.type_rules.get(key) if is_type else self.policy.dept_rules.get(key)
        self.dep_scope_var.set("Emp Type" if is_type else "Department")
        self.dep_name_var.set(key)
        if rule:
            self.dep_in_var.set(hm(int(rule["std_in"])) if rule.get("std_in") is not None else "")
            self.dep_cut_var.set(hm(int(rule["grace_upto"])) if rule.get("grace_upto") is not None else "")
            self.dep_fd_var.set(hm(int(rule["full_day_mins"])) if rule.get("full_day_mins") is not None else "")
            self.dep_eg_var.set(hm(int(rule["early_going_mins"])) if rule.get("early_going_mins") is not None else "")
            self.dep_hd_var.set(hm(int(rule["half_day_mins"])) if rule.get("half_day_mins") is not None else "")
            self.dep_sat_var.set(self._sat_mode_to_label(str(rule.get("sat_wo_mode", "default"))))
        elif key == "R & D":
            self.dep_in_var.set("10:15")
            self.dep_cut_var.set("10:15")
            self.dep_fd_var.set("")
            self.dep_eg_var.set("")
            self.dep_hd_var.set("")
            self.dep_sat_var.set("Default (2nd Sat)")
        elif key == "RCP":
            self.dep_in_var.set("10:00")
            self.dep_cut_var.set("10:00")
            self.dep_fd_var.set("")
            self.dep_eg_var.set("")
            self.dep_hd_var.set("")
            self.dep_sat_var.set("Default (2nd Sat)")

    def _save_dept_rule(self) -> None:
        scope = self.dep_scope_var.get().strip()
        target = self.dep_name_var.get().strip()
        if not target:
            messagebox.showwarning("Target Required", f"Select or type a {scope.lower()}.")
            return
        entry = self._parse_rule_fields(
            self.dep_in_var.get(),
            self.dep_cut_var.get(),
            self.dep_fd_var.get(),
            self.dep_eg_var.get(),
            self.dep_hd_var.get(),
            self.dep_sat_var.get(),
        )
        if entry is None:
            return
        store = self.policy.type_rules if scope == "Emp Type" else self.policy.dept_rules
        key = target.upper() if scope == "Emp Type" else target
        existed = any(k.strip().lower() == key.lower() for k in store)
        for existing in list(store.keys()):
            if existing.strip().lower() == key.lower():
                del store[existing]
        store[key] = entry
        save_config(self.policy)
        self._refresh_settings_lists()
        action = "Updated" if existed else "Saved"
        self._log(f"{action} {scope.lower()} rule: {key} -> {self._format_rule_summary(entry)}")

    def _remove_dept_rule(self) -> None:
        checked = self._checked_tree_values(self.dep_tree)
        if not checked:
            messagebox.showwarning("No Selection", "Check one or more department/type rules to delete.")
            return
        custom_checked = [line for line in checked if "[Built-in]" not in line]
        if not custom_checked:
            messagebox.showinfo(
                "Built-in Rule",
                "Built-in rules cannot be deleted.\nTo customize 'R & D' or 'RCP', select it and click 'Save / Update Rule'.",
            )
            return
        if not messagebox.askyesno("Delete Rule(s)", f"Delete {len(custom_checked)} checked custom rule(s)?"):
            return
        for line in custom_checked:
            target = line.split(" -> ", 1)[0].strip()
            if target.startswith("Type:"):
                self.policy.type_rules.pop(target.replace("Type:", "", 1).strip(), None)
            else:
                self.policy.dept_rules.pop(target, None)
        save_config(self.policy)
        self._refresh_settings_lists()
        self._log(f"Deleted {len(custom_checked)} department/type rule(s).")

    def _reset_global_rules(self) -> None:
        if not messagebox.askyesno("Reset Policy", "Reset global late-mark & working-hour rules to default?"):
            return
        self.policy.std_in = 570
        self.policy.grace_upto = 585
        self.policy.grace_max = 3
        self.policy.full_day_mins = 510
        self.policy.early_going_mins = 360
        self.policy.half_day_mins = 210
        self.policy.wo_ph_full_day_mins = 420
        self.std_in_var.set("09:30")
        self.grace_upto_var.set("09:45")
        self.grace_max_var.set("3")
        self.full_day_var.set("08:30")
        self.eg_min_var.set("06:00")
        self.hd_min_var.set("03:30")
        self.woph_full_var.set("07:00")
        save_config(self.policy)
        self._log("Reset global late-mark & working-hour rules to default.")

    def _open_shift_roster_dialog(self) -> None:
        """Open Shift / Time Slots & Multi-Employee Roster Manager (3 tabs)."""
        try:
            seed_default_shift_definitions()
        except Exception:
            pass

        dlg = tk.Toplevel(self)
        dlg.title("Shift / Time Slots & Multi-Employee Roster")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg, width=1020, height=660)

        master_map = merged_master(self.policy)
        emp_list = sorted(
            [
                (norm_id(k), str(v[0] or k).strip(), str(v[1] or "").strip(), str(v[5] or "").strip().upper())
                for k, v in master_map.items()
                if not is_left_id(k, self.policy)
            ],
            key=lambda x: (x[1].lower(), x[0]),
        )
        emp_name_by_id = {e[0]: e[1] for e in emp_list}
        emp_dept_by_id = {e[0]: e[2] for e in emp_list}
        uname = str((self.current_user or {}).get("username") or "admin")

        hdr = ttk.Frame(dlg, style="Card.TFrame", padding=(14, 10, 14, 4))
        hdr.pack(fill="x")
        ttk.Label(hdr, text="Shift / Time Slots & Roster", style="Card.TLabel", font=("Segoe UI", 12, "bold")).pack(side="left")
        ttk.Label(
            hdr,
            text="Rule priority: Global → RCP/R&D → Dept → Type → Static Emp → Date-Wise Time Slot (Roster WO overrides Sun/2nd Sat)",
            style="Muted.TLabel",
        ).pack(side="left", padx=(14, 0))

        nb_s = ttk.Notebook(dlg)
        nb_s.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        # ==================== TAB 1: TIME SLOT DEFINITIONS ====================
        t_def = ttk.Frame(nb_s, style="Card.TFrame", padding=10)
        nb_s.add(t_def, text="1. Time Slots (Definitions)")

        def_cols = ("code", "name", "in", "grace", "out", "full", "eg", "hd", "woph", "night", "nolm")
        tr_def = ttk.Treeview(t_def, columns=def_cols, show="headings", style="Modern.Treeview", height=9)
        for c, h, w in (
            ("code", "Code", 70), ("name", "Time Slot Name", 190), ("in", "Std IN", 65),
            ("grace", "Grace", 65), ("out", "Std OUT", 68), ("full", "Full Hrs", 68),
            ("eg", "EG <", 60), ("hd", "HD <", 60), ("woph", "WO/PH Full", 78),
            ("night", "Night?", 58), ("nolm", "No LM?", 62),
        ):
            tr_def.heading(c, text=h)
            tr_def.column(c, width=w, anchor="w" if c == "name" else "center")
        tr_def.pack(fill="x", pady=(0, 8))

        def_form = ttk.LabelFrame(t_def, text="Add / Edit Time Slot", style="Card.TLabelframe", padding=10)
        def_form.pack(fill="x", pady=(0, 6))
        v_scode = tk.StringVar()
        v_sname = tk.StringVar()
        v_sin = tk.StringVar(value="09:30")
        v_sgr = tk.StringVar(value="09:45")
        v_sout = tk.StringVar(value="18:00")
        v_sfull = tk.StringVar(value="08:30")
        v_seg = tk.StringVar(value="06:00")
        v_shd = tk.StringVar(value="03:30")
        v_swoph = tk.StringVar(value="07:00")
        v_snight = tk.BooleanVar(value=False)
        v_snolm = tk.BooleanVar(value=False)

        for ci, (lbl, var, w) in enumerate([
            ("Code *:", v_scode, 9), ("Slot Name:", v_sname, 24),
            ("Std IN:", v_sin, 7), ("Grace:", v_sgr, 7), ("Std OUT:", v_sout, 7),
        ]):
            ttk.Label(def_form, text=lbl, style="Card.TLabel").grid(row=0, column=ci * 2, sticky="e", padx=(6, 3), pady=4)
            ttk.Entry(def_form, textvariable=var, width=w).grid(row=0, column=ci * 2 + 1, sticky="w", padx=(0, 6), pady=4)

        for ci, (lbl, var, w) in enumerate([
            ("Full Hrs:", v_sfull, 7), ("EG <:", v_seg, 7), ("HD <:", v_shd, 7), ("WO/PH:", v_swoph, 7),
        ]):
            ttk.Label(def_form, text=lbl, style="Card.TLabel").grid(row=1, column=ci * 2, sticky="e", padx=(6, 3), pady=4)
            ttk.Entry(def_form, textvariable=var, width=w).grid(row=1, column=ci * 2 + 1, sticky="w", padx=(0, 6), pady=4)

        chk_f = ttk.Frame(def_form, style="Card.TFrame")
        chk_f.grid(row=1, column=8, columnspan=2, sticky="w", padx=6)
        ttk.Checkbutton(chk_f, text="Night Shift", variable=v_snight).pack(side="left", padx=(0, 8))
        ttk.Checkbutton(chk_f, text="No LM", variable=v_snolm).pack(side="left")

        shift_defs_cache: list[dict[str, object]] = []

        def _slot_choices() -> list[str]:
            return [f"{s['shift_code']} — {s['shift_name']}" for s in shift_defs_cache] + ["WO — Weekly Off (Override Sun/2nd Sat)"]

        def _reload_defs() -> None:
            nonlocal shift_defs_cache
            shift_defs_cache = list_shift_definitions(active_only=False)
            for iid in tr_def.get_children():
                tr_def.delete(iid)
            for s in shift_defs_cache:
                tr_def.insert("", "end", iid=str(s["shift_code"]), values=(
                    s["shift_code"], s["shift_name"],
                    hm(int(s["std_in"])), hm(int(s["grace_upto"])), hm(int(s["std_out"])),
                    hm(int(s["full_day_mins"])), hm(int(s["early_going_mins"])),
                    hm(int(s["half_day_mins"])), hm(int(s["wo_ph_full_day_mins"])),
                    "Yes" if int(s["is_night_shift"]) else "No",
                    "Yes" if int(s["no_late"]) else "No",
                ))
            self._apply_tree_grid_stripes(tr_def)
            if "asgn_slot_cb" in locals() or asgn_slot_cb_ref:
                cb_w = asgn_slot_cb_ref[0]
                ch_s = _slot_choices()
                cb_w.configure(values=ch_s)
                if ch_s and not v_asgn_slot.get():
                    v_asgn_slot.set(ch_s[0])

        def _on_def_select(_e=None) -> None:
            sel = tr_def.selection()
            if not sel:
                return
            code = sel[0]
            s = next((x for x in shift_defs_cache if str(x["shift_code"]) == code), None)
            if not s:
                return
            v_scode.set(str(s["shift_code"]))
            v_sname.set(str(s["shift_name"]))
            v_sin.set(hm(int(s["std_in"])))
            v_sgr.set(hm(int(s["grace_upto"])))
            v_sout.set(hm(int(s["std_out"])))
            v_sfull.set(hm(int(s["full_day_mins"])))
            v_seg.set(hm(int(s["early_going_mins"])))
            v_shd.set(hm(int(s["half_day_mins"])))
            v_swoph.set(hm(int(s["wo_ph_full_day_mins"])))
            v_snight.set(bool(int(s["is_night_shift"])))
            v_snolm.set(bool(int(s["no_late"])))

        tr_def.bind("<<TreeviewSelect>>", _on_def_select)

        def _save_def() -> None:
            try:
                upsert_shift_definition(
                    shift_code=v_scode.get(),
                    shift_name=v_sname.get(),
                    std_in=parse_hm(v_sin.get()),
                    grace_upto=parse_hm(v_sgr.get()),
                    std_out=parse_hm(v_sout.get()),
                    full_day_mins=parse_hm(v_sfull.get()),
                    early_going_mins=parse_hm(v_seg.get()),
                    half_day_mins=parse_hm(v_shd.get()),
                    wo_ph_full_day_mins=parse_hm(v_swoph.get()),
                    is_night_shift=bool(v_snight.get()),
                    no_late=bool(v_snolm.get()),
                )
                self._audit("SHIFT_SLOT_SAVED", "Rules", v_scode.get().strip().upper(), v_sname.get().strip())
                _reload_defs()
            except Exception as exc:
                messagebox.showerror("Time Slot Error", str(exc), parent=dlg)

        def _del_def() -> None:
            sel = tr_def.selection()
            if not sel:
                return
            code = sel[0]
            if not messagebox.askyesno("Delete Time Slot", f"Delete time slot '{code}'?", parent=dlg):
                return
            delete_shift_definition(code)
            self._audit("SHIFT_SLOT_DELETED", "Rules", code, "")
            _reload_defs()

        def_bf = ttk.Frame(t_def, style="Card.TFrame")
        def_bf.pack(fill="x", pady=(4, 0))
        ttk.Button(def_bf, text="Save Time Slot", style="Primary.TButton", command=_save_def).pack(side="left", padx=(0, 6))
        ttk.Button(def_bf, text="Delete Selected", style="Danger.TButton", command=_del_def).pack(side="left")

        # ==================== TAB 2: ASSIGN MULTIPLE EMPLOYEES ====================
        t_asgn = ttk.Frame(nb_s, style="Card.TFrame", padding=10)
        nb_s.add(t_asgn, text="2. Assign Multiple Employees")

        af_top = ttk.Frame(t_asgn, style="Card.TFrame")
        af_top.pack(fill="x", pady=(0, 6))
        v_af_comp = tk.StringVar(value="ALL")
        v_af_dept = tk.StringVar(value="ALL")
        v_af_srch = tk.StringVar()
        depts_all = ["ALL"] + sorted({e[2] for e in emp_list if e[2]})
        comps_all = get_company_codes(include_all=True)

        ttk.Label(af_top, text="Company:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(af_top, textvariable=v_af_comp, values=comps_all, state="readonly", width=10).pack(side="left", padx=(4, 10))
        ttk.Label(af_top, text="Dept:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(af_top, textvariable=v_af_dept, values=depts_all, state="readonly", width=16).pack(side="left", padx=(4, 10))
        ttk.Label(af_top, text="Search (ID/Name):", style="Card.TLabel").pack(side="left")
        ent_as = ttk.Entry(af_top, textvariable=v_af_srch, width=22)
        ent_as.pack(side="left", padx=(4, 10))
        v_asgn_cnt = tk.StringVar(value="Selected: 0")
        ttk.Label(af_top, textvariable=v_asgn_cnt, style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(side="right")

        asgn_checked: set[str] = set()
        tr_emp = ttk.Treeview(t_asgn, columns=("chk", "id", "name", "dept", "comp"), show="headings", style="Modern.Treeview", height=11)
        for c, h, w in (("chk", "☑", 42), ("id", "Emp ID", 80), ("name", "Employee Name", 240), ("dept", "Department", 160), ("comp", "Company", 80)):
            tr_emp.heading(c, text=h)
            tr_emp.column(c, width=w, anchor="w" if c in ("name", "dept") else "center")
        tr_emp.pack(fill="both", expand=True, pady=(0, 6))

        def _refresh_emp_list(*_a) -> None:
            fc = v_af_comp.get().strip().upper()
            fd = v_af_dept.get().strip().lower()
            q = v_af_srch.get().strip().lower()
            for iid in tr_emp.get_children():
                tr_emp.delete(iid)
            for eid, nm, dept, comp in emp_list:
                if fc != "ALL" and comp != fc:
                    continue
                if fd != "all" and dept.lower() != fd:
                    continue
                if q and q not in eid.lower() and q not in nm.lower():
                    continue
                mark = "☑" if eid in asgn_checked else "☐"
                tr_emp.insert("", "end", iid=eid, values=(mark, eid, nm, dept, comp))
            self._apply_tree_grid_stripes(tr_emp)
            v_asgn_cnt.set(f"Selected: {len(asgn_checked)}")

        def _toggle_emp_chk(event) -> None:
            iid = tr_emp.identify_row(event.y)
            if not iid:
                return
            if iid in asgn_checked:
                asgn_checked.remove(iid)
            else:
                asgn_checked.add(iid)
            vals = list(tr_emp.item(iid, "values"))
            vals[0] = "☑" if iid in asgn_checked else "☐"
            tr_emp.item(iid, values=vals)
            v_asgn_cnt.set(f"Selected: {len(asgn_checked)}")

        tr_emp.bind("<Button-1>", _toggle_emp_chk)
        v_af_comp.trace_add("write", _refresh_emp_list)
        v_af_dept.trace_add("write", _refresh_emp_list)
        v_af_srch.trace_add("write", _refresh_emp_list)

        sel_bar = ttk.Frame(t_asgn, style="Card.TFrame")
        sel_bar.pack(fill="x", pady=(0, 6))
        def _sel_all_vis() -> None:
            for iid in tr_emp.get_children():
                asgn_checked.add(iid)
            _refresh_emp_list()
        def _clr_all() -> None:
            asgn_checked.clear()
            _refresh_emp_list()
        ttk.Button(sel_bar, text="Select All Filtered", style="Secondary.TButton", command=_sel_all_vis).pack(side="left", padx=(0, 6))
        ttk.Button(sel_bar, text="Clear Selection", style="Secondary.TButton", command=_clr_all).pack(side="left")

        cfg_f = ttk.LabelFrame(t_asgn, text="Time Slot & Date Range Settings", style="Card.TLabelframe", padding=8)
        cfg_f.pack(fill="x")
        today_d = dt_mod.date.today()
        d1_s = today_d.replace(day=1).strftime("%d-%b-%Y")
        d2_s = today_d.replace(day=calendar.monthrange(today_d.year, today_d.month)[1]).strftime("%d-%b-%Y")
        v_asgn_slot = tk.StringVar()
        v_asgn_from = tk.StringVar(value=d1_s)
        v_asgn_to = tk.StringVar(value=d2_s)
        v_asgn_wo = tk.StringVar(value="Keep Default")
        v_asgn_mode = tk.StringVar(value="overwrite")
        v_asgn_rmk = tk.StringVar()
        wd_vars = [tk.BooleanVar(value=True) for _ in range(7)]

        r0 = ttk.Frame(cfg_f, style="Card.TFrame")
        r0.pack(fill="x", pady=(0, 5))
        ttk.Label(r0, text="Time Slot:", style="Card.TLabel").pack(side="left")
        asgn_slot_cb = ttk.Combobox(r0, textvariable=v_asgn_slot, state="readonly", width=30)
        asgn_slot_cb.pack(side="left", padx=(4, 10))
        asgn_slot_cb_ref = [asgn_slot_cb]
        ttk.Label(r0, text="From:", style="Card.TLabel").pack(side="left")
        ttk.Entry(r0, textvariable=v_asgn_from, width=12).pack(side="left", padx=(4, 2))
        ttk.Button(r0, text="📅", width=3, command=lambda: self._open_date_picker(dlg, v_asgn_from)).pack(side="left", padx=(0, 8))
        ttk.Label(r0, text="To:", style="Card.TLabel").pack(side="left")
        ttk.Entry(r0, textvariable=v_asgn_to, width=12).pack(side="left", padx=(4, 2))
        ttk.Button(r0, text="📅", width=3, command=lambda: self._open_date_picker(dlg, v_asgn_to)).pack(side="left", padx=(0, 10))
        ttk.Label(r0, text="Weekly Off:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(
            r0, textvariable=v_asgn_wo, state="readonly", width=13,
            values=["Keep Default", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
        ).pack(side="left", padx=4)

        r1 = ttk.Frame(cfg_f, style="Card.TFrame")
        r1.pack(fill="x", pady=(0, 5))
        ttk.Label(r1, text="Days:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        for i, dlbl in enumerate(("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")):
            ttk.Checkbutton(r1, text=dlbl, variable=wd_vars[i]).pack(side="left", padx=(0, 6))
        ttk.Label(r1, text="Mode:", style="Card.TLabel").pack(side="left", padx=(14, 4))
        ttk.Radiobutton(r1, text="Overwrite", variable=v_asgn_mode, value="overwrite").pack(side="left", padx=(0, 6))
        ttk.Radiobutton(r1, text="Fill blanks only", variable=v_asgn_mode, value="fill").pack(side="left")

        r2 = ttk.Frame(cfg_f, style="Card.TFrame")
        r2.pack(fill="x")
        ttk.Label(r2, text="Remarks:", style="Card.TLabel").pack(side="left")
        ttk.Entry(r2, textvariable=v_asgn_rmk, width=38).pack(side="left", padx=(4, 12))

        def _apply_multi() -> None:
            if not asgn_checked:
                messagebox.showwarning("No Employees", "Select at least one employee checkbox.", parent=dlg)
                return
            sl_raw = v_asgn_slot.get().strip()
            if not sl_raw:
                messagebox.showwarning("No Time Slot", "Select a Time Slot first.", parent=dlg)
                return
            scode = sl_raw.split("—")[0].strip().upper()
            try:
                d_from = dt_mod.date.fromisoformat(parse_dmy_to_iso(v_asgn_from.get().strip()))
                d_to = dt_mod.date.fromisoformat(parse_dmy_to_iso(v_asgn_to.get().strip()))
            except Exception:
                messagebox.showerror("Invalid Dates", "Enter valid From / To dates (DD-MMM-YYYY).", parent=dlg)
                return
            if d_to < d_from:
                messagebox.showerror("Invalid Range", "To Date must be on or after From Date.", parent=dlg)
                return
            wd_map = {"Monday": 0, "Tuesday": 1, "Wednesday": 2, "Thursday": 3, "Friday": 4, "Saturday": 5, "Sunday": 6}
            wo_wd = wd_map.get(v_asgn_wo.get().strip())
            active_wds = {i for i in range(7) if wd_vars[i].get()}
            entries: list[dict[str, object]] = []
            cur_d = d_from
            while cur_d <= d_to:
                if wo_wd is not None and cur_d.weekday() == wo_wd:
                    for eid in sorted(asgn_checked):
                        entries.append({"emp_id": eid, "roster_date": cur_d.isoformat(), "shift_code": "WO", "remarks": v_asgn_rmk.get().strip()})
                elif cur_d.weekday() in active_wds:
                    for eid in sorted(asgn_checked):
                        entries.append({"emp_id": eid, "roster_date": cur_d.isoformat(), "shift_code": scode, "remarks": v_asgn_rmk.get().strip()})
                cur_d += dt_mod.timedelta(days=1)
            if not entries:
                messagebox.showwarning("Nothing to Save", "No matching dates found for the selected weekdays.", parent=dlg)
                return
            overwrite = (v_asgn_mode.get() == "overwrite")
            if not messagebox.askyesno(
                "Confirm Assignment",
                f"Assign '{scode}' to {len(asgn_checked)} employee(s) ({len(entries)} day entries)\n"
                f"from {d_from.strftime('%d-%b-%Y')} to {d_to.strftime('%d-%b-%Y')}?\n\n"
                f"Mode: {'Overwrite existing' if overwrite else 'Fill blanks only'}",
                parent=dlg,
            ):
                return
            res_b = bulk_upsert_shift_roster(entries, overwrite=overwrite, updated_by=uname)
            self._audit("SHIFT_ROSTER_ASSIGN", "Rules", scode, f"emps={len(asgn_checked)}, saved={res_b['saved']}, range={d_from}..{d_to}")
            messagebox.showinfo("Saved", f"Saved {res_b['saved']} roster entry(ies) (skipped: {res_b['skipped']}).", parent=dlg)
            _reload_roster()

        ttk.Button(r2, text="Apply Time Slots to Selected Employees", style="Primary.TButton", command=_apply_multi).pack(side="right")

        # ==================== TAB 3: ROSTER VIEW & EXCEL UPLOAD ====================
        t_ros = ttk.Frame(nb_s, style="Card.TFrame", padding=10)
        nb_s.add(t_ros, text="3. Roster View & Excel Upload")

        rf_top = ttk.Frame(t_ros, style="Card.TFrame")
        rf_top.pack(fill="x", pady=(0, 6))
        v_rf_from = tk.StringVar(value=d1_s)
        v_rf_to = tk.StringVar(value=d2_s)
        v_rf_srch = tk.StringVar()
        ttk.Label(rf_top, text="From:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rf_top, textvariable=v_rf_from, width=12).pack(side="left", padx=(4, 2))
        ttk.Button(rf_top, text="📅", width=3, command=lambda: self._open_date_picker(dlg, v_rf_from)).pack(side="left", padx=(0, 8))
        ttk.Label(rf_top, text="To:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rf_top, textvariable=v_rf_to, width=12).pack(side="left", padx=(4, 2))
        ttk.Button(rf_top, text="📅", width=3, command=lambda: self._open_date_picker(dlg, v_rf_to)).pack(side="left", padx=(0, 8))
        ttk.Label(rf_top, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rf_top, textvariable=v_rf_srch, width=16).pack(side="left", padx=(4, 8))
        v_ros_cnt = tk.StringVar(value="Entries: 0")
        ttk.Label(rf_top, textvariable=v_ros_cnt, style="Muted.TLabel").pack(side="right")

        tr_ros = ttk.Treeview(t_ros, columns=("date", "id", "name", "dept", "slot", "rmk", "by"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("date", "Date", 100), ("id", "Emp ID", 75), ("name", "Employee Name", 220),
            ("dept", "Department", 140), ("slot", "Time Slot", 90), ("rmk", "Remarks", 180), ("by", "By", 80),
        ):
            tr_ros.heading(c, text=h)
            tr_ros.column(c, width=w, anchor="w" if c in ("name", "dept", "rmk") else "center")
        tr_ros.pack(fill="both", expand=True, pady=(0, 6))

        def _reload_roster() -> None:
            try:
                f_iso = parse_dmy_to_iso(v_rf_from.get().strip())
                t_iso = parse_dmy_to_iso(v_rf_to.get().strip())
            except Exception:
                f_iso, t_iso = None, None
            rows = list_shift_roster(from_date=f_iso, to_date=t_iso)
            q = v_rf_srch.get().strip().lower()
            for iid in tr_ros.get_children():
                tr_ros.delete(iid)
            shown = 0
            for r in rows:
                eid = str(r["emp_id"])
                nm = emp_name_by_id.get(eid, "")
                dp = emp_dept_by_id.get(eid, "")
                sc = str(r["shift_code"])
                if q and q not in eid.lower() and q not in nm.lower() and q not in sc.lower():
                    continue
                tr_ros.insert("", "end", iid=f"{eid}|{r['roster_date']}", values=(
                    fmt_dmy(str(r["roster_date"])), eid, nm, dp, sc, r.get("remarks", ""), r.get("updated_by", ""),
                ))
                shown += 1
            self._apply_tree_grid_stripes(tr_ros)
            v_ros_cnt.set(f"Entries: {shown}")

        ttk.Button(rf_top, text="Load", style="Secondary.TButton", command=_reload_roster).pack(side="left")

        def _dl_tpl(fmt: str) -> None:
            lbl = "DateRange" if fmt == "range" else "MonthlyMatrix"
            p = filedialog.asksaveasfilename(
                parent=dlg,
                title=f"Save Time Slot Template ({lbl})",
                defaultextension=".xlsx",
                initialfile=f"Shift_Roster_Template_{lbl}.xlsx",
                filetypes=[("Excel Files", "*.xlsx")],
            )
            if not p:
                return
            try:
                d_ref = dt_mod.date.fromisoformat(parse_dmy_to_iso(v_rf_from.get().strip()))
            except Exception:
                d_ref = dt_mod.date.today()
            emps_t = [(e[0], e[1], e[2]) for e in emp_list]
            export_shift_roster_template(p, fmt=fmt, year=d_ref.year, month=d_ref.month, employees=emps_t, shift_defs=shift_defs_cache)
            messagebox.showinfo("Template Saved", f"Saved {lbl} template to:\n{p}", parent=dlg)

        def _upload_excel() -> None:
            p = filedialog.askopenfilename(
                parent=dlg,
                title="Upload Shift / Time Slot Roster Excel",
                filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
            )
            if not p:
                return
            valid_eids = {e[0] for e in emp_list}
            valid_codes = {str(s["shift_code"]).upper() for s in shift_defs_cache}
            try:
                parsed = parse_shift_roster_excel(p, valid_emp_ids=valid_eids, valid_shift_codes=valid_codes)
            except Exception as exc:
                messagebox.showerror("Upload Error", str(exc), parent=dlg)
                return
            ents = parsed["entries"]
            errs = parsed["errors"]
            msg_p = (
                f"Detected Format: {'Format A (Date-Range)' if parsed['format_detected'] == 'range' else 'Format B (Monthly Matrix)'}\n"
                f"Valid Entries: {len(ents)}\n"
                f"Skipped Blanks: {parsed['skipped_blanks']}\n"
                f"Errors / Invalid Rows: {len(errs)}"
            )
            if errs:
                msg_p += "\n\nFirst issues:\n" + "\n".join(errs[:8])
            if not ents:
                messagebox.showwarning("Nothing to Import", msg_p, parent=dlg)
                return
            if not messagebox.askyesno("Confirm Roster Import", msg_p + "\n\nImport all valid entries (overwriting matching dates)?", parent=dlg):
                return
            res_u = bulk_upsert_shift_roster(ents, overwrite=True, updated_by=uname)
            self._audit("SHIFT_ROSTER_UPLOAD", "Rules", Path(p).name, f"fmt={parsed['format_detected']}, saved={res_u['saved']}, errs={len(errs)}")
            messagebox.showinfo("Import Complete", f"Imported {res_u['saved']} roster entry(ies).", parent=dlg)
            _reload_roster()

        def _del_selected_ros() -> None:
            sel = tr_ros.selection()
            if not sel:
                return
            for iid in sel:
                eid, rdt = iid.split("|", 1)
                delete_shift_roster_range([eid], rdt, rdt)
            _reload_roster()

        def _clear_range_ros() -> None:
            try:
                f_iso = parse_dmy_to_iso(v_rf_from.get().strip())
                t_iso = parse_dmy_to_iso(v_rf_to.get().strip())
            except Exception:
                messagebox.showerror("Invalid Dates", "Enter valid From / To dates.", parent=dlg)
                return
            if not messagebox.askyesno("Clear Range", f"Delete ALL roster entries from {fmt_dmy(f_iso)} to {fmt_dmy(t_iso)}?", parent=dlg):
                return
            cnt = delete_shift_roster_range(None, f_iso, t_iso)
            self._audit("SHIFT_ROSTER_CLEAR", "Rules", f"{f_iso}..{t_iso}", f"deleted={cnt}")
            _reload_roster()

        ros_bf = ttk.Frame(t_ros, style="Card.TFrame")
        ros_bf.pack(fill="x", pady=(4, 0))
        ttk.Button(ros_bf, text="Template: Date-Range (.xlsx)", style="Secondary.TButton", command=lambda: _dl_tpl("range")).pack(side="left", padx=(0, 6))
        ttk.Button(ros_bf, text="Template: Monthly Matrix (.xlsx)", style="Secondary.TButton", command=lambda: _dl_tpl("matrix")).pack(side="left", padx=(0, 6))
        ttk.Button(ros_bf, text="Upload Roster (.xlsx)...", style="Primary.TButton", command=_upload_excel).pack(side="left", padx=(0, 12))
        ttk.Button(ros_bf, text="Delete Selected", style="Danger.TButton", command=_del_selected_ros).pack(side="right")
        ttk.Button(ros_bf, text="Clear Date Range", style="Secondary.TButton", command=_clear_range_ros).pack(side="right", padx=(0, 6))

        _reload_defs()
        _refresh_emp_list()
        _reload_roster()

    def _open_status_colors_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Conditional Formatting & Status Colors")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        desc_map = {
            "P": "Present",
            "PW": "Worked WO/PH (Full)",
            "HW": "Worked WO/PH (Half)",
            "LM": "Late Mark",
            "EG": "Early Going",
            "HD": "Half Day",
            "A": "Absent",
            "WO": "Weekly Off",
            "PH": "Public Holiday",
            "L": "Leave",
            "WFH": "Work From Home",
            "CIN": "Punch Missing",
            "LWP": "Leave Without Pay",
            "CO": "Comp Off",
            "COHD": "Comp Off Half Day",
        }
        cur_colors = get_status_colors(self.policy)
        vars_map: dict[str, tk.StringVar] = {}
        swatches: dict[str, tk.Label] = {}

        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)

        ttk.Label(
            frm,
            text="Customize colors for Excel cell fills and Conditional Formatting rules:",
            style="Muted.TLabel",
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))

        def pick_color(code: str) -> None:
            initial = "#" + vars_map[code].get().strip().lstrip("#")
            res = colorchooser.askcolor(color=initial, title=f"Pick color for {code}", parent=dlg)
            if res and res[1]:
                hx = res[1].lstrip("#").upper()
                vars_map[code].set(hx)
                swatches[code].configure(bg="#" + hx)

        for idx, code in enumerate(ALL_STATUS_CODES):
            col_block = 0 if idx < 8 else 2
            row_idx = (idx if idx < 8 else idx - 8) + 1
            hx = cur_colors[code]
            v = tk.StringVar(value=hx)
            vars_map[code] = v

            cell_frm = ttk.Frame(frm, style="Card.TFrame")
            cell_frm.grid(row=row_idx, column=col_block, columnspan=2, sticky="ew", padx=(0, 16) if col_block == 0 else (8, 0), pady=3)
            ttk.Label(cell_frm, text=f"{code:<4} ({desc_map.get(code, '')})", style="Card.TLabel", width=24).pack(side="left")
            sw = tk.Label(cell_frm, bg="#" + hx, width=4, relief="solid", borderwidth=1)
            sw.pack(side="left", padx=4)
            swatches[code] = sw
            ent = ttk.Entry(cell_frm, textvariable=v, width=8)
            ent.pack(side="left", padx=4)
            ttk.Button(cell_frm, text="Pick...", style="Secondary.TButton", command=lambda c=code: pick_color(c)).pack(side="left")

        def on_save() -> None:
            new_overrides: dict[str, str] = {}
            for code, v in vars_map.items():
                hx = v.get().strip().lstrip("#").upper()
                if len(hx) != 6 or not all(ch in "0123456789ABCDEF" for ch in hx):
                    messagebox.showwarning("Invalid Hex", f"Color for '{code}' must be a 6-digit hex (e.g. FFC7CE).", parent=dlg)
                    return
                if hx != STATUS_COLORS[code]:
                    new_overrides[code] = hx
            self.policy.status_colors = new_overrides
            save_config(self.policy)
            self._log(f"Saved custom status colors ({len(new_overrides)} override(s)).")
            messagebox.showinfo("Saved", "Status & conditional formatting colors saved.", parent=dlg)
            dlg.destroy()

        def on_reset() -> None:
            for code, hx in STATUS_COLORS.items():
                vars_map[code].set(hx)
                swatches[code].configure(bg="#" + hx)

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=10, column=0, columnspan=4, pady=(14, 0))
        ttk.Button(btns, text="Save Colors", style="Primary.TButton", command=on_save).pack(side="left", padx=6)
        ttk.Button(btns, text="Reset Defaults", style="Secondary.TButton", command=on_reset).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=6)

        dlg.update_idletasks()
        w = dlg.winfo_reqwidth() + 20
        h = dlg.winfo_reqheight() + 12
        dlg.geometry(f"{w}x{h}")
        dlg.minsize(w, h)

    def _add_exclusion(self) -> None:
        nid = norm_id(self.ex_add_var.get())
        if not nid:
            return
        self.policy.exclude_ids[nid] = self.policy.exclude_ids.get(nid, "")
        self.ex_add_var.set("")
        save_config(self.policy)
        self._refresh_settings_lists()
        self._refresh_master_tree()
        self._log(f"Added excluded ID: {nid}")

    def _remove_exclusion(self) -> None:
        checked = self._checked_tree_values(self.ex_tree)
        if not checked:
            messagebox.showwarning("No Selection", "Check one or more excluded IDs to remove.")
            return
        for eid in checked:
            self.policy.exclude_ids.pop(eid, None)
        save_config(self.policy)
        self._refresh_settings_lists()
        self._refresh_master_tree()
        self._log(f"Removed {len(checked)} excluded ID(s).")

    def _add_holiday(self) -> None:
        s = self.ph_add_var.get().strip()
        if not s:
            return
        try:
            dt_mod.datetime.strptime(s, "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning("Invalid Date", "Use YYYY-MM-DD format (e.g. 2026-11-10).")
            return
        if s not in self.policy.public_holidays:
            self.policy.public_holidays.append(s)
            self.policy.public_holidays.sort()
        self.ph_add_var.set("")
        save_config(self.policy)
        self._refresh_settings_lists()
        self._log(f"Added public holiday: {s}")

    def _remove_holiday(self) -> None:
        checked = self._checked_tree_values(self.ph_tree)
        if not checked:
            messagebox.showwarning("No Selection", "Check one or more holidays to remove.")
            return
        for ph in checked:
            if ph in self.policy.public_holidays:
                self.policy.public_holidays.remove(ph)
        save_config(self.policy)
        self._refresh_settings_lists()
        self._log(f"Removed {len(checked)} public holiday(s).")

    def _save_rules(self) -> None:
        a = parse_hm(self.std_in_var.get())
        b = parse_hm(self.grace_upto_var.get())
        if a < 0 or b < a:
            messagebox.showwarning("Invalid Time", "Enter valid HH:MM times (Cut-off >= Std IN).")
            return
        try:
            g = int(self.grace_max_var.get().strip())
            if not (0 <= g <= 31):
                raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid Grace", "Grace count must be 0..31.")
            return
        fd = parse_hm(self.full_day_var.get())
        eg = parse_hm(self.eg_min_var.get())
        hd = parse_hm(self.hd_min_var.get())
        woph = parse_hm(self.woph_full_var.get())
        if fd < 60 or hd < 30 or eg < hd or eg > fd or woph < 60:
            messagebox.showwarning(
                "Invalid Working Hours",
                "Enter valid HH:MM working hours (Half Day <= Early Going <= Full Day, WO/PH >= 01:00).",
            )
            return
        self.policy.std_in = a
        self.policy.grace_upto = b
        self.policy.grace_max = g
        self.policy.full_day_mins = fd
        self.policy.early_going_mins = eg
        self.policy.half_day_mins = hd
        self.policy.wo_ph_full_day_mins = woph
        save_config(self.policy)
        self._audit("UPDATED", "Policy Rules", "Global Policy", f"IN={hm(a)}, Cut-off={hm(b)}, Grace={g}, FD={hm(fd)}")
        self._log(f"Saved policy: IN={hm(a)}, Cut-off={hm(b)}, Grace={g}, FD={hm(fd)}, EG<{hm(eg)}, HD<{hm(hd)}")
        messagebox.showinfo("Saved", "Late-mark & working-hour rules saved.")

    # ------------------------------------------------------------------
    # Tab 4: Leave / WFH & Manual Override
    # ------------------------------------------------------------------
    def _build_leave_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="4. Leave / WFH")

        wrap = self._make_scrollable_card(tab, padding=14)

        today = dt_mod.date.today()
        self.lv_file_var = tk.StringVar()
        self.lv_search_var = tk.StringVar()
        self.lv_status_var = tk.StringVar(value="L")
        self.lv_mo_var = tk.StringVar(value=str(today.month))
        self.lv_yr_var = tk.StringVar(value=str(today.year))
        self.lv_days_var = tk.StringVar()
        self.lv_comment_var = tk.StringVar(value="EFSR Approved Leave")

        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="Attendance File:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.lv_file_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(top, text="Browse...", style="Secondary.TButton", command=self._pick_lv_file).grid(row=0, column=2, padx=(0, 4))
        ttk.Button(top, text="Load Employees", style="Secondary.TButton", command=self._load_lv_employees).grid(row=0, column=3)
        self.lv_from_var = tk.StringVar()
        self.lv_to_var = tk.StringVar()
        self._make_month_range_bar(
            wrap, self.lv_from_var, self.lv_to_var,
            on_apply=lambda: self._apply_quick_month_to_vars(self.lv_from_var, self.lv_to_var, self.lv_mo_var, self.lv_yr_var),
            on_export=lambda: self._export_db_month_range_excel(self.lv_from_var, self.lv_to_var, "Leave_WFH_Range", only_statuses=("L", "WFH", "CO", "COHD", "HD", "A")),
            label="Month Range:",
        ).pack(fill="x", pady=(0, 6))

        mid = ttk.Frame(wrap, style="Card.TFrame")
        mid.pack(fill="both", expand=True)
        mid.columnconfigure(0, weight=1)
        mid.columnconfigure(1, weight=1)
        mid.rowconfigure(1, weight=1)

        srch_frm = ttk.Frame(mid, style="Card.TFrame")
        srch_frm.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        ttk.Label(srch_frm, text="Search Emp:", style="Card.TLabel").pack(side="left")
        ttk.Entry(srch_frm, textvariable=self.lv_search_var).pack(side="left", fill="x", expand=True, padx=6)
        self.lv_search_var.trace_add("write", lambda *_: self._schedule_lv_filter())
        self.lv_sel_lbl = ttk.Label(srch_frm, text="Checked: 0", style="Muted.TLabel")
        self.lv_sel_lbl.pack(side="right", padx=(4, 0))
        def _clear_lv_all() -> None:
            self.lv_search_var.set("")
            self._toggle_all_lv(False)
            self._filter_lv_employees()

        ttk.Button(srch_frm, text="Clear", style="Secondary.TButton", command=_clear_lv_all).pack(side="right", padx=2)
        ttk.Button(srch_frm, text="Select All", style="Secondary.TButton", command=lambda: self._toggle_all_lv(True)).pack(side="right", padx=2)

        lst_frm = ttk.Frame(mid, style="Card.TFrame")
        lst_frm.grid(row=1, column=0, sticky="nsew", padx=(0, 10), pady=6)
        lst_frm.rowconfigure(0, weight=1)
        lst_frm.columnconfigure(0, weight=1)
        self.lv_tree = ttk.Treeview(
            lst_frm, columns=("sel", "id", "name", "dept", "scheme"), show="headings", style="Modern.Treeview", selectmode="browse", height=8,
        )
        self.lv_tree.heading("sel", text=CHECK_OFF)
        self.lv_tree.heading("id", text="ID")
        self.lv_tree.heading("name", text="Name")
        self.lv_tree.heading("dept", text="Department")
        self.lv_tree.heading("scheme", text="Scheme")
        self.lv_tree.column("sel", width=36, minwidth=36, anchor="center", stretch=False)
        self.lv_tree.column("id", width=65, minwidth=50, anchor="w", stretch=False)
        self.lv_tree.column("name", width=155, minwidth=80, anchor="w", stretch=False)
        self.lv_tree.column("dept", width=105, minwidth=85, anchor="w", stretch=False)
        self.lv_tree.column("scheme", width=72, minwidth=65, anchor="center", stretch=False)
        sb = ttk.Scrollbar(lst_frm, orient="vertical", command=self.lv_tree.yview)
        sb_x = ttk.Scrollbar(lst_frm, orient="horizontal", command=self.lv_tree.xview)
        self.lv_tree.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        self.lv_tree.grid(row=0, column=0, sticky="nsew")
        self.lv_tree.bind("<Button-1>", self._on_lv_tree_click)
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        opts = ttk.LabelFrame(mid, text="Apply Status & Sandwich Policy", style="Card.TLabelframe")
        opts.grid(row=0, column=1, rowspan=2, sticky="nsew", pady=6)
        opts.columnconfigure(1, weight=1)

        ttk.Label(opts, text="Status:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=10, pady=8)
        st_cb = ttk.Combobox(opts, textvariable=self.lv_status_var, values=ALL_STATUS_CODES, state="readonly", width=14)
        st_cb.grid(row=0, column=1, sticky="w", padx=8)
        st_cb.bind("<<ComboboxSelected>>", self._on_lv_status_change)

        my_frm = ttk.Frame(opts, style="Card.TFrame")
        my_frm.grid(row=1, column=1, sticky="w", padx=8, pady=6)
        ttk.Label(opts, text="Month / Year:", style="Card.TLabel").grid(row=1, column=0, sticky="w", padx=10, pady=6)
        ttk.Label(my_frm, text="Mo (1-12):", style="Card.TLabel").pack(side="left")
        ttk.Entry(my_frm, textvariable=self.lv_mo_var, width=5).pack(side="left", padx=(4, 10))
        ttk.Label(my_frm, text="Year:", style="Card.TLabel").pack(side="left")
        ttk.Entry(my_frm, textvariable=self.lv_yr_var, width=7).pack(side="left", padx=4)

        ttk.Label(opts, text="Day(s) (e.g. 5,8-10):", style="Card.TLabel").grid(row=2, column=0, sticky="w", padx=10, pady=8)
        ttk.Entry(opts, textvariable=self.lv_days_var).grid(row=2, column=1, sticky="ew", padx=8)

        ttk.Label(opts, text="Comment:", style="Card.TLabel").grid(row=3, column=0, sticky="w", padx=10, pady=8)
        ttk.Entry(opts, textvariable=self.lv_comment_var).grid(row=3, column=1, sticky="ew", padx=8)

        self.lv_apply_btn = ttk.Button(
            opts, text="Apply to Selected Employee(s)", style="Primary.TButton", command=self._run_apply_leave,
        )
        self.lv_apply_btn.grid(row=4, column=0, columnspan=2, pady=(16, 10))

        ttk.Separator(opts, orient="horizontal").grid(row=5, column=0, columnspan=2, sticky="ew", padx=10, pady=8)

        bulk_lv_frm = ttk.Frame(opts, style="Card.TFrame")
        bulk_lv_frm.grid(row=6, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 10))
        ttk.Label(
            bulk_lv_frm,
            text="Bulk Leave / WFH / Override via Excel:",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 6))
        bulk_lv_btns = ttk.Frame(bulk_lv_frm, style="Card.TFrame")
        bulk_lv_btns.pack(fill="x")
        ttk.Button(
            bulk_lv_btns, text="Download Format (.xlsx)", style="Secondary.TButton",
            command=self._download_bulk_leave_template,
        ).pack(side="left", padx=(0, 8))
        self.lv_bulk_btn = ttk.Button(
            bulk_lv_btns, text="Bulk Upload (.xlsx)", style="Primary.TButton",
            command=self._run_bulk_leave_upload,
        )
        self.lv_bulk_btn.pack(side="left")
        ttk.Button(
            bulk_lv_btns, text="Rollback Last Update", style="Secondary.TButton",
            command=lambda: self._rollback_sheet(self.lv_file_var, self._load_lv_employees),
        ).pack(side="left", padx=(8, 0))

    def _on_lv_status_change(self, _evt=None) -> None:
        st = self.lv_status_var.get()
        if st == "L":
            self.lv_comment_var.set("EFSR Approved Leave")
        elif st == "WFH":
            self.lv_comment_var.set("Mail Received with Approval")
        elif st == "CIN":
            self.lv_comment_var.set("In / Out Punch Missing")

    def _pick_lv_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Attendance File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.lv_file_var.set(path)
            self._sync_last_session(finalised=path)

    def _load_lv_employees(self) -> None:
        path = self.lv_file_var.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("Missing File", "Select a valid .xlsx/.xlsm attendance file.")
            return
        try:
            self.sheet_employees = load_sheet_employees_multi(path)
            self.lv_checked_rows.clear()
            self._filter_lv_employees()
            self._log(f"Loaded {len(self.sheet_employees)} employees from {Path(path).name}.")
        except Exception as exc:
            messagebox.showerror("Error", self._friendly_error(exc))

    def _schedule_lv_filter(self) -> None:
        if self._lv_search_after is not None:
            self.after_cancel(self._lv_search_after)
        self._lv_search_after = self.after(120, self._filter_lv_employees)

    def _filter_lv_employees(self) -> None:
        self._lv_search_after = None
        term = self.lv_search_var.get().strip().lower().split()
        for item in self.lv_tree.get_children():
            self.lv_tree.delete(item)
        self.filtered_sheet_employees = []
        mst = merged_master(self.policy)
        for sh_title, row, emp_id, name, dept, comp in self.sheet_employees:
            rec_m = mst.get(norm_id(emp_id))
            scheme = (rec_m[9] if rec_m else "") or ""
            hay = f"{emp_id} {name} {dept} {comp} {scheme} {sh_title}".lower()
            if all(w in hay for w in term):
                self.filtered_sheet_employees.append((sh_title, row, emp_id, name, dept, comp))
                iid = f"{sh_title}::{row}"
                chk = CHECK_ON if iid in self.lv_checked_rows else CHECK_OFF
                self.lv_tree.insert("", "end", iid=iid, values=(chk, emp_id, name, dept, scheme or "-"))
        self._update_lv_sel_label()
        self._autofit_tree_columns(self.lv_tree)

    def _on_lv_tree_click(self, event) -> str | None:
        region = self.lv_tree.identify("region", event.x, event.y)
        if region == "heading" and self.lv_tree.identify_column(event.x) == "#1":
            items = self.lv_tree.get_children()
            all_on = items and all(i in self.lv_checked_rows for i in items)
            self._toggle_all_lv(not all_on)
            return "break"
        iid = self.lv_tree.identify_row(event.y)
        if not iid:
            return None
        vals = list(self.lv_tree.item(iid, "values"))
        if iid in self.lv_checked_rows:
            self.lv_checked_rows.remove(iid)
            vals[0] = CHECK_OFF
        else:
            self.lv_checked_rows.add(iid)
            vals[0] = CHECK_ON
        self.lv_tree.item(iid, values=vals)
        self._update_lv_sel_label()
        return "break"

    def _toggle_all_lv(self, state: bool) -> None:
        for iid in self.lv_tree.get_children():
            vals = list(self.lv_tree.item(iid, "values"))
            if state:
                self.lv_checked_rows.add(iid)
                vals[0] = CHECK_ON
            else:
                self.lv_checked_rows.discard(iid)
                vals[0] = CHECK_OFF
            self.lv_tree.item(iid, values=vals)
        self._update_lv_sel_label()

    def _update_lv_sel_label(self) -> None:
        self.lv_sel_lbl.configure(text=f"Checked: {len(self.lv_checked_rows)}")
        items = self.lv_tree.get_children()
        all_on = bool(items) and all(i in self.lv_checked_rows for i in items)
        self.lv_tree.heading("sel", text=CHECK_ON if all_on else CHECK_OFF)

    def _run_apply_leave(self) -> None:
        path = self.lv_file_var.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("Missing File", "Select a valid attendance file.")
            return
        if not self.lv_checked_rows:
            messagebox.showwarning("No Selection", "Check one or more employees from the list.")
            return
        days_str = self.lv_days_var.get().strip()
        if not days_str:
            messagebox.showwarning("Missing Days", "Enter day(s), e.g. 5 or 5-10,15.")
            return
        try:
            mo = int(self.lv_mo_var.get().strip())
            yr = int(self.lv_yr_var.get().strip())
            if not (1 <= mo <= 12) or yr < 2000:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid Date", "Enter valid Month (1-12) and Year (e.g. 2026).")
            return
        rows: list[tuple[str, int]] = []
        for iid in sorted(self.lv_checked_rows):
            sh_title, r_str = iid.split("::", 1)
            rows.append((sh_title, int(r_str)))
        st = self.lv_status_var.get().strip()
        cmt = self.lv_comment_var.get().strip()

        self.lv_apply_btn.configure(state="disabled")
        self._set_busy(True, f"Applying {st} to {len(rows)} employee(s)...")

        def worker() -> None:
            try:
                res = apply_leave_or_override(
                    path, rows, st, days_str, cmt, self.policy, log_cb=self._log, month=mo, year=yr
                )
                self.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Updated",
                        f"Updated {res['updated_cells']} cell(s) across {res['employees']} employee(s) to {st}.\n"
                        f"Sandwich policy re-evaluated.\nBackup: {res['backup_path']}",
                    ),
                )
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.lv_apply_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()





    def _download_bulk_leave_template(self) -> None:
        try:
            mo = int(self.lv_mo_var.get().strip())
            yr = int(self.lv_yr_var.get().strip())
        except ValueError:
            today = dt_mod.date.today()
            mo, yr = today.month, today.year
        path = filedialog.asksaveasfilename(
            title="Save Bulk Leave / Override Template",
            initialfile="Bulk_Leave_Override_Template.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            download_bulk_leave_template(path, default_mo=mo, default_yr=yr, policy=self.policy)
            self._log(f"Saved bulk leave template: {path}")
            if messagebox.askyesno("Template Saved", f"Template saved to:\n{path}\n\nOpen it now?"):
                self._open_path(path, folder_only=False)
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _run_bulk_leave_upload(self) -> None:
        sheet_path = self.lv_file_var.get().strip()
        if not sheet_path or not os.path.exists(sheet_path):
            messagebox.showwarning("Missing Attendance File", "Please select the Attendance File at the top of Tab 4 first.")
            return
        try:
            mo = int(self.lv_mo_var.get().strip())
            yr = int(self.lv_yr_var.get().strip())
            if not (1 <= mo <= 12) or yr < 2000:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid Date", "Enter valid default Month (1-12) and Year (e.g. 2026).")
            return
        bulk_path = filedialog.askopenfilename(
            title="Select Filled Bulk Leave / Override File (.xlsx)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not bulk_path:
            return
        if not messagebox.askyesno(
            "Confirm Bulk Leave Upload",
            f"Apply bulk Leave / WFH / Overrides from:\n{Path(bulk_path).name}\n\n"
            f"Target Attendance File:\n{sheet_path}\n(Creates _backup automatically)",
        ):
            return

        self.lv_bulk_btn.configure(state="disabled")
        self._set_busy(True, "Processing bulk Leave / Override file...")

        def worker() -> None:
            try:
                res = process_bulk_leave_file(
                    bulk_path, sheet_path, self.policy, mo, yr, log_cb=self._log
                )
                errs = res["errors"]
                msg = (
                    f"Bulk Leave / Override Complete:\n"
                    f"Updated {res['updated_cells']} cell(s) across {res['employees']} employee(s).\n"
                    f"Sandwich policy re-evaluated.\nBackup: {res['backup_path']}"
                )
                if errs:
                    preview = "\n".join(errs[:8])
                    if len(errs) > 8:
                        preview += f"\n... and {len(errs) - 8} more"
                    msg += f"\n\nWarnings / Skipped ({len(errs)}):\n{preview}"
                self.after(0, lambda: messagebox.showinfo("Bulk Leave Upload Result", msg))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.lv_bulk_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()





    # ------------------------------------------------------------------
    # Tab 5: Employee & LEFT Manager
    # ------------------------------------------------------------------
    def _build_left_manager_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="5. Employee Master")

        wrap = ttk.Frame(tab, style="Card.TFrame", padding=14)
        wrap.pack(fill="both", expand=True)

        self.mst_search_var = tk.StringVar()
        self.mst_sheet_var = tk.StringVar()
        self.mst_comp_flt = tk.StringVar(value="ALL")
        self.mst_type_flt = tk.StringVar(value="ALL")
        self.mst_scheme_flt = tk.StringVar(value="ALL")
        self.mst_status_flt = tk.StringVar(value="ALL")
        self._mst_sort_col: str = ""
        self._mst_sort_rev: bool = False

        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 4))
        ttk.Label(top, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=self.mst_search_var, width=24).pack(side="left", padx=6)
        self.mst_search_var.trace_add("write", lambda *_: self._schedule_mst_filter())
        self.mst_sel_lbl = ttk.Label(top, text="Checked: 0", style="Muted.TLabel")
        self.mst_sel_lbl.pack(side="left", padx=(4, 6))

        def _clear_mst_all() -> None:
            self.mst_search_var.set("")
            self.mst_comp_flt.set("ALL")
            self.mst_type_flt.set("ALL")
            self.mst_scheme_flt.set("ALL")
            self.mst_status_flt.set("ALL")
            self._toggle_all_mst(False)
            self._refresh_master_tree()

        ttk.Button(top, text="Clear", style="Secondary.TButton", command=_clear_mst_all).pack(side="left", padx=2)
        ttk.Button(top, text="+ Add New Employee", style="Primary.TButton", command=self._open_add_employee_dialog).pack(side="right")
        ttk.Button(top, text="Edit Selected", style="Secondary.TButton", command=self._open_edit_employee_dialog).pack(side="right", padx=(0, 6))

        flt_row = ttk.Frame(wrap, style="Card.TFrame")
        flt_row.pack(fill="x", pady=(0, 4))
        for flt_lbl, flt_var, flt_vals, w in (
            ("Company:", self.mst_comp_flt, get_company_codes(include_all=True, include_none=True), 8),
            ("Type:", self.mst_type_flt, ["ALL", "ESSL", "EFSR", "ESSL+EFSR"], 10),
            ("Scheme:", self.mst_scheme_flt, ["ALL"] + get_hr_lookup_options("scheme", ACTIVE_SCHEMES), 11),
        ):
            ttk.Label(flt_row, text=flt_lbl, style="Card.TLabel").pack(side="left", padx=(0, 4))
            cb_m = ttk.Combobox(flt_row, textvariable=flt_var, values=flt_vals, state="readonly", width=w)
            cb_m.pack(side="left", padx=(0, 10))
            cb_m.bind("<<ComboboxSelected>>", lambda _e: self._refresh_master_tree())
            if flt_lbl == "Company:":
                self._register_company_cb(cb_m, include_all=True, include_none=True)
            elif flt_lbl == "Scheme:":
                self._mst_scheme_cb = cb_m

        self.mst_from_var = tk.StringVar()
        self.mst_to_var = tk.StringVar()
        self.mst_date_field_var = tk.StringVar(value="DOJ / Exit (Any)")
        self._make_month_range_bar(
            wrap, self.mst_from_var, self.mst_to_var,
            on_apply=self._refresh_master_tree,
            on_export=self._export_master_analysis_range_excel,
            label="Analysis:",
            field_var=self.mst_date_field_var,
            field_options=[
                "DOJ / Exit (Any)", "DOJ", "DOL / Exit Date",
                "Date of Birth (DOB)", "3-Month Review", "6-Month Review", "Confirmation Date",
            ],
        ).pack(fill="x", pady=(0, 6))

        self._mst_st_btns: dict[str, ttk.Button] = {}
        ttk.Label(flt_row, text="Status:", style="Card.TLabel").pack(side="left", padx=(6, 4))
        for st_key, st_lbl in (("ALL", "All"), ("ACTIVE", "Active"), ("LEFT", "LEFT")):
            b_st = ttk.Button(
                flt_row, text=st_lbl,
                style="Primary.TButton" if st_key == "ALL" else "Secondary.TButton",
                command=lambda k=st_key: self._set_mst_status_filter(k),
            )
            b_st.pack(side="left", padx=(0, 4))
            self._mst_st_btns[st_key] = b_st

        bulk_frm = ttk.Frame(wrap, style="Card.TFrame")
        bulk_frm.pack(side="bottom", fill="x", pady=(4, 0))
        ttk.Label(bulk_frm, text="Bulk & HR Master:", style="Muted.TLabel").pack(side="left")
        ttk.Button(
            bulk_frm, text="Bulk Upload (.xlsx)", style="Primary.TButton", command=self._run_bulk_upload,
        ).pack(side="right", padx=(4, 0))
        ttk.Button(
            bulk_frm, text="Download Bulk Template (.xlsx)", style="Secondary.TButton", command=self._download_bulk_template,
        ).pack(side="right")
        ttk.Button(
            bulk_frm, text="Download Master & LEFT (.xlsx)", style="Secondary.TButton", command=self._download_master_and_left,
        ).pack(side="right", padx=(0, 4))
        ttk.Button(
            bulk_frm, text="Export HR Master (.xlsx)", style="Secondary.TButton", command=self._export_hr_master_excel,
        ).pack(side="right", padx=(0, 4))
        ttk.Button(
            bulk_frm, text="Import HR Master (.xlsx)", style="Secondary.TButton", command=self._import_hr_master_excel,
        ).pack(side="right", padx=(0, 4))

        form_frm = ttk.Frame(wrap, style="Card.TFrame")
        form_frm.pack(side="bottom", fill="x", pady=(6, 0))
        ttk.Label(form_frm, text="Onboarding & Forms:", style="Muted.TLabel").pack(side="left")
        ttk.Button(
            form_frm, text="Personal Data Form (.pdf)...", style="Secondary.TButton", command=self._open_personal_data_form_dialog,
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            form_frm, text="Candidate Onboarding Link...", style="Secondary.TButton", command=self._open_candidate_onboarding_dialog,
        ).pack(side="left", padx=(6, 0))

        bot = ttk.Frame(wrap, style="Card.TFrame")
        bot.pack(side="bottom", fill="x", pady=(6, 0))
        bot.columnconfigure(1, weight=1)
        ttk.Label(bot, text="Attendance Sheet (optional):", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(bot, textvariable=self.mst_sheet_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(bot, text="Browse...", style="Secondary.TButton", command=self._pick_mst_sheet).grid(row=0, column=2)
        bot_acts = ttk.Frame(bot, style="Card.TFrame")
        bot_acts.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))
        ttk.Button(bot_acts, text="Mark Selected LEFT", style="Danger.TButton", command=self._run_mark_left).pack(side="left", padx=(0, 6))
        ttk.Button(bot_acts, text="Delete Selected", style="Danger.TButton", command=self._run_delete_master_employees).pack(side="left", padx=(0, 6))
        ttk.Button(bot_acts, text="Undo Custom LEFT", style="Secondary.TButton", command=self._run_undo_left).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts, text="Rollback Sheet", style="Secondary.TButton",
            command=lambda: self._rollback_sheet(self.mst_sheet_var, self._refresh_master_tree),
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts, text="Employee Statement (.xlsx)", style="Secondary.TButton",
            command=self._export_selected_emp_statement,
        ).pack(side="left")

        bot_acts2 = ttk.Frame(bot, style="Card.TFrame")
        bot_acts2.grid(row=2, column=0, columnspan=3, sticky="w", pady=(4, 0))
        ttk.Button(
            bot_acts2, text="Reviews & Confirmations...", style="Primary.TButton",
            command=self._open_hr_reviews_confirmations_dialog,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts2, text="Internship Alerts...", style="Secondary.TButton",
            command=self._open_internship_alerts_dialog,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts2, text="Transfer Employee...", style="Secondary.TButton",
            command=self._open_transfer_employee_dialog,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts2, text="Custom Report (.xlsx)...", style="Secondary.TButton",
            command=self._open_custom_emp_report_dialog,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bot_acts2, text="Manpower by Region / Loc...", style="Primary.TButton",
            command=self._open_region_location_manpower_dialog,
        ).pack(side="left")

        cols = (
            "sel", "id", "name", "dept", "comp", "type", "region", "scheme", "base_loc", "co_app", "email",
            "desig", "mgr", "doj", "loc_hr", "mobile", "aadhar", "pan", "uan", "bank_ac", "ifsc",
            "r3m", "r6m", "conf_dt", "orig_doc", "exit_dt", "status",
        )
        tree_frm = ttk.Frame(wrap, style="Card.TFrame")
        tree_frm.pack(fill="both", expand=True, pady=4)
        self.mst_tree = ttk.Treeview(
            tree_frm, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview", height=6,
        )
        for col, title, w, anc, stc in (
            ("sel", CHECK_OFF, 36, "center", False),
            ("id", "Emp ID", 68, "w", False),
            ("name", "Name", 150, "w", False),
            ("dept", "Department", 105, "w", False),
            ("comp", "Company", 72, "w", False),
            ("type", "Type", 80, "center", False),
            ("region", "Region", 70, "w", False),
            ("scheme", "Scheme", 75, "center", False),
            ("base_loc", "Base Location", 105, "w", False),
            ("co_app", "CO App", 65, "center", False),
            ("email", "E-mail", 140, "w", False),
            ("desig", "Designation", 120, "w", False),
            ("mgr", "Reporting Manager", 130, "w", False),
            ("doj", "DOJ", 88, "center", False),
            ("loc_hr", "Location (HR)", 105, "w", False),
            ("mobile", "Mobile", 100, "center", False),
            ("aadhar", "Aadhar No", 112, "center", False),
            ("pan", "PAN No", 95, "center", False),
            ("uan", "UAN No", 105, "center", False),
            ("bank_ac", "Bank A/C", 125, "w", False),
            ("ifsc", "IFSC", 95, "center", False),
            ("r3m", "3M Review", 95, "center", False),
            ("r6m", "6M Review", 95, "center", False),
            ("conf_dt", "Confirmation", 92, "center", False),
            ("orig_doc", "Original Doc", 125, "w", False),
            ("exit_dt", "Exit Date", 88, "center", False),
            ("status", "Status", 105, "w", False),
        ):
            if col != "sel":
                self.mst_tree.heading(col, text=title, command=lambda c=col: self._sort_mst_by_col(c))
            else:
                self.mst_tree.heading(col, text=title)
            self.mst_tree.column(col, width=w, minwidth=w, anchor=anc, stretch=stc)

        self.mst_tree.tag_configure("odd", background="#F8FAFC")
        self.mst_tree.tag_configure("even", background="#FFFFFF")
        self.mst_tree.tag_configure("left_row", foreground="#B91C1C")

        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)
        sb = ttk.Scrollbar(tree_frm, orient="vertical", command=self.mst_tree.yview)
        sb_x = ttk.Scrollbar(tree_frm, orient="horizontal", command=self.mst_tree.xview)
        self.mst_tree.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        self.mst_tree.grid(row=0, column=0, sticky="nsew")
        self.mst_tree.bind("<Button-1>", self._on_mst_tree_click)
        self.mst_tree.bind("<Double-1>", self._on_mst_double_click)
        self.mst_tree.bind("<Button-3>", lambda e: self._on_emp_tree_right_click(e, self.mst_tree))
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        self._refresh_master_tree()

    def _open_add_employee_dialog(
        self,
        prefill: dict[str, object] | None = None,
        on_saved_cb: object | None = None,
    ) -> None:
        pf = prefill or {}
        dlg = tk.Toplevel(self)
        dlg.title("Review & Add Employee" if prefill else "Add New Employee")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg, width=760, height=620, allow_minmax=True)
        uname = str((self.current_user or {}).get("username", "") or "")

        v_id = tk.StringVar(value=str(pf.get("raw_emp_id") or pf.get("emp_id") or ""))
        v_mis = tk.StringVar(value=str(pf.get("emp_name_aadhar") or pf.get("mis_name") or ""))
        v_dept = tk.StringVar(value=str(pf.get("department") or ""))
        v_essl = tk.StringVar(value=str(pf.get("essl_name") or pf.get("emp_name_aadhar") or ""))
        v_region = tk.StringVar(value=str(pf.get("region") or ""))
        v_scheme = tk.StringVar(value=str(pf.get("scheme_other_status") or ""))
        v_base_loc = tk.StringVar(value=str(pf.get("base_location") or pf.get("location") or ""))
        v_email = tk.StringVar(value=str(pf.get("email_official") or pf.get("email_personal") or pf.get("email") or ""))
        v_comp = tk.StringVar(value=str(pf.get("company") or (get_company_codes() or ["KIAM"])[0]))
        v_type = tk.StringVar(value=str(pf.get("emp_type") or "ESSL"))
        v_stipend = tk.StringVar(value=str(pf.get("stipend_amount") or ""))
        v_co_app = tk.BooleanVar(value=str(pf.get("co_applicable") or "").lower() in ("yes", "true", "1"))
        sheet_path = self.mst_sheet_var.get().strip()
        v_add_sheet = tk.BooleanVar(value=bool(sheet_path))

        outer = ttk.Frame(dlg, style="Card.TFrame", padding=10)
        outer.pack(fill="both", expand=True)
        nb = ttk.Notebook(outer)
        nb.pack(fill="both", expand=True)

        frm = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(frm, text="1. Attendance & Master")
        frm.columnconfigure(1, weight=1)

        fields = [
            ("Emp ID *:", v_id),
            ("MIS Name *:", v_mis),
            ("Department:", v_dept),
            ("ESSL Name (optional):", v_essl),
            ("Region:", v_region),
            ("Base Location:", v_base_loc),
            ("E-mail (optional):", v_email),
        ]
        for idx, (lbl, var) in enumerate(fields):
            ttk.Label(frm, text=lbl, style="Card.TLabel").grid(row=idx, column=0, sticky="w", pady=3)
            if lbl == "Department:":
                self._make_lookup_combo(frm, var, "department", allow_add=True).grid(row=idx, column=1, sticky="ew", padx=8, pady=3)
            elif lbl == "Region:":
                self._make_lookup_combo(frm, var, "region", allow_add=True).grid(row=idx, column=1, sticky="ew", padx=8, pady=3)
            elif lbl == "Base Location:":
                self._make_lookup_combo(frm, var, "base_location", allow_add=True).grid(row=idx, column=1, sticky="ew", padx=8, pady=3)
            else:
                ttk.Entry(frm, textvariable=var).grid(row=idx, column=1, sticky="ew", padx=8, pady=3)

        ttk.Label(frm, text="Scheme:", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=3)
        self._make_lookup_combo(frm, v_scheme, "scheme", extra_defaults=ACTIVE_SCHEMES, allow_add=True).grid(
            row=7, column=1, sticky="ew", padx=8, pady=3
        )
        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=3)
        ttk.Combobox(frm, textvariable=v_comp, values=get_company_codes(include_none=True), state="readonly").grid(
            row=8, column=1, sticky="ew", padx=8, pady=3
        )
        ttk.Label(frm, text="Type:", style="Card.TLabel").grid(row=9, column=0, sticky="w", pady=3)
        cb_type_add = ttk.Combobox(frm, textvariable=v_type, values=["ESSL", "EFSR", "ESSL+EFSR"], state="readonly")
        cb_type_add.grid(row=9, column=1, sticky="ew", padx=8, pady=3)
        lbl_stipend_add = ttk.Label(frm, text="Stipend Amount:", style="Card.TLabel")
        lbl_stipend_add.grid(row=10, column=0, sticky="w", pady=3)
        ent_stipend_add = ttk.Entry(frm, textvariable=v_stipend)
        ent_stipend_add.grid(row=10, column=1, sticky="ew", padx=8, pady=3)
        ttk.Checkbutton(
            frm, text="CO Applicable", variable=v_co_app, style="Card.TCheckbutton",
        ).grid(row=11, column=0, columnspan=2, sticky="w", pady=3)

        chk = ttk.Checkbutton(
            frm,
            text=f"Also add row to sheet: {Path(sheet_path).name}" if sheet_path else "Also add row to sheet (none selected)",
            variable=v_add_sheet,
            style="Card.TCheckbutton",
            state="normal" if sheet_path else "disabled",
        )
        chk.grid(row=12, column=0, columnspan=2, sticky="w", pady=(6, 4))

        hr_vars: dict[str, tk.StringVar] = {}
        _DATE_FLDS = {"doj", "dob", "form_date", "review_3m_date", "review_6m_date", "confirmation_date", "internship_end_date"}
        _STATIC_DD = {
            "gender": ["Male", "Female", "Other"],
            "marital_status": ["Single", "Married", "Widowed", "Divorced"],
            "blood_group": ["A+", "A-", "B+", "B-", "O+", "O-", "AB+", "AB-"],
            "pf_applicable": ["YES", "NO"],
            "esic_applicable": ["YES", "NO"],
            "review_3m_conducted": ["Pending", "Yes", "No"],
            "review_6m_conducted": ["Pending", "Yes", "No"],
        }
        _LOOKUP_DD = {
            "designation": ("designation", True),
            "reporting_manager": ("reporting_manager", True),
            "location": ("location", True),
            "commitment": ("commitment", True),
            "salary_type": ("salary_type", True),
            "emergency_contact_relation": ("relation", True),
            "employee_category": ("employee_category", True),
        }

        def _build_add_hr_grid(parent_tab: ttk.Frame, spec: list[tuple[str, str]]) -> None:
            parent_tab.columnconfigure(1, weight=1)
            parent_tab.columnconfigure(3, weight=1)
            for idx_f, (fld_k, lbl_txt) in enumerate(spec):
                r_i, c_i = divmod(idx_f, 2)
                raw_pf = str(pf.get(fld_k) or "")
                if fld_k in _DATE_FLDS and raw_pf:
                    raw_pf = fmt_dmy(raw_pf) or raw_pf
                sv = tk.StringVar(value=raw_pf)
                hr_vars[fld_k] = sv
                ttk.Label(parent_tab, text=lbl_txt, style="Card.TLabel").grid(row=r_i, column=c_i * 2, sticky="w", pady=3, padx=(4, 4))
                if fld_k in _DATE_FLDS:
                    self._make_date_entry(parent_tab, sv).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                elif fld_k in _LOOKUP_DD:
                    cat, can_add = _LOOKUP_DD[fld_k]
                    self._make_lookup_combo(parent_tab, sv, cat, allow_add=can_add).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                elif fld_k in _STATIC_DD:
                    ttk.Combobox(parent_tab, textvariable=sv, values=_STATIC_DD[fld_k]).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                else:
                    ttk.Entry(parent_tab, textvariable=sv).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))

        t2 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t2, text="2. HR Job & Contact")
        _build_add_hr_grid(t2, [
            ("designation", "Designation:"), ("reporting_manager", "Reporting Manager:"),
            ("location", "Location (HR):"), ("doj", "DOJ (DD-MMM-YYYY):"),
            ("dob", "DOB (DD-MMM-YYYY):"), ("gender", "Gender:"),
            ("marital_status", "Marital Status:"), ("blood_group", "Blood Group:"),
            ("father_husband_name", "Father/Husband:"), ("commitment", "Commitment:"),
            ("salary_type", "Salary Type:"), ("gmc_gpa", "GMC/GPA:"),
            ("mobile_personal", "Mobile (Personal):"), ("mobile_official", "Mobile (Official):"),
            ("email_personal", "E-mail (Personal):"), ("email_official", "E-mail (Official):"),
            ("emergency_contact_name", "Emergency Name:"), ("emergency_contact_relation", "Emergency Relation:"),
            ("emergency_contact_number", "Emergency No.:"), ("physical_disability", "Physical Disability:"),
            ("form_date", "Form Date (DD-MMM-YYYY):"),
        ])
        def _auto_fill_add_mgr(*_a) -> None:
            v_rm = hr_vars.get("reporting_manager")
            if v_rm and not v_rm.get().strip():
                rk = v_region.get().strip().upper()
                if rk:
                    rm_val = list_region_managers().get(rk, "")
                    if rm_val:
                        v_rm.set(rm_val)
        v_region.trace_add("write", _auto_fill_add_mgr)
        _auto_fill_add_mgr()
        r2_extra = 11
        ttk.Label(t2, text="Base Location:", style="Card.TLabel").grid(row=r2_extra, column=0, sticky="w", pady=3, padx=(4, 4))
        self._make_lookup_combo(t2, v_base_loc, "base_location", allow_add=True).grid(row=r2_extra, column=1, sticky="ew", pady=3, padx=(0, 8))
        ttk.Label(t2, text="Region:", style="Card.TLabel").grid(row=r2_extra, column=2, sticky="w", pady=3, padx=(4, 4))
        self._make_lookup_combo(t2, v_region, "region", allow_add=True).grid(row=r2_extra, column=3, sticky="ew", pady=3, padx=(0, 8))

        t3 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t3, text="3. KYC, Bank & Address")
        _build_add_hr_grid(t3, [
            ("aadhar_no", "Aadhar (12 Digits):"), ("pan_no", "PAN (10 Chars):"),
            ("pf_applicable", "PF Applicable:"), ("esic_applicable", "ESIC Applicable:"),
            ("uan_no", "UAN No:"), ("esic_no", "ESIC No:"),
            ("mlwf_lin_no", "MLWF LIN No:"), ("bank_name", "Bank Name:"),
            ("branch", "Branch:"), ("account_no", "Account No.:"),
            ("ifsc_code", "IFSC Code:"), ("new_bank_ac", "New Bank A/C (Mar 26):"),
            ("new_ifsc", "New IFSC (Mar 26):"), ("permanent_address", "Permanent Address:"),
            ("present_address", "Present Address:"), ("comm_address", "Comm. Address:"),
            ("aadhar_address", "Address as per Aadhar:"),
        ])

        t4 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t4, text="4. Reviews, Category & Docs")
        _build_add_hr_grid(t4, [
            ("employee_category", "Employee Category:"), ("internship_end_date", "Internship End Date:"),
            ("review_3m_date", "3 Months Review:"), ("review_3m_conducted", "3M Conducted:"),
            ("review_6m_date", "6 Months Review:"), ("review_6m_conducted", "6M Conducted:"),
            ("confirmation_date", "Confirmation Date:"), ("highest_qualification", "Qualification:"),
            ("educational_docs", "Educational Docs:"), ("original_doc_submitted", "Original Doc / Return:"),
            ("file_allocation", "File Allocation:"), ("old_emp_id", "Old Emp ID:"),
        ])
        self._wire_internship_autocalc(hr_vars)
        self._wire_intern_type_and_stipend(
            v_type, cb_type_add, lbl_stipend_add, ent_stipend_add, v_stipend, v_scheme, hr_vars,
        )
        get_family_str_add, save_family_docs_add = self._build_family_details_tab(nb, str(pf.get("family_details") or ""), emp_id="")
        get_form_details_add = self._build_form_details_tab(nb, pf)

        def on_save() -> None:
            eid = v_id.get().strip()
            mis = v_mis.get().strip()
            if not eid or not mis:
                messagebox.showwarning("Required", "Emp ID and MIS Name are required.", parent=dlg)
                return
            if is_left_id(eid, self.policy):
                if not messagebox.askyesno("LEFT Employee", f"ID {eid} is on the LEFT list. Add anyway?", parent=dlg):
                    return
                self.policy.custom_left_ids.pop(norm_id(eid), None)
            try:
                target_sheet = sheet_path if (v_add_sheet.get() and sheet_path) else None
                res = add_employee_to_sheet(
                    eid, mis, v_dept.get(), v_essl.get(), v_comp.get(), v_type.get(),
                    self.policy, sheet_path=target_sheet, log_cb=self._log,
                    region=v_region.get(),
                    base_location=v_base_loc.get(),
                    co_applicable="Yes" if v_co_app.get() else "No",
                    scheme=v_scheme.get(),
                )
                invalidate_master_cache()
                nid = norm_id(eid)
                em = v_email.get().strip() or hr_vars["email_official"].get().strip() or hr_vars["email_personal"].get().strip()
                if em:
                    self.policy.emp_emails[nid] = em

                hr_rec: dict[str, object] = {
                    "emp_id": nid,
                    "raw_emp_id": eid,
                    "company": (v_comp.get() or "").strip().upper(),
                    "is_left": 0,
                    "emp_name_aadhar": mis,
                    "department": v_dept.get().strip(),
                    "region": v_region.get().strip(),
                    "scheme_other_status": v_scheme.get().strip(),
                }
                for fk, sv in hr_vars.items():
                    val_s = sv.get().strip()
                    if fk in _DATE_FLDS:
                        val_s = parse_dmy_to_iso(val_s)
                    hr_rec[fk] = val_s
                hr_rec["family_details"] = get_family_str_add()
                hr_rec.update(get_form_details_add())
                hr_rec["stipend_amount"] = v_stipend.get().strip() if v_type.get().strip() == "Paid" else ""
                if not hr_rec.get("internship_end_date") and hr_rec.get("doj") and hr_rec.get("employee_category"):
                    hr_rec["internship_end_date"] = calc_internship_end_date(str(hr_rec["doj"]), str(hr_rec["employee_category"]))
                if em and not hr_rec.get("email_official"):
                    hr_rec["email_official"] = em
                doj_s = str(hr_rec.get("doj") or "").strip()
                if doj_s:
                    try:
                        from attendance_engine import _add_months_date
                        doj_dt = dt_mod.date.fromisoformat(doj_s)
                        if not hr_rec.get("review_3m_date"):
                            hr_rec["review_3m_date"] = _add_months_date(doj_dt, 3).isoformat()
                        if not hr_rec.get("review_6m_date"):
                            hr_rec["review_6m_date"] = _add_months_date(doj_dt, 6).isoformat()
                        if not hr_rec.get("confirmation_date"):
                            hr_rec["confirmation_date"] = (_add_months_date(doj_dt, 6) - dt_mod.timedelta(days=1)).isoformat()
                    except ValueError:
                        pass
                upsert_hr_master_details([hr_rec], updated_by=uname)
                save_family_docs_add(nid, uname)
                if callable(on_saved_cb):
                    try:
                        on_saved_cb(nid)
                    except Exception:
                        pass

                save_config(self.policy)
                sync_master_to_db(self.policy)
                self._refresh_master_tree()
                self._refresh_kpi_cards()
                self._audit("ADD_EMPLOYEE", "master_employees", target_record=eid, details=f"Name={mis}, Company={v_comp.get()}")
                msg = f"Saved {res['emp_id']} - {res['name']} to Master & HR Details."
                if res["new_row"]:
                    msg += f"\nAdded at row {res['new_row']} on sheet."
                messagebox.showinfo("Employee Added", msg, parent=dlg)
                dlg.destroy()
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                messagebox.showerror("Error", str(exc), parent=dlg)

        btns = ttk.Frame(outer, style="Card.TFrame")
        btns.pack(fill="x", pady=(8, 0))
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Add Employee", style="Primary.TButton", command=on_save).pack(side="right")

        dlg.update_idletasks()
        sw = max(800, dlg.winfo_screenwidth())
        sh = max(600, dlg.winfo_screenheight())
        w = min(max(760, dlg.winfo_reqwidth() + 20), sw - 60)
        h = min(max(560, dlg.winfo_reqheight() + 12), sh - 80)
        px = max(0, (sw - w) // 2)
        py = max(0, (sh - h) // 2)
        dlg.geometry(f"{w}x{h}+{px}+{py}")
        dlg.minsize(min(w, 680), min(h, 500))

    def _open_edit_employee_dialog(self) -> None:
        if len(self.mst_checked_ids) >= 2:
            self._open_bulk_edit_employees_dialog()
            return
        sel = self.mst_tree.selection()
        if not sel:
            if len(self.mst_checked_ids) == 1:
                only_nid = next(iter(self.mst_checked_ids))
                for iid in self.mst_tree.get_children():
                    if norm_id(self.mst_tree.item(iid, "values")[1]) == only_nid:
                        self.mst_tree.selection_set(iid)
                        sel = (iid,)
                        break
            if not sel:
                messagebox.showwarning("No Selection", "Select an employee row to edit (or check multiple rows to bulk-edit).")
                return
        vals = self.mst_tree.item(sel[0], "values")
        eid = str(vals[1])
        nid = norm_id(eid)
        self._open_full_employee_editor(nid)
        return
        rec = merged_master(self.policy).get(nid)
        if rec:
            cur_mis, cur_dept, cur_essl, cur_raw, cur_type, cur_comp, cur_region, cur_base, cur_co, cur_scheme = rec
        else:
            cur_raw = eid
            cur_mis = str(vals[2])
            cur_dept = "" if str(vals[3]) == "-" else str(vals[3])
            cur_essl = cur_mis
            cur_comp = "" if str(vals[4]) == "-" else str(vals[4])
            cur_type = "ESSL" if len(vals) < 6 or str(vals[5]) == "-" else str(vals[5])
            cur_region = "" if len(vals) < 7 or str(vals[6]) == "-" else str(vals[6])
            cur_scheme = "" if len(vals) < 8 or str(vals[7]) == "-" else str(vals[7])
            cur_base = "" if len(vals) < 9 or str(vals[8]) == "-" else str(vals[8])
            cur_co = "" if len(vals) < 10 or str(vals[9]) == "-" else str(vals[9])

        dlg = tk.Toplevel(self)
        dlg.title(f"Edit Employee - {cur_raw}")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        v_id = tk.StringVar(value=cur_raw)
        v_mis = tk.StringVar(value=cur_mis)
        v_dept = tk.StringVar(value=cur_dept)
        v_essl = tk.StringVar(value=cur_essl)
        v_region = tk.StringVar(value=cur_region)
        v_scheme = tk.StringVar(value=cur_scheme)
        v_base_loc = tk.StringVar(value=cur_base)
        v_email = tk.StringVar(value=get_employee_email(cur_raw, self.policy))
        v_comp = tk.StringVar(value=cur_comp or "KIAM")
        v_type = tk.StringVar(value=cur_type or "ESSL")
        v_co_app = tk.BooleanVar(value=(cur_co.strip().lower() == "yes"))
        sheet_path = self.mst_sheet_var.get().strip()
        v_upd_sheet = tk.BooleanVar(value=bool(sheet_path))

        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="Emp ID:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_id, state="readonly").grid(row=0, column=1, sticky="ew", padx=8, pady=4)

        for idx, (lbl, var) in enumerate(
            [
                ("MIS Name *:", v_mis), ("Department:", v_dept), ("ESSL Name:", v_essl),
                ("Region:", v_region), ("Base Location:", v_base_loc), ("E-mail:", v_email),
            ],
            start=1,
        ):
            ttk.Label(frm, text=lbl, style="Card.TLabel").grid(row=idx, column=0, sticky="w", pady=4)
            ttk.Entry(frm, textvariable=var).grid(row=idx, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="Scheme:", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_scheme, values=[""] + ACTIVE_SCHEMES).grid(
            row=7, column=1, sticky="w", padx=8, pady=4
        )
        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_comp, values=get_company_codes(include_none=True), state="readonly").grid(
            row=8, column=1, sticky="w", padx=8, pady=4
        )
        ttk.Label(frm, text="Type:", style="Card.TLabel").grid(row=9, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_type, values=["ESSL", "EFSR", "ESSL+EFSR"], state="readonly").grid(
            row=9, column=1, sticky="w", padx=8, pady=4
        )
        ttk.Checkbutton(
            frm, text="CO Applicable", variable=v_co_app, style="Card.TCheckbutton",
        ).grid(row=10, column=0, columnspan=2, sticky="w", pady=4)

        chk = ttk.Checkbutton(
            frm,
            text=f"Also update row on sheet: {Path(sheet_path).name}" if sheet_path else "Also update row on sheet (none selected)",
            variable=v_upd_sheet,
            style="Card.TCheckbutton",
            state="normal" if sheet_path else "disabled",
        )
        chk.grid(row=11, column=0, columnspan=2, sticky="w", pady=(8, 6))

        def on_save() -> None:
            mis = v_mis.get().strip()
            if not mis:
                messagebox.showwarning("Required", "MIS Name is required.", parent=dlg)
                return
            try:
                target_sheet = sheet_path if (v_upd_sheet.get() and sheet_path) else None
                res = update_employee_details(
                    cur_raw, mis, v_dept.get(), v_essl.get(), v_comp.get(), v_type.get(),
                    self.policy, sheet_path=target_sheet, log_cb=self._log,
                    region=v_region.get(),
                    base_location=v_base_loc.get(),
                    co_applicable="Yes" if v_co_app.get() else "No",
                    scheme=v_scheme.get(),
                )
                em = v_email.get().strip()
                if em:
                    self.policy.emp_emails[nid] = em
                else:
                    self.policy.emp_emails.pop(nid, None)
                save_config(self.policy)
                self._refresh_master_tree()
                self.stats_lbl.configure(text=self._stats_text())
                msg = f"Updated {res['emp_id']} - {res['name']} in Master."
                if res["updated_rows"]:
                    msg += f"\nUpdated {res['updated_rows']} row(s) on sheet."
                messagebox.showinfo("Employee Updated", msg, parent=dlg)
                dlg.destroy()
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                messagebox.showerror("Error", str(exc), parent=dlg)

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=12, column=0, columnspan=2, pady=(14, 4))
        ttk.Button(btns, text="Save Changes", style="Primary.TButton", command=on_save).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=6)

        dlg.update_idletasks()
        sw = max(800, dlg.winfo_screenwidth())
        sh = max(600, dlg.winfo_screenheight())
        w = min(max(760, dlg.winfo_reqwidth() + 20), sw - 60)
        h = min(max(560, dlg.winfo_reqheight() + 12), sh - 80)
        px = max(0, (sw - w) // 2)
        py = max(0, (sh - h) // 2)
        dlg.geometry(f"{w}x{h}+{px}+{py}")
        dlg.minsize(min(w, 680), min(h, 500))

    def _open_bulk_edit_employees_dialog(self) -> None:
        checked_nids = sorted(self.mst_checked_ids)
        if not checked_nids:
            return
        dlg = tk.Toplevel(self)
        dlg.title(f"Bulk Edit {len(checked_nids)} Checked Employee(s)")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        v_dept = tk.StringVar()
        v_region = tk.StringVar()
        v_scheme = tk.StringVar(value="(Keep Existing)")
        v_base = tk.StringVar()
        v_comp = tk.StringVar(value="(Keep Existing)")
        v_type = tk.StringVar(value="(Keep Existing)")
        v_co = tk.StringVar(value="(Keep Existing)")
        v_email = tk.StringVar()
        sheet_path = self.mst_sheet_var.get().strip()
        v_upd_sheet = tk.BooleanVar(value=bool(sheet_path))

        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(
            frm,
            text=f"Updating {len(checked_nids)} checked employee(s). Leave a field blank / Keep Existing to leave it unchanged.",
            style="Muted.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        ttk.Label(frm, text="Department:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_dept, "department", allow_add=True).grid(row=1, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="Region:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_region, "region").grid(row=2, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="Base Location:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_base, "base_location").grid(row=3, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_comp, values=["(Keep Existing)"] + get_company_codes(include_none=True), state="readonly").grid(
            row=4, column=1, sticky="w", padx=8, pady=4
        )

        ttk.Label(frm, text="Type:", style="Card.TLabel").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_type, values=["(Keep Existing)", "ESSL", "EFSR", "ESSL+EFSR"], state="readonly").grid(
            row=5, column=1, sticky="w", padx=8, pady=4
        )

        ttk.Label(frm, text="Scheme:", style="Card.TLabel").grid(row=6, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_scheme, "scheme", extra_defaults=["(Keep Existing)"] + ACTIVE_SCHEMES, allow_add=True).grid(
            row=6, column=1, sticky="ew", padx=8, pady=4
        )

        ttk.Label(frm, text="CO Applicable:", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_co, values=["(Keep Existing)", "Yes", "No"], state="readonly").grid(
            row=7, column=1, sticky="w", padx=8, pady=4
        )

        ttk.Label(frm, text="E-mail or @domain:", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_email).grid(row=8, column=1, sticky="ew", padx=8, pady=4)
        ttk.Label(
            frm,
            text="Tip: Enter '@company.com' to auto-set first.last@company.com, or a specific email.",
            style="Muted.TLabel",
        ).grid(row=9, column=1, sticky="w", padx=8, pady=(0, 6))

        chk = ttk.Checkbutton(
            frm,
            text=f"Also update rows on sheet: {Path(sheet_path).name}" if sheet_path else "Also update rows on sheet (none selected)",
            variable=v_upd_sheet,
            style="Card.TCheckbutton",
            state="normal" if sheet_path else "disabled",
        )
        chk.grid(row=10, column=0, columnspan=2, sticky="w", pady=(6, 6))

        def on_apply() -> None:
            new_dept = v_dept.get().strip()
            new_reg = v_region.get().strip()
            new_base = v_base.get().strip()
            new_comp = "" if v_comp.get() == "(Keep Existing)" else v_comp.get().strip()
            new_type = "" if v_type.get() == "(Keep Existing)" else v_type.get().strip()
            new_scheme = None if v_scheme.get() == "(Keep Existing)" else v_scheme.get().strip()
            new_co = "" if v_co.get() == "(Keep Existing)" else v_co.get().strip()
            new_email = v_email.get().strip()
            if not any((new_dept, new_reg, new_base, new_comp, new_type, new_co, new_email, new_scheme is not None)):
                messagebox.showwarning("Nothing to Update", "Specify at least one field to update.", parent=dlg)
                return

            mst = merged_master(self.policy)
            target_sheet = sheet_path if (v_upd_sheet.get() and sheet_path) else None
            updated_cnt = 0
            for nid in checked_nids:
                rec = mst.get(nid)
                if not rec:
                    continue
                cur_mis, cur_dept, cur_essl, cur_raw, cur_type, cur_comp, cur_reg, cur_base, cur_co, cur_scheme = rec
                fin_dept = new_dept or cur_dept
                fin_reg = new_reg or cur_reg
                fin_base = new_base or cur_base
                fin_comp = new_comp or cur_comp
                fin_type = new_type or cur_type
                fin_scheme = cur_scheme if new_scheme is None else new_scheme
                fin_co = new_co or cur_co
                if any((new_dept, new_reg, new_base, new_comp, new_type, new_co, new_scheme is not None)):
                    update_employee_details(
                        cur_raw, cur_mis, fin_dept, cur_essl, fin_comp, fin_type,
                        self.policy, sheet_path=target_sheet, log_cb=None,
                        region=fin_reg, base_location=fin_base, co_applicable=fin_co, scheme=fin_scheme,
                    )
                if new_email:
                    if new_email.startswith("@"):
                        parts = [p for p in (cur_mis or cur_essl).lower().split() if p.isalnum()]
                        local = ".".join(parts[:2]) if len(parts) >= 2 else (parts[0] if parts else nid)
                        self.policy.emp_emails[nid] = f"{local}{new_email}"
                    else:
                        self.policy.emp_emails[nid] = new_email
                updated_cnt += 1

            save_config(self.policy)
            self._refresh_master_tree()
            self.stats_lbl.configure(text=self._stats_text())
            self._log(f"Bulk-updated {updated_cnt} checked employee(s).")
            messagebox.showinfo("Bulk Update Complete", f"Updated {updated_cnt} employee(s).", parent=dlg)
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=11, column=0, columnspan=2, pady=(12, 4))
        ttk.Button(btns, text=f"Update {len(checked_nids)} Employee(s)", style="Primary.TButton", command=on_apply).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=6)

        dlg.update_idletasks()
        w = max(540, dlg.winfo_reqwidth() + 20)
        h = dlg.winfo_reqheight() + 14
        dlg.geometry(f"{w}x{h}")
        dlg.minsize(w, h)

    def _pick_mst_sheet(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Attendance Sheet (Optional)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.mst_sheet_var.set(path)
            self._sync_last_session(finalised=path)

    def _schedule_mst_filter(self) -> None:
        if self._mst_search_after is not None:
            self.after_cancel(self._mst_search_after)
        self._mst_search_after = self.after(120, self._refresh_master_tree)

    def _set_mst_status_filter(self, mode: str) -> None:
        self.mst_status_flt.set(mode)
        for k, btn in getattr(self, "_mst_st_btns", {}).items():
            btn.configure(style="Primary.TButton" if k == mode else "Secondary.TButton")
        self._refresh_master_tree()

    def _sort_mst_by_col(self, col: str) -> None:
        if self._mst_sort_col == col:
            self._mst_sort_rev = not self._mst_sort_rev
        else:
            self._mst_sort_col = col
            self._mst_sort_rev = False
        self._refresh_master_tree()

    def _refresh_master_tree(self) -> None:
        self._mst_search_after = None
        for item in self.mst_tree.get_children():
            self.mst_tree.delete(item)
        term = self.mst_search_var.get().strip().lower().split()

        hr_map = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True)}
        db_left_ids = get_db_left_ids()
        is_admin = bool(self.current_user and str(self.current_user.get("role", "")) == "Admin")

        def _is_effectively_left(emp_nid: str) -> bool:
            if emp_nid in self.policy.custom_left_ids:
                return True
            if emp_nid in self.policy.reactivated_ids:
                return False
            if emp_nid in hr_map and not hr_map[emp_nid].get("is_left") and emp_nid not in db_left_ids:
                return False
            return emp_nid in LEFT_DATA

        rows: list[tuple[str, str, str, str, str, str, str, str, str, str, str]] = []
        seen: set[str] = set()
        for nid, rec in merged_master(self.policy).items():
            seen.add(nid)
            name = rec[0] or rec[2]
            essl_nm = rec[2] or ""
            dept, typ, comp, reg, base_loc, co_app, scheme = rec[1], rec[4], rec[5], rec[6], rec[7], rec[8], rec[9]
            if nid in self.policy.custom_left_ids:
                st = "LEFT (Custom)"
            elif _is_effectively_left(nid):
                st = "LEFT (Built-in)"
            elif nid in self.policy.exclude_ids:
                st = "Excluded"
            elif nid in self.policy.custom_master:
                from master_data import MASTER_DATA
                st = "Active (Updated)" if nid in MASTER_DATA else "Active (Custom)"
            else:
                st = "Active"
            rows.append((rec[3], name, dept, comp, typ, reg, scheme, base_loc, co_app, st, essl_nm))

        for nid, name in LEFT_DATA.items():
            if nid not in seen:
                seen.add(nid)
                if _is_effectively_left(nid):
                    rows.append((nid, name, "-", "-", "-", "-", "-", "-", "-", "LEFT (Built-in)", ""))
                else:
                    rows.append((nid, name, "-", "-", "-", "-", "-", "-", "-", "Active (Reactivated)", ""))
        for nid, name in self.policy.custom_left_ids.items():
            if nid not in seen:
                seen.add(nid)
                rows.append((nid, name, "-", "-", "-", "-", "-", "-", "-", "LEFT (Custom)", ""))
        for nid, hr in hr_map.items():
            if nid not in seen:
                seen.add(nid)
                st_hr = "LEFT (HR Master)" if hr.get("is_left") else "Active (HR Master)"
                rows.append((
                    str(hr.get("raw_emp_id") or nid),
                    str(hr.get("emp_name_aadhar") or nid),
                    str(hr.get("department") or ""),
                    str(hr.get("company") or ""),
                    "ESSL",
                    str(hr.get("region") or ""),
                    str(hr.get("scheme_other_status") or ""),
                    str(hr.get("location") or ""),
                    "No",
                    st_hr,
                    "",
                ))

        row_idx = 0
        c_flt = self.mst_comp_flt.get().strip().upper() if hasattr(self, "mst_comp_flt") else "ALL"
        t_flt = self.mst_type_flt.get().strip().upper() if hasattr(self, "mst_type_flt") else "ALL"
        s_flt = self.mst_scheme_flt.get().strip().upper() if hasattr(self, "mst_scheme_flt") else "ALL"
        st_flt = self.mst_status_flt.get().strip().upper() if hasattr(self, "mst_status_flt") else "ALL"
        mst_f_d, mst_t_d = self._parse_date_range(getattr(self, "mst_from_var", None), getattr(self, "mst_to_var", None))
        cnt_all = 0
        cnt_act = 0
        cnt_left = 0
        prepared_rows: list[tuple[tuple, tuple]] = []
        for eid, name, dept, comp, typ, reg, scheme, base_loc, co_app, st, essl_nm in rows:
            if c_flt != "ALL" and (comp.strip().upper() or "NONE") != c_flt:
                continue
            if t_flt != "ALL" and typ.strip().upper() != t_flt:
                continue
            if s_flt != "ALL" and scheme.strip().upper() != s_flt:
                continue
            is_left_row = ("LEFT" in st) or bool(hr_map.get(norm_id(eid), {}).get("is_left"))
            if is_left_row and "LEFT" not in st:
                st = "LEFT (DB)"
            cnt_all += 1
            if is_left_row:
                cnt_left += 1
            else:
                cnt_act += 1
            if st_flt == "ACTIVE" and is_left_row:
                continue
            if st_flt == "LEFT" and not is_left_row:
                continue
            nid_row = norm_id(eid)
            hr = hr_map.get(nid_row, {})
            if mst_f_d or mst_t_d:
                mf = self.mst_date_field_var.get() if hasattr(self, "mst_date_field_var") else "DOJ / Exit (Any)"
                if not self._hr_matches_date_range(hr, mf, mst_f_d, mst_t_d):
                    continue
            em = get_employee_email(eid, self.policy) or str(hr.get("email_official") or hr.get("email_personal") or "")
            desig = str(hr.get("designation") or "")
            mgr = str(hr.get("reporting_manager") or "")
            doj = fmt_dmy(hr.get("doj") or "")
            loc_hr = str(hr.get("location") or "")
            mob = str(hr.get("mobile_personal") or hr.get("mobile_official") or "")
            aad = mask_pii_value(str(hr.get("aadhar_no") or ""), "aadhar", allow_unmasked=is_admin)
            pan = mask_pii_value(str(hr.get("pan_no") or ""), "pan", allow_unmasked=is_admin)
            uan = str(hr.get("uan_no") or "")
            bac = mask_pii_value(str(hr.get("new_bank_ac") or hr.get("account_no") or ""), "account", allow_unmasked=is_admin)
            ifsc = str(hr.get("new_ifsc") or hr.get("ifsc_code") or "")
            r3m = fmt_dmy(hr.get("review_3m_date") or "")
            if hr.get("review_3m_conducted"):
                r3m = f"{r3m} ({hr.get('review_3m_conducted')})" if r3m else str(hr.get("review_3m_conducted"))
            r6m = fmt_dmy(hr.get("review_6m_date") or "")
            if hr.get("review_6m_conducted"):
                r6m = f"{r6m} ({hr.get('review_6m_conducted')})" if r6m else str(hr.get("review_6m_conducted"))
            conf_dt = fmt_dmy(hr.get("confirmation_date") or "")
            orig_doc = str(hr.get("original_doc_submitted") or "")
            exit_dt = fmt_dmy(hr.get("date_of_exit") or "")

            hay = (
                f"{eid} {name} {essl_nm} {dept} {comp} {typ} {reg} {scheme} {base_loc} {co_app} {em} {st} "
                f"{desig} {mgr} {doj} {loc_hr} {mob} {hr.get('aadhar_no', '')} {hr.get('pan_no', '')} {uan} {ifsc}"
            ).lower()
            if all(w in hay for w in term):
                chk = CHECK_ON if nid_row in self.mst_checked_ids else CHECK_OFF
                vals_t = (
                    chk, eid, name, dept, comp, typ, reg, scheme, base_loc, co_app, em,
                    desig, mgr, doj, loc_hr, mob, aad, pan, uan, bac, ifsc,
                    r3m, r6m, conf_dt, orig_doc, exit_dt, st,
                )
                prepared_rows.append((vals_t, ("left_row",) if is_left_row else ()))

        if getattr(self, "_mst_sort_col", ""):
            cols_list = list(self.mst_tree["columns"])
            if self._mst_sort_col in cols_list:
                c_idx = cols_list.index(self._mst_sort_col)
                def _sort_k(item):
                    v = str(item[0][c_idx] or "")
                    if self._mst_sort_col == "id":
                        return (0, int(v)) if v.isdigit() else (1, v.lower())
                    return (0, v.lower())
                prepared_rows.sort(key=_sort_k, reverse=self._mst_sort_rev)

        for vals_t, extra_tags in prepared_rows:
            tags = ("odd" if row_idx % 2 else "even",) + extra_tags
            self.mst_tree.insert("", "end", values=vals_t, tags=tags)
            row_idx += 1

        if hasattr(self, "_mst_st_btns"):
            self._mst_st_btns["ALL"].configure(text=f"All ({cnt_all})")
            self._mst_st_btns["ACTIVE"].configure(text=f"Active ({cnt_act})")
            self._mst_st_btns["LEFT"].configure(text=f"LEFT ({cnt_left})")
        self._update_mst_sel_label()
        self._autofit_tree_columns(self.mst_tree)

    def _on_mst_tree_click(self, event) -> str | None:
        region = self.mst_tree.identify("region", event.x, event.y)
        if region == "heading" and self.mst_tree.identify_column(event.x) == "#1":
            items = self.mst_tree.get_children()
            all_on = items and all(self.mst_tree.item(i, "values")[0] == CHECK_ON for i in items)
            self._toggle_all_mst(not all_on)
            return "break"
        iid = self.mst_tree.identify_row(event.y)
        if not iid:
            return None
        if self.mst_tree.identify_column(event.x) == "#1":
            vals = list(self.mst_tree.item(iid, "values"))
            nid_row = norm_id(vals[1])
            if nid_row in self.mst_checked_ids:
                self.mst_checked_ids.discard(nid_row)
                vals[0] = CHECK_OFF
            else:
                self.mst_checked_ids.add(nid_row)
                vals[0] = CHECK_ON
            self.mst_tree.item(iid, values=vals)
            self.mst_tree.selection_set(iid)
            self._update_mst_sel_label()
            return "break"
        return None

    def _toggle_all_mst(self, state: bool) -> None:
        for iid in self.mst_tree.get_children():
            vals = list(self.mst_tree.item(iid, "values"))
            nid_row = norm_id(vals[1])
            if state:
                self.mst_checked_ids.add(nid_row)
                vals[0] = CHECK_ON
            else:
                self.mst_checked_ids.discard(nid_row)
                vals[0] = CHECK_OFF
            self.mst_tree.item(iid, values=vals)
        self._update_mst_sel_label()

    def _update_mst_sel_label(self) -> None:
        self.mst_sel_lbl.configure(text=f"Checked: {len(self.mst_checked_ids)}")
        items = self.mst_tree.get_children()
        all_on = bool(items) and all(self.mst_tree.item(i, "values")[0] == CHECK_ON for i in items)
        self.mst_tree.heading("sel", text=CHECK_ON if all_on else CHECK_OFF)

    def _get_mst_target_items(self) -> list[tuple[str, str]]:
        items: list[tuple[str, str]] = []
        for iid in self.mst_tree.get_children():
            vals = self.mst_tree.item(iid, "values")
            if vals[0] == CHECK_ON:
                items.append((str(vals[1]), str(vals[2])))
        if not items:
            sel = self.mst_tree.selection()
            for iid in sel:
                vals = self.mst_tree.item(iid, "values")
                items.append((str(vals[1]), str(vals[2])))
        return items

    def _run_mark_left(self) -> None:
        items = self._get_mst_target_items()
        if not items:
            messagebox.showwarning("No Selection", "Check one or more employees to mark LEFT.")
            return
        sheet = self.mst_sheet_var.get().strip() or None
        if not messagebox.askyesno(
            "Confirm LEFT",
            f"Mark {len(items)} employee(s) as LEFT?"
            + (f"\n\nTheir rows will also be deleted from:\n{sheet}" if sheet else ""),
        ):
            return
        try:
            res = mark_employees_left(items, self.policy, sheet_path=sheet, log_cb=self._log)
            save_config(self.policy)
            self._audit("UPDATED", "Employee LEFT", f"{len(items)} emp(s)", ", ".join(f"{e[0]}" for e in items[:10]))
            self.mst_checked_ids.clear()
            self._refresh_master_tree()
            self.stats_lbl.configure(text=self._stats_text())
            messagebox.showinfo(
                "Done",
                f"Marked {res['marked']} employee(s) as LEFT.\nRows removed from sheet: {res['removed_rows']}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _run_undo_left(self) -> None:
        items = self._get_mst_target_items()
        if not items:
            return
        removed = 0
        for eid, _ in items:
            nid = norm_id(eid)
            if nid in self.policy.custom_left_ids:
                del self.policy.custom_left_ids[nid]
                removed += 1
        if removed == 0:
            messagebox.showinfo("Info", "Only 'LEFT (Custom)' entries can be undone from the GUI.")
            return
        save_config(self.policy)
        self.mst_checked_ids.clear()
        self._refresh_master_tree()
        self.stats_lbl.configure(text=self._stats_text())
        self._log(f"Removed {removed} custom LEFT entry(s).")

    def _run_delete_master_employees(self) -> None:
        """Permanently delete checked/selected employee(s) from Employee Master and DB."""
        items = self._get_mst_target_items()
        if not items:
            messagebox.showwarning("No Selection", "Check or select one or more employees to delete.")
            return
        preview = "\n".join(f"  - {eid} ({nm})" for eid, nm in items[:8])
        if len(items) > 8:
            preview += f"\n  ... and {len(items) - 8} more"
        if not messagebox.askyesno(
            "Confirm Permanent Delete",
            f"Permanently delete {len(items)} employee record(s) from Employee Master & Database?\n\n{preview}\n\n"
            "This cannot be undone.",
        ):
            return
        try:
            from master_data import MASTER_DATA
            nids: list[str] = []
            for eid, _nm in items:
                nid = norm_id(eid)
                if not nid:
                    continue
                nids.append(nid)
                self.policy.custom_master.pop(nid, None)
                self.policy.custom_left_ids.pop(nid, None)
                self.policy.emp_emails.pop(nid, None)
                self.policy.reactivated_ids.discard(nid)
                if nid in MASTER_DATA:
                    self.policy.exclude_ids.add(nid)
            invalidate_master_cache()
            del_cnt = delete_master_employees_db(nids)
            save_config(self.policy)
            sync_master_to_db(self.policy)
            self._audit("DELETED", "Employee Master", f"{len(nids)} emp(s)", ", ".join(nids[:10]))
            self.mst_checked_ids.clear()
            self._refresh_master_tree()
            self._refresh_kpi_cards()
            self.stats_lbl.configure(text=self._stats_text())
            messagebox.showinfo("Deleted", f"Deleted {len(nids)} employee(s) from Employee Master & DB ({del_cnt} DB row(s)).")
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Delete Error", self._friendly_error(exc))

    def _download_bulk_template(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save Bulk Employee Template",
            initialfile="Bulk_Employee_Template.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            download_bulk_employee_template(path, policy=self.policy)
            self._log(f"Saved bulk template: {path}")
            if messagebox.askyesno("Template Saved", f"Template saved to:\n{path}\n\nOpen it now?"):
                self._open_path(path, folder_only=False)
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _download_master_and_left(self) -> None:
        st_f = self.mst_status_flt.get().strip().upper() if hasattr(self, "mst_status_flt") else "ALL"
        def_name = "Active_Employees.xlsx" if st_f == "ACTIVE" else ("LEFT_Employees.xlsx" if st_f == "LEFT" else "Master_and_LEFT_Employees.xlsx")
        path = filedialog.asksaveasfilename(
            title="Save Master & LEFT List",
            initialfile=def_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            res = export_master_and_left(path, self.policy, status_filter=st_f)
            self._log(f"Exported Master ({res['master_count']}) & LEFT ({res['left_count']}) [{st_f}] to: {path}")
            if messagebox.askyesno(
                "Export Complete",
                f"Exported {res['master_count']} Active employee(s) and {res['left_count']} LEFT employee(s) "
                f"(filter: {st_f}).\n\nSaved to:\n{path}\n\nOpen it now?",
            ):
                self._open_path(path, folder_only=False)
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _run_bulk_upload(self) -> None:
        bulk_path = filedialog.askopenfilename(
            title="Select Filled Bulk Employee File (.xlsx)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not bulk_path:
            return
        sheet_path = self.mst_sheet_var.get().strip() or None
        bulk_groups = [
            ("MIS / ESSL Name", ["name"]),
            ("Department", ["dept"]),
            ("Company", ["company"]),
            ("Type (ESSL/EFSR)", ["emp_type"]),
            ("Region", ["region"]),
            ("Base Location", ["base_location"]),
            ("CO Applicable", ["co_applicable"]),
            ("Scheme", ["scheme"]),
            ("E-mail", ["email"]),
            ("HR Details (Job, KYC, Bank, Reviews, Family)", ["hr_details"]),
        ]
        choice = self._ask_excel_update_fields_dialog(
            f"Bulk Upload Options — {Path(bulk_path).name}",
            bulk_groups,
        )
        if choice is None:
            return
        only_blanks, sel_fields = choice
        confirm_msg = f"Process bulk ADD / UPDATE / LEFT from:\n{Path(bulk_path).name}"
        if sheet_path:
            confirm_msg += f"\n\nAlso update attendance sheet:\n{sheet_path}"
        else:
            confirm_msg += "\n\n(No attendance sheet selected — updating Master / LEFT only.)"
        if not messagebox.askyesno("Confirm Bulk Upload", confirm_msg):
            return
        self._set_busy(True, "Processing bulk employee file...")

        def worker() -> None:
            try:
                res = process_bulk_employee_file(
                    bulk_path, self.policy, sheet_path=sheet_path, log_cb=self._log,
                    only_fill_blanks=only_blanks, update_fields=sel_fields,
                )
                save_config(self.policy)
                self.after(0, self._refresh_master_tree)
                self.after(0, lambda: self.stats_lbl.configure(text=self._stats_text()))
                errs = res["errors"]
                msg = (
                    f"Bulk Upload Complete:\n"
                    f"  Master Added: {res['added']}  |  Master Updated: {res['updated']}  |  Marked LEFT: {res['left_marked']}\n"
                    f"  Sheet Added: {res['sheet_added']}  |  Sheet Updated: {res['sheet_updated']}  |  Sheet Removed: {res['sheet_removed']}"
                )
                if errs:
                    preview = "\n".join(errs[:8])
                    if len(errs) > 8:
                        preview += f"\n... and {len(errs) - 8} more"
                    msg += f"\n\nWarnings / Skipped ({len(errs)}):\n{preview}"
                self.after(0, lambda: messagebox.showinfo("Bulk Upload Result", msg))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                self._set_busy(False, "Ready")

        threading.Thread(target=worker, daemon=True).start()

    def _open_personal_data_form_dialog(self) -> None:
        """Generate 4-page Employee Personal Data Form (iAm/HR/F-08/26022026) from DB selection or Excel."""
        dlg = tk.Toplevel(self)
        dlg.title("Generate Employee Personal Data Form (PDF)")
        self._setup_modal_dialog(dlg, width=540, height=250)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)

        ttk.Label(
            frm,
            text="Generate 4-page Employee Personal Data Form (iAm/HR/F-08/26022026)",
            style="Card.TLabel", font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            frm,
            text="Choose whether to generate from the selected/checked employee(s) in Employee Master,\n"
                 "or directly from all rows in an Excel file (Bulk Template or HR Master workbook).",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 14))

        def _from_selected() -> None:
            ids = list(self.mst_checked_ids)
            if not ids:
                sel = self.mst_tree.selection()
                if sel:
                    ids = [norm_id(self.mst_tree.item(sel[0], "values")[1])]
            if not ids:
                messagebox.showwarning("No Selection", "Select or check at least one employee in Tab 5 first.", parent=dlg)
                return
            master_map = merged_master(self.policy)
            if len(ids) == 1:
                nid = ids[0]
                rec = dict(get_hr_master_detail(nid) or {})
                m = master_map.get(nid)
                if m:
                    rec.setdefault("emp_name_aadhar", m[0] or m[2])
                    rec.setdefault("department", m[1])
                    rec.setdefault("raw_emp_id", m[3] or nid)
                    rec.setdefault("company", m[5])
                    rec.setdefault("region", m[6])
                    rec.setdefault("base_location", m[7])
                safe_nm = re.sub(r"[^A-Za-z0-9_-]+", "_", str(rec.get("emp_name_aadhar") or nid)).strip("_")
                out_p = filedialog.asksaveasfilename(
                    parent=dlg,
                    title="Save Personal Data Form PDF",
                    initialfile=f"Personal_Data_Form_{rec.get('raw_emp_id') or nid}_{safe_nm}.pdf",
                    defaultextension=".pdf",
                    filetypes=[("PDF Document", "*.pdf")],
                )
                if not out_p:
                    return
                try:
                    generate_personal_data_form_pdf(rec, out_p)
                    dlg.destroy()
                    if messagebox.askyesno("PDF Generated", f"Saved to:\n{out_p}\n\nOpen now?"):
                        self._open_path(out_p, folder_only=False)
                except Exception as exc:
                    messagebox.showerror("Error", str(exc), parent=dlg)
            else:
                out_dir = filedialog.askdirectory(parent=dlg, title="Select Output Folder for PDFs")
                if not out_dir:
                    return
                cnt = 0
                try:
                    for nid in ids:
                        rec = dict(get_hr_master_detail(nid) or {})
                        m = master_map.get(nid)
                        if m:
                            rec.setdefault("emp_name_aadhar", m[0] or m[2])
                            rec.setdefault("department", m[1])
                            rec.setdefault("raw_emp_id", m[3] or nid)
                            rec.setdefault("company", m[5])
                            rec.setdefault("region", m[6])
                            rec.setdefault("base_location", m[7])
                        raw_e = str(rec.get("raw_emp_id") or nid)
                        safe_nm = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{raw_e}_{rec.get('emp_name_aadhar') or ''}").strip("_")
                        generate_personal_data_form_pdf(rec, str(Path(out_dir) / f"Personal_Data_Form_{safe_nm}.pdf"))
                        cnt += 1
                    dlg.destroy()
                    if messagebox.askyesno("PDFs Generated", f"Generated {cnt} Personal Data Form PDF(s) in:\n{out_dir}\n\nOpen folder?"):
                        self._open_path(out_dir, folder_only=True)
                except Exception as exc:
                    messagebox.showerror("Error", str(exc), parent=dlg)

        def _from_excel() -> None:
            xlsx = filedialog.askopenfilename(
                parent=dlg,
                title="Select Excel File (Bulk Template or HR Master)",
                filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
            )
            if not xlsx:
                return
            out_dir = filedialog.askdirectory(parent=dlg, title="Select Output Folder for Generated PDFs")
            if not out_dir:
                return
            try:
                res = generate_personal_data_forms_from_excel(xlsx, out_dir)
                dlg.destroy()
                if messagebox.askyesno(
                    "PDFs Generated",
                    f"Generated {res['count']} Personal Data Form PDF(s) from Excel in:\n{out_dir}\n\nOpen folder?",
                ):
                    self._open_path(out_dir, folder_only=True)
            except Exception as exc:
                messagebox.showerror("Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="From Selected Employee(s)", style="Primary.TButton", command=_from_selected).pack(side="left", padx=(0, 8))
        ttk.Button(bf, text="From Excel File (.xlsx)...", style="Secondary.TButton", command=_from_excel).pack(side="left")
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")

    @staticmethod
    def _build_candidate_html_form(token: str, post_url: str = "", offline_mode: bool = False) -> str:
        """Build responsive HTML5 Employee Personal Data Form matching Add New Employee + PDF fields."""
        import html as _html
        tok_e = _html.escape(token or "")
        act_attr = _html.escape(post_url or f"/onboard?token={tok_e}")
        return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Employee Personal Data Form — Candidate Onboarding</title>
<style>
body{{font-family:Segoe UI,Arial,sans-serif;background:#f1f5f9;margin:0;padding:18px;color:#0f172a}}
.card{{max-width:960px;margin:0 auto;background:#fff;border-radius:10px;padding:24px;box-shadow:0 4px 18px rgba(0,0,0,.08)}}
h1{{margin:0 0 4px;font-size:22px;color:#1e3a8a}}
h2{{margin:22px 0 10px;font-size:15px;color:#1e3a8a;border-bottom:2px solid #e2e8f0;padding-bottom:4px}}
.sub{{color:#64748b;font-size:13px;margin-bottom:14px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px}}
label{{display:block;font-size:12px;font-weight:600;margin-bottom:3px;color:#334155}}
input,select,textarea{{width:100%;box-sizing:border-box;padding:7px 9px;border:1px solid #cbd5e1;border-radius:6px;font-size:13px}}
textarea{{min-height:54px;resize:vertical}}
table{{width:100%;border-collapse:collapse;margin-top:6px;font-size:12px}}
th,td{{border:1px solid #cbd5e1;padding:4px}}
th{{background:#f8fafc;text-align:left}}
.chkgrid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:6px;font-size:13px}}
.chkgrid label{{display:flex;align-items:center;gap:6px;font-weight:400}}
.chkgrid input{{width:auto}}
.btn{{background:#1d4ed8;color:#fff;border:none;padding:11px 24px;border-radius:7px;font-size:15px;font-weight:600;cursor:pointer;margin-top:18px}}
.btn:hover{{background:#1e40af}}
</style>
</head>
<body>
<div class="card">
<h1>Employee Personal Data Form</h1>
<div class="sub">Please fill all details accurately. Your submission will be reviewed by HR before saving to Employee Master.</div>
<form id="onbForm" method="POST" action="{act_attr}">
<input type="hidden" name="token" value="{tok_e}">
<h2>1. Personal & Contact Information</h2>
<div class="grid">
  <div><label>Full Name (As per Aadhar) *</label><input name="emp_name_aadhar" required></div>
  <div><label>Father's / Husband Name (For Nomination)</label><input name="father_husband_name"></div>
  <div><label>Date of Birth</label><input type="date" name="dob"></div>
  <div><label>Joining Date</label><input type="date" name="doj"></div>
  <div><label>Gender</label><select name="gender"><option value="">Select</option><option>Male</option><option>Female</option><option>Other</option></select></div>
  <div><label>Marital Status</label><select name="marital_status"><option value="">Select</option><option>Single</option><option>Married</option><option>Widowed</option><option>Divorced</option></select></div>
  <div><label>Blood Group</label><select name="blood_group"><option value="">Select</option><option>A+</option><option>A-</option><option>B+</option><option>B-</option><option>O+</option><option>O-</option><option>AB+</option><option>AB-</option></select></div>
  <div><label>Physical Disability (if any)</label><input name="physical_disability" placeholder="None"></div>
  <div><label>Mobile (Personal) *</label><input name="mobile_personal" required></div>
  <div><label>E-mail (Personal) *</label><input type="email" name="email_personal" required></div>
  <div><label>Emergency Contact Name</label><input name="emergency_contact_name"></div>
  <div><label>Emergency Relation</label><input name="emergency_contact_relation"></div>
  <div><label>Emergency Contact No.</label><input name="emergency_contact_number"></div>
  <div><label>Highest Qualification</label><input name="highest_qualification"></div>
</div>
<h2>2. Addresses, KYC & Bank Details</h2>
<div class="grid">
  <div><label>Permanent Address</label><textarea name="permanent_address"></textarea></div>
  <div><label>Present Address</label><textarea name="present_address"></textarea></div>
  <div><label>Communication Address</label><textarea name="comm_address"></textarea></div>
  <div><label>Address as per Aadhar</label><textarea name="aadhar_address"></textarea></div>
  <div><label>Aadhar No (12 Digits)</label><input name="aadhar_no" maxlength="14"></div>
  <div><label>PAN No (10 Chars)</label><input name="pan_no" maxlength="10" style="text-transform:uppercase"></div>
  <div><label>UAN No (if any)</label><input name="uan_no"></div>
  <div><label>ESIC No (if any)</label><input name="esic_no"></div>
  <div><label>Bank Name</label><input name="bank_name"></div>
  <div><label>Branch</label><input name="branch"></div>
  <div><label>Bank Account No.</label><input name="account_no"></div>
  <div><label>IFSC Code</label><input name="ifsc_code" style="text-transform:uppercase"></div>
</div>
<h2>3. Educational Information (Up to 5)</h2>
<table><tr><th>Course</th><th>Institute Name</th><th>Place</th><th>Year of Passing</th><th>% / Grade</th></tr>
{"".join(f'<tr><td><input name="edu_c_{i}"></td><td><input name="edu_i_{i}"></td><td><input name="edu_p_{i}"></td><td><input name="edu_y_{i}"></td><td><input name="edu_g_{i}"></td></tr>' for i in range(1, 6))}
</table>
<h2>4. Previous Employment Details (Up to 5)</h2>
<table><tr><th>Company Name</th><th>Designation</th><th>Years of Experience</th><th>Salary Drawn</th></tr>
{"".join(f'<tr><td><input name="prev_c_{i}"></td><td><input name="prev_d_{i}"></td><td><input name="prev_y_{i}"></td><td><input name="prev_s_{i}"></td></tr>' for i in range(1, 6))}
</table>
<h2>5. Training Program Attended (Up to 5)</h2>
<table><tr><th>Training Topic</th><th>Duration</th><th>Certificate No (If any)</th></tr>
{"".join(f'<tr><td><input name="trn_t_{i}"></td><td><input name="trn_d_{i}"></td><td><input name="trn_c_{i}"></td></tr>' for i in range(1, 6))}
</table>
<h2>6. References</h2>
<table><tr><th>Type</th><th>Name</th><th>Designation</th><th>E-Mail</th><th>Contact No</th></tr>
{"".join(f'<tr><td><b>{rt}</b></td><td><input name="ref_n_{i}"></td><td><input name="ref_d_{i}"></td><td><input name="ref_e_{i}"></td><td><input name="ref_c_{i}"></td></tr>' for i, rt in enumerate(("HR Manager", "Reporting Manager", "Colleague 1", "Colleague 2"), 1))}
</table>
<h2>7. Family Details (Up to 7)</h2>
<table><tr><th>#</th><th>Name (As per Aadhar)</th><th>Mobile No</th><th>DOB</th><th>Relationship</th><th>Occupation</th><th>Aadhar No</th><th>PAN No</th></tr>
{"".join(f'<tr><td>{i}</td><td><input name="fam_n_{i}"></td><td><input name="fam_m_{i}"></td><td><input type="date" name="fam_d_{i}"></td><td><input name="fam_r_{i}"></td><td><input name="fam_o_{i}"></td><td><input name="fam_a_{i}"></td><td><input name="fam_p_{i}"></td></tr>' for i in range(1, 8))}
</table>
<h2>8. Documents Checklist</h2>
<div class="chkgrid">
{"".join(f'<label><input type="checkbox" name="chk_doc" value="{d}"> {d}</label>' for d in ("Latest updated CV","Address Proof","Photo identity proof","Birth date certificate","PAN Xerox","Graduation/ Diploma certificate","HSC","SSC","Certificate of any other courses done","Last salary slip from previous employer","Experience & Relieving letter from previous employer","2 color passport size photos"))}
</div>
<button type="submit" class="btn">{"Save & Send to HR" if offline_mode else "Submit Personal Data Form"}</button>
</form>
{"" if not offline_mode else '''<div id="metaBox" style="display:none;margin-top:18px;padding:16px;background:#f0fdf4;border:1px solid #86efac;border-radius:8px">
  <h3 style="margin:0 0 6px;color:#15803d;font-size:16px">Form Ready to Send!</h3>
  <p style="margin:0 0 12px;font-size:13px;color:#334155">Tap <b>Send via WhatsApp</b> or <b>Send via Email</b> below to submit your details to HR.</p>
  <div style="display:flex;flex-wrap:wrap;gap:10px">
    <button type="button" id="btnWa" class="btn" style="margin-top:0;background:#16a34a">Send via WhatsApp</button>
    <button type="button" id="btnMail" class="btn" style="margin-top:0;background:#1d4ed8">Send via Email</button>
    <button type="button" id="btnCopy" class="btn" style="margin-top:0;background:#475569">Copy Response</button>
  </div>
  <div id="copyMsg" style="margin-top:8px;font-size:12px;color:#15803d;font-weight:600"></div>
</div>'''}
</div>
{"" if not offline_mode else '''<script>
var _shareText = "";
var _candName = "Candidate";
function _b64Utf8(str){
  return btoa(unescape(encodeURIComponent(str)));
}
document.getElementById("onbForm").addEventListener("submit", function(e){
  e.preventDefault();
  var fd = new FormData(this);
  var obj = {_format: "AttendanceGen_Candidate_v1", saved_at: new Date().toISOString(), chk_doc: []};
  fd.forEach(function(v, k){
    if(k === "chk_doc"){ obj.chk_doc.push(v); }
    else if(v !== "") { obj[k] = v; }
  });
  _candName = obj.emp_name_aadhar || "Candidate";
  var enc = _b64Utf8(JSON.stringify(obj));
  _shareText = "Candidate Onboarding Submission - " + _candName + "\\n[CANDIDATE_DATA]" + enc + "[/CANDIDATE_DATA]";
  document.getElementById("metaBox").style.display = "block";
  document.getElementById("metaBox").scrollIntoView({behavior: "smooth"});
});
function _copyTextSilently(txt){
  var tmp = document.createElement("textarea");
  tmp.value = txt;
  tmp.style.position = "fixed";
  tmp.style.opacity = "0";
  document.body.appendChild(tmp);
  tmp.select();
  tmp.setSelectionRange(0, 999999);
  try { document.execCommand("copy"); } catch(_e) {}
  document.body.removeChild(tmp);
  if(navigator.clipboard && navigator.clipboard.writeText){
    navigator.clipboard.writeText(txt).catch(function(){});
  }
}
document.getElementById("btnWa").addEventListener("click", function(){
  if(!_shareText) return;
  _copyTextSilently(_shareText);
  if(navigator.share){
    navigator.share({title: "Onboarding Form - " + _candName, text: _shareText}).catch(function(){
      document.getElementById("copyMsg").textContent = "Copied! Tap X (top-left) and Paste directly in HR's WhatsApp chat.";
    });
  } else if(window.location.protocol !== "content:") {
    window.location.href = "whatsapp://send?text=" + encodeURIComponent(_shareText);
  } else {
    document.getElementById("copyMsg").textContent = "Copied! Android viewer blocks direct links — tap X (top-left) and Paste in WhatsApp.";
  }
});
document.getElementById("btnMail").addEventListener("click", function(){
  if(!_shareText) return;
  _copyTextSilently(_shareText);
  if(navigator.share){
    navigator.share({title: "Employee Personal Data Form - " + _candName, text: _shareText}).catch(function(){
      document.getElementById("copyMsg").textContent = "Copied! Tap X (top-left) and Paste into your Email app.";
    });
  } else if(window.location.protocol !== "content:") {
    var subj = encodeURIComponent("Employee Personal Data Form - " + _candName);
    var body = encodeURIComponent(_shareText);
    window.location.href = "mailto:?subject=" + subj + "&body=" + body;
  } else {
    document.getElementById("copyMsg").textContent = "Copied! Android viewer blocks direct links — tap X (top-left) and Paste in Email.";
  }
});
document.getElementById("btnCopy").addEventListener("click", function(){
  if(!_shareText) return;
  _copyTextSilently(_shareText);
  document.getElementById("copyMsg").textContent = "Copied! Paste and send to HR on WhatsApp or Email.";
});
</script>'''}
</body></html>"""

    def _ensure_onboarding_http_server(self) -> tuple[str, int]:
        """Start a lightweight background HTTP server for shareable candidate onboarding links."""
        srv = getattr(self, "_onb_http_server", None)
        if srv is not None:
            return getattr(self, "_onb_host_ip", "127.0.0.1"), int(srv.server_address[1])

        import socket
        from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
        from urllib.parse import parse_qs, urlparse
        import html as _html
        import time as _t_rl

        app_ref = self
        _rl_hits: dict[str, list[float]] = {}
        _MAX_BODY = 1_048_576  # 1 MB cap

        class _Handler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def _send_sec_headers(self) -> None:
                self.send_header("X-Content-Type-Options", "nosniff")
                self.send_header("X-Frame-Options", "DENY")
                self.send_header("Referrer-Policy", "no-referrer")
                self.send_header("Content-Security-Policy", "default-src 'self' 'unsafe-inline'; frame-ancestors 'none'")

            def _check_rate_limit(self) -> bool:
                ip_c = str(self.client_address[0] if self.client_address else "unknown")
                now_t = _t_rl.time()
                hits = [t for t in _rl_hits.get(ip_c, []) if now_t - t < 60.0]
                if len(hits) >= 20:
                    _rl_hits[ip_c] = hits
                    return False
                hits.append(now_t)
                _rl_hits[ip_c] = hits
                return True

            def do_GET(self):
                if not self._check_rate_limit():
                    self.send_response(429)
                    self._send_sec_headers()
                    self.end_headers()
                    self.wfile.write(b"Too many requests")
                    return
                u = urlparse(self.path)
                if u.path != "/onboard":
                    self.send_response(404)
                    self._send_sec_headers()
                    self.end_headers()
                    self.wfile.write(b"Not found")
                    return
                qs = parse_qs(u.query)
                tok = (qs.get("token") or [""])[0].strip()
                html_s = app_ref._build_candidate_html_form(tok)
                body = html_s.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self._send_sec_headers()
                self.end_headers()
                self.wfile.write(body)

            def do_POST(self):
                if not self._check_rate_limit():
                    self.send_response(429)
                    self._send_sec_headers()
                    self.end_headers()
                    return
                u = urlparse(self.path)
                if u.path != "/onboard":
                    self.send_response(404)
                    self._send_sec_headers()
                    self.end_headers()
                    return
                try:
                    ln = int(self.headers.get("Content-Length") or 0)
                except ValueError:
                    self.send_response(400)
                    self._send_sec_headers()
                    self.end_headers()
                    return
                if ln < 0 or ln > _MAX_BODY:
                    self.send_response(413)
                    self._send_sec_headers()
                    self.end_headers()
                    self.wfile.write(b"Payload too large")
                    return
                raw = self.rfile.read(ln).decode("utf-8", errors="replace")
                form = parse_qs(raw, keep_blank_values=True)
                qs = parse_qs(u.query)
                tok = (form.get("token") or qs.get("token") or [""])[0].strip()

                def _fv(k: str) -> str:
                    return (form.get(k) or [""])[0].strip()

                def _pack_rows(prefix_cols: list[str], count: int) -> str:
                    rows = []
                    for i in range(1, count + 1):
                        vals = [_fv(f"{p}{i}") for p in prefix_cols]
                        if any(vals):
                            rows.append(" | ".join(vals))
                    return " ; ".join(rows)

                ref_titles = ("HR Manager", "Reporting Manager", "Colleague 1", "Colleague 2")
                ref_rows = []
                for i, rt in enumerate(ref_titles, 1):
                    vals = [_fv(f"ref_n_{i}"), _fv(f"ref_d_{i}"), _fv(f"ref_e_{i}"), _fv(f"ref_c_{i}")]
                    if any(vals):
                        ref_rows.append(" | ".join([rt] + vals))

                fam_rows = []
                for i in range(1, 8):
                    vals = [_fv(f"fam_n_{i}"), _fv(f"fam_m_{i}"), _fv(f"fam_d_{i}"), _fv(f"fam_r_{i}"), _fv(f"fam_a_{i}"), _fv(f"fam_p_{i}").upper(), _fv(f"fam_o_{i}")]
                    if any(vals):
                        fam_rows.append(" | ".join(vals))

                payload: dict[str, object] = {
                    k: _fv(k) for k in (
                        "emp_name_aadhar", "father_husband_name", "dob", "doj", "gender",
                        "marital_status", "blood_group", "physical_disability",
                        "mobile_personal", "email_personal", "emergency_contact_name",
                        "emergency_contact_relation", "emergency_contact_number",
                        "highest_qualification", "permanent_address", "present_address",
                        "comm_address", "aadhar_address", "aadhar_no", "pan_no",
                        "uan_no", "esic_no", "bank_name", "branch", "account_no", "ifsc_code",
                    )
                }
                payload["pan_no"] = str(payload.get("pan_no") or "").upper()
                payload["ifsc_code"] = str(payload.get("ifsc_code") or "").upper()
                payload["form_date"] = dt_mod.date.today().isoformat()
                payload["education_details"] = _pack_rows(["edu_c_", "edu_i_", "edu_p_", "edu_y_", "edu_g_"], 5)
                payload["previous_employment"] = _pack_rows(["prev_c_", "prev_d_", "prev_y_", "prev_s_"], 5)
                payload["training_details"] = _pack_rows(["trn_t_", "trn_d_", "trn_c_"], 5)
                payload["reference_details"] = " ; ".join(ref_rows)
                payload["family_details"] = " ; ".join(fam_rows)
                payload["submitted_docs_checklist"] = " ; ".join(form.get("chk_doc") or [])

                try:
                    submit_candidate_onboarding(tok, payload)
                    ok_html = (
                        "<html><body style='font-family:Segoe UI,Arial;padding:40px;text-align:center'>"
                        "<h2 style='color:#15803d'>Thank You! Form Submitted Successfully</h2>"
                        "<p>Your details have been sent to HR for review.</p></body></html>"
                    ).encode("utf-8")
                    self.send_response(200)
                except Exception as exc:
                    ok_html = f"<html><body><h3>Error: {_html.escape(str(exc))}</h3></body></html>".encode("utf-8")
                    self.send_response(400)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(ok_html)))
                self._send_sec_headers()
                self.end_headers()
                self.wfile.write(ok_html)

        srv = None
        for port in (8765, 8766, 8767, 0):
            try:
                srv = ThreadingHTTPServer(("127.0.0.1", port), _Handler)
                break
            except OSError:
                continue
        if srv is None:
            raise RuntimeError("Unable to bind local HTTP port for candidate onboarding link.")
        try:
            s_tmp = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s_tmp.connect(("8.8.8.8", 80))
            ip = s_tmp.getsockname()[0]
            s_tmp.close()
        except Exception:
            ip = "127.0.0.1"
        self._onb_http_server = srv
        self._onb_host_ip = ip
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        return ip, int(srv.server_address[1])

    def _ensure_cloudflared_tunnel(self, local_port: int) -> str:
        """Start a free trycloudflare.com HTTPS tunnel so candidates on 5G/home internet can submit directly."""
        cur_url = str(getattr(self, "_onb_public_url", "") or "").strip()
        proc = getattr(self, "_onb_cf_proc", None)
        if cur_url and proc is not None and proc.poll() is None:
            return cur_url

        cf_bin = shutil.which("cloudflared")
        if not cf_bin:
            local_app = Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()) / "AttendanceGen"
            local_app.mkdir(parents=True, exist_ok=True)
            cf_path = local_app / "cloudflared.exe"
            if not cf_path.exists() or cf_path.stat().st_size < 1_000_000:
                dl_url = "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe"
                urllib.request.urlretrieve(dl_url, str(cf_path))
            cf_bin = str(cf_path)

        if os.name == "nt":
            try:
                chk_sig = subprocess.run(
                    [
                        "powershell", "-NoProfile", "-Command",
                        f"$s = Get-AuthenticodeSignature -LiteralPath '{cf_bin.replace(chr(39), chr(39)*2)}'; "
                        "if ($s.Status -eq 'Valid' -and $s.SignerCertificate.Subject -match 'Cloudflare') { 'OK' } else { 'BAD' }",
                    ],
                    capture_output=True, text=True, timeout=15,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                if chk_sig.stdout.strip() != "OK":
                    raise RuntimeError("cloudflared.exe signature verification failed (not validly signed by Cloudflare).")
            except RuntimeError:
                raise
            except Exception:
                pass

        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        proc = subprocess.Popen(
            [cf_bin, "tunnel", "--url", f"http://127.0.0.1:{local_port}", "--protocol", "http2", "--no-autoupdate"],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=creation_flags,
        )
        self._onb_cf_proc = proc
        found_url = ""
        registered = False
        import time as _t_mod
        deadline = _t_mod.time() + 30.0
        while _t_mod.time() < deadline and proc.stdout is not None:
            ln = proc.stdout.readline()
            if not ln:
                if proc.poll() is not None:
                    break
                continue
            if not found_url:
                m = re.search(r"(https://[a-zA-Z0-9.-]+\.trycloudflare\.com)", ln)
                if m:
                    found_url = m.group(1)
            if "Registered tunnel connection" in ln:
                registered = True
                if found_url:
                    break
        if not found_url or not registered:
            try:
                proc.terminate()
            except Exception:
                pass
            raise RuntimeError("Could not register trycloudflare.com tunnel. Check internet/firewall connection.")
        self._onb_public_url = found_url

        def _drain() -> None:
            if proc.stdout is not None:
                for _ in proc.stdout:
                    pass

        threading.Thread(target=_drain, daemon=True).start()
        return found_url

    def _open_candidate_onboarding_dialog(self) -> None:
        """Shareable Candidate Onboarding Link generator & HR Review Queue."""
        try:
            host_ip, port = self._ensure_onboarding_http_server()
        except Exception as exc:
            messagebox.showerror("Server Error", str(exc))
            return

        dlg = tk.Toplevel(self)
        dlg.title("Candidate Onboarding Link & HR Review Queue")
        self._setup_modal_dialog(dlg, width=920, height=560, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        uname = str((self.current_user or {}).get("username", "") or "")

        top = ttk.LabelFrame(frm, text=" Share Link with Candidate ", padding=8)
        top.pack(fill="x", pady=(0, 8))
        top.columnconfigure(1, weight=1)
        v_cand = tk.StringVar()
        v_link = tk.StringVar()
        ttk.Label(top, text="Candidate Name (optional):", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Entry(top, textvariable=v_cand, width=26).grid(row=0, column=1, sticky="w", padx=4)
        ttk.Label(top, text="Shareable Link:", style="Card.TLabel").grid(row=1, column=0, sticky="w", padx=4, pady=(6, 0))
        ttk.Entry(top, textvariable=v_link, state="readonly").grid(row=1, column=1, sticky="ew", padx=4, pady=(6, 0))

        cols = ("id", "token", "name", "email", "mobile", "status", "submitted", "emp_id")
        tr = ttk.Treeview(frm, columns=cols, show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("id", "ID", 42), ("token", "Token", 120), ("name", "Candidate Name", 180),
            ("email", "E-Mail", 180), ("mobile", "Mobile", 110), ("status", "Status", 110),
            ("submitted", "Submitted At", 130), ("emp_id", "Emp ID", 75),
        ):
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="w")
        tr.pack(fill="both", expand=True)

        subs_cache: dict[int, dict[str, object]] = {}

        def _refresh() -> None:
            subs_cache.clear()
            for iid in tr.get_children():
                tr.delete(iid)
            for row in list_candidate_onboarding_submissions():
                sid = int(row["id"])
                subs_cache[sid] = row
                tr.insert("", "end", iid=str(sid), values=(
                    sid, row.get("token", ""), row.get("candidate_name", ""),
                    row.get("email", ""), row.get("mobile", ""), row.get("status", ""),
                    row.get("submitted_at", ""), row.get("emp_id_assigned", ""),
                ))

        def _base_url() -> str:
            pub = str(getattr(self, "_onb_public_url", "") or "").strip()
            return pub if pub else f"http://{host_ip}:{port}"

        def _on_tree_select(_e=None) -> None:
            sel = tr.selection()
            if not sel:
                return
            row = subs_cache.get(int(sel[0]))
            if row and row.get("token"):
                v_link.set(f"{_base_url()}/onboard?token={row['token']}")

        tr.bind("<<TreeviewSelect>>", _on_tree_select)

        def _gen_link() -> None:
            try:
                inv = create_candidate_onboarding_invite(candidate_name=v_cand.get().strip(), created_by=uname)
                pub_base = str(getattr(self, "_onb_public_url", "") or "").strip()
                if not pub_base:
                    try:
                        self._set_busy(True, "Starting Public HTTPS Tunnel (trycloudflare.com)...")
                        pub_base = self._ensure_cloudflared_tunnel(port)
                    except Exception:
                        pub_base = ""
                    finally:
                        self._set_busy(False, "Ready")
                url = f"{pub_base or f'http://{host_ip}:{port}'}/onboard?token={inv['token']}"
                v_link.set(url)
                dlg.clipboard_clear()
                dlg.clipboard_append(url)
                dlg.update()
                _refresh()
                mode_note = (
                    "Public HTTPS link (works on 5G / Home / Anywhere while AttendanceGen is open)."
                    if pub_base else
                    "Local LAN link (cloudflared tunnel unavailable; works on same Wi-Fi only)."
                )
                messagebox.showinfo(
                    "Link Created & Copied",
                    f"Shareable link copied to clipboard:\n\n{url}\n\n{mode_note}",
                    parent=dlg,
                )
            except Exception as exc:
                messagebox.showerror("Generate Link Error", str(exc), parent=dlg)

        def _copy_current_link() -> None:
            url = v_link.get().strip()
            if not url:
                messagebox.showwarning("No Link", "Generate a link or select a row first.", parent=dlg)
                return
            dlg.clipboard_clear()
            dlg.clipboard_append(url)
            dlg.update()
            messagebox.showinfo("Copied", f"Link copied to clipboard:\n\n{url}", parent=dlg)

        def _export_offline_html() -> None:
            try:
                inv = create_candidate_onboarding_invite(candidate_name=v_cand.get().strip(), created_by=uname)
                tok = str(inv["token"])
                safe_c = re.sub(r"[^A-Za-z0-9_-]+", "_", v_cand.get().strip() or "Candidate").strip("_")
                out_h = filedialog.asksaveasfilename(
                    parent=dlg,
                    title="Save Offline Candidate Form (.html)",
                    initialfile=f"Candidate_Onboarding_Form_{safe_c}.html",
                    defaultextension=".html",
                    filetypes=[("HTML File", "*.html")],
                )
                if not out_h:
                    return
                Path(out_h).write_text(self._build_candidate_html_form(tok, offline_mode=True), encoding="utf-8")
                _refresh()
                messagebox.showinfo(
                    "Offline Form Saved",
                    f"Saved to:\n{out_h}\n\nSend this HTML file to the candidate. When they submit it, "
                    f"it downloads a .json file they can send back for you to import via 'Import Candidate File (.json)...'.",
                    parent=dlg,
                )
            except Exception as exc:
                messagebox.showerror("Export Error", str(exc), parent=dlg)

        def _ingest_candidate_json_dict(data: dict[str, object]) -> None:
            tok = str(data.get("token") or "").strip()
            if not tok:
                inv = create_candidate_onboarding_invite(candidate_name=str(data.get("emp_name_aadhar") or ""), created_by=uname)
                tok = str(inv["token"])

            def _fv(k: str) -> str:
                return str(data.get(k) or "").strip()

            def _pack(prefs: list[str], cnt: int) -> str:
                rows = []
                for i in range(1, cnt + 1):
                    vals = [_fv(f"{p}{i}") for p in prefs]
                    if any(vals):
                        rows.append(" | ".join(vals))
                return " ; ".join(rows)

            ref_rows = []
            for i, rt in enumerate(("HR Manager", "Reporting Manager", "Colleague 1", "Colleague 2"), 1):
                vals = [_fv(f"ref_n_{i}"), _fv(f"ref_d_{i}"), _fv(f"ref_e_{i}"), _fv(f"ref_c_{i}")]
                if any(vals):
                    ref_rows.append(" | ".join([rt] + vals))
            fam_rows = []
            for i in range(1, 8):
                vals = [_fv(f"fam_n_{i}"), _fv(f"fam_m_{i}"), _fv(f"fam_d_{i}"), _fv(f"fam_r_{i}"), _fv(f"fam_a_{i}"), _fv(f"fam_p_{i}").upper(), _fv(f"fam_o_{i}")]
                if any(vals):
                    fam_rows.append(" | ".join(vals))

            payload: dict[str, object] = {
                k: _fv(k) for k in (
                    "emp_name_aadhar", "father_husband_name", "dob", "doj", "gender",
                    "marital_status", "blood_group", "physical_disability",
                    "mobile_personal", "email_personal", "emergency_contact_name",
                    "emergency_contact_relation", "emergency_contact_number",
                    "highest_qualification", "permanent_address", "present_address",
                    "comm_address", "aadhar_address", "aadhar_no", "pan_no",
                    "uan_no", "esic_no", "bank_name", "branch", "account_no", "ifsc_code",
                )
            }
            payload["pan_no"] = str(payload.get("pan_no") or "").upper()
            payload["ifsc_code"] = str(payload.get("ifsc_code") or "").upper()
            payload["form_date"] = dt_mod.date.today().isoformat()
            payload["education_details"] = _pack(["edu_c_", "edu_i_", "edu_p_", "edu_y_", "edu_g_"], 5)
            payload["previous_employment"] = _pack(["prev_c_", "prev_d_", "prev_y_", "prev_s_"], 5)
            payload["training_details"] = _pack(["trn_t_", "trn_d_", "trn_c_"], 5)
            payload["reference_details"] = " ; ".join(ref_rows)
            payload["family_details"] = " ; ".join(fam_rows)
            payload["submitted_docs_checklist"] = " ; ".join(data.get("chk_doc") or [])
            submit_candidate_onboarding(tok, payload)
            _refresh()
            messagebox.showinfo("Imported & Synced", "Candidate form saved as 'Pending Review'. Click 'Review & Save to Employee Master...' to approve.", parent=dlg)

        def _import_offline_json() -> None:
            jp = filedialog.askopenfilename(
                parent=dlg,
                title="Select Candidate Filled JSON File",
                filetypes=[("JSON Files", "*.json"), ("All files", "*.*")],
            )
            if not jp:
                return
            try:
                _ingest_candidate_json_dict(json.loads(Path(jp).read_text(encoding="utf-8")))
            except Exception as exc:
                messagebox.showerror("Import Error", str(exc), parent=dlg)

        def _paste_offline_json() -> None:
            pdlg = tk.Toplevel(dlg)
            pdlg.title("Paste Candidate JSON Metadata")
            self._setup_modal_dialog(pdlg, width=600, height=400)
            pf_frm = ttk.Frame(pdlg, style="Card.TFrame", padding=12)
            pf_frm.pack(fill="both", expand=True)
            ttk.Label(pf_frm, text="Paste the JSON metadata sent by the candidate:", style="Card.TLabel").pack(anchor="w", pady=(0, 6))
            txt = scrolledtext.ScrolledText(pf_frm, height=16, font=("Consolas", 9))
            txt.pack(fill="both", expand=True)

            def _do_paste_import() -> None:
                import base64 as _b64
                raw_s = txt.get("1.0", "end").strip()
                if not raw_s:
                    return
                try:
                    m_cd = re.search(r"\[CANDIDATE_DATA\](.*?)\[/CANDIDATE_DATA\]", raw_s, re.DOTALL)
                    if m_cd:
                        b64_s = re.sub(r"\s+", "", m_cd.group(1))
                        raw_s = _b64.b64decode(b64_s).decode("utf-8")
                    data = json.loads(raw_s)
                    pdlg.destroy()
                    _ingest_candidate_json_dict(data)
                except Exception as exc:
                    messagebox.showerror("Invalid Response", str(exc), parent=pdlg)

            pbf = ttk.Frame(pf_frm, style="Card.TFrame")
            pbf.pack(fill="x", pady=(8, 0))
            ttk.Button(pbf, text="Import & Save to Queue", style="Primary.TButton", command=_do_paste_import).pack(side="right")
            ttk.Button(pbf, text="Cancel", style="Secondary.TButton", command=pdlg.destroy).pack(side="right", padx=(0, 6))

        def _review_selected() -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select Row", "Select a candidate submission to review.", parent=dlg)
                return
            sid = int(sel[0])
            row = subs_cache.get(sid)
            if not row:
                return
            try:
                payload = json.loads(str(row.get("payload_json") or "{}"))
            except Exception:
                payload = {}
            if not payload:
                messagebox.showinfo("Not Submitted Yet", "Candidate has not submitted this form yet.", parent=dlg)
                return
            self._open_add_employee_dialog(
                prefill=payload,
                on_saved_cb=lambda assigned_eid: (
                    mark_candidate_onboarding_status(sid, "Approved", emp_id_assigned=assigned_eid, reviewed_by=uname),
                    _refresh(),
                ),
            )

        def _pdf_selected() -> None:
            sel = tr.selection()
            if not sel:
                return
            sid = int(sel[0])
            row = subs_cache.get(sid)
            if not row:
                return
            try:
                payload = json.loads(str(row.get("payload_json") or "{}"))
            except Exception:
                payload = {}
            out_p = filedialog.asksaveasfilename(
                parent=dlg, title="Save Candidate Personal Data Form PDF",
                initialfile=f"Candidate_Form_{sid}.pdf", defaultextension=".pdf",
                filetypes=[("PDF Document", "*.pdf")],
            )
            if not out_p:
                return
            generate_personal_data_form_pdf(payload, out_p)
            if messagebox.askyesno("Saved", f"Saved to:\n{out_p}\n\nOpen now?", parent=dlg):
                self._open_path(out_p, folder_only=False)

        def _del_selected() -> None:
            sel = tr.selection()
            if not sel:
                return
            sid = int(sel[0])
            if messagebox.askyesno("Delete", f"Delete submission #{sid}?", parent=dlg):
                delete_candidate_onboarding_submission(sid)
                _refresh()

        ttk.Button(top, text="Generate & Copy Link", style="Primary.TButton", command=_gen_link).grid(row=0, column=2, padx=6)
        ttk.Button(top, text="Export Offline Form (.html)...", style="Secondary.TButton", command=_export_offline_html).grid(row=0, column=3, padx=4)
        ttk.Button(top, text="Copy Selected Link", style="Secondary.TButton", command=_copy_current_link).grid(row=1, column=2, padx=6, pady=(6, 0))
        ttk.Button(top, text="Open in Browser", style="Secondary.TButton", command=lambda: webbrowser.open(v_link.get()) if v_link.get() else None).grid(row=1, column=3, padx=4, pady=(6, 0))

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Review & Save to Employee Master...", style="Primary.TButton", command=_review_selected).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Import File (.json)...", style="Secondary.TButton", command=_import_offline_json).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Paste Candidate Response...", style="Secondary.TButton", command=_paste_offline_json).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Generate PDF...", style="Secondary.TButton", command=_pdf_selected).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Refresh", style="Secondary.TButton", command=_refresh).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Delete", style="Danger.TButton", command=_del_selected).pack(side="left")
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        _refresh()

    # ------------------------------------------------------------------
    # Tab 6: Send Attendance Alert Emails (Outlook / SMTP)
    # ------------------------------------------------------------------
    def _build_mail_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="6. Send Mail")

        wrap = self._make_scrollable_card(tab, padding=14)

        self.mail_sheet_var = tk.StringVar()
        self.mail_day_from_var = tk.StringVar(value="1")
        self.mail_day_to_var = tk.StringVar(value="31")
        self.mail_month_label = "Current Month"
        self.mail_scan_rows: list[dict[str, object]] = []

        ms = self.policy.mail_settings
        self.mail_mode_var = tk.StringVar(value=str(ms.get("mode", "outlook")))
        self.mail_cc_var = tk.StringVar(value=str(ms.get("cc_emails", "")))
        self.mail_subj_var = tk.StringVar(
            value=str(ms.get("subject_tpl", "Attendance Alert ({month_year}) - {summary}"))
        )
        self.mail_body_tpl = str(
            ms.get(
                "body_tpl",
                "Dear {name} ({emp_id}),\n\n"
                "Please find your attendance alert summary for {month_year}:\n"
                "Summary: {summary}\n\n"
                "Dates:\n{details}\n\n"
                "Please regularize / revert if any correction is required.\n\n"
                "Regards,\nHR / Attendance Team",
            )
        )

        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 6))
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="Attendance File:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.mail_sheet_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(top, text="Browse...", style="Secondary.TButton", command=self._pick_mail_sheet).grid(row=0, column=2, padx=(0, 4))
        ttk.Button(top, text="Scan File", style="Secondary.TButton", command=self._scan_mail_register).grid(row=0, column=3, padx=(0, 4))
        ttk.Button(top, text="Import Register(s) to DB...", style="Secondary.TButton", command=self._import_registers_to_db).grid(row=0, column=4)

        db_row = ttk.Frame(wrap, style="Card.TFrame")
        db_row.pack(fill="x", pady=(0, 6))
        db_row.columnconfigure(1, weight=1)
        avail = list_available_months()
        default_months = ", ".join(f"{m:02d}/{y}" for y, m in avail[:3])
        self.mail_months_var = tk.StringVar(value=default_months)
        self.mail_attach_proof_var = tk.BooleanVar(value=bool(ms.get("attach_proof", True)))
        ttk.Label(db_row, text="DB Months (MM/YYYY):", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(db_row, textvariable=self.mail_months_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(db_row, text="Pick Months...", style="Secondary.TButton", command=self._pick_db_months_dialog).grid(row=0, column=2, padx=(0, 4))
        ttk.Button(db_row, text="Scan DB Proofs", style="Primary.TButton", command=self._scan_mail_db).grid(row=0, column=3, padx=(0, 8))
        ttk.Checkbutton(
            db_row, text="Attach Excel Proof (.xlsx)", variable=self.mail_attach_proof_var, style="Card.TCheckbutton"
        ).grid(row=0, column=4, sticky="w")

        flt = ttk.Frame(wrap, style="Card.TFrame")
        flt.pack(fill="x", pady=(0, 4))
        ttk.Label(flt, text="Statuses:", style="Card.TLabel").pack(side="left")
        self.mail_status_vars: dict[str, tk.BooleanVar] = {}
        for code in ("LM", "EG", "A", "HD", "CIN", "LWP"):
            v = tk.BooleanVar(value=(code in ("LM", "EG")))
            self.mail_status_vars[code] = v
            ttk.Checkbutton(flt, text=code, variable=v, style="Card.TCheckbutton").pack(side="left", padx=4)
        ttk.Label(flt, text="Extra:", style="Card.TLabel").pack(side="left", padx=(8, 2))
        self.mail_extra_status_var = tk.StringVar()
        ttk.Entry(flt, textvariable=self.mail_extra_status_var, width=10).pack(side="left", padx=(0, 8))

        flt2 = ttk.Frame(wrap, style="Card.TFrame")
        flt2.pack(fill="x", pady=(0, 6))
        ttk.Label(flt2, text="Days:", style="Card.TLabel").pack(side="left")
        ttk.Entry(flt2, textvariable=self.mail_day_from_var, width=4).pack(side="left", padx=2)
        ttk.Label(flt2, text="to", style="Card.TLabel").pack(side="left")
        ttk.Entry(flt2, textvariable=self.mail_day_to_var, width=4).pack(side="left", padx=2)
        ttk.Label(flt2, text="Reporting Mgr:", style="Card.TLabel").pack(side="left", padx=(8, 4))
        self.mail_mgr_flt = tk.StringVar(value="ALL")
        self.mail_mgr_cb = ttk.Combobox(flt2, textvariable=self.mail_mgr_flt, values=["ALL"], width=18)
        self.mail_mgr_cb.pack(side="left", padx=(0, 6))
        self.mail_mgr_cb.bind("<<ComboboxSelected>>", lambda _e: self._populate_mail_tree())
        self._bind_combobox_partial_search(self.mail_mgr_cb, ["ALL"])
        ttk.Label(flt2, text="Search:", style="Card.TLabel").pack(side="left", padx=(4, 4))
        self.mail_search_var = tk.StringVar()
        ttk.Entry(flt2, textvariable=self.mail_search_var, width=20).pack(side="left", padx=(0, 6))
        self.mail_search_var.trace_add("write", lambda *_: self._schedule_mail_filter())
        ttk.Button(flt2, text="Edit Selected E-mail", style="Secondary.TButton", command=self._edit_mail_recipient_email).pack(side="right")
        ttk.Button(flt2, text="Sent History...", style="Secondary.TButton", command=self._open_email_history_dialog).pack(side="right", padx=(0, 6))

        body_frm = ttk.Frame(wrap, style="Card.TFrame")
        body_frm.pack(side="bottom", fill="x", pady=(6, 0))
        body_hdr = ttk.Frame(body_frm, style="Card.TFrame")
        body_hdr.pack(fill="x")
        ttk.Label(
            body_hdr,
            text="Mail Body Draft (placeholders: {name}, {emp_id}, {dept}, {month_year}, {summary}, {details}):",
            style="Muted.TLabel",
        ).pack(side="left")
        self.mail_body_box = scrolledtext.ScrolledText(body_frm, height=4, font=("Segoe UI", 9), bg="#FAFBFD")
        self.mail_body_box.pack(fill="x", pady=(2, 0))
        self.mail_body_box.insert("1.0", self.mail_body_tpl)

        bot2 = ttk.Frame(wrap, style="Card.TFrame")
        bot2.pack(side="bottom", fill="x", pady=(6, 0))
        bot2.columnconfigure(1, weight=1)
        ttk.Label(bot2, text="Subject:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(bot2, textvariable=self.mail_subj_var).grid(row=0, column=1, sticky="ew", padx=8)
        self.mail_send_btn = ttk.Button(bot2, text="Send Selected Emails", style="Primary.TButton", command=self._send_selected_emails)
        self.mail_send_btn.grid(row=0, column=2)

        bot = ttk.Frame(wrap, style="Card.TFrame")
        bot.pack(side="bottom", fill="x", pady=(6, 0))
        bot.columnconfigure(3, weight=1)
        ttk.Label(bot, text="Send Via:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(bot, text="Outlook", variable=self.mail_mode_var, value="outlook").grid(row=0, column=1, sticky="w", padx=4)
        ttk.Radiobutton(bot, text="SMTP", variable=self.mail_mode_var, value="smtp").grid(row=0, column=2, sticky="w", padx=4)
        self.mail_group_mgr_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(bot, text="Group by Reporting Mgr", variable=self.mail_group_mgr_var, style="Card.TCheckbutton").grid(row=0, column=3, sticky="w", padx=(8, 4))
        ttk.Label(bot, text="CC:", style="Card.TLabel").grid(row=0, column=4, sticky="e", padx=(8, 4))
        ttk.Entry(bot, textvariable=self.mail_cc_var, width=26).grid(row=0, column=5, sticky="ew", padx=(0, 6))
        ttk.Button(bot, text="SMTP Settings...", style="Secondary.TButton", command=self._open_smtp_settings_dialog).grid(row=0, column=6, padx=2)
        ttk.Button(bot, text="Template / Preview...", style="Secondary.TButton", command=self._open_mail_template_dialog).grid(row=0, column=7, padx=2)
        bot.columnconfigure(5, weight=1)

        cols = ("sel", "id", "name", "dept", "mgr", "scheme", "email", "issues")
        tree_frm = ttk.Frame(wrap, style="Card.TFrame")
        tree_frm.pack(fill="both", expand=True, pady=4)
        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)
        self.mail_tree = ttk.Treeview(
            tree_frm, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview", height=5,
        )
        for col, title, w, anc in (
            ("sel", CHECK_OFF, 36, "center"),
            ("id", "Emp ID", 72, "w"),
            ("name", "Name", 160, "w"),
            ("dept", "Department", 110, "w"),
            ("mgr", "Reporting Manager", 130, "w"),
            ("scheme", "Scheme", 70, "center"),
            ("email", "E-mail", 180, "w"),
            ("issues", "Matched Issues", 200, "w"),
        ):
            self.mail_tree.heading(col, text=title)
            self.mail_tree.column(col, width=w, minwidth=w, anchor=anc, stretch=False)

        sb = ttk.Scrollbar(tree_frm, orient="vertical", command=self.mail_tree.yview)
        sb_x = ttk.Scrollbar(tree_frm, orient="horizontal", command=self.mail_tree.xview)
        self.mail_tree.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        self.mail_tree.grid(row=0, column=0, sticky="nsew")
        self.mail_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.mail_tree))
        self.mail_tree.bind("<Double-1>", lambda _e: self._edit_mail_recipient_email())
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

    def _pick_mail_sheet(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Attendance Register (.xlsx / .xlsm)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.mail_sheet_var.set(path)
            self._sync_last_session(finalised=path)

    def _import_registers_to_db(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Select Attendance Register(s) to Import into DB",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not paths:
            return
        total_rec = 0
        imported_months: list[str] = []
        for p in paths:
            try:
                res = import_register_to_db(p, log_cb=self._log)
                total_rec += int(res["records"])
                imported_months.append(f"{int(res['month']):02d}/{res['year']}")
            except Exception as exc:
                self._log(f"ERROR importing {Path(p).name}: {exc}")
                messagebox.showerror("Import Error", f"{Path(p).name}:\n{exc}")
        avail = list_available_months()
        if avail and not self.mail_months_var.get().strip():
            self.mail_months_var.set(", ".join(f"{m:02d}/{y}" for y, m in avail[:3]))
        if imported_months:
            messagebox.showinfo(
                "DB Import Complete",
                f"Imported {total_rec} record(s) for: {', '.join(imported_months)}",
            )

    def _pick_db_months_dialog(self) -> None:
        avail = list_available_months()
        if not avail:
            messagebox.showinfo("No DB Data", "No months stored in the attendance DB yet.\nGenerate/Update an attendance file or click 'Import Register(s) to DB...'.")
            return
        cur_set: set[tuple[int, int]] = set()
        try:
            cur_set = set(parse_months_input(self.mail_months_var.get()))
        except ValueError:
            cur_set = set()

        dlg = tk.Toplevel(self)
        dlg.title("Select Months from Attendance DB")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Select months to include in email proofs:", style="Card.TLabel").pack(anchor="w", pady=(0, 8))
        vars_list: list[tuple[tuple[int, int], tk.BooleanVar]] = []
        for yr, mo in avail:
            lbl = f"{dt_mod.date(yr, mo, 1):%B %Y} ({mo:02d}/{yr})"
            v = tk.BooleanVar(value=((yr, mo) in cur_set))
            vars_list.append(((yr, mo), v))
            ttk.Checkbutton(frm, text=lbl, variable=v, style="Card.TCheckbutton").pack(anchor="w", pady=2)

        def on_ok() -> None:
            chosen = [ym for ym, v in vars_list if v.get()]
            self.mail_months_var.set(", ".join(f"{m:02d}/{y}" for y, m in chosen))
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(pady=(10, 0))
        ttk.Button(btns, text="Apply", style="Primary.TButton", command=on_ok).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _scan_mail_db(self) -> None:
        try:
            months = parse_months_input(self.mail_months_var.get())
        except ValueError as exc:
            messagebox.showwarning("Invalid Months", str(exc))
            return
        if not months:
            messagebox.showwarning("No Months", "Enter months (e.g. 10/2026, 11/2026) or click 'Pick Months...'.")
            return
        wanted = [code for code, var in self.mail_status_vars.items() if var.get()]
        extra = [x.strip().upper() for x in self.mail_extra_status_var.get().split(",") if x.strip()]
        wanted.extend(extra)
        if not wanted:
            messagebox.showwarning("No Statuses", "Select at least one status (e.g. LM, EG, A).")
            return
        try:
            d_from = int(self.mail_day_from_var.get().strip() or "1")
            d_to = int(self.mail_day_to_var.get().strip() or "31")
        except ValueError:
            messagebox.showwarning("Invalid Days", "Enter valid numeric day range (1..31).")
            return
        try:
            res = query_db_for_emails(months, self.policy, wanted, day_from=d_from, day_to=d_to)
            self.mail_month_label = str(res["month_label"])
            self.mail_scan_rows = list(res["rows"])
            self._populate_mail_tree()
            self._log(f"DB Scan: {len(self.mail_scan_rows)} employee(s) with {', '.join(wanted)} for {self.mail_month_label}.")
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("DB Scan Error", str(exc))

    def _schedule_mail_filter(self) -> None:
        if self._mail_search_after is not None:
            self.after_cancel(self._mail_search_after)
        self._mail_search_after = self.after(120, self._populate_mail_tree)

    def _populate_mail_tree(self) -> None:
        self._mail_search_after = None
        checked_ids: set[str] = set()
        for item in self.mail_tree.get_children():
            vals = self.mail_tree.item(item, "values")
            if vals and vals[0] == CHECK_ON:
                checked_ids.add(str(vals[1]))
            self.mail_tree.delete(item)
        self.mail_tree.heading("sel", text=CHECK_OFF)
        term = self.mail_search_var.get().strip().lower().split()
        mgr_flt = self.mail_mgr_flt.get().strip() if hasattr(self, "mail_mgr_flt") else "ALL"
        mst = merged_master(self.policy)
        hr_map = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True)}
        reg_mgrs_mail = list_region_managers()
        mgr_names: set[str] = set()
        for row in self.mail_scan_rows:
            nid_r = norm_id(row.get("emp_id", ""))
            rec_m = mst.get(nid_r)
            raw_nm = str(row.get("name") or "").strip()
            if rec_m and (not raw_nm or "/" in raw_nm):
                row["name"] = rec_m[0] or rec_m[2] or raw_nm
            scheme = (rec_m[9] if rec_m else "") or ""
            reg_m = str((rec_m[6] if rec_m else "") or (hr_map.get(nid_r) or {}).get("region") or "").strip().upper()
            mgr = str((hr_map.get(nid_r) or {}).get("reporting_manager") or "").strip() or reg_mgrs_mail.get(reg_m, "")
            row["reporting_manager"] = mgr
            if mgr:
                mgr_names.add(mgr)
            if mgr_flt and mgr_flt != "ALL" and mgr != mgr_flt:
                continue
            hay = f"{row.get('emp_id', '')} {row.get('name', '')} {row.get('dept', '')} {mgr} {row.get('company', '')} {scheme} {row.get('email', '')}".lower()
            if all(w in hay for w in term):
                chk = CHECK_ON if str(row["emp_id"]) in checked_ids else CHECK_OFF
                self.mail_tree.insert(
                    "", "end",
                    values=(chk, row["emp_id"], row["name"], row["dept"], mgr or "-", scheme or "-", row["email"], row["summary"]),
                )
        if hasattr(self, "mail_mgr_cb"):
            mgr_vals = ["ALL", *sorted(mgr_names, key=str.lower)]
            self._bind_combobox_partial_search(self.mail_mgr_cb, mgr_vals)
        self._autofit_tree_columns(self.mail_tree, max_col_width=420)

    def _scan_mail_register(self) -> None:
        path = self.mail_sheet_var.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("Missing File", "Please select an Attendance Register file first.")
            return
        wanted = [code for code, var in self.mail_status_vars.items() if var.get()]
        extra = [x.strip().upper() for x in self.mail_extra_status_var.get().split(",") if x.strip()]
        wanted.extend(extra)
        if not wanted:
            messagebox.showwarning("No Statuses", "Select at least one status (e.g. LM, EG, A).")
            return
        try:
            d_from = int(self.mail_day_from_var.get().strip() or "1")
            d_to = int(self.mail_day_to_var.get().strip() or "31")
        except ValueError:
            messagebox.showwarning("Invalid Days", "Enter valid numeric day range (1..31).")
            return
        try:
            res = scan_attendance_for_emails(path, self.policy, wanted, day_from=d_from, day_to=d_to)
            self.mail_month_label = str(res["month_label"])
            self.mail_scan_rows = list(res["rows"])
            self._populate_mail_tree()
            self._log(f"Scanned {len(self.mail_scan_rows)} employee(s) with {', '.join(wanted)} in {self.mail_month_label}.")
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Scan Error", str(exc))

    def _edit_mail_recipient_email(self) -> None:
        sel = self.mail_tree.selection()
        if not sel:
            messagebox.showwarning("No Selection", "Select a row to edit its E-mail.")
            return
        iid = sel[0]
        vals = list(self.mail_tree.item(iid, "values"))
        eid = str(vals[1])
        nm = str(vals[2])
        em_idx = list(self.mail_tree["columns"]).index("email")
        cur_em = str(vals[em_idx])

        dlg = tk.Toplevel(self)
        dlg.title(f"Edit E-mail - {eid}")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)
        v_em = tk.StringVar(value=cur_em)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=f"{eid} - {nm}\n(Separate multiple E-mail IDs with ; or ,)", style="Card.TLabel").pack(anchor="w", pady=(0, 6))
        ent = ttk.Entry(frm, textvariable=v_em, width=48)
        ent.pack(fill="x", pady=4)
        ent.focus_set()

        def on_ok() -> None:
            new_em = v_em.get().strip()
            nid = norm_id(eid)
            if new_em:
                self.policy.emp_emails[nid] = new_em
            else:
                self.policy.emp_emails.pop(nid, None)
            save_config(self.policy)
            vals[em_idx] = new_em
            if new_em:
                vals[0] = CHECK_ON
            self.mail_tree.item(iid, values=vals)
            for r in self.mail_scan_rows:
                if str(r["emp_id"]) == eid:
                    r["email"] = new_em
            self._refresh_master_tree()
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(pady=(10, 0))
        ttk.Button(btns, text="Save E-mail", style="Primary.TButton", command=on_ok).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _open_smtp_settings_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("SMTP Server Settings")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)
        ms = self.policy.mail_settings
        v_host = tk.StringVar(value=str(ms.get("host", "smtp.office365.com")))
        v_port = tk.StringVar(value=str(ms.get("port", "587")))
        v_user = tk.StringVar(value=str(ms.get("user", "")))
        v_pass = tk.StringVar(value=str(ms.get("password", "")))
        v_from = tk.StringVar(value=str(ms.get("from_email", "")))
        v_tls = tk.BooleanVar(value=bool(ms.get("use_tls", True)))

        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        for idx, (lbl, var, show) in enumerate([
            ("SMTP Host:", v_host, ""),
            ("Port (587/465):", v_port, ""),
            ("Username / Email:", v_user, ""),
            ("Password / App Pass:", v_pass, "*"),
            ("From Email (optional):", v_from, ""),
        ]):
            ttk.Label(frm, text=lbl, style="Card.TLabel").grid(row=idx, column=0, sticky="w", pady=4)
            ttk.Entry(frm, textvariable=var, width=32, show=show).grid(row=idx, column=1, sticky="ew", padx=8, pady=4)
        ttk.Checkbutton(frm, text="Use STARTTLS", variable=v_tls, style="Card.TCheckbutton").grid(row=5, column=1, sticky="w", padx=8, pady=4)

        def on_save() -> None:
            try:
                port_i = int(v_port.get().strip() or "587")
            except ValueError:
                messagebox.showwarning("Invalid Port", "Port must be a number.", parent=dlg)
                return
            self.policy.mail_settings.update({
                "host": v_host.get().strip(),
                "port": port_i,
                "user": v_user.get().strip(),
                "password": v_pass.get(),
                "from_email": v_from.get().strip(),
                "use_tls": bool(v_tls.get()),
            })
            save_config(self.policy)
            self._log("Saved SMTP settings.")
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=6, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(btns, text="Save", style="Primary.TButton", command=on_save).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _open_mail_template_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Email Body Template & Preview")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(
            frm,
            text="Placeholders: {name}, {emp_id}, {dept}, {month_year}, {summary}, {details}",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 6))
        txt = scrolledtext.ScrolledText(frm, width=64, height=14, font=("Consolas", 9))
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", self.mail_body_box.get("1.0", "end-1c"))

        def on_save() -> None:
            self.mail_body_tpl = txt.get("1.0", "end-1c")
            self.mail_body_box.delete("1.0", "end")
            self.mail_body_box.insert("1.0", self.mail_body_tpl)
            self.policy.mail_settings["body_tpl"] = self.mail_body_tpl
            save_config(self.policy)
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(pady=(8, 0))
        ttk.Button(btns, text="Save Template", style="Primary.TButton", command=on_save).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _send_selected_emails(self) -> None:
        checked_ids = {str(v) for v in self._checked_tree_values(self.mail_tree, col_idx=1)}
        if not checked_ids:
            messagebox.showwarning("No Selection", "Check one or more employees to send emails.")
            return
        recs = [
            {
                "emp_id": str(r["emp_id"]),
                "name": str(r["name"]),
                "dept": str(r["dept"]),
                "reporting_manager": str(r.get("reporting_manager") or "").strip(),
                "email": str(r["email"]),
                "summary": str(r["summary"]),
                "details": str(r["details"]),
                "proof_rows": r.get("proof_rows", []),
            }
            for r in self.mail_scan_rows
            if str(r["emp_id"]) in checked_ids
        ]
        if hasattr(self, "mail_group_mgr_var") and self.mail_group_mgr_var.get() and len(recs) > 1:
            grouped: dict[str, list[dict[str, object]]] = {}
            for r in recs:
                mgr_key = str(r.get("reporting_manager") or "Unassigned Manager").strip() or "Unassigned Manager"
                grouped.setdefault(mgr_key, []).append(r)
            grouped_recs: list[dict[str, object]] = []
            for mgr_nm, items in grouped.items():
                if len(items) == 1:
                    grouped_recs.append(items[0])
                    continue
                uniq_emails: list[str] = []
                seen_em: set[str] = set()
                for it in items:
                    for part in re.split(r"[;,]", str(it.get("email") or "")):
                        em = part.strip()
                        if em and em.lower() not in seen_em:
                            seen_em.add(em.lower())
                            uniq_emails.append(em)
                grouped_recs.append({
                    "emp_id": ", ".join(str(x["emp_id"]) for x in items),
                    "name": f"{mgr_nm} ({len(items)} employees)",
                    "dept": ", ".join(sorted({str(x["dept"]) for x in items if str(x["dept"]).strip()})),
                    "reporting_manager": mgr_nm,
                    "email": "; ".join(uniq_emails),
                    "summary": " | ".join(f"{x['emp_id']} ({x['name']}): {x['summary']}" for x in items),
                    "details": "\n\n".join(f"[{x['emp_id']} - {x['name']}]\n{x['details']}" for x in items),
                    "proof_rows": [pr for x in items for pr in (x.get("proof_rows") or [])],
                })
            recs = grouped_recs
        mode = self.mail_mode_var.get().strip().lower()
        cc_s = self.mail_cc_var.get().strip()
        subj = self.mail_subj_var.get().strip()
        body = self.mail_body_box.get("1.0", "end-1c")
        self.mail_body_tpl = body
        attach_proof = bool(self.mail_attach_proof_var.get())
        self.policy.mail_settings["mode"] = mode
        self.policy.mail_settings["cc_emails"] = cc_s
        self.policy.mail_settings["subject_tpl"] = subj
        self.policy.mail_settings["body_tpl"] = body
        self.policy.mail_settings["attach_proof"] = attach_proof
        save_config(self.policy)

        missing_em = [f"{r['emp_id']} ({r['name']})" for r in recs if not r["email"].strip()]
        if missing_em:
            messagebox.showwarning(
                "Missing E-mail",
                "The following checked employee(s) have no E-mail address:\n\n"
                + "\n".join(missing_em[:10])
                + (f"\n... and {len(missing_em) - 10} more" if len(missing_em) > 10 else "")
                + "\n\nDouble-click a row to add their E-mail or uncheck them.",
            )
            return

        if not self._confirm_mail_recipients_dialog(recs, mode, cc_s, subj, body):
            return

        now_dt = dt_mod.date.today()
        log_yr, log_mo = now_dt.year, now_dt.month
        try:
            pm = parse_months_input(self.mail_months_var.get())
            if pm:
                log_yr, log_mo = pm[0]
        except Exception:
            pass
        prior_logs = list_sent_emails(year=log_yr, month=log_mo)
        already_ids = {str(x["emp_id"]) for x in prior_logs if x.get("status") == "Sent"}
        dups = [f"{r['emp_id']} ({r['name']})" for r in recs if str(r["emp_id"]) in already_ids]
        if dups:
            if not messagebox.askyesno(
                "Duplicate Email Warning",
                f"The following employee(s) were ALREADY emailed for {log_mo:02d}/{log_yr}:\n\n"
                + "\n".join(dups[:8])
                + (f"\n... and {len(dups) - 8} more" if len(dups) > 8 else "")
                + "\n\nSend anyway?",
            ):
                return

        self.mail_send_btn.configure(state="disabled")
        self._set_busy(True, f"Sending {len(recs)} email(s)...")

        def worker() -> None:
            try:
                res = send_attendance_emails(
                    recs,
                    self.mail_month_label,
                    subj,
                    body,
                    mode=mode,
                    smtp_cfg=self.policy.mail_settings,
                    cc_emails=cc_s,
                    attach_proof_excel=attach_proof,
                    log_cb=self._log,
                )
                errs = res["errors"]
                err_text = "\n".join(errs)
                wanted_s = ", ".join(c for c, v in self.mail_status_vars.items() if v.get())
                for r in recs:
                    st_lbl = "Error" if r["emp_id"] in err_text else "Sent"
                    try:
                        log_sent_email(log_yr, log_mo, r["emp_id"], r["name"], r["email"], wanted_s, subj, mode, status=st_lbl)
                    except Exception:
                        pass
                msg = f"Emails sent: {res['sent']}\nErrors: {len(errs)}"
                if errs:
                    msg += "\n\n" + "\n".join(errs[:6])
                self.after(0, lambda: messagebox.showinfo("Mail Result", msg))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                self.after(0, lambda: messagebox.showerror("Mail Error", str(exc)))
            finally:
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.mail_send_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()


    def _confirm_mail_recipients_dialog(
        self,
        recs: list[dict[str, str]],
        mode: str,
        cc_s: str,
        subj: str,
        body_tpl: str,
    ) -> bool:
        """Show a confirmation dialog listing all recipients before sending any mail."""
        dlg = tk.Toplevel(self)
        dlg.title(f"Confirm Recipients ({len(recs)} employee(s))")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        confirmed = {"ok": False}
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)

        ttk.Label(
            frm,
            text=f"Please confirm the {len(recs)} employee(s) who will receive an email via {mode.upper()}:",
            style="Card.TLabel",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        info_txt = f"Subject: {subj}" + (f"   |   CC: {cc_s}" if cc_s else "")
        ttk.Label(frm, text=info_txt, style="Muted.TLabel").pack(anchor="w", pady=(0, 8))

        cols = ("id", "name", "email", "issues")
        tree_frm = ttk.Frame(frm, style="Card.TFrame")
        tree_frm.pack(fill="both", expand=True, pady=(0, 8))
        tv = ttk.Treeview(tree_frm, columns=cols, show="headings", height=min(10, max(4, len(recs))), style="Modern.Treeview")
        for col, title, w in (
            ("id", "Emp ID", 75),
            ("name", "Employee Name", 180),
            ("email", "E-mail", 210),
            ("issues", "Matched Issues", 160),
        ):
            tv.heading(col, text=title)
            tv.column(col, width=w, anchor="w")
        for r in recs:
            tv.insert("", "end", values=(r["emp_id"], r["name"], r["email"], r["summary"]))
        self._autofit_tree_columns(tv, max_col_width=400)
        sb = ttk.Scrollbar(tree_frm, orient="vertical", command=tv.yview)
        sb_x = ttk.Scrollbar(tree_frm, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)
        tv.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        sample = recs[0]
        try:
            sample_body = body_tpl.format(
                name=sample["name"],
                emp_id=sample["emp_id"],
                dept=sample["dept"],
                month_year=self.mail_month_label,
                summary=sample["summary"],
                details=sample["details"],
            )
        except Exception:
            sample_body = body_tpl
        ttk.Label(frm, text=f"Sample Preview ({sample['name']}):", style="Muted.TLabel").pack(anchor="w")
        prev = scrolledtext.ScrolledText(frm, height=6, font=("Consolas", 9), bg="#FAFBFD")
        prev.pack(fill="x", pady=(2, 10))
        prev.insert("1.0", sample_body)
        prev.configure(state="disabled")

        def on_confirm() -> None:
            confirmed["ok"] = True
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(fill="x")
        ttk.Button(btns, text=f"Confirm & Send ({len(recs)})", style="Primary.TButton", command=on_confirm).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right")

        dlg.update_idletasks()
        w = max(680, dlg.winfo_reqwidth() + 20)
        h = max(460, dlg.winfo_reqheight() + 16)
        dlg.geometry(f"{w}x{h}")
        self.wait_window(dlg)
        return confirmed["ok"]

    # ------------------------------------------------------------------
    # Tab 7: Deviations & Completion Tracker
    # ------------------------------------------------------------------
    def _build_deviations_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="7. Deviations")

        wrap = self._make_scrollable_card(tab, padding=14)

        avail = list_available_months()
        if avail:
            def_mo = f"{avail[0][1]:02d}/{avail[0][0]}"
        else:
            today = dt_mod.date.today()
            def_mo = f"{today.month:02d}/{today.year}"

        self.dev_month_var = tk.StringVar(value=def_mo)
        self.dev_comp_var = tk.StringVar(value="ALL")
        self.dev_filter_var = tk.StringVar(value="All")
        self.dev_search_var = tk.StringVar()

        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 4))
        ttk.Label(top, text="Month (MM/YYYY):", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=self.dev_month_var, width=9).pack(side="left", padx=(4, 4))
        ttk.Button(top, text="Load", style="Primary.TButton", command=self._refresh_deviations_tree).pack(side="left", padx=2)
        ttk.Button(top, text="Sync from DB", style="Secondary.TButton", command=self._sync_deviations_from_db).pack(side="left", padx=4)
        ttk.Button(top, text="+ Mark Deviation", style="Primary.TButton", command=self._open_add_deviation_dialog).pack(side="right")

        top2 = ttk.Frame(wrap, style="Card.TFrame")
        top2.pack(fill="x", pady=(0, 6))
        ttk.Label(top2, text="Company:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        comp_cb = ttk.Combobox(top2, textvariable=self.dev_comp_var, values=get_company_codes(include_all=True), state="readonly", width=8)
        self._register_company_cb(comp_cb, include_all=True)
        comp_cb.pack(side="left", padx=(0, 10))
        comp_cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_deviations_tree())
        ttk.Label(top2, text="Status:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        cb = ttk.Combobox(top2, textvariable=self.dev_filter_var, values=["All", "Pending", "Complete"], state="readonly", width=9)
        cb.pack(side="left", padx=(0, 10))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_deviations_tree())
        ttk.Label(top2, text="Search:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        ttk.Entry(top2, textvariable=self.dev_search_var, width=20).pack(side="left")
        self.dev_search_var.trace_add("write", lambda *_: self._refresh_deviations_tree())
        self.dev_from_var = tk.StringVar()
        self.dev_to_var = tk.StringVar()
        self.dev_date_field_var = tk.StringVar(value="Deviation Date")
        self._make_month_range_bar(
            wrap, self.dev_from_var, self.dev_to_var,
            on_apply=lambda: self._apply_quick_month_to_dev(),
            on_export=self._export_deviations_range_excel,
            label="Date Range:",
            field_var=self.dev_date_field_var,
            field_options=["Deviation Date", "Completed Date"],
        ).pack(fill="x", pady=(0, 4))

        bot = ttk.Frame(wrap, style="Card.TFrame")
        bot.pack(side="bottom", fill="x", pady=(6, 0))
        ttk.Button(bot, text="Mark Complete", style="Primary.TButton", command=lambda: self._set_deviations_completion(True)).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Reopen (Pending)", style="Secondary.TButton", command=lambda: self._set_deviations_completion(False)).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Add / Edit Note", style="Secondary.TButton", command=self._edit_deviation_note).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Delete Checked", style="Danger.TButton", command=self._delete_checked_deviations).pack(side="left")
        ttk.Button(bot, text="Export Deviations (.xlsx)", style="Secondary.TButton", command=self._export_deviations_excel).pack(side="right")

        cols = ("sel", "dev_id", "emp_id", "name", "comp", "scheme", "date", "status", "days", "comp_off", "note", "state", "completed_at")
        tree_frm = ttk.Frame(wrap, style="Card.TFrame")
        tree_frm.pack(fill="both", expand=True, pady=4)
        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)
        self.dev_tree = ttk.Treeview(
            tree_frm, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview", height=6,
        )
        for col, title, w, anc, stc in (
            ("sel", CHECK_OFF, 36, "center", False),
            ("dev_id", "#", 42, "center", False),
            ("emp_id", "Emp ID", 76, "w", False),
            ("name", "Name", 160, "w", True),
            ("comp", "Company", 78, "center", False),
            ("scheme", "Scheme", 72, "center", False),
            ("date", "Date / Month", 110, "w", False),
            ("status", "Code", 70, "center", False),
            ("days", "Days", 56, "center", False),
            ("comp_off", "Comp Off", 80, "center", False),
            ("note", "Deviation Note", 200, "w", True),
            ("state", "Completion", 96, "center", False),
            ("completed_at", "Completed At", 140, "w", False),
        ):
            self.dev_tree.heading(col, text=title)
            self.dev_tree.column(col, width=w, minwidth=w, anchor=anc, stretch=stc)

        sb = ttk.Scrollbar(tree_frm, orient="vertical", command=self.dev_tree.yview)
        sb_x = ttk.Scrollbar(tree_frm, orient="horizontal", command=self.dev_tree.xview)
        self.dev_tree.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        self.dev_tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        self.dev_tree.bind("<Button-1>", lambda e: self._on_check_tree_click(e, self.dev_tree))
        self.dev_tree.bind("<Double-1>", lambda _e: self._edit_deviation_note())

        self._refresh_deviations_tree()

    def _parse_dev_month(self) -> tuple[int, int] | None:
        try:
            parsed = parse_months_input(self.dev_month_var.get())
        except ValueError as exc:
            messagebox.showwarning("Invalid Month", str(exc))
            return None
        if not parsed:
            messagebox.showwarning("Month Required", "Enter a month in MM/YYYY format (e.g. 12/2026).")
            return None
        return parsed[0]

    def _refresh_deviations_tree(self) -> None:
        try:
            parsed = parse_months_input(self.dev_month_var.get())
        except ValueError:
            return
        if not parsed:
            return
        yr, mo = parsed[0]
        rows = list_deviations(
            yr, mo,
            completion_filter=self.dev_filter_var.get(),
            company_filter=self.dev_comp_var.get(),
        )
        term = self.dev_search_var.get().strip().lower().split()

        for item in self.dev_tree.get_children():
            self.dev_tree.delete(item)
        self.dev_tree.heading("sel", text=CHECK_OFF)

        mst = merged_master(self.policy)
        for r in rows:
            rec_m = mst.get(norm_id(r["raw_emp_id"]))
            comp_disp = str(r.get("company") or "").strip()
            if not comp_disp:
                comp_disp = rec_m[5] if rec_m else ""
            scheme_disp = (rec_m[9] if rec_m else "") or ""
            hay = f"{r['raw_emp_id']} {r['emp_name']} {comp_disp} {scheme_disp} {r['att_date']} {r['status']} {r['note']} {r['completion_status']}".lower()
            if all(w in hay for w in term):
                dc = float(r.get("days_count", 1.0))
                co = float(r.get("comp_off_days", 0.0))
                self.dev_tree.insert(
                    "", "end",
                    values=(
                        CHECK_OFF,
                        r["id"],
                        r["raw_emp_id"],
                        r["emp_name"],
                        comp_disp,
                        scheme_disp or "-",
                        r["att_date"],
                        r["status"],
                        f"{dc:g}" if dc > 0 else "-",
                        f"{co:g}" if co > 0 else "-",
                        r["note"],
                        r["completion_status"],
                        r["completed_at"],
                    ),
                )
        self._autofit_tree_columns(self.dev_tree)

    def _sync_deviations_from_db(self) -> None:
        ym = self._parse_dev_month()
        if not ym:
            return
        yr, mo = ym
        added = sync_deviations_from_attendance(yr, mo, ["LM", "EG", "A", "HD", "CIN", "LWP"])
        self._refresh_deviations_tree()
        self._log(f"Synced {added} new deviation(s) from Attendance DB for {mo:02d}/{yr}.")
        messagebox.showinfo("Sync Complete", f"Added {added} new deviation(s) for {mo:02d}/{yr}.")

    def _open_add_deviation_dialog(self) -> None:
        ym = self._parse_dev_month()
        if not ym:
            return
        yr, mo = ym
        dlg = tk.Toplevel(self)
        dlg.title(f"Mark Deviation ({mo:02d}/{yr})")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        mst = merged_master(self.policy)
        emp_choices = sorted(f"{rec[3]} - {rec[0] or rec[2]}" for rec in mst.values())
        v_emp = tk.StringVar()
        v_days = tk.StringVar(value="1")
        v_status = tk.StringVar(value="LM")
        v_co_days_input = tk.StringVar(value="1")
        v_co_type = tk.StringVar(value="CO")
        v_co_allot = tk.StringVar(value="1.0")
        days_in_mo = calendar.monthrange(yr, mo)[1]

        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        ttk.Label(frm, text="Employee *:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        emp_ent = ttk.Entry(frm, textvariable=v_emp, width=38)
        emp_ent.grid(row=0, column=1, sticky="ew", padx=8, pady=4)
        emp_ent.focus_set()

        lb_frm = ttk.Frame(frm, style="Card.TFrame")
        lb_frm.grid(row=1, column=1, sticky="ew", padx=8, pady=(0, 6))
        emp_lb = tk.Listbox(lb_frm, height=5, font=("Segoe UI", 9), exportselection=False)
        emp_sb = ttk.Scrollbar(lb_frm, orient="vertical", command=emp_lb.yview)
        emp_lb.configure(yscrollcommand=emp_sb.set)
        emp_lb.pack(side="left", fill="both", expand=True)
        emp_sb.pack(side="right", fill="y")

        _suppress_trace = {"flag": False}

        def refresh_emp_lb(*_args) -> None:
            if _suppress_trace["flag"]:
                return
            tokens = v_emp.get().strip().lower().split()
            emp_lb.delete(0, "end")
            matches = [ch for ch in emp_choices if all(t in ch.lower() for t in tokens)] if tokens else emp_choices
            for ch in matches:
                emp_lb.insert("end", ch)

        def pick_from_lb(_e=None) -> None:
            sel = emp_lb.curselection()
            if not sel:
                return
            chosen = emp_lb.get(sel[0])
            _suppress_trace["flag"] = True
            v_emp.set(chosen)
            _suppress_trace["flag"] = False
            emp_ent.icursor("end")

        v_emp.trace_add("write", refresh_emp_lb)
        emp_lb.bind("<<ListboxSelect>>", pick_from_lb)
        emp_lb.bind("<Double-1>", pick_from_lb)
        emp_ent.bind("<Down>", lambda _e: (emp_lb.focus_set(), emp_lb.selection_set(0)) if emp_lb.size() else None)
        emp_lb.bind("<Return>", lambda _e: (pick_from_lb(), emp_ent.focus_set()))
        refresh_emp_lb()

        dev_nb = ttk.Notebook(frm)
        dev_nb.grid(row=2, column=0, columnspan=2, sticky="nsew", pady=(4, 0))
        frm.rowconfigure(2, weight=1)

        # Tab 1: Deviation & Days
        t_dev = ttk.Frame(dev_nb, style="Card.TFrame", padding=10)
        dev_nb.add(t_dev, text="Deviation & Days")
        t_dev.columnconfigure(1, weight=1)
        ttk.Label(t_dev, text="Days (e.g. 5, 5-7):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(t_dev, textvariable=v_days, width=22).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_dev, text="Status / Type:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(t_dev, textvariable=v_status, values=ALL_STATUS_CODES, width=14).grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_dev, text="Deviation Note *:", style="Card.TLabel").grid(row=2, column=0, sticky="nw", pady=4)
        txt_dev = scrolledtext.ScrolledText(t_dev, width=40, height=4, font=("Segoe UI", 9))
        txt_dev.grid(row=2, column=1, sticky="ew", padx=8, pady=4)

        # Tab 2: Allot Comp Off
        t_co = ttk.Frame(dev_nb, style="Card.TFrame", padding=10)
        dev_nb.add(t_co, text="Allot Comp Off")
        t_co.columnconfigure(1, weight=1)
        ttk.Label(t_co, text="Worked Days (e.g. 13, 14):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(t_co, textvariable=v_co_days_input, width=22).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_co, text="Comp Off Type:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(t_co, textvariable=v_co_type, values=["CO", "COHD"], state="readonly", width=12).grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_co, text="Comp Off Allotted (Days):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(t_co, textvariable=v_co_allot, width=12).grid(row=2, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_co, text="Reason / Note *:", style="Card.TLabel").grid(row=3, column=0, sticky="nw", pady=4)
        txt_co = scrolledtext.ScrolledText(t_co, width=40, height=3, font=("Segoe UI", 9))
        txt_co.grid(row=3, column=1, sticky="ew", padx=8, pady=4)

        # Tab 3: Hold Salary
        v_hold_month = tk.StringVar(value=f"{mo:02d}/{yr}")
        v_hold_status = tk.StringVar(value="HOLD")
        t_hs = ttk.Frame(dev_nb, style="Card.TFrame", padding=10)
        dev_nb.add(t_hs, text="Hold Salary")
        t_hs.columnconfigure(1, weight=1)
        ttk.Label(t_hs, text="Hold Month (MM/YYYY):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(t_hs, textvariable=v_hold_month, width=14).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_hs, text="Salary Status:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(t_hs, textvariable=v_hold_status, values=["HOLD", "RELEASED"], state="readonly", width=14).grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(t_hs, text="Reason / Note *:", style="Card.TLabel").grid(row=2, column=0, sticky="nw", pady=4)
        txt_hs = scrolledtext.ScrolledText(t_hs, width=40, height=4, font=("Segoe UI", 9))
        txt_hs.grid(row=2, column=1, sticky="ew", padx=8, pady=4)

        def _parse_days_field(raw_d: str) -> tuple[str, float] | None:
            s = raw_d.strip()
            if not s:
                messagebox.showwarning("Days Required", "Enter day(s) e.g. 5, 5-7, or YYYY-MM-DD.", parent=dlg)
                return None
            if len(s) == 10 and s[4] == "-" and s[7] == "-":
                return s, 1.0
            try:
                days_list = parse_date_list(s, days_in_mo)
                if len(days_list) == 1:
                    return f"{yr:04d}-{mo:02d}-{days_list[0]:02d}", 1.0
                return f"{mo:02d}/{yr}: {','.join(str(d) for d in days_list)}", float(len(days_list))
            except Exception as exc:
                messagebox.showwarning("Invalid Days", str(exc), parent=dlg)
                return None

        def on_save() -> None:
            raw = v_emp.get().strip()
            if not raw:
                messagebox.showwarning("Required", "Select or enter an Employee.", parent=dlg)
                return
            if " - " not in raw and norm_id(raw) not in mst:
                tokens = raw.lower().split()
                matches = [ch for ch in emp_choices if all(t in ch.lower() for t in tokens)]
                if len(matches) == 1:
                    raw = matches[0]
                    v_emp.set(raw)
                elif len(matches) > 1:
                    messagebox.showinfo("Multiple Matches", f"{len(matches)} employees match '{raw}'. Please click one in the list above.", parent=dlg)
                    return
                else:
                    messagebox.showwarning("Not Found", f"No employee matches '{raw}'.", parent=dlg)
                    return
            eid = norm_id(raw.split(" - ", 1)[0].strip())
            if not eid:
                messagebox.showwarning("Required", "Select or enter an Employee.", parent=dlg)
                return
            rec = mst.get(eid)
            raw_id = rec[3] if rec else eid
            nm = (rec[0] or rec[2]) if rec else (raw.split(" - ", 1)[1].strip() if " - " in raw else "")
            dept = rec[1] if rec else ""
            comp = rec[5] if rec else ""

            tab_idx = dev_nb.index(dev_nb.select())
            if tab_idx == 0:
                parsed_d = _parse_days_field(v_days.get())
                if not parsed_d:
                    return
                att_date_str, d_cnt = parsed_d
                st_code = v_status.get().strip() or "OTHER"
                note = txt_dev.get("1.0", "end-1c").strip()
                add_deviation(
                    eid, raw_id, nm, dept, yr, mo, att_date_str, st_code, note,
                    company=comp, days_count=d_cnt, comp_off_days=0.0,
                )
                self._log(f"Marked deviation ({d_cnt:g} day(s)) for {raw_id} ({nm}) [{att_date_str}].")
            elif tab_idx == 1:
                parsed_d = _parse_days_field(v_co_days_input.get())
                if not parsed_d:
                    return
                att_date_str, d_cnt = parsed_d
                try:
                    co_val = float(v_co_allot.get().strip() or "0")
                    if co_val <= 0:
                        raise ValueError
                except ValueError:
                    messagebox.showwarning("Invalid Comp Off", "Enter a positive number of Comp Off days (e.g. 1 or 0.5).", parent=dlg)
                    return
                st_code = v_co_type.get().strip() or "CO"
                note = txt_co.get("1.0", "end-1c").strip() or f"Comp Off allotted ({co_val:g} day(s))"
                add_deviation(
                    eid, raw_id, nm, dept, yr, mo, att_date_str, st_code, note,
                    company=comp, days_count=d_cnt, comp_off_days=co_val,
                )
                self._log(f"Allotted {co_val:g} Comp Off day(s) for {raw_id} ({nm}) [{att_date_str}].")
            else:
                try:
                    hm_parsed = parse_months_input(v_hold_month.get())
                    if not hm_parsed:
                        raise ValueError("Enter Hold Month as MM/YYYY.")
                except ValueError as exc:
                    messagebox.showwarning("Invalid Hold Month", str(exc), parent=dlg)
                    return
                h_yr, h_mo = hm_parsed[0]
                h_st = v_hold_status.get().strip() or "HOLD"
                note = txt_hs.get("1.0", "end-1c").strip() or f"Salary {h_st} for {h_mo:02d}/{h_yr}"
                add_deviation(
                    eid, raw_id, nm, dept, h_yr, h_mo, f"Salary {h_mo:02d}/{h_yr}", h_st, note,
                    company=comp, days_count=0.0, comp_off_days=0.0,
                )
                self.dev_month_var.set(f"{h_mo:02d}/{h_yr}")
                self._log(f"Marked Salary {h_st} for {raw_id} ({nm}) [{h_mo:02d}/{h_yr}].")

            self._refresh_deviations_tree()
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=3, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(btns, text="Save Deviation", style="Primary.TButton", command=on_save).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _edit_deviation_note(self) -> None:
        sel = self.dev_tree.selection()
        if not sel:
            messagebox.showwarning("No Selection", "Select a deviation row to edit its note.")
            return
        vals = self.dev_tree.item(sel[0], "values")
        dev_id = int(vals[1])
        cur_note = str(vals[9])

        dlg = tk.Toplevel(self)
        dlg.title(f"Edit Deviation Note (#{dev_id})")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=f"{vals[2]} - {vals[3]} ({vals[4]}) | {vals[5]} ({vals[6]})", style="Card.TLabel").pack(anchor="w", pady=(0, 6))
        txt = scrolledtext.ScrolledText(frm, width=50, height=5, font=("Segoe UI", 9))
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", cur_note)

        def on_save() -> None:
            update_deviation_note(dev_id, txt.get("1.0", "end-1c"))
            self._refresh_deviations_tree()
            self._log(f"Updated note for deviation #{dev_id}.")
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(pady=(8, 0))
        ttk.Button(btns, text="Save Note", style="Primary.TButton", command=on_save).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _set_deviations_completion(self, complete: bool) -> None:
        checked_ids = [int(v) for v in self._checked_tree_values(self.dev_tree, col_idx=1)]
        if not checked_ids:
            messagebox.showwarning("No Selection", "Check one or more deviation rows.")
            return
        cnt = mark_deviations_complete(checked_ids, complete=complete)
        self._refresh_deviations_tree()
        lbl = "Complete (date & time recorded)" if complete else "Pending"
        self._log(f"Marked {cnt} deviation(s) as {lbl}.")

    def _delete_checked_deviations(self) -> None:
        checked_ids = [int(v) for v in self._checked_tree_values(self.dev_tree, col_idx=1)]
        if not checked_ids:
            messagebox.showwarning("No Selection", "Check one or more deviation rows to delete.")
            return
        if not messagebox.askyesno("Delete Deviations", f"Delete {len(checked_ids)} checked deviation(s)?"):
            return
        cnt = delete_deviations(checked_ids)
        self._refresh_deviations_tree()
        self._log(f"Deleted {cnt} deviation(s).")

    def _export_deviations_excel(self) -> None:
        ym = self._parse_dev_month()
        if not ym:
            return
        yr, mo = ym
        comp_f = self.dev_comp_var.get()
        rows = list_deviations(yr, mo, completion_filter=self.dev_filter_var.get(), company_filter=comp_f)
        if not rows:
            messagebox.showinfo("No Data", f"No deviations found for {mo:02d}/{yr} ({comp_f}).")
            return
        comp_sfx = f"_{comp_f}" if comp_f != "ALL" else ""
        path = filedialog.asksaveasfilename(
            title="Export Deviations",
            initialfile=f"Deviations{comp_sfx}_{mo:02d}_{yr}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        import openpyxl
        from openpyxl.styles import Font, PatternFill

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"Deviations_{mo:02d}_{yr}"
        headers = ["ID", "Emp ID", "Name", "Department", "Company", "Date / Days", "Status", "Days", "Comp Off", "Deviation Note", "Completion", "Completed At", "Created At"]
        hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        hdr_font = Font(bold=True, color="FFFFFF")
        for idx, h in enumerate(headers, start=1):
            c = ws.cell(row=1, column=idx, value=h)
            c.fill = hdr_fill
            c.font = hdr_font
        for r_idx, r in enumerate(rows, start=2):
            ws.cell(row=r_idx, column=1, value=r["id"])
            ws.cell(row=r_idx, column=2, value=r["raw_emp_id"])
            ws.cell(row=r_idx, column=3, value=r["emp_name"])
            ws.cell(row=r_idx, column=4, value=r["dept"])
            ws.cell(row=r_idx, column=5, value=r["company"])
            ws.cell(row=r_idx, column=6, value=r["att_date"])
            ws.cell(row=r_idx, column=7, value=r["status"])
            ws.cell(row=r_idx, column=8, value=r.get("days_count", 1.0))
            ws.cell(row=r_idx, column=9, value=r.get("comp_off_days", 0.0))
            ws.cell(row=r_idx, column=10, value=r["note"])
            ws.cell(row=r_idx, column=11, value=r["completion_status"])
            ws.cell(row=r_idx, column=12, value=r["completed_at"])
            ws.cell(row=r_idx, column=13, value=r["created_at"])
        wb.save(path)
        self._log(f"Exported {len(rows)} deviation(s) to {path}")
        messagebox.showinfo("Exported", f"Saved {len(rows)} deviation(s) to:\n{path}")

    def _setup_modal_dialog(
        self,
        dlg: tk.Toplevel,
        width: int | None = None,
        height: int | None = None,
        allow_minmax: bool = True,
    ) -> None:
        """Apply active theme, clamp to screen bounds, center, and enable Minimize/Maximize."""
        dlg.configure(bg=self._cur_theme()["bg_card"])
        sw = max(800, dlg.winfo_screenwidth())
        sh = max(600, dlg.winfo_screenheight())
        if width and height:
            w = min(int(width), sw - 60)
            h = min(int(height), sh - 80)
            px = max(0, (sw - w) // 2)
            py = max(0, (sh - h) // 2)
            dlg.geometry(f"{w}x{h}+{px}+{py}")

        def _auto_fit_dialog() -> None:
            try:
                if not dlg.winfo_exists():
                    return
                dlg.update_idletasks()
                req_w = dlg.winfo_reqwidth() + 28
                req_h = dlg.winfo_reqheight() + 24
                tgt_w = min(max(int(width or 0), req_w), sw - 40)
                tgt_h = min(max(int(height or 0), req_h), sh - 70)
                if tgt_w > dlg.winfo_width() or tgt_h > dlg.winfo_height():
                    px_f = max(0, (sw - tgt_w) // 2)
                    py_f = max(0, (sh - tgt_h) // 2)
                    dlg.geometry(f"{tgt_w}x{tgt_h}+{px_f}+{py_f}")
                dlg.minsize(min(tgt_w, sw - 60), min(tgt_h, sh - 90))
            except Exception:
                pass

        dlg.after_idle(_auto_fit_dialog)
        if allow_minmax:
            dlg.resizable(True, True)
            return
        self._active_modal = dlg
        dlg.transient(self)
        dlg.grab_set()

        def on_destroy(event) -> None:
            if event.widget is dlg and self._active_modal is dlg:
                self._active_modal = None

        dlg.bind("<Destroy>", on_destroy, add="+")

    def _open_date_picker(self, parent, target_var: tk.StringVar, on_pick=None) -> None:
        """Open a clean Tkinter Calendar popup and set target_var in DD-MMM-YYYY format."""
        import calendar as _cal
        cur_iso = parse_dmy_to_iso(target_var.get().strip())
        try:
            init_dt = dt_mod.date.fromisoformat(cur_iso) if cur_iso else dt_mod.date.today()
        except ValueError:
            init_dt = dt_mod.date.today()

        pop = tk.Toplevel(parent or self)
        pop.title("Select Date")
        pop.configure(bg=BG_CARD)
        pop.resizable(False, False)
        pop.transient(parent or self)
        pop.grab_set()

        state = {"y": init_dt.year, "m": init_dt.month}
        months = [_cal.month_abbr[i] for i in range(1, 13)]
        v_mo = tk.StringVar(value=months[state["m"] - 1])
        v_yr = tk.StringVar(value=str(state["y"]))

        hdr = ttk.Frame(pop, style="Card.TFrame", padding=(8, 8, 8, 4))
        hdr.pack(fill="x")
        grid_f = ttk.Frame(pop, style="Card.TFrame", padding=(8, 4, 8, 8))
        grid_f.pack(fill="both", expand=True)

        def _pick(d_val: dt_mod.date) -> None:
            target_var.set(d_val.strftime("%d-%b-%Y"))
            pop.destroy()
            if on_pick:
                on_pick()

        def _render() -> None:
            for w in grid_f.winfo_children():
                w.destroy()
            v_mo.set(months[state["m"] - 1])
            v_yr.set(str(state["y"]))
            for ci, dn in enumerate(("Mo", "Tu", "We", "Th", "Fr", "Sa", "Su")):
                ttk.Label(grid_f, text=dn, style="Muted.TLabel", anchor="center", width=4).grid(row=0, column=ci, padx=1, pady=2)
            today_d = dt_mod.date.today()
            for ri, wk in enumerate(_cal.monthcalendar(state["y"], state["m"]), start=1):
                for ci, day_num in enumerate(wk):
                    if day_num == 0:
                        continue
                    d_obj = dt_mod.date(state["y"], state["m"], day_num)
                    is_sel = d_obj == init_dt
                    is_tod = d_obj == today_d
                    bg_c = ACCENT if is_sel else ("#DBEAFE" if is_tod else "#F8FAFC")
                    fg_c = "#FFFFFF" if is_sel else ("#1E3A8A" if is_tod else "#0F172A")
                    btn = tk.Button(
                        grid_f, text=str(day_num), width=3, bd=0, relief="flat", cursor="hand2",
                        font=("Segoe UI", 9, "bold" if (is_sel or is_tod) else "normal"),
                        bg=bg_c, fg=fg_c, activebackground=ACCENT_HOVER, activeforeground="#FFFFFF",
                        command=lambda dv=d_obj: _pick(dv),
                    )
                    btn.grid(row=ri, column=ci, padx=1, pady=1)

        def _step_month(delta: int) -> None:
            tot = (state["y"] * 12 + (state["m"] - 1)) + delta
            state["y"], m0 = divmod(tot, 12)
            state["m"] = m0 + 1
            _render()

        def _on_combo(_e=None) -> None:
            try:
                state["m"] = months.index(v_mo.get()) + 1
                state["y"] = int(v_yr.get())
                _render()
            except ValueError:
                pass

        ttk.Button(hdr, text="<", width=3, style="Secondary.TButton", command=lambda: _step_month(-1)).pack(side="left")
        cb_m = ttk.Combobox(hdr, textvariable=v_mo, values=months, state="readonly", width=5)
        cb_m.pack(side="left", padx=4)
        cb_m.bind("<<ComboboxSelected>>", _on_combo)
        cb_y = ttk.Combobox(hdr, textvariable=v_yr, values=[str(y) for y in range(1950, 2036)], state="readonly", width=6)
        cb_y.pack(side="left", padx=4)
        cb_y.bind("<<ComboboxSelected>>", _on_combo)
        ttk.Button(hdr, text=">", width=3, style="Secondary.TButton", command=lambda: _step_month(1)).pack(side="left")

        bot = ttk.Frame(pop, style="Card.TFrame", padding=(8, 0, 8, 8))
        bot.pack(fill="x")
        ttk.Button(bot, text="Today", style="Secondary.TButton", command=lambda: _pick(dt_mod.date.today())).pack(side="left")
        ttk.Button(bot, text="Clear", style="Secondary.TButton", command=lambda: (target_var.set(""), pop.destroy())).pack(side="left", padx=6)
        ttk.Button(bot, text="Close", style="Secondary.TButton", command=pop.destroy).pack(side="right")
        _render()

    def _apply_quick_month_to_vars(self, f_var: tk.StringVar, t_var: tk.StringVar, mo_var: tk.StringVar, yr_var: tk.StringVar) -> None:
        f_d, t_d = self._parse_date_range(f_var, t_var)
        pick = t_d or f_d
        if pick:
            y_s, m_s, _d_s = pick.split("-")
            yr_var.set(str(int(y_s)))
            mo_var.set(str(int(m_s)))
            if mo_var is getattr(self, "upd_mo_var", None):
                self.upd_lo_var.set(str(int(f_d.split("-")[2])) if f_d else "1")
                self.upd_hi_var.set(str(int(t_d.split("-")[2])) if t_d else "31")
        else:
            today = dt_mod.date.today()
            yr_var.set(str(today.year))
            mo_var.set(str(today.month))
            if mo_var is getattr(self, "upd_mo_var", None):
                self.upd_lo_var.set("1")
                self.upd_hi_var.set("31")

    def _apply_quick_month_to_dev(self) -> None:
        f_ym, t_ym = self._parse_month_range(self.dev_from_var, self.dev_to_var)
        pick = t_ym or f_ym
        if pick:
            y_s, m_s = pick.split("-")
            self.dev_month_var.set(f"{int(m_s):02d}/{int(y_s)}")
        else:
            avail = list_available_months()
            if avail:
                self.dev_month_var.set(f"{avail[0][1]:02d}/{avail[0][0]}")
            else:
                today = dt_mod.date.today()
                self.dev_month_var.set(f"{today.month:02d}/{today.year}")
        self._refresh_deviations_tree()

    def _export_db_month_range_excel(
        self,
        f_var: tk.StringVar,
        t_var: tk.StringVar,
        prefix: str,
        only_statuses: tuple[str, ...] | None = None,
    ) -> None:
        import openpyxl
        f_ym, t_ym = self._parse_month_range(f_var, t_var)
        today = dt_mod.date.today()
        if not f_ym:
            f_ym = f"{today.year:04d}-{today.month:02d}"
        if not t_ym:
            t_ym = f_ym
        out_p = filedialog.asksaveasfilename(
            title=f"Export {prefix} ({f_ym} to {t_ym})",
            initialfile=f"{prefix}_{f_ym}_to_{t_ym}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        y1, m1 = int(f_ym[:4]), int(f_ym[5:7])
        y2, m2 = int(t_ym[:4]), int(t_ym[5:7])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Range_Summary"
        ws.append(["Month", "Emp ID", "Employee Name", "Company", "Department", "P", "A", "L", "WO", "PH", "CO", "LM", "EG", "HD", "WFH", "OT", "Payable Days"])
        cy, cm = y1, m1
        cnt = 0
        while (cy, cm) <= (y2, m2):
            for r in query_final_attendance_summary(cy, cm, company="ALL"):
                if only_statuses and not any(int(r.get(s, 0) or 0) > 0 for s in only_statuses):
                    continue
                ws.append([
                    f"{cy:04d}-{cm:02d}", r.get("emp_id", ""), r.get("name", ""), r.get("company", ""), r.get("department", ""),
                    r.get("P", 0), r.get("A", 0), r.get("L", 0), r.get("WO", 0), r.get("PH", 0),
                    r.get("CO", 0), r.get("LM", 0), r.get("EG", 0), r.get("HD", 0), r.get("WFH", 0), r.get("OT", 0), r.get("payable_days", 0.0),
                ])
                cnt += 1
            cm += 1
            if cm > 12:
                cm = 1
                cy += 1
        wb.save(out_p)
        messagebox.showinfo("Export Complete", f"Saved {cnt} row(s) ({f_ym} to {t_ym}) to:\n{out_p}")

    @staticmethod
    def _hr_matches_date_range(hr: dict, field_label: str, f_iso: str, t_iso: str) -> bool:
        """Check if an HR master record matches [f_iso, t_iso] on the chosen date field."""
        def _norm(d_val: object) -> str:
            raw = str(d_val or "").strip()
            if not raw:
                return ""
            iso = parse_dmy_to_iso(raw)
            return iso[:10] if (iso and len(iso) >= 10) else raw[:10]

        def _in(d_val: object) -> bool:
            s = _norm(d_val)
            if not s or len(s) < 10:
                return False
            return (not f_iso or s >= f_iso) and (not t_iso or s <= t_iso)

        fl = (field_label or "DOJ / Exit (Any)").strip()
        if fl == "DOJ":
            return _in(hr.get("doj"))
        if fl == "DOL / Exit Date":
            return _in(hr.get("date_of_exit") or hr.get("exit_date"))
        if fl in ("DOB", "Date of Birth (DOB)", "Date of Birth"):
            dob_s = _norm(hr.get("dob"))
            if not dob_s or len(dob_s) < 10:
                return False
            if (not f_iso or dob_s >= f_iso) and (not t_iso or dob_s <= t_iso):
                return True
            # Also match recurring birthdays (MM-DD) when filtering with a current/recent year range
            if f_iso and t_iso and f_iso[:4] == t_iso[:4] and int(f_iso[:4]) >= 2020:
                mmdd = dob_s[5:10]
                return f_iso[5:10] <= mmdd <= t_iso[5:10]
            return False
        if fl == "3-Month Review":
            return _in(hr.get("review_3m_date"))
        if fl == "6-Month Review":
            return _in(hr.get("review_6m_date"))
        if fl == "Confirmation Date":
            return _in(hr.get("confirmation_date"))
        return _in(hr.get("doj")) or _in(hr.get("date_of_exit") or hr.get("exit_date"))

    def _export_master_analysis_range_excel(self) -> None:
        import openpyxl
        f_d, t_d = self._parse_date_range(self.mst_from_var, self.mst_to_var)
        mf = self.mst_date_field_var.get() if hasattr(self, "mst_date_field_var") else "DOJ / Exit (Any)"
        hr_rows = list_hr_master_details(include_left=True)
        mst_map = merged_master(self.policy)
        safe_mf = re.sub(r"[^A-Za-z0-9]+", "_", mf).strip("_")
        out_p = filedialog.asksaveasfilename(
            title=f"Export Employee Master Analysis ({mf})",
            initialfile=f"Employee_Master_{safe_mf}_{f_d or 'ALL'}_to_{t_d or 'ALL'}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Master_Analysis"
        ws.append(["Emp ID", "Employee Name", "Company", "Department", "Designation", "Region", "Base Location", "Date of Birth", "DOJ", "DOL / Exit Date", "Status", "3M Review", "6M Review", "Confirmation Date"])
        cnt = 0
        for hr in hr_rows:
            eid = str(hr.get("emp_id") or "").strip()
            rec = mst_map.get(norm_id(eid))
            if (f_d or t_d) and not self._hr_matches_date_range(hr, mf, f_d, t_d):
                continue
            st_lbl = "LEFT" if (hr.get("is_left") or is_left_id(norm_id(eid), self.policy)) else "Active"
            ws.append([
                eid, str(hr.get("emp_name_aadhar") or hr.get("employee_name") or (rec[0] if rec else "")),
                str(hr.get("company") or (rec[5] if rec else "")),
                str(hr.get("department") or (rec[1] if rec else "")),
                str(hr.get("designation") or ""),
                str(hr.get("region") or (rec[6] if rec else "")),
                str(hr.get("location") or hr.get("base_location") or (rec[7] if rec else "")),
                fmt_dmy(str(hr.get("dob") or "")),
                fmt_dmy(str(hr.get("doj") or "")), fmt_dmy(str(hr.get("date_of_exit") or hr.get("exit_date") or "")), st_lbl,
                fmt_dmy(str(hr.get("review_3m_date") or "")), fmt_dmy(str(hr.get("review_6m_date") or "")),
                fmt_dmy(str(hr.get("confirmation_date") or "")),
            ])
            cnt += 1
        wb.save(out_p)
        messagebox.showinfo("Analysis Exported", f"Saved {cnt} employee record(s) matched on '{mf}' to:\n{out_p}")

    def _export_deviations_range_excel(self) -> None:
        import openpyxl
        f_ym, t_ym = self._parse_month_range(self.dev_from_var, self.dev_to_var)
        if not f_ym or not t_ym:
            self._export_deviations_excel()
            return
        comp = self.dev_comp_var.get().strip() or "ALL"
        out_p = filedialog.asksaveasfilename(
            title=f"Export Deviations ({f_ym} to {t_ym})",
            initialfile=f"Deviations_{f_ym}_to_{t_ym}_{comp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        y1, m1 = int(f_ym[:4]), int(f_ym[5:7])
        y2, m2 = int(t_ym[:4]), int(t_ym[5:7])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Deviations_Range"
        ws.append(["Month", "Emp ID", "Employee Name", "Company", "Date", "Status", "Days", "Note", "State", "Completed At"])
        cy, cm = y1, m1
        cnt = 0
        dev_mf = self.dev_date_field_var.get() if hasattr(self, "dev_date_field_var") else "Deviation Date"
        dev_f_d, dev_t_d = self._parse_date_range(self.dev_from_var, self.dev_to_var)
        dev_col = "completed_at" if dev_mf == "Completed Date" else "att_date"
        while (cy, cm) <= (y2, m2):
            for d in list_deviations(cy, cm, company_filter=comp):
                dv_s = str(d.get(dev_col) or "")[:10]
                if (dev_f_d or dev_t_d) and (not dv_s or (dev_f_d and dv_s < dev_f_d) or (dev_t_d and dv_s > dev_t_d)):
                    continue
                ws.append([
                    f"{cy:04d}-{cm:02d}", d.get("emp_id", ""), d.get("emp_name", ""), d.get("company", ""),
                    d.get("att_date", ""), d.get("status", ""), d.get("days", ""), d.get("note", ""),
                    d.get("state", ""), d.get("completed_at", ""),
                ])
                cnt += 1
            cm += 1
            if cm > 12:
                cm = 1
                cy += 1
        wb.save(out_p)
        messagebox.showinfo("Deviations Exported", f"Saved {cnt} deviation(s) ({f_ym} to {t_ym}) to:\n{out_p}")

    def _export_comp_off_range_excel(self) -> None:
        import openpyxl
        f_d, t_d = self._parse_date_range(self.co_from_var, self.co_to_var)
        comp = self.co_comp_var.get().strip() or "ALL"
        rows = list_comp_offs(company_filter=comp)
        co_mf = self.co_date_field_var.get() if hasattr(self, "co_date_field_var") else "Earn Date"
        co_col = "expiry_date" if co_mf == "Expiry Date" else ("used_date_a" if co_mf == "Used Date" else "earn_date")
        if f_d or t_d:
            rows = [
                r for r in rows
                if str(r.get(co_col) or "")[:10]
                and (not f_d or str(r.get(co_col) or "")[:10] >= f_d)
                and (not t_d or str(r.get(co_col) or "")[:10] <= t_d)
            ]
        out_p = filedialog.asksaveasfilename(
            title="Export Comp-OFF Register Range (.xlsx)",
            initialfile=f"Comp_Off_{f_d or 'ALL'}_to_{t_d or 'ALL'}_{comp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Comp_Off_Range"
        ws.append(["Emp ID", "Employee Name", "Company", "Earn Date", "Expiry Date", "Earned Qty", "Used Qty", "Available Qty", "Status", "Note"])
        for r in rows:
            ws.append([
                r.get("raw_emp_id") or r.get("emp_id", ""), r.get("emp_name", ""), r.get("company", ""),
                fmt_dmy(str(r.get("earn_date") or "")), fmt_dmy(str(r.get("expiry_date") or "")),
                r.get("earn_qty", 0), r.get("used_qty", 0), r.get("available_qty", 0),
                r.get("status", ""), r.get("note", ""),
            ])
        wb.save(out_p)
        messagebox.showinfo("Comp-OFF Exported", f"Saved {len(rows)} Comp-OFF record(s) to:\n{out_p}")

    def _apply_tree_grid_stripes(self, tree: ttk.Treeview) -> None:
        """Apply fine alternating light row bands to any Treeview while preserving existing semantic tags."""
        if not tree or not tree.winfo_exists():
            return
        even_bg = getattr(self, "_grid_even_bg", "#F1F5F9")
        odd_bg = getattr(self, "_grid_odd_bg", "#FFFFFF")
        tree.tag_configure("_grid_even", background=even_bg)
        tree.tag_configure("_grid_odd", background=odd_bg)
        for idx, iid in enumerate(tree.get_children("")):
            cur_tags = [t for t in tree.item(iid, "tags") if t not in ("_grid_even", "_grid_odd")]
            g_tag = "_grid_even" if (idx % 2 == 1) else "_grid_odd"
            tree.item(iid, tags=(g_tag, *cur_tags))

    def _wire_internship_autocalc(self, hr_vars: dict[str, tk.StringVar]) -> None:
        """Auto-calculate Internship End Date = (DOJ + 2/3/6 months) - 1 day when DOJ or Category changes."""
        v_doj = hr_vars.get("doj")
        v_cat = hr_vars.get("employee_category")
        v_end = hr_vars.get("internship_end_date")
        if not (v_doj and v_cat and v_end):
            return

        def _recalc(*_a) -> None:
            doj_iso = parse_dmy_to_iso(v_doj.get().strip())
            end_iso = calc_internship_end_date(doj_iso, v_cat.get().strip())
            if end_iso:
                v_end.set(fmt_dmy(end_iso))

        v_doj.trace_add("write", _recalc)
        v_cat.trace_add("write", _recalc)

    def _wire_intern_type_and_stipend(
        self,
        v_type: tk.StringVar,
        cb_type: ttk.Combobox,
        lbl_stipend: ttk.Label,
        ent_stipend: ttk.Entry,
        v_stipend: tk.StringVar,
        v_scheme: tk.StringVar,
        hr_vars: dict[str, tk.StringVar],
    ) -> None:
        """Switch Type options to Paid/Unpaid when Intern is selected, and toggle Stipend Amount when Paid."""
        def _is_intern() -> bool:
            for s in (
                v_scheme.get(),
                hr_vars.get("employee_category", tk.StringVar()).get(),
                hr_vars.get("designation", tk.StringVar()).get(),
            ):
                if "intern" in str(s or "").lower():
                    return True
            return False

        def _sync(*_a) -> None:
            intern = _is_intern()
            cur_tp = v_type.get().strip()
            if intern:
                cb_type.configure(values=["Paid", "Unpaid"])
                if cur_tp not in ("Paid", "Unpaid"):
                    v_type.set("Paid")
                    cur_tp = "Paid"
                if cur_tp == "Paid":
                    lbl_stipend.grid()
                    ent_stipend.grid()
                else:
                    lbl_stipend.grid_remove()
                    ent_stipend.grid_remove()
                    v_stipend.set("")
            else:
                cb_type.configure(values=["ESSL", "EFSR", "ESSL+EFSR"])
                if cur_tp in ("Paid", "Unpaid"):
                    v_type.set("ESSL")
                lbl_stipend.grid_remove()
                ent_stipend.grid_remove()

        v_type.trace_add("write", _sync)
        v_scheme.trace_add("write", _sync)
        for fk in ("employee_category", "designation"):
            if fk in hr_vars:
                hr_vars[fk].trace_add("write", _sync)
        _sync()

    def _build_family_details_tab(self, nb: ttk.Notebook, raw_family_str: str, emp_id: str = ""):
        """Create 'Family Details (Up to 7)' tab with Aadhar, PAN, Photo/Aadhar/PAN uploads and return (get_family_str, save_family_docs)."""
        t_fam = ttk.Frame(nb, style="Card.TFrame", padding=8)
        nb.add(t_fam, text="Family Details (Up to 7)")
        ttk.Label(
            t_fam,
            text="Up to 7 family members (Name, Mobile, DOB, Relation, Aadhar No, PAN No + Photo / Aadhar / PAN / Marriage Cert. Uploads):",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 6))

        # Horizontal + Vertical scrollable container so all 10 columns stay crisp and readable
        sc_wrap = ttk.Frame(t_fam, style="Card.TFrame")
        sc_wrap.pack(fill="both", expand=True)
        sc_wrap.rowconfigure(0, weight=1)
        sc_wrap.columnconfigure(0, weight=1)
        cv = tk.Canvas(sc_wrap, bg="#FFFFFF", highlightthickness=0)
        vs = ttk.Scrollbar(sc_wrap, orient="vertical", command=cv.yview)
        hs = ttk.Scrollbar(sc_wrap, orient="horizontal", command=cv.xview)
        cv.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        cv.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        inner = ttk.Frame(cv, style="Card.TFrame")
        cv.create_window((0, 0), window=inner, anchor="nw")
        def _sync_fam(_e=None) -> None:
            cw = max(1, cv.winfo_width())
            ch = max(1, cv.winfo_height())
            rw = max(cw, inner.winfo_reqwidth())
            rh = max(ch, inner.winfo_reqheight())
            cv.configure(scrollregion=(0, 0, rw, rh))
            if inner.winfo_reqheight() <= ch:
                cv.yview_moveto(0.0)
            if inner.winfo_reqwidth() <= cw:
                cv.xview_moveto(0.0)
        inner.bind("<Configure>", _sync_fam)
        cv.bind("<Configure>", _sync_fam)

        hdrs = ("Sr", "Member Name", "Mobile No", "DOB (DD-MMM-YYYY)", "Relation", "Occupation", "Aadhar No (12)", "PAN No (10)", "Photo", "Aadhar Doc", "PAN Doc", "Marriage Cert.")
        for ci, hdr_t in enumerate(hdrs):
            ttk.Label(inner, text=hdr_t, style="Card.TLabel", font=("Segoe UI", 9, "bold")).grid(row=0, column=ci, sticky="w", padx=4, pady=3)

        # Load existing uploaded family docs if emp_id is present
        existing_docs: dict[tuple[int, str], dict] = {}
        if emp_id:
            try:
                for dr in list_hr_employee_documents(emp_id=emp_id):
                    rmk = str(dr.get("remarks") or "")
                    m_idx = re.search(r"Family\s*#(\d+)", rmk, re.I)
                    if m_idx:
                        f_i = int(m_idx.group(1))
                        for dk in ("Photo", "Aadhar", "PAN", "Marriage Cert"):
                            if dk.lower() in rmk.lower():
                                existing_docs.setdefault((f_i, dk), dr)
            except Exception:
                pass

        parsed_fam_rows = parse_family_details_rows(raw_family_str or "", 7)
        fam_rows: list[tuple[tk.StringVar, tk.StringVar, tk.StringVar, tk.StringVar, tk.StringVar, tk.StringVar, tk.StringVar]] = []
        pending_uploads: dict[tuple[int, str], str] = {}
        btn_labels: dict[tuple[int, str], tk.StringVar] = {}

        def _pick_doc(member_idx: int, kind: str) -> None:
            ex = existing_docs.get((member_idx, kind))
            if ex and not pending_uploads.get((member_idx, kind)):
                if messagebox.askyesno(
                    f"Family #{member_idx} {kind}",
                    f"Uploaded: {ex.get('file_name')}\n\nYes = Open existing file\nNo = Upload / Replace new file",
                    parent=nb.winfo_toplevel(),
                ):
                    try:
                        blob_rec = get_hr_employee_document_blob(int(ex["id"]))
                        if blob_rec:
                            tmp_d = Path(tempfile.gettempdir()) / "AttendanceGen_Docs"
                            tmp_d.mkdir(parents=True, exist_ok=True)
                            tmp_p = tmp_d / f"fam_{member_idx}_{kind}_{blob_rec['file_name']}"
                            tmp_p.write_bytes(blob_rec["file_blob"])
                            self._open_path(str(tmp_p))
                    except Exception as _oe:
                        messagebox.showerror("Open Error", str(_oe), parent=nb.winfo_toplevel())
                    return
            ftypes = [("Images & PDFs", "*.jpg *.jpeg *.png *.pdf *.webp"), ("All files", "*.*")]
            fp = filedialog.askopenfilename(
                parent=nb.winfo_toplevel(),
                title=f"Upload Family Member #{member_idx} {kind}",
                filetypes=ftypes,
            )
            if not fp:
                return
            pending_uploads[(member_idx, kind)] = fp
            btn_labels[(member_idx, kind)].set(f"\u2713 {Path(fp).name[:10]}")

        for idx in range(7):
            nm0 = mob0 = dob0 = rel0 = occ0 = aad0 = pan0 = ""
            if idx < len(parsed_fam_rows):
                parts = parsed_fam_rows[idx]
                if len(parts) >= 1:
                    nm0 = parts[0]
                if len(parts) >= 2:
                    mob0 = parts[1]
                if len(parts) >= 3:
                    dob0 = fmt_dmy(parts[2]) or parts[2]
                if len(parts) >= 4:
                    rel0 = parts[3]
                if len(parts) >= 5:
                    aad0 = parts[4]
                if len(parts) >= 6:
                    pan0 = parts[5]
                if len(parts) >= 7:
                    occ0 = parts[6]
            v_nm = tk.StringVar(value=nm0)
            v_mb = tk.StringVar(value=mob0)
            v_db = tk.StringVar(value=dob0)
            v_rl = tk.StringVar(value=rel0)
            v_oc = tk.StringVar(value=occ0)
            v_aa = tk.StringVar(value=aad0)
            v_pn = tk.StringVar(value=pan0)
            fam_rows.append((v_nm, v_mb, v_db, v_rl, v_oc, v_aa, v_pn))
            r_i = idx + 1
            m_no = idx + 1
            ttk.Label(inner, text=f"{m_no}.", style="Card.TLabel").grid(row=r_i, column=0, sticky="w", padx=4, pady=3)
            ttk.Entry(inner, textvariable=v_nm, width=18).grid(row=r_i, column=1, sticky="ew", padx=3, pady=3)
            ttk.Entry(inner, textvariable=v_mb, width=13).grid(row=r_i, column=2, sticky="ew", padx=3, pady=3)
            self._make_date_entry(inner, v_db, width=12).grid(row=r_i, column=3, sticky="ew", padx=3, pady=3)
            self._make_lookup_combo(inner, v_rl, "relation", allow_add=True, width=11).grid(row=r_i, column=4, sticky="ew", padx=3, pady=3)
            ttk.Entry(inner, textvariable=v_oc, width=13).grid(row=r_i, column=5, sticky="ew", padx=3, pady=3)
            ttk.Entry(inner, textvariable=v_aa, width=15).grid(row=r_i, column=6, sticky="ew", padx=3, pady=3)
            ttk.Entry(inner, textvariable=v_pn, width=13).grid(row=r_i, column=7, sticky="ew", padx=3, pady=3)
            for c_off, kind in ((8, "Photo"), (9, "Aadhar"), (10, "PAN"), (11, "Marriage Cert")):
                ex_d = existing_docs.get((m_no, kind))
                lbl_s = f"\u2713 {str(ex_d.get('file_name') or 'Saved')[:10]}" if ex_d else "Upload..."
                bv = tk.StringVar(value=lbl_s)
                btn_labels[(m_no, kind)] = bv
                ttk.Button(
                    inner, textvariable=bv, width=12, style="Secondary.TButton",
                    command=lambda mi=m_no, dk=kind: _pick_doc(mi, dk),
                ).grid(row=r_i, column=c_off, padx=3, pady=3)

        def _get_family_str() -> str:
            out_lines: list[str] = []
            for v_nm, v_mb, v_db, v_rl, v_oc, v_aa, v_pn in fam_rows:
                nm_s = v_nm.get().strip()
                mb_s = v_mb.get().strip()
                db_s = parse_dmy_to_iso(v_db.get().strip()) or v_db.get().strip()
                rl_s = v_rl.get().strip()
                oc_s = v_oc.get().strip()
                aa_s = v_aa.get().strip()
                pn_s = v_pn.get().strip().upper()
                if any((nm_s, mb_s, db_s, rl_s, oc_s, aa_s, pn_s)):
                    out_lines.append(" | ".join((nm_s, mb_s, db_s, rl_s, aa_s, pn_s, oc_s)))
            return " ; ".join(out_lines)

        def _save_family_docs(target_emp_id: str, uname: str = "") -> int:
            saved_cnt = 0
            eid_s = str(target_emp_id or "").strip()
            if not eid_s or not pending_uploads:
                return 0
            today_iso = dt_mod.date.today().isoformat()
            for (m_no, kind), fp in list(pending_uploads.items()):
                mem_nm = fam_rows[m_no - 1][0].get().strip() or f"Member {m_no}"
                try:
                    save_hr_employee_document(
                        emp_id=eid_s,
                        doc_type="KYC / ID Proof" if kind in ("Aadhar", "PAN", "Marriage Cert") else "Other",
                        file_path=fp,
                        doc_date=today_iso,
                        remarks=f"Family #{m_no} ({mem_nm}) - {kind}",
                        uploaded_by=uname,
                    )
                    saved_cnt += 1
                except Exception as _se:
                    log_app_error(f"save_family_doc({eid_s}, #{m_no} {kind})", _se)
            return saved_cnt

        return _get_family_str, _save_family_docs

    def _build_form_details_tab(self, nb: ttk.Notebook, rec: dict[str, object]):
        """Create 'Personal Data Form (Edu/Exp/Refs)' tab covering all Page 1-4 PDF fields."""
        t_fd = ttk.Frame(nb, style="Card.TFrame", padding=6)
        nb.add(t_fd, text="Form Details (Edu/Exp/Refs)")
        wrap = self._make_scrollable_card(t_fd, padding=8)

        def _parse_rows(raw_s: str, n_rows: int, n_cols: int) -> list[list[str]]:
            out: list[list[str]] = []
            for ln in [x.strip() for x in re.split(r"[;\n]+", str(raw_s or "")) if x.strip()][:n_rows]:
                pts = [p.strip() for p in ln.split("|")]
                while len(pts) < n_cols:
                    pts.append("")
                out.append(pts[:n_cols])
            return out

        def _make_grid_section(title: str, cols: list[tuple[str, int]], raw_s: str, n_rows: int):
            lf = ttk.LabelFrame(wrap, text=f" {title} ", padding=6)
            lf.pack(fill="x", pady=(0, 8))
            for ci, (h_t, _) in enumerate(cols):
                ttk.Label(lf, text=h_t, style="Card.TLabel", font=("Segoe UI", 8, "bold")).grid(row=0, column=ci, sticky="w", padx=3, pady=2)
            parsed = _parse_rows(raw_s, n_rows, len(cols))
            vars_grid: list[list[tk.StringVar]] = []
            for ri in range(n_rows):
                row_vs: list[tk.StringVar] = []
                for ci, (_, w_c) in enumerate(cols):
                    v0 = parsed[ri][ci] if ri < len(parsed) else ""
                    sv = tk.StringVar(value=v0)
                    row_vs.append(sv)
                    ttk.Entry(lf, textvariable=sv, width=w_c).grid(row=ri + 1, column=ci, sticky="ew", padx=3, pady=2)
                vars_grid.append(row_vs)
            return vars_grid

        edu_grid = _make_grid_section(
            "Educational Information (Up to 5)",
            [("Course", 14), ("Institute Name", 22), ("Place", 14), ("Year", 8), ("% / Grade", 10)],
            str(rec.get("education_details") or ""), 5,
        )
        prev_grid = _make_grid_section(
            "Previous Employment Details (Up to 5)",
            [("Company Name", 24), ("Designation", 20), ("Years Exp", 10), ("Salary Drawn", 14)],
            str(rec.get("previous_employment") or ""), 5,
        )
        trn_grid = _make_grid_section(
            "Training Program Attended (Up to 5)",
            [("Training Topic", 28), ("Duration", 14), ("Certificate No", 20)],
            str(rec.get("training_details") or ""), 5,
        )

        # References (HR Manager, Reporting Manager, Colleague 1, Colleague 2)
        lf_ref = ttk.LabelFrame(wrap, text=" References (Name, Designation, E-Mail, Contact No) ", padding=6)
        lf_ref.pack(fill="x", pady=(0, 8))
        for ci, h_t in enumerate(("Reference Type", "Name", "Designation", "E-Mail", "Contact No")):
            ttk.Label(lf_ref, text=h_t, style="Card.TLabel", font=("Segoe UI", 8, "bold")).grid(row=0, column=ci, sticky="w", padx=3, pady=2)
        ref_titles = ("HR Manager", "Reporting Manager", "Colleague 1", "Colleague 2")
        parsed_refs = _parse_rows(str(rec.get("reference_details") or ""), 4, 5)
        ref_map: dict[str, list[str]] = {}
        for idx_r, rr in enumerate(parsed_refs):
            k = rr[0] if rr[0] in ref_titles else ref_titles[idx_r]
            ref_map[k] = rr[1:5] if rr[0] in ref_titles else rr[:4]
        ref_vars: list[tuple[str, list[tk.StringVar]]] = []
        for ri, r_title in enumerate(ref_titles, start=1):
            ttk.Label(lf_ref, text=r_title, style="Card.TLabel").grid(row=ri, column=0, sticky="w", padx=3, pady=2)
            vals0 = ref_map.get(r_title, ["", "", "", ""])
            rvs = [tk.StringVar(value=vals0[ci] if ci < len(vals0) else "") for ci in range(4)]
            for ci, w_c in enumerate((16, 15, 20, 14)):
                ttk.Entry(lf_ref, textvariable=rvs[ci], width=w_c).grid(row=ri, column=ci + 1, sticky="ew", padx=3, pady=2)
            ref_vars.append((r_title, rvs))

        # Document Submission Checklist (Page 4)
        lf_chk = ttk.LabelFrame(wrap, text=" Documents Submitted Checklist (Page 4) ", padding=6)
        lf_chk.pack(fill="x", pady=(0, 4))
        chk_items = [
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
        chk_raw = str(rec.get("submitted_docs_checklist") or "").lower()
        chk_vars: list[tuple[str, tk.BooleanVar]] = []
        for idx_c, itm in enumerate(chk_items):
            r_c, c_c = divmod(idx_c, 2)
            is_on = bool(chk_raw and itm.lower().split("[")[0].strip() in chk_raw)
            bv = tk.BooleanVar(value=is_on)
            chk_vars.append((itm, bv))
            ttk.Checkbutton(lf_chk, text=itm, variable=bv, style="Card.TCheckbutton").grid(row=r_c, column=c_c, sticky="w", padx=6, pady=2)

        def _serialize_grid(vg: list[list[tk.StringVar]]) -> str:
            lines = []
            for r_vs in vg:
                vals = [v.get().strip() for v in r_vs]
                if any(vals):
                    lines.append(" | ".join(vals))
            return " ; ".join(lines)

        def _get_form_details() -> dict[str, str]:
            ref_lines = []
            for r_title, rvs in ref_vars:
                vals = [v.get().strip() for v in rvs]
                if any(vals):
                    ref_lines.append(" | ".join([r_title] + vals))
            chk_sel = [itm for itm, bv in chk_vars if bv.get()]
            return {
                "education_details": _serialize_grid(edu_grid),
                "previous_employment": _serialize_grid(prev_grid),
                "training_details": _serialize_grid(trn_grid),
                "reference_details": " ; ".join(ref_lines),
                "submitted_docs_checklist": " ; ".join(chk_sel),
            }

        return _get_form_details

    def _open_internship_alerts_dialog(self) -> None:
        """Show active interns nearing/past Internship End Date and send E-Mail alerts."""
        dlg = tk.Toplevel(self)
        dlg.title("Internship Completion Alerts & E-Mail Notification")
        self._setup_modal_dialog(dlg, width=900, height=500, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        v_days = tk.StringVar(value="30")
        v_to = tk.StringVar(value=str(self.policy.mail_settings.get("hr_to") or ""))
        v_cc = tk.StringVar(value=str(self.policy.mail_settings.get("hr_cc") or ""))
        ttk.Label(top, text="Due Within (Days):", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=v_days, width=5).pack(side="left", padx=(4, 10))
        ttk.Label(top, text="To E-mail(s):", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=v_to, width=28).pack(side="left", padx=(4, 10), fill="x", expand=True)
        ttk.Label(top, text="CC:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=v_cc, width=22).pack(side="left", padx=(4, 8))

        cols = ("eid", "name", "comp", "dept", "cat", "mgr", "doj", "end_dt", "status")
        tr = ttk.Treeview(frm, columns=cols, show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("eid", "Emp ID", 68), ("name", "Intern Name", 170), ("comp", "Company", 70),
            ("dept", "Department", 110), ("cat", "Category", 110), ("mgr", "Reporting Manager", 130),
            ("doj", "DOJ", 88), ("end_dt", "Internship End", 96), ("status", "Status", 105),
        ):
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="center" if c in ("eid", "comp", "doj", "end_dt") else "w")
        tr.pack(fill="both", expand=True)

        items_cache: list[dict[str, object]] = []

        def _load() -> None:
            nonlocal items_cache
            for iid in tr.get_children():
                tr.delete(iid)
            try:
                wd = int(v_days.get().strip() or 30)
            except ValueError:
                wd = 30
            items_cache = get_due_internship_completions(within_days=wd)
            for it in items_cache:
                tr.insert("", "end", values=(
                    it.get("raw_emp_id") or it.get("emp_id", ""),
                    it.get("emp_name_aadhar", ""),
                    it.get("company", ""),
                    it.get("department", ""),
                    it.get("employee_category", ""),
                    it.get("reporting_manager", ""),
                    fmt_dmy(str(it.get("doj") or "")),
                    fmt_dmy(str(it.get("internship_end_date") or "")),
                    it.get("status_label", ""),
                ))
            self._apply_tree_grid_stripes(tr)

        ttk.Button(top, text="Refresh", style="Secondary.TButton", command=_load).pack(side="right")
        _load()

        def _send_mail() -> None:
            to_s = v_to.get().strip()
            if not to_s:
                messagebox.showwarning("Recipient Required", "Enter one or more To E-mail IDs (separate with ; or ,).", parent=dlg)
                return
            if not items_cache:
                messagebox.showinfo("No Due Internships", "No internships are due/overdue within the selected days.", parent=dlg)
                return
            today_s = dt_mod.date.today().strftime("%d-%b-%Y")
            subj = f"Internship Completion Alert ({len(items_cache)} Due/Upcoming) - {today_s}"
            lines = [f"Dear Team,\n\nThe following {len(items_cache)} intern(s) have reached or are approaching their Internship End Date:\n"]
            rows_html = []
            for idx_i, it in enumerate(items_cache, start=1):
                lines.append(
                    f"{idx_i}. {it.get('emp_name_aadhar')} ({it.get('raw_emp_id') or it.get('emp_id')}) | "
                    f"{it.get('company')} | {it.get('employee_category')} | DOJ: {fmt_dmy(str(it.get('doj') or ''))} | "
                    f"End Date: {fmt_dmy(str(it.get('internship_end_date') or ''))} | {it.get('status_label')} | Mgr: {it.get('reporting_manager') or '-'}"
                )
                rows_html.append(
                    f"<tr><td>{idx_i}</td><td>{it.get('raw_emp_id') or it.get('emp_id')}</td>"
                    f"<td><b>{it.get('emp_name_aadhar')}</b></td><td>{it.get('company')}</td>"
                    f"<td>{it.get('employee_category')}</td><td>{it.get('reporting_manager') or '-'}</td>"
                    f"<td>{fmt_dmy(str(it.get('doj') or ''))}</td>"
                    f"<td><b>{fmt_dmy(str(it.get('internship_end_date') or ''))}</b></td>"
                    f"<td>{it.get('status_label')}</td></tr>"
                )
            lines.append("\nPlease initiate completion / extension / conversion formalities.\n\nRegards,\nHR Operations")
            plain = "\n".join(lines)
            html = (
                "<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px'>"
                f"<h3 style='color:#1E3A8A'>Internship Completion Alert ({today_s})</h3>"
                "<p>Dear Team,<br>The following intern(s) are due or approaching their Internship End Date:</p>"
                "<table border='1' cellspacing='0' cellpadding='5' style='border-collapse:collapse;font-size:12px'>"
                "<tr style='background:#1E3A8A;color:#FFFFFF'><th>Sr</th><th>Emp ID</th><th>Name</th><th>Company</th>"
                "<th>Category</th><th>Reporting Mgr</th><th>DOJ</th><th>End Date</th><th>Status</th></tr>"
                + "".join(rows_html)
                + "</table><p>Regards,<br>HR Operations</p></body></html>"
            )
            try:
                send_hr_digest_email(
                    to_emails=to_s, cc_emails=v_cc.get().strip(),
                    subject=subj, plain_body=plain, html_body=html,
                    mode=str(self.policy.mail_settings.get("hr_mail_mode") or "outlook"),
                    smtp_cfg=self.policy.mail_settings, action_key="",
                    mail_kind="internship_completion",
                    actioned_by=str((self.current_user or {}).get("username") or ""),
                )
                self._audit("SENT_MAIL", "Internship Alert", to_s, f"count={len(items_cache)}")
                messagebox.showinfo("Sent", f"Internship completion alert sent to {to_s}.", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Mail Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Send Internship Alert Mail", style="Primary.TButton", command=_send_mail).pack(side="right")

    def _make_date_entry(self, parent: tk.Widget, var: tk.StringVar, width: int = 16) -> ttk.Frame:
        """Create an Entry + Calendar button returning DD-MMM-YYYY."""
        f = ttk.Frame(parent, style="Card.TFrame")
        ttk.Entry(f, textvariable=var, width=width).pack(side="left", fill="x", expand=True)
        ttk.Button(
            f, text="\U0001F4C5", width=3, style="Secondary.TButton",
            command=lambda: self._open_date_picker(f.winfo_toplevel(), var),
        ).pack(side="left", padx=(4, 0))
        return f

    def _open_month_picker(self, owner: tk.Widget, var: tk.StringVar, on_pick=None) -> None:
        """Open a calendar-style Month-Year grid popup returning 'MMM-YYYY' (e.g. 'Dec-2026')."""
        import calendar as _cal
        cur = (var.get() or "").strip()
        try:
            if cur:
                parsed = dt_mod.datetime.strptime(cur, "%b-%Y")
                yr_init = parsed.year
            else:
                yr_init = dt_mod.date.today().year
        except Exception:
            yr_init = dt_mod.date.today().year

        pop = tk.Toplevel(owner)
        pop.title("Select Month & Year")
        pop.transient(owner)
        pop.resizable(False, False)
        pop.configure(bg="#FFFFFF")
        try:
            x = owner.winfo_rootx() + 140
            y = owner.winfo_rooty() + 120
            pop.geometry(f"290x230+{x}+{y}")
        except Exception:
            pop.geometry("290x230")
        pop.grab_set()

        state = {"year": yr_init}
        hdr = tk.Frame(pop, bg="#1E3A8A", pady=6)
        hdr.pack(fill="x")
        lbl_yr = tk.Label(hdr, text=str(state["year"]), bg="#1E3A8A", fg="#FFFFFF", font=("Segoe UI", 11, "bold"))

        def _shift_yr(delta: int) -> None:
            state["year"] += delta
            lbl_yr.configure(text=str(state["year"]))

        tk.Button(hdr, text="\u25C0", bg="#1E3A8A", fg="#FFFFFF", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=lambda: _shift_yr(-1)).pack(side="left", padx=10)
        lbl_yr.pack(side="left", expand=True)
        tk.Button(hdr, text="\u25B6", bg="#1E3A8A", fg="#FFFFFF", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=lambda: _shift_yr(1)).pack(side="right", padx=10)

        grid = tk.Frame(pop, bg="#FFFFFF", padx=10, pady=10)
        grid.pack(fill="both", expand=True)

        def _pick(mo: int) -> None:
            txt = dt_mod.date(state["year"], mo, 1).strftime("%b-%Y")
            var.set(txt)
            pop.destroy()
            if on_pick:
                on_pick()

        for m in range(1, 13):
            r, c = divmod(m - 1, 3)
            b = ttk.Button(grid, text=_cal.month_abbr[m], width=7, style="Secondary.TButton", command=lambda mo=m: _pick(mo))
            b.grid(row=r, column=c, padx=4, pady=4, sticky="ew")
            grid.columnconfigure(c, weight=1)

        bot = tk.Frame(pop, bg="#FFFFFF", padx=10, pady=6)
        bot.pack(fill="x")
        ttk.Button(
            bot, text="This Month", style="Primary.TButton",
            command=lambda: (var.set(dt_mod.date.today().strftime("%b-%Y")), pop.destroy(), on_pick() if on_pick else None),
        ).pack(side="left")
        ttk.Button(
            bot, text="Clear", style="Secondary.TButton",
            command=lambda: (var.set(""), pop.destroy(), on_pick() if on_pick else None),
        ).pack(side="left", padx=(6, 0))
        ttk.Button(bot, text="Close", style="Secondary.TButton", command=pop.destroy).pack(side="right")

    @staticmethod
    def _parse_date_range(from_var: tk.StringVar | None, to_var: tk.StringVar | None) -> tuple[str, str]:
        """Convert From/To date/month StringVars into normalized exact ('YYYY-MM-DD', 'YYYY-MM-DD')."""
        import calendar as _cal

        def _to_iso(val: str, is_end: bool = False) -> str:
            s = (val or "").strip()
            if not s:
                return ""
            iso = parse_dmy_to_iso(s)
            if iso and len(iso) == 10:
                return iso
            for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%d %b %Y", "%d/%b/%Y", "%Y-%m-%d", "%Y/%m/%d"):
                try:
                    d = dt_mod.datetime.strptime(s, fmt)
                    return d.strftime("%Y-%m-%d")
                except ValueError:
                    pass
            for fmt in ("%b-%Y", "%B-%Y", "%Y-%m", "%m/%Y", "%m-%Y", "%b %Y", "%b-%y"):
                try:
                    d = dt_mod.datetime.strptime(s, fmt)
                    last_d = _cal.monthrange(d.year, d.month)[1] if is_end else 1
                    return f"{d.year:04d}-{d.month:02d}-{last_d:02d}"
                except ValueError:
                    pass
            return ""

        f_d = _to_iso(from_var.get() if from_var else "", is_end=False)
        t_d = _to_iso(to_var.get() if to_var else "", is_end=True)
        if f_d and t_d and f_d > t_d:
            f_d, t_d = t_d, f_d
        return f_d, t_d

    @staticmethod
    def _parse_month_range(from_var: tk.StringVar | None, to_var: tk.StringVar | None) -> tuple[str, str]:
        """Convert From/To date or month StringVars into normalized ('YYYY-MM', 'YYYY-MM')."""
        f_d, t_d = AttendanceApp._parse_date_range(from_var, to_var)
        return (f_d[:7] if f_d else ""), (t_d[:7] if t_d else "")

    def _make_month_range_bar(
        self,
        parent: tk.Widget,
        from_var: tk.StringVar,
        to_var: tk.StringVar,
        on_apply=None,
        on_export=None,
        label: str = "Date Range:",
        field_var: tk.StringVar | None = None,
        field_options: list[str] | None = None,
    ) -> ttk.Frame:
        """Reusable compact From/To Calendar Date Range bar (DD-MMM-YYYY) with optional Match-Field selector."""
        bar = ttk.Frame(parent, style="Card.TFrame")
        ttk.Label(bar, text=label, style="Card.TLabel").pack(side="left", padx=(0, 6))
        if field_var is not None and field_options:
            ttk.Label(bar, text="Match:", style="Muted.TLabel").pack(side="left")
            cb_f = ttk.Combobox(bar, textvariable=field_var, values=field_options, state="readonly", width=16)
            cb_f.pack(side="left", padx=(3, 8))
            if on_apply:
                cb_f.bind("<<ComboboxSelected>>", lambda _e: on_apply())
        ttk.Label(bar, text="From:", style="Muted.TLabel").pack(side="left")
        ent_f = ttk.Entry(bar, textvariable=from_var, width=12)
        ent_f.pack(side="left", padx=(3, 2))
        ttk.Button(
            bar, text="\U0001F4C5", width=3, style="Secondary.TButton",
            command=lambda: self._open_date_picker(bar.winfo_toplevel(), from_var, on_pick=on_apply),
        ).pack(side="left", padx=(0, 8))
        ttk.Label(bar, text="To:", style="Muted.TLabel").pack(side="left")
        ent_t = ttk.Entry(bar, textvariable=to_var, width=12)
        ent_t.pack(side="left", padx=(3, 2))
        ttk.Button(
            bar, text="\U0001F4C5", width=3, style="Secondary.TButton",
            command=lambda: self._open_date_picker(bar.winfo_toplevel(), to_var, on_pick=on_apply),
        ).pack(side="left", padx=(0, 8))
        if on_apply:
            ent_f.bind("<Return>", lambda _e: on_apply())
            ent_t.bind("<Return>", lambda _e: on_apply())
            ttk.Button(bar, text="Apply", style="Secondary.TButton", command=on_apply).pack(side="left", padx=(0, 4))
            ttk.Button(
                bar, text="Clear", style="Secondary.TButton",
                command=lambda: (from_var.set(""), to_var.set(""), on_apply()),
            ).pack(side="left", padx=(0, 4))
        if on_export:
            ttk.Button(bar, text="Export Range (.xlsx)", style="Primary.TButton", command=on_export).pack(side="right")
        return bar

    def _make_lookup_combo(
        self,
        parent: tk.Widget,
        var: tk.StringVar,
        category: str,
        extra_defaults: list[str] | None = None,
        allow_add: bool = False,
        width: int = 18,
    ) -> ttk.Frame:
        """Create an editable Combobox populated from DB + Master, with optional '+' button to add new options."""
        f = ttk.Frame(parent, style="Card.TFrame")
        opts = get_hr_lookup_options(category, extra_defaults=extra_defaults)
        cb = ttk.Combobox(f, textvariable=var, values=opts, width=width)
        cb.pack(side="left", fill="x", expand=True)
        self._bind_combobox_partial_search(cb, opts)
        if allow_add:
            def _add_new() -> None:
                from tkinter import simpledialog
                cur_val = var.get().strip()
                new_val = cur_val if (cur_val and cur_val not in opts and not cur_val.startswith("(")) else simpledialog.askstring(
                    f"Add {category.replace('_', ' ').title()}",
                    f"Enter new {category.replace('_', ' ')} name:",
                    parent=f.winfo_toplevel(),
                )
                if not new_val or not str(new_val).strip():
                    return
                nv = str(new_val).strip()
                uname = str((self.current_user or {}).get("username", "") or "")
                add_hr_lookup_value(category, nv, created_by=uname)
                new_opts = get_hr_lookup_options(category, extra_defaults=extra_defaults)
                self._bind_combobox_partial_search(cb, new_opts)
                var.set(nv)
                if category == "scheme" and hasattr(self, "_mst_scheme_cb"):
                    self._mst_scheme_cb["values"] = ["ALL"] + get_hr_lookup_options("scheme", ACTIVE_SCHEMES)
            ttk.Button(f, text="+", width=3, style="Secondary.TButton", command=_add_new).pack(side="left", padx=(4, 0))
        return f

    def _on_root_unmap(self, _event=None) -> None:
        dlg = self._active_modal
        if dlg is not None and dlg.winfo_exists() and self.state() == "iconic":
            try:
                dlg.grab_release()
            except tk.TclError:
                pass

    # ------------------------------------------------------------------
    # Tab 8: Comp-OFF Register (90-day expiry + Dashboard + Auto-utilise)
    # ------------------------------------------------------------------
    def _build_comp_off_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="8. Comp-OFF Register")

        wrap = ttk.Frame(tab, style="Card.TFrame", padding=12)
        wrap.pack(fill="both", expand=True)

        # Dashboard KPI Cards
        kpi_row = ttk.Frame(wrap, style="Card.TFrame")
        kpi_row.pack(fill="x", pady=(0, 8))
        self.co_kpi_vars: dict[str, tk.StringVar] = {}
        kpi_specs = [
            ("alloc", "Total CO Allocated", "#4F46E5", "#EEF2FF"),
            ("cons", "CO Consumed", "#0284C7", "#E0F2FE"),
            ("pend", "Pending (Active)", "#059669", "#ECFDF5"),
            ("exp", "Expired (>90 Days)", "#DC2626", "#FEF2F2"),
        ]
        for k_key, k_title, k_fg, k_bg in kpi_specs:
            card_k = tk.Frame(kpi_row, bg=k_bg, highlightbackground=k_fg, highlightthickness=1, padx=12, pady=6)
            card_k.pack(side="left", fill="x", expand=True, padx=4)
            v_k = tk.StringVar(value="0")
            self.co_kpi_vars[k_key] = v_k
            tk.Label(card_k, text=k_title, bg=k_bg, fg=k_fg, font=("Segoe UI", 8, "bold")).pack(anchor="w")
            tk.Label(card_k, textvariable=v_k, bg=k_bg, fg=k_fg, font=("Segoe UI", 15, "bold")).pack(anchor="w")

        # Manual Entry Box
        add_box = ttk.LabelFrame(wrap, text=" Manual Comp-OFF Entry (90-Day Expiry) ", padding=8)
        add_box.pack(fill="x", pady=(0, 6))
        add_box.columnconfigure(1, weight=1)

        master_map = merged_master(self.policy)
        emp_choices = sorted(
            f"{rec[3]} | {rec[0] or rec[2]} ({rec[5]})"
            for nid, rec in master_map.items()
            if not is_left_id(nid, self.policy)
        )
        self.co_emp_var = tk.StringVar()
        self.co_earn_dt_var = tk.StringVar(value=dt_mod.date.today().isoformat())
        self.co_qty_var = tk.StringVar(value="1")
        self.co_note_var = tk.StringVar()

        ttk.Label(add_box, text="Employee:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        self.co_emp_cb = ttk.Combobox(add_box, textvariable=self.co_emp_var, values=emp_choices, width=26)
        self.co_emp_cb.grid(row=0, column=1, sticky="ew", padx=8, pady=3)
        self._bind_combobox_partial_search(self.co_emp_cb, emp_choices)

        ttk.Label(add_box, text="Earn Date:", style="Card.TLabel").grid(row=0, column=2, sticky="w", padx=(6, 4))
        ttk.Entry(add_box, textvariable=self.co_earn_dt_var, width=11).grid(row=0, column=3, padx=4)

        ttk.Label(add_box, text="CO Qty:", style="Card.TLabel").grid(row=0, column=4, sticky="w", padx=(6, 4))
        ttk.Combobox(add_box, textvariable=self.co_qty_var, values=["0.5", "1", "1.5", "2", "2.5", "3"], width=5).grid(row=0, column=5, padx=4)

        ttk.Label(add_box, text="Note:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(add_box, textvariable=self.co_note_var).grid(row=1, column=1, columnspan=3, sticky="ew", padx=8, pady=3)
        ttk.Button(
            add_box, text="+ Add Comp-OFF", style="Primary.TButton", command=self._add_manual_comp_off,
        ).grid(row=1, column=4, columnspan=2, sticky="e", padx=4, pady=3)

        # Month / Year / Search / Status / Company Filter Bar
        flt = ttk.Frame(wrap, style="Card.TFrame")
        flt.pack(fill="x", pady=(0, 6))
        today = dt_mod.date.today()
        self.co_search_var = tk.StringVar()
        self.co_mo_var = tk.StringVar(value="All")
        self.co_yr_var = tk.StringVar(value=str(today.year))
        self.co_status_var = tk.StringVar(value="All")
        self.co_comp_var = tk.StringVar(value="ALL")

        ttk.Label(flt, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(flt, textvariable=self.co_search_var, width=18).pack(side="left", padx=6)
        self.co_search_var.trace_add("write", lambda *_: self._refresh_co_tree())

        ttk.Label(flt, text="Month:", style="Card.TLabel").pack(side="left", padx=(4, 3))
        cb_mo = ttk.Combobox(
            flt, textvariable=self.co_mo_var, values=["All"] + [str(m) for m in range(1, 13)],
            state="readonly", width=5,
        )
        cb_mo.pack(side="left")
        cb_mo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_co_tree())

        ttk.Label(flt, text="Year:", style="Card.TLabel").pack(side="left", padx=(6, 3))
        yr_vals = ["All"] + [str(y) for y in range(today.year - 1, today.year + 3)]
        cb_yr = ttk.Combobox(flt, textvariable=self.co_yr_var, values=yr_vals, state="readonly", width=6)
        cb_yr.pack(side="left")
        cb_yr.bind("<<ComboboxSelected>>", lambda _e: self._refresh_co_tree())

        ttk.Label(flt, text="Status:", style="Card.TLabel").pack(side="left", padx=(6, 3))
        cb_st = ttk.Combobox(
            flt, textvariable=self.co_status_var, values=["All", "Active", "Expiring <=15d", "Used", "Expired"],
            state="readonly", width=13,
        )
        cb_st.pack(side="left")
        cb_st.bind("<<ComboboxSelected>>", lambda _e: self._refresh_co_tree())
        self.co_from_var = tk.StringVar()
        self.co_to_var = tk.StringVar()
        self.co_date_field_var = tk.StringVar(value="Earn Date")
        self._make_month_range_bar(
            wrap, self.co_from_var, self.co_to_var,
            on_apply=self._refresh_co_tree,
            on_export=self._export_comp_off_range_excel,
            label="Date Range:",
            field_var=self.co_date_field_var,
            field_options=["Earn Date", "Expiry Date", "Used Date"],
        ).pack(fill="x", pady=(0, 6))

        ttk.Label(flt, text="Company:", style="Card.TLabel").pack(side="left", padx=(6, 3))
        cb_cp = ttk.Combobox(
            flt, textvariable=self.co_comp_var, values=get_company_codes(include_all=True),
            state="readonly", width=8,
        )
        self._register_company_cb(cb_cp, include_all=True)
        cb_cp.pack(side="left")
        cb_cp.bind("<<ComboboxSelected>>", lambda _e: self._refresh_co_tree())

        # Action Bar: Target Finalised Attendance + Auto-Utilise + Import/Download (pinned bottom)
        act = ttk.LabelFrame(wrap, text=" Target: Finalised Attendance & Reports ", padding=8)
        act.pack(side="bottom", fill="x", pady=(6, 0))
        act.columnconfigure(1, weight=1)

        self.co_fin_var = tk.StringVar()
        self.co_inc_leave_var = tk.BooleanVar(value=True)

        ttk.Label(act, text="Finalised Attendance (.xlsx/.xlsm):", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(act, textvariable=self.co_fin_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(
            act, text="Browse...", style="Secondary.TButton",
            command=self._pick_co_fin,
        ).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(
            act, text="Select Pending CO Dates...", style="Secondary.TButton",
            command=self._open_pending_co_selector,
        ).grid(row=0, column=3, padx=4)
        self.co_util_btn = ttk.Button(
            act, text="Auto-Utilise All Pending CO", style="Primary.TButton", command=self._run_auto_utilise_co,
        )
        self.co_util_btn.grid(row=0, column=4, padx=(4, 0))

        btn_row = ttk.Frame(act, style="Card.TFrame")
        btn_row.grid(row=1, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        ttk.Button(
            btn_row, text="Import Comp-OFF Excel (.xlsx)", style="Secondary.TButton", command=self._import_co_excel,
        ).pack(side="left")
        ttk.Button(
            btn_row, text="Delete Checked", style="Danger.TButton", command=self._delete_selected_comp_offs,
        ).pack(side="left", padx=8)
        ttk.Button(
            btn_row, text="Rollback Sheet", style="Secondary.TButton",
            command=lambda: self._rollback_sheet(self.co_fin_var, self._refresh_co_tree),
        ).pack(side="left")

        btn_row2 = ttk.Frame(act, style="Card.TFrame")
        btn_row2.grid(row=2, column=0, columnspan=5, sticky="ew", pady=(6, 0))
        ttk.Button(
            btn_row2, text="Download Individual CO (.xlsx)", style="Secondary.TButton",
            command=self._download_individual_co_report,
        ).pack(side="left")
        ttk.Button(
            btn_row2, text="Download All Records & Summary (.xlsx)", style="Primary.TButton",
            command=self._download_co_report,
        ).pack(side="left", padx=(8, 0))

        # Sub-notebook: Dashboard Summary vs Grant Register
        co_nb = ttk.Notebook(wrap)
        co_nb.pack(fill="both", expand=True, pady=2)

        # Sub-tab 1: Employee-wise Dashboard
        dash_tab = ttk.Frame(co_nb, style="Card.TFrame")
        co_nb.add(dash_tab, text="Dashboard (Employee-wise)")
        d_cols = ("sr", "id", "comp", "scheme", "name", "alloc", "cons", "pend", "exp", "util")
        self.co_dash_tree = ttk.Treeview(dash_tab, columns=d_cols, show="headings", selectmode="browse", style="Modern.Treeview", height=5)
        for col, title, w, anc in (
            ("sr", "Sr", 45, "center"),
            ("id", "Emp ID", 80, "center"),
            ("comp", "Company", 75, "center"),
            ("scheme", "Scheme", 75, "center"),
            ("name", "Employee Name", 200, "w"),
            ("alloc", "Total Allocated", 110, "center"),
            ("cons", "CO Consumed", 105, "center"),
            ("pend", "Pending (Active)", 115, "center"),
            ("exp", "Expired", 85, "center"),
            ("util", "Utilised %", 90, "center"),
        ):
            self.co_dash_tree.heading(col, text=title)
            self.co_dash_tree.column(col, width=w, anchor=anc, stretch=(col == "name"))
        self.co_dash_tree.tag_configure("odd", background="#F8FAFC")
        self.co_dash_tree.tag_configure("even", background="#FFFFFF")
        dash_tab.rowconfigure(0, weight=1)
        dash_tab.columnconfigure(0, weight=1)
        dsb = ttk.Scrollbar(dash_tab, orient="vertical", command=self.co_dash_tree.yview)
        dsb_x = ttk.Scrollbar(dash_tab, orient="horizontal", command=self.co_dash_tree.xview)
        self.co_dash_tree.configure(yscrollcommand=dsb.set, xscrollcommand=dsb_x.set)
        self.co_dash_tree.grid(row=0, column=0, sticky="nsew")
        dsb.grid(row=0, column=1, sticky="ns")
        dsb_x.grid(row=1, column=0, sticky="ew")

        # Sub-tab 2: Individual Grant Register (with Checkboxes for single/multiple delete)
        reg_tab = ttk.Frame(co_nb, style="Card.TFrame")
        co_nb.add(reg_tab, text="CO Register (All Grants)")
        cols = ("sel", "sr", "id", "comp", "scheme", "name", "earn_dt", "exp_dt", "earn_q", "used_a", "used_b", "used_q", "avail_q", "status")
        self.co_tree = ttk.Treeview(reg_tab, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview", height=5)
        for col, title, w, anc in (
            ("sel", CHECK_OFF, 34, "center"),
            ("sr", "Sr", 38, "center"),
            ("id", "Emp ID", 68, "center"),
            ("comp", "Comp", 56, "center"),
            ("scheme", "Scheme", 68, "center"),
            ("name", "Employee Name", 155, "w"),
            ("earn_dt", "Earn Date", 88, "center"),
            ("exp_dt", "Expiry Date", 88, "center"),
            ("earn_q", "Earn", 50, "center"),
            ("used_a", "Used A", 88, "center"),
            ("used_b", "Used B", 88, "center"),
            ("used_q", "Used", 50, "center"),
            ("avail_q", "Avail", 50, "center"),
            ("status", "Status", 68, "center"),
        ):
            self.co_tree.heading(col, text=title)
            self.co_tree.column(col, width=w, anchor=anc, stretch=(col == "name"))

        self.co_tree.tag_configure("Active", background="#ECFDF5", foreground="#065F46")
        self.co_tree.tag_configure("Used", background="#EFF6FF", foreground="#1E3A8A")
        self.co_tree.tag_configure("Expired", background="#FEF2F2", foreground="#991B1B")

        reg_tab.rowconfigure(0, weight=1)
        reg_tab.columnconfigure(0, weight=1)
        sb = ttk.Scrollbar(reg_tab, orient="vertical", command=self.co_tree.yview)
        sb_x = ttk.Scrollbar(reg_tab, orient="horizontal", command=self.co_tree.xview)
        self.co_tree.configure(yscrollcommand=sb.set, xscrollcommand=sb_x.set)
        self.co_tree.grid(row=0, column=0, sticky="nsew")
        self.co_tree.bind("<Button-1>", self._on_co_tree_click)
        sb.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        self._refresh_co_tree()

    def _co_month_year_filter(self) -> tuple[int | None, int | None]:
        mo_s = self.co_mo_var.get().strip()
        yr_s = self.co_yr_var.get().strip()
        mo = int(mo_s) if mo_s.isdigit() and 1 <= int(mo_s) <= 12 else None
        yr = int(yr_s) if yr_s.isdigit() and int(yr_s) >= 2000 else None
        return mo, yr

    def _pick_co_fin(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Target Finalised Attendance File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.co_fin_var.set(path)
            self._sync_last_session(finalised=path)

    def _refresh_co_tree(self) -> None:
        mo, yr = self._co_month_year_filter()
        for iid in self.co_tree.get_children():
            self.co_tree.delete(iid)
        for iid in self.co_dash_tree.get_children():
            self.co_dash_tree.delete(iid)

        co_f_d, co_t_d = self._parse_date_range(getattr(self, "co_from_var", None), getattr(self, "co_to_var", None))
        if co_f_d or co_t_d:
            co_mf = self.co_date_field_var.get() if hasattr(self, "co_date_field_var") else "Earn Date"
            co_col = "expiry_date" if co_mf == "Expiry Date" else ("used_date_a" if co_mf == "Used Date" else "earn_date")
            rows = list_comp_offs(
                status_filter=self.co_status_var.get(),
                company_filter=self.co_comp_var.get(),
                month=None,
                year=None,
            )
            rows = [
                r for r in rows
                if str(r.get(co_col) or "")[:10]
                and (not co_f_d or str(r.get(co_col) or "")[:10] >= co_f_d)
                and (not co_t_d or str(r.get(co_col) or "")[:10] <= co_t_d)
            ]
        else:
            rows = list_comp_offs(
                status_filter=self.co_status_var.get(),
                company_filter=self.co_comp_var.get(),
                month=mo,
                year=yr,
            )
        mst = merged_master(self.policy)
        term = self.co_search_var.get().strip().lower().split()
        soon_iso = (dt_mod.date.today() + dt_mod.timedelta(days=15)).isoformat()
        sr = 0
        for r in rows:
            rec_m = mst.get(norm_id(r["raw_emp_id"]))
            scheme_disp = (rec_m[9] if rec_m else "") or ""
            hay = f"{r['raw_emp_id']} {r['company']} {scheme_disp} {r['emp_name']} {r['earn_date']} {r['status']}".lower()
            if term and not all(t in hay for t in term):
                continue
            sr += 1
            cid = int(r["id"])
            chk = CHECK_ON if cid in self.co_checked_ids else CHECK_OFF
            row_tag = "ExpiringSoon" if (r["status"] == "Active" and str(r["expiry_date"]) <= soon_iso) else str(r["status"])
            self.co_tree.insert(
                "", "end", iid=str(cid),
                values=(
                    chk, sr, r["raw_emp_id"], r["company"], scheme_disp or "-", r["emp_name"],
                    r["earn_date"], r["expiry_date"], f"{r['earn_qty']:g}",
                    r["used_date_a"], r["used_date_b"], f"{r['used_qty']:g}",
                    f"{r['available_qty']:g}", r["status"],
                ),
                tags=(row_tag,),
            )

        summary = get_comp_off_summary(company_filter=self.co_comp_var.get(), month=mo, year=yr)
        tot_a = tot_c = tot_p = tot_e = 0.0
        dsr = 0
        for s in summary:
            rec_s = mst.get(norm_id(s["raw_emp_id"]))
            scheme_s = (rec_s[9] if rec_s else "") or ""
            hay_s = f"{s['raw_emp_id']} {s['company']} {scheme_s} {s['emp_name']}".lower()
            if term and not all(t in hay_s for t in term):
                continue
            dsr += 1
            al = float(s["total_allocated"])
            co = float(s["consumed"])
            pe = float(s["pending"])
            ex = float(s["expired"])
            tot_a += al
            tot_c += co
            tot_p += pe
            tot_e += ex
            pct = f"{(co / al * 100.0):.0f}%" if al > 0 else "0%"
            tag = "odd" if dsr % 2 else "even"
            self.co_dash_tree.insert(
                "", "end", iid=str(s["emp_id"]),
                values=(dsr, s["raw_emp_id"], s["company"], scheme_s or "-", s["emp_name"], f"{al:g}", f"{co:g}", f"{pe:g}", f"{ex:g}", pct),
                tags=(tag,),
            )

        self.co_kpi_vars["alloc"].set(f"{tot_a:g}")
        self.co_kpi_vars["cons"].set(f"{tot_c:g}")
        self.co_kpi_vars["pend"].set(f"{tot_p:g}")
        self.co_kpi_vars["exp"].set(f"{tot_e:g}")
        self._autofit_tree_columns(self.co_tree)
        self._autofit_tree_columns(self.co_dash_tree)

    def _add_manual_comp_off(self) -> None:
        emp_txt = self.co_emp_var.get().strip()
        if not emp_txt:
            messagebox.showwarning("Missing Employee", "Please select an employee.")
            return
        raw_id = emp_txt.split("|", 1)[0].strip()
        nid = norm_id(raw_id)
        rec = merged_master(self.policy).get(nid)
        if not rec:
            messagebox.showwarning("Unknown Employee", f"Employee ID '{raw_id}' not found in Master.")
            return
        try:
            ed = dt_mod.date.fromisoformat(self.co_earn_dt_var.get().strip()[:10]).isoformat()
            qty = float(self.co_qty_var.get().strip())
            if qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid Input", "Enter a valid Earn Date (YYYY-MM-DD) and CO Qty > 0.")
            return

        add_comp_off(
            emp_id=nid, raw_emp_id=rec[3], company=rec[5], emp_name=rec[0] or rec[2],
            earn_date=ed, earn_qty=qty, note=self.co_note_var.get(),
        )
        self.co_note_var.set("")
        self._refresh_co_tree()
        self._log(f"Added Comp-OFF: {rec[3]} ({rec[0]}) +{qty:g}d on {ed} (90-day expiry).")

    def _on_co_tree_click(self, event) -> str | None:
        region = self.co_tree.identify("region", event.x, event.y)
        if region == "heading" and self.co_tree.identify_column(event.x) == "#1":
            items = self.co_tree.get_children()
            all_on = items and all(self.co_tree.item(i, "values")[0] == CHECK_ON for i in items)
            self._toggle_all_co(not all_on)
            return "break"
        iid = self.co_tree.identify_row(event.y)
        if not iid:
            return None
        if self.co_tree.identify_column(event.x) == "#1":
            vals = list(self.co_tree.item(iid, "values"))
            cid = int(iid)
            if cid in self.co_checked_ids:
                self.co_checked_ids.discard(cid)
                vals[0] = CHECK_OFF
            else:
                self.co_checked_ids.add(cid)
                vals[0] = CHECK_ON
            self.co_tree.item(iid, values=vals)
            self.co_tree.selection_set(iid)
            return "break"
        return None

    def _toggle_all_co(self, state: bool) -> None:
        for iid in self.co_tree.get_children():
            vals = list(self.co_tree.item(iid, "values"))
            cid = int(iid)
            if state:
                self.co_checked_ids.add(cid)
                vals[0] = CHECK_ON
            else:
                self.co_checked_ids.discard(cid)
                vals[0] = CHECK_OFF
            self.co_tree.item(iid, values=vals)

    def _delete_selected_comp_offs(self) -> None:
        sel = sorted(self.co_checked_ids)
        if not sel and self.co_tree.selection():
            sel = [int(i) for i in self.co_tree.selection()]
        if not sel:
            messagebox.showinfo("No Selection", "Check one or more rows in 'CO Register (All Grants)' to delete.")
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete {len(sel)} checked Comp-OFF record(s)?"):
            return
        delete_comp_offs(sel)
        for cid in sel:
            self.co_checked_ids.discard(cid)
        self._refresh_co_tree()

    def _open_pending_co_selector(self) -> None:
        fin = self.co_fin_var.get().strip()
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Please select a valid Finalised Attendance (.xlsx/.xlsm) file first.")
            return
        try:
            targets = scan_pending_comp_off_targets(fin, self.policy)
        except Exception as exc:
            messagebox.showerror("Error", self._friendly_error(exc))
            return
        if not targets:
            messagebox.showinfo(
                "No Eligible Dates",
                "No eligible non-sandwich dates (L / A / HD / WFH / LWP) found for employees with Pending CO.",
            )
            return

        dlg = tk.Toplevel(self)
        dlg.title("Select Pending CO Dates to Utilise")
        dlg.geometry("920x520")
        dlg.configure(bg=BG_CARD)
        self._setup_modal_dialog(dlg)

        wrap = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        wrap.pack(fill="both", expand=True)

        ttk.Label(
            wrap,
            text="Check the employee dates to apply Pending CO (applicable only for L/A/HD/WFH/LWP; WO/PH sandwich days excluded):",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        cols = ("sel", "id", "comp", "name", "date", "st", "avail", "earn", "exp")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview")
        for col, title, w, anc in (
            ("sel", CHECK_OFF, 36, "center"),
            ("id", "Emp ID", 70, "center"),
            ("comp", "Comp", 60, "center"),
            ("name", "Employee Name", 190, "w"),
            ("date", "Eligible Date", 96, "center"),
            ("st", "Status", 65, "center"),
            ("avail", "Avail CO", 70, "center"),
            ("earn", "Earn Date(s)", 120, "center"),
            ("exp", "Expiry Date(s)", 120, "center"),
        ):
            tree.heading(col, text=title)
            tree.column(col, width=w, anchor=anc, stretch=(col == "name"))

        checked_keys: set[tuple[str, str]] = set()
        key_by_iid: dict[str, tuple[str, str]] = {}
        for idx, t in enumerate(targets):
            iid = str(idx)
            k_pair = (str(t["emp_id"]), str(t["att_date"]))
            key_by_iid[iid] = k_pair
            checked_keys.add(k_pair)
            tree.insert(
                "", "end", iid=iid,
                values=(
                    CHECK_ON, t["raw_emp_id"], t["company"], t["emp_name"],
                    t["att_date"], t["status"], f"{t['available_co']:g}",
                    t["earn_dates"], t["exp_dates"],
                ),
            )

        sb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        def toggle_all(state: bool) -> None:
            for iid in tree.get_children():
                vals = list(tree.item(iid, "values"))
                kp = key_by_iid[iid]
                if state:
                    checked_keys.add(kp)
                    vals[0] = CHECK_ON
                else:
                    checked_keys.discard(kp)
                    vals[0] = CHECK_OFF
                tree.item(iid, values=vals)

        def on_click(event) -> str | None:
            reg = tree.identify("region", event.x, event.y)
            if reg == "heading" and tree.identify_column(event.x) == "#1":
                items = tree.get_children()
                all_on = items and all(tree.item(i, "values")[0] == CHECK_ON for i in items)
                toggle_all(not all_on)
                return "break"
            iid = tree.identify_row(event.y)
            if iid and tree.identify_column(event.x) == "#1":
                vals = list(tree.item(iid, "values"))
                kp = key_by_iid[iid]
                if kp in checked_keys:
                    checked_keys.discard(kp)
                    vals[0] = CHECK_OFF
                else:
                    checked_keys.add(kp)
                    vals[0] = CHECK_ON
                tree.item(iid, values=vals)
                return "break"
            return None

        tree.bind("<Button-1>", on_click)

        bot = ttk.Frame(dlg, style="Card.TFrame", padding=(12, 6, 12, 12))
        bot.pack(fill="x")
        ttk.Button(bot, text="Select All", style="Secondary.TButton", command=lambda: toggle_all(True)).pack(side="left")
        ttk.Button(bot, text="Clear All", style="Secondary.TButton", command=lambda: toggle_all(False)).pack(side="left", padx=6)

        def apply_checked() -> None:
            if not checked_keys:
                messagebox.showwarning("No Dates Selected", "Please check at least one date to apply.", parent=dlg)
                return
            try:
                res = auto_utilise_comp_offs(
                    fin, self.policy, include_leave=True,
                    selected_dates=set(checked_keys), log_cb=self._log,
                )
                self._refresh_co_tree()
                messagebox.showinfo(
                    "Comp-OFF Utilised",
                    f"Updated {res['cells_updated']} cell(s) across {res['employees_updated']} employee(s).\n"
                    f"Total CO Consumed: {res['qty_consumed']} day(s)\n"
                    f"Backup saved: {res['backup_path']}",
                    parent=dlg,
                )
                dlg.destroy()
            except Exception as exc:
                messagebox.showerror("Error", str(exc), parent=dlg)

        ttk.Button(bot, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        ttk.Button(bot, text="Apply Selected CO to Finalised", style="Primary.TButton", command=apply_checked).pack(side="right", padx=8)

    def _import_co_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Import Comp-OFF Register Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            res = import_comp_off_excel(path, self.policy, log_cb=self._log)
            self._refresh_co_tree()
            messagebox.showinfo(
                "Import Complete",
                f"Imported: {res['imported']}\nDuplicates skipped: {res['skipped_dup']}\nInvalid skipped: {res['skipped_bad']}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _run_auto_utilise_co(self) -> None:
        fin = self.co_fin_var.get().strip()
        if not fin or not os.path.exists(fin):
            messagebox.showwarning("Missing File", "Please select a valid Finalised Attendance (.xlsx/.xlsm) file.")
            return
        self.co_util_btn.configure(state="disabled")
        self._set_busy(True, "Auto-utilising pending Comp-OFFs...")

        def worker() -> None:
            try:
                res = auto_utilise_comp_offs(
                    fin, self.policy, include_leave=bool(self.co_inc_leave_var.get()), log_cb=self._log,
                )
                self.after(0, self._refresh_co_tree)
                self.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Comp-OFF Auto-Utilised",
                        f"Updated {res['cells_updated']} cell(s) across {res['employees_updated']} employee(s).\n"
                        f"Total CO Consumed: {res['qty_consumed']} day(s)\n"
                        f"Backup saved: {res['backup_path']}",
                    ),
                )
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                err_msg = self._friendly_error(exc)
                self.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
            finally:
                self._set_busy(False, "Ready")
                self.after(0, lambda: self.co_util_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _download_co_report(self) -> None:
        mo, yr = self._co_month_year_filter()
        tag = f"{yr or 'ALL'}_{mo:02d}" if (mo and yr) else (f"{yr}" if yr else "ALL")
        out = filedialog.asksaveasfilename(
            title="Save Comp-OFF Register & Summary",
            initialfile=f"Comp_Off_Register_{tag}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out:
            return
        try:
            res = export_comp_off_report(
                out, company_filter=self.co_comp_var.get(), month=mo, year=yr,
            )
            messagebox.showinfo(
                "Export Complete",
                f"Exported {res['records']} record(s) across {res['employees']} employee(s).\n"
                f"Total Allocated: {res['total_allocated']} | Consumed: {res['consumed']} | "
                f"Pending: {res['pending']} | Expired: {res['expired']}\n\nSaved to:\n{res['out_path']}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _download_individual_co_report(self) -> None:
        raw_id = ""
        sel_dash = self.co_dash_tree.selection()
        sel_reg = self.co_tree.selection()
        if sel_dash:
            raw_id = str(self.co_dash_tree.item(sel_dash[0], "values")[1])
        elif sel_reg:
            raw_id = str(self.co_tree.item(sel_reg[0], "values")[2])
        elif self.co_emp_var.get().strip():
            raw_id = self.co_emp_var.get().strip().split("|", 1)[0].strip()

        if not raw_id:
            messagebox.showwarning(
                "Select Employee",
                "Please select an employee row in the Dashboard/Register or pick one in the Employee dropdown.",
            )
            return

        mo, yr = self._co_month_year_filter()
        tag = f"{yr or 'ALL'}_{mo:02d}" if (mo and yr) else (f"{yr}" if yr else "ALL")
        out = filedialog.asksaveasfilename(
            title=f"Save Individual Comp-OFF Register ({raw_id})",
            initialfile=f"Comp_Off_{raw_id}_{tag}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out:
            return
        try:
            res = export_comp_off_report(
                out, company_filter="ALL", emp_id=raw_id, month=mo, year=yr,
            )
            messagebox.showinfo(
                "Individual Export Complete",
                f"Employee ID: {raw_id}\nRecords: {res['records']}\n"
                f"Allocated: {res['total_allocated']} | Consumed: {res['consumed']} | "
                f"Pending: {res['pending']} | Expired: {res['expired']}\n\nSaved to:\n{res['out_path']}",
            )
        except Exception as exc:
            self._log(f"ERROR: {exc}")
            messagebox.showerror("Error", self._friendly_error(exc))

    def _on_root_map(self, _event=None) -> None:
        dlg = self._active_modal
        if dlg is not None and dlg.winfo_exists() and self.state() != "iconic":
            try:
                dlg.deiconify()
                dlg.lift()
                dlg.grab_set()
                dlg.focus_force()
            except tk.TclError:
                pass

    @staticmethod
    def _bind_combobox_partial_search(cb: ttk.Combobox, all_values: list[str]) -> None:
        """Filter a ttk.Combobox's dropdown values live as the user types partial ID or name."""
        cb._all_search_values = list(all_values)  # type: ignore[attr-defined]
        cb.configure(values=cb._all_search_values)  # type: ignore[attr-defined]
        if getattr(cb, "_partial_search_bound", False):
            return
        cb._partial_search_bound = True  # type: ignore[attr-defined]

        def on_key(event=None) -> None:
            if event is not None and event.keysym in ("Up", "Down", "Left", "Right", "Return", "Escape", "Tab", "Shift_L", "Shift_R", "Control_L", "Control_R"):
                return
            master_vals: list[str] = getattr(cb, "_all_search_values", [])
            typed = cb.get().strip().lower()
            if not typed or typed == "all":
                cb.configure(values=master_vals)
                return
            tokens = typed.split()
            filtered = [v for v in master_vals if all(t in v.lower() for t in tokens)]
            cb.configure(values=filtered if filtered else master_vals)

        cb.bind("<KeyRelease>", on_key)
        cb.bind("<FocusIn>", lambda _e: on_key())

    # ------------------------------------------------------------------
    # v3.0 Features: Shared DB, Portal Sync, Month Lock, Statement, Mail Log, Update Check
    # ------------------------------------------------------------------
    def _set_shared_db_folder(self) -> None:
        folder = filedialog.askdirectory(
            title="Select Shared Database Folder (Nextcloud / OneDrive / Network)",
            initialdir=str(get_db_dir_setting()),
        )
        if not folder:
            return
        new_db = set_db_dir_setting(Path(folder), migrate=True)
        self.db_path_lbl_var.set(f"Active DB: {new_db}")
        self._refresh_kpi_cards()
        self._refresh_co_tree()
        self._refresh_deviations_tree()
        messagebox.showinfo("Shared DB Active", f"Database switched to:\n{new_db}")

    def _reset_local_db_folder(self) -> None:
        new_db = set_db_dir_setting(None, migrate=True)
        self.db_path_lbl_var.set(f"Active DB: {new_db}")
        self._refresh_kpi_cards()
        self._refresh_co_tree()
        self._refresh_deviations_tree()
        messagebox.showinfo("Local DB Active", f"Database switched back to local:\n{new_db}")

    def _export_db_zip(self) -> None:
        out_p = filedialog.asksaveasfilename(
            title="Export Full DB & Config Backup",
            initialfile=f"AttendanceGen_Backup_{dt_mod.date.today().isoformat()}.zip",
            defaultextension=".zip",
            filetypes=[("ZIP archive", "*.zip")],
        )
        if not out_p:
            return
        try:
            export_db_bundle(Path(out_p))
            messagebox.showinfo("Backup Saved", f"Full DB & config backup saved to:\n{out_p}")
        except Exception as exc:
            messagebox.showerror("Backup Error", str(exc))

    def _import_db_zip(self) -> None:
        in_p = filedialog.askopenfilename(
            title="Import DB Backup (.zip)",
            filetypes=[("ZIP archive", "*.zip")],
        )
        if not in_p:
            return
        if not messagebox.askyesno("Confirm Restore", "Overwrite current database & config from this backup?"):
            return
        try:
            restored = import_db_bundle(Path(in_p))
            self.policy = load_config()
            self._refresh_settings_lists()
            self._refresh_master_tree()
            self._refresh_co_tree()
            self._refresh_deviations_tree()
            self._refresh_kpi_cards()
            messagebox.showinfo("Restore Complete", f"Restored: {', '.join(restored) or 'Nothing'}")
        except Exception as exc:
            messagebox.showerror("Restore Error", str(exc))

    def _open_efsr_portal_sync_dialog(self, vars_map: dict[str, tk.StringVar], on_att=None) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("EFSR Portal Sync")
        self._setup_modal_dialog(dlg, width=540, height=290)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        url_var = tk.StringVar(value="https://efsr.iam-kiam.com")
        tok_var = tk.StringVar()
        today = dt_mod.date.today()
        mo_var = tk.StringVar(value=str(today.month))
        yr_var = tk.StringVar(value=str(today.year))

        ttk.Label(frm, text="Portal URL:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=url_var).grid(row=0, column=1, columnspan=2, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Bearer Token / Cookie:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=tok_var, show="*").grid(row=1, column=1, columnspan=2, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Month / Year:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        my_f = ttk.Frame(frm, style="Card.TFrame")
        my_f.grid(row=2, column=1, sticky="w", padx=6, pady=4)
        ttk.Entry(my_f, textvariable=mo_var, width=5).pack(side="left", padx=(0, 6))
        ttk.Entry(my_f, textvariable=yr_var, width=7).pack(side="left")

        ttk.Label(
            frm,
            text="Tip: You can open the EFSR Portal in your browser, export the 5 reports, or paste your API Bearer/Cookie token to auto-fetch.",
            style="Muted.TLabel", wraplength=490,
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 10))

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=4, column=0, columnspan=3, sticky="ew")
        ttk.Button(
            btns, text="Open Portal in Browser", style="Secondary.TButton",
            command=lambda: webbrowser.open(f"{url_var.get().strip().rstrip('/')}/attendance?clientId=0"),
        ).pack(side="left")

        def _do_fetch() -> None:
            try:
                mo_i, yr_i = int(mo_var.get().strip()), int(yr_var.get().strip())
            except ValueError:
                messagebox.showwarning("Invalid Date", "Enter numeric Month and Year.", parent=dlg)
                return
            cache_dir = Path(db_path()).parent / "efsr_cache" / f"{yr_i}-{mo_i:02d}"
            res = fetch_efsr_from_portal(url_var.get(), tok_var.get(), str(cache_dir), mo_i, yr_i)
            dl = res["downloaded"]
            for k, p in dl.items():
                if k in vars_map:
                    vars_map[k].set(p)
            if "attendance" in dl and on_att:
                on_att(dl["attendance"])
            self._sync_last_session(efsr_map=vars_map)
            if dl:
                messagebox.showinfo("EFSR Sync", f"Downloaded {len(dl)}/5 file(s) to:\n{cache_dir}", parent=dlg)
                dlg.destroy()
            else:
                messagebox.showwarning(
                    "Portal Sync",
                    "Could not auto-download Excel files directly:\n\n" + "\n".join(res["errors"][:5])
                    + "\n\nUse 'Open Portal in Browser' and then 'Auto-Detect from Folder...'.",
                    parent=dlg,
                )

        ttk.Button(btns, text="Fetch Reports", style="Primary.TButton", command=_do_fetch).pack(side="right")

    def _open_month_lock_dialog(self, def_mo: str = "", def_yr: str = "") -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Month Payroll Lock")
        self._setup_modal_dialog(dlg, width=520, height=340)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        today = dt_mod.date.today()
        mo_v = tk.StringVar(value=def_mo.strip() or str(today.month))
        yr_v = tk.StringVar(value=def_yr.strip() or str(today.year))
        note_v = tk.StringVar()
        ttk.Label(top, text="Month:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=mo_v, width=4).pack(side="left", padx=4)
        ttk.Label(top, text="Year:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=yr_v, width=6).pack(side="left", padx=4)
        ttk.Label(top, text="Note:", style="Card.TLabel").pack(side="left", padx=(6, 4))
        ttk.Entry(top, textvariable=note_v, width=18).pack(side="left", fill="x", expand=True)

        tr = ttk.Treeview(frm, columns=("ym", "by", "at", "note"), show="headings", style="Modern.Treeview", height=7)
        for col, ttl, w in (("ym", "Month", 80), ("by", "Locked By", 100), ("at", "Locked At", 145), ("note", "Note", 150)):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, minwidth=w, anchor="w", stretch=False)
        tr.pack(fill="both", expand=True, pady=6)

        def _reload() -> None:
            for i in tr.get_children():
                tr.delete(i)
            for r in list_locked_months():
                tr.insert("", "end", values=(f"{int(r['month']):02d}/{int(r['year'])}", r["locked_by"], r["locked_at"], r["note"]))

        def _lock() -> None:
            try:
                yr_i, mo_i = int(yr_v.get()), int(mo_v.get())
                lock_month(yr_i, mo_i, note=note_v.get())
                self._audit("LOCKED", "Month Lock", f"{mo_i:02d}/{yr_i}", note_v.get())
                _reload()
            except ValueError:
                messagebox.showwarning("Invalid", "Enter valid Month & Year.", parent=dlg)

        def _unlock() -> None:
            try:
                yr_i, mo_i = int(yr_v.get()), int(mo_v.get())
                if unlock_month(yr_i, mo_i):
                    self._audit("UNLOCKED", "Month Lock", f"{mo_i:02d}/{yr_i}", "")
                _reload()
            except ValueError:
                messagebox.showwarning("Invalid", "Enter valid Month & Year.", parent=dlg)

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(fill="x")
        ttk.Button(btns, text="Lock Month", style="Danger.TButton", command=_lock).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Unlock Month", style="Primary.TButton", command=_unlock).pack(side="left")
        ttk.Button(btns, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        _reload()
        dlg.update_idletasks()
        req_w = max(900, dlg.winfo_reqwidth() + 20)
        req_h = max(700, dlg.winfo_reqheight() + 20)
        dlg.minsize(req_w, req_h)
        dlg.geometry(f"{req_w}x{req_h}")

    def _export_selected_emp_statement(self) -> None:
        sel = self.mst_tree.selection()
        if not sel:
            messagebox.showwarning("No Selection", "Select an employee row in the table first.")
            return
        vals = self.mst_tree.item(sel[0], "values")
        eid = str(vals[1]).strip()
        fin = self.mst_sheet_var.get().strip() or self.upd_fin_var.get().strip()
        if not fin or not os.path.exists(fin):
            fin = filedialog.askopenfilename(
                title="Select Finalised Attendance Register (.xlsx/.xlsm)",
                filetypes=[("Excel files", "*.xlsx *.xlsm")],
            )
        if not fin:
            return
        out_p = filedialog.asksaveasfilename(
            title="Save Employee Statement",
            initialdir=str(Path(fin).parent),
            initialfile=f"Statement_{eid}_{Path(fin).stem}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        try:
            saved = export_employee_statement(fin, eid, out_p, policy=self.policy)
            messagebox.showinfo("Statement Exported", f"Saved Employee Statement to:\n{saved}")
        except Exception as exc:
            messagebox.showerror("Export Error", str(exc))

    def _open_email_history_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Sent Email Audit Log")
        self._setup_modal_dialog(dlg, width=820, height=400)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        frm.rowconfigure(0, weight=1)
        frm.columnconfigure(0, weight=1)
        cols = ("ym", "id", "name", "email", "statuses", "mode", "status", "at")
        tr = ttk.Treeview(frm, columns=cols, show="headings", style="Modern.Treeview")
        for col, ttl, w in (
            ("ym", "Month", 70), ("id", "Emp ID", 70), ("name", "Name", 145), ("email", "E-mail", 175),
            ("statuses", "Statuses", 90), ("mode", "Via", 65), ("status", "Result", 65), ("at", "Sent At", 140),
        ):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, minwidth=w, anchor="w", stretch=False)
        for r in list_sent_emails()[:300]:
            tr.insert("", "end", values=(
                f"{int(r['month']):02d}/{int(r['year'])}", r["emp_id"], r["emp_name"],
                r["email"], r["statuses"], r["send_mode"], r["status"], r["sent_at"],
            ))
        self._autofit_tree_columns(tr)
        vsb = ttk.Scrollbar(frm, orient="vertical", command=tr.yview)
        hsb = ttk.Scrollbar(frm, orient="horizontal", command=tr.xview)
        tr.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tr.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

    # ── Tab 9: Final Attendance ───────────────────────────────────────────────

    def _build_final_attendance_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="9. Final Attendance")

        wrap = ttk.Frame(tab, style="Card.TFrame", padding=12)
        wrap.pack(fill="both", expand=True)

        today = dt_mod.date.today()
        self.final_month_var = tk.StringVar(value=str(today.month))
        self.final_year_var = tk.StringVar(value=str(today.year))
        self.final_comp_var = tk.StringVar(value="ALL")
        self.final_search_var = tk.StringVar()
        self.final_lock_status_var = tk.StringVar(value="Status: Checking...")
        self.final_snap_status_var = tk.StringVar(value="Source: Checking...")

        # Filter & Period Bar
        flt = ttk.LabelFrame(wrap, text=" Month, Filter & Source Status ", padding=8)
        flt.pack(fill="x", pady=(0, 8))

        r1 = ttk.Frame(flt, style="Card.TFrame")
        r1.pack(fill="x", pady=(0, 4))
        ttk.Label(r1, text="Month:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        m_cb = ttk.Combobox(
            r1, textvariable=self.final_month_var,
            values=[str(i) for i in range(1, 13)], width=4, state="readonly",
        )
        m_cb.pack(side="left", padx=(0, 10))
        m_cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_final_attendance())

        ttk.Label(r1, text="Year:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        y_vals = [str(y) for y in range(2024, today.year + 2)]
        y_cb = ttk.Combobox(
            r1, textvariable=self.final_year_var,
            values=y_vals, width=6, state="readonly",
        )
        y_cb.pack(side="left", padx=(0, 10))
        y_cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_final_attendance())

        ttk.Label(r1, text="Company:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        c_cb = ttk.Combobox(
            r1, textvariable=self.final_comp_var,
            values=get_company_codes(include_all=True), width=8, state="readonly",
        )
        self._register_company_cb(c_cb, include_all=True)
        c_cb.pack(side="left", padx=(0, 10))
        c_cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_final_attendance())

        ttk.Label(r1, text="Search:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        s_ent = ttk.Entry(r1, textvariable=self.final_search_var, width=22)
        s_ent.pack(side="left", padx=(0, 6))
        s_ent.bind("<KeyRelease>", lambda _e: self._schedule_final_filter())
        ttk.Button(
            r1, text="Clear",
            command=lambda: (self.final_search_var.set(""), self._refresh_final_attendance()),
        ).pack(side="left", padx=(0, 8))
        ttk.Button(r1, text="Refresh", command=self._refresh_final_attendance).pack(side="right")

        r2 = ttk.Frame(flt, style="Card.TFrame")
        r2.pack(fill="x", pady=(0, 4))
        ttk.Label(
            r2, textvariable=self.final_lock_status_var, style="Card.TLabel",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(0, 18))
        ttk.Label(
            r2, textvariable=self.final_snap_status_var, style="Card.TLabel",
        ).pack(side="left")

        self.final_from_var = tk.StringVar()
        self.final_to_var = tk.StringVar()
        self._make_month_range_bar(
            flt, self.final_from_var, self.final_to_var,
            on_apply=self._apply_final_month_range,
            on_export=self._download_final_attendance_range,
            label="Month Range:",
        ).pack(fill="x", pady=(2, 0))

        # Creative Quick-Filter Pills & Live Attendance Mix Bar
        self.final_quick_var = tk.StringVar(value="ALL")
        qbar = ttk.Frame(wrap, style="Card.TFrame")
        qbar.pack(fill="x", pady=(0, 6))
        self._final_pill_btns: dict[str, tk.Button] = {}
        pill_defs = [
            ("ALL", "All Staff"),
            ("ABSENT", "Has Absent (A)"),
            ("CIN", "Open Check-In"),
            ("LMEG", "Late / Early"),
            ("LEAVE", "Leave / WFH"),
            ("COMMENTS", "Has Comments"),
            ("NJLEFT", "NJ / LEFT"),
        ]
        for pk, plbl in pill_defs:
            pb = tk.Button(
                qbar, text=plbl, bd=0, relief="flat", cursor="hand2",
                font=("Segoe UI", 8, "bold"), padx=9, pady=4,
                bg="#E2E8F0", fg="#334155",
                command=lambda k=pk: (self.final_quick_var.set(k), self._refresh_final_attendance(use_cache=True)),
            )
            pb.pack(side="left", padx=(0, 5))
            self._final_pill_btns[pk] = pb

        self.final_stats_canvas = tk.Canvas(qbar, height=28, bg="#FFFFFF", highlightthickness=0)
        self.final_stats_canvas.pack(side="right", fill="x", expand=True, padx=(10, 0))

        # Action Bar (pinned bottom so buttons never disappear on smaller screens)
        act = ttk.Frame(wrap, style="Card.TFrame")
        act.pack(side="bottom", fill="x", pady=(8, 0))
        self.btn_upload_final = ttk.Button(
            act, text="Upload Final Attendance (.xlsx/.xlsm)",
            style="Primary.TButton", command=self._upload_final_attendance,
        )
        self.btn_upload_final.pack(side="left", padx=(0, 8))
        ttk.Button(
            act, text="Download Final Attendance (.xlsx)",
            style="Primary.TButton", command=self._download_final_attendance,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            act, text="View / Edit Comments...",
            style="Secondary.TButton", command=self._open_final_emp_detail_dialog,
        ).pack(side="left", padx=(0, 8))
        self.btn_lock_final = ttk.Button(
            act, text="Finalise & Lock Month",
            command=self._finalise_and_lock_month,
        )
        self.btn_lock_final.pack(side="right")
        self.btn_unlock_final = ttk.Button(
            act, text="Unlock Month (Admin)",
            command=self._unlock_final_month,
        )
        self.btn_unlock_final.pack(side="right", padx=(0, 8))

        # Summary Treeview
        tree_frm = ttk.Frame(wrap, style="Card.TFrame")
        tree_frm.pack(fill="both", expand=True)
        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)

        day_cols = tuple(f"d{d}" for d in range(1, 32))
        cols = (
            "emp_id", "name", "company", "department", "type",
            *day_cols,
            "P", "A", "L", "WO", "PH", "CO", "LM", "EG", "HD", "WFH", "OT", "payable", "spp_entry",
        )
        self.final_tree = ttk.Treeview(tree_frm, columns=cols, show="headings", style="Modern.Treeview", selectmode="browse")
        col_specs = [
            ("emp_id", "Emp ID", 75, "center"),
            ("name", "Employee Name", 170, "w"),
            ("company", "Company", 75, "center"),
            ("department", "Department", 120, "w"),
            ("type", "Type", 90, "center"),
            *[(f"d{d}", str(d), 36, "center") for d in range(1, 32)],
            ("P", "P", 48, "center"),
            ("A", "A", 48, "center"),
            ("L", "L", 48, "center"),
            ("WO", "WO", 48, "center"),
            ("PH", "PH", 48, "center"),
            ("CO", "CO", 48, "center"),
            ("LM", "LM", 48, "center"),
            ("EG", "EG", 48, "center"),
            ("HD", "HD", 48, "center"),
            ("WFH", "WFH", 50, "center"),
            ("OT", "OT", 48, "center"),
            ("payable", "Payable Days", 90, "center"),
            ("spp_entry", "Final SPP Entry", 115, "center"),
        ]
        for c_id, c_lbl, c_w, c_anc in col_specs:
            self.final_tree.heading(c_id, text=c_lbl)
            self.final_tree.column(c_id, width=c_w, minwidth=c_w, anchor=c_anc, stretch=False)

        vsb = ttk.Scrollbar(tree_frm, orient="vertical", command=self.final_tree.yview)
        hsb = ttk.Scrollbar(tree_frm, orient="horizontal", command=self.final_tree.xview)
        self.final_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.final_tree.grid(row=0, column=0, sticky="nsew")
        self.final_tree.bind("<Double-1>", lambda _e: self._open_final_emp_detail_dialog())
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        self.after(150, self._refresh_final_attendance)

    def _get_final_period(self) -> tuple[int, int]:
        try:
            m = int(self.final_month_var.get())
        except Exception:
            m = dt_mod.date.today().month
        try:
            y = int(self.final_year_var.get())
        except Exception:
            y = dt_mod.date.today().year
        return y, m

    def _schedule_final_filter(self) -> None:
        aft = getattr(self, "_final_search_after", None)
        if aft is not None:
            try:
                self.after_cancel(aft)
            except Exception:
                pass
        self._final_search_after = self.after(140, lambda: self._refresh_final_attendance(use_cache=True))

    def _refresh_final_attendance(self, use_cache: bool = False) -> None:
        if not hasattr(self, "final_tree"):
            return
        year, month = self._get_final_period()
        comp = (self.final_comp_var.get() or "ALL").strip()
        q = (self.final_search_var.get() or "").strip().lower()
        cache_key = (year, month, comp)

        if not use_cache or getattr(self, "_final_cache_key", None) != cache_key or not hasattr(self, "_final_cache_rows"):
            lock_info = is_month_locked(year, month)
            if lock_info:
                self.final_lock_status_var.set(
                    f"Status: LOCKED by {lock_info.get('locked_by') or '-'} ({lock_info.get('locked_at') or ''})"
                )
                self.btn_upload_final.configure(state="disabled")
                self.btn_lock_final.configure(state="disabled")
                is_admin = bool(self.current_user and str(self.current_user.get("role", "")) == "Admin")
                self.btn_unlock_final.configure(state="normal" if is_admin else "disabled")
            else:
                self.final_lock_status_var.set("Status: UNLOCKED (Editable — upload or update before locking)")
                self.btn_upload_final.configure(state="normal")
                self.btn_lock_final.configure(state="normal")
                self.btn_unlock_final.configure(state="disabled")

            snap = get_final_attendance_snapshot_meta(year, month)
            if snap:
                self.final_snap_status_var.set(
                    f"Uploaded Final Sheet: {snap.get('file_name')} "
                    f"(by {snap.get('uploaded_by') or '-'} at {snap.get('uploaded_at') or ''})"
                )
            else:
                self.final_snap_status_var.set("Source: Live DB Attendance Records (No uploaded final sheet yet)")
            self._final_cache_rows = query_final_attendance_summary(year, month, company=comp)
            self._final_cache_key = cache_key
            days_in_mo_cov = calendar.monthrange(year, month)[1]
            max_cov = max((max((d for d, v in (r.get("days") or {}).items() if str(v or "").strip()), default=0) for r in self._final_cache_rows), default=0)
            if max_cov > 0:
                cur_s = self.final_snap_status_var.get()
                if " | Coverage:" not in cur_s:
                    self.final_snap_status_var.set(f"{cur_s}  |  Coverage: Days 1\u2013{max_cov}/{days_in_mo_cov}")

        days_in_mo = calendar.monthrange(year, month)[1]
        for item in self.final_tree.get_children():
            self.final_tree.delete(item)

        self.final_tree.tag_configure("fa_left", background="#FFF1F2", foreground="#9F1239")
        self.final_tree.tag_configure("fa_warn", background="#FFFBEB", foreground="#92400E")
        self.final_tree.tag_configure("fa_clean", background="#F0FDF4", foreground="#166534")

        rows = self._final_cache_rows
        q_terms = q.split()
        q_mode = self.final_quick_var.get() if hasattr(self, "final_quick_var") else "ALL"
        for pk, pb in getattr(self, "_final_pill_btns", {}).items():
            if pk == q_mode:
                pb.configure(bg="#4F46E5", fg="#FFFFFF")
            else:
                pb.configure(bg="#E2E8F0", fg="#334155")

        shown = 0
        sum_pay = 0.0
        tot_p = tot_wo = tot_l = tot_hd = tot_a = 0
        for r in rows:
            hay = f"{r.get('emp_id', '')} {r.get('name', '')} {r.get('department', '')} {r.get('company', '')}".lower()
            if q_terms and not all(t in hay for t in q_terms):
                continue
            d_map = r.get("days") or {}
            vals_d = [str(d_map.get(d, "") or "").upper() for d in range(1, days_in_mo + 1)]
            has_cin = any(v == "CIN" for v in vals_d)
            has_njl = any(v in ("NJ", "LEFT") for v in vals_d)
            if q_mode == "ABSENT" and int(r.get("A", 0)) <= 0:
                continue
            if q_mode == "CIN" and not has_cin:
                continue
            if q_mode == "LMEG" and (int(r.get("LM", 0)) + int(r.get("EG", 0))) <= 0:
                continue
            if q_mode == "LEAVE" and (int(r.get("L", 0)) + int(r.get("WFH", 0))) <= 0:
                continue
            if q_mode == "COMMENTS" and not (r.get("comments") or {}):
                continue
            if q_mode == "NJLEFT" and not has_njl:
                continue

            day_vals = tuple(d_map.get(d, "") if d <= days_in_mo else "" for d in range(1, 32))
            row_tag = ()
            if has_njl and all(v in ("LEFT", "") for v in vals_d if v):
                row_tag = ("fa_left",)
            elif has_cin or int(r.get("A", 0)) >= 5:
                row_tag = ("fa_warn",)
            elif int(r.get("A", 0)) == 0 and not has_cin:
                row_tag = ("fa_clean",)

            self.final_tree.insert("", "end", values=(
                r.get("emp_id", ""),
                r.get("name", ""),
                r.get("company", ""),
                r.get("department", ""),
                r.get("type", ""),
                *day_vals,
                r.get("P", 0),
                r.get("A", 0),
                r.get("L", 0),
                r.get("WO", 0),
                r.get("PH", 0),
                r.get("CO", 0),
                r.get("LM", 0),
                r.get("EG", 0),
                r.get("HD", 0),
                r.get("WFH", 0),
                r.get("OT", 0),
                r.get("payable_days", 0.0),
                r.get("spp_entry", ""),
            ), tags=row_tag)
            shown += 1
            sum_pay += float(r.get("payable_days") or 0.0)
            tot_p += int(r.get("P", 0)) + int(r.get("LM", 0)) + int(r.get("EG", 0)) + int(r.get("WFH", 0))
            tot_wo += int(r.get("WO", 0)) + int(r.get("PH", 0))
            tot_l += int(r.get("L", 0))
            tot_hd += int(r.get("HD", 0))
            tot_a += int(r.get("A", 0))

        if hasattr(self, "final_stats_canvas"):
            sc = self.final_stats_canvas
            sc.delete("all")
            avg_p = (sum_pay / shown) if shown else 0.0
            sc.create_text(
                4, 14,
                text=f"Shown: {shown}  |  Avg Payable: {avg_p:.1f}d",
                anchor="w", font=("Segoe UI", 8, "bold"), fill="#0F172A",
            )
            tot_m = max(1, tot_p + tot_wo + tot_l + tot_hd + tot_a)
            bx0, bw = 205, max(120, int(sc.winfo_width() or 420) - 215)
            cx = bx0
            for val_s, col_s in ((tot_p, "#10B981"), (tot_wo, "#0EA5E9"), (tot_l, "#6366F1"), (tot_hd, "#F59E0B"), (tot_a, "#EF4444")):
                sw = int((val_s / tot_m) * bw) if val_s > 0 else 0
                if sw > 0:
                    sc.create_rectangle(cx, 7, cx + sw, 21, fill=col_s, outline="")
                    cx += sw
            if cx == bx0:
                sc.create_rectangle(bx0, 7, bx0 + bw, 21, fill="#E2E8F0", outline="")

        if not use_cache:
            self._autofit_tree_columns(self.final_tree)
            self._log(f"Final Attendance refreshed for {month:02d}/{year} ({comp}): {shown} employees.")
        for idx_r, iid in enumerate(self.final_tree.get_children("")):
            if not self.final_tree.item(iid, "tags"):
                g_tag = "_grid_even" if (idx_r % 2 == 1) else "_grid_odd"
                self.final_tree.tag_configure("_grid_even", background=getattr(self, "_grid_even_bg", "#F1F5F9"))
                self.final_tree.tag_configure("_grid_odd", background=getattr(self, "_grid_odd_bg", "#FFFFFF"))
                self.final_tree.item(iid, tags=(g_tag,))
        for d in range(1, 32):
            w_d = 38 if d <= days_in_mo else 0
            self.final_tree.column(f"d{d}", width=w_d, minwidth=w_d)

    def _open_final_emp_detail_dialog(self) -> None:
        sel = self.final_tree.selection()
        if not sel:
            return
        vals = self.final_tree.item(sel[0], "values")
        if not vals:
            return
        eid = str(vals[0])
        year, month = self._get_final_period()
        days_in_mo = calendar.monthrange(year, month)[1]
        rec = next((r for r in getattr(self, "_final_cache_rows", []) if str(r.get("emp_id", "")) == eid), None)
        if not rec:
            return
        d_map = rec.get("days") or {}
        c_map: dict[int, str] = dict(rec.get("comments") or {})
        is_locked = bool(is_month_locked(year, month))
        dlg = tk.Toplevel(self)
        dlg.title(f"Attendance Calendar & Comments — {eid} ({rec.get('name', '')}) — {dt_mod.date(year, month, 1).strftime('%B %Y')}")
        self._setup_modal_dialog(dlg, width=780, height=690, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)

        hdr_card = tk.Frame(frm, bg="#F8FAFC", highlightthickness=1, highlightbackground="#CBD5E1", padx=12, pady=10)
        hdr_card.pack(fill="x", pady=(0, 8))
        tk.Label(
            hdr_card,
            text=f"{rec.get('name', '')}  (ID: {eid})",
            bg="#F8FAFC", fg="#0F172A", font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")
        tk.Label(
            hdr_card,
            text=f"{rec.get('company', '')}  •  {rec.get('department', '')}  •  {rec.get('type', '')}  •  Payable Days: {rec.get('payable_days', 0.0)}  •  SPP: {rec.get('spp_entry', '-') or '-'}",
            bg="#F8FAFC", fg="#475569", font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(2, 6))

        badges_f = tk.Frame(hdr_card, bg="#F8FAFC")
        badges_f.pack(fill="x")
        for b_lbl, b_key, b_bg, b_fg in (
            ("P", "P", "#DCFCE7", "#166534"), ("LM", "LM", "#CCFBF1", "#115E59"),
            ("EG", "EG", "#CCFBF1", "#115E59"), ("WO", "WO", "#E0F2FE", "#075985"),
            ("PH", "PH", "#E0F2FE", "#075985"), ("L", "L", "#E0E7FF", "#3730A3"),
            ("WFH", "WFH", "#EDE9FE", "#5B21B6"), ("HD", "HD", "#FEF3C7", "#92400E"),
            ("A", "A", "#FEE2E2", "#991B1B"), ("CO", "CO", "#FCE7F3", "#9D174D"),
            ("OT", "OT", "#F1F5F9", "#334155"),
        ):
            val_b = rec.get(b_key, 0)
            tk.Label(
                badges_f, text=f"{b_lbl}: {val_b}", bg=b_bg, fg=b_fg,
                font=("Segoe UI", 8, "bold"), padx=7, pady=2,
            ).pack(side="left", padx=(0, 5))
        v_cmt_cnt = tk.StringVar(value=f"Comments: {len(c_map)}")
        tk.Label(
            badges_f, textvariable=v_cmt_cnt, bg="#DBEAFE", fg="#1E40AF",
            font=("Segoe UI", 8, "bold"), padx=7, pady=2,
        ).pack(side="right")

        cal_f = tk.Frame(frm, bg="#FFFFFF")
        cal_f.pack(fill="both", expand=True)
        for col_i, w_name in enumerate(("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")):
            cal_f.columnconfigure(col_i, weight=1)
            tk.Label(
                cal_f, text=w_name, bg="#1E3A8A", fg="#FFFFFF",
                font=("Segoe UI", 9, "bold"), pady=5,
            ).grid(row=0, column=col_i, sticky="nsew", padx=2, pady=2)

        st_colors = {
            "P": ("#DCFCE7", "#166534"), "LM": ("#CCFBF1", "#115E59"), "EG": ("#CCFBF1", "#115E59"),
            "WO": ("#E0F2FE", "#075985"), "PH": ("#E0F2FE", "#075985"),
            "L": ("#E0E7FF", "#3730A3"), "WFH": ("#EDE9FE", "#5B21B6"), "CO": ("#FCE7F3", "#9D174D"),
            "HD": ("#FEF3C7", "#92400E"), "A": ("#FEE2E2", "#991B1B"), "CIN": ("#FCE7F3", "#BE185D"),
            "NJ": ("#F1F5F9", "#475569"), "LEFT": ("#FFE4E6", "#9F1239"),
        }
        v_hover = tk.StringVar(value="Hover any day to preview comment • Click any day tile to view / edit comment")
        tile_badges: dict[int, tuple[tk.Frame, tk.Label]] = {}

        def _refresh_cmt_list() -> None:
            for iid in cmt_tree.get_children():
                cmt_tree.delete(iid)
            for dd in sorted(c_map.keys()):
                txt_c = c_map.get(dd, "").strip()
                if not txt_c:
                    continue
                dt_c = dt_mod.date(year, month, dd)
                cmt_tree.insert("", "end", iid=str(dd), values=(
                    dd, dt_c.strftime("%d-%b-%Y (%a)"), d_map.get(dd, "-"), txt_c,
                ))
            self._apply_tree_grid_stripes(cmt_tree)
            v_cmt_cnt.set(f"Comments: {sum(1 for v in c_map.values() if str(v).strip())}")

        def _open_day_comment_editor(day_num: int) -> None:
            dt_c = dt_mod.date(year, month, day_num)
            st_c = str(d_map.get(day_num, "-") or "-").strip()
            cur_c = str(c_map.get(day_num, "") or "")
            sub = tk.Toplevel(dlg)
            sub.title(f"Day {day_num} Comment — {dt_c.strftime('%d-%b-%Y')} ({st_c})")
            self._setup_modal_dialog(sub, width=460, height=230)
            sf = ttk.Frame(sub, style="Card.TFrame", padding=12)
            sf.pack(fill="both", expand=True)
            ttk.Label(
                sf,
                text=f"{rec.get('name', '')} ({eid})  |  {dt_c.strftime('%d-%b-%Y')}  |  Status: {st_c}",
                style="Card.TLabel", font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w", pady=(0, 6))
            txt_w = tk.Text(sf, height=5, wrap="word", font=("Segoe UI", 9))
            txt_w.pack(fill="both", expand=True, pady=(0, 8))
            txt_w.insert("1.0", cur_c)
            if is_locked:
                txt_w.configure(state="disabled")

            bf_d = ttk.Frame(sf, style="Card.TFrame")
            bf_d.pack(fill="x")
            if is_locked:
                ttk.Label(bf_d, text="Month is LOCKED (read-only)", style="Muted.TLabel").pack(side="left")
            else:
                def _save_cmt() -> None:
                    new_c = txt_w.get("1.0", "end").strip()
                    ok = update_attendance_comment(
                        eid, year, month, day_num, new_c,
                        emp_name=str(rec.get("name") or ""),
                        dept=str(rec.get("department") or ""),
                        company=str(rec.get("company") or ""),
                    )
                    if ok:
                        if new_c:
                            c_map[day_num] = new_c
                        else:
                            c_map.pop(day_num, None)
                        rec["comments"] = dict(c_map)
                        tl, bl = tile_badges[day_num]
                        tl.configure(highlightbackground="#2563EB" if new_c else "#CBD5E1", highlightthickness=2 if new_c else 1)
                        bl.configure(text="\U0001F4AC" if new_c else "")
                        _refresh_cmt_list()
                    sub.destroy()
                ttk.Button(bf_d, text="Save Comment", style="Primary.TButton", command=_save_cmt).pack(side="right")
            ttk.Button(bf_d, text="Close", style="Secondary.TButton", command=sub.destroy).pack(side="right", padx=(0, 6))

        first_wd = dt_mod.date(year, month, 1).weekday()
        for d in range(1, days_in_mo + 1):
            slot = first_wd + (d - 1)
            r_g = 1 + (slot // 7)
            c_g = slot % 7
            cal_f.rowconfigure(r_g, weight=1)
            st_v = str(d_map.get(d, "-") or "-").strip()
            cmt_v = str(c_map.get(d, "") or "").strip()
            bg_t, fg_t = st_colors.get(st_v.upper(), ("#F8FAFC", "#475569"))
            tile = tk.Frame(
                cal_f, bg=bg_t,
                highlightthickness=2 if cmt_v else 1,
                highlightbackground="#2563EB" if cmt_v else "#CBD5E1",
                padx=4, pady=3, cursor="hand2",
            )
            tile.grid(row=r_g, column=c_g, sticky="nsew", padx=2, pady=2)
            top_t = tk.Frame(tile, bg=bg_t)
            top_t.pack(fill="x")
            l_day = tk.Label(top_t, text=str(d), bg=bg_t, fg="#64748B", font=("Segoe UI", 8, "bold"), cursor="hand2")
            l_day.pack(side="left")
            l_ic = tk.Label(top_t, text="\U0001F4AC" if cmt_v else "", bg=bg_t, fg="#1D4ED8", font=("Segoe UI", 8), cursor="hand2")
            l_ic.pack(side="right")
            l_st = tk.Label(tile, text=st_v, bg=bg_t, fg=fg_t, font=("Segoe UI", 10, "bold"), cursor="hand2")
            l_st.pack(expand=True)
            tile_badges[d] = (tile, l_ic)

            def _on_ent(_e, dd=d, sv=st_v) -> None:
                cv = c_map.get(dd, "").strip()
                v_hover.set(f"Day {dd} ({sv}): {cv}" if cv else f"Day {dd} ({sv}): No comment (click to add)")
            for w_t in (tile, top_t, l_day, l_ic, l_st):
                w_t.bind("<Enter>", _on_ent)
                w_t.bind("<Button-1>", lambda _e, dd=d: _open_day_comment_editor(dd))

        ttk.Label(frm, textvariable=v_hover, style="Card.TLabel", font=("Segoe UI", 8, "bold")).pack(anchor="w", pady=(6, 4))

        lf_c = ttk.LabelFrame(frm, text="Comments for This Month (Double-Click Row to Edit)", style="Card.TLabelframe", padding=4)
        lf_c.pack(fill="x", pady=(0, 6))
        lf_c.columnconfigure(0, weight=1)
        cmt_tree = ttk.Treeview(lf_c, columns=("day", "date", "status", "comment"), show="headings", style="Modern.Treeview", height=4)
        for ch_id, ch_lbl, ch_w, ch_anc in (("day", "Day", 48, "center"), ("date", "Date", 130, "center"), ("status", "Status", 68, "center"), ("comment", "Comment", 460, "w")):
            cmt_tree.heading(ch_id, text=ch_lbl)
            cmt_tree.column(ch_id, width=ch_w, anchor=ch_anc)
        sb_c = ttk.Scrollbar(lf_c, orient="vertical", command=cmt_tree.yview)
        cmt_tree.configure(yscrollcommand=sb_c.set)
        cmt_tree.grid(row=0, column=0, sticky="nsew")
        sb_c.grid(row=0, column=1, sticky="ns")
        cmt_tree.bind("<Double-1>", lambda _e: _open_day_comment_editor(int(cmt_tree.selection()[0])) if cmt_tree.selection() else None)
        _refresh_cmt_list()

        ttk.Button(frm, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(anchor="e")

    def _upload_final_attendance(self) -> None:
        year, month = self._get_final_period()
        if is_month_locked(year, month):
            messagebox.showwarning("Month Locked", f"{month:02d}/{year} is locked. Unlock it first before uploading.")
            return
        path = filedialog.askopenfilename(
            title=f"Upload Final Attendance Workbook ({month:02d}/{year})",
            filetypes=[("Excel Workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        user_name = (self.current_user or {}).get("username", "") if self.current_user else ""
        try:
            res = upload_final_attendance_to_db(
                path, year=year, month=month, uploaded_by=user_name,
                note=f"Uploaded via Tab 9 ({month:02d}/{year})",
            )
            self._audit(
                "UPLOAD_FINAL_ATTENDANCE", "final_attendance",
                target_record=f"{month:02d}/{year}",
                details=f"File={Path(path).name}, Employees={res.get('employees', 0)}, Records={res.get('records', 0)}",
            )
            self.after(150, self._refresh_final_attendance)
            messagebox.showinfo(
                "Final Attendance Uploaded",
                f"Uploaded '{Path(path).name}' to DB for {month:02d}/{year}.\n\n"
                f"Days covered: Day {res.get('day_from', 0)} to Day {res.get('day_to', 0)}\n"
                f"Employees imported: {res.get('employees', 0)}\n"
                f"Daily records saved: {res.get('records', 0)}\n"
                f"Comments preserved: {res.get('comments', 0)}\n"
                f"Final SPP Entries saved: {res.get('spp_entries', 0)}\n\n"
                "DB now uses this attendance (with comments) as the final attendance.",
            )
        except Exception as exc:
            messagebox.showerror("Upload Failed", str(exc))

    def _download_final_attendance(self) -> None:
        year, month = self._get_final_period()
        comp = (self.final_comp_var.get() or "ALL").strip()
        default_name = f"Final_Attendance_{year}_{month:02d}_{comp}.xlsx"
        out_path = filedialog.asksaveasfilename(
            title="Save Final Attendance Workbook",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_final_attendance_from_db(
                year=year, month=month, out_path=out_path,
                company=comp, policy=self.policy, prefer_snapshot=True,
            )
            self._audit(
                "DOWNLOAD_FINAL_ATTENDANCE", "final_attendance",
                target_record=f"{month:02d}/{year}",
                details=f"Company={comp}, Source={res.get('source')}, File={Path(out_path).name}",
            )
            messagebox.showinfo(
                "Final Attendance Downloaded",
                f"Saved Final Attendance to:\n{out_path}\n\n"
                f"Source: {res.get('source')} | Employees: {res.get('employees', 0)}",
            )
        except Exception as exc:
            messagebox.showerror("Download Failed", str(exc))

    def _apply_final_month_range(self) -> None:
        f_ym, t_ym = self._parse_month_range(self.final_from_var, self.final_to_var)
        pick = t_ym or f_ym
        if pick:
            yr_s, mo_s = pick.split("-")
            self.final_year_var.set(str(int(yr_s)))
            self.final_month_var.set(str(int(mo_s)))
        else:
            today = dt_mod.date.today()
            self.final_year_var.set(str(today.year))
            self.final_month_var.set(str(today.month))
        self._refresh_final_attendance()

    def _download_final_attendance_range(self) -> None:
        import openpyxl
        f_ym, t_ym = self._parse_month_range(self.final_from_var, self.final_to_var)
        if not f_ym or not t_ym:
            self._download_final_attendance()
            return
        comp = (self.final_comp_var.get() or "ALL").strip()
        out_p = filedialog.asksaveasfilename(
            title=f"Export Final Attendance Range ({f_ym} to {t_ym})",
            initialfile=f"Final_Attendance_{f_ym}_to_{t_ym}_{comp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        y1, m1 = int(f_ym[:4]), int(f_ym[5:7])
        y2, m2 = int(t_ym[:4]), int(t_ym[5:7])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Range_Summary"
        ws.append(["Month", "Emp ID", "Employee Name", "Company", "Department", "Type", "P", "A", "L", "WO", "PH", "CO", "LM", "EG", "HD", "WFH", "OT", "Payable Days", "Final SPP Entry"])
        total_rows = 0
        cy, cm = y1, m1
        while (cy, cm) <= (y2, m2):
            m_rows = query_final_attendance_summary(cy, cm, company=comp)
            ym_lbl = f"{cy:04d}-{cm:02d}"
            for r in m_rows:
                ws.append([
                    ym_lbl, r.get("emp_id", ""), r.get("name", ""), r.get("company", ""),
                    r.get("department", ""), r.get("type", ""),
                    r.get("P", 0), r.get("A", 0), r.get("L", 0), r.get("WO", 0),
                    r.get("PH", 0), r.get("CO", 0), r.get("LM", 0), r.get("EG", 0),
                    r.get("HD", 0), r.get("WFH", 0), r.get("OT", 0),
                    r.get("payable_days", 0.0), r.get("spp_entry", ""),
                ])
                ws.cell(row=ws.max_row, column=19).number_format = "@"
                total_rows += 1
            cm += 1
            if cm > 12:
                cm = 1
                cy += 1
        wb.save(out_p)
        messagebox.showinfo("Range Exported", f"Saved {total_rows} employee-month row(s) ({f_ym} to {t_ym}) to:\n{out_p}")

    def _finalise_and_lock_month(self) -> None:
        year, month = self._get_final_period()
        if is_month_locked(year, month):
            messagebox.showinfo("Already Locked", f"{month:02d}/{year} is already locked.")
            return
        rows = query_final_attendance_summary(year, month, company="ALL")
        if not rows:
            messagebox.showwarning(
                "No Attendance Data",
                f"No attendance records found in DB for {month:02d}/{year}.\n"
                "Generate/update attendance or upload a Final Attendance sheet first.",
            )
            return
        if not messagebox.askyesno(
            "Finalise & Lock Month",
            f"Finalise and lock {month:02d}/{year} ({len(rows)} employees in DB)?\n\n"
            "Once locked, attendance edits and Final Attendance uploads for this month will be blocked "
            "unless unlocked by an Admin.",
        ):
            return
        user_name = (self.current_user or {}).get("username", "") if self.current_user else ""
        lock_month(year, month, locked_by=user_name, note="Finalised via Tab 9 (Final Attendance)")
        self._audit(
            "FINALISE_LOCK_MONTH", "month_lock",
            target_record=f"{month:02d}/{year}",
            details=f"Employees={len(rows)}",
        )
        self.after(150, self._refresh_final_attendance)
        messagebox.showinfo("Month Finalised & Locked", f"{month:02d}/{year} has been finalised and locked.")

    def _unlock_final_month(self) -> None:
        if self.current_user and str(self.current_user.get("role", "")) != "Admin":
            messagebox.showinfo("Admin Only", "Only Admin users can unlock a finalised month.")
            return
        year, month = self._get_final_period()
        if not is_month_locked(year, month):
            messagebox.showinfo("Not Locked", f"{month:02d}/{year} is not locked.")
            return
        if not messagebox.askyesno("Unlock Month", f"Unlock {month:02d}/{year} for editing/re-uploading?"):
            return
        unlock_month(year, month)
        self._audit("UNLOCK_MONTH", "month_lock", target_record=f"{month:02d}/{year}", details="Unlocked via Tab 9")
        self.after(150, self._refresh_final_attendance)
        messagebox.showinfo("Month Unlocked", f"{month:02d}/{year} is now unlocked.")

    def _register_company_cb(
        self,
        cb: ttk.Combobox,
        include_all: bool = False,
        include_none: bool = False,
        include_keep: bool = False,
    ) -> None:
        if not hasattr(self, "_company_cb_specs"):
            self._company_cb_specs = []
        self._company_cb_specs.append((cb, include_all, include_none, include_keep))

    def _refresh_all_company_cbs(self) -> None:
        for cb, inc_all, inc_none, inc_keep in list(getattr(self, "_company_cb_specs", [])):
            try:
                if not cb.winfo_exists():
                    continue
                vals = (
                    ["(Keep Existing)"] + get_company_codes(include_none=inc_none)
                    if inc_keep
                    else get_company_codes(include_all=inc_all, include_none=inc_none)
                )
                cb.configure(values=vals)
            except Exception:
                pass

    # ── Tab 10: Companies & Master Assignment ────────────────────────────────

    def _build_companies_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="10. Companies")

        wrap = ttk.Frame(tab, style="Card.TFrame", padding=12)
        wrap.pack(fill="both", expand=True)

        # 1. Company Creation Box
        top_box = ttk.LabelFrame(wrap, text=" Create & Manage Companies (Saved in Shared DB) ", padding=8)
        top_box.pack(fill="x", pady=(0, 8))

        r_add = ttk.Frame(top_box, style="Card.TFrame")
        r_add.pack(fill="x", pady=(0, 6))
        self.new_comp_code_var = tk.StringVar()
        self.new_comp_name_var = tk.StringVar()
        ttk.Label(r_add, text="Company Code:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        ttk.Entry(r_add, textvariable=self.new_comp_code_var, width=14).pack(side="left", padx=(0, 10))
        ttk.Label(r_add, text="Full Name (optional):", style="Card.TLabel").pack(side="left", padx=(0, 4))
        ttk.Entry(r_add, textvariable=self.new_comp_name_var, width=28).pack(side="left", padx=(0, 10))
        ttk.Button(
            r_add, text="+ Create / Update Company", style="Primary.TButton",
            command=self._create_company_action,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            r_add, text="Delete Selected", style="Danger.TButton",
            command=self._delete_company_action,
        ).pack(side="left")

        c_frm = ttk.Frame(top_box, style="Card.TFrame")
        c_frm.pack(fill="x")
        c_frm.columnconfigure(0, weight=1)
        self.comp_list_tree = ttk.Treeview(
            c_frm, columns=("code", "name", "created_by", "created_at"),
            show="headings", height=4, selectmode="browse",
        )
        for cid, clbl, cw, canc in (
            ("code", "Code", 100, "center"),
            ("name", "Company Name", 240, "w"),
            ("created_by", "Created By", 120, "center"),
            ("created_at", "Created At", 150, "center"),
        ):
            self.comp_list_tree.heading(cid, text=clbl)
            self.comp_list_tree.column(cid, width=cw, minwidth=cw, anchor=canc, stretch=False)
        c_vsb = ttk.Scrollbar(c_frm, orient="vertical", command=self.comp_list_tree.yview)
        self.comp_list_tree.configure(yscrollcommand=c_vsb.set)
        self.comp_list_tree.grid(row=0, column=0, sticky="ew")
        c_vsb.grid(row=0, column=1, sticky="ns")

        # 2. Master Assignment Box (NONE / Missing / Partial Search & Add to DB)
        asg_box = ttk.LabelFrame(
            wrap, text=" Assign Company in Master & Add/Sync to DB (Partial Search Supported) ", padding=8,
        )
        asg_box.pack(fill="both", expand=True)

        flt = ttk.Frame(asg_box, style="Card.TFrame")
        flt.pack(fill="x", pady=(0, 6))
        self.comp_assign_mode_var = tk.StringVar(value="NONE / Unassigned Only")
        self.comp_assign_search_var = tk.StringVar()
        self.comp_assign_target_var = tk.StringVar(value=(get_company_codes() or ["IAM"])[0])
        self.comp_assign_checked_var = tk.StringVar(value="Checked: 0")
        self._comp_assign_checked: set[str] = set()

        ttk.Label(flt, text="Show:", style="Card.TLabel").pack(side="left", padx=(0, 4))
        mode_cb = ttk.Combobox(
            flt, textvariable=self.comp_assign_mode_var,
            values=["NONE / Unassigned Only", "All Master Employees"],
            state="readonly", width=23,
        )
        mode_cb.pack(side="left", padx=(0, 10))
        mode_cb.bind("<<ComboboxSelected>>", lambda _e: self._refresh_comp_assign_tree())

        ttk.Label(flt, text="Partial Search (ID / Name / Dept / Comp):", style="Card.TLabel").pack(side="left", padx=(0, 4))
        s_ent = ttk.Entry(flt, textvariable=self.comp_assign_search_var, width=26)
        s_ent.pack(side="left", padx=(0, 6))
        s_ent.bind("<KeyRelease>", lambda _e: self._schedule_comp_assign_filter())
        ttk.Button(
            flt, text="Clear", style="Secondary.TButton",
            command=lambda: (self.comp_assign_search_var.set(""), self._refresh_comp_assign_tree()),
        ).pack(side="left", padx=(0, 8))
        ttk.Label(flt, textvariable=self.comp_assign_checked_var, style="Muted.TLabel").pack(side="left", padx=(4, 8))
        ttk.Button(
            flt, text="Select All (Filtered)", style="Secondary.TButton",
            command=lambda: self._toggle_all_comp_assign(True),
        ).pack(side="right", padx=(4, 0))
        ttk.Button(
            flt, text="Uncheck All", style="Secondary.TButton",
            command=lambda: self._toggle_all_comp_assign(False),
        ).pack(side="right")

        # Bottom pinned assignment bar
        bar = ttk.Frame(asg_box, style="Card.TFrame")
        bar.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Label(bar, text="Assign Company:", style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        self.comp_assign_target_cb = ttk.Combobox(
            bar, textvariable=self.comp_assign_target_var,
            values=get_company_codes(), state="readonly", width=16,
        )
        self.comp_assign_target_cb.pack(side="left", padx=(0, 10))
        self._register_company_cb(self.comp_assign_target_cb)
        ttk.Button(
            bar, text="Assign to Checked & Add/Sync to DB", style="Primary.TButton",
            command=self._assign_company_to_checked,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            bar, text="Export Mapping (.xlsx)", style="Secondary.TButton",
            command=self._export_company_mapping,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            bar, text="Upload Mapping (.xlsx)", style="Secondary.TButton",
            command=self._upload_company_mapping,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            bar, text="Mark Exit / LEFT...", style="Danger.TButton",
            command=self._mark_exit_checked_or_selected,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            bar, text="Refresh", style="Secondary.TButton",
            command=lambda: (self._refresh_companies_list(), self._refresh_comp_assign_tree()),
        ).pack(side="right")
        ttk.Button(
            bar, text="Scan Form J / Register...", style="Secondary.TButton",
            command=self._scan_form_j_for_unassigned,
        ).pack(side="right", padx=(0, 8))

        # Assignment Treeview
        t_frm = ttk.Frame(asg_box, style="Card.TFrame")
        t_frm.pack(fill="both", expand=True)
        t_frm.rowconfigure(0, weight=1)
        t_frm.columnconfigure(0, weight=1)

        self.comp_assign_tree = ttk.Treeview(
            t_frm,
            columns=("sel", "emp_id", "name", "department", "company", "type", "region", "status"),
            show="headings", selectmode="browse",
        )
        for cid, clbl, cw, canc in (
            ("sel", "\u2610", 38, "center"),
            ("emp_id", "Emp ID", 75, "center"),
            ("name", "Employee Name", 190, "w"),
            ("department", "Department", 140, "w"),
            ("company", "Company", 85, "center"),
            ("type", "Type", 90, "center"),
            ("region", "Region", 90, "center"),
            ("status", "Master Status", 110, "center"),
        ):
            self.comp_assign_tree.heading(cid, text=clbl)
            self.comp_assign_tree.column(cid, width=cw, minwidth=cw, anchor=canc, stretch=False)

        vsb = ttk.Scrollbar(t_frm, orient="vertical", command=self.comp_assign_tree.yview)
        hsb = ttk.Scrollbar(t_frm, orient="horizontal", command=self.comp_assign_tree.xview)
        self.comp_assign_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.comp_assign_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.comp_assign_tree.bind("<Button-1>", self._on_comp_assign_click)
        self.comp_assign_tree.bind("<Double-1>", self._on_comp_assign_double_click)
        self.comp_assign_tree.bind("<Button-3>", lambda e: self._on_emp_tree_right_click(e, self.comp_assign_tree))

        self._refresh_companies_list()
        self.after(180, self._refresh_comp_assign_tree)

    def _refresh_companies_list(self) -> None:
        if not hasattr(self, "comp_list_tree"):
            return
        for item in self.comp_list_tree.get_children():
            self.comp_list_tree.delete(item)
        for c in list_companies():
            self.comp_list_tree.insert("", "end", values=(c["code"], c["name"], c["created_by"], c["created_at"]))
        self._autofit_tree_columns(self.comp_list_tree)
        self._refresh_all_company_cbs()

    def _create_company_action(self) -> None:
        code = (self.new_comp_code_var.get() or "").strip().upper()
        name = (self.new_comp_name_var.get() or "").strip()
        if not code:
            messagebox.showwarning("Missing Code", "Please enter a Company Code (e.g. IESG, TECH).")
            return
        user_name = (self.current_user or {}).get("username", "") if self.current_user else ""
        try:
            res = create_company(code, name=name, created_by=user_name)
            self._audit("CREATE_COMPANY", "company", target_record=res["code"], details=f"Name={res['name']}")
            self.new_comp_code_var.set("")
            self.new_comp_name_var.set("")
            self._refresh_companies_list()
            self.comp_assign_target_var.set(res["code"])
            messagebox.showinfo("Company Saved", f"Company '{res['code']}' ({res['name']}) is now available across all tabs.")
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def _delete_company_action(self) -> None:
        sel = self.comp_list_tree.selection()
        if not sel:
            messagebox.showinfo("Select Company", "Select a custom company row to delete.")
            return
        code = str(self.comp_list_tree.item(sel[0], "values")[0])
        if not messagebox.askyesno("Delete Company", f"Delete custom company '{code}'?"):
            return
        try:
            delete_company(code)
            self._audit("DELETE_COMPANY", "company", target_record=code, details="Deleted custom company")
            self._refresh_companies_list()
        except Exception as exc:
            messagebox.showerror("Cannot Delete", str(exc))

    def _schedule_comp_assign_filter(self) -> None:
        aft = getattr(self, "_comp_assign_after", None)
        if aft is not None:
            try:
                self.after_cancel(aft)
            except Exception:
                pass
        self._comp_assign_after = self.after(140, lambda: self._refresh_comp_assign_tree(use_cache=True))

    def _refresh_comp_assign_tree(self, use_cache: bool = False) -> None:
        if not hasattr(self, "comp_assign_tree"):
            return
        for item in self.comp_assign_tree.get_children():
            self.comp_assign_tree.delete(item)
        only_none = self.comp_assign_mode_var.get().startswith("NONE")
        terms = (self.comp_assign_search_var.get() or "").strip().lower().split()

        if not use_cache or getattr(self, "_comp_assign_cache_mode", None) != only_none or not hasattr(self, "_comp_assign_cache_rows"):
            master_map = merged_master(self.policy)
            db_left_ids = get_db_left_ids()
            self._comp_assign_skipped_cache: dict[str, dict[str, object]] = {}
            display_rows: list[tuple[str, str, str, str, str, str, str, str]] = []

            for nid, rec in sorted(master_map.items(), key=lambda kv: (kv[1][5] or "NONE", (kv[1][0] or kv[1][2]).upper())):
                if nid in db_left_ids or is_left_id(nid, self.policy):
                    continue
                name = (rec[0] or rec[2] or "").strip()
                dept = (rec[1] or "").strip()
                raw_id = (rec[3] or nid).strip()
                typ = (rec[4] or "").strip()
                comp = (rec[5] or "NONE").strip().upper() or "NONE"
                reg = (rec[6] or "").strip()
                if only_none and comp != "NONE":
                    continue
                st = "Unassigned (Master)" if comp == "NONE" else "Active"
                display_rows.append((nid, raw_id, name, dept, comp, typ, reg, st))

            if only_none:
                for sk in list_skipped_generation_employees():
                    raw_sk = str(sk.get("emp_id") or "").strip()
                    nid = norm_id(raw_sk)
                    if not nid or nid in db_left_ids or is_left_id(nid, self.policy) or is_left_id(raw_sk, self.policy):
                        continue
                    m_rec = master_map.get(nid)
                    if m_rec and (m_rec[5] or "").strip().upper() not in ("", "NONE"):
                        continue
                    self._comp_assign_skipped_cache[nid] = sk
                    if m_rec:
                        continue  # Already added above as Unassigned (Master)
                    raw_id = str(sk.get("raw_emp_id") or raw_sk).strip()
                    name = str(sk.get("emp_name") or "").strip()
                    dept = str(sk.get("dept") or "").strip()
                    typ = str(sk.get("emp_type") or "ESSL").strip()
                    reason = str(sk.get("reason") or "Skipped (Generate)").strip()
                    display_rows.append((nid, raw_id, name, dept, "NONE", typ, "", reason))
            self._comp_assign_cache_rows = display_rows
            self._comp_assign_cache_mode = only_none

        for nid, raw_id, name, dept, comp, typ, reg, st in self._comp_assign_cache_rows:
            hay = f"{raw_id} {nid} {name} {dept} {comp} {typ} {reg} {st}".lower()
            if terms and not all(t in hay for t in terms):
                continue
            chk = "\u2611" if nid in self._comp_assign_checked else "\u2610"
            self.comp_assign_tree.insert(
                "", "end", iid=nid,
                values=(chk, raw_id, name, dept, comp, typ, reg, st),
            )
        if not use_cache:
            self._autofit_tree_columns(self.comp_assign_tree)
        self.comp_assign_checked_var.set(f"Checked: {len(self._comp_assign_checked)}")

    def _on_comp_assign_click(self, event: tk.Event) -> None:
        item = self.comp_assign_tree.identify_row(event.y)
        if not item:
            return
        if item in self._comp_assign_checked:
            self._comp_assign_checked.remove(item)
            chk = "\u2610"
        else:
            self._comp_assign_checked.add(item)
            chk = "\u2611"
        vals = list(self.comp_assign_tree.item(item, "values"))
        if vals:
            vals[0] = chk
            self.comp_assign_tree.item(item, values=vals)
        self.comp_assign_checked_var.set(f"Checked: {len(self._comp_assign_checked)}")

    def _toggle_all_comp_assign(self, checked: bool) -> None:
        for item in self.comp_assign_tree.get_children():
            if checked:
                self._comp_assign_checked.add(item)
                chk = "\u2611"
            else:
                self._comp_assign_checked.discard(item)
                chk = "\u2610"
            vals = list(self.comp_assign_tree.item(item, "values"))
            if vals:
                vals[0] = chk
                self.comp_assign_tree.item(item, values=vals)
        self.comp_assign_checked_var.set(f"Checked: {len(self._comp_assign_checked)}")

    def _assign_company_to_checked(self) -> None:
        if not self._comp_assign_checked:
            messagebox.showwarning("No Employees Checked", "Check one or more employees to assign a company.")
            return
        target_comp = (self.comp_assign_target_var.get() or "").strip().upper()
        if not target_comp or target_comp == "NONE":
            messagebox.showwarning("Select Company", "Choose a valid Company to assign.")
            return
        master_map = merged_master(self.policy)
        skipped_cache = getattr(self, "_comp_assign_skipped_cache", {})
        ids_to_update = [nid for nid in self._comp_assign_checked if nid in master_map or nid in skipped_cache]
        if not ids_to_update:
            return
        for nid in ids_to_update:
            if nid in master_map:
                rec = list(master_map[nid])
                while len(rec) < 10:
                    rec.append("")
                rec[5] = target_comp
                self.policy.custom_master[nid] = tuple(rec)
            else:
                sk = skipped_cache[nid]
                nm = str(sk.get("emp_name") or nid).strip()
                raw_id = str(sk.get("raw_emp_id") or nid).strip()
                dept = str(sk.get("dept") or "").strip()
                typ = str(sk.get("emp_type") or "ESSL").strip()
                self.policy.custom_master[nid] = (nm, dept, nm, raw_id, typ, target_comp, "", "", "No", "")
        save_config(self.policy)
        sync_master_to_db(self.policy)
        db_updated = assign_company_in_master_db(ids_to_update, target_comp)
        remove_skipped_generation_employees(ids_to_update)
        self._audit(
            "ASSIGN_MASTER_COMPANY", "master_employees",
            target_record=target_comp,
            details=f"Employees={len(ids_to_update)}, DBUpdated={db_updated}",
        )
        self._comp_assign_checked.clear()
        self._refresh_comp_assign_tree()
        if hasattr(self, "mst_tree"):
            self._refresh_master_tree()
        if hasattr(self, "final_tree"):
            self.after(150, self._refresh_final_attendance)
        self._log(f"Assigned company '{target_comp}' to {len(ids_to_update)} Master employee(s) & synced to DB.")
        messagebox.showinfo(
            "Company Assigned",
            f"Assigned '{target_comp}' to {len(ids_to_update)} employee(s) in Master & synced to DB.",
        )

    def _scan_form_j_for_unassigned(self) -> None:
        default_src = (self.gen_src_var.get() or "").strip() if hasattr(self, "gen_src_var") else ""
        path = default_src if (default_src and Path(default_src).exists()) else ""
        if not path or not messagebox.askyesno(
            "Scan Detailed Form J",
            f"Use the Form J currently selected in Tab 1?\n\n{path}\n\n(Click No to browse another Form J file.)",
        ):
            path = filedialog.askopenfilename(
                title="Select Detailed Form J or Attendance Register Workbook",
                filetypes=[("Excel Workbooks", "*.xlsx *.xls *.xlsm"), ("All files", "*.*")],
            )
        if not path:
            return
        try:
            cnt = scan_form_j_unassigned(path, self.policy)
            self._refresh_comp_assign_tree()
            messagebox.showinfo(
                "Form J Scanned",
                f"Found {cnt} non-LEFT employee(s) missing in Master or with NONE company.\n"
                "They are now listed under 'NONE / Unassigned Only'.",
            )
        except Exception as exc:
            messagebox.showerror("Scan Failed", str(exc))

    def _on_mst_double_click(self, event: tk.Event) -> None:
        item = self.mst_tree.identify_row(event.y)
        if not item:
            self._open_edit_employee_dialog()
            return
        vals = self.mst_tree.item(item, "values")
        if vals and len(vals) > 1:
            self._open_full_employee_editor(norm_id(str(vals[1])))

    def _on_comp_assign_double_click(self, event: tk.Event) -> None:
        item = self.comp_assign_tree.identify_row(event.y)
        if not item:
            return
        self._open_full_employee_editor(str(item))

    def _on_emp_tree_right_click(self, event: tk.Event, tree: ttk.Treeview) -> None:
        item = tree.identify_row(event.y)
        if not item:
            return
        tree.selection_set(item)
        if tree is self.mst_tree:
            vals = tree.item(item, "values")
            nid = norm_id(str(vals[1])) if vals and len(vals) > 1 else ""
        else:
            nid = str(item)
        if not nid:
            return

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(
            label="Edit Employee Record...",
            command=lambda: self._open_full_employee_editor(nid),
        )
        menu.add_command(
            label="Transfer Employee (Dept / Base Loc / Region)...",
            command=lambda: self._open_transfer_employee_dialog([nid]),
        )
        menu.add_command(
            label="Mark as LEFT (with Date of Exit)...",
            command=lambda: self._quick_mark_left_with_exit_date(nid),
        )
        comp_sub = tk.Menu(menu, tearoff=0)
        for c_code in get_company_codes():
            comp_sub.add_command(
                label=c_code,
                command=lambda cc=c_code: self._quick_assign_single_company(nid, cc),
            )
        menu.add_cascade(label="Assign Company", menu=comp_sub)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _quick_assign_single_company(self, nid: str, company_code: str) -> None:
        master_map = merged_master(self.policy)
        sk = getattr(self, "_comp_assign_skipped_cache", {}).get(nid, {})
        rec = master_map.get(nid)
        if rec:
            base = list(rec)
            while len(base) < 10:
                base.append("")
            base[5] = company_code
        else:
            nm = str(sk.get("emp_name") or nid).strip()
            raw_id = str(sk.get("raw_emp_id") or nid).strip()
            dp = str(sk.get("dept") or "").strip()
            tp = str(sk.get("emp_type") or "ESSL").strip()
            base = [nm, dp, nm, raw_id, tp, company_code, "", "", "No", ""]
        self.policy.custom_master[nid] = tuple(base)
        save_config(self.policy)
        sync_master_to_db(self.policy)
        assign_company_in_master_db([nid], company_code)
        remove_skipped_generation_employees([nid])
        self._audit("ASSIGN_MASTER_COMPANY", "master_employees", target_record=nid, details=f"Company={company_code}")
        self._refresh_comp_assign_tree()
        if hasattr(self, "mst_tree"):
            self._refresh_master_tree()
        if hasattr(self, "final_tree"):
            self.after(150, self._refresh_final_attendance)

    def _mark_exit_checked_or_selected(self) -> None:
        nids = sorted(self._comp_assign_checked)
        if not nids:
            sel = self.comp_assign_tree.selection()
            if sel:
                nids = [str(sel[0])]
        if not nids:
            messagebox.showwarning("No Employees Selected", "Check one or more employees (or select a row) to mark Exit / LEFT.")
            return
        self._mark_exit_for_nids(nids)

    def _quick_mark_left_with_exit_date(self, nid: str) -> None:
        self._mark_exit_for_nids([nid])

    def _mark_exit_for_nids(self, nids: list[str]) -> None:
        master_map = merged_master(self.policy)
        sk_cache = getattr(self, "_comp_assign_skipped_cache", {})
        targets: list[tuple[str, str, str, object, dict]] = []
        for nid in nids:
            rec = master_map.get(nid)
            sk = sk_cache.get(nid, {})
            emp_name = (rec[0] or rec[2]) if rec else str(sk.get("emp_name") or nid)
            raw_id = (rec[3] or nid) if rec else str(sk.get("raw_emp_id") or nid)
            targets.append((nid, raw_id, emp_name, rec, sk))
        if not targets:
            return

        # Warn if any employee being marked LEFT has an Active Salary Loan
        loan_warns: list[str] = []
        for nid_w, raw_w, nm_w, _, _ in targets:
            for ln in get_active_loans_for_employee(raw_w) + (get_active_loans_for_employee(nid_w) if nid_w != raw_w else []):
                line_w = f"{raw_w} ({nm_w}): Loan #{ln['id']} — Remaining {float(ln['remaining_principal']):,.2f}"
                if line_w not in loan_warns:
                    loan_warns.append(line_w)
        if loan_warns:
            if not messagebox.askyesno(
                "Active Salary Loan Warning",
                "The following employee(s) have ACTIVE Salary Loan balance(s):\n\n• "
                + "\n• ".join(loan_warns[:8])
                + "\n\nPlease settle/foreclose in '12. Salary Loan' if needed.\nContinue marking Exit / LEFT?",
            ):
                return

        dlg = tk.Toplevel(self)
        title_lbl = f"{targets[0][1]} ({targets[0][2]})" if len(targets) == 1 else f"{len(targets)} Employees"
        dlg.title(f"Mark Exit / LEFT — {title_lbl}")
        self._setup_modal_dialog(dlg, width=400, height=180)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        hdr = f"Employee: {targets[0][1]} | {targets[0][2]}" if len(targets) == 1 else f"Selected Employees: {len(targets)}"
        ttk.Label(frm, text=hdr, style="Card.TLabel", font=("Segoe UI", 9, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 8),
        )
        ttk.Label(frm, text="Date of Exit (DD-MMM-YYYY, optional):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        v_exit = tk.StringVar(value="")
        self._make_date_entry(frm, v_exit, width=16).grid(row=1, column=1, sticky="ew", padx=8, pady=4)

        def _confirm() -> None:
            ex_dt = parse_dmy_to_iso(v_exit.get().strip())
            try:
                backup_database_snapshot("before_mark_left_bulk")
            except Exception:
                pass
            for nid, raw_id, emp_name, rec, sk in targets:
                self.policy.custom_left_ids[nid] = f"{emp_name} (Exit: {ex_dt})" if ex_dt else emp_name
                if not rec:
                    self.policy.custom_master[nid] = (
                        emp_name, str(sk.get("dept") or ""), emp_name, raw_id,
                        str(sk.get("emp_type") or "ESSL"), "NONE", "", "", "No", "",
                    )
            save_config(self.policy)
            sync_master_to_db(self.policy)
            for nid, raw_id, _emp_name, _rec, _sk in targets:
                mark_employee_left_db(nid, exit_date=ex_dt)
                self._audit("MARK_LEFT", "master_employees", target_record=raw_id, details=f"ExitDate={ex_dt}")
                self._comp_assign_checked.discard(nid)
            dlg.destroy()
            self._refresh_comp_assign_tree()
            if hasattr(self, "mst_tree"):
                self._refresh_master_tree()
            self._refresh_kpi_cards()
            self._show_ff_clearance_dialog([(raw_id, emp_name) for _nid, raw_id, emp_name, _rec, _sk in targets])

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=2, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bf, text="Mark LEFT & Sync DB", style="Danger.TButton", command=_confirm).pack(side="left", padx=(0, 8))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="left")

    def _open_full_employee_editor(self, nid: str) -> None:
        master_map = merged_master(self.policy)
        sk = getattr(self, "_comp_assign_skipped_cache", {}).get(nid, {})
        rec = master_map.get(nid)
        if rec:
            cur_nm = rec[0] or rec[2]
            cur_dp = rec[1]
            cur_es = rec[2] or cur_nm
            cur_raw = rec[3] or nid
            cur_tp = rec[4] or "ESSL"
            cur_cp = rec[5] or "NONE"
            cur_rg = rec[6]
            cur_bl = rec[7]
            cur_co = rec[8] or "No"
            cur_sc = rec[9]
            cur_em = self.policy.emp_emails.get(nid, "")
        else:
            cur_raw = str(sk.get("raw_emp_id") or nid)
            cur_nm = str(sk.get("emp_name") or nid)
            cur_es = cur_nm
            cur_dp = str(sk.get("dept") or "")
            cur_cp = "NONE"
            cur_tp = str(sk.get("emp_type") or "ESSL")
            cur_rg, cur_bl, cur_co, cur_sc, cur_em = "", "", "No", "", ""

        hr_rec = get_hr_master_detail(nid) or {}
        is_cur_left = is_left_id(nid, self.policy) or (nid in get_db_left_ids()) or bool(hr_rec.get("is_left"))
        cur_exit_dt = ""
        left_lbl = str(self.policy.custom_left_ids.get(nid, ""))
        if "(Exit:" in left_lbl:
            cur_exit_dt = left_lbl.split("(Exit:", 1)[1].rstrip(")").strip()

        is_admin = bool(self.current_user and str(self.current_user.get("role", "")) == "Admin")
        uname = str((self.current_user or {}).get("username", "") or "")
        if not cur_exit_dt and hr_rec.get("date_of_exit"):
            cur_exit_dt = str(hr_rec.get("date_of_exit") or "")

        dlg = tk.Toplevel(self)
        dlg.title(f"Edit Employee Record — {cur_raw} ({cur_nm})")
        self._setup_modal_dialog(dlg, width=720, height=600, allow_minmax=True)
        outer = ttk.Frame(dlg, style="Card.TFrame", padding=10)
        outer.pack(fill="both", expand=True)

        nb = ttk.Notebook(outer)
        nb.pack(fill="both", expand=True)

        # Tab 1: Attendance & Master
        frm = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(frm, text="1. Attendance & Master")
        frm.columnconfigure(1, weight=1)

        v_nm = tk.StringVar(value=cur_nm)
        v_es = tk.StringVar(value=cur_es)
        v_dp = tk.StringVar(value=cur_dp)
        v_cp = tk.StringVar(value=cur_cp if cur_cp != "NONE" else (get_company_codes() or ["IAM"])[0])
        v_tp = tk.StringVar(value=cur_tp)
        v_stipend = tk.StringVar(value=str(hr_rec.get("stipend_amount") or ""))
        v_rg = tk.StringVar(value=cur_rg)
        v_bl = tk.StringVar(value=cur_bl)
        v_co = tk.StringVar(value=cur_co if cur_co in ("Yes", "No") else "No")
        v_sc = tk.StringVar(value=cur_sc)
        v_em = tk.StringVar(value=cur_em)
        v_left = tk.BooleanVar(value=is_cur_left)
        v_exit = tk.StringVar(value=fmt_dmy(cur_exit_dt))

        ttk.Label(frm, text="Emp ID:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Label(frm, text=cur_raw, style="Card.TLabel", font=("Segoe UI", 9, "bold")).grid(
            row=0, column=1, sticky="w", padx=8, pady=3,
        )
        for ri, (lbl, var) in enumerate((
            ("MIS / Full Name:", v_nm),
            ("ESSL Name:", v_es),
            ("Department:", v_dp),
            ("Region:", v_rg),
            ("Base Location:", v_bl),
            ("E-mail:", v_em),
        ), start=1):
            ttk.Label(frm, text=lbl, style="Card.TLabel").grid(row=ri, column=0, sticky="w", pady=3)
            if lbl == "Department:":
                self._make_lookup_combo(frm, var, "department", allow_add=True).grid(row=ri, column=1, sticky="ew", padx=8, pady=3)
            elif lbl == "Region:":
                self._make_lookup_combo(frm, var, "region", allow_add=True).grid(row=ri, column=1, sticky="ew", padx=8, pady=3)
            elif lbl == "Base Location:":
                self._make_lookup_combo(frm, var, "base_location", allow_add=True).grid(row=ri, column=1, sticky="ew", padx=8, pady=3)
            else:
                ttk.Entry(frm, textvariable=var).grid(row=ri, column=1, sticky="ew", padx=8, pady=3)

        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=3)
        ttk.Combobox(frm, textvariable=v_cp, values=get_company_codes(include_none=True), state="readonly").grid(
            row=7, column=1, sticky="ew", padx=8, pady=3,
        )
        ttk.Label(frm, text="Type:", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=3)
        cb_type_edit = ttk.Combobox(frm, textvariable=v_tp, values=["ESSL", "EFSR", "ESSL+EFSR"], state="readonly")
        cb_type_edit.grid(row=8, column=1, sticky="ew", padx=8, pady=3)
        lbl_stipend_edit = ttk.Label(frm, text="Stipend Amount:", style="Card.TLabel")
        lbl_stipend_edit.grid(row=9, column=0, sticky="w", pady=3)
        ent_stipend_edit = ttk.Entry(frm, textvariable=v_stipend)
        ent_stipend_edit.grid(row=9, column=1, sticky="ew", padx=8, pady=3)
        ttk.Label(frm, text="Scheme:", style="Card.TLabel").grid(row=10, column=0, sticky="w", pady=3)
        self._make_lookup_combo(frm, v_sc, "scheme", extra_defaults=ACTIVE_SCHEMES, allow_add=True).grid(
            row=10, column=1, sticky="ew", padx=8, pady=3,
        )
        ttk.Label(frm, text="CO Applicable:", style="Card.TLabel").grid(row=11, column=0, sticky="w", pady=3)
        ttk.Combobox(frm, textvariable=v_co, values=["No", "Yes"], state="readonly").grid(
            row=11, column=1, sticky="ew", padx=8, pady=3,
        )

        left_box = ttk.LabelFrame(frm, text=" Exit / LEFT Status ", padding=6)
        left_box.grid(row=12, column=0, columnspan=2, sticky="ew", pady=(6, 4))
        left_box.columnconfigure(2, weight=1)
        ttk.Checkbutton(left_box, text="Mark as LEFT", variable=v_left, style="Card.TCheckbutton").grid(
            row=0, column=0, sticky="w", padx=(0, 10),
        )
        ttk.Label(left_box, text="Date of Exit (DD-MMM-YYYY):", style="Card.TLabel").grid(row=0, column=1, sticky="w")
        self._make_date_entry(left_box, v_exit, width=14).grid(row=0, column=2, sticky="ew", padx=(6, 0))

        # Helper for HR Master extra tabs
        hr_vars: dict[str, tk.StringVar] = {}
        _DATE_FLDS_E = {"doj", "dob", "form_date", "review_3m_date", "review_6m_date", "confirmation_date", "internship_end_date"}
        _STATIC_DD_E = {
            "gender": ["Male", "Female", "Other"],
            "marital_status": ["Single", "Married", "Widowed", "Divorced"],
            "blood_group": ["A+", "A-", "B+", "B-", "O+", "O-", "AB+", "AB-"],
            "pf_applicable": ["YES", "NO"],
            "esic_applicable": ["YES", "NO"],
            "review_3m_conducted": ["Pending", "Yes", "No"],
            "review_6m_conducted": ["Pending", "Yes", "No"],
        }
        _LOOKUP_DD_E = {
            "designation": ("designation", True),
            "reporting_manager": ("reporting_manager", True),
            "location": ("location", True),
            "commitment": ("commitment", True),
            "salary_type": ("salary_type", True),
            "emergency_contact_relation": ("relation", True),
            "employee_category": ("employee_category", True),
        }

        def _build_hr_grid(parent_tab: ttk.Frame, spec: list[tuple[str, str, bool]]) -> None:
            parent_tab.columnconfigure(1, weight=1)
            parent_tab.columnconfigure(3, weight=1)
            for idx_f, (fld_k, lbl_txt, pii_mask) in enumerate(spec):
                r_i, c_i = divmod(idx_f, 2)
                raw_v = str(hr_rec.get(fld_k, "") or "")
                if fld_k in _DATE_FLDS_E:
                    raw_v = fmt_dmy(raw_v)
                disp_v = mask_pii_value(raw_v, pii_mask if isinstance(pii_mask, str) else "generic", allow_unmasked=is_admin) if pii_mask else raw_v
                sv = tk.StringVar(value=disp_v)
                hr_vars[fld_k] = sv
                ttk.Label(parent_tab, text=lbl_txt, style="Card.TLabel").grid(row=r_i, column=c_i * 2, sticky="w", pady=3, padx=(4, 4))
                if fld_k in _DATE_FLDS_E:
                    self._make_date_entry(parent_tab, sv).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                elif fld_k in _LOOKUP_DD_E:
                    cat, can_add = _LOOKUP_DD_E[fld_k]
                    self._make_lookup_combo(parent_tab, sv, cat, allow_add=can_add).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                elif fld_k in _STATIC_DD_E:
                    ttk.Combobox(parent_tab, textvariable=sv, values=_STATIC_DD_E[fld_k]).grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))
                else:
                    ent = ttk.Entry(parent_tab, textvariable=sv)
                    if pii_mask and not is_admin:
                        ent.configure(state="readonly")
                    ent.grid(row=r_i, column=c_i * 2 + 1, sticky="ew", pady=3, padx=(0, 8))

        t2 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t2, text="2. HR Job & Contact")
        _build_hr_grid(t2, [
            ("designation", "Designation:", False), ("reporting_manager", "Reporting Manager:", False),
            ("location", "Location (HR):", False), ("doj", "DOJ (DD-MMM-YYYY):", False),
            ("dob", "DOB (DD-MMM-YYYY):", False), ("gender", "Gender:", False),
            ("marital_status", "Marital Status:", False), ("blood_group", "Blood Group:", False),
            ("father_husband_name", "Father/Husband:", False), ("commitment", "Commitment:", False),
            ("salary_type", "Salary Type:", False), ("gmc_gpa", "GMC/GPA:", False),
            ("mobile_personal", "Mobile (Personal):", False), ("mobile_official", "Mobile (Official):", False),
            ("email_personal", "E-mail (Personal):", False), ("email_official", "E-mail (Official):", False),
            ("emergency_contact_name", "Emergency Name:", False), ("emergency_contact_relation", "Emergency Relation:", False),
            ("emergency_contact_number", "Emergency No.:", False), ("physical_disability", "Physical Disability:", False),
            ("form_date", "Form Date (DD-MMM-YYYY):", False),
        ])
        def _auto_fill_edit_mgr(*_a) -> None:
            v_rm = hr_vars.get("reporting_manager")
            if v_rm and not v_rm.get().strip():
                rk = v_rg.get().strip().upper()
                if rk:
                    rm_val = list_region_managers().get(rk, "")
                    if rm_val:
                        v_rm.set(rm_val)
        v_rg.trace_add("write", _auto_fill_edit_mgr)
        _auto_fill_edit_mgr()
        ttk.Label(t2, text="Base Location:", style="Card.TLabel").grid(row=11, column=0, sticky="w", pady=3, padx=(4, 4))
        self._make_lookup_combo(t2, v_bl, "base_location", allow_add=True).grid(row=11, column=1, sticky="ew", pady=3, padx=(0, 8))
        ttk.Label(t2, text="Region:", style="Card.TLabel").grid(row=11, column=2, sticky="w", pady=3, padx=(4, 4))
        self._make_lookup_combo(t2, v_rg, "region", allow_add=True).grid(row=11, column=3, sticky="ew", pady=3, padx=(0, 8))

        t3 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t3, text="3. KYC, Bank & Address")
        _build_hr_grid(t3, [
            ("aadhar_no", "Aadhar (12 Digits):", "aadhar"), ("pan_no", "PAN (10 Chars):", "pan"),
            ("pf_applicable", "PF Applicable:", False), ("esic_applicable", "ESIC Applicable:", False),
            ("uan_no", "UAN No:", False), ("esic_no", "ESIC No:", False),
            ("mlwf_lin_no", "MLWF LIN No:", False), ("bank_name", "Bank Name:", False),
            ("branch", "Branch:", False), ("account_no", "Account No.:", "account"),
            ("ifsc_code", "IFSC Code:", False), ("new_bank_ac", "New Bank A/C (Mar 26):", "account"),
            ("new_ifsc", "New IFSC (Mar 26):", False), ("permanent_address", "Permanent Address:", False),
            ("present_address", "Present Address:", False), ("comm_address", "Comm. Address:", False),
            ("aadhar_address", "Address as per Aadhar:", False),
        ])

        t4 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t4, text="4. Reviews, Category & Docs")
        _build_hr_grid(t4, [
            ("employee_category", "Employee Category:", False), ("internship_end_date", "Internship End Date:", False),
            ("review_3m_date", "3 Months Review:", False), ("review_3m_conducted", "3M Conducted:", False),
            ("review_6m_date", "6 Months Review:", False), ("review_6m_conducted", "6M Conducted:", False),
            ("confirmation_date", "Confirmation Date:", False), ("highest_qualification", "Qualification:", False),
            ("educational_docs", "Educational Docs:", False), ("original_doc_submitted", "Original Doc / Return:", False),
            ("file_allocation", "File Allocation:", False), ("old_emp_id", "Old Emp ID:", False),
            ("validation_flags", "Validation Flags:", False), ("source_sheet", "HR Sheet:", False),
        ])
        self._wire_internship_autocalc(hr_vars)
        self._wire_intern_type_and_stipend(
            v_tp, cb_type_edit, lbl_stipend_edit, ent_stipend_edit, v_stipend, v_sc, hr_vars,
        )
        get_family_str_edit, save_family_docs_edit = self._build_family_details_tab(nb, str(hr_rec.get("family_details") or ""), emp_id=nid)
        get_form_details_edit = self._build_form_details_tab(nb, hr_rec)

        t5_docs = ttk.Frame(nb, style="Card.TFrame", padding=10)
        nb.add(t5_docs, text="5. Documents")
        d_cols = ("did", "dtype", "ddate", "fname", "fsize", "by", "rem")
        d_tf = ttk.Frame(t5_docs, style="Card.TFrame")
        d_tf.pack(fill="both", expand=True)
        d_tf.rowconfigure(0, weight=1)
        d_tf.columnconfigure(0, weight=1)
        d_tree = ttk.Treeview(d_tf, columns=d_cols, show="headings", style="Modern.Treeview", height=8)
        for c, h, w in (
            ("did", "ID", 42), ("dtype", "Document Type", 160), ("ddate", "Date", 88),
            ("fname", "File Name", 170), ("fsize", "Size", 65), ("by", "By", 75), ("rem", "Remarks", 130),
        ):
            d_tree.heading(c, text=h)
            d_tree.column(c, width=w, minwidth=w, anchor="w")
        sb_dy = ttk.Scrollbar(d_tf, orient="vertical", command=d_tree.yview)
        sb_dx = ttk.Scrollbar(d_tf, orient="horizontal", command=d_tree.xview)
        d_tree.configure(yscrollcommand=sb_dy.set, xscrollcommand=sb_dx.set)
        d_tree.grid(row=0, column=0, sticky="nsew")
        sb_dy.grid(row=0, column=1, sticky="ns")
        sb_dx.grid(row=1, column=0, sticky="ew")

        def _reload_emp_docs_dlg() -> None:
            for iid in d_tree.get_children():
                d_tree.delete(iid)
            for dr in list_hr_employee_documents(emp_id=nid):
                kb = max(1, int(dr.get("file_size") or 0) // 1024)
                d_tree.insert("", "end", iid=f"doc_{dr['id']}", values=(
                    dr["id"], dr.get("doc_type", ""), fmt_dmy(dr.get("doc_date", "")),
                    dr.get("file_name", ""), f"{kb} KB", dr.get("uploaded_by", ""), dr.get("remarks", ""),
                ))
            self._autofit_tree_columns(d_tree)

        d_tree.bind("<Double-1>", lambda _e: self._view_emp_doc_by_id(
            int(d_tree.selection()[0].split("_")[1]), parent=dlg,
        ) if d_tree.selection() else None)
        d_bf = ttk.Frame(t5_docs, style="Card.TFrame")
        d_bf.pack(fill="x", pady=(8, 0))
        ttk.Button(
            d_bf, text="+ Upload Document...", style="Primary.TButton",
            command=lambda: self._open_upload_emp_doc_dialog(preset_emp_id=nid, on_saved=_reload_emp_docs_dlg, parent=dlg),
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            d_bf, text="View / Preview...", style="Secondary.TButton",
            command=lambda: self._view_emp_doc_by_id(int(d_tree.selection()[0].split("_")[1]), parent=dlg) if d_tree.selection() else None,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            d_bf, text="Download...", style="Secondary.TButton",
            command=lambda: self._download_emp_doc_by_id(int(d_tree.selection()[0].split("_")[1]), parent=dlg) if d_tree.selection() else None,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            d_bf, text="Download All (.zip)...", style="Secondary.TButton",
            command=lambda: self._download_emp_docs_zip(nid, parent=dlg),
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            d_bf, text="Delete", style="Danger.TButton",
            command=lambda: (self._delete_emp_doc_by_id(int(d_tree.selection()[0].split("_")[1]), parent=dlg), _reload_emp_docs_dlg()) if d_tree.selection() else None,
        ).pack(side="left")
        _reload_emp_docs_dlg()

        def _save() -> None:
            comp_val = (v_cp.get() or "").strip().upper() or "NONE"
            nm_val = v_nm.get().strip() or cur_raw
            es_val = v_es.get().strip() or nm_val
            self.policy.custom_master[nid] = (
                nm_val, v_dp.get().strip(), es_val, cur_raw,
                v_tp.get().strip() or "ESSL", comp_val, v_rg.get().strip(),
                v_bl.get().strip(), v_co.get().strip() or "No", v_sc.get().strip(),
            )
            invalidate_master_cache()
            em_val = v_em.get().strip()
            if em_val:
                self.policy.emp_emails[nid] = em_val
            else:
                self.policy.emp_emails.pop(nid, None)

            marked_left = bool(v_left.get())
            ex_dt = parse_dmy_to_iso(v_exit.get().strip()) if marked_left else ""
            if marked_left:
                self.policy.reactivated_ids.discard(nid)
                self.policy.custom_left_ids[nid] = f"{nm_val} (Exit: {fmt_dmy(ex_dt)})" if ex_dt else nm_val
            else:
                self.policy.custom_left_ids.pop(nid, None)
                self.policy.reactivated_ids.add(nid)

            # Save HR Master details (preserving masked fields if non-Admin)
            updated_hr = dict(hr_rec)
            updated_hr["emp_id"] = nid
            updated_hr["raw_emp_id"] = str(hr_rec.get("raw_emp_id") or cur_raw)
            updated_hr["emp_name_aadhar"] = nm_val
            updated_hr["company"] = comp_val
            updated_hr["department"] = v_dp.get().strip()
            updated_hr["region"] = v_rg.get().strip()
            updated_hr["is_left"] = 1 if marked_left else 0
            updated_hr["date_of_exit"] = ex_dt
            for fk, sv in hr_vars.items():
                if not is_admin and fk in ("aadhar_no", "pan_no", "account_no", "new_bank_ac"):
                    continue
                val_s = sv.get().strip()
                if fk in _DATE_FLDS_E:
                    val_s = parse_dmy_to_iso(val_s)
                updated_hr[fk] = val_s
            updated_hr["family_details"] = get_family_str_edit()
            updated_hr.update(get_form_details_edit())
            updated_hr["stipend_amount"] = v_stipend.get().strip() if v_tp.get().strip() == "Paid" else ""
            if not updated_hr.get("internship_end_date") and updated_hr.get("doj") and updated_hr.get("employee_category"):
                updated_hr["internship_end_date"] = calc_internship_end_date(str(updated_hr["doj"]), str(updated_hr["employee_category"]))
            if em_val and not updated_hr.get("email_official"):
                updated_hr["email_official"] = em_val
            upsert_hr_master_details([updated_hr], updated_by=uname)
            save_family_docs_edit(nid, uname)

            save_config(self.policy)
            sync_master_to_db(self.policy)
            if marked_left:
                mark_employee_left_db(nid, exit_date=ex_dt)
            else:
                mark_employee_active_db(nid)
                if comp_val != "NONE":
                    assign_company_in_master_db([nid], comp_val)
                    remove_skipped_generation_employees([nid])
            self._audit(
                "EDIT_EMP_RECORD", "master_employees", target_record=cur_raw,
                details=f"Company={comp_val}, LEFT={marked_left}, Exit={ex_dt}",
            )
            dlg.destroy()
            self._refresh_comp_assign_tree()
            if hasattr(self, "mst_tree"):
                self._refresh_master_tree()
            if hasattr(self, "final_tree"):
                self.after(150, self._refresh_final_attendance)
            self._refresh_kpi_cards()
            if marked_left:
                self._show_ff_clearance_dialog([(cur_raw, cur_nm)])

        def _gen_pdf_here() -> None:
            tmp_rec = dict(hr_rec)
            tmp_rec["emp_id"] = nid
            tmp_rec["raw_emp_id"] = cur_raw
            tmp_rec["emp_name_aadhar"] = v_nm.get().strip() or cur_nm
            tmp_rec["company"] = (v_cp.get() or "").strip().upper()
            tmp_rec["department"] = v_dp.get().strip()
            tmp_rec["region"] = v_rg.get().strip()
            tmp_rec["base_location"] = v_bl.get().strip()
            for fk, sv in hr_vars.items():
                val_s = sv.get().strip()
                if fk in _DATE_FLDS_E:
                    val_s = parse_dmy_to_iso(val_s) or val_s
                tmp_rec[fk] = val_s
            tmp_rec["family_details"] = get_family_str_edit()
            tmp_rec.update(get_form_details_edit())
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title="Save Personal Data Form PDF",
                initialfile=f"Personal_Data_Form_{cur_raw}_{re.sub(r'[^A-Za-z0-9_-]+', '_', cur_nm)}.pdf",
                defaultextension=".pdf",
                filetypes=[("PDF Document", "*.pdf")],
            )
            if not out_p:
                return
            try:
                generate_personal_data_form_pdf(tmp_rec, out_p)
                if messagebox.askyesno("PDF Generated", f"Saved to:\n{out_p}\n\nOpen now?", parent=dlg):
                    self._open_path(out_p, folder_only=False)
            except Exception as _pe:
                messagebox.showerror("PDF Error", str(_pe), parent=dlg)

        bf = ttk.Frame(outer, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Personal Data Form (.pdf)...", style="Secondary.TButton", command=_gen_pdf_here).pack(side="left")
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Save & Sync to DB", style="Primary.TButton", command=_save).pack(side="right")
        dlg.update_idletasks()
        sw = max(800, dlg.winfo_screenwidth())
        sh = max(600, dlg.winfo_screenheight())
        rw = min(max(780, dlg.winfo_reqwidth() + 20), sw - 60)
        rh = min(max(580, dlg.winfo_reqheight() + 20), sh - 80)
        px = max(0, (sw - rw) // 2)
        py = max(0, (sh - rh) // 2)
        dlg.minsize(min(rw, 680), min(rh, 520))
        dlg.geometry(f"{rw}x{rh}+{px}+{py}")

    def _export_company_mapping(self) -> None:
        master_map = merged_master(self.policy)
        export_rows: list[tuple[str, str, str, str, str, str, str, str]] = []
        for item in self.comp_assign_tree.get_children():
            vals = self.comp_assign_tree.item(item, "values")
            if not vals:
                continue
            nid = str(item)
            sc = master_map[nid][9] if nid in master_map else ""
            export_rows.append((
                str(vals[1]), str(vals[2]), str(vals[3]), str(vals[4]),
                str(vals[5]), str(vals[6]), sc, str(vals[7]),
            ))
        if not export_rows:
            messagebox.showinfo("Nothing to Export", "No employee rows are currently displayed to export.")
            return
        out_path = filedialog.asksaveasfilename(
            title="Export Employee Company Mapping",
            defaultextension=".xlsx",
            initialfile="Employee_Company_Mapping.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            cnt = export_company_mapping_excel(export_rows, out_path, policy=self.policy)
            messagebox.showinfo("Export Complete", f"Exported {cnt} employee mapping row(s) to:\n{out_path}")
        except Exception as exc:
            messagebox.showerror("Export Failed", str(exc))

    def _upload_company_mapping(self) -> None:
        path = filedialog.askopenfilename(
            title="Upload Employee Company Mapping Workbook",
            filetypes=[("Excel Workbooks", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        user_name = (self.current_user or {}).get("username", "") if self.current_user else ""
        try:
            res = import_company_mapping_excel(path, self.policy, created_by=user_name)
            save_config(self.policy)
            self._audit(
                "UPLOAD_COMPANY_MAPPING", "master_employees",
                target_record=Path(path).name,
                details=f"Updated={res.get('updated', 0)}, Skipped={res.get('skipped', 0)}",
            )
            self._refresh_companies_list()
            self._refresh_comp_assign_tree()
            if hasattr(self, "mst_tree"):
                self._refresh_master_tree()
            if hasattr(self, "final_tree"):
                self.after(150, self._refresh_final_attendance)
            messagebox.showinfo(
                "Mapping Uploaded",
                f"Updated & synced {res.get('updated', 0)} employee(s) into Master & DB.\n"
                f"Skipped (blank/NONE Company): {res.get('skipped', 0)}",
            )
        except Exception as exc:
            messagebox.showerror("Upload Failed", str(exc))

    def _startup_archive_db_conflicts(self) -> None:
        try:
            archive_db_conflicts()
        except Exception:
            pass

    def _on_app_close(self) -> None:
        try:
            proc = getattr(self, "_onb_cf_proc", None)
            if proc is not None and proc.poll() is None:
                proc.terminate()
        except Exception:
            pass
        try:
            srv = getattr(self, "_onb_http_server", None)
            if srv is not None:
                srv.shutdown()
                srv.server_close()
        except Exception:
            pass
        try:
            if get_mirror_db_setting() or detect_nextcloud_db_conflicts():
                sync_db_safe(archive_conflicts=True)
        except Exception:
            pass
        try:
            tmp_docs = Path(tempfile.gettempdir()) / "AttendanceGen_Docs"
            if tmp_docs.exists():
                shutil.rmtree(tmp_docs, ignore_errors=True)
        except Exception:
            pass
        self.destroy()

    def _open_sync_db_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Database Sync & Nextcloud Conflict Protection")
        self._setup_modal_dialog(dlg, width=620, height=340)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        src = db_path()
        mirror_var = tk.StringVar(value=get_mirror_db_setting())
        status_var = tk.StringVar(value="Checking DB status...")

        ttk.Label(frm, text="Primary DB:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Label(frm, text=str(src), style="Muted.TLabel").grid(row=0, column=1, columnspan=2, sticky="w", padx=6, pady=4)

        ttk.Label(frm, text="Mirror DB Folder:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=mirror_var).grid(row=1, column=1, sticky="ew", padx=6, pady=4)

        def _browse_mirror() -> None:
            chosen = filedialog.askdirectory(parent=dlg, title="Select Mirror DB Folder")
            if chosen:
                mirror_var.set(chosen)

        ttk.Button(frm, text="Browse...", style="Secondary.TButton", command=_browse_mirror).grid(row=1, column=2, pady=4)

        ttk.Label(
            frm,
            text=(
                "Nextcloud Protection: Cloud-synced DBs automatically use DELETE journal mode "
                "(no -wal/-shm sidecar files) with busy_timeout=30s and FULL sync.\n"
                "Mirror Sync uses SQLite .backup() + quick_check + atomic replace."
            ),
            style="Muted.TLabel",
            justify="left",
            wraplength=570,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 8))

        ttk.Label(frm, textvariable=status_var, style="Card.TLabel", justify="left", wraplength=570).grid(
            row=3, column=0, columnspan=3, sticky="w", pady=(4, 12)
        )

        def _refresh_status() -> None:
            conflicts = detect_nextcloud_db_conflicts(src)
            jmode = "unknown"
            try:
                import sqlite3 as _sq
                c = _sq.connect(str(src), timeout=5.0)
                jmode = str(c.execute("PRAGMA journal_mode;").fetchone()[0]).upper()
                c.close()
            except Exception as exc:
                jmode = f"err ({exc})"
            status_var.set(
                f"Journal Mode: {jmode}   |   Nextcloud Conflict Copies Found: {len(conflicts)}"
                + (f"\nFiles: {', '.join(p.name for p in conflicts[:5])}" if conflicts else "")
            )

        def _run_sync() -> None:
            set_mirror_db_setting(mirror_var.get().strip())
            res = sync_db_safe(source_db=src, mirror_dir=mirror_var.get().strip(), archive_conflicts=True, wait_seconds=30.0)
            _refresh_status()
            if res.get("ok"):
                moved_n = len(res.get("conflicts_archived") or [])
                m_msg = f"\nMirror DB synced: {res.get('mirror_db')}" if res.get("mirror_synced") else ""
                messagebox.showinfo(
                    "DB Sync Complete",
                    f"Journal Mode: {str(res.get('journal_mode', '')).upper()}\n"
                    f"Integrity: {res.get('integrity')}\n"
                    f"Conflict Copies Archived: {moved_n}{m_msg}",
                    parent=dlg,
                )
                self.after(200, lambda: self._check_for_updates(silent_if_latest=True))
            else:
                messagebox.showerror("DB Sync Failed", res.get("error") or "Unknown error", parent=dlg)

        def _save_mirror_only() -> None:
            saved = set_mirror_db_setting(mirror_var.get().strip())
            messagebox.showinfo("Saved", f"Mirror DB folder saved:\n{saved or '(Disabled)'}", parent=dlg)

        btn_row = ttk.Frame(frm, style="Card.TFrame")
        btn_row.grid(row=4, column=0, columnspan=3, sticky="e", pady=(4, 0))
        ttk.Button(btn_row, text="Save Mirror Path", style="Secondary.TButton", command=_save_mirror_only).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="Sync & Clean Conflicts Now", style="Accent.TButton", command=_run_sync).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="left")
        _refresh_status()

    def _open_push_update_dialog(self) -> None:
        if self.current_user and str(self.current_user.get("role", "")) != "Admin":
            messagebox.showinfo("Admin Only", "Only Admin users can push application updates to the database.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Push App Update Through Database")
        self._setup_modal_dialog(dlg, width=560, height=300)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        cur_exe = Path(sys.executable) if getattr(sys, "frozen", False) else Path("dist") / f"AttendanceGen_{APP_VERSION}.exe"
        exe_var = tk.StringVar(value=str(cur_exe) if cur_exe.exists() else "")
        ver_var = tk.StringVar(value=APP_VERSION)
        notes_var = tk.StringVar()

        ttk.Label(frm, text="Executable (.exe):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=exe_var).grid(row=0, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(
            frm, text="Browse...", style="Secondary.TButton",
            command=lambda: exe_var.set(filedialog.askopenfilename(parent=dlg, filetypes=[("Executable", "*.exe")]) or exe_var.get()),
        ).grid(row=0, column=2, pady=4)

        ttk.Label(frm, text="Version (e.g. 3.2):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=ver_var, width=14).grid(row=1, column=1, sticky="w", padx=6, pady=4)
        ttk.Label(frm, text="Release Notes:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=notes_var).grid(row=2, column=1, columnspan=2, sticky="ew", padx=6, pady=4)

        latest = get_latest_app_release_meta()
        cur_db_txt = f"Latest in DB: v{latest['version']} ({latest['published_at']})" if latest else "Latest in DB: None yet"
        ttk.Label(frm, text=cur_db_txt, style="Muted.TLabel").grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 4))
        ttk.Label(
            frm,
            text="All client PCs connected to this shared database will automatically detect and install this update on launch or via 'Check Updates'.",
            style="Muted.TLabel", wraplength=510,
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(2, 10))

        def _push() -> None:
            ep = exe_var.get().strip()
            if not ep or not os.path.exists(ep):
                messagebox.showwarning("Missing File", "Select a valid .exe file first.", parent=dlg)
                return
            push_btn.configure(state="disabled")
            self._set_busy(True, "Waiting for DB sync & pushing update...")

            def _push_worker() -> None:
                try:
                    # Wait for any active DB sync before & after publishing so DB stays cleanly synced
                    sync_db_safe(archive_conflicts=True, wait_seconds=30.0)
                    pub_by = str(self.current_user["username"]) if self.current_user else os.environ.get("USERNAME", "Admin")
                    res = publish_app_release_to_db(ver_var.get(), Path(ep), notes_var.get(), published_by=pub_by)
                    sync_res = sync_db_safe(archive_conflicts=True, wait_seconds=30.0)
                    self._audit("PUBLISHED_UPDATE", "App Release", f"v{res['version']}", f"{res['exe_name']} ({res['file_size']} bytes)")

                    def _ok_ui() -> None:
                        messagebox.showinfo(
                            "Update Pushed to DB",
                            f"Published v{res['version']} to database & synced!\n"
                            f"Size: {int(res['file_size']):,} bytes\n"
                            f"DB Integrity: {sync_res.get('integrity', 'ok')}\n"
                            "Users will automatically detect and install this update once synced.",
                            parent=dlg,
                        )
                        dlg.destroy()

                    self.after(0, _ok_ui)
                except Exception as exc:
                    self.after(0, lambda m=str(exc): (push_btn.configure(state="normal"), messagebox.showerror("Push Error", m, parent=dlg)))
                finally:
                    self._set_busy(False, "Ready")

            threading.Thread(target=_push_worker, daemon=True).start()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=5, column=0, columnspan=3, sticky="ew")
        ttk.Button(btns, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="left")
        push_btn = ttk.Button(btns, text="Push Update to Database", style="Primary.TButton", command=_push)
        push_btn.pack(side="right")

    def _periodic_update_sync_poll(self) -> None:
        """Periodically check if a synced DB update arrived so open clients auto-detect it after DB sync finishes."""
        try:
            if not getattr(self, "_is_busy", False):
                self._check_for_updates(silent_if_latest=True)
        except Exception:
            pass
        self.after(180000, self._periodic_update_sync_poll)

    def _apply_db_update(self, meta: dict[str, object], from_auto: bool = False) -> None:
        if getattr(self, "_is_busy", False):
            # Wait until active operation finishes before prompting/restarting for update
            self.after(3000, lambda m=meta, fa=from_auto: self._apply_db_update(m, from_auto=fa))
            return
        nv = str(meta["version"])
        sig = (nv, str(meta.get("sha256") or ""))
        if from_auto and self._dismissed_update_sig == sig:
            return
        notes = str(meta.get("release_notes") or "").strip()
        prompt = (
            f"A new version v{nv} is available in the database!\n"
            f"(Current: v{APP_VERSION}  |  Published: {meta.get('published_at', '')})"
            + (f"\n\nNotes: {notes}" if notes else "")
            + "\n\nInstall update from database and restart now?"
        )
        if not messagebox.askyesno("Update Available", prompt):
            self._dismissed_update_sig = sig
            return
        try:
            if getattr(sys, "frozen", False):
                import hashlib as _hl_u
                import secrets as _sec_u
                target_exe = Path(sys.executable)
                staging = Path(tempfile.gettempdir()) / f"AttendanceGen_{nv}_{_sec_u.token_hex(4)}_update.exe"
                extract_app_release_exe(nv, staging)
                exp_sha = str(meta.get("sha256") or "").strip().lower()
                if exp_sha:
                    act_sha = _hl_u.sha256(staging.read_bytes()).hexdigest().lower()
                    if act_sha != exp_sha:
                        try:
                            staging.unlink(missing_ok=True)
                        except Exception:
                            pass
                        raise RuntimeError("Update integrity check failed (SHA-256 mismatch). Aborting update.")
                bat_p = Path(tempfile.gettempdir()) / f"agy_upd_{_sec_u.token_hex(6)}.cmd"
                pid = os.getpid()
                bat_src = (
                    "@echo off\r\n"
                    "set \"_MEIPASS2=\"\r\n"
                    "set \"_PYI_APPLICATION_HOME_DIR=\"\r\n"
                    "set \"TCL_LIBRARY=\"\r\n"
                    "set \"TK_LIBRARY=\"\r\n"
                    "set /a w=0\r\n"
                    ":waitloop\r\n"
                    f"tasklist /FI \"PID eq {pid}\" 2>NUL | find /I \"{pid}\" >NUL\r\n"
                    "if %errorlevel%==0 (\r\n"
                    "  set /a w+=1\r\n"
                    "  if %w% LSS 20 (\r\n"
                    "    ping -n 2 127.0.0.1 >NUL\r\n"
                    "    goto waitloop\r\n"
                    "  )\r\n"
                    ")\r\n"
                    "set /a tries=0\r\n"
                    ":copyloop\r\n"
                    f"copy /Y \"{staging}\" \"{target_exe}\" >NUL 2>&1\r\n"
                    "if %errorlevel%==0 (\r\n"
                    f"  del /Q \"{staging}\" >NUL 2>&1\r\n"
                    f"  start \"\" \"{target_exe}\"\r\n"
                    "  goto done\r\n"
                    ")\r\n"
                    "set /a tries+=1\r\n"
                    "if %tries% LSS 15 (\r\n"
                    "  ping -n 2 127.0.0.1 >NUL\r\n"
                    "  goto copyloop\r\n"
                    ")\r\n"
                    f"start \"\" \"{staging}\"\r\n"
                    ":done\r\n"
                    "del \"%~f0\" >NUL 2>&1\r\n"
                )
                bat_p.write_text(bat_src, encoding="utf-8")
                clean_env = dict(os.environ)
                for pyi_k in ("_MEIPASS2", "_PYI_APPLICATION_HOME_DIR", "TCL_LIBRARY", "TK_LIBRARY"):
                    clean_env.pop(pyi_k, None)
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
                subprocess.Popen(["cmd.exe", "/c", str(bat_p)], creationflags=flags, close_fds=True, env=clean_env)
                try:
                    self.quit()
                except Exception:
                    pass
                self.destroy()
                return
            else:
                out_p = filedialog.asksaveasfilename(
                    title=f"Save v{nv} Executable",
                    initialfile=str(meta.get("exe_name") or f"AttendanceGen_{nv}.exe"),
                    defaultextension=".exe",
                    filetypes=[("Executable", "*.exe")],
                )
                if out_p:
                    extract_app_release_exe(nv, Path(out_p))
                    messagebox.showinfo("Extracted", f"Saved v{nv} to:\n{out_p}")
        except Exception as exc:
            messagebox.showerror("Update Error", str(exc))

    def _check_for_updates(self, silent_if_latest: bool = False) -> None:
        def worker() -> None:
            # 1. Check shared attendance.db app_releases first (works even without Nextcloud file copy)
            try:
                meta = get_latest_app_release_meta()
                if meta:
                    ver_newer = version_tuple(str(meta["version"])) > version_tuple(APP_VERSION)
                    same_ver_new_hash = False
                    if (
                        not ver_newer
                        and getattr(sys, "frozen", False)
                        and version_tuple(str(meta["version"])) == version_tuple(APP_VERSION)
                        and str(meta.get("sha256") or "")
                    ):
                        import hashlib as _hl
                        cur_sha = _hl.sha256(Path(sys.executable).read_bytes()).hexdigest()
                        same_ver_new_hash = (cur_sha != str(meta["sha256"]))
                    if ver_newer or same_ver_new_hash:
                        self.after(0, lambda m=meta, s=silent_if_latest: self._apply_db_update(m, from_auto=s))
                        return
            except Exception:
                pass

            if silent_if_latest:
                return

            # 2. Check Nextcloud / Shared DB parent folder for newer AttendanceGen_*.exe
            try:
                db_dir = get_db_dir_setting()
                found_exes: list[tuple[tuple[int, ...], str, Path]] = []
                for folder in (db_dir, db_dir.parent):
                    if folder.exists():
                        for fp in folder.glob("AttendanceGen_*.exe"):
                            ver_s = fp.stem.replace("AttendanceGen_", "").strip().lstrip("v")
                            try:
                                vtup = tuple(int(x) for x in ver_s.split("."))
                                found_exes.append((vtup, ver_s, fp))
                            except ValueError:
                                pass
                cur_tup = tuple(int(x) for x in APP_VERSION.split("."))
                newer = [x for x in found_exes if x[0] > cur_tup]
                if newer:
                    newer.sort(reverse=True)
                    _, nv, npath = newer[0]
                    self.after(0, lambda: (
                        messagebox.showinfo("Update Available", f"Current Version: v{APP_VERSION}\nNewer version v{nv} found in shared folder:\n{npath}"),
                        self._open_path(str(npath), folder_only=True),
                    ))
                    return
            except Exception:
                pass

            # 3. Check GitHub tags (works for public repos)
            try:
                req = urllib.request.Request(
                    "https://api.github.com/repos/gogreenpune9-cyber/Attendance/tags",
                    headers={"User-Agent": f"AttendanceGen/{APP_VERSION}"},
                )
                with urllib.request.urlopen(req, timeout=8) as resp:
                    tags = json.loads(resp.read().decode("utf-8"))
                latest = str(tags[0]["name"]) if tags else f"v{APP_VERSION}"
                msg = f"Current Version: v{APP_VERSION}\nLatest GitHub Tag: {latest}"
                self.after(0, lambda: messagebox.showinfo("Update Check", msg))
            except Exception as exc:
                err_s = str(exc)
                if "404" in err_s:
                    msg = (
                        f"Current Version: v{APP_VERSION}\n\n"
                        "You are on the latest version in the database."
                    )
                else:
                    msg = f"Current Version: v{APP_VERSION}\nCould not check GitHub ({err_s})."
                self.after(0, lambda m=msg: messagebox.showinfo("Update Check", m))

        threading.Thread(target=worker, daemon=True).start()

    def _has_perm(self, perm_key: str) -> bool:
        if not self.current_user:
            return True
        if str(self.current_user.get("role", "")) == "Admin":
            return True
        perms = self.current_user.get("permissions") or []
        return perm_key in perms

    def _prompt_login_gate(self) -> bool:
        """Show centered Sign In dialog while root is withdrawn; return True on active login."""
        result = {"ok": False}
        dlg = tk.Toplevel(self)
        dlg.title(f"AttendanceGen v{APP_VERSION} — Sign In")
        dlg.configure(bg=self._cur_theme()["bg_card"])
        w, h = 480, 315
        sx = max(0, (dlg.winfo_screenwidth() - w) // 2)
        sy = max(0, (dlg.winfo_screenheight() - h) // 2)
        dlg.geometry(f"{w}x{h}+{sx}+{sy}")
        dlg.resizable(False, False)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        dlg.deiconify()
        dlg.lift()
        dlg.attributes("-topmost", True)
        dlg.after(150, lambda: dlg.attributes("-topmost", False) if dlg.winfo_exists() else None)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        u_var = tk.StringVar(value="Test" if not has_admin_user() else "")
        p_var = tk.StringVar()
        db_lbl_var = tk.StringVar(value=f"DB: {db_path()}")
        ttk.Label(frm, text="Sign in to AttendanceGen", style="Card.TLabel", font=("Segoe UI", 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 8),
        )
        ttk.Label(frm, text="Username:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        u_ent = ttk.Entry(frm, textvariable=u_var)
        u_ent.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(frm, text="Password:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        p_ent = ttk.Entry(frm, textvariable=p_var, show="*")
        p_ent.grid(row=2, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(
            frm, text="Default limited user: Test (leave password blank)", style="Muted.TLabel",
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 2))
        ttk.Label(
            frm, textvariable=db_lbl_var, style="Muted.TLabel", wraplength=440,
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 2))
        err_lbl = ttk.Label(frm, text="", style="Muted.TLabel", foreground="#DC2626")
        err_lbl.grid(row=5, column=0, columnspan=2, sticky="w", pady=(2, 6))

        def _pick_db_folder() -> None:
            folder = filedialog.askdirectory(
                parent=dlg,
                title="Select Shared Database Folder (containing attendance.db)",
                initialdir=str(get_db_dir_setting()),
            )
            if not folder:
                return
            try:
                new_db = set_db_dir_setting(Path(folder), migrate=True)
                db_lbl_var.set(f"DB: {new_db}")
                err_lbl.configure(text="")
                if not u_var.get().strip() or u_var.get().strip().lower() == "test":
                    u_var.set("Test" if not has_admin_user() else "")
            except Exception as exc:
                err_lbl.configure(text=f"DB error: {exc}")

        _login_state: dict[str, float | int] = {"fails": 0, "lock_until": 0.0}

        def _try_login(_e=None) -> None:
            import time as _t_lg
            now_l = _t_lg.time()
            if now_l < float(_login_state["lock_until"]):
                rem_s = int(float(_login_state["lock_until"]) - now_l) + 1
                err_lbl.configure(text=f"Too many failed attempts. Try again in {rem_s}s.")
                return
            try:
                user = authenticate_app_user(u_var.get(), p_var.get())
            except ValueError as exc:
                err_lbl.configure(text=str(exc))
                return
            if not user:
                _login_state["fails"] = int(_login_state["fails"]) + 1
                if int(_login_state["fails"]) >= 5:
                    _login_state["lock_until"] = now_l + 60.0
                    _login_state["fails"] = 0
                    err_lbl.configure(text="Too many failed attempts. Locked for 60 seconds.")
                else:
                    left_a = 5 - int(_login_state["fails"])
                    err_lbl.configure(text=f"Invalid username or password ({left_a} attempts left).")
                return
            _login_state["fails"] = 0
            self.current_user = user
            result["ok"] = True
            dlg.destroy()

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(btns, text="Exit", style="Secondary.TButton", command=dlg.destroy).pack(side="left")
        ttk.Button(btns, text="Set DB Folder...", style="Secondary.TButton", command=_pick_db_folder).pack(side="left", padx=(8, 0))
        ttk.Button(btns, text="Sign In", style="Primary.TButton", command=_try_login).pack(side="right")
        u_ent.bind("<Return>", _try_login)
        p_ent.bind("<Return>", _try_login)
        u_ent.focus_set()
        self.wait_window(dlg)
        return result["ok"]

    def _open_app_users_dialog(self) -> None:
        if has_admin_user() and (not self.current_user or str(self.current_user.get("role", "")) != "Admin"):
            uname = self.current_user["username"] if self.current_user else ""
            urole = self.current_user["role"] if self.current_user else ""
            messagebox.showinfo(
                "Admin Only",
                f"Signed in as '{uname}' ({urole}).\n"
                "Only an Admin user can access Application Users.",
            )
            return

        dlg = tk.Toplevel(self)
        dlg.title("Application Users — Create, Edit, Permissions & Deactivate")
        self._setup_modal_dialog(dlg, width=900, height=700)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)

        add_f = ttk.LabelFrame(frm, text=" User Details & Access Permissions ", padding=8)
        add_f.pack(fill="x", pady=(0, 8))
        add_f.columnconfigure(1, weight=1)
        add_f.columnconfigure(3, weight=1)
        u_var = tk.StringVar()
        n_var = tk.StringVar()
        r_var = tk.StringVar(value="Admin" if not has_admin_user() else "HR")
        pw_var = tk.StringVar()

        ttk.Label(add_f, text="Username:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(add_f, textvariable=u_var, width=16).grid(row=0, column=1, sticky="ew", padx=6, pady=3)
        ttk.Label(add_f, text="Full Name:", style="Card.TLabel").grid(row=0, column=2, sticky="w", pady=3)
        ttk.Entry(add_f, textvariable=n_var, width=22).grid(row=0, column=3, sticky="ew", padx=6, pady=3)

        ttk.Label(add_f, text="Role:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=3)
        role_cb = ttk.Combobox(add_f, textvariable=r_var, values=["Admin", "HR", "Viewer"], state="readonly", width=12)
        role_cb.grid(row=1, column=1, sticky="w", padx=6, pady=3)
        ttk.Label(add_f, text="Password (new):", style="Card.TLabel").grid(row=1, column=2, sticky="w", pady=3)
        ttk.Entry(add_f, textvariable=pw_var, show="*", width=22).grid(row=1, column=3, sticky="ew", padx=6, pady=3)

        perm_f = ttk.Frame(add_f, style="Card.TFrame")
        perm_f.grid(row=2, column=0, columnspan=4, sticky="ew", pady=(6, 2))
        perm_vars: dict[str, tk.BooleanVar] = {}
        init_p = set(default_permissions_for_role(r_var.get()))
        for idx_p, (pk, plbl) in enumerate(ALL_APP_PERMISSIONS):
            pv = tk.BooleanVar(value=(pk in init_p))
            perm_vars[pk] = pv
            ttk.Checkbutton(perm_f, text=plbl, variable=pv, style="Card.TCheckbutton").grid(
                row=idx_p // 4, column=idx_p % 4, sticky="w", padx=(0, 14), pady=2,
            )

        def _on_role_change(_e=None) -> None:
            defs = set(default_permissions_for_role(r_var.get()))
            for pk, pv in perm_vars.items():
                pv.set(pk in defs)

        role_cb.bind("<<ComboboxSelected>>", _on_role_change)

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(side="bottom", fill="x", pady=(6, 0))

        tf = ttk.Frame(frm, style="Card.TFrame")
        tf.pack(fill="both", expand=True, pady=4)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)
        tr = ttk.Treeview(
            tf, columns=("user", "name", "role", "status", "perms", "updated"),
            show="headings", style="Modern.Treeview", selectmode="browse", height=4,
        )
        for col, ttl, w in (
            ("user", "Username", 110), ("name", "Full Name", 155), ("role", "Role", 75),
            ("status", "Status", 95), ("perms", "Allotted Permissions", 240), ("updated", "Updated", 140),
        ):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, minwidth=w, anchor="w", stretch=False)
        tr.tag_configure("active_u", background="#ECFDF5", foreground="#065F46")
        tr.tag_configure("inactive_u", background="#FEF2F2", foreground="#991B1B")
        vsb = ttk.Scrollbar(tf, orient="vertical", command=tr.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=tr.xview)
        tr.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tr.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        def _chosen_perms() -> list[str]:
            return [pk for pk, pv in perm_vars.items() if pv.get()]

        def _reload() -> None:
            for i in tr.get_children():
                tr.delete(i)
            for u in list_app_users():
                act = int(u["is_active"]) == 1
                tr.insert(
                    "", "end", iid=str(u["username"]),
                    values=(u["username"], u["full_name"], u["role"], "Active" if act else "Deactivated", u["permissions"], u["updated_at"]),
                    tags=("active_u" if act else "inactive_u",),
                )
            self._autofit_tree_columns(tr, max_col_width=360)

        def _on_row_select(_e=None) -> None:
            sel = tr.selection()
            if not sel:
                return
            vals = tr.item(sel[0], "values")
            u_var.set(str(vals[0]))
            n_var.set(str(vals[1]))
            r_var.set(str(vals[2]))
            pset = set(parse_permissions_str(str(vals[4]), str(vals[2])))
            for pk, pv in perm_vars.items():
                pv.set(pk in pset)

        tr.bind("<<TreeviewSelect>>", _on_row_select)

        def _create() -> None:
            try:
                uname_c = u_var.get().strip().lower()
                role_c = r_var.get()
                perms_c = _chosen_perms()
                create_app_user(uname_c, n_var.get(), role_c, pw_var.get(), permissions=perms_c)
                self._audit("CREATED", "App User", uname_c, f"Role={role_c}; Perms={','.join(perms_c)}")
                u_var.set("")
                n_var.set("")
                pw_var.set("")
                _reload()
            except ValueError as exc:
                messagebox.showwarning("Create User", str(exc), parent=dlg)

        def _edit() -> None:
            sel = tr.selection()
            uname = sel[0] if sel else u_var.get().strip().lower()
            if not uname:
                messagebox.showwarning("Select User", "Select a user row to edit.", parent=dlg)
                return
            try:
                perms_e = _chosen_perms()
                if not update_app_user(uname, n_var.get(), r_var.get(), permissions=perms_e):
                    messagebox.showwarning("Not Found", f"User '{uname}' not found.", parent=dlg)
                    return
                self._audit("UPDATED", "App User", uname, f"Name={n_var.get().strip()}; Role={r_var.get()}; Perms={','.join(perms_e)}")
                _reload()
                messagebox.showinfo("Updated", f"Updated '{uname}' (re-login to apply permission changes).", parent=dlg)
            except ValueError as exc:
                messagebox.showwarning("Edit User", str(exc), parent=dlg)

        def _delete() -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select User", "Select a user row first.", parent=dlg)
                return
            uname = sel[0]
            if not messagebox.askyesno("Confirm Delete", f"Permanently delete user '{uname}'?", parent=dlg):
                return
            try:
                delete_app_user(uname)
                self._audit("DELETED", "App User", uname, "Permanently deleted")
                u_var.set("")
                n_var.set("")
                _reload()
            except ValueError as exc:
                messagebox.showwarning("Delete Blocked", str(exc), parent=dlg)

        def _set_active(flag: bool) -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select User", "Select a user row first.", parent=dlg)
                return
            uname = sel[0]
            try:
                set_app_user_active(uname, flag)
                self._audit("ACTIVATED" if flag else "DEACTIVATED", "App User", uname, f"Active={flag}")
                _reload()
            except ValueError as exc:
                messagebox.showwarning("Action Blocked", str(exc), parent=dlg)

        def _reset_pw() -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select User", "Select a user row first.", parent=dlg)
                return
            uname = sel[0]
            pw_dlg = tk.Toplevel(dlg)
            pw_dlg.title(f"Reset Password — {uname}")
            self._setup_modal_dialog(pw_dlg, width=320, height=140)
            pf = ttk.Frame(pw_dlg, style="Card.TFrame", padding=12)
            pf.pack(fill="both", expand=True)
            npw = tk.StringVar()
            ttk.Label(pf, text="New Password (min 10 chars):", style="Card.TLabel").pack(anchor="w")
            ttk.Entry(pf, textvariable=npw, show="*").pack(fill="x", pady=6)

            def _save_pw() -> None:
                try:
                    if not reset_app_user_password(uname, npw.get()):
                        messagebox.showwarning("Not Found", f"User '{uname}' not found in DB.", parent=pw_dlg)
                        return
                    self._audit("PASSWORD_RESET", "App User", uname, "Password changed")
                    try:
                        sync_db_safe()
                    except Exception as _se:
                        log_app_error("sync_after_password_reset", _se)
                    pw_dlg.destroy()
                    _reload()
                    messagebox.showinfo(
                        "Password Updated",
                        f"Password reset for '{uname}' and DB synced.\n\n"
                        "Note: Ask the user to close AttendanceGen, wait for Nextcloud's green checkmark, and reopen to sign in with the new password.",
                        parent=dlg,
                    )
                except ValueError as exc:
                    messagebox.showwarning("Invalid Password", str(exc), parent=pw_dlg)

            ttk.Button(pf, text="Save Password", style="Primary.TButton", command=_save_pw).pack(anchor="e")

        act_top = ttk.Frame(add_f, style="Card.TFrame")
        act_top.grid(row=3, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        ttk.Button(act_top, text="+ Create User", style="Primary.TButton", command=_create).pack(side="left", padx=(0, 6))
        ttk.Button(act_top, text="Update Selected", style="Secondary.TButton", command=_edit).pack(side="left")

        ttk.Button(btns, text="Deactivate", style="Danger.TButton", command=lambda: _set_active(False)).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Activate", style="Primary.TButton", command=lambda: _set_active(True)).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Delete User", style="Danger.TButton", command=_delete).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Reset Password...", style="Secondary.TButton", command=_reset_pw).pack(side="left")
        ttk.Button(btns, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        _reload()
        dlg.update_idletasks()
        req_w = max(900, dlg.winfo_reqwidth() + 20)
        req_h = max(700, dlg.winfo_reqheight() + 20)
        dlg.minsize(req_w, req_h)
        dlg.geometry(f"{req_w}x{req_h}")

    def _audit(self, action: str, entity_type: str, target_record: str = "", details: str = "") -> None:
        try:
            uname = str(self.current_user["username"]) if self.current_user else os.environ.get("USERNAME", "Admin")
            urole = str(self.current_user["role"]) if self.current_user else "Admin"
            log_admin_action(uname, urole, action, entity_type, target_record, details)
        except Exception:
            pass

    def _open_admin_logs_dialog(self) -> None:
        if self.current_user and str(self.current_user.get("role", "")) != "Admin":
            messagebox.showinfo("Admin Only", "Only Admin users can view and export Admin Audit Logs.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Admin Audit Logs (Created / Updated / Deleted)")
        self._setup_modal_dialog(dlg, width=920, height=500)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        flt_var = tk.StringVar(value="ALL")
        ttk.Label(top, text="Action Filter:", style="Card.TLabel").pack(side="left", padx=(0, 6))
        cb = ttk.Combobox(
            top, textvariable=flt_var,
            values=["ALL", "CREATED", "UPDATED", "DELETED", "DEACTIVATED", "ACTIVATED", "PASSWORD_RESET", "LOCKED", "UNLOCKED"],
            state="readonly", width=16,
        )
        cb.pack(side="left")

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(side="bottom", fill="x", pady=(6, 0))

        tf = ttk.Frame(frm, style="Card.TFrame")
        tf.pack(fill="both", expand=True, pady=4)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)
        cols = ("dt", "user", "role", "action", "entity", "target", "details")
        tr = ttk.Treeview(tf, columns=cols, show="headings", style="Modern.Treeview", selectmode="browse")
        for col, ttl, w in (
            ("dt", "Date & Time", 145), ("user", "Admin User", 110), ("role", "Role", 75),
            ("action", "Action", 115), ("entity", "Record Type", 110), ("target", "Target Record", 150),
            ("details", "Change Details", 260),
        ):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, minwidth=w, anchor="w", stretch=False)
        vsb = ttk.Scrollbar(tf, orient="vertical", command=tr.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=tr.xview)
        tr.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tr.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        def _reload(_e=None) -> None:
            for i in tr.get_children():
                tr.delete(i)
            for r in list_admin_audit_logs(action_filter=flt_var.get(), limit=1000):
                tr.insert(
                    "", "end",
                    values=(r["logged_at"], r["actor_username"], r["actor_role"], r["action"], r["entity_type"], r["target_record"], r["details"]),
                )
            self._autofit_tree_columns(tr, max_col_width=420)

        cb.bind("<<ComboboxSelected>>", _reload)

        def _export_xl() -> None:
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title="Download Admin Audit Logs (.xlsx)",
                initialfile=f"Admin_Audit_Log_{dt_mod.date.today().isoformat()}.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                saved = export_admin_audit_logs_excel(out_p, action_filter=flt_var.get())
                messagebox.showinfo("Exported", f"Saved Admin Audit Logs to:\n{saved}", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Export Error", str(exc), parent=dlg)

        ttk.Button(top, text="Refresh", style="Secondary.TButton", command=_reload).pack(side="left", padx=(8, 0))
        ttk.Button(top, text="Download Excel (.xlsx)", style="Primary.TButton", command=_export_xl).pack(side="right")
        _reload()

    def _open_review_records_dialog(
        self,
        register_path: str,
        day_from: int = 1,
        day_to: int = 31,
        target_emp_ids: list[str] | set[str] | None = None,
        title_prefix: str = "Generated / Updated Records",
    ) -> None:
        if not register_path or not os.path.exists(register_path):
            messagebox.showwarning("Missing File", "Select or generate a valid Excel register file first.")
            return
        try:
            data = read_register_records_for_review(
                register_path, day_from=day_from, day_to=day_to, target_emp_ids=target_emp_ids,
            )
        except Exception as exc:
            messagebox.showerror("Review Error", self._friendly_error(exc))
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"{title_prefix} — {Path(register_path).name}")
        self._setup_modal_dialog(dlg, width=960, height=580)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 6))
        sh_var = tk.StringVar(value="ALL")
        st_var = tk.StringVar(value="ALL")
        q_var = tk.StringVar()
        ttk.Label(top, text="Sheet:", style="Card.TLabel").pack(side="left")
        sh_cb = ttk.Combobox(top, textvariable=sh_var, values=["ALL", *data["sheets"]], state="readonly", width=11)
        sh_cb.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Status:", style="Card.TLabel").pack(side="left")
        st_cb = ttk.Combobox(top, textvariable=st_var, values=["ALL", *ALL_STATUS_CODES], state="readonly", width=8)
        st_cb.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=q_var, width=22).pack(side="left", padx=(4, 8))
        cnt_lbl = ttk.Label(top, text="", style="Muted.TLabel")
        cnt_lbl.pack(side="left")
        ttk.Button(top, text="Open Excel", style="Secondary.TButton", command=lambda: self._open_path(register_path)).pack(side="right")

        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(side="bottom", fill="x", pady=(6, 0))

        tf = ttk.Frame(frm, style="Card.TFrame")
        tf.pack(fill="both", expand=True, pady=4)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)
        cols = ("sheet", "id", "name", "comp", "date", "status", "comment")
        tr = ttk.Treeview(tf, columns=cols, show="headings", style="Modern.Treeview", selectmode="extended")
        for col, ttl, w in (
            ("sheet", "Sheet", 80), ("id", "Emp ID", 75), ("name", "Name", 170),
            ("comp", "Company", 75), ("date", "Date", 95), ("status", "Status", 75), ("comment", "Comment", 320),
        ):
            tr.heading(col, text=ttl)
            tr.column(col, width=w, minwidth=w, anchor="w", stretch=False)
        vsb = ttk.Scrollbar(tf, orient="vertical", command=tr.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=tr.xview)
        tr.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tr.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        rec_map: dict[str, dict[str, object]] = {}

        def _populate(_e=None) -> None:
            for i in tr.get_children():
                tr.delete(i)
            rec_map.clear()
            sh_f = sh_var.get()
            st_f = st_var.get()
            terms = q_var.get().strip().lower().split()
            shown = 0
            for idx_r, r in enumerate(data["rows"]):
                if sh_f != "ALL" and r["sheet"] != sh_f:
                    continue
                if st_f != "ALL" and r["status"] != st_f:
                    continue
                hay = f"{r['emp_id']} {r['name']} {r['company']} {r['date']} {r['status']} {r['comment']}".lower()
                if terms and not all(t in hay for t in terms):
                    continue
                iid = str(idx_r)
                rec_map[iid] = r
                tr.insert("", "end", iid=iid, values=(r["sheet"], r["emp_id"], r["name"], r["company"], r["date"], r["status"], r["comment"]))
                shown += 1
            cnt_lbl.configure(text=f"Showing {shown} record(s)")
            self._autofit_tree_columns(tr, max_col_width=400)

        sh_cb.bind("<<ComboboxSelected>>", _populate)
        st_cb.bind("<<ComboboxSelected>>", _populate)
        q_var.trace_add("write", lambda *_: _populate())

        edit_f = ttk.LabelFrame(frm, text=" Change Selected Record(s) Status ", padding=8)
        edit_f.pack(fill="x", pady=(6, 0))
        new_st_var = tk.StringVar(value="P")
        new_cmt_var = tk.StringVar()
        ttk.Label(edit_f, text="New Status:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(edit_f, textvariable=new_st_var, values=ALL_STATUS_CODES, state="readonly", width=10).pack(side="left", padx=(6, 12))
        ttk.Label(edit_f, text="Comment:", style="Card.TLabel").pack(side="left")
        ttk.Entry(edit_f, textvariable=new_cmt_var, width=42).pack(side="left", fill="x", expand=True, padx=(6, 10))

        def _on_sel(_e=None) -> None:
            sel = tr.selection()
            if len(sel) == 1 and sel[0] in rec_map:
                r = rec_map[sel[0]]
                new_st_var.set(str(r["status"]))
                new_cmt_var.set(str(r["comment"]))

        tr.bind("<<TreeviewSelect>>", _on_sel)

        def _apply_change() -> None:
            nonlocal data
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("No Selection", "Select one or more rows in the table to change status.", parent=dlg)
                return
            new_st = new_st_var.get().strip().upper()
            cmt = new_cmt_var.get().strip()
            grouped: dict[tuple[int, int, int], list[tuple[str, int]]] = {}
            summary_items: list[str] = []
            for iid in sel:
                r = rec_map.get(iid)
                if not r:
                    continue
                grouped.setdefault((int(r["month"]), int(r["year"]), int(r["day"])), []).append((str(r["sheet"]), int(r["row"])))
                summary_items.append(f"{r['emp_id']} {r['date']}: {r['status']}->{new_st}")
            try:
                for (mo_g, yr_g, d_g), emp_items in grouped.items():
                    apply_leave_or_override(
                        register_path, emp_items, new_st, str(d_g), cmt, self.policy,
                        log_cb=self._log, month=mo_g, year=yr_g,
                    )
                self._audit("UPDATED", "Attendance Record", Path(register_path).name, "; ".join(summary_items[:12]))
                data = read_register_records_for_review(
                    register_path, day_from=day_from, day_to=day_to, target_emp_ids=target_emp_ids,
                )
                _populate()
                messagebox.showinfo("Updated", f"Updated {len(sel)} record(s) to '{new_st}'.", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Update Error", self._friendly_error(exc), parent=dlg)

        ttk.Button(edit_f, text="Apply Status Change", style="Primary.TButton", command=_apply_change).pack(side="right")
        _populate()

    # ── HR Master Import/Export & Review/Confirmation Mail Center ──
    def _ask_excel_update_fields_dialog(
        self,
        title: str,
        field_groups: list[tuple[str, list[str]]],
    ) -> tuple[bool, set[str] | None] | None:
        """Ask user whether to fill blank fields only or overwrite specific selected fields (with confirmation)."""
        dlg = tk.Toplevel(self)
        dlg.title(title)
        self._setup_modal_dialog(dlg, allow_minmax=True)

        wrap = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        wrap.pack(fill="both", expand=True)

        v_mode = tk.StringVar(value="blanks")
        ttk.Label(
            wrap,
            text="Choose how existing employee records should be handled during Excel upload:",
            style="Title.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        rb1 = ttk.Radiobutton(
            wrap,
            text="Safe Mode: Add New Employees + Fill Blank Fields Only (Never overwrite existing values)",
            variable=v_mode, value="blanks",
        )
        rb1.pack(anchor="w", pady=2)
        rb2 = ttk.Radiobutton(
            wrap,
            text="Overwrite Only Selected Fields on Existing Employees (requires confirmation)",
            variable=v_mode, value="selected",
        )
        rb2.pack(anchor="w", pady=(2, 8))

        lf = ttk.LabelFrame(wrap, text="Select Fields Allowed to Overwrite", style="Card.TLabelframe", padding=10)
        lf.pack(fill="both", expand=True)

        bar = ttk.Frame(lf, style="Card.TFrame")
        bar.pack(fill="x", pady=(0, 6))
        grp_vars: list[tuple[tk.BooleanVar, list[str], str]] = []

        def _toggle_all(on: bool) -> None:
            v_mode.set("selected")
            for bv, _cols, _lbl in grp_vars:
                bv.set(on)

        ttk.Button(bar, text="Select All", style="Secondary.TButton", command=lambda: _toggle_all(True)).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Clear All", style="Secondary.TButton", command=lambda: _toggle_all(False)).pack(side="left")

        grid_f = ttk.Frame(lf, style="Card.TFrame")
        grid_f.pack(fill="both", expand=True)
        for idx, (lbl, cols) in enumerate(field_groups):
            bv = tk.BooleanVar(value=False)
            grp_vars.append((bv, cols, lbl))
            r_i, c_i = divmod(idx, 2)
            cb = ttk.Checkbutton(
                grid_f, text=lbl, variable=bv, style="Card.TCheckbutton",
                command=lambda: v_mode.set("selected"),
            )
            cb.grid(row=r_i, column=c_i, sticky="w", padx=8, pady=3)

        result: dict[str, tuple[bool, set[str] | None] | None] = {"val": None}

        def _proceed() -> None:
            if v_mode.get() == "blanks":
                result["val"] = (True, None)
                dlg.destroy()
                return
            chosen_cols: set[str] = set()
            chosen_lbls: list[str] = []
            for bv, cols, lbl in grp_vars:
                if bv.get():
                    chosen_cols.update(cols)
                    chosen_lbls.append(lbl)
            if not chosen_cols:
                messagebox.showwarning("No Fields Selected", "Select at least one field to overwrite, or choose Safe Mode (Fill Blank Fields Only).", parent=dlg)
                return
            if not messagebox.askyesno(
                "Confirm Overwrite",
                f"Are you sure you want to overwrite these field(s) on existing employee records?\n\n"
                f"• {', '.join(chosen_lbls)}\n\n"
                "Unselected fields will remain untouched.",
                parent=dlg,
            ):
                return
            result["val"] = (False, chosen_cols)
            dlg.destroy()

        bf = ttk.Frame(wrap, style="Card.TFrame")
        bf.pack(fill="x", pady=(10, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Proceed with Upload", style="Primary.TButton", command=_proceed).pack(side="right")

        dlg.update_idletasks()
        sw = max(800, dlg.winfo_screenwidth())
        sh = max(600, dlg.winfo_screenheight())
        dw = min(max(760, dlg.winfo_reqwidth() + 48), sw - 60)
        dh = min(max(420, dlg.winfo_reqheight() + 24), sh - 80)
        px = max(0, (sw - dw) // 2)
        py = max(0, (sh - dh) // 2)
        dlg.minsize(min(dw, 680), min(dh, 380))
        dlg.geometry(f"{dw}x{dh}+{px}+{py}")
        self.wait_window(dlg)
        return result["val"]

    def _import_hr_master_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Full HR Master Workbook (.xlsx)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not path:
            return
        hr_groups = [
            ("Employee Name & Father/Husband", ["emp_name_aadhar", "father_husband_name"]),
            ("Department & Region", ["department", "region"]),
            ("Designation & Reporting Manager", ["designation", "reporting_manager"]),
            ("Location (HR) & Company", ["location", "company"]),
            ("DOJ & DOB", ["doj", "dob"]),
            ("Gender, Marital & Blood Group", ["gender", "marital_status", "blood_group"]),
            ("Commitment, Salary Type, GMC & Scheme", ["commitment", "salary_type", "gmc_gpa", "scheme_other_status"]),
            ("Mobile & E-mail", ["mobile_personal", "mobile_official", "email_personal", "email_official"]),
            ("Emergency & Family Details", ["emergency_contact_name", "emergency_contact_relation", "emergency_contact_number", "family_details"]),
            ("Aadhar & PAN", ["aadhar_no", "pan_no"]),
            ("PF, ESIC, UAN & MLWF", ["pf_applicable", "esic_applicable", "uan_no", "esic_no", "mlwf_lin_no"]),
            ("Bank Details (Old & Mar 26)", ["bank_name", "branch", "account_no", "ifsc_code", "new_bank_ac", "new_ifsc"]),
            ("Addresses (Permanent / Present / Comm)", ["permanent_address", "present_address", "comm_address"]),
            ("3M / 6M Review & Confirmation", ["review_3m_date", "review_3m_conducted", "review_6m_date", "review_6m_conducted", "confirmation_date"]),
            ("Qualification, Docs & File Allocation", ["highest_qualification", "educational_docs", "original_doc_submitted", "file_allocation"]),
            ("Exit Date & Left Status", ["date_of_exit", "is_left", "source_sheet"]),
        ]
        choice = self._ask_excel_update_fields_dialog(
            f"HR Master Import Options — {Path(path).name}",
            hr_groups,
        )
        if choice is None:
            return
        only_blanks, sel_fields = choice
        uname = str((self.current_user or {}).get("username", "") or "")
        try:
            self.status_var.set("Importing HR Master...")
            self.update_idletasks()
            res = import_hr_master_workbook(
                path, policy=self.policy, updated_by=uname,
                only_fill_blanks=only_blanks, update_fields=sel_fields,
            )
            save_config(self.policy)
            invalidate_master_cache()
            self._refresh_master_tree()
            self._refresh_kpi_cards()
            self._audit("IMPORTED", "HR Master", Path(path).name, f"rows={res['total_rows']}, ins={res['inserted']}, upd={res['updated']}")
            messagebox.showinfo(
                "HR Master Imported",
                f"Imported {res['total_rows']} row(s) across {len(res['sheets'])} sheet(s).\n"
                f"Inserted: {res['inserted']} | Updated: {res['updated']}\n"
                f"Validation Flags: {res['validation_issues']} | Rehire/Transfer Links: {res['rehire_links']}\n\n"
                "Existing DB Master columns & Location/Base Location were preserved.",
            )
            self._check_hr_review_mail_prompts(force=True)
        except Exception as exc:
            messagebox.showerror("Import Error", self._friendly_error(exc))
        finally:
            self.status_var.set("Ready")

    def _export_hr_master_excel(self) -> None:
        st_f = self.mst_status_flt.get().strip().upper() if hasattr(self, "mst_status_flt") else "ALL"
        tag = f"_{st_f}" if st_f != "ALL" else ""
        out_path = filedialog.asksaveasfilename(
            title="Export Full HR Master (.xlsx)",
            defaultextension=".xlsx",
            initialfile=f"HR_Master_Export{tag}_{dt_mod.date.today().strftime('%d-%b-%Y')}.xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            res = export_hr_master_workbook(out_path, status_filter=st_f)
            self._audit("EXPORTED", "HR Master", Path(out_path).name, f"sheets={res['sheets']}, rows={res['rows']}")
            messagebox.showinfo(
                "HR Master Exported",
                f"Exported {res['rows']} row(s) across {res['sheets']} sheet(s) + EMP Count to:\n{out_path}",
            )
        except Exception as exc:
            messagebox.showerror("Export Error", self._friendly_error(exc))

    def _check_hr_review_mail_prompts(self, force: bool = False) -> None:
        """Check for auto-falling due 3M/6M reviews & current-month confirmations; prompt in-app for Action or Hold."""
        try:
            today = dt_mod.date.today()
            today_iso = today.isoformat()
            ym_str = today.strftime("%Y-%m")
            due_data = get_due_reviews_and_confirmations(today)
            reviews_due = due_data["reviews_due"]
            confirmations_due = due_data["confirmations_due"]
            if not reviews_due and not confirmations_due:
                return

            rev_key = f"review_due:{today_iso}"
            conf_key = f"confirm_month:{ym_str}"

            def _needs_prompt(key: str, count: int) -> bool:
                if count <= 0:
                    return False
                if force:
                    return True
                st = get_hr_mail_action_state(key)
                if not st:
                    return True
                if st.get("status") == "sent":
                    return False
                if st.get("status") == "held" and str(st.get("hold_until", "")) >= today_iso:
                    return False
                return True

            need_rev = _needs_prompt(rev_key, len(reviews_due))
            need_conf = _needs_prompt(conf_key, len(confirmations_due))
            if not need_rev and not need_conf:
                return

            dlg = tk.Toplevel(self)
            dlg.title("Mail Due — 3M/6M Reviews & Monthly Confirmations")
            dlg.configure(bg=BG_CARD)
            self._setup_modal_dialog(dlg)
            frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
            frm.pack(fill="both", expand=True)

            ttk.Label(frm, text="HR Internal Team Mail Due (Action or Hold)", style="Title.TLabel").pack(anchor="w")
            msg_lines = []
            if need_rev:
                c3 = sum(1 for r in reviews_due if r.get("review_type") == "3-Month Review")
                c6 = sum(1 for r in reviews_due if r.get("review_type") == "6-Month Review")
                msg_lines.append(f"• 3-Month & 6-Month Reviews Auto-Falling Due: {len(reviews_due)} pending (3M: {c3}, 6M: {c6})")
            if need_conf:
                msg_lines.append(f"• Current Month ({today.strftime('%B %Y')}) Due Confirmations: {len(confirmations_due)} employee(s)")
            ttk.Label(
                frm,
                text="\n".join(msg_lines) + "\n\nWould you like to review & send mail now, or hold this prompt?",
                style="Card.TLabel",
                justify="left",
            ).pack(anchor="w", pady=(8, 12))

            btn_row = ttk.Frame(frm, style="Card.TFrame")
            btn_row.pack(fill="x")
            uname = str((self.current_user or {}).get("username", "") or "")

            def _take_action() -> None:
                dlg.destroy()
                self._open_hr_reviews_confirmations_dialog(initial_tab=0 if need_rev else 1)

            def _hold(days: int) -> None:
                until_s = (today + dt_mod.timedelta(days=days)).isoformat()
                if need_rev:
                    set_hr_mail_action_state(rev_key, "review_due", "held", hold_until=until_s, item_count=len(reviews_due), actioned_by=uname)
                if need_conf:
                    set_hr_mail_action_state(conf_key, "confirmation_monthly", "held", hold_until=until_s, item_count=len(confirmations_due), actioned_by=uname)
                self._log(f"HR review/confirmation mail prompt held until {until_s}.")
                dlg.destroy()

            ttk.Button(btn_row, text="Review & Send Mail...", style="Primary.TButton", command=_take_action).pack(side="left", padx=(0, 6))
            ttk.Button(btn_row, text="Hold 1 Day", style="Secondary.TButton", command=lambda: _hold(1)).pack(side="left", padx=(0, 6))
            ttk.Button(btn_row, text="Hold 7 Days", style="Secondary.TButton", command=lambda: _hold(7)).pack(side="left", padx=(0, 6))
            ttk.Button(btn_row, text="Dismiss", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        except Exception:
            pass

    def _open_hr_reviews_confirmations_dialog(self, initial_tab: int = 0) -> None:
        today = dt_mod.date.today()
        today_iso = today.isoformat()
        ym_str = today.strftime("%Y-%m")
        rev_key = f"review_due:{today_iso}"
        conf_key = f"confirm_month:{ym_str}"
        uname = str((self.current_user or {}).get("username", "") or "")
        is_admin = bool(self.current_user and str(self.current_user.get("role", "")) == "Admin")

        dlg = tk.Toplevel(self)
        dlg.title("HR Reviews, Monthly Confirmations & Master Compliance")
        dlg.minsize(920, 560)
        self._setup_modal_dialog(dlg, width=1160, height=680, allow_minmax=True)

        wrap = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        wrap.pack(fill="both", expand=True)

        # Internal Team Mail Bar (shared across Review & Confirmation tabs)
        mail_bar = ttk.LabelFrame(wrap, text="Internal Team Mail Settings (Action or Hold)", style="Card.TLabelframe", padding=8)
        mail_bar.pack(fill="x", pady=(0, 8))
        ms = self.policy.mail_settings
        v_to = tk.StringVar(value=str(ms.get("hr_internal_to", "")))
        v_cc = tk.StringVar(value=str(ms.get("hr_internal_cc", "")))
        v_mode = tk.StringVar(value=str(ms.get("hr_mail_mode", "outlook") or "outlook"))

        ttk.Label(mail_bar, text="To (Internal Team):", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 4))
        ttk.Entry(mail_bar, textvariable=v_to, width=36).grid(row=0, column=1, sticky="ew", padx=(0, 10))
        ttk.Label(mail_bar, text="CC:", style="Card.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 4))
        ttk.Entry(mail_bar, textvariable=v_cc, width=30).grid(row=0, column=3, sticky="ew", padx=(0, 10))
        ttk.Radiobutton(mail_bar, text="Outlook", variable=v_mode, value="outlook").grid(row=0, column=4, padx=4)
        ttk.Radiobutton(mail_bar, text="SMTP", variable=v_mode, value="smtp").grid(row=0, column=5, padx=4)
        ttk.Button(mail_bar, text="Sync DB...", style="Secondary.TButton", command=self._open_sync_db_dialog).grid(row=0, column=6, padx=(8, 0))
        mail_bar.columnconfigure(1, weight=1)
        mail_bar.columnconfigure(3, weight=1)

        def _save_mail_prefs() -> None:
            self.policy.mail_settings["hr_internal_to"] = v_to.get().strip()
            self.policy.mail_settings["hr_internal_cc"] = v_cc.get().strip()
            self.policy.mail_settings["hr_mail_mode"] = v_mode.get().strip()
            save_config(self.policy)

        nb = ttk.Notebook(wrap)
        nb.pack(fill="both", expand=True)

        # ── Tab 1: 3M & 6M Reviews Due ──
        t_rev = ttk.Frame(nb, style="Card.TFrame", padding=8)
        nb.add(t_rev, text="1. 3M & 6M Reviews Due")
        rev_flt = ttk.Frame(t_rev, style="Card.TFrame")
        rev_flt.pack(fill="x", pady=(0, 6))
        v_rev_mgr = tk.StringVar(value="ALL")
        v_rev_q = tk.StringVar()
        v_rev_cnt = tk.StringVar(value="Checked: 0")
        ttk.Label(rev_flt, text="Reporting Mgr:", style="Card.TLabel").pack(side="left")
        cb_rev_mgr = ttk.Combobox(rev_flt, textvariable=v_rev_mgr, values=["ALL"], width=22)
        cb_rev_mgr.pack(side="left", padx=(4, 8))
        self._bind_combobox_partial_search(cb_rev_mgr, ["ALL"])
        ttk.Label(rev_flt, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(rev_flt, textvariable=v_rev_q, width=18).pack(side="left", padx=(4, 8))
        ttk.Label(rev_flt, textvariable=v_rev_cnt, style="Muted.TLabel").pack(side="left", padx=(0, 8))
        rev_sel_all_btn = ttk.Button(rev_flt, text="Select All", style="Secondary.TButton")
        rev_sel_all_btn.pack(side="right", padx=(4, 0))
        rev_clr_btn = ttk.Button(rev_flt, text="Clear", style="Secondary.TButton")
        rev_clr_btn.pack(side="right")

        rev_dt_bar = ttk.Frame(t_rev, style="Card.TFrame")
        rev_dt_bar.pack(fill="x", pady=(0, 6))
        v_rev_match = tk.StringVar(value="Due Date")
        v_rev_from = tk.StringVar()
        v_rev_to = tk.StringVar()
        ttk.Label(rev_dt_bar, text="Date Range:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(rev_dt_bar, textvariable=v_rev_match, values=["Due Date", "DOJ"], state="readonly", width=10).pack(side="left", padx=(4, 8))
        ttk.Label(rev_dt_bar, text="From:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(rev_dt_bar, v_rev_from, width=13).pack(side="left", padx=(4, 8))
        ttk.Label(rev_dt_bar, text="To:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(rev_dt_bar, v_rev_to, width=13).pack(side="left", padx=(4, 8))
        rev_dt_apply_btn = ttk.Button(rev_dt_bar, text="Apply", style="Primary.TButton")
        rev_dt_apply_btn.pack(side="left", padx=(0, 4))
        rev_dt_clr_btn = ttk.Button(rev_dt_bar, text="Clear Date", style="Secondary.TButton")
        rev_dt_clr_btn.pack(side="left")

        rev_cols = ("sel", "emp_id", "name", "comp", "dept", "desig", "mgr", "doj", "rtype", "due", "ovd", "cond", "form")
        rev_tf = ttk.Frame(t_rev, style="Card.TFrame")
        rev_tf.pack(side="top", fill="both", expand=True)
        rev_tf.rowconfigure(0, weight=1)
        rev_tf.columnconfigure(0, weight=1)
        rev_tree = ttk.Treeview(rev_tf, columns=rev_cols, show="headings", selectmode="extended", style="Modern.Treeview")
        for c, h, w in (
            ("sel", CHECK_OFF, 34),
            ("emp_id", "Emp ID", 68), ("name", "Employee Name", 155), ("comp", "Company", 65),
            ("dept", "Department", 100), ("desig", "Designation", 110), ("mgr", "Reporting Manager", 120),
            ("doj", "DOJ", 85), ("rtype", "Review Type", 105), ("due", "Due Date", 85),
            ("ovd", "Overdue", 60), ("cond", "Conducted", 75), ("form", "Form Attached", 90),
        ):
            rev_tree.heading(c, text=h)
            rev_tree.column(c, width=w, minwidth=w, anchor="center" if c in ("sel", "emp_id", "comp", "doj", "due", "ovd", "cond", "form") else "w")
        sb_r = ttk.Scrollbar(rev_tf, orient="vertical", command=rev_tree.yview)
        sb_rx = ttk.Scrollbar(rev_tf, orient="horizontal", command=rev_tree.xview)
        rev_tree.configure(yscrollcommand=sb_r.set, xscrollcommand=sb_rx.set)
        rev_tree.grid(row=0, column=0, sticky="nsew")
        sb_r.grid(row=0, column=1, sticky="ns")
        sb_rx.grid(row=1, column=0, sticky="ew")
        rev_btn_f = ttk.Frame(t_rev, style="Card.TFrame")
        rev_btn_f.pack(fill="x", pady=(8, 0))

        # ── Tab 2: Current-Month Due Confirmation List ──
        t_conf = ttk.Frame(nb, style="Card.TFrame", padding=8)
        nb.add(t_conf, text=f"2. Due Confirmations ({today.strftime('%b %Y')})")
        conf_flt = ttk.Frame(t_conf, style="Card.TFrame")
        conf_flt.pack(fill="x", pady=(0, 6))
        v_conf_mgr = tk.StringVar(value="ALL")
        v_conf_q = tk.StringVar()
        v_conf_cnt = tk.StringVar(value="Checked: 0")
        ttk.Label(conf_flt, text="Reporting Mgr:", style="Card.TLabel").pack(side="left")
        cb_conf_mgr = ttk.Combobox(conf_flt, textvariable=v_conf_mgr, values=["ALL"], width=22)
        cb_conf_mgr.pack(side="left", padx=(4, 8))
        self._bind_combobox_partial_search(cb_conf_mgr, ["ALL"])
        ttk.Label(conf_flt, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(conf_flt, textvariable=v_conf_q, width=18).pack(side="left", padx=(4, 8))
        ttk.Label(conf_flt, textvariable=v_conf_cnt, style="Muted.TLabel").pack(side="left", padx=(0, 8))
        conf_sel_all_btn = ttk.Button(conf_flt, text="Select All", style="Secondary.TButton")
        conf_sel_all_btn.pack(side="right", padx=(4, 0))
        conf_clr_btn = ttk.Button(conf_flt, text="Clear", style="Secondary.TButton")
        conf_clr_btn.pack(side="right")

        conf_dt_bar = ttk.Frame(t_conf, style="Card.TFrame")
        conf_dt_bar.pack(fill="x", pady=(0, 6))
        v_conf_match = tk.StringVar(value="Confirmation Date")
        v_conf_from = tk.StringVar()
        v_conf_to = tk.StringVar()
        ttk.Label(conf_dt_bar, text="Date Range:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(conf_dt_bar, textvariable=v_conf_match, values=["Confirmation Date", "DOJ"], state="readonly", width=17).pack(side="left", padx=(4, 8))
        ttk.Label(conf_dt_bar, text="From:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(conf_dt_bar, v_conf_from, width=13).pack(side="left", padx=(4, 8))
        ttk.Label(conf_dt_bar, text="To:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(conf_dt_bar, v_conf_to, width=13).pack(side="left", padx=(4, 8))
        conf_dt_apply_btn = ttk.Button(conf_dt_bar, text="Apply", style="Primary.TButton")
        conf_dt_apply_btn.pack(side="left", padx=(0, 4))
        conf_dt_clr_btn = ttk.Button(conf_dt_bar, text="Clear Date", style="Secondary.TButton")
        conf_dt_clr_btn.pack(side="left")

        conf_cols = ("sel", "emp_id", "name", "comp", "dept", "desig", "mgr", "doj", "cdate", "r3", "r6", "form")
        conf_tf = ttk.Frame(t_conf, style="Card.TFrame")
        conf_tf.pack(side="top", fill="both", expand=True)
        conf_tf.rowconfigure(0, weight=1)
        conf_tf.columnconfigure(0, weight=1)
        conf_tree = ttk.Treeview(conf_tf, columns=conf_cols, show="headings", selectmode="extended", style="Modern.Treeview")
        for c, h, w in (
            ("sel", CHECK_OFF, 34),
            ("emp_id", "Emp ID", 68), ("name", "Employee Name", 160), ("comp", "Company", 65),
            ("dept", "Department", 105), ("desig", "Designation", 115), ("mgr", "Reporting Manager", 125),
            ("doj", "DOJ", 86), ("cdate", "Confirmation Date", 110), ("r3", "3M Review", 80), ("r6", "6M Review", 80), ("form", "Form Attached", 90),
        ):
            conf_tree.heading(c, text=h)
            conf_tree.column(c, width=w, minwidth=w, anchor="center" if c in ("sel", "emp_id", "comp", "doj", "cdate", "r3", "r6", "form") else "w")
        sb_c = ttk.Scrollbar(conf_tf, orient="vertical", command=conf_tree.yview)
        sb_cx = ttk.Scrollbar(conf_tf, orient="horizontal", command=conf_tree.xview)
        conf_tree.configure(yscrollcommand=sb_c.set, xscrollcommand=sb_cx.set)
        conf_tree.grid(row=0, column=0, sticky="nsew")
        sb_c.grid(row=0, column=1, sticky="ns")
        sb_cx.grid(row=1, column=0, sticky="ew")
        conf_btn_f = ttk.Frame(t_conf, style="Card.TFrame")
        conf_btn_f.pack(fill="x", pady=(8, 0))

        # ── Tab 3: HR Master & Compliance ──
        t_hr = ttk.Frame(nb, style="Card.TFrame", padding=8)
        nb.add(t_hr, text="3. HR Master & Compliance")
        hr_top = ttk.Frame(t_hr, style="Card.TFrame")
        hr_top.pack(fill="x", pady=(0, 6))
        v_hr_flt = tk.StringVar(value="All")
        v_hr_q = tk.StringVar()
        ttk.Label(hr_top, text="Filter:", style="Card.TLabel").pack(side="left")
        cb_hr = ttk.Combobox(
            hr_top, textvariable=v_hr_flt,
            values=["All", "Validation Issues", "Pending Original Docs", "Missing KYC (Aadhar/PAN/UAN)"],
            state="readonly", width=26,
        )
        cb_hr.pack(side="left", padx=6)
        ttk.Label(hr_top, text="Search:", style="Card.TLabel").pack(side="left", padx=(8, 4))
        ttk.Entry(hr_top, textvariable=v_hr_q, width=20).pack(side="left", padx=(0, 10))
        v_hr_from = tk.StringVar()
        v_hr_to = tk.StringVar()
        ttk.Label(hr_top, text="DOJ From:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(hr_top, v_hr_from, width=12).pack(side="left", padx=(4, 6))
        ttk.Label(hr_top, text="To:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(hr_top, v_hr_to, width=12).pack(side="left", padx=(4, 6))
        hr_dt_apply_btn = ttk.Button(hr_top, text="Apply", style="Primary.TButton")
        hr_dt_apply_btn.pack(side="left", padx=(0, 4))
        hr_dt_clr_btn = ttk.Button(hr_top, text="Clear Date", style="Secondary.TButton")
        hr_dt_clr_btn.pack(side="left")
        hr_cols = ("emp_id", "name", "comp", "loc", "doj", "aadhar", "pan", "orig_doc", "flags")
        hr_tree = ttk.Treeview(t_hr, columns=hr_cols, show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("emp_id", "Emp ID", 70), ("name", "Employee Name", 170), ("comp", "Company", 70),
            ("loc", "Location", 110), ("doj", "DOJ", 88), ("aadhar", "Aadhar No", 115),
            ("pan", "PAN No", 95), ("orig_doc", "Original Doc / Return", 150), ("flags", "Validation / Transfer Flags", 230),
        ):
            hr_tree.heading(c, text=h)
            hr_tree.column(c, width=w, minwidth=w, anchor="w")
        hr_tree.pack(fill="both", expand=True)
        hr_tree.bind("<Double-1>", lambda e: (
            self._open_full_employee_editor(norm_id(str(hr_tree.item(hr_tree.identify_row(e.y), "values")[0])))
            if hr_tree.identify_row(e.y) else None
        ))
        hr_btn_f = ttk.Frame(t_hr, style="Card.TFrame")
        hr_btn_f.pack(fill="x", pady=(8, 0))

        def _hr_dl_template() -> None:
            out_p = filedialog.asksaveasfilename(
                parent=dlg, title="Save HR Master Format / Template (.xlsx)",
                defaultextension=".xlsx",
                initialfile="HR_Master_Format_Template.xlsx",
                filetypes=[("Excel files", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                export_hr_master_template(out_p, policy=self.policy)
                messagebox.showinfo("Format Saved", f"Saved 54-column HR Master template to:\n{out_p}", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Template Error", self._friendly_error(exc), parent=dlg)

        def _hr_import_here() -> None:
            self._import_hr_master_excel()
            _reload_all()

        ttk.Button(hr_btn_f, text="Download HR Format (.xlsx)", style="Secondary.TButton", command=_hr_dl_template).pack(side="left", padx=(0, 6))
        ttk.Button(hr_btn_f, text="Export HR Master (.xlsx)", style="Secondary.TButton", command=self._export_hr_master_excel).pack(side="left", padx=(0, 6))
        ttk.Button(hr_btn_f, text="Import HR Master (.xlsx)", style="Primary.TButton", command=_hr_import_here).pack(side="right")

        state_holder: dict[str, list[dict]] = {"reviews": [], "confirmations": [], "forms": []}

        # ── Tab 4: Review Forms (Record Keeping) ──
        t_frms = ttk.Frame(nb, style="Card.TFrame", padding=8)
        nb.add(t_frms, text="4. Review Forms (Record Keeping)")
        frm_top = ttk.Frame(t_frms, style="Card.TFrame")
        frm_top.pack(fill="x", pady=(0, 6))
        v_frm_type = tk.StringVar(value="ALL")
        v_frm_q = tk.StringVar()
        ttk.Label(frm_top, text="Type:", style="Card.TLabel").pack(side="left")
        cb_ft = ttk.Combobox(
            frm_top, textvariable=v_frm_type,
            values=["ALL", "3-Month Review", "6-Month Review", "Confirmation", "Other"],
            state="readonly", width=18,
        )
        cb_ft.pack(side="left", padx=6)
        ttk.Label(frm_top, text="Search:", style="Card.TLabel").pack(side="left", padx=(6, 4))
        ttk.Entry(frm_top, textvariable=v_frm_q, width=20).pack(side="left", padx=(0, 10))
        v_frm_from = tk.StringVar()
        v_frm_to = tk.StringVar()
        ttk.Label(frm_top, text="Review Date From:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(frm_top, v_frm_from, width=12).pack(side="left", padx=(4, 6))
        ttk.Label(frm_top, text="To:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(frm_top, v_frm_to, width=12).pack(side="left", padx=(4, 6))
        frm_dt_apply_btn = ttk.Button(frm_top, text="Apply", style="Primary.TButton")
        frm_dt_apply_btn.pack(side="left", padx=(0, 4))
        frm_dt_clr_btn = ttk.Button(frm_top, text="Clear Date", style="Secondary.TButton")
        frm_dt_clr_btn.pack(side="left")

        frm_cols = ("fid", "emp_id", "name", "comp", "rtype", "rdate", "fname", "fsize", "by", "at", "rem")
        frm_tree = ttk.Treeview(t_frms, columns=frm_cols, show="headings", selectmode="browse", style="Modern.Treeview")
        for c, h, w in (
            ("fid", "ID", 45), ("emp_id", "Emp ID", 70), ("name", "Employee Name", 160),
            ("comp", "Company", 68), ("rtype", "Review Type", 110), ("rdate", "Review Date", 88),
            ("fname", "Attached File", 190), ("fsize", "Size", 68), ("by", "Uploaded By", 88),
            ("at", "Uploaded At", 128), ("rem", "Remarks", 160),
        ):
            frm_tree.heading(c, text=h)
            frm_tree.column(c, width=w, minwidth=w, anchor="center" if c in ("fid", "emp_id", "comp", "rdate", "fsize") else "w")
        frm_tree.pack(side="top", fill="both", expand=True)
        frm_btn_f = ttk.Frame(t_frms, style="Card.TFrame")
        frm_btn_f.pack(fill="x", pady=(8, 0))

        def _reload_forms(*_a) -> None:
            for iid in frm_tree.get_children():
                frm_tree.delete(iid)
            frows = list_hr_review_forms(search=v_frm_q.get().strip(), review_type=v_frm_type.get())
            f_iso = parse_dmy_to_iso(v_frm_from.get().strip()) if v_frm_from.get().strip() else ""
            t_iso = parse_dmy_to_iso(v_frm_to.get().strip()) if v_frm_to.get().strip() else ""
            filtered_f = []
            for r in frows:
                rd_iso = parse_dmy_to_iso(str(r.get("review_date") or "")) or str(r.get("review_date") or "")[:10]
                if (f_iso or t_iso) and (not rd_iso or (f_iso and rd_iso < f_iso) or (t_iso and rd_iso > t_iso)):
                    continue
                filtered_f.append(r)
                kb = max(1, int(r.get("file_size") or 0) // 1024)
                frm_tree.insert("", "end", iid=f"frm_{r['id']}", values=(
                    r["id"], r["emp_id"], r.get("emp_name", ""), r.get("company", ""),
                    r.get("review_type", ""), fmt_dmy(r.get("review_date", "")), r.get("file_name", ""),
                    f"{kb} KB", r.get("uploaded_by", ""), str(r.get("uploaded_at", ""))[:16], r.get("remarks", ""),
                ))
            state_holder["forms"] = filtered_f

        cb_ft.bind("<<ComboboxSelected>>", _reload_forms)
        v_frm_q.trace_add("write", lambda *_: _reload_forms())
        frm_dt_apply_btn.configure(command=_reload_forms)
        frm_dt_clr_btn.configure(command=lambda: (v_frm_from.set(""), v_frm_to.set(""), _reload_forms()))

        checked_rev: set[int] = set()
        checked_conf: set[int] = set()
        fcounts_cache: dict[tuple[str, str], int] = {}

        def _render_due_tree(
            tree: ttk.Treeview,
            rows_all: list[dict],
            prefix: str,
            checked_set: set[int],
            cnt_var: tk.StringVar,
            mgr_cb: ttk.Combobox,
            mgr_var: tk.StringVar,
            q_var: tk.StringVar,
            dt_match_var: tk.StringVar | None = None,
            dt_from_var: tk.StringVar | None = None,
            dt_to_var: tk.StringVar | None = None,
        ) -> None:
            for iid in tree.get_children():
                tree.delete(iid)
            mgrs = sorted({str(r.get("reporting_manager") or "").strip() for r in rows_all if str(r.get("reporting_manager") or "").strip()}, key=str.lower)
            self._bind_combobox_partial_search(mgr_cb, ["ALL", *mgrs])
            m_flt = mgr_var.get().strip()
            terms = q_var.get().strip().lower().split()
            f_iso = parse_dmy_to_iso(dt_from_var.get().strip()) if (dt_from_var and dt_from_var.get().strip()) else ""
            t_iso = parse_dmy_to_iso(dt_to_var.get().strip()) if (dt_to_var and dt_to_var.get().strip()) else ""
            m_mode = dt_match_var.get() if dt_match_var else ""
            for idx, r in enumerate(rows_all):
                rmgr = str(r.get("reporting_manager") or "").strip()
                if m_flt and m_flt != "ALL" and rmgr != m_flt:
                    continue
                if f_iso or t_iso:
                    if m_mode == "DOJ":
                        raw_dt = str(r.get("doj") or "")
                    elif prefix == "rev":
                        raw_dt = str(r.get("due_date") or "")
                    else:
                        raw_dt = str(r.get("confirmation_date") or "")
                    dt_iso = parse_dmy_to_iso(raw_dt) or raw_dt[:10]
                    if not dt_iso or (f_iso and dt_iso < f_iso) or (t_iso and dt_iso > t_iso):
                        continue
                hay = f"{r.get('raw_emp_id') or r.get('emp_id', '')} {r.get('emp_name_aadhar', '')} {r.get('company', '')} {r.get('department', '')} {r.get('designation', '')} {rmgr}".lower()
                if not all(t in hay for t in terms):
                    continue
                chk = CHECK_ON if idx in checked_set else CHECK_OFF
                if prefix == "rev":
                    fc = fcounts_cache.get((str(r.get("emp_id", "")), str(r.get("review_type", ""))), 0)
                    vals = (
                        chk, r.get("raw_emp_id") or r.get("emp_id"), r.get("emp_name_aadhar"), r.get("company"),
                        r.get("department"), r.get("designation"), rmgr,
                        fmt_dmy(r.get("doj")), r.get("review_type"), fmt_dmy(r.get("due_date")), f"{r.get('days_overdue', 0)}d",
                        r.get("conducted_status"), f"Yes ({fc})" if fc else "No",
                    )
                else:
                    fc = fcounts_cache.get((str(r.get("emp_id", "")), "Confirmation"), 0)
                    vals = (
                        chk, r.get("raw_emp_id") or r.get("emp_id"), r.get("emp_name_aadhar"), r.get("company"),
                        r.get("department"), r.get("designation"), rmgr,
                        fmt_dmy(r.get("doj")), fmt_dmy(r.get("confirmation_date")),
                        r.get("review_3m_conducted") or "Pending", r.get("review_6m_conducted") or "Pending",
                        f"Yes ({fc})" if fc else "No",
                    )
                tree.insert("", "end", iid=f"{prefix}_{idx}", values=vals)
            cnt_var.set(f"Checked: {len(checked_set)}")
            vis = tree.get_children()
            all_vis_chk = bool(vis) and all(int(i.split("_")[1]) in checked_set for i in vis)
            tree.heading("sel", text=CHECK_ON if all_vis_chk else CHECK_OFF)

        def _toggle_due_click(event, tree: ttk.Treeview, checked_set: set[int], cnt_var: tk.StringVar) -> None:
            region = tree.identify_region(event.x, event.y)
            col = tree.identify_column(event.x)
            if col != "#1":
                return
            if region == "heading":
                vis_idxs = [int(i.split("_")[1]) for i in tree.get_children()]
                all_on = bool(vis_idxs) and all(idx in checked_set for idx in vis_idxs)
                for i in tree.get_children():
                    idx = int(i.split("_")[1])
                    vals = list(tree.item(i, "values"))
                    if all_on:
                        checked_set.discard(idx)
                        vals[0] = CHECK_OFF
                    else:
                        checked_set.add(idx)
                        vals[0] = CHECK_ON
                    tree.item(i, values=vals)
                tree.heading("sel", text=CHECK_OFF if all_on else CHECK_ON)
                cnt_var.set(f"Checked: {len(checked_set)}")
                return "break"
            if region == "cell":
                iid = tree.identify_row(event.y)
                if not iid:
                    return
                idx = int(iid.split("_")[1])
                vals = list(tree.item(iid, "values"))
                if idx in checked_set:
                    checked_set.discard(idx)
                    vals[0] = CHECK_OFF
                else:
                    checked_set.add(idx)
                    vals[0] = CHECK_ON
                tree.item(iid, values=vals)
                cnt_var.set(f"Checked: {len(checked_set)}")
                return "break"

        def _select_all_vis(tree: ttk.Treeview, checked_set: set[int], cnt_var: tk.StringVar, check: bool) -> None:
            for i in tree.get_children():
                idx = int(i.split("_")[1])
                vals = list(tree.item(i, "values"))
                if check:
                    checked_set.add(idx)
                    vals[0] = CHECK_ON
                else:
                    checked_set.discard(idx)
                    vals[0] = CHECK_OFF
                tree.item(i, values=vals)
            if not check:
                checked_set.clear()
            tree.heading("sel", text=CHECK_ON if (check and tree.get_children()) else CHECK_OFF)
            cnt_var.set(f"Checked: {len(checked_set)}")

        rev_tree.bind("<Button-1>", lambda e: _toggle_due_click(e, rev_tree, checked_rev, v_rev_cnt))
        conf_tree.bind("<Button-1>", lambda e: _toggle_due_click(e, conf_tree, checked_conf, v_conf_cnt))
        rev_sel_all_btn.configure(command=lambda: _select_all_vis(rev_tree, checked_rev, v_rev_cnt, True))
        rev_clr_btn.configure(command=lambda: _select_all_vis(rev_tree, checked_rev, v_rev_cnt, False))
        conf_sel_all_btn.configure(command=lambda: _select_all_vis(conf_tree, checked_conf, v_conf_cnt, True))
        conf_clr_btn.configure(command=lambda: _select_all_vis(conf_tree, checked_conf, v_conf_cnt, False))

        def _render_rev(*_a) -> None:
            _render_due_tree(rev_tree, state_holder["reviews"], "rev", checked_rev, v_rev_cnt, cb_rev_mgr, v_rev_mgr, v_rev_q, v_rev_match, v_rev_from, v_rev_to)

        def _render_conf(*_a) -> None:
            _render_due_tree(conf_tree, state_holder["confirmations"], "conf", checked_conf, v_conf_cnt, cb_conf_mgr, v_conf_mgr, v_conf_q, v_conf_match, v_conf_from, v_conf_to)

        cb_rev_mgr.bind("<<ComboboxSelected>>", _render_rev)
        v_rev_q.trace_add("write", lambda *_: _render_rev())
        rev_dt_apply_btn.configure(command=_render_rev)
        rev_dt_clr_btn.configure(command=lambda: (v_rev_from.set(""), v_rev_to.set(""), _render_rev()))
        cb_conf_mgr.bind("<<ComboboxSelected>>", _render_conf)
        v_conf_q.trace_add("write", lambda *_: _render_conf())
        conf_dt_apply_btn.configure(command=_render_conf)
        conf_dt_clr_btn.configure(command=lambda: (v_conf_from.set(""), v_conf_to.set(""), _render_conf()))

        def _reload_all() -> None:
            due = get_due_reviews_and_confirmations(today)
            fcounts_cache.clear()
            fcounts_cache.update(get_hr_review_form_counts())
            state_holder["reviews"] = due["reviews_due"]
            state_holder["confirmations"] = due["confirmations_due"]
            checked_rev.clear()
            checked_conf.clear()
            _render_rev()
            _render_conf()
            _reload_hr_comp()
            _reload_forms()
            self._autofit_tree_columns(rev_tree)
            self._autofit_tree_columns(conf_tree)
            self._autofit_tree_columns(hr_tree)
            self._autofit_tree_columns(frm_tree)

        def _reload_hr_comp(*_a) -> None:
            for iid in hr_tree.get_children():
                hr_tree.delete(iid)
            flt = v_hr_flt.get()
            rows = list_hr_master_details(search=v_hr_q.get().strip(), include_left=False)
            f_iso = parse_dmy_to_iso(v_hr_from.get().strip()) if v_hr_from.get().strip() else ""
            t_iso = parse_dmy_to_iso(v_hr_to.get().strip()) if v_hr_to.get().strip() else ""
            for r in rows:
                flags = str(r.get("validation_flags") or "")
                odoc = str(r.get("original_doc_submitted") or "")
                aad = str(r.get("aadhar_no") or "")
                pan = str(r.get("pan_no") or "")
                uan = str(r.get("uan_no") or "")
                if f_iso or t_iso:
                    doj_iso = parse_dmy_to_iso(str(r.get("doj") or "")) or str(r.get("doj") or "")[:10]
                    if not doj_iso or (f_iso and doj_iso < f_iso) or (t_iso and doj_iso > t_iso):
                        continue
                if flt == "Validation Issues" and not flags:
                    continue
                if flt == "Pending Original Docs" and (not odoc or "return" in odoc.lower()):
                    continue
                if flt == "Missing KYC (Aadhar/PAN/UAN)" and (aad and pan and uan):
                    continue
                hr_tree.insert("", "end", values=(
                    r.get("raw_emp_id") or r.get("emp_id"),
                    r.get("emp_name_aadhar"),
                    r.get("company"),
                    r.get("location"),
                    fmt_dmy(r.get("doj")),
                    mask_pii_value(aad, "aadhar", allow_unmasked=is_admin),
                    mask_pii_value(pan, "pan", allow_unmasked=is_admin),
                    odoc,
                    flags,
                ))

        cb_hr.bind("<<ComboboxSelected>>", _reload_hr_comp)
        v_hr_q.trace_add("write", lambda *_: _reload_hr_comp())
        hr_dt_apply_btn.configure(command=_reload_hr_comp)
        hr_dt_clr_btn.configure(command=lambda: (v_hr_from.set(""), v_hr_to.set(""), _reload_hr_comp()))

        def _get_due_target_rows(kind: str, require_checked: bool = False) -> list[dict]:
            is_rev = kind == "review_due"
            rows_all = state_holder["reviews"] if is_rev else state_holder["confirmations"]
            checked_set = checked_rev if is_rev else checked_conf
            tree = rev_tree if is_rev else conf_tree
            if checked_set:
                return [rows_all[i] for i in sorted(checked_set) if 0 <= i < len(rows_all)]
            if require_checked:
                sel = tree.selection()
                if sel:
                    return [rows_all[int(s.split("_")[1])] for s in sel]
                return []
            vis = [int(i.split("_")[1]) for i in tree.get_children()]
            return [rows_all[i] for i in vis if 0 <= i < len(rows_all)] if vis else rows_all

        def _mark_rev_conducted() -> None:
            sel_idxs = sorted(checked_rev) if checked_rev else [int(i.split("_")[1]) for i in rev_tree.selection()]
            if not sel_idxs:
                messagebox.showwarning("Select Rows", "Check (or select) one or more due review rows first.", parent=dlg)
                return
            cnt = 0
            for idx in sel_idxs:
                rec = state_holder["reviews"][idx]
                fld = "review_3m_conducted" if rec.get("review_type") == "3-Month Review" else "review_6m_conducted"
                if update_hr_review_status(str(rec["emp_id"]), fld, f"Yes ({today_iso})", updated_by=uname):
                    cnt += 1
            self._audit("UPDATED", "HR Review Status", f"{cnt} employee(s)", "Marked Conducted")
            _reload_all()

        def _preview_mail(kind: str) -> None:
            rows_d = _get_due_target_rows(kind)
            if not rows_d:
                messagebox.showinfo(
                    "No Due Records",
                    "No 3-Month or 6-Month reviews are currently due." if kind == "review_due" else "No confirmations are due in the current month.",
                    parent=dlg,
                )
                return
            if kind == "review_due":
                subj, plain, _html = build_review_due_email(rows_d, today)
            else:
                subj, plain, _html = build_confirmation_list_email(rows_d, today)
            pv = tk.Toplevel(dlg)
            pv.title("Email Preview")
            pv.geometry("760x480")
            self._setup_modal_dialog(pv)
            ttk.Label(pv, text=f"Subject: {subj}", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(10, 6))
            txt = scrolledtext.ScrolledText(pv, font=("Consolas", 9))
            txt.pack(fill="both", expand=True, padx=12, pady=(0, 12))
            txt.insert("1.0", plain)
            txt.configure(state="disabled")

        def _collect_db_form_attachments(rows_items: list[dict], tmp_dir: str) -> list[str]:
            out_paths: list[str] = []
            seen_fids: set[int] = set()
            for r_item in rows_items:
                eid_r = str(r_item.get("emp_id") or "").strip()
                if not eid_r:
                    continue
                rt_r = str(r_item.get("review_type") or ("Confirmation" if kind_default(r_item) else "")).strip()
                forms_m = list_hr_review_forms(emp_id=eid_r, review_type=rt_r) if rt_r else []
                if not forms_m:
                    forms_m = list_hr_review_forms(emp_id=eid_r)
                for fr in forms_m:
                    fid = int(fr["id"])
                    if fid in seen_fids:
                        continue
                    seen_fids.add(fid)
                    blob_row = get_hr_review_form_blob(fid)
                    if not blob_row or not blob_row.get("file_blob"):
                        continue
                    safe_eid = re.sub(r"[^A-Za-z0-9_-]", "_", str(r_item.get("raw_emp_id") or eid_r))
                    safe_fn = re.sub(r"[^\w.\- ()]", "_", str(blob_row.get("file_name") or f"form_{fid}.pdf"))
                    dst_p = os.path.join(tmp_dir, f"{safe_eid}_{fid}_{safe_fn}")
                    Path(dst_p).write_bytes(bytes(blob_row["file_blob"]))
                    out_paths.append(dst_p)
            return out_paths

        def kind_default(r_item: dict) -> bool:
            return not bool(r_item.get("review_type"))

        def _send_mail(kind: str) -> None:
            _save_mail_prefs()
            to_s = v_to.get().strip()
            cc_s = v_cc.get().strip()
            if not to_s:
                messagebox.showwarning("Recipient Required", "Enter Internal Team 'To' email address(es).", parent=dlg)
                return
            rows_d = _get_due_target_rows(kind)
            if not rows_d:
                messagebox.showinfo("No Records", "No due records selected/visible.", parent=dlg)
                return
            if kind == "review_due":
                subj, plain, html = build_review_due_email(rows_d, today)
                a_key = rev_key
                fname = f"Reviews_Due_{today_iso}.xlsx"
            else:
                subj, plain, html = build_confirmation_list_email(rows_d, today)
                a_key = conf_key
                fname = f"Due_Confirmations_{ym_str}.xlsx"
            if not messagebox.askyesno("Confirm Send", f"Send email for {len(rows_d)} employee(s) to: {to_s}\nSubject: {subj}", parent=dlg):
                return
            db_tmp = tempfile.mkdtemp(prefix="hr_db_att_")
            try:
                db_atts = _collect_db_form_attachments(rows_d, db_tmp)
                send_hr_digest_email(
                    to_emails=to_s, cc_emails=cc_s, subject=subj, plain_body=plain, html_body=html,
                    rows_for_excel=rows_d, excel_filename=fname, extra_attachments=db_atts, mode=v_mode.get(),
                    smtp_cfg=self.policy.mail_settings, action_key=a_key, mail_kind=kind, actioned_by=uname,
                )
                self._audit("SENT", "HR Digest Mail", kind, f"to={to_s}, count={len(rows_d)}, atts={len(db_atts)}")
                messagebox.showinfo("Sent", "Email sent to internal team successfully!", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Mail Error", self._friendly_error(exc), parent=dlg)
            finally:
                shutil.rmtree(db_tmp, ignore_errors=True)

        def _open_hr_targeted_mail_dialog(kind: str) -> None:
            _save_mail_prefs()
            rows_sel = _get_due_target_rows(kind, require_checked=True)
            if not rows_sel:
                messagebox.showwarning("No Employees Marked", "Check (☑) or select one or more employees first.", parent=dlg)
                return

            hr_all = list_hr_master_details(include_left=False)
            name_to_email: dict[str, str] = {}
            for h in hr_all:
                nm_h = str(h.get("emp_name_aadhar") or "").strip().lower()
                em_h = str(h.get("email_official") or h.get("email_personal") or get_employee_email(str(h.get("emp_id", "")), self.policy) or "").strip()
                if nm_h and em_h:
                    name_to_email[nm_h] = em_h

            def _emp_email(rec: dict) -> str:
                return str(
                    rec.get("email_official")
                    or rec.get("email_personal")
                    or get_employee_email(str(rec.get("emp_id", "")), self.policy)
                    or ""
                ).strip()

            def _mgr_email(mgr_name: str) -> str:
                k = mgr_name.strip().lower()
                if not k:
                    return ""
                if k in name_to_email:
                    return name_to_email[k]
                for nm_k, em_v in name_to_email.items():
                    if k in nm_k or nm_k in k:
                        return em_v
                return ""

            td = tk.Toplevel(dlg)
            td.title("Send Individual / Reporting-Manager Mails")
            self._setup_modal_dialog(td, width=1020, height=560, allow_minmax=True)
            tfrm = ttk.Frame(td, style="Card.TFrame", padding=12)
            tfrm.pack(fill="both", expand=True)

            top_opt = ttk.Frame(tfrm, style="Card.TFrame")
            top_opt.pack(fill="x", pady=(0, 6))
            v_grp = tk.StringVar(value="manager")
            v_tcc = tk.StringVar(value=v_cc.get().strip())
            v_auto_pdf = tk.BooleanVar(value=True)
            v_tcnt = tk.StringVar(value=f"Checked: {len(rows_sel)}")
            ttk.Label(top_opt, text="Send Mode:", style="Card.TLabel").pack(side="left")
            ttk.Radiobutton(top_opt, text="Group by Reporting Manager", variable=v_grp, value="manager").pack(side="left", padx=(6, 10))
            ttk.Radiobutton(top_opt, text="Individual Email per Employee", variable=v_grp, value="individual").pack(side="left", padx=(0, 12))
            ttk.Label(top_opt, text="CC:", style="Card.TLabel").pack(side="left")
            ttk.Entry(top_opt, textvariable=v_tcc, width=26).pack(side="left", fill="x", expand=True, padx=(4, 8))
            ttk.Label(top_opt, textvariable=v_tcnt, style="Muted.TLabel").pack(side="right")

            top_opt2 = ttk.Frame(tfrm, style="Card.TFrame")
            top_opt2.pack(fill="x", pady=(0, 6))
            ttk.Checkbutton(
                top_opt2,
                text="Auto-attach Review Form PDF (Name, DOJ, 3/6M From-To, Reporting Manager)",
                variable=v_auto_pdf,
                style="Card.TCheckbutton",
            ).pack(side="left")
            t_clr_btn = ttk.Button(top_opt2, text="Clear", style="Secondary.TButton")
            t_clr_btn.pack(side="right")
            t_all_btn = ttk.Button(top_opt2, text="Select All", style="Secondary.TButton")
            t_all_btn.pack(side="right", padx=(0, 4))

            ttk.Label(
                tfrm,
                text="Click ☑ to select/deselect rows. Double-click any row to edit Reporting Manager E-mail & To E-mail(s) (separate multiple with ; or ,).",
                style="Muted.TLabel",
            ).pack(anchor="w", pady=(0, 4))

            bf_t = ttk.Frame(tfrm, style="Card.TFrame")
            bf_t.pack(side="bottom", fill="x", pady=(8, 0))

            t_tf = ttk.Frame(tfrm, style="Card.TFrame")
            t_tf.pack(fill="both", expand=True)
            t_tf.rowconfigure(0, weight=1)
            t_tf.columnconfigure(0, weight=1)
            t_cols = ("sel", "target", "mgr_name", "emps", "mgr_email", "to_emails", "atts")
            ttree = ttk.Treeview(t_tf, columns=t_cols, show="headings", style="Modern.Treeview", selectmode="extended")
            for c, h, w in (
                ("sel", CHECK_ON, 34),
                ("target", "Recipient / Employee", 165),
                ("mgr_name", "Reporting Manager", 145),
                ("emps", "Employees Included", 220),
                ("mgr_email", "Reporting Mgr E-mail(s)", 180),
                ("to_emails", "To E-mail(s)", 180),
                ("atts", "Attachments", 140),
            ):
                ttree.heading(c, text=h)
                ttree.column(c, width=w, minwidth=w, anchor="center" if c == "sel" else "w")
            sb_ty = ttk.Scrollbar(t_tf, orient="vertical", command=ttree.yview)
            sb_tx = ttk.Scrollbar(t_tf, orient="horizontal", command=ttree.xview)
            ttree.configure(yscrollcommand=sb_ty.set, xscrollcommand=sb_tx.set)
            ttree.grid(row=0, column=0, sticky="nsew")
            sb_ty.grid(row=0, column=1, sticky="ns")
            sb_tx.grid(row=1, column=0, sticky="ew")

            saved_mgr_emails: dict[str, str] = dict(self.policy.mail_settings.get("mgr_emails") or {})
            batches: list[dict[str, object]] = []
            checked_batches: set[int] = set()

            def _db_form_names(b_rows_in: list[dict]) -> list[str]:
                names_out: list[str] = []
                for r_i in b_rows_in:
                    eid_i = str(r_i.get("emp_id") or "").strip()
                    if not eid_i:
                        continue
                    rt_i = str(r_i.get("review_type") or ("Confirmation" if kind == "confirmation_monthly" else "")).strip()
                    f_list = list_hr_review_forms(emp_id=eid_i, review_type=rt_i) if rt_i else []
                    if not f_list:
                        f_list = list_hr_review_forms(emp_id=eid_i)
                    for fr in f_list:
                        fn = str(fr.get("file_name") or "").strip()
                        if fn and fn not in names_out:
                            names_out.append(fn)
                return names_out

            def _att_label(b: dict[str, object]) -> str:
                custom = [Path(str(p)).name for p in (b.get("files") or [])]  # type: ignore[arg-type]
                db_nms = [f"DB:{fn}" for fn in (b.get("db_forms") or [])]  # type: ignore[arg-type]
                parts = (["Review PDF"] if v_auto_pdf.get() else []) + db_nms + custom
                return ", ".join(parts) if parts else "-"

            def _refresh_batch_row(idx_b: int) -> None:
                b = batches[idx_b]
                chk = CHECK_ON if idx_b in checked_batches else CHECK_OFF
                ttree.item(
                    f"b_{idx_b}",
                    values=(chk, b["label"], b["mgr_name"], b["emp_lbl"], b["mgr_email"], b["to"], _att_label(b)),
                )
                v_tcnt.set(f"Checked: {len(checked_batches)} / {len(batches)}")
                ttree.heading("sel", text=CHECK_ON if (batches and len(checked_batches) == len(batches)) else CHECK_OFF)

            def _rebuild_batches(*_a) -> None:
                batches.clear()
                checked_batches.clear()
                for iid in ttree.get_children():
                    ttree.delete(iid)
                if v_grp.get() == "manager":
                    by_mgr: dict[str, list[dict]] = {}
                    for r in rows_sel:
                        m = str(r.get("reporting_manager") or "Unassigned Manager").strip() or "Unassigned Manager"
                        by_mgr.setdefault(m, []).append(r)
                    for mgr_nm, grp in by_mgr.items():
                        m_em = saved_mgr_emails.get(mgr_nm.lower(), "") or _mgr_email(mgr_nm)
                        emp_ems = [e for e in (_emp_email(x) for x in grp) if e]
                        to_em = "; ".join(dict.fromkeys(emp_ems))
                        emp_lbl = ", ".join(f"{x.get('emp_name_aadhar')} ({x.get('raw_emp_id') or x.get('emp_id')})" for x in grp)
                        batches.append({
                            "label": mgr_nm, "mgr_name": mgr_nm, "rows": grp,
                            "mgr_email": m_em, "to": to_em, "emp_lbl": emp_lbl,
                            "files": [], "db_forms": _db_form_names(grp),
                        })
                else:
                    for r in rows_sel:
                        nm_e = str(r.get("emp_name_aadhar") or r.get("emp_id"))
                        mgr_nm = str(r.get("reporting_manager") or "Unassigned Manager").strip() or "Unassigned Manager"
                        m_em = saved_mgr_emails.get(mgr_nm.lower(), "") or _mgr_email(mgr_nm)
                        em_e = _emp_email(r)
                        batches.append({
                            "label": nm_e, "mgr_name": mgr_nm, "rows": [r],
                            "mgr_email": m_em, "to": em_e,
                            "emp_lbl": f"{nm_e} ({r.get('raw_emp_id') or r.get('emp_id')})",
                            "files": [], "db_forms": _db_form_names([r]),
                        })
                for idx_b, b in enumerate(batches):
                    checked_batches.add(idx_b)
                    ttree.insert("", "end", iid=f"b_{idx_b}", values=(
                        CHECK_ON, b["label"], b["mgr_name"], b["emp_lbl"], b["mgr_email"], b["to"], _att_label(b),
                    ))
                v_tcnt.set(f"Checked: {len(checked_batches)} / {len(batches)}")
                ttree.heading("sel", text=CHECK_ON if batches else CHECK_OFF)

            def _toggle_batch_click(event):
                region = ttree.identify_region(event.x, event.y)
                if ttree.identify_column(event.x) != "#1":
                    return None
                if region == "heading":
                    all_on = bool(batches) and len(checked_batches) == len(batches)
                    checked_batches.clear()
                    if not all_on:
                        checked_batches.update(range(len(batches)))
                    for i_b in range(len(batches)):
                        _refresh_batch_row(i_b)
                    return "break"
                if region == "cell":
                    iid = ttree.identify_row(event.y)
                    if not iid:
                        return None
                    idx_b = int(iid.split("_")[1])
                    if idx_b in checked_batches:
                        checked_batches.discard(idx_b)
                    else:
                        checked_batches.add(idx_b)
                    _refresh_batch_row(idx_b)
                    return "break"
                return None

            def _set_all_batches(check: bool) -> None:
                checked_batches.clear()
                if check:
                    checked_batches.update(range(len(batches)))
                for i_b in range(len(batches)):
                    _refresh_batch_row(i_b)

            def _edit_batch_email(_e=None) -> None:
                sel_b = ttree.selection()
                if not sel_b:
                    messagebox.showwarning("Select Row", "Select a row first.", parent=td)
                    return
                idx_b = int(sel_b[0].split("_")[1])
                b = batches[idx_b]
                ed = tk.Toplevel(td)
                ed.title(f"Edit E-mails — {b['label']}")
                self._setup_modal_dialog(ed, width=520, height=220)
                ef = ttk.Frame(ed, style="Card.TFrame", padding=14)
                ef.pack(fill="both", expand=True)
                ef.columnconfigure(1, weight=1)
                v_me = tk.StringVar(value=str(b["mgr_email"]))
                v_te = tk.StringVar(value=str(b["to"]))
                ttk.Label(ef, text=f"Recipient: {b['label']}   |   Manager: {b['mgr_name']}", style="Card.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
                ttk.Label(ef, text="Reporting Mgr E-mail(s):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
                ttk.Entry(ef, textvariable=v_me).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
                ttk.Label(ef, text="To E-mail(s):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
                ttk.Entry(ef, textvariable=v_te).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
                ttk.Label(ef, text="Separate multiple email IDs with ; or ,", style="Muted.TLabel").grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 8))

                def _save_ed() -> None:
                    b["mgr_email"] = v_me.get().strip()
                    b["to"] = v_te.get().strip()
                    mgr_k = str(b["mgr_name"]).strip().lower()
                    if mgr_k and b["mgr_email"]:
                        saved_mgr_emails[mgr_k] = str(b["mgr_email"])
                        self.policy.mail_settings["mgr_emails"] = saved_mgr_emails
                        save_config(self.policy)
                    _refresh_batch_row(idx_b)
                    ed.destroy()

                eb = ttk.Frame(ef, style="Card.TFrame")
                eb.grid(row=4, column=0, columnspan=2, sticky="e")
                ttk.Button(eb, text="Cancel", style="Secondary.TButton", command=ed.destroy).pack(side="right", padx=(6, 0))
                ttk.Button(eb, text="Save", style="Primary.TButton", command=_save_ed).pack(side="right")

            def _attach_files_to_batch() -> None:
                sel_b = ttree.selection()
                if not sel_b:
                    messagebox.showwarning("Select Row", "Select one or more rows to attach file(s).", parent=td)
                    return
                picked = filedialog.askopenfilenames(parent=td, title="Select Attachment(s) for Selected Record(s)")
                if not picked:
                    return
                for iid in sel_b:
                    idx_b = int(iid.split("_")[1])
                    cur_f: list[str] = list(batches[idx_b].get("files") or [])  # type: ignore[arg-type]
                    for fp in picked:
                        if fp not in cur_f:
                            cur_f.append(fp)
                    batches[idx_b]["files"] = cur_f
                    _refresh_batch_row(idx_b)

            def _clear_batch_files() -> None:
                sel_b = ttree.selection()
                if not sel_b:
                    return
                for iid in sel_b:
                    idx_b = int(iid.split("_")[1])
                    batches[idx_b]["files"] = []
                    _refresh_batch_row(idx_b)

            ttree.bind("<Button-1>", _toggle_batch_click)
            ttree.bind("<Double-1>", _edit_batch_email)
            t_all_btn.configure(command=lambda: _set_all_batches(True))
            t_clr_btn.configure(command=lambda: _set_all_batches(False))
            v_grp.trace_add("write", _rebuild_batches)
            v_auto_pdf.trace_add("write", lambda *_: [ _refresh_batch_row(i) for i in range(len(batches)) ])
            _rebuild_batches()

            def _merged_to_str(b: dict[str, object]) -> str:
                seen_e: set[str] = set()
                out_e: list[str] = []
                for raw_s in (str(b.get("mgr_email") or ""), str(b.get("to") or "")):
                    for part in re.split(r"[;,]", raw_s):
                        em = part.strip()
                        if em and em.lower() not in seen_e:
                            seen_e.add(em.lower())
                            out_e.append(em)
                return "; ".join(out_e)

            def _send_targeted_now() -> None:
                try:
                    sel_batches = [batches[i] for i in sorted(checked_batches) if 0 <= i < len(batches)]
                    if not sel_batches:
                        messagebox.showwarning("No Rows Checked", "Check (☑) one or more rows to send mails.", parent=td)
                        return
                    missing = [str(b["label"]) for b in sel_batches if not _merged_to_str(b)]
                    if missing:
                        messagebox.showwarning(
                            "Missing E-mail(s)",
                            "Double-click to enter Reporting Mgr E-mail or To E-mail(s) for:\n• " + "\n• ".join(missing[:8]),
                            parent=td,
                        )
                        return
                    if not messagebox.askyesno("Confirm Send", f"Send {len(sel_batches)} email(s) via {v_mode.get().upper()}?", parent=td):
                        return
                    sent_n = 0
                    errs: list[str] = []
                    cc_val = v_tcc.get().strip()
                    pdf_tmp = tempfile.mkdtemp(prefix="hr_rev_pdf_")
                    try:
                        for b in sel_batches:
                            b_rows: list[dict] = list(b["rows"])  # type: ignore[arg-type]
                            extra_atts: list[str] = [str(p) for p in (b.get("files") or []) if os.path.exists(str(p))]  # type: ignore[arg-type]
                            extra_atts.extend(_collect_db_form_attachments(b_rows, pdf_tmp))
                            if v_auto_pdf.get():
                                for r_item in b_rows:
                                    safe_eid = re.sub(r"[^A-Za-z0-9_-]", "_", str(r_item.get("raw_emp_id") or r_item.get("emp_id") or "emp"))
                                    pdf_p = os.path.join(pdf_tmp, f"Review_Form_{safe_eid}.pdf")
                                    try:
                                        generate_hr_review_form_pdf(r_item, pdf_p, kind=kind, today=today)
                                        extra_atts.append(pdf_p)
                                    except Exception:
                                        pass
                            if kind == "review_due":
                                subj, plain, html = build_review_due_email(b_rows, today)
                                fname = f"Reviews_Due_{today_iso}.xlsx"
                            else:
                                subj, plain, html = build_confirmation_list_email(b_rows, today)
                                fname = f"Due_Confirmations_{ym_str}.xlsx"
                            subj = f"[{b['label']}] {subj}"
                            to_final = _merged_to_str(b)
                            try:
                                send_hr_digest_email(
                                    to_emails=to_final, cc_emails=cc_val, subject=subj, plain_body=plain, html_body=html,
                                    rows_for_excel=b_rows, excel_filename=fname, extra_attachments=extra_atts,
                                    mode=v_mode.get(), smtp_cfg=self.policy.mail_settings, action_key="",
                                    mail_kind=kind, actioned_by=uname,
                                )
                                sent_n += 1
                            except Exception as exc:
                                errs.append(f"{b['label']}: {exc}")
                    finally:
                        shutil.rmtree(pdf_tmp, ignore_errors=True)
                    self._audit("SENT", "HR Targeted Mail", kind, f"batches={sent_n}/{len(sel_batches)}")
                    if errs:
                        messagebox.showwarning("Partial Send", f"Sent {sent_n}/{len(sel_batches)}.\n\nErrors:\n" + "\n".join(errs[:5]), parent=td)
                    else:
                        messagebox.showinfo("Sent", f"Successfully sent {sent_n} email(s)!", parent=td)
                        td.destroy()
                except Exception as exc:
                    messagebox.showerror("Mail Error", self._friendly_error(exc), parent=td)

            ttk.Button(bf_t, text="Edit E-mails...", style="Secondary.TButton", command=_edit_batch_email).pack(side="left", padx=(0, 6))
            ttk.Button(bf_t, text="Attach File(s)...", style="Secondary.TButton", command=_attach_files_to_batch).pack(side="left", padx=(0, 6))
            ttk.Button(bf_t, text="Clear Attachments", style="Secondary.TButton", command=_clear_batch_files).pack(side="left")
            ttk.Button(bf_t, text="Cancel", style="Secondary.TButton", command=td.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(bf_t, text="Send Checked Mails Now", style="Primary.TButton", command=_send_targeted_now).pack(side="right")

        def _hold_mail(kind: str, days: int) -> None:
            until_s = (today + dt_mod.timedelta(days=days)).isoformat()
            a_key = rev_key if kind == "review_due" else conf_key
            cnt = len(state_holder["reviews"] if kind == "review_due" else state_holder["confirmations"])
            set_hr_mail_action_state(a_key, kind, "held", hold_until=until_s, item_count=cnt, actioned_by=uname)
            messagebox.showinfo("Held", f"Mail prompt held until {until_s}.", parent=dlg)

        def _attach_form_dialog(default_emp_id: str = "", default_type: str = "3-Month Review", default_date: str = "") -> None:
            ad = tk.Toplevel(dlg)
            ad.title("Attach Review / Confirmation Form (Record Keeping)")
            ad.configure(bg=BG_CARD)
            self._setup_modal_dialog(ad, allow_minmax=True)
            af = ttk.Frame(ad, style="Card.TFrame", padding=14)
            af.pack(fill="both", expand=True)
            mst_att = merged_master(self.policy)
            emp_att_choices = sorted(f"{rec[3]} - {rec[0] or rec[2]}" for rec in mst_att.values())
            init_eid_disp = default_emp_id
            if default_emp_id and norm_id(default_emp_id) in mst_att:
                _r_m = mst_att[norm_id(default_emp_id)]
                init_eid_disp = f"{_r_m[3]} - {_r_m[0] or _r_m[2]}"
            v_eid = tk.StringVar(value=init_eid_disp)
            v_rt = tk.StringVar(value=default_type or "3-Month Review")
            v_rd = tk.StringVar(value=fmt_dmy(default_date or today_iso))
            v_fp = tk.StringVar()
            v_rm = tk.StringVar()
            v_mark_cond = tk.BooleanVar(value=default_type in ("3-Month Review", "6-Month Review"))

            ttk.Label(af, text="Employee (ID / Name) *:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            cb_att_emp = ttk.Combobox(af, textvariable=v_eid, values=emp_att_choices, width=32)
            cb_att_emp.grid(row=0, column=1, sticky="ew", padx=6, pady=4)
            self._bind_combobox_partial_search(cb_att_emp, emp_att_choices)
            ttk.Label(af, text="Review Type:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Combobox(af, textvariable=v_rt, values=["3-Month Review", "6-Month Review", "Confirmation", "Other"], state="readonly").grid(row=1, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(af, text="Review Date:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            self._make_date_entry(af, v_rd).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(af, text="Form File *:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            fp_row = ttk.Frame(af, style="Card.TFrame")
            fp_row.grid(row=3, column=1, sticky="ew", padx=6, pady=4)
            ttk.Entry(fp_row, textvariable=v_fp, width=28).pack(side="left", fill="x", expand=True)
            ttk.Button(
                fp_row, text="Browse...", style="Secondary.TButton",
                command=lambda: v_fp.set(filedialog.askopenfilename(
                    parent=ad, title="Select Review Form",
                    filetypes=[("Documents & Images", "*.pdf;*.docx;*.doc;*.xlsx;*.xls;*.png;*.jpg;*.jpeg"), ("All files", "*.*")],
                ) or v_fp.get()),
            ).pack(side="left", padx=(6, 0))
            ttk.Label(af, text="Remarks:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
            ttk.Entry(af, textvariable=v_rm).grid(row=4, column=1, sticky="ew", padx=6, pady=4)
            ttk.Checkbutton(af, text="Also mark this review as Conducted (Yes)", variable=v_mark_cond, style="Card.TCheckbutton").grid(row=5, column=1, sticky="w", padx=6, pady=4)
            af.columnconfigure(1, weight=1)

            def _save_form() -> None:
                raw_eid_in = v_eid.get().strip()
                eid_s = norm_id(raw_eid_in.split(" - ", 1)[0].strip()) or raw_eid_in.split(" - ", 1)[0].strip()
                fp_s = v_fp.get().strip()
                if not eid_s or not fp_s:
                    messagebox.showwarning("Required", "Employee ID and Form File are required.", parent=ad)
                    return
                try:
                    res = save_hr_review_form(
                        emp_id=eid_s, review_type=v_rt.get(), file_path=fp_s,
                        review_date=parse_dmy_to_iso(v_rd.get().strip()), remarks=v_rm.get().strip(), uploaded_by=uname,
                    )
                    if v_mark_cond.get():
                        if v_rt.get() == "3-Month Review":
                            update_hr_review_status(eid_s, "review_3m_conducted", f"Yes ({today_iso})", updated_by=uname)
                        elif v_rt.get() == "6-Month Review":
                            update_hr_review_status(eid_s, "review_6m_conducted", f"Yes ({today_iso})", updated_by=uname)
                    self._audit("ATTACHED", "HR Review Form", res["file_name"], f"emp={eid_s}, type={v_rt.get()}")
                    ad.destroy()
                    _reload_all()
                    messagebox.showinfo("Saved", f"Attached '{res['file_name']}' for Emp {eid_s}.", parent=dlg)
                except Exception as exc:
                    messagebox.showerror("Attach Error", self._friendly_error(exc), parent=ad)

            bf = ttk.Frame(af, style="Card.TFrame")
            bf.grid(row=6, column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=ad.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(bf, text="Save Form to DB", style="Primary.TButton", command=_save_form).pack(side="right")
            ad.update_idletasks()
            aw = max(560, ad.winfo_reqwidth() + 24)
            ah = max(310, ad.winfo_reqheight() + 20)
            ad.minsize(aw, ah)
            ad.geometry(f"{aw}x{ah}")

        def _attach_from_rev_sel() -> None:
            sel = rev_tree.selection()
            if not sel:
                _attach_form_dialog()
                return
            rec = state_holder["reviews"][int(sel[0].split("_")[1])]
            _attach_form_dialog(str(rec["emp_id"]), str(rec.get("review_type", "3-Month Review")), str(rec.get("due_date", today_iso)))

        def _attach_from_conf_sel() -> None:
            sel = conf_tree.selection()
            if not sel:
                _attach_form_dialog(default_type="Confirmation")
                return
            rec = state_holder["confirmations"][int(sel[0].split("_")[1])]
            _attach_form_dialog(str(rec["emp_id"]), "Confirmation", str(rec.get("confirmation_date", today_iso)))

        def _open_selected_form() -> None:
            sel = frm_tree.selection()
            if not sel:
                messagebox.showwarning("Select Form", "Select an attached review form row first.", parent=dlg)
                return
            fid = int(sel[0].split("_")[1])
            row = get_hr_review_form_blob(fid)
            if not row:
                messagebox.showerror("Not Found", "Attached form not found in database.", parent=dlg)
                return
            out_p = filedialog.asksaveasfilename(
                parent=dlg, title="Save / Download Review Form",
                initialfile=str(row["file_name"]),
            )
            if not out_p:
                return
            Path(out_p).write_bytes(bytes(row["file_blob"]))
            if messagebox.askyesno("Downloaded", f"Saved to:\n{out_p}\n\nOpen file now?", parent=dlg):
                os.startfile(out_p)

        def _delete_selected_form() -> None:
            sel = frm_tree.selection()
            if not sel:
                return
            fid = int(sel[0].split("_")[1])
            if not messagebox.askyesno("Confirm Delete", "Delete this attached review form from record keeping?", parent=dlg):
                return
            delete_hr_review_form(fid)
            self._audit("DELETED", "HR Review Form", f"id={fid}", "Deleted review form")
            _reload_all()

        def _export_due_excel(kind: str) -> None:
            is_rev = kind == "review_due"
            rows_d = _get_due_target_rows(kind)
            if not rows_d:
                messagebox.showinfo(
                    "Nothing to Export",
                    "No 3M/6M reviews due." if is_rev else "No confirmations due for current month.",
                    parent=dlg,
                )
                return
            default_fn = f"Reviews_Due_{today_iso}.xlsx" if is_rev else f"Due_Confirmations_{ym_str}.xlsx"
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title="Save Excel Report",
                initialfile=default_fn,
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                export_hr_due_list_excel(
                    rows_d,
                    out_p,
                    sheet_title="3M_6M_Reviews_Due" if is_rev else "Due_Confirmations",
                )
                if messagebox.askyesno("Exported", f"Saved {len(rows_d)} record(s) to:\n{out_p}\n\nOpen file now?", parent=dlg):
                    self._open_path(out_p)
            except Exception as exc:
                messagebox.showerror("Export Error", self._friendly_error(exc), parent=dlg)

        ttk.Button(rev_btn_f, text="Mark Selected Conducted (Yes)", style="Secondary.TButton", command=_mark_rev_conducted).pack(side="left", padx=(0, 6))
        ttk.Button(rev_btn_f, text="Attach Review Form...", style="Secondary.TButton", command=_attach_from_rev_sel).pack(side="left", padx=(0, 6))
        ttk.Button(rev_btn_f, text="Export Excel...", style="Secondary.TButton", command=lambda: _export_due_excel("review_due")).pack(side="left", padx=(0, 6))
        ttk.Button(rev_btn_f, text="Preview Mail", style="Secondary.TButton", command=lambda: _preview_mail("review_due")).pack(side="left", padx=(0, 6))
        ttk.Button(rev_btn_f, text="Hold 1 Day", style="Secondary.TButton", command=lambda: _hold_mail("review_due", 1)).pack(side="left", padx=(0, 6))
        ttk.Button(rev_btn_f, text="Send 3M/6M Review Mail", style="Primary.TButton", command=lambda: _send_mail("review_due")).pack(side="right")
        ttk.Button(rev_btn_f, text="Send Individual / Mgr Mails...", style="Secondary.TButton", command=lambda: _open_hr_targeted_mail_dialog("review_due")).pack(side="right", padx=(0, 6))

        ttk.Button(conf_btn_f, text="Attach Confirmation Form...", style="Secondary.TButton", command=_attach_from_conf_sel).pack(side="left", padx=(0, 6))
        ttk.Button(conf_btn_f, text="Export Excel...", style="Secondary.TButton", command=lambda: _export_due_excel("confirmation_monthly")).pack(side="left", padx=(0, 6))
        ttk.Button(conf_btn_f, text="Preview Mail", style="Secondary.TButton", command=lambda: _preview_mail("confirmation_monthly")).pack(side="left", padx=(0, 6))
        ttk.Button(conf_btn_f, text="Hold 7 Days", style="Secondary.TButton", command=lambda: _hold_mail("confirmation_monthly", 7)).pack(side="left", padx=(0, 6))
        ttk.Button(conf_btn_f, text="Publish Confirmation List via Mail", style="Primary.TButton", command=lambda: _send_mail("confirmation_monthly")).pack(side="right")
        ttk.Button(conf_btn_f, text="Send Individual / Mgr Mails...", style="Secondary.TButton", command=lambda: _open_hr_targeted_mail_dialog("confirmation_monthly")).pack(side="right", padx=(0, 6))

        ttk.Button(frm_btn_f, text="+ Attach Form...", style="Primary.TButton", command=lambda: _attach_form_dialog()).pack(side="left", padx=(0, 6))
        ttk.Button(frm_btn_f, text="Download / Open Selected...", style="Secondary.TButton", command=_open_selected_form).pack(side="left", padx=(0, 6))
        ttk.Button(frm_btn_f, text="Delete Selected", style="Danger.TButton", command=_delete_selected_form).pack(side="left")

        _reload_all()
        if 0 <= initial_tab < 4:
            nb.select(initial_tab)

    def _open_region_location_manpower_dialog(self) -> None:
        """Region-wise & Location-wise Manpower viewer with Regional Manager mapping and 3-sheet Excel export."""
        dlg = tk.Toplevel(self)
        dlg.title("Region-wise & Location-wise Manpower with Regional Manager")
        self._setup_modal_dialog(dlg, width=1120, height=620, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        uname = str((self.current_user or {}).get("username") or "User")

        mst_map = merged_master(self.policy)
        hr_map = {norm_id(str(r.get("emp_id") or "")): r for r in list_hr_master_details(include_left=True)}
        db_left = get_db_left_ids()

        all_regions = sorted({
            *{str(rec[6] or (hr_map.get(nid) or {}).get("region") or "").strip().upper()
              for nid, rec in mst_map.items()
              if str(rec[6] or (hr_map.get(nid) or {}).get("region") or "").strip()},
        })
        all_locs = sorted({
            *{str((rec[7] if len(rec) > 7 else "") or (hr_map.get(nid) or {}).get("location") or "").strip()
              for nid, rec in mst_map.items()
              if str((rec[7] if len(rec) > 7 else "") or (hr_map.get(nid) or {}).get("location") or "").strip()},
        }, key=lambda s: s.lower())
        all_mgr_choices = sorted({
            *{str((hr_map.get(nid) or {}).get("reporting_manager") or "").strip()
              for nid in mst_map
              if str((hr_map.get(nid) or {}).get("reporting_manager") or "").strip()},
            *get_hr_lookup_options("reporting_manager"),
        }, key=lambda s: s.lower())

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 6))
        v_comp = tk.StringVar(value="ALL")
        v_reg = tk.StringVar(value="ALL")
        v_loc = tk.StringVar(value="ALL")
        v_stat = tk.StringVar(value="Active Only")
        v_search = tk.StringVar()

        ttk.Label(top, text="Company:", style="Card.TLabel").pack(side="left")
        cb_cp = ttk.Combobox(top, textvariable=v_comp, values=get_company_codes(include_all=True, include_none=False), state="readonly", width=8)
        cb_cp.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Region:", style="Card.TLabel").pack(side="left")
        cb_rg = ttk.Combobox(top, textvariable=v_reg, values=["ALL", *all_regions, "(Unassigned)"], state="readonly", width=11)
        cb_rg.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Location:", style="Card.TLabel").pack(side="left")
        cb_lc = ttk.Combobox(top, textvariable=v_loc, values=["ALL", *all_locs, "(Unassigned)"], state="readonly", width=14)
        cb_lc.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Status:", style="Card.TLabel").pack(side="left")
        cb_st = ttk.Combobox(top, textvariable=v_stat, values=["Active Only", "All (Active + LEFT)", "LEFT Only"], state="readonly", width=16)
        cb_st.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Search:", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=v_search, width=18).pack(side="left", padx=(4, 6))

        sum_lbl = ttk.Label(frm, text="", style="Card.TLabel", font=("Segoe UI", 9, "bold"))
        sum_lbl.pack(anchor="w", pady=(0, 6))

        nb_mp = ttk.Notebook(frm)
        nb_mp.pack(fill="both", expand=True)

        t_reg = ttk.Frame(nb_mp, style="Card.TFrame", padding=4)
        t_loc = ttk.Frame(nb_mp, style="Card.TFrame", padding=4)
        t_emp = ttk.Frame(nb_mp, style="Card.TFrame", padding=4)
        nb_mp.add(t_reg, text="Region-wise Summary")
        nb_mp.add(t_loc, text="Location-wise Summary")
        nb_mp.add(t_emp, text="Employee-wise Detail")

        def _make_tree(parent: ttk.Frame, col_defs: list[tuple[str, str, int, str]]) -> ttk.Treeview:
            parent.rowconfigure(0, weight=1)
            parent.columnconfigure(0, weight=1)
            tr = ttk.Treeview(parent, columns=[c[0] for c in col_defs], show="headings", style="Modern.Treeview")
            for cid, ctitle, cw, canc in col_defs:
                tr.heading(cid, text=ctitle)
                tr.column(cid, width=cw, anchor=canc)
            vy = ttk.Scrollbar(parent, orient="vertical", command=tr.yview)
            vx = ttk.Scrollbar(parent, orient="horizontal", command=tr.xview)
            tr.configure(yscrollcommand=vy.set, xscrollcommand=vx.set)
            tr.grid(row=0, column=0, sticky="nsew")
            vy.grid(row=0, column=1, sticky="ns")
            vx.grid(row=1, column=0, sticky="ew")
            return tr

        tr_reg = _make_tree(t_reg, [
            ("region", "Region", 110, "center"),
            ("rmgr", "Regional Manager", 210, "w"),
            ("active", "Active", 80, "e"),
            ("efsr", "EFSR / Hybrid", 100, "e"),
            ("office", "Office / ESSL", 100, "e"),
            ("left", "LEFT", 80, "e"),
            ("total", "Total", 85, "e"),
        ])
        tr_loc = _make_tree(t_loc, [
            ("region", "Region", 95, "center"),
            ("loc", "Base Location", 160, "w"),
            ("rmgr", "Regional Manager", 190, "w"),
            ("active", "Active", 75, "e"),
            ("efsr", "EFSR / Hybrid", 95, "e"),
            ("office", "Office / ESSL", 95, "e"),
            ("left", "LEFT", 75, "e"),
            ("total", "Total", 80, "e"),
        ])
        tr_emp = _make_tree(t_emp, [
            ("eid", "Emp ID", 72, "center"),
            ("name", "Employee Name", 180, "w"),
            ("comp", "Company", 72, "center"),
            ("dept", "Department", 120, "w"),
            ("desig", "Designation", 130, "w"),
            ("etype", "Type", 82, "center"),
            ("region", "Region", 82, "center"),
            ("loc", "Base Location", 125, "w"),
            ("rmgr", "Regional Manager", 150, "w"),
            ("mgr", "Reporting Manager", 150, "w"),
            ("status", "Status", 72, "center"),
        ])

        cache: dict[str, list] = {"reg": [], "loc": [], "emp": []}

        def _load(*_a) -> None:
            reg_mgrs = list_region_managers()
            cf = v_comp.get().strip() or "ALL"
            rf = v_reg.get().strip() or "ALL"
            lf = v_loc.get().strip() or "ALL"
            sf = v_stat.get().strip()
            q_words = v_search.get().strip().lower().split()

            reg_agg: dict[str, list[int]] = {}
            loc_agg: dict[tuple[str, str], list[int]] = {}
            reg_rep_mgrs: dict[str, set[str]] = {}
            loc_rep_mgrs: dict[tuple[str, str], set[str]] = {}
            emp_rows: list[tuple[str, ...]] = []
            tot_act = tot_ef = tot_off = tot_left = 0

            for nid, rec in mst_map.items():
                hr = hr_map.get(nid) or {}
                is_l = (nid in db_left) or is_left_id(nid, self.policy)
                if sf == "Active Only" and is_l:
                    continue
                if sf == "LEFT Only" and not is_l:
                    continue
                comp_v = str(rec[5] or "").strip()
                if cf != "ALL" and comp_v.upper() != cf.upper():
                    continue
                reg_v = str(rec[6] or hr.get("region") or "").strip().upper() or "(Unassigned)"
                if rf != "ALL" and reg_v != rf.upper() and not (rf == "(Unassigned)" and reg_v == "(Unassigned)"):
                    continue
                loc_v = str((rec[7] if len(rec) > 7 else "") or hr.get("location") or "").strip() or "(Unassigned)"
                if lf != "ALL" and loc_v != lf:
                    continue
                rep_mgr_v = str(hr.get("reporting_manager") or "").strip()
                rmgr_v = (reg_mgrs.get(reg_v, "") if reg_v != "(Unassigned)" else "") or rep_mgr_v
                eff_mgr_v = rep_mgr_v or rmgr_v
                if eff_mgr_v:
                    reg_rep_mgrs.setdefault(reg_v, set()).add(eff_mgr_v)
                    loc_rep_mgrs.setdefault((reg_v, loc_v), set()).add(eff_mgr_v)
                raw_eid = str(rec[3] or nid).strip()
                name_v = str(rec[0] or "").strip()
                dept_v = str(rec[1] or "").strip()
                desig_v = str(hr.get("designation") or "").strip()
                etype_v = str(rec[4] or "").strip()
                st_lbl = "LEFT" if is_l else "Active"

                if q_words:
                    hay = f"{raw_eid} {name_v} {comp_v} {dept_v} {reg_v} {loc_v} {rmgr_v} {rep_mgr_v}".lower()
                    if not all(w in hay for w in q_words):
                        continue

                is_ef = "EFSR" in etype_v.upper()
                ra = reg_agg.setdefault(reg_v, [0, 0, 0, 0])
                la = loc_agg.setdefault((reg_v, loc_v), [0, 0, 0, 0])
                if is_l:
                    ra[3] += 1
                    la[3] += 1
                    tot_left += 1
                else:
                    ra[0] += 1
                    la[0] += 1
                    tot_act += 1
                    if is_ef:
                        ra[1] += 1
                        la[1] += 1
                        tot_ef += 1
                    else:
                        ra[2] += 1
                        la[2] += 1
                        tot_off += 1

                emp_rows.append((
                    raw_eid, name_v, comp_v, dept_v, desig_v, etype_v,
                    reg_v, loc_v, rmgr_v or "-", rep_mgr_v or rmgr_v or "-", st_lbl,
                ))

            for tr_x in (tr_reg, tr_loc, tr_emp):
                for iid in tr_x.get_children():
                    tr_x.delete(iid)

            cache["reg"] = []
            for rg_k, (a_c, ef_c, of_c, l_c) in sorted(reg_agg.items(), key=lambda x: (-x[1][0], x[0])):
                rm_s = (reg_mgrs.get(rg_k, "") if rg_k != "(Unassigned)" else "") or ", ".join(sorted(reg_rep_mgrs.get(rg_k, set())))[:60]
                row_t = (rg_k, rm_s or "(Not Assigned)", a_c, ef_c, of_c, l_c, a_c + l_c)
                cache["reg"].append(row_t)
                tr_reg.insert("", "end", values=row_t)

            cache["loc"] = []
            for (rg_k, lc_k), (a_c, ef_c, of_c, l_c) in sorted(loc_agg.items(), key=lambda x: (x[0][0], -x[1][0], x[0][1])):
                rm_s = (reg_mgrs.get(rg_k, "") if rg_k != "(Unassigned)" else "") or ", ".join(sorted(loc_rep_mgrs.get((rg_k, lc_k), set())))[:60]
                row_t = (rg_k, lc_k, rm_s or "(Not Assigned)", a_c, ef_c, of_c, l_c, a_c + l_c)
                cache["loc"].append(row_t)
                tr_loc.insert("", "end", values=row_t)

            cache["emp"] = sorted(emp_rows, key=lambda x: (x[6], x[7], x[1]))
            for row_t in cache["emp"]:
                tr_emp.insert("", "end", values=row_t)

            for tr_x in (tr_reg, tr_loc, tr_emp):
                self._apply_tree_grid_stripes(tr_x)

            sum_lbl.configure(
                text=f"Regions: {len(reg_agg)}   |   Locations: {len(loc_agg)}   |   "
                     f"Active: {tot_act}  (EFSR: {tot_ef} | Office: {tot_off})   |   LEFT: {tot_left}"
            )

        def _edit_region_manager_one(region_code: str) -> None:
            if not region_code or region_code == "(Unassigned)":
                return
            reg_mgrs = list_region_managers()
            sub = tk.Toplevel(dlg)
            sub.title(f"Assign Regional / Reporting Manager — {region_code}")
            self._setup_modal_dialog(sub, width=440, height=215)
            sfrm = ttk.Frame(sub, style="Card.TFrame", padding=14)
            sfrm.pack(fill="both", expand=True)
            ttk.Label(sfrm, text=f"Region: {region_code}", style="Card.TLabel", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 8))
            v_rm = tk.StringVar(value=reg_mgrs.get(region_code, ""))
            cb = ttk.Combobox(sfrm, textvariable=v_rm, values=all_mgr_choices, width=40)
            cb.pack(fill="x", pady=(0, 8))
            cb.focus_set()
            v_sync_emp = tk.BooleanVar(value=True)
            v_ovw_emp = tk.BooleanVar(value=False)
            ttk.Checkbutton(sfrm, text="Link to employees' Reporting Manager (fill blank)", variable=v_sync_emp, style="Card.TCheckbutton").pack(anchor="w")
            ttk.Checkbutton(sfrm, text="Overwrite existing Reporting Manager in this Region", variable=v_ovw_emp, style="Card.TCheckbutton").pack(anchor="w", pady=(0, 10))

            def _save_one() -> None:
                mv = v_rm.get().strip()
                set_region_manager(region_code, mv, updated_by=uname)
                if mv and (v_sync_emp.get() or v_ovw_emp.get()):
                    sync_regional_manager_to_employees(region_code, mv, overwrite_existing=v_ovw_emp.get(), updated_by=uname)
                    hr_map.update({norm_id(str(r.get("emp_id") or "")): r for r in list_hr_master_details(include_left=True)})
                sub.destroy()
                _load()
                self._refresh_master_tree()

            bf_s = ttk.Frame(sfrm, style="Card.TFrame")
            bf_s.pack(fill="x")
            ttk.Button(bf_s, text="Save", style="Primary.TButton", command=_save_one).pack(side="right")
            ttk.Button(bf_s, text="Cancel", style="Secondary.TButton", command=sub.destroy).pack(side="right", padx=(0, 6))

        def _open_assign_all_dialog() -> None:
            reg_mgrs = list_region_managers()
            sub = tk.Toplevel(dlg)
            sub.title("Assign Regional / Reporting Managers (All Regions)")
            self._setup_modal_dialog(sub, width=560, height=520, allow_minmax=True)
            sfrm = ttk.Frame(sub, style="Card.TFrame", padding=12)
            sfrm.pack(fill="both", expand=True)
            ttk.Label(
                sfrm,
                text="Map each Region to its Regional / Reporting Manager (saved in shared DB):",
                style="Card.TLabel", font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w", pady=(0, 8))

            cv_s = tk.Canvas(sfrm, bg="#FFFFFF", highlightthickness=1, highlightbackground="#CBD5E1")
            vs_s = ttk.Scrollbar(sfrm, orient="vertical", command=cv_s.yview)
            cv_s.configure(yscrollcommand=vs_s.set)
            vs_s.pack(side="right", fill="y")
            cv_s.pack(side="left", fill="both", expand=True)
            in_s = ttk.Frame(cv_s, style="Card.TFrame", padding=8)
            cv_s.create_window((0, 0), window=in_s, anchor="nw")
            in_s.bind("<Configure>", lambda _e: cv_s.configure(scrollregion=(0, 0, max(1, cv_s.winfo_width()), max(1, in_s.winfo_reqheight()))))

            reg_vars: dict[str, tk.StringVar] = {}
            regs_all = sorted({*all_regions, *reg_mgrs.keys()})
            for ri, rg in enumerate(regs_all):
                ttk.Label(in_s, text=rg, style="Card.TLabel", font=("Segoe UI", 9, "bold"), width=14).grid(row=ri, column=0, sticky="w", pady=4, padx=(0, 8))
                vr = tk.StringVar(value=reg_mgrs.get(rg, ""))
                reg_vars[rg] = vr
                ttk.Combobox(in_s, textvariable=vr, values=all_mgr_choices, width=36).grid(row=ri, column=1, sticky="ew", pady=4)

            v_sync_all = tk.BooleanVar(value=True)
            ttk.Checkbutton(
                sfrm,
                text="Also fill blank Reporting Manager on employees in each mapped Region",
                variable=v_sync_all, style="Card.TCheckbutton",
            ).pack(anchor="w", pady=(6, 0))

            bf_a = ttk.Frame(sfrm, style="Card.TFrame")
            bf_a.pack(fill="x", pady=(8, 0))

            def _save_all() -> None:
                linked_cnt = 0
                for rg, vr in reg_vars.items():
                    mv = vr.get().strip()
                    set_region_manager(rg, mv, updated_by=uname)
                    if mv and v_sync_all.get():
                        linked_cnt += sync_regional_manager_to_employees(rg, mv, overwrite_existing=False, updated_by=uname)
                if linked_cnt:
                    hr_map.update({norm_id(str(r.get("emp_id") or "")): r for r in list_hr_master_details(include_left=True)})
                sub.destroy()
                _load()
                self._refresh_master_tree()
                messagebox.showinfo("Saved", f"Regional / Reporting Manager mappings updated.\nLinked to {linked_cnt} employee(s) with blank Reporting Manager.", parent=dlg)

            ttk.Button(bf_a, text="Save All", style="Primary.TButton", command=_save_all).pack(side="right")
            ttk.Button(bf_a, text="Cancel", style="Secondary.TButton", command=sub.destroy).pack(side="right", padx=(0, 6))

        def _export_xlsx() -> None:
            if not cache["emp"]:
                messagebox.showinfo("No Data", "No employees match the current filters.", parent=dlg)
                return
            cf = v_comp.get().strip() or "ALL"
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title="Export Region & Location Manpower (.xlsx)",
                initialfile=f"Manpower_Region_Location_{cf}_{dt_mod.date.today().strftime('%Y%m%d')}.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            import openpyxl
            from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
            from openpyxl.utils import get_column_letter
            wb = openpyxl.Workbook()
            fill_h = PatternFill("solid", fgColor="1E3A8A")
            font_h = Font(bold=True, color="FFFFFF")
            thin = Side(style="thin", color="CBD5E1")
            bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

            def _write_sheet(ws, title_s: str, hdrs: list[str], data_rows: list[tuple], sum_cols: list[int], widths: list[int]) -> None:
                ws.title = title_s
                for ci, ht in enumerate(hdrs, start=1):
                    c = ws.cell(1, ci, ht)
                    c.fill = fill_h
                    c.font = font_h
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    c.border = bdr
                for ri, r in enumerate(data_rows, start=2):
                    for ci, v in enumerate(r, start=1):
                        c = ws.cell(ri, ci, v)
                        c.border = bdr
                        if ci in sum_cols:
                            c.alignment = Alignment(horizontal="right")
                if sum_cols and data_rows:
                    tr_r = len(data_rows) + 2
                    ws.cell(tr_r, 1, "TOTAL").font = Font(bold=True)
                    for ci in sum_cols:
                        cl = get_column_letter(ci)
                        c = ws.cell(tr_r, ci, f"=SUM({cl}2:{cl}{tr_r - 1})")
                        c.font = Font(bold=True)
                        c.border = bdr
                for ci, w in enumerate(widths, start=1):
                    ws.column_dimensions[get_column_letter(ci)].width = w
                ws.freeze_panes = "A2"

            _write_sheet(
                wb.active, "Region_Summary",
                ["Region", "Regional Manager", "Active", "EFSR / Hybrid", "Office / ESSL", "LEFT", "Total"],
                cache["reg"], [3, 4, 5, 6, 7], [16, 26, 12, 14, 14, 12, 12],
            )
            _write_sheet(
                wb.create_sheet(), "Location_Summary",
                ["Region", "Base Location", "Regional Manager", "Active", "EFSR / Hybrid", "Office / ESSL", "LEFT", "Total"],
                cache["loc"], [4, 5, 6, 7, 8], [14, 22, 26, 12, 14, 14, 12, 12],
            )
            _write_sheet(
                wb.create_sheet(), "Employee_Detail",
                ["Emp ID", "Employee Name", "Company", "Department", "Designation", "Type", "Region", "Base Location", "Regional Manager", "Reporting Manager", "Status"],
                cache["emp"], [], [12, 26, 12, 18, 20, 12, 12, 18, 24, 24, 10],
            )
            wb.save(out_p)
            if messagebox.askyesno("Exported", f"Saved Manpower Report to:\n{out_p}\n\nOpen now?", parent=dlg):
                self._open_path(out_p, folder_only=False)

        cb_cp.bind("<<ComboboxSelected>>", _load)
        cb_rg.bind("<<ComboboxSelected>>", _load)
        cb_lc.bind("<<ComboboxSelected>>", _load)
        cb_st.bind("<<ComboboxSelected>>", _load)
        v_search.trace_add("write", _load)
        tr_reg.bind("<Double-1>", lambda _e: _edit_region_manager_one(str(tr_reg.item(tr_reg.selection()[0], "values")[0])) if tr_reg.selection() else None)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Assign Regional Managers...", style="Secondary.TButton", command=_open_assign_all_dialog).pack(side="left", padx=(0, 8))
        ttk.Button(bf, text="Export Manpower (.xlsx)...", style="Primary.TButton", command=_export_xlsx).pack(side="left")
        ttk.Label(bf, text="Tip: Double-click any Region row to quickly set its Regional Manager.", style="Muted.TLabel").pack(side="left", padx=(12, 0))
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        _load()

    def _open_custom_emp_report_dialog(self) -> None:
        """Export Employee Master report filtered by Company, Region, Reporting Manager, and selected fields."""
        is_admin = bool(self.current_user and str(self.current_user.get("role", "")) == "Admin")
        hr_rows = list_hr_master_details(include_left=True)
        mst_map = merged_master(self.policy)
        regions = sorted({
            *{str(r.get("region") or "").strip() for r in hr_rows if str(r.get("region") or "").strip()},
            *{str(rec[6] or "").strip() for rec in mst_map.values() if str(rec[6] or "").strip()},
        })
        managers = sorted({
            *{str(r.get("reporting_manager") or "").strip() for r in hr_rows if str(r.get("reporting_manager") or "").strip()},
            *{v for v in list_region_managers().values() if v},
        })

        dlg = tk.Toplevel(self)
        dlg.title("Custom Employee Master Report (.xlsx)")
        self._setup_modal_dialog(dlg, width=720, height=580, allow_minmax=True)

        wrap = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        wrap.pack(fill="both", expand=True)

        flt = ttk.LabelFrame(wrap, text="Report Filters (Region-wise / Reporting Manager-wise / Status)", style="Card.TLabelframe", padding=10)
        flt.pack(fill="x", pady=(0, 10))
        flt.columnconfigure(1, weight=1)
        flt.columnconfigure(3, weight=1)

        v_comp = tk.StringVar(value="ALL")
        v_reg = tk.StringVar(value="ALL")
        v_mgr = tk.StringVar(value="ALL")
        cur_st = self.mst_status_flt.get().strip().upper() if hasattr(self, "mst_status_flt") else "ALL"
        v_st = tk.StringVar(value="LEFT Only" if cur_st == "LEFT" else ("All" if cur_st == "ALL" else "Active Only"))

        ttk.Label(flt, text="Company:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 6))
        ttk.Combobox(flt, textvariable=v_comp, values=get_company_codes(include_all=True, include_none=True), state="readonly").grid(row=0, column=1, sticky="ew", pady=4, padx=(0, 12))
        ttk.Label(flt, text="Region:", style="Card.TLabel").grid(row=0, column=2, sticky="w", pady=4, padx=(0, 6))
        ttk.Combobox(flt, textvariable=v_reg, values=["ALL"] + regions, state="readonly").grid(row=0, column=3, sticky="ew", pady=4)

        ttk.Label(flt, text="Reporting / Regional Mgr:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 6))
        ttk.Combobox(flt, textvariable=v_mgr, values=["ALL"] + managers, state="readonly").grid(row=1, column=1, sticky="ew", pady=4, padx=(0, 12))
        ttk.Label(flt, text="Status:", style="Card.TLabel").grid(row=1, column=2, sticky="w", pady=4, padx=(0, 6))
        ttk.Combobox(flt, textvariable=v_st, values=["Active Only", "LEFT Only", "All"], state="readonly").grid(row=1, column=3, sticky="ew", pady=4)

        fld_lf = ttk.LabelFrame(wrap, text="Select Employee Master Fields to Include", style="Card.TLabelframe", padding=10)
        fld_lf.pack(fill="both", expand=True)

        sel_bar = ttk.Frame(fld_lf, style="Card.TFrame")
        sel_bar.pack(fill="x", pady=(0, 6))
        field_vars: dict[str, tk.BooleanVar] = {}

        def _set_fields(mode: str) -> None:
            for fk, _lbl, def_on in CUSTOM_EMP_REPORT_FIELDS:
                if mode == "all":
                    field_vars[fk].set(True)
                elif mode == "none":
                    field_vars[fk].set(fk in ("raw_emp_id", "name"))
                else:
                    field_vars[fk].set(def_on)

        ttk.Button(sel_bar, text="Select All", style="Secondary.TButton", command=lambda: _set_fields("all")).pack(side="left", padx=(0, 6))
        ttk.Button(sel_bar, text="Default Fields", style="Secondary.TButton", command=lambda: _set_fields("default")).pack(side="left", padx=(0, 6))
        ttk.Button(sel_bar, text="Minimal (ID + Name)", style="Secondary.TButton", command=lambda: _set_fields("none")).pack(side="left")

        grid_f = ttk.Frame(fld_lf, style="Card.TFrame")
        grid_f.pack(fill="both", expand=True)
        for idx, (fk, lbl, def_on) in enumerate(CUSTOM_EMP_REPORT_FIELDS):
            bv = tk.BooleanVar(value=def_on)
            field_vars[fk] = bv
            r_i, c_i = divmod(idx, 3)
            ttk.Checkbutton(grid_f, text=lbl, variable=bv, style="Card.TCheckbutton").grid(row=r_i, column=c_i, sticky="w", padx=6, pady=2)

        def _export() -> None:
            chosen = [fk for fk, _lbl, _d in CUSTOM_EMP_REPORT_FIELDS if field_vars[fk].get()]
            if not chosen:
                messagebox.showwarning("No Fields", "Select at least one field to export.", parent=dlg)
                return
            out_p = filedialog.asksaveasfilename(
                parent=dlg, title="Save Custom Employee Master Report (.xlsx)",
                defaultextension=".xlsx",
                initialfile=f"Employee_Master_Report_{dt_mod.date.today().strftime('%d-%b-%Y')}.xlsx",
                filetypes=[("Excel files", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                res = export_custom_employee_master_report(
                    out_path=out_p, policy=self.policy, selected_fields=chosen,
                    company=v_comp.get(), region=v_reg.get(), reporting_manager=v_mgr.get(),
                    status_filter=v_st.get(), allow_unmasked_pii=is_admin,
                )
                self._audit("EXPORTED", "Employee Master Report", Path(out_p).name, f"rows={res['rows']}, fields={res['fields']}")
                messagebox.showinfo("Exported", f"Exported {res['rows']} employee(s) with {res['fields']} column(s) to:\n{out_p}", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Export Error", self._friendly_error(exc), parent=dlg)

        bf = ttk.Frame(wrap, style="Card.TFrame")
        bf.pack(fill="x", pady=(10, 0))
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Download Report (.xlsx)", style="Primary.TButton", command=_export).pack(side="right")

    def _open_transfer_employee_dialog(self, preset_nids: list[str] | None = None) -> None:
        """Transfer selected/checked employee(s) (Department, Base Location, Region, Reporting Manager, Company) with history."""
        nids = list(preset_nids or [])
        if not nids:
            nids = sorted(self.mst_checked_ids)
        if not nids and hasattr(self, "mst_tree"):
            sel = self.mst_tree.selection()
            if sel:
                vals = self.mst_tree.item(sel[0], "values")
                if vals and len(vals) > 1:
                    nids = [norm_id(str(vals[1]))]
        if not nids:
            messagebox.showwarning("Select Employee", "Select or check one or more employees in 5. Employee Master first.")
            return

        mst_map = merged_master(self.policy)
        hr_map = {str(r["emp_id"]): r for r in list_hr_master_details(include_left=True)}
        uname = str((self.current_user or {}).get("username", "") or "")

        dlg = tk.Toplevel(self)
        dlg.title(f"Transfer Employee — {len(nids)} Selected")
        self._setup_modal_dialog(dlg, width=760, height=560, allow_minmax=True)

        outer = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        outer.pack(fill="both", expand=True)
        nb = ttk.Notebook(outer)
        nb.pack(fill="both", expand=True)

        t1 = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(t1, text="1. Transfer Details")
        t1.columnconfigure(1, weight=1)

        if len(nids) == 1:
            nid0 = nids[0]
            rec0 = mst_map.get(nid0)
            hr0 = hr_map.get(nid0, {})
            cur_nm = (rec0[0] or rec0[2]) if rec0 else str(hr0.get("emp_name_aadhar") or nid0)
            cur_comp = (rec0[5] if rec0 else str(hr0.get("company") or ""))
            cur_dept = (rec0[1] if rec0 else str(hr0.get("department") or ""))
            cur_base = (rec0[7] if rec0 else "")
            cur_reg = (rec0[6] if rec0 else str(hr0.get("region") or ""))
            cur_mgr = str(hr0.get("reporting_manager") or "")
            cur_desig = str(hr0.get("designation") or "")
            cur_loc_hr = str(hr0.get("location") or "")
            hdr_txt = f"Transferring: {nid0} — {cur_nm}\nCurrent: Company={cur_comp} | Dept={cur_dept} | Base Loc={cur_base} | Region={cur_reg} | Manager={cur_mgr}"
        else:
            cur_comp, cur_dept, cur_base, cur_reg, cur_mgr, cur_desig, cur_loc_hr = "", "", "", "", "", "", ""
            hdr_txt = f"Bulk Transfer for {len(nids)} checked employee(s). Leave any field blank / '(Keep Existing)' to keep current value."

        ttk.Label(t1, text=hdr_txt, style="Card.TLabel", font=("Segoe UI", 9, "bold"), justify="left").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        v_eff = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        v_comp = tk.StringVar(value=cur_comp if len(nids) == 1 and cur_comp else "(Keep Existing)")
        v_dept = tk.StringVar(value=cur_dept)
        v_base = tk.StringVar(value=cur_base)
        v_reg = tk.StringVar(value=cur_reg)
        v_mgr = tk.StringVar(value=cur_mgr)
        v_desig = tk.StringVar(value=cur_desig)
        v_loc_hr = tk.StringVar(value=cur_loc_hr)
        v_rem = tk.StringVar()

        ttk.Label(t1, text="Effective Date (DD-MMM-YYYY):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        self._make_date_entry(t1, v_eff).grid(row=1, column=1, sticky="ew", padx=8, pady=4)
        ttk.Label(t1, text="New Company:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Combobox(t1, textvariable=v_comp, values=["(Keep Existing)"] + get_company_codes(include_none=False), state="readonly").grid(row=2, column=1, sticky="ew", padx=8, pady=4)
        for ri, (lbl, var) in enumerate((
            ("New Department:", v_dept),
            ("New Base Location:", v_base),
            ("New Region:", v_reg),
            ("New Reporting Manager:", v_mgr),
            ("New Designation:", v_desig),
            ("New Location (HR):", v_loc_hr),
            ("Transfer Remarks:", v_rem),
        ), start=3):
            ttk.Label(t1, text=lbl, style="Card.TLabel").grid(row=ri, column=0, sticky="w", pady=4)
            if lbl == "New Department:":
                self._make_lookup_combo(t1, var, "department", allow_add=True).grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            elif lbl == "New Base Location:":
                self._make_lookup_combo(t1, var, "base_location").grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            elif lbl == "New Region:":
                self._make_lookup_combo(t1, var, "region").grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            elif lbl == "New Reporting Manager:":
                self._make_lookup_combo(t1, var, "reporting_manager").grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            elif lbl == "New Designation:":
                self._make_lookup_combo(t1, var, "designation", allow_add=True).grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            elif lbl == "New Location (HR):":
                self._make_lookup_combo(t1, var, "location").grid(row=ri, column=1, sticky="ew", padx=8, pady=4)
            else:
                ttk.Entry(t1, textvariable=var).grid(row=ri, column=1, sticky="ew", padx=8, pady=4)

        # Tab 2: Transfer History
        t2 = ttk.Frame(nb, style="Card.TFrame", padding=10)
        nb.add(t2, text="2. Transfer History")
        tr_cols = ("eff", "emp_id", "name", "comp", "dept", "base", "reg", "mgr", "by", "rem")
        tr_tf = ttk.Frame(t2, style="Card.TFrame")
        tr_tf.pack(fill="both", expand=True)
        tr_tf.rowconfigure(0, weight=1)
        tr_tf.columnconfigure(0, weight=1)
        tr_tree = ttk.Treeview(tr_tf, columns=tr_cols, show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("eff", "Effective Date", 95), ("emp_id", "Emp ID", 68), ("name", "Employee Name", 150),
            ("comp", "Company (From -> To)", 130), ("dept", "Department (From -> To)", 160),
            ("base", "Base Loc (From -> To)", 150), ("reg", "Region (From -> To)", 120),
            ("mgr", "Manager (From -> To)", 150), ("by", "By", 75), ("rem", "Remarks", 140),
        ):
            tr_tree.heading(c, text=h)
            tr_tree.column(c, width=w, minwidth=w, anchor="w")
        sb_ty = ttk.Scrollbar(tr_tf, orient="vertical", command=tr_tree.yview)
        sb_tx = ttk.Scrollbar(tr_tf, orient="horizontal", command=tr_tree.xview)
        tr_tree.configure(yscrollcommand=sb_ty.set, xscrollcommand=sb_tx.set)
        tr_tree.grid(row=0, column=0, sticky="nsew")
        sb_ty.grid(row=0, column=1, sticky="ns")
        sb_tx.grid(row=1, column=0, sticky="ew")

        def _load_history() -> None:
            for iid in tr_tree.get_children():
                tr_tree.delete(iid)
            hist = list_employee_transfers(emp_id=nids[0] if len(nids) == 1 else "")
            for hrow in hist:
                tr_tree.insert("", "end", values=(
                    fmt_dmy(hrow.get("effective_date", "")),
                    hrow.get("raw_emp_id") or hrow.get("emp_id"),
                    hrow.get("emp_name", ""),
                    f"{hrow.get('from_company', '')} -> {hrow.get('to_company', '')}",
                    f"{hrow.get('from_dept', '')} -> {hrow.get('to_dept', '')}",
                    f"{hrow.get('from_base_loc', '')} -> {hrow.get('to_base_loc', '')}",
                    f"{hrow.get('from_region', '')} -> {hrow.get('to_region', '')}",
                    f"{hrow.get('from_manager', '')} -> {hrow.get('to_manager', '')}",
                    hrow.get("transferred_by", ""),
                    hrow.get("remarks", ""),
                ))
            self._autofit_tree_columns(tr_tree)

        _load_history()

        def _apply_transfer() -> None:
            eff_iso = parse_dmy_to_iso(v_eff.get().strip())
            n_comp = v_comp.get().strip()
            n_dept = v_dept.get().strip()
            n_base = v_base.get().strip()
            n_reg = v_reg.get().strip()
            n_mgr = v_mgr.get().strip()
            n_desig = v_desig.get().strip()
            n_loc_hr = v_loc_hr.get().strip()
            rem = v_rem.get().strip()

            t_logs: list[dict] = []
            hr_upds: list[dict] = []
            for nid in nids:
                rec = mst_map.get(nid)
                hr = dict(hr_map.get(nid, {}))
                old_nm = (rec[0] or rec[2]) if rec else str(hr.get("emp_name_aadhar") or nid)
                raw_id = (rec[3] or nid) if rec else str(hr.get("raw_emp_id") or nid)
                old_dept = (rec[1] if rec else str(hr.get("department") or ""))
                old_es = (rec[2] if rec else old_nm)
                old_tp = (rec[4] if rec else "ESSL")
                old_comp = (rec[5] if rec else str(hr.get("company") or "NONE"))
                old_reg = (rec[6] if rec else str(hr.get("region") or ""))
                old_base = (rec[7] if rec else "")
                old_co = (rec[8] if rec else "No")
                old_sch = (rec[9] if rec else str(hr.get("scheme_other_status") or ""))
                old_mgr = str(hr.get("reporting_manager") or "")
                old_desig = str(hr.get("designation") or "")
                old_loc_hr = str(hr.get("location") or "")

                to_comp = old_comp if n_comp in ("", "(Keep Existing)") else n_comp.upper()
                to_dept = n_dept or old_dept
                to_base = n_base or old_base
                to_reg = n_reg or old_reg
                to_mgr = n_mgr or old_mgr
                to_desig = n_desig or old_desig
                to_loc_hr = n_loc_hr or old_loc_hr

                self.policy.custom_master[nid] = (
                    old_nm, to_dept, old_es, raw_id, old_tp, to_comp, to_reg, to_base, old_co, old_sch,
                )
                hr["emp_id"] = nid
                hr["raw_emp_id"] = raw_id
                hr["emp_name_aadhar"] = str(hr.get("emp_name_aadhar") or old_nm)
                hr["company"] = to_comp
                hr["department"] = to_dept
                hr["region"] = to_reg
                hr["reporting_manager"] = to_mgr
                hr["designation"] = to_desig
                hr["location"] = to_loc_hr
                hr_upds.append(hr)
                t_logs.append({
                    "emp_id": nid, "raw_emp_id": raw_id, "emp_name": old_nm, "effective_date": eff_iso,
                    "from_company": old_comp, "to_company": to_comp,
                    "from_dept": old_dept, "to_dept": to_dept,
                    "from_base_loc": old_base, "to_base_loc": to_base,
                    "from_region": old_reg, "to_region": to_reg,
                    "from_manager": old_mgr, "to_manager": to_mgr,
                    "from_designation": old_desig, "to_designation": to_desig,
                    "from_location_hr": old_loc_hr, "to_location_hr": to_loc_hr,
                    "remarks": rem,
                })

            invalidate_master_cache()
            save_config(self.policy)
            sync_master_to_db(self.policy)
            upsert_hr_master_details(hr_upds, updated_by=uname)
            record_employee_transfer(t_logs, transferred_by=uname)
            self._audit("TRANSFER_EMP", "master_employees", f"{len(nids)} employee(s)", f"Eff={fmt_dmy(eff_iso)}, Dept={n_dept or '-'}, Base={n_base or '-'}, Region={n_reg or '-'}")
            self._refresh_master_tree()
            self._refresh_kpi_cards()
            _load_history()
            messagebox.showinfo("Transfer Saved", f"Transferred {len(nids)} employee(s) and recorded transfer history.", parent=dlg)

        bf = ttk.Frame(outer, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Apply Transfer & Save History", style="Primary.TButton", command=_apply_transfer).pack(side="right")

    # ── Tab 11: Employee Documents (Offer, Appointment, Confirmation, Experience & Relieving Letters) ──
    def _build_employee_documents_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="11. Employee Documents")

        wrap = ttk.Frame(tab, style="Card.TFrame", padding=14)
        wrap.pack(fill="both", expand=True)

        self.emp_doc_search_var = tk.StringVar()
        self.emp_doc_comp_var = tk.StringVar(value="ALL")
        self.emp_doc_type_var = tk.StringVar(value="ALL")

        top = ttk.Frame(wrap, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        ttk.Label(top, text="Search (ID / Name / File):", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=self.emp_doc_search_var, width=24).pack(side="left", padx=(6, 10))
        self.emp_doc_search_var.trace_add("write", lambda *_: self._refresh_emp_docs_tree())

        ttk.Label(top, text="Company:", style="Card.TLabel").pack(side="left")
        cb_dc = ttk.Combobox(top, textvariable=self.emp_doc_comp_var, values=get_company_codes(include_all=True, include_none=True), state="readonly", width=9)
        cb_dc.pack(side="left", padx=(4, 10))
        cb_dc.bind("<<ComboboxSelected>>", lambda _e: self._refresh_emp_docs_tree())
        self._register_company_cb(cb_dc, include_all=True, include_none=True)

        ttk.Label(top, text="Document Type:", style="Card.TLabel").pack(side="left")
        cb_dt = ttk.Combobox(top, textvariable=self.emp_doc_type_var, values=["ALL"] + HR_DOCUMENT_TYPES, state="readonly", width=26)
        cb_dt.pack(side="left", padx=(4, 10))
        cb_dt.bind("<<ComboboxSelected>>", lambda _e: self._refresh_emp_docs_tree())

        def _clear_doc_flt() -> None:
            self.emp_doc_search_var.set("")
            self.emp_doc_comp_var.set("ALL")
            self.emp_doc_type_var.set("ALL")
            self._refresh_emp_docs_tree()

        ttk.Button(top, text="Clear", style="Secondary.TButton", command=_clear_doc_flt).pack(side="left", padx=(0, 6))
        ttk.Button(top, text="+ Upload Document...", style="Primary.TButton", command=self._open_upload_emp_doc_dialog).pack(side="right")
        ttk.Button(top, text="Bulk Upload...", style="Secondary.TButton", command=self._open_bulk_upload_emp_docs_dialog).pack(side="right", padx=(0, 6))

        tf = ttk.Frame(wrap, style="Card.TFrame")
        tf.pack(fill="both", expand=True, pady=4)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)

        cols = ("id", "emp_id", "emp_name", "company", "dept", "doc_type", "doc_date", "file_name", "size", "by", "at", "remarks")
        self.emp_docs_tree = ttk.Treeview(tf, columns=cols, show="headings", selectmode="browse", style="Modern.Treeview")
        for c, h, w in (
            ("id", "ID", 46), ("emp_id", "Emp ID", 72), ("emp_name", "Employee Name", 170),
            ("company", "Company", 72), ("dept", "Department", 110), ("doc_type", "Document Type", 185),
            ("doc_date", "Doc Date", 92), ("file_name", "File Name", 190), ("size", "Size", 70),
            ("by", "Uploaded By", 90), ("at", "Uploaded At", 130), ("remarks", "Remarks", 160),
        ):
            self.emp_docs_tree.heading(c, text=h)
            self.emp_docs_tree.column(c, width=w, minwidth=w, anchor="center" if c in ("id", "emp_id", "company", "doc_date", "size") else "w")
        sb_y = ttk.Scrollbar(tf, orient="vertical", command=self.emp_docs_tree.yview)
        sb_x = ttk.Scrollbar(tf, orient="horizontal", command=self.emp_docs_tree.xview)
        self.emp_docs_tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.emp_docs_tree.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        self.emp_docs_tree.bind("<Double-1>", lambda _e: self._view_selected_emp_doc())

        bot = ttk.Frame(wrap, style="Card.TFrame")
        bot.pack(fill="x", pady=(8, 0))
        ttk.Button(bot, text="View / Preview Selected", style="Primary.TButton", command=self._view_selected_emp_doc).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Download Selected...", style="Secondary.TButton", command=self._download_selected_emp_doc).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Download All for Employee (.zip)...", style="Secondary.TButton", command=self._download_selected_emp_zip).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Download All Filtered (.zip)...", style="Secondary.TButton", command=self._download_filtered_emp_docs_zip).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Delete Selected", style="Danger.TButton", command=self._delete_selected_emp_doc).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Refresh", style="Secondary.TButton", command=self._refresh_emp_docs_tree).pack(side="right")

        self._refresh_emp_docs_tree()

    def _refresh_emp_docs_tree(self) -> None:
        if not hasattr(self, "emp_docs_tree"):
            return
        for iid in self.emp_docs_tree.get_children():
            self.emp_docs_tree.delete(iid)
        rows = list_hr_employee_documents(
            search=self.emp_doc_search_var.get().strip(),
            doc_type=self.emp_doc_type_var.get().strip(),
            company=self.emp_doc_comp_var.get().strip(),
        )
        for r in rows:
            kb = max(1, int(r.get("file_size") or 0) // 1024)
            self.emp_docs_tree.insert("", "end", iid=f"ed_{r['id']}", values=(
                r["id"], r["emp_id"], r.get("emp_name", ""), r.get("company", ""), r.get("department", ""),
                r.get("doc_type", ""), fmt_dmy(r.get("doc_date", "")), r.get("file_name", ""),
                f"{kb} KB", r.get("uploaded_by", ""), str(r.get("uploaded_at", ""))[:16], r.get("remarks", ""),
            ))
        self._autofit_tree_columns(self.emp_docs_tree)

    def _open_upload_emp_doc_dialog(self, preset_emp_id: str = "", on_saved=None, parent=None) -> None:
        dlg = tk.Toplevel(parent or self)
        dlg.title("Upload Employee Document")
        self._setup_modal_dialog(dlg, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        uname = str((self.current_user or {}).get("username", "") or "")
        mst = merged_master(self.policy)
        hr_rows = list_hr_master_details(include_left=True)
        emp_map_disp: dict[str, str] = {nid: f"{rec[3]} - {rec[0] or rec[2]}" for nid, rec in mst.items()}
        for hr in hr_rows:
            nid_h = str(hr.get("emp_id") or "")
            if nid_h and nid_h not in emp_map_disp:
                emp_map_disp[nid_h] = f"{hr.get('raw_emp_id') or nid_h} - {hr.get('emp_name_aadhar') or nid_h}"
        emp_choices = sorted(emp_map_disp.values())

        v_emp = tk.StringVar(value=preset_emp_id)
        v_type = tk.StringVar(value=HR_DOCUMENT_TYPES[0])
        v_date = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        v_file = tk.StringVar()
        v_rem = tk.StringVar()

        ttk.Label(frm, text="Employee (Partial Name / ID) *:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        cb_emp = ttk.Combobox(frm, textvariable=v_emp, values=emp_choices)
        cb_emp.grid(row=0, column=1, sticky="ew", padx=8, pady=4)
        if preset_emp_id:
            cb_emp.configure(state="readonly")
        else:
            def _filter_emp_cb(event=None) -> None:
                if event is not None and event.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right"):
                    return
                q_words = v_emp.get().strip().lower().split()
                if not q_words:
                    cb_emp["values"] = emp_choices
                else:
                    cb_emp["values"] = [c for c in emp_choices if all(w in c.lower() for w in q_words)]
            cb_emp.bind("<KeyRelease>", _filter_emp_cb)
            cb_emp.bind("<FocusIn>", lambda _e: _filter_emp_cb())

        ttk.Label(frm, text="Document Type *:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_type, values=HR_DOCUMENT_TYPES, state="readonly").grid(row=1, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="Document Date (DD-MMM-YYYY):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        self._make_date_entry(frm, v_date).grid(row=2, column=1, sticky="ew", padx=8, pady=4)

        ttk.Label(frm, text="File *:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        frow = ttk.Frame(frm, style="Card.TFrame")
        frow.grid(row=3, column=1, sticky="ew", padx=8, pady=4)
        ttk.Entry(frow, textvariable=v_file).pack(side="left", fill="x", expand=True)
        ttk.Button(
            frow, text="Browse...", style="Secondary.TButton",
            command=lambda: v_file.set(filedialog.askopenfilename(
                parent=dlg, title="Select Employee Document",
                filetypes=[("Documents & Images", "*.pdf;*.docx;*.doc;*.xlsx;*.xls;*.png;*.jpg;*.jpeg"), ("All files", "*.*")],
            ) or v_file.get()),
        ).pack(side="left", padx=(6, 0))

        ttk.Label(frm, text="Remarks:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rem).grid(row=4, column=1, sticky="ew", padx=8, pady=4)

        def _save() -> None:
            entered = v_emp.get().strip()
            if " - " in entered:
                raw_emp = entered.split(" - ", 1)[0].strip()
            else:
                q_words = entered.lower().split()
                matches = [c for c in emp_choices if q_words and all(w in c.lower() for w in q_words)]
                if len(matches) == 1:
                    raw_emp = matches[0].split(" - ", 1)[0].strip()
                elif len(matches) > 1 and not norm_id(entered):
                    messagebox.showwarning("Select Employee", f"Found {len(matches)} matching employees. Please pick one from the dropdown list.", parent=dlg)
                    return
                else:
                    raw_emp = entered
            eid = norm_id(raw_emp) or raw_emp
            fp = v_file.get().strip()
            if not eid or not fp:
                messagebox.showwarning("Required", "Employee ID and File are required.", parent=dlg)
                return
            try:
                res = save_hr_employee_document(
                    emp_id=eid, doc_type=v_type.get(), file_path=fp,
                    doc_date=parse_dmy_to_iso(v_date.get().strip()),
                    remarks=v_rem.get().strip(), uploaded_by=uname,
                )
                self._audit("UPLOAD_EMP_DOC", "hr_employee_documents", res["file_name"], f"emp={eid}, type={v_type.get()}")
                dlg.destroy()
                self._refresh_emp_docs_tree()
                if callable(on_saved):
                    on_saved()
                messagebox.showinfo("Saved", f"Stored '{res['file_name']}' for Emp {eid}.", parent=parent or self)
            except Exception as exc:
                messagebox.showerror("Upload Error", self._friendly_error(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Save Document to DB", style="Primary.TButton", command=_save).pack(side="right")
        dlg.update_idletasks()
        dw = max(580, dlg.winfo_reqwidth() + 24)
        dh = max(320, dlg.winfo_reqheight() + 20)
        dlg.minsize(dw, dh)
        dlg.geometry(f"{dw}x{dh}")

    def _open_bulk_upload_emp_docs_dialog(self, preset_emp_id: str = "", on_saved=None, parent=None) -> None:
        """Bulk upload multiple employee documents (by selecting files or a folder) with auto-matching by Emp ID / Name and Doc Type."""
        dlg = tk.Toplevel(parent or self)
        dlg.title("Bulk Upload Employee Documents")
        self._setup_modal_dialog(dlg, width=1080, height=580, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        uname = str((self.current_user or {}).get("username", "") or "")
        mst = merged_master(self.policy)
        hr_rows = list_hr_master_details(include_left=True)
        emp_map_disp: dict[str, str] = {nid: f"{rec[3]} - {rec[0] or rec[2]}" for nid, rec in mst.items()}
        for hr in hr_rows:
            nid_h = str(hr.get("emp_id") or "")
            if nid_h and nid_h not in emp_map_disp:
                emp_map_disp[nid_h] = f"{hr.get('raw_emp_id') or nid_h} - {hr.get('emp_name_aadhar') or nid_h}"
        emp_choices = sorted(emp_map_disp.values())

        v_def_emp = tk.StringVar(value=preset_emp_id)
        v_def_type = tk.StringVar(value=HR_DOCUMENT_TYPES[0])
        v_def_date = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        v_rem = tk.StringVar(value="Bulk uploaded")

        r1 = ttk.Frame(frm, style="Card.TFrame")
        r1.pack(fill="x", pady=(0, 6))
        ttk.Label(r1, text="Default Doc Type:", style="Card.TLabel").pack(side="left")
        ttk.Combobox(r1, textvariable=v_def_type, values=HR_DOCUMENT_TYPES, state="readonly", width=22).pack(side="left", padx=(4, 10))
        ttk.Label(r1, text="Doc Date:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(r1, v_def_date, width=13).pack(side="left", padx=(4, 10))
        ttk.Label(r1, text="Assign Employee (Partial Name / ID):", style="Card.TLabel").pack(side="left")
        cb_force_emp = ttk.Combobox(r1, textvariable=v_def_emp, values=[""] + emp_choices, width=26)
        cb_force_emp.pack(side="left", padx=(4, 6))

        def _filter_force_emp(event=None) -> None:
            if event is not None and event.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right"):
                return
            q_words = v_def_emp.get().strip().lower().split()
            if not q_words:
                cb_force_emp["values"] = [""] + emp_choices
            else:
                cb_force_emp["values"] = [c for c in emp_choices if all(w in c.lower() for w in q_words)]

        cb_force_emp.bind("<KeyRelease>", _filter_force_emp)
        cb_force_emp.bind("<FocusIn>", lambda _e: _filter_force_emp())

        def _resolve_emp_choice(raw_txt: str) -> tuple[str, str]:
            ent_e = str(raw_txt or "").strip()
            if not ent_e:
                return "", ""
            if " - " in ent_e:
                raw_e = ent_e.split(" - ", 1)[0].strip()
                nid_e = norm_id(raw_e) or raw_e
                return nid_e, emp_map_disp.get(nid_e, ent_e)
            q_w = ent_e.lower().split()
            matches = [c for c in emp_choices if all(w in c.lower() for w in q_w)]
            if len(matches) == 1:
                raw_e = matches[0].split(" - ", 1)[0].strip()
                nid_e = norm_id(raw_e) or raw_e
                return nid_e, emp_map_disp.get(nid_e, matches[0])
            nid_e = norm_id(ent_e) or ent_e
            if nid_e in emp_map_disp:
                return nid_e, emp_map_disp[nid_e]
            if len(matches) > 1:
                messagebox.showwarning("Select Employee", f"Found {len(matches)} matching employees. Please pick one from the dropdown list.", parent=dlg)
                return "", ""
            return nid_e, ent_e

        def _assign_bulk_emp(only_checked: bool = False) -> None:
            nid_e, disp_e = _resolve_emp_choice(v_def_emp.get())
            if not nid_e:
                if not v_def_emp.get().strip():
                    messagebox.showwarning("Select Employee", "Type a partial Name or Emp ID and pick an employee first.", parent=dlg)
                return
            v_def_emp.set(disp_e)
            cnt_u = 0
            for it in items:
                if only_checked and not it["checked"]:
                    continue
                it["emp_id"] = nid_e
                it["emp_disp"] = disp_e
                it["checked"] = True
                cnt_u += 1
            _refresh_list()
            if cnt_u:
                sum_lbl.configure(text=f"Assigned {cnt_u} document(s) to {disp_e}.")

        ttk.Button(r1, text="Assign to All", style="Secondary.TButton", command=lambda: _assign_bulk_emp(False)).pack(side="left", padx=(0, 4))
        ttk.Button(r1, text="Assign Checked", style="Secondary.TButton", command=lambda: _assign_bulk_emp(True)).pack(side="left")

        r2 = ttk.Frame(frm, style="Card.TFrame")
        r2.pack(fill="x", pady=(0, 8))
        ttk.Label(r2, text="Remarks:", style="Card.TLabel").pack(side="left")
        ttk.Entry(r2, textvariable=v_rem, width=28).pack(side="left", padx=(6, 12))
        ttk.Button(r2, text="Select Multiple Files...", style="Primary.TButton", command=lambda: _pick_files()).pack(side="left", padx=(0, 6))
        ttk.Button(r2, text="Select Folder...", style="Secondary.TButton", command=lambda: _pick_folder()).pack(side="left", padx=(0, 6))
        ttk.Button(r2, text="Check All", style="Secondary.TButton", command=lambda: ([it.__setitem__("checked", True) for it in items], _refresh_list())).pack(side="left", padx=(0, 4))
        ttk.Button(r2, text="Uncheck All", style="Secondary.TButton", command=lambda: ([it.__setitem__("checked", False) for it in items], _refresh_list())).pack(side="left", padx=(0, 6))
        ttk.Button(r2, text="Clear List", style="Secondary.TButton", command=lambda: _clear_rows()).pack(side="left")

        sum_lbl = ttk.Label(
            frm,
            text="Select files or a folder. Filenames with Emp ID (e.g. '1387_Offer.pdf') or Name auto-match; double-click any row to edit.",
            style="Card.TLabel", font=("Segoe UI", 8, "bold"),
        )
        sum_lbl.pack(anchor="w", pady=(0, 6))

        tf = ttk.Frame(frm, style="Card.TFrame")
        tf.pack(fill="both", expand=True)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)
        cols = ("chk", "file", "emp", "dtype", "size", "status")
        tr = ttk.Treeview(tf, columns=cols, show="headings", style="Modern.Treeview")
        for cid, clbl, cw, canc in (
            ("chk", CHECK_ON, 36, "center"),
            ("file", "File Name", 240, "w"),
            ("emp", "Matched Employee (ID - Name)", 250, "w"),
            ("dtype", "Document Type", 185, "w"),
            ("size", "Size", 70, "center"),
            ("status", "Match Status", 120, "center"),
        ):
            tr.heading(cid, text=clbl)
            tr.column(cid, width=cw, anchor=canc)
        sb_y = ttk.Scrollbar(tf, orient="vertical", command=tr.yview)
        tr.configure(yscrollcommand=sb_y.set)
        tr.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")

        items: list[dict[str, object]] = []

        def _guess_doc_type(fname: str) -> str:
            low = fname.lower()
            kw_map = (
                ("offer", "Offer Letter"),
                ("appoint", "Appointment Letter"),
                ("confirm", "Confirmation Letter"),
                ("exper", "Experience Letter"),
                ("reliev", "Relieving Letter"),
                ("aadhar", "Aadhar Card"),
                ("adhaar", "Aadhar Card"),
                ("pan", "PAN Card"),
                ("marri", "Marriage Certificate"),
                ("photo", "Photograph"),
                ("review", "Review Form"),
            )
            for kw, dt_lbl in kw_map:
                if kw in low and dt_lbl in HR_DOCUMENT_TYPES:
                    return dt_lbl
            return v_def_type.get()

        def _guess_emp(fname: str) -> tuple[str, str]:
            forced = v_def_emp.get().strip()
            if forced:
                raw_e = forced.split(" - ", 1)[0].strip()
                nid_e = norm_id(raw_e) or raw_e
                if nid_e in emp_map_disp:
                    return nid_e, emp_map_disp[nid_e]
                return nid_e, forced
            stem = Path(fname).stem
            tokens = re.findall(r"[A-Za-z0-9]+", stem)
            for tok in tokens:
                if any(ch.isdigit() for ch in tok):
                    nt = norm_id(tok)
                    if nt in emp_map_disp:
                        return nt, emp_map_disp[nt]
            low_stem = " ".join(t.lower() for t in tokens if len(t) >= 3)
            for nid_k, disp_v in emp_map_disp.items():
                nm_part = disp_v.split(" - ", 1)[-1].strip().lower()
                words = [w for w in nm_part.split() if len(w) >= 3]
                if len(words) >= 2 and all(w in low_stem for w in words[:2]):
                    return nid_k, disp_v
            return "", ""

        def _refresh_list() -> None:
            for iid in tr.get_children():
                tr.delete(iid)
            matched = 0
            checked = 0
            for idx_i, it in enumerate(items):
                ok_m = bool(it["emp_id"])
                if ok_m:
                    matched += 1
                if it["checked"] and ok_m:
                    checked += 1
                tr.insert("", "end", iid=str(idx_i), values=(
                    CHECK_ON if it["checked"] else CHECK_OFF,
                    it["file_name"],
                    it["emp_disp"] or "(Unmatched — double-click)",
                    it["doc_type"],
                    f"{max(1, int(it['size']) // 1024)} KB",
                    "Matched" if ok_m else "Needs Employee",
                ))
            self._apply_tree_grid_stripes(tr)
            sum_lbl.configure(text=f"Files queued: {len(items)}  |  Matched: {matched}  |  Ready to upload (checked): {checked}")

        def _add_paths(paths: list[str]) -> None:
            seen = {str(it["path"]) for it in items}
            for p_str in paths:
                p_obj = Path(p_str)
                if not p_obj.is_file() or str(p_obj) in seen:
                    continue
                if p_obj.suffix.lower() not in (".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".doc", ".docx", ".xls", ".xlsx"):
                    continue
                eid_g, disp_g = _guess_emp(p_obj.name)
                items.append({
                    "checked": bool(eid_g),
                    "path": str(p_obj),
                    "file_name": p_obj.name,
                    "size": p_obj.stat().st_size,
                    "emp_id": eid_g,
                    "emp_disp": disp_g,
                    "doc_type": _guess_doc_type(p_obj.name),
                })
            _refresh_list()

        def _pick_files() -> None:
            fps = filedialog.askopenfilenames(
                parent=dlg,
                title="Select Multiple Employee Documents",
                filetypes=[("Documents & Images", "*.pdf *.png *.jpg *.jpeg *.webp *.doc *.docx *.xlsx"), ("All files", "*.*")],
            )
            if fps:
                _add_paths(list(fps))

        def _pick_folder() -> None:
            fld = filedialog.askdirectory(parent=dlg, title="Select Folder Containing Employee Documents")
            if not fld:
                return
            fps = [str(p) for p in sorted(Path(fld).iterdir()) if p.is_file()]
            if not fps:
                messagebox.showinfo("Empty Folder", "No supported document files found in that folder.", parent=dlg)
                return
            _add_paths(fps)

        def _clear_rows() -> None:
            items.clear()
            _refresh_list()

        def _on_click(ev) -> None:
            col = tr.identify_column(ev.x)
            row = tr.identify_row(ev.y)
            if row and col == "#1":
                idx_i = int(row)
                items[idx_i]["checked"] = not bool(items[idx_i]["checked"])
                _refresh_list()

        def _edit_row(_e=None) -> None:
            sel = tr.selection()
            if not sel:
                return
            idx_i = int(sel[0])
            it = items[idx_i]
            sub = tk.Toplevel(dlg)
            sub.title(f"Assign Employee & Doc Type — {it['file_name']}")
            self._setup_modal_dialog(sub, width=460, height=195)
            sf = ttk.Frame(sub, style="Card.TFrame", padding=12)
            sf.pack(fill="both", expand=True)
            sf.columnconfigure(1, weight=1)
            ve = tk.StringVar(value=str(it["emp_disp"] or ""))
            vt = tk.StringVar(value=str(it["doc_type"]))
            ttk.Label(sf, text="Employee (Partial Name / ID):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=6)
            cbe = ttk.Combobox(sf, textvariable=ve, values=emp_choices)
            cbe.grid(row=0, column=1, sticky="ew", padx=6, pady=6)

            def _filter_row_emp(event=None) -> None:
                if event is not None and event.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right"):
                    return
                q_w = ve.get().strip().lower().split()
                cbe["values"] = emp_choices if not q_w else [c for c in emp_choices if all(w in c.lower() for w in q_w)]
            cbe.bind("<KeyRelease>", _filter_row_emp)
            cbe.bind("<FocusIn>", lambda _e: _filter_row_emp())

            ttk.Label(sf, text="Document Type:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=6)
            ttk.Combobox(sf, textvariable=vt, values=HR_DOCUMENT_TYPES, state="readonly").grid(row=1, column=1, sticky="ew", padx=6, pady=6)

            def _apply_ed() -> None:
                nid_e, disp_e = _resolve_emp_choice(ve.get())
                if nid_e:
                    it["emp_id"] = nid_e
                    it["emp_disp"] = disp_e
                    it["checked"] = True
                it["doc_type"] = vt.get()
                sub.destroy()
                _refresh_list()

            bf_s = ttk.Frame(sf, style="Card.TFrame")
            bf_s.grid(row=2, column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(bf_s, text="Cancel", style="Secondary.TButton", command=sub.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(bf_s, text="Apply", style="Primary.TButton", command=_apply_ed).pack(side="right")

        tr.bind("<Button-1>", _on_click)
        tr.bind("<Double-1>", _edit_row)

        def _upload_all() -> None:
            targets = [it for it in items if it["checked"] and it["emp_id"]]
            if not targets:
                messagebox.showwarning("Nothing Ready", "No checked & matched documents to upload.", parent=dlg)
                return
            dt_iso = parse_dmy_to_iso(v_def_date.get().strip())
            rmk_s = v_rem.get().strip()
            saved_cnt = 0
            errs: list[str] = []
            for it in targets:
                try:
                    save_hr_employee_document(
                        emp_id=str(it["emp_id"]),
                        doc_type=str(it["doc_type"]),
                        file_path=str(it["path"]),
                        doc_date=dt_iso,
                        remarks=rmk_s,
                        uploaded_by=uname,
                    )
                    saved_cnt += 1
                except Exception as exc:
                    errs.append(f"{it['file_name']}: {exc}")
            self._audit("BULK_UPLOAD_EMP_DOCS", "hr_employee_documents", f"{saved_cnt} file(s)", f"errors={len(errs)}")
            self._refresh_emp_docs_tree()
            if callable(on_saved):
                on_saved()
            msg = f"Successfully uploaded {saved_cnt} document(s) to database."
            if errs:
                msg += f"\n\nFailed ({len(errs)}):\n" + "\n".join(errs[:10])
            messagebox.showinfo("Bulk Upload Complete", msg, parent=dlg)
            if saved_cnt and not errs:
                dlg.destroy()

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Upload All Checked...", style="Primary.TButton", command=_upload_all).pack(side="left", padx=(0, 8))
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")

    def _view_emp_doc_by_id(self, doc_id: int, parent=None) -> None:
        """Preview an image document in-app (with Download button) or open PDF/DOCX in default viewer."""
        row = get_hr_employee_document_blob(doc_id)
        if not row:
            messagebox.showerror("Not Found", "Document not found in database.", parent=parent or self)
            return
        fname_raw = str(row["file_name"] or f"doc_{doc_id}")
        fname = re.sub(r"[^A-Za-z0-9._ -]", "_", Path(fname_raw).name).strip(" .") or f"doc_{doc_id}"
        tmp_dir = Path(tempfile.gettempdir()) / "AttendanceGen_Docs"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        tmp_p = tmp_dir / f"preview_{doc_id}_{fname}"
        tmp_p.write_bytes(bytes(row["file_blob"]))
        ext = tmp_p.suffix.lower()
        if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"):
            try:
                from PIL import Image, ImageTk
                pv = tk.Toplevel(parent or self)
                pv.title(f"Preview — {fname}")
                self._setup_modal_dialog(pv, width=820, height=620, allow_minmax=True)
                img = Image.open(tmp_p)
                img.thumbnail((780, 520))
                tk_img = ImageTk.PhotoImage(img)
                lbl = ttk.Label(pv, image=tk_img)
                lbl.image = tk_img  # keep reference
                lbl.pack(fill="both", expand=True, padx=10, pady=10)
                bf = ttk.Frame(pv, style="Card.TFrame")
                bf.pack(fill="x", padx=10, pady=(0, 10))
                ttk.Button(bf, text="Download / Save As...", style="Primary.TButton", command=lambda: self._download_emp_doc_by_id(doc_id, parent=pv)).pack(side="left", padx=(0, 6))
                ttk.Button(bf, text="Open in External App", style="Secondary.TButton", command=lambda: os.startfile(str(tmp_p))).pack(side="left")
                ttk.Button(bf, text="Close", style="Secondary.TButton", command=pv.destroy).pack(side="right")
                return
            except Exception:
                pass
        os.startfile(str(tmp_p))

    def _view_selected_emp_doc(self) -> None:
        sel = self.emp_docs_tree.selection()
        if not sel:
            messagebox.showwarning("Select Document", "Select a document row first.")
            return
        self._view_emp_doc_by_id(int(sel[0].split("_")[1]))

    def _download_filtered_emp_docs_zip(self) -> None:
        import zipfile
        items = self.emp_docs_tree.get_children()
        if not items:
            messagebox.showinfo("No Documents", "No documents match the current filter.")
            return
        out_p = filedialog.asksaveasfilename(
            title=f"Download {len(items)} Filtered Document(s) (.zip)",
            defaultextension=".zip",
            initialfile="Filtered_Employee_Documents.zip",
            filetypes=[("ZIP archive", "*.zip")],
        )
        if not out_p:
            return
        added = 0
        with zipfile.ZipFile(out_p, "w", zipfile.ZIP_DEFLATED) as zf:
            for iid in items:
                vals = self.emp_docs_tree.item(iid, "values")
                did = int(vals[0])
                blob_row = get_hr_employee_document_blob(did)
                if not blob_row:
                    continue
                eid = re.sub(r"[^A-Za-z0-9_-]", "_", str(vals[1]))
                enm = re.sub(r"[^A-Za-z0-9_-]", "_", str(vals[2]))[:24]
                dtp = re.sub(r"[^A-Za-z0-9_-]", "_", str(vals[5]))[:24]
                fn = f"{eid}_{enm}/{did}_{dtp}_{blob_row['file_name']}"
                zf.writestr(fn, bytes(blob_row["file_blob"]))
                added += 1
        if messagebox.askyesno("ZIP Saved", f"Bundled {added} document(s) into:\n{out_p}\n\nOpen folder?"):
            self._open_path(out_p, folder_only=True)

    def _download_emp_doc_by_id(self, doc_id: int, parent=None) -> None:
        row = get_hr_employee_document_blob(doc_id)
        if not row:
            messagebox.showerror("Not Found", "Document not found in database.", parent=parent or self)
            return
        out_p = filedialog.asksaveasfilename(
            parent=parent or self, title="Download Employee Document",
            initialfile=str(row["file_name"]),
        )
        if not out_p:
            return
        Path(out_p).write_bytes(bytes(row["file_blob"]))
        if messagebox.askyesno("Downloaded", f"Saved to:\n{out_p}\n\nOpen file now?", parent=parent or self):
            os.startfile(out_p)

    def _download_emp_docs_zip(self, emp_id: str, parent=None) -> None:
        import zipfile
        docs = list_hr_employee_documents(emp_id=emp_id)
        if not docs:
            messagebox.showinfo("No Documents", f"No documents stored for Emp {emp_id}.", parent=parent or self)
            return
        out_p = filedialog.asksaveasfilename(
            parent=parent or self, title=f"Download All Documents for {emp_id} (.zip)",
            defaultextension=".zip",
            initialfile=f"Emp_{emp_id}_Documents.zip",
            filetypes=[("ZIP archive", "*.zip")],
        )
        if not out_p:
            return
        with zipfile.ZipFile(out_p, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for d in docs:
                full = get_hr_employee_document_blob(int(d["id"]))
                if full:
                    arc_name = f"{full['doc_type'].replace('/', '_')}_{full['id']}_{full['file_name']}"
                    zf.writestr(arc_name, bytes(full["file_blob"]))
        messagebox.showinfo("Downloaded", f"Saved {len(docs)} document(s) to:\n{out_p}", parent=parent or self)

    def _delete_emp_doc_by_id(self, doc_id: int, parent=None) -> None:
        if not messagebox.askyesno("Confirm Delete", "Delete this stored employee document?", parent=parent or self):
            return
        delete_hr_employee_document(doc_id)
        self._audit("DELETE_EMP_DOC", "hr_employee_documents", f"id={doc_id}", "Deleted employee document")
        self._refresh_emp_docs_tree()

    def _download_selected_emp_doc(self) -> None:
        sel = self.emp_docs_tree.selection()
        if not sel:
            messagebox.showwarning("Select Document", "Select a document row first.")
            return
        self._download_emp_doc_by_id(int(sel[0].split("_")[1]))

    def _download_selected_emp_zip(self) -> None:
        sel = self.emp_docs_tree.selection()
        if not sel:
            messagebox.showwarning("Select Employee", "Select a document row to download all documents for that employee.")
            return
        vals = self.emp_docs_tree.item(sel[0], "values")
        if vals and len(vals) > 1:
            self._download_emp_docs_zip(str(vals[1]))

    def _delete_selected_emp_doc(self) -> None:
        sel = self.emp_docs_tree.selection()
        if not sel:
            return
        self._delete_emp_doc_by_id(int(sel[0].split("_")[1]))

    # ------------------------------------------------------------------
    # Tab 12: Salary Loan Register (shared inside attendance.db)
    # ------------------------------------------------------------------
    def _build_salary_loan_tab(self) -> None:
        tab = ttk.Frame(self.nb, style="Card.TFrame")
        self.nb.add(tab, text="12. Salary Loan")
        wrap = self._make_scrollable_card(tab, padding=14)

        # KPI Summary Strip
        kpi = ttk.Frame(wrap, style="Card.TFrame")
        kpi.pack(fill="x", pady=(0, 8))
        self.loan_kpi_var = tk.StringVar(value="Active Loans: 0   |   Total Disbursed: 0.00   |   Total Paid: 0.00   |   Outstanding Principal: 0.00")
        ttk.Label(kpi, textvariable=self.loan_kpi_var, style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(side="left")

        # Filter Bar
        flt = ttk.LabelFrame(wrap, text="Filter & Search Loans", style="Card.TLabelframe", padding=8)
        flt.pack(fill="x", pady=(0, 8))
        self.loan_search_var = tk.StringVar()
        self.loan_status_var = tk.StringVar(value="ALL")
        self.loan_comp_var = tk.StringVar(value="ALL")
        ttk.Label(flt, text="Search (ID / Name):", style="Card.TLabel").pack(side="left")
        ent_s = ttk.Entry(flt, textvariable=self.loan_search_var, width=22)
        ent_s.pack(side="left", padx=(4, 8))
        ent_s.bind("<KeyRelease>", lambda _e: self._refresh_salary_loans())
        ttk.Label(flt, text="Status:", style="Card.TLabel").pack(side="left")
        cb_st = ttk.Combobox(flt, textvariable=self.loan_status_var, values=["ALL", "Active", "Completed", "Closed"], state="readonly", width=11)
        cb_st.pack(side="left", padx=(4, 8))
        cb_st.bind("<<ComboboxSelected>>", lambda _e: self._refresh_salary_loans())
        ttk.Label(flt, text="Company:", style="Card.TLabel").pack(side="left")
        cb_cp = ttk.Combobox(flt, textvariable=self.loan_comp_var, values=get_company_codes(include_all=True), state="readonly", width=10)
        self._register_company_cb(cb_cp, include_all=True)
        cb_cp.pack(side="left", padx=(4, 8))
        cb_cp.bind("<<ComboboxSelected>>", lambda _e: self._refresh_salary_loans())
        ttk.Button(
            flt, text="Clear", style="Secondary.TButton",
            command=lambda: (self.loan_search_var.set(""), self.loan_status_var.set("ALL"), self.loan_comp_var.set("ALL"), self._refresh_salary_loans()),
        ).pack(side="left", padx=(0, 6))
        ttk.Button(flt, text="Refresh", style="Secondary.TButton", command=self._refresh_salary_loans).pack(side="right")

        self.loan_from_var = tk.StringVar()
        self.loan_to_var = tk.StringVar()
        self.loan_date_field_var = tk.StringVar(value="Start Date")
        self._make_month_range_bar(
            wrap, self.loan_from_var, self.loan_to_var,
            on_apply=self._refresh_salary_loans,
            on_export=self._export_loans_excel,
            label="Date Range:",
            field_var=self.loan_date_field_var,
            field_options=["Start Date", "Last Payment Date"],
        ).pack(fill="x", pady=(0, 6))

        # Action Bars (pinned bottom)
        act_wrap = ttk.Frame(wrap, style="Card.TFrame")
        act_wrap.pack(side="bottom", fill="x", pady=(8, 0))
        act = ttk.Frame(act_wrap, style="Card.TFrame")
        act.pack(fill="x", pady=(0, 4))
        ttk.Button(act, text="+ Add New Loan", style="Primary.TButton", command=self._open_add_loan_dialog).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Record Payment", style="Secondary.TButton", command=self._open_record_loan_payment_dialog).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="View / Schedule", style="Secondary.TButton", command=self._view_salary_loan_details).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Foreclose / Settle", style="Secondary.TButton", command=self._foreclose_selected_loan).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Undo Last Payment", style="Secondary.TButton", command=self._undo_last_loan_payment).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Attach Agreement...", style="Secondary.TButton", command=self._attach_loan_agreement).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Recalculate All Loans", style="Secondary.TButton", command=self._recalculate_all_loans_ui).pack(side="left", padx=(0, 5))
        ttk.Button(act, text="Delete Loan", style="Danger.TButton", command=self._delete_selected_loan).pack(side="right")

        act2 = ttk.Frame(act_wrap, style="Card.TFrame")
        act2.pack(fill="x", pady=(0, 4))
        ttk.Button(act2, text="Post Monthly Deductions", style="Secondary.TButton", command=self._post_monthly_loan_deductions_ui).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="Month-wise Outstanding & EMI Due...", style="Primary.TButton", command=self._open_monthwise_loan_outstanding_dialog).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="Alerts / Aging", style="Secondary.TButton", command=self._open_salary_loan_alerts_dialog).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="By Employee", style="Secondary.TButton", command=self._open_employee_loan_summary_dialog).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="Generate NOC PDF...", style="Secondary.TButton", command=self._generate_loan_noc_pdf).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="Statement PDF...", style="Secondary.TButton", command=self._export_loan_statement_pdf).pack(side="left", padx=(0, 5))
        ttk.Button(act2, text="Send Statement Mail", style="Secondary.TButton", command=self._send_selected_loan_mail).pack(side="left", padx=(0, 5))

        act3 = ttk.Frame(act_wrap, style="Card.TFrame")
        act3.pack(fill="x")
        ttk.Button(act3, text="Monthwise Template (.xlsx)", style="Secondary.TButton", command=self._download_loan_monthwise_template).pack(side="left", padx=(0, 5))
        ttk.Button(act3, text="Import Monthwise (.xlsx)", style="Primary.TButton", command=self._import_loans_monthwise_excel).pack(side="left", padx=(0, 5))
        ttk.Button(act3, text="Import Loans (.xlsx)", style="Secondary.TButton", command=self._import_loans_excel).pack(side="left", padx=(0, 5))
        ttk.Button(act3, text="Export Recovery (.xlsx)", style="Secondary.TButton", command=self._export_loan_recovery_excel).pack(side="left", padx=(0, 5))
        ttk.Button(act3, text="Import Recovery (.xlsx)", style="Secondary.TButton", command=self._import_loan_recovery_excel).pack(side="left", padx=(0, 5))
        ttk.Button(act3, text="Export Company PDF...", style="Secondary.TButton", command=self._export_loans_pdf_company_wise).pack(side="right")
        ttk.Button(act3, text="Export Excel (.xlsx)", style="Secondary.TButton", command=self._export_loans_excel).pack(side="right", padx=(0, 5))

        # Treeview
        tf = ttk.Frame(wrap, style="Card.TFrame")
        tf.pack(fill="both", expand=True)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)
        l_cols = ("id", "emp_id", "name", "comp", "branch", "pri", "rate", "itype", "ten", "emi", "paid", "rem", "sdate", "status")
        self.loan_tree = ttk.Treeview(tf, columns=l_cols, show="headings", style="Modern.Treeview", selectmode="browse")
        for c, h, w, anc in (
            ("id", "ID", 46, "center"),
            ("emp_id", "Emp ID", 72, "center"),
            ("name", "Employee Name", 175, "w"),
            ("comp", "Company", 92, "center"),
            ("branch", "Branch / Location", 132, "w"),
            ("pri", "Principal", 96, "e"),
            ("rate", "Int %", 60, "center"),
            ("itype", "Type", 78, "center"),
            ("ten", "Tenure", 66, "center"),
            ("emi", "EMI", 90, "e"),
            ("paid", "Total Paid", 96, "e"),
            ("rem", "Remaining", 108, "e"),
            ("sdate", "Start Date", 96, "center"),
            ("status", "Status", 86, "center"),
        ):
            self.loan_tree.heading(c, text=h)
            self.loan_tree.column(c, width=w, minwidth=w, anchor=anc, stretch=False)
        vsb = ttk.Scrollbar(tf, orient="vertical", command=self.loan_tree.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=self.loan_tree.xview)
        self.loan_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.loan_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.loan_tree.bind("<Double-1>", lambda _e: self._view_salary_loan_details())

        self.after(200, self._refresh_salary_loans)

    def _get_filtered_salary_loans(self) -> list[dict[str, object]]:
        rows = list_salary_loans(
            search=self.loan_search_var.get().strip(),
            status=self.loan_status_var.get().strip(),
            company=self.loan_comp_var.get().strip(),
        )
        f_d, t_d = self._parse_date_range(
            getattr(self, "loan_from_var", None),
            getattr(self, "loan_to_var", None),
        )
        if f_d or t_d:
            l_mf = self.loan_date_field_var.get() if hasattr(self, "loan_date_field_var") else "Start Date"
            filtered: list[dict[str, object]] = []
            for r in rows:
                if l_mf == "Last Payment Date":
                    pays = list_salary_loan_payments(int(r["id"]))
                    dt_s = max((str(p.get("date_received") or "")[:10] for p in pays), default="")
                else:
                    dt_s = str(r.get("start_date") or "").strip()[:10]
                if not dt_s:
                    continue
                if f_d and dt_s < f_d:
                    continue
                if t_d and dt_s > t_d:
                    continue
                filtered.append(r)
            return filtered
        return rows

    def _refresh_salary_loans(self) -> None:
        if not hasattr(self, "loan_tree"):
            return
        rows = self._get_filtered_salary_loans()
        for iid in self.loan_tree.get_children():
            self.loan_tree.delete(iid)
        act_cnt = 0
        tot_pri = 0.0
        tot_paid = 0.0
        tot_rem = 0.0
        for r in rows:
            st = str(r.get("status") or "Active")
            if st == "Active":
                act_cnt += 1
            tot_pri += float(r.get("principal") or 0.0)
            tot_paid += float(r.get("total_paid") or 0.0)
            tot_rem += float(r.get("remaining_principal") or 0.0)
            self.loan_tree.insert("", "end", iid=f"loan_{r['id']}", values=(
                r["id"],
                r.get("emp_id", ""),
                r.get("employee_name", ""),
                r.get("company", ""),
                r.get("branch", ""),
                f"{float(r.get('principal') or 0):,.2f}",
                f"{float(r.get('interest_rate') or 0):.1f}",
                str(r.get("interest_type") or "reducing").title(),
                f"{int(r.get('tenure_months') or 0)}m",
                f"{float(r.get('emi_amount') or 0):,.2f}",
                f"{float(r.get('total_paid') or 0):,.2f}",
                f"{float(r.get('remaining_principal') or 0):,.2f}",
                fmt_dmy(str(r.get("start_date") or "")),
                st,
            ))
        try:
            al = get_salary_loan_alerts()
            al_txt = f"   |   Alerts: {len(al['missed'])} Missed, {len(al['lwp_leave'])} Leave/LWP, {len(al['closing_soon'])} Closing Soon"
        except Exception:
            al_txt = ""
        self.loan_kpi_var.set(
            f"Active Loans: {act_cnt}   |   Total Disbursed: {tot_pri:,.2f}   |   "
            f"Total Paid: {tot_paid:,.2f}   |   Outstanding Principal: {tot_rem:,.2f}{al_txt}"
        )
        self._apply_tree_grid_stripes(self.loan_tree)

    def _open_add_loan_dialog(self) -> None:
        mst = merged_master(self.policy)
        emp_choices = sorted(f"{rec[3]} - {rec[0] or rec[2]}" for rec in mst.values())
        dlg = tk.Toplevel(self)
        dlg.title("Add New Salary Loan")
        self._setup_modal_dialog(dlg, width=520, height=450)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        v_emp = tk.StringVar()
        v_comp = tk.StringVar(value=(get_company_codes() or ["IAM"])[0])
        v_branch = tk.StringVar()
        v_itype = tk.StringVar(value="reducing")
        v_rate = tk.StringVar(value="12.0")
        v_pri = tk.StringVar()
        v_ten = tk.StringVar(value="12")
        v_sdate = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        v_emi_man = tk.StringVar()
        v_rem = tk.StringVar()
        v_emi_lbl = tk.StringVar(value="Estimated EMI: -")

        ttk.Label(frm, text="Employee (ID / Name) *:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        cb_emp = ttk.Combobox(frm, textvariable=v_emp, values=emp_choices)
        cb_emp.grid(row=0, column=1, sticky="ew", padx=6, pady=4)
        self._bind_combobox_partial_search(cb_emp, emp_choices)

        def _on_emp_pick(_e=None) -> None:
            raw = v_emp.get().strip().split(" - ", 1)[0].strip()
            rec = mst.get(norm_id(raw))
            if rec:
                if rec[5]:
                    v_comp.set(rec[5])
                if rec[7]:
                    v_branch.set(rec[7])
        cb_emp.bind("<<ComboboxSelected>>", _on_emp_pick)

        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_comp, values=get_company_codes(include_none=False), state="readonly").grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Branch / Location:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_branch, "base_location").grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Interest Type:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_itype, values=["reducing", "flat", "none"], state="readonly").grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Annual Interest Rate (%):", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rate).grid(row=4, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Principal Amount *:", style="Card.TLabel").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_pri).grid(row=5, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Tenure (Months) *:", style="Card.TLabel").grid(row=6, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_ten).grid(row=6, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Effective Start Date:", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=4)
        self._make_date_entry(frm, v_sdate).grid(row=7, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Manual EMI (blank=auto):", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_emi_man).grid(row=8, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Remarks:", style="Card.TLabel").grid(row=9, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rem).grid(row=9, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, textvariable=v_emi_lbl, style="Card.TLabel", font=("Segoe UI", 9, "bold")).grid(row=10, column=0, columnspan=2, sticky="w", pady=(8, 4))

        def _update_emi(*_a) -> None:
            try:
                p = float(v_pri.get() or 0)
                n = int(v_ten.get() or 0)
                r = 0.0 if v_itype.get() == "none" else float(v_rate.get() or 0)
                if p > 0 and n > 0:
                    emi = calc_loan_emi(p, r, n, v_itype.get())
                    v_emi_lbl.set(f"Estimated Monthly EMI: {emi:,.2f}   (Total Payable ~ {emi * n:,.2f})")
                else:
                    v_emi_lbl.set("Estimated EMI: -")
            except Exception:
                v_emi_lbl.set("Estimated EMI: -")

        for sv in (v_pri, v_ten, v_rate, v_itype):
            sv.trace_add("write", _update_emi)

        def _save_loan() -> None:
            raw_e = v_emp.get().strip()
            if not raw_e:
                messagebox.showwarning("Required", "Select or enter an employee.", parent=dlg)
                return
            if " - " in raw_e:
                eid_s, nm_s = [x.strip() for x in raw_e.split(" - ", 1)]
            else:
                eid_s, nm_s = "", raw_e
            if not eid_s:
                if not messagebox.askyesno(
                    "Missing Emp ID",
                    f"No Emp ID is linked to '{nm_s}'.\n\n"
                    "Unlinked loans will NOT appear in Payroll Loan Deduction exports, "
                    "F&F Clearance Checklists, or Employee Documents.\n\n"
                    "Save anyway without Emp ID?",
                    parent=dlg,
                ):
                    return
            try:
                man_emi_raw = v_emi_man.get().strip()
                emi_ovr = float(man_emi_raw) if man_emi_raw else None
                lid = create_salary_loan(
                    emp_id=eid_s,
                    employee_name=nm_s,
                    company=v_comp.get().strip(),
                    branch=v_branch.get().strip(),
                    principal=float(v_pri.get().strip()),
                    tenure_months=int(v_ten.get().strip()),
                    interest_rate=0.0 if v_itype.get() == "none" else float(v_rate.get().strip() or 0),
                    interest_type=v_itype.get(),
                    start_date=parse_dmy_to_iso(v_sdate.get().strip()),
                    remarks=v_rem.get().strip(),
                    created_by=str((self.current_user or {}).get("username") or ""),
                    emi_override=emi_ovr,
                )
                self._audit("CREATED", "Salary Loan", f"#{lid} {nm_s}", f"Principal={v_pri.get()}, Tenure={v_ten.get()}m")
                dlg.destroy()
                self._refresh_salary_loans()
            except Exception as exc:
                messagebox.showerror("Save Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=11, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Save Loan", style="Primary.TButton", command=_save_loan).pack(side="right")

    def _open_record_loan_payment_dialog(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        pays = list_salary_loan_payments(lid)
        next_mo = (max((int(p["month_number"]) for p in pays), default=0)) + 1

        dlg = tk.Toplevel(self)
        dlg.title(f"Record Payment — Loan #{lid} ({loan['employee_name']})")
        self._setup_modal_dialog(dlg, width=440, height=310)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(
            frm,
            text=f"{loan['employee_name']}  |  Remaining Principal: {float(loan['remaining_principal']):,.2f}\n"
                 f"EMI: {float(loan['emi_amount']):,.2f}  |  Rate: {loan['interest_rate']}% ({loan['interest_type']})",
            style="Card.TLabel",
            justify="left",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        v_mo = tk.StringVar(value=str(next_mo))
        v_amt = tk.StringVar(value=f"{float(loan['emi_amount'] or 0):.2f}")
        v_dt = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        v_rem = tk.StringVar()

        ttk.Label(frm, text="Month Number:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_mo).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Amount Paid *:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_amt).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Date Received:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        self._make_date_entry(frm, v_dt).grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Remarks:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rem).grid(row=4, column=1, sticky="ew", padx=6, pady=4)

        def _save_pay() -> None:
            try:
                res = record_salary_loan_payment(
                    loan_id=lid,
                    month_number=int(v_mo.get().strip()),
                    amount_paid=float(v_amt.get().strip()),
                    date_received=parse_dmy_to_iso(v_dt.get().strip()),
                    remarks=v_rem.get().strip(),
                    created_by=str((self.current_user or {}).get("username") or ""),
                )
                self._audit("LOAN_PAYMENT", "Salary Loan", f"#{lid}", f"Mo={res['month_number']}, Paid={v_amt.get()}, Rem={res['remaining_principal']}")
                dlg.destroy()
                self._refresh_salary_loans()
                messagebox.showinfo(
                    "Payment Recorded",
                    f"Interest: {res['interest_paid']:,.2f}\nPrincipal Paid: {res['principal_paid']:,.2f}\n"
                    f"Remaining Principal: {res['remaining_principal']:,.2f}\nStatus: {res['status']}",
                )
            except Exception as exc:
                messagebox.showerror("Payment Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=5, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Save Payment", style="Primary.TButton", command=_save_pay).pack(side="right")

    def _view_salary_loan_details(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        pays = list_salary_loan_payments(lid)
        dlg = tk.Toplevel(self)
        dlg.title(f"Salary Loan Details — #{lid} {loan['employee_name']}")
        self._setup_modal_dialog(dlg, width=700, height=440, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        rate_v = float(loan.get("interest_rate") or 0.0)
        itype_v = str(loan.get("interest_type") or "none").strip().lower()
        show_interest = (rate_v > 0.0 and itype_v != "none" and len(pays) > 0)
        v_hdr_sum = tk.StringVar()

        def _set_hdr_text(l_rec: dict[str, object]) -> None:
            rv = float(l_rec.get("interest_rate") or 0.0)
            itv = str(l_rec.get("interest_type") or "none").strip().lower()
            rlbl = "Interest: None (0%)" if (rv <= 0.0 or itv == "none") else f"Rate: {l_rec['interest_rate']}% ({l_rec['interest_type']})"
            v_hdr_sum.set(
                f"Employee: {l_rec['employee_name']} ({l_rec.get('emp_id') or '-'})   |   "
                f"Company: {l_rec['company']}   |   Branch: {l_rec['branch'] or '-'}\n"
                f"Principal: {float(l_rec['principal']):,.2f}   |   {rlbl}   |   "
                f"Tenure: {l_rec['tenure_months']}m   |   EMI: {float(l_rec['emi_amount']):,.2f}\n"
                f"Total Paid: {float(l_rec['total_paid']):,.2f}   |   Remaining: {float(l_rec['remaining_principal']):,.2f}   |   Status: {l_rec['status']}"
            )

        _set_hdr_text(loan)
        ttk.Label(frm, textvariable=v_hdr_sum, style="Card.TLabel", justify="left").pack(anchor="w", pady=(0, 6))
        hdr_btns = ttk.Frame(frm, style="Card.TFrame")
        hdr_btns.pack(fill="x", pady=(0, 6))
        ttk.Button(hdr_btns, text="Edit Loan Details...", style="Secondary.TButton", command=lambda: (dlg.destroy(), self._open_edit_loan_dialog(lid))).pack(side="left", padx=(0, 6))
        ttk.Button(hdr_btns, text="Top-Up / Reschedule...", style="Secondary.TButton", command=lambda: (dlg.destroy(), self._open_topup_loan_dialog(lid))).pack(side="left", padx=(0, 6))
        ttk.Button(hdr_btns, text="Statement PDF...", style="Secondary.TButton", command=lambda: self._export_loan_statement_pdf(lid)).pack(side="left", padx=(0, 6))
        ttk.Button(hdr_btns, text="NOC PDF...", style="Secondary.TButton", command=lambda: self._generate_loan_noc_pdf(lid)).pack(side="left")
        nb_l = ttk.Notebook(frm)
        nb_l.pack(fill="both", expand=True)
        t_ph = ttk.Frame(nb_l, style="Card.TFrame", padding=6)
        nb_l.add(t_ph, text="1. Payment History")
        ph_cols = ("mo", "date", "amt", "int", "prin", "rem", "remk") if show_interest else ("mo", "date", "amt", "prin", "rem", "remk")
        tr = ttk.Treeview(t_ph, columns=ph_cols, show="headings", style="Modern.Treeview")
        ph_specs = [
            ("mo", "Mo #", 52), ("date", "Date", 92), ("amt", "Amount Paid", 95),
            *((("int", "Interest", 85),) if show_interest else ()),
            ("prin", "Principal", 85), ("rem", "Remaining", 95), ("remk", "Remarks", 160),
        ]
        for c, h, w in ph_specs:
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="e" if c in ("amt", "int", "prin", "rem") else "center")
        tr.pack(fill="both", expand=True)
        pays_by_id: dict[str, dict[str, object]] = {}

        def _reload_payments() -> None:
            for iid in tr.get_children():
                tr.delete(iid)
            pays_by_id.clear()
            cur_pays = list_salary_loan_payments(lid)
            for p in cur_pays:
                pid_s = str(p["id"])
                pays_by_id[pid_s] = p
                row_ph = [
                    p["month_number"], fmt_dmy(str(p.get("date_received") or "")),
                    f"{float(p['amount_paid']):,.2f}",
                    *((f"{float(p['interest_paid']):,.2f}",) if show_interest else ()),
                    f"{float(p['principal_paid']):,.2f}", f"{float(p['remaining_principal']):,.2f}", p.get("remarks", ""),
                ]
                tr.insert("", "end", iid=pid_s, values=tuple(row_ph))
            self._apply_tree_grid_stripes(tr)

        def _edit_selected_payment(_e=None) -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select Payment", "Select a recorded payment row to edit.", parent=dlg)
                return
            p_rec = pays_by_id.get(sel[0])
            if not p_rec:
                return
            pid = int(p_rec["id"])
            pdlg = tk.Toplevel(dlg)
            pdlg.title(f"Edit Payment — Loan #{lid} (Mo #{p_rec['month_number']})")
            self._setup_modal_dialog(pdlg, width=440, height=260)
            pfrm = ttk.Frame(pdlg, style="Card.TFrame", padding=14)
            pfrm.pack(fill="both", expand=True)
            pfrm.columnconfigure(1, weight=1)
            v_mo = tk.StringVar(value=str(int(p_rec["month_number"])))
            v_amt = tk.StringVar(value=f"{float(p_rec['amount_paid']):.2f}")
            v_dt = tk.StringVar(value=fmt_dmy(str(p_rec.get("date_received") or "")))
            v_rmk = tk.StringVar(value=str(p_rec.get("remarks") or ""))

            ttk.Label(pfrm, text="Month # *:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Entry(pfrm, textvariable=v_mo).grid(row=0, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(pfrm, text="Amount Paid *:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(pfrm, textvariable=v_amt).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(pfrm, text="Date Received:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            self._make_date_entry(pfrm, v_dt).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(pfrm, text="Remarks:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
            ttk.Entry(pfrm, textvariable=v_rmk).grid(row=3, column=1, sticky="ew", padx=6, pady=4)

            def _save_pay() -> None:
                try:
                    mo_v = int(v_mo.get().strip())
                    amt_v = float(v_amt.get().strip())
                    dt_iso = parse_dmy_to_iso(v_dt.get().strip())
                    upd_l = update_salary_loan_payment(pid, mo_v, amt_v, dt_iso, v_rmk.get().strip())
                    self._audit("LOAN_PAYMENT_EDITED", "Salary Loan", f"#{lid} pay#{pid}", f"mo={mo_v}, amt={amt_v}, dt={dt_iso}")
                    pdlg.destroy()
                    _set_hdr_text(upd_l)
                    _reload_payments()
                    self._refresh_salary_loans()
                except Exception as exc:
                    messagebox.showerror("Edit Payment Error", str(exc), parent=pdlg)

            bf_p = ttk.Frame(pfrm, style="Card.TFrame")
            bf_p.grid(row=4, column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(bf_p, text="Cancel", style="Secondary.TButton", command=pdlg.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(bf_p, text="Save & Recalculate", style="Primary.TButton", command=_save_pay).pack(side="right")

        def _delete_selected_payment() -> None:
            sel = tr.selection()
            if not sel:
                messagebox.showwarning("Select Payment", "Select a recorded payment row to delete.", parent=dlg)
                return
            p_rec = pays_by_id.get(sel[0])
            if not p_rec:
                return
            pid = int(p_rec["id"])
            if not messagebox.askyesno(
                "Delete Payment",
                f"Delete payment Mo #{p_rec['month_number']} ({float(p_rec['amount_paid']):,.2f}) from Loan #{lid}?\n\n"
                "Remaining balances will be recalculated automatically.",
                parent=dlg,
            ):
                return
            try:
                upd_l = delete_salary_loan_payment(pid)
                self._audit("LOAN_PAYMENT_DELETED", "Salary Loan", f"#{lid} pay#{pid}", f"mo={p_rec['month_number']}, amt={p_rec['amount_paid']}")
                _set_hdr_text(upd_l)
                _reload_payments()
                self._refresh_salary_loans()
            except Exception as exc:
                messagebox.showerror("Delete Error", str(exc), parent=dlg)

        tr.bind("<Double-1>", _edit_selected_payment)
        ph_bf = ttk.Frame(t_ph, style="Card.TFrame")
        ph_bf.pack(fill="x", pady=(6, 0))
        ttk.Button(ph_bf, text="Edit Selected Payment...", style="Primary.TButton", command=_edit_selected_payment).pack(side="left", padx=(0, 6))
        ttk.Button(ph_bf, text="Delete Selected Payment", style="Danger.TButton", command=_delete_selected_payment).pack(side="left")
        ttk.Label(ph_bf, text="Tip: Double-click any payment row to edit & recalculate.", style="Muted.TLabel").pack(side="left", padx=(10, 0))
        _reload_payments()

        t_sc = ttk.Frame(nb_l, style="Card.TFrame", padding=6)
        nb_l.add(t_sc, text="2. Repayment Schedule")
        sc_cols = ("mo", "due", "emi", "int", "prin", "rem", "note") if show_interest else ("mo", "due", "emi", "prin", "rem", "note")
        tr_s = ttk.Treeview(t_sc, columns=sc_cols, show="headings", style="Modern.Treeview")
        sc_specs = [
            ("mo", "Mo #", 52), ("due", "Due Date", 100), ("emi", "EMI", 100),
            *((("int", "Interest", 90),) if show_interest else ()),
            ("prin", "Principal", 95), ("rem", "Remaining", 105), ("note", "Status / Override", 145),
        ]
        for c, h, w in sc_specs:
            tr_s.heading(c, text=h)
            tr_s.column(c, width=w, anchor="e" if c in ("emi", "int", "prin", "rem") else ("center" if c in ("mo", "due") else "w"))
        tr_s.pack(fill="both", expand=True)
        sched_by_ym: dict[str, dict[str, object]] = {}

        def _reload_schedule() -> None:
            for iid in tr_s.get_children():
                tr_s.delete(iid)
            sched_by_ym.clear()
            ovrs_map = {str(ov["year_month"]): ov for ov in list_salary_loan_emi_overrides(loan_id=lid)}
            cur_l = get_salary_loan(lid) or loan
            base_sched = generate_loan_amortization_schedule(
                float(cur_l["principal"]), float(cur_l["interest_rate"]), int(cur_l["tenure_months"]),
                str(cur_l["interest_type"]), str(cur_l.get("start_date") or ""),
            )
            rem_run = float(cur_l["principal"])
            mr_ann = max(0.0, float(cur_l["interest_rate"] or 0.0)) / 12.0 / 100.0
            it_l = str(cur_l.get("interest_type") or "none").strip().lower()
            for s_row in base_sched:
                due_s = str(s_row["due_date"])
                ym_k = due_s[:7]
                ov_r = ovrs_map.get(ym_k)
                if it_l == "none" or mr_ann <= 0.0:
                    ip_v = 0.0
                elif it_l == "flat":
                    ip_v = round(float(cur_l["principal"]) * mr_ann, 2)
                else:
                    ip_v = round(rem_run * mr_ann, 2)
                if ov_r is not None:
                    ov_amt = round(max(0.0, float(ov_r.get("override_emi") or 0.0)), 2)
                    rsn_o = str(ov_r.get("reason") or "").strip()
                    if ov_amt <= 0.0:
                        ip_disp = 0.0
                        pp_v = 0.0
                        emi_v = 0.0
                        note_s = f"Skipped{': ' + rsn_o if rsn_o else ''}"
                    else:
                        ip_disp = ip_v
                        pp_v = round(min(rem_run, max(0.0, ov_amt - ip_disp)), 2)
                        emi_v = round(pp_v + ip_disp, 2)
                        note_s = f"Override{': ' + rsn_o if rsn_o else ''}"
                else:
                    ip_disp = float(s_row["interest"])
                    pp_v = round(min(rem_run, float(s_row["principal"])), 2)
                    emi_v = round(pp_v + ip_disp, 2)
                    note_s = "Standard"
                rem_run = round(max(0.0, rem_run - pp_v), 2)
                sched_by_ym[ym_k] = {"ym": ym_k, "due_date": due_s, "mo": s_row["month_number"], "emi": emi_v, "is_override": ov_r is not None, "reason": str((ov_r or {}).get("reason") or "")}
                row_sc = [
                    s_row["month_number"], fmt_dmy(due_s),
                    f"{emi_v:,.2f}",
                    *((f"{ip_disp:,.2f}",) if show_interest else ()),
                    f"{pp_v:,.2f}", f"{rem_run:,.2f}", note_s,
                ]
                tr_s.insert("", "end", iid=ym_k, values=tuple(row_sc))
            self._apply_tree_grid_stripes(tr_s)

        def _edit_sched_month(_e=None) -> None:
            sel = tr_s.selection()
            if not sel:
                messagebox.showwarning("Select Month", "Select a schedule month row to edit.", parent=dlg)
                return
            ym_k = sel[0]
            info = sched_by_ym.get(ym_k)
            if not info:
                return
            uname_s = str((self.current_user or {}).get("username") or "User")
            sdlg = tk.Toplevel(dlg)
            sdlg.title(f"Edit Schedule EMI — Loan #{lid} ({ym_k})")
            self._setup_modal_dialog(sdlg, width=420, height=200)
            sf = ttk.Frame(sdlg, style="Card.TFrame", padding=14)
            sf.pack(fill="both", expand=True)
            sf.columnconfigure(1, weight=1)
            v_sem = tk.StringVar(value=f"{float(info['emi']):.2f}")
            v_srs = tk.StringVar(value=str(info.get("reason") or ""))
            ttk.Label(sf, text=f"Month: {ym_k} (Mo #{info['mo']})", style="Card.TLabel", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
            ttk.Label(sf, text="EMI Amount (0 = Skip):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(sf, textvariable=v_sem).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
            ttk.Label(sf, text="Reason / Note:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
            ttk.Entry(sf, textvariable=v_srs).grid(row=2, column=1, sticky="ew", padx=6, pady=4)

            def _save_sm() -> None:
                try:
                    nv = max(0.0, float(v_sem.get().strip() or 0.0))
                    set_salary_loan_emi_override(lid, ym_k, nv, reason=v_srs.get().strip(), updated_by=uname_s)
                    sdlg.destroy()
                    _reload_schedule()
                    _reload_ovrs()
                except Exception as exc:
                    messagebox.showerror("Edit Error", str(exc), parent=sdlg)

            bfs = ttk.Frame(sf, style="Card.TFrame")
            bfs.grid(row=3, column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(bfs, text="Cancel", style="Secondary.TButton", command=sdlg.destroy).pack(side="right", padx=(6, 0))
            ttk.Button(bfs, text="Save Month EMI", style="Primary.TButton", command=_save_sm).pack(side="right")

        def _skip_sched_month() -> None:
            sel = tr_s.selection()
            if not sel:
                messagebox.showwarning("Select Month", "Select a schedule month row to skip/delete.", parent=dlg)
                return
            ym_k = sel[0]
            if not messagebox.askyesno("Skip / Delete Month", f"Skip EMI for {ym_k} on Loan #{lid}?\n(Sets effective EMI for {ym_k} to 0.00.)", parent=dlg):
                return
            uname_s = str((self.current_user or {}).get("username") or "User")
            set_salary_loan_emi_override(lid, ym_k, 0.0, reason="Skipped from Schedule", updated_by=uname_s)
            _reload_schedule()
            _reload_ovrs()

        def _reset_sched_month() -> None:
            sel = tr_s.selection()
            if not sel:
                messagebox.showwarning("Select Month", "Select a schedule month row to reset.", parent=dlg)
                return
            ym_k = sel[0]
            delete_salary_loan_emi_override(lid, ym_k)
            _reload_schedule()
            _reload_ovrs()

        tr_s.bind("<Double-1>", _edit_sched_month)
        sc_bf = ttk.Frame(t_sc, style="Card.TFrame")
        sc_bf.pack(fill="x", pady=(6, 0))
        ttk.Button(sc_bf, text="Edit Selected Month EMI...", style="Primary.TButton", command=_edit_sched_month).pack(side="left", padx=(0, 6))
        ttk.Button(sc_bf, text="Delete / Skip Month", style="Danger.TButton", command=_skip_sched_month).pack(side="left", padx=(0, 6))
        ttk.Button(sc_bf, text="Reset to Default", style="Secondary.TButton", command=_reset_sched_month).pack(side="left")
        _reload_schedule()

        t_ov = ttk.Frame(nb_l, style="Card.TFrame", padding=6)
        nb_l.add(t_ov, text="3. Effective-Month EMI / Skip")
        tr_o = ttk.Treeview(t_ov, columns=("ym", "emi", "type", "reason", "by", "at"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("ym", "Month (YYYY-MM)", 110), ("emi", "Effective EMI", 105), ("type", "Action", 110),
            ("reason", "Reason / Audit Note", 180), ("by", "Updated By", 85), ("at", "Updated At", 125),
        ):
            tr_o.heading(c, text=h)
            tr_o.column(c, width=w, anchor="e" if c == "emi" else "center")
        tr_o.pack(fill="both", expand=True)

        def _reload_ovrs() -> None:
            for iid in tr_o.get_children():
                tr_o.delete(iid)
            for ov in list_salary_loan_emi_overrides(loan_id=lid):
                amt_o = float(ov.get("override_emi") or 0.0)
                act_lbl = "SKIPPED (Moratorium)" if amt_o <= 0 else "Custom EMI"
                tr_o.insert("", "end", iid=f"ov_{ov['year_month']}", values=(
                    ov["year_month"], f"{amt_o:,.2f}", act_lbl, ov.get("reason", ""),
                    ov.get("updated_by", ""), str(ov.get("updated_at") or "").replace("T", " "),
                ))

        def _set_ovr(force_skip: bool = False) -> None:
            from tkinter import simpledialog
            ym_def = dt_mod.date.today().strftime("%Y-%m")
            ym_in = simpledialog.askstring(
                "Skip Month (Moratorium)" if force_skip else "Set Effective-Month EMI",
                "Enter Effective Month (YYYY-MM):",
                initialvalue=ym_def, parent=dlg,
            )
            if not ym_in or not ym_in.strip():
                return
            if force_skip:
                amt_in = 0.0
            else:
                a_str = simpledialog.askstring(
                    "Set Effective-Month EMI",
                    f"Enter manual EMI for {ym_in.strip()} (0 = skip / moratorium):",
                    initialvalue=f"{float(loan['emi_amount'] or 0):.2f}", parent=dlg,
                )
                if a_str is None:
                    return
                try:
                    amt_in = max(0.0, float(a_str.strip() or 0))
                except ValueError:
                    messagebox.showerror("Invalid Amount", "Enter a valid number.", parent=dlg)
                    return
            rsn_in = simpledialog.askstring(
                "Reason / Audit Note",
                "Enter reason (optional, e.g., Festival Advance, Moratorium, Reduced EMI):",
                initialvalue="Moratorium / Skip" if force_skip else "", parent=dlg,
            ) or ""
            uname = str((self.current_user or {}).get("username") or "")
            res_o = set_salary_loan_emi_override(lid, ym_in.strip(), amt_in, reason=rsn_in, updated_by=uname)
            self._audit("LOAN_EMI_OVERRIDE", "Salary Loan", f"#{lid}", f"ym={res_o['year_month']}, emi={res_o['override_emi']}, reason={rsn_in}")
            _reload_ovrs()
            _reload_schedule()
            self._refresh_salary_loans()

        def _del_ovr() -> None:
            sel_o = tr_o.selection()
            if not sel_o:
                return
            ym_d = sel_o[0].replace("ov_", "")
            delete_salary_loan_emi_override(lid, ym_d)
            self._audit("LOAN_EMI_OVERRIDE_DEL", "Salary Loan", f"#{lid}", f"ym={ym_d}")
            _reload_ovrs()
            _reload_schedule()
            self._refresh_salary_loans()

        ov_bf = ttk.Frame(t_ov, style="Card.TFrame")
        ov_bf.pack(fill="x", pady=(6, 0))
        ttk.Button(ov_bf, text="+ Set / Edit Month EMI", style="Primary.TButton", command=lambda: _set_ovr(False)).pack(side="left", padx=(0, 6))
        ttk.Button(ov_bf, text="Skip Month (0)", style="Secondary.TButton", command=lambda: _set_ovr(True)).pack(side="left", padx=(0, 6))
        ttk.Label(ov_bf, text="Priority: Posted Payment -> Month Override -> Default EMI", style="Muted.TLabel").pack(side="left", padx=(10, 0))
        ttk.Button(ov_bf, text="Remove Override", style="Danger.TButton", command=_del_ovr).pack(side="right")
        _reload_ovrs()

        t_doc = ttk.Frame(nb_l, style="Card.TFrame", padding=6)
        nb_l.add(t_doc, text="4. Agreements / Docs")
        eid_d = str(loan.get("emp_id") or "").strip()
        tr_d = ttk.Treeview(t_doc, columns=("id", "type", "file", "date", "rem"), show="headings", style="Modern.Treeview")
        for c, h, w in (("id", "Doc ID", 58), ("type", "Type", 110), ("file", "File Name", 240), ("date", "Doc Date", 90), ("rem", "Remarks", 160)):
            tr_d.heading(c, text=h)
            tr_d.column(c, width=w, anchor="w" if c in ("file", "rem") else "center")
        if eid_d:
            for dr in list_hr_employee_documents(emp_id=eid_d):
                tr_d.insert("", "end", iid=f"ldoc_{dr['id']}", values=(
                    dr["id"], dr.get("doc_type", ""), dr.get("file_name", ""),
                    fmt_dmy(str(dr.get("doc_date") or "")), dr.get("remarks", ""),
                ))
        tr_d.pack(fill="both", expand=True)
        d_bf = ttk.Frame(t_doc, style="Card.TFrame")
        d_bf.pack(fill="x", pady=(6, 0))
        def _dl_ldoc() -> None:
            sd_x = tr_d.selection()
            if not sd_x:
                return
            self._download_emp_doc_by_id(int(sd_x[0].split("_")[1]))
        ttk.Button(d_bf, text="Download Selected...", style="Primary.TButton", command=_dl_ldoc).pack(side="right")

    def _foreclose_selected_loan(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select an active salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        rem = float(loan.get("remaining_principal") or 0.0)
        if rem <= 0.01:
            messagebox.showinfo("Already Settled", f"Loan #{lid} is already settled.")
            return
        from tkinter import simpledialog
        ans = simpledialog.askstring(
            "Foreclose / Full Settlement",
            f"Employee: {loan['employee_name']}\nRemaining Principal: {rem:,.2f}\n\n"
            "Enter final settlement amount (include any accrued interest):",
            initialvalue=f"{rem:.2f}",
        )
        if ans is None:
            return
        try:
            amt = float(ans.strip())
            res = foreclose_salary_loan(
                lid, settlement_amount=amt,
                settlement_date=dt_mod.date.today().isoformat(),
                remarks="Foreclosed / Full Settlement",
                created_by=str((self.current_user or {}).get("username") or ""),
            )
            self._audit("LOAN_FORECLOSED", "Salary Loan", f"#{lid}", f"Settled={res['settlement_amount']:,.2f}")
            self._refresh_salary_loans()
            messagebox.showinfo("Loan Settled", f"Loan #{lid} foreclosed and marked Completed.\nSettlement: {res['settlement_amount']:,.2f}")
        except Exception as exc:
            messagebox.showerror("Foreclose Error", str(exc))

    def _undo_last_loan_payment(self) -> None:
        if self.current_user and str(self.current_user.get("role", "")) != "Admin":
            messagebox.showinfo("Admin Only", "Only Admin users can undo loan payments.")
            return
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        if not messagebox.askyesno("Undo Last Payment", f"Reverse the most recent payment for Loan #{lid}?"):
            return
        try:
            res = undo_last_salary_loan_payment(lid)
            self._audit("LOAN_UNDO_PAY", "Salary Loan", f"#{lid}", f"Undid Mo={res['undone_month']} ({res['undone_amount']:,.2f})")
            self._refresh_salary_loans()
            messagebox.showinfo("Payment Reversed", f"Undid Month #{res['undone_month']} ({res['undone_amount']:,.2f}).\nRemaining: {res['remaining_principal']:,.2f}\nStatus: {res['status']}")
        except Exception as exc:
            messagebox.showerror("Undo Error", str(exc))

    def _attach_loan_agreement(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        eid = str(loan.get("emp_id") or "").strip()
        if not eid:
            messagebox.showwarning("Missing Emp ID", "This loan has no Emp ID linked; cannot attach to Employee Documents.")
            return
        fp = filedialog.askopenfilename(
            title=f"Attach Signed Loan Agreement — {loan['employee_name']}",
            filetypes=[("Documents", "*.pdf *.docx *.doc *.jpg *.jpeg *.png"), ("All files", "*.*")],
        )
        if not fp:
            return
        try:
            uname = str((self.current_user or {}).get("username") or "")
            res = save_hr_employee_document(
                emp_id=eid, doc_type="Other", file_path=fp,
                doc_date=str(loan.get("start_date") or dt_mod.date.today().isoformat()),
                remarks=f"Salary Loan #{lid} Agreement", uploaded_by=uname,
            )
            self._audit("ATTACHED", "Loan Agreement", res["file_name"], f"loan=#{lid}, emp={eid}")
            messagebox.showinfo("Attached", f"Saved '{res['file_name']}' under 11. Employee Documents for Emp {eid}.")
        except Exception as exc:
            messagebox.showerror("Attach Error", str(exc))

    def _post_monthly_loan_deductions_ui(self) -> None:
        comp = self.loan_comp_var.get().strip() or "ALL"
        loans = list_salary_loans(status="Active", company=comp)
        if not loans:
            messagebox.showinfo("No Active Loans", f"No active loans found for {comp}.")
            return

        pd = tk.Toplevel(self)
        pd.title(f"Post Monthly Loan Deductions — {comp}")
        self._setup_modal_dialog(pd, width=820, height=460, allow_minmax=True)
        frm = ttk.Frame(pd, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 8))
        v_eff = tk.StringVar(value=dt_mod.date.today().strftime("%d-%b-%Y"))
        ttk.Label(top, text="Effective Date:", style="Card.TLabel").pack(side="left")
        self._make_date_entry(top, v_eff).pack(side="left", padx=(6, 10))
        ttk.Button(top, text="Reload Month Plan", style="Secondary.TButton", command=lambda: _load_plan()).pack(side="left", padx=(0, 10))
        ttk.Label(top, text="Double-click any row to edit EMI (saved to loan schedule if checked).", style="Muted.TLabel").pack(side="left")

        opt_f = ttk.Frame(frm, style="Card.TFrame")
        opt_f.pack(fill="x", pady=(0, 6))
        v_persist = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_f, text="Remember manual EMI / skip edits in loan schedule for this month (with audit trail)", variable=v_persist).pack(side="left")

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(side="bottom", fill="x", pady=(8, 0))

        tr = ttk.Treeview(frm, columns=("id", "emp", "comp", "rem", "emi", "note"), show="headings", style="Modern.Treeview", selectmode="browse")
        for c, h, w in (("id", "Loan ID", 62), ("emp", "Employee", 190), ("comp", "Company", 72), ("rem", "Remaining", 98), ("emi", "EMI for Month", 110), ("note", "Schedule / Note", 190)):
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="e" if c in ("rem", "emi") else "center")
        tr.pack(fill="both", expand=True)

        plan: list[dict[str, object]] = []

        def _load_plan() -> None:
            plan.clear()
            for iid in tr.get_children():
                tr.delete(iid)
            eff_iso = parse_dmy_to_iso(v_eff.get().strip()) or dt_mod.date.today().isoformat()
            eff_ym = eff_iso[:7]
            for ln in loans:
                rem_v = float(ln.get("remaining_principal") or 0.0)
                if rem_v <= 0.01:
                    continue
                emi_v, is_ovr, rsn = get_effective_loan_emi(ln, eff_ym)
                if is_ovr:
                    note_v = f"SKIPPED ({rsn or 'Moratorium'})" if emi_v <= 0 else f"Override ({rsn or 'Manual'})"
                else:
                    note_v = "Default EMI"
                plan.append({"id": int(ln["id"]), "emp": f"{ln.get('emp_id') or ''} - {ln['employee_name']}", "comp": ln.get("company", ""), "rem": rem_v, "emi": emi_v, "note": note_v})
                tr.insert("", "end", iid=f"pl_{len(plan)-1}", values=(plan[-1]["id"], plan[-1]["emp"], plan[-1]["comp"], f"{rem_v:,.2f}", f"{emi_v:,.2f}", note_v))

        _load_plan()

        def _edit_emi(_e=None) -> None:
            sel_p = tr.selection()
            if not sel_p:
                return
            idx_p = int(sel_p[0].split("_")[1])
            item_p = plan[idx_p]
            from tkinter import simpledialog
            eff_iso = parse_dmy_to_iso(v_eff.get().strip()) or dt_mod.date.today().isoformat()
            eff_ym = eff_iso[:7]
            nv = simpledialog.askstring(
                "Edit EMI Amount",
                f"Loan #{item_p['id']} — {item_p['emp']}\nEffective Month: {eff_ym}\nRemaining Principal: {item_p['rem']:,.2f}\nEnter EMI amount (0 = skip / moratorium):",
                initialvalue=f"{float(item_p['emi']):.2f}",
                parent=pd,
            )
            if nv is None:
                return
            try:
                val = round(max(0.0, float(nv.strip() or 0)), 2)
                item_p["emi"] = val
                item_p["note"] = "SKIPPED (Manual)" if val <= 0 else "Manual Override"
                if v_persist.get():
                    uname = str((self.current_user or {}).get("username") or "")
                    set_salary_loan_emi_override(
                        int(item_p["id"]), eff_ym, val,
                        reason="Skipped via Monthly Deduction dialog" if val <= 0 else "Manual edit via Monthly Deduction dialog",
                        updated_by=uname,
                    )
                    self._audit("LOAN_EMI_OVERRIDE", "Salary Loan", f"#{item_p['id']}", f"ym={eff_ym}, emi={val}")
                tr.item(sel_p[0], values=(item_p["id"], item_p["emp"], item_p["comp"], f"{item_p['rem']:,.2f}", f"{val:,.2f}", item_p["note"]))
            except ValueError:
                messagebox.showerror("Invalid Amount", "Enter a valid number.", parent=pd)

        tr.bind("<Double-1>", _edit_emi)

        def _confirm_post() -> None:
            uname = str((self.current_user or {}).get("username") or "User")
            ok_lk, lk_msg = acquire_action_lock("loan_bulk_post", uname)
            if not ok_lk:
                if not messagebox.askyesno("Action In Progress", f"{lk_msg}\n\nProceed anyway? (Risk of simultaneous Nextcloud write)", parent=pd):
                    return
            try:
                backup_database_snapshot("before_loan_bulk_post")
            except Exception as _be:
                log_app_error("backup_before_loan_bulk_post", _be)
            dt_iso = parse_dmy_to_iso(v_eff.get().strip()) or dt_mod.date.today().isoformat()
            eff_ym = dt_iso[:7]
            dup_ids = [int(p["id"]) for p in plan if float(p["emi"]) > 0 and has_loan_payment_for_month(int(p["id"]), eff_ym)]
            skip_dups = False
            if dup_ids:
                ans = messagebox.askyesnocancel(
                    "Already Posted for This Month",
                    f"{len(dup_ids)} loan(s) already have a payment recorded for {eff_ym}:\n"
                    f"Loan IDs: {', '.join(str(x) for x in dup_ids[:10])}{'...' if len(dup_ids) > 10 else ''}\n\n"
                    "Yes = Skip already-posted loans (recommended)\n"
                    "No = Post anyway (allow duplicate month)\n"
                    "Cancel = Abort",
                    parent=pd,
                )
                if ans is None:
                    return
                skip_dups = bool(ans)
            posted = 0
            skipped = 0
            dup_skipped = 0
            tot = 0.0
            errs: list[str] = []
            uname = str((self.current_user or {}).get("username") or "")
            eff_lbl = fmt_dmy(dt_iso)
            for item_p in plan:
                amt = float(item_p["emi"])
                if amt <= 0:
                    skipped += 1
                    continue
                lid = int(item_p["id"])
                if skip_dups and lid in dup_ids:
                    dup_skipped += 1
                    continue
                pays = list_salary_loan_payments(lid)
                next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
                try:
                    note_p = f"Monthly deduction ({eff_lbl})"
                    if "Override" in str(item_p.get("note") or ""):
                        note_p += " [Override]"
                    record_salary_loan_payment(
                        loan_id=lid, month_number=next_mo, amount_paid=amt,
                        date_received=dt_iso, remarks=note_p, created_by=uname,
                    )
                    posted += 1
                    tot = round(tot + amt, 2)
                except Exception as exc:
                    errs.append(f"#{lid}: {exc}")
            self._audit("LOAN_BULK_POST", "Salary Loan", comp, f"date={dt_iso}, posted={posted}, skipped={skipped}, dup_skipped={dup_skipped}, total={tot:,.2f}")
            release_action_lock("loan_bulk_post", uname)
            pd.destroy()
            self._refresh_salary_loans()
            msg = f"Posted {posted} installment(s) for {eff_lbl} (Skipped: {skipped}, Already Posted: {dup_skipped}).\nTotal Recovered: {tot:,.2f}"
            if errs:
                msg += "\n\nErrors:\n" + "\n".join(errs[:5])
            messagebox.showinfo("Monthly Deductions Posted", msg)

        ttk.Button(bf, text="Edit Selected EMI...", style="Secondary.TButton", command=_edit_emi).pack(side="left")
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=pd.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Post Deductions Now", style="Primary.TButton", command=_confirm_post).pack(side="right")

    def _open_monthwise_loan_outstanding_dialog(self) -> None:
        """Select any Month/Year to view pending/outstanding loans & EMI due with inline Push button, edit EMI, and export Excel."""
        import calendar as _cal
        dlg = tk.Toplevel(self)
        dlg.title("Month-wise Salary Loan Outstanding & Pending Deductions")
        self._setup_modal_dialog(dlg, width=1140, height=600, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        uname = str((self.current_user or {}).get("username") or "User")
        today = dt_mod.date.today()
        def_dt = (today.replace(day=1) - dt_mod.timedelta(days=1)) if today.day <= 15 else today

        top = ttk.Frame(frm, style="Card.TFrame")
        top.pack(fill="x", pady=(0, 6))
        v_mo = tk.StringVar(value=f"{def_dt.month:02d}")
        v_yr = tk.StringVar(value=str(def_dt.year))
        v_comp = tk.StringVar(value=self.loan_comp_var.get().strip() or "ALL")
        v_search = tk.StringVar()
        v_only_due = tk.BooleanVar(value=True)

        ttk.Label(top, text="Month:", style="Card.TLabel").pack(side="left")
        cb_mo = ttk.Combobox(top, textvariable=v_mo, values=[f"{m:02d}" for m in range(1, 13)], state="readonly", width=4)
        cb_mo.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Year:", style="Card.TLabel").pack(side="left")
        cb_yr = ttk.Combobox(top, textvariable=v_yr, values=[str(y) for y in range(2024, 2032)], state="readonly", width=6)
        cb_yr.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Company:", style="Card.TLabel").pack(side="left")
        cb_cp = ttk.Combobox(top, textvariable=v_comp, values=get_company_codes(include_all=True, include_none=False), state="readonly", width=9)
        cb_cp.pack(side="left", padx=(4, 8))
        ttk.Label(top, text="Search (ID / Name):", style="Card.TLabel").pack(side="left")
        ttk.Entry(top, textvariable=v_search, width=20).pack(side="left", padx=(4, 8))
        ttk.Checkbutton(top, text="Only Pending (Unpaid in Month)", variable=v_only_due, command=lambda: _load()).pack(side="left", padx=(0, 8))
        ttk.Button(top, text="Load", style="Primary.TButton", command=lambda: _load()).pack(side="left")

        sum_lbl = ttk.Label(frm, text="", style="Card.TLabel", font=("Segoe UI", 9, "bold"))
        sum_lbl.pack(anchor="w", pady=(0, 6))

        tf = ttk.Frame(frm, style="Card.TFrame")
        tf.pack(fill="both", expand=True)
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)

        canvas = tk.Canvas(tf, bg="#FFFFFF", highlightthickness=1, highlightbackground="#CBD5E1")
        sb_y = ttk.Scrollbar(tf, orient="vertical", command=canvas.yview)
        sb_x = ttk.Scrollbar(tf, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")

        grid_frm = tk.Frame(canvas, bg="#E2E8F0")
        grid_frm.columnconfigure(3, weight=2)
        grid_frm.columnconfigure(12, weight=1)
        win_id = canvas.create_window((0, 0), window=grid_frm, anchor="nw")

        def _sync_grid_scroll(_e=None) -> None:
            cw = max(1, canvas.winfo_width())
            ch = max(1, canvas.winfo_height())
            rw = max(cw, grid_frm.winfo_reqwidth())
            rh = max(ch, grid_frm.winfo_reqheight())
            canvas.itemconfigure(win_id, width=rw)
            canvas.configure(scrollregion=(0, 0, rw, rh))
            if grid_frm.winfo_reqheight() <= ch:
                canvas.yview_moveto(0.0)
            if grid_frm.winfo_reqwidth() <= cw:
                canvas.xview_moveto(0.0)

        grid_frm.bind("<Configure>", _sync_grid_scroll)
        canvas.bind("<Configure>", _sync_grid_scroll)

        def _on_mw(ev) -> None:
            if canvas.winfo_exists():
                canvas.yview_scroll(int(-1 * (ev.delta / 120)), "units")
        dlg.bind("<MouseWheel>", _on_mw)

        col_specs = [
            ("Push", 7, "center"),
            ("Loan ID", 7, "center"),
            ("Emp ID", 8, "center"),
            ("Employee Name", 24, "w"),
            ("Company", 8, "center"),
            ("Branch", 12, "w"),
            ("Start Date", 11, "center"),
            ("Principal", 11, "e"),
            ("Total Paid", 11, "e"),
            ("Outstanding", 12, "e"),
            ("EMI Due", 11, "e"),
            ("Status", 9, "center"),
            ("Schedule / Note", 18, "w"),
        ]

        rows_cache: list[dict[str, object]] = []
        selected_lid: list[int | None] = [None]
        row_frames: dict[int, list[tk.Widget]] = {}

        status_lbl = ttk.Label(frm, text="Tip: Click 'Push' in front of any employee to record that month's EMI deduction. Use 'Record Payment' in Tab 12 for manual amounts.", style="Muted.TLabel")
        status_lbl.pack(anchor="w", pady=(6, 0))

        def _selected_ym() -> str:
            return f"{v_yr.get().strip()}-{int(v_mo.get() or def_dt.month):02d}"

        def _select_row(lid: int) -> None:
            selected_lid[0] = lid
            for r_id, wlist in row_frames.items():
                is_sel = (r_id == lid)
                bg_c = "#DBEAFE" if is_sel else ("#F8FAFC" if (wlist and getattr(wlist[0], "_is_alt", False)) else "#FFFFFF")
                for w in wlist:
                    try:
                        w.configure(bg=bg_c)
                    except Exception:
                        pass

        def _push_one(rec: dict[str, object]) -> None:
            ym = _selected_ym()
            yr_i, mo_i = int(ym[:4]), int(ym[5:7])
            last_dom = f"{yr_i:04d}-{mo_i:02d}-{_cal.monthrange(yr_i, mo_i)[1]:02d}"
            lid = int(rec["id"])
            if has_loan_payment_for_month(lid, ym):
                messagebox.showinfo("Already Paid", f"{rec['name']} already has a payment recorded for {ym}.", parent=dlg)
                _load()
                return
            amt = float(rec["due_amt"])
            if amt <= 0:
                messagebox.showwarning("Zero EMI", f"EMI due for {rec['name']} in {ym} is 0. Use Edit EMI or Record Payment.", parent=dlg)
                return
            pays = list_salary_loan_payments(lid)
            next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
            record_salary_loan_payment(
                loan_id=lid, month_number=next_mo, amount_paid=amt,
                date_received=last_dom, remarks=f"Month-wise deduction ({ym})",
                created_by=uname,
            )
            _load()
            self._refresh_loans_tree()
            status_lbl.configure(text=f"Pushed {amt:,.2f} for {rec['name']} (Loan #{lid}) — Month {ym}")

        def _load(*_a) -> None:
            rows_cache.clear()
            row_frames.clear()
            selected_lid[0] = None
            for w in grid_frm.winfo_children():
                w.destroy()

            for ci, (hdr_t, w_ch, anc) in enumerate(col_specs):
                tk.Label(
                    grid_frm, text=hdr_t, bg="#1E3A8A", fg="#FFFFFF",
                    font=("Segoe UI", 8, "bold"), width=w_ch, anchor=anc, padx=6, pady=6,
                ).grid(row=0, column=ci, sticky="nsew", padx=(0, 1), pady=(0, 1))

            ym = _selected_ym()
            yr_i, mo_i = int(ym[:4]), int(ym[5:7])
            last_dom = f"{yr_i:04d}-{mo_i:02d}-{_cal.monthrange(yr_i, mo_i)[1]:02d}"
            comp_f = v_comp.get().strip() or "ALL"
            q_words = v_search.get().strip().lower().split()
            all_loans = list_salary_loans(status="ALL", company=comp_f)
            tot_out = 0.0
            tot_due = 0.0
            due_cnt = 0
            r_idx = 1

            for ln in all_loans:
                rem_v = float(ln.get("remaining_principal") or 0.0)
                if rem_v <= 0.01:
                    continue
                sdate = str(ln.get("start_date") or "").strip()
                if sdate and sdate > last_dom:
                    continue
                if q_words:
                    hay = f"{ln.get('emp_id', '')} {ln.get('employee_name', '')} {ln.get('company', '')} {ln.get('branch', '')}".lower()
                    if not all(w in hay for w in q_words):
                        continue
                lid = int(ln["id"])
                emi_v, is_ovr, rsn = get_effective_loan_emi(ln, ym)
                paid_this_mo = has_loan_payment_for_month(lid, ym)
                if paid_this_mo:
                    m_stat = "Paid"
                    eff_due = 0.0
                elif emi_v <= 0:
                    m_stat = "Skipped"
                    eff_due = 0.0
                else:
                    m_stat = "Due"
                    eff_due = min(emi_v, rem_v)
                    due_cnt += 1
                if v_only_due.get() and m_stat != "Due":
                    continue
                note_s = f"[Override{': ' + rsn if rsn else ''}]" if is_ovr else "Standard EMI"
                rec_d = {
                    "loan": ln, "id": lid, "emp_id": ln.get("emp_id", ""),
                    "name": ln.get("employee_name", ""), "comp": ln.get("company", ""),
                    "branch": ln.get("branch", ""), "sdate": fmt_dmy(sdate),
                    "pri": float(ln.get("principal") or 0.0), "paid": float(ln.get("total_paid") or 0.0),
                    "rem": rem_v, "emi": eff_due if paid_this_mo else emi_v,
                    "due_amt": eff_due, "mstat": m_stat, "note": note_s,
                }
                rows_cache.append(rec_d)
                tot_out += rem_v
                tot_due += eff_due

                is_alt = (r_idx % 2 == 0)
                bg_c = "#F8FAFC" if is_alt else "#FFFFFF"
                wlist: list[tk.Widget] = []

                act_cell = tk.Frame(grid_frm, bg=bg_c, padx=4, pady=2)
                act_cell._is_alt = is_alt  # type: ignore[attr-defined]
                act_cell.grid(row=r_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
                wlist.append(act_cell)
                if m_stat == "Due":
                    ttk.Button(
                        act_cell, text="Push", style="Primary.TButton", width=6,
                        command=lambda rec=rec_d: _push_one(rec),
                    ).pack(expand=True)
                else:
                    lbl_st = tk.Label(
                        act_cell, text=m_stat, bg=bg_c,
                        fg="#059669" if m_stat == "Paid" else "#64748B",
                        font=("Segoe UI", 8, "bold"),
                    )
                    lbl_st._is_alt = is_alt  # type: ignore[attr-defined]
                    lbl_st.pack(expand=True)
                    wlist.append(lbl_st)

                cell_vals = [
                    str(lid), str(rec_d["emp_id"]), str(rec_d["name"]), str(rec_d["comp"]),
                    str(rec_d["branch"]), str(rec_d["sdate"]), f"{rec_d['pri']:,.2f}",
                    f"{rec_d['paid']:,.2f}", f"{rem_v:,.2f}", f"{rec_d['emi']:,.2f}",
                    m_stat, note_s,
                ]
                for ci_offset, val_s in enumerate(cell_vals, start=1):
                    _, w_ch, anc = col_specs[ci_offset]
                    fg_c = "#DC2626" if (ci_offset == 11 and m_stat == "Due") else ("#059669" if (ci_offset == 11 and m_stat == "Paid") else "#0F172A")
                    fnt = ("Segoe UI", 8, "bold") if ci_offset in (9, 10, 11) else ("Segoe UI", 8)
                    lb = tk.Label(
                        grid_frm, text=val_s, bg=bg_c, fg=fg_c, font=fnt,
                        width=w_ch, anchor=anc, padx=6, pady=4,
                    )
                    lb._is_alt = is_alt  # type: ignore[attr-defined]
                    lb.grid(row=r_idx, column=ci_offset, sticky="nsew", padx=(0, 1), pady=(0, 1))
                    lb.bind("<Button-1>", lambda _e, id_v=lid: _select_row(id_v))
                    lb.bind("<Double-1>", lambda _e, id_v=lid: (_select_row(id_v), _edit_override()))
                    wlist.append(lb)

                row_frames[lid] = wlist
                r_idx += 1

            if not rows_cache:
                tk.Label(
                    grid_frm,
                    text=f"No {'pending ' if v_only_due.get() else ''}outstanding loans found for {ym}.",
                    bg="#FFFFFF", fg="#64748B", font=("Segoe UI", 9, "italic"), pady=18,
                ).grid(row=1, column=0, columnspan=len(col_specs), sticky="nsew")

            sum_lbl.configure(
                text=f"Selected Month: {ym}   |   Displayed: {len(rows_cache)}   |   "
                     f"Pending Due: {due_cnt}   |   Total Outstanding: {tot_out:,.2f}   |   Total EMI Due: {tot_due:,.2f}"
            )

        def _edit_override(*_a) -> None:
            lid = selected_lid[0]
            if lid is None:
                messagebox.showwarning("Select Row", "Click a loan row first to edit its EMI for this month.", parent=dlg)
                return
            rec = next((r for r in rows_cache if r["id"] == lid), None)
            if not rec:
                return
            ym = _selected_ym()
            from tkinter import simpledialog
            new_s = simpledialog.askstring(
                f"Edit EMI for {ym}",
                f"Loan #{lid} — {rec['name']} (Outstanding: {rec['rem']:,.2f})\n"
                f"Enter EMI amount for {ym} (enter 0 to Skip this month):",
                initialvalue=f"{rec['emi']:.2f}",
                parent=dlg,
            )
            if new_s is None:
                return
            try:
                nv = float(new_s.strip())
                if nv < 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Invalid Amount", "Enter a valid non-negative number.", parent=dlg)
                return
            rsn = simpledialog.askstring(
                "Override Reason",
                f"Optional note for {ym} (e.g. Half deduction / Hold):",
                initialvalue="" if nv > 0 else "Skipped / Hold",
                parent=dlg,
            )
            set_salary_loan_emi_override(lid, ym, nv, reason=(rsn or "").strip(), updated_by=uname)
            _load()

        def _push_all_due() -> None:
            due_rows = [r for r in rows_cache if r["mstat"] == "Due" and float(r["due_amt"]) > 0]
            if not due_rows:
                messagebox.showinfo("Nothing Pending", "No pending Due rows in the current list.", parent=dlg)
                return
            ym = _selected_ym()
            if not messagebox.askyesno("Confirm Push All", f"Push monthly deductions for all {len(due_rows)} pending employee(s) for {ym}?", parent=dlg):
                return
            yr_i, mo_i = int(ym[:4]), int(ym[5:7])
            last_dom = f"{yr_i:04d}-{mo_i:02d}-{_cal.monthrange(yr_i, mo_i)[1]:02d}"
            posted = 0
            for r in due_rows:
                lid = int(r["id"])
                if has_loan_payment_for_month(lid, ym):
                    continue
                amt = float(r["due_amt"])
                if amt <= 0:
                    continue
                pays = list_salary_loan_payments(lid)
                next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
                record_salary_loan_payment(
                    loan_id=lid, month_number=next_mo, amount_paid=amt,
                    date_received=last_dom, remarks=f"Month-wise deduction ({ym})",
                    created_by=uname,
                )
                posted += 1
            _load()
            self._refresh_loans_tree()
            messagebox.showinfo("Posted", f"Pushed {posted} deduction(s) for {ym}.", parent=dlg)

        def _export_xlsx() -> None:
            if not rows_cache:
                messagebox.showinfo("No Rows", "No outstanding loans to export for the selected month.", parent=dlg)
                return
            ym = _selected_ym()
            comp_f = v_comp.get().strip() or "ALL"
            out_p = filedialog.asksaveasfilename(
                parent=dlg,
                title=f"Save Month-wise Outstanding & EMI Due ({ym})",
                initialfile=f"Salary_Loan_Outstanding_EMI_Due_{ym}_{comp_f}.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            import openpyxl
            from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
            from openpyxl.utils import get_column_letter
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = f"Due_{ym}"
            hdrs = ["Loan ID", "Emp ID", "Employee Name", "Company", "Branch", "Start Date", "Principal", "Total Paid", "Outstanding Balance", f"EMI Due ({ym})", "Month Status", "Schedule / Note"]
            fill_h = PatternFill("solid", fgColor="1E3A8A")
            font_h = Font(bold=True, color="FFFFFF")
            thin = Side(style="thin", color="CBD5E1")
            bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
            for ci, ht in enumerate(hdrs, start=1):
                c = ws.cell(1, ci, ht)
                c.fill = fill_h
                c.font = font_h
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = bdr
            for ri, r in enumerate(rows_cache, start=2):
                vals = [r["id"], r["emp_id"], r["name"], r["comp"], r["branch"], r["sdate"], r["pri"], r["paid"], r["rem"], r["emi"], r["mstat"], r["note"]]
                for ci, v in enumerate(vals, start=1):
                    c = ws.cell(ri, ci, v)
                    c.border = bdr
                    if ci in (7, 8, 9, 10):
                        c.number_format = "#,##0.00"
            tr_row = len(rows_cache) + 2
            ws.cell(tr_row, 6, "TOTAL").font = Font(bold=True)
            for ci in (7, 8, 9, 10):
                cl = get_column_letter(ci)
                c = ws.cell(tr_row, ci, f"=SUM({cl}2:{cl}{tr_row - 1})")
                c.font = Font(bold=True)
                c.number_format = "#,##0.00"
                c.border = bdr
            for ci, w in enumerate((10, 10, 28, 10, 14, 14, 14, 14, 18, 16, 14, 24), start=1):
                ws.column_dimensions[get_column_letter(ci)].width = w
            ws.freeze_panes = "A2"
            wb.save(out_p)
            if messagebox.askyesno("Exported", f"Saved to:\n{out_p}\n\nOpen now?", parent=dlg):
                self._open_path(out_p, folder_only=False)

        cb_mo.bind("<<ComboboxSelected>>", _load)
        cb_yr.bind("<<ComboboxSelected>>", _load)
        cb_cp.bind("<<ComboboxSelected>>", _load)
        v_search.trace_add("write", _load)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Edit / Override EMI for Month...", style="Secondary.TButton", command=_edit_override).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Push All Due...", style="Primary.TButton", command=_push_all_due).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Download Excel (.xlsx)...", style="Secondary.TButton", command=_export_xlsx).pack(side="left")
        ttk.Button(bf, text="Close", style="Secondary.TButton", command=dlg.destroy).pack(side="right")
        _load()

    def _open_salary_loan_alerts_dialog(self) -> None:
        al = get_salary_loan_alerts()
        dlg = tk.Toplevel(self)
        dlg.title("Salary Loan Alerts, Overdue & Aging Dashboard")
        self._setup_modal_dialog(dlg, width=820, height=470, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(
            frm,
            text=(
                f"Missed / Overdue: {len(al['missed'])}   |   "
                f"On Leave / LWP ({al['att_ym']}): {len(al['lwp_leave'])}   |   "
                f"Closing Soon (1–2 EMIs): {len(al['closing_soon'])}"
            ),
            style="Card.TLabel",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 8))

        nb_a = ttk.Notebook(frm)
        nb_a.pack(fill="both", expand=True)

        # Tab 1: Missed Deductions
        t1 = ttk.Frame(nb_a, style="Card.TFrame", padding=6)
        nb_a.add(t1, text=f"1. Missed Deductions ({len(al['missed'])})")
        tr1 = ttk.Treeview(t1, columns=("id", "emp", "comp", "exp", "paid", "skip", "miss", "rem", "last"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("id", "ID", 46), ("emp", "Employee", 180), ("comp", "Company", 72),
            ("exp", "Expected", 68), ("paid", "Paid", 52), ("skip", "Skipped", 60),
            ("miss", "Missed", 58), ("rem", "Remaining", 96), ("last", "Last Paid", 90),
        ):
            tr1.heading(c, text=h)
            tr1.column(c, width=w, anchor="e" if c == "rem" else "center")
        for r in al["missed"]:
            tr1.insert("", "end", values=(
                r["id"], f"{r['emp_id']} - {r['employee_name']}", r["company"],
                r["expected_months"], r["paid_months"], r["skipped_months"],
                r["missed_count"], f"{r['remaining_principal']:,.2f}", fmt_dmy(str(r["last_paid_date"] or "")),
            ))
        tr1.pack(fill="both", expand=True)

        # Tab 2: Active Loans on Leave / LWP
        t2 = ttk.Frame(nb_a, style="Card.TFrame", padding=6)
        nb_a.add(t2, text=f"2. Leave / LWP Risk ({len(al['lwp_leave'])})")
        tr2 = ttk.Treeview(t2, columns=("id", "emp", "comp", "ym", "abs", "lv", "tot", "rem", "emi"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("id", "ID", 46), ("emp", "Employee", 190), ("comp", "Company", 74),
            ("ym", "Att. Month", 80), ("abs", "Absent (A)", 72), ("lv", "Leave (L)", 70),
            ("tot", "Total A+L", 72), ("rem", "Remaining", 96), ("emi", "EMI", 86),
        ):
            tr2.heading(c, text=h)
            tr2.column(c, width=w, anchor="e" if c in ("rem", "emi") else "center")
        for r in al["lwp_leave"]:
            tr2.insert("", "end", values=(
                r["id"], f"{r['emp_id']} - {r['employee_name']}", r["company"],
                r["year_month"], r["absent_days"], r["leave_days"], r["total_al"],
                f"{r['remaining_principal']:,.2f}", f"{r['emi_amount']:,.2f}",
            ))
        tr2.pack(fill="both", expand=True)

        # Tab 3: Closing Soon + One-Click NOC
        t3 = ttk.Frame(nb_a, style="Card.TFrame", padding=6)
        nb_a.add(t3, text=f"3. Closing Soon ({len(al['closing_soon'])})")
        tr3 = ttk.Treeview(t3, columns=("id", "emp", "comp", "paid", "ten", "left", "emi", "rem"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("id", "ID", 46), ("emp", "Employee", 200), ("comp", "Company", 74),
            ("paid", "Paid Mo", 68), ("ten", "Tenure", 62), ("left", "EMIs Left", 74),
            ("emi", "EMI", 92), ("rem", "Remaining", 98),
        ):
            tr3.heading(c, text=h)
            tr3.column(c, width=w, anchor="e" if c in ("emi", "rem") else "center")
        for r in al["closing_soon"]:
            tr3.insert("", "end", iid=f"cs_{r['id']}", values=(
                r["id"], f"{r['emp_id']} - {r['employee_name']}", r["company"],
                r["paid_months"], f"{r['tenure_months']}m", r["est_emis_left"],
                f"{r['emi_amount']:,.2f}", f"{r['remaining_principal']:,.2f}",
            ))
        tr3.pack(fill="both", expand=True)

        def _noc_from_alert() -> None:
            sel_c = tr3.selection()
            if not sel_c:
                messagebox.showwarning("Select Loan", "Select a closing-soon loan first.", parent=dlg)
                return
            self._generate_loan_noc_pdf(int(sel_c[0].split("_")[1]))

        t3_bf = ttk.Frame(t3, style="Card.TFrame")
        t3_bf.pack(fill="x", pady=(6, 0))
        ttk.Button(t3_bf, text="Generate NOC PDF...", style="Primary.TButton", command=_noc_from_alert).pack(side="right")

    def _generate_loan_noc_pdf(self, loan_id: int | None = None) -> None:
        from attendance_engine import _pdf_esc
        if loan_id is None:
            sel = self.loan_tree.selection()
            if not sel:
                messagebox.showwarning("Select Loan", "Select a salary loan row first.")
                return
            loan_id = int(sel[0].split("_")[1])
        loan = get_salary_loan(int(loan_id))
        if not loan:
            return
        emp_name = str(loan.get("employee_name") or "")
        emp_id = str(loan.get("emp_id") or "-")
        comp = str(loan.get("company") or "Company")
        rem = float(loan.get("remaining_principal") or 0.0)
        if rem > 0.01:
            if not messagebox.askyesno(
                "Loan Still Active",
                f"Loan #{loan_id} for {emp_name} still has Remaining Principal of {rem:,.2f}.\n\nGenerate a provisional NOC PDF anyway?",
            ):
                return
        safe_nm = re.sub(r"[^A-Za-z0-9_-]", "_", emp_name)
        out_p = filedialog.asksaveasfilename(
            title="Save Salary Loan NOC PDF",
            initialfile=f"Loan_NOC_{loan_id}_{safe_nm}.pdf",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not out_p:
            return
        today_str = dt_mod.date.today().strftime("%d-%b-%Y")
        status_note = "FULLY SETTLED / NO DUES" if rem <= 0.01 else f"PROVISIONAL (Balance: {rem:,.2f})"
        lines = [
            f"Date: {today_str}",
            f"Ref: {comp}/HR/LOAN-NOC/{loan_id}",
            "",
            "TO WHOMSOEVER IT MAY CONCERN",
            "",
            f"This is to certify that Mr./Ms. {emp_name} (Emp ID: {emp_id})",
            f"employed with {comp} had availed a Salary Loan (Loan #{loan_id}).",
            "",
            f"  Loan Principal Amount : {float(loan.get('principal') or 0):,.2f}",
            f"  Interest Rate / Type  : {float(loan.get('interest_rate') or 0):.2f}% ({str(loan.get('interest_type') or '').title()})",
            f"  Loan Start Date       : {fmt_dmy(str(loan.get('start_date') or ''))}",
            f"  Tenure                : {int(loan.get('tenure_months') or 0)} months",
            f"  Total Amount Paid     : {float(loan.get('total_paid') or 0):,.2f}",
            f"  Remaining Principal   : {rem:,.2f}",
            f"  Clearance Status      : {status_note}",
            "",
            "No objection is raised and no further dues remain pending" if rem <= 0.01 else "Provisional certificate issued pending final settlement of balance.",
            "against the above-mentioned Salary Loan.",
            "",
            "",
            "For " + comp,
            "",
            "",
            "Authorized Signatory (HR & Accounts)",
        ]
        cmds = [
            "0.12 0.23 0.54 rg 36 770 523 48 re f",
            "1 1 1 rg BT /F2 15 Tf 50 795 Td (" + _pdf_esc(f"{comp} - SALARY LOAN NO OBJECTION CERTIFICATE") + ") Tj ET",
            "0.9 0.94 1 rg BT /F1 9 Tf 50 779 Td (No Dues & Clearance Confirmation) Tj ET",
        ]
        y = 735
        for ln_t in lines:
            font = "/F2" if ln_t in ("TO WHOMSOEVER IT MAY CONCERN", f"For {comp}", "Authorized Signatory (HR & Accounts)") else "/F1"
            cmds.append(f"0.08 0.08 0.08 rg BT {font} 10 Tf 52 {y} Td ({_pdf_esc(ln_t)}) Tj ET")
            y -= 18 if ln_t else 10
        cmds.append("0.7 0.7 0.7 RG 0.5 w 36 60 m 559 60 l S")
        cmds.append("0.4 0.4 0.4 rg BT /F1 8 Tf 52 44 Td (System-generated document from AttendanceGen HR & Payroll Suite.) Tj ET")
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
        Path(out_p).write_bytes(bytes(pdf))
        self._audit("LOAN_NOC_PDF", "Salary Loan", f"#{loan_id}", out_p)
        if messagebox.askyesno("NOC Generated", f"Saved NOC PDF to:\n{out_p}\n\nOpen now?"):
            self._open_path(out_p)

    def _recalculate_all_loans_ui(self) -> None:
        if not messagebox.askyesno(
            "Recalculate All Loans",
            "Recalculate all salary loan records?\n\n"
            "This will replay all posted payments, update interest/principal splits, "
            "normalize 0% interest loans to 'none', and refresh remaining balances & statuses.",
            parent=self,
        ):
            return
        try:
            res = recalculate_all_salary_loans()
            self._audit(
                "LOANS_RECALCULATED_ALL", "Salary Loan", "ALL",
                f"loans={res['total_loans']}, pays={res['payments_recalculated']}, updated={res['balances_updated']}, completed={res['newly_completed']}",
            )
            self._refresh_salary_loans()
            messagebox.showinfo(
                "Recalculation Complete",
                f"Loans recalculated: {res['total_loans']}\n"
                f"Payments replayed: {res['payments_recalculated']}\n"
                f"Balances updated: {res['balances_updated']}\n"
                f"Newly marked Completed: {res['newly_completed']}",
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror("Recalculation Error", str(exc), parent=self)

    def _open_edit_loan_dialog(self, loan_id: int) -> None:
        loan = get_salary_loan(int(loan_id))
        if not loan:
            return
        pays = list_salary_loan_payments(int(loan_id))
        dlg = tk.Toplevel(self)
        dlg.title(f"Edit Salary Loan #{loan_id} — {loan['employee_name']}")
        self._setup_modal_dialog(dlg, width=580, height=620, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        mst = merged_master(self.policy)
        emp_map: dict[str, tuple[str, str, str, str]] = {}
        emp_choices: list[str] = []
        for nid, rec in mst.items():
            raw_id = str(rec[3] or nid).strip()
            nm = str(rec[0] or rec[2] or "").strip()
            cp = str(rec[5] or "").strip()
            bl = str(rec[7] if len(rec) > 7 else "").strip()
            disp = f"{raw_id} - {nm}"
            emp_map[disp] = (raw_id, nm, cp, bl)
            emp_choices.append(disp)
        emp_choices.sort()
        cur_disp = f"{loan.get('emp_id') or ''} - {loan.get('employee_name') or ''}".strip(" -")

        v_emp = tk.StringVar(value=cur_disp)
        v_eid = tk.StringVar(value=str(loan.get("emp_id") or ""))
        v_ename = tk.StringVar(value=str(loan.get("employee_name") or ""))
        v_comp = tk.StringVar(value=str(loan.get("company") or ""))
        v_br = tk.StringVar(value=str(loan.get("branch") or ""))
        v_pri = tk.StringVar(value=f"{float(loan.get('principal') or 0):.2f}")
        v_itype = tk.StringVar(value=str(loan.get("interest_type") or "none"))
        v_rate = tk.StringVar(value=f"{float(loan.get('interest_rate') or 0):.2f}")
        v_ten = tk.StringVar(value=str(int(loan.get("tenure_months") or 12)))
        v_sd = tk.StringVar(value=fmt_dmy(str(loan.get("start_date") or "")))
        v_emi = tk.StringVar(value=f"{float(loan.get('emi_amount') or 0):.2f}")
        v_st = tk.StringVar(value=str(loan.get("status") or "Active"))
        v_rem = tk.StringVar(value=str(loan.get("remarks") or ""))

        ttk.Label(frm, text="Employee (Search):", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=4)
        cb_emp = ttk.Combobox(frm, textvariable=v_emp, values=emp_choices)
        cb_emp.grid(row=0, column=1, sticky="ew", padx=6, pady=4)

        def _filter_emp(event=None) -> None:
            if event is not None and event.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right"):
                return
            qw = v_emp.get().strip().lower().split()
            cb_emp["values"] = emp_choices if not qw else [c for c in emp_choices if all(w in c.lower() for w in qw)]

        def _on_emp_sel(_e=None) -> None:
            info = emp_map.get(v_emp.get())
            if info:
                v_eid.set(info[0])
                v_ename.set(info[1])
                if info[2]:
                    v_comp.set(info[2])
                if info[3]:
                    v_br.set(info[3])

        cb_emp.bind("<KeyRelease>", _filter_emp)
        cb_emp.bind("<<ComboboxSelected>>", _on_emp_sel)

        ttk.Label(frm, text="Emp ID:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_eid).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Employee Name *:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_ename).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Company:", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_comp, values=get_company_codes(include_none=False), state="readonly").grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Branch / Location:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        self._make_lookup_combo(frm, v_br, "base_location").grid(row=4, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Principal Amount *:", style="Card.TLabel").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_pri).grid(row=5, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Interest Type:", style="Card.TLabel").grid(row=6, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_itype, values=["none", "flat", "reducing"], state="readonly").grid(row=6, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Interest Rate (% p.a.):", style="Card.TLabel").grid(row=7, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rate).grid(row=7, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Tenure (Months) *:", style="Card.TLabel").grid(row=8, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_ten).grid(row=8, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Effective Start Date:", style="Card.TLabel").grid(row=9, column=0, sticky="w", pady=4)
        self._make_date_entry(frm, v_sd).grid(row=9, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Default Monthly EMI:", style="Card.TLabel").grid(row=10, column=0, sticky="w", pady=4)
        emi_f = ttk.Frame(frm, style="Card.TFrame")
        emi_f.grid(row=10, column=1, sticky="ew", padx=6, pady=4)
        emi_f.columnconfigure(0, weight=1)
        ttk.Entry(emi_f, textvariable=v_emi).grid(row=0, column=0, sticky="ew", padx=(0, 6))

        def _auto_emi() -> None:
            try:
                p_v = float(v_pri.get().strip() or 0)
                r_v = float(v_rate.get().strip() or 0)
                t_v = max(1, int(float(v_ten.get().strip() or 1)))
                it_v = v_itype.get().strip().lower()
                if it_v == "none" or r_v <= 0:
                    r_v = 0.0
                v_emi.set(f"{calc_loan_emi(p_v, r_v, t_v, it_v):.2f}")
            except Exception as exc:
                messagebox.showerror("Invalid Input", str(exc), parent=dlg)

        ttk.Button(emi_f, text="Auto Calc", style="Secondary.TButton", command=_auto_emi).grid(row=0, column=1)
        ttk.Label(frm, text="Status:", style="Card.TLabel").grid(row=11, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_st, values=["Active", "Completed", "Closed"], state="readonly").grid(row=11, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Remarks:", style="Card.TLabel").grid(row=12, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rem).grid(row=12, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(
            frm,
            text=f"Saving will recalculate all {len(pays)} posted payment(s), interest/principal splits & remaining balance.",
            style="Muted.TLabel",
        ).grid(row=13, column=0, columnspan=2, sticky="w", pady=(6, 0))

        def _save_ed() -> None:
            try:
                pri_v = float(v_pri.get().strip())
                rate_v = float(v_rate.get().strip() or 0.0)
                ten_v = int(float(v_ten.get().strip()))
                emi_v = float(v_emi.get().strip() or 0.0)
                it_v = v_itype.get().strip().lower()
                if it_v == "none" or rate_v <= 0.0:
                    rate_v = 0.0
                    it_v = "none"
                updated = update_salary_loan(
                    loan_id,
                    emp_id=v_eid.get().strip(),
                    employee_name=v_ename.get().strip(),
                    company=v_comp.get(),
                    branch=v_br.get(),
                    principal=pri_v,
                    interest_type=it_v,
                    interest_rate=rate_v,
                    tenure_months=ten_v,
                    start_date=parse_dmy_to_iso(v_sd.get().strip()),
                    emi_amount=emi_v,
                    status=v_st.get(),
                    remarks=v_rem.get(),
                    recalculate=True,
                )
                self._audit(
                    "LOAN_UPDATED", "Salary Loan", f"#{loan_id}",
                    f"emp={v_eid.get().strip()}, pri={pri_v}, itype={it_v}, rate={rate_v}, ten={ten_v}, emi={updated.get('emi_amount')}, rem={updated.get('remaining_principal')}",
                )
                dlg.destroy()
                self._refresh_salary_loans()
                messagebox.showinfo(
                    "Loan Updated & Recalculated",
                    f"Loan #{loan_id} updated.\n"
                    f"Principal: {float(updated.get('principal') or 0):,.2f}   |   Total Paid: {float(updated.get('total_paid') or 0):,.2f}\n"
                    f"Remaining Balance: {float(updated.get('remaining_principal') or 0):,.2f}   |   Status: {updated.get('status')}",
                    parent=self,
                )
            except Exception as exc:
                messagebox.showerror("Update Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=14, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Save & Recalculate", style="Primary.TButton", command=_save_ed).pack(side="right")

    def _open_topup_loan_dialog(self, loan_id: int) -> None:
        loan = get_salary_loan(int(loan_id))
        if not loan:
            return
        dlg = tk.Toplevel(self)
        dlg.title(f"Top-Up / Reschedule — Loan #{loan_id}")
        self._setup_modal_dialog(dlg, width=480, height=310)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(
            frm,
            text=f"{loan['employee_name']}  |  Remaining Principal: {float(loan['remaining_principal']):,.2f}  |  Current EMI: {float(loan['emi_amount']):,.2f}",
            style="Card.TLabel", font=("Segoe UI", 9, "bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        v_top = tk.StringVar(value="0")
        v_ten = tk.StringVar(value="")
        v_emi = tk.StringVar(value="")
        v_rsn = tk.StringVar()

        ttk.Label(frm, text="Top-Up Principal (+):", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_top).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="New Remaining Tenure (mo, opt):", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_ten).grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Manual New EMI (blank=auto):", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_emi).grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        ttk.Label(frm, text="Reason / Audit Note:", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_rsn).grid(row=4, column=1, sticky="ew", padx=6, pady=4)

        def _apply() -> None:
            try:
                top_v = float(v_top.get().strip() or 0)
                ten_v = int(v_ten.get().strip()) if v_ten.get().strip() else None
                emi_v = float(v_emi.get().strip()) if v_emi.get().strip() else None
                uname = str((self.current_user or {}).get("username") or "")
                res = topup_or_reschedule_salary_loan(
                    loan_id, topup_amount=top_v, new_tenure_months=ten_v,
                    new_emi=emi_v, reason=v_rsn.get(), updated_by=uname,
                )
                self._audit("LOAN_RESCHEDULE", "Salary Loan", f"#{loan_id}", f"topup={top_v}, new_rem={res['new_remaining']}, new_emi={res['new_emi']}")
                dlg.destroy()
                self._refresh_salary_loans()
                messagebox.showinfo(
                    "Updated",
                    f"Loan #{loan_id} updated.\nNew Remaining Principal: {res['new_remaining']:,.2f}\nNew Monthly EMI: {res['new_emi']:,.2f}",
                )
            except Exception as exc:
                messagebox.showerror("Error", str(exc), parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bf, text="Cancel", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bf, text="Apply Update", style="Primary.TButton", command=_apply).pack(side="right")

    def _open_employee_loan_summary_dialog(self) -> None:
        comp = self.loan_comp_var.get().strip() or "ALL"
        st = self.loan_status_var.get().strip() or "Active"
        rows = get_employee_loan_summary(status=st, company=comp)
        dlg = tk.Toplevel(self)
        dlg.title(f"Multi-Loan Summary by Employee ({st} / {comp})")
        self._setup_modal_dialog(dlg, width=760, height=430, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        tr = ttk.Treeview(frm, columns=("eid", "name", "comp", "cnt", "pri", "paid", "emi", "rem"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("eid", "Emp ID", 72), ("name", "Employee Name", 190), ("comp", "Company", 74),
            ("cnt", "Loans", 55), ("pri", "Total Principal", 102), ("paid", "Total Paid", 98),
            ("emi", "Active EMI/Mo", 102), ("rem", "Outstanding", 104),
        ):
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="e" if c in ("pri", "paid", "emi", "rem") else "center")
        for r in rows:
            tr.insert("", "end", values=(
                r["emp_id"], r["employee_name"], r["company"], r["loan_count"],
                f"{r['total_principal']:,.2f}", f"{r['total_paid']:,.2f}",
                f"{r['total_emi']:,.2f}", f"{r['total_remaining']:,.2f}",
            ))
        tr.pack(fill="both", expand=True)

    def _import_loan_recovery_excel(self) -> None:
        import openpyxl
        from tkinter import simpledialog
        fp = filedialog.askopenfilename(
            title="Import Actual Monthly Loan Recovery Excel (.xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not fp:
            return
        eff_in = simpledialog.askstring(
            "Effective Deduction Date",
            "Enter Effective Date (DD-MMM-YYYY) for these posted deductions:",
            initialvalue=dt_mod.date.today().strftime("%d-%b-%Y"),
        )
        if not eff_in:
            return
        dt_iso = parse_dmy_to_iso(eff_in.strip()) or dt_mod.date.today().isoformat()
        eff_ym = dt_iso[:7]
        uname = str((self.current_user or {}).get("username") or "User")
        ok_lk, lk_msg = acquire_action_lock("loan_recovery_import", uname)
        if not ok_lk:
            if not messagebox.askyesno("Action In Progress", f"{lk_msg}\n\nProceed anyway?"):
                return
        try:
            # Phase 1: Parse & validate ALL rows before writing anything (atomic import)
            wb = openpyxl.load_workbook(fp, data_only=True)
            ws = wb.active
            hdr = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            def _col(*keys: str) -> int:
                for k in keys:
                    for i, h in enumerate(hdr):
                        if k in h:
                            return i + 1
                return 0
            c_lid = _col("loan id", "loan_id")
            c_amt = _col("emi", "deduction", "actual", "amount", "paid")
            c_rem = _col("remark")
            if not c_lid or not c_amt:
                wb.close()
                raise ValueError("Excel must have 'Loan ID' and 'Monthly EMI Deduction' (or 'Amount') header columns in row 1.")
            parsed_rows: list[tuple[int, float, str]] = []
            bad_rows: list[str] = []
            skipped = 0
            for r in range(2, ws.max_row + 1):
                lid_v = ws.cell(r, c_lid).value
                amt_v = ws.cell(r, c_amt).value
                if lid_v is None or str(lid_v).strip() == "":
                    continue
                try:
                    lid = int(float(lid_v))
                    amt = float(amt_v or 0)
                except ValueError:
                    bad_rows.append(f"Row {r}: invalid Loan ID ({lid_v}) or amount ({amt_v})")
                    continue
                if amt <= 0:
                    skipped += 1
                    continue
                rmk = str(ws.cell(r, c_rem).value or f"Imported recovery ({fmt_dmy(dt_iso)})").strip() if c_rem else f"Imported recovery ({fmt_dmy(dt_iso)})"
                parsed_rows.append((lid, amt, rmk))
            wb.close()
            if bad_rows:
                raise ValueError("No records imported due to invalid rows:\n" + "\n".join(bad_rows[:8]))

            dup_ids = [lid for lid, _a, _rm in parsed_rows if has_loan_payment_for_month(lid, eff_ym)]
            skip_dups = False
            if dup_ids:
                ans = messagebox.askyesnocancel(
                    "Already Posted for This Month",
                    f"{len(dup_ids)} loan(s) in this sheet already have a payment for {eff_ym}.\n\n"
                    "Yes = Skip already-posted loans (recommended)\n"
                    "No = Allow duplicate entry for this month\n"
                    "Cancel = Abort import",
                )
                if ans is None:
                    return
                skip_dups = bool(ans)

            try:
                backup_database_snapshot("before_loan_recovery_import")
            except Exception as _be:
                log_app_error("backup_before_loan_recovery_import", _be)

            posted = 0
            dup_skipped = 0
            total = 0.0
            for lid, amt, rmk in parsed_rows:
                if skip_dups and lid in dup_ids:
                    dup_skipped += 1
                    continue
                pays = list_salary_loan_payments(lid)
                next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
                record_salary_loan_payment(lid, next_mo, amt, date_received=dt_iso, remarks=rmk, created_by=uname)
                posted += 1
                total = round(total + amt, 2)
            self._audit("LOAN_RECOVERY_IMPORT", "Salary Loan", Path(fp).name, f"posted={posted}, skipped={skipped}, dup_skipped={dup_skipped}, total={total:,.2f}")
            self._refresh_salary_loans()
            messagebox.showinfo("Recovery Imported", f"Posted {posted} payment(s) (Skipped 0: {skipped}, Already Posted {eff_ym}: {dup_skipped}).\nTotal Recovered: {total:,.2f}\nDate: {fmt_dmy(dt_iso)}")
        except Exception as exc:
            log_app_error("import_loan_recovery_excel", exc)
            messagebox.showerror("Import Error", str(exc))
        finally:
            release_action_lock("loan_recovery_import", uname)

    @staticmethod
    def _build_multipage_pdf(pages_cmds: list[list[str]]) -> bytes:
        """Build a pure-Python multi-page A4 PDF (Courier /F1, Helvetica-Bold /F2)."""
        objs: list[bytes] = []
        # 1: Catalog, 2: Pages, 3: F1, 4: F2
        page_ids = [5 + i * 2 for i in range(len(pages_cmds))]
        kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
        objs.append(b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
        objs.append(f"2 0 obj\n<< /Type /Pages /Kids [{kids_str}] /Count {len(pages_cmds)} >>\nendobj\n".encode("ascii"))
        objs.append(b"3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>\nendobj\n")
        objs.append(b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj\n")
        for i, cmds in enumerate(pages_cmds):
            pid = 5 + i * 2
            cid = pid + 1
            stream = "\n".join(cmds).encode("latin-1", "replace")
            objs.append(
                f"{pid} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {cid} 0 R >>\nendobj\n".encode("ascii")
            )
            objs.append(f"{cid} 0 obj\n<< /Length {len(stream)} >>\nstream\n".encode("ascii") + stream + b"\nendstream\nendobj\n")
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
        return bytes(pdf)

    def _export_loan_statement_pdf(self, loan_id: int | None = None) -> None:
        from attendance_engine import _pdf_esc
        if loan_id is None:
            sel = self.loan_tree.selection()
            if not sel:
                messagebox.showwarning("Select Loan", "Select a salary loan row first.")
                return
            loan_id = int(sel[0].split("_")[1])
        loan = get_salary_loan(int(loan_id))
        if not loan:
            return
        pays = list_salary_loan_payments(int(loan_id))
        safe_nm = re.sub(r"[^A-Za-z0-9_-]", "_", str(loan.get("employee_name") or ""))
        out_p = filedialog.asksaveasfilename(
            title="Save Full Loan Ledger / Statement PDF",
            initialfile=f"Loan_Statement_{loan_id}_{safe_nm}.pdf",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not out_p:
            return
        comp = str(loan.get("company") or "Company")
        per_p1 = 42
        per_pn = 48
        chunks: list[list[dict[str, object]]] = []
        if not pays:
            chunks.append([])
        else:
            chunks.append(pays[:per_p1])
            rest = pays[per_p1:]
            while rest:
                chunks.append(rest[:per_pn])
                rest = rest[per_pn:]
        total_pages = len(chunks)
        pages_cmds: list[list[str]] = []
        for p_idx, chunk in enumerate(chunks, start=1):
            cmds = [
                "0.12 0.23 0.54 rg 30 780 535 42 re f",
                "1 1 1 rg BT /F2 13 Tf 42 798 Td (" + _pdf_esc(f"{comp} - SALARY LOAN LEDGER / STATEMENT (#{loan_id})") + ") Tj ET",
                "0.9 0.94 1 rg BT /F1 8.5 Tf 42 785 Td (" + _pdf_esc(f"Generated: {dt_mod.date.today().strftime('%d-%b-%Y')}   |   Page {p_idx} of {total_pages}") + ") Tj ET",
            ]
            if p_idx == 1:
                cmds.extend([
                    "0.08 0.08 0.08 rg BT /F2 9 Tf 36 756 Td (" + _pdf_esc(f"Employee: {loan['employee_name']} (Emp ID: {loan.get('emp_id') or '-'})   |   Branch: {loan.get('branch') or '-'}") + ") Tj ET",
                    "0.08 0.08 0.08 rg BT /F1 8.5 Tf 36 740 Td (" + _pdf_esc(f"Principal: {float(loan['principal']):,.2f}   |   Rate: {loan['interest_rate']}% ({loan['interest_type']})   |   Tenure: {loan['tenure_months']}m   |   EMI: {float(loan['emi_amount']):,.2f}") + ") Tj ET",
                    "0.08 0.08 0.08 rg BT /F1 8.5 Tf 36 726 Td (" + _pdf_esc(f"Start Date: {fmt_dmy(str(loan.get('start_date') or ''))}   |   Total Paid: {float(loan['total_paid']):,.2f}   |   Remaining: {float(loan['remaining_principal']):,.2f}   |   Status: {loan['status']}") + ") Tj ET",
                    "0.12 0.23 0.54 rg BT /F2 8 Tf 36 700 Td (Mo#   Date         Amount Paid   Interest    Principal    Remaining   Remarks) Tj ET",
                    "0.2 0.2 0.2 RG 0.5 w 30 694 m 565 694 l S",
                ])
                y = 678
            else:
                cmds.extend([
                    "0.12 0.23 0.54 rg BT /F2 8 Tf 36 756 Td (Mo#   Date         Amount Paid   Interest    Principal    Remaining   Remarks) Tj ET",
                    "0.2 0.2 0.2 RG 0.5 w 30 750 m 565 750 l S",
                ])
                y = 734
            if not chunk and p_idx == 1:
                cmds.append("0.4 0.4 0.4 rg BT /F1 8.5 Tf 36 678 Td (No payments recorded yet.) Tj ET")
            else:
                for p in chunk:
                    line = (
                        f"{str(p['month_number']):<5} {fmt_dmy(str(p.get('date_received') or '')):<12} "
                        f"{float(p['amount_paid']):>11,.2f} {float(p['interest_paid']):>10,.2f} "
                        f"{float(p['principal_paid']):>11,.2f} {float(p['remaining_principal']):>11,.2f}  {str(p.get('remarks') or '')[:22]}"
                    )
                    cmds.append(f"0.05 0.05 0.05 rg BT /F1 7.5 Tf 36 {y} Td ({_pdf_esc(line)}) Tj ET")
                    y -= 14
            pages_cmds.append(cmds)
        Path(out_p).write_bytes(self._build_multipage_pdf(pages_cmds))
        if messagebox.askyesno("Statement Saved", f"Saved {total_pages}-page Loan Statement PDF to:\n{out_p}\n\nOpen now?"):
            self._open_path(out_p)

    def _show_ff_clearance_dialog(self, targets: list[tuple[str, str]]) -> None:
        """Show Full & Final (F&F) clearance checklist after marking employee(s) LEFT."""
        items: list[dict[str, object]] = []
        for raw_id, nm in targets:
            chk = get_ff_settlement_checklist(raw_id)
            chk["name"] = nm
            items.append(chk)
        dlg = tk.Toplevel(self)
        dlg.title("Full & Final (F&F) Settlement Clearance Checklist")
        self._setup_modal_dialog(dlg, width=780, height=400, allow_minmax=True)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(
            frm,
            text=f"Marked {len(items)} employee(s) as LEFT. Review pending clearances below before F&F payout:",
            style="Card.TLabel", font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 8))
        tr = ttk.Treeview(frm, columns=("eid", "name", "loans", "lbal", "co", "docs", "last"), show="headings", style="Modern.Treeview")
        for c, h, w in (
            ("eid", "Emp ID", 72), ("name", "Employee", 175), ("loans", "Active Loans", 82),
            ("lbal", "Loan Balance", 98), ("co", "Pending CO", 82), ("docs", "Docs Uploaded", 145),
            ("last", "Last Payable", 98),
        ):
            tr.heading(c, text=h)
            tr.column(c, width=w, anchor="e" if c == "lbal" else "center")
        for it in items:
            doc_txt = f"{it['doc_count']} ({', '.join(it['doc_types'][:2])})" if it["doc_count"] else "0 (Missing)"
            last_txt = f"{it['last_payable_days']}d ({it['last_att_ym']})" if it["last_att_ym"] else "-"
            tr.insert("", "end", values=(
                it["emp_id"], it["name"], it["active_loan_count"],
                f"{it['active_loan_balance']:,.2f}",
                f"{it['pending_comp_off_days']}d ({it['pending_comp_off_count']})",
                doc_txt, last_txt,
            ))
        tr.pack(fill="both", expand=True)

        def _export_ff() -> None:
            import openpyxl
            out_p = filedialog.asksaveasfilename(
                title="Export F&F Clearance Checklist",
                initialfile=f"FF_Clearance_{dt_mod.date.today().isoformat()}.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "FF_Clearance"
            ws.append(["Emp ID", "Employee", "Active Loans", "Loan Balance", "Pending CO Days", "Docs Count", "Doc Types", "Last Month", "Last Payable Days"])
            for it in items:
                ws.append([
                    it["emp_id"], it["name"], it["active_loan_count"], it["active_loan_balance"],
                    it["pending_comp_off_days"], it["doc_count"], ", ".join(it["doc_types"]),
                    it["last_att_ym"], it["last_payable_days"],
                ])
            wb.save(out_p)
            messagebox.showinfo("Exported", f"Saved F&F checklist to:\n{out_p}", parent=dlg)

        bf = ttk.Frame(frm, style="Card.TFrame")
        bf.pack(fill="x", pady=(8, 0))
        ttk.Button(bf, text="Export Checklist (.xlsx)", style="Secondary.TButton", command=_export_ff).pack(side="left")
        ttk.Button(bf, text="Close", style="Primary.TButton", command=dlg.destroy).pack(side="right")

    def _export_loan_recovery_excel(self) -> None:
        import openpyxl
        from openpyxl.styles import Font as _Font, PatternFill as _PatternFill
        from openpyxl.utils import get_column_letter as _gcl
        comp = self.loan_comp_var.get().strip() or "ALL"
        rows = list_salary_loans(status="Active", company=comp)
        if not rows:
            messagebox.showinfo("No Active Loans", "No active loans to export for monthly recovery.")
            return
        ym = dt_mod.date.today().strftime("%Y-%m")
        out_p = filedialog.asksaveasfilename(
            title="Export Monthly Salary Loan Recovery Sheet",
            initialfile=f"Loan_Recovery_{ym}_{comp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"Recovery_{ym}"
        hdrs = ["Loan ID", "Emp ID", "Employee Name", "Company", "Branch", "Monthly EMI Deduction", "Remaining Principal", "Status"]
        ws.append(hdrs)
        for ci in range(1, len(hdrs) + 1):
            c = ws.cell(row=1, column=ci)
            c.font = _Font(bold=True, color="FFFFFF")
            c.fill = _PatternFill("solid", fgColor="1E3A8A")
        tot_emi = 0.0
        for r in rows:
            rem = float(r.get("remaining_principal") or 0.0)
            emi = float(r.get("emi_amount") or 0.0)
            ded = round(min(emi, rem), 2) if str(r.get("interest_type")) == "none" else emi
            tot_emi += ded
            ws.append([r["id"], r.get("emp_id", ""), r.get("employee_name", ""), r.get("company", ""), r.get("branch", ""), ded, rem, r.get("status", "")])
        ws.append(["", "", "TOTAL", "", "", round(tot_emi, 2), "", ""])
        attach_employee_dropdown_sheet(
            wb, ws, name_col=3, emp_id_col=2, company_col=4, branch_col=5,
            policy=self.policy, start_row=ws.max_row + 2, end_row=ws.max_row + 101,
        )
        for ci in range(1, len(hdrs) + 1):
            ws.column_dimensions[_gcl(ci)].width = 18
        wb.save(out_p)
        if messagebox.askyesno("Exported", f"Saved recovery sheet ({len(rows)} active loans, Total EMI: {tot_emi:,.2f}) to:\n{out_p}\n\nOpen now?"):
            self._open_path(out_p)

    @staticmethod
    def _parse_loan_month_header(val: object) -> str:
        """Parse an Excel month column header (datetime, date, 'Apr-2026', '2026-04', '04/2026', etc.) into 'YYYY-MM'."""
        if val is None:
            return ""
        if isinstance(val, dt_mod.datetime):
            return f"{val.year:04d}-{val.month:02d}"
        if isinstance(val, dt_mod.date):
            return f"{val.year:04d}-{val.month:02d}"
        s = str(val).strip()
        if not s:
            return ""
        if re.match(r"^\d{4}-\d{2}$", s):
            yr_i, mo_i = int(s[:4]), int(s[5:7])
            if 2000 <= yr_i <= 2100 and 1 <= mo_i <= 12:
                return f"{yr_i:04d}-{mo_i:02d}"
        if re.match(r"^\d{1,2}[/-]\d{4}$", s):
            parts = re.split(r"[/-]", s)
            mo_i, yr_i = int(parts[0]), int(parts[1])
            if 2000 <= yr_i <= 2100 and 1 <= mo_i <= 12:
                return f"{yr_i:04d}-{mo_i:02d}"
        for fmt in ("%b-%Y", "%B-%Y", "%b %Y", "%B %Y", "%b-%y", "%B-%y", "%b %y", "%Y/%m", "%Y-%m-%d", "%d-%b-%Y"):
            try:
                d = dt_mod.datetime.strptime(s, fmt)
                if 2000 <= d.year <= 2100:
                    return f"{d.year:04d}-{d.month:02d}"
            except ValueError:
                pass
        return ""

    def _download_loan_monthwise_template(self) -> None:
        import openpyxl
        from openpyxl.styles import Font as _Font, PatternFill as _PatternFill, Alignment as _Align
        from openpyxl.utils import get_column_letter as _gcl
        from openpyxl.worksheet.datavalidation import DataValidation as _DV
        out_p = filedialog.asksaveasfilename(
            title="Save Salary Loan Monthwise Import Template (.xlsx)",
            initialfile="Salary_Loan_Monthwise_Template.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return
        yr = dt_mod.date.today().year
        fy_start = yr if dt_mod.date.today().month >= 4 else yr - 1
        mo_cols: list[str] = []
        for i in range(12):
            m = (3 + i) % 12 + 1
            y = fy_start + (1 if (3 + i) >= 12 else 0)
            mo_cols.append(dt_mod.date(y, m, 1).strftime("%b-%Y"))
        base_hdrs = [
            "Emp ID", "Employee Name", "Company", "Branch",
            "Interest Type", "Int Rate %", "Principal", "Tenure (Mo)",
            "Start Date", "EMI", "Remarks",
        ]
        all_hdrs = base_hdrs + mo_cols
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Monthwise_Loans"
        ws.append(all_hdrs)
        loan_fill = _PatternFill("solid", fgColor="1E3A8A")
        mo_fill = _PatternFill("solid", fgColor="0F766E")
        for ci in range(1, len(all_hdrs) + 1):
            c = ws.cell(row=1, column=ci)
            c.font = _Font(bold=True, color="FFFFFF")
            c.fill = loan_fill if ci <= len(base_hdrs) else mo_fill
            c.alignment = _Align(horizontal="center", vertical="center")

        # Build Employee_List reference sheet from Master DB (active employees first)
        mst = merged_master(self.policy)
        emp_rows: list[tuple[str, str, str, str]] = []
        for nid, rec in mst.items():
            nm = str(rec[0] or rec[2] or "").strip()
            if not nm:
                continue
            raw_id = str(rec[3] or nid).strip()
            comp = str(rec[5] or "").strip()
            br = str(rec[7] or "").strip()
            if not is_left_id(nid, self.policy):
                emp_rows.append((nm, raw_id, comp, br))
        if not emp_rows:
            for nid, rec in mst.items():
                nm = str(rec[0] or rec[2] or "").strip()
                if nm:
                    emp_rows.append((nm, str(rec[3] or nid).strip(), str(rec[5] or "").strip(), str(rec[7] or "").strip()))
        # Deduplicate names cleanly for Excel dropdown uniqueness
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

        ws_emp = wb.create_sheet("Employee_List")
        ws_emp.append(["Employee Name", "Emp ID", "Company", "Branch"])
        for ci in range(1, 5):
            ce = ws_emp.cell(row=1, column=ci)
            ce.font = _Font(bold=True, color="FFFFFF")
            ce.fill = loan_fill
        for er in uniq_emps:
            ws_emp.append(list(er))
        ws_emp.column_dimensions["A"].width = 28
        ws_emp.column_dimensions["B"].width = 12
        ws_emp.column_dimensions["C"].width = 12
        ws_emp.column_dimensions["D"].width = 18

        last_emp_r = max(2, len(uniq_emps) + 1)
        # Pre-wire Employee Name dropdown & INDEX/MATCH auto-populating formulas for rows 2..201
        dv = _DV(
            type="list",
            formula1=f"='Employee_List'!$A$2:$A${last_emp_r}",
            allow_blank=True,
        )
        dv.errorStyle = "information"
        dv.promptTitle = "Select Employee"
        dv.prompt = "Choose an Employee Name from the dropdown; Emp ID, Company & Branch fill automatically."
        ws.add_data_validation(dv)
        dv.add("B2:B201")

        # Put sample row values (using first employee if available)
        for r_i in range(2, 202):
            ws.cell(
                row=r_i, column=1,
                value=f'=IF(B{r_i}="","",IFERROR(INDEX(Employee_List!$B$2:$B${last_emp_r},MATCH(B{r_i},Employee_List!$A$2:$A${last_emp_r},0)),""))',
            )
            ws.cell(
                row=r_i, column=3,
                value=f'=IF(B{r_i}="","",IFERROR(INDEX(Employee_List!$C$2:$C${last_emp_r},MATCH(B{r_i},Employee_List!$A$2:$A${last_emp_r},0)),""))',
            )
            ws.cell(
                row=r_i, column=4,
                value=f'=IF(B{r_i}="","",IFERROR(INDEX(Employee_List!$D$2:$D${last_emp_r},MATCH(B{r_i},Employee_List!$A$2:$A${last_emp_r},0)),""))',
            )
        if uniq_emps:
            ws.cell(row=2, column=2, value=uniq_emps[0][0])
            ws.cell(row=2, column=5, value="none")
            ws.cell(row=2, column=6, value=0)
            ws.cell(row=2, column=7, value=12000)
            ws.cell(row=2, column=8, value=12)
            ws.cell(row=2, column=9, value=f"01-Apr-{fy_start}")
            ws.cell(row=2, column=10, value=1000)
            ws.cell(row=2, column=11, value="Sample — replace or delete")
            ws.cell(row=2, column=12, value=1000)
            ws.cell(row=2, column=13, value=1000)

        for ci in range(1, len(all_hdrs) + 1):
            ws.column_dimensions[_gcl(ci)].width = 28 if ci == 2 else (13 if ci > len(base_hdrs) else 15)
        ws.freeze_panes = "C2"
        wb.save(out_p)
        if messagebox.askyesno(
            "Template Saved",
            f"Saved Monthwise Loan Template ({len(uniq_emps)} employees in dropdown) to:\n{out_p}\n\n"
            "Pick an Employee Name from column B — Emp ID, Company & Branch auto-fill!\n\nOpen now?",
        ):
            self._open_path(out_p)

    def _import_loans_monthwise_excel(self) -> None:
        import openpyxl
        fp = filedialog.askopenfilename(
            title="Import Salary Loan Records (Monthwise Format .xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not fp:
            return
        uname = str((self.current_user or {}).get("username") or "User")
        ok_lk, lk_msg = acquire_action_lock("loan_monthwise_import", uname)
        if not ok_lk:
            if not messagebox.askyesno("Action In Progress", f"{lk_msg}\n\nProceed anyway?"):
                return
        try:
            # Phase 1: Parse & validate ALL rows and month columns atomically
            wb = openpyxl.load_workbook(fp, data_only=True)
            ws = wb.active
            raw_hdrs = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            hdr_low = [str(v or "").strip().lower() for v in raw_hdrs]

            def _col(*keys: str) -> int:
                for k in keys:
                    for i, h in enumerate(hdr_low):
                        if k in h and not self._parse_loan_month_header(raw_hdrs[i]):
                            return i + 1
                return 0

            c_eid = _col("emp id", "emp_id", "employee id")
            c_nm = _col("employee name", "name", "employee")
            c_comp = _col("company")
            c_br = _col("branch", "location")
            c_type = _col("interest type", "int type", "type")
            c_rate = _col("int rate", "rate", "interest %")
            c_pri = _col("principal", "loan amount", "sanctioned")
            c_ten = _col("tenure", "months")
            c_sd = _col("start date", "disburse", "start")
            c_emi = _col("emi")
            c_rem = _col("remark", "note")

            mo_cols: list[tuple[int, str]] = []
            for i, rv in enumerate(raw_hdrs):
                ym = self._parse_loan_month_header(rv)
                if ym:
                    mo_cols.append((i + 1, ym))
            mo_cols.sort(key=lambda x: x[1])

            if not c_nm or not c_pri:
                wb.close()
                raise ValueError("Excel must have 'Employee Name' and 'Principal' header columns in row 1.")
            if not mo_cols:
                wb.close()
                raise ValueError("No month columns found (e.g., Apr-2026, May-2026, or 2026-04). Use 'Monthwise Template (.xlsx)' for the exact format.")

            parsed_items: list[dict[str, object]] = []
            bad_rows: list[str] = []
            # Build name -> (emp_id, company, branch) fallback lookup in case Excel formulas aren't cached
            _mst_by_nm: dict[str, tuple[str, str, str]] = {}
            for _nid, _rec in merged_master(self.policy).items():
                _mnm = str(_rec[0] or _rec[2] or "").strip()
                if _mnm:
                    _mid = str(_rec[3] or _nid).strip()
                    _m_info = (_mid, str(_rec[5] or "").strip().upper(), str(_rec[7] or "").strip())
                    _mst_by_nm.setdefault(_mnm.lower(), _m_info)
                    _mst_by_nm[f"{_mnm} ({_mid})".lower()] = _m_info
            for r in range(2, ws.max_row + 1):
                nm = str(ws.cell(r, c_nm).value or "").strip()
                if not nm:
                    continue
                try:
                    pri_v = ws.cell(r, c_pri).value
                    if pri_v is None or float(pri_v) <= 0:
                        continue
                    eid = str(ws.cell(r, c_eid).value or "").strip() if c_eid else ""
                    if eid.endswith(".0") and eid[:-2].isdigit():
                        eid = eid[:-2]
                    comp = str(ws.cell(r, c_comp).value or "").strip().upper() if c_comp else ""
                    br = str(ws.cell(r, c_br).value or "").strip() if c_br else ""
                    _fb = _mst_by_nm.get(nm.lower())
                    if _fb:
                        if not eid:
                            eid = _fb[0]
                        if not comp:
                            comp = _fb[1]
                        if not br:
                            br = _fb[2]
                    rate = float(ws.cell(r, c_rate).value or 0) if c_rate and ws.cell(r, c_rate).value not in (None, "") else 0.0
                    itype = str(ws.cell(r, c_type).value or "").strip().lower() if c_type else ""
                    if itype not in ("reducing", "flat", "none"):
                        itype = "none" if rate <= 0 else "reducing"
                    ten = int(float(ws.cell(r, c_ten).value or 12)) if c_ten and ws.cell(r, c_ten).value not in (None, "") else max(1, len(mo_cols))
                    sd_raw = ws.cell(r, c_sd).value if c_sd else ""
                    if isinstance(sd_raw, (dt_mod.datetime, dt_mod.date)):
                        sd = sd_raw.strftime("%Y-%m-%d")
                    else:
                        sd = parse_dmy_to_iso(str(sd_raw or "")) or f"{mo_cols[0][1]}-01"
                    emi_raw = ws.cell(r, c_emi).value if c_emi else None
                    emi_ovr = float(emi_raw) if emi_raw not in (None, "") and float(emi_raw) > 0 else None
                    rem = str(ws.cell(r, c_rem).value or "").strip() if c_rem else ""

                    mo_pays: list[tuple[str, float]] = []
                    for ci, ym in mo_cols:
                        mv = ws.cell(r, ci).value
                        if mv in (None, "", "-"):
                            continue
                        amt_m = float(mv)
                        if amt_m > 0:
                            mo_pays.append((ym, round(amt_m, 2)))
                    parsed_items.append({
                        "emp_id": eid, "name": nm, "company": comp, "branch": br,
                        "itype": itype, "rate": rate, "principal": round(float(pri_v), 2),
                        "tenure": ten, "start_date": sd, "emi_ovr": emi_ovr, "remarks": rem,
                        "payments": mo_pays,
                    })
                except Exception as _re:
                    bad_rows.append(f"Row {r} ({nm}): {_re}")
            wb.close()
            if bad_rows:
                raise ValueError("No records imported due to invalid rows:\n" + "\n".join(bad_rows[:8]))
            if not parsed_items:
                messagebox.showinfo("Nothing to Import", "No valid loan rows found in the selected Excel file.")
                return

            # Pre-check existing loans & duplicate months
            existing_loans = list_salary_loans(status="ALL")
            exist_map: dict[tuple[str, float, str], int] = {}
            for el in existing_loans:
                key_e = (str(el.get("emp_id") or "").strip().upper(), round(float(el.get("principal") or 0), 2), str(el.get("start_date") or "").strip()[:10])
                exist_map[key_e] = int(el["id"])

            dup_pay_cnt = 0
            for it in parsed_items:
                key_e = (str(it["emp_id"]).upper(), float(it["principal"]), str(it["start_date"])[:10])
                lid_ex = exist_map.get(key_e)
                if lid_ex:
                    for ym, _amt in it["payments"]:
                        if has_loan_payment_for_month(lid_ex, ym):
                            dup_pay_cnt += 1

            skip_dups = True
            if dup_pay_cnt > 0:
                ans = messagebox.askyesnocancel(
                    "Already Posted Months Detected",
                    f"Found {dup_pay_cnt} monthwise payment(s) already recorded in the DB.\n\n"
                    "Yes = Skip already-posted months (recommended)\n"
                    "No = Allow duplicate entries\n"
                    "Cancel = Abort import",
                )
                if ans is None:
                    return
                skip_dups = bool(ans)

            try:
                backup_database_snapshot("before_loan_monthwise_import")
            except Exception as _be:
                log_app_error("backup_before_loan_monthwise_import", _be)

            created_cnt = 0
            matched_cnt = 0
            posted_cnt = 0
            dup_skipped = 0
            tot_paid_imp = 0.0
            for it in parsed_items:
                key_e = (str(it["emp_id"]).upper(), float(it["principal"]), str(it["start_date"])[:10])
                lid = exist_map.get(key_e)
                if lid:
                    matched_cnt += 1
                else:
                    lid = create_salary_loan(
                        emp_id=str(it["emp_id"]), employee_name=str(it["name"]),
                        company=str(it["company"]), branch=str(it["branch"]),
                        principal=float(it["principal"]), tenure_months=int(it["tenure"]),
                        interest_rate=float(it["rate"]), interest_type=str(it["itype"]),
                        start_date=str(it["start_date"]), remarks=str(it["remarks"]),
                        created_by=uname, emi_override=it["emi_ovr"],
                    )
                    exist_map[key_e] = lid
                    created_cnt += 1
                for ym, amt_m in it["payments"]:
                    if skip_dups and has_loan_payment_for_month(lid, ym):
                        dup_skipped += 1
                        continue
                    pays = list_salary_loan_payments(lid)
                    next_mo = max((int(p["month_number"]) for p in pays), default=0) + 1
                    record_salary_loan_payment(
                        loan_id=lid, month_number=next_mo, amount_paid=amt_m,
                        date_received=f"{ym}-01", remarks=f"Monthwise import ({ym})",
                        created_by=uname,
                    )
                    posted_cnt += 1
                    tot_paid_imp = round(tot_paid_imp + amt_m, 2)

            self._audit(
                "LOAN_MONTHWISE_IMPORT", "Salary Loan", Path(fp).name,
                f"created={created_cnt}, matched={matched_cnt}, posted={posted_cnt}, dup_skipped={dup_skipped}, total={tot_paid_imp:,.2f}",
            )
            self._refresh_salary_loans()
            messagebox.showinfo(
                "Monthwise Import Complete",
                f"Loans Created: {created_cnt}  |  Existing Matched: {matched_cnt}\n"
                f"Monthly Payments Posted: {posted_cnt}  |  Duplicates Skipped: {dup_skipped}\n"
                f"Total Imported Paid Amount: {tot_paid_imp:,.2f}\n"
                f"Month Columns Detected: {len(mo_cols)} ({mo_cols[0][1]} to {mo_cols[-1][1]})",
            )
        except Exception as exc:
            log_app_error("import_loans_monthwise_excel", exc)
            messagebox.showerror("Monthwise Import Error", str(exc))
        finally:
            release_action_lock("loan_monthwise_import", uname)

    def _import_loans_excel(self) -> None:
        import openpyxl
        fp = filedialog.askopenfilename(
            title="Import Salary Loans from Excel (.xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not fp:
            return
        uname = str((self.current_user or {}).get("username") or "User")
        ok_lk, lk_msg = acquire_action_lock("loan_excel_import", uname)
        if not ok_lk:
            if not messagebox.askyesno("Action In Progress", f"{lk_msg}\n\nProceed anyway?"):
                return
        try:
            # Phase 1: Parse & validate ALL rows before writing anything (atomic import)
            wb = openpyxl.load_workbook(fp, data_only=True)
            ws = wb.active
            hdr = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            def _col(*names: str) -> int:
                for n in names:
                    for i, h in enumerate(hdr):
                        if n in h:
                            return i + 1
                return 0
            c_eid = _col("emp id", "emp_id", "id")
            c_nm = _col("name", "employee")
            c_comp = _col("company")
            c_br = _col("branch", "location")
            c_pri = _col("principal", "amount")
            c_ten = _col("tenure", "month")
            c_rate = _col("rate", "int")
            c_type = _col("type")
            c_sd = _col("start", "date")
            c_rem = _col("remark")
            if not c_nm or not c_pri:
                wb.close()
                raise ValueError("Excel must have 'Employee Name' and 'Principal' header columns in row 1.")
            parsed_loans: list[tuple] = []
            bad_rows: list[str] = []
            for r in range(2, ws.max_row + 1):
                nm = str(ws.cell(r, c_nm).value or "").strip()
                if not nm:
                    continue
                try:
                    pri_v = ws.cell(r, c_pri).value
                    if pri_v is None or float(pri_v) <= 0:
                        continue
                    eid = str(ws.cell(r, c_eid).value or "").strip() if c_eid else ""
                    comp = str(ws.cell(r, c_comp).value or "").strip() if c_comp else ""
                    br = str(ws.cell(r, c_br).value or "").strip() if c_br else ""
                    ten = int(float(ws.cell(r, c_ten).value or 12)) if c_ten and ws.cell(r, c_ten).value else 12
                    rate = float(ws.cell(r, c_rate).value or 0) if c_rate and ws.cell(r, c_rate).value is not None else 0.0
                    it = str(ws.cell(r, c_type).value or "none").strip().lower() if c_type else ("none" if rate <= 0 else "reducing")
                    sd = parse_dmy_to_iso(str(ws.cell(r, c_sd).value or "")) if c_sd else dt_mod.date.today().isoformat()
                    rem = str(ws.cell(r, c_rem).value or "").strip() if c_rem else ""
                    parsed_loans.append((eid, nm, comp, br, float(pri_v), ten, rate, it, sd, rem))
                except Exception as _re:
                    bad_rows.append(f"Row {r} ({nm}): {_re}")
            wb.close()
            if bad_rows:
                raise ValueError("No loans imported due to invalid rows:\n" + "\n".join(bad_rows[:8]))

            try:
                backup_database_snapshot("before_loan_excel_import")
            except Exception as _be:
                log_app_error("backup_before_loan_excel_import", _be)

            added = 0
            for eid, nm, comp, br, pri_f, ten, rate, it, sd, rem in parsed_loans:
                create_salary_loan(eid, nm, comp, br, pri_f, ten, rate, it, sd, rem, created_by=uname)
                added += 1
            self._audit("IMPORTED", "Salary Loan", Path(fp).name, f"added={added}")
            self._refresh_salary_loans()
            messagebox.showinfo("Import Complete", f"Imported {added} salary loan record(s).")
        except Exception as exc:
            log_app_error("import_loans_excel", exc)
            messagebox.showerror("Import Error", str(exc))
        finally:
            release_action_lock("loan_excel_import", uname)

    def _send_selected_loan_mail(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row first.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        eid = norm_id(str(loan.get("emp_id") or ""))
        default_to = get_employee_email(eid, self.policy) if eid else ""
        from tkinter import simpledialog
        to_s = simpledialog.askstring(
            "Send Loan Statement Mail",
            f"Loan #{lid} — {loan['employee_name']}\nEnter To E-mail(s) (separate multiple with ; or ,):",
            initialvalue=default_to,
        )
        if not to_s or not to_s.strip():
            return
        subj = f"Salary Loan Statement — {loan['employee_name']} (Loan #{lid})"
        plain = (
            f"Dear {loan['employee_name']},\n\n"
            f"Salary Loan Summary (Loan #{lid}):\n"
            f"Company: {loan['company']} | Branch: {loan['branch'] or '-'}\n"
            f"Principal: {float(loan['principal']):,.2f} | Interest Rate: {loan['interest_rate']}% ({loan['interest_type']})\n"
            f"Tenure: {loan['tenure_months']} months | EMI: {float(loan['emi_amount']):,.2f}\n"
            f"Total Paid: {float(loan['total_paid']):,.2f} | Remaining Principal: {float(loan['remaining_principal']):,.2f}\n"
            f"Status: {loan['status']}\n\nRegards,\nHR & Accounts"
        )
        html = f"<html><body style='font-family:Segoe UI,Arial,sans-serif'><pre>{plain}</pre></body></html>"
        try:
            send_hr_digest_email(
                to_emails=to_s.strip(), cc_emails="", subject=subj, plain_body=plain, html_body=html,
                mode=str(self.policy.mail_settings.get("hr_mail_mode") or "outlook"),
                smtp_cfg=self.policy.mail_settings, action_key="", mail_kind="salary_loan",
                actioned_by=str((self.current_user or {}).get("username") or ""),
            )
            messagebox.showinfo("Sent", f"Loan statement emailed to {to_s.strip()}.")
        except Exception as exc:
            messagebox.showerror("Mail Error", str(exc))

    def _delete_selected_loan(self) -> None:
        sel = self.loan_tree.selection()
        if not sel:
            messagebox.showwarning("Select Loan", "Select a salary loan row to delete.")
            return
        lid = int(sel[0].split("_")[1])
        loan = get_salary_loan(lid)
        if not loan:
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete Loan #{lid} for {loan['employee_name']} and all its payment records?"):
            return
        delete_salary_loan(lid)
        self._audit("DELETED", "Salary Loan", f"#{lid}", str(loan["employee_name"]))
        self._refresh_salary_loans()

    def _export_loans_excel(self) -> None:
        import openpyxl
        from openpyxl.styles import Font as _Font, PatternFill as _PatternFill, Alignment as _Align
        from openpyxl.utils import get_column_letter as _gcl
        rows = self._get_filtered_salary_loans()
        if not rows:
            messagebox.showinfo("No Data", "No loan records to export for the selected filters/month range.")
            return
        f_ym, t_ym = self._parse_month_range(getattr(self, "loan_from_var", None), getattr(self, "loan_to_var", None))
        rng_tag = f"_{f_ym}_to_{t_ym}" if (f_ym or t_ym) else f"_{dt_mod.date.today().isoformat()}"
        out_p = filedialog.asksaveasfilename(
            title="Export Salary Loan Register & Monthwise Statements (.xlsx)",
            initialfile=f"Salary_Loans{rng_tag}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_p:
            return

        hdr_font = _Font(bold=True, color="FFFFFF")
        hdr_fill = _PatternFill("solid", fgColor="1E3A8A")
        mo_fill = _PatternFill("solid", fgColor="0F766E")
        sub_fill = _PatternFill("solid", fgColor="E2E8F0")
        emp_fill = _PatternFill("solid", fgColor="DBEAFE")
        bold_font = _Font(bold=True)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Loan Register"
        headers = [
            "Loan ID", "Emp ID", "Employee Name", "Company", "Branch", "Interest Type",
            "Int Rate %", "Principal", "Tenure (Mo)", "EMI", "Start Date",
            "Total Paid", "Principal Paid", "Interest Paid", "Remaining Principal", "Status", "Remarks",
        ]
        ws.append(headers)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=ci)
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = _Align(horizontal="center", vertical="center")

        # Gather payments per loan for Sheet 2 (Monthwise Matrix) & Sheet 3 (Individual Statements)
        pays_by_loan: dict[int, list[dict[str, object]]] = {}
        all_yms: set[str] = set()
        for r in rows:
            lid = int(r["id"])
            plist = list_salary_loan_payments(lid)
            pays_by_loan[lid] = plist
            for p in plist:
                ym_p = str(p.get("date_received") or "")[:7]
                if len(ym_p) == 7 and ym_p[4] == "-":
                    all_yms.add(ym_p)
            ws.append([
                lid, r.get("emp_id", ""), r.get("employee_name", ""), r.get("company", ""), r.get("branch", ""),
                r.get("interest_type", ""), float(r.get("interest_rate") or 0), float(r.get("principal") or 0),
                int(r.get("tenure_months") or 0), float(r.get("emi_amount") or 0), fmt_dmy(str(r.get("start_date") or "")),
                float(r.get("total_paid") or 0), float(r.get("total_principal_paid") or 0),
                float(r.get("total_interest_paid") or 0), float(r.get("remaining_principal") or 0),
                r.get("status", ""), r.get("remarks", ""),
            ])

        # Sheet 2: Monthwise Matrix (one row per loan, dynamic MMM-YYYY columns)
        sorted_yms = sorted(all_yms)
        ym_labels: list[str] = []
        for ym in sorted_yms:
            try:
                ym_labels.append(dt_mod.datetime.strptime(ym, "%Y-%m").strftime("%b-%Y"))
            except ValueError:
                ym_labels.append(ym)

        ws_m = wb.create_sheet("Monthwise Matrix")
        m_base = ["Loan ID", "Emp ID", "Employee Name", "Company", "Branch", "Principal", "EMI", "Start Date", "Total Paid", "Remaining", "Status"]
        m_hdrs = m_base + ym_labels
        ws_m.append(m_hdrs)
        for ci in range(1, len(m_hdrs) + 1):
            c = ws_m.cell(row=1, column=ci)
            c.font = hdr_font
            c.fill = hdr_fill if ci <= len(m_base) else mo_fill
            c.alignment = _Align(horizontal="center", vertical="center")

        mo_totals = {ym: 0.0 for ym in sorted_yms}
        tot_pri = tot_paid = tot_rem = 0.0
        for r in rows:
            lid = int(r["id"])
            by_ym: dict[str, float] = {}
            for p in pays_by_loan.get(lid, []):
                ym_p = str(p.get("date_received") or "")[:7]
                if ym_p:
                    by_ym[ym_p] = round(by_ym.get(ym_p, 0.0) + float(p.get("amount_paid") or 0.0), 2)
            pri_v = float(r.get("principal") or 0)
            paid_v = float(r.get("total_paid") or 0)
            rem_v = float(r.get("remaining_principal") or 0)
            tot_pri += pri_v
            tot_paid += paid_v
            tot_rem += rem_v
            row_vals: list[object] = [
                lid, r.get("emp_id", ""), r.get("employee_name", ""), r.get("company", ""), r.get("branch", ""),
                pri_v, float(r.get("emi_amount") or 0), fmt_dmy(str(r.get("start_date") or "")),
                paid_v, rem_v, r.get("status", ""),
            ]
            for ym in sorted_yms:
                v_m = round(by_ym.get(ym, 0.0), 2)
                mo_totals[ym] = round(mo_totals[ym] + v_m, 2)
                row_vals.append(v_m)
            ws_m.append(row_vals)
        ws_m.append([
            "", "", "TOTAL", "", "", round(tot_pri, 2), "", "", round(tot_paid, 2), round(tot_rem, 2), "",
            *[round(mo_totals[ym], 2) for ym in sorted_yms],
        ])
        for ci in range(1, len(m_hdrs) + 1):
            c = ws_m.cell(row=ws_m.max_row, column=ci)
            c.font = bold_font
            c.fill = sub_fill
        ws_m.freeze_panes = "D2"
        for ci in range(1, len(m_hdrs) + 1):
            ws_m.column_dimensions[_gcl(ci)].width = 24 if ci == 3 else 14

        # Sheet 3: Individual Statements (detailed monthwise deduction statement per employee/loan)
        ws_i = wb.create_sheet("Individual Statements")
        i_hdrs = [
            "Loan ID", "Emp ID", "Employee Name", "Company", "Month #",
            "Month (MMM-YYYY)", "Date Received", "Amount Paid", "Interest Paid",
            "Principal Paid", "Remaining Principal", "Remarks", "Recorded By",
        ]
        ws_i.append(i_hdrs)
        for ci in range(1, len(i_hdrs) + 1):
            c = ws_i.cell(row=1, column=ci)
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = _Align(horizontal="center", vertical="center")

        for r in sorted(rows, key=lambda x: (str(x.get("employee_name") or "").lower(), int(x["id"]))):
            lid = int(r["id"])
            eid = str(r.get("emp_id") or "")
            nm = str(r.get("employee_name") or "")
            comp = str(r.get("company") or "")
            # Employee / Loan header banner
            ws_i.append([
                lid, eid, nm, comp, "",
                f"Principal: {float(r.get('principal') or 0):,.2f}",
                f"EMI: {float(r.get('emi_amount') or 0):,.2f}",
                f"Paid: {float(r.get('total_paid') or 0):,.2f}",
                "", "",
                f"Bal: {float(r.get('remaining_principal') or 0):,.2f}",
                f"Status: {r.get('status', '')}",
                f"Start: {fmt_dmy(str(r.get('start_date') or ''))}",
            ])
            for ci in range(1, len(i_hdrs) + 1):
                c = ws_i.cell(row=ws_i.max_row, column=ci)
                c.font = bold_font
                c.fill = emp_fill

            plist = pays_by_loan.get(lid, [])
            if not plist:
                ws_i.append([lid, eid, nm, comp, "-", "-", "-", 0.0, 0.0, 0.0, float(r.get("remaining_principal") or 0), "No deductions recorded yet", ""])
            else:
                s_amt = s_int = s_pri = 0.0
                for p in plist:
                    dt_r = str(p.get("date_received") or "")
                    try:
                        mo_lbl = dt_mod.datetime.strptime(dt_r[:7], "%Y-%m").strftime("%b-%Y")
                    except ValueError:
                        mo_lbl = dt_r[:7]
                    a_p = float(p.get("amount_paid") or 0.0)
                    i_p = float(p.get("interest_paid") or 0.0)
                    pr_p = float(p.get("principal_paid") or 0.0)
                    rem_p = float(p.get("remaining_principal") or 0.0)
                    s_amt += a_p
                    s_int += i_p
                    s_pri += pr_p
                    ws_i.append([
                        lid, eid, nm, comp, int(p.get("month_number") or 0),
                        mo_lbl, fmt_dmy(dt_r), round(a_p, 2), round(i_p, 2), round(pr_p, 2), round(rem_p, 2),
                        p.get("remarks", ""), p.get("created_by", ""),
                    ])
                ws_i.append([
                    "", "", f"Subtotal ({nm} - Loan #{lid})", "", f"{len(plist)} mo",
                    "", "", round(s_amt, 2), round(s_int, 2), round(s_pri, 2),
                    round(float(r.get("remaining_principal") or 0), 2), "", "",
                ])
                for ci in range(1, len(i_hdrs) + 1):
                    c = ws_i.cell(row=ws_i.max_row, column=ci)
                    c.font = bold_font
                    c.fill = sub_fill
        ws_i.freeze_panes = "D2"
        for ci in range(1, len(i_hdrs) + 1):
            ws_i.column_dimensions[_gcl(ci)].width = 24 if ci in (3, 12) else 15

        attach_employee_dropdown_sheet(
            wb, ws, name_col=3, emp_id_col=2, company_col=4, branch_col=5,
            policy=self.policy, start_row=ws.max_row + 1, end_row=ws.max_row + 100,
        )
        ws.freeze_panes = "D2"
        for ci in range(1, len(headers) + 1):
            ws.column_dimensions[_gcl(ci)].width = 24 if ci == 3 else 15
        wb.save(out_p)
        if messagebox.askyesno(
            "Exported",
            f"Saved {len(rows)} loan record(s) with 'Loan Register', 'Monthwise Matrix', and 'Individual Statements' to:\n{out_p}\n\nOpen file now?",
        ):
            self._open_path(out_p)

    def _export_loans_pdf_company_wise(self) -> None:
        from attendance_engine import _pdf_esc
        rows = list_salary_loans(
            search=self.loan_search_var.get().strip(),
            status=self.loan_status_var.get().strip(),
            company=self.loan_comp_var.get().strip(),
        )
        if not rows:
            messagebox.showinfo("No Data", "No loan records to export.")
            return
        folder = filedialog.askdirectory(title="Select Folder to Save Company Loan Summary PDFs")
        if not folder:
            return
        by_comp: dict[str, list[dict[str, object]]] = {}
        for r in rows:
            cp = str(r.get("company") or "GENERAL").strip().upper() or "GENERAL"
            by_comp.setdefault(cp, []).append(r)
        saved: list[str] = []
        per_page = 48
        for cp, c_rows in by_comp.items():
            chunks = [c_rows[i:i + per_page] for i in range(0, len(c_rows), per_page)] or [[]]
            tot_pg = len(chunks)
            pages_cmds: list[list[str]] = []
            for p_idx, chunk in enumerate(chunks, start=1):
                cmds = [
                    "0.12 0.23 0.54 rg 30 780 535 40 re f",
                    "1 1 1 rg BT /F2 13 Tf 42 796 Td (" + _pdf_esc(f"Salary Loan Summary - {cp} (Page {p_idx} of {tot_pg})") + ") Tj ET",
                    "0.12 0.23 0.54 rg BT /F2 8 Tf 34 758 Td (ID    Emp       Name                        Principal     Paid      Remaining   Status) Tj ET",
                    "0.2 0.2 0.2 RG 0.5 w 30 752 m 565 752 l S",
                ]
                y = 736
                for r in chunk:
                    line = (
                        f"{str(r['id']):<5} {str(r.get('emp_id') or '-'):<9} {str(r.get('employee_name') or '')[:24]:<26} "
                        f"{float(r.get('principal') or 0):>10.2f} {float(r.get('total_paid') or 0):>10.2f} "
                        f"{float(r.get('remaining_principal') or 0):>10.2f}  {str(r.get('status') or '')}"
                    )
                    cmds.append(f"0.05 0.05 0.05 rg BT /F1 8 Tf 34 {y} Td ({_pdf_esc(line)}) Tj ET")
                    y -= 14
                pages_cmds.append(cmds)
            out_f = Path(folder) / f"Loan_Summary_{re.sub(r'[^A-Za-z0-9_-]', '_', cp)}.pdf"
            out_f.write_bytes(self._build_multipage_pdf(pages_cmds))
            saved.append(str(out_f))
        messagebox.showinfo("Exported", f"Saved {len(saved)} PDF(s) to:\n{folder}")


def main() -> None:
    app = AttendanceApp()
    if getattr(app, "_login_aborted", False):
        return
    app.mainloop()


if __name__ == "__main__":
    main()
