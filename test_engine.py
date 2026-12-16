"""Unit & end-to-end tests for attendance_engine."""

import datetime as dt_mod
import tempfile
import unittest
from pathlib import Path

import openpyxl

from attendance_db import (
    add_deviation,
    list_deviations,
    mark_deviations_complete,
    sync_deviations_from_attendance,
    update_deviation_note,
)
from attendance_engine import (
    add_employee_to_sheet,
    apply_leave_or_override,
    compute_month,
    download_bulk_employee_template,
    download_bulk_leave_template,
    evaluate_day,
    export_master_and_left,
    generate_attendance,
    import_register_to_db,
    is_left_id,
    is_weekly_off,
    load_sheet_employees,
    load_sheet_employees_multi,
    mark_employees_left,
    parse_date_list,
    parse_hm,
    parse_months_input,
    process_bulk_employee_file,
    process_bulk_leave_file,
    query_db_for_emails,
    scan_attendance_for_emails,
    process_bulk_leave_file,
    update_employee_details,
    update_finalised_attendance,
)
from config_store import PolicyConfig


class TestAttendanceEngine(unittest.TestCase):
    def setUp(self) -> None:
        self.policy = PolicyConfig()

    def test_weekly_off_sunday_and_second_saturday(self) -> None:
        # Nov 2026: Nov 1 is Sunday, Nov 14 is 2nd Saturday, Nov 7 is 1st Saturday
        self.assertTrue(is_weekly_off(dt_mod.date(2026, 11, 1)))
        self.assertFalse(is_weekly_off(dt_mod.date(2026, 11, 7)))
        self.assertTrue(is_weekly_off(dt_mod.date(2026, 11, 14)))

    def test_left_ids_fixed(self) -> None:
        for emp_id in ("1858", "1727", "1761", "1445", "1540", "1835"):
            self.assertTrue(is_left_id(emp_id), f"{emp_id} should be marked LEFT")

    def test_evaluate_day_grace_and_late(self) -> None:
        d = dt_mod.date(2026, 11, 2)  # Monday
        # 09:33 -> free 5-min grace -> P, late_used=0
        st, note, lu = evaluate_day("1062", d, 9 * 60 + 33, 18 * 60 + 10, 0, self.policy, set())
        self.assertEqual(st, "P")
        self.assertEqual(lu, 0)
        # 09:40 -> grace late 1/3 -> P, late_used=1
        st, note, lu = evaluate_day("1062", d, 9 * 60 + 40, 18 * 60 + 15, 0, self.policy, set())
        self.assertEqual(st, "P")
        self.assertEqual(lu, 1)
        self.assertIn("Grace late 1/3", note)
        # 09:40 with grace exhausted (late_used=3/3) -> LM
        st, note, lu = evaluate_day("1062", d, 9 * 60 + 40, 18 * 60 + 15, self.policy.grace_max, self.policy, set())
        self.assertEqual(st, "LM")
        self.assertIn("grace exhausted", note)
        # 09:50 -> LM
        st, _, lu = evaluate_day("1062", d, 9 * 60 + 50, 18 * 60 + 30, 1, self.policy, set())
        self.assertEqual(st, "LM")
        # Time string parsing with seconds and AM/PM
        self.assertEqual(parse_hm("09:30:45"), 9 * 60 + 30)
        self.assertEqual(parse_hm("9:35 AM"), 9 * 60 + 35)
        self.assertEqual(parse_hm("06:15 PM"), 18 * 60 + 15)

    def test_wo_sandwich_between_absent(self) -> None:
        # Nov 2026: 13=Fri, 14=2nd Sat (WO), 15=Sun (WO), 16=Mon
        day_col = {d: 5 + d for d in range(1, 31)}
        in_a = {d: 9 * 60 + 20 for d in range(1, 32)}
        out_a = {d: 18 * 60 + 10 for d in range(1, 32)}
        in_a[13] = out_a[13] = -1
        in_a[14] = out_a[14] = -1
        in_a[15] = out_a[15] = -1
        in_a[16] = out_a[16] = -1
        st_a, _, _ = compute_month("1062", 2026, 11, 30, day_col, in_a, out_a, 1, 30, {}, self.policy, set())
        self.assertEqual(st_a[13], "A")
        self.assertEqual(st_a[14], "A")
        self.assertEqual(st_a[15], "A")
        self.assertEqual(st_a[16], "A")

    def test_generate_and_update_end_to_end(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fj_path = Path(tmp) / "FormJ_Nov2026.xlsx"
            out_path = Path(tmp) / "Attendance_Nov2026.xlsx"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Month Ending : November 2026"
            ws["A3"] = "Sr No."
            ws["D3"] = "Employee Name"
            for d in range(1, 6):
                ws.cell(row=3, column=5 + d, value=d)

            # Employee 1062 (Akash Mohan Kumbhar, IAM)
            ws["D4"] = "Name: Akash Mohan Kumbhar"
            ws["D5"] = "Emp Code: 1062"
            ws["E5"] = "InTime"
            ws["E6"] = "OutTime"
            # Day 2 (Mon): 09:20 - 18:10 -> P
            ws.cell(row=5, column=7, value=dt_mod.time(9, 20))
            ws.cell(row=6, column=7, value=dt_mod.time(18, 10))
            wb.save(fj_path)

            res = generate_attendance(str(fj_path), str(out_path), "IAM", self.policy)
            self.assertGreater(res["employees"], 0)
            self.assertTrue(out_path.exists())

            # Update finalised file for days 1..5
            upd = update_finalised_attendance(str(fj_path), str(out_path), 1, 5, self.policy)
            self.assertGreater(upd["updated"], 0)
            self.assertTrue(Path(upd["backup_path"]).exists())

            # Update using Form J without "Month Ending" header, relying on explicit month/year
            ws["A1"] = "Detailed Form J Report"
            wb.save(fj_path)
            upd2 = update_finalised_attendance(
                str(fj_path), str(out_path), 1, 5, self.policy, month=11, year=2026
            )
            self.assertGreater(upd2["updated"], 0)

    def test_parse_date_list_and_leave_sandwich_and_left(self) -> None:
        self.assertEqual(parse_date_list("5, 8-10, 15", 30), [5, 8, 9, 10, 15])
        with tempfile.TemporaryDirectory() as tmp:
            fj_path = Path(tmp) / "FormJ_Nov2026.xlsx"
            out_path = Path(tmp) / "Attendance_Nov2026.xlsx"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Month Ending : November 2026"
            ws["A3"] = "Sr No."
            ws["D3"] = "Employee Name"
            for d in range(1, 18):
                ws.cell(row=3, column=5 + d, value=d)
            ws["D4"] = "Name: Akash Mohan Kumbhar"
            ws["D5"] = "Emp Code: 1062"
            ws["E5"] = "InTime"
            ws["E6"] = "OutTime"
            wb.save(fj_path)

            generate_attendance(str(fj_path), str(out_path), "IAM", self.policy)
            emps = load_sheet_employees(str(out_path))
            row_1062 = next(r for r, eid, _, _ in emps if eid == "1062")

            # Nov 13 (Fri) & Nov 16 (Mon) set to L -> Nov 14 (2nd Sat) & Nov 15 (Sun) should sandwich to L
            res = apply_leave_or_override(str(out_path), [row_1062], "L", "13,16", "EFSR Approved Leave", self.policy)
            self.assertEqual(res["updated_cells"], 2)

            wb_chk = openpyxl.load_workbook(out_path, data_only=True)
            ws_chk = wb_chk.active
            self.assertEqual(ws_chk.cell(row=row_1062, column=9 + 14).value, "L")
            self.assertEqual(ws_chk.cell(row=row_1062, column=9 + 15).value, "L")
            self.assertIn("Change Log", wb_chk.sheetnames)
            wb_chk.close()

            # Mark 1062 LEFT and remove from sheet
            left_res = mark_employees_left([("1062", "Akash Mohan Kumbhar")], self.policy, str(out_path))
            self.assertEqual(left_res["removed_rows"], 1)
            self.assertTrue(is_left_id("1062", self.policy))

            # Add new employee 99001 to master + sheet
            add_res = add_employee_to_sheet(
                "99001", "Test New Hire", "IT", "", "IAM", "ESSL", self.policy, str(out_path)
            )
            self.assertGreater(add_res["new_row"], 5)
            self.assertIn("99001", self.policy.custom_master)
            with self.assertRaises(ValueError):
                add_employee_to_sheet("99001", "Test New Hire", "IT", "", "IAM", "ESSL", self.policy, str(out_path))

            # Update employee 99001 details in master + sheet
            edit_res = update_employee_details(
                "99001", "Test Updated Hire", "R & D", "Test ESSL", "IESG", "EFSR", self.policy, str(out_path),
                scheme="CMYKPY",
            )
            self.assertEqual(edit_res["updated_rows"], 1)
            self.assertEqual(self.policy.custom_master["99001"][1], "R & D")
            self.assertEqual(self.policy.custom_master["99001"][9], "CMYKPY")

            # Bulk template + upload (ADD 99002, UPDATE 99001, LEFT 99001)
            bulk_path = Path(tmp) / "bulk.xlsx"
            download_bulk_employee_template(str(bulk_path))
            self.assertTrue(bulk_path.exists())
            wb_b = openpyxl.load_workbook(bulk_path)
            ws_b = wb_b["Bulk_Employees"]
            ws_b.append(["ADD", "99002", "Bulk New", "IT", "", "IAM", "ESSL", "", "", "", "CMYKPY"])
            ws_b.append(["UPDATE", "99001", "Bulk Renamed", "IT", "Bulk ESSL", "IAM", "ESSL"])
            ws_b.append(["LEFT", "99002", "Bulk New", "", "", "", ""])
            wb_b.save(bulk_path)
            bulk_res = process_bulk_employee_file(str(bulk_path), self.policy, str(out_path))
            self.assertEqual(bulk_res["added"], 1)
            self.assertEqual(bulk_res["updated"], 1)
            self.assertEqual(bulk_res["left_marked"], 1)
            self.assertEqual(self.policy.custom_master["99002"][9], "CMYKPY")
            self.assertTrue(is_left_id("99002", self.policy))

            # Department time rule: 1062 is in "Account"; set Account to IN 10:30, Cut-off 10:45
            self.policy.dept_rules["Account"] = {"std_in": 10 * 60 + 30, "grace_upto": 10 * 60 + 45}
            d_mon = dt_mod.date(2026, 11, 2)
            st_ok, _, lu_ok = evaluate_day("1062", d_mon, 10 * 60 + 40, 19 * 60 + 30, 0, self.policy, set())
            self.assertEqual(st_ok, "P")
            self.assertEqual(lu_ok, 1)
            st_lm, _, _ = evaluate_day("1062", d_mon, 10 * 60 + 50, 19 * 60 + 30, 1, self.policy, set())
            self.assertEqual(st_lm, "LM")

            # Employee time rule overrides department rule: 1062 set to IN 11:00, Cut-off 11:15
            self.policy.emp_rules["1062"] = {"std_in": 11 * 60, "grace_upto": 11 * 60 + 15, "no_late": False}
            st_emp, _, _ = evaluate_day("1062", d_mon, 11 * 60 + 10, 20 * 60, 0, self.policy, set())
            self.assertEqual(st_emp, "P")
            # no_late=True prevents LM even at 12:00
            self.policy.emp_rules["1062"] = {"std_in": 11 * 60, "grace_upto": 11 * 60 + 15, "no_late": True}
            st_nolm, _, _ = evaluate_day("1062", d_mon, 12 * 60, 21 * 60, 0, self.policy, set())
            self.assertEqual(st_nolm, "P")

            # Custom status_colors applied to conditional formatting & cell fills
            self.policy.status_colors["A"] = "FFAAAA"
            generate_attendance(str(fj_path), str(out_path), "IAM", self.policy)
            wb_cf = openpyxl.load_workbook(out_path)
            ws_cf = wb_cf.active
            cf_colors = [
                rule.dxf.fill.start_color.rgb[-6:]
                for cf in ws_cf.conditional_formatting
                for rule in cf.rules
                if rule.formula and '"A"' in rule.formula[0] and rule.dxf and rule.dxf.fill
            ]
            wb_cf.close()
            self.assertIn("FFAAAA", cf_colors)

            # Bulk Leave / Override template + upload (WFH on 10,11 for 1060)
            lv_bulk = Path(tmp) / "bulk_leave.xlsx"
            download_bulk_leave_template(str(lv_bulk), default_mo=11, default_yr=2026, policy=self.policy)
            self.assertTrue(lv_bulk.exists())
            wb_l = openpyxl.load_workbook(lv_bulk)
            self.assertIn("Employee_List", wb_l.sheetnames)
            self.assertEqual(wb_l["Employee_List"].sheet_state, "hidden")
            ws_l = wb_l["Leave_Updates"]
            self.assertTrue(str(ws_l["A2"].value).startswith("=IF(B2=\"\""))
            dv_formulas = [dv.formula1 for dv in ws_l.data_validations.dataValidation]
            self.assertTrue(any("Employee_List!$A$2:$A$" in (f or "") for f in dv_formulas))
            ws_l.append(["1060", "Hitesh Deepak Chemburkar", "WFH", 11, 2026, "10-11", ""])
            wb_l.save(lv_bulk)
            lv_res = process_bulk_leave_file(str(lv_bulk), str(out_path), self.policy, 11, 2026)
            self.assertEqual(lv_res["updated_cells"], 2)
            self.assertEqual(lv_res["employees"], 1)

            # Fallback: Employee Name filled in Col B without cached formula in Col A
            lv_bulk_nm = Path(tmp) / "bulk_leave_name_only.xlsx"
            download_bulk_leave_template(str(lv_bulk_nm), default_mo=11, default_yr=2026, policy=self.policy)
            wb_ln = openpyxl.load_workbook(lv_bulk_nm)
            ws_ln = wb_ln["Leave_Updates"]
            ws_ln["A2"] = None
            ws_ln["B2"] = "Hitesh Deepak Chemburkar"
            ws_ln["C2"] = "L"
            ws_ln["F2"] = "12"
            wb_ln.save(lv_bulk_nm)
            lv_res_nm = process_bulk_leave_file(str(lv_bulk_nm), str(out_path), self.policy, 11, 2026)
            self.assertEqual(lv_res_nm["updated_cells"], 1)
            self.assertEqual(lv_res_nm["employees"], 1)

            # Export Master & LEFT in separate sheets
            exp_path = Path(tmp) / "Master_and_LEFT.xlsx"
            exp_res = export_master_and_left(str(exp_path), self.policy)
            self.assertGreater(exp_res["master_count"], 300)
            self.assertGreaterEqual(exp_res["left_count"], 80)
            wb_exp = openpyxl.load_workbook(exp_path)
            self.assertEqual(wb_exp.sheetnames, ["Master_Employees", "LEFT_Employees"])
            wb_exp.close()

            # Working-hours rules (type/emp) & email scan
            self.policy.emp_emails["1060"] = "hitesh@example.com"
            self.policy.type_rules["ESSL"] = {"full_day_mins": 480, "sat_wo_mode": "all_sat"}
            st_custom, _, _ = evaluate_day("1060", dt_mod.date(2026, 11, 2), 570, 1050, 0, self.policy, set())
            self.assertEqual(st_custom, "P")  # 09:30 -> 17:30 = 8h >= 480
            scan_res = scan_attendance_for_emails(str(out_path), self.policy, ["LM", "WFH"], day_from=1, day_to=30)
            self.assertTrue(any(r["emp_id"] == "1060" and r["email"] == "hitesh@example.com" for r in scan_res["rows"]))

            # SQLite DB import + multi-month proof query
            db_tmp = Path(tmp) / "test_att.db"
            imp = import_register_to_db(str(out_path), db_file=db_tmp)
            self.assertGreater(imp["records"], 0)
            months_parsed = parse_months_input("11/2026")
            self.assertEqual(months_parsed, [(2026, 11)])
            db_res = query_db_for_emails(months_parsed, self.policy, ["WFH", "LM"], day_from=1, day_to=30, db_file=db_tmp)
            self.assertTrue(any(r["emp_id"] == "1060" and r["proof_rows"] for r in db_res["rows"]))

            # Deviations: sync from attendance DB, add manual note, mark complete with timestamp
            sync_cnt = sync_deviations_from_attendance(2026, 11, ["WFH", "LM"], db_file=db_tmp)
            self.assertGreater(sync_cnt, 0)
            dev_id = add_deviation("1060", "1060", "Hitesh Deepak Chemburkar", "R & D", 2026, 11, "2026-11-18", "LM", "Client call", company="IAM", days_count=2.0, comp_off_days=1.0, db_file=db_tmp)
            update_deviation_note(dev_id, "Approved by manager", db_file=db_tmp)
            mark_deviations_complete([dev_id], complete=True, db_file=db_tmp)
            devs = list_deviations(2026, 11, completion_filter="Complete", company_filter="IAM", db_file=db_tmp)
            hit = [d for d in devs if d["id"] == dev_id]
            self.assertEqual(len(hit), 1)
            self.assertEqual(hit[0]["note"], "Approved by manager")
            self.assertEqual(hit[0]["days_count"], 2.0)
            self.assertEqual(hit[0]["comp_off_days"], 1.0)
            self.assertTrue(len(hit[0]["completed_at"]) >= 19)

    def test_multi_sheet_form_j_kiam_and_iesg(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fj_path = Path(tmp) / "FormJ_MultiSheet_Dec2026.xlsx"
            kiam_out = Path(tmp) / "Attendance_KIAM_Dec2026.xlsx"
            iesg_out = Path(tmp) / "Attendance_IESG_Dec2026.xlsx"

            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "Sheet1"
            ws2 = wb.create_sheet("Sheet2")
            ws3 = wb.create_sheet("Sheet3")

            for ws, emp_name, emp_id in (
                (ws1, "Akash Mohan Kumbhar", "1062"),       # IAM
                (ws2, "Mangesh Madhav Deshpande", "10002"), # IESG
                (ws3, "Akanksha Karpe", "1374"),            # KIAM
            ):
                ws["A1"] = "Month Ending : December 2026"
                ws["A3"] = "Sr No."
                ws["D3"] = "Employee Name"
                for d in range(1, 6):
                    ws.cell(row=3, column=5 + d, value=d)
                ws["D4"] = f"Name: {emp_name}"
                ws["D5"] = f"Emp Code: {emp_id}"
                ws["E5"] = "InTime"
                ws["E6"] = "OutTime"
                # Day 2 (Wed Dec 2, 2026): 09:20 - 18:10 -> P
                ws.cell(row=5, column=7, value=dt_mod.time(9, 20))
                ws.cell(row=6, column=7, value=dt_mod.time(18, 10))
            wb.save(fj_path)

            generate_attendance(str(fj_path), str(kiam_out), "KIAM", self.policy)
            wb_k = openpyxl.load_workbook(kiam_out, data_only=True)
            ws_k = wb_k.active
            k_statuses = {str(ws_k.cell(row=r, column=2).value): ws_k.cell(row=r, column=11).value for r in range(6, ws_k.max_row + 1)}
            wb_k.close()
            self.assertEqual(k_statuses.get("1374"), "P")

            generate_attendance(str(fj_path), str(iesg_out), "IESG", self.policy)
            wb_i = openpyxl.load_workbook(iesg_out, data_only=True)
            ws_i = wb_i.active
            i_statuses = {str(ws_i.cell(row=r, column=2).value): ws_i.cell(row=r, column=11).value for r in range(6, ws_i.max_row + 1)}
            wb_i.close()
            self.assertEqual(i_statuses.get("10002"), "P")

            # Also verify update_finalised_attendance reads Sheet2/Sheet3 (clear Day 2 first)
            wb_k_edit = openpyxl.load_workbook(kiam_out)
            ws_k_edit = wb_k_edit.active
            for r in range(6, ws_k_edit.max_row + 1):
                if str(ws_k_edit.cell(row=r, column=2).value) == "1374":
                    ws_k_edit.cell(row=r, column=11, value="")
                    break
            wb_k_edit.save(kiam_out)

            upd = update_finalised_attendance(str(fj_path), str(kiam_out), 1, 5, self.policy)
            self.assertGreater(upd["filled_blank"], 0)
            wb_k2 = openpyxl.load_workbook(kiam_out, data_only=True)
            ws_k2 = wb_k2.active
            k_statuses2 = {str(ws_k2.cell(row=r, column=2).value): ws_k2.cell(row=r, column=11).value for r in range(6, ws_k2.max_row + 1)}
            wb_k2.close()
            self.assertEqual(k_statuses2.get("1374"), "P")

            # Generating with company="ALL" creates 3 sheets: IAM, KIAM, IESG
            all_out = Path(tmp) / "Attendance_ALL_Dec2026.xlsx"
            generate_attendance(str(fj_path), str(all_out), "ALL", self.policy)
            wb_all = openpyxl.load_workbook(all_out, data_only=True)
            self.assertEqual(wb_all.sheetnames, ["IAM", "KIAM", "IESG"])
            iam_ids = {str(wb_all["IAM"].cell(row=r, column=2).value) for r in range(6, wb_all["IAM"].max_row + 1)}
            kiam_ids = {str(wb_all["KIAM"].cell(row=r, column=2).value) for r in range(6, wb_all["KIAM"].max_row + 1)}
            iesg_ids = {str(wb_all["IESG"].cell(row=r, column=2).value) for r in range(6, wb_all["IESG"].max_row + 1)}
            wb_all.close()
            self.assertIn("1062", iam_ids)
            self.assertIn("1374", kiam_ids)
            self.assertIn("10002", iesg_ids)
            self.assertNotIn("1374", iam_ids)
            self.assertNotIn("10002", iam_ids)

            # Multi-sheet load_sheet_employees_multi & apply_leave_or_override on KIAM & IESG
            multi_emps = load_sheet_employees_multi(str(all_out))
            kiam_entry = [e for e in multi_emps if e[2] == "1374"][0]
            iesg_entry = [e for e in multi_emps if e[2] == "10002"][0]
            self.assertEqual(kiam_entry[0], "KIAM")
            self.assertEqual(iesg_entry[0], "IESG")
            lv_multi = apply_leave_or_override(
                str(all_out),
                [(kiam_entry[0], kiam_entry[1]), (iesg_entry[0], iesg_entry[1])],
                "WFH", "3", "Multi-sheet WFH", self.policy, month=12, year=2026,
            )
            self.assertEqual(lv_multi["updated_cells"], 2)

            # Multi-sheet update_finalised_attendance on 3-sheet workbook (single-employee filter + Type mismatch sync)
            wb_all_edit = openpyxl.load_workbook(all_out)
            for sh_nm, eid_t in (("KIAM", "1374"), ("IESG", "10002")):
                ws_t = wb_all_edit[sh_nm]
                for rr in range(6, ws_t.max_row + 1):
                    if str(ws_t.cell(row=rr, column=2).value) == eid_t:
                        ws_t.cell(row=rr, column=11, value="")
                        if eid_t == "1374":
                            ws_t.cell(row=rr, column=7, value="EFSR")  # mismatch vs Master 'ESSL'
                        break
            wb_all_edit.save(all_out)
            upd_one = update_finalised_attendance(
                str(fj_path), str(all_out), 1, 5, self.policy, target_emp_ids={"1374"},
            )
            self.assertEqual(upd_one["updated"], 1)
            self.assertEqual(upd_one["filled_blank"], 1)
            self.assertEqual(upd_one["type_updated"], 1)
            wb_cl = openpyxl.load_workbook(all_out, data_only=True)
            self.assertIn("Change Log", wb_cl.sheetnames)
            cl_rows = list(wb_cl["Change Log"].iter_rows(min_row=2, values_only=True))
            self.assertTrue(any(str(r[3]) == "1374" and "Update Finalised" in str(r[2]) for r in cl_rows))
            self.assertTrue(any(str(r[3]) == "1374" and "Type mismatch corrected" in str(r[5]) for r in cl_rows))
            kiam_ws = wb_cl["KIAM"]
            r_1374 = next(rr for rr in range(6, kiam_ws.max_row + 1) if str(kiam_ws.cell(row=rr, column=2).value) == "1374")
            self.assertEqual(kiam_ws.cell(row=r_1374, column=7).value, "ESSL")
            wb_cl.close()
            upd_all = update_finalised_attendance(str(fj_path), str(all_out), 1, 5, self.policy)
            self.assertGreaterEqual(upd_all["filled_blank"], 1)

            # Verify rollback_finalised_backup restores *_backup.xlsx cleanly
            from attendance_engine import rollback_finalised_backup
            rb = rollback_finalised_backup(str(all_out))
            self.assertEqual(rb["restored_path"], str(all_out))
            wb_rb = openpyxl.load_workbook(all_out, data_only=True)
            iesg_ws = wb_rb["IESG"]
            r_10002 = next(rr for rr in range(6, iesg_ws.max_row + 1) if str(iesg_ws.cell(row=rr, column=2).value) == "10002")
            self.assertIsNone(iesg_ws.cell(row=r_10002, column=11).value)
            wb_rb.close()
            # Re-apply upd_all so remaining assertions have 10002 filled
            update_finalised_attendance(str(fj_path), str(all_out), 1, 5, self.policy)

            # Multi-sheet scan_attendance_for_emails finds WFH across KIAM & IESG
            scan_all = scan_attendance_for_emails(str(all_out), self.policy, ["WFH"], day_from=1, day_to=5)
            scanned_ids = {r["emp_id"] for r in scan_all["rows"]}
            self.assertIn("1374", scanned_ids)
            self.assertIn("10002", scanned_ids)

            # Multi-sheet update_employee_details & mark_employees_left on KIAM
            upd_emp = update_employee_details(
                "1374", "Akanksha Karpe", "Account", "Akanksha Karpe", "KIAM", "ESSL",
                self.policy, sheet_path=str(all_out),
            )
            self.assertEqual(upd_emp["updated_rows"], 1)
            mk_left = mark_employees_left([("1374", "Akanksha Karpe")], self.policy, sheet_path=str(all_out))
            self.assertEqual(mk_left["removed_rows"], 1)
            self.policy.custom_left_ids.pop("1374", None)


class TestEFSREngine(unittest.TestCase):
    def setUp(self) -> None:
        self.policy = PolicyConfig()
        # Add synthetic EFSR and ESSL+EFSR employees in custom_master (with Region and Scheme)
        self.policy.custom_master["9001"] = ("EFSR Worker", "Sales", "EFSR Worker", "9001", "EFSR", "IAM", "West", "", "", "CMYKPY")
        self.policy.custom_master["9002"] = ("Hybrid Worker", "Service", "Hybrid Worker", "9002", "ESSL+EFSR", "IAM", "North")

    def test_efsr_all_rules_and_hybrid_merge(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)

            # 1. Attendance Report (non-chronological date headers + planning/attendance rows)
            att_p = tdir / "Attendance_Report-Dec_2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([
                "ID", "Employee", "Reporting Manager", "Type",
                "03-Dec-2026 Auto", "03-Dec-2026 Actual", "03-Dec-2026 Task",
                "01-Dec-2026 Auto", "01-Dec-2026 Actual", "01-Dec-2026 Task",
                "02-Dec-2026 Auto", "02-Dec-2026 Actual", "02-Dec-2026 Task",
                "04-Dec-2026 Auto", "04-Dec-2026 Actual", "04-Dec-2026 Task",
                "05-Dec-2026 Auto", "05-Dec-2026 Actual", "05-Dec-2026 Task",
                "06-Dec-2026 Auto", "06-Dec-2026 Actual", "06-Dec-2026 Task",
            ])
            # EFSR Worker:
            # 01-Dec: P, alloc=2, perf=0 -> P-NT
            # 02-Dec: P, alloc=0, perf=0 -> P with NO_TASK_ALLOC_FILL
            # 03-Dec: CIN
            # 04-Dec: L_NA
            # 05-Dec: L
            # 06-Dec (Sunday WO): WO with tasks worked on
            ws.append([16, "EFSR Worker", "Mgr", "attendance", None, "CIN", 0, None, "P", 0, None, "P", 0, None, "L_NA", 0, None, "L", 0, None, "WO", 2])
            ws.append([16, "EFSR Worker", "Mgr", "planning", 1, None, None, 2, None, None, 0, None, None, 0, None, None, 0, None, None, 0, None, None])
            # Hybrid Worker: 01-Dec has Form J punch, 02-Dec has no Form J punch -> falls back to EFSR
            ws.append([17, "Hybrid Worker", "Mgr", "attendance", None, "A", 0, None, "A", 0, None, "P", 1, None, "A", 0, None, "A", 0, None, "WO", 0])
            ws.append([17, "Hybrid Worker", "Mgr", "planning", 0, None, None, 0, None, None, 1, None, None, 0, None, None, 0, None, None, 0, None, None])
            wb.save(att_p)

            # 2. Check-in / Check-out Transactions (with real employee_id bridge)
            ci_p = tdir / "User-wise_Check-in_Check-out_Transactions.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["employee_id", "name", "actual_status", ".name", "aas.actual_status", "attendance_date", "check_in_time", "check_out_time", "duration", "reporting_manager"])
            ws.append(["9001", "EFSR Worker", "P", "EFSR", "P", "2026-12-01", "09:30:00", "18:30:00", "09:00:00", "Mgr"])
            ws.append(["9001", "EFSR Worker", "P", "EFSR", "P", "2026-12-02", "09:40:00", "18:30:00", "08:50:00", "Mgr"])
            ws.append(["9001", "EFSR Worker", "CIN", "EFSR", "CIN", "2026-12-03", "09:45:00", "", "", "Mgr"])
            ws.append(["9002", "Hybrid Worker", "P", "EFSR", "P", "2026-12-02", "09:15:00", "18:05:00", "08:50:00", "Mgr"])
            wb.save(ci_p)

            # 3. Tasks Worked on
            tk_p = tdir / "User-wise_Tasks_Worked_on.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["worked_by", "assigned_by", "reporting_manager", "worked_on_date", "task_name", "task_type_no", "m_task_status", "m_task_type", "remark", "store_name", "store_code", "brand_name", "client_name", "STATE", "CITY"])
            ws.append(["EFSR Worker", "Mgr", "Mgr", "2026-12-06", "Store Audit", "T1", "Completed", "Visit", "Urgent", "Reliance Mart", "S1", "B1", "C1", "MH", "Mumbai"])
            ws.append(["EFSR Worker", "Mgr", "Mgr", "2026-12-06", "Stock Check", "T2", "Completed", "Visit", "", "DMart", "S2", "B2", "C2", "MH", "Mumbai"])
            wb.save(tk_p)

            # 4. Leave Approval
            lv_p = tdir / "HR_-_Leave_Approval.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["employee_name", "approval_request_date", "leave_applied_date", "approved_date", "start_time", "end_time", "attendance_type", "approval_status", "remark", "reason", "manager_name"])
            ws.append(["EFSR Worker", "2026-12-03", "2026-12-04", "", "", "", "L", "PENDING", "Waiting", "Family function", "Mgr"])
            ws.append(["EFSR Worker", "2026-12-04", "2026-12-05", "2026-12-04", "", "", "L", "APPROVED", "Ok", "Medical", "Mgr"])
            wb.save(lv_p)

            # 5. Distance Travelled (>160 km => +0.5 & Outstation; <160 km => +1.0)
            ds_p = tdir / "HR_-_Distance_Travelled_by_Employees.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["user_name", "date", "total_distance"])
            ws.append(["EFSR Worker", "2026-12-01", "185.140 km"])
            ws.append(["EFSR Worker", "2026-12-02", "110.500 km"])
            wb.save(ds_p)

            # Form J with punch only for Hybrid Worker on 01-Dec-2026
            fj_p = tdir / "FormJ_Dec2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Month Ending : December 2026"
            ws["A3"] = "Sr No."
            ws["D3"] = "Employee Name"
            for d in range(1, 7):
                ws.cell(row=3, column=5 + d, value=d)
            ws["D4"] = "Name: Hybrid Worker"
            ws["D5"] = "Emp Code: 9002"
            ws["E5"] = "InTime"
            ws["E6"] = "OutTime"
            ws.cell(row=5, column=6, value=dt_mod.time(9, 20))
            ws.cell(row=6, column=6, value=dt_mod.time(18, 30))
            wb.save(fj_p)

            out_p = tdir / "Attendance_EFSR_Test.xlsx"
            res = generate_attendance(
                str(fj_p), str(out_p), "IAM", self.policy,
                efsr_paths={
                    "attendance": str(att_p),
                    "checkin": str(ci_p),
                    "tasks": str(tk_p),
                    "leave": str(lv_p),
                    "distance": str(ds_p),
                },
                till_current_date=True,
                as_of_date=dt_mod.date(2026, 12, 6),
            )
            self.assertGreaterEqual(res["employees"], 2)

            wb_out = openpyxl.load_workbook(out_p)
            ws_out = wb_out.active
            rows_by_id = {}
            for r in range(6, ws_out.max_row + 1):
                eid = str(ws_out.cell(row=r, column=2).value or "").strip()
                if eid:
                    rows_by_id[eid] = r

            self.assertIn("9001", rows_by_id)
            self.assertIn("9002", rows_by_id)
            r1 = rows_by_id["9001"]
            r2 = rows_by_id["9002"]

            self.assertEqual(ws_out.cell(row=4, column=8).value, "Region")
            self.assertEqual(ws_out.cell(row=r1, column=8).value, "West")
            self.assertEqual(ws_out.cell(row=r2, column=8).value, "North")
            self.assertEqual(ws_out.cell(row=4, column=9).value, "Scheme")
            self.assertEqual(ws_out.cell(row=r1, column=9).value, "CMYKPY")
            self.assertEqual(ws_out.cell(row=r2, column=9).value or "", "")

            # Day 1 (col 10): P-NT + Outstation at top left of comment
            c1 = ws_out.cell(row=r1, column=10)
            self.assertEqual(c1.value, "P-NT")
            self.assertIn("No task check in and out found", c1.comment.text)
            self.assertTrue(c1.comment.text.splitlines()[0].startswith("Outstation"))

            # Day 2 (col 11): P (normal day) with NO_TASK_ALLOC_FILL -> no comment on normal P day
            c2 = ws_out.cell(row=r1, column=11)
            self.assertEqual(c2.value, "P")
            self.assertEqual(c2.fill.start_color.rgb[-6:], "D9E1F2")
            self.assertIsNone(c2.comment)

            # Day 3 (col 12): CIN with check-in time & Check out missing
            c3 = ws_out.cell(row=r1, column=12)
            self.assertEqual(c3.value, "CIN")
            self.assertIn("Check out missing", c3.comment.text)
            self.assertIn("09:45:00", c3.comment.text)

            # Day 4 (col 13): L_NA pending comment
            c4 = ws_out.cell(row=r1, column=13)
            self.assertEqual(c4.value, "L_NA")
            self.assertIn("Leave approval pending", c4.comment.text)
            self.assertIn("Family function", c4.comment.text)

            # Day 5 (col 14): L approved leave comment
            c5 = ws_out.cell(row=r1, column=14)
            self.assertEqual(c5.value, "L")
            self.assertIn("EFSR Approved Leave", c5.comment.text)
            self.assertIn("Medical", c5.comment.text)

            # Day 6 (col 15): WO with all tasks in comment
            c6 = ws_out.cell(row=r1, column=15)
            self.assertEqual(c6.value, "WO")
            self.assertIn("WO/PH Tasks:", c6.comment.text)
            self.assertIn("Store Audit", c6.comment.text)
            self.assertIn("Stock Check", c6.comment.text)

            # Summary columns: Outstation Days = 1, Extra Days = 1.5 (0.5 + 1.0)
            hdrs = [ws_out.cell(row=4, column=c).value for c in range(1, ws_out.max_column + 1)]
            col_outstation = hdrs.index("Outstation Days") + 1
            col_extra = hdrs.index("Extra Days") + 1
            self.assertEqual(ws_out.cell(row=r1, column=col_outstation).value, 1)
            self.assertEqual(ws_out.cell(row=r1, column=col_extra).value, 1.5)

            # Hybrid Worker: Day 1 (col 10) uses Form J ("P"), Day 2 (col 11) uses EFSR ("P")
            self.assertEqual(ws_out.cell(row=r2, column=10).value, "P")
            self.assertEqual(ws_out.cell(row=r2, column=11).value, "P")

            # Till current date (Dec 6): Day 7 (col 16) must remain blank
            self.assertIsNone(ws_out.cell(row=r1, column=16).value)
            self.assertIsNone(ws_out.cell(row=r2, column=16).value)

            # Update Finalised with EFSR + till_current_date=True (as_of_date=Dec 6):
            # clear Day 1 & Day 2 for 9001 and Day 2 for 9002, then run update_finalised_attendance
            wb_upd = openpyxl.load_workbook(out_p)
            ws_upd = wb_upd.active
            ws_upd.cell(row=r1, column=10, value="")
            ws_upd.cell(row=r1, column=11, value="")
            ws_upd.cell(row=r1, column=16, value="")
            ws_upd.cell(row=r2, column=11, value="")
            wb_upd.save(out_p)

            upd_res = update_finalised_attendance(
                str(fj_p), str(out_p), 1, 31, self.policy, month=12, year=2026,
                efsr_paths={
                    "attendance": str(att_p),
                    "checkin": str(ci_p),
                    "tasks": str(tk_p),
                    "leave": str(lv_p),
                    "distance": str(ds_p),
                },
                till_current_date=True,
                as_of_date=dt_mod.date(2026, 12, 6),
            )
            self.assertGreaterEqual(upd_res["filled_blank"], 3)

            wb_chk = openpyxl.load_workbook(out_p)
            ws_chk = wb_chk.active
            self.assertEqual(ws_chk.cell(row=r1, column=10).value, "P-NT")
            self.assertEqual(ws_chk.cell(row=r1, column=11).value, "P")
            self.assertIsNone(ws_chk.cell(row=r1, column=11).comment)
            self.assertEqual(ws_chk.cell(row=r2, column=11).value, "P")
            self.assertIsNone(ws_chk.cell(row=r1, column=16).value)

            # Verify Region & Scheme persisted to SQLite attendance_records & master_employees
            db_tmp = tdir / "region_test.db"
            from attendance_db import get_connection
            from attendance_engine import sync_master_to_db
            sync_master_to_db(self.policy, db_file=db_tmp)
            import_register_to_db(str(out_p), db_file=db_tmp)
            conn = get_connection(db_tmp)
            try:
                m_reg = conn.execute("SELECT region, scheme FROM master_employees WHERE emp_id='9001'").fetchone()
                a_reg = conn.execute("SELECT DISTINCT region, scheme FROM attendance_records WHERE emp_id='9001'").fetchone()
                self.assertEqual((m_reg[0], m_reg[1]), ("West", "CMYKPY"))
                self.assertEqual((a_reg[0], a_reg[1]), ("West", "CMYKPY"))
            finally:
                conn.close()

    def test_efsr_sandwich_leave_across_wo_and_no_wo_comment_when_not_working(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            att_p = tdir / "Attendance_Report-Dec_2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([
                "ID", "Employee", "Reporting Manager", "Type",
                "05-Dec-2026 Auto", "05-Dec-2026 Actual", "05-Dec-2026 Task",
                "06-Dec-2026 Auto", "06-Dec-2026 Actual", "06-Dec-2026 Task",
                "07-Dec-2026 Auto", "07-Dec-2026 Actual", "07-Dec-2026 Task",
            ])
            # 05-Dec (Sat): L, 06-Dec (Sun WO): WO (not working), 07-Dec (Mon): L -> 06-Dec must sandwich to L
            # Also 04-Dec (Fri): QD -> must be treated as HD
            ws.append([16, "EFSR Worker", "Mgr", "attendance", None, "L", 0, None, "WO", 0, None, "L", 0])
            ws.append([16, "EFSR Worker", "Mgr", "planning", 0, None, None, 0, None, None, 0, None, None])
            # Hybrid Worker: 05-Dec QD (-> HD), 06-Dec WO (not working, even with distance row), 07-Dec P -> WO stays WO with NO comment
            ws.append([17, "Hybrid Worker", "Mgr", "attendance", None, "QD", 1, None, "WO", 0, None, "P", 1])
            ws.append([17, "Hybrid Worker", "Mgr", "planning", 1, None, None, 0, None, None, 1, None, None])
            wb.save(att_p)

            ds_p = tdir / "HR_-_Distance_Travelled_by_Employees.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["user_name", "date", "total_distance"])
            ws.append(["Hybrid Worker", "2026-12-06", "50.000 km"])
            wb.save(ds_p)

            out_p = tdir / "Attendance_Sandwich_Test.xlsx"
            generate_attendance(
                "", str(out_p), "IAM", self.policy,
                efsr_paths={"attendance": str(att_p), "distance": str(ds_p)},
                till_current_date=True,
                as_of_date=dt_mod.date(2026, 12, 7),
            )
            wb_out = openpyxl.load_workbook(out_p)
            ws_out = wb_out.active
            rows_by_id = {
                str(ws_out.cell(row=r, column=2).value or "").strip(): r
                for r in range(6, ws_out.max_row + 1)
            }
            r1 = rows_by_id["9001"]
            r2 = rows_by_id["9002"]

            # Day 6 (col 15) for 9001 sandwiched to L
            c_sand = ws_out.cell(row=r1, column=15)
            self.assertEqual(c_sand.value, "L")
            self.assertIn("Sandwich policy", c_sand.comment.text)

            # Day 5 (col 14) for 9002 had Actual=QD -> must become HD
            self.assertEqual(ws_out.cell(row=r2, column=14).value, "HD")

            # Day 6 (col 15) for 9002 not working on WO -> stays WO and has NO comment
            c_wo = ws_out.cell(row=r2, column=15)
            self.assertEqual(c_wo.value, "WO")
            self.assertIsNone(c_wo.comment)

    def test_efsr_first_last_name_matching(self) -> None:
        from efsr_engine import load_efsr_dataset

        self.policy.custom_master["1232"] = (
            "Salman Abu Mulla", "Service & Support", "Salman Abu Mulla", "1232", "EFSR", "IAM",
        )
        with tempfile.TemporaryDirectory() as tmp:
            att_p = Path(tmp) / "Attendance_Report-Dec_2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["ID", "Employee", "Reporting Manager", "Type", "01-Dec-2026 Auto", "01-Dec-2026 Actual", "01-Dec-2026 Task"])
            ws.append(["117", "Salman Mulla", "Pushpesh Mishara", "attendance", "P", "P", "1"])
            ws.append(["117", "Salman Mulla", "", "planning", "1", "1", "0"])
            wb.save(att_p)

            ds = load_efsr_dataset({"attendance": str(att_p)}, self.policy.custom_master)
            emp = ds.get_emp("1232", "Salman Abu Mulla", "Salman Abu Mulla")
            self.assertIsNotNone(emp)
            self.assertEqual(emp.emp_key, "1232")
            self.assertIn(dt_mod.date(2026, 12, 1), emp.days)

    def test_essl_efsr_combined_first_in_last_out(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            # Form J: Day 1 = 11:35-20:37, Day 2 = 08:58-14:56
            fj_p = tdir / "FormJ_Dec2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Month Ending : December 2026"
            ws["A3"] = "Sr No."
            ws["D3"] = "Employee Name"
            for d in range(1, 3):
                ws.cell(row=3, column=5 + d, value=d)
            ws["D4"] = "Name: Hybrid Worker"
            ws["D5"] = "Emp Code: 9002"
            ws["E5"] = "InTime"
            ws["E6"] = "OutTime"
            ws.cell(row=5, column=6, value=dt_mod.time(11, 35))
            ws.cell(row=6, column=6, value=dt_mod.time(20, 37))
            ws.cell(row=5, column=7, value=dt_mod.time(8, 58))
            ws.cell(row=6, column=7, value=dt_mod.time(14, 56))
            wb.save(fj_p)

            # EFSR Check-in/Out: Day 1 = 08:57-11:34, Day 2 = 14:57-19:33
            ci_p = tdir / "Checkin.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["employee_id", "name", "attendance_date", "check_in_time", "check_out_time"])
            ws.append(["9002", "Hybrid Worker", "2026-12-01", "08:57:33", "11:34:50"])
            ws.append(["9002", "Hybrid Worker", "2026-12-02", "14:57:37", "19:33:17"])
            wb.save(ci_p)

            out_p = tdir / "Combined_Out.xlsx"
            generate_attendance(
                str(fj_p), str(out_p), "IAM", self.policy,
                efsr_paths={"checkin": str(ci_p)},
                till_current_date=True,
                as_of_date=dt_mod.date(2026, 12, 2),
            )
            wb_out = openpyxl.load_workbook(out_p, data_only=True)
            ws_out = wb_out.active
            r2 = next(
                r for r in range(6, ws_out.max_row + 1)
                if str(ws_out.cell(row=r, column=2).value or "").strip() == "9002"
            )
            self.assertEqual(ws_out.cell(row=r2, column=10).value, "P")
            self.assertEqual(ws_out.cell(row=r2, column=11).value, "P")
            wb_out.close()


class TestCompOffRegister(unittest.TestCase):
    def setUp(self) -> None:
        self.policy = PolicyConfig()

    def test_comp_off_expiry_import_auto_utilise_and_export(self) -> None:
        from attendance_db import add_comp_off, get_comp_off_summary, list_comp_offs
        from attendance_engine import (
            auto_utilise_comp_offs,
            export_comp_off_report,
            import_comp_off_excel,
        )

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            db_tmp = tdir / "co_test.db"

            # 1. Manual Comp-OFF with automatic 90-day expiry:
            # Grant 1: 2026-08-01 (expires 2026-10-30 -> Expired by Dec 2026!)
            add_comp_off("1062", "1062", "IAM", "Akash Mohan Kumbhar", "2026-08-01", 1.0, db_file=db_tmp)
            # Grant 2: 2026-11-10 (expires 2027-02-08 -> Active in Dec 2026!)
            add_comp_off("1062", "1062", "IAM", "Akash Mohan Kumbhar", "2026-11-10", 1.5, db_file=db_tmp)

            # 2. Import from Excel (matching Sheet2 schema + Excel serial date)
            imp_p = tdir / "CO_Import.xlsx"
            wb_i = openpyxl.Workbook()
            ws_i = wb_i.active
            ws_i.append([
                "SR. NO.", "EMP ID", "COMPANY", "EMPLOYEE NAME", "EARN DATE", "EXPIRY DATE",
                "EARN QTY", "FD/HD USED DATE - A", "HD USED DATE - B", "USED QTY", "AVAILABLE QTY", "STATUS",
            ])
            ws_i.append([1, "1374", "KIAM", "Akanksha Karpe", "11/15/2026", "2/13/2027", 1.0, "", "", 0.0, 1.0, "Active"])
            ws_i.append([2, "1374", "KIAM", "Akanksha Karpe", "11/12/2026", "2/10/2027", 1.0, 46339, "", 1.0, 0.0, "Used"])
            wb_i.save(imp_p)

            imp_res = import_comp_off_excel(str(imp_p), self.policy, db_file=db_tmp)
            self.assertEqual(imp_res["imported"], 2)

            # 3. Create a Finalised Attendance sheet with A and HD for 1062, and A for 1374
            fin_p = tdir / "Finalised_Dec2026.xlsx"
            wb_f = openpyxl.Workbook()
            ws_f = wb_f.active
            ws_f.title = "IAM"
            ws_f["A1"] = "ATTENDANCE REGISTER - IAM - DECEMBER 2026"
            headers = ["Sr No", "Emp ID", "Department", "MIS Name", "ESSL Name", "Company", "Type", "Region"]
            for idx, h in enumerate(headers, start=1):
                ws_f.cell(row=4, column=idx, value=h)
            for d in range(1, 32):
                ws_f.cell(row=4, column=8 + d, value=d)
            ws_f.cell(row=4, column=40, value="P")
            ws_f.cell(row=6, column=1, value=1)
            ws_f.cell(row=6, column=2, value="1062")
            ws_f.cell(row=6, column=4, value="Akash Mohan Kumbhar")
            ws_f.cell(row=6, column=9, value="A")   # Dec 1 -> consumes 1.0 (CO)
            ws_f.cell(row=6, column=10, value="A")  # Dec 2 -> consumes remaining 0.5 (COHD)
            ws_f.cell(row=6, column=11, value="P")

            ws_k = wb_f.create_sheet("KIAM")
            ws_k["A1"] = "ATTENDANCE REGISTER - KIAM - DECEMBER 2026"
            for idx, h in enumerate(headers, start=1):
                ws_k.cell(row=4, column=idx, value=h)
            for d in range(1, 32):
                ws_k.cell(row=4, column=8 + d, value=d)
            ws_k.cell(row=4, column=40, value="P")
            ws_k.cell(row=6, column=1, value=1)
            ws_k.cell(row=6, column=2, value="1374")
            ws_k.cell(row=6, column=4, value="Akanksha Karpe")
            ws_k.cell(row=6, column=9, value="HD")  # Dec 1 -> consumes 0.5 (CO)
            wb_f.save(fin_p)

            # 4. Auto-utilise as of 2026-12-05
            res_u = auto_utilise_comp_offs(
                str(fin_p), self.policy, ref_date="2026-12-05", db_file=db_tmp,
            )
            self.assertEqual(res_u["cells_updated"], 3)
            self.assertEqual(res_u["qty_consumed"], 2.0)

            wb_chk = openpyxl.load_workbook(fin_p)
            self.assertEqual(wb_chk["IAM"].cell(row=6, column=9).value, "CO")
            self.assertIn("Comp-Off utilised", wb_chk["IAM"].cell(row=6, column=9).comment.text)
            self.assertEqual(wb_chk["IAM"].cell(row=6, column=10).value, "COHD")
            self.assertEqual(wb_chk["KIAM"].cell(row=6, column=9).value, "CO")
            self.assertIn("Change Log", wb_chk.sheetnames)
            cl_co = list(wb_chk["Change Log"].iter_rows(min_row=2, values_only=True))
            self.assertTrue(any("Comp-OFF" in str(r[2]) and str(r[3]) == "1062" for r in cl_co))

            # Verify 1062's Aug 1 grant is Expired (untouched), Nov 10 grant is Used (1.5 consumed)
            rows_1062 = list_comp_offs(emp_id="1062", ref_date="2026-12-05", db_file=db_tmp)
            by_ed = {r["earn_date"]: r for r in rows_1062}
            self.assertEqual(by_ed["2026-08-01"]["status"], "Expired")
            self.assertEqual(by_ed["2026-11-10"]["status"], "Used")
            self.assertEqual(by_ed["2026-11-10"]["used_date_a"], "2026-12-01")
            self.assertEqual(by_ed["2026-11-10"]["used_date_b"], "2026-12-02")

            # 5. Export report & verify Employee_Summary (Allocated vs Consumed/Pending/Expired)
            rep_p = tdir / "Comp_Off_Report.xlsx"
            exp_res = export_comp_off_report(str(rep_p), ref_date="2026-12-05", db_file=db_tmp)
            self.assertEqual(exp_res["records"], 4)
            self.assertEqual(exp_res["total_allocated"], 4.5)
            self.assertEqual(exp_res["consumed"], 3.0)   # 1.5 (1062) + 1.0 pre-used + 0.5 (1374)
            self.assertEqual(exp_res["pending"], 0.5)    # 0.5 left on 1374
            self.assertEqual(exp_res["expired"], 1.0)    # 1.0 expired on 1062

            wb_rep = openpyxl.load_workbook(rep_p)
            self.assertEqual(wb_rep.sheetnames, ["Comp_Off_Register", "Employee_Summary"])

            # 6. Month/Year filter & Individual Employee CO Register download
            ind_p = tdir / "Comp_Off_1374_Nov2026.xlsx"
            ind_res = export_comp_off_report(
                str(ind_p), emp_id="1374", month=11, year=2026, ref_date="2026-12-05", db_file=db_tmp,
            )
            self.assertEqual(ind_res["records"], 2)
            self.assertEqual(ind_res["employees"], 1)
            self.assertEqual(ind_res["total_allocated"], 2.0)
            self.assertEqual(ind_res["consumed"], 1.5)
            self.assertEqual(ind_res["pending"], 0.5)

            # 7. Sandwich WO/PH must NOT consume CO; WFH/LWP/L must be eligible; selected_dates respected
            from openpyxl.comments import Comment
            from attendance_engine import (
                download_bulk_employee_template,
                merged_master,
                process_bulk_employee_file,
                scan_pending_comp_off_targets,
            )

            add_comp_off("1062", "1062", "IAM", "Akash Mohan Kumbhar", "2026-11-20", 1.0, db_file=db_tmp)
            wb_s = openpyxl.load_workbook(fin_p)
            ws_s = wb_s["IAM"]
            # Dec 6 (col 14) is Sunday WO sandwiched to L -> must NOT be eligible for CO!
            c_sand = ws_s.cell(row=6, column=14, value="L")
            c_sand.comment = Comment("EFSR Approved Leave (Sandwich policy)", "AttendanceGen")
            # Dec 7 (col 15) is WFH -> MUST be eligible for CO
            ws_s.cell(row=6, column=15, value="WFH")
            wb_s.save(fin_p)

            targets = scan_pending_comp_off_targets(str(fin_p), self.policy, ref_date="2026-12-08", db_file=db_tmp)
            target_dates_1062 = [t["att_date"] for t in targets if t["emp_id"] == "1062"]
            self.assertNotIn("2026-12-06", target_dates_1062)
            self.assertIn("2026-12-07", target_dates_1062)

            auto_utilise_comp_offs(
                str(fin_p), self.policy, include_leave=True, ref_date="2026-12-08",
                selected_dates={("1062", "2026-12-07")}, db_file=db_tmp,
            )
            wb_s2 = openpyxl.load_workbook(fin_p)
            self.assertEqual(wb_s2["IAM"].cell(row=6, column=14).value, "L")   # Sandwich WO untouched
            self.assertEqual(wb_s2["IAM"].cell(row=6, column=15).value, "CO")  # Selected WFH -> CO

            # 8. Bulk employee template & upload with Base Location, Type (EFSR), CO Applicable = Yes
            blk_p = tdir / "Bulk_Emp.xlsx"
            download_bulk_employee_template(str(blk_p))
            wb_b = openpyxl.load_workbook(blk_p)
            ws_b = wb_b["Bulk_Employees"]
            ws_b.append(["ADD", "9901", "Bulk CO User", "Sales", "Bulk CO User", "KIAM", "ESSL+EFSR", "West", "Pune", "Yes", "b@x.com"])
            wb_b.save(blk_p)
            process_bulk_employee_file(str(blk_p), self.policy)
            m9901 = merged_master(self.policy)["9901"]
            self.assertEqual(m9901[4], "ESSL+EFSR")
            self.assertEqual(m9901[6], "West")
            self.assertEqual(m9901[7], "Pune")
            self.assertEqual(m9901[8], "Yes")

    def test_version_switch_data_preservation_and_backup(self) -> None:
        import json
        from attendance_db import get_connection
        from attendance_engine import merged_master, restore_master_extra_from_db, sync_master_to_db
        from config_store import load_config, save_config
        from version import APP_VERSION

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            cfg_p = tdir / "config.json"
            db_p = tdir / "attendance.db"

            # Simulate an old version config.json (6-tuple custom_master + legacy extra key)
            old_cfg = {
                "std_in": 575,
                "custom_master": {"9955": ["Old Emp", "Sales", "Old Emp", "9955", "EFSR", "KIAM"]},
                "legacy_custom_flag": "keep_me",
            }
            cfg_p.write_text(json.dumps(old_cfg), encoding="utf-8")

            loaded = load_config(cfg_file=cfg_p)
            self.assertEqual(loaded.std_in, 575)
            self.assertIn("9955", loaded.custom_master)

            # Simulate an existing DB from an older version before v2.9 opens it
            conn_old = get_connection(db_p)
            conn_old.close()

            # Upgrade in v2.9 with Region/Base Location/CO Applicable and sync to DB
            loaded.custom_master["9955"] = (
                "Old Emp", "Sales", "Old Emp", "9955", "EFSR", "KIAM", "West", "Pune", "Yes"
            )
            save_config(loaded, cfg_file=cfg_p)
            sync_master_to_db(loaded, db_file=db_p)

            # Verify pre-version backup was created for config and DB
            self.assertTrue((tdir / "backups" / f"config_pre_v{APP_VERSION}.json").exists())
            self.assertTrue((tdir / "backups" / f"attendance_pre_v{APP_VERSION}.db").exists())

            # Verify legacy unknown JSON key is preserved across save
            saved_json = json.loads(cfg_p.read_text(encoding="utf-8"))
            self.assertEqual(saved_json.get("legacy_custom_flag"), "keep_me")

            # Simulate switching back to an older version that overwrites custom_master with 6-tuple
            saved_json["custom_master"]["9955"] = ["Old Emp", "Sales", "Old Emp", "9955", "EFSR", "KIAM"]
            cfg_p.write_text(json.dumps(saved_json), encoding="utf-8")

            reopened = load_config(cfg_file=cfg_p)
            restored_cnt = restore_master_extra_from_db(reopened, db_file=db_p)
            self.assertEqual(restored_cnt, 1)
            rec = merged_master(reopened)["9955"]
            self.assertEqual((rec[6], rec[7], rec[8]), ("West", "Pune", "Yes"))

    def test_preflight_payroll_summary_and_co_rollback(self) -> None:
        from attendance_db import add_comp_off, list_comp_offs
        from attendance_engine import (
            auto_utilise_comp_offs,
            generate_payroll_summary,
            list_backup_snapshots,
            rollback_finalised_backup,
            run_preflight_check,
        )

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            db_tmp = tdir / "pf_co.db"

            # 1. Pre-flight check detects month mismatch & unmatched EFSR name
            fj_p = tdir / "FormJ_Nov2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Month Ending : November 2026"
            ws["A3"] = "Sr No."
            ws["D3"] = "Employee Name"
            ws.cell(row=3, column=6, value=1)
            ws["D4"] = "Name: Akash Mohan Kumbhar"
            ws["D5"] = "Emp Code: 1062"
            ws["E5"] = "InTime"
            ws["E6"] = "OutTime"
            ws.cell(row=5, column=6, value=dt_mod.time(9, 25))
            ws.cell(row=6, column=6, value=dt_mod.time(18, 10))
            wb.save(fj_p)

            att_p = tdir / "Attendance_Report-Dec_2026.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["ID", "Employee", "Reporting Manager", "Type", "01-Dec-2026 Auto", "01-Dec-2026 Actual", "01-Dec-2026 Task"])
            ws.append(["888", "Unknown Ghost Person", "", "attendance", "P", "P", "1"])
            wb.save(att_p)

            pf = run_preflight_check(str(fj_p), {"attendance": str(att_p)}, self.policy, month=11, year=2026)
            self.assertEqual(pf["fj_ym"], (2026, 11))
            self.assertEqual(pf["ef_ym"], (2026, 12))
            self.assertIn("Unknown Ghost Person", pf["unmatched_efsr"])
            self.assertGreaterEqual(len(pf["warnings"]), 2)

            # 2. Payroll summary + Multi-step CO DB rollback
            out_p = tdir / "Finalised_Nov2026.xlsx"
            generate_attendance(str(fj_p), str(out_p), "IAM", self.policy)

            # Force day 2 of 1062 to A so CO can consume it
            wb_e = openpyxl.load_workbook(out_p)
            ws_e = wb_e.active
            r_1062 = next(r for r in range(6, ws_e.max_row + 1) if str(ws_e.cell(row=r, column=2).value) == "1062")
            ws_e.cell(row=r_1062, column=11, value="A")
            wb_e.save(out_p)

            pay_xl = tdir / "Payroll_Summary.xlsx"
            pay_res = generate_payroll_summary(str(out_p), out_path=str(pay_xl))
            self.assertGreaterEqual(pay_res["employees"], 1)
            self.assertIn("IAM", pay_res["companies"])
            self.assertTrue(pay_xl.exists())

            add_comp_off("1062", "1062", "IAM", "Akash Mohan Kumbhar", "2026-11-01", 1.0, db_file=db_tmp)
            auto_utilise_comp_offs(
                str(out_p), self.policy, day_from=2, day_to=2, ref_date="2026-11-10", db_file=db_tmp,
            )
            self.assertEqual(list_comp_offs(emp_id="1062", db_file=db_tmp)[0]["available_qty"], 0.0)

            snaps = list_backup_snapshots(str(out_p))
            self.assertGreaterEqual(len(snaps), 1)
            rb = rollback_finalised_backup(str(out_p), snapshot_path=snaps[0]["path"], db_file=db_tmp)
            self.assertTrue(rb["co_restored"])
            self.assertEqual(list_comp_offs(emp_id="1062", db_file=db_tmp)[0]["available_qty"], 1.0)
            wb_after = openpyxl.load_workbook(out_p, data_only=True)
            self.assertEqual(wb_after.active.cell(row=r_1062, column=11).value, "A")
            wb_after.close()

            # 3. v3.0 features: Month Lock, DB zip backup/restore, Email log, Auto-close deviations, Expiry alert, Statement
            from attendance_db import (
                add_deviation,
                auto_close_matching_deviations,
                export_db_bundle,
                get_comp_off_summary,
                import_db_bundle,
                is_month_locked,
                list_deviations,
                list_sent_emails,
                lock_month,
                log_sent_email,
                unlock_month,
            )
            from attendance_engine import export_employee_statement

            lock_month(2026, 11, locked_by="Tester", note="Payroll closed", db_file=db_tmp)
            self.assertIsNotNone(is_month_locked(2026, 11, db_file=db_tmp))
            with self.assertRaises(ValueError):
                auto_utilise_comp_offs(str(out_p), self.policy, day_from=2, day_to=2, db_file=db_tmp)
            self.assertTrue(unlock_month(2026, 11, db_file=db_tmp))
            self.assertIsNone(is_month_locked(2026, 11, db_file=db_tmp))

            add_deviation(
                emp_id="1062", raw_emp_id="1062", emp_name="Akash Mohan Kumbhar", dept="",
                year=2026, month=11, att_date="2026-11-02", status="A",
                note="Absent", company="IAM", db_file=db_tmp,
            )
            closed = auto_close_matching_deviations("1062", ["2026-11-02"], "Resolved via CO", db_file=db_tmp)
            self.assertEqual(closed, 1)
            self.assertEqual(list_deviations(2026, 11, db_file=db_tmp)[0]["completion_status"], "Complete")

            log_sent_email(2026, 11, "1062", "Akash Mohan Kumbhar", "a@b.com", "A", "Alert", "smtp", db_file=db_tmp)
            self.assertEqual(len(list_sent_emails(2026, 11, db_file=db_tmp)), 1)

            # Expiring <=15d check (earn 2026-11-01 -> exp 2027-01-30; ref 2027-01-20 is within 10d)
            exp_soon = list_comp_offs(status_filter="Expiring <=15d", ref_date="2027-01-20", db_file=db_tmp)
            self.assertEqual(len(exp_soon), 1)
            summ_soon = get_comp_off_summary(ref_date="2027-01-20", db_file=db_tmp)
            self.assertEqual(summ_soon[0]["expiring_soon"], 1.0)

            stmt_p = tdir / "Statement_1062.xlsx"
            export_employee_statement(str(out_p), "1062", str(stmt_p), policy=self.policy, db_file=db_tmp)
            self.assertTrue(stmt_p.exists())

            zip_p = tdir / "db_backup.zip"
            cfg_tmp = tdir / "cfg.json"
            export_db_bundle(zip_p, config_file=cfg_tmp, db_file=db_tmp)
            self.assertTrue(zip_p.exists())
            db_restored = tdir / "restored.db"
            rest = import_db_bundle(zip_p, config_file=cfg_tmp, db_file=db_restored)
            self.assertIn("attendance.db", rest)
            self.assertEqual(len(list_sent_emails(2026, 11, db_file=db_restored)), 1)

            # 4. App user creation, default Test user, edit, permissions, delete & deactivation
            from attendance_db import (
                authenticate_app_user,
                create_app_user,
                delete_app_user,
                has_admin_user,
                has_app_users,
                list_app_users,
                reset_app_user_password,
                set_app_user_active,
                update_app_user,
            )
            # Default 'test' user is auto-seeded with no credentials and limited permissions
            self.assertTrue(has_app_users(db_file=db_tmp))
            self.assertFalse(has_admin_user(db_file=db_tmp))
            t_auth = authenticate_app_user("Test", "", db_file=db_tmp)
            self.assertIsNotNone(t_auth)
            self.assertEqual(t_auth["permissions"], ["deviations", "comp_off"])

            create_app_user("admin1", "Admin One", "Admin", "pass1234", db_file=db_tmp)
            create_app_user("hr1", "HR User", "HR", "hrpass12", permissions=["generate", "leave"], db_file=db_tmp)
            self.assertTrue(has_admin_user(db_file=db_tmp))
            self.assertEqual(len(list_app_users(db_file=db_tmp)), 3)
            hr_auth = authenticate_app_user("hr1", "hrpass12", db_file=db_tmp)
            self.assertEqual(hr_auth["permissions"], ["generate", "leave"])
            self.assertIsNone(authenticate_app_user("hr1", "wrongpw", db_file=db_tmp))

            # Edit hr1 permissions + full name
            self.assertTrue(update_app_user("hr1", "HR Updated", "HR", ["generate", "mail", "comp_off"], db_file=db_tmp))
            self.assertEqual(authenticate_app_user("hr1", "hrpass12", db_file=db_tmp)["permissions"], ["generate", "mail", "comp_off"])

            # Deactivating hr1 blocks sign-in; last active Admin cannot be deactivated or deleted
            self.assertTrue(set_app_user_active("hr1", False, db_file=db_tmp))
            with self.assertRaises(ValueError):
                authenticate_app_user("hr1", "hrpass12", db_file=db_tmp)
            with self.assertRaises(ValueError):
                set_app_user_active("admin1", False, db_file=db_tmp)
            with self.assertRaises(ValueError):
                delete_app_user("admin1", db_file=db_tmp)

            # Reactivate + reset password + delete user
            self.assertTrue(set_app_user_active("hr1", True, db_file=db_tmp))
            reset_app_user_password("hr1", "newpass99", db_file=db_tmp)
            self.assertEqual(authenticate_app_user("hr1", "newpass99", db_file=db_tmp)["username"], "hr1")
            self.assertTrue(delete_app_user("hr1", db_file=db_tmp))
            self.assertIsNone(authenticate_app_user("hr1", "newpass99", db_file=db_tmp))

            # 5. Admin audit logs & Excel export
            from attendance_db import list_admin_audit_logs, log_admin_action
            from attendance_engine import export_admin_audit_logs_excel

            log_admin_action("admin1", "Admin", "CREATED", "App User", "hr1", "Created HR user", db_file=db_tmp)
            log_admin_action("admin1", "Admin", "DELETED", "App User", "hr1", "Deleted HR user", db_file=db_tmp)
            all_logs = list_admin_audit_logs(db_file=db_tmp)
            self.assertEqual(len(all_logs), 2)
            del_logs = list_admin_audit_logs(action_filter="DELETED", db_file=db_tmp)
            self.assertEqual(len(del_logs), 1)
            log_xl = tdir / "Admin_Audit_Log.xlsx"
            export_admin_audit_logs_excel(str(log_xl), db_file=db_tmp)
            self.assertTrue(log_xl.exists())
            wb_log = openpyxl.load_workbook(log_xl, data_only=True)
            self.assertEqual(wb_log.active.max_row, 3)
            wb_log.close()

            # 6. Review records reader for in-app review/edit window
            from attendance_engine import read_register_records_for_review
            rev = read_register_records_for_review(str(out_p), day_from=1, day_to=3, target_emp_ids=["1062"])
            self.assertGreaterEqual(len(rev["rows"]), 1)
            self.assertTrue(all(r["emp_id"] == "1062" for r in rev["rows"]))

            # 7. Database-backed app update push & SHA-256 verified extract
            from attendance_db import (
                extract_app_release_exe,
                get_latest_app_release_meta,
                publish_app_release_to_db,
            )
            fake_exe = tdir / "AttendanceGen_3.2.exe"
            fake_exe.write_bytes(b"MZ-FAKE-EXE-PAYLOAD-v3.2")
            pub = publish_app_release_to_db("3.2", fake_exe, "DB self-update", "admin1", db_file=db_tmp)
            self.assertEqual(pub["version"], "3.2")
            meta = get_latest_app_release_meta(db_file=db_tmp)
            self.assertEqual(meta["version"], "3.2")
            ext_p = tdir / "extracted.exe"
            extract_app_release_exe("3.2", ext_p, db_file=db_tmp)
            self.assertEqual(ext_p.read_bytes(), b"MZ-FAKE-EXE-PAYLOAD-v3.2")

    def test_final_attendance_upload_download_and_lock(self) -> None:
        from attendance_db import (
            get_final_attendance_snapshot_meta,
            lock_month,
            query_final_attendance_summary,
            unlock_month,
        )
        from attendance_engine import (
            export_final_attendance_from_db,
            upload_final_attendance_to_db,
        )

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            db_tmp = tdir / "final_att.db"

            # Create a Final Attendance workbook for Dec 2026
            fin_p = tdir / "Final_Dec2026.xlsx"
            wb_f = openpyxl.Workbook()
            ws_f = wb_f.active
            ws_f.title = "IAM"
            ws_f["A1"] = "ATTENDANCE REGISTER - IAM - DECEMBER 2026"
            headers = ["Sr No", "Emp ID", "Department", "MIS Name", "ESSL Name", "Company", "Type", "Region"]
            for idx, h in enumerate(headers, start=1):
                ws_f.cell(row=4, column=idx, value=h)
            for d in range(1, 32):
                ws_f.cell(row=4, column=8 + d, value=d)
            ws_f.cell(row=4, column=40, value="P")
            ws_f.cell(row=6, column=1, value=1)
            ws_f.cell(row=6, column=2, value="1062")
            ws_f.cell(row=6, column=4, value="Akash Mohan Kumbhar")
            ws_f.cell(row=6, column=9, value="P")
            ws_f.cell(row=6, column=10, value="A")
            ws_f.cell(row=6, column=11, value="L")
            wb_f.save(fin_p)

            # 1. Upload Final Attendance to DB
            up_res = upload_final_attendance_to_db(
                str(fin_p), year=2026, month=12, uploaded_by="hr_admin", note="Test upload", db_file=db_tmp,
            )
            self.assertEqual(up_res["employees"], 1)
            self.assertGreaterEqual(up_res["records"], 3)

            snap = get_final_attendance_snapshot_meta(2026, 12, db_file=db_tmp)
            self.assertIsNotNone(snap)
            self.assertEqual(snap["file_name"], "Final_Dec2026.xlsx")

            # 2. Query summary from DB
            summ = query_final_attendance_summary(2026, 12, company="ALL", db_file=db_tmp)
            self.assertEqual(len(summ), 1)
            self.assertEqual(summ[0]["emp_id"], "1062")
            self.assertEqual(summ[0]["P"], 1)
            self.assertEqual(summ[0]["A"], 1)
            self.assertEqual(summ[0]["L"], 1)

            # 3. Export snapshot and live DB export
            out_snap = tdir / "Downloaded_Snap.xlsx"
            res_snap = export_final_attendance_from_db(
                2026, 12, str(out_snap), company="ALL", policy=self.policy, prefer_snapshot=True, db_file=db_tmp,
            )
            self.assertEqual(res_snap["source"], "uploaded_snapshot")
            self.assertTrue(out_snap.exists())

            out_live = tdir / "Downloaded_Live.xlsx"
            res_live = export_final_attendance_from_db(
                2026, 12, str(out_live), company="ALL", policy=self.policy, prefer_snapshot=False, db_file=db_tmp,
            )
            self.assertEqual(res_live["source"], "db_generated")
            self.assertTrue(out_live.exists())

            # 4. Lock month -> upload must raise ValueError; unlock -> succeeds again
            lock_month(2026, 12, locked_by="hr_admin", note="Locked", db_file=db_tmp)
            with self.assertRaises(ValueError):
                upload_final_attendance_to_db(
                    str(fin_p), year=2026, month=12, uploaded_by="hr_admin", db_file=db_tmp,
                )
            self.assertTrue(unlock_month(2026, 12, db_file=db_tmp))

    def test_company_creation_and_master_assignment(self) -> None:
        from attendance_db import (
            assign_company_in_master_db,
            create_company,
            delete_company,
            get_company_codes,
            get_connection,
            upsert_master_employees,
        )

        with tempfile.TemporaryDirectory() as tmp:
            db_tmp = Path(tmp) / "comp_test.db"
            # Built-in companies seeded
            codes = get_company_codes(db_file=db_tmp)
            self.assertIn("IAM", codes)
            self.assertIn("KIAM", codes)

            # Create custom company
            c_res = create_company("TECH", name="Tech Division", created_by="admin", db_file=db_tmp)
            self.assertEqual(c_res["code"], "TECH")
            self.assertIn("TECH", get_company_codes(db_file=db_tmp))

            # Assign company to NONE employee in master_employees
            upsert_master_employees(
                [("9801", "9801", "Unassigned User", "Sales", "Unassigned User", "NONE", "EFSR", "West", "", 0)],
                db_file=db_tmp,
            )
            cnt = assign_company_in_master_db(["9801"], "TECH", db_file=db_tmp)
            self.assertEqual(cnt, 1)
            conn = get_connection(db_tmp)
            try:
                row = conn.execute("SELECT company FROM master_employees WHERE emp_id='9801'").fetchone()
                self.assertEqual(row[0], "TECH")
            finally:
                conn.close()

            # Built-in cannot be deleted; custom can
            with self.assertRaises(ValueError):
                delete_company("IAM", db_file=db_tmp)
            self.assertTrue(delete_company("TECH", db_file=db_tmp))
            self.assertNotIn("TECH", get_company_codes(db_file=db_tmp))


if __name__ == "__main__":
    unittest.main()
