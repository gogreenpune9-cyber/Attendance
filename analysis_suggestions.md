# AttendanceGen Code Analysis & Suggestions

Based on a thorough review of the codebase (master_data.py, attendance_engine.py, config_store.py, attendance_db.py, app.py), here are detailed suggestions for improvements, bug fixes, and refinements.

## 1. `evaluate_day()` Function - Critical Logic Issues

### Problem: Grace period and late mark interaction is complex and potentially buggy

The `evaluate_day()` function (line 484-547) has nested conditions that make it hard to verify correctness. Key issues:

**a) Grace exhaustion logic (lines 532-543):**
```python
if not no_late and in_m > late_std_in:
    if in_m <= late_cutoff:
        if in_m > post_grace_late:
            if late_used < policy.grace_max:
                late_used += 1
                note = f"Grace late {late_used}/{policy.grace_max}. {describe_punches(in_m, out_m)}"
            else:
                note = f"Within {hm(late_cutoff)} cut-off, grace exhausted ({policy.grace_max} used). {describe_punches(in_m, out_m)}"
    else:
        if EG_LATE_MIN <= dur < p_threshold:
            return "EG", f"EG - {describe_punches(in_m, out_m)}", late_used
        return "LM", f"Late mark. {describe_punches(in_m, out_m)}", late_used
```

**Issue:** The `late_used` counter is local to the function but gets accumulated across the month via `compute_month()`. However, the logic increments `late_used` inside `evaluate_day()` which modifies a local variable - this won't persist across month computation calls properly because `compute_month()` calls `evaluate_day()` in a loop, and the `late_used` variable is reset each time.

**Suggested fix:** Pass `late_used` as a mutable container or handle the accounting in `compute_month()` instead.

**b) Order of status evaluation matters:**
The function evaluates statuses in a specific order that may produce unexpected results. For example:
- If `dur >= p_threshold` → "P" (Present)
- But if `dur < eg_min` → "HD" (Half Day) or "A" (Absent)
- The "EG" (Early Going) status can be returned multiple times depending on conditions

**Suggested fix:** Add more explicit comments documenting the status priority order, and consider restructuring with clearer if/elif branches.

### Problem: Sandwich policy not applied in `evaluate_day()`

The `evaluate_day()` function does NOT apply the sandwich policy (L/WFH/A across WO/PH). This is handled separately by `apply_sandwich_to_row()` called later in the UI or bulk operations. However, this creates a potential inconsistency:

- If `evaluate_day()` returns "WO" or "PH", the sandwich policy is never checked
- The sandwich logic in `apply_sandwich_to_row()` only runs after the fact

**Suggested fix:** Either integrate sandwich policy into `evaluate_day()` or document clearly that sandwich is a post-processing step.

## 2. `compute_month()` - WO Treated as Absent Logic

### Problem: Weekly Off absorption logic (lines 587-603)

```python
for d in range(lo, hi + 1):
    if 1 <= d <= max_day:
        if st_a.get(d) == "WO" and in_a[d] < 0 and out_a[d] < 0:
            if is_weekly_off(dt_mod.date(yr, mo, d)):
                p = d - 1
                while p >= 1 and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, p), ...):
                    p -= 1
                n = d + 1
                while n <= days_in_mo and is_wo_for_emp(emp_code, dt_mod.date(yr, mo, n), ...):
                    n += 1
                if p >= 1 and n <= days_in_mo:
                    if nbr(p) == "A" and nbr(n) == "A":
                        st_a[d] = "A"
                        note_a[d] = f"WO treated as Absent - absent on {p_str} and {n_str}"
```

**Issue:** This logic only treats a WO as "Absent" (A) if BOTH the previous AND next non-WO days are already "Absent". This seems like a very specific condition that may not cover all intended use cases.

**Suggested fix:** Clarify the business rule intention and potentially broaden the condition. The current logic seems to be: "If an employee has Absent on both sides of a Weekly Off, the WO becomes Absent too." But this may be too restrictive.

## 3. `generate_attendance()` - EFSR Integration Issues

### Problem: EFSR dataset handling

The `generate_attendance()` function accepts `efsr_paths` parameter and calls `load_efsr_dataset()`, but I couldn't find the `load_efsr_dataset` function definition in the codebase. This could cause ImportError at runtime.

**Suggested fix:** Either implement the `load_efsr_dataset` function or remove the EFSR parameter if not needed.

## 4. `_open_workbook_with_xls_support()` - .xls File Handling

### Problem: Excel COM dependency

The function tries to use `xlrd` first, then falls back to Excel COM automation. The Excel COM path:
- Requires Windows + Excel installed
- Has resource leaks (temp directory not always cleaned)
- Is slow and unreliable in server/headless environments

**Suggested fix:** 
- Add better error handling for temp directory cleanup
- Consider using `pyexcel` or `pandas` with appropriate drivers
- Add a timeout for Excel operations
- Log warnings when falling back to Excel COM

## 5. Policy Config - Validation Gaps

### Problem: Missing validation in `policy_from_dict()`

The `policy_from_dict()` function (config_store.py line 90-180) has several validation gaps:

**a) No validation that `grace_upto >= std_in`**
- The code has: `if cfg.std_in <= grace_upto <= 1439` but doesn't enforce `grace_upto >= std_in` during load
- This could lead to inverted grace periods

**b) No validation of `full_day_mins > half_day_mins > early_going_mins`**
- The individual field validations exist but don't enforce the chain relationship

**c) `emp_rules` can override built-in rules without warning**
- Employee rules in `emp_rules` dict can override built-in exceptions (lines 907-923 in app.py)
- No warning when a custom rule overrides a built-in one

**Suggested fix:** Add validation assertions and warning logs when custom rules override built-ins.

## 6. `mark_employees_left()` - Config Persistence Issue

### Problem: LEFT employees not properly persisted

When marking employees as LEFT:
```python
for emp_id, name in emp_items:
    nid = norm_id(emp_id)
    if nid:
        policy.custom_left_ids[nid] = name or LEFT_DATA.get(nid, "")
```

The `custom_left_ids` is stored in the PolicyConfig dataclass, which is saved to JSON config. However, when the config is reloaded, the `custom_left_ids` field is a `dict[str, str]` - this should work fine. But there's no check for duplicate LEFT entries or validation that the employee ID exists in `MASTER_DATA` or `LEFT_DATA`.

**Suggested fix:**
- Add validation that emp_id exists before marking as LEFT
- Add dedup check for `custom_left_ids`
- Consider whether LEFT employees should also be removed from `custom_master`

## 7. `add_employee_to_sheet()` - Potential Duplicate Issue

### Problem: Employee already on sheet not caught properly

```python
target_key = key_id(raw_id)
for s_ws, _, _ in sheets:
    for r in range(6, s_ws.max_row + 1):
        if key_id(_cell_text(s_ws, r, 2)) == target_key:
            raise ValueError(f"Employee ID '{raw_id}' is already on sheet '{s_ws.title}' (row {r}).")
```

The check only looks at the first sheet in the `sheets` list (which is filtered by company). If the employee exists in a different company's sheet, it won't be caught.

**Suggested fix:** Check all sheets regardless of company filter, or clarify the intended behavior.

## 8. Bulk Operations - Missing Validation

### Problem: Bulk employee/leave files lack comprehensive validation

The `process_bulk_employee_file()` and `process_bulk_leave_file()` functions don't validate:
- Whether Emp IDs exist in the master data (unless explicitly checked)
- Whether the file format matches expectations
- Whether required columns are present beyond the basic check

**Suggested fix:** Add upfront validation of the Excel file structure before processing.

## 9. `config_store.py` - Legacy Migration Risks

### Problem: Legacy config migration is fragile

The `_legacy_config_candidates()` function looks for config in:
- `%LOCALAPPDATA%\AttenGen\config.json`
- `sys.executable` parent (for frozen apps)
- Current working directory

If multiple config files exist, the first match is used without checking which is most recent or appropriate. Also, the migration only copies if `p != cand` and `cand exists`, but doesn't handle the case where the user has a valid config in multiple locations.

**Suggested fix:** Add explicit priority ordering and user confirmation for which config to use.

## 10. UI/UX Improvements in app.py

### Issue: Settings tab tree refresh is inconsistent

The `_refresh_settings_lists()` method (line 872) rebuilds treeviews but has several issues:
- Predefined built-in rules are re-inserted every refresh but may duplicate if called multiple times
- The built-in rule check `if eid in self.policy.emp_rules and eid not in ("1124", "1679")` has a logic inversion - it skips built-ins that ARE in emp_rules, but then re-inserts them anyway
- Employee type rules are inserted into the department tree (`dep_tree`) instead of a separate type tree

**Suggested fix:** 
- Clear trees completely before re-populating
- Fix the built-in rule logic
- Separate department and type rule trees properly

## 11. Performance: Large Month Processing

### Problem: No progress indication for large datasets

When processing attendance for months with 31 days and hundreds of employees, the GUI shows no progress until completion. The `generate_attendance()` function runs in a thread but only shows a busy cursor.

**Suggested fix:**
- Add progress updates per employee or per day
- Allow cancellation of long-running operations
- Add estimated time remaining

## 12. Testing Gaps

### Issue: No unit tests visible

The codebase has no visible test files (.py test files). Critical functions like:
- `evaluate_day()` 
- `resolve_emp_rules()`
- `is_wo_for_emp()`
- `late_override_mins()`

...have complex logic that would benefit from unit tests.

**Suggested fix:** Add a `tests/` directory with pytest tests for core functions.

---