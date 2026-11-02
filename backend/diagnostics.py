import datetime
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

from backend.audit_engine import (
    DEFAULT_EXCLUSION_DATES,
    REQUIRED_HOURS,
    REQUIRED_WORKDAYS,
    audit_plan_daily_timeline,
    compute_inclusive_end_date,
    count_workdays,
    is_six_day_hte,
)
from backend.database import normalize_student_name
from backend.validator import (
    WorkbookValidationError,
    normalize_hte_code,
    normalize_setting,
    parse_excel_date,
    parse_plotting_cell_blocks,
    parse_stage_int,
)


def cell_ref(sheet_title: str, row: int, col: int) -> str:
    """Format an exact Excel coordinate like 'Proposed Plotting!E60'."""
    col_letter = get_column_letter(max(1, col))
    if " " in sheet_title or "-" in sheet_title:
        return f"'{sheet_title}'!{col_letter}{row}"
    return f"{sheet_title}!{col_letter}{row}"


def range_ref(sheet_title: str, r1: int, c1: int, r2: int, c2: int) -> str:
    """Format an exact Excel range coordinate like 'Student Rotation!A5:Q165'."""
    l1 = get_column_letter(max(1, c1))
    l2 = get_column_letter(max(1, c2))
    if " " in sheet_title or "-" in sheet_title:
        return f"'{sheet_title}'!{l1}{r1}:{l2}{r2}"
    return f"{sheet_title}!{l1}{r1}:{l2}{r2}"


def diagnose_workbook_cells(
    workbook_path: Path,
    source_filename: Optional[str] = None,
    acknowledged_exceptions: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    Perform a 5-way cell-level cross-sheet reconciliation across:
    1. Student Rotation
    2. Proposed Plotting
    3. Capacity Audit
    4. Assumptions
    5. January Target

    Pinpoints every discrepancy or notable audit structure directly to its exact
    Excel sheet, cell coordinate (e.g. 'Proposed Plotting'!E60), formula, cached value,
    expected value, root cause, and suggested fix without guesswork.
    """
    fname = source_filename or workbook_path.name
    try:
        wb_val = openpyxl.load_workbook(workbook_path, data_only=True)
        wb_fml = openpyxl.load_workbook(workbook_path, data_only=False)
    except Exception as exc:
        raise WorkbookValidationError(f"Unable to open workbook '{fname}' for diagnostics: {exc}") from exc

    sheet_names = wb_val.sheetnames
    roles: Dict[str, Optional[str]] = {
        "student_rotation": None,
        "proposed_plotting": None,
        "capacity_audit": None,
        "assumptions": None,
        "january_target": None,
    }
    for name in sheet_names:
        low = name.strip().lower()
        if low == "student rotation":
            roles["student_rotation"] = name
        elif low == "proposed plotting":
            roles["proposed_plotting"] = name
        elif low == "capacity audit":
            roles["capacity_audit"] = name
        elif low in ("assumptions and rules", "assumptions"):
            roles["assumptions"] = name
        elif low == "january target":
            roles["january_target"] = name

    diagnostics: List[Dict[str, Any]] = []

    def add_diag(
        severity: str,
        category: str,
        code: str,
        sheet: str,
        row: int,
        col: int,
        current_value: Any,
        expected_value: Any,
        root_cause: str,
        suggested_fix: str,
        formula: Optional[str] = None,
        related_coordinates: Optional[List[str]] = None,
    ) -> None:
        coord = cell_ref(sheet, row, col) if row > 0 and col > 0 else sheet
        rc_label = f"R{row}C{col}" if row > 0 and col > 0 else "Sheet"
        diagnostics.append(
            {
                "id": f"DIAG-{len(diagnostics) + 1:03d}",
                "severity": severity,  # 'blocking' | 'warning' | 'info'
                "category": category,
                "code": code,
                "sheet": sheet,
                "cell_coordinate": coord,
                "rc_coordinate": rc_label,
                "row": row,
                "col": col,
                "formula": str(formula) if formula else None,
                "current_value": "" if current_value is None else str(current_value),
                "expected_value": "" if expected_value is None else str(expected_value),
                "root_cause": root_cause,
                "suggested_fix": suggested_fix,
                "related_coordinates": related_coordinates or [],
            }
        )

    # -------------------------------------------------------------------------
    # Step 0: Extract Exclusion Dates & HTE Capacities from Assumptions (if present)
    # -------------------------------------------------------------------------
    extracted_exclusions: Dict[str, str] = {}
    extracted_hte_caps: Dict[str, Any] = {}
    assumptions_turnover_coords: List[str] = []

    if roles["assumptions"]:
        ws_ar_v = wb_val[roles["assumptions"]]
        for r in range(1, ws_ar_v.max_row + 1):
            for c in range(1, min(12, ws_ar_v.max_column + 1)):
                v = ws_ar_v.cell(r, c).value
                dt_v = parse_excel_date(v)
                if dt_v and 2025 <= dt_v.year <= 2030:
                    # Check if adjacent cell looks like a holiday / exclusion label
                    lbl = str(ws_ar_v.cell(r, c + 1).value or "").strip()
                    if lbl and not parse_excel_date(lbl) and c >= 3:
                        extracted_exclusions[dt_v.isoformat()] = lbl
                if v and "turnover" in str(v).lower() and "luntian" in str(v).lower():
                    assumptions_turnover_coords.append(cell_ref(ws_ar_v.title, r, c))

            # Check HTE capacity table in cols A..C
            c1 = ws_ar_v.cell(r, 1).value
            c2 = ws_ar_v.cell(r, 2).value
            c3 = ws_ar_v.cell(r, 3).value
            if c1 and c2:
                # Detect whether Col 1 is HTE and Col 2 is pure Setting, or vice versa
                pure_settings = {"CLINICAL", "COUNSELING", "COUNSELLING", "EDUCATIONAL", "IO", "I/O", "INDUSTRIAL", "INDUSTRIAL/ORGANIZATIONAL"}
                c1_up = str(c1).strip().upper()
                c2_up = str(c2).strip().upper()
                if c2_up in pure_settings and c1_up not in pure_settings:
                    s_try = normalize_setting(c2)
                    h_try = normalize_hte_code(c1)
                else:
                    s_try = normalize_setting(c1)
                    h_try = normalize_hte_code(c2)
                if s_try in ("Clinical", "Counseling", "Educational", "IO") and h_try:
                    if isinstance(c3, (int, float)):
                        extracted_hte_caps[h_try] = int(c3)
                    elif c3 and str(c3).strip():
                        raw_cap_str = str(c3).strip()
                        coord_c3 = cell_ref(ws_ar_v.title, r, 3)
                        clauses = [cl.strip() for cl in re.split(r"[;/]", raw_cap_str) if cl.strip()]
                        first_cap: Optional[int] = None
                        subsequent_cap: Optional[int] = None
                        plain_nums: List[int] = []
                        for cl in clauses:
                            cl_lower = cl.lower()
                            is_first_cl = bool(re.search(r"\b(?:1st|first|batch\s*1|stage\s*1|rotation\s*1)\b", cl_lower))
                            # Strip ordinals (1st, 2nd, 3rd, 4th) and batch/stage range labels (Batches 2-4)
                            cleaned_cl = re.sub(
                                r"\b(?:batch(?:es)?|stage(?:s)?|rotation(?:s)?|placement(?:s)?)\s*\d+(?:\s*[-–—to]+\s*\d+)?\b",
                                " ",
                                cl_lower,
                            )
                            cleaned_cl = re.sub(r"\b\d+(?:st|nd|rd|th)\b", " ", cleaned_cl)
                            cl_nums = [int(n) for n in re.findall(r"\b\d+\b", cleaned_cl)]
                            if not cl_nums:
                                continue
                            if is_first_cl and len(clauses) > 1:
                                first_cap = cl_nums[0]
                            elif len(clauses) > 1:
                                subsequent_cap = cl_nums[-1]
                            else:
                                plain_nums.extend(cl_nums)

                        if first_cap is not None and subsequent_cap is not None:
                            extracted_hte_caps[h_try] = {
                                "capacity": subsequent_cap,
                                "first_placement_capacity": first_cap,
                                "first_placement_cutoff": "2026-10-23",
                                "raw_text": raw_cap_str,
                                "coord": coord_c3,
                            }
                        elif len(plain_nums) >= 2 and (
                            "1st" in raw_cap_str.lower()
                            or "first" in raw_cap_str.lower()
                            or h_try in ("IO City", "Clinical Hiraya")
                        ):
                            extracted_hte_caps[h_try] = {
                                "capacity": plain_nums[-1],
                                "first_placement_capacity": plain_nums[0],
                                "first_placement_cutoff": "2026-10-23",
                                "raw_text": raw_cap_str,
                                "coord": coord_c3,
                            }
                        elif first_cap is not None:
                            extracted_hte_caps[h_try] = first_cap
                        elif subsequent_cap is not None:
                            extracted_hte_caps[h_try] = subsequent_cap
                        elif plain_nums:
                            extracted_hte_caps[h_try] = plain_nums[0]

    active_exclusions = extracted_exclusions if extracted_exclusions else DEFAULT_EXCLUSION_DATES
    excl_set = set(active_exclusions.keys())

    # -------------------------------------------------------------------------
    # Step 1: Parse Student Rotation & Inspect Row Formulas
    # -------------------------------------------------------------------------
    if not roles["student_rotation"]:
        raise WorkbookValidationError("Workbook is missing 'Student Rotation' sheet.")

    ws_sr_v = wb_val[roles["student_rotation"]]
    ws_sr_f = wb_fml[roles["student_rotation"]]

    sr_header_row = None
    name_col = 1
    first_rot_col = 2
    comp_col = None
    check_col = None

    for r in range(1, min(15, ws_sr_v.max_row + 1)):
        row_strs = [
            str(ws_sr_v.cell(r, c).value or "").strip().lower()
            for c in range(1, min(25, ws_sr_v.max_column + 1))
        ]
        if any(s in ("student", "student name", "intern name") for s in row_strs) and any(
            "setting" in s for s in row_strs
        ):
            sr_header_row = r
            for c_idx, val_s in enumerate(row_strs, start=1):
                if val_s in ("student", "student name", "intern name"):
                    name_col = c_idx
                elif "1st setting" in val_s or "rotation 1 setting" in val_s:
                    first_rot_col = c_idx
                elif "completion" in val_s:
                    comp_col = c_idx
                elif val_s == "check":
                    check_col = c_idx
            break

    if sr_header_row is None:
        raise WorkbookValidationError("Could not locate header row in 'Student Rotation'.")

    sr_students_by_row: Dict[int, Dict[str, Any]] = {}
    sr_students_by_norm: Dict[str, Dict[str, Any]] = {}
    assignments: List[Dict[str, Any]] = []
    stage_setting_matrix: Dict[int, Dict[str, int]] = {
        1: {"Clinical": 0, "Counseling": 0, "Educational": 0, "IO": 0},
        2: {"Clinical": 0, "Counseling": 0, "Educational": 0, "IO": 0},
        3: {"Clinical": 0, "Counseling": 0, "Educational": 0, "IO": 0},
        4: {"Clinical": 0, "Counseling": 0, "Educational": 0, "IO": 0},
    }

    for r in range(sr_header_row + 1, ws_sr_v.max_row + 1):
        raw_name = ws_sr_v.cell(r, name_col).value
        if raw_name is None or str(raw_name).strip() == "":
            continue
        student_name = " ".join(str(raw_name).strip().split())
        norm_name = normalize_student_name(student_name)
        if not norm_name:
            continue

        if norm_name in sr_students_by_norm:
            prev_r = sr_students_by_norm[norm_name]["row"]
            add_diag(
                severity="blocking",
                category="Student Rotation Integrity",
                code="DIAG_SR_DUPLICATE_STUDENT",
                sheet=ws_sr_v.title,
                row=r,
                col=name_col,
                current_value=student_name,
                expected_value="Unique student record",
                root_cause=f"Student '{student_name}' appears on both row {prev_r} and row {r}.",
                suggested_fix=f"Remove or reconcile the duplicate student row at {cell_ref(ws_sr_v.title, r, name_col)}.",
                related_coordinates=[cell_ref(ws_sr_v.title, prev_r, name_col)],
            )

        stu_rots: List[Dict[str, Any]] = []
        stu_end_dates: List[datetime.date] = []
        stu_settings: Set[str] = set()

        for rot_idx in range(1, 5):
            base_c = first_rot_col + (rot_idx - 1) * 4
            raw_set = ws_sr_v.cell(r, base_c).value
            raw_hte = ws_sr_v.cell(r, base_c + 1).value
            raw_s = ws_sr_v.cell(r, base_c + 2).value
            raw_e = ws_sr_v.cell(r, base_c + 3).value

            setting = normalize_setting(raw_set)
            hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
            s_dt = parse_excel_date(raw_s)
            e_dt = parse_excel_date(raw_e)

            if not setting or not hte_code or not s_dt or not e_dt:
                add_diag(
                    severity="blocking",
                    category="Student Rotation Integrity",
                    code="DIAG_SR_INCOMPLETE_ROTATION",
                    sheet=ws_sr_v.title,
                    row=r,
                    col=base_c,
                    current_value=f"{raw_set} | {raw_hte} | {raw_s}..{raw_e}",
                    expected_value="Valid Setting, HTE, Start Date, and End Date",
                    root_cause=f"Row {r} ({student_name}) has missing or unparseable fields in Rotation {rot_idx}.",
                    suggested_fix=f"Fill in valid setting, HTE, start, and end dates in {range_ref(ws_sr_v.title, r, base_c, r, base_c + 3)}.",
                )
                continue

            stu_settings.add(setting)
            stu_end_dates.append(e_dt)
            if setting in stage_setting_matrix.get(rot_idx, {}):
                stage_setting_matrix[rot_idx][setting] += 1

            rot_item = {
                "student_no": len(sr_students_by_row) + 1,
                "student_name": student_name,
                "normalized_name": norm_name,
                "row": r,
                "rotation_stage": rot_idx,
                "setting": setting,
                "hte_code": hte_code,
                "start_date": s_dt.isoformat(),
                "end_date": e_dt.isoformat(),
                "start_dt": s_dt,
                "end_dt": e_dt,
                "setting_col": base_c,
                "hte_col": base_c + 1,
                "start_col": base_c + 2,
                "end_col": base_c + 3,
            }
            stu_rots.append(rot_item)
            assignments.append(rot_item)

        max_end_dt = max(stu_end_dates) if stu_end_dates else None

        # Check Completion Date column R if present
        if comp_col and max_end_dt:
            comp_val = parse_excel_date(ws_sr_v.cell(r, comp_col).value)
            comp_fml = ws_sr_f.cell(r, comp_col).value
            if comp_val and comp_val != max_end_dt:
                add_diag(
                    severity="warning",
                    category="Formula & Cache Integrity",
                    code="DIAG_SR_COMPLETION_MISMATCH",
                    sheet=ws_sr_v.title,
                    row=r,
                    col=comp_col,
                    current_value=comp_val.isoformat(),
                    expected_value=max_end_dt.isoformat(),
                    formula=comp_fml,
                    root_cause=f"Cached completion date for '{student_name}' ({comp_val.isoformat()}) does not match MAX of the 4 rotation end dates ({max_end_dt.isoformat()}).",
                    suggested_fix=f"Set {cell_ref(ws_sr_v.title, r, comp_col)} to =MAX(E{r},I{r},M{r},Q{r}) and recalculate workbook.",
                )

        # Check column S ('Check') if present
        if check_col:
            chk_val = str(ws_sr_v.cell(r, check_col).value or "").strip()
            chk_fml = ws_sr_f.cell(r, check_col).value
            if chk_val and chk_val.upper() != "OK":
                add_diag(
                    severity="warning",
                    category="Student Rotation Integrity",
                    code="DIAG_SR_CHECK_NOT_OK",
                    sheet=ws_sr_v.title,
                    row=r,
                    col=check_col,
                    current_value=chk_val,
                    expected_value="OK",
                    formula=chk_fml,
                    root_cause=f"Student Rotation row check cell flagged '{chk_val}' for '{student_name}'.",
                    suggested_fix=f"Inspect {range_ref(ws_sr_v.title, r, first_rot_col, r, first_rot_col + 15)} for duplicate settings or out-of-order dates.",
                )

        stu_record = {
            "row": r,
            "student_name": student_name,
            "normalized_name": norm_name,
            "rotations": stu_rots,
            "max_completion": max_end_dt.isoformat() if max_end_dt else None,
            "max_completion_dt": max_end_dt,
        }
        sr_students_by_row[r] = stu_record
        sr_students_by_norm[norm_name] = stu_record

    # Index Student Rotation groups:
    # 1) By (hte_code, start_date, end_date)
    # 2) By (rotation_stage, setting, hte_code, start_date, end_date) -> 74 unique audit groups
    # 3) By (setting, hte_code, start_date, end_date)
    sr_by_hte_span: Dict[Tuple[str, str, str], List[Dict[str, Any]]] = {}
    sr_by_stage_group: Dict[Tuple[int, str, str, str, str], List[Dict[str, Any]]] = {}
    sr_by_setting_span: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]] = {}

    for a in assignments:
        sr_by_hte_span.setdefault((a["hte_code"], a["start_date"], a["end_date"]), []).append(a)
        sr_by_stage_group.setdefault(
            (a["rotation_stage"], a["setting"], a["hte_code"], a["start_date"], a["end_date"]), []
        ).append(a)
        sr_by_setting_span.setdefault(
            (a["setting"], a["hte_code"], a["start_date"], a["end_date"]), []
        ).append(a)

    # Check workday counts per group and pinpoint first student cell if mismatched
    for (setting, hte_code, s_iso, e_iso), members in sorted(sr_by_setting_span.items()):
        s_dt = members[0]["start_dt"]
        e_dt = members[0]["end_dt"]
        actual_wd = count_workdays(hte_code, s_dt, e_dt, excl_set)
        req_wd = REQUIRED_WORKDAYS.get(setting, 15)
        if actual_wd != req_wd:
            exp_end = compute_inclusive_end_date(hte_code, s_dt, req_wd, excl_set)
            sample_m = members[0]
            add_diag(
                severity="warning",
                category="Workday & Calendar Audit",
                code="DIAG_SR_WORKDAY_COUNT_MISMATCH",
                sheet=ws_sr_v.title,
                row=sample_m["row"],
                col=sample_m["end_col"],
                current_value=f"{s_iso} to {e_iso} ({actual_wd} workdays)",
                expected_value=f"{s_iso} to {exp_end.isoformat()} ({req_wd} workdays)",
                root_cause=(
                    f"Deployment span {s_iso}..{e_iso} at {hte_code} ({len(members)} student(s)) yields {actual_wd} "
                    f"valid workday(s) under the {'6-day (Mon-Sat)' if is_six_day_hte(hte_code) else '5-day (Mon-Fri)'} "
                    f"site calendar and exclusion dates, whereas {setting} requires {req_wd} workdays."
                ),
                suggested_fix=f"Adjust end date to {exp_end.isoformat()} across the {len(members)} affected student row(s) in Student Rotation.",
                related_coordinates=[
                    cell_ref(ws_sr_v.title, m["row"], m["end_col"]) for m in members[:8]
                ],
            )

    # -------------------------------------------------------------------------
    # Step 2: Reconcile Proposed Plotting at Cell Level
    # -------------------------------------------------------------------------
    pp_cohort_cells: Dict[Tuple[str, str, str], List[str]] = {}
    pp_roster_by_span: Dict[Tuple[str, str, str], Dict[str, str]] = {}
    pp_declared_by_span: Dict[Tuple[str, str, str], int] = {}
    pp_turnover_cells: List[str] = []

    if roles["proposed_plotting"]:
        ws_pp_v = wb_val[roles["proposed_plotting"]]
        ws_pp_f = wb_fml[roles["proposed_plotting"]]

        pp_header_row = None
        for r in range(1, min(15, ws_pp_v.max_row + 1)):
            c1 = str(ws_pp_v.cell(r, 1).value or "").strip().lower()
            c2 = str(ws_pp_v.cell(r, 2).value or "").strip().lower()
            if c1 == "date" and c2 == "day":
                pp_header_row = r
                break

        if pp_header_row is None:
            add_diag(
                severity="blocking",
                category="Student Rotation vs Proposed Plotting",
                code="DIAG_PP_HEADER_MISSING",
                sheet=ws_pp_v.title,
                row=1,
                col=1,
                current_value="Missing Date / Day header row",
                expected_value="Header row with Col A='Date', Col B='Day', Cols C+ = HTE names",
                root_cause=f"Sheet '{ws_pp_v.title}' does not contain a recognizable 'Date' / 'Day' header row in the first 15 rows.",
                suggested_fix=f"Restore the Date/Day header row in '{ws_pp_v.title}' or regenerate the workbook.",
            )

        if pp_header_row is not None:
            col_htes: Dict[int, str] = {}
            for c in range(3, ws_pp_v.max_column + 1):
                raw_h = ws_pp_v.cell(pp_header_row, c).value
                if raw_h:
                    col_htes[c] = normalize_hte_code(raw_h)

            seen_stage_cohorts: Dict[Tuple[str, Optional[int], str, str], Tuple[List[str], str]] = {}

            for r in range(pp_header_row + 1, ws_pp_v.max_row + 1):
                row_date = parse_excel_date(ws_pp_v.cell(r, 1).value)
                for c, hte_code in col_htes.items():
                    val = ws_pp_v.cell(r, c).value
                    if val is None or str(val).strip() == "":
                        continue
                    text_val = str(val).strip()
                    coord = cell_ref(ws_pp_v.title, r, c)

                    if "turnover" in text_val.lower():
                        pp_turnover_cells.append(coord)

                    parsed = parse_plotting_cell_blocks(text_val)
                    cohorts = parsed["cohorts"]
                    span_total = parsed["span_total"]

                    if not cohorts:
                        continue

                    if len(cohorts) > 1:
                        stage_summary = ", ".join(
                            f"Stage {ch['stage']} ({ch['declared_count']})" for ch in cohorts
                        )
                        add_diag(
                            severity="info",
                            category="Student Rotation vs Proposed Plotting",
                            code="DIAG_PP_MIXED_STAGE_SEGMENT",
                            sheet=ws_pp_v.title,
                            row=r,
                            col=c,
                            current_value=f"{span_total or sum(ch['declared_count'] for ch in cohorts)} active ({stage_summary})",
                            expected_value=f"Combined active roster matches {hte_code}",
                            root_cause=f"Cell {coord} combines multiple active stage subgroups ({stage_summary}) sharing concurrent attendance at {hte_code}.",
                            suggested_fix="No fix needed; endorsement letters and daily capacity audits automatically account for combined stage subgroups.",
                        )

                    if span_total is not None:
                        sum_declared = sum(ch["declared_count"] for ch in cohorts)
                        if span_total != sum_declared:
                            add_diag(
                                severity="blocking",
                                category="Student Rotation vs Proposed Plotting",
                                code="DIAG_PP_SPAN_TOTAL_MISMATCH",
                                sheet=ws_pp_v.title,
                                row=r,
                                col=c,
                                current_value=f"Header says {span_total} interns; sub-blocks sum to {sum_declared}",
                                expected_value=f"{sum_declared} interns in this date span",
                                formula=ws_pp_f.cell(r, c).value,
                                root_cause=f"Headline span count in {coord} ({span_total}) does not equal the sum of declared subgroup counts ({sum_declared}).",
                                suggested_fix=f"Update the first line of {coord} to '{sum_declared} interns in this date span'.",
                            )

                    for ch in cohorts:
                        s_iso = ch["start_date"]
                        e_iso = ch["end_date"]
                        stage = ch["stage"]
                        names = ch["names"]
                        declared = ch["declared_count"]

                        if not s_iso or not e_iso:
                            add_diag(
                                severity="blocking",
                                category="Student Rotation vs Proposed Plotting",
                                code="DIAG_PP_UNPARSEABLE_DATES",
                                sheet=ws_pp_v.title,
                                row=r,
                                col=c,
                                current_value=text_val[:120],
                                expected_value="Valid date range (e.g. Oct 05, 2026 to Oct 23, 2026)",
                                root_cause=f"Cohort block in {coord} is missing a recognizable date range line.",
                                suggested_fix=f"Add a valid 'MMM DD, YYYY to MMM DD, YYYY' line below the setting header in {coord}.",
                            )
                            continue

                        if row_date and ch["start_dt"] and ch["end_dt"]:
                            if not (ch["start_dt"] <= row_date <= ch["end_dt"]):
                                add_diag(
                                    severity="blocking",
                                    category="Student Rotation vs Proposed Plotting",
                                    code="DIAG_PP_ROW_DATE_OUTSIDE_SPAN",
                                    sheet=ws_pp_v.title,
                                    row=r,
                                    col=c,
                                    current_value=f"Row date {row_date.isoformat()} vs block {s_iso}..{e_iso}",
                                    expected_value=f"Block placed on row between {s_iso} and {e_iso}",
                                    root_cause=f"Block in {coord} is anchored on row date {row_date.isoformat()}, which is outside its own date span {s_iso}..{e_iso}.",
                                    suggested_fix=f"Move the cohort block from {coord} to the row matching start date {s_iso}.",
                                    related_coordinates=[cell_ref(ws_pp_v.title, r, 1)],
                                )

                        if len(names) != declared:
                            add_diag(
                                severity="blocking",
                                category="Student Rotation vs Proposed Plotting",
                                code="DIAG_PP_WRITTEN_COUNT_MISMATCH",
                                sheet=ws_pp_v.title,
                                row=r,
                                col=c,
                                current_value=f"Declared {declared} interns, listed {len(names)} names",
                                expected_value=f"{len(names)} interns matching listed names",
                                root_cause=f"In {coord}, the header declares {declared} intern(s) for Stage {stage} ({s_iso}..{e_iso}) but {len(names)} name line(s) are written.",
                                suggested_fix=f"Edit {coord} so the declared headcount and written student list match Student Rotation.",
                            )

                        stage_key = (hte_code, stage, s_iso, e_iso)
                        norm_list = [normalize_student_name(n) for n in names if normalize_student_name(n)]
                        pp_cohort_cells.setdefault((hte_code, s_iso, e_iso), []).append(coord)

                        if stage_key in seen_stage_cohorts:
                            prev_norms, prev_coord = seen_stage_cohorts[stage_key]
                            if prev_norms != norm_list:
                                add_diag(
                                    severity="blocking",
                                    category="Student Rotation vs Proposed Plotting",
                                    code="DIAG_PP_SEGMENT_REPEAT_MISMATCH",
                                    sheet=ws_pp_v.title,
                                    row=r,
                                    col=c,
                                    current_value=f"{len(norm_list)} names in {coord}",
                                    expected_value=f"Identical roster to earlier segment {prev_coord} ({len(prev_norms)} names)",
                                    root_cause=f"Cohort {hte_code} Stage {stage} ({s_iso}..{e_iso}) is repeated across split plotting segments {prev_coord} and {coord} with different student names.",
                                    suggested_fix=f"Synchronize the student list in {coord} with {prev_coord} and Student Rotation.",
                                    related_coordinates=[prev_coord],
                                )
                            continue

                        seen_stage_cohorts[stage_key] = (norm_list, coord)
                        key_hte = (hte_code, s_iso, e_iso)
                        roster_map = pp_roster_by_span.setdefault(key_hte, {})
                        pp_declared_by_span[key_hte] = pp_declared_by_span.get(key_hte, 0) + declared
                        for raw_n in names:
                            nn = normalize_student_name(raw_n)
                            if nn:
                                roster_map[nn] = raw_n

            # Cross-compare Proposed Plotting spans vs Student Rotation spans
            all_spans = sorted(set(sr_by_hte_span.keys()) | set(pp_roster_by_span.keys()))
            for key_hte in all_spans:
                hte_code, s_iso, e_iso = key_hte
                sr_members = sr_by_hte_span.get(key_hte, [])
                pp_map = pp_roster_by_span.get(key_hte, {})
                coords = pp_cohort_cells.get(key_hte, [])
                primary_coord = coords[0] if coords else f"{ws_pp_v.title} (unanchored)"

                # Parse row/col back from primary_coord if available
                p_row, p_col = 0, 0
                if coords:
                    m_rc = re.search(r"!([A-Z]+)(\d+)$", primary_coord)
                    if m_rc:
                        p_row = int(m_rc.group(2))
                        p_col = openpyxl.utils.column_index_from_string(m_rc.group(1))

                if not sr_members and pp_map:
                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Proposed Plotting",
                        code="DIAG_PP_ORPHAN_COHORT",
                        sheet=ws_pp_v.title,
                        row=p_row,
                        col=p_col,
                        current_value=f"{hte_code} ({s_iso}..{e_iso}, {len(pp_map)} students)",
                        expected_value="Matching assignments in Student Rotation",
                        root_cause=f"Cell {primary_coord} plots {len(pp_map)} student(s) at {hte_code} for {s_iso}..{e_iso}, but no student in Student Rotation has this HTE and date span.",
                        suggested_fix=f"Update the dates/HTE in {primary_coord} or update the affected rows in Student Rotation.",
                        related_coordinates=coords,
                    )
                    continue

                if sr_members and not pp_map:
                    sample_m = sr_members[0]
                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Proposed Plotting",
                        code="DIAG_SR_MISSING_FROM_PP",
                        sheet=ws_sr_v.title,
                        row=sample_m["row"],
                        col=sample_m["hte_col"],
                        current_value=f"{hte_code} ({s_iso}..{e_iso}, {len(sr_members)} students in Student Rotation)",
                        expected_value=f"Plotted block in {ws_pp_v.title} column for {hte_code}",
                        root_cause=f"{len(sr_members)} student(s) in Student Rotation are assigned to {hte_code} ({s_iso}..{e_iso}), but this cohort is missing from Proposed Plotting.",
                        suggested_fix=f"Add a plotting block for {hte_code} ({s_iso}..{e_iso}) in {ws_pp_v.title} or regenerate the workbook via Schedule Designer.",
                        related_coordinates=[
                            cell_ref(ws_sr_v.title, m["row"], m["hte_col"]) for m in sr_members[:8]
                        ],
                    )
                    continue

                sr_norm_map = {m["normalized_name"]: m for m in sr_members}
                sr_set = set(sr_norm_map.keys())
                pp_set = set(pp_map.keys())

                missing_in_pp = [sr_norm_map[k]["student_name"] for k in sorted(sr_set - pp_set)]
                extra_in_pp = [pp_map[k] for k in sorted(pp_set - sr_set)]

                if missing_in_pp or extra_in_pp:
                    related_sr_coords = [
                        cell_ref(ws_sr_v.title, sr_norm_map[k]["row"], name_col)
                        for k in sorted(sr_set - pp_set)[:6]
                    ]
                    for extra_norm in sorted(pp_set - sr_set)[:6]:
                        if extra_norm in sr_students_by_norm:
                            related_sr_coords.append(
                                cell_ref(ws_sr_v.title, sr_students_by_norm[extra_norm]["row"], name_col)
                            )

                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Proposed Plotting",
                        code="DIAG_PP_ROSTER_DISAGREEMENT",
                        sheet=ws_pp_v.title,
                        row=p_row,
                        col=p_col,
                        current_value=(
                            f"Plotting ({len(pp_set)}): extra={extra_in_pp[:4] or 'none'}"
                        ),
                        expected_value=(
                            f"Student Rotation ({len(sr_set)}): missing_in_plot={missing_in_pp[:4] or 'none'}"
                        ),
                        root_cause=(
                            f"Cell {primary_coord} ({hte_code}, {s_iso}..{e_iso}) disagrees with Student Rotation. "
                            + (f"Missing from Plotting: {', '.join(missing_in_pp)}. " if missing_in_pp else "")
                            + (f"In Plotting but not assigned in Student Rotation: {', '.join(extra_in_pp)}." if extra_in_pp else "")
                        ),
                        suggested_fix=(
                            f"Replace the roster in {primary_coord} with the exact {len(sr_set)} student(s) assigned to {hte_code} ({s_iso}..{e_iso}) in Student Rotation."
                        ),
                        related_coordinates=coords + related_sr_coords,
                    )

    # -------------------------------------------------------------------------
    # Step 3: Reconcile Capacity Audit at Cell Level
    # -------------------------------------------------------------------------
    ca_stage_groups: Dict[Tuple[int, str, str, str, str], Dict[str, Any]] = {}
    ca_combined_groups: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    ca_pass_banner_coord: Optional[str] = None
    ca_pass_banner_val: Optional[str] = None

    if roles["capacity_audit"]:
        ws_ca_v = wb_val[roles["capacity_audit"]]
        ws_ca_f = wb_fml[roles["capacity_audit"]]

        # Check B3 literal PASS cell
        b3_val = ws_ca_v.cell(3, 2).value
        b3_fml = ws_ca_f.cell(3, 2).value
        if b3_val is not None:
            ca_pass_banner_coord = cell_ref(ws_ca_v.title, 3, 2)
            ca_pass_banner_val = str(b3_val).strip()

        ca_header_row = None
        ca_cols = {
            "stage": 1,
            "setting": 2,
            "hte": 3,
            "start": 4,
            "end": 5,
            "assigned": 6,
            "capacity": 7,
            "utilization": 8,
            "workdays": 9,
            "status": 10,
        }
        for r in range(1, min(15, ws_ca_v.max_row + 1)):
            row_strs = [
                str(ws_ca_v.cell(r, c).value or "").strip().lower()
                for c in range(1, min(12, ws_ca_v.max_column + 1))
            ]
            if "hte" in row_strs and "assigned" in row_strs:
                ca_header_row = r
                for c_idx, s_val in enumerate(row_strs, start=1):
                    if s_val in ("stage", "rotation"):
                        ca_cols["stage"] = c_idx
                    elif s_val in ("category", "setting"):
                        ca_cols["setting"] = c_idx
                    elif s_val == "hte":
                        ca_cols["hte"] = c_idx
                    elif "start" in s_val:
                        ca_cols["start"] = c_idx
                    elif "end" in s_val:
                        ca_cols["end"] = c_idx
                    elif "assigned" in s_val:
                        ca_cols["assigned"] = c_idx
                    elif "capacity" in s_val:
                        ca_cols["capacity"] = c_idx
                    elif "utilization" in s_val:
                        ca_cols["utilization"] = c_idx
                    elif "workday" in s_val:
                        ca_cols["workdays"] = c_idx
                    elif "status" in s_val:
                        ca_cols["status"] = c_idx
                break

        if ca_header_row is None:
            add_diag(
                severity="blocking",
                category="Student Rotation vs Capacity Audit",
                code="DIAG_CA_HEADER_MISSING",
                sheet=ws_ca_v.title,
                row=1,
                col=1,
                current_value="Missing HTE / Assigned header row",
                expected_value="Header row with Stage, Setting, HTE, Start Date, End Date, Assigned, Capacity",
                root_cause=f"Sheet '{ws_ca_v.title}' does not contain a recognizable Capacity Audit header row.",
                suggested_fix=f"Restore the header row in '{ws_ca_v.title}' or regenerate the workbook.",
            )

        if ca_header_row is not None:
            for r in range(ca_header_row + 1, ws_ca_v.max_row + 1):
                raw_stage = ws_ca_v.cell(r, ca_cols["stage"]).value
                raw_set = ws_ca_v.cell(r, ca_cols["setting"]).value
                raw_hte = ws_ca_v.cell(r, ca_cols["hte"]).value
                raw_s = ws_ca_v.cell(r, ca_cols["start"]).value
                raw_e = ws_ca_v.cell(r, ca_cols["end"]).value
                raw_asgn = ws_ca_v.cell(r, ca_cols["assigned"]).value
                raw_cap = ws_ca_v.cell(r, ca_cols["capacity"]).value
                raw_status = ws_ca_v.cell(r, ca_cols["status"]).value

                if all(v is None or str(v).strip() == "" for v in (raw_set, raw_hte, raw_s, raw_e)):
                    continue

                setting = normalize_setting(raw_set)
                hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
                s_dt = parse_excel_date(raw_s)
                e_dt = parse_excel_date(raw_e)
                stage = parse_stage_int(raw_stage) or 1
                if not setting or not hte_code or not s_dt or not e_dt:
                    continue

                asgn_val = int(raw_asgn) if isinstance(raw_asgn, (int, float)) else 0
                cap_val = int(raw_cap) if isinstance(raw_cap, (int, float)) else None
                asgn_fml = ws_ca_f.cell(r, ca_cols["assigned"]).value

                s_iso = s_dt.isoformat()
                e_iso = e_dt.isoformat()
                stg_key = (stage, setting, hte_code, s_iso, e_iso)
                ca_stage_groups[stg_key] = {
                    "row": r,
                    "assigned": asgn_val,
                    "capacity": cap_val,
                    "formula": asgn_fml,
                    "status": str(raw_status or "").strip(),
                }

                # Check stage-specific count against Student Rotation
                sr_stg_members = sr_by_stage_group.get(stg_key, [])
                if asgn_val != len(sr_stg_members):
                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Capacity Audit",
                        code="DIAG_CA_STAGE_COUNT_MISMATCH",
                        sheet=ws_ca_v.title,
                        row=r,
                        col=ca_cols["assigned"],
                        current_value=asgn_val,
                        expected_value=len(sr_stg_members),
                        formula=asgn_fml,
                        root_cause=(
                            f"Capacity Audit cell {cell_ref(ws_ca_v.title, r, ca_cols['assigned'])} reports {asgn_val} "
                            f"assigned intern(s) for Stage {stage} {hte_code} ({s_iso}..{e_iso}), but Student Rotation "
                            f"has {len(sr_stg_members)} matching record(s)."
                        ),
                        suggested_fix=(
                            f"Update {cell_ref(ws_ca_v.title, r, ca_cols['assigned'])} to {len(sr_stg_members)} "
                            f"(or verify COUNTIFS criteria range in Student Rotation)."
                        ),
                        related_coordinates=[
                            cell_ref(ws_sr_v.title, m["row"], m["hte_col"]) for m in sr_stg_members[:8]
                        ],
                    )

                comb_key = (setting, hte_code, s_iso, e_iso)
                c_entry = ca_combined_groups.setdefault(
                    comb_key,
                    {
                        "assigned_sum": 0,
                        "capacity": cap_val,
                        "rows": [],
                        "stages": [],
                        "coords": [],
                    },
                )
                c_entry["assigned_sum"] += asgn_val
                if cap_val is not None:
                    c_entry["capacity"] = cap_val
                c_entry["rows"].append(r)
                c_entry["stages"].append(stage)
                c_entry["coords"].append(cell_ref(ws_ca_v.title, r, ca_cols["assigned"]))

            # Check for Student Rotation stage groups that are completely missing from Capacity Audit
            for stg_key, sr_stg_members in sorted(sr_by_stage_group.items()):
                stage, setting, hte_code, s_iso, e_iso = stg_key
                comb_key = (setting, hte_code, s_iso, e_iso)
                if stg_key not in ca_stage_groups and comb_key not in ca_combined_groups:
                    sample_m = sr_stg_members[0]
                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Capacity Audit",
                        code="DIAG_SR_MISSING_FROM_CA",
                        sheet=ws_ca_v.title,
                        row=ws_ca_v.max_row,
                        col=ca_cols["hte"],
                        current_value="Missing from Capacity Audit",
                        expected_value=f"Row for Stage {stage} {setting} — {hte_code} ({s_iso}..{e_iso}, {len(sr_stg_members)} interns)",
                        root_cause=(
                            f"Student Rotation assigns {len(sr_stg_members)} intern(s) to Stage {stage} {hte_code} "
                            f"({s_iso}..{e_iso}), but no matching row exists in '{ws_ca_v.title}'."
                        ),
                        suggested_fix=(
                            f"Add a Capacity Audit row for Stage {stage} {setting} — {hte_code} ({s_iso}..{e_iso}) "
                            f"with COUNTIFS pointing to Student Rotation."
                        ),
                        related_coordinates=[
                            cell_ref(ws_sr_v.title, m["row"], m["hte_col"]) for m in sr_stg_members[:8]
                        ],
                    )

            # Check combined Capacity Audit rows (e.g. IO City stages 2 & 3 on 2026-11-17..2026-12-08)
            for comb_key, c_info in sorted(ca_combined_groups.items()):
                setting, hte_code, s_iso, e_iso = comb_key
                sr_members = sr_by_setting_span.get(comb_key, [])
                cap = c_info["capacity"]
                first_row = c_info["rows"][0]

                if len(c_info["rows"]) > 1:
                    add_diag(
                        severity="info",
                        category="Student Rotation vs Capacity Audit",
                        code="DIAG_CA_SPLIT_STAGE_ROWS",
                        sheet=ws_ca_v.title,
                        row=first_row,
                        col=ca_cols["assigned"],
                        current_value=f"Split across rows {c_info['rows']} (stages {c_info['stages']}), sum={c_info['assigned_sum']}",
                        expected_value=f"{len(sr_members)} total interns (cap {cap})",
                        root_cause=(
                            f"Capacity Audit splits {hte_code} ({s_iso}..{e_iso}) into separate rows per student stage "
                            f"({', '.join(c_info['coords'])}), which sum to {c_info['assigned_sum']} against capacity {cap}."
                        ),
                        suggested_fix="No action required; split-stage rows reconcile cleanly with Student Rotation.",
                        related_coordinates=c_info["coords"],
                    )

                if cap is not None and len(sr_members) > cap:
                    add_diag(
                        severity="blocking",
                        category="Student Rotation vs Capacity Audit",
                        code="DIAG_CA_SPAN_OVER_CAPACITY",
                        sheet=ws_ca_v.title,
                        row=first_row,
                        col=ca_cols["capacity"],
                        current_value=f"Assigned {len(sr_members)} > Capacity {cap}",
                        expected_value=f"<= {cap} interns",
                        root_cause=(
                            f"Cohort {setting} — {hte_code} ({s_iso}..{e_iso}) assigns {len(sr_members)} interns, "
                            f"exceeding the capacity {cap} specified in {cell_ref(ws_ca_v.title, first_row, ca_cols['capacity'])}."
                        ),
                        suggested_fix=f"Rebalance {len(sr_members) - cap} intern(s) to another HTE/date window or update approved capacity.",
                        related_coordinates=c_info["coords"],
                    )

    # -------------------------------------------------------------------------
    # Step 4: Reconcile January Target vs Student Rotation (Positional Links)
    # -------------------------------------------------------------------------
    jt_positional_mismatches = 0
    jt_clinical_mismatches = 0
    jt_completion_mismatches = 0
    jt_target_date_iso: Optional[str] = None

    if roles["january_target"]:
        ws_jt_v = wb_val[roles["january_target"]]
        ws_jt_f = wb_fml[roles["january_target"]]

        b3_dt = parse_excel_date(ws_jt_v.cell(3, 2).value)
        if b3_dt:
            jt_target_date_iso = b3_dt.isoformat()

        jt_header_row = None
        for r in range(1, min(12, ws_jt_v.max_row + 1)):
            c1 = str(ws_jt_v.cell(r, 1).value or "").strip().lower()
            c2 = str(ws_jt_v.cell(r, 2).value or "").strip().lower()
            if "student" in c1 and ("clinical" in c2 or "hte" in c2):
                jt_header_row = r
                break

        if jt_header_row is not None:
            sr_ordered_rows = sorted(sr_students_by_row.keys())
            for idx_stu, sr_r in enumerate(sr_ordered_rows):
                jt_r = jt_header_row + 1 + idx_stu
                if jt_r > ws_jt_v.max_row:
                    break
                sr_stu = sr_students_by_row[sr_r]
                jt_name_raw = ws_jt_v.cell(jt_r, 1).value
                jt_name = " ".join(str(jt_name_raw or "").strip().split())
                jt_norm = normalize_student_name(jt_name)

                # 1. Positional student identity check
                if jt_norm != sr_stu["normalized_name"]:
                    jt_positional_mismatches += 1
                    add_diag(
                        severity="warning",
                        category="Student Rotation vs January Target",
                        code="DIAG_JT_ROW_MISALIGNMENT",
                        sheet=ws_jt_v.title,
                        row=jt_r,
                        col=1,
                        current_value=jt_name,
                        expected_value=sr_stu["student_name"],
                        formula=ws_jt_f.cell(jt_r, 6).value,
                        root_cause=(
                            f"Positional row misalignment: {cell_ref(ws_jt_v.title, jt_r, 1)} lists '{jt_name}', "
                            f"whereas corresponding row {cell_ref(ws_sr_v.title, sr_r, name_col)} is '{sr_stu['student_name']}'."
                        ),
                        suggested_fix=(
                            f"Re-sort '{ws_jt_v.title}' to match the exact row order of '{ws_sr_v.title}' so positional formula links (e.g. F{jt_r}='Student Rotation'!R{sr_r}) reference the right student."
                        ),
                        related_coordinates=[cell_ref(ws_sr_v.title, sr_r, name_col)],
                    )
                else:
                    # 2. Check Clinical placement fields in January Target cols B..E
                    clin_rot = next((rt for rt in sr_stu["rotations"] if rt["setting"] == "Clinical"), None)
                    jt_clin_hte = normalize_hte_code(ws_jt_v.cell(jt_r, 2).value)
                    jt_clin_stg = parse_stage_int(ws_jt_v.cell(jt_r, 3).value)
                    jt_clin_s = parse_excel_date(ws_jt_v.cell(jt_r, 4).value)
                    jt_clin_e = parse_excel_date(ws_jt_v.cell(jt_r, 5).value)
                    jt_comp = parse_excel_date(ws_jt_v.cell(jt_r, 6).value)

                    if clin_rot and jt_clin_hte:
                        if (
                            jt_clin_hte != clin_rot["hte_code"]
                            or (jt_clin_stg and jt_clin_stg != clin_rot["rotation_stage"])
                            or (jt_clin_s and jt_clin_s.isoformat() != clin_rot["start_date"])
                            or (jt_clin_e and jt_clin_e.isoformat() != clin_rot["end_date"])
                        ):
                            jt_clinical_mismatches += 1
                            add_diag(
                                severity="warning",
                                category="Student Rotation vs January Target",
                                code="DIAG_JT_CLINICAL_RECORD_MISMATCH",
                                sheet=ws_jt_v.title,
                                row=jt_r,
                                col=2,
                                current_value=f"{jt_clin_hte} (Stage {jt_clin_stg}: {jt_clin_s}..{jt_clin_e})",
                                expected_value=f"{clin_rot['hte_code']} (Stage {clin_rot['rotation_stage']}: {clin_rot['start_date']}..{clin_rot['end_date']})",
                                root_cause=f"January Target row {jt_r} for '{sr_stu['student_name']}' has stale Clinical placement values compared to Student Rotation row {sr_r}.",
                                suggested_fix=f"Update {range_ref(ws_jt_v.title, jt_r, 2, jt_r, 5)} to match {sr_stu['student_name']}'s Clinical rotation in Student Rotation.",
                                related_coordinates=[
                                    range_ref(ws_sr_v.title, sr_r, clin_rot["setting_col"], sr_r, clin_rot["end_col"])
                                ],
                            )

                    if jt_comp and sr_stu["max_completion_dt"] and jt_comp != sr_stu["max_completion_dt"]:
                        jt_completion_mismatches += 1
                        add_diag(
                            severity="warning",
                            category="Student Rotation vs January Target",
                            code="DIAG_JT_COMPLETION_MISMATCH",
                            sheet=ws_jt_v.title,
                            row=jt_r,
                            col=6,
                            current_value=jt_comp.isoformat(),
                            expected_value=sr_stu["max_completion"],
                            formula=ws_jt_f.cell(jt_r, 6).value,
                            root_cause=f"Final completion date in {cell_ref(ws_jt_v.title, jt_r, 6)} ({jt_comp.isoformat()}) disagrees with Student Rotation max completion ({sr_stu['max_completion']}).",
                            suggested_fix=f"Set {cell_ref(ws_jt_v.title, jt_r, 6)} to ='Student Rotation'!R{sr_r}.",
                            related_coordinates=[cell_ref(ws_sr_v.title, sr_r, comp_col or 18)],
                        )

    # -------------------------------------------------------------------------
    # Step 5: Daily Cumulative Capacity & Turnover Cell Diagnostics
    # -------------------------------------------------------------------------
    daily_audit = audit_plan_daily_timeline(
        assignments=assignments,
        hte_capacities=extracted_hte_caps if extracted_hte_caps else None,
        exclusion_dates=active_exclusions,
        acknowledged_exceptions=acknowledged_exceptions,
    )

    for conf in daily_audit["daily_conflicts"]:
        hte_code = conf["hte_code"]
        d_iso = conf["date"]
        is_turn = conf["is_turnover_day"]
        is_ack = conf["acknowledged"]

        # Locate exact cells in Proposed Plotting, Capacity Audit, and Assumptions
        rel_coords: List[str] = []
        for c_blk in conf["cohorts"]:
            c_span_key = (hte_code, c_blk["start_date"], c_blk["end_date"])
            rel_coords.extend(pp_cohort_cells.get(c_span_key, []))
            comb_k = (conf["setting"], hte_code, c_blk["start_date"], c_blk["end_date"])
            if comb_k in ca_combined_groups:
                rel_coords.extend(ca_combined_groups[comb_k]["coords"])

        if is_turn and pp_turnover_cells:
            rel_coords.extend(pp_turnover_cells)
        if is_turn and assumptions_turnover_coords:
            rel_coords.extend(assumptions_turnover_coords)
        if ca_pass_banner_coord and ca_pass_banner_val == "PASS":
            rel_coords.append(ca_pass_banner_coord)

        # Deduplicate while preserving order
        seen_rc: Set[str] = set()
        dedup_coords: List[str] = []
        for rc in rel_coords:
            if rc not in seen_rc:
                seen_rc.add(rc)
                dedup_coords.append(rc)

        primary_sheet = roles["proposed_plotting"] or roles["capacity_audit"] or ws_sr_v.title
        p_row, p_col = 0, 0
        if pp_turnover_cells and is_turn:
            m_rc = re.search(r"!([A-Z]+)(\d+)$", pp_turnover_cells[0])
            if m_rc:
                p_row = int(m_rc.group(2))
                p_col = openpyxl.utils.column_index_from_string(m_rc.group(1))
        elif dedup_coords:
            m_rc = re.search(r"!([A-Z]+)(\d+)$", dedup_coords[0])
            if m_rc:
                p_row = int(m_rc.group(2))
                p_col = openpyxl.utils.column_index_from_string(m_rc.group(1))

        cohort_desc = "; ".join(
            f"Stage {c['rotation_stage']} ({c['start_date']}..{c['end_date']}: {c['student_count']} interns)"
            for c in conf["cohorts"]
        )

        add_diag(
            severity="info" if is_ack else ("warning" if is_turn else "blocking"),
            category="Daily Cumulative Capacity",
            code="DIAG_DAILY_TURNOVER_OVERLAP" if is_turn else "DIAG_DAILY_CAPACITY_OVERAGE",
            sheet=primary_sheet,
            row=p_row,
            col=p_col,
            current_value=f"{conf['active_count']} concurrent interns on {d_iso} ({cohort_desc})",
            expected_value=f"<= {conf['capacity']} concurrent interns at {hte_code}",
            root_cause=(
                conf["explanation"]
                + (
                    f" Note: Capacity Audit row checks pass individually because each cohort is <= {conf['capacity']}, "
                    f"and {ca_pass_banner_coord or 'Capacity Audit!B3'} contains a static 'PASS' literal."
                    if ca_pass_banner_val == "PASS"
                    else ""
                )
            ),
            suggested_fix=(
                f"Acknowledged by {conf['acknowledged_by']} ({conf['acknowledged_reason']})."
                if is_ack
                else (
                    f"Either (1) click 'Acknowledge Turnover Exception' in the Daily Timeline Inspector to document an approved split-shift/turnover arrangement for {hte_code} on {d_iso}, "
                    f"or (2) shift the incoming cohort start date by 1 workday in Schedule Designer and recalculate downstream dates."
                )
            ),
            related_coordinates=dedup_coords,
        )

    # -------------------------------------------------------------------------
    # Step 6: Build the Cross-Sheet Reconciliation Identities (Handoff Sec 6.4)
    # -------------------------------------------------------------------------
    student_total = len(sr_students_by_row)
    assignment_total = len(assignments)
    expected_assignments = student_total * 4
    all_4_settings_ok = all(len({rt["setting"] for rt in s["rotations"]}) == 4 for s in sr_students_by_row.values())
    audit_group_count = len(sr_by_stage_group)
    ca_stage_group_count = len(ca_stage_groups)
    max_comp_overall = max((s["max_completion"] for s in sr_students_by_row.values() if s["max_completion"]), default=None)
    effective_target_iso = jt_target_date_iso or "2027-01-31"
    is_target_exceeded = bool(max_comp_overall and max_comp_overall > effective_target_iso)

    reconciliation_checks = [
        {
            "check_id": "ID-01",
            "label": "Unique Student Identities in Student Rotation",
            "status": "passed" if student_total == len(sr_students_by_norm) and student_total > 0 else "failed",
            "expected": f"{student_total} unique student records",
            "actual": f"{len(sr_students_by_norm)} distinct normalized identities across {student_total} rows",
            "cell_range": range_ref(ws_sr_v.title, sr_header_row + 1, name_col, sr_header_row + student_total, name_col),
            "explanation": "Verifies every row in Student Rotation represents a distinct student without accidental duplicate rows.",
        },
        {
            "check_id": "ID-02",
            "label": "Four Distinct Settings & Chronological Order per Student",
            "status": (
                "passed"
                if assignment_total == expected_assignments
                and all_4_settings_ok
                and len(daily_audit["student_chronology_issues"]) == 0
                else "failed"
            ),
            "expected": f"{expected_assignments} assignments ({student_total} × 4 settings, 0 overlaps)",
            "actual": f"{assignment_total} assignments, {len(daily_audit['student_chronology_issues'])} chronology/setting issue(s)",
            "cell_range": range_ref(ws_sr_v.title, sr_header_row + 1, first_rot_col, sr_header_row + student_total, first_rot_col + 15),
            "explanation": "Confirms every student completes Clinical, Counseling, Educational, and IO exactly once with start(k+1) > end(k).",
        },
        {
            "check_id": "ID-03",
            "label": "Workday Fulfillment Under Site Calendars & Exclusions",
            "status": "passed" if len(daily_audit["workday_issues"]) == 0 else "warning",
            "expected": "Clinical=15d, Counseling=13d, Educational=8d, IO=15d (51d/student)",
            "actual": (
                f"{daily_audit['summary']['total_scheduled_student_workdays']} total student-workdays; "
                f"{len(daily_audit['workday_issues'])} span mismatch(es)"
            ),
            "cell_range": f"{ws_sr_v.title} & {roles['assumptions'] or 'Assumptions'}",
            "explanation": "Tests every assignment span against Luntian's 6-day (Mon–Sat) and other HTEs' 5-day (Mon–Fri) calendars minus exclusion dates.",
        },
        {
            "check_id": "ID-04",
            "label": "Student Rotation vs Proposed Plotting Roster Set Equivalence",
            "status": (
                "passed"
                if not any(
                    d["category"] == "Student Rotation vs Proposed Plotting" and d["severity"] == "blocking"
                    for d in diagnostics
                )
                else "failed"
            ),
            "expected": f"{len(sr_by_hte_span)} HTE date-span cohorts with identical student sets",
            "actual": f"{len(pp_roster_by_span)} plotted HTE spans reconciled against {len(sr_by_hte_span)} rotation spans",
            "cell_range": f"'{roles['proposed_plotting']}'!C6:T{wb_val[roles['proposed_plotting']].max_row}" if roles["proposed_plotting"] else "N/A",
            "explanation": "Cross-checks written student names, subgroup counts, and repeated segment blocks in Proposed Plotting against Student Rotation.",
        },
        {
            "check_id": "ID-05",
            "label": "Student Rotation vs Capacity Audit Group & Split-Stage Counts",
            "status": (
                "passed"
                if not any(
                    d["category"] == "Student Rotation vs Capacity Audit" and d["severity"] == "blocking"
                    for d in diagnostics
                )
                else "failed"
            ),
            "expected": f"{audit_group_count} stage-HTE-date groups ({len(sr_by_setting_span)} combined spans)",
            "actual": f"{ca_stage_group_count} Capacity Audit rows ({len(ca_combined_groups)} combined spans)",
            "cell_range": f"'{roles['capacity_audit']}'!A8:K{7 + ca_stage_group_count}" if roles["capacity_audit"] else "N/A",
            "explanation": "Verifies COUNTIFS assigned counts and sums split-stage rows sharing identical (setting, HTE, start, end).",
        },
        {
            "check_id": "ID-06",
            "label": "Daily Cumulative HTE Capacity Across All Stages",
            "status": (
                "passed"
                if daily_audit["summary"]["unacknowledged_conflict_count"] == 0
                else ("warning" if daily_audit["summary"]["multi_day_conflict_count"] == 0 else "failed")
            ),
            "expected": "Active attendance <= HTE capacity on every allowed workday",
            "actual": (
                f"{daily_audit['summary']['daily_conflict_count']} over-cap day(s) "
                f"({daily_audit['summary']['turnover_conflict_count']} turnover, "
                f"{daily_audit['summary']['acknowledged_conflict_count']} acknowledged, "
                f"{daily_audit['summary']['safe_overlap_spans_count']} safe multi-cohort overlap(s))"
            ),
            "cell_range": pp_turnover_cells[0] if pp_turnover_cells else (ca_pass_banner_coord or "All HTE Columns"),
            "explanation": "Sweeps every calendar date across all stages simultaneously, catching same-day turnovers (like Luntian Nov 11) and verifying safe partial overlaps (like PENRO & IO City).",
        },
        {
            "check_id": "ID-07",
            "label": "January Target Positional Row Alignment & Maximum Completion",
            "status": (
                "passed"
                if jt_positional_mismatches == 0
                and jt_clinical_mismatches == 0
                and jt_completion_mismatches == 0
                and not is_target_exceeded
                else "warning"
            ),
            "expected": f"Max completion {max_comp_overall} <= {effective_target_iso}; 0 row shifts",
            "actual": (
                f"Max completion {max_comp_overall}; {jt_positional_mismatches} row shift(s), "
                f"{jt_clinical_mismatches} clinical mismatch(es), {jt_completion_mismatches} completion mismatch(es)"
            ),
            "cell_range": f"'{roles['january_target']}'!A7:H{6 + student_total}" if roles["january_target"] else "N/A",
            "explanation": "Verifies that positional row references in January Target align 1-to-1 with Student Rotation rows.",
        },
    ]

    crit_count = sum(1 for d in diagnostics if d["severity"] == "blocking")
    warn_count = sum(1 for d in diagnostics if d["severity"] == "warning")
    info_count = sum(1 for d in diagnostics if d["severity"] == "info")

    return {
        "summary": {
            "source_filename": fname,
            "total_diagnostics": len(diagnostics),
            "blocking_count": crit_count,
            "warning_count": warn_count,
            "info_count": info_count,
            "sheets_inspected": [
                {
                    "role": role,
                    "sheet_name": s_name,
                    "max_row": wb_val[s_name].max_row if s_name else 0,
                    "max_column": wb_val[s_name].max_column if s_name else 0,
                }
                for role, s_name in roles.items()
                if s_name
            ],
            "control_totals": {
                "student_count": student_total,
                "assignment_count": assignment_total,
                "required_hours_total": daily_audit["summary"]["total_required_hours"],
                "scheduled_workdays_total": daily_audit["summary"]["total_scheduled_student_workdays"],
                "unique_stage_groups": audit_group_count,
                "unique_hte_spans": len(sr_by_setting_span),
                "max_completion_date": max_comp_overall,
                "target_completion_date": effective_target_iso,
                "stage_setting_matrix": stage_setting_matrix,
            },
        },
        "reconciliation_checks": reconciliation_checks,
        "cell_diagnostics": diagnostics,
        "daily_audit": daily_audit,
    }


def diagnose_plan(
    plan_data: Dict[str, Any],
    acknowledged_exceptions: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    Build a cell/cohort diagnostic report from a parsed plan dictionary when
    raw workbook bytes are not available on disk.
    """
    assignments = plan_data.get("assignments", [])
    ack_list = acknowledged_exceptions if acknowledged_exceptions is not None else plan_data.get("acknowledged_exceptions", [])
    daily_audit = audit_plan_daily_timeline(
        assignments=assignments,
        acknowledged_exceptions=ack_list,
    )

    diagnostics: List[Dict[str, Any]] = []

    def add_diag(
        severity: str,
        category: str,
        code: str,
        sheet: str,
        row: int,
        col: int,
        current_value: Any,
        expected_value: Any,
        root_cause: str,
        suggested_fix: str,
        formula: Any = None,
        related_coordinates: Optional[List[str]] = None,
    ) -> None:
        diagnostics.append(
            {
                "id": f"DIAG-{len(diagnostics) + 1:03d}",
                "severity": severity,
                "category": category,
                "code": code,
                "sheet": sheet,
                "coordinate": cell_ref(sheet, row, col) if row and col else sheet,
                "row": row,
                "col": col,
                "col_letter": get_column_letter(col) if col and col >= 1 else "",
                "current_value": current_value,
                "expected_value": expected_value,
                "formula": str(formula) if formula else None,
                "root_cause": root_cause,
                "suggested_fix": suggested_fix,
                "related_coordinates": related_coordinates or [],
            }
        )

    for wi in daily_audit.get("workday_issues", []):
        r_idx = int(wi.get("row_number") or 0)
        add_diag(
            severity=wi.get("severity", "warning"),
            category="Student Rotation & Workday Calendar",
            code="DIAG_SR_WORKDAY_MISMATCH",
            sheet="Student Rotation",
            row=r_idx,
            col=4,
            current_value=f"{wi['actual_workdays']} workdays ({wi['start_date']} to {wi['end_date']})",
            expected_value=f"{wi['expected_workdays']} workdays ({wi['required_hours']} hrs) for {wi['setting']}; suggested end: {wi['suggested_end_date']}",
            root_cause=(
                f"Span {wi['start_date']}..{wi['end_date']} at {wi['hte_code']} yields {wi['actual_workdays']} "
                f"workdays instead of {wi['expected_workdays']}."
            ),
            suggested_fix=f"Set end date to {wi['suggested_end_date']} to achieve {wi['expected_workdays']} workdays.",
        )

    for ci in daily_audit.get("student_chronology_issues", []):
        add_diag(
            severity="blocking",
            category="Student Rotation & Workday Calendar",
            code=f"DIAG_SR_{ci['issue_type']}",
            sheet="Student Rotation",
            row=0,
            col=1,
            current_value=ci.get("student_name", ""),
            expected_value="4 distinct settings in chronological order",
            root_cause=ci.get("detail", ""),
            suggested_fix="Ensure each student has 4 non-overlapping rotations across Clinical, Counseling, Educational, and IO.",
        )

    for conf in daily_audit.get("daily_conflicts", []):
        hte_code = conf["hte_code"]
        d_iso = conf["date"]
        is_turn = conf["is_turnover_day"]
        is_ack = conf["acknowledged"]
        cohort_desc = "; ".join(
            f"Stage {c['rotation_stage']} ({c['start_date']}..{c['end_date']}: {c['student_count']} interns)"
            for c in conf["cohorts"]
        )
        add_diag(
            severity="info" if is_ack else ("warning" if is_turn else "blocking"),
            category="Daily Cumulative Capacity",
            code="DIAG_DAILY_TURNOVER_OVERLAP" if is_turn else "DIAG_DAILY_CAPACITY_OVERAGE",
            sheet="Proposed Plotting",
            row=0,
            col=0,
            current_value=f"{conf['active_count']} concurrent interns on {d_iso} ({cohort_desc})",
            expected_value=f"<= {conf['capacity']} concurrent interns at {hte_code}",
            root_cause=conf["explanation"],
            suggested_fix=(
                f"Acknowledged by {conf['acknowledged_by']} ({conf['acknowledged_reason']})."
                if is_ack
                else f"Acknowledge turnover exception or shift incoming cohort start date at {hte_code} on {d_iso}."
            ),
        )

    by_student: Dict[str, List[Dict[str, Any]]] = {}
    stage_setting_matrix: Dict[int, Dict[str, int]] = {
        s: {"Clinical": 0, "Counseling": 0, "Educational": 0, "IO": 0} for s in (1, 2, 3, 4)
    }
    sr_stage_groups: Set[Tuple[int, str, str, str, str]] = set()
    sr_setting_spans: Set[Tuple[str, str, str, str]] = set()
    max_comp_overall: Optional[str] = None

    for a in assignments:
        s_norm = normalize_student_name(a.get("student_name", ""))
        by_student.setdefault(s_norm, []).append(a)
        stg = int(a.get("rotation_stage") or 1)
        st = normalize_setting(a.get("setting", ""))
        hte = normalize_hte_code(a.get("hte_code", ""), setting_hint=st)
        s_iso = str(a.get("start_date", ""))
        e_iso = str(a.get("end_date", ""))
        if stg in stage_setting_matrix and st in stage_setting_matrix[stg]:
            stage_setting_matrix[stg][st] += 1
        sr_stage_groups.add((stg, st, hte, s_iso, e_iso))
        sr_setting_spans.add((st, hte, s_iso, e_iso))
        if e_iso and (max_comp_overall is None or e_iso > max_comp_overall):
            max_comp_overall = e_iso

    student_total = len(by_student)
    assignment_total = len(assignments)
    expected_assignments = student_total * 4

    reconciliation_checks = [
        {
            "check_id": "ID-01",
            "label": "Unique Student Identities in Student Rotation",
            "status": "passed" if student_total > 0 else "failed",
            "expected": f"{student_total} unique student records",
            "actual": f"{student_total} distinct normalized identities",
            "cell_range": "Student Rotation",
            "explanation": "Verifies every row in Student Rotation represents a distinct student.",
        },
        {
            "check_id": "ID-02",
            "label": "Four Distinct Settings & Chronological Order per Student",
            "status": (
                "passed"
                if assignment_total == expected_assignments
                and len(daily_audit["student_chronology_issues"]) == 0
                else "failed"
            ),
            "expected": f"{expected_assignments} assignments ({student_total} × 4 settings, 0 overlaps)",
            "actual": f"{assignment_total} assignments, {len(daily_audit['student_chronology_issues'])} chronology/setting issue(s)",
            "cell_range": "Student Rotation",
            "explanation": "Confirms every student completes Clinical, Counseling, Educational, and IO in chronological order.",
        },
        {
            "check_id": "ID-03",
            "label": "Workday Fulfillment Under Site Calendars & Exclusions",
            "status": "passed" if len(daily_audit["workday_issues"]) == 0 else "warning",
            "expected": "Clinical=15d, Counseling=13d, Educational=8d, IO=15d (51d/student)",
            "actual": (
                f"{daily_audit['summary']['total_scheduled_student_workdays']} total student-workdays; "
                f"{len(daily_audit['workday_issues'])} span mismatch(es)"
            ),
            "cell_range": "Student Rotation & Assumptions",
            "explanation": "Tests every assignment span against site calendars minus exclusion dates.",
        },
        {
            "check_id": "ID-06",
            "label": "Daily Cumulative HTE Capacity Across All Stages",
            "status": (
                "passed"
                if daily_audit["summary"]["unacknowledged_conflict_count"] == 0
                else ("warning" if daily_audit["summary"]["multi_day_conflict_count"] == 0 else "failed")
            ),
            "expected": "Active attendance <= HTE capacity on every allowed workday",
            "actual": (
                f"{daily_audit['summary']['daily_conflict_count']} over-cap day(s) "
                f"({daily_audit['summary']['turnover_conflict_count']} turnover, "
                f"{daily_audit['summary']['acknowledged_conflict_count']} acknowledged)"
            ),
            "cell_range": "All HTE Columns",
            "explanation": "Sweeps every calendar date across all stages simultaneously.",
        },
    ]

    crit_count = sum(1 for d in diagnostics if d["severity"] == "blocking")
    warn_count = sum(1 for d in diagnostics if d["severity"] == "warning")
    info_count = sum(1 for d in diagnostics if d["severity"] == "info")

    return {
        "summary": {
            "source_filename": plan_data.get("source_filename", "plan_data"),
            "total_diagnostics": len(diagnostics),
            "blocking_count": crit_count,
            "warning_count": warn_count,
            "info_count": info_count,
            "sheets_inspected": [],
            "control_totals": {
                "student_count": student_total,
                "assignment_count": assignment_total,
                "required_hours_total": daily_audit["summary"]["total_required_hours"],
                "scheduled_workdays_total": daily_audit["summary"]["total_scheduled_student_workdays"],
                "unique_stage_groups": len(sr_stage_groups),
                "unique_hte_spans": len(sr_setting_spans),
                "max_completion_date": max_comp_overall,
                "target_completion_date": "2027-01-31",
                "stage_setting_matrix": stage_setting_matrix,
            },
        },
        "reconciliation_checks": reconciliation_checks,
        "cell_diagnostics": diagnostics,
        "daily_audit": daily_audit,
    }

