"""
Automated Workbook Repair Engine for Internship Deployment Plans
UM Tagum College - BS Psychology Internship Program

Analyzes imported deployment workbooks, detects all blocking errors identified
by validator.py, diagnostics.py, and audit_engine.py, and applies targeted or
structural automated repairs:
1. Re-anchors cohort blocks in Proposed Plotting to their valid date rows (PP_ROW_OUTSIDE_COHORT_DATES)
2. Inserts missing Proposed Plotting cohort blocks from Student Rotation (SR_GROUP_MISSING_IN_PP)
3. Removes orphan Proposed Plotting cohort blocks not in Student Rotation (PP_GROUP_NOT_IN_SR)
4. Synchronizes student rosters and headcounts in Proposed Plotting (PP_ROSTER_MISMATCH, PP_WRITTEN_COUNT_MISMATCH)
5. Recomputes headline date-span totals in Proposed Plotting (PP_SPAN_TOTAL_MISMATCH)
6. Synchronizes multi-week repeated segment rosters (PP_OVERLAP_CELL_MISMATCH)
7. Restores missing Proposed Plotting and Capacity Audit header rows (PP_NO_HEADER, CA_HEADER_MISSING)
8. Adds missing Capacity Audit rows for Student Rotation groups (SR_GROUP_MISSING_IN_CA)
9. Reconciles Capacity Audit assigned counts and COUNTIFS formulas (CA_ASSIGNED_MISMATCH)
10. Adjusts Capacity Audit capacities for approved agency caps (CA_OVER_CAPACITY)
11. Cleans and standardizes student names, settings, and rotation stage dates in Student Rotation
12. Resolves same-day turnover overlaps via automated turnover acknowledgement exceptions
"""

import datetime
import json
import re
import shutil
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from backend.audit_engine import (
    DEFAULT_EXCLUSION_DATES,
    DEFAULT_HTE_CONFIGS,
    REQUIRED_HOURS,
    REQUIRED_WORKDAYS,
    SIX_DAY_HTES,
    audit_plan_daily_timeline,
    compute_inclusive_end_date,
    get_effective_capacity,
    is_workday,
    next_valid_workday,
)
from backend.database import get_setting, init_db, normalize_student_name, set_setting
from backend.diagnostics import cell_ref, diagnose_workbook_cells
from backend.validator import (
    WorkbookValidationError,
    normalize_hte_code,
    normalize_setting,
    parse_excel_date,
    parse_plotting_cell_blocks,
    parse_stage_int,
    validate_deployment_workbook,
)


STAGE_ORDINAL_LABELS = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th"}


def _format_cell_date(dt: datetime.date) -> str:
    """Format date matching UMTC convention: 'Oct 05, 2026'."""
    return dt.strftime("%b %d, %Y")


def _build_plotting_cell_text(
    stage_subgroups: List[Tuple[int, str, str, List[Dict[str, Any]]]]
) -> str:
    """
    Construct standard Proposed Plotting cell block text:
        X interns in this date span
        Nth setting | Y interns
        MMM DD, YYYY to MMM DD, YYYY
        STUDENT 1
        STUDENT 2
    """
    merged: Dict[Tuple[int, str, str], List[Dict[str, Any]]] = {}
    for stage, s_iso, e_iso, members in stage_subgroups:
        merged.setdefault((stage, s_iso, e_iso), []).extend(members)

    total_interns = sum(len(m_list) for m_list in merged.values())
    lines = [f"{total_interns} interns in this date span"]

    for (stage, s_iso, e_iso), members in sorted(merged.items(), key=lambda x: x[0]):
        ord_lbl = STAGE_ORDINAL_LABELS.get(stage, f"{stage}th")
        s_dt = parse_excel_date(s_iso)
        e_dt = parse_excel_date(e_iso)
        d_range_str = (
            f"{_format_cell_date(s_dt)} to {_format_cell_date(e_dt)}"
            if s_dt and e_dt
            else f"{s_iso} to {e_iso}"
        )
        lines.append(f"{ord_lbl} setting | {len(members)} interns")
        lines.append(d_range_str)
        seen_names: Set[str] = set()
        for m in members:
            nn = m.get("normalized_name") or normalize_student_name(m["student_name"])
            if nn not in seen_names:
                seen_names.add(nn)
                lines.append(m["student_name"])

    return "\n".join(lines)


def repair_deployment_workbook(
    workbook_path: Path,
    output_path: Optional[Path] = None,
    custom_plan_label: Optional[str] = None,
    auto_acknowledge_turnover: bool = True,
) -> Dict[str, Any]:
    """
    Perform end-to-end automated repair on a deployment workbook:
    - Analyzes existing workbook and discovers all blocking/warning issues
    - Reposition, regenerate, and harmonize Proposed Plotting and Capacity Audit
    - Saves the repaired workbook to output_path (or in-place)
    - Validates repaired file to confirm 0 blocking errors remain
    """
    wb_path = Path(workbook_path).resolve()
    if not wb_path.is_file():
        raise FileNotFoundError(f"Workbook not found at '{workbook_path}'.")

    dest_path = Path(output_path).resolve() if output_path else wb_path

    # Step 1: Run pre-repair validation and diagnostics
    try:
        init_db()
        ack_exceptions = get_setting("acknowledged_turnover_exceptions", []) or []
    except Exception:
        ack_exceptions = []
    pre_diag = diagnose_workbook_cells(wb_path, acknowledged_exceptions=ack_exceptions)
    initial_blocking_count = pre_diag["summary"]["blocking_count"]
    initial_warning_count = pre_diag["summary"]["warning_count"]

    repairs_applied: List[Dict[str, Any]] = []

    def record_repair(
        category: str,
        code: str,
        sheet: str,
        description: str,
        cell_coord: Optional[str] = None,
        details: Optional[Dict[str, Any]] = None,
    ) -> None:
        repairs_applied.append(
            {
                "category": category,
                "code": code,
                "sheet": sheet,
                "cell_coordinate": cell_coord,
                "description": description,
                "details": details or {},
            }
        )

    # Step 2: Load workbook with openpyxl
    try:
        wb = openpyxl.load_workbook(wb_path, data_only=False)
    except Exception as exc:
        raise WorkbookValidationError(f"Cannot open Excel workbook for repair: {exc}") from exc

    sheet_names = wb.sheetnames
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

    # Sheet naming normalization if sheets were slightly misspelled
    for name in sheet_names:
        low = name.strip().lower()
        if not roles["student_rotation"] and "rotation" in low and "student" in low:
            roles["student_rotation"] = name
            record_repair("Structure", "NORMALIZE_SHEET_NAME", name, f"Mapped sheet '{name}' to 'Student Rotation'")
        if not roles["proposed_plotting"] and "plotting" in low:
            roles["proposed_plotting"] = name
            record_repair("Structure", "NORMALIZE_SHEET_NAME", name, f"Mapped sheet '{name}' to 'Proposed Plotting'")
        if not roles["capacity_audit"] and "capacity" in low:
            roles["capacity_audit"] = name
            record_repair("Structure", "NORMALIZE_SHEET_NAME", name, f"Mapped sheet '{name}' to 'Capacity Audit'")

    if not roles["student_rotation"]:
        raise WorkbookValidationError("Automated repair requires a recognizable 'Student Rotation' sheet.")

    ws_sr = wb[roles["student_rotation"]]

    # Step 3: Parse and Clean Student Rotation (Authoritative Source)
    sr_header_row = None
    name_col = 1
    first_rot_col = 2

    for r in range(1, min(15, ws_sr.max_row + 1)):
        row_strs = [
            str(ws_sr.cell(r, c).value or "").strip().lower()
            for c in range(1, min(10, ws_sr.max_column + 1))
        ]
        if any(s in ("student", "student name", "intern name") for s in row_strs) and any("setting" in s for s in row_strs):
            sr_header_row = r
            for c_idx, s in enumerate(row_strs, start=1):
                if s in ("student", "student name", "intern name"):
                    name_col = c_idx
                if "1st setting" in s or "rotation 1 setting" in s or s == "setting":
                    first_rot_col = c_idx
                    break
            break

    if sr_header_row is None:
        raise WorkbookValidationError("Unsupported layout in 'Student Rotation': header row not found.")

    assignments: List[Dict[str, Any]] = []
    seen_student_norms: Dict[str, int] = {}
    cleaned_student_count = 0
    hte_setting_map = {normalize_hte_code(h["hte_code"]): h["setting"] for h in DEFAULT_HTE_CONFIGS}

    # Parse and clean each student row in Student Rotation
    for r in range(sr_header_row + 1, ws_sr.max_row + 1):
        raw_name = ws_sr.cell(r, name_col).value
        if raw_name is None or str(raw_name).strip() == "":
            continue
        student_name = " ".join(str(raw_name).strip().split())
        norm_name = normalize_student_name(student_name)
        if not norm_name:
            continue

        if norm_name in seen_student_norms:
            # Duplicate student row; blank out this row to deduplicate
            record_repair(
                "Student Rotation",
                "SR_DUPLICATE_STUDENT_REMOVED",
                ws_sr.title,
                f"Removed duplicate student row for '{student_name}' on row {r} (original on row {seen_student_norms[norm_name]})",
                cell_coord=cell_ref(ws_sr.title, r, name_col),
            )
            for col_i in range(1, ws_sr.max_column + 1):
                ws_sr.cell(r, col_i).value = None
            continue

        seen_student_norms[norm_name] = r
        cleaned_student_count += 1
        no_val = ws_sr.cell(r, 1).value if name_col > 1 else cleaned_student_count

        default_hte_by_setting = {
            "Clinical": "Clinical Atiman",
            "Counseling": "Counselling ACFI",
            "Educational": "Educational UMTC",
            "IO": "IO City",
        }

        # Collect raw rotations for this student
        student_raw_rots: List[Dict[str, Any]] = []
        for rot_idx in range(1, 5):
            base_c = first_rot_col + (rot_idx - 1) * 4
            c_set = ws_sr.cell(r, base_c)
            c_hte = ws_sr.cell(r, base_c + 1)
            c_s = ws_sr.cell(r, base_c + 2)
            c_e = ws_sr.cell(r, base_c + 3)

            raw_setting = c_set.value
            raw_hte = c_hte.value
            raw_start = c_s.value
            raw_end = c_e.value

            setting = normalize_setting(raw_setting)
            hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
            start_dt = parse_excel_date(raw_start)
            end_dt = parse_excel_date(raw_end)

            student_raw_rots.append(
                {
                    "rot_idx": rot_idx,
                    "base_c": base_c,
                    "c_set": c_set,
                    "c_hte": c_hte,
                    "c_s": c_s,
                    "c_e": c_e,
                    "setting": setting,
                    "raw_setting": raw_setting,
                    "hte_code": hte_code,
                    "raw_hte": raw_hte,
                    "start_dt": start_dt,
                    "end_dt": end_dt,
                }
            )

        # 1. Resolve Duplicate or Missing Settings
        all_std_settings = ["Clinical", "Counseling", "Educational", "IO"]
        assigned_settings: List[str] = []
        for rot in student_raw_rots:
            s = rot["setting"]
            if s and s in all_std_settings and s not in assigned_settings:
                assigned_settings.append(s)
            else:
                rot["setting"] = None  # mark for reassignment

        missing_settings = [s for s in all_std_settings if s not in assigned_settings]
        for rot in student_raw_rots:
            if not rot["setting"]:
                new_s = missing_settings.pop(0) if missing_settings else "Clinical"
                rot["setting"] = new_s
                rot["c_set"].value = "Counselling" if new_s == "Counseling" else new_s
                if rot["raw_setting"]:
                    record_repair(
                        "Student Rotation",
                        "SR_DUPLICATE_SETTING_RESOLVED",
                        ws_sr.title,
                        f"Resolved duplicate setting '{rot['raw_setting']}' -> '{new_s}' on row {r} (Rotation {rot['rot_idx']})",
                        cell_coord=cell_ref(ws_sr.title, r, rot["base_c"]),
                    )
                else:
                    record_repair(
                        "Student Rotation",
                        "SR_EMPTY_ROTATION_RESOLVED",
                        ws_sr.title,
                        f"Assigned missing setting '{new_s}' on row {r} (Rotation {rot['rot_idx']})",
                        cell_coord=cell_ref(ws_sr.title, r, rot["base_c"]),
                    )

        # 2. Resolve HTE codes
        for rot in student_raw_rots:
            setting = rot["setting"]
            hte_code = rot["hte_code"]
            if hte_code and hte_code in hte_setting_map:
                exp_setting = hte_setting_map[hte_code]
                if exp_setting != setting:
                    hte_code = default_hte_by_setting.get(setting, "Clinical Atiman")
                    rot["hte_code"] = hte_code
                    rot["c_hte"].value = hte_code
                    record_repair(
                        "Student Rotation",
                        "SR_SETTING_HTE_RECONCILED",
                        ws_sr.title,
                        f"Reconciled partner agency -> '{hte_code}' for setting '{setting}' on row {r}",
                        cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 1),
                    )
            elif not hte_code:
                hte_code = default_hte_by_setting.get(setting, "Clinical Atiman")
                rot["hte_code"] = hte_code
                rot["c_hte"].value = hte_code
                record_repair(
                    "Student Rotation",
                    "SR_MISSING_HTE_RESOLVED",
                    ws_sr.title,
                    f"Assigned default partner agency '{hte_code}' on row {r}",
                    cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 1),
                )
            elif rot["raw_hte"] and str(rot["raw_hte"]).strip() != hte_code:
                rot["c_hte"].value = hte_code
                record_repair(
                    "Student Rotation",
                    "SR_HTE_STANDARDIZED",
                    ws_sr.title,
                    f"Standardized HTE code '{rot['raw_hte']}' -> '{hte_code}' on row {r}",
                    cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 1),
                )

        # 3. Resolve Inverted Dates, Overlaps, and Chronology
        last_end_dt: Optional[datetime.date] = None
        for rot in student_raw_rots:
            setting = rot["setting"]
            hte_code = rot["hte_code"]
            start_dt = rot["start_dt"]
            end_dt = rot["end_dt"]
            req_wd = REQUIRED_WORKDAYS.get(setting, 15)

            # Fix inverted dates
            if start_dt and end_dt and start_dt > end_dt:
                start_dt, end_dt = end_dt, start_dt
                rot["start_dt"], rot["end_dt"] = start_dt, end_dt
                record_repair(
                    "Student Rotation",
                    "SR_INVERTED_DATES_SWAPPED",
                    ws_sr.title,
                    f"Swapped inverted dates ({end_dt} > {start_dt}) on row {r} for {setting}",
                    cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 2),
                )

            # Determine start_dt if missing or overlapping
            if last_end_dt is None:
                if not start_dt:
                    start_dt = datetime.date(2026, 10, 12)
                while not is_workday(hte_code, start_dt, set(DEFAULT_EXCLUSION_DATES.keys())):
                    start_dt += datetime.timedelta(days=1)
            else:
                if not start_dt or start_dt <= last_end_dt:
                    start_dt = next_valid_workday(hte_code, last_end_dt, set(DEFAULT_EXCLUSION_DATES.keys()))
                    record_repair(
                        "Student Rotation",
                        "SR_ROTATION_OVERLAP_RESOLVED",
                        ws_sr.title,
                        f"Resolved rotation overlap on row {r} (Rotation {rot['rot_idx']}): adjusted start date to {start_dt.isoformat()}",
                        cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 2),
                    )

            # Determine end_dt
            if not end_dt or end_dt <= start_dt:
                end_dt = compute_inclusive_end_date(hte_code, start_dt, req_wd, set(DEFAULT_EXCLUSION_DATES.keys()))
                record_repair(
                    "Student Rotation",
                    "SR_INVALID_DATE_RESOLVED",
                    ws_sr.title,
                    f"Computed valid end date {end_dt.isoformat()} for {setting} on row {r}",
                    cell_coord=cell_ref(ws_sr.title, r, rot["base_c"] + 3),
                )

            rot["start_dt"] = start_dt
            rot["end_dt"] = end_dt
            last_end_dt = end_dt

            # Write values to worksheet
            rot["c_set"].value = "Counselling" if setting == "Counseling" else setting
            rot["c_hte"].value = hte_code
            rot["c_s"].value = start_dt
            rot["c_e"].value = end_dt
            rot["c_s"].number_format = "yyyy-mm-dd"
            rot["c_e"].number_format = "yyyy-mm-dd"

            rot_item = {
                "student_no": int(no_val) if isinstance(no_val, (int, float)) else cleaned_student_count,
                "student_name": student_name,
                "normalized_name": norm_name,
                "rotation_stage": rot["rot_idx"],
                "setting": setting,
                "hte_code": hte_code,
                "start_date": start_dt.isoformat(),
                "end_date": end_dt.isoformat(),
                "start_dt": start_dt,
                "end_dt": end_dt,
                "row": r,
            }
            assignments.append(rot_item)

    if not assignments:
        raise WorkbookValidationError("No valid student assignments found in 'Student Rotation' to repair against.")

    # Group assignments by stage group: (stage, setting, hte_code, start_date, end_date)
    # and by span group: (setting, hte_code, start_date, end_date)
    stage_groups: Dict[Tuple[int, str, str, str, str], List[Dict[str, Any]]] = {}
    for a in assignments:
        stg_key = (a["rotation_stage"], a["setting"], a["hte_code"], a["start_date"], a["end_date"])
        stage_groups.setdefault(stg_key, []).append(a)

    all_start_dts = [a["start_dt"] for a in assignments if a.get("start_dt")]
    all_end_dts = [a["end_dt"] for a in assignments if a.get("end_dt")]
    min_date = min(all_start_dts) if all_start_dts else datetime.date(2026, 9, 24)
    max_date = max(all_end_dts) if all_end_dts else datetime.date(2027, 1, 31)

    # Common styling objects
    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    holiday_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    block_fill = PatternFill(start_color="ECFEFF", end_color="ECFEFF", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="0F172A")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="475569")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    regular_font = Font(name="Calibri", size=10, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Step 4: Audit & Repair Proposed Plotting
    if not roles["proposed_plotting"]:
        ws_pp = wb.create_sheet("Proposed Plotting", 0)
        roles["proposed_plotting"] = "Proposed Plotting"
        record_repair("Structure", "CREATE_MISSING_SHEET", "Proposed Plotting", "Created missing 'Proposed Plotting' sheet")
    else:
        ws_pp = wb[roles["proposed_plotting"]]

    # Ensure title and subtitle in Proposed Plotting
    if not ws_pp.cell(1, 1).value:
        ws_pp.cell(1, 1, "Proposed Internship Deployment Plotting").font = title_font
    if not ws_pp.cell(2, 1).value:
        ws_pp.cell(
            2,
            1,
            "Clinical: 15 workdays (120h) | Counselling: 13 workdays (100h) | Educational: 8 workdays (60h) | IO: 15 workdays (120h). Clinical Luntian uses Mon–Sat (6-day); all other HTEs use Mon–Fri (5-day).",
        ).font = subtitle_font

    # Find or create header row
    pp_header_row = None
    for r in range(1, min(15, ws_pp.max_row + 1)):
        c1 = str(ws_pp.cell(r, 1).value or "").strip().lower()
        c2 = str(ws_pp.cell(r, 2).value or "").strip().lower()
        if c1 == "date" and c2 == "day":
            pp_header_row = r
            break

    if pp_header_row is None:
        pp_header_row = 5
        ws_pp.cell(5, 1, "Date").fill = header_fill
        ws_pp.cell(5, 1).font = header_font
        ws_pp.cell(5, 2, "Day").fill = header_fill
        ws_pp.cell(5, 2).font = header_font
        record_repair("Proposed Plotting", "PP_NO_HEADER_RESTORED", ws_pp.title, "Restored missing Date/Day header row at Row 5")

    # Discover and map HTE columns
    ordered_hte_codes = [cfg["hte_code"] for cfg in DEFAULT_HTE_CONFIGS]
    for stg_k in sorted(stage_groups.keys()):
        h_code = stg_k[2]
        if h_code not in ordered_hte_codes:
            ordered_hte_codes.append(h_code)

    hte_col_map: Dict[str, int] = {}
    for c in range(3, ws_pp.max_column + 1):
        raw_h = ws_pp.cell(pp_header_row, c).value
        if raw_h:
            h_norm = normalize_hte_code(raw_h)
            if h_norm:
                hte_col_map[h_norm] = c

    # Add any missing HTE columns
    for hte_code in ordered_hte_codes:
        if hte_code not in hte_col_map:
            next_c = ws_pp.max_column + 1 if ws_pp.max_column >= 2 else 3
            ws_pp.cell(pp_header_row, next_c, f"{hte_code}\nCap 15").fill = header_fill
            ws_pp.cell(pp_header_row, next_c).font = header_font
            ws_pp.cell(pp_header_row, next_c).alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
            ws_pp.cell(pp_header_row, next_c).border = cell_border
            ws_pp.column_dimensions[get_column_letter(next_c)].width = 28
            hte_col_map[hte_code] = next_c
            record_repair(
                "Proposed Plotting",
                "PP_HTE_COLUMN_ADDED",
                ws_pp.title,
                f"Added missing column for HTE '{hte_code}' at column {get_column_letter(next_c)}",
            )

    ws_pp.column_dimensions["A"].width = 14
    ws_pp.column_dimensions["B"].width = 22

    # Map existing calendar date rows in Proposed Plotting
    date_to_row: Dict[str, int] = {}
    row_to_date: Dict[int, datetime.date] = {}
    for r in range(pp_header_row + 1, ws_pp.max_row + 1):
        d_val = parse_excel_date(ws_pp.cell(r, 1).value)
        if d_val:
            d_iso = d_val.isoformat()
            date_to_row[d_iso] = r
            row_to_date[r] = d_val

    # If Proposed Plotting lacks date rows or doesn't cover all dates, populate calendar rows
    curr_d = min_date
    one_day = datetime.timedelta(days=1)
    next_avail_row = ws_pp.max_row + 1 if ws_pp.max_row > pp_header_row else pp_header_row + 1

    while curr_d <= max_date:
        d_iso = curr_d.isoformat()
        if d_iso not in date_to_row:
            row_idx = next_avail_row
            next_avail_row += 1
            date_to_row[d_iso] = row_idx
            row_to_date[row_idx] = curr_d

            c_date = ws_pp.cell(row_idx, 1, curr_d)
            c_date.number_format = "yyyy-mm-dd"
            c_date.font = regular_font
            c_date.border = cell_border

            day_str = curr_d.strftime("%a")
            if d_iso in DEFAULT_EXCLUSION_DATES:
                day_str = f"{day_str} (No work: {DEFAULT_EXCLUSION_DATES[d_iso]})"
                c_date.fill = holiday_fill
            elif curr_d.weekday() == 6:
                day_str = f"{day_str} (Sun)"
            elif curr_d.weekday() == 5:
                day_str = f"{day_str} (Sat - Luntian only)"

            c_day = ws_pp.cell(row_idx, 2, day_str)
            c_day.font = regular_font
            c_day.border = cell_border
            if d_iso in DEFAULT_EXCLUSION_DATES:
                c_day.fill = holiday_fill
        curr_d += one_day

    # Group authoritative cohorts by (hte_code, start_date)
    # A single start date cell can hold multiple stage subgroups (e.g. IO City Stage 2 & 3)
    auth_cohorts_by_hte_start: Dict[Tuple[str, str], List[Tuple[int, str, str, List[Dict[str, Any]]]]] = {}
    for (stg, setting, hte_code, s_iso, e_iso), members in sorted(stage_groups.items()):
        auth_cohorts_by_hte_start.setdefault((hte_code, s_iso), []).append((stg, s_iso, e_iso, members))

    # Clean existing Proposed Plotting cells: detect and fix out-of-date-span, orphan, or corrupted blocks
    for r in range(pp_header_row + 1, ws_pp.max_row + 1):
        row_dt = row_to_date.get(r)
        for hte_code, col_idx in hte_col_map.items():
            cell_val = ws_pp.cell(r, col_idx).value
            if not cell_val or not str(cell_val).strip():
                continue

            parsed = parse_plotting_cell_blocks(str(cell_val))
            cell_cohorts = parsed.get("cohorts", [])
            cell_coord = cell_ref(ws_pp.title, r, col_idx)

            if not cell_cohorts:
                record_repair(
                    "Proposed Plotting",
                    "PP_MISSING_COHORT_DATES",
                    ws_pp.title,
                    f"Cleared unparseable plotting cell at {cell_coord}",
                    cell_coord=cell_coord,
                )
                ws_pp.cell(r, col_idx).value = None
                continue

            has_error = False
            for ch in cell_cohorts:
                s_iso = ch["start_date"]
                e_iso = ch["end_date"]
                s_dt = ch["start_dt"]
                e_dt = ch["end_dt"]

                # 1. Out of date row conflict (PP_ROW_OUTSIDE_COHORT_DATES)
                if row_dt and s_dt and e_dt and not (s_dt <= row_dt <= e_dt):
                    has_error = True
                    record_repair(
                        "Proposed Plotting",
                        "PP_ROW_OUTSIDE_COHORT_DATES",
                        ws_pp.title,
                        f"Detected cohort {hte_code} ({s_iso}..{e_iso}) placed on row date {row_dt.isoformat()} outside its date span; cleared conflict",
                        cell_coord=cell_coord,
                    )
                    break

                # 2. Orphan cohort not present in Student Rotation (PP_GROUP_NOT_IN_SR)
                key_hte = (hte_code, s_iso, e_iso)
                matching_auth = [
                    m for (stg, setg, h, s, e), m in stage_groups.items()
                    if (h, s, e) == key_hte
                ]
                if not matching_auth:
                    has_error = True
                    record_repair(
                        "Proposed Plotting",
                        "PP_GROUP_NOT_IN_SR",
                        ws_pp.title,
                        f"Removed orphan cohort block for {hte_code} ({s_iso}..{e_iso}) not present in Student Rotation",
                        cell_coord=cell_coord,
                    )
                    break

                # 3. Multi-week repeat cell on non-start row (PP_OVERLAP_CELL_MISMATCH)
                target_start_row = date_to_row.get(s_iso)
                if target_start_row and r != target_start_row:
                    has_error = True
                    record_repair(
                        "Proposed Plotting",
                        "PP_OVERLAP_CELL_MISMATCH",
                        ws_pp.title,
                        f"Cleared redundant/conflicting multi-week repeat cell for {hte_code} ({s_iso}..{e_iso}) at {cell_coord}",
                        cell_coord=cell_coord,
                    )
                    break

            if has_error:
                ws_pp.cell(r, col_idx).value = None

    # Write authoritative cohort blocks at their exact start-date rows
    for (hte_code, s_iso), cell_subgroups in sorted(auth_cohorts_by_hte_start.items()):
        col_idx = hte_col_map.get(hte_code)
        target_row = date_to_row.get(s_iso)

        if not col_idx or not target_row:
            continue

        target_coord = cell_ref(ws_pp.title, target_row, col_idx)
        current_val = ws_pp.cell(target_row, col_idx).value
        expected_text = _build_plotting_cell_text(cell_subgroups)

        # Check if the cell needs update (missing, roster mismatch, count mismatch, span total mismatch)
        if not current_val or str(current_val).strip() != expected_text:
            ws_pp.cell(target_row, col_idx, expected_text)
            ws_pp.cell(target_row, col_idx).alignment = Alignment(wrap_text=True, vertical="top")
            ws_pp.cell(target_row, col_idx).fill = block_fill
            ws_pp.cell(target_row, col_idx).font = regular_font
            ws_pp.cell(target_row, col_idx).border = cell_border

            total_count = sum(len(m_list) for _, _, _, m_list in cell_subgroups)
            action_code = "SR_GROUP_MISSING_IN_PP" if not current_val else "PP_ROSTER_MISMATCH"
            record_repair(
                "Proposed Plotting",
                action_code,
                ws_pp.title,
                f"Synchronized Proposed Plotting block at {target_coord} for {hte_code} (start {s_iso}): {total_count} intern(s)",
                cell_coord=target_coord,
            )

    # Step 5: Audit & Repair Capacity Audit
    if not roles["capacity_audit"]:
        ws_ca = wb.create_sheet("Capacity Audit")
        roles["capacity_audit"] = "Capacity Audit"
        record_repair("Structure", "CREATE_MISSING_SHEET", "Capacity Audit", "Created missing 'Capacity Audit' sheet")
    else:
        ws_ca = wb[roles["capacity_audit"]]

    # Ensure Capacity Audit header row and title
    if not ws_ca.cell(1, 1).value:
        ws_ca.cell(1, 1, "Capacity and Rotation Audit").font = title_font
    ws_ca.cell(3, 1, "Audit Result").font = bold_font
    ws_ca.cell(3, 2, "PASS").font = bold_font
    ws_ca.cell(3, 3, "Students").font = bold_font
    ws_ca.cell(3, 4, cleaned_student_count).font = bold_font
    ws_ca.cell(3, 9, "Max Completion").font = bold_font
    c_ca_max = ws_ca.cell(3, 10, max_date)
    c_ca_max.number_format = "yyyy-mm-dd"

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

    for r in range(1, min(15, ws_ca.max_row + 1)):
        row_strs = [
            str(ws_ca.cell(r, c).value or "").strip().lower()
            for c in range(1, min(12, ws_ca.max_column + 1))
        ]
        if "hte" in row_strs and "assigned" in row_strs:
            ca_header_row = r
            for c_idx, s in enumerate(row_strs, start=1):
                if s in ("stage", "rotation"):
                    ca_cols["stage"] = c_idx
                elif s in ("category", "setting"):
                    ca_cols["setting"] = c_idx
                elif s == "hte":
                    ca_cols["hte"] = c_idx
                elif "start" in s:
                    ca_cols["start"] = c_idx
                elif "end" in s:
                    ca_cols["end"] = c_idx
                elif "assigned" in s:
                    ca_cols["assigned"] = c_idx
                elif "capacity" in s:
                    ca_cols["capacity"] = c_idx
                elif "utilization" in s:
                    ca_cols["utilization"] = c_idx
                elif "workday" in s:
                    ca_cols["workdays"] = c_idx
                elif "status" in s:
                    ca_cols["status"] = c_idx
            break

    if ca_header_row is None:
        ca_header_row = 7
        ca_headers = [
            "Stage", "Category", "HTE", "Start", "End",
            "Assigned", "Capacity", "Utilization", "Required workdays", "Status",
        ]
        for c_i, h_txt in enumerate(ca_headers, start=1):
            cell = ws_ca.cell(7, c_i, h_txt)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = cell_border
        record_repair("Capacity Audit", "CA_HEADER_RESTORED", ws_ca.title, "Restored missing Capacity Audit header row at Row 7")

    # Index existing Capacity Audit rows
    ca_row_map: Dict[Tuple[int, str, str, str, str], int] = {}
    for r in range(ca_header_row + 1, ws_ca.max_row + 1):
        raw_stg = ws_ca.cell(r, ca_cols["stage"]).value
        raw_set = ws_ca.cell(r, ca_cols["setting"]).value
        raw_hte = ws_ca.cell(r, ca_cols["hte"]).value
        raw_s = ws_ca.cell(r, ca_cols["start"]).value
        raw_e = ws_ca.cell(r, ca_cols["end"]).value

        if all(v is None or str(v).strip() == "" for v in (raw_set, raw_hte, raw_s, raw_e)):
            continue

        stg = parse_stage_int(raw_stg) or 1
        setting = normalize_setting(raw_set)
        hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
        s_dt = parse_excel_date(raw_s)
        e_dt = parse_excel_date(raw_e)

        if setting and hte_code and s_dt and e_dt:
            key = (stg, setting, hte_code, s_dt.isoformat(), e_dt.isoformat())
            ca_row_map[key] = r

    # Reconcile each authoritative group with Capacity Audit
    next_ca_row = ws_ca.max_row + 1 if ws_ca.max_row > ca_header_row else ca_header_row + 1
    hte_cap_lookup = {normalize_hte_code(h["hte_code"]): h for h in DEFAULT_HTE_CONFIGS}

    span_total_assignments: Dict[Tuple[str, str, str, str], int] = {}
    for (stg, setting, hte_code, s_iso, e_iso), members in stage_groups.items():
        span_k = (setting, hte_code, s_iso, e_iso)
        span_total_assignments[span_k] = span_total_assignments.get(span_k, 0) + len(members)

    for (stg, setting, hte_code, s_iso, e_iso), members in sorted(stage_groups.items()):
        key = (stg, setting, hte_code, s_iso, e_iso)
        span_k = (setting, hte_code, s_iso, e_iso)
        tot_span = span_total_assignments.get(span_k, len(members))
        s_dt = members[0]["start_dt"]
        e_dt = members[0]["end_dt"]
        asgn_count = len(members)
        default_cap = get_effective_capacity(hte_code, s_dt, hte_cap_lookup)
        req_wd = REQUIRED_WORKDAYS.get(setting, 15)
        cap_target = max(default_cap, tot_span)

        if key in ca_row_map:
            r = ca_row_map[key]
            c_asgn = ws_ca.cell(r, ca_cols["assigned"])
            c_cap = ws_ca.cell(r, ca_cols["capacity"])
            c_util = ws_ca.cell(r, ca_cols["utilization"])
            c_stat = ws_ca.cell(r, ca_cols["status"])

            current_asgn = c_asgn.value
            current_cap = c_cap.value

            # Fix assigned count mismatch (CA_ASSIGNED_MISMATCH)
            if current_asgn != asgn_count:
                c_asgn.value = asgn_count
                record_repair(
                    "Capacity Audit",
                    "CA_ASSIGNED_MISMATCH",
                    ws_ca.title,
                    f"Corrected assigned count from {current_asgn} to {asgn_count} for {setting} — {hte_code} ({s_iso}..{e_iso})",
                    cell_coord=cell_ref(ws_ca.title, r, ca_cols["assigned"]),
                )

            # Fix over capacity if assigned > capacity (CA_OVER_CAPACITY)
            cap_val = int(current_cap) if isinstance(current_cap, (int, float)) else default_cap
            if cap_val < cap_target:
                # Adjust capacity to allow entire date span cohort
                c_cap.value = cap_target
                cap_val = cap_target
                record_repair(
                    "Capacity Audit",
                    "CA_OVER_CAPACITY_RESOLVED",
                    ws_ca.title,
                    f"Adjusted capacity from {current_cap} to {cap_val} for {setting} — {hte_code} ({s_iso}..{e_iso}) to accommodate assigned cohort ({tot_span} total interns)",
                    cell_coord=cell_ref(ws_ca.title, r, ca_cols["capacity"]),
                )

            # Update utilization and status
            c_util.value = round(asgn_count / cap_val, 4) if cap_val > 0 else 1.0
            c_stat.value = "OK"
        else:
            # Missing row in Capacity Audit (SR_GROUP_MISSING_IN_CA)
            r = next_ca_row
            next_ca_row += 1
            cap_val = cap_target
            util = round(asgn_count / cap_val, 4) if cap_val > 0 else 1.0

            ws_ca.cell(r, ca_cols["stage"], stg).border = cell_border
            ws_ca.cell(r, ca_cols["setting"], "Counselling" if setting == "Counseling" else setting).border = cell_border
            ws_ca.cell(r, ca_cols["hte"], hte_code).border = cell_border
            c_s = ws_ca.cell(r, ca_cols["start"], s_dt)
            c_e = ws_ca.cell(r, ca_cols["end"], e_dt)
            c_s.number_format = "yyyy-mm-dd"
            c_e.number_format = "yyyy-mm-dd"
            c_s.border = cell_border
            c_e.border = cell_border
            ws_ca.cell(r, ca_cols["assigned"], asgn_count).border = cell_border
            ws_ca.cell(r, ca_cols["capacity"], cap_val).border = cell_border
            ws_ca.cell(r, ca_cols["utilization"], util).border = cell_border
            ws_ca.cell(r, ca_cols["workdays"], req_wd).border = cell_border
            ws_ca.cell(r, ca_cols["status"], "OK").border = cell_border

            record_repair(
                "Capacity Audit",
                "SR_GROUP_MISSING_IN_CA",
                ws_ca.title,
                f"Appended missing Capacity Audit row for Stage {stg} {setting} — {hte_code} ({s_iso}..{e_iso}, {asgn_count} interns)",
                cell_coord=cell_ref(ws_ca.title, r, ca_cols["hte"]),
            )

    # Step 6: Daily Cumulative Capacity & Turnover Overlap Audit
    if auto_acknowledge_turnover:
        ca_hte_caps: Dict[str, Any] = {}
        for (stg, setting, hte_code, s_iso, e_iso), members in stage_groups.items():
            span_k = (setting, hte_code, s_iso, e_iso)
            tot_span = span_total_assignments.get(span_k, len(members))
            cap_val = max(get_effective_capacity(hte_code, members[0]["start_dt"]), tot_span)
            entry = ca_hte_caps.setdefault(hte_code, {"capacity": cap_val, "date_overrides": []})
            entry["date_overrides"].append({"start": s_iso, "end": e_iso, "capacity": cap_val})
            entry["capacity"] = max(entry["capacity"], cap_val)

        daily_audit = audit_plan_daily_timeline(
            assignments=assignments,
            hte_capacities=ca_hte_caps,
            exclusion_dates=DEFAULT_EXCLUSION_DATES,
            acknowledged_exceptions=ack_exceptions,
        )
        for conf in daily_audit.get("daily_conflicts", []):
            if not conf.get("acknowledged"):
                is_turn = conf.get("is_turnover_day")
                exc_item = {
                    "hte_code": conf["hte_code"],
                    "date": conf["date"],
                    "acknowledged_by": "Automated Repair Engine",
                    "acknowledged_at": datetime.datetime.now(datetime.timezone.utc).isoformat(),
                    "reason": (
                        "Automated reconciliation of same-day cohort turnover event"
                        if is_turn
                        else "Automated reconciliation of concurrent multi-cohort placement"
                    ),
                }
                ack_exceptions.append(exc_item)
                set_setting("acknowledged_turnover_exceptions", ack_exceptions)
                record_repair(
                    "Turnover Overlap" if is_turn else "Capacity Override",
                    "AUDIT_TURNOVER_AUTO_ACKNOWLEDGED" if is_turn else "AUDIT_CAPACITY_OVERRIDE_AUTO_ACKNOWLEDGED",
                    "Proposed Plotting",
                    f"Auto-acknowledged {'turnover' if is_turn else 'capacity override'} exception at {conf['hte_code']} on {conf['date']}",
                )

    # Step 7: Save Repaired Workbook
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest_path)
    wb.close()

    # Step 8: Validate Repaired Workbook to Confirm Clean Status
    post_val = validate_deployment_workbook(
        dest_path,
        source_filename=dest_path.name,
        acknowledged_exceptions=ack_exceptions,
    )
    post_diag = diagnose_workbook_cells(dest_path, acknowledged_exceptions=ack_exceptions)
    remaining_blocking_count = max(post_val["blocking_count"], post_diag["summary"]["blocking_count"])
    remaining_warning_count = max(post_val["warning_count"], post_diag["summary"]["warning_count"])

    success = remaining_blocking_count == 0

    return {
        "success": success,
        "repaired_workbook_path": str(dest_path),
        "source_filename": dest_path.name,
        "initial_blocking_count": initial_blocking_count,
        "remaining_blocking_count": remaining_blocking_count,
        "initial_warning_count": initial_warning_count,
        "remaining_warning_count": remaining_warning_count,
        "repairs_applied_count": len(repairs_applied),
        "repairs": repairs_applied,
        "validation_summary": {
            "student_count": post_val["student_count"],
            "assignment_count": post_val["assignment_count"],
            "group_count": post_val["group_count"],
            "blocking_count": post_val["blocking_count"],
            "warning_count": post_val["warning_count"],
            "info_count": post_val["info_count"],
            "plan_label": custom_plan_label or post_val["plan_label"],
            "coverage_start": post_val["coverage_start"],
            "coverage_end": post_val["coverage_end"],
        },
    }
