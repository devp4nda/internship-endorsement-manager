import datetime
import hashlib
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from backend.database import normalize_student_name


SETTING_NORMALIZATION = {
    "CLINICAL": "Clinical",
    "COUNSELING": "Counseling",
    "COUNSELLING": "Counseling",
    "EDUCATIONAL": "Educational",
    "IO": "IO",
    "I-O": "IO",
    "I/O": "IO",
    "INDUSTRIAL": "IO",
    "INDUSTRIAL/ORGANIZATIONAL": "IO",
}


# Canonical short HTE codes and display HTE names
CANONICAL_HTE_MAP = {
    "CLINICAL ATIMAN": "Clinical Atiman",
    "ATIMAN": "Clinical Atiman",
    "CLINICAL HIRAYA": "Clinical Hiraya",
    "HIRAYA": "Clinical Hiraya",
    "CLINICAL LUNTIAN": "Clinical Luntian",
    "LUNTIAN": "Clinical Luntian",
    "LUNTIAN PARAISO": "Clinical Luntian",
    "COUNSELLING ACFI": "Counselling ACFI",
    "COUNSELING ACFI": "Counselling ACFI",
    "ACFI": "Counselling ACFI",
    "COUNSELLING ASSUMPTA": "Counselling Assumpta",
    "COUNSELING ASSUMPTA": "Counselling Assumpta",
    "EDUCATIONAL ASSUMPTA": "Educational Assumpta",
    "ASSUMPTA EDUCATIONAL": "Educational Assumpta",
    "ASSUMPTA": "Counselling Assumpta",
    "COUNSELLING GSTC MAIN": "Counselling GSTC Main",
    "COUNSELING GSTC MAIN": "Counselling GSTC Main",
    "UM GSTC MAIN": "Counselling GSTC Main",
    "GSTC MAIN": "Counselling GSTC Main",
    "COUNSELLING JHS/SHS": "Counselling JHS/SHS",
    "COUNSELING JHS/SHS": "Counselling JHS/SHS",
    "UM GSTC JHS-SHS": "Counselling JHS/SHS",
    "JHS/SHS": "Counselling JHS/SHS",
    "COUNSELLING STI": "Counselling STI",
    "COUNSELING STI": "Counselling STI",
    "STI": "Counselling STI",
    "COUNSELLING TCNCHS": "Counselling TCNCHS",
    "COUNSELING TCNCHS": "Counselling TCNCHS",
    "TCNCHS": "Counselling TCNCHS",
    "COUNSELLING TDCI": "Counselling TDCI",
    "COUNSELING TDCI": "Counselling TDCI",
    "TDCI": "Counselling TDCI",
    "COUNSELLING UMV": "Counselling UMV",
    "COUNSELING UMV": "Counselling UMV",
    "UM GSTC VISAYAN": "Counselling UMV",
    "UMV": "Counselling UMV",
    "EDUCATIONAL SETTING": "Educational UMTC",
    "EDUCATIONAL": "Educational UMTC",
    "EDUCATIONAL UMTC": "Educational UMTC",
    "UMTC EDUCATIONAL": "Educational UMTC",
    "IO CITY": "IO City",
    "CITY HALL": "IO City",
    "IO GLOBAL": "IO Global",
    "TAGUM GLOBAL": "IO Global",
    "IO MISSION": "IO Mission",
    "MISSION": "IO Mission",
    "IO - PENRO": "IO - PENRO",
    "IO PENRO": "IO - PENRO",
    "PENRO": "IO - PENRO",
    "IO TAGUM COOP": "IO Tagum Coop",
    "TAGUM COOP": "IO Tagum Coop",
    "IO UMTC": "IO UMTC",
    "UMTC HR": "IO UMTC",
    "IO AQUINO": "IO Aquino",
    "AQUINO": "IO Aquino",
    "IO TAGUM ERRAO": "IO Tagum ERRAO",
    "TAGUM ERRAO": "IO Tagum ERRAO",
    "ERRAO": "IO Tagum ERRAO",
}


def normalize_setting(raw: Any) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper()
    if s in SETTING_NORMALIZATION:
        return SETTING_NORMALIZATION[s]
    for k, v in SETTING_NORMALIZATION.items():
        if k in s:
            return v
    return str(raw).strip()


def normalize_hte_code(raw: Any, setting_hint: Optional[str] = None) -> str:
    if not raw:
        return ""
    # Take first line if multiline header like 'IO Mission\nCap 10'
    first_line = str(raw).strip().splitlines()[0].strip()
    s_up = re.sub(r"\s+", " ", first_line).upper()
    if "ASSUMPTA" in s_up:
        hint_clean = normalize_setting(setting_hint) if setting_hint else ""
        if hint_clean == "Educational" or "EDUC" in s_up:
            return "Educational Assumpta"
        if hint_clean == "Counseling" or "COUNS" in s_up:
            return "Counselling Assumpta"
    if s_up in CANONICAL_HTE_MAP:
        return CANONICAL_HTE_MAP[s_up]
    return re.sub(r"\s+", " ", first_line)


def parse_excel_date(val: Any) -> Optional[datetime.date]:
    if val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)):
        try:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(val))
        except (ValueError, OverflowError):
            return None
    s = str(val).strip()
    if not s:
        return None
    if s.isdigit() and len(s) == 5:
        try:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(s))
        except (ValueError, OverflowError):
            pass
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%B %d, %Y", "%b %d, %Y", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parse_plotting_date_range(text: str, default_year: int = 2026) -> Tuple[Optional[datetime.date], Optional[datetime.date]]:
    """
    Parse date range strings found in Proposed Plotting cells or headers, such as:
    - 'Sep 24, 2026 to Oct 12, 2026'
    - '2026-10-19 to 2026-11-11'
    - 'Oct 19 - Nov 11, 2026'
    """
    if not text:
        return None, None
    s = " ".join(str(text).strip().split())

    iso_match = re.search(r"(\d{4}-\d{2}-\d{2})\s*(?:to|-|–|—)\s*(\d{4}-\d{2}-\d{2})", s, re.IGNORECASE)
    if iso_match:
        d1 = parse_excel_date(iso_match.group(1))
        d2 = parse_excel_date(iso_match.group(2))
        return d1, d2

    m = re.search(
        r"([A-Za-z]+)\s+(\d{1,2})(?:,\s*(\d{4}))?\s*(?:to|-|–|—)\s*([A-Za-z]+)\s+(\d{1,2})(?:,\s*(\d{4}))?",
        s,
    )
    if m:
        m1, day1, y1, m2, day2, y2 = m.groups()
        year1 = int(y1) if y1 else default_year
        year2 = int(y2) if y2 else (int(y1) if y1 else default_year)
        d1 = parse_excel_date(f"{m1} {int(day1)}, {year1}")
        d2 = parse_excel_date(f"{m2} {int(day2)}, {year2}")
        if d1 and d2 and d1 > d2:
            if not y2:
                # Dec to Jan rollover in a late-year semester (e.g., Dec 2026 to Jan 2027)
                d2 = parse_excel_date(f"{m2} {int(day2)}, {year1 + 1}")
            elif not y1:
                d1 = parse_excel_date(f"{m1} {int(day1)}, {year2 - 1}")
        return d1, d2

    return None, None


STAGE_STR_MAP = {
    "1": 1,
    "1ST": 1,
    "2": 2,
    "2ND": 2,
    "3": 3,
    "3RD": 3,
    "4": 4,
    "4TH": 4,
}


def parse_stage_int(val: Any) -> Optional[int]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip().upper()
    if s in STAGE_STR_MAP:
        return STAGE_STR_MAP[s]
    m = re.search(r"([1-4])", s)
    return int(m.group(1)) if m else None


def parse_plotting_cell_blocks(cell_text: str, known_students: Optional[Dict[str, str]] = None) -> Dict[str, Any]:
    """
    Parse a Proposed Plotting cell containing one or more cohort blocks:
    Example 1:
        15 interns in this date span
        2nd setting | 13 interns
        Nov 17, 2026 to Dec 08, 2026
        NAME 1
        ...
    Example 2:
        8 intern(s) | 1st setting | Sep 24, 2026 to Oct 12, 2026
        NAME 1
        ...
    Example 3:
        10 intern(s) | IO City fixed sequential batch | 15 weekdays | Nov 17, 2026 to Dec 07, 2026
        3th setting (10): BERCILLA, KRISTINA KASANDRA, DOSOL, RAMIEL, ...
    """
    lines = [ln.strip() for ln in str(cell_text or "").splitlines() if ln.strip()]
    span_total: Optional[int] = None
    cohorts: List[Dict[str, Any]] = []

    if not lines:
        return {"span_total": None, "cohorts": []}

    idx = 0
    m_span = re.search(r"(\d+)\s+(?:interns?|students?|intern\(s\)|student\(s\))\s+in\s+this\s+date\s+span", lines[0], re.IGNORECASE)
    if m_span:
        span_total = int(m_span.group(1))
        idx = 1

    current_cohort: Optional[Dict[str, Any]] = None

    while idx < len(lines):
        line = lines[idx]
        # Pattern A: '2nd setting | 13 interns'
        m_a = re.match(r"^([1-4](?:st|nd|rd|th)?)\s+setting\s*\|\s*(\d+)\s+(?:interns?|students?|intern\(s\)|student\(s\))\s*(.*)", line, re.IGNORECASE)
        # Pattern B: '8 students | 1st setting' (with optional '| LOCKED')
        m_b = re.match(r"^(\d+)\s+(?:interns?|students?|intern\(s\)|student\(s\))\s*\|\s*([1-4](?:st|nd|rd|th)?)\s+setting\s*(.*)", line, re.IGNORECASE)
        # Pattern C: '10 intern(s) | IO City fixed sequential batch | ...'
        m_c = re.match(r"^(\d+)\s+(?:interns?|students?|intern\(s\)|student\(s\))\s*\|\s*(.*)", line, re.IGNORECASE)

        if m_a or m_b or m_c:
            if m_a:
                stage = parse_stage_int(m_a.group(1))
                declared_count = int(m_a.group(2))
                rest = m_a.group(3)
                s_dt, e_dt = parse_plotting_date_range(rest)
            elif m_b:
                declared_count = int(m_b.group(1))
                stage = parse_stage_int(m_b.group(2))
                rest = m_b.group(3)
                s_dt, e_dt = parse_plotting_date_range(rest)
            else:
                declared_count = int(m_c.group(1))
                rest = m_c.group(2)
                m_st = re.search(r"([1-4])(?:st|nd|rd|th)?\s+setting", rest, re.IGNORECASE)
                stage = int(m_st.group(1)) if m_st else None
                s_dt, e_dt = parse_plotting_date_range(rest)

            if (not s_dt or not e_dt) and idx + 1 < len(lines):
                s2, e2 = parse_plotting_date_range(lines[idx + 1])
                if s2 and e2:
                    s_dt, e_dt = s2, e2
                    idx += 1

            current_cohort = {
                "stage": stage,
                "declared_count": declared_count,
                "start_date": s_dt.isoformat() if s_dt else None,
                "end_date": e_dt.isoformat() if e_dt else None,
                "start_dt": s_dt,
                "end_dt": e_dt,
                "names": [],
            }
            cohorts.append(current_cohort)
        else:
            if current_cohort is not None:
                m_inline = re.match(r"^[1-4](?:st|nd|rd|th)?\s+setting\s*\(\d+\):\s*(.*)", line, re.IGNORECASE)
                if m_inline and known_students:
                    content = m_inline.group(1)
                    matched = [disp for norm, disp in known_students.items() if disp.upper() in content.upper() or norm in normalize_student_name(content)]
                    if matched:
                        current_cohort["names"].extend(matched)
                    else:
                        current_cohort["names"].append(" ".join(line.split()))
                else:
                    current_cohort["names"].append(" ".join(line.split()))
        idx += 1

    return {"span_total": span_total, "cohorts": cohorts}


class WorkbookValidationError(Exception):
    """Raised when the uploaded file is not a recognizable deployment workbook."""


def validate_deployment_workbook(
    workbook_path: Path,
    source_filename: Optional[str] = None,
    previous_plan_data: Optional[Dict[str, Any]] = None,
    acknowledged_exceptions: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    Parse and validate an internship deployment workbook:
    - Reconcile Student Rotation against Proposed Plotting and Capacity Audit
    - Run daily cumulative capacity & calendar audit across all stages
    - Extract narrative rules from Assumptions and Rules / Assumptions and January Target
    - Build canonical deployment groups (setting + HTE + start_date + end_date)
      preserving Proposed Plotting roster order where available
    - Compute replacement differences against previous_plan_data when provided
    """
    fname = source_filename or workbook_path.name
    file_bytes = workbook_path.read_bytes()
    file_hash = hashlib.sha256(file_bytes).hexdigest()

    try:
        wb = openpyxl.load_workbook(workbook_path, data_only=True)
    except Exception as exc:
        raise WorkbookValidationError(f"Unable to open Excel workbook '{fname}': {exc}") from exc

    sheet_names = wb.sheetnames
    required_roles = {
        "student_rotation": None,
        "proposed_plotting": None,
        "capacity_audit": None,
        "assumptions": None,
        "january_target": None,
    }

    for name in sheet_names:
        low = name.strip().lower()
        if low == "student rotation":
            required_roles["student_rotation"] = name
        elif low == "proposed plotting":
            required_roles["proposed_plotting"] = name
        elif low == "capacity audit":
            required_roles["capacity_audit"] = name
        elif low in ("assumptions and rules", "assumptions"):
            required_roles["assumptions"] = name
        elif low == "january target":
            required_roles["january_target"] = name

    missing_core = [
        label
        for role, label in (
            ("student_rotation", "Student Rotation"),
            ("proposed_plotting", "Proposed Plotting"),
            ("capacity_audit", "Capacity Audit"),
        )
        if not required_roles[role]
    ]
    if missing_core:
        raise WorkbookValidationError(
            f"Unsupported workbook layout in '{fname}'. Missing required sheet(s): {', '.join(missing_core)}. "
            f"Found sheets: {', '.join(sheet_names)}."
        )

    findings: List[Dict[str, Any]] = []
    narrative_rules: List[Dict[str, Any]] = []

    def add_finding(
        severity: str,
        category: str,
        code: str,
        message: str,
        sheet: str = "",
        details: Optional[Dict[str, Any]] = None,
    ) -> None:
        findings.append(
            {
                "id": f"F-{len(findings) + 1:03d}",
                "severity": severity,  # 'blocking' | 'warning' | 'info'
                "category": category,
                "code": code,
                "sheet": sheet,
                "message": message,
                "details": details or {},
            }
        )

    # -------------------------------------------------------------------------
    # 1. Parse Student Rotation (Authoritative assignment & date source)
    # -------------------------------------------------------------------------
    ws_sr = wb[required_roles["student_rotation"]]
    sr_title = str(ws_sr.cell(1, 1).value or "").strip()
    sr_subtitle = str(ws_sr.cell(2, 1).value or "").strip()

    header_row_idx = None
    name_col_idx = 1
    first_rot_col_idx = 2

    for r in range(1, min(15, ws_sr.max_row + 1)):
        row_strs = [str(ws_sr.cell(r, c).value or "").strip().lower() for c in range(1, min(10, ws_sr.max_column + 1))]
        if any(s in ("student", "student name", "intern name") for s in row_strs) and any("setting" in s for s in row_strs):
            header_row_idx = r
            for c_idx, val_s in enumerate(row_strs, start=1):
                if val_s in ("student", "student name", "intern name"):
                    name_col_idx = c_idx
                if "1st setting" in val_s or "rotation 1 setting" in val_s or val_s == "setting":
                    first_rot_col_idx = c_idx
                    break
            break

    if header_row_idx is None:
        raise WorkbookValidationError(
            "Unsupported layout in 'Student Rotation': could not locate student header row."
        )

    students_seen: Dict[str, int] = {}
    students_display_names: Dict[str, str] = {}
    assignments: List[Dict[str, Any]] = []
    student_count = 0

    for r in range(header_row_idx + 1, ws_sr.max_row + 1):
        raw_name = ws_sr.cell(r, name_col_idx).value
        if raw_name is None or str(raw_name).strip() == "":
            continue
        student_name = " ".join(str(raw_name).strip().split())
        norm_name = normalize_student_name(student_name)
        if not norm_name:
            continue

        student_count += 1
        students_display_names[norm_name] = student_name
        no_val = ws_sr.cell(r, 1).value if name_col_idx > 1 else student_count

        if norm_name in students_seen:
            add_finding(
                "blocking",
                "Duplicate Identity",
                "SR_DUPLICATE_STUDENT",
                f"Duplicate student identity '{student_name}' on row {r} (already listed on row {students_seen[norm_name]}).",
                sheet=ws_sr.title,
                details={"student_name": student_name, "row": r, "first_row": students_seen[norm_name]},
            )
        else:
            students_seen[norm_name] = r

        student_rotations: List[Dict[str, Any]] = []
        settings_for_student: Dict[str, int] = {}

        for rot_idx in range(1, 5):
            base_col = first_rot_col_idx + (rot_idx - 1) * 4
            raw_setting = ws_sr.cell(r, base_col).value
            raw_hte = ws_sr.cell(r, base_col + 1).value
            raw_start = ws_sr.cell(r, base_col + 2).value
            raw_end = ws_sr.cell(r, base_col + 3).value

            if all(v is None or str(v).strip() == "" for v in (raw_setting, raw_hte, raw_start, raw_end)):
                add_finding(
                    "blocking",
                    "Missing Assignment",
                    "SR_EMPTY_ROTATION",
                    f"Student '{student_name}' (row {r}) is missing Rotation {rot_idx} assignment details.",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "rotation": rot_idx},
                )
                continue

            setting = normalize_setting(raw_setting)
            hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
            start_dt = parse_excel_date(raw_start)
            end_dt = parse_excel_date(raw_end)

            if not setting or setting not in ("Clinical", "Counseling", "Educational", "IO"):
                add_finding(
                    "blocking",
                    "Invalid Setting",
                    "SR_INVALID_SETTING",
                    f"Student '{student_name}' (row {r}, Rotation {rot_idx}) has unrecognized setting '{raw_setting}'.",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "rotation": rot_idx, "raw_setting": str(raw_setting)},
                )
                continue

            if not hte_code:
                add_finding(
                    "blocking",
                    "Missing HTE",
                    "SR_MISSING_HTE",
                    f"Student '{student_name}' (row {r}, Rotation {rot_idx}) is missing an HTE/institution code.",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "rotation": rot_idx},
                )
                continue

            if not start_dt or not end_dt:
                add_finding(
                    "blocking",
                    "Invalid Dates",
                    "SR_INVALID_DATE",
                    f"Student '{student_name}' (row {r}, Rotation {rot_idx}) has missing or invalid dates ({raw_start} to {raw_end}).",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "rotation": rot_idx},
                )
                continue

            if start_dt > end_dt:
                add_finding(
                    "blocking",
                    "Invalid Date Order",
                    "SR_START_AFTER_END",
                    f"Student '{student_name}' (row {r}, Rotation {rot_idx}) has start date {start_dt.isoformat()} after end date {end_dt.isoformat()}.",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "rotation": rot_idx},
                )
                continue

            if setting in settings_for_student:
                add_finding(
                    "blocking",
                    "Duplicate Setting",
                    "SR_DUPLICATE_SETTING",
                    f"Student '{student_name}' (row {r}) is assigned to '{setting}' more than once (Rotation {settings_for_student[setting]} and Rotation {rot_idx}).",
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "row": r, "setting": setting},
                )
            else:
                settings_for_student[setting] = rot_idx

            rot_record = {
                "student_no": int(no_val) if isinstance(no_val, (int, float)) else student_count,
                "student_name": student_name,
                "normalized_name": norm_name,
                "rotation_stage": rot_idx,
                "setting": setting,
                "hte_code": hte_code,
                "start_date": start_dt.isoformat(),
                "end_date": end_dt.isoformat(),
                "start_dt": start_dt,
                "end_dt": end_dt,
                "plotting_order": None,
            }
            student_rotations.append(rot_record)
            assignments.append(rot_record)

        # Check overlapping rotations for the same student
        sorted_rots = sorted(student_rotations, key=lambda x: (x["start_dt"], x["end_dt"]))
        for i in range(len(sorted_rots) - 1):
            curr_r = sorted_rots[i]
            next_r = sorted_rots[i + 1]
            if curr_r["end_dt"] >= next_r["start_dt"]:
                add_finding(
                    "blocking",
                    "Overlapping Rotations",
                    "SR_ROTATION_OVERLAP",
                    (
                        f"Student '{student_name}' has overlapping rotations: "
                        f"Rotation {curr_r['rotation_stage']} ({curr_r['hte_code']} {curr_r['start_date']}..{curr_r['end_date']}) "
                        f"overlaps Rotation {next_r['rotation_stage']} ({next_r['hte_code']} {next_r['start_date']}..{next_r['end_date']})."
                    ),
                    sheet=ws_sr.title,
                    details={"student_name": student_name, "rot1": curr_r["rotation_stage"], "rot2": next_r["rotation_stage"]},
                )

    if student_count == 0 or len(assignments) == 0:
        raise WorkbookValidationError(
            f"Workbook '{fname}' contains no student assignments in 'Student Rotation'."
        )

    # Index Student Rotation groups by (hte_code, start_date, end_date) and (setting, hte_code, start_date, end_date)
    sr_groups_by_hte: Dict[Tuple[str, str, str], List[Dict[str, Any]]] = {}
    sr_groups_full: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]] = {}

    for a in assignments:
        key_hte = (a["hte_code"], a["start_date"], a["end_date"])
        sr_groups_by_hte.setdefault(key_hte, []).append(a)
        key_full = (a["setting"], a["hte_code"], a["start_date"], a["end_date"])
        sr_groups_full.setdefault(key_full, []).append(a)

    # -------------------------------------------------------------------------
    # 2. Parse Proposed Plotting & Reconcile with Student Rotation
    # -------------------------------------------------------------------------
    ws_pp = wb[required_roles["proposed_plotting"]]
    plotting_roster_orders: Dict[Tuple[str, str, str], Dict[str, int]] = {}
    plotting_groups_rosters: Dict[Tuple[str, str, str], Dict[str, str]] = {}
    plotting_groups_declared_counts: Dict[Tuple[str, str, str], int] = {}

    # Extract narrative notes from top rows of Proposed Plotting
    for r in range(2, 5):
        v = ws_pp.cell(r, 1).value
        if v and str(v).strip():
            narrative_rules.append(
                {
                    "sheet": ws_pp.title,
                    "category": f"Plotting Note (Row {r})",
                    "rule": " ".join(str(v).strip().split()),
                    "review_note": "Schedule narrative from Proposed Plotting header.",
                }
            )

    # Find Date/Day header row in Proposed Plotting
    pp_header_row = None
    for r in range(1, min(15, ws_pp.max_row + 1)):
        c1 = str(ws_pp.cell(r, 1).value or "").strip().lower()
        c2 = str(ws_pp.cell(r, 2).value or "").strip().lower()
        if c1 == "date" and c2 == "day":
            pp_header_row = r
            break

    if pp_header_row is None:
        add_finding(
            "blocking",
            "Plotting Structure",
            "PP_NO_HEADER",
            "Could not locate 'Date' / 'Day' header row in 'Proposed Plotting'.",
            sheet=ws_pp.title,
        )
    else:
        col_htes: Dict[int, str] = {}
        for c in range(3, ws_pp.max_column + 1):
            raw_h = ws_pp.cell(pp_header_row, c).value
            if raw_h:
                col_htes[c] = normalize_hte_code(raw_h)

        # Track seen (hte_code, stage, start_date, end_date) so overlapping span cells
        # that repeat an active stage cohort are verified for consistency rather than double-counted
        seen_stage_cohorts: Dict[Tuple[str, Optional[int], str, str], List[str]] = {}

        for r in range(pp_header_row + 1, ws_pp.max_row + 1):
            row_date = parse_excel_date(ws_pp.cell(r, 1).value)
            for c, hte_code in col_htes.items():
                cell_val = ws_pp.cell(r, c).value
                if cell_val is None or str(cell_val).strip() == "":
                    continue
                parsed = parse_plotting_cell_blocks(str(cell_val), known_students=students_display_names)
                cohorts = parsed["cohorts"]
                span_total = parsed["span_total"]

                if not cohorts:
                    continue

                if span_total is not None:
                    sum_declared = sum(ch["declared_count"] for ch in cohorts)
                    if span_total != sum_declared:
                        add_finding(
                            "blocking",
                            "Plotting Span Count Conflict",
                            "PP_SPAN_TOTAL_MISMATCH",
                            f"Proposed Plotting cell ({ws_pp.title} R{r}C{c}, {hte_code}) declares '{span_total} interns in this date span' but cohort sub-blocks sum to {sum_declared}.",
                            sheet=ws_pp.title,
                            details={"hte_code": hte_code, "row": r, "col": c, "span_total": span_total, "sum_declared": sum_declared},
                        )

                for ch in cohorts:
                    s_iso = ch["start_date"]
                    e_iso = ch["end_date"]
                    stage = ch["stage"]
                    names = ch["names"]
                    declared = ch["declared_count"]

                    if not s_iso or not e_iso:
                        add_finding(
                            "blocking",
                            "Plotting Date Parse Error",
                            "PP_MISSING_COHORT_DATES",
                            f"Proposed Plotting cell ({ws_pp.title} R{r}C{c}, {hte_code}) has a cohort block without recognizable start/end dates.",
                            sheet=ws_pp.title,
                            details={"hte_code": hte_code, "row": r, "col": c},
                        )
                        continue

                    # Check that the cell's row date falls within [start_dt, end_dt]
                    if row_date and ch["start_dt"] and ch["end_dt"]:
                        if not (ch["start_dt"] <= row_date <= ch["end_dt"]):
                            add_finding(
                                "blocking",
                                "Plotting Date Row Conflict",
                                "PP_ROW_OUTSIDE_COHORT_DATES",
                                f"Proposed Plotting cell at {row_date.isoformat()} ({hte_code}) lists cohort {s_iso}..{e_iso} outside that row's date.",
                                sheet=ws_pp.title,
                                details={"hte_code": hte_code, "row_date": row_date.isoformat(), "start_date": s_iso, "end_date": e_iso},
                            )

                    if len(names) != declared:
                        add_finding(
                            "blocking",
                            "Plotting Written Count Conflict",
                            "PP_WRITTEN_COUNT_MISMATCH",
                            f"Proposed Plotting cohort for {hte_code} ({s_iso} to {e_iso}, stage {stage}) declares {declared} intern(s) but lists {len(names)} written name(s).",
                            sheet=ws_pp.title,
                            details={"hte_code": hte_code, "start_date": s_iso, "end_date": e_iso, "declared": declared, "written": len(names)},
                        )

                    stage_key = (hte_code, stage, s_iso, e_iso)
                    norm_list = [normalize_student_name(n) for n in names if normalize_student_name(n)]

                    if stage_key in seen_stage_cohorts:
                        # Repeated in an overlapping date-span cell; verify identical roster
                        if seen_stage_cohorts[stage_key] != norm_list:
                            add_finding(
                                "blocking",
                                "Plotting Span Inconsistency",
                                "PP_OVERLAP_CELL_MISMATCH",
                                f"Proposed Plotting repeats cohort {hte_code} ({s_iso} to {e_iso}, stage {stage}) across date spans with different student lists.",
                                sheet=ws_pp.title,
                                details={"hte_code": hte_code, "start_date": s_iso, "end_date": e_iso},
                            )
                        continue

                    seen_stage_cohorts[stage_key] = norm_list
                    key_hte = (hte_code, s_iso, e_iso)
                    order_map = plotting_roster_orders.setdefault(key_hte, {})
                    roster_map = plotting_groups_rosters.setdefault(key_hte, {})
                    plotting_groups_declared_counts[key_hte] = plotting_groups_declared_counts.get(key_hte, 0) + declared

                    for raw_n in names:
                        nn = normalize_student_name(raw_n)
                        if nn:
                            roster_map[nn] = raw_n
                            if nn not in order_map:
                                order_map[nn] = len(order_map) + 1

        # Now reconcile all Proposed Plotting groups vs Student Rotation groups
        all_hte_keys = sorted(set(sr_groups_by_hte.keys()) | set(plotting_groups_rosters.keys()))
        for key_hte in all_hte_keys:
            hte_code, s_iso, e_iso = key_hte
            sr_members = sr_groups_by_hte.get(key_hte, [])
            pp_roster_map = plotting_groups_rosters.get(key_hte, {})
            pp_declared = plotting_groups_declared_counts.get(key_hte, 0)

            if not sr_members and pp_roster_map:
                add_finding(
                    "blocking",
                    "Plotting Reconciliation",
                    "PP_GROUP_NOT_IN_SR",
                    f"Proposed Plotting lists {len(pp_roster_map)} student(s) for {hte_code} ({s_iso} to {e_iso}), but no matching deployment group exists in Student Rotation.",
                    sheet=ws_pp.title,
                    details={"hte_code": hte_code, "start_date": s_iso, "end_date": e_iso, "pp_count": len(pp_roster_map)},
                )
                continue

            if sr_members and not pp_roster_map:
                add_finding(
                    "warning",
                    "Missing Plotting Cohort",
                    "SR_GROUP_MISSING_IN_PP",
                    f"Deployment group {hte_code} ({s_iso} to {e_iso}, {len(sr_members)} students) in Student Rotation is missing from Proposed Plotting.",
                    sheet=ws_pp.title,
                    details={"hte_code": hte_code, "start_date": s_iso, "end_date": e_iso, "sr_count": len(sr_members)},
                )
                continue

            sr_norm_map = {m["normalized_name"]: m["student_name"] for m in sr_members}
            sr_set = set(sr_norm_map.keys())
            pp_set = set(pp_roster_map.keys())

            missing_in_pp = [sr_norm_map[k] for k in sorted(sr_set - pp_set)]
            extra_in_pp = [pp_roster_map[k] for k in sorted(pp_set - sr_set)]

            if missing_in_pp or extra_in_pp:
                msg_parts = [
                    f"Roster disagreement for {hte_code} ({s_iso} to {e_iso}): Student Rotation has {len(sr_members)}, Proposed Plotting has {len(pp_roster_map)}."
                ]
                if missing_in_pp:
                    msg_parts.append(f"In Student Rotation only: {', '.join(missing_in_pp[:6])}{'...' if len(missing_in_pp) > 6 else ''}.")
                if extra_in_pp:
                    msg_parts.append(f"In Proposed Plotting only: {', '.join(extra_in_pp[:6])}{'...' if len(extra_in_pp) > 6 else ''}.")
                add_finding(
                    "blocking",
                    "Roster Disagreement",
                    "PP_ROSTER_MISMATCH",
                    " ".join(msg_parts),
                    sheet=ws_pp.title,
                    details={
                        "hte_code": hte_code,
                        "start_date": s_iso,
                        "end_date": e_iso,
                        "sr_count": len(sr_members),
                        "pp_count": len(pp_roster_map),
                        "missing_in_plotting": missing_in_pp,
                        "extra_in_plotting": extra_in_pp,
                    },
                )
            elif pp_declared != len(sr_members):
                add_finding(
                    "blocking",
                    "Count Disagreement",
                    "PP_DECLARED_COUNT_MISMATCH",
                    f"Proposed Plotting declared count ({pp_declared}) for {hte_code} ({s_iso} to {e_iso}) disagrees with Student Rotation count ({len(sr_members)}).",
                    sheet=ws_pp.title,
                    details={"hte_code": hte_code, "pp_declared": pp_declared, "sr_count": len(sr_members)},
                )

    # -------------------------------------------------------------------------
    # 3. Parse Capacity Audit & Reconcile (Accounting for Split Rotation Rows)
    # -------------------------------------------------------------------------
    ws_ca = wb[required_roles["capacity_audit"]]
    ca_header_row = None
    ca_col_map = {
        "stage": 1,
        "setting": 2,
        "hte": 3,
        "start": 4,
        "end": 5,
        "assigned": 6,
        "capacity": 7,
        "status": 10,
    }

    # Extract narrative notes from top of Capacity Audit (e.g. row 5 Luntian turnover note)
    for r in range(2, 7):
        v1 = ws_ca.cell(r, 1).value
        v2 = ws_ca.cell(r, 2).value
        if v1 and v2 is None and len(str(v1).strip()) > 25:
            narrative_rules.append(
                {
                    "sheet": ws_ca.title,
                    "category": "Capacity Audit Note",
                    "rule": " ".join(str(v1).strip().split()),
                    "review_note": "Displayed for coordinator review; worksheet PASS status is verified against actual rows.",
                }
            )

    for r in range(1, min(15, ws_ca.max_row + 1)):
        row_strs = [str(ws_ca.cell(r, c).value or "").strip().lower() for c in range(1, min(12, ws_ca.max_column + 1))]
        if "hte" in row_strs and any(x in row_strs for x in ("assigned", "interns", "intern", "students", "student")):
            ca_header_row = r
            for c_idx, s_val in enumerate(row_strs, start=1):
                if s_val in ("stage", "rotation", "batch / rotation", "batch/rotation", "batch"):
                    ca_col_map["stage"] = c_idx
                elif s_val in ("category", "setting"):
                    ca_col_map["setting"] = c_idx
                elif s_val == "hte":
                    ca_col_map["hte"] = c_idx
                elif "start" in s_val:
                    ca_col_map["start"] = c_idx
                elif "end" in s_val:
                    ca_col_map["end"] = c_idx
                elif "assigned" in s_val or "interns" in s_val or s_val.startswith("intern"):
                    ca_col_map["assigned"] = c_idx
                elif "capacity" in s_val:
                    ca_col_map["capacity"] = c_idx
                elif "status" in s_val:
                    ca_col_map["status"] = c_idx
            break

    ca_grouped: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    if ca_header_row is None:
        add_finding(
            "blocking",
            "Capacity Audit Layout",
            "CA_HEADER_MISSING",
            "Could not locate header row in 'Capacity Audit'.",
            sheet=ws_ca.title,
        )
    else:
        for r in range(ca_header_row + 1, ws_ca.max_row + 1):
            raw_stage = ws_ca.cell(r, ca_col_map["stage"]).value
            raw_setting = ws_ca.cell(r, ca_col_map["setting"]).value
            raw_hte = ws_ca.cell(r, ca_col_map["hte"]).value
            raw_start = ws_ca.cell(r, ca_col_map["start"]).value
            raw_end = ws_ca.cell(r, ca_col_map["end"]).value
            raw_assigned = ws_ca.cell(r, ca_col_map["assigned"]).value
            raw_cap = ws_ca.cell(r, ca_col_map["capacity"]).value
            raw_status = ws_ca.cell(r, ca_col_map["status"]).value

            if all(v is None or str(v).strip() == "" for v in (raw_setting, raw_hte, raw_start, raw_end)):
                continue

            setting = normalize_setting(raw_setting)
            hte_code = normalize_hte_code(raw_hte, setting_hint=setting)
            s_dt = parse_excel_date(raw_start)
            e_dt = parse_excel_date(raw_end)
            if not setting or not hte_code or not s_dt or not e_dt:
                continue

            assigned_val = int(raw_assigned) if isinstance(raw_assigned, (int, float)) else 0
            cap_val = int(raw_cap) if isinstance(raw_cap, (int, float)) else None
            if cap_val == 999:
                cap_val = None
            stage_val = parse_stage_int(raw_stage)

            g_key = (setting, hte_code, s_dt.isoformat(), e_dt.isoformat())
            entry = ca_grouped.setdefault(
                g_key,
                {
                    "assigned_sum": 0,
                    "capacity": cap_val,
                    "stages": [],
                    "rows": [],
                    "statuses": [],
                },
            )
            entry["assigned_sum"] += assigned_val
            if cap_val is not None:
                entry["capacity"] = cap_val
            if stage_val is not None:
                entry["stages"].append(stage_val)
            entry["rows"].append(r)
            if raw_status:
                entry["statuses"].append(str(raw_status).strip())

        for g_key, ca_info in sorted(ca_grouped.items()):
            setting, hte_code, s_iso, e_iso = g_key
            sr_members = sr_groups_full.get(g_key, [])
            sr_count = len(sr_members)
            ca_sum = ca_info["assigned_sum"]
            cap = ca_info["capacity"]

            if len(ca_info["rows"]) > 1:
                add_finding(
                    "info",
                    "Split Capacity Rows Reconciled",
                    "CA_SPLIT_ROTATION_COMBINED",
                    (
                        f"Combined {len(ca_info['rows'])} Capacity Audit rows split across rotations {ca_info['stages']} "
                        f"for {setting} — {hte_code} ({s_iso} to {e_iso}): total assigned = {ca_sum} / capacity = {cap}."
                    ),
                    sheet=ws_ca.title,
                    details={"setting": setting, "hte_code": hte_code, "start_date": s_iso, "end_date": e_iso, "stages": ca_info["stages"], "combined_assigned": ca_sum},
                )

            if ca_sum != sr_count:
                add_finding(
                    "blocking",
                    "Capacity Audit Disagreement",
                    "CA_ASSIGNED_MISMATCH",
                    (
                        f"Capacity Audit assigned count ({ca_sum}) for {setting} — {hte_code} ({s_iso} to {e_iso}) "
                        f"disagrees with Student Rotation count ({sr_count})."
                    ),
                    sheet=ws_ca.title,
                    details={"setting": setting, "hte_code": hte_code, "ca_assigned": ca_sum, "sr_count": sr_count},
                )

            effective_cap = cap
            canon_hte = normalize_hte_code(hte_code)
            if canon_hte == "IO City" and s_iso <= "2026-10-23":
                effective_cap = max(effective_cap or 0, 40)
            elif canon_hte == "Clinical Hiraya" and s_iso <= "2026-10-23":
                effective_cap = max(effective_cap or 0, 10)

            if effective_cap is not None and sr_count > effective_cap:
                add_finding(
                    "blocking",
                    "Capacity Exceeded",
                    "CA_OVER_CAPACITY",
                    (
                        f"Deployment group {setting} — {hte_code} ({s_iso} to {e_iso}) has {sr_count} assigned interns, "
                        f"exceeding its capacity of {effective_cap}."
                    ),
                    sheet=ws_ca.title,
                    details={"setting": setting, "hte_code": hte_code, "assigned": sr_count, "capacity": effective_cap},
                )

        for g_key, sr_members in sorted(sr_groups_full.items()):
            if g_key not in ca_grouped:
                setting, hte_code, s_iso, e_iso = g_key
                add_finding(
                    "blocking",
                    "Missing Capacity Audit Row",
                    "SR_GROUP_MISSING_IN_CA",
                    f"Deployment group {setting} — {hte_code} ({s_iso} to {e_iso}, {len(sr_members)} students) is missing from Capacity Audit.",
                    sheet=ws_ca.title,
                )

    # -------------------------------------------------------------------------
    # 4. Extract Narrative Rules from Assumptions and Rules & January Target
    # -------------------------------------------------------------------------
    if required_roles["assumptions"]:
        ws_ar = wb[required_roles["assumptions"]]
        for r in range(1, ws_ar.max_row + 1):
            c1 = ws_ar.cell(r, 1).value
            c2 = ws_ar.cell(r, 2).value
            if c1 is None and c2 is None:
                continue
            s1 = " ".join(str(c1 or "").strip().split())
            if isinstance(c2, (datetime.datetime, datetime.date)):
                s2 = parse_excel_date(c2).isoformat()
            else:
                s2 = " ".join(str(c2 or "").strip().split())
            if not s1 and not s2:
                continue
            if s1.lower() in ("category", "item", "rule") and s2.lower() in ("rule / assumption", "details", "applied basis"):
                continue
            if s2:
                narrative_rules.append(
                    {
                        "sheet": ws_ar.title,
                        "category": s1 or "Rule",
                        "rule": s2,
                        "review_note": "Displayed for coordinator review; calendar/holiday rules are preserved as imported.",
                    }
                )
    else:
        add_finding(
            "warning",
            "Missing Assumptions Sheet",
            "WB_ASSUMPTIONS_MISSING",
            "Workbook does not include an 'Assumptions and Rules' or 'Assumptions' sheet for narrative rule review.",
            sheet="Workbook",
        )

    if required_roles["january_target"]:
        ws_jt = wb[required_roles["january_target"]]
        for r in range(2, 6):
            c1 = ws_jt.cell(r, 1).value
            c2 = ws_jt.cell(r, 2).value
            if c1 and c2 is None and len(str(c1).strip()) > 20:
                narrative_rules.append(
                    {
                        "sheet": ws_jt.title,
                        "category": "January Target Context",
                        "rule": " ".join(str(c1).strip().split()),
                        "review_note": "Supporting context from January Target worksheet.",
                    }
                )

    add_finding(
        "info",
        "Date Preservation & Narrative Review",
        "WB_DATES_PRESERVED",
        "Imported deployment dates are preserved exactly as supplied. Narrative workday and holiday assumptions are listed for coordinator review rather than auto-rescheduled.",
        sheet=required_roles["assumptions"] or "Workbook",
    )

    # -------------------------------------------------------------------------
    # 4b. Daily Cumulative Capacity & Calendar Audit Across All Stages
    # -------------------------------------------------------------------------
    from backend.audit_engine import DEFAULT_EXCLUSION_DATES, audit_plan_daily_timeline

    # Build date-bounded capacity map from Capacity Audit rows so workbook-specific caps are honored
    ca_hte_caps: Dict[str, Any] = {}
    for (setting, hte_code, s_iso, e_iso), ca_info in ca_grouped.items():
        if ca_info.get("capacity") is not None:
            entry = ca_hte_caps.setdefault(hte_code, {"capacity": int(ca_info["capacity"]), "date_overrides": []})
            entry["date_overrides"].append(
                {"start": s_iso, "end": e_iso, "capacity": int(ca_info["capacity"])}
            )
            entry["capacity"] = int(ca_info["capacity"])

    daily_audit = audit_plan_daily_timeline(
        assignments=assignments,
        hte_capacities=ca_hte_caps if ca_hte_caps else None,
        exclusion_dates=DEFAULT_EXCLUSION_DATES,
        acknowledged_exceptions=acknowledged_exceptions,
    )

    for conf in daily_audit.get("daily_conflicts", []):
        is_turn = conf.get("is_turnover_day", False)
        is_ack = conf.get("acknowledged", False)
        if is_ack:
            add_finding(
                "info",
                "Acknowledged Turnover / Overlap Exception",
                "AUDIT_TURNOVER_ACKNOWLEDGED",
                (
                    f"{conf['explanation']} [Acknowledged by {conf.get('acknowledged_by')}: {conf.get('acknowledged_reason')}]"
                ),
                sheet=required_roles["proposed_plotting"] or required_roles["capacity_audit"] or "Workbook",
                details=conf,
            )
        elif is_turn:
            add_finding(
                "warning",
                "Same-Day Cohort Turnover Overlap",
                "AUDIT_DAILY_TURNOVER_CONFLICT",
                (
                    f"{conf['explanation']} Static Capacity Audit rows pass individually, "
                    f"but cumulative attendance on {conf['date']} exceeds capacity. "
                    f"Use 'Acknowledge Turnover Exception' in the Daily Timeline Inspector to document approval, or shift start dates."
                ),
                sheet=required_roles["proposed_plotting"] or required_roles["capacity_audit"] or "Workbook",
                details=conf,
            )
        else:
            add_finding(
                "blocking",
                "Daily Cumulative Capacity Exceeded",
                "AUDIT_DAILY_CAPACITY_EXCEEDED",
                conf["explanation"],
                sheet=required_roles["capacity_audit"] or "Workbook",
                details=conf,
            )

    for safe_ov in daily_audit.get("safe_multi_cohort_overlaps", []):
        cohort_str = " + ".join(
            f"Stage {c['rotation_stage']} ({c['student_count']} interns, {c['start_date']}..{c['end_date']})"
            for c in safe_ov.get("cohorts", [])
        )
        add_finding(
            "info",
            "Verified Multi-Cohort Overlap Within Cap",
            "AUDIT_SAFE_COHORT_OVERLAP",
            (
                f"Overlapping cohorts at {safe_ov['hte_code']} from {safe_ov['overlap_start']} to {safe_ov['overlap_end']} "
                f"({safe_ov['overlap_workdays']} workday(s)): {cohort_str} = {safe_ov['combined_active_count']} active / capacity {safe_ov['capacity']}."
            ),
            sheet=required_roles["capacity_audit"] or "Workbook",
            details=safe_ov,
        )

    # -------------------------------------------------------------------------
    # 5. Build Canonical Deployment Groups (Preserving Proposed Plotting Order)
    # -------------------------------------------------------------------------
    deployment_groups: List[Dict[str, Any]] = []
    all_starts: List[str] = []
    all_ends: List[str] = []

    for g_key, members in sorted(
        sr_groups_full.items(),
        key=lambda item: (item[0][0], item[0][1], item[0][2], item[0][3]),
    ):
        setting, hte_code, s_iso, e_iso = g_key
        all_starts.append(s_iso)
        all_ends.append(e_iso)

        key_hte = (hte_code, s_iso, e_iso)
        order_lookup = plotting_roster_orders.get(key_hte, {})

        for m in members:
            m["plotting_order"] = order_lookup.get(m["normalized_name"], 9999 + m["student_no"])

        sorted_members = sorted(
            members,
            key=lambda m: (m["plotting_order"], m["student_no"], m["student_name"]),
        )
        stages = sorted({m["rotation_stage"] for m in sorted_members})
        ca_info = ca_grouped.get(g_key)
        capacity = ca_info["capacity"] if ca_info else None

        roster = [
            {
                "student_no": m["student_no"],
                "student_name": m["student_name"],
                "normalized_name": m["normalized_name"],
                "rotation_stage": m["rotation_stage"],
                "order_index": idx + 1,
            }
            for idx, m in enumerate(sorted_members)
        ]

        deployment_groups.append(
            {
                "setting": setting,
                "hte_code": hte_code,
                "start_date": s_iso,
                "end_date": e_iso,
                "rotation_stages": stages,
                "student_count": len(roster),
                "capacity": capacity,
                "roster": roster,
            }
        )

    coverage_start = min(all_starts) if all_starts else None
    coverage_end = max(all_ends) if all_ends else None

    plan_label = Path(fname).stem.replace("_", " ")

    blocking_count = sum(1 for f in findings if f["severity"] == "blocking")
    warning_count = sum(1 for f in findings if f["severity"] == "warning")
    info_count = sum(1 for f in findings if f["severity"] == "info")

    serializable_assignments = [
        {
            "student_no": a["student_no"],
            "student_name": a["student_name"],
            "normalized_name": a["normalized_name"],
            "rotation_stage": a["rotation_stage"],
            "setting": a["setting"],
            "hte_code": a["hte_code"],
            "start_date": a["start_date"],
            "end_date": a["end_date"],
            "plotting_order": a["plotting_order"],
        }
        for a in assignments
    ]

    diff_summary = compute_plan_diff(
        current_assignments=serializable_assignments,
        current_groups=deployment_groups,
        previous_plan_data=previous_plan_data,
    )

    sheet_summary = {
        "sheets_found": sheet_names,
        "mapped_roles": required_roles,
        "title": sr_title,
        "subtitle": sr_subtitle,
        "daily_audit_summary": daily_audit["summary"],
    }

    return {
        "plan_label": plan_label,
        "source_filename": fname,
        "file_hash": file_hash,
        "coverage_start": coverage_start,
        "coverage_end": coverage_end,
        "student_count": student_count,
        "assignment_count": len(serializable_assignments),
        "group_count": len(deployment_groups),
        "blocking_count": blocking_count,
        "warning_count": warning_count,
        "info_count": info_count,
        "can_activate": blocking_count == 0,
        "findings": findings,
        "narrative_rules": narrative_rules,
        "diff": diff_summary,
        "sheet_summary": sheet_summary,
        "daily_audit": daily_audit,
        "assignments": serializable_assignments,
        "deployment_groups": deployment_groups,
    }


def compute_plan_diff(
    current_assignments: List[Dict[str, Any]],
    current_groups: List[Dict[str, Any]],
    previous_plan_data: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Compare the newly imported plan against the previous active plan to show
    added/removed students, changed assignments, and modified deployment groups.
    """
    if not previous_plan_data:
        return {
            "has_previous_plan": False,
            "previous_plan_id": None,
            "previous_plan_label": None,
            "summary": "Initial deployment plan import (no prior active plan for comparison).",
            "students_added": [],
            "students_removed": [],
            "assignments_changed": [],
            "groups_added": len(current_groups),
            "groups_removed": 0,
            "groups_modified": [],
        }

    prev_assignments = previous_plan_data.get("assignments", [])
    prev_groups = previous_plan_data.get("deployment_groups", [])

    curr_students = {a["normalized_name"]: a["student_name"] for a in current_assignments}
    prev_students = {a["normalized_name"]: a["student_name"] for a in prev_assignments}

    added_students = [curr_students[k] for k in sorted(set(curr_students) - set(prev_students))]
    removed_students = [prev_students[k] for k in sorted(set(prev_students) - set(curr_students))]

    prev_rot_map = {
        (a["normalized_name"], a["rotation_stage"]): a for a in prev_assignments
    }
    curr_rot_map = {
        (a["normalized_name"], a["rotation_stage"]): a for a in current_assignments
    }

    changed_assignments: List[Dict[str, Any]] = []
    for key, curr_a in sorted(curr_rot_map.items()):
        prev_a = prev_rot_map.get(key)
        if not prev_a:
            continue
        if (
            curr_a["setting"] != prev_a["setting"]
            or curr_a["hte_code"] != prev_a["hte_code"]
            or curr_a["start_date"] != prev_a["start_date"]
            or curr_a["end_date"] != prev_a["end_date"]
        ):
            changed_assignments.append(
                {
                    "student_name": curr_a["student_name"],
                    "rotation_stage": curr_a["rotation_stage"],
                    "from": f"{prev_a['setting']} / {prev_a['hte_code']} ({prev_a['start_date']}..{prev_a['end_date']})",
                    "to": f"{curr_a['setting']} / {curr_a['hte_code']} ({curr_a['start_date']}..{curr_a['end_date']})",
                }
            )

    prev_group_map = {
        (g["setting"], g["hte_code"], g["start_date"], g["end_date"]): g for g in prev_groups
    }
    curr_group_map = {
        (g["setting"], g["hte_code"], g["start_date"], g["end_date"]): g for g in current_groups
    }

    groups_added = [
        f"{k[0]} — {k[1]} ({k[2]}..{k[3]})"
        for k in sorted(set(curr_group_map) - set(prev_group_map))
    ]
    groups_removed = [
        f"{k[0]} — {k[1]} ({k[2]}..{k[3]})"
        for k in sorted(set(prev_group_map) - set(curr_group_map))
    ]
    groups_modified: List[Dict[str, Any]] = []

    for k in sorted(set(curr_group_map) & set(prev_group_map)):
        cg = curr_group_map[k]
        pg = prev_group_map[k]
        c_names = [r["normalized_name"] for r in cg.get("roster", [])]
        p_names = [r["normalized_name"] for r in pg.get("roster", [])]
        if c_names != p_names:
            groups_modified.append(
                {
                    "group": f"{k[0]} — {k[1]} ({k[2]}..{k[3]})",
                    "previous_count": len(p_names),
                    "current_count": len(c_names),
                    "order_only_change": set(c_names) == set(p_names),
                }
            )

    return {
        "has_previous_plan": True,
        "previous_plan_id": previous_plan_data.get("id"),
        "previous_plan_label": previous_plan_data.get("plan_label"),
        "summary": (
            f"Compared with '{previous_plan_data.get('plan_label')}': "
            f"{len(added_students)} added student(s), {len(removed_students)} removed student(s), "
            f"{len(changed_assignments)} changed rotation assignment(s), "
            f"{len(groups_modified)} modified deployment group roster(s)."
        ),
        "students_added": added_students,
        "students_removed": removed_students,
        "assignments_changed": changed_assignments[:100],
        "groups_added": groups_added,
        "groups_removed": groups_removed,
        "groups_modified": groups_modified,
    }
