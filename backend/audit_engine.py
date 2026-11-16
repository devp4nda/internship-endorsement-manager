import datetime
from typing import Any, Dict, List, Optional, Set, Tuple

from backend.database import normalize_student_name
from backend.validator import normalize_hte_code, normalize_setting, parse_excel_date


REQUIRED_WORKDAYS: Dict[str, int] = {
    "Clinical": 15,
    "Counseling": 13,
    "Educational": 8,
    "IO": 15,
}

REQUIRED_HOURS: Dict[str, int] = {
    "Clinical": 120,
    "Counseling": 100,
    "Educational": 60,
    "IO": 120,
}

# Authoritative exclusion dates specified in the S.Y. 2026-2027 1st Semester plan
DEFAULT_EXCLUSION_DATES: Dict[str, str] = {
    "2026-11-01": "All Souls Day",
    "2026-11-02": "All Saints Day",
    "2026-11-30": "Bonifacio Day",
    "2026-12-22": "Christmas break",
    "2026-12-23": "Christmas break",
    "2026-12-24": "Christmas break",
    "2026-12-25": "Christmas break / Christmas Day",
    "2026-12-30": "Rizal Day",
    "2026-12-31": "New Year's Eve",
    "2027-01-01": "New Year's Day",
}

# Default HTE capacities and metadata for the 18 UMTC partner HTEs
DEFAULT_HTE_CONFIGS: List[Dict[str, Any]] = [
    {"setting": "IO", "hte_code": "IO Mission", "capacity": 10, "workweek_days": 5},
    {"setting": "IO", "hte_code": "IO Global", "capacity": 4, "workweek_days": 5},
    {
        "setting": "IO",
        "hte_code": "IO City",
        "capacity": 15,
        "first_placement_capacity": 40,
        "first_placement_cutoff": "2026-10-23",
        "workweek_days": 5,
    },
    {"setting": "IO", "hte_code": "IO UMTC", "capacity": 3, "workweek_days": 5},
    {"setting": "IO", "hte_code": "IO - PENRO", "capacity": 5, "workweek_days": 5},
    {"setting": "IO", "hte_code": "IO Tagum Coop", "capacity": 6, "workweek_days": 5},
    {"setting": "Clinical", "hte_code": "Clinical Atiman", "capacity": 10, "workweek_days": 5},
    {"setting": "Clinical", "hte_code": "Clinical Luntian", "capacity": 25, "workweek_days": 6},
    {
        "setting": "Clinical",
        "hte_code": "Clinical Hiraya",
        "capacity": 12,
        "first_placement_capacity": 10,
        "first_placement_cutoff": "2026-10-23",
        "workweek_days": 5,
    },
    {"setting": "Counseling", "hte_code": "Counselling GSTC Main", "capacity": 8, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling UMV", "capacity": 3, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling JHS/SHS", "capacity": 8, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling STI", "capacity": 5, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling Assumpta", "capacity": 4, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling ACFI", "capacity": 4, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling TCNCHS", "capacity": 10, "workweek_days": 5},
    {"setting": "Counseling", "hte_code": "Counselling TDCI", "capacity": 5, "workweek_days": 5},
    {"setting": "Educational", "hte_code": "Educational UMTC", "capacity": 51, "workweek_days": 5},
    {"setting": "Educational", "hte_code": "Educational Assumpta", "capacity": 5, "workweek_days": 5},
    {"setting": "IO", "hte_code": "IO Tagum ERRAO", "capacity": 2, "workweek_days": 5},
    {"setting": "IO", "hte_code": "IO Aquino", "capacity": 1, "workweek_days": 5},
]

DEFAULT_HTE_MAP: Dict[str, Dict[str, Any]] = {
    cfg["hte_code"]: cfg for cfg in DEFAULT_HTE_CONFIGS
}
if "Educational UMTC" in DEFAULT_HTE_MAP:
    DEFAULT_HTE_MAP["Educational Setting"] = DEFAULT_HTE_MAP["Educational UMTC"]

SIX_DAY_HTES: Set[str] = {"Clinical Luntian"}


def is_six_day_hte(hte_code: str, custom_six_day_htes: Optional[Set[str]] = None) -> bool:
    canon = normalize_hte_code(hte_code)
    target_set = custom_six_day_htes if custom_six_day_htes is not None else SIX_DAY_HTES
    return canon in target_set


def is_workday(
    hte_code: str,
    d: datetime.date,
    exclusion_dates: Optional[Set[str]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> bool:
    """
    Calendar predicate W(h, d):
    - Returns False if d is in exclusion_dates.
    - For Clinical Luntian (6-day week): True for Monday..Saturday (weekday 0..5), False for Sunday (6).
    - For all other HTEs (5-day week): True for Monday..Friday (weekday 0..4), False for Saturday/Sunday (5, 6).
    """
    excl = exclusion_dates if exclusion_dates is not None else set(DEFAULT_EXCLUSION_DATES.keys())
    if d.isoformat() in excl:
        return False
    weekday = d.weekday()  # Monday=0 .. Sunday=6
    if is_six_day_hte(hte_code, custom_six_day_htes):
        return weekday <= 5
    return weekday <= 4


def count_workdays(
    hte_code: str,
    start_date: datetime.date,
    end_date: datetime.date,
    exclusion_dates: Optional[Set[str]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> int:
    """Compute sum(W(hte, d) for d in start_date..end_date inclusive)."""
    if start_date > end_date:
        return 0
    total = 0
    curr = start_date
    one_day = datetime.timedelta(days=1)
    while curr <= end_date:
        if is_workday(hte_code, curr, exclusion_dates, custom_six_day_htes):
            total += 1
        curr += one_day
    return total


def list_workdays_in_span(
    hte_code: str,
    start_date: datetime.date,
    end_date: datetime.date,
    exclusion_dates: Optional[Set[str]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> List[datetime.date]:
    """Return all valid attendance dates in [start_date, end_date]."""
    if start_date > end_date:
        return []
    days: List[datetime.date] = []
    curr = start_date
    one_day = datetime.timedelta(days=1)
    while curr <= end_date:
        if is_workday(hte_code, curr, exclusion_dates, custom_six_day_htes):
            days.append(curr)
        curr += one_day
    return days


def compute_inclusive_end_date(
    hte_code: str,
    start_date: datetime.date,
    required_workdays: int,
    exclusion_dates: Optional[Set[str]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> datetime.date:
    """
    Compute smallest e >= start_date such that sum(W(hte, d), d=start_date..e) == required_workdays.
    """
    if required_workdays <= 0:
        return start_date
    curr = start_date
    one_day = datetime.timedelta(days=1)
    counted = 0
    while True:
        if is_workday(hte_code, curr, exclusion_dates, custom_six_day_htes):
            counted += 1
            if counted == required_workdays:
                return curr
        curr += one_day


def next_valid_workday(
    hte_code: str,
    after_date: datetime.date,
    exclusion_dates: Optional[Set[str]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> datetime.date:
    """Return the earliest valid workday strictly after `after_date` for `hte_code`."""
    curr = after_date + datetime.timedelta(days=1)
    one_day = datetime.timedelta(days=1)
    while not is_workday(hte_code, curr, exclusion_dates, custom_six_day_htes):
        curr += one_day
    return curr


def get_effective_capacity(
    hte_code: str,
    d: datetime.date,
    custom_capacities: Optional[Dict[str, Any]] = None,
) -> int:
    """
    Resolve effective daily capacity for `hte_code` on date `d`.
    Accounts for effective-date rules such as IO City (cap 40 through 2026-10-23, 15/25 thereafter)
    and grandfathered concurrency rules (e.g., IO - PENRO cap 5 through 2026-11-12).
    """
    canon = normalize_hte_code(hte_code)
    d_iso = d.isoformat()

    # Pre-existing grandfathered floor capacities
    grandfathered_floor: Optional[int] = None
    if canon in ("IO - PENRO", "IO PENRO") and d_iso <= "2026-11-12":
        grandfathered_floor = 5
    elif canon == "IO City" and d_iso <= "2026-10-23":
        grandfathered_floor = 40

    resolved_cap: Optional[int] = None

    if custom_capacities and canon in custom_capacities:
        spec = custom_capacities[canon]
        if isinstance(spec, (int, float)):
            resolved_cap = int(spec)
        elif isinstance(spec, dict):
            # Check date_overrides first: [{"start": "...", "end": "...", "capacity": 40}]
            for ov in spec.get("date_overrides", []):
                s_ov = ov.get("start") or "0000-01-01"
                e_ov = ov.get("end") or "9999-12-31"
                if s_ov <= d_iso <= e_ov and ov.get("capacity") is not None:
                    resolved_cap = int(ov["capacity"])
                    break
            if resolved_cap is None and spec.get("first_placement_cutoff") and spec.get("first_placement_capacity") is not None:
                if d_iso <= str(spec["first_placement_cutoff"]):
                    resolved_cap = int(spec["first_placement_capacity"])
            if resolved_cap is None and spec.get("capacity") is not None:
                resolved_cap = int(spec["capacity"])

    if resolved_cap is None:
        default_cfg = DEFAULT_HTE_MAP.get(canon)
        if default_cfg:
            if default_cfg.get("first_placement_cutoff") and default_cfg.get("first_placement_capacity") is not None:
                if d_iso <= str(default_cfg["first_placement_cutoff"]):
                    resolved_cap = int(default_cfg["first_placement_capacity"])
            if resolved_cap is None:
                resolved_cap = int(default_cfg["capacity"])

    final_cap = resolved_cap if resolved_cap is not None else 20
    if grandfathered_floor is not None:
        final_cap = max(final_cap, grandfathered_floor)

    return final_cap


def audit_plan_daily_timeline(
    assignments: List[Dict[str, Any]],
    hte_capacities: Optional[Dict[str, Any]] = None,
    exclusion_dates: Optional[Dict[str, str]] = None,
    acknowledged_exceptions: Optional[List[Dict[str, Any]]] = None,
    custom_six_day_htes: Optional[Set[str]] = None,
) -> Dict[str, Any]:
    """
    Perform a high-precision daily cumulative capacity & calendar audit across all assignments:
    1. Validates workday fulfillment per assignment against setting duration rules (15/13/8/15)
       under site calendars (Clinical Luntian Mon-Sat; all others Mon-Fri) and exclusion dates.
    2. Sweeps every calendar day from coverage start to coverage end to compute active attendance
       at each HTE across all student stages simultaneously.
    3. Identifies daily capacity overages, distinguishing same-day cohort turnover events
       (e.g., Clinical Luntian on 2026-11-11 with 23 outgoing + 13 incoming = 36 vs cap 25)
       from multi-day capacity breaches.
    4. Identifies legitimate overlapping cohorts that fit safely within site capacity
       (e.g., IO - PENRO 2 + 3 = 5 <= 5, IO City Stage 2 (13) + Stage 3 (2) = 15 <= 15).
    5. Checks student-level chronology, inter-rotation gaps, and same-day student conflicts.
    """
    excl_map = exclusion_dates if exclusion_dates is not None else DEFAULT_EXCLUSION_DATES
    excl_set = set(excl_map.keys())
    ack_list = acknowledged_exceptions or []
    ack_lookup: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for item in ack_list:
        h_k = normalize_hte_code(item.get("hte_code", ""))
        d_k = str(item.get("date", "")).strip()
        if h_k and d_k:
            ack_lookup[(h_k, d_k)] = item

    normalized_assignments: List[Dict[str, Any]] = []
    all_start_dates: List[datetime.date] = []
    all_end_dates: List[datetime.date] = []

    for idx, a in enumerate(assignments):
        setting = normalize_setting(a.get("setting", ""))
        hte_code = normalize_hte_code(a.get("hte_code", ""), setting_hint=setting)
        s_dt = a.get("start_dt") or parse_excel_date(a.get("start_date"))
        e_dt = a.get("end_dt") or parse_excel_date(a.get("end_date"))
        if not setting or not hte_code or not s_dt or not e_dt:
            continue
        student_name = str(a.get("student_name", "")).strip()
        norm_name = a.get("normalized_name") or normalize_student_name(student_name)
        stage = int(a.get("rotation_stage") or a.get("stage") or 1)
        student_no = int(a.get("student_no") or (idx + 1))

        all_start_dates.append(s_dt)
        all_end_dates.append(e_dt)

        normalized_assignments.append(
            {
                "assignment_index": idx,
                "student_no": student_no,
                "student_name": student_name,
                "normalized_name": norm_name,
                "rotation_stage": stage,
                "setting": setting,
                "hte_code": hte_code,
                "start_date": s_dt.isoformat(),
                "end_date": e_dt.isoformat(),
                "start_dt": s_dt,
                "end_dt": e_dt,
            }
        )

    if not normalized_assignments:
        return {
            "summary": {
                "student_count": 0,
                "assignment_count": 0,
                "coverage_start": None,
                "coverage_end": None,
                "total_scheduled_student_workdays": 0,
                "total_required_hours": 0,
                "daily_conflict_count": 0,
                "unacknowledged_conflict_count": 0,
                "acknowledged_conflict_count": 0,
                "turnover_conflict_count": 0,
                "multi_day_conflict_count": 0,
                "safe_overlap_days_count": 0,
                "workday_mismatch_count": 0,
                "student_chronology_issue_count": 0,
                "status": "pass",
            },
            "daily_conflicts": [],
            "safe_multi_cohort_overlaps": [],
            "workday_issues": [],
            "student_chronology_issues": [],
            "hte_summaries": [],
            "exclusion_dates": [{"date": k, "label": v} for k, v in sorted(excl_map.items())],
        }

    min_date = min(all_start_dates)
    max_date = max(all_end_dates)

    # 1. Workday fulfillment check per deployment group & assignment
    workday_issues: List[Dict[str, Any]] = []
    group_workday_cache: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    total_scheduled_student_workdays = 0
    total_required_hours = 0

    for a in normalized_assignments:
        setting = a["setting"]
        hte_code = a["hte_code"]
        s_iso = a["start_date"]
        e_iso = a["end_date"]
        g_key = (setting, hte_code, s_iso, e_iso)

        if g_key not in group_workday_cache:
            actual_days = count_workdays(
                hte_code, a["start_dt"], a["end_dt"], excl_set, custom_six_day_htes
            )
            req_days = REQUIRED_WORKDAYS.get(setting, 15)
            expected_end = compute_inclusive_end_date(
                hte_code, a["start_dt"], req_days, excl_set, custom_six_day_htes
            )
            group_workday_cache[g_key] = {
                "actual_workdays": actual_days,
                "required_workdays": req_days,
                "expected_end_date": expected_end.isoformat(),
                "student_count": 0,
                "stages": set(),
            }

        g_entry = group_workday_cache[g_key]
        g_entry["student_count"] += 1
        g_entry["stages"].add(a["rotation_stage"])
        total_scheduled_student_workdays += g_entry["actual_workdays"]
        total_required_hours += REQUIRED_HOURS.get(setting, 120)

    for (setting, hte_code, s_iso, e_iso), info in sorted(group_workday_cache.items()):
        if info["actual_workdays"] != info["required_workdays"]:
            diff = info["actual_workdays"] - info["required_workdays"]
            workday_issues.append(
                {
                    "setting": setting,
                    "hte_code": hte_code,
                    "start_date": s_iso,
                    "end_date": e_iso,
                    "stages": sorted(info["stages"]),
                    "student_count": info["student_count"],
                    "actual_workdays": info["actual_workdays"],
                    "required_workdays": info["required_workdays"],
                    "difference": diff,
                    "expected_end_date": info["expected_end_date"],
                    "calendar_basis": "Monday-Saturday (6-day)" if is_six_day_hte(hte_code, custom_six_day_htes) else "Monday-Friday (5-day)",
                    "message": (
                        f"{setting} — {hte_code} ({s_iso} to {e_iso}) has {info['actual_workdays']} valid workday(s) "
                        f"vs {info['required_workdays']} required ({'excess' if diff > 0 else 'shortage'} of {abs(diff)} day(s); "
                        f"expected inclusive end date: {info['expected_end_date']})."
                    ),
                }
            )

    # 2. Student-level chronology, setting completeness, and inter-rotation gap analysis
    by_student: Dict[str, List[Dict[str, Any]]] = {}
    for a in normalized_assignments:
        by_student.setdefault(a["normalized_name"], []).append(a)

    student_chronology_issues: List[Dict[str, Any]] = []
    student_gap_records: List[Dict[str, Any]] = []

    for norm_name, rots in sorted(by_student.items()):
        stu_name = rots[0]["student_name"]
        ordered = sorted(rots, key=lambda r: (r["rotation_stage"], r["start_dt"], r["end_dt"]))
        settings_seen = [r["setting"] for r in ordered]
        if len(set(settings_seen)) != 4 or len(ordered) != 4:
            missing_s = sorted({"Clinical", "Counseling", "Educational", "IO"} - set(settings_seen))
            student_chronology_issues.append(
                {
                    "student_name": stu_name,
                    "issue_type": "incomplete_or_duplicate_settings",
                    "settings_assigned": settings_seen,
                    "missing_settings": missing_s,
                    "message": f"Student '{stu_name}' has {len(ordered)} assignment(s) covering settings {settings_seen} (missing: {missing_s}).",
                }
            )

        for i in range(len(ordered) - 1):
            curr_r = ordered[i]
            next_r = ordered[i + 1]
            gap_days = (next_r["start_dt"] - curr_r["end_dt"]).days - 1
            if gap_days < 0:
                student_chronology_issues.append(
                    {
                        "student_name": stu_name,
                        "issue_type": "rotation_date_overlap",
                        "stage_1": curr_r["rotation_stage"],
                        "stage_2": next_r["rotation_stage"],
                        "span_1": f"{curr_r['hte_code']} ({curr_r['start_date']}..{curr_r['end_date']})",
                        "span_2": f"{next_r['hte_code']} ({next_r['start_date']}..{next_r['end_date']})",
                        "message": (
                            f"Student '{stu_name}' has overlapping rotations: Stage {curr_r['rotation_stage']} "
                            f"({curr_r['hte_code']} {curr_r['start_date']}..{curr_r['end_date']}) and Stage {next_r['rotation_stage']} "
                            f"({next_r['hte_code']} {next_r['start_date']}..{next_r['end_date']})."
                        ),
                    }
                )
            else:
                student_gap_records.append(
                    {
                        "student_name": stu_name,
                        "from_stage": curr_r["rotation_stage"],
                        "to_stage": next_r["rotation_stage"],
                        "gap_calendar_days": gap_days,
                    }
                )

    # 3. Daily cumulative occupancy sweep across all stages
    # Map: (hte_code, date) -> list of assignment dicts active on that workday
    occupancy: Dict[Tuple[str, datetime.date], List[Dict[str, Any]]] = {}
    hte_setting_lookup: Dict[str, str] = {cfg["hte_code"]: cfg["setting"] for cfg in DEFAULT_HTE_CONFIGS}
    htes_present: Set[str] = set()

    for a in normalized_assignments:
        hte_code = a["hte_code"]
        htes_present.add(hte_code)
        hte_setting_lookup[hte_code] = a["setting"]
        workdays = list_workdays_in_span(
            hte_code, a["start_dt"], a["end_dt"], excl_set, custom_six_day_htes
        )
        for d in workdays:
            occupancy.setdefault((hte_code, d), []).append(a)

    daily_conflicts: List[Dict[str, Any]] = []
    safe_overlap_spans_by_hte: Dict[str, List[Dict[str, Any]]] = {}
    hte_daily_series: Dict[str, List[Dict[str, Any]]] = {h: [] for h in sorted(htes_present)}

    # Sweep per HTE and date
    for hte_code in sorted(htes_present):
        setting = hte_setting_lookup.get(hte_code, "")
        curr_d = min_date
        one_day = datetime.timedelta(days=1)

        while curr_d <= max_date:
            d_iso = curr_d.isoformat()
            allowed = is_workday(hte_code, curr_d, excl_set, custom_six_day_htes)
            active_list = occupancy.get((hte_code, curr_d), []) if allowed else []

            # Deduplicate by normalized student name to count distinct attending students
            distinct_students: Dict[str, Dict[str, Any]] = {}
            cohorts_on_day: Dict[Tuple[int, str, str], List[str]] = {}

            for a in active_list:
                distinct_students[a["normalized_name"]] = a
                c_key = (a["rotation_stage"], a["start_date"], a["end_date"])
                cohorts_on_day.setdefault(c_key, []).append(a["student_name"])

            active_count = len(distinct_students)
            eff_cap = get_effective_capacity(hte_code, curr_d, hte_capacities)

            if active_count > 0:
                cohort_breakdown = [
                    {
                        "rotation_stage": stg,
                        "start_date": s_c,
                        "end_date": e_c,
                        "student_count": len(stu_names),
                        "students": sorted(stu_names),
                        "is_ending_today": e_c == d_iso,
                        "is_starting_today": s_c == d_iso,
                    }
                    for (stg, s_c, e_c), stu_names in sorted(cohorts_on_day.items())
                ]

                outgoing = [c for c in cohort_breakdown if c["is_ending_today"] and not c["is_starting_today"]]
                incoming = [c for c in cohort_breakdown if c["is_starting_today"] and not c["is_ending_today"]]
                outgoing_count = sum(c["student_count"] for c in outgoing)
                incoming_count = sum(c["student_count"] for c in incoming)

                is_turnover = bool(outgoing and incoming)
                overage = max(0, active_count - eff_cap)
                ack_entry = ack_lookup.get((hte_code, d_iso)) or ack_lookup.get((hte_code, "*"))
                is_acknowledged = ack_entry is not None

                day_status = "ok"
                if overage > 0:
                    if is_acknowledged:
                        day_status = "acknowledged_turnover" if is_turnover else "acknowledged_override"
                    elif is_turnover:
                        day_status = "turnover_conflict"
                    else:
                        day_status = "capacity_conflict"
                elif len(cohort_breakdown) > 1:
                    day_status = "safe_overlap"

                hte_daily_series[hte_code].append(
                    {
                        "date": d_iso,
                        "day_of_week": curr_d.strftime("%a"),
                        "active_count": active_count,
                        "capacity": eff_cap,
                        "overage": overage,
                        "status": day_status,
                        "is_turnover_day": is_turnover,
                        "acknowledged": is_acknowledged,
                        "cohort_count": len(cohort_breakdown),
                        "cohorts": cohort_breakdown,
                    }
                )

                if overage > 0:
                    daily_conflicts.append(
                        {
                            "id": f"CONF-{len(daily_conflicts) + 1:03d}",
                            "setting": setting,
                            "hte_code": hte_code,
                            "date": d_iso,
                            "day_of_week": curr_d.strftime("%A"),
                            "active_count": active_count,
                            "capacity": eff_cap,
                            "overage": overage,
                            "is_turnover_day": is_turnover,
                            "outgoing_count": outgoing_count,
                            "incoming_count": incoming_count,
                            "acknowledged": is_acknowledged,
                            "acknowledged_by": ack_entry.get("acknowledged_by") if ack_entry else None,
                            "acknowledged_at": ack_entry.get("acknowledged_at") if ack_entry else None,
                            "acknowledged_reason": ack_entry.get("reason") if ack_entry else None,
                            "cohorts": cohort_breakdown,
                            "explanation": (
                                f"Same-day cohort turnover at {hte_code} on {d_iso}: "
                                f"{outgoing_count} outgoing intern(s) finishing on {d_iso} overlap with "
                                f"{incoming_count} incoming intern(s) starting on {d_iso}, totaling "
                                f"{active_count} active interns against a daily capacity of {eff_cap} (+{overage} over cap)."
                                if is_turnover
                                else f"Cumulative daily attendance at {hte_code} on {d_iso} reaches {active_count} interns "
                                f"across {len(cohort_breakdown)} active cohort(s), exceeding daily capacity of {eff_cap} (+{overage} over cap)."
                            ),
                        }
                    )
                elif len(cohort_breakdown) > 1:
                    safe_overlap_spans_by_hte.setdefault(hte_code, []).append(
                        {
                            "date": d_iso,
                            "active_count": active_count,
                            "capacity": eff_cap,
                            "cohorts": cohort_breakdown,
                        }
                    )

            curr_d += one_day

    # Collapse contiguous safe overlap days into readable summary records
    safe_multi_cohort_overlaps: List[Dict[str, Any]] = []
    for hte_code, day_items in sorted(safe_overlap_spans_by_hte.items()):
        if not day_items:
            continue
        setting = hte_setting_lookup.get(hte_code, "")
        # Group by identical cohort signature (stages + start/end dates)
        by_sig: Dict[str, Dict[str, Any]] = {}
        for item in day_items:
            sig = "|".join(
                f"S{c['rotation_stage']}:{c['start_date']}..{c['end_date']}:{c['student_count']}"
                for c in item["cohorts"]
            )
            entry = by_sig.setdefault(
                sig,
                {
                    "setting": setting,
                    "hte_code": hte_code,
                    "overlap_start": item["date"],
                    "overlap_end": item["date"],
                    "overlap_workdays": 0,
                    "combined_active_count": item["active_count"],
                    "capacity": item["capacity"],
                    "cohorts": [
                        {
                            "rotation_stage": c["rotation_stage"],
                            "start_date": c["start_date"],
                            "end_date": c["end_date"],
                            "student_count": c["student_count"],
                        }
                        for c in item["cohorts"]
                    ],
                },
            )
            entry["overlap_end"] = item["date"]
            entry["overlap_workdays"] += 1

        for sig, entry in sorted(by_sig.items(), key=lambda x: x[1]["overlap_start"]):
            safe_multi_cohort_overlaps.append(entry)

    # 4. Build per-HTE summary cards
    hte_summaries: List[Dict[str, Any]] = []
    for hte_code in sorted(htes_present):
        series = hte_daily_series.get(hte_code, [])
        setting = hte_setting_lookup.get(hte_code, "")
        peak_day = max(series, key=lambda d: (d["active_count"], d["date"])) if series else None
        conflict_days = [d for d in series if d["overage"] > 0]
        unack_conflict_days = [d for d in series if d["overage"] > 0 and not d["acknowledged"]]
        turnover_days = [d for d in series if d["is_turnover_day"] and d["overage"] > 0]
        safe_overlap_days = [d for d in series if d["status"] == "safe_overlap"]

        # Distinct students assigned to this HTE across the entire plan
        distinct_hte_students = {
            a["normalized_name"] for a in normalized_assignments if a["hte_code"] == hte_code
        }
        default_cap = get_effective_capacity(hte_code, max_date, hte_capacities)

        hte_summaries.append(
            {
                "setting": setting,
                "hte_code": hte_code,
                "calendar_basis": "Mon–Sat (6-day)" if is_six_day_hte(hte_code, custom_six_day_htes) else "Mon–Fri (5-day)",
                "default_capacity": default_cap,
                "distinct_students_total": len(distinct_hte_students),
                "active_workdays_count": len(series),
                "total_student_workdays": sum(d["active_count"] for d in series),
                "peak_active_count": peak_day["active_count"] if peak_day else 0,
                "peak_capacity": peak_day["capacity"] if peak_day else default_cap,
                "peak_date": peak_day["date"] if peak_day else None,
                "conflict_days_count": len(conflict_days),
                "unacknowledged_conflict_days_count": len(unack_conflict_days),
                "turnover_days_count": len(turnover_days),
                "safe_overlap_days_count": len(safe_overlap_days),
                "daily_series": series,
            }
        )

    unacknowledged_conflicts = [c for c in daily_conflicts if not c["acknowledged"]]
    acknowledged_conflicts = [c for c in daily_conflicts if c["acknowledged"]]
    turnover_conflicts = [c for c in daily_conflicts if c["is_turnover_day"]]
    multi_day_conflicts = [c for c in daily_conflicts if not c["is_turnover_day"]]

    if any(not c["is_turnover_day"] and not c["acknowledged"] for c in daily_conflicts):
        overall_status = "conflict"
    elif unacknowledged_conflicts:
        overall_status = "turnover_warning"
    else:
        overall_status = "pass"

    return {
        "summary": {
            "student_count": len(by_student),
            "assignment_count": len(normalized_assignments),
            "coverage_start": min_date.isoformat(),
            "coverage_end": max_date.isoformat(),
            "total_scheduled_student_workdays": total_scheduled_student_workdays,
            "total_required_hours": total_required_hours,
            "daily_conflict_count": len(daily_conflicts),
            "unacknowledged_conflict_count": len(unacknowledged_conflicts),
            "acknowledged_conflict_count": len(acknowledged_conflicts),
            "turnover_conflict_count": len(turnover_conflicts),
            "multi_day_conflict_count": len(multi_day_conflicts),
            "safe_overlap_days_count": sum(s["safe_overlap_days_count"] for s in hte_summaries),
            "safe_overlap_spans_count": len(safe_multi_cohort_overlaps),
            "workday_mismatch_count": len(workday_issues),
            "student_chronology_issue_count": len(student_chronology_issues),
            "status": overall_status,
        },
        "daily_conflicts": daily_conflicts,
        "safe_multi_cohort_overlaps": safe_multi_cohort_overlaps,
        "workday_issues": workday_issues,
        "student_chronology_issues": student_chronology_issues,
        "hte_summaries": hte_summaries,
        "exclusion_dates": [{"date": k, "label": v} for k, v in sorted(excl_map.items())],
    }


# Compatibility aliases matching architectural specification
calculate_span_workdays = count_workdays
compute_end_date_for_workdays = compute_inclusive_end_date
is_valid_workday_for_hte = is_workday

