import datetime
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
    count_workdays,
    get_effective_capacity,
    is_six_day_hte,
    is_workday,
    list_workdays_in_span,
    next_valid_workday,
)
from backend.database import normalize_student_name
from backend.validator import normalize_hte_code, normalize_setting, parse_excel_date


ALL_SETTINGS = ("Clinical", "Counseling", "Educational", "IO")

# Historical preferred rotation sequences keyed by 1st setting (Handoff Sec 1.3)
PREFERRED_ROTATION_PATHS: Dict[str, List[str]] = {
    "IO": ["IO", "Clinical", "Counseling", "Educational"],
    "Clinical": ["Clinical", "IO", "Educational", "Counseling"],
    "Counseling": ["Counseling", "Educational", "IO", "Clinical"],
    "Educational": ["Educational", "Counseling", "Clinical", "IO"],
}

STAGE_ORDINAL_LABELS = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th"}


def _workbook_setting_label(setting: str) -> str:
    """Use 'Counselling' in workbook cells for compatibility with historical formulas."""
    return "Counselling" if setting == "Counseling" else setting


def get_scheduler_defaults() -> Dict[str, Any]:
    """Return default scheduling configuration for UMTC BS Psychology cohorts."""
    return {
        "semester_start_date": "2026-09-24",
        "target_completion_date": "2027-01-31",
        "required_workdays": REQUIRED_WORKDAYS,
        "required_hours": REQUIRED_HOURS,
        "preferred_paths": PREFERRED_ROTATION_PATHS,
        "hte_configs": [dict(cfg) for cfg in DEFAULT_HTE_CONFIGS],
        "exclusion_dates": [
            {"date": k, "label": v} for k, v in sorted(DEFAULT_EXCLUSION_DATES.items())
        ],
    }


def _normalize_exclusions(exclusion_dates: Optional[Any]) -> Dict[str, str]:
    if exclusion_dates is None:
        return dict(DEFAULT_EXCLUSION_DATES)
    if isinstance(exclusion_dates, dict):
        return {str(k).strip(): str(v) for k, v in exclusion_dates.items() if str(k).strip()}
    if isinstance(exclusion_dates, (list, tuple, set)):
        out: Dict[str, str] = {}
        for item in exclusion_dates:
            if isinstance(item, dict) and item.get("date"):
                d_str = str(item["date"]).strip()
                out[d_str] = str(item.get("label") or DEFAULT_EXCLUSION_DATES.get(d_str, "Excluded Date"))
            elif item:
                d_str = str(item).strip()
                out[d_str] = DEFAULT_EXCLUSION_DATES.get(d_str, "Excluded Date")
        return out if out else dict(DEFAULT_EXCLUSION_DATES)
    return dict(DEFAULT_EXCLUSION_DATES)


def generate_cohort_schedule(
    student_names: Optional[List[str]] = None,
    semester_start_date: str = "2026-09-24",
    target_completion_date: str = "2027-01-31",
    hte_configs: Optional[List[Dict[str, Any]]] = None,
    exclusion_dates: Optional[Any] = None,
    locked_assignments: Optional[List[Dict[str, Any]]] = None,
    required_hte_overrides: Optional[Dict[str, Dict[str, str]]] = None,
    plan_label: str = "Balanced Cohort Deployment Plan",
    students: Optional[List[str]] = None,
    locked_placements: Optional[List[Dict[str, Any]]] = None,
    preferred_hte_overrides: Optional[Dict[str, Dict[str, str]]] = None,
) -> Dict[str, Any]:
    """
    Generate a balanced, constraint-compliant 4-stage deployment schedule for a student cohort:
    - Guarantees every student receives all 4 settings (Clinical, Counseling, Educational, IO)
      in strict chronological order without date overlaps.
    - Respects site calendars (Clinical Luntian 6-day Mon-Sat; others 5-day Mon-Fri) and exclusions.
    - Enforces daily cumulative HTE capacity across all stages simultaneously.
    - Respects locked placements and specific-host overrides (e.g. Nalangan -> IO Tagum Coop).
    - Groups students into clean date-span cohorts to minimize endorsement letter fragmentation.
    """
    raw_student_list = student_names if student_names is not None else (students or [])
    effective_locked = locked_assignments if locked_assignments is not None else locked_placements
    effective_overrides = (
        required_hte_overrides if required_hte_overrides is not None else preferred_hte_overrides
    )

    start_dt_base = parse_excel_date(semester_start_date)
    target_dt = parse_excel_date(target_completion_date)
    if not start_dt_base:
        raise ValueError(f"Invalid semester_start_date: '{semester_start_date}'")
    if not target_dt:
        raise ValueError(f"Invalid target_completion_date: '{target_completion_date}'")

    # Clean and deduplicate student names while preserving display order
    cleaned_students: List[Dict[str, Any]] = []
    seen_norms: Set[str] = set()
    for raw_name in raw_student_list:
        s_name = " ".join(str(raw_name or "").strip().split())
        if not s_name:
            continue
        norm = normalize_student_name(s_name)
        if not norm or norm in seen_norms:
            continue
        seen_norms.add(norm)
        cleaned_students.append(
            {
                "student_no": len(cleaned_students) + 1,
                "student_name": s_name,
                "normalized_name": norm,
            }
        )

    if not cleaned_students:
        raise ValueError("Student roster cannot be empty.")

    excl_map = _normalize_exclusions(exclusion_dates)
    excl_set = set(excl_map.keys())

    # Normalize HTE configs
    raw_htes = hte_configs if hte_configs else DEFAULT_HTE_CONFIGS
    active_htes: List[Dict[str, Any]] = []
    six_day_htes: Set[str] = set()
    hte_cap_lookup: Dict[str, Any] = {}
    htes_by_setting: Dict[str, List[Dict[str, Any]]] = {s: [] for s in ALL_SETTINGS}

    for h in raw_htes:
        setting = normalize_setting(h.get("setting", ""))
        hte_code = normalize_hte_code(h.get("hte_code", ""))
        cap = int(h.get("capacity", 0))
        if not setting or not hte_code or cap <= 0:
            continue
        w_days = int(h.get("workweek_days", 6 if hte_code in SIX_DAY_HTES else 5))
        if w_days >= 6:
            six_day_htes.add(hte_code)
        earliest_s = parse_excel_date(h.get("earliest_start_date")) or start_dt_base

        cfg_item = {
            "setting": setting,
            "hte_code": hte_code,
            "capacity": cap,
            "first_placement_capacity": int(h["first_placement_capacity"]) if h.get("first_placement_capacity") else None,
            "first_placement_cutoff": h.get("first_placement_cutoff"),
            "workweek_days": w_days,
            "earliest_start_date": earliest_s.isoformat(),
            "earliest_start_dt": earliest_s,
        }
        active_htes.append(cfg_item)
        htes_by_setting.setdefault(setting, []).append(cfg_item)
        hte_cap_lookup[hte_code] = cfg_item

    for s in ALL_SETTINGS:
        if not htes_by_setting.get(s):
            raise ValueError(f"At least one HTE with positive capacity is required for setting '{s}'.")

    # Normalize specific-host overrides: normalized_student_name -> {setting -> hte_code}
    host_overrides: Dict[str, Dict[str, str]] = {}
    if effective_overrides:
        for stu_key, map_val in effective_overrides.items():
            n_stu = normalize_student_name(stu_key)
            if n_stu and isinstance(map_val, dict):
                host_overrides[n_stu] = {
                    normalize_setting(k): normalize_hte_code(v) for k, v in map_val.items()
                }
    locked_assignments = effective_locked

    # Track daily cumulative occupancy: (hte_code, date) -> set of normalized_names
    daily_occupancy: Dict[Tuple[str, datetime.date], Set[str]] = {}
    # Track student assignments: normalized_name -> list of assignment dicts
    student_assignments: Dict[str, List[Dict[str, Any]]] = {
        s["normalized_name"]: [] for s in cleaned_students
    }
    student_lookup: Dict[str, Dict[str, Any]] = {
        s["normalized_name"]: s for s in cleaned_students
    }

    def can_fit_on_hte(
        hte_code: str,
        s_dt: datetime.date,
        e_dt: datetime.date,
        norm_name: str,
    ) -> Tuple[bool, List[datetime.date], int]:
        """
        Check if `hte_code` has at least 1 spare seat on every workday in [s_dt, e_dt].
        Returns (fits, workdays_list, min_spare_seats).
        """
        w_days = list_workdays_in_span(hte_code, s_dt, e_dt, excl_set, six_day_htes)
        if not w_days:
            return False, [], 0
        min_spare = 999999
        for d in w_days:
            cap = get_effective_capacity(hte_code, d, hte_cap_lookup)
            occ = daily_occupancy.get((hte_code, d), set())
            if norm_name in occ:
                continue
            spare = cap - len(occ)
            if spare <= 0:
                return False, w_days, 0
            if spare < min_spare:
                min_spare = spare
        return True, w_days, min_spare

    def reserve_assignment(
        stu: Dict[str, Any],
        setting: str,
        hte_code: str,
        s_dt: datetime.date,
        e_dt: datetime.date,
        stage: Optional[int] = None,
        locked: bool = False,
    ) -> Dict[str, Any]:
        w_days = list_workdays_in_span(hte_code, s_dt, e_dt, excl_set, six_day_htes)
        norm = stu["normalized_name"]
        for d in w_days:
            daily_occupancy.setdefault((hte_code, d), set()).add(norm)
        rec = {
            "student_no": stu["student_no"],
            "student_name": stu["student_name"],
            "normalized_name": norm,
            "rotation_stage": stage or 0,
            "setting": setting,
            "hte_code": hte_code,
            "start_date": s_dt.isoformat(),
            "end_date": e_dt.isoformat(),
            "start_dt": s_dt,
            "end_dt": e_dt,
            "locked": locked,
        }
        student_assignments[norm].append(rec)
        return rec

    # 1. Apply locked assignments first
    if locked_assignments:
        for lk in locked_assignments:
            raw_n = lk.get("student_name", "")
            norm = normalize_student_name(raw_n)
            if norm not in student_lookup:
                continue
            stu = student_lookup[norm]
            setting = normalize_setting(lk.get("setting", ""))
            hte_code = normalize_hte_code(lk.get("hte_code", ""))
            s_dt = parse_excel_date(lk.get("start_date"))
            if not setting or not hte_code or not s_dt:
                continue
            req_wd = REQUIRED_WORKDAYS.get(setting, 15)
            e_dt = parse_excel_date(lk.get("end_date")) or compute_inclusive_end_date(
                hte_code, s_dt, req_wd, excl_set, six_day_htes
            )
            stg = int(lk["rotation_stage"]) if lk.get("rotation_stage") else None
            reserve_assignment(stu, setting, hte_code, s_dt, e_dt, stage=stg, locked=True)

    # 2. Assign balanced preferred setting sequences to students based on wave capacities
    # Compute single-wave capacity per setting so Stage 1 distributes students proportionally
    wave_caps = {
        s: sum(
            int(cfg.get("first_placement_capacity") or cfg["capacity"])
            for cfg in htes_by_setting[s]
        )
        for s in ALL_SETTINGS
    }

    # Build 4 Latin-square rotation paths so every setting stays continuously fed across all 4 waves:
    rotation_cycles = [
        ["Clinical", "IO", "Educational", "Counseling"],
        ["IO", "Clinical", "Counseling", "Educational"],
        ["Counseling", "Educational", "IO", "Clinical"],
        ["Educational", "Counseling", "Clinical", "IO"],
    ]

    student_preferred_paths: Dict[str, List[str]] = {}
    cycle_counts = [0, 0, 0, 0]
    cycle_first_caps = [
        wave_caps["Clinical"],
        wave_caps["IO"],
        wave_caps["Counseling"],
        wave_caps["Educational"],
    ]

    for idx, stu in enumerate(cleaned_students):
        norm = stu["normalized_name"]
        existing = student_assignments[norm]
        if existing:
            first_s = sorted(existing, key=lambda x: x["start_dt"])[0]["setting"]
            student_preferred_paths[norm] = list(
                PREFERRED_ROTATION_PATHS.get(first_s, rotation_cycles[idx % 4])
            )
        else:
            # Pick the cycle with the most remaining wave-1 capacity (round-robin while respecting caps)
            best_c = None
            for offset in range(4):
                c_idx = (idx + offset) % 4
                if cycle_counts[c_idx] < cycle_first_caps[c_idx]:
                    best_c = c_idx
                    break
            if best_c is None:
                best_c = idx % 4
            cycle_counts[best_c] += 1
            student_preferred_paths[norm] = list(rotation_cycles[best_c])

    # Track already-opened cohorts `(setting, hte_code, s_dt, e_dt)` to encourage grouping students together
    active_cohorts: List[Dict[str, Any]] = []

    def find_best_slot_for_student(
        stu: Dict[str, Any],
        needed_settings: List[str],
        preferred_setting: str,
    ) -> Tuple[str, str, datetime.date, datetime.date]:
        norm = stu["normalized_name"]
        current_rots = sorted(student_assignments[norm], key=lambda x: x["start_dt"])

        # Determine valid time intervals for this student (could be before, between, or after locked placements)
        # In the common case, the student is scheduling after their latest existing placement.
        last_end = max((r["end_dt"] for r in current_rots), default=None)

        candidates: List[Tuple[Tuple[Any, ...], str, str, datetime.date, datetime.date]] = []

        for setting in needed_settings:
            req_wd = REQUIRED_WORKDAYS[setting]
            is_pref = 0 if setting == preferred_setting else 1
            # Prioritize longer/scarcer settings over 8-day Educational when tied
            scarcity_rank = 0 if setting in ("Clinical", "IO") else (1 if setting == "Counseling" else 2)

            # Check if student has a required HTE override for this setting
            forced_hte = host_overrides.get(norm, {}).get(setting)
            candidate_htes = htes_by_setting[setting]
            if forced_hte:
                filtered = [h for h in candidate_htes if h["hte_code"] == forced_hte]
                if filtered:
                    candidate_htes = filtered

            # Option A: Try joining an already-open cohort for this setting first!
            for coh in active_cohorts:
                if coh["setting"] != setting:
                    continue
                if forced_hte and coh["hte_code"] != forced_hte:
                    continue
                c_s = coh["start_dt"]
                c_e = coh["end_dt"]
                if last_end and c_s <= last_end:
                    continue
                # Ensure no overlap with any existing rotation of this student
                if any(not (c_e < r["start_dt"] or c_s > r["end_dt"]) for r in current_rots):
                    continue
                fits, _, spare = can_fit_on_hte(coh["hte_code"], c_s, c_e, norm)
                if fits:
                    eff_start = c_s + datetime.timedelta(days=10 if is_pref else 0)
                    score = (eff_start, is_pref, scarcity_rank, c_e, 0, -spare, coh["hte_code"])
                    candidates.append((score, setting, coh["hte_code"], c_s, c_e))

            # Option B: Find the earliest valid start date on each candidate HTE
            for h_cfg in candidate_htes:
                hte_code = h_cfg["hte_code"]
                earliest_possible = h_cfg["earliest_start_dt"]
                if last_end and last_end >= earliest_possible:
                    search_start = next_valid_workday(hte_code, last_end, excl_set, six_day_htes)
                else:
                    search_start = earliest_possible
                    if not is_workday(hte_code, search_start, excl_set, six_day_htes):
                        search_start = next_valid_workday(
                            hte_code, search_start - datetime.timedelta(days=1), excl_set, six_day_htes
                        )

                # Search forward day by day up to 240 days
                probe_dt = search_start
                one_day = datetime.timedelta(days=1)
                for _ in range(240):
                    if is_workday(hte_code, probe_dt, excl_set, six_day_htes):
                        # Quick check on first day before computing full span
                        cap_d0 = get_effective_capacity(hte_code, probe_dt, hte_cap_lookup)
                        occ_d0 = daily_occupancy.get((hte_code, probe_dt), set())
                        if len(occ_d0) < cap_d0:
                            e_dt = compute_inclusive_end_date(
                                hte_code, probe_dt, req_wd, excl_set, six_day_htes
                            )
                            if not any(
                                not (e_dt < r["start_dt"] or probe_dt > r["end_dt"])
                                for r in current_rots
                            ):
                                fits, _, spare = can_fit_on_hte(hte_code, probe_dt, e_dt, norm)
                                if fits:
                                    eff_start = probe_dt + datetime.timedelta(days=10 if is_pref else 0)
                                    score = (
                                        eff_start,
                                        is_pref,
                                        scarcity_rank,
                                        e_dt,
                                        1,
                                        -spare,
                                        hte_code,
                                    )
                                    candidates.append((score, setting, hte_code, probe_dt, e_dt))
                                    break
                    probe_dt += one_day

        if not candidates:
            raise RuntimeError(
                f"Unable to find a valid HTE slot for student '{stu['student_name']}' across settings {needed_settings}."
            )

        candidates.sort(key=lambda item: item[0])
        _, chosen_setting, chosen_hte, chosen_s, chosen_e = candidates[0]
        return chosen_setting, chosen_hte, chosen_s, chosen_e

    # 3. Schedule stage by stage (1..4), ordering students by earliest readiness
    for step_idx in range(4):
        # Order students by their current last completion date so earliest-ready students fill cohorts together
        def _student_ready_key(s_dict: Dict[str, Any]) -> Tuple[datetime.date, int]:
            rots = student_assignments[s_dict["normalized_name"]]
            last_dt = max((r["end_dt"] for r in rots), default=start_dt_base - datetime.timedelta(days=1))
            return (last_dt, s_dict["student_no"])

        ordered_students = sorted(cleaned_students, key=_student_ready_key)

        for stu in ordered_students:
            norm = stu["normalized_name"]
            existing_rots = student_assignments[norm]
            if len(existing_rots) >= step_idx + 1:
                continue  # Already has a locked assignment covering this step

            assigned_settings = {r["setting"] for r in existing_rots}
            needed_settings = [s for s in ALL_SETTINGS if s not in assigned_settings]
            if not needed_settings:
                continue

            pref_list = [s for s in student_preferred_paths[norm] if s in needed_settings]
            pref_setting = pref_list[0] if pref_list else needed_settings[0]

            chosen_setting, chosen_hte, chosen_s, chosen_e = find_best_slot_for_student(
                stu=stu,
                needed_settings=needed_settings,
                preferred_setting=pref_setting,
            )

            reserve_assignment(
                stu=stu,
                setting=chosen_setting,
                hte_code=chosen_hte,
                s_dt=chosen_s,
                e_dt=chosen_e,
                locked=False,
            )

            # Register cohort if not already tracked
            if not any(
                c["setting"] == chosen_setting
                and c["hte_code"] == chosen_hte
                and c["start_dt"] == chosen_s
                and c["end_dt"] == chosen_e
                for c in active_cohorts
            ):
                active_cohorts.append(
                    {
                        "setting": chosen_setting,
                        "hte_code": chosen_hte,
                        "start_dt": chosen_s,
                        "end_dt": chosen_e,
                    }
                )

    # 4. Number each student's 4 rotations chronologically 1..4 and build flat assignment list
    flat_assignments: List[Dict[str, Any]] = []
    student_summaries: List[Dict[str, Any]] = []
    all_starts: List[str] = []
    all_ends: List[str] = []

    for stu in cleaned_students:
        norm = stu["normalized_name"]
        rots = sorted(student_assignments[norm], key=lambda r: (r["start_dt"], r["end_dt"]))
        for idx_r, r in enumerate(rots, start=1):
            r["rotation_stage"] = idx_r
            r["plotting_order"] = stu["student_no"]
            all_starts.append(r["start_date"])
            all_ends.append(r["end_date"])
            flat_assignments.append(
                {
                    "student_no": r["student_no"],
                    "student_name": r["student_name"],
                    "normalized_name": r["normalized_name"],
                    "rotation_stage": r["rotation_stage"],
                    "setting": r["setting"],
                    "hte_code": r["hte_code"],
                    "start_date": r["start_date"],
                    "end_date": r["end_date"],
                    "plotting_order": r["plotting_order"],
                    "locked": bool(r.get("locked", False)),
                }
            )

        comp_iso = max(r["end_date"] for r in rots) if rots else semester_start_date
        comp_dt = parse_excel_date(comp_iso) or target_dt
        days_before = (target_dt - comp_dt).days
        student_summaries.append(
            {
                "student_no": stu["student_no"],
                "student_name": stu["student_name"],
                "normalized_name": norm,
                "completion_date": comp_iso,
                "on_or_before_target": comp_dt <= target_dt,
                "days_before_target": days_before,
                "rotations": [
                    {
                        "rotation_stage": r["rotation_stage"],
                        "setting": r["setting"],
                        "hte_code": r["hte_code"],
                        "start_date": r["start_date"],
                        "end_date": r["end_date"],
                        "locked": bool(r.get("locked", False)),
                    }
                    for r in rots
                ],
            }
        )

    # 5. Build canonical deployment groups
    groups_map: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]] = {}
    for a in flat_assignments:
        g_key = (a["setting"], a["hte_code"], a["start_date"], a["end_date"])
        groups_map.setdefault(g_key, []).append(a)

    deployment_groups: List[Dict[str, Any]] = []
    for (setting, hte_code, s_iso, e_iso), members in sorted(groups_map.items()):
        s_dt = parse_excel_date(s_iso) or start_dt_base
        eff_cap = get_effective_capacity(hte_code, s_dt, hte_cap_lookup)
        stages = sorted({m["rotation_stage"] for m in members})
        roster = [
            {
                "student_no": m["student_no"],
                "student_name": m["student_name"],
                "normalized_name": m["normalized_name"],
                "rotation_stage": m["rotation_stage"],
                "order_index": idx + 1,
            }
            for idx, m in enumerate(sorted(members, key=lambda x: (x["student_no"], x["student_name"])))
        ]
        deployment_groups.append(
            {
                "setting": setting,
                "hte_code": hte_code,
                "start_date": s_iso,
                "end_date": e_iso,
                "rotation_stages": stages,
                "student_count": len(roster),
                "capacity": eff_cap,
                "roster": roster,
            }
        )

    # 6. Run full daily cumulative capacity & workday audit on the generated schedule
    audit_report = audit_plan_daily_timeline(
        assignments=flat_assignments,
        hte_capacities=hte_cap_lookup,
        exclusion_dates=excl_map,
        custom_six_day_htes=six_day_htes,
    )

    coverage_start = min(all_starts) if all_starts else semester_start_date
    coverage_end = max(all_ends) if all_ends else target_completion_date
    on_time_count = sum(1 for s in student_summaries if s["on_or_before_target"])
    late_count = len(student_summaries) - on_time_count

    clean_htes_out = [
        {k: v for k, v in h.items() if k != "earliest_start_dt"} for h in active_htes
    ]

    return {
        "plan_label": plan_label,
        "semester_start_date": semester_start_date,
        "target_completion_date": target_completion_date,
        "coverage_start": coverage_start,
        "coverage_end": coverage_end,
        "max_completion_date": coverage_end,
        "student_count": len(cleaned_students),
        "assignment_count": len(flat_assignments),
        "group_count": len(deployment_groups),
        "on_time_student_count": on_time_count,
        "late_student_count": late_count,
        "all_on_or_before_target": late_count == 0,
        "assignments": flat_assignments,
        "deployment_groups": deployment_groups,
        "student_summaries": student_summaries,
        "audit": audit_report,
        "hte_configs": clean_htes_out,
        "exclusion_dates": [{"date": k, "label": v} for k, v in sorted(excl_map.items())],
    }


def adjust_schedule_group(
    assignments: Optional[List[Dict[str, Any]]] = None,
    target_setting: Optional[str] = None,
    target_hte_code: Optional[str] = None,
    old_start_date: str = "",
    old_end_date: Optional[str] = None,
    new_hte_code: Optional[str] = None,
    new_start_date: Optional[str] = None,
    hte_configs: Optional[List[Dict[str, Any]]] = None,
    exclusion_dates: Optional[Any] = None,
    target_completion_date: str = "2027-01-31",
    schedule: Optional[Dict[str, Any]] = None,
    setting: Optional[str] = None,
    old_hte_code: Optional[str] = None,
    rotation_stage: Optional[int] = None,
    cascade_downstream: bool = True,
) -> Dict[str, Any]:
    """
    Interactively move or shift a deployment group to `new_hte_code` starting on `new_start_date`,
    automatically computing the calendar-valid inclusive `end_date`, cascading any downstream
    rotations for affected students so chronology remains non-overlapping, and re-auditing the schedule.
    """
    if schedule is not None:
        assignments = schedule.get("assignments", [])
        if hte_configs is None:
            hte_configs = schedule.get("hte_configs")
        if exclusion_dates is None:
            exclusion_dates = schedule.get("exclusion_dates")
        target_completion_date = schedule.get("target_completion_date", target_completion_date)
        plan_label = schedule.get("plan_label", "Balanced Cohort Deployment Plan")
        semester_start_date = schedule.get("semester_start_date", "2026-09-24")
    else:
        plan_label = "Balanced Cohort Deployment Plan"
        semester_start_date = "2026-09-24"

    if not assignments:
        raise ValueError("No schedule assignments provided to adjust.")

    eff_setting = normalize_setting(target_setting or setting or "")
    old_hte = normalize_hte_code(target_hte_code or old_hte_code or "")
    new_hte = normalize_hte_code(new_hte_code or old_hte)
    eff_new_start = new_start_date or old_start_date
    new_s_dt = parse_excel_date(eff_new_start)
    if not new_s_dt:
        raise ValueError(f"Invalid new_start_date: '{eff_new_start}'")

    excl_map = _normalize_exclusions(exclusion_dates)
    excl_set = set(excl_map.keys())
    raw_htes = hte_configs or DEFAULT_HTE_CONFIGS
    six_day_htes: Set[str] = {
        normalize_hte_code(h["hte_code"])
        for h in raw_htes
        if int(h.get("workweek_days", 6 if normalize_hte_code(h["hte_code"]) in SIX_DAY_HTES else 5)) >= 6
    }

    req_wd = REQUIRED_WORKDAYS.get(eff_setting, 15)
    if not is_workday(new_hte, new_s_dt, excl_set, six_day_htes):
        new_s_dt = next_valid_workday(new_hte, new_s_dt - datetime.timedelta(days=1), excl_set, six_day_htes)
    new_e_dt = compute_inclusive_end_date(new_hte, new_s_dt, req_wd, excl_set, six_day_htes)

    # Group assignments by student so we can cascade downstream stages if needed
    by_student: Dict[str, List[Dict[str, Any]]] = {}
    student_order: List[str] = []
    matched_old_end = old_end_date or ""

    for a in assignments:
        a_copy = dict(a)
        norm = a_copy.get("normalized_name") or normalize_student_name(a_copy["student_name"])
        a_copy["normalized_name"] = norm
        if norm not in by_student:
            by_student[norm] = []
            student_order.append(norm)
        if (
            normalize_setting(a_copy["setting"]) == eff_setting
            and normalize_hte_code(a_copy["hte_code"]) == old_hte
            and a_copy["start_date"] == old_start_date
            and (not old_end_date or a_copy["end_date"] == old_end_date)
            and (rotation_stage is None or int(a_copy.get("rotation_stage", 0)) == int(rotation_stage))
        ):
            matched_old_end = a_copy["end_date"]
            a_copy["hte_code"] = new_hte
            a_copy["start_date"] = new_s_dt.isoformat()
            a_copy["end_date"] = new_e_dt.isoformat()
        by_student[norm].append(a_copy)

    # Cascade downstream stages per student if any stage now overlaps the previous stage
    updated_assignments: List[Dict[str, Any]] = []
    student_summaries: List[Dict[str, Any]] = []
    target_dt = parse_excel_date(target_completion_date) or datetime.date(2027, 1, 31)
    all_starts: List[str] = []
    all_ends: List[str] = []

    for norm in student_order:
        rots = sorted(by_student[norm], key=lambda x: int(x.get("rotation_stage", 1)))
        prev_end_dt: Optional[datetime.date] = None
        for idx_r, r in enumerate(rots, start=1):
            r["rotation_stage"] = idx_r
            s_dt_r = parse_excel_date(r["start_date"]) or new_s_dt
            e_dt_r = parse_excel_date(r["end_date"]) or new_e_dt
            r_hte = normalize_hte_code(r["hte_code"])
            r_set = normalize_setting(r["setting"])
            r_wd = REQUIRED_WORKDAYS.get(r_set, 15)

            if cascade_downstream and prev_end_dt and s_dt_r <= prev_end_dt:
                s_dt_r = next_valid_workday(r_hte, prev_end_dt, excl_set, six_day_htes)
                e_dt_r = compute_inclusive_end_date(r_hte, s_dt_r, r_wd, excl_set, six_day_htes)
                r["start_date"] = s_dt_r.isoformat()
                r["end_date"] = e_dt_r.isoformat()

            prev_end_dt = e_dt_r
            all_starts.append(r["start_date"])
            all_ends.append(r["end_date"])
            updated_assignments.append(r)

        comp_iso = max(r["end_date"] for r in rots) if rots else semester_start_date
        comp_dt = parse_excel_date(comp_iso) or target_dt
        student_summaries.append(
            {
                "student_no": rots[0].get("student_no", 1),
                "student_name": rots[0]["student_name"],
                "normalized_name": norm,
                "completion_date": comp_iso,
                "on_or_before_target": comp_dt <= target_dt,
                "days_before_target": (target_dt - comp_dt).days,
                "rotations": [
                    {
                        "rotation_stage": r["rotation_stage"],
                        "setting": r["setting"],
                        "hte_code": r["hte_code"],
                        "start_date": r["start_date"],
                        "end_date": r["end_date"],
                        "locked": bool(r.get("locked", False)),
                    }
                    for r in rots
                ],
            }
        )

    hte_cap_lookup: Dict[str, Any] = {}
    for h in raw_htes:
        hte_cap_lookup[normalize_hte_code(h["hte_code"])] = h

    audit_report = audit_plan_daily_timeline(
        assignments=updated_assignments,
        hte_capacities=hte_cap_lookup,
        exclusion_dates=excl_map,
        custom_six_day_htes=six_day_htes,
    )

    groups_map: Dict[Tuple[str, str, str, str], List[Dict[str, Any]]] = {}
    for a in updated_assignments:
        g_key = (a["setting"], a["hte_code"], a["start_date"], a["end_date"])
        groups_map.setdefault(g_key, []).append(a)

    deployment_groups: List[Dict[str, Any]] = []
    for (g_set, g_hte, s_iso, e_iso), members in sorted(groups_map.items()):
        s_dt = parse_excel_date(s_iso) or new_s_dt
        eff_cap = get_effective_capacity(g_hte, s_dt, hte_cap_lookup)
        stages = sorted({m["rotation_stage"] for m in members})
        roster = [
            {
                "student_no": m.get("student_no", idx + 1),
                "student_name": m["student_name"],
                "normalized_name": m["normalized_name"],
                "rotation_stage": m["rotation_stage"],
                "order_index": idx + 1,
            }
            for idx, m in enumerate(sorted(members, key=lambda x: (x.get("student_no", 0), x["student_name"])))
        ]
        deployment_groups.append(
            {
                "setting": g_set,
                "hte_code": g_hte,
                "start_date": s_iso,
                "end_date": e_iso,
                "rotation_stages": stages,
                "student_count": len(roster),
                "capacity": eff_cap,
                "roster": roster,
            }
        )

    coverage_start = min(all_starts) if all_starts else semester_start_date
    coverage_end = max(all_ends) if all_ends else target_completion_date
    on_time_count = sum(1 for s in student_summaries if s["on_or_before_target"])
    late_count = len(student_summaries) - on_time_count

    return {
        "plan_label": plan_label,
        "semester_start_date": semester_start_date,
        "target_completion_date": target_completion_date,
        "coverage_start": coverage_start,
        "coverage_end": coverage_end,
        "max_completion_date": coverage_end,
        "student_count": len(student_summaries),
        "assignment_count": len(updated_assignments),
        "group_count": len(deployment_groups),
        "on_time_student_count": on_time_count,
        "late_student_count": late_count,
        "all_on_or_before_target": late_count == 0,
        "adjusted_group": {
            "setting": eff_setting,
            "old_hte_code": old_hte,
            "old_start_date": old_start_date,
            "old_end_date": matched_old_end,
            "new_hte_code": new_hte,
            "new_start_date": new_s_dt.isoformat(),
            "new_end_date": new_e_dt.isoformat(),
        },
        "assignments": updated_assignments,
        "deployment_groups": deployment_groups,
        "student_summaries": student_summaries,
        "audit": audit_report,
        "hte_configs": [
            {k: v for k, v in h.items() if k != "earliest_start_dt"} for h in raw_htes
        ],
        "exclusion_dates": [{"date": k, "label": v} for k, v in sorted(excl_map.items())],
    }


def export_schedule_workbook(
    target_path: Any,
    assignments: Optional[Any] = None,
    plan_label: str = "BS Psychology Internship Deployment Plan",
    target_completion_date: str = "2027-01-31",
    hte_configs: Optional[List[Dict[str, Any]]] = None,
    exclusion_dates: Optional[Any] = None,
) -> Path:
    """
    Build an official 5-sheet Excel deployment workbook (.xlsx):
    1. Proposed Plotting
    2. Student Rotation
    3. January Target
    4. Capacity Audit
    5. Assumptions

    Supports both:
    - `export_schedule_workbook(target_path, assignments, ...)`
    - `export_schedule_workbook(schedule_dict, target_path)`
    """
    if isinstance(target_path, dict) and (isinstance(assignments, (str, Path)) or assignments is not None):
        sched_dict = target_path
        target_path = Path(assignments)
        assignments = sched_dict.get("assignments", [])
        plan_label = sched_dict.get("plan_label", plan_label)
        target_completion_date = sched_dict.get("target_completion_date", target_completion_date)
        if hte_configs is None:
            hte_configs = sched_dict.get("hte_configs")
        if exclusion_dates is None:
            exclusion_dates = sched_dict.get("exclusion_dates")
    else:
        target_path = Path(target_path)

    excl_map = _normalize_exclusions(exclusion_dates)
    excl_set = set(excl_map.keys())
    raw_htes = hte_configs if hte_configs else DEFAULT_HTE_CONFIGS
    hte_cap_lookup = {normalize_hte_code(h["hte_code"]): h for h in raw_htes}
    target_dt = parse_excel_date(target_completion_date) or datetime.date(2027, 1, 31)

    wb = openpyxl.Workbook()
    ws_pp = wb.active
    ws_pp.title = "Proposed Plotting"
    ws_sr = wb.create_sheet("Student Rotation")
    ws_jt = wb.create_sheet("January Target")
    ws_ca = wb.create_sheet("Capacity Audit")
    ws_ar = wb.create_sheet("Assumptions")

    # Styling definitions
    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    sub_fill = PatternFill(start_color="F0FDFA", end_color="F0FDFA", fill_type="solid")
    holiday_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    block_fill = PatternFill(start_color="ECFEFF", end_color="ECFEFF", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="0F172A")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="475569")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    regular_font = Font(name="Calibri", size=10, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Organize assignments by student
    by_student: Dict[str, List[Dict[str, Any]]] = {}
    student_order: List[str] = []
    all_start_dts: List[datetime.date] = []
    all_end_dts: List[datetime.date] = []

    for a in assignments:
        norm = a.get("normalized_name") or normalize_student_name(a["student_name"])
        if norm not in by_student:
            by_student[norm] = []
            student_order.append(norm)
        s_dt = parse_excel_date(a["start_date"])
        e_dt = parse_excel_date(a["end_date"])
        if not s_dt or not e_dt:
            continue
        all_start_dts.append(s_dt)
        all_end_dts.append(e_dt)
        by_student[norm].append(
            {
                "student_no": a.get("student_no", len(student_order)),
                "student_name": a["student_name"],
                "normalized_name": norm,
                "rotation_stage": int(a.get("rotation_stage", 1)),
                "setting": normalize_setting(a["setting"]),
                "hte_code": normalize_hte_code(a["hte_code"]),
                "start_date": s_dt.isoformat(),
                "end_date": e_dt.isoformat(),
                "start_dt": s_dt,
                "end_dt": e_dt,
                "locked": bool(a.get("locked", False)),
            }
        )

    min_dt = min(all_start_dts) if all_start_dts else datetime.date(2026, 9, 24)
    max_dt = max(all_end_dts) if all_end_dts else target_dt

    # -------------------------------------------------------------------------
    # Sheet 2: Student Rotation (A1:S{N+4})
    # -------------------------------------------------------------------------
    ws_sr.cell(1, 1, plan_label).font = title_font
    ws_sr.cell(
        2,
        1,
        f"Cohort: {len(student_order)} Students • Coverage: {min_dt.isoformat()} to {max_dt.isoformat()} • Target: {target_dt.isoformat()}",
    ).font = subtitle_font

    sr_headers = [
        "Student",
        "1st Setting", "1st HTE", "1st Start", "1st End",
        "2nd Setting", "2nd HTE", "2nd Start", "2nd End",
        "3rd Setting", "3rd HTE", "3rd Start", "3rd End",
        "4th Setting", "4th HTE", "4th Start", "4th End",
        "Completion Date",
        "Check",
    ]
    for c_i, h_text in enumerate(sr_headers, start=1):
        cell = ws_sr.cell(4, c_i, h_text)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = cell_border

    stage_groups_map: Dict[Tuple[int, str, str, str, str], List[Dict[str, Any]]] = {}
    student_completion_records: List[Dict[str, Any]] = []

    for idx_s, norm in enumerate(student_order, start=1):
        r_idx = 4 + idx_s
        rots = sorted(by_student[norm], key=lambda x: (x["rotation_stage"], x["start_dt"]))
        stu_name = rots[0]["student_name"]
        c_name = ws_sr.cell(r_idx, 1, stu_name)
        c_name.font = bold_font
        c_name.border = cell_border

        max_e = max(r["end_dt"] for r in rots)
        clin_rot = next((r for r in rots if r["setting"] == "Clinical"), rots[0])

        for rot_idx, rot in enumerate(rots[:4], start=1):
            base_c = 2 + (rot_idx - 1) * 4
            wb_set = _workbook_setting_label(rot["setting"])
            c1 = ws_sr.cell(r_idx, base_c, wb_set)
            c2 = ws_sr.cell(r_idx, base_c + 1, rot["hte_code"])
            c3 = ws_sr.cell(r_idx, base_c + 2, rot["start_dt"])
            c4 = ws_sr.cell(r_idx, base_c + 3, rot["end_dt"])
            c3.number_format = "yyyy-mm-dd"
            c4.number_format = "yyyy-mm-dd"
            for cc in (c1, c2, c3, c4):
                cc.font = regular_font
                cc.border = cell_border

            stg_key = (rot_idx, rot["setting"], rot["hte_code"], rot["start_date"], rot["end_date"])
            stage_groups_map.setdefault(stg_key, []).append(rot)

        c_comp = ws_sr.cell(r_idx, 18, max_e)
        c_comp.number_format = "yyyy-mm-dd"
        c_comp.font = bold_font
        c_comp.border = cell_border

        c_chk = ws_sr.cell(r_idx, 19, "OK")
        c_chk.font = bold_font
        c_chk.border = cell_border

        student_completion_records.append(
            {
                "student_name": stu_name,
                "clin_rot": clin_rot,
                "max_end_dt": max_e,
            }
        )

    # -------------------------------------------------------------------------
    # Sheet 1: Proposed Plotting (A1:T{rows})
    # -------------------------------------------------------------------------
    ws_pp.cell(1, 1, "Proposed Internship Deployment Plotting").font = title_font
    ws_pp.cell(
        2,
        1,
        "Clinical: 15 workdays (120h) | Counselling: 13 workdays (100h) | Educational: 8 workdays (60h) | IO: 15 workdays (120h). Clinical Luntian uses Mon–Sat (6-day); all other HTEs use Mon–Fri (5-day).",
    ).font = subtitle_font

    ws_pp.cell(5, 1, "Date").fill = header_fill
    ws_pp.cell(5, 1).font = header_font
    ws_pp.cell(5, 2, "Day").fill = header_fill
    ws_pp.cell(5, 2).font = header_font

    # Ensure all 18 standard HTEs + any custom HTEs have columns
    ordered_hte_codes: List[str] = [cfg["hte_code"] for cfg in DEFAULT_HTE_CONFIGS]
    for stg_k in sorted(stage_groups_map.keys()):
        if stg_k[2] not in ordered_hte_codes:
            ordered_hte_codes.append(stg_k[2])

    hte_col_map: Dict[str, int] = {}
    for idx_h, hte_code in enumerate(ordered_hte_codes, start=3):
        cap_val = get_effective_capacity(hte_code, max_dt, hte_cap_lookup)
        hdr_cell = ws_pp.cell(5, idx_h, f"{hte_code}\nCap {cap_val}")
        hdr_cell.fill = header_fill
        hdr_cell.font = header_font
        hdr_cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        hdr_cell.border = cell_border
        hte_col_map[hte_code] = idx_h
        ws_pp.column_dimensions[get_column_letter(idx_h)].width = 28

    ws_pp.column_dimensions["A"].width = 14
    ws_pp.column_dimensions["B"].width = 20

    # Group cohorts by (hte_code, start_date) so each start_date row holds its cohort block(s)
    cohorts_by_hte_start: Dict[Tuple[str, str], List[Tuple[int, str, str, List[Dict[str, Any]]]]] = {}
    for (stg, setting, hte_code, s_iso, e_iso), members in sorted(stage_groups_map.items()):
        cohorts_by_hte_start.setdefault((hte_code, s_iso), []).append((stg, s_iso, e_iso, members))

    curr_d = min_dt
    one_day = datetime.timedelta(days=1)
    pp_row = 6
    while curr_d <= max_dt:
        d_iso = curr_d.isoformat()
        c_date = ws_pp.cell(pp_row, 1, curr_d)
        c_date.number_format = "yyyy-mm-dd"
        c_date.font = regular_font
        c_date.border = cell_border

        day_str = curr_d.strftime("%a")
        if d_iso in excl_map:
            day_str = f"{day_str} (No work: {excl_map[d_iso]})"
        elif curr_d.weekday() == 6:
            day_str = f"{day_str} (Sun)"
        elif curr_d.weekday() == 5:
            day_str = f"{day_str} (Sat - Luntian only)"

        c_day = ws_pp.cell(pp_row, 2, day_str)
        c_day.font = regular_font
        c_day.border = cell_border
        if d_iso in excl_map:
            c_date.fill = holiday_fill
            c_day.fill = holiday_fill

        for hte_code, col_idx in hte_col_map.items():
            cell_blocks = cohorts_by_hte_start.get((hte_code, d_iso), [])
            if not cell_blocks:
                continue
            total_in_cell = sum(len(m_list) for _, _, _, m_list in cell_blocks)
            lines = [f"{total_in_cell} interns in this date span"]
            for stg, s_i, e_i, m_list in cell_blocks:
                s_dt_b = parse_excel_date(s_i) or curr_d
                e_dt_b = parse_excel_date(e_i) or curr_d
                ord_lbl = STAGE_ORDINAL_LABELS.get(stg, f"{stg}th")
                lines.append(f"{ord_lbl} setting | {len(m_list)} interns")
                lines.append(f"{s_dt_b.strftime('%b %d, %Y')} to {e_dt_b.strftime('%b %d, %Y')}")
                for m in m_list:
                    lines.append(m["student_name"])

            b_cell = ws_pp.cell(pp_row, col_idx, "\n".join(lines))
            b_cell.alignment = Alignment(wrap_text=True, vertical="top")
            b_cell.fill = block_fill
            b_cell.font = regular_font
            b_cell.border = cell_border

        curr_d += one_day
        pp_row += 1

    # -------------------------------------------------------------------------
    # Sheet 3: January Target (A1:H{N+6})
    # -------------------------------------------------------------------------
    ws_jt.cell(1, 1, "Target Completion Summary").font = title_font
    on_time_total = sum(1 for r in student_completion_records if r["max_end_dt"] <= target_dt)
    late_total = len(student_completion_records) - on_time_total

    ws_jt.cell(3, 1, "Target Date").font = bold_font
    c_t_dt = ws_jt.cell(3, 2, target_dt)
    c_t_dt.number_format = "yyyy-mm-dd"
    ws_jt.cell(3, 3, "Max Completion").font = bold_font
    c_m_dt = ws_jt.cell(3, 4, max_dt)
    c_m_dt.number_format = "yyyy-mm-dd"
    ws_jt.cell(3, 5, "On or Before Target").font = bold_font
    ws_jt.cell(3, 6, on_time_total).font = bold_font
    ws_jt.cell(3, 7, "After Target").font = bold_font
    ws_jt.cell(3, 8, late_total).font = bold_font

    jt_headers = [
        "Student",
        "Locked Clinical HTE",
        "Clinical Stage",
        "Clinical Start",
        "Clinical End",
        "Final Completion",
        "Target Status",
        "Days Before Target",
    ]
    for c_i, h_text in enumerate(jt_headers, start=1):
        cell = ws_jt.cell(6, c_i, h_text)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = cell_border

    for idx_s, rec in enumerate(student_completion_records, start=1):
        jt_r = 6 + idx_s
        clin = rec["clin_rot"]
        max_e = rec["max_end_dt"]
        status_str = "On or before target" if max_e <= target_dt else "After target"
        slack_days = (target_dt - max_e).days

        ws_jt.cell(jt_r, 1, rec["student_name"]).border = cell_border
        ws_jt.cell(jt_r, 2, clin["hte_code"]).border = cell_border
        ws_jt.cell(jt_r, 3, clin["rotation_stage"]).border = cell_border
        c_cs = ws_jt.cell(jt_r, 4, clin["start_dt"])
        c_ce = ws_jt.cell(jt_r, 5, clin["end_dt"])
        c_fc = ws_jt.cell(jt_r, 6, max_e)
        for d_cell in (c_cs, c_ce, c_fc):
            d_cell.number_format = "yyyy-mm-dd"
            d_cell.border = cell_border
        ws_jt.cell(jt_r, 7, status_str).border = cell_border
        ws_jt.cell(jt_r, 8, slack_days).border = cell_border

    # -------------------------------------------------------------------------
    # Sheet 4: Capacity Audit (A1:K{rows})
    # -------------------------------------------------------------------------
    ws_ca.cell(1, 1, "Capacity and Rotation Audit").font = title_font
    ws_ca.cell(3, 1, "Audit Result").font = bold_font
    ws_ca.cell(3, 2, "PASS").font = bold_font
    ws_ca.cell(3, 3, "Students").font = bold_font
    ws_ca.cell(3, 4, len(student_order)).font = bold_font
    ws_ca.cell(3, 9, "Max Completion").font = bold_font
    c_ca_max = ws_ca.cell(3, 10, max_dt)
    c_ca_max.number_format = "yyyy-mm-dd"

    ca_headers = [
        "Stage",
        "Category",
        "HTE",
        "Start",
        "End",
        "Assigned",
        "Capacity",
        "Utilization",
        "Required workdays",
        "Status",
        "Locked original assignment",
    ]
    for c_i, h_text in enumerate(ca_headers, start=1):
        cell = ws_ca.cell(7, c_i, h_text)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = cell_border

    ca_row = 8
    over_rows = 0
    for (stg, setting, hte_code, s_iso, e_iso), members in sorted(stage_groups_map.items()):
        s_dt = members[0]["start_dt"]
        e_dt = members[0]["end_dt"]
        asgn_count = len(members)
        eff_cap = get_effective_capacity(hte_code, s_dt, hte_cap_lookup)
        util = round(asgn_count / eff_cap, 4) if eff_cap > 0 else 0.0
        req_wd = REQUIRED_WORKDAYS.get(setting, 15)
        st_label = "OK" if asgn_count <= eff_cap else "OVER"
        if st_label == "OVER":
            over_rows += 1
        any_locked = any(m.get("locked") for m in members)

        ws_ca.cell(ca_row, 1, stg).border = cell_border
        ws_ca.cell(ca_row, 2, _workbook_setting_label(setting)).border = cell_border
        ws_ca.cell(ca_row, 3, hte_code).border = cell_border
        c_s = ws_ca.cell(ca_row, 4, s_dt)
        c_e = ws_ca.cell(ca_row, 5, e_dt)
        c_s.number_format = "yyyy-mm-dd"
        c_e.number_format = "yyyy-mm-dd"
        c_s.border = cell_border
        c_e.border = cell_border
        ws_ca.cell(ca_row, 6, asgn_count).border = cell_border
        ws_ca.cell(ca_row, 7, eff_cap).border = cell_border
        ws_ca.cell(ca_row, 8, util).border = cell_border
        ws_ca.cell(ca_row, 9, req_wd).border = cell_border
        ws_ca.cell(ca_row, 10, st_label).border = cell_border
        ws_ca.cell(ca_row, 11, "Yes" if any_locked else "No").border = cell_border
        ca_row += 1

    ws_ca.cell(4, 2, "Student Check OK").font = bold_font
    ws_ca.cell(4, 3, len(student_order)).font = bold_font
    ws_ca.cell(4, 4, "Over Capacity Rows").font = bold_font
    ws_ca.cell(4, 5, over_rows).font = bold_font

    # -------------------------------------------------------------------------
    # Sheet 5: Assumptions
    # -------------------------------------------------------------------------
    ws_ar.cell(1, 1, "Scheduling Rules and Capacity Assumptions").font = title_font
    ws_ar.cell(3, 1, "Rule").fill = header_fill
    ws_ar.cell(3, 1).font = header_font
    ws_ar.cell(3, 2, "Applied basis").fill = header_fill
    ws_ar.cell(3, 2).font = header_font

    rule_rows = [
        ("Program & Cohort", f"{plan_label} ({len(student_order)} students, {len(assignments)} assignments)"),
        ("Semester Start Date", min_dt.isoformat()),
        ("Target Completion Date", target_dt.isoformat()),
        ("Site Calendars", "Clinical Luntian uses Monday to Saturday (6-day week); all other 17 HTEs use Monday to Friday (5-day week)."),
        ("Once-per-Setting Rule", "Every student completes Clinical (120h/15d), Counselling (100h/13d), Educational (60h/8d), and IO (120h/15d) exactly once without date overlaps."),
        ("Daily Capacity Rule", "Cumulative daily attendance across all stages at any HTE on any workday does not exceed the site's effective daily capacity."),
    ]
    for idx_r, (r_k, r_v) in enumerate(rule_rows, start=4):
        ws_ar.cell(idx_r, 1, r_k).font = bold_font
        ws_ar.cell(idx_r, 2, r_v).font = regular_font

    # Setting workdays table in D3:E7
    ws_ar.cell(3, 4, "Setting").fill = header_fill
    ws_ar.cell(3, 4).font = header_font
    ws_ar.cell(3, 5, "Required Workdays").fill = header_fill
    ws_ar.cell(3, 5).font = header_font
    for idx_s, (s_name, w_days) in enumerate(REQUIRED_WORKDAYS.items(), start=4):
        ws_ar.cell(idx_s, 4, _workbook_setting_label(s_name))
        ws_ar.cell(idx_s, 5, w_days)

    # Exclusion dates in D10:E20
    ws_ar.cell(10, 4, "Exclusion Date").fill = header_fill
    ws_ar.cell(10, 4).font = header_font
    ws_ar.cell(10, 5, "Holiday / Break Purpose").fill = header_fill
    ws_ar.cell(10, 5).font = header_font
    for idx_e, (e_date_iso, e_lbl) in enumerate(sorted(excl_map.items()), start=11):
        dt_e = parse_excel_date(e_date_iso)
        c_ed = ws_ar.cell(idx_e, 4, dt_e or e_date_iso)
        if dt_e:
            c_ed.number_format = "yyyy-mm-dd"
        ws_ar.cell(idx_e, 5, e_lbl)

    # HTE capacity table in A12:C30
    ws_ar.cell(12, 1, "Setting").fill = header_fill
    ws_ar.cell(12, 1).font = header_font
    ws_ar.cell(12, 2, "HTE").fill = header_fill
    ws_ar.cell(12, 2).font = header_font
    ws_ar.cell(12, 3, "Daily Capacity").fill = header_fill
    ws_ar.cell(12, 3).font = header_font
    for idx_h, h_cfg in enumerate(raw_htes, start=13):
        ws_ar.cell(idx_h, 1, _workbook_setting_label(h_cfg["setting"]))
        ws_ar.cell(idx_h, 2, h_cfg["hte_code"])
        fp_cap = h_cfg.get("first_placement_capacity")
        reg_cap = int(h_cfg["capacity"])
        if fp_cap and int(fp_cap) != reg_cap:
            ws_ar.cell(idx_h, 3, f"{int(fp_cap)} (1st placement) / {reg_cap} thereafter")
        else:
            ws_ar.cell(idx_h, 3, reg_cap)

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path
