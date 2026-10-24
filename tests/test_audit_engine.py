import datetime
from backend.audit_engine import (
    DEFAULT_EXCLUSION_DATES,
    audit_plan_daily_timeline,
    calculate_span_workdays,
    compute_end_date_for_workdays,
    compute_inclusive_end_date,
    count_workdays,
    get_effective_capacity,
    is_valid_workday_for_hte,
    is_workday,
    next_valid_workday,
)


def test_site_calendar_luntian_6day_vs_standard_5day() -> None:
    """
    Verify Clinical Luntian counts Saturdays as valid workdays (6-day Mon-Sat)
    while all other HTEs count Monday-Friday only (5-day).
    """
    sat = datetime.date(2026, 10, 17)  # Saturday
    sun = datetime.date(2026, 10, 18)  # Sunday
    all_souls = datetime.date(2026, 11, 2)  # Monday holiday exclusion

    assert "2026-11-02" in DEFAULT_EXCLUSION_DATES
    assert is_workday("Clinical Luntian", sat) is True
    assert is_workday("Clinical Atiman", sat) is False
    assert is_workday("IO City", sat) is False
    assert is_workday("Clinical Luntian", sun) is False
    assert is_workday("Clinical Luntian", all_souls) is False
    assert is_workday("Clinical Atiman", all_souls) is False


def test_luntian_and_5day_inclusive_end_date_arithmetic() -> None:
    """
    Verify exact inclusive end dates for 15-day Clinical (Luntian 6-day vs Atiman 5-day),
    13-day Counseling, and 8-day Educational spans across holiday exclusions.
    """
    # Clinical Luntian: 15 workdays starting 2026-10-12 (Mon) -> 2026-10-28 (Wed)
    start_1 = datetime.date(2026, 10, 12)
    end_luntian_1 = compute_inclusive_end_date("Clinical Luntian", start_1, 15)
    assert end_luntian_1 == datetime.date(2026, 10, 28)
    assert count_workdays("Clinical Luntian", start_1, end_luntian_1) == 15

    # Clinical Luntian Stage 2: 15 workdays starting 2026-10-24 (Sat) -> 2026-11-11 (Wed)
    # (Skips Nov 1 Sunday and Nov 2 All Souls' Day Monday)
    start_2 = datetime.date(2026, 10, 24)
    end_luntian_2 = compute_inclusive_end_date("Clinical Luntian", start_2, 15)
    assert end_luntian_2 == datetime.date(2026, 11, 11)
    assert count_workdays("Clinical Luntian", start_2, end_luntian_2) == 15

    # Clinical Atiman (5-day): 15 workdays starting 2026-10-12 (Mon) -> 2026-10-30 (Fri)
    end_atiman_1 = compute_inclusive_end_date("Clinical Atiman", start_1, 15)
    assert end_atiman_1 == datetime.date(2026, 10, 30)
    assert count_workdays("Clinical Atiman", start_1, end_atiman_1) == 15

    # Educational (5-day): 8 workdays starting 2026-10-12 (Mon) -> 2026-10-21 (Wed)
    end_edu_1 = compute_inclusive_end_date("Educational Setting", start_1, 8)
    assert end_edu_1 == datetime.date(2026, 10, 21)
    assert next_valid_workday("Clinical Luntian", end_edu_1) == datetime.date(2026, 10, 22)


def test_effective_capacity_first_placement_vs_regular() -> None:
    """
    Verify IO City uses 40 for the initial placement window (<= 2026-10-23) and 15 thereafter,
    and Clinical Hiraya uses 10 for the initial placement window and 12 thereafter.
    """
    assert get_effective_capacity("IO City", datetime.date(2026, 10, 12)) == 40
    assert get_effective_capacity("IO City", datetime.date(2026, 11, 11)) == 15
    assert get_effective_capacity("Clinical Hiraya", datetime.date(2026, 10, 12)) == 10
    assert get_effective_capacity("Clinical Hiraya", datetime.date(2026, 11, 11)) == 12
    assert get_effective_capacity("Clinical Luntian", datetime.date(2026, 11, 11)) == 25
    assert get_effective_capacity("IO - PENRO", datetime.date(2026, 11, 9)) == 5


def test_daily_cumulative_audit_turnover_and_safe_overlap_and_acknowledgement() -> None:
    """
    Verify daily cumulative audit:
    1. Detects same-day outgoing/incoming turnover at Clinical Luntian on 2026-11-11 (23 outgoing + 13 incoming = 36 > 25).
    2. Detects safe multi-cohort overlap at IO - PENRO (2 + 3 = 5 <= 5).
    3. Marks turnover conflict as acknowledged when coordinator provides an acknowledgement record.
    """
    assignments = []

    # 23 interns at Clinical Luntian Stage 2: 2026-10-23 .. 2026-11-11 (ends on 2026-11-11)
    for i in range(1, 24):
        assignments.append(
            {
                "student_no": i,
                "student_name": f"SYNTHETIC, OUTGOING {i:02d}",
                "normalized_name": f"SYNTHETIC, OUTGOING {i:02d}",
                "rotation_stage": 2,
                "setting": "Clinical",
                "hte_code": "Clinical Luntian",
                "start_date": "2026-10-23",
                "end_date": "2026-11-11",
            }
        )

    # 13 interns at Clinical Luntian Stage 3: 2026-11-11 .. 2026-11-27 (starts on 2026-11-11)
    for i in range(24, 37):
        assignments.append(
            {
                "student_no": i,
                "student_name": f"SYNTHETIC, INCOMING {i:02d}",
                "normalized_name": f"SYNTHETIC, INCOMING {i:02d}",
                "rotation_stage": 3,
                "setting": "Clinical",
                "hte_code": "Clinical Luntian",
                "start_date": "2026-11-11",
                "end_date": "2026-11-27",
            }
        )

    # Safe multi-cohort overlap at IO - PENRO (Cap 5):
    # Stage 2: 2 interns (2026-10-22 .. 2026-11-12)
    for i in range(37, 39):
        assignments.append(
            {
                "student_no": i,
                "student_name": f"SYNTHETIC, PENRO A {i:02d}",
                "normalized_name": f"SYNTHETIC, PENRO A {i:02d}",
                "rotation_stage": 2,
                "setting": "IO",
                "hte_code": "IO - PENRO",
                "start_date": "2026-10-22",
                "end_date": "2026-11-12",
            }
        )
    # Stage 3: 3 interns (2026-11-09 .. 2026-11-27) -> overlaps 2026-11-09..2026-11-12 with combined 5 <= 5
    for i in range(39, 42):
        assignments.append(
            {
                "student_no": i,
                "student_name": f"SYNTHETIC, PENRO B {i:02d}",
                "normalized_name": f"SYNTHETIC, PENRO B {i:02d}",
                "rotation_stage": 3,
                "setting": "IO",
                "hte_code": "IO - PENRO",
                "start_date": "2026-11-09",
                "end_date": "2026-11-27",
            }
        )

    # 1. Run audit without acknowledgement
    report = audit_plan_daily_timeline(assignments)
    assert report["summary"]["daily_conflict_count"] == 1
    assert report["summary"]["unacknowledged_conflict_count"] == 1
    assert report["summary"]["turnover_conflict_count"] == 1
    assert report["summary"]["multi_day_conflict_count"] == 0

    witness = report["daily_conflicts"][0]
    assert witness["hte_code"] == "Clinical Luntian"
    assert witness["date"] == "2026-11-11"
    assert witness["active_count"] == 36
    assert witness["capacity"] == 25
    assert witness["overage"] == 11
    assert witness["is_turnover_day"] is True
    assert witness["outgoing_count"] == 23
    assert witness["incoming_count"] == 13
    assert witness["acknowledged"] is False

    # Verify safe overlap at IO - PENRO is captured
    safe_overlaps = [ov for ov in report["safe_multi_cohort_overlaps"] if ov["hte_code"] == "IO - PENRO"]
    assert len(safe_overlaps) == 1
    assert safe_overlaps[0]["combined_active_count"] == 5
    assert safe_overlaps[0]["capacity"] == 5
    assert safe_overlaps[0]["overlap_start"] == "2026-11-09"
    assert safe_overlaps[0]["overlap_end"] == "2026-11-12"
    assert safe_overlaps[0]["overlap_workdays"] == 4

    # 2. Run audit WITH coordinator acknowledgement for Clinical Luntian on 2026-11-11
    ack_report = audit_plan_daily_timeline(
        assignments,
        acknowledged_exceptions=[
            {
                "hte_code": "Clinical Luntian",
                "date": "2026-11-11",
                "reason": "Outgoing cohort exits AM; incoming cohort orientation PM",
                "acknowledged_by": "SYNTHETIC COORDINATOR",
                "acknowledged_at": "2026-10-20T04:00:00Z",
            }
        ],
    )
    assert ack_report["summary"]["daily_conflict_count"] == 1
    assert ack_report["summary"]["acknowledged_conflict_count"] == 1
    assert ack_report["summary"]["unacknowledged_conflict_count"] == 0
    assert ack_report["summary"]["status"] == "pass"
    assert ack_report["daily_conflicts"][0]["acknowledged"] is True

    # 3. Run audit WITH wildcard date="*" acknowledgement for Clinical Luntian
    wildcard_ack_report = audit_plan_daily_timeline(
        assignments,
        acknowledged_exceptions=[
            {
                "hte_code": "Clinical Luntian",
                "date": "*",
                "reason": "Site-wide shift turnover exception",
                "acknowledged_by": "SYNTHETIC COORDINATOR",
            }
        ],
    )
    assert wildcard_ack_report["summary"]["acknowledged_conflict_count"] == 1
    assert wildcard_ack_report["summary"]["unacknowledged_conflict_count"] == 0
    assert wildcard_ack_report["summary"]["status"] == "pass"


def test_exported_compatibility_aliases() -> None:
    """Verify exported function aliases behave identically to primary functions."""
    start = datetime.date(2026, 10, 12)
    end = compute_end_date_for_workdays("Clinical Luntian", start, 15)
    assert end == datetime.date(2026, 10, 28)
    assert calculate_span_workdays("Clinical Luntian", start, end) == 15
    assert is_valid_workday_for_hte("Clinical Luntian", datetime.date(2026, 10, 17)) is True

