from pathlib import Path
from fastapi.testclient import TestClient

from backend.main import app
from backend.scheduler import (
    adjust_schedule_group,
    export_schedule_workbook,
    generate_cohort_schedule,
    get_scheduler_defaults,
)
from backend.validator import validate_deployment_workbook


def test_generate_full_98_student_cohort_schedule_zero_conflicts(tmp_path: Path) -> None:
    """
    Verify that the Cohort Schedule Designer & Balancer schedules a 98-student cohort
    across all 4 rotation stages with:
    - 392 rotation assignments (4 distinct settings per student)
    - Strict non-overlapping chronology per student
    - Exact workday durations (15/13/8/15) respecting 5-day vs 6-day Luntian calendars and holidays
    - Zero daily HTE capacity or turnover conflicts
    - Exported 5-sheet .xlsx workbook passing validate_deployment_workbook with 0 blocking errors
    """
    students = [f"SYNTHETIC, COHORT {i:03d}" for i in range(1, 99)]
    schedule = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic 98-Intern Balanced Cohort",
    )

    assert schedule["student_count"] == 98
    assert schedule["assignment_count"] == 392
    assert schedule["audit"]["summary"]["daily_conflict_count"] == 0
    assert schedule["audit"]["summary"]["workday_mismatch_count"] == 0
    assert schedule["audit"]["summary"]["student_chronology_issue_count"] == 0

    for stu in schedule["student_summaries"]:
        rots = stu["rotations"]
        assert len(rots) == 4
        assert {r["setting"] for r in rots} == {"Clinical", "Counseling", "Educational", "IO"}
        for idx in range(3):
            assert rots[idx]["end_date"] < rots[idx + 1]["start_date"]

    wb_path = tmp_path / "balanced_98_cohort.xlsx"
    export_schedule_workbook(schedule, wb_path)
    assert wb_path.exists()

    validation = validate_deployment_workbook(wb_path)
    assert validation["blocking_count"] == 0, f"Blocking findings: {validation['findings']}"
    assert validation["student_count"] == 98
    assert validation["assignment_count"] == 392


def test_adjust_schedule_group_recomputes_downstream_stages() -> None:
    """
    Verify adjust_schedule_group shifts a deployment group's start date/HTE
    and cascades downstream stages without breaking student chronology.
    """
    students = [f"SYNTHETIC, ADJUST {i:02d}" for i in range(1, 9)]
    schedule = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
    )
    first_group = schedule["deployment_groups"][0]
    updated = adjust_schedule_group(
        schedule=schedule,
        setting=first_group["setting"],
        old_hte_code=first_group["hte_code"],
        old_start_date=first_group["start_date"],
        new_start_date="2026-10-15",
        rotation_stage=first_group["rotation_stages"][0],
    )
    assert updated["audit"]["summary"]["workday_mismatch_count"] == 0
    assert updated["audit"]["summary"]["student_chronology_issue_count"] == 0


def test_scheduler_and_diagnostics_api_endpoints(tmp_path: Path, monkeypatch) -> None:
    """
    Verify the FastAPI endpoints for scheduler defaults, schedule generation,
    5-sheet workbook export + plan import, daily timeline audit, and cell diagnostics.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))
    client = TestClient(app)

    # 1. GET /api/scheduler/defaults
    res_defs = client.get("/api/scheduler/defaults")
    assert res_defs.status_code == 200
    defs = res_defs.json()
    assert len(defs["hte_configs"]) >= 18

    # 2. POST /api/scheduler/generate
    students = [f"SYNTHETIC, API {i:02d}" for i in range(1, 13)]
    res_gen = client.post(
        "/api/scheduler/generate",
        json={
            "students": students,
            "semester_start_date": "2026-10-12",
            "target_completion_date": "2027-01-13",
            "plan_label": "API Test Cohort",
        },
    )
    assert res_gen.status_code == 200
    sched = res_gen.json()
    assert sched["student_count"] == 12
    assert sched["audit"]["summary"]["daily_conflict_count"] == 0

    # 3. POST /api/scheduler/export-workbook with import_as_plan=True
    res_exp = client.post(
        "/api/scheduler/export-workbook",
        json={
            "schedule": sched,
            "import_as_plan": True,
            "auto_activate": True,
        },
    )
    assert res_exp.status_code == 200
    exp_data = res_exp.json()
    assert exp_data["imported_plan"] is not None
    plan_id = exp_data["imported_plan"]["id"]
    assert exp_data["imported_plan"]["status"] == "active"

    # 4. GET /api/plans/{plan_id}/audit-timeline
    res_tl = client.get(f"/api/plans/{plan_id}/audit-timeline")
    assert res_tl.status_code == 200
    assert res_tl.json()["summary"]["daily_conflict_count"] == 0

    # 5. GET /api/plans/{plan_id}/diagnostics
    res_diag = client.get(f"/api/plans/{plan_id}/diagnostics")
    assert res_diag.status_code == 200
    diag_data = res_diag.json()
    assert diag_data["summary"]["blocking_count"] == 0
    assert len(diag_data["reconciliation_checks"]) == 7
