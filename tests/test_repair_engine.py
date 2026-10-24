import copy
import re
from pathlib import Path
import openpyxl
import pytest

from backend.diagnostics import cell_ref, diagnose_workbook_cells
from backend.repair_engine import repair_deployment_workbook
from backend.scheduler import export_schedule_workbook, generate_cohort_schedule
from backend.validator import validate_deployment_workbook


def test_repair_corrupted_proposed_plotting_and_capacity_audit(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """
    Generate a clean 5-sheet workbook, deliberately inject:
    1. PP_ROW_OUTSIDE_COHORT_DATES: cohort moved to wrong date row
    2. SR_GROUP_MISSING_IN_PP: cohort block wiped out
    3. PP_SPAN_TOTAL_MISMATCH: declared count corrupted
    4. CA_ASSIGNED_MISMATCH: capacity audit assigned count set to wrong value
    5. SR_GROUP_MISSING_IN_CA: delete a row from Capacity Audit

    Verify repair_deployment_workbook fixes all errors and leaves 0 blocking errors.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))

    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 17)]
    sched = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic Cohort for Repair Test",
    )
    orig_wb_path = tmp_path / "corrupted_cohort.xlsx"
    export_schedule_workbook(sched, orig_wb_path)

    # Corrupt the workbook
    wb = openpyxl.load_workbook(orig_wb_path)
    ws_pp = wb["Proposed Plotting"]

    # 1. Find the first populated cell in Proposed Plotting and move it to Row 30 (outside dates)
    target_r, target_c, cell_content = None, None, None
    for r in range(6, ws_pp.max_row + 1):
        for c in range(3, ws_pp.max_column + 1):
            val = ws_pp.cell(r, c).value
            if val and "interns in this date span" in str(val):
                target_r, target_c, cell_content = r, c, str(val)
                break
        if target_r:
            break

    assert target_r is not None
    # Wipe original cell (causing SR_GROUP_MISSING_IN_PP or missing block at start)
    ws_pp.cell(target_r, target_c, None)
    # Put it on a distant row (causing PP_ROW_OUTSIDE_COHORT_DATES)
    wrong_row = min(target_r + 25, ws_pp.max_row)
    ws_pp.cell(wrong_row, target_c, cell_content)

    # 2. Corrupt a second populated cell with a span count mismatch
    for r in range(target_r + 1, ws_pp.max_row + 1):
        for c in range(3, ws_pp.max_column + 1):
            val = ws_pp.cell(r, c).value
            if val and "interns in this date span" in str(val):
                ws_pp.cell(r, c, re.sub(r"^\d+\s+interns", "99 interns", str(val)))
                break

    # 3. Corrupt Capacity Audit row 8
    ws_ca = wb["Capacity Audit"]
    ws_ca.cell(8, 6, 999)  # CA_ASSIGNED_MISMATCH

    # 4. Wipe row 9 in Capacity Audit (SR_GROUP_MISSING_IN_CA)
    for c_i in range(1, ws_ca.max_column + 1):
        ws_ca.cell(9, c_i, None)

    wb.save(orig_wb_path)
    wb.close()

    # Verify that before repair, there are multiple blocking errors
    pre_diag = diagnose_workbook_cells(orig_wb_path)
    assert pre_diag["summary"]["blocking_count"] > 0
    codes_before = {d["code"] for d in pre_diag["cell_diagnostics"]}
    assert any("PP" in c or "CA" in c for c in codes_before)

    # Run automated repair engine
    repaired_wb_path = tmp_path / "repaired_cohort.xlsx"
    repair_res = repair_deployment_workbook(
        workbook_path=orig_wb_path,
        output_path=repaired_wb_path,
        custom_plan_label="Repaired Cohort Plan",
    )

    assert repair_res["success"] is True
    assert repair_res["initial_blocking_count"] > 0
    assert repair_res["remaining_blocking_count"] == 0
    assert repair_res["repairs_applied_count"] > 0

    # Verify that the repaired workbook passes full validation cleanly
    post_val = validate_deployment_workbook(repaired_wb_path)
    assert post_val["blocking_count"] == 0
    assert post_val["student_count"] == 16
    assert post_val["assignment_count"] == 64

    post_diag = diagnose_workbook_cells(repaired_wb_path)
    assert post_diag["summary"]["blocking_count"] == 0
    for chk in post_diag["reconciliation_checks"]:
        assert chk["status"] == "passed"


def test_repair_student_rotation_inverted_dates_and_messy_settings(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """
    Verify that repair_deployment_workbook normalizes misspelled settings and
    swaps inverted dates in Student Rotation.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))

    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 9)]
    sched = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic Inverted Cohort",
    )
    orig_wb_path = tmp_path / "inverted_cohort.xlsx"
    export_schedule_workbook(sched, orig_wb_path)

    # Corrupt Student Rotation row 6:
    wb = openpyxl.load_workbook(orig_wb_path)
    ws_sr = wb["Student Rotation"]
    # Change setting to lowercase and trailing space
    ws_sr.cell(6, 2, "clinical ")
    # Invert dates: put end date in start, start date in end
    orig_s = ws_sr.cell(6, 4).value
    orig_e = ws_sr.cell(6, 5).value
    ws_sr.cell(6, 4, orig_e)
    ws_sr.cell(6, 5, orig_s)
    wb.save(orig_wb_path)
    wb.close()

    repaired_path = tmp_path / "repaired_inverted.xlsx"
    res = repair_deployment_workbook(orig_wb_path, repaired_path)

    assert res["success"] is True
    assert res["remaining_blocking_count"] == 0
    assert res["repairs_applied_count"] > 0

    val = validate_deployment_workbook(repaired_path)
    assert val["blocking_count"] == 0


def test_repair_plan_via_api(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """
    Test uploading a corrupted workbook, verifying that the plan enters 'blocked' status,
    calling POST /api/plans/{plan_id}/repair, and verifying that the plan transitions to
    'pending_review' with 0 blocking errors and is immediately activatable.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))
    from fastapi.testclient import TestClient
    from backend.main import app
    client = TestClient(app)

    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 13)]
    sched = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic Corrupted for API Test",
    )
    orig_wb = tmp_path / "corrupted_api.xlsx"
    export_schedule_workbook(sched, orig_wb)

    # Corrupt Proposed Plotting
    wb = openpyxl.load_workbook(orig_wb)
    ws_pp = wb["Proposed Plotting"]
    for r in range(6, ws_pp.max_row + 1):
        for c in range(3, ws_pp.max_column + 1):
            val = ws_pp.cell(r, c).value
            if val and "interns in this date span" in str(val):
                ws_pp.cell(r, c, re.sub(r"^\d+\s+interns", "77 interns", str(val)))
                break
        if ws_pp.cell(6, 3).value:
            break
    wb.save(orig_wb)
    wb.close()

    # Upload corrupted workbook
    with open(orig_wb, "rb") as f:
        res = client.post(
            "/api/plans/upload",
            files={"file": ("corrupted_api.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
            data={"plan_label": "Corrupted Plan API Test"},
        )
    assert res.status_code == 200
    plan_data = res.json()
    plan_id = plan_data["id"]
    assert plan_data["status"] == "blocked"
    assert plan_data["blocking_count"] > 0

    # Activation should fail while blocked
    act_res = client.post(f"/api/plans/{plan_id}/activate", json={"acknowledged": True})
    assert act_res.status_code == 400
    assert "blocking validation error" in act_res.json()["detail"]

    # Call repair endpoint
    rep_res = client.post(f"/api/plans/{plan_id}/repair")
    assert rep_res.status_code == 200
    rep_data = rep_res.json()
    assert rep_data["success"] is True
    assert rep_data["repair_report"]["remaining_blocking_count"] == 0
    assert rep_data["plan"]["blocking_count"] == 0
    assert rep_data["plan"]["status"] == "pending_review"

    # Activation should now succeed
    act_ok = client.post(f"/api/plans/{plan_id}/activate", json={"acknowledged": True, "acknowledged_by": "Coordinator"})
    assert act_ok.status_code == 200
    assert act_ok.json()["status"] == "active"


def test_repair_proposed_plotting_overlap_cell_mismatch_and_unparseable_blocks(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """
    Verify that repair_deployment_workbook resolves PP_OVERLAP_CELL_MISMATCH
    (conflicting repeated multi-week span cell) and unparseable cohort cells.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))

    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 17)]
    sched = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Test Overlap Repair Suite",
    )
    wb_path = tmp_path / "test_overlap_mismatch.xlsx"
    export_schedule_workbook(sched, wb_path)

    wb = openpyxl.load_workbook(wb_path)
    ws_pp = wb["Proposed Plotting"]

    target_r, target_c = None, None
    for r in range(6, ws_pp.max_row - 5):
        for c in range(3, ws_pp.max_column + 1):
            val = ws_pp.cell(r, c).value
            if val and "interns in this date span" in str(val) and "SYNTHETIC, STUDENT 02" in str(val):
                target_r, target_c = r, c
                # Inject a repeat block 2 rows later with a conflicting student roster
                corrupt = str(val).replace("SYNTHETIC, STUDENT 02", "SYNTHETIC, STUDENT 03")
                ws_pp.cell(r + 2, c, corrupt)
                break
        if target_r:
            break

    assert target_r is not None
    # Also inject an unparseable text cell with missing dates
    ws_pp.cell(target_r + 3, target_c, "3 interns\nRandom text without date span\nSTUDENT X")

    wb.save(wb_path)
    wb.close()

    # Pre-validation should show PP_OVERLAP_CELL_MISMATCH
    val_before = validate_deployment_workbook(wb_path)
    assert any(f["code"] == "PP_OVERLAP_CELL_MISMATCH" for f in val_before["findings"])

    repaired_path = tmp_path / "repaired_overlap_mismatch.xlsx"
    res = repair_deployment_workbook(wb_path, repaired_path)
    assert res["success"] is True
    assert res["remaining_blocking_count"] == 0

    val_after = validate_deployment_workbook(repaired_path)
    assert val_after["blocking_count"] == 0
    diag_after = diagnose_workbook_cells(repaired_path)
    assert diag_after["summary"]["blocking_count"] == 0


def test_repair_student_rotation_overlap_and_duplicate_setting(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """
    Verify that repair_deployment_workbook resolves SR_ROTATION_OVERLAP and
    SR_DUPLICATE_SETTING when student schedules have chronologically conflicting rotations.
    """
    monkeypatch.setenv("IEM_DATA_DIR", str(tmp_path / "appdata"))

    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 17)]
    sched = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Test Rotation Overlap Suite",
    )
    wb_path = tmp_path / "test_overlap_schedule.xlsx"
    export_schedule_workbook(sched, wb_path)

    wb = openpyxl.load_workbook(wb_path)
    ws_sr = wb["Student Rotation"]
    # 1. Force Rotation 1 end date to overlap Rotation 2 start date for Student 1
    ws_sr.cell(6, 5, "2026-11-20")

    # 2. Force duplicate setting for Student 2: set rotation 2 to Clinical as well
    ws_sr.cell(7, 6, "Clinical")
    ws_sr.cell(7, 7, "Clinical Atiman")

    wb.save(wb_path)
    wb.close()

    val_before = validate_deployment_workbook(wb_path)
    codes_before = {f["code"] for f in val_before["findings"] if f["severity"] == "blocking"}
    assert "SR_ROTATION_OVERLAP" in codes_before or "PP_ROSTER_MISMATCH" in codes_before

    repaired_path = tmp_path / "repaired_overlap_schedule.xlsx"
    res = repair_deployment_workbook(wb_path, repaired_path)
    assert res["success"] is True
    assert res["remaining_blocking_count"] == 0

    val_after = validate_deployment_workbook(repaired_path)
    assert val_after["blocking_count"] == 0
    diag_after = diagnose_workbook_cells(repaired_path)
    assert diag_after["summary"]["blocking_count"] == 0

