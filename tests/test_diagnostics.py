import re
from pathlib import Path
import openpyxl

from backend.diagnostics import cell_ref, diagnose_workbook_cells, range_ref
from backend.scheduler import export_schedule_workbook, generate_cohort_schedule


def test_cell_and_range_ref_formatting() -> None:
    assert cell_ref("Proposed Plotting", 60, 5) == "'Proposed Plotting'!E60"
    assert cell_ref("Capacity Audit", 23, 6) == "'Capacity Audit'!F23"
    assert range_ref("Student Rotation", 5, 1, 102, 20) == "'Student Rotation'!A5:T102"


def test_diagnose_clean_5sheet_workbook_passes_all_identities(tmp_path: Path) -> None:
    """
    Generate a balanced 5-sheet workbook for a synthetic cohort and verify
    diagnose_workbook_cells reports 0 blocking errors and passes ID-01..ID-07.
    """
    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 17)]
    schedule = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic Diagnostic Cohort",
    )
    wb_path = tmp_path / "clean_schedule.xlsx"
    export_schedule_workbook(schedule, wb_path)

    report = diagnose_workbook_cells(wb_path)
    assert report["summary"]["blocking_count"] == 0
    for chk in report["reconciliation_checks"]:
        assert chk["status"] == "passed", f"Reconciliation check {chk['check_id']} failed: {chk}"


def test_diagnose_workbook_pinpoints_exact_cell_coordinates_on_mismatch(tmp_path: Path) -> None:
    """
    Inject a corrupted Proposed Plotting cohort count and a mismatched Capacity Audit
    assigned count, and verify diagnose_workbook_cells pinpoints exact Sheet!ColRow coordinates.
    """
    students = [f"SYNTHETIC, STUDENT {i:02d}" for i in range(1, 13)]
    schedule = generate_cohort_schedule(
        students=students,
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        plan_label="Synthetic Corrupted Workbook",
    )
    wb_path = tmp_path / "corrupted_schedule.xlsx"
    export_schedule_workbook(schedule, wb_path)

    # Corrupt the first populated Proposed Plotting cohort cell and Capacity Audit Row 8 Col F
    wb = openpyxl.load_workbook(wb_path)
    ws_pp = wb["Proposed Plotting"]
    corrupted_pp_coord = None
    for r in range(6, ws_pp.max_row + 1):
        for c in range(3, ws_pp.max_column + 1):
            val = ws_pp.cell(r, c).value
            if isinstance(val, str) and "interns in this date span" in val:
                ws_pp.cell(r, c, re.sub(r"^\d+\s+interns in this date span", "99 interns in this date span", val))
                corrupted_pp_coord = cell_ref("Proposed Plotting", r, c)
                break
        if corrupted_pp_coord:
            break

    ws_ca = wb["Capacity Audit"]
    ws_ca.cell(8, 6, 99)
    wb.save(wb_path)
    wb.close()

    report = diagnose_workbook_cells(wb_path)
    coords = {d["cell_coordinate"] for d in report["cell_diagnostics"]}
    codes = {d["code"] for d in report["cell_diagnostics"]}

    assert corrupted_pp_coord is not None
    assert corrupted_pp_coord in coords
    assert "'Capacity Audit'!F8" in coords
    assert "DIAG_PP_SPAN_TOTAL_MISMATCH" in codes
    assert "DIAG_CA_STAGE_COUNT_MISMATCH" in codes

