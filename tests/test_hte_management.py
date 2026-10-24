import json
from pathlib import Path
import tempfile
import pytest
from fastapi.testclient import TestClient

from backend.database import db_session, get_connection, init_db
from backend.main import app
from backend.scheduler import generate_cohort_schedule


client = TestClient(app)


def test_hte_schema_migration_and_defaults(tmp_path: Path):
    db_file = tmp_path / "test_migration.db"
    init_db(db_file)

    with db_session(db_file) as conn:
        cols = {r[1] for r in conn.execute("PRAGMA table_info(recipients)").fetchall()}
        assert "capacity" in cols
        assert "workweek_days" in cols
        assert "is_active" in cols

        # Insert a dummy row with standard Luntian code
        conn.execute(
            """
            INSERT INTO recipients (
                id, setting, hte_code, folder_name, institution_name,
                recipient_name, recipient_title, department_or_office,
                address_lines_json, thru_entries_json, salutation, greeting_line,
                roster_columns, required_hours, duties_variant, template_id,
                capacity, workweek_days, is_active, updated_at
            ) VALUES ('rec_luntian', 'Clinical', 'Clinical Luntian', 'Luntian', 'Luntian Clinic',
                      'Dr. Lead', 'Director', 'Ops', '[]', '[]', 'Dear Dr:', '',
                      2, 120, '', NULL, 5, 5, 1, '2026-10-21T00:00:00Z')
            """
        )

    # Re-init should backfill Clinical Luntian to 25 cap and 6-day workweek
    init_db(db_file)
    with db_session(db_file) as conn:
        row = conn.execute("SELECT * FROM recipients WHERE hte_code = 'Clinical Luntian'").fetchone()
        assert row["capacity"] == 25
        assert row["workweek_days"] == 6


def test_create_and_delete_custom_hte():
    test_hte = "Clinical St. Jude Hospital"

    # 1. Create HTE via API
    res = client.post(
        "/api/recipients",
        json={
            "setting": "Clinical",
            "hte_code": test_hte,
            "institution_name": "St. Jude Hospital & Clinic",
            "recipient_name": "DR. MARIA SANTOS, MD",
            "recipient_title": "Medical Director",
            "department_or_office": "Psychiatric Department",
            "address_lines": ["J.P. Laurel Avenue", "Davao City"],
            "thru_entries": [],
            "salutation": "Dear Dr. Santos:",
            "greeting_line": "Warm greetings!",
            "roster_columns": 2,
            "capacity": 8,
            "workweek_days": 5,
            "is_active": True,
        },
    )
    assert res.status_code == 200
    created = res.json()
    assert created["hte_code"] == test_hte
    assert created["capacity"] == 8
    assert created["workweek_days"] == 5

    # 2. Check defaults endpoint includes new HTE
    def_res = client.get("/api/scheduler/defaults")
    assert def_res.status_code == 200
    all_codes = [c["hte_code"] for c in def_res.json()["hte_configs"]]
    assert test_hte in all_codes

    # 3. Schedule generation with custom HTE succeeds
    sched = generate_cohort_schedule(
        student_names=["TEST, STUDENT ALPHA", "TEST, STUDENT BETA"],
        semester_start_date="2026-10-12",
        target_completion_date="2027-01-13",
        hte_configs=def_res.json()["hte_configs"],
    )
    assert sched["student_count"] == 2
    assert sched["assignment_count"] == 8

    # 4. Save modified configs via bulk scheduler endpoint
    save_res = client.post(
        "/api/scheduler/hte-configs",
        json={
            "hte_configs": [
                {
                    "setting": "Clinical",
                    "hte_code": test_hte,
                    "capacity": 14,
                    "workweek_days": 6,
                    "is_active": True,
                }
            ]
        },
    )
    assert save_res.status_code == 200
    assert test_hte in save_res.json()["saved_htes"]

    # Verify updated in recipients table
    rec_res = client.get("/api/recipients")
    matched = next((r for r in rec_res.json()["recipients"] if r["hte_code"] == test_hte), None)
    assert matched is not None
    assert matched["capacity"] == 14
    assert matched["workweek_days"] == 6

    # 5. Delete the custom HTE
    del_res = client.delete(f"/api/recipients/{test_hte}")
    assert del_res.status_code == 200
    assert del_res.json()["action"] == "deleted"

    # Verify removed
    rec_res2 = client.get("/api/recipients")
    assert not any(r["hte_code"] == test_hte for r in rec_res2.json()["recipients"])


def test_custom_hte_template_fallback_and_deactivation():
    from backend.generation_service import compute_plan_letter_units

    test_hte = "Clinical Horizon Clinic"
    plan_id = "test_custom_plan_001"

    # 1. Create custom HTE without specifying template_id
    client.post(
        "/api/recipients",
        json={
            "setting": "Clinical",
            "hte_code": test_hte,
            "institution_name": "Horizon Health Clinic",
            "recipient_name": "DR. ELENA ROXAS, RPsy",
            "recipient_title": "Clinical Supervisor",
            "department_or_office": "Psychological Services",
            "address_lines": ["Tagum City"],
            "thru_entries": [],
            "salutation": "Dear Dr. Roxas:",
            "greeting_line": "Greetings!",
            "roster_columns": 2,
            "capacity": 6,
            "workweek_days": 5,
            "is_active": True,
        },
    )

    # 2. Insert dummy plan & assignment for this custom HTE
    with db_session() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO plans (
                id, plan_label, source_filename, stored_workbook_path, file_hash,
                coverage_start, coverage_end, student_count, assignment_count,
                group_count, blocking_count, warning_count, info_count, status,
                findings_json, narrative_rules_json, diff_json, sheet_summary_json, created_at
            ) VALUES (?, 'Test Custom Plan', 'plan.xlsx', 'plan.xlsx', 'hash',
                      '2026-10-12', '2026-10-24', 1, 1, 1, 0, 0, 0, 'active',
                      '[]', '[]', '{}', '{}', '2026-10-21T00:00:00Z')
            """,
            (plan_id,),
        )
        conn.execute(
            """
            INSERT INTO plan_assignments (
                plan_id, student_no, student_name, normalized_name, rotation_stage,
                setting, hte_code, start_date, end_date, plotting_order
            ) VALUES (?, 1, 'INTERN, CUSTOM ALPHA', 'INTERN CUSTOM ALPHA', 1,
                      'Clinical', ?, '2026-10-12', '2026-10-24', 1)
            """,
            (plan_id, test_hte),
        )
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_custom_001', ?, 'Clinical', ?, '2026-10-12', '2026-10-24',
                      '[1]', 1, 6,
                      '[{"student_no": 1, "student_name": "INTERN, CUSTOM ALPHA", "normalized_name": "INTERN CUSTOM ALPHA", "rotation_stage": 1, "order_index": 1}]')
            """,
            (plan_id, test_hte),
        )

    # 3. Compute letter units and verify template fallback was selected
    units_info = compute_plan_letter_units(plan_id)
    matched_unit = next((u for u in units_info["letter_units"] if u["hte_code"] == test_hte), None)
    assert matched_unit is not None
    # Template fallback should be active and letter unit ready
    assert matched_unit["template_id"] is not None
    assert matched_unit["ready"] is True
    assert len(matched_unit["blocking_reasons"]) == 0

    # 4. Attempt to delete HTE while referenced by plan assignments -> should be deactivated (soft delete)
    del_res = client.delete(f"/api/recipients/{test_hte}")
    assert del_res.status_code == 200
    assert del_res.json()["action"] == "deactivated"

    with db_session() as conn:
        row = conn.execute("SELECT is_active FROM recipients WHERE hte_code = ?", (test_hte,)).fetchone()
        assert row["is_active"] == 0

    # 5. Clean up plan and test permanent deletion
    with db_session() as conn:
        conn.execute("DELETE FROM deployment_groups WHERE plan_id = ?", (plan_id,))
        conn.execute("DELETE FROM plan_assignments WHERE plan_id = ?", (plan_id,))
        conn.execute("DELETE FROM plans WHERE id = ?", (plan_id,))

    del_res2 = client.delete(f"/api/recipients/{test_hte}")
    assert del_res2.status_code == 200
    assert del_res2.json()["action"] == "deleted"
