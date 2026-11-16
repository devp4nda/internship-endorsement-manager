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


def test_educational_assumpta_external_hte_letter_generation(tmp_path: Path):
    from backend.generation_service import (
        compute_plan_letter_units,
        generate_letter_batch,
        preview_single_letter_unit,
    )
    from backend.validator import normalize_hte_code
    from tests.test_app import build_synthetic_reference_docx

    # 1. Verify HTE normalization
    assert normalize_hte_code("Assumpta", setting_hint="Educational") == "Educational Assumpta"
    assert normalize_hte_code("Assumpta", setting_hint="Counseling") == "Counselling Assumpta"
    assert normalize_hte_code("Educational Assumpta") == "Educational Assumpta"
    assert normalize_hte_code("Counselling Assumpta") == "Counselling Assumpta"

    # 2. Verify Educational Assumpta auto-created when Counselling Assumpta exists
    with db_session() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO recipients (
                id, setting, hte_code, folder_name, institution_name,
                recipient_name, recipient_title, department_or_office,
                address_lines_json, thru_entries_json, salutation, greeting_line,
                roster_columns, required_hours, duties_variant, template_id,
                capacity, workweek_days, is_active, updated_at
            ) VALUES ('rec_counselling_assumpta', 'Counseling', 'Counselling Assumpta', 'ASSUMPTA', 'Assumpta School of Tagum',
                      'SR. MARIA ASSUMPTA, RVM', 'School Directress', 'Office of the Directress',
                      '["Mankilam, Tagum City"]', '[]', 'Dear Sister:', '',
                      2, 100, '', NULL, 4, 5, 1, '2026-10-25T00:00:00Z')
            """
        )
    init_db()

    with db_session() as conn:
        rec = conn.execute("SELECT * FROM recipients WHERE hte_code = 'Educational Assumpta'").fetchone()
        assert rec is not None
        assert rec["setting"] == "Educational"
        assert rec["capacity"] == 5
        assert rec["workweek_days"] == 5
        assert rec["required_hours"] == 60
        assert rec["folder_name"] == "ASSUMPTA"
        assert rec["recipient_name"] == "SR. MARIA ASSUMPTA, RVM"

    # 3. Create a synthetic reference template for Assumpta
    ref_docx = build_synthetic_reference_docx(
        tmp_path / "assumpta_ref.docx",
        recipient_lines=[
            ("SR. MARIA ASSUMPTA, RVM", True),
            ("School Directress", False),
            ("Assumpta School of Tagum", False),
            ("Mankilam, Tagum City", False),
        ],
        salutation="Dear Sister:",
        setting_label="Educational Setting",
        sample_names=["SAMPLE INTERN 1", "SAMPLE INTERN 2"],
        hours_text="60 hours",
        roster_columns=2,
    )

    with ref_docx.open("rb") as f:
        up_res = client.post(
            "/api/templates/upload-reference",
            files={"file": (ref_docx.name, f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={
                "setting": "Educational",
                "hte_code": "Educational Assumpta",
                "folder_name": "ASSUMPTA",
            },
        )
    assert up_res.status_code == 200
    tpl_id = up_res.json()["id"]

    # 4. Insert deployment plan with Educational Assumpta
    plan_id = "plan_edu_assumpta_test"
    with db_session() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO plans (
                id, plan_label, source_filename, stored_workbook_path, file_hash,
                coverage_start, coverage_end, student_count, assignment_count,
                group_count, blocking_count, warning_count, info_count, status,
                findings_json, narrative_rules_json, diff_json, sheet_summary_json, created_at
            ) VALUES (?, 'Test Educational Assumpta Plan', 'plan.xlsx', 'plan.xlsx', 'hash',
                      '2026-11-11', '2026-11-20', 5, 5, 1, 0, 0, 0, 'active',
                      '[]', '[]', '{}', '{}', '2026-10-25T00:00:00Z')
            """,
            (plan_id,),
        )
        roster_data = [
            {"student_no": 1, "student_name": "BONUS, JUAN", "normalized_name": "BONUS JUAN", "rotation_stage": 2, "order_index": 1},
            {"student_no": 2, "student_name": "AGNI, MARIA", "normalized_name": "AGNI MARIA", "rotation_stage": 2, "order_index": 2},
            {"student_no": 3, "student_name": "ASUMBRADO, PEDRO", "normalized_name": "ASUMBRADO PEDRO", "rotation_stage": 2, "order_index": 3},
            {"student_no": 4, "student_name": "DELA CRUZ, ANA", "normalized_name": "DELA CRUZ ANA", "rotation_stage": 2, "order_index": 4},
            {"student_no": 5, "student_name": "SANTOS, LUIS", "normalized_name": "SANTOS LUIS", "rotation_stage": 2, "order_index": 5},
        ]
        for s in roster_data:
            conn.execute(
                """
                INSERT INTO plan_assignments (
                    plan_id, student_no, student_name, normalized_name, rotation_stage,
                    setting, hte_code, start_date, end_date, plotting_order
                ) VALUES (?, ?, ?, ?, ?, 'Educational', 'Educational Assumpta', '2026-11-11', '2026-11-20', ?)
                """,
                (plan_id, s["student_no"], s["student_name"], s["normalized_name"], s["rotation_stage"], s["order_index"]),
            )
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_edu_assumpta_01', ?, 'Educational', 'Educational Assumpta', '2026-11-11', '2026-11-20',
                      '[2]', 5, 5, ?)
            """,
            (plan_id, json.dumps(roster_data)),
        )

    # 5. Compute letter units and verify external HTE behavior (NOT split by faculty supervisors)
    units_info = compute_plan_letter_units(plan_id)
    assert units_info["group_count"] == 1
    assert units_info["letter_unit_count"] == 1
    assert len(units_info["unmapped_educational_students"]) == 0

    unit = units_info["letter_units"][0]
    assert unit["setting"] == "Educational"
    assert unit["hte_code"] == "Educational Assumpta"
    assert unit["faculty_id"] is None
    assert unit["faculty_name"] is None
    assert unit["required_hours"] == 60
    assert unit["student_count"] == 5
    assert unit["folder_name"] == "ASSUMPTA"
    assert unit["ready"] is True
    assert len(unit["blocking_reasons"]) == 0

    # 6. Preview single letter unit
    prev = preview_single_letter_unit(plan_id, unit["unit_key"], render_pdf=False)
    assert Path(prev["docx_path"]).is_file()
    assert prev["profile"]["recipient_name"] == "SR. MARIA ASSUMPTA, RVM"
    assert prev["profile"]["salutation"] == "Dear Sister:"

    # 7. Generate batch
    batch_res = generate_letter_batch(plan_id, mark_as_issued=True, render_pdfs=False)
    assert batch_res["status"] == "issued"
    assert batch_res["letter_count"] == 1
    assert batch_res["student_deployment_count"] == 5

    letter = batch_res["letters"][0]
    assert letter["setting"] == "Educational"
    assert letter["hte_or_faculty"] == "Educational Assumpta"
    assert letter["required_hours"] == 60
    assert letter["relative_docx_path"] == "EDUCATIONAL SETTINGS/ASSUMPTA/ASSUMPTA - 2026-11-11 to 2026-11-20 - Endorsement.docx"
    assert Path(letter["docx_path"]).is_file()

    # Verify letter index csv content
    csv_path = Path(batch_res["index_csv_path"])
    assert csv_path.is_file()
    csv_text = csv_path.read_text(encoding="utf-8-sig")
    assert "Educational" in csv_text
    # Verify duties_variant was migrated to Educational
    with db_session() as conn:
        rec_row = conn.execute("SELECT * FROM recipients WHERE hte_code = 'Educational Assumpta'").fetchone()
        assert "60 hours" in rec_row["duties_variant"] or rec_row["duties_variant"] == ""


def test_simultaneous_educational_umtc_and_assumpta_generation(tmp_path: Path):
    """
    Verify simultaneous placements in both Educational UMTC (split across faculty)
    and Educational Assumpta (external agency HTE) in the same period generate
    their respective letter units side-by-side in a single batch export.
    """
    from backend.generation_service import (
        compute_plan_letter_units,
        generate_letter_batch,
    )
    from backend.seed_service import export_seed, import_seed_if_needed
    from tests.test_app import build_synthetic_reference_docx

    # 1. Setup Educational faculty supervisor profile and template
    fac_docx = build_synthetic_reference_docx(
        tmp_path / "fac_one_ref.docx",
        recipient_lines=[("DR. EDU SUPERVISOR, RPsy", True), ("Faculty Supervisor", False), ("UM Tagum College", False)],
        salutation="Dear Dr. Supervisor:",
        setting_label="Educational Setting",
        sample_names=["SAMPLE INTERN"],
        hours_text="60 hours",
    )
    with fac_docx.open("rb") as f:
        f_res = client.post(
            "/api/templates/upload-reference",
            files={"file": (fac_docx.name, f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={
                "setting": "Educational",
                "hte_code": "Educational UMTC",
                "faculty_full_name": "DR. EDU SUPERVISOR, RPsy",
                "folder_name": "DR EDU SUPERVISOR",
            },
        )
    assert f_res.status_code == 200
    fac_tpl_id = f_res.json()["id"]

    # 2. Setup Educational Assumpta external HTE template
    assumpta_docx = build_synthetic_reference_docx(
        tmp_path / "assumpta_ref2.docx",
        recipient_lines=[("SR. MARIA ASSUMPTA, RVM", True), ("School Directress", False), ("Assumpta School of Tagum", False)],
        salutation="Dear Sister:",
        setting_label="Educational Setting",
        sample_names=["SAMPLE ASSUMPTA"],
        hours_text="60 hours",
    )
    with assumpta_docx.open("rb") as f:
        a_res = client.post(
            "/api/templates/upload-reference",
            files={"file": (assumpta_docx.name, f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={
                "setting": "Educational",
                "hte_code": "Educational Assumpta",
                "folder_name": "ASSUMPTA",
            },
        )
    assert a_res.status_code == 200

    # 3. Create plan with both Educational UMTC and Educational Assumpta in the same rotation stage
    plan_id = "plan_simultaneous_edu"
    student_umtc = "STUDENT ONE, ALICE"
    norm_umtc = "STUDENT ONE ALICE"
    student_assumpta = "STUDENT TWO, BOB"
    norm_assumpta = "STUDENT TWO BOB"

    with db_session() as conn:
        fac_row = conn.execute("SELECT id FROM faculty WHERE full_name_with_credentials LIKE '%EDU SUPERVISOR%'").fetchone()
        fac_id = fac_row["id"]

        # Map Alice to faculty supervisor
        conn.execute(
            """
            INSERT OR REPLACE INTO student_faculty_mappings (
                normalized_student_name, display_student_name, faculty_id, source_note, updated_at
            ) VALUES (?, ?, ?, 'manual', '2026-10-25T00:00:00Z')
            """,
            (norm_umtc, student_umtc, fac_id),
        )

        conn.execute(
            """
            INSERT OR REPLACE INTO plans (
                id, plan_label, source_filename, stored_workbook_path, file_hash,
                coverage_start, coverage_end, student_count, assignment_count,
                group_count, blocking_count, warning_count, info_count, status,
                findings_json, narrative_rules_json, diff_json, sheet_summary_json, created_at
            ) VALUES (?, 'Simultaneous Educational Plan', 'sim.xlsx', 'sim.xlsx', 'hash',
                      '2026-11-11', '2026-11-20', 2, 2, 2, 0, 0, 0, 'active',
                      '[]', '[]', '{}', '{}', '2026-10-25T00:00:00Z')
            """,
            (plan_id,),
        )

        # Plan assignments
        conn.execute(
            """
            INSERT INTO plan_assignments (
                plan_id, student_no, student_name, normalized_name, rotation_stage,
                setting, hte_code, start_date, end_date, plotting_order
            ) VALUES (?, 1, ?, ?, 1, 'Educational', 'Educational UMTC', '2026-11-11', '2026-11-20', 1)
            """,
            (plan_id, student_umtc, norm_umtc),
        )
        conn.execute(
            """
            INSERT INTO plan_assignments (
                plan_id, student_no, student_name, normalized_name, rotation_stage,
                setting, hte_code, start_date, end_date, plotting_order
            ) VALUES (?, 2, ?, ?, 1, 'Educational', 'Educational Assumpta', '2026-11-11', '2026-11-20', 1)
            """,
            (plan_id, student_assumpta, norm_assumpta),
        )

        # Deployment groups
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_edu_umtc_sim', ?, 'Educational', 'Educational UMTC', '2026-11-11', '2026-11-20',
                      '[1]', 1, 51, ?)
            """,
            (plan_id, json.dumps([{"student_no": 1, "student_name": student_umtc, "normalized_name": norm_umtc, "rotation_stage": 1, "order_index": 1}])),
        )
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_edu_assumpta_sim', ?, 'Educational', 'Educational Assumpta', '2026-11-11', '2026-11-20',
                      '[1]', 1, 5, ?)
            """,
            (plan_id, json.dumps([{"student_no": 2, "student_name": student_assumpta, "normalized_name": norm_assumpta, "rotation_stage": 1, "order_index": 1}])),
        )

    # 4. Compute letter units
    units_info = compute_plan_letter_units(plan_id)
    assert units_info["group_count"] == 2
    assert units_info["letter_unit_count"] == 2
    assert len(units_info["unmapped_educational_students"]) == 0

    unit_by_target = {u["display_target"]: u for u in units_info["letter_units"]}
    assert any("EDU SUPERVISOR" in k for k in unit_by_target)
    assert any("Educational Assumpta" in k for k in unit_by_target)

    # 5. Generate batch containing both side-by-side
    batch = generate_letter_batch(plan_id, mark_as_issued=True, render_pdfs=False)
    assert batch["status"] == "issued"
    assert batch["letter_count"] == 2
    assert batch["student_deployment_count"] == 2

    paths = [l["relative_docx_path"] for l in batch["letters"]]
    assert any("EDUCATIONAL SETTINGS/ASSUMPTA/" in p for p in paths)
    assert any("EDUCATIONAL SETTINGS/DR EDU SUPERVISOR/" in p for p in paths)
    for l in batch["letters"]:
        assert Path(l["docx_path"]).is_file()
        assert l["required_hours"] == 60

    # 6. Verify seed export includes Educational Assumpta and can import cleanly
    seed_dir = tmp_path / "portable_seed"
    export_summary = export_seed(seed_dir)
    manifest = json.loads((seed_dir / "seed_manifest.json").read_text(encoding="utf-8"))
    edu_in_manifest = [r for r in manifest["recipients"] if r["hte_code"] == "Educational Assumpta"]
    assert len(edu_in_manifest) == 1
    assert edu_in_manifest[0]["setting"] == "Educational"
    assert edu_in_manifest[0]["required_hours"] == 60
    assert edu_in_manifest[0]["capacity"] == 5


def test_io_tagum_errao_and_aquino_support(tmp_path: Path, monkeypatch) -> None:
    """
    Verify support for new IO HTEs:
    1. Normalization of IO Tagum ERRAO and IO Aquino shorthand codes.
    2. Recipient seeding and migration for IO Tagum ERRAO (Roselyn Anne Quijano, DBA) and IO Aquino.
    3. Letter unit computation: ERRAO is ready and addressed to Dr. Quijano; Aquino cleanly reports missing recipient name without crashing.
    4. Successful letter generation for IO Tagum ERRAO with 120 required hours.
    """
    from backend.validator import normalize_hte_code
    from backend.database import normalize_student_name
    from backend.generation_service import compute_plan_letter_units, generate_letter_batch
    from backend.seed_service import import_seed_if_needed

    assert normalize_hte_code("IO Tagum ERRAO") == "IO Tagum ERRAO"
    assert normalize_hte_code("Tagum ERRAO") == "IO Tagum ERRAO"
    assert normalize_hte_code("ERRAO") == "IO Tagum ERRAO"
    assert normalize_hte_code("IO Aquino") == "IO Aquino"
    assert normalize_hte_code("Aquino") == "IO Aquino"

    data_dir = tmp_path / "appdata"
    monkeypatch.setenv("IEM_DATA_DIR", str(data_dir))

    # Import seed from portable directory
    portable_seed = Path("dist/portable/InternshipEndorsementManager/seed")
    import_seed_if_needed(portable_seed)

    plan_id = "plan_test_errao_aquino"
    student_errao = "AGNI, FRENZY"
    student_aquino = "GALICIA, LENCY MARIE"
    norm_errao = normalize_student_name(student_errao)
    norm_aquino = normalize_student_name(student_aquino)

    with db_session() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO plans (
                id, plan_label, source_filename, stored_workbook_path, file_hash,
                coverage_start, coverage_end, student_count, assignment_count,
                group_count, blocking_count, warning_count, info_count, status,
                findings_json, narrative_rules_json, diff_json, sheet_summary_json, created_at
            ) VALUES (?, 'ERRAO & Aquino Test Plan', 'plan.xlsx', 'plan.xlsx', 'hash',
                      '2026-11-03', '2026-11-23', 2, 2, 2, 0, 0, 0, 'active',
                      '[]', '[]', '{}', '{}', '2026-11-03T00:00:00Z')
            """,
            (plan_id,),
        )
        conn.execute(
            """
            INSERT INTO plan_assignments (
                plan_id, student_no, student_name, normalized_name, rotation_stage,
                setting, hte_code, start_date, end_date, plotting_order
            ) VALUES (?, 1, ?, ?, 2, 'IO', 'IO Tagum ERRAO', '2026-11-03', '2026-11-23', 1)
            """,
            (plan_id, student_errao, norm_errao),
        )
        conn.execute(
            """
            INSERT INTO plan_assignments (
                plan_id, student_no, student_name, normalized_name, rotation_stage,
                setting, hte_code, start_date, end_date, plotting_order
            ) VALUES (?, 2, ?, ?, 2, 'IO', 'IO Aquino', '2026-11-03', '2026-11-23', 2)
            """,
            (plan_id, student_aquino, norm_aquino),
        )
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_errao_sim', ?, 'IO', 'IO Tagum ERRAO', '2026-11-03', '2026-11-23',
                      '[2]', 1, 2, ?)
            """,
            (plan_id, json.dumps([{"student_no": 1, "student_name": student_errao, "normalized_name": norm_errao, "rotation_stage": 2, "order_index": 1}])),
        )
        conn.execute(
            """
            INSERT INTO deployment_groups (
                id, plan_id, setting, hte_code, start_date, end_date,
                rotation_stages_json, student_count, capacity, roster_json
            ) VALUES ('grp_aquino_sim', ?, 'IO', 'IO Aquino', '2026-11-03', '2026-11-23',
                      '[2]', 1, 1, ?)
            """,
            (plan_id, json.dumps([{"student_no": 2, "student_name": student_aquino, "normalized_name": norm_aquino, "rotation_stage": 2, "order_index": 2}])),
        )

    units_info = compute_plan_letter_units(plan_id)
    assert units_info["group_count"] == 2
    assert units_info["letter_unit_count"] == 2

    unit_by_hte = {u["hte_code"]: u for u in units_info["letter_units"]}
    assert "IO Tagum ERRAO" in unit_by_hte
    assert "IO Aquino" in unit_by_hte

    errao_unit = unit_by_hte["IO Tagum ERRAO"]
    assert errao_unit["ready"] is True
    assert "QUIJANO" in errao_unit["recipient_name"]
    assert errao_unit["recipient_title"] == "Head - ERRAO"
    assert errao_unit["required_hours"] == 120

    aquino_unit = unit_by_hte["IO Aquino"]
    assert aquino_unit["ready"] is False
    assert any("Recipient name is missing" in b for b in aquino_unit["blocking_reasons"])

    # Attempting to generate Aquino while missing recipient name raises clear ValueError
    with pytest.raises(ValueError, match="Recipient name is missing for 'IO Aquino'"):
        generate_letter_batch(plan_id, selected_unit_keys=[aquino_unit["unit_key"]])

    # Generating ERRAO succeeds
    batch = generate_letter_batch(
        plan_id, selected_unit_keys=[errao_unit["unit_key"]], mark_as_issued=True, render_pdfs=False
    )
    assert batch["letter_count"] == 1
    letter = batch["letters"][0]
    assert "TAGUM ERRAO" in letter["relative_docx_path"]
    assert Path(letter["docx_path"]).is_file()
    assert letter["required_hours"] == 120



