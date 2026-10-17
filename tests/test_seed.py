import json
import shutil
import sqlite3
import tempfile
import uuid
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from backend.config import get_db_path
from backend.main import app
from backend.seed_service import SeedPrivacyError, export_seed
from tests.test_app import build_synthetic_reference_docx

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _new_data_dir() -> Path:
    d = Path(tempfile.gettempdir()) / f"iem_s_{uuid.uuid4().hex[:6]}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _register(client: TestClient, path: Path, **form) -> None:
    with path.open("rb") as f:
        res = client.post("/api/templates/upload-reference", files={"file": (path.name, f, DOCX_MIME)}, data=form)
    assert res.status_code == 200, res.text


def _populate_source(client: TestClient, tmp_path: Path) -> None:
    clinical = build_synthetic_reference_docx(
        tmp_path / "clin.docx",
        recipient_lines=[("DR. SEED RECIPIENT", True), ("Chief", False), ("Seed Hospital", False)],
        salutation="Dear Dr. Seed:",
        sample_names=["PRIVATE, STUDENT ALPHA", "PRIVATE, STUDENT BETA"],
    )
    educ = build_synthetic_reference_docx(
        tmp_path / "educ.docx",
        recipient_lines=[("SEED FACULTY ONE, RPsy", True), ("Subject Teacher", False), ("UM Tagum College", False)],
        salutation="Dear Prof. One:",
        setting_label="Educational Setting",
        sample_names=["PRIVATE, STUDENT GAMMA"],
        hours_text="60 hours",
    )
    _register(client, clinical, setting="Clinical", hte_code="SEEDHOSP")
    _register(client, educ, setting="Educational", faculty_full_name="SEED FACULTY ONE, RPsy")

    # Simulate real student data that must never reach the seed.
    with sqlite3.connect(str(get_db_path())) as conn:
        conn.execute(
            "INSERT INTO plans (id, plan_label, source_filename, stored_workbook_path, file_hash, student_count, "
            "assignment_count, group_count, blocking_count, warning_count, info_count, status, findings_json, "
            "narrative_rules_json, diff_json, sheet_summary_json, created_at) VALUES "
            "('p1','Plan','x.xlsx','x','h',3,3,1,0,0,0,'active','[]','{}','{}','{}','2026-01-01')"
        )
        for nm in ("PRIVATE, STUDENT ALPHA", "PRIVATE, STUDENT BETA", "PRIVATE, STUDENT GAMMA"):
            conn.execute(
                "INSERT INTO plan_assignments (plan_id, student_name, normalized_name, rotation_stage, setting, "
                "hte_code, start_date, end_date) VALUES ('p1', ?, ?, 1, 'Clinical', 'SEEDHOSP', '2026-10-05', '2026-10-23')",
                (nm, nm),
            )
        fac_id = conn.execute("SELECT id FROM faculty").fetchone()[0]
        conn.execute(
            "INSERT INTO student_faculty_mappings VALUES ('PRIVATE STUDENT GAMMA','PRIVATE, STUDENT GAMMA',?,'t','2026')",
            (fac_id,),
        )


def test_seed_export_excludes_student_data_and_imports_on_first_launch(monkeypatch, tmp_path: Path) -> None:
    src_dir, dst_dir = _new_data_dir(), _new_data_dir()
    seed_dir = tmp_path / "seed"
    try:
        monkeypatch.setenv("IEM_DATA_DIR", str(src_dir))
        with TestClient(app) as client:
            _populate_source(client, tmp_path)
        summary = export_seed(seed_dir)
        assert summary["templates"] == 2 and summary["faculty"] == 1 and summary["recipients"] == 2

        manifest_text = (seed_dir / "seed_manifest.json").read_text(encoding="utf-8")
        manifest = json.loads(manifest_text)
        assert "PRIVATE" not in manifest_text.upper()
        assert set(manifest) >= {"templates", "recipients", "faculty"}
        assert not {"plans", "plan_assignments", "student_faculty_mappings"} & set(manifest)
        for tpl in manifest["templates"]:
            assert json.loads(tpl["layout_metadata_json"])["sample_roster_names"] == []
            assert not Path(tpl["stored_template_path"]).is_absolute()

        # First launch on a "new laptop": seed is imported automatically.
        monkeypatch.setenv("IEM_DATA_DIR", str(dst_dir))
        monkeypatch.setenv("IEM_SEED_DIR", str(seed_dir))
        with TestClient(app) as client:
            ov = client.get("/api/overview").json()
            assert ov["templates_summary"]["total_active"] == 2
            assert ov["profiles_summary"]["faculty_count"] == 1
            assert ov["profiles_summary"]["student_mappings_count"] == 0
            assert ov["plan_count"] == 0
            for tpl in client.get("/api/templates").json()["templates"]:
                assert Path(tpl["stored_template_path"]).is_file()
                assert str(dst_dir) in tpl["stored_template_path"]
                r = client.get(f"/api/templates/{tpl['id']}/download-template")
                assert r.status_code == 200

        # Second launch must not duplicate or overwrite anything.
        with TestClient(app) as client:
            assert client.get("/api/overview").json()["templates_summary"]["total_active"] == 2
    finally:
        shutil.rmtree(src_dir, ignore_errors=True)
        shutil.rmtree(dst_dir, ignore_errors=True)


def test_seed_export_aborts_if_student_name_leaks(monkeypatch, tmp_path: Path) -> None:
    src_dir = _new_data_dir()
    try:
        monkeypatch.setenv("IEM_DATA_DIR", str(src_dir))
        with TestClient(app) as client:
            _populate_source(client, tmp_path)
        with sqlite3.connect(str(get_db_path())) as conn:
            conn.execute("UPDATE recipients SET greeting_line = 'Hello STUDENT ALPHA PRIVATE'")
        with pytest.raises(SeedPrivacyError):
            export_seed(tmp_path / "seed_bad")
        assert not (tmp_path / "seed_bad").exists()
    finally:
        shutil.rmtree(src_dir, ignore_errors=True)
