import os
from pathlib import Path
import tempfile
import pytest

from backend.database import db_session, init_db


@pytest.fixture(autouse=True)
def isolate_iem_environment(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """
    Ensure every test runs with an isolated IEM_DATA_DIR in a temporary directory.
    This prevents PermissionError in sandboxed environments and protects user AppData.
    """
    temp_data_dir = tmp_path / "iem_test_data"
    temp_data_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("IEM_DATA_DIR", str(temp_data_dir))

    # Initialize isolated database and populate minimal test templates
    db_file = temp_data_dir / "db" / "endorsement_manager.db"
    init_db(db_file)

    tpl_dir = temp_data_dir / "templates"
    tpl_dir.mkdir(parents=True, exist_ok=True)
    dummy_docx = tpl_dir / "test_clinical_tpl.docx"
    dummy_docx.write_bytes(b"PK\x05\x06" + b"\x00" * 18)  # minimal zip header

    with db_session(db_file) as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO templates (
                id, template_key, version, is_active, name, setting, hte_code, faculty_id,
                folder_name, source_reference_filename, stored_template_path,
                sample_verified_docx_path, sample_verified_pdf_path, roster_columns,
                required_hours, placeholders_json, layout_metadata_json, verified, created_at
            ) VALUES (
                'tpl_test_clinical', 'Clinical:Clinical Atiman', 1, 1, 'Clinical Atiman Template',
                'Clinical', 'Clinical Atiman', NULL, 'Clinical', 'sample.docx', ?,
                NULL, NULL, 2, 120, '[]', '{}', 1, '2026-10-21T00:00:00Z'
            )
            """,
            (str(dummy_docx),),
        )

    return temp_data_dir
