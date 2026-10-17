import datetime
import io
import json
import os
from pathlib import Path
from typing import Dict, List, Tuple
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pytest
from fastapi.testclient import TestClient
from lxml import etree as E

from backend.main import app
from backend.template_engine import NS, para_text, q


def build_synthetic_reference_docx(
    target_path: Path,
    recipient_lines: List[Tuple[str, bool]],
    salutation: str = "Dear Partner:",
    setting_label: str = "Clinical Setting",
    sample_names: List[str] = ("SYNTHETIC INTERN ALPHA", "SYNTHETIC INTERN BETA"),
    hours_text: str = "120 hours",
    roster_columns: int = 2,
    greeting_line: str = "",
) -> Path:
    """Create a realistic synthetic OOXML .docx reference letter for testing."""
    W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def make_p(text: str = "", bold: bool = False, is_list: bool = False, sect_cols: int = 0) -> str:
        ppr_parts = []
        if is_list:
            ppr_parts.append('<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:jc w:val="left"/>')
        if sect_cols > 0:
            ppr_parts.append(f'<w:sectPr><w:type w:val="continuous"/><w:cols w:num="{sect_cols}" w:space="720"/></w:sectPr>')
        ppr_xml = f"<w:pPr>{''.join(ppr_parts)}</w:pPr>" if ppr_parts else ""
        rpr_xml = "<w:rPr><w:b/></w:rPr>" if bold else ""
        escaped = (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )
        return f'<w:p>{ppr_xml}<w:r>{rpr_xml}<w:t xml:space="preserve">{escaped}</w:t></w:r></w:p>'

    body_paras = [
        make_p(""),
        make_p("October 5, 2026"),
        make_p(""),
    ]
    for line_text, is_b in recipient_lines:
        body_paras.append(make_p(line_text, bold=is_b))
    body_paras.append(make_p(""))
    body_paras.append(make_p(salutation))
    if greeting_line:
        body_paras.append(make_p(greeting_line))
    body_paras.append(
        make_p(
            f"UM Tagum College Psychology Program is pleased to endorse students for {setting_label}. "
            f"The training will commence on October 5, 2026 until October 23, 2026."
        )
    )
    body_paras.append(
        make_p("In this regard, we are endorsing the following students to undergo internship in your institution:")
    )
    body_paras.append(make_p(""))
    for idx, s_name in enumerate(sample_names):
        is_last = idx == len(sample_names) - 1
        cols_val = roster_columns if (is_last and roster_columns >= 2) else 0
        body_paras.append(make_p(s_name, is_list=True, sect_cols=cols_val))
    body_paras.append(make_p(""))
    body_paras.append(
        make_p(
            f"The abovementioned students have completed the required courses and will render {hours_text} of internship duty."
        )
    )
    body_paras.append(
        make_p(
            f"As you welcome these {len(sample_names)} psychology student-interns, a dynamic tie-up has just begun."
        )
    )
    body_paras.append(make_p("Respectfully yours,"))
    body_paras.append(make_p("SYNTHETIC COORDINATOR, RPsy", bold=True))
    body_paras.append(make_p("BS Psychology – OJT Coordinator"))

    doc_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}">'
        f"<w:body>{''.join(body_paras)}"
        f'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
        f"</w:body></w:document>"
    )

    target_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(target_path, "w", ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        zf.writestr(
            "[Content_Types].xml",
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
        )
    return target_path


def build_synthetic_workbook(
    target_path: Path,
    students: List[Dict[str, any]],
    introduce_plotting_mismatch: bool = False,
    introduce_over_capacity: bool = False,
) -> Path:
    """Create a synthetic deployment workbook with Student Rotation, Proposed Plotting, Capacity Audit, and Assumptions."""
    wb = openpyxl.Workbook()
    ws_pp = wb.active
    ws_pp.title = "Proposed Plotting"
    ws_sr = wb.create_sheet("Student Rotation")
    ws_ca = wb.create_sheet("Capacity Audit")
    ws_ar = wb.create_sheet("Assumptions")

    # 1. Student Rotation
    ws_sr.cell(1, 1, "Synthetic Deployment Plan")
    ws_sr.cell(2, 1, "Synthetic test cohort")
    headers = [
        "Student",
        "1st Setting", "1st HTE", "1st Start", "1st End",
        "2nd Setting", "2nd HTE", "2nd Start", "2nd End",
        "3rd Setting", "3rd HTE", "3rd Start", "3rd End",
        "4th Setting", "4th HTE", "4th Start", "4th End",
    ]
    for c_i, h in enumerate(headers, start=1):
        ws_sr.cell(4, c_i, h)

    groups_by_hte_dates: Dict[Tuple[str, str, str, str], List[Tuple[int, str]]] = {}

    for r_idx, stu in enumerate(students, start=5):
        ws_sr.cell(r_idx, 1, stu["name"])
        for rot_idx, rot in enumerate(stu["rotations"], start=1):
            base_c = 2 + (rot_idx - 1) * 4
            ws_sr.cell(r_idx, base_c, rot["setting"])
            ws_sr.cell(r_idx, base_c + 1, rot["hte"])
            ws_sr.cell(r_idx, base_c + 2, datetime.date.fromisoformat(rot["start"]))
            ws_sr.cell(r_idx, base_c + 3, datetime.date.fromisoformat(rot["end"]))
            g_key = (rot["setting"], rot["hte"], rot["start"], rot["end"])
            groups_by_hte_dates.setdefault(g_key, []).append((rot_idx, stu["name"]))

    # 2. Proposed Plotting
    ws_pp.cell(1, 1, "Proposed Internship Deployment Plotting")
    ws_pp.cell(2, 1, "Synthetic narrative rule in Proposed Plotting.")
    ws_pp.cell(5, 1, "Date")
    ws_pp.cell(5, 2, "Day")

    unique_htes = sorted({k[1] for k in groups_by_hte_dates.keys()})
    hte_col_map = {}
    for idx_h, hte_name in enumerate(unique_htes, start=3):
        ws_pp.cell(5, idx_h, f"{hte_name}\nCap 10")
        hte_col_map[hte_name] = idx_h

    row_cursor = 6
    for (setting, hte, s_iso, e_iso), stage_names in sorted(groups_by_hte_dates.items()):
        s_dt = datetime.date.fromisoformat(s_iso)
        e_dt = datetime.date.fromisoformat(e_iso)
        ws_pp.cell(row_cursor, 1, s_dt)
        ws_pp.cell(row_cursor, 2, "Mon")

        # Group by stage inside the cell to test multi-stage cohort cells too
        by_stage: Dict[int, List[str]] = {}
        for stg, nm in stage_names:
            by_stage.setdefault(stg, []).append(nm)

        lines = [f"{len(stage_names)} interns in this date span"]
        for stg, nms in sorted(by_stage.items()):
            # Reverse order in Proposed Plotting so we can test that Proposed Plotting order is preserved!
            ordered_nms = list(reversed(nms))
            if introduce_plotting_mismatch:
                ordered_nms = ordered_nms[:-1] + ["NONEXISTENT STUDENT, EXTRA"]
            lines.append(f"{stg}st setting | {len(ordered_nms)} interns")
            lines.append(f"{s_dt.strftime('%b %d, %Y')} to {e_dt.strftime('%b %d, %Y')}")
            lines.extend(ordered_nms)

        ws_pp.cell(row_cursor, hte_col_map[hte], "\n".join(lines))
        row_cursor += 1

    # 3. Capacity Audit (also split multi-stage groups into separate rows per stage!)
    ws_ca.cell(1, 1, "Capacity and Rotation Audit")
    ca_headers = ["Stage", "Category", "HTE", "Start", "End", "Assigned", "Capacity", "Utilization", "Required workdays", "Status"]
    for c_i, h in enumerate(ca_headers, start=1):
        ws_ca.cell(7, c_i, h)

    ca_row = 8
    for (setting, hte, s_iso, e_iso), stage_names in sorted(groups_by_hte_dates.items()):
        by_stage: Dict[int, List[str]] = {}
        for stg, nm in stage_names:
            by_stage.setdefault(stg, []).append(nm)
        for stg, nms in sorted(by_stage.items()):
            ws_ca.cell(ca_row, 1, stg)
            ws_ca.cell(ca_row, 2, setting)
            ws_ca.cell(ca_row, 3, hte)
            ws_ca.cell(ca_row, 4, datetime.date.fromisoformat(s_iso))
            ws_ca.cell(ca_row, 5, datetime.date.fromisoformat(e_iso))
            ws_ca.cell(ca_row, 6, len(nms))
            ws_ca.cell(ca_row, 7, 1 if introduce_over_capacity else 20)
            ws_ca.cell(ca_row, 8, 0.5)
            ws_ca.cell(ca_row, 9, 15)
            ws_ca.cell(ca_row, 10, "OK")
            ca_row += 1

    # 4. Assumptions
    ws_ar.cell(1, 1, "Scheduling Rules and Capacity Assumptions")
    ws_ar.cell(3, 1, "Rule")
    ws_ar.cell(3, 2, "Applied basis")
    ws_ar.cell(4, 1, "Workday basis")
    ws_ar.cell(4, 2, "Monday to Friday for synthetic test HTEs.")

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


@pytest.fixture()
def isolated_client(monkeypatch: pytest.MonkeyPatch) -> TestClient:
    import shutil
    import tempfile
    import uuid
    short_root = Path(tempfile.gettempdir()) / f"iem_t_{uuid.uuid4().hex[:6]}"
    short_root.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("IEM_DATA_DIR", str(short_root))
    try:
        with TestClient(app) as client:
            yield client
    finally:
        shutil.rmtree(short_root, ignore_errors=True)


def get_base_synthetic_students() -> List[Dict[str, any]]:
    return [
        {
            "name": "SYNTHETIC, ALICE ONE",
            "rotations": [
                {"setting": "Clinical", "hte": "Clinical Atiman", "start": "2026-10-05", "end": "2026-10-23"},
                {"setting": "Counseling", "hte": "Counselling ACFI", "start": "2026-10-26", "end": "2026-11-11"},
                {"setting": "Educational", "hte": "Educational Setting", "start": "2026-11-16", "end": "2026-11-25"},
                {"setting": "IO", "hte": "IO City", "start": "2026-12-01", "end": "2026-12-21"},
            ],
        },
        {
            "name": "SYNTHETIC, BOB TWO",
            "rotations": [
                {"setting": "Clinical", "hte": "Clinical Atiman", "start": "2026-10-05", "end": "2026-10-23"},
                {"setting": "IO", "hte": "IO City", "start": "2026-12-01", "end": "2026-12-21"},
                {"setting": "Educational", "hte": "Educational Setting", "start": "2026-11-16", "end": "2026-11-25"},
                {"setting": "Counseling", "hte": "Counselling ACFI", "start": "2027-01-04", "end": "2027-01-20"},
            ],
        },
    ]


def test_empty_initial_state(isolated_client: TestClient) -> None:
    """Application must start clean without any preloaded fictional deployment plan."""
    res = isolated_client.get("/api/overview")
    assert res.status_code == 200
    data = res.json()
    assert data["active_plan"] is None
    assert data["plan_count"] == 0
    assert data["templates_summary"]["total_active"] == 0


def test_blocking_validation_prevents_activation(isolated_client: TestClient, tmp_path: Path) -> None:
    """Conflicts between Student Rotation, Proposed Plotting, or Capacity Audit must block activation."""
    students = get_base_synthetic_students()
    bad_wb = build_synthetic_workbook(
        tmp_path / "bad_plan.xlsx",
        students=students,
        introduce_plotting_mismatch=True,
        introduce_over_capacity=True,
    )

    with bad_wb.open("rb") as f:
        res = isolated_client.post(
            "/api/plans/upload",
            files={"file": ("bad_plan.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
    assert res.status_code == 200
    plan = res.json()
    assert plan["status"] == "blocked"
    assert plan["blocking_count"] >= 2
    codes = {f["code"] for f in plan["findings"]}
    assert "PP_ROSTER_MISMATCH" in codes
    assert "CA_OVER_CAPACITY" in codes

    # Attempting to activate a blocked plan must fail with 400
    act_res = isolated_client.post(
        f"/api/plans/{plan['id']}/activate",
        json={"acknowledged": True, "acknowledged_by": "Test Coordinator"},
    )
    assert act_res.status_code == 400


def test_full_setup_validation_faculty_split_and_generation_lifecycle(
    isolated_client: TestClient, tmp_path: Path
) -> None:
    """
    Verify the complete workflow:
    1. One-time setup of reusable templates from reference .docx files (scrubbing example names,
       normalizing IO City 125 -> 120 hours, preserving 1-col / 2-col layouts and multiple Thru entries).
    2. Importing and activating a valid deployment workbook (including split-stage Capacity Audit rows
       for IO City across stages 2 & 4).
    3. Blocking Educational generation when student-to-faculty mappings are missing, then resolving them.
    4. Generating a batch, verifying singular/plural wording, roster order, hours, CSV index, and ZIP.
    5. Marking a batch as 'issued' and verifying that issued groups are excluded by default on re-run.
    6. Updating a template creates version 2 without altering previously generated version 1 letters.
    """
    ref_dir = tmp_path / "refs"

    # Register Clinical Atiman template (2 Thru entries, Greetings!, 2 columns, 120 hours)
    atiman_ref = build_synthetic_reference_docx(
        ref_dir / "atiman_ref.docx",
        recipient_lines=[
            ("DR. PRIMARY RECIPIENT", True),
            ("Medical Center Chief", False),
            ("Synthetic Hospital", False),
            ("Thru: FIRST THRU PERSON, MM", True),
            ("Chief Administrative Officer", False),
            ("Thru: SECOND THRU PERSON, RPsy", True),
            ("Psychologist", False),
        ],
        salutation="Dear Dr. Recipient:",
        greeting_line="Greetings!",
        setting_label="Clinical Setting",
        sample_names=["OLD STALE NAME ONE", "OLD STALE NAME TWO"],
        hours_text="120 hours",
        roster_columns=2,
    )
    # Register Counselling ACFI template (1 column, 100 hours)
    acfi_ref = build_synthetic_reference_docx(
        ref_dir / "acfi_ref.docx",
        recipient_lines=[
            ("MS. COUNSELING HEAD, RGC", True),
            ("Guidance Director", False),
            ("ACFI College", False),
        ],
        salutation="Dear Ms. Head:",
        setting_label="Counseling Setting",
        sample_names=["OLD COUNSELING STUDENT"],
        hours_text="100 hours",
        roster_columns=1,
    )
    # Register IO City template (with older '125 hours' text that must become 120 hours)
    io_city_ref = build_synthetic_reference_docx(
        ref_dir / "io_city_ref.docx",
        recipient_lines=[
            ("HON. CITY MAYOR", True),
            ("City Mayor", False),
            ("City Government", False),
        ],
        salutation="Dear Mayor:",
        setting_label="Industrial Setting",
        sample_names=["OLD IO STUDENT A", "OLD IO STUDENT B"],
        hours_text="125 hours",
        roster_columns=2,
    )
    # Register 2 Educational Faculty templates (60 hours, 2 columns)
    fac1_ref = build_synthetic_reference_docx(
        ref_dir / "fac1_ref.docx",
        recipient_lines=[
            ("SYNTHETIC FACULTY ONE, RPsy", True),
            ("Subject Teacher", False),
            ("Department of Arts and Sciences Education", False),
            ("UM Tagum College", False),
        ],
        salutation="Dear Prof. One:",
        setting_label="Educational Setting",
        sample_names=["OLD EDUC STUDENT 1"],
        hours_text="60 hours",
        roster_columns=2,
    )
    fac2_ref = build_synthetic_reference_docx(
        ref_dir / "fac2_ref.docx",
        recipient_lines=[
            ("SYNTHETIC FACULTY TWO, RPm", True),
            ("Subject Teacher", False),
            ("Department of Arts and Sciences Education", False),
            ("UM Tagum College", False),
        ],
        salutation="Dear Prof. Two:",
        setting_label="Educational Setting",
        sample_names=["OLD EDUC STUDENT 2"],
        hours_text="60 hours",
        roster_columns=2,
    )

    for docx_p, setting, hte, fac_name, folder in [
        (atiman_ref, "Clinical", "Clinical Atiman", None, "ATIMAN"),
        (acfi_ref, "Counseling", "Counselling ACFI", None, "ACFI"),
        (io_city_ref, "IO", "IO City", None, "CITY HALL"),
        (fac1_ref, "Educational", "Educational Setting", "SYNTHETIC FACULTY ONE, RPsy", "SYNTHETIC FACULTY ONE"),
        (fac2_ref, "Educational", "Educational Setting", "SYNTHETIC FACULTY TWO, RPm", "SYNTHETIC FACULTY TWO"),
    ]:
        with docx_p.open("rb") as f:
            r = isolated_client.post(
                "/api/templates/upload-reference",
                files={"file": (docx_p.name, f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
                data={
                    "setting": setting,
                    "hte_code": hte or "",
                    "faculty_full_name": fac_name or "",
                    "folder_name": folder,
                },
            )
            assert r.status_code == 200, r.text
            tpl_info = r.json()
            # Ensure no stale sample student names exist in the saved reusable template
            stored_tpl = Path(tpl_info["stored_template_path"])
            with ZipFile(stored_tpl, "r") as zf:
                xml_txt = zf.read("word/document.xml").decode("utf-8")
                assert "OLD STALE NAME" not in xml_txt
                assert "OLD COUNSELING STUDENT" not in xml_txt
                assert "OLD IO STUDENT" not in xml_txt
                assert "{{student_name}}" in xml_txt

    # Upload valid workbook
    valid_wb = build_synthetic_workbook(tmp_path / "valid_plan_v1.xlsx", students=get_base_synthetic_students())
    with valid_wb.open("rb") as f:
        up_res = isolated_client.post(
            "/api/plans/upload",
            files={"file": ("valid_plan_v1.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
    assert up_res.status_code == 200
    plan = up_res.json()
    assert plan["blocking_count"] == 0
    assert plan["status"] == "pending_review"
    # Verify split-stage Capacity Audit row reconciliation finding for IO City (stages 2 & 4)
    assert any(f["code"] == "CA_SPLIT_ROTATION_COMBINED" for f in plan["findings"])

    # Activation without acknowledgement must fail
    no_ack = isolated_client.post(f"/api/plans/{plan['id']}/activate", json={"acknowledged": False})
    assert no_ack.status_code == 400

    # Activate with acknowledgement
    ack_res = isolated_client.post(
        f"/api/plans/{plan['id']}/activate",
        json={"acknowledged": True, "acknowledged_by": "Coordinator"},
    )
    assert ack_res.status_code == 200
    assert ack_res.json()["status"] == "active"

    # Check letter units BEFORE mapping Educational students -> Educational group must be blocked!
    units_before = isolated_client.get(f"/api/plans/{plan['id']}/letter-units").json()
    assert len(units_before["unmapped_educational_students"]) == 2
    educ_units_before = [u for u in units_before["letter_units"] if u["setting"] == "Educational"]
    assert all(not u["ready"] for u in educ_units_before)

    # Map ALICE ONE -> Faculty One, BOB TWO -> Faculty Two
    fac_list = isolated_client.get("/api/faculty").json()["faculty"]
    fac1_id = next(f["id"] for f in fac_list if "ONE" in f["full_name_with_credentials"])
    fac2_id = next(f["id"] for f in fac_list if "TWO" in f["full_name_with_credentials"])

    map_res = isolated_client.post(
        "/api/student-faculty-mappings",
        json={
            "mappings": [
                {"student_name": "SYNTHETIC, ALICE ONE", "faculty_id": fac1_id},
                {"student_name": "SYNTHETIC, BOB TWO", "faculty_id": fac2_id},
            ]
        },
    )
    assert map_res.status_code == 200

    # Now all 6 letter units (1 Clinical Atiman, 2 Counselling ACFI, 1 IO City combined stages, 2 Educational faculty splits) must be ready!
    units_after = isolated_client.get(f"/api/plans/{plan['id']}/letter-units").json()
    assert len(units_after["unmapped_educational_students"]) == 0
    assert units_after["ready_unit_count"] == 6
    assert units_after["blocked_unit_count"] == 0

    # Generate batch
    gen_res = isolated_client.post(
        f"/api/plans/{plan['id']}/generate-batch",
        json={"batch_label": "Initial Synthetic Batch", "mark_as_issued": False},
    )
    assert gen_res.status_code == 200, gen_res.text
    batch = gen_res.json()
    assert batch["letter_count"] == 6
    assert batch["status"] == "draft"
    assert Path(batch["zip_path"]).is_file()
    assert Path(batch["index_csv_path"]).is_file()

    # Inspect generated IO City letter to verify 120 hours (overriding 125 in sample) and 2 students (plural wording)
    io_letter = next(l for l in batch["letters"] if l["setting"] == "IO")
    with ZipFile(io_letter["docx_path"], "r") as zf:
        root = E.fromstring(zf.read("word/document.xml"))
        full_text = "\n".join(para_text(p) for p in root.findall(".//" + q("p")))
        assert "120 hours" in full_text
        assert "125 hours" not in full_text
        assert "these 2 psychology student-interns" in full_text
        assert "December 1, 2026" in full_text

    # Inspect generated Educational letter (1 student per faculty -> singular wording & 60 hours)
    ed_letter = next(l for l in batch["letters"] if l["setting"] == "Educational")
    with ZipFile(ed_letter["docx_path"], "r") as zf:
        root = E.fromstring(zf.read("word/document.xml"))
        full_text = "\n".join(para_text(p) for p in root.findall(".//" + q("p")))
        assert "60 hours" in full_text
        assert "this psychology student-intern," in full_text

    # Inspect Clinical Atiman letter -> verify Proposed Plotting roster order (BOB TWO before ALICE ONE) and 2 Thru lines
    clin_letter = next(l for l in batch["letters"] if l["setting"] == "Clinical")
    with ZipFile(clin_letter["docx_path"], "r") as zf:
        root = E.fromstring(zf.read("word/document.xml"))
        all_paras = [para_text(p).strip() for p in root.findall(".//" + q("p")) if para_text(p).strip()]
        assert "Thru: FIRST THRU PERSON, MM" in all_paras
        assert "Thru: SECOND THRU PERSON, RPsy" in all_paras
        idx_bob = all_paras.index("SYNTHETIC, BOB TWO")
        idx_alice = all_paras.index("SYNTHETIC, ALICE ONE")
        assert idx_bob < idx_alice

    # Mark batch as issued
    issue_res = isolated_client.post(f"/api/batches/{batch['id']}/status", json={"status": "issued"})
    assert issue_res.status_code == 200
    assert issue_res.json()["status"] == "issued"

    # Re-running batch generation with include_issued=False must refuse because all units are already issued
    regen_blocked = isolated_client.post(
        f"/api/plans/{plan['id']}/generate-batch",
        json={"include_issued": False},
    )
    assert regen_blocked.status_code == 400

    # Re-running with include_issued=True succeeds
    regen_ok = isolated_client.post(
        f"/api/plans/{plan['id']}/generate-batch",
        json={"include_issued": True, "batch_label": "Intentional Regeneration"},
    )
    assert regen_ok.status_code == 200

    # Updating a template creates version 2 without modifying version 1 batch letters
    first_clin_bytes = Path(clin_letter["docx_path"]).read_bytes()
    with atiman_ref.open("rb") as f:
        up_tpl = isolated_client.post(
            "/api/templates/upload-reference",
            files={"file": ("atiman_v2.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={"setting": "Clinical", "hte_code": "Clinical Atiman", "folder_name": "ATIMAN"},
        )
    assert up_tpl.status_code == 200
    assert up_tpl.json()["version"] == 2
    assert Path(clin_letter["docx_path"]).read_bytes() == first_clin_bytes

    # Default /api/templates returns only active templates (5 total), whereas include_inactive=true returns 6 (including archived v1)
    active_only_tpls = isolated_client.get("/api/templates").json()["templates"]
    assert len(active_only_tpls) == 5
    assert all(t["is_active"] == 1 for t in active_only_tpls)

    all_tpls = isolated_client.get("/api/templates?include_inactive=true").json()["templates"]
    assert len(all_tpls) == 6
    assert sum(1 for t in all_tpls if t["is_active"] == 0) == 1

    # Smart sync deduplication: calling register_reference_docx_as_template with force_new_version=False reuses v2
    from backend.setup_service import register_reference_docx_as_template
    dedup_info = register_reference_docx_as_template(
        reference_docx_path=atiman_ref,
        setting="Clinical",
        hte_code="Clinical Atiman",
        folder_name="ATIMAN",
        force_new_version=False,
    )
    assert dedup_info["version"] == 2
    assert dedup_info.get("reused_existing") is True

