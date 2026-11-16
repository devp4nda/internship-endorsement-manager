import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from backend.config import REQUIRED_HOURS, get_data_dir
from backend.database import (
    db_session,
    normalize_student_name,
    row_to_dict,
    utc_now_iso,
)
from backend.template_engine import (
    create_reusable_template_from_docx,
    extract_metadata_from_reference_docx,
    generate_docx_from_template,
)


HTE_VARIANT_DEFINITIONS: List[Dict[str, Any]] = [
    # Clinical (120 hours, 2 columns)
    {"setting": "Clinical", "hte_code": "Clinical Atiman", "folder_name": "ATIMAN", "required_hours": 120},
    {"setting": "Clinical", "hte_code": "Clinical Hiraya", "folder_name": "HIRAYA", "required_hours": 120},
    {"setting": "Clinical", "hte_code": "Clinical Luntian", "folder_name": "LUNTIAN PARAISO", "required_hours": 120},
    # Counseling (100 hours)
    {"setting": "Counseling", "hte_code": "Counselling ACFI", "folder_name": "ACFI", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling Assumpta", "folder_name": "ASSUMPTA", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling STI", "folder_name": "STI", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling TCNCHS", "folder_name": "TCNCHS", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling TDCI", "folder_name": "TDCI", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling JHS/SHS", "folder_name": "UM GSTC JHS-SHS", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling GSTC Main", "folder_name": "UM GSTC MAIN", "required_hours": 100},
    {"setting": "Counseling", "hte_code": "Counselling UMV", "folder_name": "UM GSTC VISAYAN", "required_hours": 100},
    # IO (120 hours, including City Hall)
    {"setting": "IO", "hte_code": "IO City", "folder_name": "CITY HALL", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO Mission", "folder_name": "MISSION", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO - PENRO", "folder_name": "PENRO", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO Tagum Coop", "folder_name": "TAGUM COOP", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO Global", "folder_name": "TAGUM GLOBAL", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO UMTC", "folder_name": "UMTC HR", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO Tagum ERRAO", "folder_name": "TAGUM ERRAO", "required_hours": 120},
    {"setting": "IO", "hte_code": "IO Aquino", "folder_name": "AQUINO", "required_hours": 120},
]


def slugify_id(text: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    return s or "item"


def register_reference_docx_as_template(
    reference_docx_path: Path,
    setting: str,
    hte_code: Optional[str] = None,
    faculty_id: Optional[str] = None,
    faculty_full_name: Optional[str] = None,
    folder_name: Optional[str] = None,
    source_filename: Optional[str] = None,
    force_new_version: bool = False,
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Inspect an approved Word endorsement letter, create a scrubbed reusable .docx
    template in the private local data directory, verify it with a sample output,
    and register/version the template and recipient/faculty profile in SQLite.
    When force_new_version is False (e.g. during bootstrap/sync), reuses the
    active version if the template metadata and file are unchanged.
    """
    req_hours = REQUIRED_HOURS.get(setting, 120)
    pre_meta = extract_metadata_from_reference_docx(reference_docx_path)

    is_faculty = (
        setting == "Educational"
        and bool(faculty_id or faculty_full_name or not hte_code or hte_code in ("Educational UMTC", "Educational Setting"))
    )

    if is_faculty:
        resolved_fac_name = (faculty_full_name or pre_meta["recipient_name"] or folder_name or "Educational Supervisor").strip()
        if not faculty_id:
            faculty_id = f"fac_{slugify_id(resolved_fac_name.split(',')[0])}"
        template_key = f"Educational:{faculty_id}"
        target_folder = folder_name or resolved_fac_name.split(",")[0].strip()
        display_name = f"Educational — {resolved_fac_name}"
    else:
        if not hte_code:
            raise ValueError("hte_code is required for external HTE templates.")
        resolved_fac_name = None
        faculty_id = None
        template_key = f"{setting}:{hte_code}"
        target_folder = folder_name or hte_code
        display_name = f"{setting} — {hte_code} ({target_folder})"

    with db_session(db_path) as conn:
        active_row = conn.execute(
            "SELECT * FROM templates WHERE template_key = ? AND is_active = 1 ORDER BY version DESC LIMIT 1",
            (template_key,),
        ).fetchone()
        if (
            not force_new_version
            and active_row is not None
            and active_row["layout_metadata_json"] == json.dumps(pre_meta)
            and Path(active_row["stored_template_path"]).is_file()
        ):
            res_dict = row_to_dict(active_row)
            res_dict["reused_existing"] = True
            return res_dict

        row_ver = conn.execute(
            "SELECT COALESCE(MAX(version), 0) AS max_v FROM templates WHERE template_key = ?",
            (template_key,),
        ).fetchone()
        next_version = int(row_ver["max_v"]) + 1
        conn.execute(
            "UPDATE templates SET is_active = 0 WHERE template_key = ?",
            (template_key,),
        )

    tpl_id = f"tpl_{slugify_id(template_key)}_v{next_version}"
    data_dir = get_data_dir()
    stored_tpl_path = data_dir / "templates" / f"{tpl_id}.docx"
    sample_verified_docx = data_dir / "templates" / "verified_samples" / f"{tpl_id}_sample.docx"

    scrub_result = create_reusable_template_from_docx(
        reference_docx_path=reference_docx_path,
        target_template_path=stored_tpl_path,
        setting=setting,
        required_hours=req_hours,
    )
    meta = scrub_result["metadata"]
    placeholders = scrub_result["placeholders"]

    profile_dict = {
        "recipient_name": meta["recipient_name"] or (resolved_fac_name or ""),
        "recipient_title": meta["recipient_title"],
        "department_or_office": meta["department_or_office"],
        "institution_line": meta["institution_name"],
        "address_lines": meta["address_lines"],
        "thru_entries": meta["thru_entries"],
        "salutation": meta["salutation"],
        "greeting_line": meta["greeting_line"],
    }

    # Verify the reusable template by generating a sample output using synthetic placeholder names
    generate_docx_from_template(
        template_docx_path=stored_tpl_path,
        output_docx_path=sample_verified_docx,
        profile=profile_dict,
        roster_names=["SAMPLE INTERN ONE", "SAMPLE INTERN TWO"],
        start_date_iso="2026-10-19",
        end_date_iso="2026-11-09",
        required_hours=req_hours,
    )

    now = utc_now_iso()
    duties_preview = meta["compliance_text"]

    with db_session(db_path) as conn:
        conn.execute(
            """
            INSERT INTO templates (
                id, template_key, version, is_active, name, setting, hte_code, faculty_id,
                folder_name, source_reference_filename, stored_template_path,
                sample_verified_docx_path, sample_verified_pdf_path,
                roster_columns, required_hours, placeholders_json, layout_metadata_json,
                verified, created_at
            ) VALUES (?, ?, ?, 1, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, ?, ?, ?, 1, ?)
            """,
            (
                tpl_id,
                template_key,
                next_version,
                display_name,
                setting,
                hte_code if not is_faculty else "Educational UMTC",
                faculty_id if is_faculty else None,
                target_folder,
                source_filename or reference_docx_path.name,
                str(stored_tpl_path),
                str(sample_verified_docx),
                meta["roster_columns"],
                req_hours,
                json.dumps(placeholders),
                json.dumps(meta),
                now,
            ),
        )

        if is_faculty:
            fac_full = resolved_fac_name
            conn.execute(
                """
                INSERT INTO faculty (
                    id, full_name_with_credentials, folder_name, title_line,
                    department_line, institution_line, salutation,
                    roster_columns, required_hours, template_id, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(id) DO UPDATE SET
                    full_name_with_credentials = excluded.full_name_with_credentials,
                    folder_name = excluded.folder_name,
                    title_line = excluded.title_line,
                    department_line = excluded.department_line,
                    institution_line = excluded.institution_line,
                    salutation = excluded.salutation,
                    roster_columns = excluded.roster_columns,
                    required_hours = excluded.required_hours,
                    template_id = excluded.template_id,
                    updated_at = excluded.updated_at
                """,
                (
                    faculty_id,
                    fac_full,
                    target_folder,
                    meta["recipient_title"] or "Subject Teacher",
                    meta["department_or_office"] or "Department of Arts and Sciences Education",
                    (meta["address_lines"][0] if meta["address_lines"] else "UM Tagum College"),
                    meta["salutation"],
                    meta["roster_columns"],
                    req_hours,
                    tpl_id,
                    now,
                ),
            )
            conn.execute(
                """
                INSERT INTO recipients (
                    id, setting, hte_code, folder_name, institution_name,
                    recipient_name, recipient_title, department_or_office,
                    address_lines_json, thru_entries_json, salutation, greeting_line,
                    roster_columns, required_hours, duties_variant, template_id, updated_at
                ) VALUES (?, 'Educational', 'Educational UMTC', 'EDUCATIONAL SETTINGS', 'UM Tagum College',
                          'Assigned Educational Faculty Supervisor', 'Subject Teacher',
                          'Department of Arts and Sciences Education', '["UM Tagum College"]', '[]',
                          'Dear Professor:', '', 2, 60, ?, ?, ?)
                ON CONFLICT(hte_code) DO UPDATE SET
                    template_id = excluded.template_id,
                    updated_at = excluded.updated_at
                """,
                ("rec_educational_umtc", duties_preview, tpl_id, now),
            )
        else:
            rec_id = f"rec_{slugify_id(hte_code)}"
            conn.execute(
                """
                INSERT INTO recipients (
                    id, setting, hte_code, folder_name, institution_name,
                    recipient_name, recipient_title, department_or_office,
                    address_lines_json, thru_entries_json, salutation, greeting_line,
                    roster_columns, required_hours, duties_variant, template_id, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(hte_code) DO UPDATE SET
                    folder_name = excluded.folder_name,
                    institution_name = excluded.institution_name,
                    recipient_name = excluded.recipient_name,
                    recipient_title = excluded.recipient_title,
                    department_or_office = excluded.department_or_office,
                    address_lines_json = excluded.address_lines_json,
                    thru_entries_json = excluded.thru_entries_json,
                    salutation = excluded.salutation,
                    greeting_line = excluded.greeting_line,
                    roster_columns = excluded.roster_columns,
                    required_hours = excluded.required_hours,
                    duties_variant = excluded.duties_variant,
                    template_id = excluded.template_id,
                    updated_at = excluded.updated_at
                """,
                (
                    rec_id,
                    setting,
                    hte_code,
                    target_folder,
                    meta["institution_name"] or meta["department_or_office"],
                    meta["recipient_name"],
                    meta["recipient_title"],
                    meta["department_or_office"],
                    json.dumps(meta["address_lines"]),
                    json.dumps(meta["thru_entries"]),
                    meta["salutation"],
                    meta["greeting_line"],
                    meta["roster_columns"],
                    req_hours,
                    duties_preview,
                    tpl_id,
                    now,
                ),
            )

        tpl_row = conn.execute("SELECT * FROM templates WHERE id = ?", (tpl_id,)).fetchone()
        return row_to_dict(tpl_row)


def import_student_faculty_mappings_from_dict(
    raw_mapping: Dict[str, Any],
    source_note: str = "Approved Educational Faculty Roster",
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Import approved student-to-faculty mappings into SQLite.
    Supports both {"STUDENT NAME": "FACULTY NAME"} and {"STUDENT NAME": ["FACULTY NAME"]}.
    """
    now = utc_now_iso()
    imported_count = 0
    with db_session(db_path) as conn:
        fac_rows = conn.execute("SELECT id, full_name_with_credentials, folder_name FROM faculty").fetchall()
        fac_lookup: Dict[str, str] = {}
        for fr in fac_rows:
            fac_lookup[fr["full_name_with_credentials"].strip().upper()] = fr["id"]
            fac_lookup[fr["folder_name"].strip().upper()] = fr["id"]

        for raw_student, raw_fac in raw_mapping.items():
            if isinstance(raw_fac, list):
                fac_name = str(raw_fac[0]).strip() if raw_fac else ""
            else:
                fac_name = str(raw_fac or "").strip()
            if not raw_student or not fac_name:
                continue

            fac_key = fac_name.upper()
            fac_id = fac_lookup.get(fac_key) or fac_lookup.get(fac_key.split(",")[0].strip())
            if not fac_id:
                continue

            norm_stu = normalize_student_name(raw_student)
            if not norm_stu:
                continue

            conn.execute(
                """
                INSERT INTO student_faculty_mappings (
                    normalized_student_name, display_student_name, faculty_id, source_note, updated_at
                ) VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(normalized_student_name) DO UPDATE SET
                    display_student_name = excluded.display_student_name,
                    faculty_id = excluded.faculty_id,
                    source_note = excluded.source_note,
                    updated_at = excluded.updated_at
                """,
                (norm_stu, str(raw_student).strip(), fac_id, source_note, now),
            )
            imported_count += 1

    return {"imported_count": imported_count}


def bootstrap_from_approved_reference_directory(
    letters_root_dir: Optional[Path] = None,
    faculty_json_path: Optional[Path] = None,
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Perform the one-time setup of all reusable templates (Clinical, Counseling,
    Educational faculty splits, and IO) plus approved student-to-faculty mappings
    by dynamically inspecting the approved Word reference letters on disk.
    """
    candidate_roots = []
    if letters_root_dir:
        candidate_roots.append(Path(letters_root_dir))
    candidate_roots.extend(
        [
            Path.home() / r"Documents\Codex\2026-10-12\usi\outputs\Latest Deployment Endorsement Letters",
            Path.home() / r"Downloads\temp um\S.Y. 2026-2027\1ST SEM\Psych Internship Plotting\Oct 14\Latest Deployment Endorsement Letters",
        ]
    )

    resolved_root: Optional[Path] = None
    for cand in candidate_roots:
        try:
            if cand.is_dir():
                resolved_root = cand
                break
        except OSError:
            continue

    if not resolved_root:
        raise FileNotFoundError(
            "Could not locate the approved reference letters directory. Please supply a valid folder path."
        )

    registered_templates: List[Dict[str, Any]] = []

    # 1. Register HTE templates (Clinical, Counseling, IO)
    setting_dir_map = {
        "Clinical": "CLINICAL SETTINGS",
        "Counseling": "COUNSELING SETTINGS",
        "IO": "I-O SETTINGS",
    }

    for item in HTE_VARIANT_DEFINITIONS:
        setting = item["setting"]
        hte_code = item["hte_code"]
        folder_name = item["folder_name"]
        cat_folder = resolved_root / setting_dir_map[setting] / folder_name
        if not cat_folder.is_dir():
            continue
        docx_files = sorted(cat_folder.glob("*.docx"))
        if not docx_files:
            continue
        tpl = register_reference_docx_as_template(
            reference_docx_path=docx_files[0],
            setting=setting,
            hte_code=hte_code,
            folder_name=folder_name,
            source_filename=docx_files[0].name,
            db_path=db_path,
        )
        registered_templates.append(tpl)

    # Link Educational Assumpta recipient to Counselling Assumpta template
    with db_session(db_path) as conn:
        conn.execute(
            """
            UPDATE recipients
            SET template_id = (SELECT template_id FROM recipients WHERE hte_code = 'Counselling Assumpta' AND template_id IS NOT NULL)
            WHERE hte_code = 'Educational Assumpta' AND template_id IS NULL
            """
        )

    # 2. Dynamically discover and register Educational faculty templates from EDUCATIONAL SETTINGS/*
    educ_root = resolved_root / "EDUCATIONAL SETTINGS"
    combined_map: Dict[str, Any] = {}

    if educ_root.is_dir():
        for fac_folder in sorted(p for p in educ_root.iterdir() if p.is_dir()):
            docx_files = sorted(fac_folder.glob("*.docx"))
            if not docx_files:
                continue
            first_meta = extract_metadata_from_reference_docx(docx_files[0])

            if "ASSUMPTA" in fac_folder.name.upper():
                tpl = register_reference_docx_as_template(
                    reference_docx_path=docx_files[0],
                    setting="Educational",
                    hte_code="Educational Assumpta",
                    folder_name="ASSUMPTA",
                    source_filename=docx_files[0].name,
                    db_path=db_path,
                )
                registered_templates.append(tpl)
                continue

            fac_full = first_meta["recipient_name"] or fac_folder.name
            fac_id = f"fac_{slugify_id(fac_folder.name)}"

            tpl = register_reference_docx_as_template(
                reference_docx_path=docx_files[0],
                setting="Educational",
                hte_code="Educational UMTC",
                faculty_id=fac_id,
                faculty_full_name=fac_full,
                folder_name=fac_folder.name,
                source_filename=docx_files[0].name,
                db_path=db_path,
            )
            registered_templates.append(tpl)

            # Extract approved student-to-faculty mappings from all approved letters in this faculty folder
            for docx_f in docx_files:
                try:
                    m_info = extract_metadata_from_reference_docx(docx_f)
                    for s_name in m_info["sample_roster_names"]:
                        combined_map[s_name] = fac_full
                except Exception:
                    continue

    # 3. Also merge external faculty.json mappings if supplied or present
    fac_candidates = []
    if faculty_json_path:
        fac_candidates.append(Path(faculty_json_path))
    fac_candidates.append(Path.home() / r"Documents\Codex\2026-10-12\usi\work\faculty.json")

    for fc in fac_candidates:
        try:
            if fc.is_file():
                data = json.loads(fc.read_text(encoding="utf-8"))
                if "map" in data and isinstance(data["map"], dict):
                    for k, v in data["map"].items():
                        if k not in combined_map:
                            combined_map[k] = v
                elif isinstance(data, dict):
                    for k, v in data.items():
                        if k not in combined_map:
                            combined_map[k] = v
                break
        except OSError:
            continue

    map_res = import_student_faculty_mappings_from_dict(
        combined_map,
        source_note="Bootstrapped from approved Educational letters & faculty mapping",
        db_path=db_path,
    )

    return {
        "reference_root": str(resolved_root),
        "templates_registered": len(registered_templates),
        "student_faculty_mappings_imported": map_res["imported_count"],
        "templates": registered_templates,
    }
