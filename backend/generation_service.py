import csv
import json
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional
from zipfile import ZIP_DEFLATED, ZipFile

from backend.config import REQUIRED_HOURS, SETTING_FOLDER_NAMES, get_data_dir
from backend.database import (
    db_session,
    get_setting,
    normalize_student_name,
    row_to_dict,
    utc_now_iso,
)
from backend.template_engine import (
    convert_docx_to_pdf,
    format_long_date,
    generate_docx_from_template,
)


def compute_plan_letter_units(
    plan_id: str,
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Compute all deployment groups and their corresponding letter generation units
    for a plan, including Educational faculty splits, readiness status, blocking
    reasons, and draft/issued history.
    """
    with db_session(db_path) as conn:
        plan_row = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        if not plan_row:
            raise ValueError(f"Plan '{plan_id}' not found.")

        group_rows = conn.execute(
            "SELECT * FROM deployment_groups WHERE plan_id = ? ORDER BY setting, hte_code, start_date, end_date",
            (plan_id,),
        ).fetchall()

        rec_rows = conn.execute("SELECT * FROM recipients").fetchall()
        recipients_by_hte = {r["hte_code"]: row_to_dict(r) for r in rec_rows}

        fac_rows = conn.execute("SELECT * FROM faculty ORDER BY full_name_with_credentials").fetchall()
        faculty_by_id = {r["id"]: row_to_dict(r) for r in fac_rows}

        map_rows = conn.execute("SELECT * FROM student_faculty_mappings").fetchall()
        student_to_faculty = {r["normalized_student_name"]: r["faculty_id"] for r in map_rows}

        tpl_rows = conn.execute("SELECT * FROM templates WHERE is_active = 1").fetchall()
        templates_by_id = {r["id"]: row_to_dict(r) for r in tpl_rows}
        templates_by_key = {r["template_key"]: row_to_dict(r) for r in tpl_rows}

        issued_rows = conn.execute(
            """
            SELECT letter_unit_key, status, batch_id, id AS letter_id, created_at
            FROM batch_letters
            WHERE plan_id = ?
            ORDER BY created_at DESC
            """,
            (plan_id,),
        ).fetchall()

    latest_status_by_unit: Dict[str, Dict[str, Any]] = {}
    issued_units: set = set()
    for ir in issued_rows:
        uk = ir["letter_unit_key"]
        if uk not in latest_status_by_unit:
            latest_status_by_unit[uk] = dict(ir)
        if ir["status"] == "issued":
            issued_units.add(uk)

    letter_units: List[Dict[str, Any]] = []
    groups_summary: List[Dict[str, Any]] = []
    unmapped_educational_students: List[Dict[str, Any]] = []

    for gr in group_rows:
        g = row_to_dict(gr)
        setting = g["setting"]
        hte_code = g["hte_code"]
        start_date = g["start_date"]
        end_date = g["end_date"]
        roster = g["roster"] or []
        stages = g["rotation_stages"] or []
        req_hours = REQUIRED_HOURS.get(setting, 120)

        if setting == "Educational" and hte_code in ("Educational UMTC", "Educational Setting"):
            # Split roster by mapped faculty member while preserving validated roster order
            by_fac: Dict[str, List[Dict[str, Any]]] = {}
            unmapped_in_group: List[Dict[str, Any]] = []

            for stu in roster:
                norm_n = stu.get("normalized_name") or normalize_student_name(stu["student_name"])
                fac_id = student_to_faculty.get(norm_n)
                if not fac_id or fac_id not in faculty_by_id:
                    unmapped_in_group.append(stu)
                    unmapped_educational_students.append(
                        {
                            "group_id": g["id"],
                            "start_date": start_date,
                            "end_date": end_date,
                            "student_name": stu["student_name"],
                            "normalized_name": norm_n,
                        }
                    )
                else:
                    by_fac.setdefault(fac_id, []).append(stu)

            group_unit_ids: List[str] = []
            for fac_id, fac_profile in sorted(
                faculty_by_id.items(),
                key=lambda item: item[1]["full_name_with_credentials"],
            ):
                fac_roster = by_fac.get(fac_id, [])
                if not fac_roster:
                    continue

                unit_key = f"Educational:{hte_code}:{start_date}:{end_date}:{fac_id}"
                tpl = (
                    templates_by_id.get(fac_profile.get("template_id"))
                    or templates_by_key.get(f"Educational:{fac_id}")
                )

                blocking_reasons: List[str] = []
                if unmapped_in_group:
                    blocking_reasons.append(
                        f"{len(unmapped_in_group)} student(s) in this Educational deployment period lack a faculty supervisor mapping."
                    )
                if not fac_profile.get("full_name_with_credentials") or not fac_profile.get("salutation"):
                    blocking_reasons.append(f"Faculty profile '{fac_profile.get('full_name_with_credentials')}' is incomplete.")
                if not tpl or not Path(tpl["stored_template_path"]).is_file():
                    blocking_reasons.append(f"No verified reusable Word template found for faculty '{fac_profile.get('full_name_with_credentials')}'.")

                is_issued = unit_key in issued_units
                last_gen = latest_status_by_unit.get(unit_key)

                unit_obj = {
                    "unit_key": unit_key,
                    "group_id": g["id"],
                    "setting": "Educational",
                    "hte_code": hte_code,
                    "faculty_id": fac_id,
                    "faculty_name": fac_profile["full_name_with_credentials"],
                    "folder_name": fac_profile["folder_name"],
                    "display_target": f"Educational — {fac_profile['full_name_with_credentials']}",
                    "recipient_name": fac_profile["full_name_with_credentials"],
                    "recipient_title": fac_profile["title_line"],
                    "institution_name": fac_profile["institution_line"],
                    "salutation": fac_profile["salutation"],
                    "thru_count": 0,
                    "start_date": start_date,
                    "end_date": end_date,
                    "issue_date": format_long_date(start_date),
                    "rotation_stages": stages,
                    "student_count": len(fac_roster),
                    "required_hours": req_hours,
                    "roster_columns": tpl["roster_columns"] if tpl else fac_profile.get("roster_columns", 2),
                    "template_id": tpl["id"] if tpl else None,
                    "template_version": tpl["version"] if tpl else None,
                    "ready": len(blocking_reasons) == 0,
                    "blocking_reasons": blocking_reasons,
                    "is_issued": is_issued,
                    "generation_status": "issued" if is_issued else (last_gen["status"] if last_gen else "not_generated"),
                    "last_letter_id": last_gen["letter_id"] if last_gen else None,
                    "roster": fac_roster,
                }
                letter_units.append(unit_obj)
                group_unit_ids.append(unit_key)

            # If there are unmapped students and no mapped units or alongside mapped units, also surface an unmapped blocker unit if needed
            if unmapped_in_group and not group_unit_ids:
                unit_key = f"Educational:{hte_code}:{start_date}:{end_date}:UNMAPPED"
                letter_units.append(
                    {
                        "unit_key": unit_key,
                        "group_id": g["id"],
                        "setting": "Educational",
                        "hte_code": hte_code,
                        "faculty_id": None,
                        "faculty_name": "Unassigned Faculty Supervisor",
                        "folder_name": "UNASSIGNED",
                        "display_target": "Educational — Unassigned Faculty Supervisor",
                        "recipient_name": "",
                        "recipient_title": "",
                        "institution_name": "UM Tagum College",
                        "salutation": "",
                        "thru_count": 0,
                        "start_date": start_date,
                        "end_date": end_date,
                        "issue_date": format_long_date(start_date),
                        "rotation_stages": stages,
                        "student_count": len(unmapped_in_group),
                        "required_hours": req_hours,
                        "roster_columns": 2,
                        "template_id": None,
                        "template_version": None,
                        "ready": False,
                        "blocking_reasons": [
                            f"{len(unmapped_in_group)} student(s) in this Educational deployment group have no assigned faculty supervisor."
                        ],
                        "is_issued": False,
                        "generation_status": "blocked",
                        "last_letter_id": None,
                        "roster": unmapped_in_group,
                    }
                )

            groups_summary.append(
                {
                    **g,
                    "letter_unit_count": len(group_unit_ids),
                    "unmapped_count": len(unmapped_in_group),
                    "unmapped_students": [u["student_name"] for u in unmapped_in_group],
                }
            )
        else:
            unit_key = f"{setting}:{hte_code}:{start_date}:{end_date}:"
            rec = recipients_by_hte.get(hte_code)
            if not rec and hte_code == "Educational Assumpta":
                rec = recipients_by_hte.get("Counselling Assumpta")

            tpl = (
                (templates_by_id.get(rec.get("template_id")) if rec else None)
                or templates_by_key.get(f"{setting}:{hte_code}")
            )
            if not tpl and hte_code == "Educational Assumpta":
                tpl = templates_by_key.get("Counseling:Counselling Assumpta")

            if not tpl:
                # Setting-level fallback template (non-faculty) so newly added HTEs generate letters immediately
                for t in templates_by_key.values():
                    if (
                        t.get("setting") == setting
                        and not t.get("faculty_id")
                        and t.get("is_active", 1)
                        and Path(t.get("stored_template_path", "")).is_file()
                    ):
                        tpl = t
                        break

            if not tpl:
                # Agency-level fallback across settings (avoiding faculty supervisor templates)
                for t in templates_by_key.values():
                    if (
                        not t.get("faculty_id")
                        and t.get("is_active", 1)
                        and Path(t.get("stored_template_path", "")).is_file()
                    ):
                        tpl = t
                        break

            blocking_reasons = []
            if not rec:
                blocking_reasons.append(f"Missing recipient profile for institution '{hte_code}'.")
            else:
                if not rec.get("recipient_name"):
                    blocking_reasons.append(f"Recipient name is missing for '{hte_code}'.")
                if not rec.get("salutation"):
                    blocking_reasons.append(f"Salutation is missing for '{hte_code}'.")
            if not tpl or not Path(tpl["stored_template_path"]).is_file():
                blocking_reasons.append(f"No verified reusable Word template registered for '{hte_code}'.")

            is_issued = unit_key in issued_units
            last_gen = latest_status_by_unit.get(unit_key)
            thru_list = (rec.get("thru_entries") if rec else None) or []
            folder_val = rec["folder_name"] if rec else ("ASSUMPTA" if "Assumpta" in hte_code else hte_code)

            unit_obj = {
                "unit_key": unit_key,
                "group_id": g["id"],
                "setting": setting,
                "hte_code": hte_code,
                "faculty_id": None,
                "faculty_name": None,
                "folder_name": folder_val,
                "display_target": f"{hte_code} ({folder_val})" if folder_val != hte_code else hte_code,
                "recipient_name": rec["recipient_name"] if rec else "",
                "recipient_title": rec["recipient_title"] if rec else "",
                "institution_name": rec["institution_name"] if rec else "",
                "salutation": rec["salutation"] if rec else "",
                "thru_count": len(thru_list),
                "start_date": start_date,
                "end_date": end_date,
                "issue_date": format_long_date(start_date),
                "rotation_stages": stages,
                "student_count": len(roster),
                "required_hours": req_hours,
                "roster_columns": tpl["roster_columns"] if tpl else (rec.get("roster_columns", 2) if rec else 2),
                "template_id": tpl["id"] if tpl else None,
                "template_version": tpl["version"] if tpl else None,
                "ready": len(blocking_reasons) == 0,
                "blocking_reasons": blocking_reasons,
                "is_issued": is_issued,
                "generation_status": "issued" if is_issued else (last_gen["status"] if last_gen else "not_generated"),
                "last_letter_id": last_gen["letter_id"] if last_gen else None,
                "roster": roster,
            }
            letter_units.append(unit_obj)
            groups_summary.append(
                {
                    **g,
                    "letter_unit_count": 1,
                    "unmapped_count": 0,
                    "unmapped_students": [],
                }
            )

    ready_count = sum(1 for u in letter_units if u["ready"])
    blocked_count = sum(1 for u in letter_units if not u["ready"])
    issued_count = sum(1 for u in letter_units if u["is_issued"])

    return {
        "plan_id": plan_id,
        "group_count": len(groups_summary),
        "letter_unit_count": len(letter_units),
        "ready_unit_count": ready_count,
        "blocked_unit_count": blocked_count,
        "issued_unit_count": issued_count,
        "unmapped_educational_students": unmapped_educational_students,
        "groups": groups_summary,
        "letter_units": letter_units,
    }


def _resolve_profile_for_unit(unit: Dict[str, Any], conn: Any) -> Dict[str, Any]:
    if unit.get("faculty_id"):
        fac_row = conn.execute("SELECT * FROM faculty WHERE id = ?", (unit["faculty_id"],)).fetchone()
        if not fac_row:
            raise ValueError(f"Faculty profile '{unit['faculty_id']}' not found.")
        fac = row_to_dict(fac_row)
        return {
            "recipient_name": fac["full_name_with_credentials"],
            "recipient_title": fac["title_line"],
            "department_or_office": fac["department_line"],
            "institution_line": fac["institution_line"],
            "address_lines": [fac["institution_line"]] if fac.get("institution_line") else [],
            "thru_entries": [],
            "salutation": fac["salutation"],
            "greeting_line": "",
        }
    else:
        rec_row = conn.execute("SELECT * FROM recipients WHERE hte_code = ?", (unit["hte_code"],)).fetchone()
        if not rec_row and unit["hte_code"] == "Educational Assumpta":
            rec_row = conn.execute("SELECT * FROM recipients WHERE hte_code = 'Counselling Assumpta'").fetchone()
        if rec_row:
            rec = row_to_dict(rec_row)
            return {
                "recipient_name": rec["recipient_name"],
                "recipient_title": rec["recipient_title"],
                "department_or_office": rec["department_or_office"],
                "institution_line": rec["institution_name"],
                "address_lines": rec.get("address_lines") or [],
                "thru_entries": rec.get("thru_entries") or [],
                "salutation": rec["salutation"],
                "greeting_line": rec.get("greeting_line") or "",
            }
        elif unit["hte_code"] == "Educational Assumpta":
            return {
                "recipient_name": "Directress / Principal",
                "recipient_title": "Principal",
                "department_or_office": "Office of the Principal",
                "institution_line": "Assumpta School of Tagum",
                "address_lines": ["Tagum City"],
                "thru_entries": [],
                "salutation": "Dear Sister:",
                "greeting_line": "",
            }
        else:
            raise ValueError(f"Recipient profile for '{unit['hte_code']}' not found.")


def preview_single_letter_unit(
    plan_id: str,
    unit_key: str,
    render_pdf: bool = True,
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Generate an on-demand DOCX and local LibreOffice PDF preview for a single
    letter unit so the coordinator can verify exact formatting and pagination.
    """
    plan_units = compute_plan_letter_units(plan_id, db_path=db_path)
    unit = next((u for u in plan_units["letter_units"] if u["unit_key"] == unit_key), None)
    if not unit:
        raise ValueError(f"Letter unit '{unit_key}' not found in plan '{plan_id}'.")
    if not unit["ready"]:
        raise ValueError(f"Letter unit is blocked: {'; '.join(unit['blocking_reasons'])}")

    with db_session(db_path) as conn:
        tpl_row = conn.execute("SELECT * FROM templates WHERE id = ?", (unit["template_id"],)).fetchone()
        if not tpl_row:
            raise ValueError(f"Template '{unit['template_id']}' not found.")
        tpl = row_to_dict(tpl_row)
        profile = _resolve_profile_for_unit(unit, conn)

    data_dir = get_data_dir()
    safe_name = f"preview_{uuid.uuid5(uuid.NAMESPACE_DNS, f'{plan_id}:{unit_key}').hex[:12]}"
    preview_docx = data_dir / "previews" / f"{safe_name}.docx"
    preview_pdf = data_dir / "previews" / f"{safe_name}.pdf"

    roster_names = [r["student_name"] for r in unit["roster"]]
    gen_info = generate_docx_from_template(
        template_docx_path=Path(tpl["stored_template_path"]),
        output_docx_path=preview_docx,
        profile=profile,
        roster_names=roster_names,
        start_date_iso=unit["start_date"],
        end_date_iso=unit["end_date"],
        required_hours=unit["required_hours"],
    )

    pdf_path: Optional[Path] = None
    if render_pdf:
        custom_lo = get_setting("custom_soffice_path", None, db_path=db_path)
        pdf_path = convert_docx_to_pdf(preview_docx, preview_pdf, custom_soffice_path=custom_lo)

    return {
        "unit": unit,
        "profile": profile,
        "docx_path": str(preview_docx),
        "pdf_path": str(pdf_path) if pdf_path and pdf_path.is_file() else None,
        "pdf_available": bool(pdf_path and pdf_path.is_file()),
        "generated_info": gen_info,
    }


def generate_letter_batch(
    plan_id: str,
    selected_unit_keys: Optional[List[str]] = None,
    include_issued: bool = False,
    batch_label: Optional[str] = None,
    mark_as_issued: bool = False,
    render_pdfs: bool = False,
    notes: Optional[str] = None,
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Generate a batch of editable Word (.docx) endorsement letters from saved
    reusable templates, organized by setting and HTE/faculty folder, along with
    a Letter Index.csv and downloadable ZIP archive.
    """
    plan_units_data = compute_plan_letter_units(plan_id, db_path=db_path)
    all_units = plan_units_data["letter_units"]

    if selected_unit_keys is not None:
        selected_set = set(selected_unit_keys)
        candidate_units = [u for u in all_units if u["unit_key"] in selected_set]
    else:
        candidate_units = list(all_units)

    if not include_issued:
        candidate_units = [u for u in candidate_units if not u["is_issued"]]

    blocked = [u for u in candidate_units if not u["ready"]]
    if blocked:
        reasons = "; ".join(f"{b['display_target']} ({b['start_date']}): {', '.join(b['blocking_reasons'])}" for b in blocked[:5])
        raise ValueError(f"Cannot generate letters for blocked deployment group(s): {reasons}")

    if not candidate_units:
        raise ValueError(
            "No eligible deployment groups selected for generation (already-issued groups are excluded unless 'Include issued' is enabled)."
        )

    now = utc_now_iso()
    batch_id = f"batch_{now[:10].replace('-', '')}_{uuid.uuid4().hex[:8]}"
    status_str = "issued" if mark_as_issued else "draft"

    data_dir = get_data_dir()
    batch_dir = data_dir / "batches" / batch_id
    letters_root = batch_dir / "letters"
    letters_root.mkdir(parents=True, exist_ok=True)

    custom_lo = get_setting("custom_soffice_path", None, db_path=db_path)
    created_letters: List[Dict[str, Any]] = []
    total_student_deployments = 0

    with db_session(db_path) as conn:
        plan_row = conn.execute("SELECT plan_label FROM plans WHERE id = ?", (plan_id,)).fetchone()
        plan_label = plan_row["plan_label"] if plan_row else plan_id
        effective_batch_label = batch_label or f"{plan_label} ({len(candidate_units)} letters)"

        conn.execute(
            """
            INSERT INTO generation_batches (
                id, plan_id, plan_label, batch_label, status,
                letter_count, student_deployment_count, output_dir,
                zip_path, index_csv_path, created_at, issued_at, notes
            ) VALUES (?, ?, ?, ?, ?, 0, 0, ?, NULL, NULL, ?, ?, ?)
            """,
            (
                batch_id,
                plan_id,
                plan_label,
                effective_batch_label,
                status_str,
                str(batch_dir),
                now,
                now if mark_as_issued else None,
                notes or "",
            ),
        )

        for unit in candidate_units:
            tpl_row = conn.execute("SELECT * FROM templates WHERE id = ?", (unit["template_id"],)).fetchone()
            tpl = row_to_dict(tpl_row)
            profile = _resolve_profile_for_unit(unit, conn)

            setting_folder = SETTING_FOLDER_NAMES.get(unit["setting"], f"{unit['setting'].upper()} SETTINGS")
            sub_folder = unit["folder_name"]
            filename = f"{sub_folder} - {unit['start_date']} to {unit['end_date']} - Endorsement.docx"
            rel_docx = Path(setting_folder) / sub_folder / filename
            abs_docx = letters_root / rel_docx

            roster_names = [r["student_name"] for r in unit["roster"]]
            generate_docx_from_template(
                template_docx_path=Path(tpl["stored_template_path"]),
                output_docx_path=abs_docx,
                profile=profile,
                roster_names=roster_names,
                start_date_iso=unit["start_date"],
                end_date_iso=unit["end_date"],
                required_hours=unit["required_hours"],
            )

            abs_pdf: Optional[Path] = None
            if render_pdfs:
                abs_pdf = convert_docx_to_pdf(
                    abs_docx,
                    abs_docx.with_suffix(".pdf"),
                    custom_soffice_path=custom_lo,
                )

            letter_id = f"ltr_{uuid.uuid4().hex[:10]}"
            issue_date_str = format_long_date(unit["start_date"])
            total_student_deployments += len(roster_names)

            conn.execute(
                """
                INSERT INTO batch_letters (
                    id, batch_id, plan_id, group_id, letter_unit_key,
                    setting, hte_code, faculty_id, faculty_name,
                    recipient_name, recipient_title, institution_name,
                    start_date, end_date, issue_date, student_count,
                    required_hours, roster_columns, template_id, template_version,
                    relative_docx_path, docx_path, pdf_path, status,
                    roster_json, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    letter_id,
                    batch_id,
                    plan_id,
                    unit["group_id"],
                    unit["unit_key"],
                    unit["setting"],
                    unit["hte_code"],
                    unit["faculty_id"],
                    unit["faculty_name"],
                    profile["recipient_name"],
                    profile["recipient_title"] or "",
                    profile["institution_line"] or "",
                    unit["start_date"],
                    unit["end_date"],
                    issue_date_str,
                    len(roster_names),
                    unit["required_hours"],
                    unit["roster_columns"],
                    tpl["id"],
                    tpl["version"],
                    str(rel_docx).replace("\\", "/"),
                    str(abs_docx),
                    str(abs_pdf) if abs_pdf and abs_pdf.is_file() else None,
                    status_str,
                    json.dumps(unit["roster"]),
                    now,
                ),
            )

            created_letters.append(
                {
                    "id": letter_id,
                    "setting": unit["setting"],
                    "hte_or_faculty": unit["faculty_name"] or unit["hte_code"],
                    "rotation_stages": ",".join(str(s) for s in unit["rotation_stages"]),
                    "start_date": unit["start_date"],
                    "end_date": unit["end_date"],
                    "issue_date": issue_date_str,
                    "student_count": len(roster_names),
                    "required_hours": unit["required_hours"],
                    "status": status_str,
                    "relative_docx_path": str(rel_docx).replace("\\", "/"),
                    "docx_path": str(abs_docx),
                }
            )

        # Write Letter Index.csv
        index_csv_path = letters_root / "Letter Index.csv"
        with index_csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(
                [
                    "Setting",
                    "HTE or Faculty",
                    "Rotation Stages",
                    "Start Date",
                    "End Date",
                    "Issue Date",
                    "Intern Count",
                    "Required Hours",
                    "Status",
                    "Letter File",
                ]
            )
            for item in created_letters:
                writer.writerow(
                    [
                        item["setting"],
                        item["hte_or_faculty"],
                        item["rotation_stages"],
                        item["start_date"],
                        item["end_date"],
                        item["issue_date"],
                        item["student_count"],
                        item["required_hours"],
                        item["status"],
                        item["relative_docx_path"],
                    ]
                )

        # Build ZIP archive containing all generated folders + Letter Index.csv
        zip_path = batch_dir / f"{batch_id}_Endorsement_Letters.zip"
        with ZipFile(zip_path, "w", ZIP_DEFLATED) as zf:
            for file_p in sorted(letters_root.rglob("*")):
                if file_p.is_file():
                    arcname = str(file_p.relative_to(letters_root)).replace("\\", "/")
                    zf.write(file_p, arcname)

        conn.execute(
            """
            UPDATE generation_batches
            SET letter_count = ?, student_deployment_count = ?, zip_path = ?, index_csv_path = ?
            WHERE id = ?
            """,
            (
                len(created_letters),
                total_student_deployments,
                str(zip_path),
                str(index_csv_path),
                batch_id,
            ),
        )

        batch_row = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
        return {
            **row_to_dict(batch_row),
            "letters": created_letters,
        }
