import hashlib
import json
import shutil
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from backend.config import (
    APP_NAME,
    APP_VERSION,
    REQUIRED_HOURS,
    detect_renderer_status,
    get_bundled_seed_dir,
    get_data_dir,
    get_db_path,
    get_resource_root,
)
from backend.database import (
    db_session,
    get_setting,
    init_db,
    normalize_student_name,
    row_to_dict,
    set_setting,
    utc_now_iso,
)
from backend.generation_service import (
    compute_plan_letter_units,
    generate_letter_batch,
    preview_single_letter_unit,
)
from backend.setup_service import (
    bootstrap_from_approved_reference_directory,
    import_student_faculty_mappings_from_dict,
    register_reference_docx_as_template,
    slugify_id,
)
from backend.seed_service import import_seed_if_needed
from backend.template_engine import convert_docx_to_pdf
from backend.validator import WorkbookValidationError, validate_deployment_workbook


app = FastAPI(
    title=APP_NAME,
    version=APP_VERSION,
    description="Local, private Windows web application for validating psychology internship deployment workbooks and generating Word/PDF endorsement letters from reusable templates.",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://127.0.0.1:5173", "http://localhost:5173", "http://127.0.0.1:8000", "http://localhost:8000"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.on_event("startup")
def on_startup() -> None:
    get_data_dir()
    init_db()
    # Portable build only: load bundled templates + HTE/faculty profiles on first launch.
    import_seed_if_needed(get_bundled_seed_dir())


# ---------------------------------------------------------------------------
# Request / Response Models
# ---------------------------------------------------------------------------

class ActivatePlanRequest(BaseModel):
    acknowledged: bool = Field(..., description="Coordinator must explicitly acknowledge validation findings before activation.")
    acknowledged_by: Optional[str] = Field(default="Internship Coordinator")
    plan_label: Optional[str] = None


class ImportWorkbookPathRequest(BaseModel):
    workbook_path: str
    plan_label: Optional[str] = None


class PreviewUnitRequest(BaseModel):
    unit_key: str
    render_pdf: bool = True


class GenerateBatchRequest(BaseModel):
    selected_unit_keys: Optional[List[str]] = None
    include_issued: bool = False
    batch_label: Optional[str] = None
    mark_as_issued: bool = False
    render_pdfs: bool = False
    notes: Optional[str] = None


class UpdateBatchStatusRequest(BaseModel):
    status: str  # 'draft' | 'issued'


class ThruEntryModel(BaseModel):
    name: str
    title: str = ""
    department: str = ""
    extra_lines: List[str] = Field(default_factory=list)


class RecipientUpsertRequest(BaseModel):
    setting: str
    hte_code: str
    folder_name: str
    institution_name: str
    recipient_name: str
    recipient_title: str
    department_or_office: str = ""
    address_lines: List[str] = Field(default_factory=list)
    thru_entries: List[ThruEntryModel] = Field(default_factory=list)
    salutation: str
    greeting_line: str = ""
    roster_columns: int = 2


class FacultyUpsertRequest(BaseModel):
    full_name_with_credentials: str
    folder_name: str
    title_line: str = "Subject Teacher"
    department_line: str = "Department of Arts and Sciences Education"
    institution_line: str = "UM Tagum College"
    salutation: str
    roster_columns: int = 2


class StudentFacultyMappingItem(BaseModel):
    student_name: str
    faculty_id: str


class BulkStudentFacultyMappingRequest(BaseModel):
    mappings: List[StudentFacultyMappingItem]
    source_note: str = "Updated by coordinator"


class BootstrapSetupRequest(BaseModel):
    letters_root_dir: Optional[str] = None
    faculty_json_path: Optional[str] = None


class UpdateSettingsRequest(BaseModel):
    custom_soffice_path: Optional[str] = None
    coordinator_name: Optional[str] = None
    coordinator_title: Optional[str] = None
    dean_name: Optional[str] = None
    dean_title: Optional[str] = None


# ---------------------------------------------------------------------------
# Helper: Save & Store Validated Plan
# ---------------------------------------------------------------------------

def _get_active_or_latest_plan_for_diff(conn: Any) -> Optional[Dict[str, Any]]:
    row = conn.execute(
        "SELECT * FROM plans WHERE status = 'active' ORDER BY created_at DESC LIMIT 1"
    ).fetchone()
    if not row:
        row = conn.execute(
            "SELECT * FROM plans ORDER BY created_at DESC LIMIT 1"
        ).fetchone()
    if not row:
        return None
    p = row_to_dict(row)
    a_rows = conn.execute("SELECT * FROM plan_assignments WHERE plan_id = ?", (p["id"],)).fetchall()
    g_rows = conn.execute("SELECT * FROM deployment_groups WHERE plan_id = ?", (p["id"],)).fetchall()
    p["assignments"] = [dict(r) for r in a_rows]
    p["deployment_groups"] = [row_to_dict(r) for r in g_rows]
    return p


def _persist_validated_workbook(
    temp_or_source_path: Path,
    original_filename: str,
    custom_plan_label: Optional[str] = None,
) -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        prev_plan = _get_active_or_latest_plan_for_diff(conn)

    val_result = validate_deployment_workbook(
        workbook_path=temp_or_source_path,
        source_filename=original_filename,
        previous_plan_data=prev_plan,
    )

    now = utc_now_iso()
    plan_id = f"plan_{now[:10].replace('-', '')}_{uuid.uuid4().hex[:8]}"
    data_dir = get_data_dir()
    stored_wb_path = data_dir / "workbooks" / f"{plan_id}_{Path(original_filename).name}"
    shutil.copy2(temp_or_source_path, stored_wb_path)

    effective_label = (custom_plan_label or "").strip() or val_result["plan_label"]
    initial_status = "blocked" if val_result["blocking_count"] > 0 else "pending_review"

    with db_session() as conn:
        conn.execute(
            """
            INSERT INTO plans (
                id, plan_label, source_filename, stored_workbook_path, file_hash,
                coverage_start, coverage_end, student_count, assignment_count, group_count,
                blocking_count, warning_count, info_count, status,
                acknowledged_by, acknowledged_at,
                findings_json, narrative_rules_json, diff_json, sheet_summary_json, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, NULL, ?, ?, ?, ?, ?)
            """,
            (
                plan_id,
                effective_label,
                original_filename,
                str(stored_wb_path),
                val_result["file_hash"],
                val_result["coverage_start"],
                val_result["coverage_end"],
                val_result["student_count"],
                val_result["assignment_count"],
                val_result["group_count"],
                val_result["blocking_count"],
                val_result["warning_count"],
                val_result["info_count"],
                initial_status,
                json.dumps(val_result["findings"]),
                json.dumps(val_result["narrative_rules"]),
                json.dumps(val_result["diff"]),
                json.dumps(val_result["sheet_summary"]),
                now,
            ),
        )

        for a in val_result["assignments"]:
            conn.execute(
                """
                INSERT INTO plan_assignments (
                    plan_id, student_no, student_name, normalized_name,
                    rotation_stage, setting, hte_code, start_date, end_date, plotting_order
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    plan_id,
                    a["student_no"],
                    a["student_name"],
                    a["normalized_name"],
                    a["rotation_stage"],
                    a["setting"],
                    a["hte_code"],
                    a["start_date"],
                    a["end_date"],
                    a["plotting_order"],
                ),
            )

        for g in val_result["deployment_groups"]:
            gid = f"{plan_id}:{g['setting']}:{g['hte_code']}:{g['start_date']}:{g['end_date']}"
            conn.execute(
                """
                INSERT INTO deployment_groups (
                    id, plan_id, setting, hte_code, start_date, end_date,
                    rotation_stages_json, student_count, capacity, roster_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    gid,
                    plan_id,
                    g["setting"],
                    g["hte_code"],
                    g["start_date"],
                    g["end_date"],
                    json.dumps(g["rotation_stages"]),
                    g["student_count"],
                    g["capacity"],
                    json.dumps(g["roster"]),
                ),
            )

        row = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        return row_to_dict(row)


# ---------------------------------------------------------------------------
# 1. Overview & System Status
# ---------------------------------------------------------------------------

@app.get("/api/overview")
def get_overview() -> Dict[str, Any]:
    init_db()
    custom_lo = get_setting("custom_soffice_path", None)
    renderer = detect_renderer_status(custom_lo)

    with db_session() as conn:
        active_plan_row = conn.execute(
            "SELECT * FROM plans WHERE status = 'active' ORDER BY created_at DESC LIMIT 1"
        ).fetchone()
        pending_plan_row = conn.execute(
            "SELECT * FROM plans WHERE status IN ('pending_review', 'blocked') ORDER BY created_at DESC LIMIT 1"
        ).fetchone()
        plan_count = conn.execute("SELECT COUNT(*) AS c FROM plans").fetchone()["c"]
        rec_count = conn.execute("SELECT COUNT(*) AS c FROM recipients WHERE setting != 'Educational'").fetchone()["c"]
        fac_count = conn.execute("SELECT COUNT(*) AS c FROM faculty").fetchone()["c"]
        map_count = conn.execute("SELECT COUNT(*) AS c FROM student_faculty_mappings").fetchone()["c"]

        tpl_rows = conn.execute("SELECT setting, COUNT(*) AS c FROM templates WHERE is_active = 1 GROUP BY setting").fetchall()
        tpl_by_setting = {r["setting"]: r["c"] for r in tpl_rows}
        total_active_tpl = sum(tpl_by_setting.values())

        batch_rows = conn.execute(
            "SELECT * FROM generation_batches ORDER BY created_at DESC LIMIT 5"
        ).fetchall()
        draft_batches = conn.execute("SELECT COUNT(*) AS c FROM generation_batches WHERE status = 'draft'").fetchone()["c"]
        issued_batches = conn.execute("SELECT COUNT(*) AS c FROM generation_batches WHERE status = 'issued'").fetchone()["c"]

    active_plan = row_to_dict(active_plan_row)
    pending_plan = row_to_dict(pending_plan_row)

    readiness = None
    if active_plan:
        units_info = compute_plan_letter_units(active_plan["id"])
        readiness = {
            "group_count": units_info["group_count"],
            "letter_unit_count": units_info["letter_unit_count"],
            "ready_unit_count": units_info["ready_unit_count"],
            "blocked_unit_count": units_info["blocked_unit_count"],
            "issued_unit_count": units_info["issued_unit_count"],
            "unmapped_educational_count": len(units_info["unmapped_educational_students"]),
        }

    return {
        "app_name": APP_NAME,
        "app_version": APP_VERSION,
        "data_dir": str(get_data_dir()),
        "db_path": str(get_db_path()),
        "active_plan": active_plan,
        "latest_pending_plan": pending_plan,
        "plan_count": plan_count,
        "readiness": readiness,
        "templates_summary": {
            "total_active": total_active_tpl,
            "by_setting": tpl_by_setting,
            "setup_complete": total_active_tpl >= 23,
        },
        "profiles_summary": {
            "recipients_count": rec_count,
            "faculty_count": fac_count,
            "student_mappings_count": map_count,
        },
        "batches_summary": {
            "draft_count": draft_batches,
            "issued_count": issued_batches,
            "recent_batches": [row_to_dict(b) for b in batch_rows],
        },
        "renderer": renderer,
        "required_hours": REQUIRED_HOURS,
    }


# ---------------------------------------------------------------------------
# 2. Deployment Plan Import, Validation, Review & Activation
# ---------------------------------------------------------------------------

@app.get("/api/plans")
def list_plans() -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        rows = conn.execute("SELECT * FROM plans ORDER BY created_at DESC").fetchall()
    return {"plans": [row_to_dict(r) for r in rows]}


@app.get("/api/plans/{plan_id}")
def get_plan_detail(plan_id: str) -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        row = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail=f"Plan '{plan_id}' not found.")
        plan = row_to_dict(row)
        groups = conn.execute(
            "SELECT * FROM deployment_groups WHERE plan_id = ? ORDER BY setting, hte_code, start_date, end_date",
            (plan_id,),
        ).fetchall()
        plan["deployment_groups"] = [row_to_dict(g) for g in groups]
    return plan


@app.post("/api/plans/upload")
async def upload_plan_workbook(
    file: UploadFile = File(...),
    plan_label: Optional[str] = Form(default=None),
) -> Dict[str, Any]:
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Please upload a valid Excel (.xlsx) deployment workbook.")

    data_dir = get_data_dir()
    temp_path = data_dir / "workbooks" / f"upload_{uuid.uuid4().hex[:10]}.xlsx"
    try:
        content = await file.read()
        temp_path.write_bytes(content)
        plan = _persist_validated_workbook(temp_path, file.filename, plan_label)
        return plan
    except WorkbookValidationError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)


@app.post("/api/plans/import-path")
def import_plan_from_path(req: ImportWorkbookPathRequest) -> Dict[str, Any]:
    src = Path(req.workbook_path)
    if not src.is_file():
        raise HTTPException(status_code=404, detail=f"Workbook file not found at '{req.workbook_path}'.")
    try:
        return _persist_validated_workbook(src, src.name, req.plan_label)
    except WorkbookValidationError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/plans/{plan_id}/activate")
def activate_plan(plan_id: str, req: ActivatePlanRequest) -> Dict[str, Any]:
    init_db()
    if not req.acknowledged:
        raise HTTPException(
            status_code=400,
            detail="You must acknowledge the validation review before activating a deployment plan.",
        )

    with db_session() as conn:
        row = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail=f"Plan '{plan_id}' not found.")
        if row["blocking_count"] > 0:
            raise HTTPException(
                status_code=400,
                detail=f"Cannot activate plan '{row['plan_label']}' because it has {row['blocking_count']} unresolved blocking validation error(s).",
            )

        now = utc_now_iso()
        conn.execute("UPDATE plans SET status = 'archived' WHERE status = 'active' AND id != ?", (plan_id,))
        new_label = (req.plan_label or "").strip() or row["plan_label"]
        conn.execute(
            """
            UPDATE plans
            SET status = 'active', plan_label = ?, acknowledged_by = ?, acknowledged_at = ?
            WHERE id = ?
            """,
            (new_label, req.acknowledged_by or "Coordinator", now, plan_id),
        )
        updated = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        return row_to_dict(updated)


@app.delete("/api/plans/{plan_id}")
def delete_plan(plan_id: str) -> Dict[str, Any]:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM plans WHERE id = ?", (plan_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Plan not found.")
        conn.execute("DELETE FROM plans WHERE id = ?", (plan_id,))
    return {"deleted": plan_id}


# ---------------------------------------------------------------------------
# 3. Letter Units, Previews & Batch Generation
# ---------------------------------------------------------------------------

@app.get("/api/plans/{plan_id}/letter-units")
def get_plan_letter_units(plan_id: str) -> Dict[str, Any]:
    try:
        return compute_plan_letter_units(plan_id)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/plans/{plan_id}/preview")
def create_letter_unit_preview(plan_id: str, req: PreviewUnitRequest) -> Dict[str, Any]:
    try:
        res = preview_single_letter_unit(
            plan_id=plan_id,
            unit_key=req.unit_key,
            render_pdf=req.render_pdf,
        )
        docx_name = Path(res["docx_path"]).name
        pdf_name = Path(res["pdf_path"]).name if res.get("pdf_path") else None
        return {
            **res,
            "docx_url": f"/api/previews/{docx_name}",
            "pdf_url": f"/api/previews/{pdf_name}" if pdf_name else None,
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/previews/{filename}")
def serve_preview_file(filename: str) -> FileResponse:
    safe_name = Path(filename).name
    target = get_data_dir() / "previews" / safe_name
    if not target.is_file():
        raise HTTPException(status_code=404, detail="Preview file not found.")
    media_type = "application/pdf" if safe_name.lower().endswith(".pdf") else (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    return FileResponse(
        target,
        media_type=media_type,
        filename=safe_name,
        content_disposition_type="inline" if media_type == "application/pdf" else "attachment",
    )


@app.post("/api/plans/{plan_id}/generate-batch")
def generate_batch_endpoint(plan_id: str, req: GenerateBatchRequest) -> Dict[str, Any]:
    try:
        return generate_letter_batch(
            plan_id=plan_id,
            selected_unit_keys=req.selected_unit_keys,
            include_issued=req.include_issued,
            batch_label=req.batch_label,
            mark_as_issued=req.mark_as_issued,
            render_pdfs=req.render_pdfs,
            notes=req.notes,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


# ---------------------------------------------------------------------------
# 4. Generation History & Batch Lifecycle
# ---------------------------------------------------------------------------

@app.get("/api/batches")
def list_batches(plan_id: Optional[str] = None) -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        if plan_id:
            rows = conn.execute(
                "SELECT * FROM generation_batches WHERE plan_id = ? ORDER BY created_at DESC",
                (plan_id,),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM generation_batches ORDER BY created_at DESC").fetchall()
    return {"batches": [row_to_dict(r) for r in rows]}


@app.get("/api/batches/{batch_id}")
def get_batch_detail(batch_id: str) -> Dict[str, Any]:
    with db_session() as conn:
        b_row = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
        if not b_row:
            raise HTTPException(status_code=404, detail="Batch not found.")
        l_rows = conn.execute(
            "SELECT * FROM batch_letters WHERE batch_id = ? ORDER BY setting, hte_code, faculty_name, start_date",
            (batch_id,),
        ).fetchall()
    batch = row_to_dict(b_row)
    batch["letters"] = [row_to_dict(r) for r in l_rows]
    return batch


@app.post("/api/batches/{batch_id}/status")
def update_batch_status(batch_id: str, req: UpdateBatchStatusRequest) -> Dict[str, Any]:
    if req.status not in ("draft", "issued"):
        raise HTTPException(status_code=400, detail="Status must be 'draft' or 'issued'.")
    now = utc_now_iso()
    with db_session() as conn:
        b_row = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
        if not b_row:
            raise HTTPException(status_code=404, detail="Batch not found.")
        conn.execute(
            "UPDATE generation_batches SET status = ?, issued_at = ? WHERE id = ?",
            (req.status, now if req.status == "issued" else None, batch_id),
        )
        conn.execute(
            "UPDATE batch_letters SET status = ? WHERE batch_id = ?",
            (req.status, batch_id),
        )
        updated = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
    return row_to_dict(updated)


@app.get("/api/batches/{batch_id}/download-zip")
def download_batch_zip(batch_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
        if not row or not row["zip_path"]:
            raise HTTPException(status_code=404, detail="Batch ZIP archive not found.")
    zp = Path(row["zip_path"])
    if not zp.is_file():
        raise HTTPException(status_code=404, detail="Batch ZIP file missing from disk.")
    return FileResponse(zp, media_type="application/zip", filename=zp.name)


@app.get("/api/batches/{batch_id}/download-csv")
def download_batch_csv(batch_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM generation_batches WHERE id = ?", (batch_id,)).fetchone()
        if not row or not row["index_csv_path"]:
            raise HTTPException(status_code=404, detail="Batch Letter Index CSV not found.")
    cp = Path(row["index_csv_path"])
    if not cp.is_file():
        raise HTTPException(status_code=404, detail="Letter Index CSV missing from disk.")
    return FileResponse(cp, media_type="text/csv", filename=f"{batch_id}_Letter_Index.csv")


@app.get("/api/letters/{letter_id}/docx")
def download_letter_docx(letter_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM batch_letters WHERE id = ?", (letter_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Letter record not found.")
    dp = Path(row["docx_path"])
    if not dp.is_file():
        raise HTTPException(status_code=404, detail="Generated DOCX file missing from disk.")
    return FileResponse(
        dp,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=dp.name,
    )


@app.get("/api/letters/{letter_id}/pdf")
def view_or_download_letter_pdf(letter_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM batch_letters WHERE id = ?", (letter_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Letter record not found.")
        dp = Path(row["docx_path"])
        existing_pdf = Path(row["pdf_path"]) if row["pdf_path"] else None

    if not dp.is_file():
        raise HTTPException(status_code=404, detail="Generated DOCX file missing from disk.")

    if not existing_pdf or not existing_pdf.is_file():
        custom_lo = get_setting("custom_soffice_path", None)
        existing_pdf = convert_docx_to_pdf(dp, dp.with_suffix(".pdf"), custom_soffice_path=custom_lo)
        if not existing_pdf or not existing_pdf.is_file():
            raise HTTPException(
                status_code=503,
                detail="Local LibreOffice PDF renderer could not convert this document. Check Settings -> Local PDF Renderer.",
            )
        with db_session() as conn:
            conn.execute("UPDATE batch_letters SET pdf_path = ? WHERE id = ?", (str(existing_pdf), letter_id))

    return FileResponse(
        existing_pdf,
        media_type="application/pdf",
        filename=existing_pdf.name,
        content_disposition_type="inline",
    )


# ---------------------------------------------------------------------------
# 5. Recipients, Faculty Profiles & Student-Faculty Mappings
# ---------------------------------------------------------------------------

@app.get("/api/recipients")
def list_recipients() -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        rows = conn.execute(
            "SELECT * FROM recipients WHERE setting != 'Educational' ORDER BY setting, hte_code"
        ).fetchall()
    return {"recipients": [row_to_dict(r) for r in rows]}


@app.post("/api/recipients")
def upsert_recipient(req: RecipientUpsertRequest) -> Dict[str, Any]:
    rec_id = f"rec_{slugify_id(req.hte_code)}"
    req_hours = REQUIRED_HOURS.get(req.setting, 120)
    now = utc_now_iso()
    thru_json = json.dumps([t.model_dump() for t in req.thru_entries])
    addr_json = json.dumps(req.address_lines)

    with db_session() as conn:
        existing = conn.execute("SELECT * FROM recipients WHERE hte_code = ?", (req.hte_code,)).fetchone()
        tpl_id = existing["template_id"] if existing else None
        duties = existing["duties_variant"] if existing else ""

        conn.execute(
            """
            INSERT INTO recipients (
                id, setting, hte_code, folder_name, institution_name,
                recipient_name, recipient_title, department_or_office,
                address_lines_json, thru_entries_json, salutation, greeting_line,
                roster_columns, required_hours, duties_variant, template_id, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(hte_code) DO UPDATE SET
                setting = excluded.setting,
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
                updated_at = excluded.updated_at
            """,
            (
                rec_id,
                req.setting,
                req.hte_code,
                req.folder_name,
                req.institution_name,
                req.recipient_name,
                req.recipient_title,
                req.department_or_office,
                addr_json,
                thru_json,
                req.salutation,
                req.greeting_line,
                req.roster_columns,
                req_hours,
                duties,
                tpl_id,
                now,
            ),
        )
        updated = conn.execute("SELECT * FROM recipients WHERE hte_code = ?", (req.hte_code,)).fetchone()
    return row_to_dict(updated)


@app.get("/api/faculty")
def list_faculty() -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        rows = conn.execute("SELECT * FROM faculty ORDER BY full_name_with_credentials").fetchall()
        counts = conn.execute(
            "SELECT faculty_id, COUNT(*) AS c FROM student_faculty_mappings GROUP BY faculty_id"
        ).fetchall()
    count_map = {r["faculty_id"]: r["c"] for r in counts}
    faculty_list = []
    for r in rows:
        d = row_to_dict(r)
        d["mapped_student_count"] = count_map.get(d["id"], 0)
        faculty_list.append(d)
    return {"faculty": faculty_list}


@app.post("/api/faculty")
def upsert_faculty(req: FacultyUpsertRequest) -> Dict[str, Any]:
    fac_id = f"fac_{slugify_id(req.full_name_with_credentials.split(',')[0])}"
    now = utc_now_iso()
    with db_session() as conn:
        existing = conn.execute("SELECT * FROM faculty WHERE id = ?", (fac_id,)).fetchone()
        tpl_id = existing["template_id"] if existing else None

        conn.execute(
            """
            INSERT INTO faculty (
                id, full_name_with_credentials, folder_name, title_line,
                department_line, institution_line, salutation,
                roster_columns, required_hours, template_id, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 60, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                full_name_with_credentials = excluded.full_name_with_credentials,
                folder_name = excluded.folder_name,
                title_line = excluded.title_line,
                department_line = excluded.department_line,
                institution_line = excluded.institution_line,
                salutation = excluded.salutation,
                roster_columns = excluded.roster_columns,
                updated_at = excluded.updated_at
            """,
            (
                fac_id,
                req.full_name_with_credentials,
                req.folder_name,
                req.title_line,
                req.department_line,
                req.institution_line,
                req.salutation,
                req.roster_columns,
                tpl_id,
                now,
            ),
        )
        updated = conn.execute("SELECT * FROM faculty WHERE id = ?", (fac_id,)).fetchone()
    return row_to_dict(updated)


@app.get("/api/student-faculty-mappings")
def get_student_faculty_mappings(plan_id: Optional[str] = None) -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        if not plan_id:
            active_row = conn.execute(
                "SELECT id FROM plans WHERE status = 'active' ORDER BY created_at DESC LIMIT 1"
            ).fetchone()
            plan_id = active_row["id"] if active_row else None

        map_rows = conn.execute(
            """
            SELECT m.*, f.full_name_with_credentials AS faculty_name
            FROM student_faculty_mappings m
            LEFT JOIN faculty f ON m.faculty_id = f.id
            ORDER BY m.display_student_name
            """
        ).fetchall()

        unmapped: List[Dict[str, Any]] = []
        plan_students: List[Dict[str, Any]] = []
        if plan_id:
            stu_rows = conn.execute(
                """
                SELECT DISTINCT student_no, student_name, normalized_name, start_date, end_date
                FROM plan_assignments
                WHERE plan_id = ? AND setting = 'Educational'
                ORDER BY student_name
                """,
                (plan_id,),
            ).fetchall()
            mapped_lookup = {r["normalized_student_name"]: dict(r) for r in map_rows}
            for sr in stu_rows:
                m_entry = mapped_lookup.get(sr["normalized_name"])
                item = {
                    "student_no": sr["student_no"],
                    "student_name": sr["student_name"],
                    "normalized_name": sr["normalized_name"],
                    "start_date": sr["start_date"],
                    "end_date": sr["end_date"],
                    "faculty_id": m_entry["faculty_id"] if m_entry else None,
                    "faculty_name": m_entry["faculty_name"] if m_entry else None,
                }
                plan_students.append(item)
                if not m_entry:
                    unmapped.append(item)

    return {
        "plan_id": plan_id,
        "total_mappings": len(map_rows),
        "unmapped_count": len(unmapped),
        "unmapped_students": unmapped,
        "plan_educational_students": plan_students,
        "all_mappings": [dict(r) for r in map_rows],
    }


@app.post("/api/student-faculty-mappings")
def update_student_faculty_mappings(req: BulkStudentFacultyMappingRequest) -> Dict[str, Any]:
    now = utc_now_iso()
    updated_count = 0
    with db_session() as conn:
        for item in req.mappings:
            norm_s = normalize_student_name(item.student_name)
            if not norm_s or not item.faculty_id:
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
                (norm_s, item.student_name.strip(), item.faculty_id, req.source_note, now),
            )
            updated_count += 1
    return {"updated_count": updated_count}


# ---------------------------------------------------------------------------
# 6. Reusable DOCX Templates & One-Time Setup
# ---------------------------------------------------------------------------

@app.get("/api/templates")
def list_templates(include_inactive: bool = False) -> Dict[str, Any]:
    init_db()
    with db_session() as conn:
        if include_inactive:
            rows = conn.execute(
                "SELECT * FROM templates ORDER BY setting, template_key, version DESC"
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM templates WHERE is_active = 1 ORDER BY setting, template_key"
            ).fetchall()
    return {"templates": [row_to_dict(r) for r in rows]}


@app.post("/api/templates/bootstrap")
def bootstrap_templates_endpoint(req: BootstrapSetupRequest) -> Dict[str, Any]:
    init_db()
    try:
        letters_dir = Path(req.letters_root_dir) if req.letters_root_dir else None
        fac_json = Path(req.faculty_json_path) if req.faculty_json_path else None
        return bootstrap_from_approved_reference_directory(
            letters_root_dir=letters_dir,
            faculty_json_path=fac_json,
        )
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/templates/upload-reference")
async def upload_reference_template_docx(
    file: UploadFile = File(...),
    setting: str = Form(...),
    hte_code: Optional[str] = Form(default=None),
    faculty_id: Optional[str] = Form(default=None),
    faculty_full_name: Optional[str] = Form(default=None),
    folder_name: Optional[str] = Form(default=None),
) -> Dict[str, Any]:
    if not file.filename or not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Please upload an approved Word (.docx) endorsement letter.")

    data_dir = get_data_dir()
    temp_docx = data_dir / "templates" / f"ref_upload_{uuid.uuid4().hex[:8]}.docx"
    try:
        temp_docx.write_bytes(await file.read())
        tpl = register_reference_docx_as_template(
            reference_docx_path=temp_docx,
            setting=setting,
            hte_code=hte_code,
            faculty_id=faculty_id,
            faculty_full_name=faculty_full_name,
            folder_name=folder_name,
            source_filename=file.filename,
            force_new_version=True,
        )
        return tpl
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        temp_docx.unlink(missing_ok=True)


@app.get("/api/templates/{template_id}/download-template")
def download_reusable_template_docx(template_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM templates WHERE id = ?", (template_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Template not found.")
    tp = Path(row["stored_template_path"])
    if not tp.is_file():
        raise HTTPException(status_code=404, detail="Stored template file missing.")
    return FileResponse(
        tp,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=tp.name,
    )


@app.get("/api/templates/{template_id}/sample-docx")
def download_template_sample_docx(template_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM templates WHERE id = ?", (template_id,)).fetchone()
        if not row or not row["sample_verified_docx_path"]:
            raise HTTPException(status_code=404, detail="Template sample DOCX not found.")
    sp = Path(row["sample_verified_docx_path"])
    if not sp.is_file():
        raise HTTPException(status_code=404, detail="Sample DOCX file missing.")
    return FileResponse(
        sp,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=sp.name,
    )


@app.get("/api/templates/{template_id}/sample-pdf")
def view_template_sample_pdf(template_id: str) -> FileResponse:
    with db_session() as conn:
        row = conn.execute("SELECT * FROM templates WHERE id = ?", (template_id,)).fetchone()
        if not row or not row["sample_verified_docx_path"]:
            raise HTTPException(status_code=404, detail="Template sample not found.")
        sp = Path(row["sample_verified_docx_path"])
        pdf_p = Path(row["sample_verified_pdf_path"]) if row["sample_verified_pdf_path"] else None

    if not pdf_p or not pdf_p.is_file():
        custom_lo = get_setting("custom_soffice_path", None)
        pdf_p = convert_docx_to_pdf(sp, sp.with_suffix(".pdf"), custom_soffice_path=custom_lo)
        if not pdf_p or not pdf_p.is_file():
            raise HTTPException(status_code=503, detail="LibreOffice PDF renderer unavailable.")
        with db_session() as conn:
            conn.execute("UPDATE templates SET sample_verified_pdf_path = ? WHERE id = ?", (str(pdf_p), template_id))

    return FileResponse(
        pdf_p,
        media_type="application/pdf",
        filename=pdf_p.name,
        content_disposition_type="inline",
    )


# ---------------------------------------------------------------------------
# 7. Settings & Local Renderer Status
# ---------------------------------------------------------------------------

@app.get("/api/settings")
def get_settings_endpoint() -> Dict[str, Any]:
    init_db()
    custom_lo = get_setting("custom_soffice_path", None)
    coordinator_name = get_setting("coordinator_name", "Preserved from verified Word template")
    coordinator_title = get_setting("coordinator_title", "BS Psychology – OJT Coordinator")
    dean_name = get_setting("dean_name", "Preserved from verified Word template")
    dean_title = get_setting("dean_title", "Dean of College")

    return {
        "data_dir": str(get_data_dir()),
        "db_path": str(get_db_path()),
        "custom_soffice_path": custom_lo,
        "renderer": detect_renderer_status(custom_lo),
        "signatories": {
            "coordinator_name": coordinator_name,
            "coordinator_title": coordinator_title,
            "dean_name": dean_name,
            "dean_title": dean_title,
        },
        "required_hours": REQUIRED_HOURS,
        "loopback_only": True,
        "offline_mode": True,
    }


@app.put("/api/settings")
def update_settings_endpoint(req: UpdateSettingsRequest) -> Dict[str, Any]:
    if req.custom_soffice_path is not None:
        set_setting("custom_soffice_path", req.custom_soffice_path.strip() or None)
    if req.coordinator_name is not None:
        set_setting("coordinator_name", req.coordinator_name.strip())
    if req.coordinator_title is not None:
        set_setting("coordinator_title", req.coordinator_title.strip())
    if req.dean_name is not None:
        set_setting("dean_name", req.dean_name.strip())
    if req.dean_title is not None:
        set_setting("dean_title", req.dean_title.strip())
    return get_settings_endpoint()


# ---------------------------------------------------------------------------
# 8. Serve Built Frontend Bundle (Production Mode)
# ---------------------------------------------------------------------------

FRONTEND_DIST = get_resource_root() / "frontend" / "dist"
if FRONTEND_DIST.is_dir():
    app.mount("/", StaticFiles(directory=str(FRONTEND_DIST), html=True), name="frontend")
