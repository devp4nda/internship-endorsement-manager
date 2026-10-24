import {
  CellDiagnosticsReport,
  DailyAuditReport,
  DeploymentPlan,
  FacultyProfile,
  GeneratedScheduleResponse,
  GenerationBatch,
  HteSchedulerConfig,
  LetterUnit,
  OverviewResponse,
  RecipientProfile,
  RepairPlanResponse,
  SchedulerDefaultsResponse,
  TemplateRecord,
} from "./types";

async function handleJson<T>(res: Response): Promise<T> {
  if (!res.ok) {
    let errText = res.statusText;
    try {
      const body = await res.json();
      errText = body.detail || JSON.stringify(body);
    } catch {
      errText = await res.text();
    }
    throw new Error(errText || `HTTP ${res.status}`);
  }
  return res.json();
}

export const api = {
  getOverview: () => fetch("/api/overview").then((r) => handleJson<OverviewResponse>(r)),

  listPlans: () => fetch("/api/plans").then((r) => handleJson<{ plans: DeploymentPlan[] }>(r)),

  getPlan: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}`).then((r) => handleJson<DeploymentPlan>(r)),

  uploadWorkbook: (file: File, planLabel?: string) => {
    const fd = new FormData();
    fd.append("file", file);
    if (planLabel) fd.append("plan_label", planLabel);
    return fetch("/api/plans/upload", { method: "POST", body: fd }).then((r) =>
      handleJson<DeploymentPlan>(r)
    );
  },

  importWorkbookFromPath: (workbookPath: string, planLabel?: string) =>
    fetch("/api/plans/import-path", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ workbook_path: workbookPath, plan_label: planLabel }),
    }).then((r) => handleJson<DeploymentPlan>(r)),

  activatePlan: (planId: string, acknowledged: boolean, acknowledgedBy?: string, planLabel?: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/activate`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        acknowledged,
        acknowledged_by: acknowledgedBy || "Internship Coordinator",
        plan_label: planLabel,
      }),
    }).then((r) => handleJson<DeploymentPlan>(r)),

  deletePlan: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}`, { method: "DELETE" }).then((r) =>
      handleJson<{ deleted: string }>(r)
    ),

  repairPlan: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/repair`, { method: "POST" }).then((r) =>
      handleJson<RepairPlanResponse>(r)
    ),

  repairUploadedWorkbook: (file: File, planLabel?: string) => {
    const fd = new FormData();
    fd.append("file", file);
    if (planLabel) fd.append("plan_label", planLabel);
    return fetch("/api/plans/repair-upload", { method: "POST", body: fd }).then((r) =>
      handleJson<RepairPlanResponse>(r)
    );
  },

  getRepairedWorkbookDownloadUrl: (planId: string) =>
    `/api/plans/${encodeURIComponent(planId)}/download-repaired-workbook`,

  getPlanAuditTimeline: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/audit-timeline`).then((r) =>
      handleJson<DailyAuditReport>(r)
    ),

  acknowledgePlanException: (
    planId: string,
    payload: {
      hte_code: string;
      date?: string | null;
      reason: string;
      acknowledged_by?: string;
      revoke?: boolean;
    }
  ) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/acknowledge-exception`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) =>
      handleJson<{
        plan: DeploymentPlan;
        daily_audit: DailyAuditReport;
      }>(r)
    ),

  getPlanDiagnostics: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/diagnostics`).then((r) =>
      handleJson<CellDiagnosticsReport>(r)
    ),

  getSchedulerDefaults: () =>
    fetch("/api/scheduler/defaults").then((r) => handleJson<SchedulerDefaultsResponse>(r)),

  generateSchedule: (payload: {
    students: string[];
    semester_start_date: string;
    target_completion_date: string;
    hte_configs?: HteSchedulerConfig[];
    exclusion_dates?: string[];
    locked_placements?: Array<Record<string, any>>;
    preferred_hte_overrides?: Record<string, Record<string, string>>;
    plan_label?: string;
  }) =>
    fetch("/api/scheduler/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<GeneratedScheduleResponse>(r)),

  adjustSchedule: (payload: {
    schedule: GeneratedScheduleResponse;
    setting: string;
    old_hte_code: string;
    old_start_date: string;
    new_hte_code?: string;
    new_start_date?: string;
    rotation_stage?: number | null;
    cascade_downstream?: boolean;
  }) =>
    fetch("/api/scheduler/adjust", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<GeneratedScheduleResponse>(r)),

  exportScheduleWorkbook: (payload: {
    schedule: GeneratedScheduleResponse;
    import_as_plan?: boolean;
    auto_activate?: boolean;
  }) =>
    fetch("/api/scheduler/export-workbook", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) =>
      handleJson<{
        filename: string;
        workbook_path: string;
        download_url: string;
        imported_plan: DeploymentPlan | null;
      }>(r)
    ),

  saveSchedulerHteConfigs: (configs: HteSchedulerConfig[]) =>
    fetch("/api/scheduler/hte-configs", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ hte_configs: configs }),
    }).then((r) =>
      handleJson<{ success: boolean; saved_count: number; saved_htes: string[] }>(r)
    ),

  getPlanLetterUnits: (planId: string) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/letter-units`).then((r) =>
      handleJson<{
        plan_id: string;
        group_count: number;
        letter_unit_count: number;
        ready_unit_count: number;
        blocked_unit_count: number;
        issued_unit_count: number;
        unmapped_educational_students: Array<{
          group_id: string;
          start_date: string;
          end_date: string;
          student_name: string;
          normalized_name: string;
        }>;
        letter_units: LetterUnit[];
      }>(r)
    ),

  previewLetterUnit: (planId: string, unitKey: string, renderPdf = true) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/preview`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ unit_key: unitKey, render_pdf: renderPdf }),
    }).then((r) =>
      handleJson<{
        unit: LetterUnit;
        profile: Record<string, any>;
        docx_path: string;
        pdf_path: string | null;
        pdf_available: boolean;
        docx_url: string;
        pdf_url: string | null;
      }>(r)
    ),

  generateBatch: (
    planId: string,
    payload: {
      selected_unit_keys?: string[];
      include_issued?: boolean;
      batch_label?: string;
      mark_as_issued?: boolean;
      render_pdfs?: boolean;
      notes?: string;
    }
  ) =>
    fetch(`/api/plans/${encodeURIComponent(planId)}/generate-batch`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<GenerationBatch>(r)),

  listBatches: (planId?: string) =>
    fetch(`/api/batches${planId ? `?plan_id=${encodeURIComponent(planId)}` : ""}`).then((r) =>
      handleJson<{ batches: GenerationBatch[] }>(r)
    ),

  getBatchDetail: (batchId: string) =>
    fetch(`/api/batches/${encodeURIComponent(batchId)}`).then((r) => handleJson<GenerationBatch>(r)),

  updateBatchStatus: (batchId: string, status: "draft" | "issued") =>
    fetch(`/api/batches/${encodeURIComponent(batchId)}/status`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status }),
    }).then((r) => handleJson<GenerationBatch>(r)),

  listRecipients: (includeInactive = false) =>
    fetch(`/api/recipients${includeInactive ? "?include_inactive=true" : ""}`).then((r) =>
      handleJson<{ recipients: RecipientProfile[] }>(r)
    ),

  saveRecipient: (payload: Partial<RecipientProfile>) =>
    fetch("/api/recipients", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<RecipientProfile>(r)),

  deleteRecipient: (hteCode: string) =>
    fetch(`/api/recipients/${encodeURIComponent(hteCode)}`, {
      method: "DELETE",
    }).then((r) =>
      handleJson<{ success: boolean; action: string; message: string; hte_code: string }>(r)
    ),

  listFaculty: () => fetch("/api/faculty").then((r) => handleJson<{ faculty: FacultyProfile[] }>(r)),

  saveFaculty: (payload: Partial<FacultyProfile>) =>
    fetch("/api/faculty", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<FacultyProfile>(r)),

  getStudentFacultyMappings: (planId?: string) =>
    fetch(`/api/student-faculty-mappings${planId ? `?plan_id=${encodeURIComponent(planId)}` : ""}`).then((r) =>
      handleJson<{
        plan_id: string | null;
        total_mappings: number;
        unmapped_count: number;
        unmapped_students: Array<{
          student_no: number;
          student_name: string;
          normalized_name: string;
          start_date: string;
          end_date: string;
        }>;
        plan_educational_students: Array<{
          student_no: number;
          student_name: string;
          normalized_name: string;
          start_date: string;
          end_date: string;
          faculty_id: string | null;
          faculty_name: string | null;
        }>;
        all_mappings: Array<{
          normalized_student_name: string;
          display_student_name: string;
          faculty_id: string;
          faculty_name: string;
          source_note: string;
          updated_at: string;
        }>;
      }>(r)
    ),

  updateStudentFacultyMappings: (mappings: Array<{ student_name: string; faculty_id: string }>, sourceNote?: string) =>
    fetch("/api/student-faculty-mappings", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ mappings, source_note: sourceNote || "Updated by coordinator" }),
    }).then((r) => handleJson<{ updated_count: number }>(r)),

  listTemplates: (includeInactive = false) =>
    fetch(`/api/templates?include_inactive=${includeInactive}`).then((r) =>
      handleJson<{ templates: TemplateRecord[] }>(r)
    ),

  bootstrapTemplates: (lettersRootDir?: string, facultyJsonPath?: string) =>
    fetch("/api/templates/bootstrap", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        letters_root_dir: lettersRootDir || null,
        faculty_json_path: facultyJsonPath || null,
      }),
    }).then((r) =>
      handleJson<{
        reference_root: string;
        templates_registered: number;
        student_faculty_mappings_imported: number;
      }>(r)
    ),

  uploadReferenceTemplate: (formData: FormData) =>
    fetch("/api/templates/upload-reference", {
      method: "POST",
      body: formData,
    }).then((r) => handleJson<TemplateRecord>(r)),

  getSettings: () => fetch("/api/settings").then((r) => handleJson<Record<string, any>>(r)),

  updateSettings: (payload: Record<string, any>) =>
    fetch("/api/settings", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }).then((r) => handleJson<Record<string, any>>(r)),
};

