export interface ValidationFinding {
  id: string;
  severity: "blocking" | "warning" | "info";
  category: string;
  code: string;
  sheet: string;
  message: string;
  details: Record<string, any>;
}

export interface NarrativeRule {
  sheet: string;
  category: string;
  rule: string;
  review_note: string;
}

export interface PlanDiff {
  has_previous_plan: boolean;
  previous_plan_id: string | null;
  previous_plan_label: string | null;
  summary: string;
  students_added: string[];
  students_removed: string[];
  assignments_changed: Array<{
    student_name: string;
    rotation_stage: number;
    from: string;
    to: string;
  }>;
  groups_added: string[] | number;
  groups_removed: string[] | number;
  groups_modified: Array<{
    group: string;
    previous_count: number;
    current_count: number;
    order_only_change: boolean;
  }>;
}

export interface RosterItem {
  student_no: number;
  student_name: string;
  normalized_name: string;
  rotation_stage: number;
  order_index: number;
}

export interface DeploymentPlan {
  id: string;
  plan_label: string;
  source_filename: string;
  stored_workbook_path: string;
  file_hash: string;
  coverage_start: string | null;
  coverage_end: string | null;
  student_count: number;
  assignment_count: number;
  group_count: number;
  blocking_count: number;
  warning_count: number;
  info_count: number;
  status: "pending_review" | "blocked" | "active" | "archived";
  acknowledged_by: string | null;
  acknowledged_at: string | null;
  findings: ValidationFinding[];
  narrative_rules: NarrativeRule[];
  diff: PlanDiff;
  sheet_summary: {
    sheets_found: string[];
    mapped_roles: Record<string, string | null>;
    title: string;
    subtitle: string;
  };
  created_at: string;
}

export interface LetterUnit {
  unit_key: string;
  group_id: string;
  setting: "Clinical" | "Counseling" | "Educational" | "IO";
  hte_code: string;
  faculty_id: string | null;
  faculty_name: string | null;
  folder_name: string;
  display_target: string;
  recipient_name: string;
  recipient_title: string;
  institution_name: string;
  salutation: string;
  thru_count: number;
  start_date: string;
  end_date: string;
  issue_date: string;
  rotation_stages: number[];
  student_count: number;
  required_hours: number;
  roster_columns: number;
  template_id: string | null;
  template_version: number | null;
  ready: boolean;
  blocking_reasons: string[];
  is_issued: boolean;
  generation_status: "not_generated" | "draft" | "issued" | "blocked";
  last_letter_id: string | null;
  roster: RosterItem[];
}

export interface ThruEntry {
  name: string;
  title: string;
  department: string;
  extra_lines: string[];
}

export interface RecipientProfile {
  id: string;
  setting: string;
  hte_code: string;
  folder_name: string;
  institution_name: string;
  recipient_name: string;
  recipient_title: string;
  department_or_office: string;
  address_lines: string[];
  thru_entries: ThruEntry[];
  salutation: string;
  greeting_line: string;
  roster_columns: number;
  required_hours: number;
  duties_variant: string;
  template_id: string | null;
  updated_at: string;
}

export interface FacultyProfile {
  id: string;
  full_name_with_credentials: string;
  folder_name: string;
  title_line: string;
  department_line: string;
  institution_line: string;
  salutation: string;
  roster_columns: number;
  required_hours: number;
  template_id: string | null;
  mapped_student_count?: number;
  updated_at: string;
}

export interface TemplateRecord {
  id: string;
  template_key: string;
  version: number;
  is_active: number;
  name: string;
  setting: string;
  hte_code: string | null;
  faculty_id: string | null;
  folder_name: string;
  source_reference_filename: string;
  stored_template_path: string;
  sample_verified_docx_path: string | null;
  sample_verified_pdf_path: string | null;
  roster_columns: number;
  required_hours: number;
  placeholders: string[];
  layout_metadata: Record<string, any>;
  verified: number;
  created_at: string;
}

export interface GenerationBatch {
  id: string;
  plan_id: string;
  plan_label: string;
  batch_label: string;
  status: "draft" | "issued";
  letter_count: number;
  student_deployment_count: number;
  output_dir: string;
  zip_path: string | null;
  index_csv_path: string | null;
  created_at: string;
  issued_at: string | null;
  notes: string;
  letters?: BatchLetter[];
}

export interface BatchLetter {
  id: string;
  batch_id: string;
  plan_id: string;
  group_id: string;
  letter_unit_key: string;
  setting: string;
  hte_code: string;
  faculty_id: string | null;
  faculty_name: string | null;
  recipient_name: string;
  recipient_title: string;
  institution_name: string;
  start_date: string;
  end_date: string;
  issue_date: string;
  student_count: number;
  required_hours: number;
  roster_columns: number;
  template_id: string;
  template_version: number;
  relative_docx_path: string;
  docx_path: string;
  pdf_path: string | null;
  status: "draft" | "issued";
  roster: RosterItem[];
  created_at: string;
}

export interface OverviewResponse {
  app_name: string;
  app_version: string;
  data_dir: string;
  db_path: string;
  active_plan: DeploymentPlan | null;
  latest_pending_plan: DeploymentPlan | null;
  plan_count: number;
  readiness: {
    group_count: number;
    letter_unit_count: number;
    ready_unit_count: number;
    blocked_unit_count: number;
    issued_unit_count: number;
    unmapped_educational_count: number;
  } | null;
  templates_summary: {
    total_active: number;
    by_setting: Record<string, number>;
    setup_complete: boolean;
  };
  profiles_summary: {
    recipients_count: number;
    faculty_count: number;
    student_mappings_count: number;
  };
  batches_summary: {
    draft_count: number;
    issued_count: number;
    recent_batches: GenerationBatch[];
  };
  renderer: {
    available: boolean;
    active_renderer: string;
    libreoffice: {
      installed: boolean;
      path: string | null;
      version: string | null;
    };
    msword: {
      installed: boolean;
      path: string | null;
    };
    dependency_note: string;
  };
  required_hours: Record<string, number>;
}
