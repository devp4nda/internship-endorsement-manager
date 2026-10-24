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
  capacity?: number;
  workweek_days?: number;
  first_placement_capacity?: number | null;
  first_placement_cutoff?: string | null;
  is_active?: boolean;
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

export interface DailyCohortBreakdown {
  rotation_stage: number;
  start_date: string;
  end_date: string;
  student_count: number;
  students: string[];
  is_ending_today?: boolean;
  is_starting_today?: boolean;
}

export interface DailyConflictWitness {
  id: string;
  setting: string;
  hte_code: string;
  date: string;
  day_of_week: string;
  active_count: number;
  capacity: number;
  overage: number;
  is_turnover_day: boolean;
  outgoing_count: number;
  incoming_count: number;
  acknowledged: boolean;
  acknowledged_by: string | null;
  acknowledged_at: string | null;
  acknowledged_reason: string | null;
  cohorts: DailyCohortBreakdown[];
  explanation: string;
}

export interface SafeMultiCohortOverlap {
  setting: string;
  hte_code: string;
  overlap_start: string;
  overlap_end: string;
  overlap_workdays: number;
  combined_active_count: number;
  capacity: number;
  cohorts: Array<{
    rotation_stage: number;
    start_date: string;
    end_date: string;
    student_count: number;
  }>;
}

export interface HteDailySeriesPoint {
  date: string;
  day_of_week: string;
  active_count: number;
  capacity: number;
  overage: number;
  status: "ok" | "safe_overlap" | "turnover_conflict" | "capacity_conflict" | "acknowledged_turnover" | "acknowledged_override";
  is_turnover_day: boolean;
  acknowledged: boolean;
  cohort_count: number;
  cohorts: DailyCohortBreakdown[];
}

export interface HteTimelineSummary {
  setting: string;
  hte_code: string;
  calendar_basis: string;
  default_capacity: number;
  distinct_students_total: number;
  active_workdays_count: number;
  total_student_workdays: number;
  peak_active_count: number;
  peak_capacity: number;
  peak_date: string | null;
  conflict_days_count: number;
  unacknowledged_conflict_days_count: number;
  turnover_days_count: number;
  safe_overlap_days_count: number;
  daily_series: HteDailySeriesPoint[];
}

export interface DailyAuditReport {
  plan_id?: string;
  plan_label?: string;
  summary: {
    student_count: number;
    assignment_count: number;
    coverage_start: string | null;
    coverage_end: string | null;
    total_scheduled_student_workdays: number;
    total_required_hours: number;
    daily_conflict_count: number;
    unacknowledged_conflict_count: number;
    acknowledged_conflict_count: number;
    turnover_conflict_count: number;
    multi_day_conflict_count: number;
    safe_overlap_days_count: number;
    safe_overlap_spans_count?: number;
    workday_mismatch_count: number;
    student_chronology_issue_count: number;
    status: "pass" | "turnover_warning" | "conflict";
  };
  daily_conflicts: DailyConflictWitness[];
  safe_multi_cohort_overlaps: SafeMultiCohortOverlap[];
  workday_issues: Array<Record<string, any>>;
  student_chronology_issues: Array<Record<string, any>>;
  hte_summaries: HteTimelineSummary[];
  exclusion_dates: Array<{ date: string; label: string }>;
}

export interface ReconciliationIdentityCheck {
  check_id: string;
  label: string;
  status: "passed" | "warning" | "failed";
  expected: string;
  actual: string;
  cell_range: string;
  explanation: string;
}

export interface CellDiagnosticItem {
  id: string;
  severity: "blocking" | "warning" | "info";
  category: string;
  code: string;
  sheet: string;
  cell_coordinate: string;
  rc_coordinate: string;
  row: number;
  col: number;
  formula: string | null;
  current_value: string;
  expected_value: string;
  root_cause: string;
  suggested_fix: string;
  related_coordinates: string[];
}

export interface CellDiagnosticsReport {
  plan_id: string;
  plan_label: string;
  summary: {
    source_filename: string;
    total_diagnostics: number;
    blocking_count: number;
    warning_count: number;
    info_count: number;
    sheets_inspected: Array<{
      role: string;
      sheet_name: string;
      max_row: number;
      max_column: number;
    }>;
    control_totals: {
      student_count: number;
      assignment_count: number;
      required_hours_total: number;
      scheduled_workdays_total: number;
      unique_stage_groups: number;
      unique_hte_spans: number;
      max_completion_date: string | null;
      target_completion_date: string;
      stage_setting_matrix: Record<string, Record<string, number>>;
    };
  };
  reconciliation_checks: ReconciliationIdentityCheck[];
  cell_diagnostics: CellDiagnosticItem[];
  daily_audit: DailyAuditReport;
}

export interface HteSchedulerConfig {
  setting: string;
  hte_code: string;
  capacity: number;
  first_placement_capacity?: number | null;
  first_placement_cutoff?: string | null;
  workweek_days: number;
  earliest_start_date?: string | null;
  is_active?: boolean;
}

export interface SchedulerDefaultsResponse {
  semester_start_date: string;
  target_completion_date: string;
  required_workdays: Record<string, number>;
  required_hours: Record<string, number>;
  preferred_paths: Record<string, string[]>;
  hte_configs: HteSchedulerConfig[];
  exclusion_dates: Array<{ date: string; label: string }>;
  active_plan_id: string | null;
  active_plan_label: string | null;
  active_plan_students: string[];
}

export interface GeneratedScheduleResponse {
  plan_label: string;
  semester_start_date: string;
  target_completion_date: string;
  coverage_start: string;
  coverage_end: string;
  max_completion_date: string;
  student_count: number;
  assignment_count: number;
  group_count: number;
  on_time_student_count: number;
  late_student_count: number;
  all_on_or_before_target: boolean;
  assignments: Array<{
    student_no: number;
    student_name: string;
    normalized_name: string;
    rotation_stage: number;
    setting: string;
    hte_code: string;
    start_date: string;
    end_date: string;
    plotting_order: number;
    locked: boolean;
  }>;
  deployment_groups: Array<{
    setting: string;
    hte_code: string;
    start_date: string;
    end_date: string;
    rotation_stages: number[];
    student_count: number;
    capacity: number;
    roster: RosterItem[];
  }>;
  student_summaries: Array<{
    student_no: number;
    student_name: string;
    normalized_name: string;
    completion_date: string;
    on_or_before_target: boolean;
    days_before_target: number;
    rotations: Array<{
      rotation_stage: number;
      setting: string;
      hte_code: string;
      start_date: string;
      end_date: string;
      locked: boolean;
    }>;
  }>;
  audit: DailyAuditReport;
  hte_configs: HteSchedulerConfig[];
  exclusion_dates: Array<{ date: string; label: string }>;
}

export interface RepairActionItem {
  category: string;
  code: string;
  sheet: string;
  cell_coordinate?: string | null;
  description: string;
  details?: Record<string, any>;
}

export interface RepairResult {
  success: boolean;
  repaired_workbook_path: string;
  source_filename: string;
  initial_blocking_count: number;
  remaining_blocking_count: number;
  initial_warning_count: number;
  remaining_warning_count: number;
  repairs_applied_count: number;
  repairs: RepairActionItem[];
  validation_summary: {
    student_count: number;
    assignment_count: number;
    group_count: number;
    blocking_count: number;
    warning_count: number;
    info_count: number;
    plan_label: string;
    coverage_start?: string;
    coverage_end?: string;
  };
}

export interface RepairPlanResponse {
  success: boolean;
  plan: DeploymentPlan;
  repair_report: RepairResult;
}

