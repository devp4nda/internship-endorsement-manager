import React, { useEffect, useMemo, useState } from "react";
import {
  AlertCircle,
  CheckCircle2,
  Download,
  Eye,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  FolderArchive,
  History,
  Layers,
  LayoutDashboard,
  Plus,
  RefreshCw,
  Settings as SettingsIcon,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
  Users,
} from "lucide-react";
import { api } from "./api";
import {
  DeploymentPlan,
  FacultyProfile,
  GenerationBatch,
  LetterUnit,
  OverviewResponse,
  RecipientProfile,
  TemplateRecord,
  ThruEntry,
} from "./types";

type NavTab =
  | "overview"
  | "plans"
  | "generate"
  | "profiles"
  | "templates"
  | "history"
  | "settings";

export function App() {
  const [activeTab, setActiveTab] = useState<NavTab>("overview");
  const [overview, setOverview] = useState<OverviewResponse | null>(null);
  const [loading, setLoading] = useState<boolean>(true);
  const [banner, setBanner] = useState<{ type: "success" | "error" | "info"; text: string } | null>(
    null
  );

  // Plans state
  const [plans, setPlans] = useState<DeploymentPlan[]>([]);
  const [selectedPlan, setSelectedPlan] = useState<DeploymentPlan | null>(null);
  const [planSubTab, setPlanSubTab] = useState<"findings" | "diff" | "rules">("findings");
  const [findingFilter, setFindingFilter] = useState<"all" | "blocking" | "warning" | "info">("all");
  const [ackChecked, setAckChecked] = useState<boolean>(false);
  const [uploadingPlan, setUploadingPlan] = useState<boolean>(false);
  const [customPlanLabel, setCustomPlanLabel] = useState<string>("");

  // Generate Letters state
  const [letterUnits, setLetterUnits] = useState<LetterUnit[]>([]);
  const [unmappedStudents, setUnmappedStudents] = useState<
    Array<{ group_id: string; start_date: string; end_date: string; student_name: string; normalized_name: string }>
  >([]);
  const [settingFilter, setSettingFilter] = useState<string>("All");
  const [statusFilter, setStatusFilter] = useState<string>("All");
  const [unitSearch, setUnitSearch] = useState<string>("");
  const [includeIssued, setIncludeIssued] = useState<boolean>(false);
  const [selectedUnitKeys, setSelectedUnitKeys] = useState<Set<string>>(new Set());
  const [activePreviewUnit, setActivePreviewUnit] = useState<LetterUnit | null>(null);
  const [previewData, setPreviewData] = useState<{
    docx_url: string;
    pdf_url: string | null;
    pdf_available: boolean;
    profile: Record<string, any>;
  } | null>(null);
  const [previewLoading, setPreviewLoading] = useState<boolean>(false);
  const [previewMode, setPreviewMode] = useState<"pdf" | "details">("pdf");
  const [generatingBatch, setGeneratingBatch] = useState<boolean>(false);
  const [batchLabelInput, setBatchLabelInput] = useState<string>("");
  const [markBatchIssued, setMarkBatchIssued] = useState<boolean>(false);

  // Profiles & Faculty state
  const [profileSubTab, setProfileSubTab] = useState<"recipients" | "faculty" | "mappings">("recipients");
  const [recipients, setRecipients] = useState<RecipientProfile[]>([]);
  const [editingRecipient, setEditingRecipient] = useState<RecipientProfile | null>(null);
  const [facultyList, setFacultyList] = useState<FacultyProfile[]>([]);
  const [editingFaculty, setEditingFaculty] = useState<FacultyProfile | null>(null);
  const [mappingsData, setMappingsData] = useState<any>(null);
  const [mappingSearch, setMappingSearch] = useState<string>("");

  // Templates state
  const [templates, setTemplates] = useState<TemplateRecord[]>([]);
  const [showArchivedTemplates, setShowArchivedTemplates] = useState<boolean>(false);
  const [templateSettingFilter, setTemplateSettingFilter] = useState<string>("All");
  const [bootstrapping, setBootstrapping] = useState<boolean>(false);
  const [samplePdfModalUrl, setSamplePdfModalUrl] = useState<string | null>(null);
  const [refUploadSetting, setRefUploadSetting] = useState<string>("Clinical");
  const [refUploadHte, setRefUploadHte] = useState<string>("");
  const [refUploadFaculty, setRefUploadFaculty] = useState<string>("");
  const [refUploadFolder, setRefUploadFolder] = useState<string>("");

  // History state
  const [batches, setBatches] = useState<GenerationBatch[]>([]);
  const [selectedBatch, setSelectedBatch] = useState<GenerationBatch | null>(null);

  // Settings state
  const [settingsData, setSettingsData] = useState<Record<string, any> | null>(null);
  const [sofficeInput, setSofficeInput] = useState<string>("");

  const refreshOverview = async () => {
    try {
      const ov = await api.getOverview();
      setOverview(ov);
      return ov;
    } catch (err: any) {
      setBanner({ type: "error", text: err.message || "Failed to load overview" });
      return null;
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    refreshOverview();
  }, []);

  useEffect(() => {
    if (activeTab === "plans") {
      loadPlansView();
    } else if (activeTab === "generate") {
      loadGenerateView();
    } else if (activeTab === "profiles") {
      loadProfilesView();
    } else if (activeTab === "templates") {
      loadTemplatesView();
    } else if (activeTab === "history") {
      loadHistoryView();
    } else if (activeTab === "settings") {
      loadSettingsView();
    }
  }, [activeTab]);

  const loadPlansView = async (targetPlanId?: string) => {
    try {
      const res = await api.listPlans();
      setPlans(res.plans);
      const idToLoad =
        targetPlanId ||
        selectedPlan?.id ||
        overview?.latest_pending_plan?.id ||
        overview?.active_plan?.id ||
        res.plans[0]?.id;
      if (idToLoad) {
        const detail = await api.getPlan(idToLoad);
        setSelectedPlan(detail);
        setAckChecked(false);
      } else {
        setSelectedPlan(null);
      }
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const loadGenerateView = async () => {
    const ov = await refreshOverview();
    const activeId = ov?.active_plan?.id;
    if (!activeId) {
      setLetterUnits([]);
      return;
    }
    try {
      const res = await api.getPlanLetterUnits(activeId);
      setLetterUnits(res.letter_units);
      setUnmappedStudents(res.unmapped_educational_students);
      const readyKeys = new Set(
        res.letter_units
          .filter((u) => u.ready && (includeIssued || !u.is_issued))
          .map((u) => u.unit_key)
      );
      setSelectedUnitKeys(readyKeys);
      if (res.letter_units.length > 0 && !activePreviewUnit) {
        const firstReady = res.letter_units.find((u) => u.ready) || res.letter_units[0];
        handleSelectPreviewUnit(activeId, firstReady);
      }
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleSelectPreviewUnit = async (planId: string, unit: LetterUnit) => {
    setActivePreviewUnit(unit);
    if (!unit.ready) {
      setPreviewData(null);
      return;
    }
    setPreviewLoading(true);
    try {
      const res = await api.previewLetterUnit(planId, unit.unit_key, true);
      setPreviewData({
        docx_url: res.docx_url,
        pdf_url: res.pdf_url ? `${res.pdf_url}?t=${Date.now()}` : null,
        pdf_available: res.pdf_available,
        profile: res.profile,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: `Preview error: ${err.message}` });
    } finally {
      setPreviewLoading(false);
    }
  };

  const loadProfilesView = async () => {
    try {
      const [recRes, facRes, mapRes] = await Promise.all([
        api.listRecipients(),
        api.listFaculty(),
        api.getStudentFacultyMappings(),
      ]);
      setRecipients(recRes.recipients);
      setFacultyList(facRes.faculty);
      setMappingsData(mapRes);
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const loadTemplatesView = async (includeInactive = showArchivedTemplates) => {
    try {
      const res = await api.listTemplates(includeInactive);
      setTemplates(res.templates);
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const loadHistoryView = async (batchIdToSelect?: string) => {
    try {
      const res = await api.listBatches();
      setBatches(res.batches);
      const targetId = batchIdToSelect || selectedBatch?.id || res.batches[0]?.id;
      if (targetId) {
        const detail = await api.getBatchDetail(targetId);
        setSelectedBatch(detail);
      } else {
        setSelectedBatch(null);
      }
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const loadSettingsView = async () => {
    try {
      const s = await api.getSettings();
      setSettingsData(s);
      setSofficeInput(s.custom_soffice_path || "");
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleWorkbookUpload = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const form = e.currentTarget;
    const fileInput = form.elements.namedItem("workbook_file") as HTMLInputElement;
    const file = fileInput?.files?.[0];
    if (!file) return;

    setUploadingPlan(true);
    setBanner(null);
    try {
      const plan = await api.uploadWorkbook(file, customPlanLabel || undefined);
      setCustomPlanLabel("");
      form.reset();
      await refreshOverview();
      await loadPlansView(plan.id);
      setActiveTab("plans");
      setBanner({
        type: plan.blocking_count > 0 ? "error" : "success",
        text:
          plan.blocking_count > 0
            ? `Workbook imported with ${plan.blocking_count} blocking validation error(s). Review findings below; activation is blocked until resolved.`
            : `Workbook '${plan.plan_label}' validated with 0 blocking errors (${plan.student_count} students, ${plan.group_count} deployment groups). Review and acknowledge below to activate.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setUploadingPlan(false);
    }
  };

  const handleActivatePlan = async () => {
    if (!selectedPlan) return;
    try {
      const updated = await api.activatePlan(selectedPlan.id, ackChecked, "BS Psychology OJT Coordinator");
      setSelectedPlan(updated);
      await refreshOverview();
      await loadPlansView(updated.id);
      setBanner({
        type: "success",
        text: `Deployment plan '${updated.plan_label}' is now ACTIVE.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleBootstrapTemplates = async () => {
    setBootstrapping(true);
    setBanner(null);
    try {
      const res = await api.bootstrapTemplates();
      await refreshOverview();
      if (activeTab === "templates") await loadTemplatesView();
      if (activeTab === "profiles") await loadProfilesView();
      setBanner({
        type: "success",
        text: `One-time setup complete: registered ${res.templates_registered} reusable Word templates and ${res.student_faculty_mappings_imported} student-to-faculty mappings from approved references.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setBootstrapping(false);
    }
  };

  const filteredUnits = useMemo(() => {
    return letterUnits.filter((u) => {
      if (settingFilter !== "All" && u.setting !== settingFilter) return false;
      if (statusFilter === "Ready" && !u.ready) return false;
      if (statusFilter === "Blocked" && u.ready) return false;
      if (statusFilter === "Issued" && !u.is_issued) return false;
      if (unitSearch.trim()) {
        const q = unitSearch.toLowerCase();
        const matchTarget = u.display_target.toLowerCase().includes(q);
        const matchRec = u.recipient_name.toLowerCase().includes(q);
        const matchDate = u.start_date.includes(q) || u.end_date.includes(q);
        const matchStu = u.roster.some((r) => r.student_name.toLowerCase().includes(q));
        if (!matchTarget && !matchRec && !matchDate && !matchStu) return false;
      }
      return true;
    });
  }, [letterUnits, settingFilter, statusFilter, unitSearch]);

  const toggleSelectUnit = (unitKey: string) => {
    setSelectedUnitKeys((prev) => {
      const next = new Set(prev);
      if (next.has(unitKey)) next.delete(unitKey);
      else next.add(unitKey);
      return next;
    });
  };

  const handleSelectAllFilteredReady = () => {
    const keys = filteredUnits
      .filter((u) => u.ready && (includeIssued || !u.is_issued))
      .map((u) => u.unit_key);
    setSelectedUnitKeys(new Set(keys));
  };

  const handleGenerateBatch = async () => {
    if (!overview?.active_plan) return;
    if (selectedUnitKeys.size === 0) {
      setBanner({ type: "error", text: "Select at least one ready deployment group to generate letters." });
      return;
    }
    setGeneratingBatch(true);
    setBanner(null);
    try {
      const batch = await api.generateBatch(overview.active_plan.id, {
        selected_unit_keys: Array.from(selectedUnitKeys),
        include_issued: includeIssued,
        batch_label: batchLabelInput.trim() || undefined,
        mark_as_issued: markBatchIssued,
        render_pdfs: false,
      });
      setBatchLabelInput("");
      await refreshOverview();
      await loadHistoryView(batch.id);
      setActiveTab("history");
      setBanner({
        type: "success",
        text: `Generated ${batch.letter_count} editable Word (.docx) endorsement letter(s) (${batch.student_deployment_count} student-setting endorsements) + Letter Index.csv + ZIP archive.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setGeneratingBatch(false);
    }
  };

  const handleSaveRecipient = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRecipient) return;
    try {
      await api.saveRecipient(editingRecipient);
      setEditingRecipient(null);
      await loadProfilesView();
      await refreshOverview();
      setBanner({ type: "success", text: `Saved recipient profile for ${editingRecipient.hte_code}.` });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleSaveFaculty = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingFaculty) return;
    try {
      await api.saveFaculty(editingFaculty);
      setEditingFaculty(null);
      await loadProfilesView();
      await refreshOverview();
      setBanner({
        type: "success",
        text: `Saved Educational faculty profile for ${editingFaculty.full_name_with_credentials}.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleAssignStudentFaculty = async (studentName: string, facultyId: string) => {
    if (!facultyId) return;
    try {
      await api.updateStudentFacultyMappings([{ student_name: studentName, faculty_id: facultyId }]);
      await loadProfilesView();
      await refreshOverview();
      setBanner({ type: "success", text: `Updated Educational faculty assignment for ${studentName}.` });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleUploadReferenceTemplate = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const form = e.currentTarget;
    const fileInput = form.elements.namedItem("ref_docx") as HTMLInputElement;
    const file = fileInput?.files?.[0];
    if (!file) return;

    const fd = new FormData();
    fd.append("file", file);
    fd.append("setting", refUploadSetting);
    if (refUploadSetting === "Educational") {
      fd.append("faculty_full_name", refUploadFaculty);
    } else {
      fd.append("hte_code", refUploadHte);
    }
    if (refUploadFolder) fd.append("folder_name", refUploadFolder);

    try {
      const tpl = await api.uploadReferenceTemplate(fd);
      form.reset();
      await loadTemplatesView();
      await refreshOverview();
      setBanner({
        type: "success",
        text: `Created & verified reusable template '${tpl.name}' (v${tpl.version}). Stale student names and old dates were scrubbed automatically.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  const handleToggleBatchStatus = async (batch: GenerationBatch) => {
    const nextStatus = batch.status === "issued" ? "draft" : "issued";
    try {
      const updated = await api.updateBatchStatus(batch.id, nextStatus);
      await loadHistoryView(updated.id);
      await refreshOverview();
      setBanner({
        type: "success",
        text: `Batch '${updated.batch_label}' marked as ${nextStatus.toUpperCase()}.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    }
  };

  return (
    <div className="app-shell">
      {/* Left Sidebar Navigation */}
      <aside className="sidebar">
        <div className="brand-box">
          <div className="brand-mark">UM</div>
          <div>
            <div className="brand-title">Endorsement Manager</div>
            <div className="brand-sub">BS Psychology Internship</div>
          </div>
        </div>

        <nav className="nav-list">
          <button
            className={`nav-btn ${activeTab === "overview" ? "active" : ""}`}
            onClick={() => setActiveTab("overview")}
          >
            <span className="nav-btn-left">
              <LayoutDashboard size={17} />
              <span>Overview</span>
            </span>
          </button>

          <button
            className={`nav-btn ${activeTab === "plans" ? "active" : ""}`}
            onClick={() => setActiveTab("plans")}
          >
            <span className="nav-btn-left">
              <FileSpreadsheet size={17} />
              <span>Deployment plans</span>
            </span>
            {overview?.plan_count ? <span className="nav-badge">{overview.plan_count}</span> : null}
          </button>

          <button
            className={`nav-btn ${activeTab === "generate" ? "active" : ""}`}
            onClick={() => setActiveTab("generate")}
          >
            <span className="nav-btn-left">
              <FileCheck2 size={17} />
              <span>Generate letters</span>
            </span>
            {overview?.readiness ? (
              <span className="nav-badge">{overview.readiness.ready_unit_count}</span>
            ) : null}
          </button>

          <button
            className={`nav-btn ${activeTab === "profiles" ? "active" : ""}`}
            onClick={() => setActiveTab("profiles")}
          >
            <span className="nav-btn-left">
              <Users size={17} />
              <span>Recipients & faculty</span>
            </span>
            {overview?.profiles_summary ? (
              <span className="nav-badge">
                {overview.profiles_summary.recipients_count + overview.profiles_summary.faculty_count}
              </span>
            ) : null}
          </button>

          <button
            className={`nav-btn ${activeTab === "templates" ? "active" : ""}`}
            onClick={() => setActiveTab("templates")}
          >
            <span className="nav-btn-left">
              <Layers size={17} />
              <span>Templates</span>
            </span>
            {overview?.templates_summary ? (
              <span className="nav-badge">{overview.templates_summary.total_active}</span>
            ) : null}
          </button>

          <button
            className={`nav-btn ${activeTab === "history" ? "active" : ""}`}
            onClick={() => setActiveTab("history")}
          >
            <span className="nav-btn-left">
              <History size={17} />
              <span>Generation history</span>
            </span>
            {overview?.batches_summary ? (
              <span className="nav-badge">
                {overview.batches_summary.draft_count + overview.batches_summary.issued_count}
              </span>
            ) : null}
          </button>

          <button
            className={`nav-btn ${activeTab === "settings" ? "active" : ""}`}
            onClick={() => setActiveTab("settings")}
          >
            <span className="nav-btn-left">
              <SettingsIcon size={17} />
              <span>Settings</span>
            </span>
          </button>
        </nav>

        <div className="sidebar-footer">
          <div className="loopback-pill">
            <ShieldCheck size={14} />
            <span>127.0.0.1 Loopback Only</span>
          </div>
          <div>Private local storage • Offline deterministic Word & PDF engine</div>
        </div>
      </aside>

      {/* Main Workspace */}
      <main className="main-area">
        <header className="top-header">
          <div>
            <h1 className="page-title">
              {activeTab === "overview" && "Coordinator Overview"}
              {activeTab === "plans" && "Deployment Plans & Cross-Sheet Validation"}
              {activeTab === "generate" && "Generate Endorsement Letters"}
              {activeTab === "profiles" && "Recipients, Thru Lines & Educational Faculty"}
              {activeTab === "templates" && "Reusable Word Templates (One-Time Setup)"}
              {activeTab === "history" && "Generation History & Issued Batches"}
              {activeTab === "settings" && "Local Workspace & PDF Renderer Settings"}
            </h1>
            <p className="page-subtitle">
              {overview?.active_plan
                ? `Active Plan: ${overview.active_plan.plan_label} (${overview.active_plan.student_count} interns • ${overview.active_plan.group_count} deployment groups)`
                : "No active deployment plan loaded — import a deployment workbook to begin"}
            </p>
          </div>

          <div className="header-actions">
            {!overview?.templates_summary?.setup_complete && (
              <button
                className="btn btn-primary"
                onClick={handleBootstrapTemplates}
                disabled={bootstrapping}
              >
                <Sparkles size={15} />
                <span>
                  {bootstrapping
                    ? "Setting up templates..."
                    : "One-Time Setup: Load Approved Templates"}
                </span>
              </button>
            )}
            <button className="btn" onClick={() => setActiveTab("plans")}>
              <Upload size={15} />
              <span>Import Workbook</span>
            </button>
            {overview?.active_plan && (
              <button className="btn btn-primary" onClick={() => setActiveTab("generate")}>
                <FileCheck2 size={15} />
                <span>Prepare Letters</span>
              </button>
            )}
          </div>
        </header>

        <div className="content-body">
          {banner && (
            <div
              className={`alert-banner ${
                banner.type === "error"
                  ? "alert-error"
                  : banner.type === "success"
                  ? "alert-success"
                  : "alert-info"
              }`}
            >
              <span>{banner.text}</span>
              <button className="btn btn-sm" onClick={() => setBanner(null)}>
                Dismiss
              </button>
            </div>
          )}

          {/* ================================================================
              TAB 1: OVERVIEW
             ================================================================ */}
          {activeTab === "overview" && overview && (
            <>
              <div className="stats-grid">
                <div className="stat-card">
                  <div className="stat-label">Active Deployment Plan</div>
                  <div className="stat-value">
                    {overview.active_plan ? `${overview.active_plan.student_count} Interns` : "None"}
                  </div>
                  <div className="stat-meta">
                    {overview.active_plan
                      ? `${overview.active_plan.coverage_start} to ${overview.active_plan.coverage_end}`
                      : "Import and activate an .xlsx plan"}
                  </div>
                </div>

                <div className="stat-card">
                  <div className="stat-label">Letter Units Ready</div>
                  <div className="stat-value">
                    {overview.readiness
                      ? `${overview.readiness.ready_unit_count} / ${overview.readiness.letter_unit_count}`
                      : "—"}
                  </div>
                  <div className="stat-meta">
                    {overview.readiness
                      ? `${overview.readiness.blocked_unit_count} blocked • ${overview.readiness.issued_unit_count} already issued`
                      : `Across Clinical, Counseling, Educational & IO`}
                  </div>
                </div>

                <div className="stat-card">
                  <div className="stat-label">Reusable DOCX Templates</div>
                  <div className="stat-value">{overview.templates_summary.total_active}</div>
                  <div className="stat-meta">
                    {overview.templates_summary.setup_complete
                      ? "All 23 HTE & faculty variants verified"
                      : "Run one-time template setup"}
                  </div>
                </div>

                <div className="stat-card">
                  <div className="stat-label">Local PDF Renderer</div>
                  <div className="stat-value">
                    {overview.renderer.libreoffice.installed ? "Verified" : "Check Setup"}
                  </div>
                  <div className="stat-meta">
                    {overview.renderer.libreoffice.installed
                      ? overview.renderer.libreoffice.version || "LibreOffice headless ready"
                      : "LibreOffice soffice.exe not detected"}
                  </div>
                </div>
              </div>

              {!overview.templates_summary.setup_complete && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h2 className="card-title">Step 1: One-Time Setup of Reusable Word Templates</h2>
                      <p className="card-desc">
                        Convert your approved Word endorsement letters into reusable templates stored privately in{" "}
                        <code>{overview.data_dir}\templates</code>. Changing names and dates are scrubbed into named
                        placeholders while preserving A4 margins, institutional headers, 1/2-column rosters, Thru blocks,
                        and signature images.
                      </p>
                    </div>
                    <button
                      className="btn btn-primary"
                      onClick={handleBootstrapTemplates}
                      disabled={bootstrapping}
                    >
                      <Sparkles size={15} />
                      <span>
                        {bootstrapping
                          ? "Converting reference letters..."
                          : "Bootstrap All 23 Approved Templates & Faculty Mappings"}
                      </span>
                    </button>
                  </div>
                </div>
              )}

              <div className="card">
                <div className="card-header">
                  <div>
                    <h2 className="card-title">Workflow Status & Next Actions</h2>
                    <p className="card-desc">
                      Import the latest deployment workbook → review cross-sheet validation → resolve any missing
                      recipient/faculty details → preview and generate Word/PDF endorsement letters.
                    </p>
                  </div>
                </div>

                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                  <div className="card" style={{ background: "var(--surface-muted)" }}>
                    <h3 className="card-title">1. Deployment Workbook Status</h3>
                    {overview.active_plan ? (
                      <div style={{ marginTop: 10 }}>
                        <p style={{ margin: "4px 0" }}>
                          <strong>Plan Label:</strong> {overview.active_plan.plan_label}
                        </p>
                        <p style={{ margin: "4px 0" }}>
                          <strong>Source File:</strong> {overview.active_plan.source_filename}
                        </p>
                        <p style={{ margin: "4px 0" }}>
                          <strong>Cohort:</strong> {overview.active_plan.student_count} students •{" "}
                          {overview.active_plan.assignment_count} rotations • {overview.active_plan.group_count}{" "}
                          deployment groups
                        </p>
                        <div style={{ marginTop: 12, display: "flex", gap: 8 }}>
                          <button className="btn btn-primary" onClick={() => setActiveTab("generate")}>
                            Go to Generate Letters
                          </button>
                          <button className="btn" onClick={() => setActiveTab("plans")}>
                            Inspect Validation Report
                          </button>
                        </div>
                      </div>
                    ) : overview.latest_pending_plan ? (
                      <div style={{ marginTop: 10 }}>
                        <p>
                          Pending workbook <strong>{overview.latest_pending_plan.plan_label}</strong> is waiting for
                          coordinator review ({overview.latest_pending_plan.blocking_count} blocking errors).
                        </p>
                        <button className="btn btn-primary" onClick={() => setActiveTab("plans")}>
                          Review & Activate Plan
                        </button>
                      </div>
                    ) : (
                      <div style={{ marginTop: 10 }}>
                        <p style={{ color: "var(--text-secondary)" }}>
                          No deployment plan is currently active. Upload your corrected <code>.xlsx</code> deployment
                          workbook to validate assignments against Proposed Plotting and Capacity Audit.
                        </p>
                        <button className="btn btn-primary" onClick={() => setActiveTab("plans")}>
                          Import Deployment Workbook
                        </button>
                      </div>
                    )}
                  </div>

                  <div className="card" style={{ background: "var(--surface-muted)" }}>
                    <h3 className="card-title">2. Approved Hours & Letter-Generation Rules</h3>
                    <ul style={{ margin: "10px 0 0", paddingLeft: 18, color: "var(--text-secondary)" }}>
                      <li>
                        <strong>Grouping:</strong> <code>setting + HTE + exact start date + exact end date</code>{" "}
                        (combines split rotation stages automatically).
                      </li>
                      <li>
                        <strong>Educational Split:</strong> Each Educational group splits by assigned faculty supervisor
                        (60 hours, 2 columns).
                      </li>
                      <li>
                        <strong>Issue Date:</strong> Equals the deployment start date.
                      </li>
                      <li>
                        <strong>Required Hours Authority:</strong> Clinical <strong>120</strong> • Counseling{" "}
                        <strong>100</strong> • Educational <strong>60</strong> • All IO (including City Hall){" "}
                        <strong>120</strong>.
                      </li>
                    </ul>
                  </div>
                </div>
              </div>
            </>
          )}

          {/* ================================================================
              TAB 2: DEPLOYMENT PLANS & VALIDATION
             ================================================================ */}
          {activeTab === "plans" && (
            <>
              <div className="card">
                <div className="card-header">
                  <div>
                    <h2 className="card-title">Import & Validate Deployment Workbook (.xlsx)</h2>
                    <p className="card-desc">
                      Treats <strong>Student Rotation</strong> as the assignment/date authority and reconciles it
                      against <strong>Proposed Plotting</strong> (written rosters and date spans) and{" "}
                      <strong>Capacity Audit</strong> (summing rows split across rotation stages).
                    </p>
                  </div>
                </div>

                <form onSubmit={handleWorkbookUpload} className="filter-bar">
                  <input
                    type="file"
                    name="workbook_file"
                    accept=".xlsx"
                    required
                    className="input"
                    style={{ minWidth: 280 }}
                  />
                  <input
                    type="text"
                    placeholder="Optional plan label (defaults to workbook title)"
                    value={customPlanLabel}
                    onChange={(e) => setCustomPlanLabel(e.target.value)}
                    className="input"
                    style={{ minWidth: 280 }}
                  />
                  <button type="submit" className="btn btn-primary" disabled={uploadingPlan}>
                    <Upload size={15} />
                    <span>{uploadingPlan ? "Validating workbook..." : "Upload & Validate Workbook"}</span>
                  </button>
                </form>
              </div>

              {plans.length > 0 && (
                <div className="card">
                  <div className="card-header">
                    <h2 className="card-title">Imported Deployment Plans</h2>
                  </div>
                  <div className="table-wrap">
                    <table>
                      <thead>
                        <tr>
                          <th>Plan Label</th>
                          <th>Filename</th>
                          <th>Coverage</th>
                          <th>Cohort & Groups</th>
                          <th>Validation</th>
                          <th>Status</th>
                          <th>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {plans.map((p) => (
                          <tr
                            key={p.id}
                            className={`selectable-row ${selectedPlan?.id === p.id ? "selected-row" : ""}`}
                            onClick={() => loadPlansView(p.id)}
                          >
                            <td>
                              <strong>{p.plan_label}</strong>
                            </td>
                            <td>{p.source_filename}</td>
                            <td>
                              {p.coverage_start} → {p.coverage_end}
                            </td>
                            <td>
                              {p.student_count} students • {p.assignment_count} rots • {p.group_count} groups
                            </td>
                            <td>
                              <span
                                className={`badge ${
                                  p.blocking_count > 0 ? "badge-blocking" : "badge-ready"
                                }`}
                              >
                                {p.blocking_count} Blocking
                              </span>{" "}
                              {p.warning_count > 0 && (
                                <span className="badge badge-warning">{p.warning_count} Warning</span>
                              )}
                            </td>
                            <td>
                              <span
                                className={`badge ${
                                  p.status === "active"
                                    ? "badge-active"
                                    : p.status === "blocked"
                                    ? "badge-blocked"
                                    : "badge-pending"
                                }`}
                              >
                                {p.status.toUpperCase()}
                              </span>
                            </td>
                            <td onClick={(e) => e.stopPropagation()}>
                              <button className="btn btn-sm" onClick={() => loadPlansView(p.id)}>
                                Inspect
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {selectedPlan && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h2 className="card-title">
                        Validation Review: {selectedPlan.plan_label}{" "}
                        <span
                          className={`badge ${
                            selectedPlan.status === "active"
                              ? "badge-active"
                              : selectedPlan.status === "blocked"
                              ? "badge-blocked"
                              : "badge-pending"
                          }`}
                        >
                          {selectedPlan.status.toUpperCase()}
                        </span>
                      </h2>
                      <p className="card-desc">
                        Coverage: <strong>{selectedPlan.coverage_start}</strong> to{" "}
                        <strong>{selectedPlan.coverage_end}</strong> •{" "}
                        <strong>{selectedPlan.student_count}</strong> students •{" "}
                        <strong>{selectedPlan.assignment_count}</strong> rotation assignments •{" "}
                        <strong>{selectedPlan.group_count}</strong> deployment groups
                      </p>
                    </div>
                  </div>

                  {/* Activation Gate Box */}
                  {selectedPlan.blocking_count > 0 ? (
                    <div className="alert-banner alert-error" style={{ marginBottom: 16 }}>
                      <div>
                        <strong>Activation Blocked:</strong> This workbook has{" "}
                        <strong>{selectedPlan.blocking_count}</strong> unresolved blocking error(s) across sheets.
                        Conflicts must be corrected in the workbook rather than silently resolved.
                      </div>
                    </div>
                  ) : selectedPlan.status !== "active" ? (
                    <div
                      className="alert-banner alert-info"
                      style={{ marginBottom: 16, alignItems: "center" }}
                    >
                      <label style={{ display: "flex", alignItems: "center", gap: 10, cursor: "pointer" }}>
                        <input
                          type="checkbox"
                          checked={ackChecked}
                          onChange={(e) => setAckChecked(e.target.checked)}
                        />
                        <span>
                          <strong>Coordinator Acknowledgement:</strong> I have reviewed the validation findings,
                          narrative scheduling rules, and replacement diff, and confirm activating this deployment plan.
                        </span>
                      </label>
                      <button
                        className="btn btn-primary"
                        disabled={!ackChecked}
                        onClick={handleActivatePlan}
                      >
                        <CheckCircle2 size={15} />
                        <span>Activate Plan</span>
                      </button>
                    </div>
                  ) : (
                    <div className="alert-banner alert-success" style={{ marginBottom: 16 }}>
                      <div>
                        <strong>Active Plan:</strong> Acknowledged by {selectedPlan.acknowledged_by} at{" "}
                        {selectedPlan.acknowledged_at}. Imported dates are preserved without rescheduling.
                      </div>
                      <button className="btn btn-primary btn-sm" onClick={() => setActiveTab("generate")}>
                        Proceed to Generate Letters →
                      </button>
                    </div>
                  )}

                  <div className="filter-bar" style={{ justifyContent: "space-between" }}>
                    <div className="pill-tabs">
                      <button
                        className={`pill-tab ${planSubTab === "findings" ? "active" : ""}`}
                        onClick={() => setPlanSubTab("findings")}
                      >
                        Validation Findings ({selectedPlan.findings.length})
                      </button>
                      <button
                        className={`pill-tab ${planSubTab === "rules" ? "active" : ""}`}
                        onClick={() => setPlanSubTab("rules")}
                      >
                        Narrative Rules for Human Review ({selectedPlan.narrative_rules.length})
                      </button>
                      <button
                        className={`pill-tab ${planSubTab === "diff" ? "active" : ""}`}
                        onClick={() => setPlanSubTab("diff")}
                      >
                        Replacement Diff vs Prior Plan
                      </button>
                    </div>

                    {planSubTab === "findings" && (
                      <div className="pill-tabs">
                        {(["all", "blocking", "warning", "info"] as const).map((sev) => (
                          <button
                            key={sev}
                            className={`pill-tab ${findingFilter === sev ? "active" : ""}`}
                            onClick={() => setFindingFilter(sev)}
                          >
                            {sev.toUpperCase()}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>

                  {planSubTab === "findings" && (
                    <div className="table-wrap">
                      <table>
                        <thead>
                          <tr>
                            <th>Severity</th>
                            <th>Sheet</th>
                            <th>Category / Code</th>
                            <th>Reconciliation Finding</th>
                          </tr>
                        </thead>
                        <tbody>
                          {selectedPlan.findings
                            .filter((f) => findingFilter === "all" || f.severity === findingFilter)
                            .map((f) => (
                              <tr key={f.id}>
                                <td>
                                  <span className={`badge badge-${f.severity}`}>
                                    {f.severity.toUpperCase()}
                                  </span>
                                </td>
                                <td>{f.sheet}</td>
                                <td>
                                  <strong>{f.category}</strong>
                                  <div style={{ fontSize: 11, color: "var(--text-muted)" }}>{f.code}</div>
                                </td>
                                <td>{f.message}</td>
                              </tr>
                            ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {planSubTab === "rules" && (
                    <div className="table-wrap">
                      <table>
                        <thead>
                          <tr>
                            <th>Worksheet</th>
                            <th>Category</th>
                            <th>Source Narrative Rule / Assumption</th>
                            <th>Review Note</th>
                          </tr>
                        </thead>
                        <tbody>
                          {selectedPlan.narrative_rules.map((nr, i) => (
                            <tr key={i}>
                              <td>
                                <span className="badge badge-neutral">{nr.sheet}</span>
                              </td>
                              <td>
                                <strong>{nr.category}</strong>
                              </td>
                              <td>{nr.rule}</td>
                              <td style={{ color: "var(--text-secondary)", fontSize: 12 }}>
                                {nr.review_note}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {planSubTab === "diff" && (
                    <div className="card" style={{ background: "var(--surface-muted)" }}>
                      <p style={{ marginTop: 0 }}>
                        <strong>{selectedPlan.diff.summary}</strong>
                      </p>
                      {selectedPlan.diff.has_previous_plan && (
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                          <div>
                            <h4>Changed Rotation Assignments ({selectedPlan.diff.assignments_changed.length})</h4>
                            {selectedPlan.diff.assignments_changed.length === 0 ? (
                              <p style={{ color: "var(--text-muted)" }}>No student rotation changes.</p>
                            ) : (
                              <ul>
                                {selectedPlan.diff.assignments_changed.slice(0, 20).map((c, idx) => (
                                  <li key={idx}>
                                    <strong>{c.student_name}</strong> (Rot {c.rotation_stage}): {c.from} →{" "}
                                    <strong>{c.to}</strong>
                                  </li>
                                ))}
                              </ul>
                            )}
                          </div>
                          <div>
                            <h4>Modified Group Rosters ({selectedPlan.diff.groups_modified.length})</h4>
                            {selectedPlan.diff.groups_modified.length === 0 ? (
                              <p style={{ color: "var(--text-muted)" }}>No deployment group roster changes.</p>
                            ) : (
                              <ul>
                                {selectedPlan.diff.groups_modified.map((gm, idx) => (
                                  <li key={idx}>
                                    <strong>{gm.group}</strong>: {gm.previous_count} → {gm.current_count} interns
                                    {gm.order_only_change ? " (roster order updated)" : ""}
                                  </li>
                                ))}
                              </ul>
                            )}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}
            </>
          )}

          {/* ================================================================
              TAB 3: GENERATE LETTERS & LIVE PDF/DOCX PREVIEW
             ================================================================ */}
          {activeTab === "generate" && (
            <>
              {!overview?.active_plan ? (
                <div className="card">
                  <h2 className="card-title">No Active Deployment Plan</h2>
                  <p className="card-desc">
                    Import and activate a validated deployment workbook in the{" "}
                    <strong>Deployment plans</strong> tab first.
                  </p>
                  <button
                    className="btn btn-primary"
                    style={{ marginTop: 12 }}
                    onClick={() => setActiveTab("plans")}
                  >
                    Go to Deployment Plans
                  </button>
                </div>
              ) : (
                <>
                  {unmappedStudents.length > 0 && (
                    <div className="alert-banner alert-warning">
                      <div>
                        <strong>Unmapped Educational Students ({unmappedStudents.length}):</strong>{" "}
                        {unmappedStudents.map((s) => s.student_name).slice(0, 5).join(", ")}
                        {unmappedStudents.length > 5 ? "..." : ""} lack an assigned faculty supervisor. Educational
                        groups with unmapped students are blocked until mapped.
                      </div>
                      <button
                        className="btn btn-sm"
                        onClick={() => {
                          setProfileSubTab("mappings");
                          setActiveTab("profiles");
                        }}
                      >
                        Resolve Faculty Mappings →
                      </button>
                    </div>
                  )}

                  <div className="card">
                    <div className="filter-bar" style={{ justifyContent: "space-between", marginBottom: 0 }}>
                      <div style={{ display: "flex", flexWrap: "wrap", gap: 10, alignItems: "center" }}>
                        <div className="pill-tabs">
                          {["All", "Clinical", "Counseling", "Educational", "IO"].map((s) => (
                            <button
                              key={s}
                              className={`pill-tab ${settingFilter === s ? "active" : ""}`}
                              onClick={() => setSettingFilter(s)}
                            >
                              {s}
                            </button>
                          ))}
                        </div>

                        <select
                          className="select"
                          value={statusFilter}
                          onChange={(e) => setStatusFilter(e.target.value)}
                        >
                          <option value="All">All Statuses</option>
                          <option value="Ready">Ready Only</option>
                          <option value="Blocked">Blocked Only</option>
                          <option value="Issued">Already Issued</option>
                        </select>

                        <input
                          type="text"
                          className="input"
                          placeholder="Search HTE, faculty, date, or intern..."
                          value={unitSearch}
                          onChange={(e) => setUnitSearch(e.target.value)}
                          style={{ minWidth: 230 }}
                        />

                        <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5 }}>
                          <input
                            type="checkbox"
                            checked={includeIssued}
                            onChange={(e) => setIncludeIssued(e.target.checked)}
                          />
                          <span>Include already-issued groups</span>
                        </label>
                      </div>

                      <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                        <button className="btn btn-sm" onClick={handleSelectAllFilteredReady}>
                          Select Ready ({filteredUnits.filter((u) => u.ready).length})
                        </button>
                        <button
                          className="btn btn-sm"
                          onClick={() => setSelectedUnitKeys(new Set())}
                        >
                          Clear
                        </button>
                      </div>
                    </div>

                    <div
                      style={{
                        marginTop: 14,
                        paddingTop: 14,
                        borderTop: "1px solid var(--border)",
                        display: "flex",
                        flexWrap: "wrap",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 12,
                      }}
                    >
                      <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                        <input
                          type="text"
                          className="input"
                          placeholder="Optional batch label (e.g. Oct 2026 Full Batch)"
                          value={batchLabelInput}
                          onChange={(e) => setBatchLabelInput(e.target.value)}
                          style={{ width: 260 }}
                        />
                        <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5 }}>
                          <input
                            type="checkbox"
                            checked={markBatchIssued}
                            onChange={(e) => setMarkBatchIssued(e.target.checked)}
                          />
                          <span>Mark batch immediately as Issued</span>
                        </label>
                      </div>

                      <button
                        className="btn btn-primary"
                        disabled={generatingBatch || selectedUnitKeys.size === 0}
                        onClick={handleGenerateBatch}
                      >
                        <FolderArchive size={16} />
                        <span>
                          {generatingBatch
                            ? "Generating Word letters & ZIP..."
                            : `Generate ${selectedUnitKeys.size} Selected Letter(s) (.docx + ZIP + CSV)`}
                        </span>
                      </button>
                    </div>
                  </div>

                  <div className="split-workspace">
                    {/* Left Table of Letter Units */}
                    <div className="card" style={{ padding: 0, overflow: "hidden" }}>
                      <div className="table-wrap" style={{ border: "none", maxHeight: 700 }}>
                        <table>
                          <thead>
                            <tr>
                              <th style={{ width: 34 }}></th>
                              <th>Setting</th>
                              <th>HTE / Faculty Supervisor</th>
                              <th>Deployment Period</th>
                              <th>Interns</th>
                              <th>Hrs / Cols</th>
                              <th>Status</th>
                            </tr>
                          </thead>
                          <tbody>
                            {filteredUnits.map((u) => {
                              const isSelected = selectedUnitKeys.has(u.unit_key);
                              const isPreviewed = activePreviewUnit?.unit_key === u.unit_key;
                              const disabledCheck = !u.ready || (u.is_issued && !includeIssued);
                              return (
                                <tr
                                  key={u.unit_key}
                                  className={`selectable-row ${isPreviewed ? "selected-row" : ""}`}
                                  onClick={() =>
                                    overview.active_plan &&
                                    handleSelectPreviewUnit(overview.active_plan.id, u)
                                  }
                                >
                                  <td onClick={(e) => e.stopPropagation()}>
                                    <input
                                      type="checkbox"
                                      checked={isSelected}
                                      disabled={disabledCheck}
                                      onChange={() => toggleSelectUnit(u.unit_key)}
                                    />
                                  </td>
                                  <td>
                                    <span className="badge badge-setting">{u.setting}</span>
                                  </td>
                                  <td>
                                    <strong>{u.faculty_name || u.hte_code}</strong>
                                    <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>
                                      {u.recipient_name || "Missing recipient"}
                                      {u.thru_count > 0 ? ` • ${u.thru_count} Thru` : ""}
                                    </div>
                                  </td>
                                  <td>
                                    <div>
                                      {u.start_date} → {u.end_date}
                                    </div>
                                    <div style={{ fontSize: 11, color: "var(--text-muted)" }}>
                                      Issue: {u.issue_date} • Stage {u.rotation_stages.join(",")}
                                    </div>
                                  </td>
                                  <td>
                                    <strong>{u.student_count}</strong>
                                  </td>
                                  <td>
                                    {u.required_hours}h • {u.roster_columns} col
                                  </td>
                                  <td>
                                    {!u.ready ? (
                                      <span className="badge badge-blocked" title={u.blocking_reasons.join(" ")}>
                                        Blocked
                                      </span>
                                    ) : u.is_issued ? (
                                      <span className="badge badge-issued">Issued</span>
                                    ) : (
                                      <span className="badge badge-ready">Ready</span>
                                    )}
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>

                    {/* Right Live Document Preview Pane */}
                    <div className="preview-pane">
                      {!activePreviewUnit ? (
                        <div style={{ color: "var(--text-secondary)", padding: 20, textAlign: "center" }}>
                          Select any deployment group on the left to preview its generated Word (.docx) and
                          LibreOffice PDF pagination.
                        </div>
                      ) : (
                        <>
                          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                            <div>
                              <h3 className="card-title">{activePreviewUnit.display_target}</h3>
                              <div className="card-desc">
                                {activePreviewUnit.start_date} to {activePreviewUnit.end_date} •{" "}
                                {activePreviewUnit.student_count} intern(s) • {activePreviewUnit.required_hours}{" "}
                                required hours
                              </div>
                            </div>
                            <div className="pill-tabs">
                              <button
                                className={`pill-tab ${previewMode === "pdf" ? "active" : ""}`}
                                onClick={() => setPreviewMode("pdf")}
                              >
                                PDF Page Preview
                              </button>
                              <button
                                className={`pill-tab ${previewMode === "details" ? "active" : ""}`}
                                onClick={() => setPreviewMode("details")}
                              >
                                Field & Roster Inspector
                              </button>
                            </div>
                          </div>

                          {!activePreviewUnit.ready ? (
                            <div className="alert-banner alert-error">
                              <div>
                                <strong>Generation Blocked for This Group:</strong>
                                <ul style={{ margin: "6px 0 0", paddingLeft: 18 }}>
                                  {activePreviewUnit.blocking_reasons.map((r, i) => (
                                    <li key={i}>{r}</li>
                                  ))}
                                </ul>
                              </div>
                            </div>
                          ) : previewLoading ? (
                            <div style={{ padding: 40, textAlign: "center", color: "var(--text-secondary)" }}>
                              Rendering editable Word (.docx) from saved template and converting to PDF via local
                              LibreOffice...
                            </div>
                          ) : previewData ? (
                            <>
                              <div style={{ display: "flex", gap: 8 }}>
                                <a
                                  href={previewData.docx_url}
                                  download
                                  className="btn btn-primary btn-sm"
                                >
                                  <Download size={14} />
                                  <span>Download Editable .DOCX</span>
                                </a>
                                {previewData.pdf_url && (
                                  <a
                                    href={previewData.pdf_url}
                                    target="_blank"
                                    rel="noreferrer"
                                    className="btn btn-sm"
                                  >
                                    <Eye size={14} />
                                    <span>Open Rendered .PDF</span>
                                  </a>
                                )}
                              </div>

                              {previewMode === "pdf" && previewData.pdf_url ? (
                                <iframe
                                  title="Rendered Endorsement Letter PDF Preview"
                                  src={previewData.pdf_url}
                                  className="pdf-iframe"
                                />
                              ) : (
                                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                                  <div className="card" style={{ padding: 12, background: "var(--surface-muted)" }}>
                                    <div>
                                      <strong>Issue Date:</strong> {activePreviewUnit.issue_date}
                                    </div>
                                    <div>
                                      <strong>Recipient:</strong> {previewData.profile.recipient_name} —{" "}
                                      {previewData.profile.recipient_title}
                                    </div>
                                    <div>
                                      <strong>Institution:</strong> {previewData.profile.department_or_office}{" "}
                                      {previewData.profile.institution_line
                                        ? `(${previewData.profile.institution_line})`
                                        : ""}
                                    </div>
                                    {previewData.profile.thru_entries?.length > 0 && (
                                      <div style={{ marginTop: 6 }}>
                                        <strong>Thru Entries ({previewData.profile.thru_entries.length}):</strong>
                                        <ul style={{ margin: "4px 0 0", paddingLeft: 18 }}>
                                          {previewData.profile.thru_entries.map((t: ThruEntry, idx: number) => (
                                            <li key={idx}>
                                              <strong>Thru: {t.name}</strong> — {t.title}{" "}
                                              {t.department ? `(${t.department})` : ""}
                                            </li>
                                          ))}
                                        </ul>
                                      </div>
                                    )}
                                    <div style={{ marginTop: 6 }}>
                                      <strong>Salutation:</strong> {previewData.profile.salutation}{" "}
                                      {previewData.profile.greeting_line
                                        ? ` / ${previewData.profile.greeting_line}`
                                        : ""}
                                    </div>
                                    <div>
                                      <strong>Welcome Wording:</strong>{" "}
                                      <code>
                                        {activePreviewUnit.student_count === 1
                                          ? "As you welcome this psychology student-intern, ..."
                                          : `As you welcome these ${activePreviewUnit.student_count} psychology student-interns, ...`}
                                      </code>
                                    </div>
                                  </div>

                                  <div>
                                    <div style={{ fontWeight: 600, marginBottom: 6 }}>
                                      Left-Aligned Numbered Student Roster ({activePreviewUnit.roster_columns}{" "}
                                      {activePreviewUnit.roster_columns === 1 ? "Column" : "Columns"}):
                                    </div>
                                    <div
                                      className={`roster-columns-box ${
                                        activePreviewUnit.roster_columns === 2
                                          ? "roster-cols-2"
                                          : "roster-cols-1"
                                      }`}
                                    >
                                      {activePreviewUnit.roster.map((r, idx) => (
                                        <div key={r.normalized_name}>
                                          {idx + 1}. {r.student_name}
                                        </div>
                                      ))}
                                    </div>
                                  </div>
                                </div>
                              )}
                            </>
                          ) : null}
                        </>
                      )}
                    </div>
                  </div>
                </>
              )}
            </>
          )}

          {/* ================================================================
              TAB 4: RECIPIENTS, THRU ENTRIES & EDUCATIONAL FACULTY MAPPINGS
             ================================================================ */}
          {activeTab === "profiles" && (
            <>
              <div className="filter-bar" style={{ justifyContent: "space-between" }}>
                <div className="pill-tabs">
                  <button
                    className={`pill-tab ${profileSubTab === "recipients" ? "active" : ""}`}
                    onClick={() => setProfileSubTab("recipients")}
                  >
                    HTE Institution Recipients ({recipients.length})
                  </button>
                  <button
                    className={`pill-tab ${profileSubTab === "faculty" ? "active" : ""}`}
                    onClick={() => setProfileSubTab("faculty")}
                  >
                    Educational Faculty Supervisors ({facultyList.length})
                  </button>
                  <button
                    className={`pill-tab ${profileSubTab === "mappings" ? "active" : ""}`}
                    onClick={() => setProfileSubTab("mappings")}
                  >
                    Student-to-Faculty Mappings ({mappingsData?.total_mappings || 0})
                  </button>
                </div>
              </div>

              {profileSubTab === "recipients" && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h2 className="card-title">Host Training Establishment (HTE) Recipient Profiles</h2>
                      <p className="card-desc">
                        Maintain recipient names, titles, addresses, salutations, and optional multiple{" "}
                        <code>Thru:</code> entries. Missing required recipient fields block generation for that HTE.
                      </p>
                    </div>
                    <button
                      className="btn btn-primary btn-sm"
                      onClick={() =>
                        setEditingRecipient({
                          id: "",
                          setting: "Clinical",
                          hte_code: "",
                          folder_name: "",
                          institution_name: "",
                          recipient_name: "",
                          recipient_title: "",
                          department_or_office: "",
                          address_lines: [],
                          thru_entries: [],
                          salutation: "Dear Sir/Ma'am:",
                          greeting_line: "",
                          roster_columns: 2,
                          required_hours: 120,
                          duties_variant: "",
                          template_id: null,
                          updated_at: "",
                        })
                      }
                    >
                      <Plus size={14} />
                      <span>Add HTE Profile</span>
                    </button>
                  </div>

                  {editingRecipient && (
                    <form
                      onSubmit={handleSaveRecipient}
                      className="card"
                      style={{ background: "var(--surface-muted)", marginBottom: 18 }}
                    >
                      <h3 className="card-title" style={{ marginBottom: 12 }}>
                        Edit Recipient Profile: {editingRecipient.hte_code || "New HTE"}
                      </h3>
                      <div className="form-grid">
                        <div className="form-field">
                          <label>Setting</label>
                          <select
                            className="select"
                            value={editingRecipient.setting}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, setting: e.target.value })
                            }
                          >
                            <option value="Clinical">Clinical (120 hrs)</option>
                            <option value="Counseling">Counseling (100 hrs)</option>
                            <option value="IO">IO (120 hrs)</option>
                          </select>
                        </div>
                        <div className="form-field">
                          <label>Workbook HTE Code</label>
                          <input
                            className="input"
                            required
                            value={editingRecipient.hte_code}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, hte_code: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Output Folder Name</label>
                          <input
                            className="input"
                            required
                            value={editingRecipient.folder_name}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, folder_name: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Recipient Full Name & Credentials (Bold)</label>
                          <input
                            className="input"
                            required
                            value={editingRecipient.recipient_name}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, recipient_name: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Recipient Title / Designation</label>
                          <input
                            className="input"
                            required
                            value={editingRecipient.recipient_title}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, recipient_title: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Department / Office Line</label>
                          <input
                            className="input"
                            value={editingRecipient.department_or_office}
                            onChange={(e) =>
                              setEditingRecipient({
                                ...editingRecipient,
                                department_or_office: e.target.value,
                              })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Address / Institution Lines (one per line)</label>
                          <textarea
                            className="textarea"
                            rows={3}
                            value={(editingRecipient.address_lines || []).join("\n")}
                            onChange={(e) =>
                              setEditingRecipient({
                                ...editingRecipient,
                                address_lines: e.target.value
                                  .split("\n")
                                  .map((s) => s.trim())
                                  .filter(Boolean),
                              })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Salutation & Optional Greeting Line</label>
                          <input
                            className="input"
                            required
                            placeholder="e.g. Dear Dr. Rellon:"
                            value={editingRecipient.salutation}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, salutation: e.target.value })
                            }
                          />
                          <input
                            className="input"
                            style={{ marginTop: 6 }}
                            placeholder="Optional greeting line (e.g. Greetings!)"
                            value={editingRecipient.greeting_line}
                            onChange={(e) =>
                              setEditingRecipient({ ...editingRecipient, greeting_line: e.target.value })
                            }
                          />
                        </div>
                      </div>

                      {/* Thru Entries Editor */}
                      <div style={{ marginTop: 14 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                          <label style={{ fontWeight: 600, fontSize: 12.5 }}>
                            Optional Thru: Recipients ({editingRecipient.thru_entries.length})
                          </label>
                          <button
                            type="button"
                            className="btn btn-sm"
                            onClick={() =>
                              setEditingRecipient({
                                ...editingRecipient,
                                thru_entries: [
                                  ...editingRecipient.thru_entries,
                                  { name: "", title: "", department: "", extra_lines: [] },
                                ],
                              })
                            }
                          >
                            <Plus size={13} />
                            <span>Add Thru Line</span>
                          </button>
                        </div>

                        {editingRecipient.thru_entries.map((thru, idx) => (
                          <div
                            key={idx}
                            style={{
                              display: "grid",
                              gridTemplateColumns: "1fr 1fr 1fr auto",
                              gap: 8,
                              marginTop: 8,
                            }}
                          >
                            <input
                              className="input"
                              placeholder="Thru Name & Credentials"
                              value={thru.name}
                              onChange={(e) => {
                                const copy = [...editingRecipient.thru_entries];
                                copy[idx] = { ...thru, name: e.target.value };
                                setEditingRecipient({ ...editingRecipient, thru_entries: copy });
                              }}
                            />
                            <input
                              className="input"
                              placeholder="Title / Position"
                              value={thru.title}
                              onChange={(e) => {
                                const copy = [...editingRecipient.thru_entries];
                                copy[idx] = { ...thru, title: e.target.value };
                                setEditingRecipient({ ...editingRecipient, thru_entries: copy });
                              }}
                            />
                            <input
                              className="input"
                              placeholder="Department / Division (optional)"
                              value={thru.department}
                              onChange={(e) => {
                                const copy = [...editingRecipient.thru_entries];
                                copy[idx] = { ...thru, department: e.target.value };
                                setEditingRecipient({ ...editingRecipient, thru_entries: copy });
                              }}
                            />
                            <button
                              type="button"
                              className="btn btn-sm"
                              onClick={() => {
                                const copy = editingRecipient.thru_entries.filter((_, i) => i !== idx);
                                setEditingRecipient({ ...editingRecipient, thru_entries: copy });
                              }}
                            >
                              <Trash2 size={13} />
                            </button>
                          </div>
                        ))}
                      </div>

                      <div style={{ marginTop: 14, display: "flex", gap: 8 }}>
                        <button type="submit" className="btn btn-primary">
                          Save Recipient Profile
                        </button>
                        <button
                          type="button"
                          className="btn"
                          onClick={() => setEditingRecipient(null)}
                        >
                          Cancel
                        </button>
                      </div>
                    </form>
                  )}

                  <div className="table-wrap">
                    <table>
                      <thead>
                        <tr>
                          <th>Setting</th>
                          <th>HTE Code / Folder</th>
                          <th>Primary Recipient</th>
                          <th>Thru Entries</th>
                          <th>Salutation</th>
                          <th>Cols / Hours</th>
                          <th>Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {recipients.map((r) => (
                          <tr key={r.id}>
                            <td>
                              <span className="badge badge-setting">{r.setting}</span>
                            </td>
                            <td>
                              <strong>{r.hte_code}</strong>
                              <div style={{ fontSize: 11.5, color: "var(--text-muted)" }}>{r.folder_name}</div>
                            </td>
                            <td>
                              <strong>{r.recipient_name}</strong>
                              <div style={{ fontSize: 12, color: "var(--text-secondary)" }}>
                                {r.recipient_title} • {r.department_or_office}
                              </div>
                            </td>
                            <td>
                              {r.thru_entries?.length ? (
                                r.thru_entries.map((t, i) => (
                                  <div key={i} style={{ fontSize: 12 }}>
                                    <strong>Thru: {t.name}</strong> ({t.title})
                                  </div>
                                ))
                              ) : (
                                <span style={{ color: "var(--text-muted)" }}>None</span>
                              )}
                            </td>
                            <td>
                              {r.salutation}
                              {r.greeting_line ? ` (${r.greeting_line})` : ""}
                            </td>
                            <td>
                              {r.roster_columns} col • {r.required_hours} hrs
                            </td>
                            <td>
                              <button
                                className="btn btn-sm"
                                onClick={() => setEditingRecipient(r)}
                              >
                                Edit
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {profileSubTab === "faculty" && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h2 className="card-title">Educational Setting Faculty Supervisors</h2>
                      <p className="card-desc">
                        Educational deployment periods are split by assigned faculty supervisor (60 required hours,
                        2-column numbered roster).
                      </p>
                    </div>
                  </div>

                  {editingFaculty && (
                    <form
                      onSubmit={handleSaveFaculty}
                      className="card"
                      style={{ background: "var(--surface-muted)", marginBottom: 16 }}
                    >
                      <div className="form-grid">
                        <div className="form-field">
                          <label>Faculty Full Name with Credentials</label>
                          <input
                            className="input"
                            required
                            value={editingFaculty.full_name_with_credentials}
                            onChange={(e) =>
                              setEditingFaculty({
                                ...editingFaculty,
                                full_name_with_credentials: e.target.value,
                              })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Folder Name</label>
                          <input
                            className="input"
                            required
                            value={editingFaculty.folder_name}
                            onChange={(e) =>
                              setEditingFaculty({ ...editingFaculty, folder_name: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Title Line</label>
                          <input
                            className="input"
                            value={editingFaculty.title_line}
                            onChange={(e) =>
                              setEditingFaculty({ ...editingFaculty, title_line: e.target.value })
                            }
                          />
                        </div>
                        <div className="form-field">
                          <label>Salutation</label>
                          <input
                            className="input"
                            value={editingFaculty.salutation}
                            onChange={(e) =>
                              setEditingFaculty({ ...editingFaculty, salutation: e.target.value })
                            }
                          />
                        </div>
                      </div>
                      <div style={{ marginTop: 12, display: "flex", gap: 8 }}>
                        <button type="submit" className="btn btn-primary">
                          Save Faculty Profile
                        </button>
                        <button type="button" className="btn" onClick={() => setEditingFaculty(null)}>
                          Cancel
                        </button>
                      </div>
                    </form>
                  )}

                  <div className="table-wrap">
                    <table>
                      <thead>
                        <tr>
                          <th>Faculty Supervisor</th>
                          <th>Folder Name</th>
                          <th>Title & Department</th>
                          <th>Salutation</th>
                          <th>Mapped Interns</th>
                          <th>Hours / Cols</th>
                          <th>Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {facultyList.map((f) => (
                          <tr key={f.id}>
                            <td>
                              <strong>{f.full_name_with_credentials}</strong>
                            </td>
                            <td>{f.folder_name}</td>
                            <td>
                              {f.title_line} • {f.department_line}
                            </td>
                            <td>{f.salutation}</td>
                            <td>
                              <span className="badge badge-ready">
                                {f.mapped_student_count || 0} students
                              </span>
                            </td>
                            <td>
                              {f.required_hours} hrs • {f.roster_columns} cols
                            </td>
                            <td>
                              <button className="btn btn-sm" onClick={() => setEditingFaculty(f)}>
                                Edit
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {profileSubTab === "mappings" && mappingsData && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h2 className="card-title">Student-to-Faculty Supervisor Mappings (Educational Setting)</h2>
                      <p className="card-desc">
                        Preserves approved student-to-faculty assignments. Missing mappings are flagged for manual
                        coordinator resolution — students are never auto-distributed or rebalanced.
                      </p>
                    </div>
                    <input
                      type="text"
                      className="input"
                      placeholder="Filter student or faculty..."
                      value={mappingSearch}
                      onChange={(e) => setMappingSearch(e.target.value)}
                      style={{ minWidth: 240 }}
                    />
                  </div>

                  {mappingsData.unmapped_count > 0 && (
                    <div className="alert-banner alert-warning" style={{ marginBottom: 14 }}>
                      <div>
                        <strong>{mappingsData.unmapped_count} Unmapped Student(s) in Active Plan:</strong> Assign a
                        faculty supervisor below to unblock their Educational endorsement letter.
                      </div>
                    </div>
                  )}

                  <div className="table-wrap" style={{ maxHeight: 540 }}>
                    <table>
                      <thead>
                        <tr>
                          <th>Student Name</th>
                          <th>Educational Deployment Period</th>
                          <th>Assigned Faculty Supervisor</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(mappingsData.plan_educational_students?.length > 0
                          ? mappingsData.plan_educational_students
                          : mappingsData.all_mappings.map((m: any) => ({
                              student_name: m.display_student_name,
                              normalized_name: m.normalized_student_name,
                              start_date: "—",
                              end_date: "—",
                              faculty_id: m.faculty_id,
                              faculty_name: m.faculty_name,
                            }))
                        )
                          .filter((item: any) => {
                            if (!mappingSearch.trim()) return true;
                            const q = mappingSearch.toLowerCase();
                            return (
                              item.student_name.toLowerCase().includes(q) ||
                              (item.faculty_name || "").toLowerCase().includes(q)
                            );
                          })
                          .map((item: any) => (
                            <tr key={item.normalized_name}>
                              <td>
                                <strong>{item.student_name}</strong>
                              </td>
                              <td>
                                {item.start_date} → {item.end_date}
                              </td>
                              <td>
                                <select
                                  className="select"
                                  value={item.faculty_id || ""}
                                  onChange={(e) =>
                                    handleAssignStudentFaculty(item.student_name, e.target.value)
                                  }
                                >
                                  <option value="">-- Unassigned (Blocked) --</option>
                                  {facultyList.map((f) => (
                                    <option key={f.id} value={f.id}>
                                      {f.full_name_with_credentials}
                                    </option>
                                  ))}
                                </select>
                              </td>
                            </tr>
                          ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </>
          )}

          {/* ================================================================
              TAB 5: REUSABLE WORD TEMPLATES (ONE-TIME SETUP & VERSIONING)
             ================================================================ */}
          {activeTab === "templates" && (
            <>
              <div className="card">
                <div className="card-header">
                  <div>
                    <h2 className="card-title">One-Time Setup & Versioned Word Template Registry</h2>
                    <p className="card-desc">
                      Approved Word reference letters are converted into scrubbed reusable <code>.docx</code> templates
                      with named placeholders (<code>{"{{issue_date}}"}</code>, <code>{"{{student_name}}"}</code>,{" "}
                      <code>{"{{required_hours}}"}</code>, <code>{"{{welcome_count_clause}}"}</code>). Updating a
                      template creates a new version without altering previously generated letters.
                    </p>
                  </div>
                  <button
                    className="btn btn-primary"
                    onClick={handleBootstrapTemplates}
                    disabled={bootstrapping}
                  >
                    <RefreshCw size={15} />
                    <span>
                      {bootstrapping
                        ? "Refreshing templates..."
                        : "Sync / Bootstrap All 23 Variants from Reference Directory"}
                    </span>
                  </button>
                </div>

                <form
                  onSubmit={handleUploadReferenceTemplate}
                  className="filter-bar"
                  style={{
                    marginTop: 12,
                    paddingTop: 12,
                    borderTop: "1px solid var(--border)",
                  }}
                >
                  <strong style={{ fontSize: 12.5 }}>Register / Update Single Variant (.docx):</strong>
                  <select
                    className="select"
                    value={refUploadSetting}
                    onChange={(e) => setRefUploadSetting(e.target.value)}
                  >
                    <option value="Clinical">Clinical</option>
                    <option value="Counseling">Counseling</option>
                    <option value="Educational">Educational (Faculty)</option>
                    <option value="IO">IO</option>
                  </select>

                  {refUploadSetting === "Educational" ? (
                    <input
                      type="text"
                      className="input"
                      placeholder="Faculty Name with Credentials"
                      required
                      value={refUploadFaculty}
                      onChange={(e) => setRefUploadFaculty(e.target.value)}
                    />
                  ) : (
                    <input
                      type="text"
                      className="input"
                      placeholder="HTE Code (e.g. Clinical Atiman)"
                      required
                      value={refUploadHte}
                      onChange={(e) => setRefUploadHte(e.target.value)}
                    />
                  )}

                  <input
                    type="text"
                    className="input"
                    placeholder="Output Folder (e.g. ATIMAN)"
                    value={refUploadFolder}
                    onChange={(e) => setRefUploadFolder(e.target.value)}
                  />

                  <input type="file" name="ref_docx" accept=".docx" required className="input" />

                  <button type="submit" className="btn btn-primary btn-sm">
                    <Upload size={14} />
                    <span>Scrub & Save New Template Version</span>
                  </button>
                </form>
              </div>

              {samplePdfModalUrl && (
                <div className="card">
                  <div className="card-header">
                    <h3 className="card-title">Verified Sample Output PDF Preview</h3>
                    <button className="btn btn-sm" onClick={() => setSamplePdfModalUrl(null)}>
                      Close Preview
                    </button>
                  </div>
                  <iframe
                    title="Template Verified Sample PDF"
                    src={samplePdfModalUrl}
                    className="pdf-iframe"
                  />
                </div>
              )}

              <div className="card">
                <div className="filter-bar" style={{ justifyContent: "space-between", marginBottom: 14 }}>
                  <div className="pill-tabs">
                    {["All", "Clinical", "Counseling", "Educational", "IO"].map((s) => (
                      <button
                        key={s}
                        className={`pill-tab ${templateSettingFilter === s ? "active" : ""}`}
                        onClick={() => setTemplateSettingFilter(s)}
                      >
                        {s}
                      </button>
                    ))}
                  </div>

                  <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12.5, cursor: "pointer" }}>
                    <input
                      type="checkbox"
                      checked={showArchivedTemplates}
                      onChange={async (e) => {
                        const checked = e.target.checked;
                        setShowArchivedTemplates(checked);
                        await loadTemplatesView(checked);
                      }}
                    />
                    <span>Show archived version history</span>
                  </label>
                </div>

                <div className="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>Setting</th>
                        <th>Template Variant</th>
                        <th>Version</th>
                        <th>Roster Layout</th>
                        <th>Required Hours</th>
                        <th>Source Reference</th>
                        <th>Verify & Download</th>
                      </tr>
                    </thead>
                    <tbody>
                      {templates
                        .filter((t) => templateSettingFilter === "All" || t.setting === templateSettingFilter)
                        .map((t) => (
                        <tr key={t.id}>
                          <td>
                            <span className="badge badge-setting">{t.setting}</span>
                          </td>
                          <td>
                            <strong>{t.name}</strong>
                            <div style={{ fontSize: 11.5, color: "var(--text-muted)" }}>
                              Key: {t.template_key} • Folder: {t.folder_name}
                            </div>
                          </td>
                          <td>
                            <span className={`badge ${t.is_active ? "badge-active" : "badge-neutral"}`}>
                              v{t.version} {t.is_active ? "Active" : "Archived"}
                            </span>
                          </td>
                          <td>{t.roster_columns === 2 ? "2 Columns" : "1 Column"} (Left-aligned)</td>
                          <td>
                            <strong>{t.required_hours} hours</strong>
                          </td>
                          <td style={{ fontSize: 12 }}>{t.source_reference_filename}</td>
                          <td>
                            <div style={{ display: "flex", gap: 6 }}>
                              <button
                                className="btn btn-sm"
                                onClick={() =>
                                  setSamplePdfModalUrl(`/api/templates/${t.id}/sample-pdf?t=${Date.now()}`)
                                }
                              >
                                <Eye size={13} />
                                <span>Sample PDF</span>
                              </button>
                              <a
                                href={`/api/templates/${t.id}/sample-docx`}
                                download
                                className="btn btn-sm"
                              >
                                Sample .DOCX
                              </a>
                              <a
                                href={`/api/templates/${t.id}/download-template`}
                                download
                                className="btn btn-sm"
                              >
                                Template .DOCX
                              </a>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          )}

          {/* ================================================================
              TAB 6: GENERATION HISTORY & DRAFT / ISSUED LIFECYCLE
             ================================================================ */}
          {activeTab === "history" && (
            <>
              <div className="card">
                <div className="card-header">
                  <div>
                    <h2 className="card-title">Generated Endorsement Letter Batches</h2>
                    <p className="card-desc">
                      Separate <strong>Draft</strong> batches from <strong>Issued</strong> batches. Groups in Issued
                      batches are protected from accidental duplicate regeneration unless "Include already-issued
                      groups" is explicitly enabled.
                    </p>
                  </div>
                </div>

                {batches.length === 0 ? (
                  <p style={{ color: "var(--text-secondary)" }}>
                    No endorsement letter batches have been generated yet.
                  </p>
                ) : (
                  <div className="table-wrap">
                    <table>
                      <thead>
                        <tr>
                          <th>Batch Label</th>
                          <th>Plan</th>
                          <th>Letters / Endorsements</th>
                          <th>Created At</th>
                          <th>Status</th>
                          <th>Exports & Lifecycle</th>
                        </tr>
                      </thead>
                      <tbody>
                        {batches.map((b) => (
                          <tr
                            key={b.id}
                            className={`selectable-row ${selectedBatch?.id === b.id ? "selected-row" : ""}`}
                            onClick={() => loadHistoryView(b.id)}
                          >
                            <td>
                              <strong>{b.batch_label}</strong>
                            </td>
                            <td>{b.plan_label}</td>
                            <td>
                              <strong>{b.letter_count} letters</strong> ({b.student_deployment_count}{" "}
                              student-setting endorsements)
                            </td>
                            <td>{b.created_at.replace("T", " ").slice(0, 19)}</td>
                            <td>
                              <span
                                className={`badge ${
                                  b.status === "issued" ? "badge-issued" : "badge-draft"
                                }`}
                              >
                                {b.status.toUpperCase()}
                              </span>
                            </td>
                            <td onClick={(e) => e.stopPropagation()}>
                              <div style={{ display: "flex", gap: 6 }}>
                                <a
                                  href={`/api/batches/${b.id}/download-zip`}
                                  download
                                  className="btn btn-primary btn-sm"
                                >
                                  <Download size={13} />
                                  <span>ZIP Archive</span>
                                </a>
                                <a
                                  href={`/api/batches/${b.id}/download-csv`}
                                  download
                                  className="btn btn-sm"
                                >
                                  Index CSV
                                </a>
                                <button
                                  className="btn btn-sm"
                                  onClick={() => handleToggleBatchStatus(b)}
                                >
                                  Mark as {b.status === "issued" ? "Draft" : "Issued"}
                                </button>
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>

              {selectedBatch && selectedBatch.letters && (
                <div className="card">
                  <div className="card-header">
                    <div>
                      <h3 className="card-title">
                        Batch Letters: {selectedBatch.batch_label} ({selectedBatch.letters.length} files)
                      </h3>
                      <p className="card-desc">Output folder: {selectedBatch.output_dir}</p>
                    </div>
                  </div>

                  <div className="table-wrap" style={{ maxHeight: 520 }}>
                    <table>
                      <thead>
                        <tr>
                          <th>Setting</th>
                          <th>HTE / Faculty</th>
                          <th>Recipient</th>
                          <th>Deployment Dates</th>
                          <th>Interns</th>
                          <th>Template</th>
                          <th>Relative Path</th>
                          <th>Files</th>
                        </tr>
                      </thead>
                      <tbody>
                        {selectedBatch.letters.map((ltr) => (
                          <tr key={ltr.id}>
                            <td>
                              <span className="badge badge-setting">{ltr.setting}</span>
                            </td>
                            <td>
                              <strong>{ltr.faculty_name || ltr.hte_code}</strong>
                            </td>
                            <td>{ltr.recipient_name}</td>
                            <td>
                              {ltr.start_date} → {ltr.end_date}
                            </td>
                            <td>
                              <strong>{ltr.student_count}</strong> ({ltr.required_hours}h)
                            </td>
                            <td>v{ltr.template_version}</td>
                            <td style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>
                              {ltr.relative_docx_path}
                            </td>
                            <td>
                              <div style={{ display: "flex", gap: 6 }}>
                                <a
                                  href={`/api/letters/${ltr.id}/docx`}
                                  download
                                  className="btn btn-sm"
                                >
                                  .DOCX
                                </a>
                                <a
                                  href={`/api/letters/${ltr.id}/pdf`}
                                  target="_blank"
                                  rel="noreferrer"
                                  className="btn btn-sm"
                                >
                                  .PDF
                                </a>
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </>
          )}

          {/* ================================================================
              TAB 7: SETTINGS & LOCAL RENDERER STATUS
             ================================================================ */}
          {activeTab === "settings" && settingsData && (
            <div className="card">
              <div className="card-header">
                <div>
                  <h2 className="card-title">Private Local Workspace & PDF Renderer Configuration</h2>
                  <p className="card-desc">
                    All student records, workbooks, recipient/faculty profiles, reusable Word templates, and generated
                    letters are stored outside the source repository in your private Windows user directory.
                  </p>
                </div>
              </div>

              <div className="form-grid">
                <div className="card" style={{ background: "var(--surface-muted)" }}>
                  <h3 className="card-title">Private Local Storage Paths</h3>
                  <p style={{ margin: "8px 0" }}>
                    <strong>Data Directory:</strong>
                    <br />
                    <code>{settingsData.data_dir}</code>
                  </p>
                  <p style={{ margin: "8px 0" }}>
                    <strong>SQLite Database:</strong>
                    <br />
                    <code>{settingsData.db_path}</code>
                  </p>
                  <p style={{ margin: "8px 0" }}>
                    <strong>Network Binding:</strong> Loopback only (<code>127.0.0.1</code>) • Zero cloud or AI calls
                  </p>
                </div>

                <div className="card" style={{ background: "var(--surface-muted)" }}>
                  <h3 className="card-title">Local DOCX-to-PDF Renderer Detection</h3>
                  <p style={{ margin: "8px 0" }}>
                    <strong>Active Renderer:</strong>{" "}
                    <span className="badge badge-ready">
                      {settingsData.renderer.active_renderer.toUpperCase()}
                    </span>
                  </p>
                  <p style={{ margin: "8px 0" }}>
                    <strong>LibreOffice (soffice.exe):</strong>{" "}
                    {settingsData.renderer.libreoffice.installed
                      ? `${settingsData.renderer.libreoffice.version} (${settingsData.renderer.libreoffice.path})`
                      : "Not detected"}
                  </p>
                  <p style={{ margin: "8px 0" }}>
                    <strong>Microsoft Word:</strong>{" "}
                    {settingsData.renderer.msword.installed
                      ? settingsData.renderer.msword.path
                      : "Not detected"}
                  </p>
                  <p style={{ fontSize: 12, color: "var(--text-secondary)" }}>
                    {settingsData.renderer.dependency_note}
                  </p>

                  <div className="form-field" style={{ marginTop: 10 }}>
                    <label>Custom LibreOffice soffice.exe Path Override (Optional)</label>
                    <div style={{ display: "flex", gap: 8 }}>
                      <input
                        className="input"
                        style={{ flex: 1 }}
                        placeholder="C:\Program Files\LibreOffice\program\soffice.exe"
                        value={sofficeInput}
                        onChange={(e) => setSofficeInput(e.target.value)}
                      />
                      <button
                        className="btn btn-primary btn-sm"
                        onClick={async () => {
                          const updated = await api.updateSettings({
                            custom_soffice_path: sofficeInput,
                          });
                          setSettingsData(updated);
                          setBanner({ type: "success", text: "Updated local renderer settings." });
                        }}
                      >
                        Save
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>
      </main>
    </div>
  );
}
