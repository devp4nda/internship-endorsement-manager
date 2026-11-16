# Internship Endorsement Manager

<!-- impeccable:product-schema 1 -->

## Platform

web

The existing React interface runs locally on Windows, inside a pywebview window backed by Microsoft Edge WebView2 or in a desktop browser. The wrapper does not make this a native mobile interface. The desktop launcher currently opens at 1440 x 920 with a minimum window size of 1024 x 700; these are implementation facts, not newly agreed design requirements.

## Users

The primary user is the internship coordinator for the UM Tagum College BS Psychology internship program, working on a Windows computer. The user confirmed this on November 6, 2026.

The main frontend revision goal is to make the whole workflow simpler for less technical staff. This is a usability goal; it does not establish additional accounts, permissions, student access, or a multiuser service.

## Product Purpose

Help the coordinator turn a deployment workbook into checked, editable internship endorsement letters while maintaining accurate assignments, recipients, faculty mappings, required hours, institutional document content, and generation history.

Success means the coordinator can understand the current state, find the next necessary task, resolve missing information, review the result, and export the correct letters without needing technical knowledge of the application.

The current work initializes product context for a future frontend revision. The detailed screen changes and their acceptance criteria remain to be established through review and planning.

## Positioning

A private local tool tailored to UM Tagum College's BS Psychology internship process. It connects multi-sheet workbook reconciliation, setting-specific rules, reusable institutional Word templates, host recipients, and Educational faculty mappings in one workflow.

This is an administrative application used to complete work. No marketing, public hosting, cloud collaboration, or commercial service claims have been established.

## Operating Context

- Existing application source: `C:\Users\USER\Documents\Antigravity\Endorsement Letter WebApp`.
- The Codex chat workspace is a separate folder: `C:\Users\USER\Documents\ChatGPT\Psychology Internship Deployment Mobile App`. Do not confuse it with the application source.
- The handoff describes S.Y. 2026-2027, first semester. Current counts, plan status, generated letters, and outstanding recipient details must be read from current application data when needed; handoff figures are historical reports.
- The coordinator works with Excel deployment workbooks, host recipient details, faculty supervisor mappings, approved reference letters, reusable Word templates, PDF previews, and exported letter batches.
- Existing interface sections: Overview, Deployment plans, Schedule designer, Generate letters, Recipients & faculty, Templates, Generation history, and Settings.
- The ordinary endorsement workflow is to prepare templates and profiles, import and review a deployment plan, acknowledge the replacement changes before activation, resolve letter-readiness issues, preview and generate letters, and manage draft or issued batches.
- Scheduling, repair, and diagnostics are existing capabilities. Their presence does not authorize a frontend revision to silently alter assignments, dates, capacities, or exceptions.

## Capabilities and Constraints

### Existing capabilities supported by source and documentation

- Import and reconcile `.xlsx` workbooks across Student Rotation, Proposed Plotting, Capacity Audit, and Assumptions / Assumptions and Rules. January Target is optional contextual information.
- Treat Student Rotation as the authoritative source for assignments and dates; expose inconsistencies, blocking errors, warnings, informational findings, timeline audits, and workbook diagnostics for review.
- Keep explicit coordinator acknowledgement for activation and distinguish the active plan from imported or pending plans.
- Manage HTE recipient profiles, faculty profiles, and Educational student-to-faculty mappings.
- Maintain reusable, versioned Word templates derived from approved reference letters.
- Resolve letter groups by setting, HTE, and exact date range; split Educational groups by assigned supervisor and block generation when required mappings are missing.
- Preview generated Word output as PDF using a locally available renderer; export editable `.docx` letters, an index CSV, and a ZIP batch.
- Distinguish Draft and Issued batches and exclude already-issued groups by default unless the coordinator explicitly includes them.
- Provide schedule design, repair, and export tools as existing workflows whose detailed behavior needs separate review before revision.

### Durable constraints for future frontend work

- Preserve the existing business rules and output behavior unless the user explicitly authorizes a corresponding functional change.
- Required hours are Clinical 120, Counseling 100, Educational 60, and IO 120. The handoff specifies corresponding duty-day rules of 15, 13, 8, and 15. Workweeks, exclusions, capacities, grandfathered placements, and turnover exceptions remain governed by the validation and audit implementation; do not invent or reinterpret them in UI copy.
- Preserve approved letter content, institutional logos and headers, salutations, rosters, required hours, signature blocks, and Word template versioning.
- Operate locally with the backend bound to `127.0.0.1`. Existing documentation specifies no cloud, accounts, or runtime AI calls. Do not introduce runtime network-dependent assets or services as an incidental frontend change.
- Store private application data under `%LOCALAPPDATA%\InternshipEndorsementManager`, with `IEM_DATA_DIR` available for isolated testing. Keep development work separate from the coordinator's real records.
- Never commit workbooks, Word letters, databases, generated outputs, or student rosters to Git. Use synthetic records for demonstrations and tests. The handoff requires the privacy test before pushing.
- Do not describe reported handoff test results, generated ZIPs, or active-plan findings as newly verified evidence.

## Brand Commitments

The product name is Internship Endorsement Manager. Its institutional context is UM Tagum College, Department of Psychology, BS Psychology Internship Program.

Use clear, practical language suitable for less technical staff. Preserve factual institutional names and approved document content. No new palette, typography, visual reference, rebrand, or decorative direction has been approved during init.

## Evidence on Hand

- User-provided project handoff dated November 6, 2026, read in this chat. Its current-state claims have not been independently revalidated.
- Existing `README.md`, `frontend/package.json`, `frontend/vite.config.ts`, `frontend/index.html`, `frontend/src/App.tsx`, `frontend/src/styles.css`, `backend/config.py`, `desktop_app.py`, and `.gitignore` inspected during init.
- The current frontend uses React 18, TypeScript, Vite 6, Lucide React, and a custom CSS stylesheet. Tailwind is mentioned in the handoff but is not declared in the inspected frontend package; do not assume it is installed.
- Backend documentation identifies Python, FastAPI, SQLite, openpyxl, python-docx, and local document rendering. This init did not run the app, test the backend, inspect private databases, or visually verify rendered screens.
- Development entry: run the existing backend on `127.0.0.1:8000`; the frontend's `pnpm run dev` starts Vite on `127.0.0.1:5173` and proxies `/api` to the backend. Use isolated data for any future interactive development session.

## Product Principles

1. Make the next necessary task and its reason understandable without technical knowledge.
2. Separate blocking problems, reviewable warnings, and informational findings, with a clear path to resolution.
3. Keep selection, scope, readiness, and output status clear before actions that affect plans or letters.
4. Preserve institutional document accuracy, explicit coordinator decisions, and traceability across imports and generated batches.
5. Protect local student data and maintain offline operation throughout the workflow.

## Open Decisions

- The specific workflow pain points, screen priorities, and measurable acceptance criteria need the forthcoming critique and planning pass.
- Phone access, student self-service, simultaneous staff use, and new roles or accounts are not requested requirements.
- No product-specific accessibility standard, assistive technology need, language localization, or minimum supported browser version has been confirmed. Review accessibility during frontend work without claiming an approved standard.
- The visual system and any changes to navigation or screen structure will be decided after inspecting the rendered application. Init does not approve a visual replacement.
