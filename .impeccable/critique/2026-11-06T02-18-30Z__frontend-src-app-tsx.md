---
target: Internship Endorsement Manager frontend
total_score: 22
max_score: 40
na_heuristics: 
p0_count: 0
p1_count: 4
target_identity: "file:C:\\Users\\USER\\Documents\\Antigravity\\Endorsement Letter WebApp\\frontend\\src\\App.tsx"
target_fingerprint: "sha256:1285b9ee1febbd6e3dd6ae7fe7c7361de63189a1299d54d5019d6a0bb541b1ca"
target_path: "C:\\Users\\USER\\Documents\\Antigravity\\Endorsement Letter WebApp\\frontend\\src\\App.tsx"
timestamp: 2026-11-06T02-18-30Z
slug: frontend-src-app-tsx
---
Method: dual-agent (A: /root/design_review · B: /root/detector_evidence)

# Internship Endorsement Manager — frontend critique

The interface contains the right institutional safeguards and useful tools, but it asks less technical staff to understand its internal organization before they can complete their work. The biggest opportunity is to organize it around the coordinator's next task, with clear eligibility, review, and completion states.

Scope: existing React application, reviewed as an operational Windows interface. This is an expert walkthrough using synthetic records, not a usability study with staff or a verification of current production data.

## Design Specificity Verdict

The content is specific to this internship process: settings, required hours, exact deployment dates, faculty mappings, workbook reconciliation, and draft/issued protection. The familiar administrative visual foundation is appropriate. A more expressive visual style is not the main need; the task hierarchy needs work.

Assessment A formed its judgment without seeing detector results. Assessment B independently confirmed the misleading readiness count, form naming barriers, pointer-dependent detail access, and constrained table layout.

The bundled deterministic scan ran once against `frontend/src/App.tsx`: exit 0, zero findings, and no false positives. This only means its implemented source patterns were clean. It does not cancel the manually confirmed workflow and accessibility issues. CSS and the entire frontend were not included in that deterministic scan.

No user-visible overlay was injected: the available browser evaluation API is read-only. Both assessments used normal navigation, accessibility snapshots, read-only DOM evidence, and native screenshots instead.

## Design Health Score

| Heuristic | Score /4 | Main observation |
|---|---:|---|
| Visibility of system status | 2 | Active/status badges help, but ready counts disagree with selectable letters. |
| Match with the real world | 2 | Institutional terms fit; bootstrap, loopback, registry and internal tokens require translation. |
| User control and freedom | 2 | Cancel/clear exist; repair scope is explained afterward and some detail access is pointer-dependent. |
| Consistency and standards | 3 | Sidebar, cards, buttons, badges and forms are coherent. |
| Error prevention | 2 | Activation and issued protections are valuable; repair scope is unclear before action. |
| Recognition rather than recall | 2 | Staff must carry plan/recipient/mapping context across separate screens. |
| Flexibility and efficiency | 2 | Filters and batch actions help, but selection rules and row actions create friction. |
| Aesthetic and minimalist design | 2 | Setup, rules, technical detail and global actions compete with current work. |
| Error recognition and recovery | 3 | Concrete cells and correction suggestions help, but repeated findings are dense. |
| Help and documentation | 2 | Inline instructions explain features more than the next task. |
| **Total** | **22/40** | **Acceptable; significant improvements needed.** |

All ten heuristics apply. This is a qualitative expert assessment, not a measured user-performance result.

## Overall Impression and Strengths

The application feels like a capable internal console. Its strongest features should survive the revision:

1. Explicit activation acknowledgement, blocking findings, default issued exclusion, draft/issued history, and template versioning protect accuracy and traceability.
2. Diagnostics identify worksheets/cells and current/expected values, providing useful correction evidence.
3. Labeled navigation, named status badges, and consistent controls provide a workable visual foundation. A rebrand is not needed to simplify the workflow.

## Priority Issues

### 1. [P1] Ready counts do not match what can actually be selected

In the synthetic all-issued state, Overview reported 6/6 ready and 6 already issued. Generate letters offered Select Ready (6), while every selection checkbox was disabled under the default issued policy. Clicking the action left Generate 0 Selected disabled, without explaining the result.

The bulk-selection handler filters out issued units unless explicitly included, but the displayed count only checks technical readiness. This makes a correctly protected workflow look broken.

Fix: derive the count from the same eligibility rule as the action, distinguish ready-to-generate-now from already issued, and explain the zero-eligible state nearby. Preserve duplicate-issuance protection.

Source: `frontend/src/App.tsx:604`, `:3002`, `:3079`. Suggested command: `$impeccable clarify`.

### 2. [P1] Staff must choose a subsystem before understanding the next task

Eight primary navigation destinations and several persistent header actions compete with the ordinary endorsement workflow. Plan review adds five audit views, severity filters, and dense evidence. Setup instructions and technical language compete with current work.

The partial synthetic template registry intentionally triggers setup; this is not evidence that the completed production setup is broken. The issue is that the presentation does not clearly distinguish what is necessary for this plan from optional or occasional administration.

Fix: make Overview a state-based task list with one recommended next action, its reason, and unresolved requirements. Organize the main journey as import, review, resolve missing information, preview, generate/export. Group scheduling, setup, and detailed diagnostics as available secondary work rather than removing them. Group repeated daily capacity findings by HTE/date span before exposing individual rows.

Source: `frontend/src/App.tsx:807`, `:941`, `:1039`, `:1494`. Suggested commands: `$impeccable shape`, then `$impeccable distill` and `$impeccable clarify`.

### 3. [P1] Important controls are difficult to identify or reach without a pointer

Recipient editing had 18 form controls and no associated accessible names in the inspected DOM. Visible captions are present, but their sibling fields are not connected to them. Two Thru delete buttons were unnamed. Generate preview and history details depend on clickable table rows without an equivalent named detail button or link.

Fix: associate fields with explicit labels, uniquely name repeated controls and icon actions, and provide Review letter/View batch controls usable from the keyboard. Announce loading, errors, and successful saves meaningfully. Verify the whole workflow with keyboard and a screen reader afterward.

Source: `frontend/src/App.tsx:3081`, `:3375`, `:3606`, `:4166`. Suggested commands: `$impeccable harden`, followed by `$impeccable audit`.

Limits: these are observed semantic barriers. A full screen-reader or keyboard-only task test was not performed. The recipient editor is inline, so absence of dialog semantics is not itself a defect.

### 4. [P1] Repair promises certainty before explaining its scope

Blocked-plan copy says all errors can be fixed in one click. The action immediately invokes repair; the report appears afterward. The inspected findings included roster, capacity, and date-related issues, but staff cannot see a concise proposed scope before acting.

Fix: replace the blanket promise with accurate language, explain what the existing repair process preserves, separate mechanical corrections from decisions requiring review, and present the proposed changes before application where supported. Preserve activation acknowledgement. If a true preview requires backend support, scope that functional change separately rather than implying the frontend already provides it.

Source: `frontend/src/App.tsx:532`, `:1324`, `:2028`. Suggested commands: `$impeccable shape` and `$impeccable clarify`.

No repair was executed, so this finding concerns visible affordances and expectations, not a claim about actual repair correctness.

### 5. [P2] The fixed preview split hides important selection columns

At 1280 x 720, Generate's table measured about 674 px inside a 533 px wrapper. Hours/columns and status extended outside the visible table area. Assessment A also observed constrained status/date review at 1440 x 920 and the app's minimum 1024 x 700. There is contained horizontal scrolling, which is a workaround; whole-page overflow was not established.

Fix: use a full-width selection list with an on-demand preview drawer, or stack the preview at narrower desktop widths. Keep selection, host, full dates, and eligibility visible together; move secondary metadata into details. Reduce repeated header actions at smaller desktop sizes.

Source: `frontend/src/App.tsx:3059`, `frontend/src/styles.css:419`. Suggested commands: `$impeccable layout` and `$impeccable adapt`.

No P0 issue was established. Priority totals: four P1, one P2.

## Cognitive Load

The expert checklist indicated high cognitive load: seven of eight checks failed. Single focus, chunking, hierarchy, one decision at a time, minimal choices, working-memory support, and progressive disclosure need improvement. Visual grouping passed because cards, forms, tabs, and sections visibly relate information.

The counts of eight navigation destinations and five audit tabs are signals to examine grouping, not automatic reasons to remove capabilities. The design should preserve useful expert routes while making ordinary work more direct.

## Emotional Journey

Institutional identity and visible plan status create a credible start. Confidence drops while choosing among competing next actions, interpreting dense validation evidence, and encountering a Ready action that selects nothing. The draft/issued distinction and organized downloads can provide a strong finish if the success state clearly says what was produced, for which plan/groups, where to find it, and whether it is still a draft.

## Persona Red Flags

- Jordan, a first-time or less technical staff member: Bootstrap, Cell Diagnostician, placeholder tokens, and competing actions make the first click hard to choose.
- Alex, an experienced coordinator: the readiness-count mismatch wastes a step; repeated global actions and cramped rows slow batch review.
- Sam, a keyboard/screen-reader user: unnamed fields, unnamed repeated delete buttons, and pointer-only detail rows make identification and navigation harder.

## Minor Observations

- Small 11-12.5 px helper/metadata text needs review under Windows scaling and zoom.
- HTE is expanded on the recipient screen, but letter units, Hrs/Cols, Thru, and replacement diff are not consistently explained.
- Keep explicit text status labels and institutional terminology where they help; put raw paths and conversion mechanics in Settings or expandable details.
- The scheduler's dense capacity table and compressed date fields need a separately scoped layout pass if it remains in the revision.
- Actual error-message recovery, large cohorts, letter pagination, and real renderer performance were not verified. Synthetic minimal Word fixtures showed rendering delays; those delays are not established production faults.

## Questions to Consider

- Could the opening screen answer what must be done next for the current plan, while keeping scheduling and setup as occasional work?
- Can every letter-selection row show the host, full dates, and eligibility together?
- Which repair changes require an individual coordinator decision, rather than a broad reassurance?
