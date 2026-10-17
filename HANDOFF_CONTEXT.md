# Project Handoff Context: Internship Endorsement Manager

## 1. Purpose & Operating Model
- **Application Name**: **Internship Endorsement Manager** (BS Psychology Internship Program, UM Tagum College)
- **Operating Model**: Single-user, local Windows web application bound strictly to `127.0.0.1:8000` (loopback only, 100% offline capable, no external cloud or AI calls at runtime).
- **Core Capabilities**:
  1. Imports and validates internship deployment workbooks (`.xlsx`) by reconciling `Student Rotation` against `Proposed Plotting` and `Capacity Audit` (including split-stage capacity rows), extracting narrative rules from `Assumptions` / `January Target`, and computing replacement diffs.
  2. Performs a one-time setup of reusable Word (`.docx`) templates from approved reference letters, scrubbing changing values into named placeholders while preserving A4 page setup, headers/logos, signature images, 1-column/2-column numbered roster section breaks, and multiple bold `Thru:` entries.
  3. Deterministically generates editable Word (`.docx`) letters and headless LibreOffice `.pdf` previews, splitting `Educational` groups by assigned faculty supervisor (and blocking unmapped students without guessing).
  4. Exports organized batch folders (`CLINICAL SETTINGS`, `COUNSELING SETTINGS`, `EDUCATIONAL SETTINGS`, `I-O SETTINGS`), `Letter Index.csv`, and `.zip` archives with `draft` vs `issued` lifecycle protection.
- **Strict Privacy Boundary**:
  - **Application Code Repository**: `c:\Users\USER\Documents\Antigravity\Endorsement Letter WebApp` — contains **zero** real student names, `.xlsx` workbooks, `.docx` templates, or `.db` files (enforced by `tests/test_privacy.py`).
  - **Private Local Data Directory**: `%LOCALAPPDATA%\InternshipEndorsementManager` (`C:\Users\USER\AppData\Local\InternshipEndorsementManager`), overrideable via `IEM_DATA_DIR` for isolated tests.

---

## 2. Architecture & File Map

### Backend (`backend/` — Python 3.12, FastAPI, SQLite, `openpyxl`, OOXML processing)
- `backend/config.py`:
  - Resolves `%LOCALAPPDATA%\InternshipEndorsementManager` subdirectories (`db`, `templates`, `templates/verified_samples`, `plans`, `batches`, `previews`).
  - Defines required hours per setting (`Clinical: 120`, `Counseling: 100`, `Educational: 60`, `IO: 120` including `IO City` overriding an older `125` sample).
  - Defines `HTE_VARIANT_DEFINITIONS` and detects local LibreOffice (`soffice.exe`) and Microsoft Word (`WINWORD.EXE`).
- `backend/database.py`:
  - SQLite schema (`settings`, `plans`, `plan_assignments`, `deployment_groups`, `recipients`, `faculty`, `student_faculty_mappings`, `templates`, `generation_batches`, `batch_letters`) and `normalize_student_name`.
- `backend/validator.py`:
  - Parses and cross-reconciles `Student Rotation`, `Proposed Plotting`, and `Capacity Audit` (summing split-rotation capacity rows sharing identical `setting + hte + start_date + end_date`).
  - Computes plan replacement diffs (`compute_plan_diff`) and enforces human acknowledgement before plan activation.
- `backend/template_engine.py`:
  - Inspects approved reference `.docx` files (`extract_metadata_from_reference_docx`) and scrubs changing values into reusable templates (`create_reusable_template_from_docx`) with placeholders (`{{issue_date}}`, `{{recipient_block_bold}}`, `{{recipient_block_plain}}`, `{{salutation}}`, `{{start_date}}`, `{{end_date}}`, `{{student_name}}`, `{{required_hours}}`, `{{welcome_count_clause}}`).
  - Deterministically generates `.docx` letters (`generate_docx_from_template`) and converts `.docx` to `.pdf` via headless LibreOffice (`convert_docx_to_pdf`).
- `backend/setup_service.py`:
  - `register_reference_docx_as_template`: Supports `force_new_version: bool = False`.
    - When `force_new_version=False` (used during `bootstrap_from_approved_reference_directory`), reuses the existing active version (`reused_existing=True`) if `layout_metadata_json` and the stored `.docx` file match, avoiding duplicate `v2` versions on re-sync.
    - When `force_new_version=True` (used by `/api/templates/upload-reference`), archives the prior version and increments to `v2`, `v3`, etc., without altering previously generated letters.
  - `bootstrap_from_approved_reference_directory`: Discovers and registers all 10 HTE templates + 13 Educational faculty templates and imports approved student-to-faculty mappings.
- `backend/generation_service.py`:
  - Computes `letter_units` for a plan, splits `Educational` groups by mapped faculty supervisor, generates on-demand single-letter `.docx`/`.pdf` previews, and exports full batches (`draft` vs `issued`).
- `backend/main.py`:
  - FastAPI application serving `/api/*` endpoints and static frontend `frontend/dist`.

### Frontend (`frontend/` — React 19, TypeScript, Vite)
- `frontend/src/App.tsx`, `frontend/src/api.ts`, `frontend/src/types.ts`, `frontend/src/styles.css`, `frontend/vite.config.ts`.
- **7 Navigation Tabs**:
  1. **Overview**
  2. **Deployment Plans & Validation**
  3. **Generate & Preview Letters**
  4. **Batches & Export**
  5. **Recipients (HTEs)**
  6. **Educational Faculty & Mapping**
  7. **Templates (One-Time Setup)** — defaults to showing only **active** templates (`include_inactive=false`), with setting filter pills (**All**, **Clinical**, **Counseling**, **Educational**, **IO**) and a **Show archived version history** checkbox toggle.

### Launchers & Tests
- `start-app.bat`: Launches `uvicorn backend.main:app --host 127.0.0.1 --port 8000` and opens `http://127.0.0.1:8000`.
- `tests/test_app.py` & `tests/test_privacy.py`: 4 comprehensive pytest suites (all passing).

---

## 3. Current Verified State on Disk
1. **Templates (`%LOCALAPPDATA%\InternshipEndorsementManager`)**:
   - Cleanly bootstrapped to **23 `v1 Active` templates** (`0` archived versions):
     - **3 Clinical**: `Clinical Atiman` (ATIMAN), `Clinical BGH` (BGH), `Clinical Rubillar` (RUBILLAR)
     - **3 Counseling**: `Counselling ACFI` (ACFI), `Counselling Briz` (BRIZ), `Counselling LFNHS` (LFNHS)
     - **4 IO**: `IO City` (CITY HALL — normalized to 120 hours), `IO Choice` (NORMANDY CHOICE), `IO Copy` (NORMANDY COPY), `IO Normal` (NORMANDY RUBY)
     - **13 Educational Faculty Supervisors**: Dynamically registered with **161** approved student-to-faculty mappings.
2. **Active Deployment Plan (`%LOCALAPPDATA%\InternshipEndorsementManager`)**:
   - `Revised January 2027` (`Internship_Deployment_Plan_Revised_January_2027_Corrected_Plotting_v2.xlsx`) is imported, validated (`0` blocking errors, `161` students, `644` assignments, `73` deployment groups), and activated (`103` ready letter units, `0` blocked).
3. **Frontend & Tests**:
   - `frontend/dist` is freshly built (`vite build` configured with `preserveSymlinks: true` in `frontend/vite.config.ts` so builds succeed inside the Windows sandbox).
   - `pytest -v` passes all 4 test suites.

---

## 4. Machine-Specific Tool & Data Paths
- **Project Workspace**: `c:\Users\USER\Documents\Antigravity\Endorsement Letter WebApp`
- **Python (venv)**: `c:\Users\USER\Documents\Antigravity\Endorsement Letter WebApp\.venv\Scripts\python.exe`
- **Node.js Binary**: `C:\Users\USER\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe`
- **Vite CLI**: `c:\Users\USER\Documents\Antigravity\Endorsement Letter WebApp\frontend\node_modules\vite\bin\vite.js`
- **LibreOffice (`soffice.exe`)**: `C:\Users\USER\Documents\Codex\2026-10-12\usi\work\renderer_library\SourceDir\LibreOffice\program\soffice.exe`
- **Approved Reference Letters Source**: `C:\Users\USER\Documents\Codex\2026-10-12\usi\outputs\Latest Deployment Endorsement Letters`
- **Approved Faculty Mapping JSON**: `C:\Users\USER\Documents\Codex\2026-10-12\usi\work\faculty.json`
- **Latest Corrected Workbook**: `C:\Users\USER\Documents\Codex\2026-10-12\usi\outputs\Internship_Deployment_Plan_Revised_January_2027_Corrected_Plotting_v2.xlsx`

---

## 5. Portable Windows Package (Ready to Share)
- **Built Archive**: `dist\InternshipEndorsementManager-Portable.zip` (**242.9 MB** zipped; **708.7 MB** unzipped inside `dist\portable\InternshipEndorsementManager\`).
- **What Is Inside**:
  - `InternshipEndorsementManager.exe` ([`desktop_app.py`](file:///c:/Users/USER/Documents/Antigravity/Endorsement%20Letter%20WebApp/desktop_app.py)): Windowed desktop launcher (`pywebview` / Microsoft Edge WebView2) that starts the loopback-only FastAPI server (`127.0.0.1:8000`) in a background thread and opens the app in its own native desktop window. Closing the window stops the server automatically.
  - `libreoffice\`: Portable, trimmed LibreOffice 26.2 runtime (with app-local VC++ runtime DLLs and metric-compatible fallback fonts) for offline `.docx` → `.pdf` conversion with zero installation required.
  - `seed\`: Privacy-checked seed created by [`backend/seed_service.py`](file:///c:/Users/USER/Documents/Antigravity/Endorsement%20Letter%20WebApp/backend/seed_service.py) containing the **23 active reusable `.docx` templates** (+ synthetic `"SAMPLE INTERN"` verification samples), **HTE recipient profiles**, and **Educational faculty supervisor profiles**.
    - **Zero real student names**: Excludes all deployment plans, student rosters, student-to-faculty mappings, and `sample_roster_names` metadata, and verifies against all known student name variants before export.
    - Auto-imports on first launch into `%LOCALAPPDATA%\InternshipEndorsementManager` only when the database has no existing templates/recipients/faculty.
  - `README - START HERE.txt` ([`packaging/README - START HERE.txt`](file:///c:/Users/USER/Documents/Antigravity/Endorsement%20Letter%20WebApp/packaging/README%20-%20START%20HERE.txt)): Step-by-step instructions for the Program Head.
- **How to Rebuild Anytime**:
  - Run `powershell -ExecutionPolicy Bypass -File packaging\build_portable.ps1` ([`packaging/build_portable.ps1`](file:///c:/Users/USER/Documents/Antigravity/Endorsement%20Letter%20WebApp/packaging/build_portable.ps1)).

