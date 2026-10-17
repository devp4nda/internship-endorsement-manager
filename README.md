# Internship Endorsement Manager

A private, local Windows web application for the **BS Psychology Internship Program at UM Tagum College**. It imports and validates internship deployment workbooks (`.xlsx`), reconciles **Student Rotation** against **Proposed Plotting** and **Capacity Audit**, and deterministically generates editable Word (`.docx`) and PDF endorsement letters from saved, reusable templates.

---

## Key Capabilities

1. **Cross-Sheet Workbook Validation & Reconciliation**
   - Treats **Student Rotation** as the authoritative assignment and date source and reconciles it against **Proposed Plotting** (written rosters, counts, and date spans) and **Capacity Audit** (summing capacity rows split across rotation stages for identical `(setting, HTE, start_date, end_date)` groups).
   - Flags missing/invalid dates, duplicate student identities, duplicate settings per student, overlapping rotations, roster/count disagreements, and capacity violations.
   - Displays narrative scheduling rules from **Assumptions and Rules** / **Assumptions** and **January Target** for human review without silently rescheduling placements.
   - Computes a replacement diff against the prior active plan and requires explicit coordinator acknowledgement before activating a plan.

2. **One-Time Setup of Reusable Word (`.docx`) Templates**
   - Converts approved Word reference letters into scrubbed reusable `.docx` templates stored privately in `%LOCALAPPDATA%\InternshipEndorsementManager\templates`.
   - Removes stale student names and old dates and replaces changing fields with named placeholders (`{{issue_date}}`, `{{recipient_block_bold}}`, `{{recipient_block_plain}}`, `{{salutation}}`, `{{start_date}}`, `{{end_date}}`, `{{student_name}}`, `{{required_hours}}`, `{{welcome_count_clause}}`) while preserving A4 page setup, institutional headers/logos, 1-column and 2-column numbered rosters, multiple `Thru:` blocks, duties wording, and signature blocks.
   - Reuses saved templates automatically across application restarts and future deployment plan imports. Updating a template creates a new version (`v2`, `v3`, ...) without altering previously generated letters.

3. **Deterministic Letter Generation & Local PDF Preview**
   - Groups interns by `setting + HTE + exact start date + exact end date`.
   - Splits **Educational** groups by assigned faculty supervisor (`60` hours, 2 columns) using maintained student-to-faculty mappings; flags any unmapped student as a blocking error without auto-distributing students.
   - Enforces approved required hours: **Clinical: 120**, **Counseling: 100**, **Educational: 60**, **All IO (including City Hall): 120**.
   - Preserves validated roster order (left-aligned) and updates singular/plural welcome wording (`this psychology student-intern` vs `these N psychology student-interns`).
   - Renders PDF previews directly from the generated `.docx` using local LibreOffice (`soffice.exe --headless`) and exports organized `.docx` folders, `Letter Index.csv`, and a batch `.zip` archive.
   - Separates `Draft` batches from `Issued` batches and excludes already-issued groups by default unless **"Include already-issued groups"** is checked.

4. **Strict Privacy & Offline Operation**
   - Binds strictly to `127.0.0.1` (loopback only) with zero cloud, account, or runtime AI calls.
   - Stores all workbooks, student records, recipient/faculty profiles, reusable templates, SQLite database, and generated batches in `%LOCALAPPDATA%\InternshipEndorsementManager` (outside the repository and test suite).

---

## Starting the Application on Windows

### Option 1: Double-Click Launcher (Recommended)
Double-click **`start-app.bat`** in the project root, or run:
```powershell
.\start-app.bat
```
This starts the local FastAPI + React production server at **`http://127.0.0.1:8000`** and opens your default desktop browser.

### Option 2: Manual Terminal Startup
```powershell
.\.venv\Scripts\python.exe -m uvicorn backend.main:app --host 127.0.0.1 --port 8000
```
Then open **`http://127.0.0.1:8000`** in your browser.

### Development Mode (Frontend Hot Reload)
If modifying the React/TypeScript frontend in `frontend/src`:
```powershell
cd frontend
pnpm run build
```

---

## Running Automated Tests
All automated tests in `tests/` use synthetic records in an isolated temporary directory and verify workbook validation rules, template scrubbing/versioning, Educational faculty splits, draft/issued protection, and repository privacy compliance:
```powershell
.\.venv\Scripts\python.exe -m pytest -v
```
