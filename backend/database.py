import json
import re
import sqlite3
import unicodedata
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Generator, List, Optional

from backend.config import get_db_path


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def normalize_student_name(name: str) -> str:
    """
    Canonicalize student name for reliable matching across workbook sheets and
    approved faculty rosters while preserving original display names separately.
    """
    if not name:
        return ""
    s = str(name).strip().upper()
    # Normalize N-tilde to N for canonical comparison while keeping display name intact
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    # Remove punctuation differences (commas, periods) and collapse whitespace
    s = re.sub(r"[,\.\-]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value_json TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS plans (
    id TEXT PRIMARY KEY,
    plan_label TEXT NOT NULL,
    source_filename TEXT NOT NULL,
    stored_workbook_path TEXT NOT NULL,
    file_hash TEXT NOT NULL,
    coverage_start TEXT,
    coverage_end TEXT,
    student_count INTEGER NOT NULL,
    assignment_count INTEGER NOT NULL,
    group_count INTEGER NOT NULL,
    blocking_count INTEGER NOT NULL,
    warning_count INTEGER NOT NULL,
    info_count INTEGER NOT NULL,
    status TEXT NOT NULL,
    acknowledged_by TEXT,
    acknowledged_at TEXT,
    findings_json TEXT NOT NULL,
    narrative_rules_json TEXT NOT NULL,
    diff_json TEXT NOT NULL,
    sheet_summary_json TEXT NOT NULL,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS plan_assignments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    plan_id TEXT NOT NULL,
    student_no INTEGER,
    student_name TEXT NOT NULL,
    normalized_name TEXT NOT NULL,
    rotation_stage INTEGER NOT NULL,
    setting TEXT NOT NULL,
    hte_code TEXT NOT NULL,
    start_date TEXT NOT NULL,
    end_date TEXT NOT NULL,
    plotting_order INTEGER,
    FOREIGN KEY(plan_id) REFERENCES plans(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_plan_assignments_plan ON plan_assignments(plan_id);

CREATE TABLE IF NOT EXISTS deployment_groups (
    id TEXT PRIMARY KEY,
    plan_id TEXT NOT NULL,
    setting TEXT NOT NULL,
    hte_code TEXT NOT NULL,
    start_date TEXT NOT NULL,
    end_date TEXT NOT NULL,
    rotation_stages_json TEXT NOT NULL,
    student_count INTEGER NOT NULL,
    capacity INTEGER,
    roster_json TEXT NOT NULL,
    FOREIGN KEY(plan_id) REFERENCES plans(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_deployment_groups_plan ON deployment_groups(plan_id);

CREATE TABLE IF NOT EXISTS recipients (
    id TEXT PRIMARY KEY,
    setting TEXT NOT NULL,
    hte_code TEXT NOT NULL UNIQUE,
    folder_name TEXT NOT NULL,
    institution_name TEXT NOT NULL,
    recipient_name TEXT NOT NULL,
    recipient_title TEXT NOT NULL,
    department_or_office TEXT NOT NULL,
    address_lines_json TEXT NOT NULL,
    thru_entries_json TEXT NOT NULL,
    salutation TEXT NOT NULL,
    greeting_line TEXT NOT NULL,
    roster_columns INTEGER NOT NULL DEFAULT 2,
    required_hours INTEGER NOT NULL,
    duties_variant TEXT NOT NULL,
    template_id TEXT,
    capacity INTEGER NOT NULL DEFAULT 5,
    workweek_days INTEGER NOT NULL DEFAULT 5,
    first_placement_capacity INTEGER,
    first_placement_cutoff TEXT,
    is_active INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS faculty (
    id TEXT PRIMARY KEY,
    full_name_with_credentials TEXT NOT NULL UNIQUE,
    folder_name TEXT NOT NULL,
    title_line TEXT NOT NULL,
    department_line TEXT NOT NULL,
    institution_line TEXT NOT NULL,
    salutation TEXT NOT NULL,
    roster_columns INTEGER NOT NULL DEFAULT 2,
    required_hours INTEGER NOT NULL DEFAULT 60,
    template_id TEXT,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS student_faculty_mappings (
    normalized_student_name TEXT PRIMARY KEY,
    display_student_name TEXT NOT NULL,
    faculty_id TEXT NOT NULL,
    source_note TEXT,
    updated_at TEXT NOT NULL,
    FOREIGN KEY(faculty_id) REFERENCES faculty(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS templates (
    id TEXT PRIMARY KEY,
    template_key TEXT NOT NULL,
    version INTEGER NOT NULL,
    is_active INTEGER NOT NULL DEFAULT 1,
    name TEXT NOT NULL,
    setting TEXT NOT NULL,
    hte_code TEXT,
    faculty_id TEXT,
    folder_name TEXT NOT NULL,
    source_reference_filename TEXT NOT NULL,
    stored_template_path TEXT NOT NULL,
    sample_verified_docx_path TEXT,
    sample_verified_pdf_path TEXT,
    roster_columns INTEGER NOT NULL,
    required_hours INTEGER NOT NULL,
    placeholders_json TEXT NOT NULL,
    layout_metadata_json TEXT NOT NULL,
    verified INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_templates_key ON templates(template_key, is_active);

CREATE TABLE IF NOT EXISTS generation_batches (
    id TEXT PRIMARY KEY,
    plan_id TEXT NOT NULL,
    plan_label TEXT NOT NULL,
    batch_label TEXT NOT NULL,
    status TEXT NOT NULL,
    letter_count INTEGER NOT NULL,
    student_deployment_count INTEGER NOT NULL,
    output_dir TEXT NOT NULL,
    zip_path TEXT,
    index_csv_path TEXT,
    created_at TEXT NOT NULL,
    issued_at TEXT,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS batch_letters (
    id TEXT PRIMARY KEY,
    batch_id TEXT NOT NULL,
    plan_id TEXT NOT NULL,
    group_id TEXT NOT NULL,
    letter_unit_key TEXT NOT NULL,
    setting TEXT NOT NULL,
    hte_code TEXT NOT NULL,
    faculty_id TEXT,
    faculty_name TEXT,
    recipient_name TEXT NOT NULL,
    recipient_title TEXT NOT NULL,
    institution_name TEXT NOT NULL,
    start_date TEXT NOT NULL,
    end_date TEXT NOT NULL,
    issue_date TEXT NOT NULL,
    student_count INTEGER NOT NULL,
    required_hours INTEGER NOT NULL,
    roster_columns INTEGER NOT NULL,
    template_id TEXT NOT NULL,
    template_version INTEGER NOT NULL,
    relative_docx_path TEXT NOT NULL,
    docx_path TEXT NOT NULL,
    pdf_path TEXT,
    status TEXT NOT NULL,
    roster_json TEXT NOT NULL,
    created_at TEXT NOT NULL,
    FOREIGN KEY(batch_id) REFERENCES generation_batches(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_batch_letters_batch ON batch_letters(batch_id);
CREATE INDEX IF NOT EXISTS idx_batch_letters_unit ON batch_letters(plan_id, letter_unit_key, status);
"""


def get_connection(db_path: Optional[Path] = None) -> sqlite3.Connection:
    target = db_path or get_db_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(target), timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA journal_mode = WAL;")
    return conn


@contextmanager
def db_session(db_path: Optional[Path] = None) -> Generator[sqlite3.Connection, None, None]:
    conn = get_connection(db_path)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def _migrate_recipients_schema(conn: sqlite3.Connection) -> None:
    columns = {r[1] for r in conn.execute("PRAGMA table_info(recipients)").fetchall()}
    if not columns:
        return
    if "capacity" not in columns:
        conn.execute("ALTER TABLE recipients ADD COLUMN capacity INTEGER NOT NULL DEFAULT 5")
    if "workweek_days" not in columns:
        conn.execute("ALTER TABLE recipients ADD COLUMN workweek_days INTEGER NOT NULL DEFAULT 5")
    if "first_placement_capacity" not in columns:
        conn.execute("ALTER TABLE recipients ADD COLUMN first_placement_capacity INTEGER")
    if "first_placement_cutoff" not in columns:
        conn.execute("ALTER TABLE recipients ADD COLUMN first_placement_cutoff TEXT")
    if "is_active" not in columns:
        conn.execute("ALTER TABLE recipients ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")

    # Rename Educational Setting to Educational UMTC across database tables
    for tbl in ("recipients", "templates", "faculty_mappings", "plan_assignments", "deployment_groups"):
        try:
            conn.execute(f"UPDATE {tbl} SET hte_code = 'Educational UMTC' WHERE hte_code = 'Educational Setting'")
        except Exception:
            pass

    # Backfill default capacities and workweeks for standard HTEs
    from backend.audit_engine import DEFAULT_HTE_MAP
    for hte_code, cfg in DEFAULT_HTE_MAP.items():
        conn.execute(
            """
            UPDATE recipients
            SET capacity = ?,
                workweek_days = ?,
                first_placement_capacity = COALESCE(first_placement_capacity, ?),
                first_placement_cutoff = COALESCE(first_placement_cutoff, ?)
            WHERE hte_code = ? AND capacity = 5 AND workweek_days = 5
            """,
            (
                cfg.get("capacity", 5),
                cfg.get("workweek_days", 5),
                cfg.get("first_placement_capacity"),
                cfg.get("first_placement_cutoff"),
                hte_code,
            ),
        )

    # If Counselling Assumpta is present in recipients, ensure Educational Assumpta is also present
    assumpta_counseling = conn.execute(
        "SELECT * FROM recipients WHERE hte_code = 'Counselling Assumpta'"
    ).fetchone()

    if assumpta_counseling:
        edu_assumpta = conn.execute(
            "SELECT * FROM recipients WHERE hte_code = 'Educational Assumpta'"
        ).fetchone()
        now_str = utc_now_iso()
        if not edu_assumpta:
            ac = dict(assumpta_counseling)
            counseling_duties = ac.get("duties_variant") or ""
            edu_duties = (
                counseling_duties.replace("100 hours", "60 hours")
                .replace("100", "60")
                .replace("Counseling Setting", "Educational Setting")
                .replace("Counselling Setting", "Educational Setting")
            )
            conn.execute(
                """
                INSERT INTO recipients (
                    id, setting, hte_code, folder_name, institution_name,
                    recipient_name, recipient_title, department_or_office,
                    address_lines_json, thru_entries_json, salutation, greeting_line,
                    roster_columns, required_hours, duties_variant, template_id,
                    capacity, workweek_days, first_placement_capacity, first_placement_cutoff,
                    is_active, updated_at
                ) VALUES (?, 'Educational', 'Educational Assumpta', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 60, ?, ?, 5, 5, NULL, NULL, 1, ?)
                """,
                (
                    "rec_educational_assumpta",
                    ac.get("folder_name") or "ASSUMPTA",
                    ac.get("institution_name") or "Assumpta School of Tagum",
                    ac.get("recipient_name") or "Directress / Principal",
                    ac.get("recipient_title") or "Principal",
                    ac.get("department_or_office") or "",
                    ac.get("address_lines_json") or "[]",
                    ac.get("thru_entries_json") or "[]",
                    ac.get("salutation") or "Dear Sister:",
                    ac.get("greeting_line") or "",
                    ac.get("roster_columns") or 2,
                    edu_duties,
                    ac.get("template_id"),
                    now_str,
                ),
            )
        else:
            conn.execute(
                """
                UPDATE recipients
                SET template_id = COALESCE(template_id, (SELECT template_id FROM recipients WHERE hte_code = 'Counselling Assumpta' AND template_id IS NOT NULL)),
                    duties_variant = CASE
                        WHEN duties_variant LIKE '%Counseling Setting%' OR duties_variant LIKE '%100 hours%' THEN
                            REPLACE(REPLACE(REPLACE(duties_variant, '100 hours', '60 hours'), 'Counseling Setting', 'Educational Setting'), 'Counselling Setting', 'Educational Setting')
                        ELSE duties_variant
                    END
                WHERE hte_code = 'Educational Assumpta'
                """
            )

    # Ensure IO Tagum ERRAO and IO Aquino are present in recipients if standard seed is populated
    io_umtc_rec = conn.execute(
        "SELECT * FROM recipients WHERE hte_code = 'IO UMTC'"
    ).fetchone()
    if io_umtc_rec:
        now_str = utc_now_iso()
        io_duties = (
            dict(io_umtc_rec).get("duties_variant")
            or (
                "The abovementioned interns have successfully complied with the pre-internship requirements; "
                "thus, they can work under your supervision with close monitoring. Each intern is required to "
                "render 120 hours of the Industrial Setting services tasks such as recruitment, employee relations, "
                "performance management, and administrative duties, to ensure a positive and productive workplace "
                "environment. Specifically, the intern should be thoroughly trained, guided, and supervised. "
                "Each intern will be evaluated by your personnel for the entire duration of his/her internship. "
                "You may use your own monitoring and evaluation mechanism, or you may use our form for this purpose. "
                "Please inform us if there is a necessity for any changes or recommendations you may affect relevant to this matter."
            )
        )
        io_tpl = dict(io_umtc_rec).get("template_id")

        tagum_errao = conn.execute(
            "SELECT * FROM recipients WHERE hte_code = 'IO Tagum ERRAO'"
        ).fetchone()
        if not tagum_errao:
            conn.execute(
                """
                INSERT INTO recipients (
                    id, setting, hte_code, folder_name, institution_name,
                    recipient_name, recipient_title, department_or_office,
                    address_lines_json, thru_entries_json, salutation, greeting_line,
                    roster_columns, required_hours, duties_variant, template_id,
                    capacity, workweek_days, first_placement_capacity, first_placement_cutoff,
                    is_active, updated_at
                ) VALUES (?, 'IO', 'IO Tagum ERRAO', 'TAGUM ERRAO', 'UM Tagum College',
                          'ROSELYN ANNE QUIJANO, DBA', 'Head - ERRAO', 'ERRAO',
                          '["Mabini Street, Tagum City"]', '[]', 'Dear Dr. Quijano:', 'Dear Dr. Quijano:',
                          2, 120, ?, ?, 2, 5, NULL, NULL, 1, ?)
                """,
                ("rec_io_tagum_errao", io_duties, io_tpl, now_str),
            )
        else:
            conn.execute(
                """
                UPDATE recipients
                SET recipient_name = 'ROSELYN ANNE QUIJANO, DBA',
                    recipient_title = 'Head - ERRAO',
                    institution_name = 'UM Tagum College',
                    salutation = 'Dear Dr. Quijano:',
                    greeting_line = 'Dear Dr. Quijano:'
                WHERE hte_code = 'IO Tagum ERRAO'
                """
            )

        io_aquino = conn.execute(
            "SELECT * FROM recipients WHERE hte_code = 'IO Aquino'"
        ).fetchone()
        if not io_aquino:
            conn.execute(
                """
                INSERT INTO recipients (
                    id, setting, hte_code, folder_name, institution_name,
                    recipient_name, recipient_title, department_or_office,
                    address_lines_json, thru_entries_json, salutation, greeting_line,
                    roster_columns, required_hours, duties_variant, template_id,
                    capacity, workweek_days, first_placement_capacity, first_placement_cutoff,
                    is_active, updated_at
                ) VALUES (?, 'IO', 'IO Aquino', 'AQUINO', 'Aquino',
                          '', '', '',
                          '[]', '[]', 'Dear Sir / Ma''am:', 'Dear Sir / Ma''am:',
                          2, 120, ?, ?, 1, 5, NULL, NULL, 1, ?)
                """,
                ("rec_io_aquino", io_duties, io_tpl, now_str),
            )


def init_db(db_path: Optional[Path] = None) -> None:
    with db_session(db_path) as conn:
        conn.executescript(SCHEMA_SQL)
        _migrate_recipients_schema(conn)


def get_setting(key: str, default: Any = None, db_path: Optional[Path] = None) -> Any:
    with db_session(db_path) as conn:
        row = conn.execute("SELECT value_json FROM settings WHERE key = ?", (key,)).fetchone()
        if not row:
            return default
        try:
            return json.loads(row["value_json"])
        except Exception:
            return default


def set_setting(key: str, value: Any, db_path: Optional[Path] = None) -> None:
    with db_session(db_path) as conn:
        conn.execute(
            """
            INSERT INTO settings (key, value_json, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(key) DO UPDATE SET
                value_json = excluded.value_json,
                updated_at = excluded.updated_at
            """,
            (key, json.dumps(value), utc_now_iso()),
        )


def row_to_dict(row: Optional[sqlite3.Row]) -> Optional[Dict[str, Any]]:
    if row is None:
        return None
    d = dict(row)
    for k in list(d.keys()):
        if k.endswith("_json") and isinstance(d[k], str):
            base_key = k[:-5]
            try:
                d[base_key] = json.loads(d[k])
            except Exception:
                d[base_key] = None
    return d
