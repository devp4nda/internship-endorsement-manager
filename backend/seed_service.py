"""
Seed data for the portable (shareable) build.

A *seed* is the starting data shipped inside the portable .zip so a new
coordinator's copy is ready to use on first launch:

  * active reusable Word templates (+ their synthetic "SAMPLE INTERN" verification samples)
  * HTE recipient profiles
  * Educational faculty supervisor profiles

It deliberately EXCLUDES anything containing real student names:
deployment plans, plan assignments / rosters, student-to-faculty mappings,
generated batches/letters/previews, uploaded workbooks and local settings.
The roster names that were captured from the original reference letters
(`layout_metadata_json.sample_roster_names`) are blanked, and the export is
verified against every student name known to the source database before it
is written.

CLI (run from the repository root):
    python -m backend.seed_service export <target_seed_dir>
"""
import json
import re
import shutil
import sqlite3
import sys
import unicodedata
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set

from backend.config import APP_VERSION, get_data_dir, get_db_path
from backend.database import (
    _migrate_recipients_schema,
    db_session,
    init_db,
    set_setting,
    utc_now_iso,
)

SEED_FORMAT_VERSION = 1
MANIFEST_NAME = "seed_manifest.json"

# Metadata keys captured from reference letters that may hold real student names.
_SENSITIVE_META_KEYS = ("sample_roster_names",)


class SeedPrivacyError(RuntimeError):
    pass


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _norm(text: str) -> str:
    s = unicodedata.normalize("NFKD", str(text or "").upper())
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Z ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _docx_text(path: Path) -> str:
    parts: List[str] = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".xml"):
                parts.append(re.sub(r"<[^>]+>", " ", z.read(name).decode("utf-8", "replace")))
    return " ".join(parts)


def _known_student_name_variants(conn: sqlite3.Connection) -> Set[str]:
    """Normalized 'SURNAME GIVEN' and 'GIVEN SURNAME' variants of every known student."""
    raw: Set[str] = set()
    for sql in (
        "SELECT DISTINCT student_name FROM plan_assignments",
        "SELECT display_student_name FROM student_faculty_mappings",
    ):
        try:
            raw.update(r[0] for r in conn.execute(sql) if r[0])
        except sqlite3.OperationalError:
            pass
    variants: Set[str] = set()
    for name in raw:
        if "," in name:
            surname, given = name.split(",", 1)
            for v in (f"{surname} {given}", f"{given} {surname}"):
                nv = _norm(v)
                if len(nv) >= 6:
                    variants.add(nv)
        else:
            nv = _norm(name)
            if len(nv) >= 6:
                variants.add(nv)
    return variants


def _find_student_names(text: str, variants: Iterable[str]) -> int:
    hay = f" {_norm(text)} "
    return sum(1 for v in variants if f" {v} " in hay)


def _sanitize_template_row(row: Dict[str, Any]) -> Dict[str, Any]:
    meta = json.loads(row["layout_metadata_json"] or "{}")
    for key in _SENSITIVE_META_KEYS:
        if key in meta:
            meta[key] = []
    row["layout_metadata_json"] = json.dumps(meta)
    row["stored_template_path"] = Path(row["stored_template_path"]).name
    sample = row.get("sample_verified_docx_path")
    row["sample_verified_docx_path"] = Path(sample).name if sample else None
    row["sample_verified_pdf_path"] = None
    return row


# ---------------------------------------------------------------------------
# Export (run on the source coordinator's laptop while building the bundle)
# ---------------------------------------------------------------------------

def export_seed(target_dir: Path, db_path: Optional[Path] = None) -> Dict[str, Any]:
    target_dir = Path(target_dir)
    if target_dir.exists():
        shutil.rmtree(target_dir)
    (target_dir / "templates" / "verified_samples").mkdir(parents=True)

    src_db = db_path or get_db_path()
    init_db(src_db)
    conn = sqlite3.connect(str(src_db))
    conn.row_factory = sqlite3.Row
    try:
        recipients = [dict(r) for r in conn.execute("SELECT * FROM recipients ORDER BY setting, hte_code")]
        faculty = [dict(r) for r in conn.execute("SELECT * FROM faculty ORDER BY full_name_with_credentials")]
        templates = [dict(r) for r in conn.execute(
            "SELECT * FROM templates WHERE is_active = 1 ORDER BY setting, template_key"
        )]
        student_variants = _known_student_name_variants(conn)
    finally:
        conn.close()

    sanitized_templates: List[Dict[str, Any]] = []
    for tpl in templates:
        src_tpl = Path(tpl["stored_template_path"])
        if not src_tpl.is_file():
            raise FileNotFoundError(f"Template file missing for {tpl['id']}: {src_tpl}")
        shutil.copy2(src_tpl, target_dir / "templates" / src_tpl.name)

        src_sample = Path(tpl["sample_verified_docx_path"]) if tpl.get("sample_verified_docx_path") else None
        if src_sample and src_sample.is_file():
            shutil.copy2(src_sample, target_dir / "templates" / "verified_samples" / src_sample.name)
        else:
            tpl["sample_verified_docx_path"] = None
        sanitized_templates.append(_sanitize_template_row(tpl))

    manifest = {
        "seed_format_version": SEED_FORMAT_VERSION,
        "app_version": APP_VERSION,
        "created_at": utc_now_iso(),
        "contents": "Reusable templates, HTE recipient profiles and faculty profiles only. "
                    "No deployment plans, student rosters or student-to-faculty mappings.",
        "recipients": recipients,
        "faculty": faculty,
        "templates": sanitized_templates,
    }

    # ---- Privacy verification: no known student name may appear anywhere in the seed.
    hits = _find_student_names(json.dumps(manifest, ensure_ascii=False), student_variants)
    for docx in (target_dir / "templates").rglob("*.docx"):
        hits += _find_student_names(_docx_text(docx), student_variants)
    if hits:
        shutil.rmtree(target_dir, ignore_errors=True)
        raise SeedPrivacyError(
            f"Seed export aborted: {hits} occurrence(s) of real student names were detected in the seed data."
        )

    (target_dir / MANIFEST_NAME).write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return {
        "target_dir": str(target_dir),
        "templates": len(sanitized_templates),
        "recipients": len(recipients),
        "faculty": len(faculty),
        "student_names_checked": len(student_variants),
    }


# ---------------------------------------------------------------------------
# Import (runs automatically on first launch of the portable build)
# ---------------------------------------------------------------------------

def _insert_rows(conn: sqlite3.Connection, table: str, rows: List[Dict[str, Any]]) -> int:
    if not rows:
        return 0
    table_cols = {r[1] for r in conn.execute(f"PRAGMA table_info({table})")}
    count = 0
    for row in rows:
        cols = [c for c in row.keys() if c in table_cols]
        placeholders = ", ".join("?" for _ in cols)
        cur = conn.execute(
            f"INSERT OR IGNORE INTO {table} ({', '.join(cols)}) VALUES ({placeholders})",
            [row[c] for c in cols],
        )
        count += cur.rowcount
    return count


def import_seed_if_needed(seed_dir: Optional[Path]) -> Optional[Dict[str, Any]]:
    """
    Load the bundled seed into the local data folder, but only when this
    computer has no templates/recipients/faculty yet (i.e. first launch).
    Existing data is never overwritten.
    """
    if not seed_dir:
        return None
    manifest_path = Path(seed_dir) / MANIFEST_NAME
    if not manifest_path.is_file():
        return None

    init_db()
    with db_session() as conn:
        existing = sum(
            conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            for t in ("templates", "recipients", "faculty")
        )
    if existing:
        return None

    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    data_dir = get_data_dir()
    tpl_dir = data_dir / "templates"
    sample_dir = tpl_dir / "verified_samples"
    sample_dir.mkdir(parents=True, exist_ok=True)

    templates: List[Dict[str, Any]] = []
    for tpl in manifest.get("templates", []):
        tpl = dict(tpl)
        src = Path(seed_dir) / "templates" / tpl["stored_template_path"]
        dst = tpl_dir / tpl["stored_template_path"]
        shutil.copy2(src, dst)
        tpl["stored_template_path"] = str(dst)
        if tpl.get("sample_verified_docx_path"):
            s_src = Path(seed_dir) / "templates" / "verified_samples" / tpl["sample_verified_docx_path"]
            if s_src.is_file():
                s_dst = sample_dir / tpl["sample_verified_docx_path"]
                shutil.copy2(s_src, s_dst)
                tpl["sample_verified_docx_path"] = str(s_dst)
            else:
                tpl["sample_verified_docx_path"] = None
        tpl["sample_verified_pdf_path"] = None
        templates.append(tpl)

    with db_session() as conn:
        n_tpl = _insert_rows(conn, "templates", templates)
        n_fac = _insert_rows(conn, "faculty", manifest.get("faculty", []))
        n_rec = _insert_rows(conn, "recipients", manifest.get("recipients", []))
        _migrate_recipients_schema(conn)

    result = {
        "imported_at": utc_now_iso(),
        "seed_created_at": manifest.get("created_at"),
        "templates": n_tpl,
        "faculty": n_fac,
        "recipients": n_rec,
    }
    set_setting("seed_import", result)
    return result


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "export":
        print(json.dumps(export_seed(Path(sys.argv[2])), indent=2))
    else:
        print("Usage: python -m backend.seed_service export <target_seed_dir>")
        sys.exit(2)
