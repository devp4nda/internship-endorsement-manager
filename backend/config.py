import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Dict, Any, Optional

APP_NAME = "Internship Endorsement Manager"
APP_VERSION = "1.0.0"

# Hide console windows for helper processes when running as a windowed .exe.
SUBPROCESS_NO_WINDOW_FLAGS = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def is_frozen_bundle() -> bool:
    """True when running from the packaged portable .exe (PyInstaller)."""
    return bool(getattr(sys, "frozen", False))


def get_app_root() -> Path:
    """
    Folder that contains the application. For the portable build this is the
    folder holding InternshipEndorsementManager.exe (with the bundled
    `libreoffice/` and `seed/` folders next to it); from source it is the repo root.
    """
    if is_frozen_bundle():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_resource_root() -> Path:
    """Folder holding bundled read-only resources (e.g. frontend/dist)."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass)
    return Path(__file__).resolve().parent.parent


def get_bundled_seed_dir() -> Optional[Path]:
    """Seed folder shipped with the portable build (templates + HTE/faculty profiles)."""
    env_seed = os.environ.get("IEM_SEED_DIR", "").strip()
    candidate = Path(env_seed) if env_seed else get_app_root() / "seed"
    return candidate if (candidate / "seed_manifest.json").is_file() else None

REQUIRED_HOURS: Dict[str, int] = {
    "Clinical": 120,
    "Counseling": 100,
    "Educational": 60,
    "IO": 120,
}

SETTING_FOLDER_NAMES: Dict[str, str] = {
    "Clinical": "CLINICAL SETTINGS",
    "Counseling": "COUNSELING SETTINGS",
    "Educational": "EDUCATIONAL SETTINGS",
    "IO": "I-O SETTINGS",
}


def get_data_dir() -> Path:
    """
    Resolve the dedicated private local data directory outside the application's
    source, public assets, tests, and Git repository.
    Can be overridden via IEM_DATA_DIR environment variable (e.g. for isolated tests).
    """
    env_dir = os.environ.get("IEM_DATA_DIR", "").strip()
    if env_dir:
        base = Path(env_dir).resolve()
    else:
        local_app_data = os.environ.get("LOCALAPPDATA")
        if local_app_data:
            base = Path(local_app_data) / "InternshipEndorsementManager"
        else:
            base = Path.home() / "AppData" / "Local" / "InternshipEndorsementManager"

    for sub in ("db", "workbooks", "templates", "batches", "previews", "profiles"):
        (base / sub).mkdir(parents=True, exist_ok=True)
    return base


def get_db_path() -> Path:
    return get_data_dir() / "db" / "endorsement_manager.db"


def find_libreoffice_path(custom_path: Optional[str] = None) -> Optional[Path]:
    """Detect LibreOffice soffice.exe on the local Windows system."""
    candidates = []
    if custom_path:
        candidates.append(Path(custom_path))
    env_path = os.environ.get("IEM_SOFFICE_PATH", "").strip()
    if env_path:
        candidates.append(Path(env_path))

    # Portable build: LibreOffice shipped next to the .exe (no installation required).
    candidates.append(get_app_root() / "libreoffice" / "program" / "soffice.exe")

    which_soffice = shutil.which("soffice") or shutil.which("soffice.exe")
    if which_soffice:
        candidates.append(Path(which_soffice))

    candidates.extend([
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path.home() / r"AppData\Local\Programs\LibreOffice\program\soffice.exe",
        Path.home() / r"Documents\Codex\2026-10-12\usi\work\renderer_library\SourceDir\LibreOffice\program\soffice.exe",
    ])

    for candidate in candidates:
        try:
            if candidate and candidate.is_file():
                return candidate.resolve()
        except OSError:
            continue
    return None


def find_msword_path() -> Optional[Path]:
    """Detect Microsoft Word WINWORD.EXE on the local Windows system."""
    candidates = [
        Path(r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"),
    ]
    which_word = shutil.which("winword") or shutil.which("WINWORD.EXE")
    if which_word:
        candidates.insert(0, Path(which_word))
    for candidate in candidates:
        try:
            if candidate.is_file():
                return candidate.resolve()
        except OSError:
            continue
    return None


def detect_renderer_status(custom_soffice_path: Optional[str] = None) -> Dict[str, Any]:
    """Return status and version info for local DOCX-to-PDF renderers."""
    lo_path = find_libreoffice_path(custom_soffice_path)
    word_path = find_msword_path()

    lo_version = None
    if lo_path:
        lo_version = "LibreOffice (installed)"
        try:
            bootstrap_ini = lo_path.parent / "bootstrap.ini"
            if bootstrap_ini.is_file():
                for line in bootstrap_ini.read_text(encoding="utf-8", errors="ignore").splitlines():
                    if line.startswith("ProductKey="):
                        val = line.split("=", 1)[1].strip()
                        if val:
                            lo_version = val
                            break
        except Exception:
            pass

    active_renderer = "libreoffice" if lo_path else ("msword" if word_path else "none")
    return {
        "available": bool(lo_path or word_path),
        "active_renderer": active_renderer,
        "libreoffice": {
            "installed": bool(lo_path),
            "path": str(lo_path) if lo_path else None,
            "version": lo_version,
        },
        "msword": {
            "installed": bool(word_path),
            "path": str(word_path) if word_path else None,
        },
        "dependency_note": (
            "PDF previews are rendered directly from the generated Word (.docx) files using a verified local renderer "
            "(LibreOffice headless conversion or Microsoft Word). No external or cloud conversion services are used."
        ),
    }
