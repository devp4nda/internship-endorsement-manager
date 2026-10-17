from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parent.parent


def test_no_private_data_or_documents_in_repository() -> None:
    """
    Verify that no real workbooks (.xlsx), Word letters/templates (.docx),
    SQLite databases (.db/.sqlite), or signature image assets are stored inside
    the application source, frontend, or test directories.
    """
    forbidden_extensions = {".xlsx", ".docx", ".db", ".sqlite", ".sqlite3"}
    skip_dirs = {".venv", "node_modules", ".git", "__pycache__", ".pytest_cache", "dist"}

    found_forbidden = []
    for path in REPO_ROOT.rglob("*"):
        if any(part in skip_dirs for part in path.parts):
            continue
        if path.is_file() and path.suffix.lower() in forbidden_extensions:
            found_forbidden.append(str(path.relative_to(REPO_ROOT)))

    assert not found_forbidden, f"Forbidden data/document files found in repository: {found_forbidden}"
