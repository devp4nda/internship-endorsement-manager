# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for the portable Internship Endorsement Manager (one-folder, windowed).
# Build via packaging\build_portable.ps1 (which also adds LibreOffice + seed data).
from pathlib import Path
from PyInstaller.utils.hooks import collect_submodules

REPO = Path(SPECPATH).resolve().parent
ICON = REPO / "packaging" / "app_icon.ico"

hiddenimports = (
    collect_submodules("uvicorn")
    + collect_submodules("backend")
    + ["multipart", "python_multipart", "webview.platforms.edgechromium", "webview.platforms.winforms"]
)

a = Analysis(
    [str(REPO / "desktop_app.py")],
    pathex=[str(REPO)],
    binaries=[],
    datas=[
        (str(REPO / "frontend" / "dist"), "frontend/dist"),
        (str(ICON), "packaging"),
    ],
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=["pytest", "tkinter", "matplotlib", "numpy", "pandas", "IPython", "PyQt5", "PyQt6", "PySide2", "PySide6"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="InternshipEndorsementManager",
    debug=False,
    strip=False,
    upx=False,
    console=False,
    icon=str(ICON) if ICON.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="InternshipEndorsementManager",
)
