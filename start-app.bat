@echo off
setlocal
title Internship Endorsement Manager (Local Loopback Server)
cd /d "%~dp0"

set "VENV_PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%VENV_PYTHON%" (
    echo [ERROR] Python virtual environment not found at "%VENV_PYTHON%".
    pause
    exit /b 1
)

echo ============================================================================
echo   Internship Endorsement Manager - BS Psychology (UM Tagum College)
echo   Binding strictly to local loopback: http://127.0.0.1:8000
echo   Private Data Folder: %LOCALAPPDATA%\InternshipEndorsementManager
echo ============================================================================
echo.

start "" "http://127.0.0.1:8000"
"%VENV_PYTHON%" -m uvicorn backend.main:app --host 127.0.0.1 --port 8000
pause
