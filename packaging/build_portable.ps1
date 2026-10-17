<#
.SYNOPSIS
  Builds the portable, zero-setup Internship Endorsement Manager package for sharing.

.DESCRIPTION
  Output: dist\InternshipEndorsementManager-Portable.zip containing

    InternshipEndorsementManager\
      InternshipEndorsementManager.exe   <- double-click to open (own window)
      _internal\                         <- bundled Python runtime + app code
      libreoffice\                       <- portable, trimmed LibreOffice for PDF previews (not installed)
      seed\                              <- templates + HTE recipients + faculty profiles (NO student data)
      README - START HERE.txt

  Steps: build frontend -> export privacy-checked seed -> PyInstaller -> copy trimmed LibreOffice -> zip.
  Everything is written under .\dist (git-ignored and excluded from the privacy test).
#>
param(
    [string]$LibreOfficeSource = "$env:USERPROFILE\Documents\Codex\2026-10-12\usi\work\renderer_library\SourceDir",
    [string]$NodeExe = "$env:USERPROFILE\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe",
    [switch]$SkipFrontend,
    [switch]$SkipZip
)

$ErrorActionPreference = "Stop"
$Repo = Split-Path -Parent $PSScriptRoot
$Python = Join-Path $Repo ".venv\Scripts\python.exe"
$Dist = Join-Path $Repo "dist"
$Staging = Join-Path $Dist "portable"
$AppDir = Join-Path $Staging "InternshipEndorsementManager"
$ZipPath = Join-Path $Dist "InternshipEndorsementManager-Portable.zip"

function Step($msg) { Write-Host "`n=== $msg ===" -ForegroundColor Cyan }

Set-Location $Repo

# 1. Frontend -------------------------------------------------------------
if (-not $SkipFrontend) {
    Step "Building frontend (vite)"
    Push-Location (Join-Path $Repo "frontend")
    & $NodeExe "node_modules\vite\bin\vite.js" build
    if ($LASTEXITCODE -ne 0) { throw "Frontend build failed." }
    Pop-Location
}
if (-not (Test-Path (Join-Path $Repo "frontend\dist\index.html"))) { throw "frontend\dist is missing." }

# 2. Icon -----------------------------------------------------------------
Step "Generating icon"
& $Python (Join-Path $Repo "packaging\make_icon.py")

# 3. PyInstaller ----------------------------------------------------------
Step "Packaging app with PyInstaller"
if (Test-Path $Staging) { Remove-Item $Staging -Recurse -Force }
& $Python -m PyInstaller --noconfirm --clean `
    --distpath $Staging `
    --workpath (Join-Path $Dist "_pyinstaller_work") `
    (Join-Path $Repo "packaging\InternshipEndorsementManager.spec")
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed." }

# 4. Seed (templates + HTE recipients + faculty; privacy-verified) ---------
Step "Exporting seed data (no student names)"
& $Python -m backend.seed_service export (Join-Path $AppDir "seed")
if ($LASTEXITCODE -ne 0) { throw "Seed export failed (see message above)." }

# 5. Portable LibreOffice (trimmed) ---------------------------------------
Step "Copying trimmed portable LibreOffice"
$LoSrc = Join-Path $LibreOfficeSource "LibreOffice"
$LoDst = Join-Path $AppDir "libreoffice"
if (-not (Test-Path (Join-Path $LoSrc "program\soffice.exe"))) { throw "LibreOffice not found at $LoSrc" }
$excludeDirs = @(
    "help", "readmes",
    "share\extensions",       # spell-check dictionaries & optional extensions
    "share\gallery", "share\template", "share\wizards",
    "program\resource",       # UI translations (English is built in)
    "program\__pycache__"
) | ForEach-Object { Join-Path $LoSrc $_ }
robocopy $LoSrc $LoDst /E /NFL /NDL /NJH /NJS /NP /XD @excludeDirs /XF "images_*.zip" "*.duplicate1" | Out-Null
if ($LASTEXITCODE -ge 8) { throw "robocopy failed copying LibreOffice ($LASTEXITCODE)." }
Copy-Item (Join-Path $LoSrc "share\config\images_colibre.zip") (Join-Path $LoDst "share\config\") -Force
# Visual C++ runtime DLLs (app-local) so LibreOffice runs even without the VC++ redistributable.
Get-ChildItem (Join-Path $LibreOfficeSource "System64") -Filter *.dll | Copy-Item -Destination (Join-Path $LoDst "program") -Force
# Metric-compatible fallback fonts (Calibri/Cambria/Arial/Times substitutes) for consistent PDFs.
$fontDst = Join-Path $LoDst "share\fonts\truetype"
New-Item -ItemType Directory -Force -Path $fontDst | Out-Null
Get-ChildItem (Join-Path $LibreOfficeSource "Fonts") -Include "Carlito*", "Caladea*", "Liberation*" -Recurse | Copy-Item -Destination $fontDst -Force

# 6. Readme ---------------------------------------------------------------
Copy-Item (Join-Path $Repo "packaging\README - START HERE.txt") $AppDir -Force

$sizeMb = [math]::Round(((Get-ChildItem $AppDir -Recurse -File | Measure-Object Length -Sum).Sum / 1MB), 1)
Write-Host "Portable folder size: $sizeMb MB"

# 7. Zip ------------------------------------------------------------------
if (-not $SkipZip) {
    Step "Creating zip"
    if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
    tar.exe -a -c -f $ZipPath -C $Staging "InternshipEndorsementManager"
    if ($LASTEXITCODE -ne 0) { throw "Zip creation failed." }
    $zipMb = [math]::Round((Get-Item $ZipPath).Length / 1MB, 1)
    Write-Host "Created $ZipPath ($zipMb MB)" -ForegroundColor Green
}
