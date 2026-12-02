$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Set-Location $ProjectRoot

$venvPython = Join-Path $ProjectRoot ".venv\Scripts\python.exe"

# Install when there is no environment, an earlier install failed, or requirements.txt changed.
$reqFile = Join-Path $ProjectRoot "requirements.txt"
$stamp = Join-Path $ProjectRoot ".venv\.requirements-installed"
$upToDate = (Test-Path $venvPython) -and (Test-Path $stamp) -and `
    ((Get-Content $stamp -Raw) -eq (Get-FileHash $reqFile -Algorithm SHA256).Hash)
if (-not $upToDate) {
    & (Join-Path $PSScriptRoot "install_requirements.ps1")
    if ($LASTEXITCODE -ne 0) { exit 1 }
}

$envFile = Join-Path $ProjectRoot ".env"
$envExample = Join-Path $ProjectRoot ".env.example"
if (-not (Test-Path $envFile) -and (Test-Path $envExample)) {
    Copy-Item $envExample $envFile
    Write-Host "Created .env from .env.example. Remember to set GEMINI_API_KEY in .env!" -ForegroundColor Yellow
}

Write-Host "Starting Adaptive Batch Image-to-Document Extractor at http://127.0.0.1:8000 ..." -ForegroundColor Green
# Rebuild static/tailwind.css if a page file changed (skipped quietly when offline).
& $venvPython tools/build_css.py --if-stale

# Open the browser once the server answers, not before.
Start-Job -ScriptBlock {
    for ($i = 0; $i -lt 60; $i++) {
        try {
            Invoke-WebRequest "http://127.0.0.1:8000/" -UseBasicParsing -TimeoutSec 1 | Out-Null
            Start-Process "http://127.0.0.1:8000"
            break
        } catch { Start-Sleep -Milliseconds 500 }
    }
} | Out-Null
& $venvPython -m uvicorn main:app --reload --host 127.0.0.1 --port 8000
