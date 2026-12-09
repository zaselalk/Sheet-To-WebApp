# One-time setup for a native (no-Docker) instance on Windows.
# Usage:  powershell -ExecutionPolicy Bypass -File .\setup.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path .venv)) {
    python -m venv .venv
}
.\.venv\Scripts\python -m pip install -q -r backend\requirements.txt

npm install --prefix frontend
npm run build --prefix frontend

# Load this instance's environment (.env) for the current session
if (Test-Path .env) {
    Get-Content .env | ForEach-Object {
        if ($_ -match '^\s*([^#=]+)=(.*)$') { Set-Item -Path "env:$($matches[1].Trim())" -Value $matches[2].Trim() }
    }
    if (-not $env:DATABASE_URL) { $env:DATABASE_URL = "sqlite:///./backend/data.db" }
}

Write-Host ""
Write-Host "Setup complete. Start your instance with:"
Write-Host "  .\.venv\Scripts\python -m uvicorn app.main:app --app-dir backend --port 8000"
Write-Host "Then open http://127.0.0.1:8000"
