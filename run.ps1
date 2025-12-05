$ErrorActionPreference = "Stop"

$venvActivate = Join-Path $PSScriptRoot ".venv/Scripts/Activate.ps1"
if (-not (Test-Path $venvActivate)) {
    Write-Warning "Ambiente virtuale non trovato in .venv. Crea/attiva il venv e installa le dipendenze con 'pip install -r requirements.txt'."
    exit 1
}

. $venvActivate
python -m app.main
