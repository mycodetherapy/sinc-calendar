$ErrorActionPreference = "Stop"

Set-Location (Split-Path $PSScriptRoot -Parent)

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

# One-file CLI binary
pyinstaller `
  --clean `
  --noconfirm `
  --onefile `
  --name "sinc-calendar-sync" `
  --workpath ".\\build" `
  --specpath ".\\build" `
  --distpath ".\\dist" `
  "sinc_calendar_sync\\cli.py"

Write-Host "Built: dist\\sinc-calendar-sync.exe"

