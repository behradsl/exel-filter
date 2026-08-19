$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

python -m PyInstaller `
  --noconfirm `
  --clean `
  --onefile `
  --windowed `
  --name "FillPOOExcel" `
  --hidden-import pyodbc `
  --exclude-module pandas `
  --exclude-module numpy `
  --exclude-module sqlalchemy `
  --exclude-module matplotlib `
  --exclude-module scipy `
  --exclude-module IPython `
  --exclude-module jupyter `
  main.py

Copy-Item -Force "config.json" "dist\config.json"
Write-Host "Built: $PSScriptRoot\dist\FillPOOExcel.exe"
Write-Host "Keep config.json next to the exe and set server/database before running."
