param([string]$Python = 'python')
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
& $Python -m PyInstaller --noconfirm --clean --windowed --onedir --name TireQuotationTool app.py
if ($LASTEXITCODE -ne 0) { throw "Build failed ($LASTEXITCODE)" }
