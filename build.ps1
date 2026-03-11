$ErrorActionPreference = "Stop"

if (-not (Test-Path ".\.venv\Scripts\python.exe")) {
    throw "Virtual environment not found. Create it first with: python -m venv .venv"
}

$python = ".\.venv\Scripts\python.exe"

& $python -m pip show pyinstaller *> $null
if ($LASTEXITCODE -ne 0) {
    & $python -m pip install pyinstaller
}

& $python -m PyInstaller `
    --name ExcelQuoteTool `
    --onefile `
    --windowed `
    --add-data "templates;templates" `
    --add-data "sample_data;sample_data" `
    app\main.py
