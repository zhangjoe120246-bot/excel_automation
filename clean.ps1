$ErrorActionPreference = "Stop"

$paths = @(
    "build",
    "output\test_work",
    ".pytest_cache"
)

foreach ($path in $paths) {
    if (Test-Path $path) {
        Remove-Item -Recurse -Force $path
    }
}

Get-ChildItem -Recurse -Directory -Filter "__pycache__" | ForEach-Object {
    Remove-Item -Recurse -Force $_.FullName
}

Get-ChildItem -Recurse -File -Include "*.pyc","*.pyo" | ForEach-Object {
    Remove-Item -Force $_.FullName
}

Write-Output "Cleanup completed."
