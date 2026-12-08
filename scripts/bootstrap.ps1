<#
.SYNOPSIS
    DefFileGenerator - PowerShell Developer Bootstrap Script
.DESCRIPTION
    Configures repository Git hooks and verifies environment & repo hygiene.
#>

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $repoRoot
try {
    if (Test-Path ".githooks") {
        git config core.hooksPath .githooks
        Write-Host "[+] Configured Git hooks path: .githooks" -ForegroundColor Green
    }

    $venvPython = Join-Path $repoRoot ".venv\Scripts\python.exe"
    $py = if (Test-Path $venvPython) { $venvPython } else { "python" }

    & $py -m DefFileGenerator.main --version
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

    & $py scripts/dev_actions.py repo-hygiene
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

    Write-Host "[SUCCESS] Environment & repository hygiene verified." -ForegroundColor Cyan
} finally {
    Pop-Location
}
