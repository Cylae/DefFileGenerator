<#
.SYNOPSIS
    DefFileGenerator - PowerShell Developer Bootstrap Script
.DESCRIPTION
    Configures repository Git hooks and verifies environment & repo hygiene.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$PSNativeCommandUseErrorActionPreference = $false

$repoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $repoRoot
try {
    if (Test-Path ".githooks") {
        git config core.hooksPath .githooks
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
        Write-Host "[+] Configured Git hooks path: .githooks" -ForegroundColor Green
    }

    $candidates = @(
        (Join-Path $repoRoot ".venv\Scripts\python.exe")
    )
    $commonDir = (git rev-parse --git-common-dir 2>$null)
    if ($LASTEXITCODE -eq 0 -and $commonDir) {
        $commonRoot = Split-Path -Parent (Resolve-Path $commonDir).Path
        $candidates += (Join-Path $commonRoot ".venv\Scripts\python.exe")
    }

    $py = "python"
    foreach ($c in $candidates) {
        if (Test-Path $c) {
            $py = $c
            break
        }
    }

    & $py -m DefFileGenerator.main --version
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

    & $py scripts/dev_actions.py repo-hygiene
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

    Write-Host "[SUCCESS] Environment & repository hygiene verified." -ForegroundColor Cyan
} finally {
    Pop-Location
}
