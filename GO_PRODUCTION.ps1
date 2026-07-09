# Copy latest IUB code to the TIGO server production folder.
# Run on the server (or from dev if E: is mapped).
#
#   cd "D:\Projects Running\IUB_TEST"
#   .\GO_PRODUCTION.ps1
#
# Or target a custom path:
#   .\GO_PRODUCTION.ps1 -Dst "E:\Projects Running\IUB"

param(
    [string]$Dst = "E:\Projects Running\IUB",
    [string]$Src = ""
)

$ErrorActionPreference = "Stop"
$ExpectedBuild = "20260709-iub-web"

function Test-HasBuild([string]$Folder, [string]$Build) {
    $py = Join-Path $Folder "app.py"
    if (-not (Test-Path $py)) { return $false }
    $line = (Get-Content $py | Select-String "IUB_BUILD\s*=" | Select-Object -First 1).Line
    return ($line -and $line -match [regex]::Escape($Build))
}

if (-not $Src) {
    $Src = $PSScriptRoot
}
$Src = (Resolve-Path $Src).Path

if (-not (Test-HasBuild $Src $ExpectedBuild)) {
    Write-Host "WARN: Source build tag $ExpectedBuild not found in app.py — copying anyway." -ForegroundColor Yellow
}

if (-not (Test-Path $Dst)) {
    New-Item -ItemType Directory -Force -Path $Dst | Out-Null
    Write-Host "Created: $Dst"
}

$files = @(
    "app.py",
    "web_server.py",
    "requirements.txt",
    "config.example.env",
    "run_production.ps1",
    "run_web.ps1",
    "install_hourly_task.ps1",
    "install_web_task.ps1",
    "GO_PRODUCTION.ps1"
)

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host " IUB — GO PRODUCTION" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Source: $Src"
Write-Host "Target: $Dst"
Write-Host ""

foreach ($f in $files) {
    $from = Join-Path $Src $f
    if (-not (Test-Path $from)) {
        Write-Host "SKIP (missing): $f" -ForegroundColor DarkYellow
        continue
    }
    Copy-Item $from (Join-Path $Dst $f) -Force
    Write-Host "OK copied: $f" -ForegroundColor Green
}

New-Item -ItemType Directory -Force -Path (Join-Path $Dst "logs") | Out-Null

Write-Host ""
Write-Host "Next steps on server:" -ForegroundColor Cyan
Write-Host "  1. Copy config.example.env -> .env and set SQL_CONN / SMTP_PASS"
Write-Host "  2. pip install -r requirements.txt"
Write-Host "  3. .\run_production.ps1          (one live test)"
Write-Host "  4. .\install_hourly_task.ps1     (schedule hourly)"
Write-Host "  5. .\run_web.ps1                 (web dashboard for phone/browser)"
Write-Host "  6. .\install_web_task.ps1        (start dashboard at boot)"
Write-Host ""
