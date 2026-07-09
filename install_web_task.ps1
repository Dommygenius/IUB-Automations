# Register Windows Task Scheduler job — keep IUB web dashboard running.
# Run as Administrator on the TIGO server.
#
#   .\install_web_task.ps1

param(
    [string]$TaskName = "IUB Web Dashboard",
    [int]$Port = 8080
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$runner = Join-Path $root "run_web.ps1"

if (-not (Test-Path -LiteralPath $runner)) {
    Write-Error "Not found: $runner"
}

$action = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$runner`"" `
    -WorkingDirectory $root

$trigger = New-ScheduledTaskTrigger -AtStartup

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -RestartCount 3 `
    -RestartInterval (New-TimeSpan -Minutes 1) `
    -ExecutionTimeLimit (New-TimeSpan -Days 365)

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Description "IUB live web dashboard — GSM_KPI.IUB_HRLY (port $Port)" `
    -Force

Write-Host "Scheduled task registered: $TaskName" -ForegroundColor Green
Write-Host "Starts at boot. Dashboard: http://<server-ip>:$Port/"
Write-Host "Set WEB_ACCESS_TOKEN in .env before exposing on the network."
Write-Host "Test now: .\run_web.ps1"
