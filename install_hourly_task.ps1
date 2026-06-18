# Register Windows Task Scheduler job — IUB hourly report.
# Run as Administrator on the TIGO server.
#
#   .\install_hourly_task.ps1

param(
    [string]$TaskName = "IUB Hourly Health Report",
    [int]$MinutePastHour = 10
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$runner = Join-Path $root "run_production.ps1"

if (-not (Test-Path -LiteralPath $runner)) {
    Write-Error "Not found: $runner"
}

$action = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$runner`"" `
    -WorkingDirectory $root

$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).Date.AddMinutes($MinutePastHour) `
    -RepetitionInterval (New-TimeSpan -Hours 1) `
    -RepetitionDuration ([TimeSpan]::MaxValue)

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 15)

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Description "IUB DL/FTL hourly alert — GSM_KPI.IUB_HRLY" `
    -Force

Write-Host "Scheduled task registered: $TaskName" -ForegroundColor Green
Write-Host "Runs every hour at :$("{0:D2}" -f $MinutePastHour) past the hour"
Write-Host "Test now: .\run_production.ps1"
