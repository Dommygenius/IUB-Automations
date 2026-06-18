# IUB hourly report — production runner (use on TIGO server).
# Logs each run under .\logs\
Set-Location -LiteralPath $PSScriptRoot
$ErrorActionPreference = "Stop"

$logDir = Join-Path $PSScriptRoot "logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logFile = Join-Path $logDir ("iub_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

# Optional local secrets file (not committed)
$envFile = Join-Path $PSScriptRoot ".env"
if (Test-Path -LiteralPath $envFile) {
    Get-Content -LiteralPath $envFile | ForEach-Object {
        $line = $_.Trim()
        if (-not $line -or $line.StartsWith("#")) { return }
        $eq = $line.IndexOf("=")
        if ($eq -lt 1) { return }
        $name = $line.Substring(0, $eq).Trim()
        $value = $line.Substring($eq + 1).Trim()
        if ($name) { Set-Item -Path "Env:$name" -Value $value }
    }
}

$script = Join-Path $PSScriptRoot "app.py"
if (-not (Test-Path -LiteralPath $script)) {
    Write-Error "Not found: $script"
    exit 1
}

if ($env:TEST_MAIL -eq "true" -or $env:TEST_MAIL -eq "1") {
    Write-Warning "TEST_MAIL is enabled — production run will NOT use full recipient list."
} else {
    $env:TEST_MAIL = "false"
}

Write-Host "IUB production run -> $logFile"
python $script 2>&1 | Tee-Object -FilePath $logFile
exit $LASTEXITCODE
