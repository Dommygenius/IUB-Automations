# IUB web dashboard — production runner (use on TIGO server).
# Serves the live dashboard for phone/browser access.
Set-Location -LiteralPath $PSScriptRoot
$ErrorActionPreference = "Stop"

$logDir = Join-Path $PSScriptRoot "logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logFile = Join-Path $logDir ("iub_web_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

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

$script = Join-Path $PSScriptRoot "web_server.py"
if (-not (Test-Path -LiteralPath $script)) {
    Write-Error "Not found: $script"
    exit 1
}

if (-not $env:WEB_PORT) { $env:WEB_PORT = "8080" }
if (-not $env:WEB_HOST) { $env:WEB_HOST = "0.0.0.0" }

Write-Host "IUB web dashboard -> http://localhost:$($env:WEB_PORT)/"
Write-Host "Logging to $logFile"
python $script 2>&1 | Tee-Object -FilePath $logFile
