# House Activity Tracker — production runner
Set-Location -LiteralPath $PSScriptRoot
$ErrorActionPreference = "Stop"

$logDir = Join-Path $PSScriptRoot "logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logFile = Join-Path $logDir ("house_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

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

if (-not $env:WEB_PORT) { $env:WEB_PORT = "5050" }

Write-Host "House tracker -> http://localhost:$($env:WEB_PORT)/"
python (Join-Path $PSScriptRoot "app.py") 2>&1 | Tee-Object -FilePath $logFile
