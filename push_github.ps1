# Create GitHub repo "IUB-Automation" and push (run once after: gh auth login)
$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot

$gh = "C:\Program Files\GitHub CLI\gh.exe"
$git = "C:\Program Files\Git\bin\git.exe"
$repo = "IUB-Automation"

if (-not (Test-Path $gh)) {
    Write-Error "Install GitHub CLI: winget install GitHub.cli"
}

& $gh auth status 2>&1 | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host "Log in to GitHub first:" -ForegroundColor Yellow
    & $gh auth login -h github.com -p https -w
}

$remote = (& $git remote get-url origin 2>$null)
if ($remote -notmatch $repo) {
    & $git remote remove origin 2>$null
    & $git remote add origin "https://github.com/Dommygenius/$repo.git"
}

$exists = & $gh repo view "Dommygenius/$repo" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host "Creating repository: $repo" -ForegroundColor Cyan
    & $gh repo create $repo --public --description "IUB Automation — hourly DL/FTL health report" --source=. --remote=origin --push
} else {
    Write-Host "Repository exists — pushing main" -ForegroundColor Cyan
    & $git push -u origin main
}

Write-Host "Done: https://github.com/Dommygenius/$repo" -ForegroundColor Green
