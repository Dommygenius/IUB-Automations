@echo off
cd /d "%~dp0"
set GH=C:\Program Files\GitHub CLI\gh.exe
set GIT=C:\Program Files\Git\bin\git.exe
set REPO=IUB-Automations

"%GH%" auth status >nul 2>&1
if errorlevel 1 (
    echo.
    echo === GitHub login required (one time only) ===
    echo Browser will open. Approve access, then this script continues automatically.
    echo.
    "%GH%" auth login -h github.com -p https -w
)

"%GH%" repo view "Dommygenius/%REPO%" >nul 2>&1
if errorlevel 1 (
    echo Creating repo %REPO%...
    "%GH%" repo create %REPO% --public --description "IUB Automations - hourly DL/FTL health report" --source=. --remote=origin --push
) else (
    echo Pushing to %REPO%...
    "%GIT%" push -u origin main
)

echo.
echo Done: https://github.com/Dommygenius/%REPO%
pause
