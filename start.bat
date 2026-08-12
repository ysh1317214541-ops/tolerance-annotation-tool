@echo off
setlocal

set "SCRIPT_PATH="
for %%F in ("%~dp0*.ps1") do (
    if exist "%%~fF" (
        if defined SCRIPT_PATH goto multiple_scripts
        set "SCRIPT_PATH=%%~fF"
    )
)

if not defined SCRIPT_PATH goto missing_script

echo Starting tolerance annotation tool...
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%SCRIPT_PATH%"
if errorlevel 1 (
    echo ERROR: PowerShell could not be started. Error code: %errorlevel%
    pause
    exit /b %errorlevel%
)

endlocal
exit /b 0

:missing_script
echo ERROR: No PowerShell script was found beside this launcher.
pause
exit /b 1

:multiple_scripts
echo ERROR: More than one PowerShell script was found beside this launcher.
pause
exit /b 1
