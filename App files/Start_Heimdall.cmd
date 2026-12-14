@echo off
if not exist "%~dp0Heimdall.ps1" (
    echo Heimdall could not start. Heimdall.ps1 is missing.
    echo Extract the full App files folder and run this launcher from there.
    pause >nul
    exit /b 1
)
if not exist "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" (
    echo Heimdall needs Windows PowerShell to start.
    pause >nul
    exit /b 1
)
start "" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -WindowStyle Hidden -STA -ExecutionPolicy Bypass -File "%~dp0Heimdall.ps1"
