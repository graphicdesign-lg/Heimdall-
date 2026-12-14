@echo off
if not exist "%~dp0App files\Start_Heimdall.cmd" (
    echo Heimdall's launcher is missing. Extract the whole Heimdall - Send Off folder.
    pause
    exit /b 1
)
call "%~dp0App files\Start_Heimdall.cmd"
