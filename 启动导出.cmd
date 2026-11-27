@echo off
setlocal
title Late Check-in Export

set "SCRIPT_PATH=%~dp0export-unsigned.ps1"
if not exist "%SCRIPT_PATH%" (
    echo ERROR: export-unsigned.ps1 was not found.
    echo Expected path: "%SCRIPT_PATH%"
    echo.
    pause
    exit /b 2
)

powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -NoDialogs %*
set "EXPORT_EXIT_CODE=%ERRORLEVEL%"

if not "%EXPORT_EXIT_CODE%"=="0" (
    echo.
    echo Export failed. See the logs folder for details.
    pause
)

exit /b %EXPORT_EXIT_CODE%
