@echo off
rem Starts md-portal on the project's own Python and opens it in the browser.
rem Double-click this file, or make a desktop shortcut to it.
set "PORTAL_PYTHON=%~dp0..\runtime\python\python.exe"
if not exist "%PORTAL_PYTHON%" (
    echo md-portal runs on the project's own Python, which is not set up on this PC yet.
    echo In PowerShell 7, from the project folder, run:  pwsh runtime\Get-Python.ps1
    echo Then start the portal again. See runtime\README.md.
    pause
    exit /b 1
)
start "md-portal" /min "%PORTAL_PYTHON%" "%~dp0server.py"
