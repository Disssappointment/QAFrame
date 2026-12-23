@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0quick_install.ps1"
if errorlevel 1 (
    echo.
    echo Quick install encountered an error. See details above.
    pause
)
