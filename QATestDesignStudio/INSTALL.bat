@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install_and_build.ps1"
if errorlevel 1 (
    echo.
    echo Installation encountered an error. See details above.
    pause
)
