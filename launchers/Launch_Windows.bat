@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0.."

if exist "dist\app.exe" (
    start "" "dist\app.exe"
    exit /b 0
)

where python >nul 2>nul
if errorlevel 1 (
    echo Python 3 is not installed.
    echo Please download the prebuilt RTL-Fixer-Windows.exe from GitHub Releases, or install Python 3.10+.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\pythonw.exe" (
    echo [1/2] Setting up local environment...
    python -m venv .venv
    if errorlevel 1 (
        pause
        exit /b 1
    )
    ".venv\Scripts\pip.exe" install -q -r requirements.txt
    if errorlevel 1 (
        pause
        exit /b 1
    )
)

echo [2/2] Starting RTL Fixer...
start "" ".venv\Scripts\pythonw.exe" app.py
exit /b 0
