@echo off
setlocal EnableDelayedExpansion

echo ============================================================
echo   M365 Mailbox PST Backup Suite - Environment Installer
echo ============================================================
echo.

cd /d "%~dp0"

set "PYTHON_CMD="

where py >nul 2>&1
if !errorlevel! equ 0 (
    py -3 -c "import sys; print(sys.version)" >nul 2>&1
    if !errorlevel! equ 0 (
        set "PYTHON_CMD=py -3"
    )
)

if not defined PYTHON_CMD (
    where python >nul 2>&1
    if !errorlevel! equ 0 (
        python -c "import sys; print(sys.version)" >nul 2>&1
        if !errorlevel! equ 0 (
            set "PYTHON_CMD=python"
        )
    )
)

if not defined PYTHON_CMD (
    echo [ERROR] Python 3 was not found on this machine.
    echo Please install Python 3.11+ from https://www.python.org/downloads/
    echo and re-run install.bat.
    if not defined NONINTERACTIVE pause
    exit /b 1
)

echo [1/3] Using Python: !PYTHON_CMD!
!PYTHON_CMD! --version

if not exist ".venv\Scripts\python.exe" (
    echo [2/3] Creating virtual environment in .venv ...
    !PYTHON_CMD! -m venv .venv
    if !errorlevel! neq 0 (
        echo [ERROR] Failed to create virtual environment.
        if not defined NONINTERACTIVE pause
        exit /b 1
    )
) else (
    echo [2/3] Reusing existing virtual environment in .venv ...
)

echo [3/3] Installing dependencies from requirements.txt ...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if !errorlevel! neq 0 (
    echo [WARN] Could not upgrade pip; continuing with current pip.
)

".venv\Scripts\python.exe" -m pip install -r requirements.txt
if !errorlevel! neq 0 (
    echo [ERROR] Dependency installation failed. Check network access and try again.
    if not defined NONINTERACTIVE pause
    exit /b 1
)

echo.
echo ============================================================
echo   Installation complete!
echo   Run PST Downloader:    .venv\Scripts\python.exe -m src.main
echo   Run Cloud Manager:     .venv\Scripts\python.exe -m src.cloud_manager_main
echo   Build standalone EXEs: build.bat
echo ============================================================
if not defined NONINTERACTIVE pause
exit /b 0
