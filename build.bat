@echo off
setlocal EnableDelayedExpansion

echo ============================================================
echo   M365 Mailbox PST Backup Suite - Windows EXE Builder
echo ============================================================
echo.

cd /d "%~dp0"

set "DL_VERSION=2.3.0"
set "DL_NAME=M365-PST-Downloader"
set "CM_VERSION=1.2.0"
set "CM_NAME=M365-PST-Cloud-Manager"

for %%P in ("%DL_NAME%.exe" "%CM_NAME%.exe") do (
    tasklist /FI "IMAGENAME eq %%~P" 2>nul | find /I "%%~P" >nul
    if !errorlevel! equ 0 (
        echo [ERROR] %%~P is currently running.
        echo Please close the app window first, then re-run build.bat.
        if not defined NONINTERACTIVE pause
        exit /b 1
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Virtual environment not found. Please run install.bat first.
    if not defined NONINTERACTIVE pause
    exit /b 1
)

set "ICON_ARG="
if exist "assets\app_icon.ico" (
    set "ICON_ARG=--icon=assets\app_icon.ico"
    echo [INFO] Using application icon: assets\app_icon.ico
)

set "DL_VER_ARG="
if exist "version_info.txt" set "DL_VER_ARG=--version-file=version_info.txt"

set "CM_VER_ARG="
if exist "cloud_manager_version_info.txt" set "CM_VER_ARG=--version-file=cloud_manager_version_info.txt"

echo [1/2] Building %DL_NAME% v%DL_VERSION% (--onefile --windowed) ...
".venv\Scripts\python.exe" -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name "%DL_NAME%" ^
    %ICON_ARG% ^
    %DL_VER_ARG% ^
    --paths "." ^
    --collect-data customtkinter ^
    --hidden-import=win32com.client ^
    --hidden-import=win32com.gen_py ^
    --hidden-import=win32timezone ^
    --hidden-import=win32crypt ^
    --hidden-import=win32security ^
    --hidden-import=ntsecuritycon ^
    --hidden-import=pythoncom ^
    --hidden-import=pywintypes ^
    --hidden-import=msal ^
    --hidden-import=msal_extensions ^
    --hidden-import=sqlite3 ^
    --add-data "assets;assets" ^
    src\main.py

if !errorlevel! neq 0 (
    echo [ERROR] PyInstaller build failed for %DL_NAME%.
    if not defined NONINTERACTIVE pause
    exit /b 1
)

echo [2/2] Building %CM_NAME% v%CM_VERSION% (--onefile --windowed) ...
".venv\Scripts\python.exe" -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name "%CM_NAME%" ^
    %ICON_ARG% ^
    %CM_VER_ARG% ^
    --paths "." ^
    --collect-data customtkinter ^
    --hidden-import=win32timezone ^
    --hidden-import=sqlite3 ^
    --add-data "assets;assets" ^
    src\cloud_manager_main.py

if !errorlevel! neq 0 (
    echo [ERROR] PyInstaller build failed for %CM_NAME%.
    if not defined NONINTERACTIVE pause
    exit /b 1
)

copy /Y "dist\%DL_NAME%.exe" "dist\%DL_NAME%-v%DL_VERSION%.exe" >nul
copy /Y "dist\%CM_NAME%.exe" "dist\%CM_NAME%-v%CM_VERSION%.exe" >nul

echo.
echo ============================================================
echo   Build succeeded!
echo   1. dist\%DL_NAME%.exe (v%DL_VERSION%)
echo   2. dist\%CM_NAME%.exe (v%CM_VERSION%)
echo ============================================================
if not defined NONINTERACTIVE pause
exit /b 0
