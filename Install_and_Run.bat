@echo off
title Alocom Reporter - Setup and Run
cd /d "%~dp0"

echo ==================================================
echo   Alocom Reporter - Windows 10 Setup
echo ==================================================
echo.

set "PY_CMD="

python --version >nul 2>nul
if %errorlevel% equ 0 (
    set "PY_CMD=python"
) else (
    py -3 --version >nul 2>nul
    if %errorlevel% equ 0 (
        set "PY_CMD=py -3"
    )
)

if "%PY_CMD%"=="" (
    echo [ERROR] Python 3 is not installed or not added to PATH.
    echo.
    echo Please download and install Python 3.10+ from:
    echo   https://www.python.org/downloads/
    echo.
    echo IMPORTANT: Check "Add python.exe to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo [OK] Found Python: %PY_CMD%
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/3] Creating isolated virtual environment...
    %PY_CMD% -m venv .venv
    if %errorlevel% neq 0 (
        echo [ERROR] Failed to create virtual environment.
        pause
        exit /b 1
    )
)

echo [2/3] Installing required packages...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul 2>nul
".venv\Scripts\pip.exe" install -r requirements.txt
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Package installation failed. Please check your internet connection or VPN.
    pause
    exit /b 1
)

echo [3/3] Creating Desktop shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\AlocomReporter.lnk'); $s.TargetPath = '%~dp0Run.bat'; $s.WorkingDirectory = '%~dp0'; $s.IconLocation = '%~dp0icon.ico'; $s.WindowStyle = 7; $s.Save()" >nul 2>nul

echo.
echo [DONE] Setup complete! Launching Alocom Reporter...
start "" /b ".venv\Scripts\pythonw.exe" "%~dp0app.py"
timeout /t 2 >nul
exit /b 0
