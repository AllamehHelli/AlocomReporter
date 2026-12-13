@echo off
chcp 65001 >nul
title ساخت فایل اجرایی مستقل (EXE)
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo ابتدا یک بار Install_and_Run.bat را اجرا کنید.
    pause
    exit /b 1
)

echo در حال نصب PyInstaller و ساخت فایل اجرایی مستقل...
".venv\Scripts\pip.exe" install pyinstaller
".venv\Scripts\pyinstaller.exe" --noconfirm --onefile --windowed --name "AlocomReporter" --icon "icon.ico" --add-data "ui;ui" --add-data "icon.ico;." --collect-data tzdata app.py

if %errorlevel% equ 0 (
    echo.
    echo ==================================================
    echo   فایل اجرایی با موفقیت ساخته شد:
    echo   dist\AlocomReporter.exe
    echo ==================================================
    explorer "dist"
) else (
    echo [خطا] ساخت فایل EXE ناموفق بود.
)
pause
