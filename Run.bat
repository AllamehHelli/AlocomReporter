@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" (
    call "%~dp0Install_and_Run.bat"
    exit /b
)
start "" /b ".venv\Scripts\pythonw.exe" "%~dp0app.py"
exit /b 0
