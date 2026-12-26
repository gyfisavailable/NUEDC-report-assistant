@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"

where pyw >nul 2>nul
if not errorlevel 1 (
    start "" pyw -3 "%~dp0NUEDC_gui.py"
    exit /b
)

where pythonw >nul 2>nul
if not errorlevel 1 (
    start "" pythonw "%~dp0NUEDC_gui.py"
    exit /b
)

echo Python 3 was not found. Install Python 3.9 or newer and try again.
pause
