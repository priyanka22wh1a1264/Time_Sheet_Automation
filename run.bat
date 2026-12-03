@echo off
REM One-click launcher for the Timesheet Reporting browser app.
REM
REM This machine blocks pip (Application Control policy), so we use the system
REM Python directly - openpyxl is already installed there. No virtual env needed.

cd /d "%~dp0"

python -c "import openpyxl" 2>nul
if errorlevel 1 (
    echo.
    echo ERROR: Python cannot find openpyxl, and pip is blocked on this machine.
    echo        Ask IT to install openpyxl for Python, then run this again.
    echo.
    pause
    exit /b 1
)

echo.
echo Starting the Timesheet Reporting app...
echo A browser will open at http://127.0.0.1:8000
echo Keep this window open while you use it. Close it (or press Ctrl+C) to stop.
echo.
python ui.py
pause
