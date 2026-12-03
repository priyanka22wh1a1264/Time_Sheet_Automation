@echo off
REM Start the Timesheet app in SHARE mode so other laptops on the same office
REM network can open it in their browser - no copying, no install on their side.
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
echo Starting in SHARE mode. The window below prints the address to share.
echo (If Windows shows a Firewall prompt, click "Allow access".)
echo.
python ui.py --share
pause
