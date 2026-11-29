@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv" (
    py -m venv .venv
)
call .venv\Scripts\activate

py -m pip install --upgrade pip
py -m pip install -r requirements.txt

if not exist "Daily_tracker.xlsx" (
    echo ERROR: Copy your existing Daily_tracker.xlsx into this folder first.
    echo Do not use your production repository's workbook directly.
    pause
    exit /b 1
)

echo Starting RideTracker local test server...
py -m flask --app app run --host 127.0.0.1 --port 5000
pause
