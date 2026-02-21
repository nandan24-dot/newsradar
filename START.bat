@echo off
echo ============================================
echo   NewsRadar - Company Intelligence App
echo ============================================
echo.

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python not found!
    echo Download Python from https://python.org
    pause
    exit /b 1
)

REM Install dependencies
echo Installing dependencies...
pip install flask apscheduler anthropic requests openpyxl --quiet

echo.
echo Starting NewsRadar...
echo Open your browser at: http://localhost:5000
echo Press Ctrl+C to stop.
echo.
python app.py
pause
