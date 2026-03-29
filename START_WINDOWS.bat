@echo off
title LeadScraper - Company Data Scraper
color 0A

echo.
echo  ==========================================
echo    LeadScraper - Company Data Scraper
echo  ==========================================
echo.

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python is not installed!
    echo  Download it from: https://python.org
    echo  Make sure to check "Add Python to PATH" during install.
    echo.
    pause
    exit /b 1
)

echo  [1/3] Installing Python packages...
pip install flask requests beautifulsoup4 openpyxl playwright -q --disable-pip-version-check
if errorlevel 1 (
    echo  ERROR: Failed to install packages. Check your internet connection.
    pause
    exit /b 1
)

echo  [2/3] Installing browser (required once, may take 1-2 min)...
python -m playwright install chromium
if errorlevel 1 (
    echo  WARNING: Browser install may have failed. The app will try again on startup.
)

echo  [3/3] Starting LeadScraper...
echo.
echo  ==========================================
echo   Open your browser and go to:
echo   http://localhost:5055
echo  ==========================================
echo.
echo  Keep this window open while using the app.
echo  Press Ctrl+C to stop.
echo.

REM Auto-open browser after 3 seconds
start /b cmd /c "timeout /t 3 /nobreak >nul && start http://localhost:5055"

python app.py
echo.
echo  LeadScraper stopped.
pause
