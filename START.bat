@echo off
title CNH Polaris Hiring Tracker
color 1F
cls

echo.
echo  ============================================================
echo   CNH Polaris Hiring Tracker
echo  ============================================================
echo.

REM ── Check Python is installed ────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python not found!
    echo.
    echo  Please install Python 3 from:
    echo  https://www.python.org/downloads/
    echo.
    echo  IMPORTANT: During install, tick "Add Python to PATH"
    echo.
    pause
    exit /b
)

for /f "tokens=*" %%i in ('python --version 2^>^&1') do set PYVER=%%i
echo  Python  : %PYVER%

REM ── Check / install dependencies ─────────────────────────────
echo  Checking dependencies...
python -c "import flask, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo  Installing Flask and openpyxl...
    pip install flask openpyxl --quiet
    if errorlevel 1 (
        echo.
        echo  [ERROR] Failed to install packages.
        echo  Try running manually:  pip install flask openpyxl
        echo.
        pause
        exit /b
    )
    echo  Packages installed OK.
)

REM ── Create data folder if needed ─────────────────────────────
if not exist "data" mkdir data

REM ── Check if port 5000 is already in use ─────────────────────
netstat -ano | find ":5000 " | find "LISTENING" >nul 2>&1
if not errorlevel 1 (
    echo.
    echo  [WARNING] Port 5000 is already in use.
    echo  Try closing other apps, or edit server.py and change
    echo  PORT = 5000 to a different number like PORT = 8080
    echo.
    pause
)

REM ── Start the server ─────────────────────────────────────────
echo.
echo  Starting server on http://localhost:5000 ...
echo  Opening app in browser...
echo.
echo  ============================================================
echo   App is running!
echo.
echo   Browser  :  index.html (opening automatically)
echo   API      :  http://localhost:5000/api
echo   Export   :  http://localhost:5000/api/export
echo   Data     :  .\data\rmg_tracker.xlsx
echo.
echo   Keep this window OPEN while using the app.
echo   Press Ctrl+C to stop the server.
echo  ============================================================
echo.

REM Open index.html after 2 second delay
start "" cmd /c "timeout /t 2 /nobreak >nul && start "" index.html"

REM Run server (keeps window alive)
python server.py
