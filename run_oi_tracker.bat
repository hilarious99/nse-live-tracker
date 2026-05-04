@echo off
chcp 65001 >nul
title NSE Live Tracker - Nifty 50 + OI Spurts
color 0A
echo.
echo  ============================================================
echo    NSE LIVE TRACKER  -  Nifty 50 + OI Spurts
echo    Sheet 1: Nifty 50 Live  |  Sheets 2-5: OI Spurts
echo  ============================================================
echo.

:: Check if Python is available
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo  [ERROR] Python is not installed or not in PATH.
    echo  Please install Python from https://python.org
    pause
    exit /b 1
)

:: Install/upgrade dependencies silently
echo  [1/2] Checking dependencies...
pip install -q -r "%~dp0requirements.txt"
if %errorlevel% neq 0 (
    echo  [ERROR] Failed to install dependencies.
    pause
    exit /b 1
)
echo  [1/2] Dependencies OK.
echo.

:: Run the tracker
echo  [2/2] Starting tracker...
echo  (Press Ctrl+C to stop)
echo.
python "%~dp0nse_oi_realtime.py"

echo.
echo  Tracker stopped.
pause
