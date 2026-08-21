@echo off
title Godrej Aerospace - CMM Report Automation
echo =================================================================
echo   Launching Godrej Aerospace CMM Report Automation GUI...
echo =================================================================
echo.

cd /d "%~dp0"

python -m pip install -q -r python-app\requirements.txt
python python-app\gui_app.py

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Application closed with an error.
    pause
)
