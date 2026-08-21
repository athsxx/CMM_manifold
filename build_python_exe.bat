@echo off
title Build Standalone Windows EXE - Godrej Aerospace CMM Automation
echo =================================================================
echo   Building Standalone Windows EXE (Python / PyInstaller)
echo   Godrej Aerospace Shop 4B - HAL-LESA CMM Inspection Automation
echo =================================================================
echo.

cd /d "%~dp0"

echo [1/3] Checking / Installing Python dependencies...
python -m pip install --upgrade pip
python -m pip install -r python-app\requirements.txt
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Failed to install requirements. Please ensure Python is on your PATH.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo [2/3] Building Standalone EXE with PyInstaller...
python -m PyInstaller --noconfirm --onedir --windowed ^
    --name "CMM_Report_Automation" ^
    --add-data "python-app\assets;assets" ^
    python-app\gui_app.py

if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] PyInstaller build failed.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo [3/3] Creating shortcut in project root...
copy /Y "dist\CMM_Report_Automation\CMM_Report_Automation.exe" "CMM_Report_Automation.exe"

echo.
echo =================================================================
echo   BUILD SUCCESSFUL!
echo   Executable location: dist\CMM_Report_Automation\CMM_Report_Automation.exe
echo =================================================================
echo.
pause
