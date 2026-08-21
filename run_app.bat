@echo off
setlocal enabledelayedexpansion

where npm >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    cd "%~dp0electron-app"
    call npm start
    exit /b 0
)

if exist "%~dp0.tools\node\npm.cmd" (
    set "PATH=%~dp0.tools\node;%PATH%"
    cd "%~dp0electron-app"
    call "%~dp0.tools\node\npm.cmd" start
    exit /b 0
)

echo [!] Node.js is not found. Please run 'build_windows_exe.bat' first or install Node.js from https://nodejs.org
pause
