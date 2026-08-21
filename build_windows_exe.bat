@echo off
setlocal enabledelayedexpansion

title Godrej Aerospace — CMM Report Automation Builder

echo ======================================================================
echo   Godrej Aerospace (Shop 4B) — CMM Report Automation
echo   Standalone Windows Executable Builder (.exe)
echo ======================================================================
echo.

:: ── Step 1: Check if Node.js / npm is in system PATH ─────────────────────────
where npm >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    echo [OK] System Node.js/npm detected.
    set "NPM_EXEC=npm"
    goto :DO_BUILD
)

:: ── Step 2: Check if portable Node.js was previously downloaded ──────────────
set "PORTABLE_DIR=%~dp0.tools\node"
if exist "%PORTABLE_DIR%\npm.cmd" (
    echo [OK] Portable Node.js found in .tools\node
    set "PATH=%PORTABLE_DIR%;%PATH%"
    set "NPM_EXEC=%PORTABLE_DIR%\npm.cmd"
    goto :DO_BUILD
)

:: ── Step 3: Auto-fetch portable Node.js via built-in Windows PowerShell ──────
echo [!] Node.js / npm is not installed on this Windows PC.
echo [*] Automatically downloading portable Node.js runtime (no admin rights needed)...
echo.

if not exist "%~dp0.tools" mkdir "%~dp0.tools"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$url = 'https://nodejs.org/dist/v20.17.0/node-v20.17.0-win-x64.zip';" ^
  "$zip = Join-Path $env:TEMP 'node_portable.zip';" ^
  "$dest = '%~dp0.tools';" ^
  "Write-Host '--> Downloading portable Node.js from nodejs.org...';" ^
  "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;" ^
  "(New-Object System.Net.WebClient).DownloadFile($url, $zip);" ^
  "Write-Host '--> Extracting portable Node.js...';" ^
  "Expand-Archive -Path $zip -DestinationPath $dest -Force;" ^
  "if (Test-Path (Join-Path $dest 'node')) { Remove-Item (Join-Path $dest 'node') -Recurse -Force };" ^
  "Rename-Item -Path (Join-Path $dest 'node-v20.17.0-win-x64') -NewName 'node' -Force;" ^
  "Remove-Item $zip -Force;" ^
  "Write-Host '--> Portable Node.js runtime ready!'"

if not exist "%PORTABLE_DIR%\npm.cmd" (
    echo.
    echo [ERROR] Could not automatically download portable Node.js.
    echo.
    echo Solutions for Windows:
    echo  1. Install Node.js LTS from: https://nodejs.org (select Windows Installer .msi)
    echo  2. Or if offline, use the pre-built 'CMM_Report_Automation.exe' directly.
    echo.
    pause
    exit /b 1
)

set "PATH=%PORTABLE_DIR%;%PATH%"
set "NPM_EXEC=%PORTABLE_DIR%\npm.cmd"

:DO_BUILD
echo.
echo [1/2] Installing build dependencies in electron-app...
cd "%~dp0electron-app"
call "%NPM_EXEC%" install
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] npm install failed.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo [2/2] Building standalone Windows executable (CMM Report Automation.exe)...
call "%NPM_EXEC%" run build:portable
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Build failed.
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo ======================================================================
echo   BUILD COMPLETED SUCCESSFULLY!
echo   Standalone EXE generated at:
echo     %~dp0electron-app\dist\CMM Report Automation 1.0.0.exe
echo ======================================================================
echo.
pause
