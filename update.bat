@echo off
rem Progress Ledger in-place update (Windows), ASCII-only (see start.bat note).
rem Usage: put the new zip in this folder (or drag it onto this file), double-click.
rem Data lives in %USERPROFILE%\.progress-ledger and is never touched here.
setlocal EnableExtensions
title Progress Ledger Update
cd /d "%~dp0"
set "ZIP=%~1"
if "%ZIP%"=="" for /f "delims=" %%f in ('dir /b /o-d *.zip 2^>nul') do if not defined ZIP set "ZIP=%%f"
if "%ZIP%"=="" (
  echo [Update] No zip found. Put the new version zip in this folder first.
  echo Tip: normally just use "Check update" inside the tool instead.
  pause
  exit /b 1
)
echo [Update] Package: %ZIP%
if exist ".update-tmp" rmdir /s /q ".update-tmp"
powershell -NoProfile -Command "Expand-Archive -Force -LiteralPath '%ZIP%' -DestinationPath '.update-tmp'"
if errorlevel 1 ( echo [Update] Unzip failed, nothing changed. & pause & exit /b 1 )
set "SRC="
for /d %%d in (".update-tmp\*") do if exist "%%~d\server.py" set "SRC=%%~d"
if exist ".update-tmp\server.py" set "SRC=.update-tmp"
if not defined SRC (
  echo [Update] No ledger program inside zip, aborted. Data untouched.
  rmdir /s /q ".update-tmp"
  pause
  exit /b 1
)
rem Stop the running server on port 8765 (only that listener).
for /f "tokens=5" %%p in ('netstat -ano ^| findstr ":8765 " ^| findstr LISTENING') do taskkill /PID %%p /F >nul 2>&1
robocopy "%SRC%" "." /E /XF ledger.db ledger.db-wal ledger.db-shm config.json diagnostics.log last-selfcheck.json _import.xlsx /XD inbox backups .update-tmp __pycache__ >nul
if errorlevel 8 (
  echo [Update] Copy failed, please retry. Data in %USERPROFILE%\.progress-ledger is safe.
  pause
  exit /b 1
)
rmdir /s /q ".update-tmp"
echo [Update] Done. Data and API key kept. Restarting...
call "%~dp0start.bat"
