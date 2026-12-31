@echo off
rem Progress Ledger launcher (Windows). ASCII-only on purpose: cmd parses .bat
rem in the OEM codepage, UTF-8 Chinese here would garble. Chinese guide is in
rem the usage txt file next to this script.
setlocal EnableExtensions
title Progress Ledger
cd /d "%~dp0"

rem Already running? Just open the page, do not start a second server.
powershell -NoProfile -Command "try { Invoke-WebRequest -UseBasicParsing -TimeoutSec 2 'http://127.0.0.1:8765/api/version' | Out-Null; exit 0 } catch { exit 1 }" >nul 2>&1
if not errorlevel 1 (
  start "" "http://127.0.0.1:8765/"
  exit /b 0
)

rem Find a real Python 3.9+: py launcher first, then python / python3.
rem Skip the Microsoft Store stub under WindowsApps (it only opens the Store).
set "PYCMD="
call :probe py -3
if not defined PYCMD call :probe python
if not defined PYCMD call :probe python3
if not defined PYCMD (
  echo [Progress Ledger] No usable Python 3.9+ found.
  echo Please install Python from https://www.python.org/downloads/
  echo During install, tick "Add python.exe to PATH", then double-click this file again.
  echo Note: the Microsoft Store "python" stub does not count.
  pause
  exit /b 1
)

echo [Progress Ledger] Starting with %PYCMD% ...
echo Keep this window open while using the ledger. Close it to stop.
%PYCMD% "%~dp0server.py" --port 8765
if errorlevel 1 (
  echo.
  echo [Progress Ledger] Server exited with an error. See messages above.
  echo If port 8765 is busy, close the old ledger window first, then retry.
  pause
)
exit /b 0

:probe
rem %1 = exe name, %2 = optional arg (e.g. py -3). Sets PYCMD if real Python.
for /f "delims=" %%p in ('where %1 2^>nul') do (
  echo %%p | findstr /I "WindowsApps" >nul && goto :probe_next
)
%1 %2 -c "import sys, xml.parsers.expat; sys.exit(0 if sys.version_info >= (3,9) else 1)" >nul 2>&1
if not errorlevel 1 set "PYCMD=%1 %2"
:probe_next
goto :eof
