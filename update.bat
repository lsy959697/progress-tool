@echo off
chcp 65001 >nul
cd /d %~dp0
set ZIP=%~1
if "%ZIP%"=="" for /f "delims=" %%f in ('dir /b /o-d web-ledger*.zip 2^>nul') do if not defined ZIP set ZIP=%%f
if "%ZIP%"=="" (echo 没找到新版 zip：把 web-ledger.zip 放到工具目录再双击本脚本。& pause & exit /b 1)
echo 更新包：%ZIP%
powershell -NoProfile -Command "Expand-Archive -Force '%ZIP%' '.update-tmp'"
for /d %%d in (.update-tmp\*) do if exist "%%d\server.py" set SRC=%%d
if exist ".update-tmp\server.py" set SRC=.update-tmp
if not defined SRC (echo zip 里没找到台账程序，更新中止（数据未动）& pause & exit /b 1)
for /f "tokens=5" %%p in ('netstat -ano ^| findstr ":8765 " ^| findstr LISTENING') do taskkill /PID %%p /F >nul 2>&1
robocopy "%SRC%" "." /E /XF ledger.db ledger.db-wal ledger.db-shm config.json diagnostics.log last-selfcheck.json _import.xlsx /XD inbox backups .update-tmp >nul
rmdir /s /q .update-tmp
echo 程序已更新，数据和 API key 保留。正在重启…
call start.bat
