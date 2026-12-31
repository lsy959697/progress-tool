@echo off
chcp 65001 >nul
cd /d %~dp0
for /f "tokens=5" %%p in ('netstat -ano ^| findstr ":8765 " ^| findstr LISTENING') do taskkill /PID %%p /F >nul 2>&1
python server.py
pause
