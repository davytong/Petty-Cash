@echo off
title Petty Cash Quick Input
cd /d "%~dp0"
for /f "tokens=5" %%a in ('netstat -aon ^| findstr ":3456 " ^| findstr "LISTENING"') do (
  taskkill /F /PID %%a >nul 2>&1
)
echo Starting Petty Cash Quick Input...
start "" http://localhost:3456
node server.js
pause
