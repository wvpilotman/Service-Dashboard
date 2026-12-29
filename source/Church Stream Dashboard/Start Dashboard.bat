@echo off
title Service Dashboard
cd /d "%~dp0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0app\server.ps1"
if not errorlevel 1 exit
echo.
echo Service Dashboard could not start. The reason is above.
pause
