@echo off
title Edify
cd /d "%~dp0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0app\server.ps1"
if not errorlevel 1 exit
echo.
echo Edify could not start. The reason is above.
pause
