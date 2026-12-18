@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0export_stls.ps1" %*
echo.
pause
