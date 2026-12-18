@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check_bom.ps1" %*
echo.
pause
