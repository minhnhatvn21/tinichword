@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Uninstall.ps1"
set "RESULT=%ERRORLEVEL%"
echo.
pause
exit /b %RESULT%
