@echo off
setlocal
powershell.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Core\Installer.ps1" -Action Install
set "RESULT=%ERRORLEVEL%"
echo.
pause
exit /b %RESULT%
