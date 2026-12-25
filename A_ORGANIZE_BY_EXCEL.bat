@echo off
cd /d "%~dp0"
if not exist "%~dp0organize_d_vault_no_python.ps1" goto NOT_EXTRACTED
set "PSX=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PSX%" set "PSX=powershell.exe"
"%PSX%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0organize_d_vault_no_python.ps1"
echo.
echo Finished. Press any key to close this window.
pause
exit /b 0

:NOT_EXTRACTED
echo [ERROR] Script file not found. Please UNZIP the whole archive first, then double-click again.
echo.
pause
exit /b 1
