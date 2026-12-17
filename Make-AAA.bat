@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Create-RarAsAAA.ps1"
if errorlevel 1 (
  echo.
  echo FAILED - see the error above.
)
echo.
pause
