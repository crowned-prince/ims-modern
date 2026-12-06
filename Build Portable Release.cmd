@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
if errorlevel 1 (
  echo.
  echo Build did not complete. Read the message above and check PORTABLE-README.txt.
  pause
  exit /b 1
)
echo.
echo Portable release created under the release folder.
pause
