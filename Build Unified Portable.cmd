@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
if errorlevel 1 (
  echo.
  echo Unified portable build failed. Read the error above and check docs\BUILD-AND-TEST.md.
  pause
  exit /b 1
)
echo.
echo The portable ZIP is in the release folder.
pause
