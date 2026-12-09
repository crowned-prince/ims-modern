@echo off
setlocal
cd /d "%~dp0"
echo ==================================================
echo              IMS DataBridge
echo ==================================================
where py >nul 2>nul
if errorlevel 1 (
  echo Python launcher was not found. Install Python 3.11 or newer from https://www.python.org/downloads/windows/
  echo During setup, enable the option to add Python to PATH.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
  echo Creating the local Python environment...
  py -3 -m venv .venv
  if errorlevel 1 goto :error
)
echo Installing or checking required packages...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto :error
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :error
echo Starting IMS DataBridge in your browser...
".venv\Scripts\python.exe" -m streamlit run app.py
if errorlevel 1 goto :error
exit /b 0
:error
echo.
echo Setup or startup failed. Read the error above.
pause
exit /b 1
