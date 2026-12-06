@echo off
setlocal
set "APP=%~dp0IMS.Modern.exe"
set "WEBVIEW=%~dp0WebView2Runtime"
if not exist "%APP%" (
  echo IMS.Modern.exe was not found.
  echo Extract the complete portable release folder first.
  pause
  exit /b 1
)
if exist "%WEBVIEW%\msedgewebview2.exe" (
  rem Fixed Version WebView2 needs AppContainer read/execute permissions on Windows 10.
  rem These inherited grants are harmless on Windows 11 and avoid requiring admin rights.
  icacls "%WEBVIEW%" /grant "*S-1-15-2-1:(OI)(CI)(RX)" >nul 2>&1
  icacls "%WEBVIEW%" /grant "*S-1-15-2-2:(OI)(CI)(RX)" >nul 2>&1
)
start "IMS Modern" "%APP%"
exit /b 0
