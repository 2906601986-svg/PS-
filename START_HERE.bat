@echo off
setlocal
set "MODE="
if /I "%~1"=="/check" set "MODE=-CheckOnly"
if /I "%~1"=="/reconfigure" set "MODE=-Reconfigure"

powershell.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0portable_launcher.ps1" %MODE%
set "LAUNCH_EXIT=%ERRORLEVEL%"
if not "%LAUNCH_EXIT%"=="0" (
  echo.
  echo Launch failed. A diagnostic log was written to:
  echo "%~dp0run_logs\portable_launch.log"
  echo.
  pause
)
exit /b %LAUNCH_EXIT%

