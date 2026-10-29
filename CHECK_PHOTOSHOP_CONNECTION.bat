@echo off
setlocal
call "%~dp0START_HERE.bat" /check
if errorlevel 1 exit /b %errorlevel%
echo.
echo Photoshop connection check passed.
echo You can now double-click START_HERE.bat to open the batch-entry window.
pause

