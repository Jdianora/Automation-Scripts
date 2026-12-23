@echo off
rem Finishes the "decline their meetings" step for someone already offboarded.
if not exist "%~dp0Offboard-User.ps1" (
  echo Offboard-User.ps1 is not in this folder: %~dp0
  pause
  exit /b
)
set /p EMAIL=Termed user's email: 
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Offboard-User.ps1" -CalendarOnly "%EMAIL%"
echo.
pause
