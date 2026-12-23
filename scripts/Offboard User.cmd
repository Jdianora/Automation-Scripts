@echo off
rem Starts the offboarding script. Keep this file in the same folder as Offboard-User.ps1.
if not exist "%~dp0Offboard-User.ps1" (
  echo Offboard-User.ps1 is not in this folder: %~dp0
  echo Put this file in the same folder as Offboard-User.ps1.
  pause
  exit /b
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Offboard-User.ps1" %*
echo.
pause
