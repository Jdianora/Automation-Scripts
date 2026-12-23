@echo off
rem TEST run - shows what the offboarding script would do, changes nothing.
if not exist "%~dp0Offboard-User.ps1" (
  echo Offboard-User.ps1 is not in this folder: %~dp0
  echo Put this file in the same folder as Offboard-User.ps1.
  pause
  exit /b
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Offboard-User.ps1" -TestOnly
echo.
pause
