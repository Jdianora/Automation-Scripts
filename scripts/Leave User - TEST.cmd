@echo off
rem TEST run - shows what the leave script would do, changes nothing. Keep this file in the same folder as Leave-User.ps1.
if not exist "%~dp0Leave-User.ps1" (
  echo Leave-User.ps1 is not in this folder: %~dp0
  echo Put this file in the same folder as Leave-User.ps1.
  pause
  exit /b
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Leave-User.ps1" -TestOnly
echo.
pause
