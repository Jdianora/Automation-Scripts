@echo off
rem Starts the device sync script. Keep this file in the same folder as Sync-Devices.ps1.
if not exist "%~dp0Sync-Devices.ps1" (
  echo Sync-Devices.ps1 is not in this folder: %~dp0
  echo Put this file in the same folder as Sync-Devices.ps1.
  pause
  exit /b
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Devices.ps1" %*
echo.
pause
