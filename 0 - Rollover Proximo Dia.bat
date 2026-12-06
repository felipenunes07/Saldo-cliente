@echo off
if "%~1"=="" (
  powershell.exe -Sta -NoProfile -ExecutionPolicy Bypass -File "%~dp0RolloverProximoDia.ps1" -PickFile
) else (
  powershell.exe -Sta -NoProfile -ExecutionPolicy Bypass -File "%~dp0RolloverProximoDia.ps1" -WorkbookPath "%~1"
)
pause
