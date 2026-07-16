@echo off
if "%~1"=="" (
  powershell.exe -Sta -NoProfile -ExecutionPolicy Bypass -File "%~dp0AtualizarDiarioSaldo.ps1" -PickFile
) else (
  powershell.exe -Sta -NoProfile -ExecutionPolicy Bypass -File "%~dp0AtualizarDiarioSaldo.ps1" -WorkbookPath "%~1"
)
if errorlevel 1 pause
