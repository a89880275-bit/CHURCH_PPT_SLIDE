@echo off
cd /d "%~dp0"
if not exist "%~dp0Payload.zip" (
  echo Please extract the entire ZIP before running Install.cmd.
  pause
  exit /b 1
)
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0Install.ps1"
if errorlevel 1 (
  echo Installation failed. Please keep the error message above.
  pause
  exit /b 1
)