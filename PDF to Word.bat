@echo off
rem Double-click to open the converter window, or drop PDF files onto this file to convert them.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo First-time setup is needed. Running setup.bat...
  call setup.bat || exit /b 1
)
if "%~1"=="" (
  start "" ".venv\Scripts\pythonw.exe" -m pdfer.gui
) else (
  ".venv\Scripts\python.exe" -m pdfer --report %*
  echo.
  pause
)
