@echo off
cd /d "%~dp0"
if not exist "venv_local\Scripts\python.exe" (
  echo Run setup_and_run.bat once first.
  pause
  exit /b
)
"venv_local\Scripts\python.exe" view_database.py
