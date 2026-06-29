@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Virtual environment not found. Run the setup commands in README.md first.
  exit /b 1
)
".venv\Scripts\python.exe" patient_report_agent.py --config config.env
