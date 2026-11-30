@echo off
rem Opens the JobPilot window in your browser. Keep this window open while you use it.
cd /d "%~dp0"
if exist "%~dp0.venv\Scripts\python.exe" (
  "%~dp0.venv\Scripts\python.exe" "%~dp0jobpilot.py" ui
) else (
  python "%~dp0jobpilot.py" ui
)
pause
