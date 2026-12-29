@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" (
  echo VCB environment missing. Run Setup Manager first.
  pause
  exit /b 1
)
".venv\Scripts\pythonw.exe" "%~dp0vcb_gui.py"
if errorlevel 1 (
  echo GUI failed to start. Run .venv\Scripts\python.exe vcb_gui.py for details.
  pause
)
