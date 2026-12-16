@echo off
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo ERROR: El entorno virtual no existe.
    echo Ejecuta setup.bat primero.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" vcb_report.py %*
set "EXIT_CODE=%ERRORLEVEL%"

exit /b %EXIT_CODE%