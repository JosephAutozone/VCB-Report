@echo off
cd /d "%~dp0"

echo 
echo CONFIGURANDO ENTORNO PYTHON
echo 

echo.
echo [1/4] Creando entorno virtual...
py -3.11 -m venv .venv
if errorlevel 1 goto error

echo.
echo [2/4] Actualizando pip...
".venv\Scripts\python.exe" -m pip install --use-feature=truststore --upgrade pip
if errorlevel 1 goto error

echo.
echo [3/4] Instalando dependencias...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto error

echo.
echo [4/4] Ejecutando configuracion inicial...
".venv\Scripts\python.exe" vcb_report.py --setup
if errorlevel 1 goto error

echo.
echo ========================================
echo CONFIGURACION COMPLETADA
echo ========================================
pause
exit /b 0

:error
echo.
echo ERROR: La configuracion no pudo completarse.
pause
exit /b 1