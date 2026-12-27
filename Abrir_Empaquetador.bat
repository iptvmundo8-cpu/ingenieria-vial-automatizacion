@echo off
setlocal
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    set "PY_CMD=.venv\Scripts\python.exe"
) else (
    set "PY_CMD=python"
)

echo Iniciando Empaquetador Final de Memorias y Anejos...
"%PY_CMD%" "scripts\app_empaquetador.py"

if errorlevel 1 (
    echo.
    echo [ERROR] El Empaquetador se ha cerrado con un error.
    pause
)
