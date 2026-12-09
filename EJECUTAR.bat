@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Ejecuta primero INSTALAR_Y_EJECUTAR.bat para preparar el entorno.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" -m streamlit run app.py
pause
