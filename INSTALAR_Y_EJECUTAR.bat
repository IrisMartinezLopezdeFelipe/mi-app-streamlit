@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    py -3.12 -m venv .venv
    if errorlevel 1 (
        echo No se pudo crear el entorno. Instala Python 3.12 y asegúrate de que el lanzador "py" está disponible.
        pause
        exit /b 1
    )
)

".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto :error

".venv\Scripts\python.exe" -m pip install -e .
if errorlevel 1 goto :error

".venv\Scripts\python.exe" -m streamlit run app.py
if errorlevel 1 goto :error

pause
exit /b 0

:error
echo.
echo No se pudo instalar o ejecutar la aplicación.
pause
exit /b 1
