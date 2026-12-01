@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 goto error
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto error
echo Abre http://127.0.0.1:3002 en el navegador cuando arranque el servidor.
".venv\Scripts\python.exe" iniciar_web.py
if errorlevel 1 goto error
exit /b 0
:error
echo No se pudo iniciar el piloto. Revisa el error anterior.
pause
exit /b 1
