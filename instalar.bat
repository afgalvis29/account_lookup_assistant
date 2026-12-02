@echo off
cd /d "%~dp0"
set VENV=%USERPROFILE%\automatizaciones_venv\buscador_cuentas
echo Creando entorno de Python en %VENV% (fuera de OneDrive, solo la primera vez)...
python -m venv "%VENV%"
call "%VENV%\Scripts\activate.bat"
pip install -r requirements.txt

echo.
echo Instalacion lista. Ya puedes abrir buscador.bat
pause
