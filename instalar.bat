@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem El entorno de Python (venv) va FUERA de OneDrive: son miles de archivos que OneDrive no debe sincronizar.
set VENV=%USERPROFILE%\automatizaciones_venv\descargas_masivas
python -m venv "%VENV%"
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip
"%VENV%\Scripts\python.exe" -m pip install -r requirements.txt
echo.
echo Listo. Ahora usa menu.bat
pause
