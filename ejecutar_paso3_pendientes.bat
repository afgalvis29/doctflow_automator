@echo off
chcp 65001 >nul
cd /d "%~dp0"
set VENV=%USERPROFILE%\automatizaciones_venv\descargas_masivas
if not exist "%VENV%\Scripts\python.exe" (
  echo No encuentro el entorno de Python. Corre primero instalar.bat
  pause
  exit /b
)
"%VENV%\Scripts\python.exe" paso3_descargar.py pendientes
echo.
pause
