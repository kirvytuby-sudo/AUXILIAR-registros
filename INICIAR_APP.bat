@echo off
cd /d "%~dp0"
set PYTHONPATH=%~dp0
echo Iniciando... > "%~dp0_app\launch_log.txt"
python "%~dp0_app\gui_conciliacion.py" >> "%~dp0_app\launch_log.txt" 2>&1
echo Salida: %errorlevel% >> "%~dp0_app\launch_log.txt"
pause
