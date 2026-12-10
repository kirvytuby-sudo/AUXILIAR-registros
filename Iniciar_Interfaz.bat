@echo off
chcp 65001 >nul
title Conciliacion Nomina - La Sanitaria
cd /d "%~dp0"
color 0B
echo.
echo  ================================================
echo       CONCILIACION DE NOMINA  - LA SANITARIA
echo  ================================================
echo.
color 07

python --version >nul 2>&1
if errorlevel 1 (
    color 0C
    echo  Python no esta instalado.
    echo  Descargalo de https://www.python.org
    echo  y marca Add Python to PATH al instalar.
    pause
    exit /b 1
)

python -c "import pandas, openpyxl, pdfplumber, satcfdi" >nul 2>&1
if errorlevel 1 (
    echo  Instalando librerias por primera vez...
    pip install pandas openpyxl pdfplumber satcfdi --quiet
    if errorlevel 1 (
        color 0C
        echo  Error al instalar librerias.
        echo  Ejecuta como Administrador e intenta de nuevo.
        pause
        exit /b 1
    )
    echo  Librerias instaladas correctamente.
)

echo  Abriendo interfaz...
set PYTHONPATH=%~dp0
start "" pythonw "%~dp0_app\gui_conciliacion.py"
exit
