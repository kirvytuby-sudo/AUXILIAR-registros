@echo off
chcp 65001 >nul
title Crear Programa Portable - Nomina La Sanitaria
color 0B
echo.
echo  ================================================
echo    CREAR PROGRAMA PORTABLE
echo    Nomina La Sanitaria
echo  ================================================
echo.
color 07
cd /d "%~dp0"

set SALIDA=%~dp0NominaLaSanitaria_Portable
set PYVER=3.12.9
set PYINST=python-%PYVER%-amd64.exe
set PYURL=https://www.python.org/ftp/python/%PYVER%/%PYINST%

:: Limpiar build anterior
if exist "%SALIDA%" (
    echo  Eliminando version anterior...
    rmdir /s /q "%SALIDA%"
)

:: Descargar instalador Python 3.12 completo (~25MB)
echo  [1/4] Descargando Python %PYVER% (incluye tkinter)...
echo       Esto puede tardar un momento segun tu internet...
powershell -NoProfile -Command "Invoke-WebRequest -Uri '%PYURL%' -OutFile '%TEMP%\%PYINST%' -UseBasicParsing"
if not exist "%TEMP%\%PYINST%" (
    color 0C
    echo  [ERROR] No se pudo descargar Python. Verifica internet.
    pause & exit /b 1
)
echo  [OK] Python descargado.

:: Instalar Python a carpeta local (sin necesitar admin)
echo  [2/4] Instalando Python en carpeta portable...
"%TEMP%\%PYINST%" /quiet ^
    InstallAllUsers=0 ^
    PrependPath=0 ^
    Include_tcltk=1 ^
    Include_pip=1 ^
    Include_test=0 ^
    Include_doc=0 ^
    TargetDir="%SALIDA%\python"
if errorlevel 1 (
    color 0C
    echo  [ERROR] Fallo la instalacion de Python.
    echo  Intenta ejecutar como Administrador.
    pause & exit /b 1
)
echo  [OK] Python instalado con tkinter.

:: Instalar librerias
echo  [3/4] Instalando librerias (pandas, openpyxl, pdfplumber)...
echo        Puede tardar 2-3 minutos...
"%SALIDA%\python\python.exe" -m pip install ^
    pandas openpyxl pdfplumber ^
    --quiet --no-warn-script-location
if errorlevel 1 (
    color 0C
    echo  [ERROR] Fallo la instalacion de librerias.
    pause & exit /b 1
)
echo  [OK] Librerias instaladas.

:: Copiar archivos del programa
echo  [4/4] Copiando archivos...
copy "%~dp0gui_conciliacion.py"    "%SALIDA%\gui_conciliacion.py"    >nul
copy "%~dp0conciliacion_nomina.py" "%SALIDA%\conciliacion_nomina.py" >nul

:: Crear lanzador
(
echo @echo off
echo cd /d "%%~dp0"
echo start "" "python\pythonw.exe" "%%~dp0gui_conciliacion.py"
) > "%SALIDA%\Abrir Nomina La Sanitaria.bat"

:: Resultado
echo.
color 0A
echo  ================================================
echo    LISTO - Programa portable creado
echo  ================================================
echo.
echo  Carpeta: %SALIDA%
echo.
echo  Para otra PC: copia la carpeta completa y
echo  ejecuta 'Abrir Nomina La Sanitaria.bat'
echo.
color 07
explorer "%SALIDA%"
pause
