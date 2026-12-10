@echo off
echo ============================================
echo   RESTAURAR PUNTO DE GUARDADO
echo ============================================
echo.
echo Backups disponibles:
echo.
dir /b gui_conciliacion_BACKUP_*.py 2>nul
echo.
set /p BACKUP="Escribe el nombre exacto del archivo backup (sin .py): "
if not exist "%BACKUP%.py" (
    echo ERROR: No se encontro el archivo %BACKUP%.py
    pause
    exit /b 1
)
echo.
echo Creando backup de seguridad del archivo actual...
for /f "tokens=1-4 delims=/ " %%a in ('date /t') do set FECHA=%%a%%b%%c%%d
for /f "tokens=1-2 delims=: " %%a in ('time /t') do set HORA=%%a%%b
copy gui_conciliacion.py "gui_conciliacion_ANTES_RESTAURAR_%FECHA%_%HORA%.py" >nul
echo Backup actual guardado.
echo.
echo Restaurando %BACKUP%.py ...
copy "%BACKUP%.py" gui_conciliacion.py >nul
echo.
echo LISTO. Reinicia la aplicacion para aplicar los cambios.
pause
