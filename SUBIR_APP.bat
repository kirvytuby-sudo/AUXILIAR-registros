@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   SUBIR APP A GITHUB  (rama main - app en linea)
echo ============================================================
echo.

REM 1) Credencial guardada en Windows (solo pide login la primera vez)
git config credential.helper manager >nul 2>nul

REM 2) Seguridad: nunca subir e.firmas ni secretos
git ls-files | findstr /i /c:"sat_efirmas" /c:"secrets.toml" /c:".key" /c:".pfx" >nul
if %errorlevel%==0 (
    echo ERROR: hay archivos sensibles dentro del repositorio. Cancelado.
    pause & exit /b 1
)

REM 3) Guardar cambios pendientes
git add -A
git commit -m "Actualizacion %date% %time%" >nul 2>nul

REM 4) Ver en que rama estamos y subir SIEMPRE a main
for /f "delims=" %%b in ('git rev-parse --abbrev-ref HEAD') do set RAMA=%%b
echo Rama local: %RAMA%  -^>  origin/main
git push https://github.com/kirvytuby-sudo/auxiliar-registros.git %RAMA%:main
if errorlevel 1 (
    echo.
    echo ERROR al subir. Si dice "fetch first", avisale a Claude.
    pause & exit /b 1
)

REM 5) Verificar que GitHub quedo igual que tu copia local
for /f "delims=" %%h in ('git rev-parse HEAD') do set LOCAL=%%h
for /f "tokens=1" %%h in ('git ls-remote https://github.com/kirvytuby-sudo/auxiliar-registros.git refs/heads/main') do set REMOTO=%%h
echo.
if "%LOCAL%"=="%REMOTO%" (
    echo ============================================================
    echo   LISTO: GitHub y tu carpeta estan iguales.
    echo   La app se actualiza sola en 1-2 minutos:
    echo   https://auxiliar-registros.streamlit.app
    echo ============================================================
) else (
    echo ATENCION: GitHub no coincide con tu copia local. Avisale a Claude.
)
echo.
pause
