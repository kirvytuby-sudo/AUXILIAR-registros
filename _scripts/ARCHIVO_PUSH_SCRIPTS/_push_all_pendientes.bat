@echo off
setlocal
echo ================================================================
echo  Push ALL pendientes — CBA + ec_parser + Estado de Cuenta
echo ================================================================
cd /d "C:\Users\irvin_x1nk6\Desktop"

REM --- Verificar que existe el repo ---
if not exist ".git" (
    echo ERROR: No hay repo git en %CD%
    pause & exit /b 1
)

REM --- Copiar archivos desde workspace ---
if not exist pages mkdir pages

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR copiando CBA & pause & exit /b 1 )

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser & pause & exit /b 1 )

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR copiando Estado de Cuenta & pause & exit /b 1 )

echo Archivos copiados OK.
echo.

REM --- Forzar agregar al index (aunque git crea que son iguales) ---
git add -f "pages\8_Conciliacion_Banco_Auxiliar.py" "ec_parser.py" "pages\9_Estado_de_Cuenta.py"

echo --- git status --short ---
git status --short

REM --- Ver si hay cambios staged ---
git diff --cached --quiet
if not errorlevel 1 (
    echo.
    echo No hay cambios staged. Verificando si local esta adelante del remoto...
    git fetch origin main 2>nul
    git log origin/main..HEAD --oneline > _tmp_ahead.txt 2>nul
    type _tmp_ahead.txt
    del _tmp_ahead.txt 2>nul
    for /f %%i in ('git rev-list --count origin/main..HEAD 2^>nul') do set AHEAD=%%i
    if "%AHEAD%"=="0" (
        echo.
        echo Los cambios YA ESTAN en GitHub. Ultimos commits en origin:
        git log origin/main --oneline -5
        echo.
        echo === SIN ACCION NECESARIA — Ya desplegado ===
        pause & exit /b 0
    ) else (
        echo Local tiene %AHEAD% commit(s) adelante del remoto. Haciendo push...
        git push origin main
        if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )
        echo.
        echo === LISTO — push de commits pendientes ===
        git log --oneline -5
        pause & exit /b 0
    )
)

REM --- Hay cambios staged, hacer commit ---
echo.
echo Haciendo commit...
git commit -m "fix: cba vendor/GLOBAL/dedup/CFE; ec_parser desc literal; prompt IA exacto"
if errorlevel 1 ( echo ERROR commit & pause & exit /b 1 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
echo Ultimos commits:
git log --oneline -5
pause
