@echo off
setlocal
echo ================================================================
echo  Push — Modulo Impuestos PF (Regimen 612)
echo ================================================================
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist ".git" (
    echo ERROR: No hay repo git en %CD%
    pause & exit /b 1
)

REM --- Cancelar cualquier merge pendiente y sincronizar con GitHub ---
git merge --abort 2>nul
git fetch origin main
git reset --hard origin/main
if errorlevel 1 ( echo ERROR en reset & pause & exit /b 1 )

REM --- Crear carpetas si no existen ---
if not exist _app mkdir _app
if not exist _app\modules mkdir _app\modules
if not exist pages mkdir pages

REM --- Copiar archivos nuevos ---
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\13_Impuestos_PF.py" "pages\13_Impuestos_PF.py"
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\_app\calc_impuestos_pf.py" "_app\calc_impuestos_pf.py"
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\_app\modules\impuestos_pf.py" "_app\modules\impuestos_pf.py"
echo Archivos copiados OK.

REM --- Parchear app.py ---
python "C:\2026\CLAUDE\NOMINA LA SANITARIA\_scripts\_patch_app_impuestos.py"
if errorlevel 1 ( echo ERROR parcheando app.py & pause & exit /b 1 )

REM --- Commit y push ---
git add pages\13_Impuestos_PF.py _app\calc_impuestos_pf.py _app\modules\impuestos_pf.py app.py
git commit -m "feat: modulo Impuestos PF - verifica vigencia SAT, excluye cancelados"
git push origin main
if errorlevel 1 ( echo ERROR en push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
git log --oneline -3
pause
