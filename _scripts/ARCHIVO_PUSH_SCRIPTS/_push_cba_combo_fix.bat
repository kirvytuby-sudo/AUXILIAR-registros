@echo off
echo === Push: CBA — combinados filtran por texto + orden por fecha ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add -f "pages\8_Conciliacion_Banco_Auxiliar.py"
git diff --cached --stat
git commit -m "fix: cba — text_sim usa word-overlap; combo_sim_min default 30%%; orden por fecha"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
