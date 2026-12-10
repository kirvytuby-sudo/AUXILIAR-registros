@echo off
echo === Push: Ventas del Dia — Efectivo cta. diferencias ROUND(,2) ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\4_Ventas_del_Dia.py" "pages\4_Ventas_del_Dia.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add -f "pages\4_Ventas_del_Dia.py"
git diff --cached --stat
git commit -m "fix: ventas dia — Efectivo cta. diferencias con ROUND(,2) en formula Excel"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
