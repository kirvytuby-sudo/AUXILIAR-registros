@echo off
echo === Push: gui_conciliacion.py — Depositos Bancarios PLUXE + colores + RESUMEN ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\_app\gui_conciliacion.py" "gui_conciliacion.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add -f "gui_conciliacion.py"
git diff --cached --stat
git commit -m "fix: depositos GUI — PLUXE antes BCO:0014; paleta cian electrico; RESUMEN; filas 1-2-3 con color"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO ===
pause
