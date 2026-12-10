@echo off
echo === Push: fix columna AM como formula en Ventas del Dia ===
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\4_Ventas_del_Dia.py" "pages\4_Ventas_del_Dia.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add pages\4_Ventas_del_Dia.py
git diff --cached --stat
git commit -m "fix: columna AM = formula AE-SUM(productos) — CONCILIACION siempre 0 en Excel"
git push origin main

echo.
echo === LISTO ===
pause
