@echo off
echo === Push: Depositos — DIFERENCIA en Python (sin formulas texto) ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
if errorlevel 1 ( echo ERROR al copiar Streamlit page & pause & exit /b 1 )
echo Streamlit OK

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\_app\gui_conciliacion.py" "gui_conciliacion.py"
if errorlevel 1 ( echo ERROR al copiar gui_conciliacion.py & pause & exit /b 1 )
echo GUI OK

git add -f "pages\11_Depositos_Bancarios.py" "gui_conciliacion.py"
git diff --cached --stat
git commit -m "fix: depositos — TOTAL CARGOS/ABONOS con =SUM(); DIFERENCIA como formula; number_format antes de value"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
