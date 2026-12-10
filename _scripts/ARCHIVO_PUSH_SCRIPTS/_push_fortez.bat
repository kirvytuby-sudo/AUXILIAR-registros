@echo off
echo === Push: Depositos Bancarios FORTEZ ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

set SRC=C:\2026\CLAUDE\NOMINA LA SANITARIA

if not exist pages mkdir pages

copy /Y "%SRC%\fortez_depositos.py" "fortez_depositos.py"
if errorlevel 1 ( echo ERROR al copiar fortez_depositos.py & pause & exit /b 1 )
echo fortez_depositos.py copiado OK

copy /Y "%SRC%\pages\17_Depositos_Bancarios_Fortez.py" "pages\17_Depositos_Bancarios_Fortez.py"
if errorlevel 1 ( echo ERROR al copiar pagina 17 & pause & exit /b 1 )
echo 17_Depositos_Bancarios_Fortez.py copiado OK

copy /Y "%SRC%\app.py" "app.py"
if errorlevel 1 ( echo ERROR al copiar app.py & pause & exit /b 1 )
echo app.py copiado OK

git add fortez_depositos.py pages\17_Depositos_Bancarios_Fortez.py app.py
git status --short
git diff --cached --stat
git commit -m "fix: alias BANORTE SUPER SERV PERIFERIC; columnas sin datos omitidas" || echo (sin cambios nuevos)
git push origin main

echo.
echo === LISTO — Streamlit Cloud recargara en ~1 min ===
pause
