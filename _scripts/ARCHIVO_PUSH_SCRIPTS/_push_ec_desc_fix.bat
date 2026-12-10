@echo off
echo === Push: Estado de Cuenta — descripcion literal del PDF ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR al copiar ec_parser.py & pause & exit /b 1 )

if not exist pages mkdir pages
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR al copiar 9_Estado_de_Cuenta.py & pause & exit /b 1 )
echo Copiados OK

git add -f "ec_parser.py" "pages\9_Estado_de_Cuenta.py"
git diff --cached --stat
git commit -m "fix: ec_parser — desc literal del PDF (sin pipe/limite); IA prompt copia exacta"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
