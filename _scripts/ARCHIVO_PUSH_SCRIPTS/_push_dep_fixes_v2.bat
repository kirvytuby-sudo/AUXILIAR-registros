@echo off
echo === Push: Depositos Bancarios — PLUXE + RESUMEN + fila3 + colores cian ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add -f "pages\11_Depositos_Bancarios.py"
git diff --cached --stat
git commit -m "fix: depositos — PLUXE antes BCO:0014; RESUMEN siempre presente; fila3 wrap+height; colores cian electrico; sin separadores mes"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
