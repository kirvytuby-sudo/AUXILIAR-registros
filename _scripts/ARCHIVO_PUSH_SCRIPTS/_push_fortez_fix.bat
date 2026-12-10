@echo off
echo === Push: fortez_depositos — hoja Movimientos flexible ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\fortez_depositos.py" "fortez_depositos.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add -f "fortez_depositos.py"
git diff --cached --stat
git commit -m "fix: fortez_depositos — hoja Movimientos flexible (fallback a primera hoja disponible)"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === LISTO — Streamlit redespliega en ~1-2 min ===
pause
