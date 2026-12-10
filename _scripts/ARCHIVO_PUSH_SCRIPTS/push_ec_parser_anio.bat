@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: fix año BBVA CM en ec_parser ===

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR & pause & exit /b 1 )
echo OK

git add -f "ec_parser.py"
git diff --cached --stat
git commit -m "fix: _parsear_bbva_cashmanagement — anio se reiniciaba a hoy en cada pagina (fix: mover fuera del loop)"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliegue en ~1-2 min ===
pause
