@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
set SRC=C:\2026\CLAUDE\NOMINA LA SANITARIA
echo === Push: Conciliacion Banco Auxiliar - separacion por banco ===

if not exist pages mkdir pages

copy /Y "%SRC%\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR copiando & pause & exit /b 1 )
echo OK

git add -f "pages\8_Conciliacion_Banco_Auxiliar.py"
git diff --cached --stat
git commit -m "feat: conciliacion banco-auxiliar agrupar por banco luego por mes"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )
git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo ===
pause
