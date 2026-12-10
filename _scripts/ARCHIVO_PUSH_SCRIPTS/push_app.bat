@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: app.py forzar redespliegue con secciones sidebar ===

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\app.py" "app.py"
if errorlevel 1 ( echo ERROR copiando app.py & pause & exit /b 1 )
echo app.py OK

git add -f app.py
git diff --cached --stat

git commit -m "fix: forzar redespliegue app.py — secciones sidebar Nomina/Ventas/Banco/SAT"
if errorlevel 1 ( echo Nada que commitear & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliega en ~1-2 min ===
pause
