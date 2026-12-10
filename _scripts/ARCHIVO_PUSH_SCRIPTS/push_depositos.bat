@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: fix cuentas cargos Depositos Bancarios ===

if not exist pages mkdir pages

copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
if errorlevel 1 (
    echo Intentando con ruta alternativa...
    copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
    if errorlevel 1 ( echo ERROR copiando & pause & exit /b 1 )
)
echo OK

git add -f "pages\11_Depositos_Bancarios.py"
git diff --cached --stat
git commit -m "fix: cuentas cargos BBVA/INBURSA corregidas + lectura dinamica desde hoja CUENTAS en plantilla"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliegue en ~1-2 min ===
pause
