@echo off
echo === Pusheando fix IndentationError: 8_Conciliacion_Banco_Auxiliar.py ===

rem El repo git esta en C:\Users\irvin_x1nk6\Desktop
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

rem Copiar desde la nueva ubicacion (C:\2026\CLAUDE\NOMINA LA SANITARIA)
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 (
    echo ERROR al copiar el archivo
    pause
    exit /b 1
)
echo Archivo copiado OK

git add pages\8_Conciliacion_Banco_Auxiliar.py
git diff --cached --stat
git commit -m "fix: IndentationError en write_sin_con_por_banco (push desde local)"
git push origin main

echo.
echo === LISTO — Streamlit redeploya automaticamente ===
pause
