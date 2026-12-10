@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Directorio actual: %CD% ===

if not exist "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" (
    echo ERROR: No se encuentra la fuente
    pause & exit /b 1
)
if not exist pages mkdir pages

copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando & pause & exit /b 1 )
echo 16_Buzon_SAT.py copiado OK

git add "pages/16_Buzon_SAT.py"
git diff --cached --stat
git commit -m "fix: Buzon SAT — corregir conexion Supabase y cargar empresas de Constancia SAT"
git push origin main

echo.
echo === DONE ===
pause
