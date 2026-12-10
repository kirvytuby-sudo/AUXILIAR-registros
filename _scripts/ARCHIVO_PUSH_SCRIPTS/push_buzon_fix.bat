@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Directorio actual: %CD% ===

rem Verificar que el origen existe
if not exist "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" (
    echo ERROR: No se encuentra la fuente: CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py
    pause & exit /b 1
)
echo Fuente 16_Buzon_SAT.py encontrada OK

rem Crear carpeta pages si no existe
if not exist pages mkdir pages
echo Carpeta pages lista

rem Copiar archivos
copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
echo 16_Buzon_SAT.py copiado OK

copy /Y "CLAUDE\NOMINA LA SANITARIA\app.py" "app.py"
if errorlevel 1 ( echo ERROR copiando app.py & pause & exit /b 1 )
echo app.py copiado OK

rem Mostrar estado git antes
echo.
echo === git status ===
git status --short

rem Agregar y commitear
git add "pages/16_Buzon_SAT.py" "app.py"
git diff --cached --stat
git commit -m "feat: Buzon SAT — pagina Streamlit notificaciones y comunicados"
git push origin main

echo.
echo === DONE ===
pause
