@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
copy /Y "CLAUDE\NOMINA LA SANITARIA\app.py" "app.py"
if errorlevel 1 ( echo ERROR copiando app.py & pause & exit /b 1 )
git add pages\16_Buzon_SAT.py app.py
git commit -m "feat: Buzon Tributario SAT — notificaciones y comunicados con e.firma"
git push
echo.
echo === DONE ===
pause
