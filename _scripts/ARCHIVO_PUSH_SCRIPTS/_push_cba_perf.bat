@echo off
echo === Push rapido: 8_Conciliacion_Banco_Auxiliar.py ===
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add pages\8_Conciliacion_Banco_Auxiliar.py
git diff --cached --stat
git commit -m "fix: sin conciliar — cursores independientes banco/aux; perf: cap combo a 18"
git push origin main

echo.
echo === LISTO ===
pause
