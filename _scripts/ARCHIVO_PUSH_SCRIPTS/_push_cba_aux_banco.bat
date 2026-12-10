@echo off
echo === Push: auxiliar sin conciliar separado por banco (Cta. Desc.) ===
cd /d "C:\Users\irvin_x1nk6\Desktop"
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK
git add pages\8_Conciliacion_Banco_Auxiliar.py
git diff --cached --stat
git commit -m "feat: banco_tag auxiliar desde Cta.Desc. (Banorte/BBVA/Inbursa)"
git push origin HEAD:main
echo.
echo === LISTO ===
pause
