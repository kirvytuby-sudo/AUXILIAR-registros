@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: patrones comisiones BBVA + Banorte ===

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR & pause & exit /b 1 )
echo OK

git add -f "pages\8_Conciliacion_Banco_Auxiliar.py"
git diff --cached --stat
git commit -m "feat: patrones comisiones BBVA (TASA DES, TERMINALES, COM VTA NAL/TDC) + Banorte SPEI a PAT_COM"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliegue en ~1-2 min ===
pause
