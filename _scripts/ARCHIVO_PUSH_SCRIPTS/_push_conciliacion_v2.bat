@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
echo === Push: Conciliacion Banco-Aux v2 ===
git add pages/8_Conciliacion_Banco_Auxiliar.py _app/gui_conciliacion.py
git commit -m "feat: conciliacion banco-aux v2 - exacto+combo, mismo mes, 3 hojas Excel"
git push
echo.
echo === LISTO ===
pause
