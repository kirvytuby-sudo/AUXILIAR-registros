@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
echo === Push: Streamlit Conciliacion Banco-Aux v2 ===
git add pages/8_Conciliacion_Banco_Auxiliar.py
git status
git commit -m "feat: streamlit conciliacion banco-aux v2 - exacto+combo, mismo mes, 3 hojas"
git push
echo.
echo === LISTO ===
pause
