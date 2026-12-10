@echo off
echo === Push 12_Constancia_y_Opinion_SAT.py ===
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
git add pages\12_Constancia_y_Opinion_SAT.py
git diff --cached --stat
git commit -m "feat(sat): agregar opcion borrar empresa guardada en modulo Constancia y Opinion SAT"
git push origin main
echo.
echo === LISTO ===
pause
