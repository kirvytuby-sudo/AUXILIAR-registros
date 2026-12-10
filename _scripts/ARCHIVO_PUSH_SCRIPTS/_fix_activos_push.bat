@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
git add pages/4_Ventas_del_Dia.py
git commit -m "fix: mostrar todos los clientes de plantilla sin filtrar por cero - El filtro _activos eliminaba clientes cuyo nombre en hoja CUENTAS no coincide con col Q de despachos. Ahora se muestran todos y el log avisa cuales no tienen importe."
git push origin main
echo.
echo === LISTO ===
pause
