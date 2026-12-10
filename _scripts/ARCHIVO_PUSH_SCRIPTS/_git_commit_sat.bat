@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
echo Configurando remote...
git remote remove origin 2>nul
git remote add origin https://github.com/kirvytuby-sudo/AUXILIAR-registros.git
git symbolic-ref HEAD refs/heads/main
echo Agregando archivo...
git add app.py
git commit -m "feat: home - todas tarjetas disponibles y clickeables"
echo Haciendo push a GitHub...
git push -u origin main
echo.
echo === LISTO. Presiona cualquier tecla para cerrar ===
pause
