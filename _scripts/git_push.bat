@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

echo === Configurando remote ===
git remote remove origin 2>nul
git remote add origin https://github.com/kirvytuby-sudo/AUXILIAR-registros.git

echo === Reparando HEAD ===
git symbolic-ref HEAD refs/heads/main

echo === Agregando archivos ===
git add gui_conciliacion.py pages/11_Depositos_Bancarios.py app.py

echo === Commit ===
git commit -m "feat: modulo Depositos Bancarios en GUI y Streamlit (BBVA/Banorte/Inbursa)"

echo === Push ===
git push -u origin main

echo.
echo === LISTO. Presiona cualquier tecla para cerrar ===
pause
