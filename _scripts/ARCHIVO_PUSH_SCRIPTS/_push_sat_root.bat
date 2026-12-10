@echo off
echo === Parchando archivo raiz y pusheando ===
python "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\_patch_sat_root.py"
if errorlevel 1 (
    echo ERROR en el script Python
    pause
    exit /b 1
)
echo.
echo === Git push desde raiz del repo ===
cd /d "C:\Users\irvin_x1nk6\Desktop"
git add "pages\12_Constancia_y_Opinion_SAT.py"
git diff --cached --stat
git commit -m "feat(sat): boton borrar empresa guardada en modulo Constancia y Opinion SAT"
git push origin main
echo.
echo === LISTO ===
pause
