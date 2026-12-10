@echo off
echo === COPIANDO archivo corregido a la raiz del repo ===
copy /Y "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\gui_conciliacion.py" "C:\Users\irvin_x1nk6\Desktop\gui_conciliacion.py"
if errorlevel 1 (
    echo ERROR: no se pudo copiar el archivo
    pause
    exit /b 1
)
echo OK - archivo copiado

echo.
echo === COMMITEANDO DESDE LA RAIZ DEL REPO ===
cd /d "C:\Users\irvin_x1nk6\Desktop"
git add gui_conciliacion.py
git diff --cached --stat
git commit -m "feat(vd): _match_cliente + _detectar_columnas + fila 0 numeracion en GUI"
git push origin main
echo.
echo === LISTO ===
pause
