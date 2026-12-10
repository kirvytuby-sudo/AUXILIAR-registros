@echo off
echo === Push: packages.txt corregido (quitar tesseract-ocr-spa) ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\packages.txt" "packages.txt"
if errorlevel 1 ( echo ERROR al copiar packages.txt & pause & exit /b 1 )
echo packages.txt copiado OK

git add packages.txt
git diff --cached --stat
git commit -m "fix: quitar tesseract-ocr-spa de packages.txt (no existe en Ubuntu)"
git push origin main

echo.
echo === LISTO — Streamlit Cloud reinstalara paquetes ===
pause
