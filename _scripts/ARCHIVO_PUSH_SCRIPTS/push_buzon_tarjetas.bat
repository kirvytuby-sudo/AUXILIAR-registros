@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === %CD% ===

if not exist pages mkdir pages
copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
echo Copiado OK

echo.
echo === git status antes ===
git status --short pages/16_Buzon_SAT.py

git add "pages/16_Buzon_SAT.py"

echo.
echo === diff staged ===
git diff --cached -- pages/16_Buzon_SAT.py | head -30

git commit -m "feat: Buzon SAT — tarjetas con checkbox al estilo Constancia SAT"
if errorlevel 1 (
    echo.
    echo Nada que commitear — forzando commit vacio para trigger...
    git commit --allow-empty -m "chore: trigger redeploy Buzon SAT tarjetas"
)
git push origin main

echo.
echo === DONE ===
pause
