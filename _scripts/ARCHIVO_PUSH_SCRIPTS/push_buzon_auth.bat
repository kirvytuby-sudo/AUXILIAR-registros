@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === %CD% ===

if not exist pages mkdir pages
copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
echo Copiado OK

git add "pages/16_Buzon_SAT.py"
git diff --cached --stat
git commit -m "feat: Buzon SAT — auth con sat_users igual que Constancia SAT + tarjetas"
if errorlevel 1 (
    git commit --allow-empty -m "chore: trigger redeploy Buzon SAT"
)
git push origin main

echo.
echo === DONE ===
pause
