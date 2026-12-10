@echo off
echo === Push: fix keywords abonos Depositos Bancarios ===
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
if errorlevel 1 ( echo ERROR al copiar & pause & exit /b 1 )
echo Copiado OK

git add pages\11_Depositos_Bancarios.py
git diff --cached --stat
git commit -m "fix: depositos — keywords BANORTE/TRANSITO/EFECTIVO en _ABONO_KW; fallback sem15->sem16"
git push origin main

echo.
echo === LISTO ===
pause
