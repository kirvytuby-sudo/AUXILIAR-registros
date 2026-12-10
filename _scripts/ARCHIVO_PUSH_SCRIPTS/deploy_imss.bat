@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
copy /Y "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\pages\15_Opinion_IMSS.py" "C:\Users\irvin_x1nk6\Desktop\pages\15_Opinion_IMSS.py"
copy /Y "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\requirements.txt" "C:\Users\irvin_x1nk6\Desktop\requirements.txt"
git add pages/15_Opinion_IMSS.py requirements.txt
git commit -m "feat: modulo Opinion IMSS con Playwright (Buzon IMSS Art.32D)"
git push
echo.
echo === DONE ===
pause
