@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
git stash
git pull --rebase origin main
git stash pop
git push origin main
echo.
echo === LISTO ===
pause
