@echo off
echo === Force push con HEAD explicito ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

echo Estado actual del repo:
git log --oneline -3
echo.
echo Remote tracking:
git log --oneline origin/main -3 2>nul
echo.

rem Push forzado apuntando al HEAD local
git push origin HEAD:main --force

echo.
echo === Verificando log post-push ===
git log --oneline -3
echo.
echo === LISTO ===
pause
