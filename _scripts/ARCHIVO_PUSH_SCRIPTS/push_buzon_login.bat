@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Repo: %CD% ===

if not exist pages mkdir pages

echo Copiando pages\16_Buzon_SAT.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
echo 16_Buzon_SAT.py OK

git add -f "pages\16_Buzon_SAT.py"
git diff --cached --stat

git commit -m "fix: login SAT con anti-bot flags, debug prints, remove --single-process"
if errorlevel 1 (
    echo Nada que commitear.
    pause & exit /b 0
)
git push origin main

echo.
echo === DONE ===
pause
