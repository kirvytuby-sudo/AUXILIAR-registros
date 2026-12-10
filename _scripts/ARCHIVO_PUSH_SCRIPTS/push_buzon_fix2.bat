@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Repo: %CD% ===

if not exist pages mkdir pages

echo Copiando requirements.txt...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\requirements.txt" "requirements.txt"
if errorlevel 1 ( echo ERROR copiando requirements.txt & pause & exit /b 1 )
echo requirements.txt OK

echo Copiando pages\16_Buzon_SAT.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
echo 16_Buzon_SAT.py OK

git add -f "requirements.txt" "pages\16_Buzon_SAT.py"
git diff --cached --stat

git commit -m "fix: pin playwright==1.43.0 — evita chromium-headless-shell-1228 no instalado"
if errorlevel 1 (
    echo Nada que commitear.
    pause & exit /b 0
)
git push origin main

echo.
echo === DONE — Streamlit Cloud descargara playwright 1.43.0 y chromium ===
pause
