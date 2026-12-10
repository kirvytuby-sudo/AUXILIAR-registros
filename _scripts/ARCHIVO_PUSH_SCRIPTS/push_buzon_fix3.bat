@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Repo: %CD% ===

if not exist pages mkdir pages

echo Copiando packages.txt...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\packages.txt" "packages.txt"
if errorlevel 1 ( echo ERROR copiando packages.txt & pause & exit /b 1 )
echo packages.txt OK

echo Copiando requirements.txt...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\requirements.txt" "requirements.txt"
if errorlevel 1 ( echo ERROR copiando requirements.txt & pause & exit /b 1 )
echo requirements.txt OK

echo Copiando pages\16_Buzon_SAT.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
echo 16_Buzon_SAT.py OK

git add -f "packages.txt" "requirements.txt" "pages\16_Buzon_SAT.py"
git diff --cached --stat

git commit -m "fix: playwright sin --with-deps, packages.txt con libs de sistema para chromium"
if errorlevel 1 (
    echo Nada que commitear.
    pause & exit /b 0
)
git push origin main

echo.
echo === DONE — Streamlit Cloud instalara libs de sistema desde packages.txt ===
pause
