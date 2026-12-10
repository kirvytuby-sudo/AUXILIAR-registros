@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: 3 estrategias auto-deteccion saldo inicial ===

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR & pause & exit /b 1 )
echo OK

git add -f "pages\9_Estado_de_Cuenta.py"
git diff --cached --stat
git commit -m "fix: auto-deteccion saldo ini — 3 estrategias: extract_text todas paginas + extract_words + back-calc 5-tupla"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliegue en ~1-2 min ===
pause
