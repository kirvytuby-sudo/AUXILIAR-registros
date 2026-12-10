@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Fix cache ec_parser — redeploy ===

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR copiando & pause & exit /b 1 )
echo OK

git add -f "pages\9_Estado_de_Cuenta.py"
git diff --cached --stat
git commit -m "fix: quitar @st.cache_resource de _importar_parser — ec_parser se recargaba en cache"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliegue en ~1-2 min ===
pause
