@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === %CD% ===

copy /Y "CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )
echo ec_parser.py copiado OK

echo === Verificando gitignore ===
git check-ignore -v ec_parser.py

echo === Forzando git add (bypass gitignore si es necesario) ===
git add -f "ec_parser.py"
git diff --cached --stat

git commit -m "fix: ec_parser AMEX v2 — Corporate Card deMar + Detalle Transaccion"
if errorlevel 1 (
    echo Nada que commitear — forzando commit vacio para trigger Streamlit Cloud...
    git commit --allow-empty -m "chore: force redeploy ec_parser AMEX fix v24jul"
)
git push origin main

echo.
echo === DONE ===
pause
