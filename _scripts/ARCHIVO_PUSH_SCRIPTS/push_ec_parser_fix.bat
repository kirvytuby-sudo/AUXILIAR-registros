@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Repo: %CD% ===

echo.
echo Verificando git remote...
git remote -v
echo.

echo Copiando ec_parser.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )
echo ec_parser.py OK

echo.
echo Verificando que el fix esta en el archivo...
findstr /C:"FIX: CARGO DOMICILIACION" "ec_parser.py"
if errorlevel 1 (
    echo ERROR: el fix NO esta en el archivo copiado
    pause & exit /b 1
)
echo Fix confirmado OK

git add -f "ec_parser.py"
git diff --cached --stat

git commit -m "fix: _parsear_banorte — busca saldo en lineas de continuacion (CARGO DOMICILIACION)"
if errorlevel 1 (
    echo Nada que commitear o error en commit.
    pause & exit /b 0
)

echo.
echo Haciendo push...
git push origin main
if errorlevel 1 (
    echo.
    echo === ERROR EN PUSH ===
    echo Puede ser problema de autenticacion. Intenta:
    echo   git config --global credential.helper manager
    echo   git push origin main
    pause & exit /b 1
)

echo.
echo === DONE - Fix subido a GitHub ===
pause
