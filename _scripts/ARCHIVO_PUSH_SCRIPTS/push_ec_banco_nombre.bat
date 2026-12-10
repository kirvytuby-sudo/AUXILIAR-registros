@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === %CD% ===

echo Copiando ec_parser.py...
copy /Y "CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )

echo Copiando pages\9_Estado_de_Cuenta.py...
if not exist pages mkdir pages
copy /Y "CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR copiando 9_Estado_de_Cuenta.py & pause & exit /b 1 )

git add -f "ec_parser.py" "pages\9_Estado_de_Cuenta.py"
git diff --cached --stat

git commit -m "feat: mostrar nombre del banco en titulo del Excel de Estado de Cuenta"
if errorlevel 1 (
    echo Nada que commitear.
    pause & exit /b 0
)
git push origin main

echo.
echo === DONE ===
pause
