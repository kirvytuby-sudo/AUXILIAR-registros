@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === %CD% ===

if not exist pages mkdir pages

echo Copiando ec_parser.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )
echo ec_parser.py OK

echo Copiando pages\9_Estado_de_Cuenta.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR copiando 9_Estado_de_Cuenta.py & pause & exit /b 1 )
echo 9_Estado_de_Cuenta.py OK

echo Copiando pages\15_Opinion_IMSS.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\15_Opinion_IMSS.py" "pages\15_Opinion_IMSS.py"
if errorlevel 1 ( echo ERROR copiando 15_Opinion_IMSS.py & pause & exit /b 1 )
echo 15_Opinion_IMSS.py OK

echo Copiando pages\16_Buzon_SAT.py...
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\16_Buzon_SAT.py" "pages\16_Buzon_SAT.py"
if errorlevel 1 ( echo ERROR copiando 16_Buzon_SAT.py & pause & exit /b 1 )
echo 16_Buzon_SAT.py OK

git add -f "ec_parser.py" "pages\9_Estado_de_Cuenta.py" "pages\15_Opinion_IMSS.py" "pages\16_Buzon_SAT.py"
git diff --cached --stat

git commit -m "feat: unificar auth SAT/IMSS, panel admin en Buzon SAT, nombre banco en Excel"
if errorlevel 1 (
    echo Nada que commitear.
    pause & exit /b 0
)
git push origin main

echo.
echo === DONE ===
pause
