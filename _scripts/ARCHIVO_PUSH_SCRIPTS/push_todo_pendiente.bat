@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Push: todas las correcciones pendientes ===

set SRC=C:\2026\CLAUDE\NOMINA LA SANITARIA

rem 1. ec_parser.py — fix año BBVA CM
copy /Y "%SRC%\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )
echo ec_parser.py OK

rem 2. Estado de Cuenta — saldo auto-deteccion 3 estrategias
copy /Y "%SRC%\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py"
if errorlevel 1 ( echo ERROR copiando 9_Estado_de_Cuenta.py & pause & exit /b 1 )
echo 9_Estado_de_Cuenta.py OK

rem 3. Conciliacion Banco vs Auxiliar — patrones de comisiones BBVA/Banorte
copy /Y "%SRC%\pages\8_Conciliacion_Banco_Auxiliar.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 ( echo ERROR copiando 8_Conciliacion_Banco_Auxiliar.py & pause & exit /b 1 )
echo 8_Conciliacion_Banco_Auxiliar.py OK

rem 4. Depositos Bancarios — cuentas BBVA/INBURSA corregidas + lectura dinamica CUENTAS
copy /Y "%SRC%\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py"
if errorlevel 1 ( echo ERROR copiando 11_Depositos_Bancarios.py & pause & exit /b 1 )
echo 11_Depositos_Bancarios.py OK

git add -f ec_parser.py pages\9_Estado_de_Cuenta.py pages\8_Conciliacion_Banco_Auxiliar.py pages\11_Depositos_Bancarios.py
git diff --cached --stat

git commit -m "fix: anio BBVA CM, saldo ini 3-estrategias, comisiones BBVA/Banorte, cuentas depositos BBVA/INBURSA"
if errorlevel 1 ( echo Nada que commitear. & pause & exit /b 0 )

git push origin main
if errorlevel 1 ( echo ERROR push & pause & exit /b 1 )

echo.
echo === Listo. Streamlit redespliega en ~1-2 min ===
pause
