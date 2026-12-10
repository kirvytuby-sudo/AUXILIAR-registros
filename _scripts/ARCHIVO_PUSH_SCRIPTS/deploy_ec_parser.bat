@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
copy /Y "CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR copiando ec_parser.py & pause & exit /b 1 )
git add ec_parser.py
git commit -m "fix: AMEX fecha sin 'de' + nuevo parser BANSI en ec_parser.py"
git push
echo.
echo === DONE ===
pause
