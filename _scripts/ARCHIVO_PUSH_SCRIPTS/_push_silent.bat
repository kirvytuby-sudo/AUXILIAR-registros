@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
set LOG=C:\2026\CLAUDE\NOMINA LA SANITARIA\_scripts\_push_log.txt
echo === %DATE% %TIME% === > "%LOG%"

copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\app.py" "app.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\19_Ventas_del_Dia_Prepago.py" "pages\19_Ventas_del_Dia_Prepago.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\4_Ventas_del_Dia.py" "pages\4_Ventas_del_Dia.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\20_Ventas_del_Dia_MENA_2024.py" "pages\20_Ventas_del_Dia_MENA_2024.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\ec_parser.py" "ec_parser.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\9_Estado_de_Cuenta.py" "pages\9_Estado_de_Cuenta.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\11_Depositos_Bancarios.py" "pages\11_Depositos_Bancarios.py" >> "%LOG%" 2>&1
copy /Y "C:\2026\CLAUDE\NOMINA LA SANITARIA\pages\0_Inicio.py" "pages\0_Inicio.py" >> "%LOG%" 2>&1

git add -f "app.py" "pages\19_Ventas_del_Dia_Prepago.py" "pages\4_Ventas_del_Dia.py" "pages\20_Ventas_del_Dia_MENA_2024.py" "ec_parser.py" "pages\9_Estado_de_Cuenta.py" "pages\11_Depositos_Bancarios.py" "pages\0_Inicio.py" >> "%LOG%" 2>&1
git diff --cached --stat >> "%LOG%" 2>&1
git commit -m "fix: Inicio — quita mensaje diagnostico DyP" >> "%LOG%" 2>&1
git push origin HEAD:main >> "%LOG%" 2>&1
git push origin HEAD:principal >> "%LOG%" 2>&1
git log --oneline -5 >> "%LOG%" 2>&1
echo === FIN === >> "%LOG%"
