@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
copy /Y "CLAUDE\NOMINA LA SANITARIA\app.py" "app.py"
git add app.py
git commit -m "fix: agregar Opinion IMSS a navegacion app.py"
git push
echo.
echo === DONE ===
pause
