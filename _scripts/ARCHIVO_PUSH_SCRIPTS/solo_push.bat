@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === Repo: %CD% ===
echo.

echo Estado git:
git status --short
echo.

echo Ultimos commits:
git log --oneline -5
echo.

echo Intentando push...
git push origin main
echo.
echo Codigo de salida: %errorlevel%

if errorlevel 1 (
    echo.
    echo === PUSH FALLO ===
    echo Intentando con credenciales...
    git push https://github.com/kirvytuby-sudo/AUXILIAR-registros.git main
)

echo.
pause
