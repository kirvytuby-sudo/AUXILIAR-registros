@echo off
cd /d "C:\2026\CLAUDE\NOMINA LA SANITARIA"
echo.
echo ============================================================
echo   PUSH A GITHUB — auxiliar-registros (rama: main)
echo ============================================================
echo.

REM Limpiar credenciales cacheadas para que pida el token
cmdkey /delete:git:https://github.com >nul 2>nul
cmdkey /delete:LegacyGeneric:target=git:https://github.com >nul 2>nul

echo Cuando pida contrasena, pega tu token de GitHub (ghp_...)
echo.

REM Empujar rama push-to-main → remote main
git push https://kirvytuby-sudo@github.com/kirvytuby-sudo/auxiliar-registros.git push-to-main:main

echo.
if %errorlevel% == 0 (
    echo ============================================================
    echo   PUSH EXITOSO
    echo   La app se actualizara en: auxiliar-registros.streamlit.app
    echo ============================================================
) else (
    echo ERROR. Verifica tu token ghp_ o permisos del repo.
)
echo.
pause
