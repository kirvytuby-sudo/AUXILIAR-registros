@echo off
echo === Copiando archivos y pusheando a GitHub ===
cd /d "C:\Users\irvin_x1nk6\Desktop"

if not exist pages mkdir pages

set SRC=C:\2026\CLAUDE\NOMINA LA SANITARIA

rem ── app principal y tema ─────────────────────────────────────────────────────
copy /Y "%SRC%\app.py"     "app.py"
if errorlevel 1 ( echo ERROR al copiar app.py & pause & exit /b 1 )
echo app.py copiado OK

copy /Y "%SRC%\_theme.py"  "_theme.py"
if errorlevel 1 ( echo ERROR al copiar _theme.py & pause & exit /b 1 )
echo _theme.py copiado OK

copy /Y "%SRC%\_auth.py"   "_auth.py"
if errorlevel 1 ( echo ERROR al copiar _auth.py & pause & exit /b 1 )
echo _auth.py copiado OK

copy /Y "%SRC%\_viewer.py" "_viewer.py"
if errorlevel 1 ( echo ERROR al copiar _viewer.py & pause & exit /b 1 )
echo _viewer.py copiado OK

if not exist ".streamlit" mkdir ".streamlit"
copy /Y "%SRC%\.streamlit\config.toml" ".streamlit\config.toml"
if errorlevel 1 ( echo ERROR al copiar config.toml & pause & exit /b 1 )
echo config.toml copiado OK

rem ── conciliacion_nomina ───────────────────────────────────────────────────────
copy /Y "%SRC%\conciliacion_nomina.py" "conciliacion_nomina.py"
if errorlevel 1 ( echo ERROR al copiar conciliacion_nomina & pause & exit /b 1 )
echo conciliacion_nomina.py copiado OK

rem ── ec_parser ─────────────────────────────────────────────────────────────────
copy /Y "%SRC%\ec_parser.py" "ec_parser.py"
if errorlevel 1 ( echo ERROR al copiar ec_parser & pause & exit /b 1 )
echo ec_parser.py copiado OK

rem ── fortez_depositos ─────────────────────────────────────────────────────────
copy /Y "%SRC%\fortez_depositos.py" "fortez_depositos.py"
if errorlevel 1 ( echo ERROR al copiar fortez_depositos & pause & exit /b 1 )
echo fortez_depositos.py copiado OK

rem ── páginas ───────────────────────────────────────────────────────────────────
for %%F in (
    0_Inicio.py
    1_Pagos_Bancarios.py
    2_Provision_Nomina.py
    4_Ventas_del_Dia.py
    5_Conciliacion_SAT.py
    6_Reconciliacion.py
    8_Conciliacion_Banco_Auxiliar.py
    9_Estado_de_Cuenta.py
    10_Control_Despacho_vs_Ventas.py
    11_Depositos_Bancarios.py
    12_Constancia_y_Opinion_SAT.py
    14_Poliza_Nomina.py
    17_Depositos_Bancarios_Fortez.py
    18_Poliza_Pago_Nomina.py
    15_Opinion_IMSS.py
    16_Buzon_SAT.py
) do (
    copy /Y "%SRC%\pages\%%F" "pages\%%F"
    if errorlevel 1 ( echo ERROR al copiar %%F & pause & exit /b 1 )
    echo %%F copiada OK
)

rem ── requirements ─────────────────────────────────────────────────────────────
copy /Y "%SRC%\requirements.txt" "requirements.txt"
if errorlevel 1 ( echo ERROR al copiar requirements & pause & exit /b 1 )
echo requirements.txt copiado OK

rem ── eliminar páginas muertas del repo ────────────────────────────────────────
for %%F in (5_Estado_de_Cuenta.py 7_Conciliacion_SAT.py 3_Prestamos.py) do (
    if exist "pages\%%F" (
        del "pages\%%F"
        git rm --cached "pages/%%F" 2>nul
        echo %%F eliminada del repo
    )
)

rem ── git ──────────────────────────────────────────────────────────────────────
git add app.py _theme.py _auth.py _viewer.py .streamlit\config.toml conciliacion_nomina.py ec_parser.py ^
        fortez_depositos.py requirements.txt ^
        pages\0_Inicio.py pages\1_Pagos_Bancarios.py pages\2_Provision_Nomina.py ^
        pages\4_Ventas_del_Dia.py pages\5_Conciliacion_SAT.py ^
        pages\6_Reconciliacion.py pages\8_Conciliacion_Banco_Auxiliar.py ^
        pages\9_Estado_de_Cuenta.py pages\10_Control_Despacho_vs_Ventas.py ^
        pages\11_Depositos_Bancarios.py pages\12_Constancia_y_Opinion_SAT.py ^
        pages\14_Poliza_Nomina.py pages\15_Opinion_IMSS.py pages\16_Buzon_SAT.py ^
        pages\17_Depositos_Bancarios_Fortez.py pages\18_Poliza_Pago_Nomina.py

git diff --cached --stat
git commit -m "feat: _viewer.py visor Excel editable en todos los modulos; fix ISR asimilados (ASIMIL); animaciones CSS; Supabase DNS check"
git push origin main

echo.
echo === LISTO ===
pause
