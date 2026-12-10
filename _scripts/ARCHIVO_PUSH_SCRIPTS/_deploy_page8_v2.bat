@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

echo === Copiando v2 al destino ===
copy /y "_scripts\page8_v2.py" "pages\8_Conciliacion_Banco_Auxiliar.py"
if errorlevel 1 (
    echo ERROR: no se pudo copiar el archivo
    pause
    exit /b 1
)

echo.
echo === Verificando contenido ===
python -c "
with open('pages/8_Conciliacion_Banco_Auxiliar.py', encoding='utf-8') as f:
    lines = f.readlines()
has_v2 = any('def conciliar' in l for l in lines)
has_v1 = any('def _match' in l for l in lines)
print(f'Lineas: {len(lines)}  |  conciliar(): {has_v2}  |  _match(): {has_v1}')
"

echo.
echo === Git add + commit + push ===
git add pages/8_Conciliacion_Banco_Auxiliar.py
git status
git commit -m "feat: conciliacion banco-aux v2 - exacto+combo, mismo mes, 3 hojas"
git push

echo.
echo === LISTO ===
pause
