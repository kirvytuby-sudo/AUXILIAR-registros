@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
python -c "
with open('pages/8_Conciliacion_Banco_Auxiliar.py', encoding='utf-8') as f:
    lines = f.readlines()
print(f'Total lineas: {len(lines)}')
print('Primeras 5:')
for l in lines[:5]:
    print(repr(l[:80]))
has_conciliar = any('def conciliar' in l for l in lines)
has_match = any('def _match' in l for l in lines)
print(f'conciliar(): {has_conciliar}  |  _match(): {has_match}')
" > _scripts\page8_check.txt 2>&1
type _scripts\page8_check.txt
pause
