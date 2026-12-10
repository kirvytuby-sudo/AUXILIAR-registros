@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
echo === GIT LOG (ultimos 5) === > _scripts\diag_git.txt
git log --oneline -5 >> _scripts\diag_git.txt 2>&1
echo. >> _scripts\diag_git.txt
echo === GIT LOG pages/8 === >> _scripts\diag_git.txt
git log --oneline pages/8_Conciliacion_Banco_Auxiliar.py >> _scripts\diag_git.txt 2>&1
echo. >> _scripts\diag_git.txt
echo === GIT STATUS === >> _scripts\diag_git.txt
git status >> _scripts\diag_git.txt 2>&1
echo. >> _scripts\diag_git.txt
echo === ARCHIVO LOCAL (primeras 10 lineas) === >> _scripts\diag_git.txt
python -c "
with open('pages/8_Conciliacion_Banco_Auxiliar.py', encoding='utf-8') as f:
    lines = f.readlines()
print(f'Total lineas: {len(lines)}')
has_conciliar = any('def conciliar' in l for l in lines)
has_match = any('def _match' in l for l in lines)
print(f'def conciliar(): {has_conciliar}')
print(f'def _match(): {has_match}')
print('Lineas 1-6:')
for l in lines[:6]: print(repr(l.rstrip()))
" >> _scripts\diag_git.txt 2>&1
echo. >> _scripts\diag_git.txt
echo === GIT DIFF (staged) === >> _scripts\diag_git.txt
git diff --cached pages/8_Conciliacion_Banco_Auxiliar.py >> _scripts\diag_git.txt 2>&1
echo. >> _scripts\diag_git.txt
echo === GIT DIFF (working tree) === >> _scripts\diag_git.txt
git diff pages/8_Conciliacion_Banco_Auxiliar.py >> _scripts\diag_git.txt 2>&1
type _scripts\diag_git.txt
pause
