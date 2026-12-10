@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop"
echo === COMMIT ACTUAL ===
git log --oneline -3

echo.
echo === ec_parser.py en git HEAD (lineas criticas) ===
git show HEAD:ec_parser.py | findstr /i "pat_monto.search Corporate deMar Formato v2025"

echo.
echo === Primeras 6 lineas de ec_parser.py en git HEAD ===
git show HEAD:ec_parser.py | head -6

echo.
echo === Lineas 695-710 de ec_parser.py en git HEAD (zona del guard) ===
git show HEAD:ec_parser.py | python -c "
import sys
lines = sys.stdin.read().splitlines()
for i, l in enumerate(lines[690:715], 691):
    print(f'{i:4d}: {l}')
"

echo.
echo === DONE ===
pause
