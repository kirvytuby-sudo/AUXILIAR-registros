@echo off
set SRC=C:\2026\CLAUDE\NOMINA LA SANITARIA
cd /d "%SRC%"
git add requirements.txt
git diff --cached --quiet && (echo Nada que commitear. & goto fin)
git commit -m "fix: streamlit>=1.38.0 para st.navigation() + reboot cache 2026-08-05"
git push
:fin
pause
