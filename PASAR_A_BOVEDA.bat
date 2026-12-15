@echo off
cd /d "%~dp0"
python -c "import cryptography" 2>nul || python -m pip install cryptography
python PASAR_A_BOVEDA.py
