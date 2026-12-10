"""Corrige encoding de 5_Conciliacion_SAT.py y hace push."""
import os, subprocess, sys

workspace_pages = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\pages"
git_root = r"C:\Users\irvin_x1nk6\Desktop"
# Fuente: archivo ya corregido en el workspace
src = os.path.join(workspace_pages, "5_Conciliacion_SAT.py")
# Destino: repo git del Desktop (para Streamlit Cloud)
dst = os.path.join(git_root, "pages", "5_Conciliacion_SAT.py")

# 1. Leer archivo ya corregido del workspace y copiar al git root
import shutil
raw = open(src, "rb").read()
txt = raw.decode("utf-8")
try:
    fixed = txt.encode("latin-1").decode("utf-8")
except Exception:
    fixed = txt  # ya esta correcto

# Escribir al destino en el Desktop repo
os.makedirs(os.path.dirname(dst), exist_ok=True)
open(dst, "w", encoding="utf-8").write(fixed)
print(f"Copiado y corregido: {dst}")

# 2. Git add + commit + push
os.chdir(git_root)
for cmd in [
    ["git", "add", "pages/5_Conciliacion_SAT.py"],
    ["git", "commit", "-m", "fix: encoding UTF-8 en 5_Conciliacion_SAT.py - simbolos corregidos"],
    ["git", "push", "origin", "main"],
]:
    r = subprocess.run(cmd, capture_output=True, text=True)
    print(r.stdout or r.stderr)

print("\n=== LISTO ===")
input("Enter para cerrar...")
