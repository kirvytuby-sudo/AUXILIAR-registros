"""Verifica el estado de gui_conciliacion.py en git vs workspace."""
import os, subprocess, hashlib

git_root  = r"C:\Users\irvin_x1nk6\Desktop"
workspace = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\gui_conciliacion.py"
destino   = os.path.join(git_root, "gui_conciliacion.py")

os.chdir(git_root)

# MD5 de ambos archivos
with open(workspace, 'rb') as f: ws = f.read()
with open(destino,   'rb') as f: dt = f.read()
print(f"Workspace : {len(ws):,} bytes  MD5={hashlib.md5(ws).hexdigest()[:8]}")
print(f"git root  : {len(dt):,} bytes  MD5={hashlib.md5(dt).hexdigest()[:8]}")
print(f"Identicos : {ws == dt}")

# Últimos 5 commits de gui_conciliacion.py
r = subprocess.run(['git', 'log', '--oneline', '-5', 'gui_conciliacion.py'],
                   capture_output=True, text=True)
print(f"\nÚltimos commits de gui_conciliacion.py:\n{r.stdout or '(ninguno)'}")

# Verificar cambios clave en el archivo de git
text = dt.decode('utf-8', errors='replace')
checks = {
    '_vd_match_cliente': '_vd_match_cliente' in text,
    '_vd_detectar_columnas': '_vd_detectar_columnas' in text,
    'fila 0 numeracion': 'for c in range(TOTAL_COLS): ws.write(0, c, c, f_acct)' in text,
    'merge en fila 1': 'ws.merge_range(1, 0, 1' in text,
    'row = ri + 4': 'row = ri + 4' in text,
}
print("\nChecks en git root:")
for k, v in checks.items():
    print(f"  {'OK' if v else 'FALTA'}: {k}")

input("\nEnter para cerrar...")
