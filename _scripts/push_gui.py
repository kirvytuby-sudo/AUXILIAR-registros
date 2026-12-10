"""Copia gui_conciliacion.py del workspace al repo y hace push."""
import os, shutil, subprocess, hashlib

workspace = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\gui_conciliacion.py"
git_root  = r"C:\Users\irvin_x1nk6\Desktop"
destino   = os.path.join(git_root, "gui_conciliacion.py")

# 1. Leer ambos y comparar
with open(workspace, 'rb') as f: ws_bytes = f.read()
with open(destino,   'rb') as f: dt_bytes = f.read()

ws_md5 = hashlib.md5(ws_bytes).hexdigest()
dt_md5 = hashlib.md5(dt_bytes).hexdigest()
print(f"Workspace : {len(ws_bytes):,} bytes  MD5={ws_md5[:8]}")
print(f"Destino   : {len(dt_bytes):,} bytes  MD5={dt_md5[:8]}")

if ws_md5 == dt_md5:
    print("ARCHIVOS IDENTICOS — copiando de todas formas para forzar git add")

# 2. Copiar (forzar sobreescritura)
shutil.copy2(workspace, destino)
print(f"Copiado: {destino}")

# 3. Git status antes
os.chdir(git_root)
r = subprocess.run(['git', 'status', 'gui_conciliacion.py'], capture_output=True, text=True)
print("\ngit status:\n", r.stdout or r.stderr)

# 4. Git add + diff
subprocess.run(['git', 'add', 'gui_conciliacion.py'])
r = subprocess.run(['git', 'diff', '--cached', '--stat', 'gui_conciliacion.py'],
                   capture_output=True, text=True)
print("git diff --cached --stat:\n", r.stdout or "(sin cambios)")

# 5. Commit
r = subprocess.run(['git', 'commit', '-m',
    'feat(vd): _match_cliente + _detectar_columnas + fila 0 numeracion en GUI'],
    capture_output=True, text=True)
print("git commit:\n", r.stdout or r.stderr)

# 6. Push
r = subprocess.run(['git', 'push', 'origin', 'main'], capture_output=True, text=True)
print("git push:\n", r.stdout or r.stderr)

print("\n=== LISTO ===")
input("Enter para cerrar...")
