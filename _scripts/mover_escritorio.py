"""
Mueve carpetas del escritorio relacionadas con la app a NOMINA LA SANITARIA.
"""
import os
import shutil
import glob

escritorio = r"C:\Users\irvin_x1nk6\Desktop"
destino   = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"

# Carpetas/archivos a NO mover (git repo, accesos directos, sistema)
no_mover = {
    "pages",           # git repo
    ".devcontainer",   # git repo
    "packages",        # git repo
    "CLAUDE",          # carpeta padre
    "Papelera de reciclaje",  # sistema
}

# Extensiones de accesos directos (no mover)
ext_skip = {".lnk", ".url"}

# Archivos que son parte del git repo (raíz del repo)
archivos_git = {
    "app.py", "conciliacion_nomina.py", "gui_conciliacion.py",
    "ec_parser.py", "requirements.txt", "requirements",
    ".gitignore", "9_Estado_de_Cuenta.py"
}

movidos = []
errores = []

for item in os.listdir(escritorio):
    ruta = os.path.join(escritorio, item)

    # Saltar si está en la lista de exclusión
    if item in no_mover:
        continue

    # Saltar accesos directos
    _, ext = os.path.splitext(item)
    if ext.lower() in ext_skip:
        continue

    # Saltar archivos del git repo
    if item in archivos_git:
        continue

    # Solo mover carpetas (no archivos sueltos que sean del repo)
    if os.path.isdir(ruta):
        destino_final = os.path.join(destino, item)
        try:
            if os.path.exists(destino_final):
                print(f"YA EXISTE: {item} → se omite")
            else:
                shutil.move(ruta, destino_final)
                movidos.append(item)
                print(f"MOVIDO: {item}")
        except Exception as e:
            errores.append(f"{item}: {e}")
            print(f"ERROR: {item} → {e}")

print(f"\n=== LISTO ===")
print(f"Movidos: {len(movidos)}")
if errores:
    print(f"Errores: {errores}")
input("Presiona Enter para cerrar...")
