"""
Parcha el app.py del repo (Desktop) para agregar Impuestos PF al sidebar.
Se ejecuta desde _push_impuestos_pf.bat
"""
import sys, re

app_path = r"C:\Users\irvin_x1nk6\Desktop\app.py"

with open(app_path, encoding="utf-8") as f:
    src = f.read()

# Si ya está, no hacer nada
if "13_Impuestos_PF" in src:
    print("OK — Impuestos PF ya está en app.py")
    sys.exit(0)

# Buscar la última entrada de la sección SAT/Contabilidad (antes del cierre ])
# Inserta después de la última línea con st.Page dentro del último grupo
# Buscamos la línea con "Buzón SAT" o la última st.Page antes del cierre del dict
INSERTAR = '            st.Page("pages/13_Impuestos_PF.py",               title="Impuestos PF",                icon="📊"),\n'

# Intentar insertar después de la línea de Buzón SAT
if "Buzon_SAT" in src or "Buzón SAT" in src:
    # Buscar la línea con Buzon_SAT
    lines = src.splitlines(keepends=True)
    new_lines = []
    inserted = False
    for line in lines:
        new_lines.append(line)
        if not inserted and ("Buzon_SAT" in line or "16_Buzon_SAT" in line):
            new_lines.append(INSERTAR)
            inserted = True
    if inserted:
        with open(app_path, "w", encoding="utf-8") as f:
            f.writelines(new_lines)
        print(f"OK — Impuestos PF agregado después de Buzón SAT en {app_path}")
        sys.exit(0)

# Fallback: insertar antes del cierre del último grupo (antes de ],)
lines = src.splitlines(keepends=True)
new_lines = []
inserted = False
for i, line in enumerate(lines):
    # Insertar antes de la última "],\n" o "],\n    }" del dict de navegación
    if not inserted and re.match(r'\s+\],\s*$', line) and i > len(lines) - 15:
        new_lines.append(INSERTAR)
        inserted = True
    new_lines.append(line)

if inserted:
    with open(app_path, "w", encoding="utf-8") as f:
        f.writelines(new_lines)
    print(f"OK — Impuestos PF agregado (fallback) en {app_path}")
    sys.exit(0)

print("ERROR — No se pudo encontrar dónde insertar en app.py")
sys.exit(1)
