"""Script de deploy: copia page8_v2.py -> pages/ y hace git push."""
import os
import shutil
import subprocess

BASE = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
os.chdir(BASE)

LOG = os.path.join(BASE, "_scripts", "cp_v2_result.txt")

def run(cmd):
    r = subprocess.run(cmd, capture_output=True, text=True, cwd=BASE)
    return r.stdout + r.stderr

lines = []
try:
    shutil.copy(
        os.path.join(BASE, "_scripts", "page8_v2.py"),
        os.path.join(BASE, "pages", "8_Conciliacion_Banco_Auxiliar.py")
    )
    lines.append("COPY OK")

    # Verificar
    with open(os.path.join(BASE, "pages", "8_Conciliacion_Banco_Auxiliar.py"), encoding="utf-8") as f:
        content = f.read()
    has_v2 = "def conciliar" in content
    lines.append(f"def conciliar: {has_v2}  |  lineas: {content.count(chr(10))}")

    lines.append(run(["git", "add", "pages/8_Conciliacion_Banco_Auxiliar.py"]))
    lines.append(run(["git", "status", "--short"]))
    lines.append(run(["git", "commit", "-m", "feat: conciliacion banco-aux v2 - exacto+combo, mismo mes, 3 hojas"]))
    lines.append(run(["git", "push"]))
    lines.append("LISTO")
except Exception as e:
    lines.append(f"ERROR: {e}")

with open(LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
