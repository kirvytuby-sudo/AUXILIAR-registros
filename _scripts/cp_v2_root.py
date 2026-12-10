"""
Copia page8_v2.py al pages/ de la RAIZ del repo (Desktop) y hace git push.
La raiz del repo es Desktop (../../ desde NOMINA LA SANITARIA).
"""
import os
import shutil
import subprocess

# Rutas
SCRIPT_DIR = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\_scripts"
SRC  = os.path.join(SCRIPT_DIR, "page8_v2.py")
LOG  = os.path.join(SCRIPT_DIR, "cp_v2_root_result.txt")

# Candidatos de repo root (de más probable a menos)
CANDIDATES = [
    r"C:\Users\irvin_x1nk6\Desktop",          # ../../ desde NOMINA LA SANITARIA
    r"C:\Users\irvin_x1nk6\Desktop\CLAUDE",   # ../ desde NOMINA LA SANITARIA
]

lines = []

def run(cmd, cwd):
    r = subprocess.run(cmd, capture_output=True, text=True, cwd=cwd)
    return r.stdout.strip() + ("\n" + r.stderr.strip() if r.stderr.strip() else "")

try:
    # Detectar repo root buscando .git
    repo_root = None
    for c in CANDIDATES:
        git_dir = os.path.join(c, ".git")
        if os.path.exists(git_dir):
            repo_root = c
            lines.append(f"REPO ROOT: {repo_root}")
            break

    if repo_root is None:
        # Fallback: usar git rev-parse
        r = subprocess.run(
            ["git", "rev-parse", "--show-toplevel"],
            capture_output=True, text=True,
            cwd=r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
        )
        repo_root = r.stdout.strip()
        lines.append(f"REPO ROOT (git): {repo_root}")

    # Destino
    DST_DIR = os.path.join(repo_root, "pages")
    DST     = os.path.join(DST_DIR, "8_Conciliacion_Banco_Auxiliar.py")
    lines.append(f"DST: {DST}")
    lines.append(f"DST existe: {os.path.exists(DST)}")

    # Copiar
    os.makedirs(DST_DIR, exist_ok=True)
    shutil.copy(SRC, DST)
    lines.append("COPY OK")

    # Verificar
    with open(DST, encoding="utf-8") as f:
        content = f.read()
    has_v2 = "def conciliar" in content
    lines.append(f"def conciliar: {has_v2}  |  lineas: {content.count(chr(10))}")

    # Git
    lines.append(run(["git", "add", "pages/8_Conciliacion_Banco_Auxiliar.py"], repo_root))
    lines.append(run(["git", "status", "--short", "pages/8_Conciliacion_Banco_Auxiliar.py"], repo_root))
    lines.append(run(["git", "commit", "-m",
        "ui: ocultar texto algoritmo en cabecera"], repo_root))
    lines.append(run(["git", "push"], repo_root))
    lines.append("LISTO")

except Exception as e:
    import traceback
    lines.append(f"ERROR: {e}")
    lines.append(traceback.format_exc())

with open(LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
