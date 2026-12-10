"""
_push_debug.py — Ejecuta git push y guarda el resultado en _push_result.txt
"""
import subprocess, sys, os

REPO = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
LOG  = os.path.join(REPO, "_push_result.txt")

def run(cmd):
    r = subprocess.run(
        cmd, cwd=REPO,
        capture_output=True, text=True, timeout=60,
        env={**os.environ, "GIT_TERMINAL_PROMPT": "0"}
    )
    return r.stdout.strip() + "\n" + r.stderr.strip()

lines = []

# 1. Configurar remote
lines.append("=== remote set ===")
lines.append(run(["git", "remote", "remove", "origin"]))
lines.append(run(["git", "remote", "add", "origin",
                   "https://github.com/kirvytuby-sudo/AUXILIAR-registros.git"]))

# 2. Ver credential helper configurado
lines.append("\n=== credential.helper ===")
lines.append(run(["git", "config", "--global", "credential.helper"]))

# 3. Intentar push (sin prompt interactivo — fallará rápido si no hay credenciales)
lines.append("\n=== git push ===")
try:
    lines.append(run(["git", "push", "-u", "origin", "main"]))
except subprocess.TimeoutExpired:
    lines.append("TIMEOUT — el push tardó más de 60s")
except Exception as e:
    lines.append(f"ERROR: {e}")

output = "\n".join(lines)
with open(LOG, "w", encoding="utf-8") as f:
    f.write(output)

print(output)
