import subprocess, os
BASE = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
LOG  = os.path.join(BASE, "_scripts", "push_gui_v23_result.txt")
def run(cmd):
    r = subprocess.run(cmd, capture_output=True, text=True, cwd=BASE)
    return r.stdout.strip() + ("\n" + r.stderr.strip() if r.stderr.strip() else "")
lines = []
try:
    lines.append(run(["git", "add", "_app/gui_conciliacion.py"]))
    lines.append(run(["git", "status", "--short", "_app/gui_conciliacion.py"]))
    lines.append(run(["git", "commit", "-m",
        "fix: gui cba_hilo v2.3 - fecha +-3d, combo min1pct+sim10pct, paso3 texto"]))
    lines.append(run(["git", "push"]))
    lines.append("LISTO")
except Exception as e:
    lines.append(f"ERROR: {e}")
with open(LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
