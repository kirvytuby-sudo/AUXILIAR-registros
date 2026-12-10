import os, subprocess

OUT = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA\_search_result.txt"

lines = []
lines.append("=== Buscando 12_Constancia_y_Opinion_SAT.py ===")
for root, dirs, files in os.walk(r"C:\Users\irvin_x1nk6"):
    dirs[:] = [d for d in dirs if d not in ['AppData','__pycache__','.git']]
    for f in files:
        if '12_Constancia' in f:
            lines.append(os.path.join(root, f))

lines.append("")
lines.append("=== Git root desde NOMINA LA SANITARIA ===")
try:
    r = subprocess.run(
        ['git', 'rev-parse', '--show-toplevel'],
        capture_output=True, text=True,
        cwd=r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
    )
    lines.append("stdout: " + r.stdout.strip())
    lines.append("stderr: " + r.stderr.strip())
except Exception as e:
    lines.append("Error: " + str(e))

lines.append("")
lines.append("=== Contenido de C:\\Users\\irvin_x1nk6\\Desktop ===")
try:
    for item in os.listdir(r"C:\Users\irvin_x1nk6\Desktop"):
        lines.append("  " + item)
except Exception as e:
    lines.append("Error: " + str(e))

with open(OUT, 'w', encoding='utf-8') as f:
    f.write('\n'.join(lines))

print("Listo! Output en:", OUT)
