import os, subprocess

# Search for 12_Constancia_y_Opinion_SAT.py
print("=== Buscando 12_Constancia_y_Opinion_SAT.py ===")
for root, dirs, files in os.walk(r"C:\Users\irvin_x1nk6"):
    # Skip hidden dirs and common noise
    dirs[:] = [d for d in dirs if not d.startswith('.') and d not in ['AppData', '__pycache__']]
    for f in files:
        if '12_Constancia' in f:
            print(os.path.join(root, f))

print()
print("=== Git root desde NOMINA LA SANITARIA ===")
try:
    r = subprocess.run(
        ['git', 'rev-parse', '--show-toplevel'],
        capture_output=True, text=True,
        cwd=r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
    )
    print("stdout:", r.stdout.strip())
    print("stderr:", r.stderr.strip())
except Exception as e:
    print("Error:", e)
