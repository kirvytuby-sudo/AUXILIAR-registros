"""
crear_secrets_local.py
Crea el archivo .streamlit/secrets.toml leyendo tus e.firmas locales.
Ejecútalo UNA SOLA VEZ, luego el sat_auto.py usará ese archivo diariamente.

Uso:
    python crear_secrets_local.py
"""

import base64
import getpass
import json
import sys
from pathlib import Path

SECRETS_DIR  = Path(__file__).parent / ".streamlit"
SECRETS_FILE = SECRETS_DIR / "secrets.toml"

# sat_users ya conocidos (kirvy)
SAT_USERS_BLOCK = """
[sat_users.kirvy]
name = "KIRVY"
password_hash = "0c91096a106d82b000389c8beae7d87f:26f370fe2a1fab624d6703ee5ccbee482d4729765305542f64cf24773cba0543"
"""

print("=" * 60)
print("  Configuración de e.firmas para sat_auto.py")
print("=" * 60)
print()

# ── Leer empresas existentes si ya hay secrets.toml ──────────────────────────
empresas_existentes = {}
if SECRETS_FILE.exists():
    try:
        try:
            import tomllib
            with open(SECRETS_FILE, "rb") as f:
                datos = tomllib.load(f)
        except ImportError:
            try:
                import tomli
                with open(SECRETS_FILE, "rb") as f:
                    datos = tomli.load(f)
            except ImportError:
                import toml
                datos = toml.load(str(SECRETS_FILE))
        empresas_existentes = datos.get("empresas", {})
        print(f"Ya tienes {len(empresas_existentes)} empresa(s) configurada(s):")
        for rfc in empresas_existentes:
            print(f"  • {empresas_existentes[rfc].get('nombre', rfc)}")
        print()
    except Exception as e:
        print(f"No se pudo leer el archivo existente: {e}")
        print()

# ── Capturar nuevas empresas ──────────────────────────────────────────────────
nuevas = {}
while True:
    print("-" * 40)
    agregar = input("¿Agregar una empresa? (s/n): ").strip().lower()
    if agregar not in ("s", "si", "sí", "y", "yes"):
        break

    print()
    nombre = input("Nombre de la empresa: ").strip()
    if not nombre:
        print("Nombre requerido.")
        continue

    cer_path = input("Ruta del archivo .cer (ej: C:/SAT/mena.cer): ").strip().strip('"')
    key_path = input("Ruta del archivo .key (ej: C:/SAT/mena.key): ").strip().strip('"')

    if not Path(cer_path).exists():
        print(f"  ❌ No se encontró: {cer_path}")
        continue
    if not Path(key_path).exists():
        print(f"  ❌ No se encontró: {key_path}")
        continue

    password = getpass.getpass("Contraseña de la e.firma (no se muestra): ")

    # Leer e.firma
    try:
        cer_b64 = base64.b64encode(Path(cer_path).read_bytes()).decode()
        key_b64 = base64.b64encode(Path(key_path).read_bytes()).decode()
    except Exception as e:
        print(f"  ❌ Error leyendo archivos: {e}")
        continue

    # Detectar RFC del nombre del cer
    rfc = Path(cer_path).stem.upper().replace(" ", "_")
    rfc_input = input(f"RFC de la empresa [{rfc}]: ").strip().upper()
    if rfc_input:
        rfc = rfc_input

    nuevas[rfc] = {
        "nombre": nombre,
        "cer_b64": cer_b64,
        "key_b64": key_b64,
        "password": password,
    }
    print(f"  ✅ {nombre} agregada.")

# ── Unir existentes + nuevas ──────────────────────────────────────────────────
todas = {**empresas_existentes, **nuevas}

if not todas:
    print("\nNo hay empresas que guardar. Saliendo.")
    sys.exit(0)

# ── Generar secrets.toml ──────────────────────────────────────────────────────
SECRETS_DIR.mkdir(exist_ok=True)

lineas = []
for rfc, d in todas.items():
    lineas.append(f"[empresas.{rfc}]")
    lineas.append(f'nombre   = "{d.get("nombre", rfc)}"')
    lineas.append(f'cer_b64  = "{d["cer_b64"]}"')
    lineas.append(f'key_b64  = "{d["key_b64"]}"')
    lineas.append(f'password = "{d.get("password", "")}"')
    lineas.append("")

lineas.append(SAT_USERS_BLOCK.strip())
lineas.append("")

contenido = "\n".join(lineas)
SECRETS_FILE.write_text(contenido, encoding="utf-8")

print()
print("=" * 60)
print(f"✅ Archivo creado: {SECRETS_FILE}")
print(f"   Empresas guardadas: {len(todas)}")
print()
print("⚠️  IMPORTANTE:")
print("   • Este archivo contiene tus claves privadas.")
print("   • Está en .gitignore — NUNCA se subirá a GitHub.")
print("   • sat_auto.py lo usará automáticamente cada día.")
print("=" * 60)
