"""
generar_hash_sat.py
───────────────────
Genera el password_hash para agregar usuarios al módulo SAT de la app en línea.

Uso:
    python generar_hash_sat.py

Luego copia el bloque generado a .streamlit/secrets.toml
o directamente en los Secrets de Streamlit Cloud.
"""
import hashlib
import secrets


def generar_hash(password: str) -> str:
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"),
                              salt.encode("utf-8"), 260_000)
    return f"{salt}:{dk.hex()}"


def main():
    print("=" * 52)
    print("  Generador de usuarios — Módulo SAT")
    print("=" * 52)
    print()

    usuarios = []
    while True:
        usuario = input("Usuario (Enter para terminar): ").strip().lower()
        if not usuario:
            break
        nombre = input(f"  Nombre a mostrar para '{usuario}': ").strip()
        pwd = input(f"  Contraseña para '{usuario}': ").strip()
        if not pwd:
            print("  ⚠  Contraseña vacía — omitiendo este usuario.\n")
            continue
        h = generar_hash(pwd)
        usuarios.append((usuario, nombre or usuario.upper(), h))
        print(f"  ✓ Hash generado para '{usuario}'\n")

    if not usuarios:
        print("Sin usuarios generados. Saliendo.")
        return

    print()
    print("=" * 52)
    print("  Copia esto en tus Secrets de Streamlit Cloud")
    print("  (Settings → Secrets)")
    print("=" * 52)
    print()
    for usuario, nombre, h in usuarios:
        print(f"[sat_users.{usuario}]")
        print(f'name = "{nombre}"')
        print(f'password_hash = "{h}"')
        print()

    print("=" * 52)
    print("IMPORTANTE:")
    print("• Nunca compartas ni guardes contraseñas en texto plano.")
    print("• El hash NO puede revertirse a la contraseña original.")
    print("• Si un usuario olvida su contraseña, genera un hash nuevo.")
    print("=" * 52)


if __name__ == "__main__":
    main()
