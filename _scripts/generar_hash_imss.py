"""
Genera el hash de contraseña para el módulo Opinion IMSS.
Uso: python generar_hash_imss.py

Copia el resultado en Streamlit Cloud → Settings → Secrets:

[imss_users.kirvy]
hash = "<lo que salga aquí>"
"""
import hashlib, secrets

def _pw_hash(password: str, salt: str) -> str:
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"),
                              salt.encode("utf-8"), 260_000)
    return dk.hex()

pwd = input("Escribe tu contraseña para el módulo IMSS: ")
salt = secrets.token_hex(16)
resultado = f"{salt}:{_pw_hash(pwd, salt)}"
print("\n=== Copia esto en Streamlit Secrets ===")
print(f'[imss_users.kirvy]')
print(f'hash = "{resultado}"')
print("=======================================")
