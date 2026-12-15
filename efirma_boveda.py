"""
efirma_boveda.py — Bóveda cifrada de e.firmas: UN archivo (.efirmas) + UNA clave maestra.

Guarda varias empresas (.cer + .key + contraseña de la e.firma) en un solo archivo cifrado
(AES vía Fernet, llave derivada de la clave maestra con PBKDF2-SHA256, 600,000 iteraciones).
El archivo es inútil sin la clave maestra; se puede guardar en la PC, USB o correo propio.
Compartido por la app web (pages/12_Constancia_y_Opinion_SAT.py) y la de escritorio.

Formato de empresas: {rfc: {"nombre": str, "cer_b64": str, "key_b64": str, "password": str}}
(el mismo que usa la página al leer Secrets/Supabase).
"""
import base64
import json
import os

MAGIC = b"EFB1"
ITER = 600_000


def _fernet(clave: str, salt: bytes):
    from cryptography.fernet import Fernet
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER)
    return Fernet(base64.urlsafe_b64encode(kdf.derive(clave.encode("utf-8"))))


def empaquetar(empresas: dict, clave: str) -> bytes:
    """Cifra el dict de empresas con la clave maestra y devuelve los bytes del archivo .efirmas."""
    if not clave or len(clave) < 6:
        raise ValueError("La clave maestra debe tener al menos 6 caracteres.")
    salt = os.urandom(16)
    datos = json.dumps(empresas, ensure_ascii=False).encode("utf-8")
    return MAGIC + salt + _fernet(clave, salt).encrypt(datos)


def abrir(contenido: bytes, clave: str) -> dict:
    """Descifra un archivo .efirmas. Lanza ValueError si el archivo es inválido o la clave es incorrecta."""
    if not contenido or contenido[:4] != MAGIC or len(contenido) < 40:
        raise ValueError("Este archivo no es una bóveda de e.firmas válida (.efirmas).")
    salt, token = contenido[4:20], contenido[20:]
    try:
        datos = _fernet(clave, salt).decrypt(token)
    except Exception:
        raise ValueError("Clave maestra incorrecta (o el archivo está dañado).")
    return json.loads(datos.decode("utf-8"))
