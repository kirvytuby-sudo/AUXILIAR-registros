"""
PASAR_A_BOVEDA.py — Pasa las e.firmas guardadas en la app de escritorio (_app/sat_efirmas.json,
cifradas con Windows DPAPI) a UN archivo MIS_EFIRMAS.efirmas protegido con una clave maestra.
Ejecútalo en TU computadora con Windows (con la misma sesión de usuario con la que se guardaron).
No modifica ni borra nada: solo lee sat_efirmas.json y crea el archivo .efirmas en Descargas.
"""
import base64
import getpass
import json
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
import efirma_boveda as bov


def _desproteger(texto: str) -> bytes:
    if texto.startswith("b64:"):
        return base64.b64decode(texto[4:])
    if texto.startswith("dpapi:"):
        import ctypes
        import ctypes.wintypes as wt

        class BLOB(ctypes.Structure):
            _fields_ = [("cbData", wt.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

        raw = base64.b64decode(texto[6:])
        entrada = BLOB(len(raw), ctypes.cast(ctypes.create_string_buffer(raw, len(raw)),
                                             ctypes.POINTER(ctypes.c_char)))
        salida = BLOB()
        if not ctypes.windll.crypt32.CryptUnprotectData(
                ctypes.byref(entrada), None, None, None, None, 0, ctypes.byref(salida)):
            raise OSError("No se pudo descifrar (¿otro usuario de Windows?)")
        try:
            return ctypes.string_at(salida.pbData, salida.cbData)
        finally:
            ctypes.windll.kernel32.LocalFree(salida.pbData)
    return base64.b64decode(texto)


def main():
    ruta = os.path.join(AQUI, "_app", "sat_efirmas.json")
    if not os.path.exists(ruta):
        ruta = os.path.join(AQUI, "sat_efirmas.json")
    if not os.path.exists(ruta):
        print("No encontré sat_efirmas.json (no hay e.firmas guardadas en la app de escritorio).")
        return 1
    with open(ruta, "r", encoding="utf-8") as f:
        empresas = json.load(f).get("empresas", [])
    paquete = {}
    for e in empresas:
        try:
            paquete[e["rfc"]] = {
                "nombre": e.get("nombre", e["rfc"]),
                "cer_b64": base64.b64encode(_desproteger(e["cer"])).decode(),
                "key_b64": base64.b64encode(_desproteger(e["key"])).decode(),
                "password": _desproteger(e["pwd"]).decode("utf-8") if e.get("pwd") else "",
            }
            print(f"  OK  {e['rfc']}  {e.get('nombre', '')}")
        except Exception as ex:
            print(f"  ERROR  {e.get('rfc', '?')}: {ex}")
    if not paquete:
        print("No se pudo leer ninguna empresa.")
        return 1
    print(f"\n{len(paquete)} empresa(s) listas. Elige tu CLAVE MAESTRA (mínimo 6 caracteres).")
    while True:
        k1 = getpass.getpass("Clave maestra: ")
        k2 = getpass.getpass("Repite la clave: ")
        if k1 == k2 and len(k1) >= 6:
            break
        print("Las claves no coinciden o son muy cortas. Intenta de nuevo.\n")
    destino = os.path.join(os.path.expanduser("~"), "Downloads", "MIS_EFIRMAS.efirmas")
    with open(destino, "wb") as f:
        f.write(bov.empaquetar(paquete, k1))
    print(f"\nListo. Archivo creado: {destino}")
    print("Súbelo en la página 'Constancia y Opinión SAT' → 'Abrir mi bóveda' y escribe tu clave.")
    return 0


if __name__ == "__main__":
    code = main()
    input("\nPresiona Enter para cerrar...")
    sys.exit(code)
