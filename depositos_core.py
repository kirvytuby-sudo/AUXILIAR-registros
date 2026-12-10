"""
depositos_core.py — Clasificación de depósitos bancarios COMPARTIDA (app web y de escritorio).

Un solo lugar para las reglas. Además de las reglas incluidas, puedes agregar las tuyas SIN tocar código
en el archivo `reglas_depositos.json` (junto a este archivo). Ejemplo:

{
  "reglas": [
    {"banco": "BANORTE", "contiene": ["NUEVO CLIENTE SA"], "destino": "EFECTIVALE"},
    {"banco": "BBVA",    "contiene": ["PAGO PROVEEDOR"],   "excluye": ["DEVOLUCION"], "destino": "TPV BBVA"}
  ],
  "ignorar": [
    {"banco": "BANORTE", "contiene": ["TRASPASO ENTRE CUENTAS"]}
  ]
}

Destinos válidos: AMERICAN EXPRESS, EFECTIVALE, EDENRED, EFECTIVO, TPV BANORTE, SHELL FLEET, TPV BBVA, INBURSA, PLUXEE.
Las reglas del usuario se evalúan ANTES que las incluidas; "ignorar" deja el depósito sin clasificar.
"""
import json
import os
import re

# col semántica -> texto de REFERENCIA/CONCEPTO
DESTINO_REF = {
    12: "AMERICAN EXPRESS", 13: "EFECTIVALE",  14: "EDENRED",
    15: "EFECTIVO",         16: "TPV BANORTE", 17: "SHELL FLEET",
    18: "TPV BBVA",         19: "INBURSA",     20: "PLUXEE",
}
_DESTINO_A_COL = {v: k for k, v in DESTINO_REF.items()}
_DESTINO_A_COL.update({"AMEX": 12, "TICKET": 14, "CAJA": 15, "BANORTE": 16, "SHELL": 17, "BBVA": 18})

RUTA_REGLAS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reglas_depositos.json")
_cache = {"mtime": None, "data": {"reglas": [], "ignorar": []}}


def cargar_reglas():
    """Lee reglas_depositos.json (se recarga solo si el archivo cambió). Nunca lanza error."""
    try:
        mt = os.path.getmtime(RUTA_REGLAS)
    except OSError:
        return {"reglas": [], "ignorar": []}
    if _cache["mtime"] != mt:
        try:
            with open(RUTA_REGLAS, encoding="utf-8") as f:
                d = json.load(f)
            _cache["data"] = {"reglas": list(d.get("reglas", [])), "ignorar": list(d.get("ignorar", []))}
        except Exception:
            _cache["data"] = {"reglas": [], "ignorar": []}
        _cache["mtime"] = mt
    return _cache["data"]


def _coincide(regla, banco, d):
    b = str(regla.get("banco", "")).upper()
    if b and b != banco.upper():
        return False
    cont = [str(x).upper() for x in regla.get("contiene", []) if str(x).strip()]
    if not cont or not all(c in d for c in cont):
        return False
    return not any(str(x).upper() in d for x in regla.get("excluye", []) if str(x).strip())


def regla_usuario(banco, desc):
    """Devuelve ('IGNORAR', None), ('DESTINO', col_semantica) o None si ninguna regla aplica."""
    d = str(desc or "").upper()
    r = cargar_reglas()
    for x in r["ignorar"]:
        if _coincide(x, banco, d):
            return ("IGNORAR", None)
    for x in r["reglas"]:
        if _coincide(x, banco, d):
            col = _DESTINO_A_COL.get(str(x.get("destino", "")).strip().upper())
            if col:
                return ("DESTINO", col)
    return None


def destino_ref(col):
    return DESTINO_REF.get(col, "")


# ─── Clasificación de depósitos ───────────────────────────────────────────────
def _hora_citi(desc: str) -> int:
    """Extrae la hora del SPEI de CITI para distinguir AMEX vs Shell."""
    m = re.search(r"HR LIQ:\s*(\d{2}):", desc)
    return int(m.group(1)) if m else 0


def clasificar_bbva(desc: str, monto: float):
    """
    BBVA:
      CUENTAS PROPIAS                     → None  (transferencias entre cuentas propias)
      *AMEX* en cualquier parte           → col 12 (AMEX transit)
      VENTAS PUNTOS TDC / VENTAS CREDITO
        / TERMINALES PV / TDC INTER       → col 18 (Dep. Tránsito Tarjetas Bancomer)
      DEPOSITO EN EFECTIVO                → col 15 (Caja 101-01-0001)
      GAS/SERV RIO DE LA PLATA            → col 16 (Dep. Tránsito T BANORTE)
      Cualquier otra descripción (TPV)    → col 18 (Dep. Tránsito Tarjetas Bancomer)
    """
    d = desc.upper()
    # Transferencias entre cuentas propias → no se registran en póliza
    if "CUENTAS PROPIAS" in d:
        return None
    # "AMEX" sola coincide con "BANAMEX": excluirlo
    if "AMERICAN EXPRESS" in d or ("AMEX" in d and "BANAMEX" not in d):
        return 12
    if ("VENTAS PUNTOS TDC" in d or "VENTAS CREDITO" in d
            or "TERMINALES PUNTO DE VENTA" in d
            or "VENTAS TDC INTER" in d or "TDC INTER" in d):
        return 18
    if "DEPOSITO EN EFECTIVO" in d or "DEP.EFECTIVO" in d or "DEP EN EFECTIVO" in d:
        return 15
    # GAS/SERV RIO DE LA PLATA <terminal>C/D → tránsito Banorte (106-01-0001-0011)
    if "RIO DE LA PLATA" in d:
        return 16
    # Todo depósito BBVA que no sea AMEX ni Efectivo va a TPV BBVA (106-01-0001-0013)
    return 18


def clasificar_inbursa(desc: str, monto: float):
    """INBURSA: solo 'INBURED' → INBURSA transit (col 19). Resto → None."""
    d = desc.upper()
    if "INBURED" in d:
        return 19
    return None


def clasificar_banorte(desc: str, monto: float):
    """
    BANORTE: busca la palabra clave en la descripción y devuelve la columna
    de abono. Devuelve None si no hay coincidencia (no se registra).
    """
    d = desc.upper()

    # Devoluciones SPEI → nunca son un depósito real
    if "DEV.SPEI" in d or "DEVOLUCION SPEI" in d or d.startswith("DEV."):
        return None

    # Cheques → no clasificar
    if "DEP. CH." in d or "CHEQUE SBC" in d:
        return None

    # Compensación desfase → ignorar
    if "COMPENSACION DESFASE" in d:
        return None

    # FELUSA SPEI (transferencia interna desde cualquier banco) → no clasificar
    if "SPEI RECIBIDO" in d and "SERVICIOS FELUSA" in d:
        return None

    # SHELL FLEET / SMARTBT (excluye BNET genérico que no es Shell)
    if "SHELL" in d or "SMARTBT" in d:
        return 17

    # AMERICAN EXPRESS / CITI MEXICO
    if "AMERICAN EXPRESS" in d or "BCO:0124" in d or "CITI MEXICO" in d:
        m = re.search(r"HR LIQ:\s*(\d{2}):", desc)
        hora = int(m.group(1)) if m else 0
        return 17 if hora >= 12 else 12

    # PLUXEE / PLUXE — paga vía Santander BCO:0014, debe detectarse ANTES
    if "PLUXEE" in d or "PLUXE" in d:
        return 20

    # EFECTIVALE / SANTANDER
    if "EFECTIVALE" in d or "EFE8908015L3" in d or "BCO:0014" in d or (
            "SANTANDER" in d and "SPEI RECIBIDO" in d):
        return 13

    # EDENRED / HSBC
    if "EDENRED" in d or "HSBCPGMD" in d or "BCO:0021" in d:
        return 14

    # Efectivo en caja  (incluyendo "MEXICO" como descripción corta de depósito en efectivo)
    if "DEP.EFECTIVO" in d or "DEPOSITO EN EFECTIVO" in d or d.strip() == "MEXICO":
        return 15

    # INBURSA via SPEI (BCO:0036 = código Inbursa en SPEI) → tránsito Inbursa
    if "BCO:0036" in d or ("INBURSA" in d and "SPEI RECIBIDO" in d):
        return 19

    # Traspasos entre cuentas propias → no se registran
    if "TRASPASO" in d and ("CUENTA" in d or "TERCEROS" in d):
        return None

    # Descripción corta "BANORTE" → tránsito TPV Banorte
    if d.strip() in ("BANORTE",):
        return 16

    # GASnGO → tránsito GASnGO-BANORTE (match exacto del nombre de empresa)
    if "GASNGO" in d or "GASN GO" in d:
        return 16

    # ICIGAS
    if "ICIGAS" in d:
        return 17

    # SERV / GAS <NOMBRE> <DÍGITOS>[C/D]  — terminal C/D opcional (ej: "SERV MENA 08766730")
    if "07277262C" in d or "07277262D" in d or (
            ("SERV" in d or d.startswith("GAS ")) and re.search(r'\d{6,}[CD]?', d)):
        if "AMERICAN" in d: return 12
        if "EFECTIVALE" in d: return 13
        if "EDENRED" in d or "TICKET" in d: return 14
        if "SHELL" in d or "SMARTBT" in d: return 17
        if "INBURSA" in d: return 19
        return 16

    return None





def _con_reglas(banco, fn):
    def _f(desc, monto):
        u = regla_usuario(banco, desc)
        if u:
            return None if u[0] == "IGNORAR" else u[1]
        return fn(desc, monto)
    _f.__name__ = fn.__name__
    return _f


CLASIFICADORES = {
    "BBVA":    _con_reglas("BBVA", clasificar_bbva),
    "BANORTE": _con_reglas("BANORTE", clasificar_banorte),
    "INBURSA": _con_reglas("INBURSA", clasificar_inbursa),
}


def alertas(ok, sin_clasificar):
    """Revisión previa a descargar. Devuelve lista de (nivel, texto); nivel: 'error' | 'warning' | 'info'."""
    out = []
    tot_ok = sum(r["monto"] for r in ok)
    tot_nc = sum(r["monto"] for r in sin_clasificar)
    if sin_clasificar:
        pct = tot_nc / (tot_ok + tot_nc) * 100 if (tot_ok + tot_nc) else 0
        nivel = "warning" if pct < 10 else "error"
        out.append((nivel, f"{len(sin_clasificar)} depósitos sin clasificar por ${tot_nc:,.2f} ({pct:.1f}% del total) "
                           f"no irán en la póliza. Agrega una regla en reglas_depositos.json si deben incluirse."))
    vistos, dup = {}, 0
    for r in ok:
        k = (getattr(r["fecha"], "date", lambda: r["fecha"])(), round(r["monto"], 2), str(r["desc"])[:60])
        vistos[k] = vistos.get(k, 0) + 1
    dup = sum(v - 1 for v in vistos.values() if v > 1)
    if dup:
        out.append(("warning", f"{dup} posibles duplicados (misma fecha, importe y descripción). Revisa antes de contabilizar."))
    peq = [r for r in ok if r["monto"] < 1]
    if peq:
        out.append(("info", f"{len(peq)} depósitos menores a $1.00 (centavos de prueba o compensaciones)."))
    grandes = [r for r in ok if r["monto"] >= 1_000_000]
    if grandes:
        out.append(("info", f"{len(grandes)} depósitos de $1,000,000 o más (importes que el SAT revisa); confirma su origen."))
    if not out:
        out.append(("info", "Sin alertas: todos los depósitos se clasificaron y no hay duplicados."))
    return out


DESTINOS = list(DESTINO_REF.values())
BANCOS = ["BANORTE", "BBVA", "INBURSA"]


def guardar_reglas(reglas, ignorar):
    """Valida y guarda reglas_depositos.json. Devuelve la lista de problemas (vacía si todo bien)."""
    problemas = []
    for i, r in enumerate(reglas, 1):
        if not r.get("contiene"):
            problemas.append(f"Regla {i}: falta el texto que debe contener.")
        if str(r.get("destino", "")).upper() not in _DESTINO_A_COL:
            problemas.append(f"Regla {i}: destino no válido ({r.get('destino')}).")
        if r.get("banco") and str(r["banco"]).upper() not in BANCOS:
            problemas.append(f"Regla {i}: banco no válido ({r.get('banco')}).")
    for i, r in enumerate(ignorar, 1):
        if not r.get("contiene"):
            problemas.append(f"Ignorar {i}: falta el texto que debe contener.")
    if problemas:
        return problemas
    with open(RUTA_REGLAS, "w", encoding="utf-8") as f:
        json.dump({"reglas": reglas, "ignorar": ignorar}, f, ensure_ascii=False, indent=2)
    _cache["mtime"] = None
    return []


def probar(banco, desc):
    """Devuelve (origen, destino_texto) para mostrar cómo se clasificaría un depósito."""
    u = regla_usuario(banco, desc)
    if u:
        return ("regla tuya", "IGNORADO (no va en la póliza)" if u[0] == "IGNORAR" else DESTINO_REF.get(u[1], ""))
    col = {"BBVA": clasificar_bbva, "BANORTE": clasificar_banorte, "INBURSA": clasificar_inbursa}[banco](desc, 0)
    return ("reglas del programa", DESTINO_REF.get(col, "SIN CLASIFICAR") if col else "SIN CLASIFICAR")
