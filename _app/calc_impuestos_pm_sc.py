"""
_app/calc_impuestos_pm_sc.py — Motor de Impuestos Persona Moral · Sociedad Civil (v1, 2026-11-25)

Pagos provisionales mensuales de una S.C. (Título II LISR, ingresos efectivamente cobrados):
  · ISR PM (art. 14 LISR): facturado → ajuste por cobranza → cobrado, coeficiente de utilidad,
    PTU, anticipos de remanente distribuible a socios (art. 14 fr. II), pérdidas, pagos anteriores.
  · IVA (arts. 1, 1-A, 5 y 5-D LIVA): trasladado cobrado, acreditable (DIOT) y saldo a favor.
  · Retenciones de ISR por servicios profesionales (abono de la cuenta 216-04, cuando aparece en la balanza).
  · ISR retenido por sueldos y por remanente distribuible (asimilados).
  · Actualización (art. 17-A CFF) y recargos (art. 21 CFF) por pago extemporáneo.

Cada mes se calcula con los acumulados de los meses ya guardados (enero → diciembre).
Funciones puras: no dependen de Streamlit.
"""
from __future__ import annotations

import datetime as _dt
import io
import json
import math
import re
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
         "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]

HOJA_DATOS = "_datos_modulo"
TASA_IVA = 0.16
TASA_ISR_PM = 0.30

# Conceptos de retención de IVA (art. 1-A LIVA / art. 3 RLIVA)
CONCEPTOS_RET_IVA = [
    {"clave": "honorarios",   "nombre": "Servicios personales independientes", "tasa": 0.16 * 2 / 3, "texto": "2/3 del IVA (10.6667%)"},
    {"clave": "arrendamiento", "nombre": "Arrendamiento a personas físicas",   "tasa": 0.16 * 2 / 3, "texto": "2/3 del IVA (10.6667%)"},
    {"clave": "comisionistas", "nombre": "Comisionistas personas físicas",     "tasa": 0.16 * 2 / 3, "texto": "2/3 del IVA (10.6667%)"},
    {"clave": "fletes",       "nombre": "Autotransporte terrestre de carga",   "tasa": 0.04,         "texto": "4%"},
    {"clave": "personal",     "nombre": "Servicios con personal a disposición", "tasa": 0.06,        "texto": "6%"},
    {"clave": "desperdicios", "nombre": "Desperdicios para uso industrial",    "tasa": 0.16,         "texto": "100% del IVA (16%)"},
    {"clave": "extranjeros",  "nombre": "Residentes en el extranjero sin EP",  "tasa": 0.16,         "texto": "100% del IVA (16%)"},
]
_RET_POR_CLAVE = {c["clave"]: c for c in CONCEPTOS_RET_IVA}

# INPC (base 2Q julio 2018 = 100, INEGI). El usuario agrega meses nuevos en Configuración.
INPC_DEFAULT = {
    "2025-11": 142.645, "2025-12": 143.042,
    "2026-01": 143.588, "2026-02": 144.307, "2026-03": 145.544, "2026-04": 145.831,
    "2026-05": 145.527, "2026-06": 145.131, "2026-07": 145.169, "2026-08": 145.462,
    "2026-09": 146.075, "2026-10": 147.026,
}


def r2(x) -> float:
    """Redondeo a 2 decimales, mitad hacia arriba (como el SAT)."""
    return float(Decimal(str(x or 0)).quantize(Decimal("0.01"), ROUND_HALF_UP))


def config_default(ejercicio: int) -> dict:
    return {
        "ejercicio": ejercicio,
        "coef_1": 0.0,             # coeficiente del ejercicio anterior al anterior (enero hasta mes_cambio-1)
        "coef_2": 0.0,             # coeficiente de la última anual presentada
        "mes_cambio_coef": 1,      # primer mes en que aplica coef_2
        "tasa_recargos": 0.0207,   # mensual por mora (LIF 2026)
        "inpc": dict(INPC_DEFAULT),
    }


def coeficiente_mes(cfg: dict, mes: int) -> float:
    if mes >= int(cfg.get("mes_cambio_coef", 1) or 1):
        return float(cfg.get("coef_2") or 0)
    return float(cfg.get("coef_1") or 0)


# ══════════════════════════════════════════════════════════════════════════════
# LECTURA DE BALANZA Y DIOT
# ══════════════════════════════════════════════════════════════════════════════
def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def leer_balanza(data: bytes) -> dict:
    """
    Lee una balanza de comprobación en Excel.
    Busca la fila de encabezados (Cuenta / Saldo inicial / Cargos / Abonos / Saldo final).
    Retorna {"periodo": int|None, "empresa": str, "rfc": str, "cuentas": {codigo: {...}}}.
    """
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    meta = {"periodo": None, "empresa": "", "rfc": ""}
    hdr_i, cols = None, {}
    for i, r in enumerate(rows):
        if not r:
            continue
        k = _norm(r[0])
        if k.startswith("mes inicial") and len(r) > 1:
            meta["periodo"] = r[1]
        elif k.startswith("empresa") and len(r) > 1:
            meta["empresa"] = str(r[1] or "").strip()
        elif k.startswith("r. f. c") or k.startswith("rfc") or k.startswith("r.f.c"):
            meta["rfc"] = str(r[1] or "").strip()
        names = [_norm(v) for v in r]
        if "cuenta" in names and any("cargo" in n for n in names) and any("abono" in n for n in names):
            hdr_i = i
            for j, n in enumerate(names):
                if n == "cuenta":
                    cols["cuenta"] = j
                elif n.startswith("descrip"):
                    cols["desc"] = j
                elif "saldo inicial" in n:
                    cols["si"] = j
                elif n.startswith("cargo"):
                    cols["cargos"] = j
                elif n.startswith("abono"):
                    cols["abonos"] = j
                elif "saldo final" in n:
                    cols["sf"] = j
            break
    if hdr_i is None:
        raise ValueError("No encontré la fila de encabezados (Cuenta, Cargos, Abonos) en la balanza.")
    cuentas = {}
    for r in rows[hdr_i + 1:]:
        if not r:
            continue
        cod = r[cols["cuenta"]]
        if not cod or not re.match(r"^\d{3}", str(cod).strip()):
            continue
        g = lambda key: float(r[cols[key]] or 0) if key in cols and isinstance(r[cols[key]], (int, float)) else 0.0
        cuentas[str(cod).strip()] = {
            "desc": str(r[cols["desc"]] or "").strip() if "desc" in cols else "",
            "si": g("si"), "cargos": g("cargos"), "abonos": g("abonos"), "sf": g("sf"),
        }
    meta["cuentas"] = cuentas
    return meta


def leer_diot(data: bytes) -> dict:
    """
    Lee el reporte de movimientos para DIOT (Excel).
    Retorna totales y la lista de proveedores con IVA retenido.
    """
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    hdr_i, c = None, {}
    for i, r in enumerate(rows):
        names = [_norm(v) for v in (r or [])]
        if any(n.startswith("rfc prov") for n in names) and any(n == "actos 16%" for n in names):
            hdr_i = i
            for j, n in enumerate(names):
                c.setdefault(n, j)
            break
    if hdr_i is None:
        raise ValueError("No encontré los encabezados de la DIOT (RFC Prov., Actos 16%, IVA retenido…).")

    def col(*nombres):
        for n in nombres:
            if n in c:
                return c[n]
        return None

    j_rfc = col("rfc prov.", "rfc prov")
    j_nom = col("razón social", "razon social")
    j_per = col("mes póliza", "mes poliza")
    j_a16, j_i16 = col("actos 16%"), col("iva acred. 16%")
    j_a8, j_i8 = col("actos 8%"), col("iva acred. 8%")
    j_a0, j_ex = col("actos 0%"), col("actos iva exento")
    j_ret = col("iva retenido")
    j_imp, j_iimp = col("actos 16% importación", "actos 16% importacion"), None

    def num(r, j):
        v = r[j] if j is not None and j < len(r) else 0
        return float(v) if isinstance(v, (int, float)) else 0.0

    tot = {"actos_16": 0.0, "iva_16": 0.0, "actos_8": 0.0, "iva_8": 0.0,
           "actos_0": 0.0, "exentos": 0.0, "iva_retenido": 0.0, "importacion": 0.0}
    proveedores, periodos = [], set()
    for r in rows[hdr_i + 1:]:
        if not r or j_rfc is None or not r[j_rfc]:
            continue
        a16, i16, ret = num(r, j_a16), num(r, j_i16), num(r, j_ret)
        tot["actos_16"] += a16
        tot["iva_16"] += i16
        tot["actos_8"] += num(r, j_a8)
        tot["iva_8"] += num(r, j_i8)
        tot["actos_0"] += num(r, j_a0)
        tot["exentos"] += num(r, j_ex)
        tot["iva_retenido"] += ret
        tot["importacion"] += num(r, j_imp)
        if j_per is not None and r[j_per]:
            periodos.add(r[j_per])
        if ret:
            proveedores.append({"rfc": str(r[j_rfc]).strip(),
                                "nombre": str(r[j_nom] or "").strip() if j_nom is not None else "",
                                "base": a16, "iva": i16, "retenido": ret,
                                "concepto": clasificar_retencion(a16, ret, str(r[j_rfc]))})
    return {"totales": {k: r2(v) for k, v in tot.items()},
            "proveedores": proveedores, "periodos": sorted(periodos)}


def clasificar_retencion(base: float, retenido: float, rfc: str = "") -> str:
    """Clasifica una retención por su tasa efectiva."""
    if not base:
        return "honorarios"
    t = retenido / base
    if abs(t - 0.04) < 0.005:
        return "fletes"
    if abs(t - 0.06) < 0.005:
        return "personal"
    if abs(t - 0.16) < 0.005:
        return "desperdicios"
    return "honorarios"   # 2/3 del IVA (honorarios / arrendamiento / comisionistas)


def _cta(bal: dict, prefijo: str, campo: str) -> float:
    """Valor de la cuenta exacta; si no existe, suma de subcuentas inmediatas que empiezan con el prefijo."""
    cu = bal["cuentas"]
    if prefijo in cu:
        return cu[prefijo][campo]
    return 0.0


def extraer_mes(bal: dict, diot: dict | None) -> tuple[dict, list[str]]:
    """
    Arma los datos de captura del mes a partir de balanza (+ DIOT).
    Códigos agrupadores SAT:
      401 ingresos · 402 devoluciones · 208-01 IVA trasladado cobrado · 601-01 sueldos ·
      216-01 ISR sueldos · 601-32 / 601-31 anticipos a socios · 216-02 / 216-13 ISR remanente ·
      215-01 PTU · 113-08 ISR retenido bancos · 113-01 IVA a favor · 118-01 IVA acreditable.
    Retorna (datos, avisos).
    """
    avisos: list[str] = []
    facturado = _cta(bal, "401", "abonos") - _cta(bal, "401", "cargos")
    devol = _cta(bal, "402", "cargos")
    iva_cobrado = _cta(bal, "208-01", "abonos")
    cobrado = r2(iva_cobrado / TASA_IVA) if iva_cobrado else 0.0

    sueldos = _cta(bal, "601-01", "cargos")
    isr_sueldos = _cta(bal, "216-01", "abonos")
    rem_32 = _cta(bal, "601-32", "cargos")
    rem_31 = _cta(bal, "601-31", "cargos")
    isr_rem = _cta(bal, "216-02", "abonos") + max(_cta(bal, "216-13", "abonos"), 0)
    remanente = rem_32 + rem_31
    if sueldos == 0 and rem_31 > 0:
        avisos.append(
            f"La cuenta 601-01 Sueldos no tiene cargos y la 601-31 Asimilados trae ${rem_31:,.2f}. "
            "Si ahí quedó la nómina, separa sueldos y remanente (y su ISR) en la captura.")

    ptu = _cta(bal, "215-01", "cargos")
    ret_bancos = _cta(bal, "113-08", "cargos") or _cta(bal, "113-08-0001", "cargos")
    saldo_favor_iva = _cta(bal, "113-01", "sf")

    d = {
        "facturado": r2(facturado), "devoluciones": r2(devol), "cobrado": cobrado,
        "iva_trasladado": r2(iva_cobrado),
        "actos_0": 0.0, "actos_exentos": 0.0,
        "gastos_16": 0.0, "iva_acreditable": r2(_cta(bal, "118-01", "cargos")),
        "saldo_favor_aplicado": 0.0,
        "iva_ret_mes_anterior": 0.0,        # se toma del papel de trabajo; captura manual si no hay mes anterior
        "iva_ret_enterado_216_10": r2(_cta(bal, "216-10", "cargos")),
        "iva_ret_ant_auto": True,
        "retenciones": {c["clave"]: 0.0 for c in CONCEPTOS_RET_IVA},
        "iva_retenido_diot": 0.0,
        "sueldos": r2(sueldos), "isr_sueldos": r2(isr_sueldos),
        "remanente": r2(remanente), "isr_remanente": r2(isr_rem),
        "ptu_pagada": r2(ptu), "isr_ret_bancos": r2(ret_bancos),
        "saldo_favor_iva_disponible": r2(saldo_favor_iva),
        "isr_ret_honorarios": r2(_cta(bal, "216-04", "abonos")),
        "iva_ret_216_10": r2(_cta(bal, "216-10", "abonos")),      # IVA retenido a terceros del mes (se suma en el mes y se resta el mes siguiente)   # ISR retenido por servicios profesionales (abono 216-04)
    }
    if diot:
        t = diot["totales"]
        d["gastos_16"] = r2(t["actos_16"] + t["actos_8"])
        d["iva_acreditable"] = r2(t["iva_16"] + t["iva_8"])
        d["iva_retenido_diot"] = r2(t["iva_retenido"])
        for p in diot["proveedores"]:
            d["retenciones"][p["concepto"]] = r2(d["retenciones"][p["concepto"]] + p["base"])
        if abs(d["iva_acreditable"] - _cta(bal, "118-01", "cargos")) > 1 and _cta(bal, "118-01", "cargos"):
            avisos.append(f"IVA acreditable: DIOT ${d['iva_acreditable']:,.2f} vs balanza 118-01 "
                          f"${_cta(bal, '118-01', 'cargos'):,.2f}.")
    else:
        avisos.append("Sin DIOT: el IVA acreditable se toma de la cuenta 118-01.")
    return d, avisos


# ══════════════════════════════════════════════════════════════════════════════
# ACTUALIZACIÓN Y RECARGOS
# ══════════════════════════════════════════════════════════════════════════════
def _inpc_mes_anterior(cfg: dict, fecha: _dt.date) -> float:
    """INPC del mes anterior a la fecha; si aún no se publica, el último disponible."""
    tabla = cfg.get("inpc") or {}
    if not tabla:
        return 0.0
    y, m = fecha.year, fecha.month - 1
    if m == 0:
        y, m = y - 1, 12
    clave = f"{y:04d}-{m:02d}"
    if clave in tabla:
        return float(tabla[clave])
    previas = sorted(k for k in tabla if k <= clave)
    return float(tabla[previas[-1]]) if previas else 0.0


def vencimiento(ejercicio: int, mes: int) -> _dt.date:
    y, m = (ejercicio, mes + 1) if mes < 12 else (ejercicio + 1, 1)
    return _dt.date(y, m, 17)


def meses_atraso(fecha_pago: _dt.date, venc: _dt.date) -> int:
    if fecha_pago <= venc:
        return 0
    n = (fecha_pago.year - venc.year) * 12 + fecha_pago.month - venc.month
    if fecha_pago.day > venc.day:
        n += 1
    return max(n, 0)


def accesorios(cfg: dict, ejercicio: int, mes: int, recargos: dict | None) -> dict:
    """Factor de actualización y meses de atraso del mes."""
    out = {"aplica": False, "factor": 1.0, "meses": 0, "inpc_pago": 0.0, "inpc_venc": 0.0,
           "vencimiento": vencimiento(ejercicio, mes).isoformat(), "fecha_pago": None}
    if not recargos or not recargos.get("aplica") or not recargos.get("fecha_pago"):
        return out
    fp = recargos["fecha_pago"]
    fp = _dt.date.fromisoformat(fp) if isinstance(fp, str) else fp
    venc = recargos.get("vencimiento") or vencimiento(ejercicio, mes)
    venc = _dt.date.fromisoformat(venc) if isinstance(venc, str) else venc
    ip, iv = _inpc_mes_anterior(cfg, fp), _inpc_mes_anterior(cfg, venc)
    factor = max(math.trunc(ip / iv * 10000) / 10000, 1.0) if ip and iv else 1.0
    out.update(aplica=True, factor=factor, meses=meses_atraso(fp, venc), inpc_pago=ip, inpc_venc=iv,
               vencimiento=venc.isoformat(), fecha_pago=fp.isoformat())
    return out


def _act_rec(monto: float, acc: dict, tasa: float) -> tuple[float, float]:
    if not acc["aplica"] or monto <= 0:
        return 0.0, 0.0
    act = r2(monto * (acc["factor"] - 1))
    rec = r2((monto + act) * tasa * acc["meses"])
    return act, rec


# ══════════════════════════════════════════════════════════════════════════════
# CÁLCULO DEL MES
# ══════════════════════════════════════════════════════════════════════════════
def acumulados_previos(doc: dict, mes: int) -> dict:
    """Suma lo guardado de enero a mes-1. Lista los meses que faltan."""
    acc = {"ingresos": 0.0, "anticipos": 0.0, "ptu": 0.0, "pagos_prov": 0.0, "ret_bancos": 0.0,
           "faltan": [], "usados": []}
    meses = doc.get("meses", {})
    for m in range(1, mes):
        g = meses.get(str(m))
        if not g:
            acc["faltan"].append(m)
            continue
        e, res = g["entrada"], g["resultado"]
        acc["ingresos"] += res["isr"]["ingresos_mes"]
        acc["anticipos"] += e.get("remanente", 0)
        acc["ptu"] += e.get("ptu_pagada", 0)
        acc["ret_bancos"] += e.get("isr_ret_bancos", 0)
        pagado = g.get("isr_pagado")
        acc["pagos_prov"] += float(pagado if pagado is not None else res["isr"]["a_pagar"])
        acc["usados"].append(m)
    ini = doc.get("acumulados_iniciales") or {}
    if acc["faltan"] and ini:
        acc["ingresos"] += float(ini.get("ingresos", 0))
        acc["anticipos"] += float(ini.get("anticipos", 0))
        acc["ptu"] += float(ini.get("ptu", 0))
        acc["pagos_prov"] += float(ini.get("pagos_prov", 0))
        acc["ret_bancos"] += float(ini.get("ret_bancos", 0))
    return {k: (r2(v) if isinstance(v, float) else v) for k, v in acc.items()}


def calcular_mes(doc: dict, mes: int, e: dict) -> dict:
    """Calcula ISR, IVA, retenciones y accesorios del mes con los acumulados guardados."""
    cfg = doc["config"]
    ejercicio = int(cfg["ejercicio"])
    prev = acumulados_previos(doc, mes)
    tasa_rec = float(cfg.get("tasa_recargos", 0.0207))
    acc = accesorios(cfg, ejercicio, mes, e.get("recargos"))

    # ── ISR PM ────────────────────────────────────────────────────────────────
    ingresos_mes = r2(e["cobrado"] - e.get("devoluciones", 0))
    ingresos_acum = r2(prev["ingresos"] + ingresos_mes)
    coef = coeficiente_mes(cfg, mes)
    utilidad = r2(ingresos_acum * coef)
    ptu_acum = r2(prev["ptu"] + e.get("ptu_pagada", 0))
    anticipos_acum = r2(prev["anticipos"] + e.get("remanente", 0))
    perdidas = float(e.get("perdidas", 0) or 0)
    otros = float(e.get("otros_disminuyen", 0) or 0)       # captura manual
    base = r2(max(utilidad - ptu_acum - anticipos_acum - otros - perdidas, 0))
    causado = r2(base * TASA_ISR_PM)
    ret_bancos_acum = r2(prev["ret_bancos"] + e.get("isr_ret_bancos", 0))
    a_pagar = r2(max(causado - prev["pagos_prov"] - ret_bancos_acum, 0))
    dif_cobranza = r2(e["cobrado"] - e["facturado"])
    isr = {
        "facturado": e["facturado"],
        "aumento_cobranza": max(dif_cobranza, 0.0),
        "disminucion_no_cobrado": max(-dif_cobranza, 0.0),
        "cobrado": e["cobrado"], "devoluciones": e.get("devoluciones", 0),
        "ingresos_mes": ingresos_mes, "ingresos_previos": prev["ingresos"], "ingresos_acum": ingresos_acum,
        "coeficiente": coef, "utilidad": utilidad, "ptu_acum": ptu_acum,
        "remanente_mes": e.get("remanente", 0), "anticipos_acum": anticipos_acum,
        "otros_disminuyen": otros, "perdidas": perdidas, "base": base, "causado": causado,
        "pagos_anteriores": prev["pagos_prov"], "ret_bancos_acum": ret_bancos_acum, "a_pagar": a_pagar,
    }

    # ── Retenciones de ISR por servicios profesionales (abono 216-04) ─────────
    isr_hon = e.get("isr_ret_honorarios")
    if isr_hon is None:                       # papeles anteriores
        isr_hon = e.get("iva_retenido_216_04", 0)
    isr_hon = r2(isr_hon or 0)
    ret_det = {"isr_servicios_profesionales": isr_hon}

    # ── IVA ───────────────────────────────────────────────────────────────────
    gravados = r2(e["iva_trasladado"] / TASA_IVA) if e["iva_trasladado"] else 0.0
    tot_actos = gravados + e.get("actos_0", 0) + e.get("actos_exentos", 0)
    proporcion = 1.0 if not tot_actos else (gravados + e.get("actos_0", 0)) / tot_actos
    acreditable = r2(e["iva_acreditable"] * proporcion)
    # I.V.A. retenido del mes anterior: abono de la 216-10 del mes anterior (papel de trabajo)
    g_ant = (doc.get("meses") or {}).get(str(mes - 1))
    if e.get("iva_ret_ant_auto", True) and g_ant and g_ant.get("entrada"):
        ea = g_ant["entrada"]
        ret_ant = r2(ea.get("iva_ret_216_10") if ea.get("iva_ret_216_10") is not None else ea.get("iva_retenido_diot", 0))
    else:
        ret_ant = r2(e.get("iva_ret_mes_anterior", 0) or 0)
    # El IVA retenido del mes anterior (ya enterado) se resta; el retenido a terceros del mes se suma al total.
    a_cargo = r2(e["iva_trasladado"] - acreditable - e.get("saldo_favor_aplicado", 0) - ret_ant)
    ret_mes = r2(e.get("iva_ret_216_10") or 0)
    total_iva = r2(max(a_cargo, 0) + ret_mes)
    iva = {"actos_16": gravados, "trasladado": e["iva_trasladado"], "gastos_16": e.get("gastos_16", 0),
           "proporcion": round(proporcion, 4), "acreditable": acreditable,
           "saldo_favor_aplicado": e.get("saldo_favor_aplicado", 0), "retenido_mes_anterior": ret_ant,
           "a_cargo": a_cargo, "retenido_216_10_mes": ret_mes,
           "saldo_a_favor": r2(max(-a_cargo, 0)), "total": total_iva}

    # ── Accesorios ────────────────────────────────────────────────────────────
    lineas = [
        ("ISR personas morales", a_pagar),
        ("IVA a cargo del mes", total_iva),
        ("ISR retenciones por salarios", e.get("isr_sueldos", 0)),
        ("ISR retenciones por asimilados (remanente)", e.get("isr_remanente", 0)),
        ("ISR retenciones por servicios profesionales", isr_hon),
    ]
    resumen = []
    for nombre, monto in lineas:
        act, rec = _act_rec(monto, acc, tasa_rec)
        resumen.append({"impuesto": nombre, "a_cargo": r2(monto), "actualizacion": act,
                        "recargos": rec, "total": r2(monto + act + rec)})
    total = r2(sum(x["total"] for x in resumen))

    return {"mes": mes, "isr": isr, "iva": iva, "retenciones": ret_det, "accesorios": acc,
            "resumen": resumen, "total": total, "previos": prev}


# ══════════════════════════════════════════════════════════════════════════════
# PAPEL DE TRABAJO EN EXCEL (un mes por columna)
# ══════════════════════════════════════════════════════════════════════════════
_F = Font(name="Arial", size=10)
_FB = Font(name="Arial", size=10, bold=True)
_FT = Font(name="Arial", size=12, bold=True)
_GR = PatternFill("solid", fgColor="F3F3F3")
_TOP = Border(top=Side(style="thin"))
_NUM = "#,##0.00"


PLANTILLA = __import__("pathlib").Path(__file__).with_name("plantillas") / "impuestos_pm_sc.xlsx"
_COLS = "BCDEFGHIJKLM"


def generar_excel(doc: dict) -> bytes:
    """Papel de trabajo con el mismo formato y fórmulas de la hoja de impuestos (un mes por columna)."""
    from openpyxl.comments import Comment
    cfg = doc["config"]
    ej = int(cfg["ejercicio"])
    meses = {int(k): v for k, v in (doc.get("meses") or {}).items()}
    wb = load_workbook(PLANTILLA)
    isr, iva, ret = wb["ISR PM"], wb["IVA"], wb["Retenciones"]
    sue, asi, par, res = wb["Sueldos"], wb["Asimilados"], wb["Parametros"], wb["Resumen"]
    nombre = doc.get("razon_social") or doc.get("rfc") or ""
    nota = lambda txt: Comment(txt, "Módulo Impuestos PM S.C.")

    # Encabezados y parámetros del ejercicio
    res["A1"] = f"Resumen de impuestos del mes — {nombre} {ej}".replace("—  ", "— ")
    res["B3"] = max(meses) if meses else 1
    par["A1"] = f"Parámetros fiscales {ej}"
    par["B13"] = float(cfg.get("tasa_recargos") or 0.0207)
    for r in range(32, 61):
        par[f"A{r}"].value = par[f"B{r}"].value = None
    for r, (k, v) in enumerate(sorted((cfg.get("inpc") or {}).items())[-29:], start=32):
        par[f"A{r}"] = _dt.datetime.strptime(k[:7] + "-01", "%Y-%m-%d")
        par[f"A{r}"].number_format = "mmm yyyy"
        par[f"B{r}"] = float(v)
        par[f"B{r}"].number_format = "0.000"
    cambio = int(cfg.get("mes_cambio_coef", 1) or 1)
    isr["A3"] = "Coeficiente de utilidad" + (f" enero–{MESES[cambio - 2].lower()}" if cambio > 1 else "")
    isr["B3"] = float(cfg.get("coef_1") or 0)
    isr["C3"] = f"Desde {MESES[cambio - 1].lower()}:"
    isr["D3"] = float(cfg.get("coef_2") or 0)
    isr["A4"] = ("Sociedad civil: ingresos efectivamente cobrados (sin IVA) y anticipos de remanente a socios "
                 "(hoja Asimilados). Datos tomados de las balanzas y DIOT con el módulo Impuestos PM S.C.")
    for i, c in enumerate(_COLS, start=1):
        isr[f"{c}14"] = "=$D$3" if i >= cambio else "=$B$3"
        isr[f"{c}29"] = f"=DATE({ej},{i}+1,17)"

    for m, g in sorted(meses.items()):
        if not 1 <= m <= 12 or not g.get("resultado"):
            continue
        c = _COLS[m - 1]
        e, R = g["entrada"], g["resultado"]
        I, V = R["isr"], R["iva"]
        prev = R.get("previos") or {}
        # ISR PM
        isr[f"{c}7"] = e.get("facturado") or 0
        isr[f"{c}10"] = e.get("cobrado") or 0
        isr[f"{c}11"] = e.get("devoluciones") or None
        isr[f"{c}16"] = I.get("ptu_acum") or None
        isr[f"{c}19"] = I.get("otros_disminuyen") or None
        isr[f"{c}20"] = I.get("perdidas") or None
        isr[f"{c}24"] = I.get("ret_bancos_acum") or None
        if prev.get("faltan"):            # faltan meses anteriores: acumulados del módulo
            isr[f"{c}13"] = I["ingresos_acum"]
            isr[f"{c}18"] = I["anticipos_acum"]
            isr[f"{c}23"] = I["pagos_anteriores"]
            isr[f"{c}13"].comment = nota("Acumulado del módulo (incluye acumulados iniciales capturados).")
        elif m > 1 and any(meses.get(k, {}).get("isr_pagado") is not None for k in range(1, m)):
            isr[f"{c}23"] = I["pagos_anteriores"]
            isr[f"{c}23"].comment = nota("Pagos provisionales efectivamente declarados en los meses anteriores.")
        acc = R.get("accesorios") or {}
        isr[f"{c}27"] = "Sí" if acc.get("aplica") else "No"
        fp = (e.get("recargos") or {}).get("fecha_pago")
        if acc.get("aplica") and fp:
            isr[f"{c}28"] = _dt.datetime.strptime(str(fp)[:10], "%Y-%m-%d")
            isr[f"{c}28"].number_format = "dd/mm/yyyy"
        venc = (e.get("recargos") or {}).get("vencimiento")
        if venc and str(venc)[:10] != vencimiento(ej, m).isoformat():
            isr[f"{c}29"] = _dt.datetime.strptime(str(venc)[:10], "%Y-%m-%d")
            isr[f"{c}29"].number_format = "dd/mm/yyyy"
        # IVA
        iva[f"{c}5"] = V.get("actos_16") or 0
        iva[f"{c}6"] = e.get("actos_0") or None
        iva[f"{c}7"] = e.get("actos_exentos") or None
        iva[f"{c}9"] = e.get("gastos_16") or 0
        if abs(r2((e.get("gastos_16") or 0) * TASA_IVA) - r2(e.get("iva_acreditable") or 0)) > 1:
            iva[f"{c}9"] = r2((e.get("iva_acreditable") or 0) / TASA_IVA)
            iva[f"{c}9"].comment = nota("Base calculada con el IVA acreditable de la DIOT ÷ 16%.")
        iva[f"{c}12"] = V.get("saldo_favor_aplicado") or None
        if m == 1 or str(m - 1) not in doc["meses"] or not e.get("iva_ret_ant_auto", True):
            iva[f"{c}13"] = V.get("retenido_mes_anterior") or None
        iva[f"{c}15"] = V.get("retenido_216_10_mes") or 0
        # Retenciones, sueldos y asimilados
        ret[f"{c}5"] = (R.get("retenciones") or {}).get("isr_servicios_profesionales", 0) \
            if isinstance(R.get("retenciones"), dict) else 0
        sue[f"{c}5"] = e.get("sueldos") or 0
        sue[f"{c}6"] = e.get("isr_sueldos") or 0
        asi[f"{c}5"] = e.get("remanente") or 0
        asi[f"{c}6"] = e.get("isr_remanente") or 0

    wb.calculation.fullCalcOnLoad = True
    wb.active = 0

    # Hoja oculta con los datos completos: es lo que el módulo lee el mes siguiente.
    h = wb.create_sheet(HOJA_DATOS)
    h["A1"] = "No modificar: datos del módulo Impuestos PM S.C."
    texto = json.dumps(doc, ensure_ascii=False, default=str)
    for i in range(0, len(texto), 30000):
        h.cell(row=2 + i // 30000, column=1, value=texto[i:i + 30000])
    h.sheet_state = "hidden"
    bio = io.BytesIO()
    try:
        import _estilo_excel as _ee; _ee.aplicar(wb)
    except Exception:
        pass
    wb.save(bio)
    return bio.getvalue()


def leer_papel(data: bytes) -> dict:
    """Lee un papel de trabajo generado por este módulo y devuelve el documento con todos los meses."""
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    if HOJA_DATOS not in wb.sheetnames:
        # Hoja de impuestos hecha a mano (mismas hojas: ISR PM, IVA, Retenciones, Sueldos, Asimilados)
        if all(n in wb.sheetnames for n in ("ISR PM", "IVA", "Retenciones", "Sueldos", "Asimilados")):
            return importar_hoja_excel(data)
        raise ValueError("Este Excel no es un papel de trabajo del módulo (no trae la hoja de datos) "
                         "ni una hoja de impuestos con las hojas ISR PM, IVA, Retenciones, Sueldos y Asimilados. "
                         "Sube el archivo que descargaste del mes anterior.")
    partes = [r[0] for r in wb[HOJA_DATOS].iter_rows(min_row=2, max_col=1, values_only=True) if r and r[0]]
    doc = json.loads("".join(partes))
    doc.setdefault("meses", {})
    return doc


def recalcular(doc: dict, desde: int = 1) -> list[int]:
    """Recalcula en orden los meses del documento a partir de `desde` (usa el ISR pagado capturado)."""
    hechos = []
    for m in range(desde, 13):
        g = doc["meses"].get(str(m))
        if not g:
            continue
        g["resultado"] = calcular_mes(doc, m, g["entrada"])
        if g.get("isr_pagado_auto", True):
            g["isr_pagado"] = g["resultado"]["isr"]["a_pagar"]
        hechos.append(m)
    return hechos


def importar_hoja_excel(data: bytes) -> dict:
    """
    Reconstruye el documento del módulo a partir de una hoja de impuestos de Excel (hojas ISR PM, IVA,
    Retenciones, Sueldos, Asimilados y Parametros; un mes por columna B..M), aunque no la haya generado el módulo.
    Toma los valores capturados (no las fórmulas), recalcula con el motor y avisa si algún mes no coincide.
    """
    wb = load_workbook(io.BytesIO(data), data_only=True)
    isr, iva, ret, sue, asi = (wb[n] for n in ("ISR PM", "IVA", "Retenciones", "Sueldos", "Asimilados"))
    par = wb["Parametros"] if "Parametros" in wb.sheetnames else None

    def num(ws, c, r):
        v = ws[f"{c}{r}"].value
        return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0

    def hay(ws, c, r):
        v = ws[f"{c}{r}"].value
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    # Parámetros del ejercicio
    ejercicio = None
    if par is not None:
        m = re.search(r"(20\d\d)", str(par["A1"].value or ""))
        ejercicio = int(m.group(1)) if m else None
    if ejercicio is None:
        for ws in (isr, wb["Resumen"] if "Resumen" in wb.sheetnames else isr):
            for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
                for v in row:
                    m = re.search(r"(20\d\d)", str(v or ""))
                    if m:
                        ejercicio = int(m.group(1))
                        break
                if ejercicio:
                    break
            if ejercicio:
                break
    if ejercicio is None:
        raise ValueError("No pude saber el ejercicio de la hoja de impuestos (título de Parametros / Resumen).")
    cfg = config_default(ejercicio)
    cfg["coef_1"] = num(isr, "B", 3)
    cfg["coef_2"] = num(isr, "D", 3) or cfg["coef_1"]
    t = _norm(isr["C3"].value)
    cfg["mes_cambio_coef"] = 1
    for i, nom in enumerate(MESES, start=1):
        if nom.lower() in t:
            cfg["mes_cambio_coef"] = i
            break
    if par is not None:
        inpc = {}
        for r in par.iter_rows(min_row=1, values_only=True):
            a, b = (r[0], r[1]) if len(r) > 1 else (None, None)
            if isinstance(a, (_dt.datetime, _dt.date)) and isinstance(b, (int, float)):
                inpc[f"{a.year:04d}-{a.month:02d}"] = float(b)
            elif "recargos por mora" in _norm(a) and isinstance(b, (int, float)):
                cfg["tasa_recargos"] = float(b)
        if inpc:
            cfg["inpc"] = {**cfg["inpc"], **inpc}

    doc = {"rfc": "", "razon_social": "", "config": cfg, "meses": {}, "origen": "hoja_excel"}
    cols = "BCDEFGHIJKL" + "M"
    prev_ptu = prev_bancos = 0.0
    for m, c in enumerate(cols, start=1):
        if not (hay(isr, c, 10) or hay(isr, c, 7)):
            continue
        ptu_ac, ban_ac = num(isr, c, 16), num(isr, c, 24)
        prop = num(iva, c, 10) or 1.0
        fp = isr[f"{c}28"].value
        aplica = str(isr[f"{c}27"].value or "").strip().lower().startswith("s")
        venc = isr[f"{c}29"].value
        entrada = {
            "facturado": r2(num(isr, c, 7)), "devoluciones": r2(num(isr, c, 11)), "cobrado": r2(num(isr, c, 10)),
            "iva_trasladado": r2(num(iva, c, 8)),
            "actos_0": r2(num(iva, c, 6)), "actos_exentos": r2(num(iva, c, 7)),
            "gastos_16": r2(num(iva, c, 9)), "iva_acreditable": r2(num(iva, c, 11) / prop),
            "saldo_favor_aplicado": r2(num(iva, c, 12)),
            "iva_ret_mes_anterior": r2(num(iva, c, 13)), "iva_ret_ant_auto": False,
            "iva_ret_216_10": r2(num(iva, c, 15)), "iva_ret_enterado_216_10": 0.0,
            "retenciones": {k["clave"]: 0.0 for k in CONCEPTOS_RET_IVA}, "iva_retenido_diot": 0.0,
            "sueldos": r2(num(sue, c, 5)), "isr_sueldos": r2(num(sue, c, 6)),
            "remanente": r2(num(asi, c, 5)), "isr_remanente": r2(num(asi, c, 6)),
            "ptu_pagada": r2(max(ptu_ac - prev_ptu, 0)), "isr_ret_bancos": r2(max(ban_ac - prev_bancos, 0)),
            "saldo_favor_iva_disponible": 0.0,
            "isr_ret_honorarios": r2(num(ret, c, 5)),
            "perdidas": r2(num(isr, c, 20)), "otros_disminuyen": r2(num(isr, c, 19)),
            "recargos": {
                "aplica": bool(aplica and isinstance(fp, (_dt.datetime, _dt.date))),
                "fecha_pago": fp.date().isoformat() if isinstance(fp, _dt.datetime) else (fp.isoformat() if isinstance(fp, _dt.date) else None),
                "vencimiento": (venc.date().isoformat() if isinstance(venc, _dt.datetime) else vencimiento(ejercicio, m).isoformat()),
            },
        }
        prev_ptu, prev_bancos = max(ptu_ac, prev_ptu), max(ban_ac, prev_bancos)
        doc["meses"][str(m)] = {"entrada": entrada, "resultado": None, "isr_pagado": r2(num(isr, c, 25)),
                                "isr_pagado_auto": False}
    if not doc["meses"]:
        raise ValueError("La hoja 'ISR PM' no trae ningún mes capturado (renglones de ingresos facturados / cobrados).")
    recalcular(doc)
    # Contraste contra lo que dice la hoja
    avisos = []
    for m, g in doc["meses"].items():
        c = cols[int(m) - 1]
        for nombre, mio, suyo in (("ISR a pagar", g["resultado"]["isr"]["a_pagar"], num(isr, c, 25)),
                                  ("Total IVA a enterar", g["resultado"]["iva"]["total"], num(iva, c, 16))):
            if abs(mio - suyo) > 1:
                avisos.append(f"{MESES[int(m) - 1]}: {nombre} del módulo ${mio:,.2f} vs hoja ${suyo:,.2f}.")
    doc["avisos_importacion"] = avisos
    return doc
