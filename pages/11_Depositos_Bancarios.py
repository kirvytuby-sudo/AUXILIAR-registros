"""
Módulo: Depósitos Bancarios
Genera automáticamente la póliza de depósitos bancarios a partir de los
estados de cuenta de BBVA, Banorte e Inbursa.
"""

import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from io import BytesIO
import re
from datetime import datetime

st.set_page_config(page_title="Depósitos Bancarios", page_icon="🏦", layout="wide")

# ─── Estilos ──────────────────────────────────────────────────────────────────
import _theme
_theme.aplicar_header("🏦 Depósitos Bancarios", "BBVA, Banorte e Inbursa → póliza de depósitos con cuentas de tránsito")

st.markdown("""
<style>
/* ── Cabeceras de banco ─────────────────────────────────────── */
.bk-hdr {
    display: flex; align-items: center; gap: 12px;
    padding: 14px 22px; border-radius: 10px 10px 0 0;
    margin-bottom: 0; font-family: 'Aptos Narrow', 'Segoe UI', sans-serif;
}
.bk-hdr-bbva    { background: linear-gradient(120deg, #004481 0%, #0070CC 100%); }
.bk-hdr-banorte { background: linear-gradient(120deg, #9B1B30 0%, #C8102E 100%); }
.bk-hdr-inbursa { background: linear-gradient(120deg, #B34700 0%, #E06000 100%); }
.bk-hdr-icon { font-size: 2rem; line-height: 1; }
.bk-hdr-text h3 { margin: 0; font-size: 1.15rem; font-weight: 700; color: #FFFFFF; }
.bk-hdr-text p  { margin: 2px 0 0; font-size: 0.78rem; color: rgba(255,255,255,0.78); }

/* ── Cuerpo del panel de banco ──────────────────────────────── */
.bk-body {
    border: 2px solid #E2E8F0; border-top: none;
    border-radius: 0 0 10px 10px;
    padding: 18px 20px 12px;
    margin-bottom: 28px;
    background: #FAFBFC;
}
.bk-body-bbva    { border-color: #004481; background: #F0F7FF; }
.bk-body-banorte { border-color: #C8102E; background: #FFF5F5; }
.bk-body-inbursa { border-color: #E06000; background: #FFF8F0; }

/* ── Etiqueta de sección interna ────────────────────────────── */
.bk-label {
    font-size: 0.78rem; font-weight: 700; letter-spacing: .06em;
    text-transform: uppercase; margin-bottom: 4px; margin-top: 10px;
}
.bk-label-bbva    { color: #004481; }
.bk-label-banorte { color: #9B1B30; }
.bk-label-inbursa { color: #B34700; }

/* ── Separador de resultados ────────────────────────────────── */
.bk-result-sep {
    height: 3px; border-radius: 2px; margin: 16px 0 12px;
}
.bk-result-sep-bbva    { background: linear-gradient(90deg,#004481,#0070CC55); }
.bk-result-sep-banorte { background: linear-gradient(90deg,#C8102E,#C8102E55); }
.bk-result-sep-inbursa { background: linear-gradient(90deg,#E06000,#E0600055); }

/* ── Botón Generar con color banco ──────────────────────────── */
[data-testid="stButton"] > button[kind="primary"] { border-radius: 8px; }

/* ── Upload box sin margen extra ────────────────────────────── */
[data-testid="stFileUploader"] { margin-top: 0 !important; }
</style>
""", unsafe_allow_html=True)

# ─── Constantes contables ──────────────────────────────────────────────────────
CARGOS = {
    "BANORTE": ("102-01-0001-0001", "Banorte"),
    "BBVA":    ("102-01-0001-0003", "BBVA"),
    "INBURSA": ("102-01-0001-0002", "INBURSA"),
}

# Orden de columnas de abonos (cols 12-19 en la póliza)
ABONOS = [
    {"col": 12, "cuenta": "106-01-0001-0010", "nombre": "DEPOSITO EN TRANSITO T AMERICAN EXPRESS"},
    {"col": 13, "cuenta": "106-01-0001-0005", "nombre": "DEPOSITO EN TRANSITO  EFECTIVALE"},
    {"col": 14, "cuenta": "106-01-0001-0009", "nombre": "DEPOSITO EN TRANSITO  TICKET CARD EDENRED"},
    {"col": 15, "cuenta": "101-01-0001",       "nombre": "Fondo Fijo de Caja"},
    {"col": 16, "cuenta": "106-01-0001-0011",  "nombre": "DEPOSITO EN TRANSITO T BANORTE"},
    {"col": 17, "cuenta": "106-01-0001-0003",  "nombre": "DEPOSITO EN TRANSITO  SMARTBT - SHELL FLEET"},
    {"col": 18, "cuenta": "106-01-0001-0013",  "nombre": "BBVA"},
    {"col": 19, "cuenta": "106-01-0001-0012",  "nombre": "DEPOSITO EN TRANSITO T INBURSA"},
]

COL_ABONO_IDX = {a["col"]: a for a in ABONOS}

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
    if "AMEX" in d:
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


CLASIFICADORES = {
    "BBVA":    clasificar_bbva,
    "BANORTE": clasificar_banorte,
    "INBURSA": clasificar_inbursa,
}

CARGO_COL = {"BBVA": 9, "BANORTE": 8, "INBURSA": 10}

# Texto de REFERENCIA / CONCEPTO según la cuenta destino (col_abono)
_DESTINO_REF = {
    12: "AMERICAN EXPRESS", 13: "EFECTIVALE",  14: "EDENRED",
    15: "EFECTIVO",         16: "TPV BANORTE", 17: "SHELL FLEET",
    18: "TPV BBVA",         19: "INBURSA",     20: "PLUXEE",
}
# ─── Lectura de estados de cuenta ─────────────────────────────────────────────
def leer_banco(file_obj, banco: str) -> tuple[list, list]:
    wb = openpyxl.load_workbook(file_obj, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    inicio = 2
    for i, r in enumerate(rows):
        if r and str(r[0]).strip().lower() == "fecha":
            inicio = i + 1
            break

    ok, sin_clasif = [], []
    fn = CLASIFICADORES[banco]
    col_cargo = CARGO_COL[banco]

    for idx, r in enumerate(rows[inicio:], start=inicio):
        if not r or r[0] is None:
            continue
        fecha = r[0]
        if not hasattr(fecha, "day"):
            continue
        desc  = str(r[1] or "").strip()
        try:
            monto = float(str(r[2]).replace(",", "")) if r[2] not in (None, "-", "") else 0.0
        except (ValueError, TypeError):
            monto = 0.0
        if monto <= 0:
            continue

        col_abono = fn(desc, monto)
        if col_abono is None:
            sin_clasif.append({"fecha": fecha, "banco": banco,
                               "descripcion": desc[:80], "monto": monto})
        else:
            ok.append({
                "fecha":      fecha,
                "banco":      banco,
                "ref":        f"DEPOSITOS {banco} {_DESTINO_REF.get(col_abono, '')}".strip(),
                "desc":       desc,
                "monto":      monto,
                "col_cargo":  col_cargo,
                "col_abono":  col_abono,
                "fila_excel": idx + 1,
            })

    return ok, sin_clasif


def marcar_estado_cuenta(file_bytes: bytes, filas_usadas: set, banco: str = "") -> bytes:
    BANK_STYLE = {
        "BBVA":    ("A9C9EF", "004481"),
        "BANORTE": ("FBBDBD", "C8102E"),
        "INBURSA": ("C8E6C9", "1B5E20"),
    }
    fondo, color_txt = BANK_STYLE.get(banco.upper(), ("A8D5B5", "1A5276"))
    row_fill = PatternFill("solid", fgColor=fondo)
    _s = Side(style="thin", color=color_txt)
    row_border = Border(left=_s, right=_s, top=_s, bottom=_s)

    wb = openpyxl.load_workbook(BytesIO(file_bytes))
    ws = wb.active
    for fila in sorted(filas_usadas):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=fila, column=col)
            cell.fill = row_fill
            cell.border = row_border
            old = cell.font
            cell.font = Font(
                name=old.name or "Calibri",
                size=old.size or 11,
                bold=True,
                color=color_txt,
                italic=old.italic,
            )
    buf = BytesIO()
    try:
        import _estilo_excel as _ee; _ee.aplicar(wb)
    except Exception:
        pass
    wb.save(buf)
    return buf.getvalue()
# ─── Generación del Excel ────────────────────────────────────────────────────
def generar_excel(registros: list, plantilla=None) -> bytes:
    FONT_NAME = "Aptos Narrow"
    FONT_SIZE = 11

    F_ADMIN   = PatternFill("solid", fgColor="1E293B")
    F_GRAY2   = PatternFill("solid", fgColor="1E293B")
    # Fondos de fila — cian eléctrico claro por banco
    F_BBVA_1  = PatternFill("solid", fgColor="FFFFFF")  # fila impar
    F_BBVA_2  = PatternFill("solid", fgColor="F3F8FE")  # fila par (azul muy claro)
    F_BNT_1   = PatternFill("solid", fgColor="FFFFFF")
    F_BNT_2   = PatternFill("solid", fgColor="F3F8FE")
    F_INB_1   = PatternFill("solid", fgColor="FFFFFF")
    F_INB_2   = PatternFill("solid", fgColor="F3F8FE")
    F_NONE    = PatternFill(fill_type=None)

    _S = Side(style="thin", color="DCE8F7")
    BORDER = Border(left=_S, right=_S, top=_S, bottom=_S)
    _SH = Side(style="thin", color="8DB6E8")
    BORDER_H = Border(left=_SH, right=_SH, top=_SH, bottom=_SH)

    def fnt(bold=False, color="000000", size=None, italic=False):
        return Font(name=FONT_NAME, size=size or FONT_SIZE,
                    bold=bold, color=color, italic=italic)

    A_CTR   = Alignment(horizontal="center", vertical="center", wrap_text=False)
    A_CTR_W = Alignment(horizontal="center", vertical="center", wrap_text=True)
    A_LEFT  = Alignment(horizontal="left",   vertical="center", wrap_text=False)
    A_RIGHT = Alignment(horizontal="right",  vertical="center", wrap_text=False)

    FMT_NUM  = '#,##0.00'
    FMT_DATE = 'DD/MM/YYYY'

    def set_cell(ws, row, col, value=None, font=None, fill=F_NONE,
                 align=A_CTR, num_format=None, border=None):
        c = ws.cell(row=row, column=col, value=value)
        if font:       c.font = font
        if fill:       c.fill = fill
        if align:      c.alignment = align
        if num_format: c.number_format = num_format
        if border:     c.border = border
        return c
    # ── Keyword → col semántico (para color de encabezado) ───────────────────────
    _ABONO_KW = [
        (["AMEX", "AMERICAN"],                    12),
        (["EFECTIVALE"],                           13),
        (["EDENRED", "TICKET", "TICKETCARD"],      14),
        (["FONDO", "CAJA", "EFECTIVO"],             15),
        (["INBURSA"],                              19),  # antes de TRANSITO para evitar falso match
        (["GASNGO", "GASN", "BANORTE"], 16),
        (["SHELL", "SMARTBT", "ICIGAS"],           17),
        (["BANCOMER", "BBVA", "TDC", "VISA"],      18),
        (["PLUXE", "PLUXEE"],                      20),
    ]
    # Col semántico → color header de abono
    _SEM_FILL = {
        12: PatternFill("solid", fgColor="A9CBF2"),
        13: PatternFill("solid", fgColor="A9CBF2"),
        14: PatternFill("solid", fgColor="A9CBF2"),
        15: PatternFill("solid", fgColor="A9CBF2"),
        16: PatternFill("solid", fgColor="A9CBF2"),
        17: PatternFill("solid", fgColor="A9CBF2"),
        18: PatternFill("solid", fgColor="A9CBF2"),
        19: PatternFill("solid", fgColor="A9CBF2"),
        20: PatternFill("solid", fgColor="A9CBF2"),
    }
    _DEFAULT_AB_FILL = PatternFill("solid", fgColor="A9CBF2")

    # Cargo banco → (fill header, color texto datos) — familia cian eléctrico
    _CARGO_STYLE = {
        "BANORTE": (PatternFill("solid", fgColor="8DB6E8"), "1E3A8A"),
        "BBVA":    (PatternFill("solid", fgColor="8DB6E8"), "1E3A8A"),
        "INBURSA": (PatternFill("solid", fgColor="8DB6E8"), "1E3A8A"),
    }

    # ── Construir listas 100 % desde CUENTAS ─────────────────────────────────────
    # cargos_list  : [{banco, cuenta, col}]  — col = Excel col real (1-indexed)
    # abonos_raw   : [{cuenta, nombre, sem_col}]  — col asignada tras cargos
    cargos_list = []
    abonos_raw  = []

    if plantilla is not None:
        wb = openpyxl.load_workbook(plantilla)
        ws = wb["POLIZA"] if "POLIZA" in wb.sheetnames else wb.active
        # Desmerger celdas para poder limpiar sin error MergedCell
        for _mr in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(_mr))
        for _ri in range(1, ws.max_row + 1):
            for _ci in range(1, ws.max_column + 1):
                try:
                    ws.cell(row=_ri, column=_ci).value = None
                except AttributeError:
                    pass

        _hoja_cuentas = next(
            (s for s in wb.sheetnames if s.strip().upper() == "CUENTAS"), None)
        if _hoja_cuentas:
            _wc = wb[_hoja_cuentas]
            for _row in _wc.iter_rows(min_row=3, values_only=True):
                # CARGOS (cols 1-2)
                _cta   = str(_row[0] or "").strip()
                _banco = str(_row[1] or "").strip().upper()
                if _cta and _banco:
                    for _key in ("BANORTE", "BBVA", "INBURSA"):
                        if _key in _banco and not any(c["banco"] == _key for c in cargos_list):
                            # Siempre usar el número de cuenta del diccionario CARGOS
                            # (la plantilla puede tener cuentas desactualizadas)
                            _cta_final = CARGOS.get(_key, (_cta,))[0]
                            cargos_list.append({"banco": _key, "cuenta": _cta_final, "col": 0})
                            break
                # ABONOS (cols 4-5)
                _cta_ab  = str(_row[3] or "").strip() if len(_row) > 3 else ""
                _nom_raw = (str(_row[4] or "").strip().replace("\n", " ").strip()
                            if len(_row) > 4 else "")
                if _cta_ab and _nom_raw:
                    _nom_up  = _nom_raw.upper().replace(" ", "")
                    _sem_col = None
                    for _kws, _sc in _ABONO_KW:
                        if any(kw.replace(" ", "") in _nom_up for kw in _kws):
                            _sem_col = _sc
                            break
                    abonos_raw.append({"cuenta": _cta_ab, "nombre": _nom_raw,
                                       "sem_col": _sem_col})
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "POLIZA"

    # Defaults si no hay plantilla o CUENTAS vacía
    if not cargos_list:
        cargos_list = [{"banco": b, "cuenta": CARGOS[b][0], "col": 0}
                       for b in ("BANORTE", "BBVA", "INBURSA")]
    if not abonos_raw:
        abonos_raw = [{"cuenta": a["cuenta"], "nombre": a["nombre"],
                       "sem_col": a["col"]} for a in ABONOS]

    # ── Asignar columnas Excel reales (todo 1-indexed, sin +1 posterior) ────────
    CARGO_START = 9
    for _i, _c in enumerate(cargos_list):
        _c["col"] = CARGO_START + _i

    N_CARGOS       = len(cargos_list)
    COL_TOT_CARGOS = CARGO_START + N_CARGOS      # Excel col TOTAL CARGOS
    ABONO_START    = COL_TOT_CARGOS + 1           # Excel col primer abono

    abonos_efectivos  = []
    semantic_to_actual = {}
    for _i, _a in enumerate(abonos_raw):
        _acol = ABONO_START + _i
        abonos_efectivos.append({**_a, "col": _acol})
        if _a["sem_col"] is not None:
            semantic_to_actual[_a["sem_col"]] = _acol

    N_ABONOS       = len(abonos_efectivos)
    COL_TOT_ABONOS = ABONO_START + N_ABONOS
    COL_DIFERENCIA = COL_TOT_ABONOS + 1
    N_COLS         = COL_DIFERENCIA

    # Mapa banco → col cargo real
    cargos_col_map = {_c["banco"]: _c["col"] for _c in cargos_list}

    # ── Eliminar columnas sin datos (bancos sin registros / abonos no usados) ────
    _bancos_activos = {r["banco"]     for r in registros}
    _sem_usados     = {r["col_abono"] for r in registros if r.get("col_abono") is not None}

    cargos_list      = [c for c in cargos_list      if c["banco"] in _bancos_activos]
    abonos_efectivos = [a for a in abonos_efectivos  if a.get("sem_col") in _sem_usados]

    # Re-asignar columnas contiguas
    for _i2, _c2 in enumerate(cargos_list):
        _c2["col"] = CARGO_START + _i2
    N_CARGOS        = len(cargos_list)
    COL_TOT_CARGOS  = CARGO_START + N_CARGOS
    ABONO_START     = COL_TOT_CARGOS + 1
    for _i2, _a2 in enumerate(abonos_efectivos):
        _a2["col"] = ABONO_START + _i2
    semantic_to_actual = {_a2["sem_col"]: _a2["col"] for _a2 in abonos_efectivos
                          if _a2.get("sem_col") is not None}
    N_ABONOS        = len(abonos_efectivos)
    COL_TOT_ABONOS  = ABONO_START + N_ABONOS
    COL_DIFERENCIA  = COL_TOT_ABONOS + 1
    N_COLS          = COL_DIFERENCIA
    cargos_col_map  = {_c2["banco"]: _c2["col"] for _c2 in cargos_list}

    # ── Fills de color ────────────────────────────────────────────────────────────
    F_META_HDR = PatternFill("solid", fgColor="A9CBF2")   # sky-700  — headers meta (fila 3)
    F_TOT_CARG = PatternFill("solid", fgColor="8DB6E8")   # sky-600  — TOTAL CARGOS
    F_TOT_ABON = PatternFill("solid", fgColor="F9A8D4")   # cyan-600 — TOTAL ABONOS
    F_DIFF_HDR = PatternFill("solid", fgColor="8DB6E8")   # cyan-700 — DIFERENCIA
    F_F1_BG    = PatternFill("solid", fgColor="EAF3FD")   # sky-900  — fila 1 numeración
    F_CTA_BG   = PatternFill("solid", fgColor="CFE3FA")   # cyan-800 — fila 2 cuentas

    # ── Fila 1: numeración — todas las celdas con color ───────────────────────────
    _f1_fnt = fnt(color="475569", size=8)        # texto cian claro
    _f1_fnt_meta = fnt(color="475569", size=8)   # ligeramente más brillante en cols meta
    for _idx in range(N_COLS):
        _col1 = _idx + 1
        # Cols meta (1-8): fondo un tono más oscuro para distinguir
        _f1_fill = F_F1_BG
        set_cell(ws, 1, _col1, value=_idx,
                 font=_f1_fnt, fill=_f1_fill, align=A_CTR)

    # ── Fila 2: N° de cuentas — todas las celdas con color ────────────────────────
    fnt_cta     = fnt(bold=True, color="1E3A8A", size=8, italic=False)
    fnt_cta_emp = fnt(bold=False, color="1E3A8A", size=8, italic=True)  # celdas vacías
    # Rellenar TODAS las celdas de fila 2 con el fondo base
    for _ci2 in range(1, N_COLS + 1):
        set_cell(ws, 2, _ci2, value=None, font=fnt_cta_emp, fill=F_CTA_BG, align=A_CTR)
    # Sobrescribir celdas con número de cuenta
    for _c in cargos_list:
        set_cell(ws, 2, _c["col"], value=_c["cuenta"],
                 font=fnt_cta, fill=F_CTA_BG, align=A_CTR, border=BORDER)
    for _ab in abonos_efectivos:
        set_cell(ws, 2, _ab["col"], value=_ab["cuenta"],
                 font=fnt_cta, fill=F_CTA_BG, align=A_CTR, border=BORDER)

    # ── Fila 3: encabezados ───────────────────────────────────────────────────────
    fnt_h = lambda: fnt(bold=True, color="0F2A52", size=9)
    for _col, _lbl in [(1,"TIPO"),(2,"FECHA"),(3,"REFERENCIA"),(4,"CONCEPTO"),
                       (5,"ERROR"),(6,"UIDD"),(7,"NÚM\nPÓLIZA"),(8,"PROCESADO")]:
        set_cell(ws, 3, _col, value=_lbl, font=fnt_h(), fill=F_META_HDR,
                 align=A_CTR_W, border=BORDER_H)
    for _c in cargos_list:
        _fh, _ = _CARGO_STYLE.get(_c["banco"], (_DEFAULT_AB_FILL, "FFFFFF"))
        set_cell(ws, 3, _c["col"],
                 value=CARGOS.get(_c["banco"], ("", _c["banco"]))[1].strip() or _c["banco"],
                 font=fnt_h(), fill=_fh, align=A_CTR_W, border=BORDER_H)
    set_cell(ws, 3, COL_TOT_CARGOS, value="TOTAL\nCARGOS",
             font=fnt_h(), fill=F_TOT_CARG, align=A_CTR_W, border=BORDER_H)
    for _ab in abonos_efectivos:
        _fh = _SEM_FILL.get(_ab.get("sem_col"), _DEFAULT_AB_FILL)
        set_cell(ws, 3, _ab["col"], value=_ab["nombre"],
                 font=fnt_h(), fill=_fh, align=A_CTR_W, border=BORDER_H)
    set_cell(ws, 3, COL_TOT_ABONOS, value="TOTAL\nABONOS",
             font=fnt(bold=True, color="500724", size=9), fill=F_TOT_ABON, align=A_CTR_W, border=BORDER_H)
    set_cell(ws, 3, COL_DIFERENCIA, value="DIFERENCIA",
             font=fnt_h(), fill=F_DIFF_HDR, align=A_CTR_W, border=BORDER_H)

    # ── Filas de datos ────────────────────────────────────────────────────────────
    MESES_ES = {1:"ENERO",2:"FEBRERO",3:"MARZO",4:"ABRIL",5:"MAYO",6:"JUNIO",
                7:"JULIO",8:"AGOSTO",9:"SEPTIEMBRE",10:"OCTUBRE",11:"NOVIEMBRE",12:"DICIEMBRE"}
    orden_banco = {"BBVA": 0, "INBURSA": 1, "BANORTE": 2}
    registros_sorted = sorted(registros,
                               key=lambda x: (
                                   getattr(x["fecha"],"year",0),
                                   getattr(x["fecha"],"month",0),
                                   orden_banco.get(x["banco"], 9),
                                   x["fecha"]))

    _rows_excel = registros_sorted

    FILLS_BANCO = {
        "BBVA":    (F_BBVA_1, F_BBVA_2),
        "INBURSA": (F_INB_1,  F_INB_2),
        "BANORTE": (F_BNT_1,  F_BNT_2),
    }
    BANCO_COLOR = {"BBVA": "1E3A8A", "BANORTE": "1E3A8A", "INBURSA": "1E3A8A"}

    fila_num    = 4
    _row_parity = 0
    for r in _rows_excel:
        _row_parity += 1
        _f1, _f2    = FILLS_BANCO.get(r["banco"], (F_BBVA_1, F_BBVA_2))
        fill_row    = _f1 if _row_parity % 2 == 1 else _f2
        fn_dat      = fnt(color="1E293B")
        _, _col_color = _CARGO_STYLE.get(r["banco"], (_DEFAULT_AB_FILL, "374151"))

        def dat(col, val, num_fmt=None, align=A_CTR, _fn=fila_num, _fr=fill_row):
            c = set_cell(ws, _fn, col, value=val,
                         font=fn_dat, fill=_fr, align=align, border=BORDER)
            if num_fmt: c.number_format = num_fmt
            return c

        monto = r["monto"]
        set_cell(ws, fila_num, 1, value="I",
                 font=fnt(bold=True, color=_col_color),
                 fill=fill_row, align=A_CTR, border=BORDER)
        # Fecha → formato real de fecha (no texto)
        _cf = ws.cell(row=fila_num, column=2, value=r["fecha"])
        _cf.font = fn_dat; _cf.fill = fill_row
        _cf.alignment = A_CTR; _cf.border = BORDER
        _cf.number_format = FMT_DATE
        dat(3, r["ref"],  align=A_LEFT)
        dat(4, r["ref"],  align=A_LEFT)
        for _c_ in [5, 6, 7, 8]:
            dat(_c_, None)

        # Cargo dinámico por banco
        _cargo_col = cargos_col_map.get(r["banco"])
        if _cargo_col:
            dat(_cargo_col, monto, num_fmt=FMT_NUM, align=A_RIGHT)
        # TOTAL CARGOS = SUM de columnas de bancos individuales
        # (number_format se fija ANTES del value para evitar que Excel lo muestre como texto)
        _cL_first = get_column_letter(CARGO_START)
        _cL_last  = get_column_letter(COL_TOT_CARGOS - 1)
        _c_tc = ws.cell(row=fila_num, column=COL_TOT_CARGOS)
        _c_tc.number_format = FMT_NUM
        _c_tc.value     = f"=SUM({_cL_first}{fila_num}:{_cL_last}{fila_num})"
        _c_tc.font      = fn_dat; _c_tc.fill = fill_row
        _c_tc.alignment = A_RIGHT; _c_tc.border = BORDER

        # Abono: col semántico → col real
        _actual_ab = semantic_to_actual.get(r["col_abono"])
        # Fallback: DEP.EFECTIVO (sem 15) sin cuenta asignada → usar BANORTE transit (sem 16)
        if _actual_ab is None and r["col_abono"] == 15:
            _actual_ab = semantic_to_actual.get(16)
        # Fallback genérico: sem sin mapeo → primer abono sin sem_col asignado
        if _actual_ab is None:
            for _fb in abonos_efectivos:
                if _fb.get("sem_col") is None:
                    _actual_ab = _fb["col"]
                    break
        if _actual_ab is not None:
            dat(_actual_ab, monto, num_fmt=FMT_NUM, align=A_RIGHT)
        # TOTAL ABONOS = SUM de columnas de cuentas de abono individuales
        _cA_first = get_column_letter(ABONO_START)
        _cA_last  = get_column_letter(COL_TOT_ABONOS - 1)
        _c_ta = ws.cell(row=fila_num, column=COL_TOT_ABONOS)
        _c_ta.number_format = FMT_NUM
        _c_ta.value     = f"=SUM({_cA_first}{fila_num}:{_cA_last}{fila_num})"
        _c_ta.font      = fn_dat; _c_ta.fill = fill_row
        _c_ta.alignment = A_RIGHT; _c_ta.border = BORDER

        # DIFERENCIA = TOTAL CARGOS − TOTAL ABONOS
        _cL = get_column_letter(COL_TOT_CARGOS)
        _cU = get_column_letter(COL_TOT_ABONOS)
        _cd = ws.cell(row=fila_num, column=COL_DIFERENCIA)
        _cd.number_format = '[Red]#,##0.00;[Red]-#,##0.00;"-"'
        _cd.value     = f"={_cL}{fila_num}-{_cU}{fila_num}"
        _cd.font      = fnt(bold=True, color="047857")
        _cd.fill      = fill_row; _cd.border = BORDER
        _cd.alignment = A_RIGHT
        ws.row_dimensions[fila_num].height = 18
        fila_num += 1

    # ── Fila de TOTALES ───────────────────────────────────────────────────────────
    if fila_num > 4:
        _F_TOT = PatternFill("solid", fgColor="FDF2F8")
        _S_TOT = Side(style="medium", color="DB2777")
        _B_TOT = Border(left=_S, right=_S, top=_S_TOT, bottom=_S)
        for _ct in range(1, N_COLS + 1):
            set_cell(ws, fila_num, _ct, value=None, font=fnt(bold=True, color="0F2A52"),
                     fill=_F_TOT, align=A_RIGHT, border=_B_TOT)
        ws.cell(row=fila_num, column=3).value = "TOTALES"
        ws.cell(row=fila_num, column=3).alignment = A_LEFT
        _sum_cols = [_c["col"] for _c in cargos_list] + [COL_TOT_CARGOS] + \
                    [_a["col"] for _a in abonos_efectivos] + [COL_TOT_ABONOS]
        for _ct in _sum_cols:
            _L = get_column_letter(_ct)
            _cc = ws.cell(row=fila_num, column=_ct)
            _cc.number_format = FMT_NUM
            _cc.value = f"=SUM({_L}4:{_L}{fila_num-1})"
        _cL2 = get_column_letter(COL_TOT_CARGOS); _cU2 = get_column_letter(COL_TOT_ABONOS)
        _cdt = ws.cell(row=fila_num, column=COL_DIFERENCIA)
        _cdt.number_format = '[Red]#,##0.00;[Red]-#,##0.00;"-"'
        _cdt.value = f"={_cL2}{fila_num}-{_cU2}{fila_num}"
        _cdt.font = fnt(bold=True, color="047857")
        ws.row_dimensions[fila_num].height = 20

    # ── Anchos de columna ─────────────────────────────────────────────────────────
    for _cn, _w in {1:5.0, 2:13.0, 3:38.0, 4:28.0,
                    5:6.7, 6:5.3, 7:11.3, 8:11.6}.items():
        ws.column_dimensions[get_column_letter(_cn)].width = _w
    for _c in cargos_list:
        ws.column_dimensions[get_column_letter(_c["col"])].width = 16.0
    ws.column_dimensions[get_column_letter(COL_TOT_CARGOS)].width = 15.0
    for _ab in abonos_efectivos:
        ws.column_dimensions[get_column_letter(_ab["col"])].width = 20.0
    ws.column_dimensions[get_column_letter(COL_TOT_ABONOS)].width = 15.0
    ws.column_dimensions[get_column_letter(COL_DIFERENCIA)].width  = 13.0
    ws.row_dimensions[1].height = 12
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 50
    ws.freeze_panes = "B4"

    # ── Hoja RESUMEN ──────────────────────────────────────────────────────────────
    from collections import defaultdict
    from datetime import date as _date_cls

    # Eliminar hoja RESUMEN si ya existe (evita "RESUMEN1" con plantilla)
    if "RESUMEN" in wb.sheetnames:
        del wb["RESUMEN"]
    ws_res = wb.create_sheet("RESUMEN")

    # Fills
    F_R_TITLE  = PatternFill("solid", fgColor="0F172A")
    F_R_HDR    = PatternFill("solid", fgColor="1E293B")
    F_R_TOT_M  = PatternFill("solid", fgColor="1D4ED8")   # total mes
    F_R_TOT_G  = PatternFill("solid", fgColor="0F172A")   # total global
    F_R_DIFF_G = PatternFill("solid", fgColor="065F46")
    F_R_DIFF_R = PatternFill("solid", fgColor="7F1D1D")
    F_R_ODD    = PatternFill("solid", fgColor="EEF2FF")
    F_R_EVN    = PatternFill("solid", fgColor="E0F2FE")
    F_R_BNK = {
        "BANORTE": PatternFill("solid", fgColor="312E81"),
        "BBVA":    PatternFill("solid", fgColor="1E3A8A"),
        "INBURSA": PatternFill("solid", fgColor="0C4A6E"),
    }
    # 12 tonos azul/índigo/cielo para meses
    _MES_PAL = [
        "0F172A","1E3A8A","312E81","0C4A6E","164E63","0F4C81",
        "1E40AF","0369A1","3730A3","0E7490","1D4ED8","083344",
    ]
    _BS  = Side(style="thin",   color="CBD5E1")
    _BSH = Side(style="medium", color="64748B")
    _BSW = Side(style="medium", color="FFFFFF")
    B_R  = Border(left=_BS,  right=_BS,  top=_BS,  bottom=_BS)
    B_RH = Border(left=_BSH, right=_BSH, top=_BSH, bottom=_BSH)
    B_RW = Border(left=_BSW, right=_BSW, top=_BSW, bottom=_BSW)

    def _rsc(row, col, value=None, bold=False, color="FFFFFF", fill=None,
             align=None, nf=None, border=None, italic=False, size=None):
        c = ws_res.cell(row=row, column=col, value=value)
        c.font = Font(name=FONT_NAME, size=size or FONT_SIZE,
                      bold=bold, color=color, italic=italic)
        if fill is not None: c.fill = fill
        if align:  c.alignment = align
        if nf:     c.number_format = nf
        if border: c.border = border
        return c

    def _fill6(row, fill):
        for _c in range(1, 7):
            ws_res.cell(row=row, column=_c).fill = fill

    # ── Acumular ──────────────────────────────────────────────────────────────────
    _bank_d       = defaultdict(lambda: {"count": 0, "total": 0.0})
    _bank_abon_d  = defaultdict(lambda: defaultdict(lambda: {"count": 0, "total": 0.0}))
    _no_cls_d     = defaultdict(lambda: {"count": 0, "total": 0.0})
    _mes_bank_d   = defaultdict(lambda: defaultdict(lambda: {"count": 0, "total": 0.0}))
    _mes_abon_d   = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {"count": 0, "total": 0.0})))
    _mes_no_cls_d = defaultdict(lambda: defaultdict(lambda: {"count": 0, "total": 0.0}))

    for _r in registros:
        _mk2 = (getattr(_r["fecha"],"year",0), getattr(_r["fecha"],"month",0))
        _bn  = _r["banco"]; _mn = _r["monto"]
        _bank_d[_bn]["count"] += 1;        _bank_d[_bn]["total"] += _mn
        _mes_bank_d[_mk2][_bn]["count"] += 1; _mes_bank_d[_mk2][_bn]["total"] += _mn
        _ac = semantic_to_actual.get(_r["col_abono"])
        if _ac is not None:
            _bank_abon_d[_bn][_ac]["count"] += 1; _bank_abon_d[_bn][_ac]["total"] += _mn
            _mes_abon_d[_mk2][_bn][_ac]["count"] += 1; _mes_abon_d[_mk2][_bn][_ac]["total"] += _mn
        else:
            _no_cls_d[_bn]["count"] += 1; _no_cls_d[_bn]["total"] += _mn
            _mes_no_cls_d[_mk2][_bn]["count"] += 1; _mes_no_cls_d[_mk2][_bn]["total"] += _mn

    _meses_sorted = sorted(_mes_bank_d.keys())
    _tot_carg     = sum(v["total"] for v in _bank_d.values())
    _tot_abon_all = sum(sum(ad["total"] for ad in ba.values()) for ba in _bank_abon_d.values())
    _dif_conc     = _tot_carg - _tot_abon_all

    MESES_R = {1:"ENERO",2:"FEBRERO",3:"MARZO",4:"ABRIL",5:"MAYO",6:"JUNIO",
               7:"JULIO",8:"AGOSTO",9:"SEPTIEMBRE",10:"OCTUBRE",11:"NOVIEMBRE",12:"DICIEMBRE"}

    # ── Título (sin fecha) ────────────────────────────────────────────────────────
    ws_res.merge_cells("A1:F1")
    _tc = ws_res.cell(row=1, column=1, value="RESUMEN DE DEPÓSITOS BANCARIOS")
    _tc.font = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
    _tc.fill = F_R_TITLE; _tc.alignment = A_CTR
    ws_res.row_dimensions[1].height = 32

    _row = 3

    # ══ Por mes → por banco → desglose de abonos ══════════════════════════════════
    for _mi, _mk2 in enumerate(_meses_sorted):
        _mfill   = _MES_PAL[_mi % len(_MES_PAL)]
        _mfill_p = PatternFill("solid", fgColor=_mfill)
        _mes_lbl = f"{MESES_R.get(_mk2[1], str(_mk2[1]))} {_mk2[0]}"
        _mes_tot = sum(_mes_bank_d[_mk2][_ci["banco"]]["total"] for _ci in cargos_list)
        _mes_cnt = sum(_mes_bank_d[_mk2][_ci["banco"]]["count"] for _ci in cargos_list)

        # ── Cabecera de mes ────────────────────────────────────────────────────────
        ws_res.merge_cells(f"A{_row}:F{_row}")
        _rsc(_row, 1, f"  📅  {_mes_lbl}", bold=True, color="FFFFFF",
             fill=_mfill_p, align=A_LEFT, border=B_RW, size=12)
        ws_res.row_dimensions[_row].height = 26; _row += 1

        # ── Encabezado de columnas ─────────────────────────────────────────────────
        for _cn2, _lb2 in [(1,"BANCO / TIPO DE ABONO"),(2,"N° CUENTA"),
                            (3,"# MOV"),(4,"TOTAL"),(5,"% BANCO"),(6,"% MES")]:
            _rsc(_row, _cn2, _lb2, bold=True, color="CBD5E1",
                 fill=F_R_HDR, align=A_CTR, border=B_RH, size=8)
        ws_res.row_dimensions[_row].height = 16; _row += 1

        # ── Bancos ────────────────────────────────────────────────────────────────
        for _ci in cargos_list:
            _bnc   = _ci["banco"]
            _bnk_f = F_R_BNK.get(_bnc, F_R_HDR)
            _bd2   = _mes_bank_d[_mk2][_bnc]
            if _bd2["total"] == 0:
                continue
            _pct_m = (_bd2["total"] / _mes_tot * 100) if _mes_tot else 0
            _pct_t = (_bd2["total"] / _tot_carg * 100) if _tot_carg else 0

            # Fila banco
            _rsc(_row,1,f"  {_bnc}",bold=True,color="FFFFFF",fill=_bnk_f,align=A_LEFT,border=B_RW)
            _rsc(_row,2,_ci["cuenta"],bold=False,color="CBD5E1",fill=_bnk_f,align=A_CTR,border=B_RW,size=9,italic=True)
            _rsc(_row,3,_bd2["count"],bold=True,color="FFFFFF",fill=_bnk_f,align=A_CTR,border=B_RW,nf="#,##0")
            _rsc(_row,4,_bd2["total"],bold=True,color="FFFFFF",fill=_bnk_f,align=A_RIGHT,border=B_RW,nf=FMT_NUM)
            _rsc(_row,5,_pct_m/100,bold=True,color="FFFFFF",fill=_bnk_f,align=A_CTR,border=B_RW,nf="0.0%")
            _rsc(_row,6,_pct_t/100,bold=False,color="CBD5E1",fill=_bnk_f,align=A_CTR,border=B_RW,nf="0.0%")
            ws_res.row_dimensions[_row].height = 18; _row += 1

            # Filas de abono detalle
            _abs2  = _mes_abon_d[_mk2].get(_bnc, {})
            _ab_i  = 0
            for _ab2 in abonos_efectivos:
                _ad = _abs2.get(_ab2["col"])
                if not _ad or _ad["total"] == 0:
                    continue
                _fl  = F_R_ODD if _ab_i % 2 == 0 else F_R_EVN
                _pb  = (_ad["total"] / _bd2["total"] * 100) if _bd2["total"] else 0
                _pt  = (_ad["total"] / _mes_tot      * 100) if _mes_tot      else 0
                _rsc(_row,1,f"    {_ab2['nombre']}",color="1E293B",fill=_fl,align=A_LEFT,border=B_R,size=10)
                _rsc(_row,2,_ab2["cuenta"],color="64748B",fill=_fl,align=A_CTR,border=B_R,size=9,italic=True)
                _rsc(_row,3,_ad["count"],color="1E293B",fill=_fl,align=A_CTR,border=B_R,nf="#,##0")
                _rsc(_row,4,_ad["total"],color="1E293B",fill=_fl,align=A_RIGHT,border=B_R,nf=FMT_NUM)
                _rsc(_row,5,_pb/100,color="1E293B",fill=_fl,align=A_CTR,border=B_R,nf="0.0%")
                _rsc(_row,6,_pt/100,color="475569",fill=_fl,align=A_CTR,border=B_R,nf="0.0%")
                ws_res.row_dimensions[_row].height = 16; _row += 1
                _ab_i += 1

            # Sin clasificar
            _nc2 = _mes_no_cls_d[_mk2].get(_bnc)
            if _nc2 and _nc2["total"] > 0:
                _fl  = F_R_ODD if _ab_i % 2 == 0 else F_R_EVN
                _pb  = (_nc2["total"] / _bd2["total"] * 100) if _bd2["total"] else 0
                _pt  = (_nc2["total"] / _mes_tot      * 100) if _mes_tot      else 0
                _rsc(_row,1,"    Sin clasificar",color="DC2626",fill=_fl,align=A_LEFT,border=B_R,italic=True)
                _rsc(_row,2,"—",color="DC2626",fill=_fl,align=A_CTR,border=B_R,size=9)
                _rsc(_row,3,_nc2["count"],color="DC2626",fill=_fl,align=A_CTR,border=B_R,nf="#,##0")
                _rsc(_row,4,_nc2["total"],color="DC2626",fill=_fl,align=A_RIGHT,border=B_R,nf=FMT_NUM)
                _rsc(_row,5,_pb/100,color="DC2626",fill=_fl,align=A_CTR,border=B_R,nf="0.0%")
                _rsc(_row,6,_pt/100,color="DC2626",fill=_fl,align=A_CTR,border=B_R,nf="0.0%")
                ws_res.row_dimensions[_row].height = 16; _row += 1

        # ── Total del mes ──────────────────────────────────────────────────────────
        _pgt = (_mes_tot / _tot_carg * 100) if _tot_carg else 0
        _rsc(_row,1,f"TOTAL  {_mes_lbl}",bold=True,color="FFFFFF",fill=_mfill_p,align=A_LEFT,border=B_RW,size=11)
        _rsc(_row,2,"",fill=_mfill_p,border=B_RW)
        _rsc(_row,3,_mes_cnt,bold=True,color="FFFFFF",fill=_mfill_p,align=A_CTR,border=B_RW,nf="#,##0")
        _rsc(_row,4,_mes_tot,bold=True,color="FFFFFF",fill=_mfill_p,align=A_RIGHT,border=B_RW,nf=FMT_NUM)
        _rsc(_row,5,1.0,bold=True,color="FFFFFF",fill=_mfill_p,align=A_CTR,border=B_RW,nf="0.0%")
        _rsc(_row,6,_pgt/100,bold=True,color="FFFFFF",fill=_mfill_p,align=A_CTR,border=B_RW,nf="0.0%")
        ws_res.row_dimensions[_row].height = 22; _row += 2

    # ── Total global ───────────────────────────────────────────────────────────────
    _grand_cnt = sum(v["count"] for v in _bank_d.values())
    _rsc(_row,1,"TOTAL GENERAL",bold=True,color="FFFFFF",fill=F_R_TOT_G,align=A_LEFT,border=B_RW,size=12)
    _rsc(_row,2,"",fill=F_R_TOT_G,border=B_RW)
    _rsc(_row,3,_grand_cnt,bold=True,color="FFFFFF",fill=F_R_TOT_G,align=A_CTR,border=B_RW,nf="#,##0")
    _rsc(_row,4,_tot_carg,bold=True,color="FFFFFF",fill=F_R_TOT_G,align=A_RIGHT,border=B_RW,nf=FMT_NUM)
    _rsc(_row,5,1.0,bold=True,color="FFFFFF",fill=F_R_TOT_G,align=A_CTR,border=B_RW,nf="0.0%")
    _rsc(_row,6,"",fill=F_R_TOT_G,border=B_RW)
    ws_res.row_dimensions[_row].height = 24; _row += 2

    # ══ Conciliación ══════════════════════════════════════════════════════════════
    ws_res.merge_cells(f"A{_row}:F{_row}")
    _rsc(_row, 1, "CONCILIACIÓN", bold=True, color="FFFFFF",
         fill=PatternFill("solid", fgColor="1E3A8A"),
         align=A_LEFT, border=B_RW, size=11)
    ws_res.row_dimensions[_row].height = 24; _row += 1

    for _lbl_c, _val_c in [
        ("Total Cargos (suma de todos los meses)", _tot_carg),
        ("Total Abonos clasificados",              _tot_abon_all),
    ]:
        _rsc(_row,1,_lbl_c,color="1E293B",fill=F_R_ODD,align=A_LEFT,border=B_R)
        for _c in range(2,6): _rsc(_row,_c,"",fill=F_R_ODD,border=B_R)
        _rsc(_row,4,_val_c,bold=True,color="1E293B",fill=F_R_ODD,align=A_RIGHT,border=B_R,nf=FMT_NUM)
        _rsc(_row,6,"",fill=F_R_ODD,border=B_R); _row += 1

    _diff_fill  = F_R_DIFF_G if abs(_dif_conc) < 0.01 else F_R_DIFF_R
    _diff_label = "CONCILIADO" if abs(_dif_conc) < 0.01 else "DIFERENCIA"
    _rsc(_row,1,"DIFERENCIA",bold=True,color="FFFFFF",fill=_diff_fill,align=A_LEFT,border=B_RW,size=12)
    _rsc(_row,2,"",fill=_diff_fill,border=B_RW)
    _rsc(_row,3,"",fill=_diff_fill,border=B_RW)
    _rsc(_row,4,_dif_conc,bold=True,color="FFFFFF",fill=_diff_fill,align=A_RIGHT,border=B_RW,nf=FMT_NUM,size=12)
    _rsc(_row,5,_diff_label,bold=True,color="FFFFFF",fill=_diff_fill,align=A_CTR,border=B_RW,size=10)
    _rsc(_row,6,"",fill=_diff_fill,border=B_RW)
    ws_res.row_dimensions[_row].height = 26

    for _cn2,_w2 in {1:40.0,2:22.0,3:9.0,4:18.0,5:10.0,6:10.0}.items():
        ws_res.column_dimensions[get_column_letter(_cn2)].width = _w2
    ws_res.row_dimensions[1].height = 32
    ws_res.freeze_panes = "A3"

    # ── Hoja CUENTAS (solo cuando no hay plantilla) ───────────────────────────────
    if plantilla is None:
        wc = wb.create_sheet("CUENTAS")
        fn_th  = fnt(bold=True, color="FFFFFF")
        fn_row = fnt(color="000000")
        F_TH_C = PatternFill("solid", fgColor="4B5563")
        F_TH_A = PatternFill("solid", fgColor="15803D")
        F_ROW1 = PatternFill("solid", fgColor="EFF6FF")
        F_ROW2 = PatternFill("solid", fgColor="F0FDF4")
        A_L  = Alignment(horizontal="left",   vertical="center")
        A_C2 = Alignment(horizontal="center", vertical="center")
        set_cell(wc,1,1,"CARGOS",font=fn_th,fill=F_TH_C,align=A_C2,border=BORDER_H)
        set_cell(wc,1,2,"",      font=fn_th,fill=F_TH_C,align=A_C2,border=BORDER_H)
        set_cell(wc,1,4,"ABONOS",font=fn_th,fill=F_TH_A,align=A_C2,border=BORDER_H)
        set_cell(wc,1,5,"",      font=fn_th,fill=F_TH_A,align=A_C2,border=BORDER_H)
        for _cn2,_lb2,_fl2 in [(1,"N° Cuenta",F_TH_C),(2,"Banco",F_TH_C),
                                 (4,"N° Cuenta",F_TH_A),(5,"Nombre",F_TH_A)]:
            set_cell(wc,2,_cn2,_lb2,font=fn_th,fill=_fl2,align=A_C2,border=BORDER_H)
        for _i2,_ci2 in enumerate(cargos_list,start=3):
            _fl2 = F_ROW1 if _i2%2==0 else F_ROW2
            set_cell(wc,_i2,1,_ci2["cuenta"],font=fn_row,fill=_fl2,align=A_L,border=BORDER)
            set_cell(wc,_i2,2,_ci2["banco"], font=fn_row,fill=_fl2,align=A_L,border=BORDER)
        for _i2,_ab2 in enumerate(abonos_efectivos,start=3):
            _fl2 = F_ROW1 if _i2%2==0 else F_ROW2
            set_cell(wc,_i2,4,_ab2["cuenta"],font=fn_row,fill=_fl2,align=A_L,border=BORDER)
            set_cell(wc,_i2,5,_ab2["nombre"],font=fn_row,fill=_fl2,align=A_L,border=BORDER)
        for _cn2,_w2 in {1:20.0,2:12.0,4:20.0,5:48.0}.items():
            wc.column_dimensions[get_column_letter(_cn2)].width = _w2
        wc.row_dimensions[1].height = 22; wc.row_dimensions[2].height = 22

    buf = BytesIO()
    try:
        import _estilo_excel as _ee; _ee.aplicar(wb)
    except Exception:
        pass
    wb.save(buf)
    return buf.getvalue()
# ─── UI — por banco (tabs independientes) ───────────────────────────────────
import _viewer as _vwr

_BANCOS = [
    {
        "key": "bbva",    "nombre": "BBVA",    "tab_lbl": "🟦  BBVA Bancomer",
        "ico": "🟦", "subtitulo": "102-01-0001-0003",
        "sep_cls": "bk-result-sep-bbva",
    },
    {
        "key": "banorte", "nombre": "BANORTE", "tab_lbl": "🟥  Banorte",
        "ico": "🟥", "subtitulo": "102-01-0001-0001",
        "sep_cls": "bk-result-sep-banorte",
    },
    {
        "key": "inbursa", "nombre": "INBURSA", "tab_lbl": "🟧  Inbursa",
        "ico": "🟧", "subtitulo": "102-01-0001-0002",
        "sep_cls": "bk-result-sep-inbursa",
    },
]

# Inicializar session_state antes de crear los tabs
for _bc in _BANCOS:
    if f"dep_result_{_bc['key']}" not in st.session_state:
        st.session_state[f"dep_result_{_bc['key']}"] = None

_tabs = st.tabs([_bc["tab_lbl"] for _bc in _BANCOS])

for _tab, _bcfg in zip(_tabs, _BANCOS):
    with _tab:
        _k   = _bcfg["key"]
        _bnc = _bcfg["nombre"]
        _ico = _bcfg["ico"]
        _res_key = f"dep_result_{_k}"

        # ── Cabecera del banco ─────────────────────────────────────────────────
        st.markdown(f"""
        <div class="bk-hdr {
            'bk-hdr-bbva'    if _k=='bbva' else
            'bk-hdr-banorte' if _k=='banorte' else
            'bk-hdr-inbursa'
        }">
            <div class="bk-hdr-text">
                <h3>{_ico} &nbsp; {_bnc}</h3>
                <p>Cuenta contable: {_bcfg['subtitulo']} &nbsp;·&nbsp; Estados de cuenta .xlsx</p>
            </div>
        </div>
        """, unsafe_allow_html=True)

        st.write("")
        _c_files, _c_plantilla = st.columns([3, 2])

        with _c_files:
            st.markdown(f"**📂 Estados de cuenta** *(uno o varios meses)*")
            _files = st.file_uploader(
                f"Estado de cuenta {_bnc} (.xlsx)",
                type=["xlsx"], key=f"files_{_k}",
                accept_multiple_files=True,
                label_visibility="collapsed",
            )
            if _files:
                st.success(f"✅ {len(_files)} archivo(s) cargado(s)", icon="📎")

        with _c_plantilla:
            st.markdown("**📋 Plantilla** *(opcional)*")
            _plantilla = st.file_uploader(
                "Plantilla de Depósitos (.xlsx)",
                type=["xlsx", "xlsm"], key=f"plantilla_{_k}",
                label_visibility="collapsed",
            )
            if _plantilla:
                st.success(f"✅ {_plantilla.name}", icon="📋")

        st.write("")
        if st.button(f"⚙️  Generar Póliza {_bnc}", type="primary",
                     disabled=not _files, key=f"btn_{_k}"):
            _todos_ok, _todos_nc = [], []
            _arch_bytes = []
            _total_f = len(_files)
            _prog = st.progress(0)

            for _fi, _f in enumerate(_files):
                _raw = _f.read()
                _arch_bytes.append(_raw)
                with st.spinner(f"{_ico} Leyendo {_bnc} — archivo {_fi+1}/{_total_f}..."):
                    try:
                        _ok_r, _nc_r = leer_banco(BytesIO(_raw), _bnc)
                        for _r in _ok_r:
                            _r["archivo_idx"] = _fi
                        _todos_ok.extend(_ok_r)
                        _todos_nc.extend(_nc_r)
                        st.success(
                            f"{_ico} {_bnc} [{_fi+1}]: **{len(_ok_r)}** depósitos"
                            + (f", {len(_nc_r)} sin clasificar" if _nc_r else "")
                        )
                    except Exception as _ex:
                        st.error(f"Error leyendo {_bnc} [{_fi+1}]: {_ex}")
                _prog.progress((_fi + 1) / max(_total_f, 1))

            if _todos_ok:
                _excel_bytes = generar_excel(_todos_ok, plantilla=_plantilla)

                _fechas_r = [_r["fecha"] for _r in _todos_ok if hasattr(_r["fecha"], "month")]
                if _fechas_r:
                    _fmin, _fmax = min(_fechas_r), max(_fechas_r)
                    _rango = (
                        _fmin.strftime("%Y-%m") if (
                            _fmin.year == _fmax.year and _fmin.month == _fmax.month
                        ) else f"{_fmin.strftime('%Y-%m')} al {_fmax.strftime('%Y-%m')}"
                    )
                else:
                    _rango = datetime.now().strftime("%Y-%m")
                _nombre_arch = f"DEPOSITOS {_bnc} {_rango}.xlsx"

                _marked = []
                for _fi2, _raw2 in enumerate(_arch_bytes):
                    _filas_m = {_r["fila_excel"] for _r in _todos_ok
                                if _r.get("archivo_idx") == _fi2}
                    if _filas_m:
                        _fn2 = _files[_fi2].name if _fi2 < len(_files) else f"{_bnc}_{_fi2+1}.xlsx"
                        _marked.append({
                            "ico":    _ico,
                            "bytes":  marcar_estado_cuenta(_raw2, _filas_m, _bnc),
                            "n":      len(_filas_m),
                            "nombre": _fn2,
                        })

                st.session_state[_res_key] = {
                    "todos_ok":       _todos_ok,
                    "todos_nc":       _todos_nc,
                    "excel_bytes":    _excel_bytes,
                    "nombre_archivo": _nombre_arch,
                    "marked":         _marked,
                }
            else:
                st.session_state[_res_key] = None

        # ── Resultados del banco ───────────────────────────────────────────────
        if st.session_state[_res_key]:
            _res     = st.session_state[_res_key]
            _tok     = _res["todos_ok"]
            _tnc     = _res["todos_nc"]
            _df_ok   = pd.DataFrame(_tok)
            _tot_g   = _df_ok["monto"].sum()

            st.markdown(f'<div class="bk-result-sep {_bcfg["sep_cls"]}"></div>',
                        unsafe_allow_html=True)
            _mc = st.columns(3)
            _mc[0].metric(f"{_ico} {_bnc}", f"${_tot_g:,.2f}", f"{len(_df_ok)} mov.")
            _meses_ok = sorted(_df_ok["fecha"].apply(
                lambda x: x.strftime("%Y-%m") if hasattr(x, "strftime") else "").unique())
            if len(_meses_ok) > 1:
                _mc[1].metric("Meses", str(len(_meses_ok)),
                              f"{_meses_ok[0]} — {_meses_ok[-1]}")
            if _tnc:
                _mc[2].metric("⚠️ Sin clasificar", len(_tnc),
                              "no incluidos en póliza")

            # Vista previa
            _abn = {a["col"]: a["nombre"][:30] for a in ABONOS}
            _prev = []
            for _r in sorted(_tok, key=lambda x: (
                    getattr(x["fecha"], "year", 0),
                    getattr(x["fecha"], "month", 0),
                    x["fecha"])):
                _prev.append({
                    "Fecha":       _r["fecha"].strftime("%d/%m/%Y") if hasattr(_r["fecha"], "strftime") else str(_r["fecha"]),
                    "Abono":       _abn.get(_r["col_abono"], str(_r["col_abono"])),
                    "Monto":       _r["monto"],
                    "Descripción": _r["desc"][:55],
                })
            st.dataframe(
                pd.DataFrame(_prev).style.format({"Monto": "${:,.2f}"}),
                use_container_width=True, height=300,
            )

            if _tnc:
                with st.expander(f"⚠️ Sin clasificar ({len(_tnc)} mov.)"):
                    _df_nc = pd.DataFrame(_tnc)
                    _df_nc["fecha"] = _df_nc["fecha"].apply(
                        lambda x: x.strftime("%d/%m/%Y") if hasattr(x, "strftime") else str(x))
                    st.dataframe(_df_nc.style.format({"monto": "${:,.2f}"}),
                                 use_container_width=True)

            st.download_button(
                label=f"📥 Descargar Póliza {_bnc}",
                data=_res["excel_bytes"],
                file_name=_res["nombre_archivo"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key=f"dl_{_k}",
            )
            _vwr.show(_res["excel_bytes"], filename=_res["nombre_archivo"],
                      key=f"dep_vwr_{_k}")

            if _res["marked"]:
                st.markdown("**🗙️ Estados de cuenta marcados**")
                for _idx2, _info in enumerate(_res["marked"]):
                    st.download_button(
                        label=f"{_info['ico']} {_info['nombre']} — {_info['n']} mov. marcados",
                        data=_info["bytes"],
                        file_name=f"MARCADO_{_bnc}_{_idx2+1}_{datetime.now().strftime('%Y-%m')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_marcado_{_k}_{_idx2}",
                    )
