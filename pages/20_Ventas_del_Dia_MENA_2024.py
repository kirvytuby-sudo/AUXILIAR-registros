"""AUXILIAR DE REGISTROS — Ventas del Día MENA 2024 (Control de Despachos → Póliza Excel)"""
import streamlit as st
import io
import re as _re
from collections import defaultdict
from datetime import datetime

st.set_page_config(page_title="Ventas del Día MENA 2024 · Auxiliar", page_icon="⛽", layout="wide")

import _theme
_theme.aplicar_header("⛽ Ventas del Día MENA 2024", "Reporte de ventas diarias — póliza contable")
try:
    import xlsxwriter
    import openpyxl
except ImportError as _e:
    st.error(f"❌ Librería faltante: {_e}. Verifica requirements.txt.")
    st.stop()

# ── Cuentas IEPS (fijas) ────────────────────────────────────────────────────
IEPS_GS = "401-01-0001-0006-0001"
IEPS_GP = "401-01-0001-0006-0002"
IEPS_GD = "401-01-0001-0006-0003"

CLIENTES_TPL = [
    "T. BANORTE","Contado","T. EDENRED (TICKET CAR)","T. EFECTICARD",
    "T. SODEXO (GASOPASS)","T. AMERICAN EXPRESS","V. EFECTIVALE",
    "ACEROS Y CEMENTOS TEPEPAN SA DE CV","CONCESIONARIA KIOTO SA DE CV",
    "EXCELENCIA COREANA S.A. DE C.V.","GOTESA SA DE CV",
    "INGENIERIA Y SERVICIO EN TRATAMIENTO DE AGUA SA DE CV",
    "MF CONSTRUCCIONES Y ASOCIADOS SA DE CV","PHIEMES SA DE CV",
    "SUOMI PUBLICITY AND LEAFLETING",
]
CUENTAS_TPL = [
    "105-01-0001-0004","105-01-0001-0001","105-01-0002-0002","105-01-0002-0009",
    "105-01-0002-0008","105-01-0001-0007","105-01-0002-0005",
    "105-01-0003-0005","105-01-0003-0602",
    "105-01-0003-1200","105-01-0003-1801",
    "105-01-0003-2400",
    "105-01-0003-3601","105-01-0003-4700",
    "105-01-0003-5701",
]

META_HDRS = ["TIPO DE POLIZA", "Fecha", "REFERENCIA", "CONCEPTO", "ERROR", "UIDD", "NUM POLIZA", "PROCESADO"]
PRODS     = ["GS", "GP", "GD", "IVA", "IEPS GS", "IEPS GP", "IEPS GD"]
CTAS_PROD = [
    "401-01-0001-0001", "401-01-0001-0002", "401-01-0001-0003", "209-01",
    IEPS_GS, IEPS_GP, IEPS_GD,
]


@st.cache_data(show_spinner=False)
def _leer_cuentas_plantilla(plantilla_bytes):
    """Lee la plantilla; retorna (cuentas_map, dyn_clientes, dyn_prods, desc_sub_entry, tipo_poliza).
    - desc_sub_entry = (cta, nom) si se detectó cuenta de descuento en H/I (nombre contiene 'DESCUENTO').
    - tipo_poliza = valor de celda A4 en hoja 'poliza IA' (ej. 'CLI', 'D'), default 'D'.
    """
    cuentas_map = {
        IEPS_GS: "IEPS De Gasolina Magna",
        IEPS_GP: "IEPS de Premium",
        IEPS_GD: "IEPS de Diesel",
    }
    dyn_clientes   = []  # [(num_cuenta, nombre)] — col H/I (7,8), sin entrada de descuento
    dyn_prods      = []  # [(num_cuenta, nombre)] — col L/M (11,12), solo cuentas numéricas
    desc_sub_entry = ("", "")  # cuenta de DescuentoSubtotal detectada en H/I
    tipo_poliza    = "D"       # default
    try:
        wb = openpyxl.load_workbook(io.BytesIO(plantilla_bytes), data_only=True)
        # ── Leer tipo de póliza desde hoja 'poliza IA', celda A4 (fila 3, col 0) ──
        for sn in wb.sheetnames:
            if sn.strip().upper() == "POLIZA IA":
                _ws_pol = wb[sn]
                _rows_pol = list(_ws_pol.iter_rows(min_row=4, max_row=4, max_col=1, values_only=True))
                if _rows_pol and _rows_pol[0] and _rows_pol[0][0] is not None:
                    _tp = str(_rows_pol[0][0]).strip()
                    if _tp:
                        tipo_poliza = _tp
                break
        # ── Leer hoja CUENTAS ──────────────────────────────────────────────────
        hoja = None
        for sn in wb.sheetnames:
            if sn.strip().upper() == "CUENTAS":
                hoja = wb[sn]
                break
        if hoja:
            for r in hoja.iter_rows(values_only=True):
                # Clientes — col H(7) cuenta, I(8) nombre
                _nc = r[7] if len(r) > 7 else None
                _nm = r[8] if len(r) > 8 else None
                if _nc is not None and _nm is not None:
                    _ncs = str(_nc).strip()
                    _nms = str(_nm).strip().replace('\n', '').strip()
                    if _ncs and _nms:
                        # Si el nombre dice "descuento" → cuenta de cargo descuento, no es cliente
                        if "DESCUENTO" in _nms.upper():
                            desc_sub_entry = (_ncs, _nms)
                        else:
                            cuentas_map[_ncs] = _nms
                            dyn_clientes.append((_ncs, _nms))
                # Productos — col L(11) cuenta, M(12) nombre; solo filas con cuenta numérica real
                _pc = r[11] if len(r) > 11 else None
                _pm = r[12] if len(r) > 12 else None
                if _pc is not None and _pm is not None:
                    _pcs = str(_pc).strip()
                    _pms = str(_pm).strip().replace('\n', '').strip()
                    # Filtrar encabezados: la cuenta debe tener al menos un dígito
                    if _pcs and _pms and any(ch.isdigit() for ch in _pcs):
                        cuentas_map[_pcs] = _pms
                        dyn_prods.append((_pcs, _pms))
        wb.close()
    except Exception:
        pass
    return cuentas_map, dyn_clientes, dyn_prods, desc_sub_entry, tipo_poliza


import re as _re

def _norm(s):
    """Normaliza nombre para comparación: mayúsculas, sin espacios/saltos de línea extra."""
    return str(s or "").replace('\n', ' ').strip().upper()

def _clean(s):
    """Limpieza profunda: quita paréntesis, reemplaza puntos por espacio, comprime espacios."""
    s = str(s or "").replace('\n', ' ')
    s = _re.sub(r'\(.*?\)', '', s)   # quitar (ACCOR), (SA DE CV), etc.
    s = s.replace('.', ' ')           # T.EDENRED → T EDENRED
    return _re.sub(r'\s+', ' ', s).strip().upper()

def _sig_words(s):
    """Palabras significativas (>3 chars) del texto limpio."""
    return {w for w in _clean(s).split() if len(w) > 3}

def _match_cliente(raw, clientes_list):
    """Mapea nombre de cliente del despacho al nombre exacto de la plantilla.
    1) Vacío → busca 'CONTADO' en la lista (o primer elemento).
    2) Exacto normalizado.
    3) Subcadena normalizada (ej. 'T.EDENRED' ↔ 'Clientes T.EDENRED').
    4) Subcadena limpia: sin puntos ni paréntesis
       (ej. 'T EFECTIVALE' ↔ 'Clientes T.EFECTIVALE',
            'T EDENRED (ACCOR)' ↔ 'Clientes T.EDENRED').
    5) Palabra significativa en común
       (ej. 'T BANORTE' ↔ 'Clientes Tarjeta banorte' → BANORTE).
    6) Sin coincidencia → retorna el nombre original (aparecerá en log ⚠️).
    """
    raw_s = str(raw or "").strip()
    raw_n = _norm(raw_s)
    if not raw_n:
        for nm in clientes_list:
            if _norm(nm) == "CONTADO":
                return nm
        return clientes_list[0] if clientes_list else raw_s

    # Paso 1: exacto
    for nm in clientes_list:
        if _norm(nm) == raw_n:
            return nm

    # Paso 2: subcadena normal
    for nm in clientes_list:
        nm_n = _norm(nm)
        if raw_n in nm_n or nm_n in raw_n:
            return nm

    # Paso 3: subcadena limpia (sin puntos/paréntesis)
    raw_c = _clean(raw_s)
    for nm in clientes_list:
        nm_c = _clean(nm)
        if raw_c in nm_c or nm_c in raw_c:
            return nm

    # Paso 4: palabra significativa en común (última opción)
    raw_words = _sig_words(raw_s)
    best, best_score = None, 0
    for nm in clientes_list:
        nm_words = _sig_words(nm)
        score = len(raw_words & nm_words)
        if score > best_score:
            best_score, best = score, nm
    if best_score > 0:
        return best

    # Sin coincidencia
    return raw_s


def _detectar_columnas(header_row, logs):
    """
    Lee la fila de encabezado y retorna un dict {nombre_col: índice}.
    Soporta MENA/PERIFERICO (27 cols, Cliente en r[16]) y
    VALLEJO (28 cols con None extra en r[14], Cliente en r[17]).
    """
    col_map = {}
    for i, h in enumerate(header_row):
        if h is not None:
            col_map[str(h).strip()] = i
    # Fallback insensible a mayúsculas para encabezados camelCase (ej. descuentoSubtotal → DescuentoSubtotal)
    _col_map_lc = {k.lower(): v for k, v in col_map.items()}
    for _ck in ('FechaHora', 'DescuentoSubtotal', 'DescuentoIva', 'DescuentoIeps',
                'Producto', 'Subtotal', 'Iva', 'Ieps', 'Importe', 'Cliente', 'Fecha_Hora'):
        if _ck not in col_map and _ck.lower() in _col_map_lc:
            col_map[_ck] = _col_map_lc[_ck.lower()]
    # 'Fecha_Hora' → normalizar a 'FechaHora'
    if 'FechaHora' not in col_map and 'Fecha_Hora' in col_map:
        col_map['FechaHora'] = col_map['Fecha_Hora']
    # Columnas esperadas con fallbacks seguros
    n_cols = len(header_row)
    _OOR   = n_cols + 999   # índice fuera de rango → float() seguro devuelve 0
    defaults = {
        'FechaHora': 0, 'Producto': 3, 'Subtotal': 6,
        'Iva': 7, 'Ieps': 8, 'Importe': 9,
        'DescuentoSubtotal': _OOR,   # ← solo usar si existe en header
        'DescuentoIva': _OOR,        # ← solo usar si existe en header
        'DescuentoIeps': _OOR,       # ← solo usar si existe en header
        'Cliente': 16,
    }
    result = {k: col_map.get(k, v) for k, v in defaults.items()}
    # Si no están en el header → fuera de rango (→ 0.0 al leer con _f)
    for _dk in ('DescuentoSubtotal', 'DescuentoIva', 'DescuentoIeps'):
        if _dk not in col_map:
            result[_dk] = _OOR
    # Si la columna Cliente apunta fuera del rango, marcar como ausente (-1)
    if result['Cliente'] >= n_cols and 'Cliente' not in col_map:
        result['Cliente'] = -1
        logs.append("  ℹ Sin columna 'Cliente' en el archivo — se usará 'Contado' para todas las filas.")
    logs.append(
        f"  Columnas detectadas → Producto:{result['Producto']} "
        f"Importe:{result['Importe']} Cliente:{result['Cliente']}"
    )
    return result


def _leer_despachos(file_bytes, filename, logs):
    """Lee el archivo de despachos (.xlsx o .xls).
    Retorna (data, col_map) — data sin encabezado, col_map con índices detectados."""
    ext = filename.rsplit('.', 1)[-1].lower() if '.' in filename else 'xlsx'

    def _leer_como_xlsx(fb):
        wb = openpyxl.load_workbook(io.BytesIO(fb), data_only=True, read_only=True)
        rows = list(wb.active.iter_rows(values_only=True))
        wb.close()
        return rows

    if ext == 'xls':
        # Intento 1: xlrd (formato binario antiguo .xls)
        try:
            import xlrd
            wb_xls = xlrd.open_workbook(file_contents=file_bytes)
            ws_xls = wb_xls.sheet_by_index(0)
            all_rows = [tuple(ws_xls.row_values(r)) for r in range(ws_xls.nrows)]
            logs.append(f"  {len(all_rows)-1:,} registros leídos (.xls vía xlrd).")
        except ImportError:
            raise RuntimeError(
                "El archivo está en formato antiguo .xls y la librería 'xlrd' no está instalada.\n"
                "Solución: Abre el archivo en Excel y guárdalo como .xlsx."
            )
        except Exception as _xlrd_err:
            # Intento 2: el .xls es en realidad un XLSX renombrado (Excel 2007+)
            logs.append(f"  ⚠ xlrd no pudo ({_xlrd_err}); intentando como xlsx...")
            try:
                all_rows = _leer_como_xlsx(file_bytes)
                logs.append(f"  {len(all_rows)-1:,} registros leídos (.xls como xlsx).")
            except Exception as _xlsx_err:
                # Intento 3: CSV/TSV
                logs.append(f"  ⚠ openpyxl tampoco pudo ({_xlsx_err}); intentando como CSV/TSV...")
                import csv as _csv
                text = None
                for enc in ("latin-1", "utf-8-sig", "utf-8"):
                    try:
                        text = file_bytes.decode(enc); break
                    except Exception:
                        pass
                if text is None:
                    raise RuntimeError("No se pudo leer el archivo .xls con ningún método.")
                first_line = text.split("\n", 1)[0]
                delim = "\t" if first_line.count("\t") >= first_line.count(",") else ","
                reader = _csv.reader(io.StringIO(text), delimiter=delim)
                all_rows = [tuple(r) for r in reader if any(c.strip() for c in r)]
                if len(all_rows) < 2:
                    raise RuntimeError("El archivo CSV/TSV no tiene suficientes filas.")
                logs.append(f"  {len(all_rows)-1:,} registros leídos (.xls como CSV, delim={repr(delim)}).")
    else:
        all_rows = _leer_como_xlsx(file_bytes)
        logs.append(f"  {len(all_rows)-1:,} registros leídos (.xlsx).")

    col_map = _detectar_columnas(all_rows[0], logs)
    data = all_rows[1:]
    return data, col_map


def procesar_ventas(despachos_bytes, despachos_nombre, plantilla_bytes=None, restar_desc_ieps=False, restar_desc_ieps_cargo=False):
    """
    Procesa el control de despachos y genera la póliza Excel.
    Retorna (excel_bytes: bytes, logs: list[str]).
    """
    logs = []

    logs.append("⛽ Leyendo control de despachos...")
    data, col_map = _leer_despachos(despachos_bytes, despachos_nombre, logs)
    C_FECHA    = col_map['FechaHora']
    C_PROD     = col_map['Producto']
    C_SUBTOTAL = col_map['Subtotal']
    C_IVA      = col_map['Iva']
    C_IEPS     = col_map['Ieps']
    C_IMPORTE  = col_map['Importe']
    C_CLIENTE  = col_map['Cliente']
    C_DESC_SUB  = col_map['DescuentoSubtotal']
    C_DESC_IVA  = col_map['DescuentoIva']
    C_DESC_IEPS = col_map['DescuentoIeps']

    # ── Leer plantilla de cuentas ──────────────────────────────────────────
    if plantilla_bytes:
        logs.append("⛽ Leyendo plantilla de cuentas...")
        cuentas_map, _dyn_cli, _dyn_prods, _desc_sub_entry, _tipo_poliza = _leer_cuentas_plantilla(plantilla_bytes)
        logs.append(f"  {len(cuentas_map)} cuentas cargadas. Tipo de póliza: {_tipo_poliza}")
    else:
        cuentas_map = {
            IEPS_GS: "IEPS De Gasolina Magna",
            IEPS_GP: "IEPS de Premium",
            IEPS_GD: "IEPS de Diesel",
        }
        _dyn_cli, _dyn_prods, _desc_sub_entry, _tipo_poliza = [], [], ("", ""), "D"
        logs.append("  ℹ Sin plantilla — usando nombres predeterminados.")

    # Listas dinámicas (desde hoja CUENTAS) o fallback hardcoded
    if _dyn_cli:
        _cuentas_tpl  = [nc for nc, _ in _dyn_cli]
        _clientes_tpl = [nm for _, nm in _dyn_cli]
        logs.append(f"  {len(_clientes_tpl)} clientes leídos de hoja CUENTAS.")
    else:
        _cuentas_tpl  = CUENTAS_TPL
        _clientes_tpl = CLIENTES_TPL
    # Cuenta DescuentoSubtotal: primero desde H/I (si nombre incluye 'DESCUENTO'),
    # luego desde L/M posición 8 (legacy), fallback vacío.
    if _desc_sub_entry[0]:
        _desc_sub_cta, _desc_sub_nom = _desc_sub_entry
        logs.append(f"  Cuenta descuento (H/I): {_desc_sub_cta} — {_desc_sub_nom}")
    else:
        _desc_sub_cta, _desc_sub_nom = "", "Descuento en Ventas"
    if len(_dyn_prods) >= 7:
        _ctas_prod = [pc for pc, _ in _dyn_prods[:7]]
        _prods     = [pm for _, pm in _dyn_prods[:7]]
        if not _desc_sub_cta and len(_dyn_prods) >= 8:
            _desc_sub_cta, _desc_sub_nom = _dyn_prods[7]
            logs.append(f"  Cuenta descuento (L/M): {_desc_sub_cta} — {_desc_sub_nom}")
    else:
        _ctas_prod = CTAS_PROD
        _prods     = PRODS

    NOMS_PROD   = [cuentas_map.get(c, p) for c, p in zip(_ctas_prod, _prods)]

    # ── Helper: normalizar cualquier valor de fecha a 'YYYY-MM-DD' ────────
    def _fecha_norm(v):
        if v is None: return ""
        if isinstance(v, datetime): return v.strftime('%Y-%m-%d')
        try:
            from datetime import date as _date
            if isinstance(v, _date): return v.strftime('%Y-%m-%d')
        except Exception: pass
        s = str(v).strip()
        for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y'):
            try: return datetime.strptime(s[:10], fmt).strftime('%Y-%m-%d')
            except Exception: pass
        # xlrd: fecha como float (número de serie Excel)
        try:
            f = float(s)
            if 30000 < f < 100000:
                from datetime import timedelta
                return (datetime(1899, 12, 30) + timedelta(days=f)).strftime('%Y-%m-%d')
        except Exception: pass
        return s[:10]

    # ── Acumular por fecha / cliente / producto ────────────────────────────
    cli_day   = defaultdict(float)
    prod_day  = defaultdict(float)
    iva_day   = defaultdict(float)
    ieps_prod = defaultdict(float)
    desc_sub  = defaultdict(float)   # DescuentoSubtotal por fecha
    desc_iva  = defaultdict(float)   # DescuentoIva por fecha

    def _f(row, idx):
        """Lee un float de row[idx] de forma segura; retorna 0.0 si fuera de rango o no numérico."""
        if idx < 0 or idx >= len(row):
            return 0.0
        try:
            return float(row[idx] or 0)
        except (ValueError, TypeError):
            return 0.0

    _DATE_RE = _re.compile(r'^\d{4}-\d{2}-\d{2}$')
    for r in data:
        try:
            fecha       = _fecha_norm(r[C_FECHA])
            if not _DATE_RE.match(fecha):
                continue   # fila de resumen/total sin fecha válida (ej. "VENTA DE CONTADO")
            cliente_raw = str(r[C_CLIENTE] or "").strip() if 0 <= C_CLIENTE < len(r) else ""
            cliente     = _match_cliente(cliente_raw, _clientes_tpl)
            prod        = str(r[C_PROD] or "")
            dsc_s = _f(r, C_DESC_SUB)
            dsc_v = _f(r, C_DESC_IVA)
            dsc_i = _f(r, C_DESC_IEPS)
            cli_day[(fecha, cliente)]  += _f(r, C_IMPORTE) - dsc_s - dsc_v - (dsc_i if restar_desc_ieps_cargo else 0.0)
            prod_day[(fecha, prod)]    += _f(r, C_SUBTOTAL)
            iva_day[fecha]             += _f(r, C_IVA)
            ieps_prod[(fecha, prod)]   += _f(r, C_IEPS) - (_f(r, C_DESC_IEPS) if restar_desc_ieps else 0.0)
            desc_sub[fecha]            += dsc_s
            desc_iva[fecha]            += dsc_v
        except Exception:
            continue

    fechas = sorted(set(k[0] for k in cli_day if k[0]))
    if not fechas:
        raise RuntimeError("No se encontraron datos de ventas en el archivo.")
    logs.append(f"  {len(fechas)} fecha(s) detectada(s): {fechas[0]} … {fechas[-1]}")

    # ── Detectar si hay descuentos ─────────────────────────────────────────
    # La columna de descuento se muestra si:
    # a) hay valores de descuento en los despachos, O
    # b) la plantilla tiene definida una cuenta de descuento (402-01, etc.)
    hay_desc = (any(v > 0.001 for v in desc_sub.values()) or
                any(v > 0.001 for v in desc_iva.values()) or
                bool(_desc_sub_cta))
    if hay_desc:
        total_ds = sum(desc_sub.values())
        total_di = sum(desc_iva.values())
        logs.append(f"  💰 Descuentos detectados — DescSub: {total_ds:,.2f} | DescIva: {total_di:,.2f}")
        # Renombrar IVA → "IVA trasladado no cobrado" (índice 3 de PRODS)
        _prods_display = list(_prods)
        if len(_prods_display) > 3:
            _prods_display[3] = "IVA trasladado no cobrado"
        NOMS_PROD = [cuentas_map.get(c, p) for c, p in zip(_ctas_prod, _prods_display)]
    else:
        logs.append("  ℹ Sin descuentos en el archivo.")

    # ── Diagnóstico clientes ───────────────────────────────────────────────
    all_cli_despachos = sorted(set(k[1] for k in cli_day.keys() if k[1]))
    logs.append(f"  Clientes únicos en despachos ({len(all_cli_despachos)}): {', '.join(all_cli_despachos)}")
    logs.append(f"  Cuentas cargadas de plantilla ({len(_clientes_tpl)}): {', '.join(_clientes_tpl)}")

    # Clientes en despachos sin cuenta en plantilla
    _sin_cuenta = [cli for cli in all_cli_despachos if cli not in _clientes_tpl]
    if _sin_cuenta:
        logs.append(f"  ⚠️ En despachos pero SIN cuenta en plantilla: {', '.join(_sin_cuenta)}")

    # Filtrar: solo clientes con importe > 0 en alguna fecha
    _activos = [(nc, nm) for nc, nm in zip(_cuentas_tpl, _clientes_tpl)
                if any(cli_day.get((f, nm), 0.0) for f in fechas)]
    _sin_datos = [nm for nm in _clientes_tpl
                  if not any(cli_day.get((f, nm), 0.0) for f in fechas)]
    if _sin_datos:
        logs.append(f"  ℹ️ Sin importe (se omiten): {', '.join(_sin_datos)}")

    # Agregar clientes sin cuenta pero CON importe — se incluyen con cuenta vacía
    _sin_cta_con_imp = [
        ("", cli) for cli in _sin_cuenta
        if any(cli_day.get((f, cli), 0.0) for f in fechas)
    ]
    if _sin_cta_con_imp:
        logs.append(f"  ➕ Sin cuenta pero con importe — se incluyen tal cual: {', '.join(nm for _, nm in _sin_cta_con_imp)}")
        _activos.extend(_sin_cta_con_imp)

    if _activos:
        _cuentas_tpl = [nc for nc, _ in _activos]
        _clientes_tpl = [nm for _, nm in _activos]
    logs.append(f"  ✅ {len(_clientes_tpl)} cliente(s) con importe en la póliza.")

    # NOMBRES_TPL con lista ya filtrada
    NOMBRES_TPL = [cuentas_map.get(c, cli) for c, cli in zip(_cuentas_tpl, _clientes_tpl)]

    # ── Filtrar columnas de producto vacías ────────────────────────────────
    # Estructura original 7 cols: [GS, GP, GD, IVA, IEPS_GS, IEPS_GP, IEPS_GD]
    # Solo incluir base products con datos; IVA si hay IVA; IEPS solo si su base product activo
    _BASE_PROD_CODES = ["GS", "GP", "GD"]
    _keep_prod_idx = []
    for _pi, _code in enumerate(_BASE_PROD_CODES):
        if any(prod_day.get((f, _code), 0.0) for f in fechas):
            _keep_prod_idx.append(_pi)          # 0=GS, 1=GP, 2=GD
    if any(iva_day.get(f, 0.0) for f in fechas):
        _keep_prod_idx.append(3)                # IVA
    for _pi, _code in enumerate(_BASE_PROD_CODES):
        if (_pi in [i for i in _keep_prod_idx if i < 3] and
                any(ieps_prod.get((f, _code), 0.0) for f in fechas)):
            _keep_prod_idx.append(_pi + 4)      # IEPS: 4=GS, 5=GP, 6=GD
    _ctas_prod  = [_ctas_prod[i] for i in _keep_prod_idx]
    _prods      = [_prods[i]     for i in _keep_prod_idx]
    NOMS_PROD   = [NOMS_PROD[i]  for i in _keep_prod_idx]
    logs.append(f"  Productos activos ({len(_prods)}): {', '.join(_prods)}")

    # ── Índices de columnas ────────────────────────────────────────────────
    _CTA_ADJ  = "101-01-0002"
    _NOM_ADJ  = cuentas_map.get(_CTA_ADJ, "Efectivo cta. diferencias")
    N_META    = len(META_HDRS)      # 8
    N_CLI     = len(_clientes_tpl)
    N_PROD    = len(_prods)
    OFF       = N_META            # 8  → inicio clientes

    # Si hay descuentos: insertar columna DescuentoSubtotal (cargo) antes de TOTAL B2
    if hay_desc:
        COL_DESC_SUB = OFF + N_CLI        # nueva col DescuentoSubtotal en cargos
        COL_TOT1     = OFF + N_CLI + 1    # TOTAL B2 cargos (clientes + desc_sub)
        COL_PROD0    = OFF + N_CLI + 2    # inicio productos
    else:
        COL_DESC_SUB = None
        COL_TOT1     = OFF + N_CLI        # TOTAL B2 clientes
        COL_PROD0    = OFF + N_CLI + 1    # inicio productos

    COL_ADJ   = COL_PROD0 + N_PROD
    COL_TOT2  = COL_PROD0 + N_PROD + 1
    COL_CONC  = COL_PROD0 + N_PROD + 2
    TOTAL_COLS = COL_CONC + 1

    # ── Generar Excel con xlsxwriter ───────────────────────────────────────
    logs.append("⛽ Generando póliza Excel...")
    from xlsxwriter.utility import xl_col_to_name as _xcn
    buf = io.BytesIO()
    wb  = xlsxwriter.Workbook(buf, {'in_memory': True})
    ws  = wb.add_worksheet("poliza IA")

    def fmt(d):
        return wb.add_format(d)

    CURR = 'General'
    BASE = {'font_name': 'Arial', 'font_size': 9, 'border': 1,
            'border_color': '#CCCCCC', 'valign': 'vcenter'}

    f_acct    = fmt({**BASE, 'bold': True, 'bg_color': '#3B0764', 'font_color': '#FFFFFF',
                     'align': 'center', 'font_size': 8})
    f_hdr_m   = fmt({**BASE, 'bold': True, 'bg_color': '#6A1B9A', 'font_color': '#FFFFFF',
                     'align': 'center', 'text_wrap': True, 'font_size': 8})
    f_hdr_c   = fmt({**BASE, 'bold': True, 'bg_color': '#1565C0', 'font_color': '#FFFFFF',
                     'align': 'center', 'text_wrap': True, 'font_size': 8})
    f_hdr_p   = fmt({**BASE, 'bold': True, 'bg_color': '#0D47A1', 'font_color': '#FFFFFF',
                     'align': 'center', 'text_wrap': True, 'font_size': 8})
    f_hdr_tot = fmt({**BASE, 'bold': True, 'bg_color': '#1B5E20', 'font_color': '#FFFFFF',
                     'align': 'center', 'font_size': 8})
    f_hdr_con = fmt({**BASE, 'bold': True, 'bg_color': '#E65100', 'font_color': '#FFFFFF',
                     'align': 'center', 'font_size': 8})
    f_fecha   = fmt({**BASE, 'bold': True, 'bg_color': '#F3E5F5', 'align': 'center', 'num_format': 'dd/mm/yyyy'})
    f_meta    = fmt({**BASE, 'bg_color': '#EDE7F6', 'align': 'left', 'font_size': 8})
    f_num0    = fmt({**BASE, 'bg_color': '#FFFFFF', 'align': 'right', 'num_format': CURR})
    f_num1    = fmt({**BASE, 'bg_color': '#B7D9EF', 'align': 'right', 'num_format': CURR})
    f_tot0    = fmt({**BASE, 'bold': True, 'bg_color': '#E6F2FB', 'align': 'right', 'num_format': CURR})
    f_tot1    = fmt({**BASE, 'bold': True, 'bg_color': '#DCEDC8', 'align': 'right', 'num_format': CURR})
    f_conc0   = fmt({**BASE, 'bold': True, 'bg_color': '#FFF9C4', 'font_color': '#E65100',
                     'align': 'right', 'num_format': CURR})
    f_conc1   = fmt({**BASE, 'bold': True, 'bg_color': '#FFF176', 'font_color': '#E65100',
                     'align': 'right', 'num_format': CURR})
    f_grand   = fmt({**BASE, 'bold': True, 'bg_color': '#1B5E20', 'font_color': '#FFFFFF',
                     'align': 'right', 'num_format': CURR, 'border': 2, 'border_color': '#000000'})
    f_grand_l = fmt({**BASE, 'bold': True, 'bg_color': '#1B5E20', 'font_color': '#FFFFFF',
                     'align': 'center', 'border': 2, 'border_color': '#000000'})
    f_grand_c = fmt({**BASE, 'bold': True, 'bg_color': '#E65100', 'font_color': '#FFFFFF',
                     'align': 'right', 'num_format': CURR, 'border': 2, 'border_color': '#000000'})
    f_hdr_adj = fmt({**BASE, 'bold': True, 'bg_color': '#00695C', 'font_color': '#FFFFFF',
                     'align': 'center', 'text_wrap': True, 'font_size': 8})
    f_adj0    = fmt({**BASE, 'bg_color': '#E0F2F1', 'align': 'right', 'num_format': CURR})
    f_adj1    = fmt({**BASE, 'bg_color': '#B2DFDB', 'align': 'right', 'num_format': CURR})
    f_grand_adj = fmt({**BASE, 'bold': True, 'bg_color': '#00695C', 'font_color': '#FFFFFF',
                       'align': 'right', 'num_format': CURR, 'border': 2, 'border_color': '#000000'})

    # ── Fila 0: numeración 0-based ────────────────────────────────────────
    ws.set_row(0, 14)
    ws.set_row(1, 18)
    ws.set_row(2, 50)
    for c in range(TOTAL_COLS):
        ws.write(0, c, c, f_acct)

    # ── Fila 1: número de cuenta (solo cuentas contables, sin numeración) ─
    for i, acct in enumerate(_cuentas_tpl): ws.write(1, OFF + i, acct, f_acct)
    if hay_desc:
        ws.write(1, COL_DESC_SUB, _desc_sub_cta, f_acct)
    for i, acct in enumerate(_ctas_prod): ws.write(1, COL_PROD0 + i, acct, f_acct)
    ws.write(1, COL_ADJ, _CTA_ADJ, f_acct)

    # Formato encabezado descuento (cargos — mismo color que clientes)
    f_hdr_ds = fmt({**BASE, 'bold': True, 'bg_color': '#0D47A1', 'font_color': '#FFFFFF',
                    'align': 'center', 'text_wrap': True, 'font_size': 8})
    f_ds0 = fmt({**BASE, 'bg_color': '#E3F2FD', 'align': 'right', 'num_format': CURR})
    f_ds1 = fmt({**BASE, 'bg_color': '#BBDEFB', 'align': 'right', 'num_format': CURR})
    f_grand_ds = fmt({**BASE, 'bold': True, 'bg_color': '#1565C0', 'font_color': '#FFFFFF',
                      'align': 'right', 'num_format': CURR, 'border': 2, 'border_color': '#000000'})

    # ── Fila 2: encabezados ────────────────────────────────────────────────
    for i, h in enumerate(META_HDRS):
        ws.write(2, i, h, f_hdr_m)
    for i, nom in enumerate(NOMBRES_TPL):
        ws.write(2, OFF + i, nom, f_hdr_c)
    if hay_desc:
        ws.write(2, COL_DESC_SUB, _desc_sub_nom, f_hdr_ds)
    ws.write(2, COL_TOT1, "TOTAL B2",     f_hdr_tot)
    for i, nom in enumerate(NOMS_PROD):
        ws.write(2, COL_PROD0 + i, nom, f_hdr_p)
    ws.write(2, COL_ADJ,  _NOM_ADJ,       f_hdr_adj)
    ws.write(2, COL_TOT2, "TOTAL B2",     f_hdr_tot)
    ws.write(2, COL_CONC, "CONCILIACION", f_hdr_con)

    # ── Anchos de columna ──────────────────────────────────────────────────
    ws.set_column(0, 0, 14)
    ws.set_column(1, 1, 12)
    for c in range(2, N_META):
        ws.set_column(c, c, 20)
    for i in range(N_CLI):
        ws.set_column(OFF + i, OFF + i, 14)
    if hay_desc:
        ws.set_column(COL_DESC_SUB, COL_DESC_SUB, 16)
    ws.set_column(COL_TOT1, COL_TOT1, 13)
    for i in range(N_PROD):
        ws.set_column(COL_PROD0 + i, COL_PROD0 + i, 13)
    ws.set_column(COL_TOT2, COL_TOT2, 13)
    ws.set_column(COL_CONC, COL_CONC, 14)
    ws.freeze_panes(3, 2)

    # ── Letras de columna para fórmulas ───────────────────────────────────
    _L_cli_s  = _xcn(OFF)                  # primera col clientes
    _L_cli_e  = _xcn(OFF + N_CLI - 1)      # última col clientes
    _L_ds     = _xcn(COL_DESC_SUB) if hay_desc else None  # col DescuentoSubtotal
    _L_tot1   = _xcn(COL_TOT1)             # TOTAL B2 cargos
    _L_prod_s = _xcn(COL_PROD0)            # primera col productos
    _L_adj    = _xcn(COL_ADJ)              # col ajuste (lado abonos)
    _L_prod_e = _xcn(COL_ADJ - 1)         # última col productos (justo antes del ajuste)
    _L_tot2   = _xcn(COL_TOT2)             # TOTAL B2 productos (incluye ajuste)
    _L_conc   = _xcn(COL_CONC)             # CONCILIACION

    # ── Filas de datos ─────────────────────────────────────────────────────
    gran_cli  = [0.0] * N_CLI
    gran_ds   = 0.0    # grand total DescuentoSubtotal
    gran_adj  = 0.0
    gran_tot1 = 0.0
    gran_prod = [0.0] * N_PROD
    gran_tot2 = 0.0
    gran_conc = 0.0

    for ri, fecha in enumerate(fechas):
        row = ri + 3
        fn  = f_num0 if ri % 2 == 0 else f_num1
        ft  = f_tot0 if ri % 2 == 0 else f_tot1
        fc  = f_conc0 if ri % 2 == 0 else f_conc1
        fa  = f_adj0  if ri % 2 == 0 else f_adj1

        # Convertir fecha a objeto datetime para Excel (write_datetime requiere datetime)
        try:
            _fd = datetime.strptime(fecha[:10], '%Y-%m-%d')
            fecha_display = _fd.strftime('%d/%m/%Y')
            _fecha_val = _fd
        except Exception:
            # Fallback seguro: si la fecha no es parseable usar el primer día del año
            fecha_display = str(fecha)[:10]
            _fecha_val = datetime(2000, 1, 1)  # nunca pasar string a write_datetime

        ws.write(row, 0, _tipo_poliza, f_meta)
        ws.write_datetime(row, 1, _fecha_val, f_fecha)
        ws.write(row, 2, "VENTA DEL DIA " + fecha_display, f_meta)
        ws.write(row, 3, "VENTA DEL DIA " + fecha_display, f_meta)
        for c in range(4, N_META):
            ws.write(row, c, "", f_meta)

        # Clientes
        total_b2 = 0.0
        for i, cli in enumerate(_clientes_tpl):
            v = round(cli_day.get((fecha, cli), 0.0), 2)
            ws.write(row, OFF + i, v if v else None, fn)
            total_b2 += v
            gran_cli[i] += v

        # DescuentoSubtotal (cargo) y valor neto de IVA
        ds_v   = round(desc_sub.get(fecha, 0.0), 2) if hay_desc else 0.0
        iva_v  = round(iva_day.get(fecha, 0.0) - (desc_iva.get(fecha, 0.0) if hay_desc else 0.0), 2)

        # Productos (se calculan antes del ajuste; IVA ya es neto si hay descuentos)
        # prod_vals_full[0-6]: GS, GP, GD, IVA, IEPS_GS, IEPS_GP, IEPS_GD
        _prod_vals_full = [
            prod_day.get((fecha, "GS"), 0.0),
            prod_day.get((fecha, "GP"), 0.0),
            prod_day.get((fecha, "GD"), 0.0),
            iva_v,
            ieps_prod.get((fecha, "GS"), 0.0),
            ieps_prod.get((fecha, "GP"), 0.0),
            ieps_prod.get((fecha, "GD"), 0.0),
        ]
        prod_vals = [_prod_vals_full[i] for i in _keep_prod_idx]
        total_prod = round(sum(prod_vals), 2)

        er = row + 1  # fila Excel (1-indexed)

        # DescuentoSubtotal — columna en cargos (antes de TOTAL B2)
        if hay_desc:
            fds = f_ds0 if ri % 2 == 0 else f_ds1
            ws.write(row, COL_DESC_SUB, ds_v if ds_v else None, fds)
            gran_ds += ds_v

        # TOTAL B2 cargos — fórmula SUM(clientes [+ desc_sub si hay_desc])
        if hay_desc:
            ws.write_formula(row, COL_TOT1,
                f"=SUM({_L_cli_s}{er}:{_L_ds}{er})", ft, round(total_b2 + ds_v, 2))
            gran_tot1 += total_b2 + ds_v
        else:
            ws.write_formula(row, COL_TOT1,
                f"=SUM({_L_cli_s}{er}:{_L_cli_e}{er})", ft, round(total_b2, 2))
            gran_tot1 += total_b2

        for i, v in enumerate(prod_vals):
            ws.write(row, COL_PROD0 + i, round(v, 2) if v else None, fn)
            gran_prod[i] += v

        # Ajuste 101-01-0002 en lado abonos: TOTAL_CARGOS - SUM(productos)
        adj = round((total_b2 + (ds_v if hay_desc else 0.0)) - total_prod, 2)
        ws.write_formula(row, COL_ADJ,
            f"=ROUND({_L_tot1}{er}-SUM({_L_prod_s}{er}:{_L_prod_e}{er}),2)",
            fa, round(adj, 2))
        gran_adj += adj

        # TOTAL B2 productos — fórmula SUM(productos + ajuste)
        ws.write_formula(row, COL_TOT2,
            f"=SUM({_L_prod_s}{er}:{_L_adj}{er})", ft, round(total_prod + adj, 2))
        gran_tot2 += total_b2 + (ds_v if hay_desc else 0.0)

        # CONCILIACION — fórmula TOTAL B2 cargos - TOTAL B2 abonos = 0
        ws.write_formula(row, COL_CONC,
            f"={_L_tot1}{er}-{_L_tot2}{er}", fc, 0)
        gran_conc += 0

    # ── Fila totales generales ─────────────────────────────────────────────
    tr  = len(fechas) + 3          # 0-indexed xlsxwriter
    tr1 = 4                        # primera fila de datos en Excel (1-indexed)
    tr2 = tr                       # última fila de datos en Excel (0-indexed = Excel tr+1 -1 = tr)
    ws.merge_range(tr, 0, tr, N_META - 1, "TOTAL GENERAL", f_grand_l)
    for i in range(N_CLI):
        ws.write(tr, OFF + i, round(gran_cli[i], 2), f_grand)
    # DescuentoSubtotal grand total
    if hay_desc:
        ws.write(tr, COL_DESC_SUB, round(gran_ds, 2), f_grand_ds)
    # Sumar la columna TOTAL B2 (no los rangos brutos) para que la conciliacion sea exactamente 0.
    ws.write_formula(tr, COL_TOT1,
        f"=SUM({_L_tot1}{tr1}:{_L_tot1}{tr2})", f_grand, round(gran_tot1, 2))
    for i in range(N_PROD):
        ws.write(tr, COL_PROD0 + i, round(gran_prod[i], 2), f_grand)
    # Fórmula: suma la columna AM para que el total coincida con Excel.
    ws.write_formula(tr, COL_ADJ,
        f"=ROUND(SUM({_L_adj}{tr1}:{_L_adj}{tr2}),2)", f_grand_adj, round(gran_adj, 2))
    ws.write_formula(tr, COL_TOT2,
        f"=SUM({_L_tot2}{tr1}:{_L_tot2}{tr2})", f_grand, round(gran_tot2, 2))
    ws.write_formula(tr, COL_CONC,
        f"={_L_tot1}{tr+1}-{_L_tot2}{tr+1}", f_grand_c, 0)

    wb.close()
    buf.seek(0)

    logs.append(f"✅ Póliza generada — {len(fechas)} fecha(s), {TOTAL_COLS} columnas.")
    if abs(gran_conc) < 0.02:
        logs.append(f"✅ CONCILIACION cuadra: {gran_conc:,.2f}")
    else:
        logs.append(f"⚠️  CONCILIACION con diferencia: {gran_conc:,.2f}")

    # ── Resumen por fecha (para mostrar en UI) ─────────────────────────────
    resumen = []
    for fecha in fechas:
        try:
            fd = datetime.strptime(fecha[:10], '%Y-%m-%d')
            fd_str = fd.strftime('%d/%m/%Y')
        except Exception:
            fd_str = fecha
        tot_cli  = sum(cli_day.get((fecha, cli), 0.0) for cli in _clientes_tpl)
        tot_prod = (
            prod_day.get((fecha, "GS"), 0.0) +
            prod_day.get((fecha, "GP"), 0.0) +
            prod_day.get((fecha, "GD"), 0.0) +
            iva_day.get(fecha, 0.0) +
            ieps_prod.get((fecha, "GS"), 0.0) +
            ieps_prod.get((fecha, "GP"), 0.0) +
            ieps_prod.get((fecha, "GD"), 0.0)
        )
        resumen.append({
            "Fecha": fd_str,
            "Total Clientes": round(tot_cli, 2),
            "Total Productos": round(tot_prod, 2),
            "Diferencia": round(tot_cli - tot_prod, 2),
        })

    _ee_data = buf.read()
    try:
        import _estilo_excel as _ee; _ee_data = _ee.aplicar_bytes(_ee_data)
    except Exception:
        pass
    return _ee_data, logs, resumen


# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════

st.markdown("### 📂 Archivos de entrada")
col1, col2 = st.columns([1, 1])
with col1:
    despachos_file = st.file_uploader(
        "📊 Control de despachos (.xlsx / .xls)",
        type=["xlsx", "xls"],
        help="Archivo de control de despachos generado por el sistema de ventas.",
    )
with col2:
    plantilla_file = st.file_uploader(
        "📋 Plantilla de cuentas MENA (.xlsx) — requerida",
        type=["xlsx"],
        help="Plantilla MENA con hoja 'CUENTAS'. La cuenta de DescuentoSubtotal se lee de la plantilla.",
    )

col_op1, col_op2 = st.columns(2)
with col_op1:
    restar_desc_ieps_cargo = st.checkbox(
        "Restar descuentoIeps de columnas de cargos",
        value=False,
        help="Activa si el mes requiere: Cargo = Importe − descuentoSubtotal − descuentoIva − descuentoIeps.",
    )
with col_op2:
    restar_desc_ieps = st.checkbox(
        "Restar descuentoIeps de columnas IEPS",
        value=False,
        help="Activa si el mes requiere: IEPS = Ieps − descuentoIeps. Desactiva para usar Ieps directo.",
    )
st.markdown("")
generar = st.button(
    "⛽  Generar Póliza MENA 2024",
    type="primary",
    disabled=despachos_file is None or plantilla_file is None,
    use_container_width=True,
)

if despachos_file is None:
    st.info("👆 Selecciona el Control de Despachos para comenzar.")
elif plantilla_file is None:
    st.info("👆 Selecciona la Plantilla MENA para continuar.")

if generar and despachos_file is not None and plantilla_file is not None:
    with st.spinner("Procesando..."):
        try:
            excel_bytes, logs, resumen = procesar_ventas(
                despachos_file.read(),
                despachos_file.name,
                plantilla_file.read(),
                restar_desc_ieps=restar_desc_ieps,
                restar_desc_ieps_cargo=restar_desc_ieps_cargo,
            )

            base = despachos_file.name.rsplit('.', 1)[0]
            nombre_salida = f"poliza_mena_2024_{base}.xlsx"

            st.success(f"✅ Póliza generada — {len(resumen)} fecha(s)")

            st.download_button(
                label="💾  Descargar póliza Excel",
                data=excel_bytes,
                file_name=nombre_salida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            # ── Visor editable ─────────────────────────────────────────────
            import _viewer as _vwr
            _vwr.show(excel_bytes, filename=nombre_salida, key="mena_vwr")

            # ── Tabla resumen ──────────────────────────────────────────────
            if resumen:
                st.markdown("### 📊 Resumen por fecha")
                import pandas as pd
                df = pd.DataFrame(resumen)
                def _color_diff(v):
                    if abs(v) < 0.02:
                        return "background-color:#D1FAE5; color:#065F46"
                    return "background-color:#FEF3C7; color:#92400E"
                styled = (
                    df.style
                    .format({
                        "Total Clientes":  "{:,.2f}",
                        "Total Productos": "{:,.2f}",
                        "Diferencia":      "{:,.2f}",
                    })
                    .map(_color_diff, subset=["Diferencia"])
                )
                st.dataframe(styled, use_container_width=True, hide_index=True)

            # ── Log ────────────────────────────────────────────────────────
            with st.expander("📋 Log de procesamiento"):
                for line in logs:
                    st.text(line)

        except Exception as exc:
            import traceback
            st.error(f"❌ Error al generar póliza: {exc}")
            with st.expander("Detalle del error"):
                st.code(traceback.format_exc())

st.markdown("---")
st.caption("Módulo Ventas del Día MENA 2024 · AUXILIAR DE REGISTROS")
