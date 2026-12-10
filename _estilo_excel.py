"""
_estilo_excel.py — Estilo unificado "azul claro" para todos los Excel que genera la app.

Uso (openpyxl):   _estilo_excel.aplicar(wb)            # justo antes de wb.save(...)
Uso (bytes xlsx): data = _estilo_excel.aplicar_bytes(data)   # para libros hechos con xlsxwriter

Reglas: encabezados oscuros -> azul claro (A9CBF2 / 8DB6E8) con texto marino (0F2A52);
tintes cian/cielo -> azul muy claro; fondos de estado (rojo/verde oscuros) -> pastel;
filas de TOTALES -> fondo rosa suave con línea fucsia. Las fórmulas y datos no se tocan.
"""
import colorsys
from copy import copy
from io import BytesIO

NAVY, BLUE_TXT = "0F2A52", "1E3A8A"
HDR_1, HDR_2 = "A9CBF2", "8DB6E8"
TINT_A, TINT_B, TINT_C = "F3F8FE", "EAF3FD", "DCE9FA"
PINK_BG, PINK_LINE = "FDF2F8", "DB2777"


def _rgb(c):
    """openpyxl Color -> 'RRGGBB' o None si es tema/indexado/sin valor."""
    if c is None or getattr(c, "type", None) != "rgb" or not isinstance(c.rgb, str):
        return None
    v = c.rgb[-6:]
    try:
        int(v, 16)
    except ValueError:
        return None
    return v.upper()


def _hls(hexv):
    r, g, b = (int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    return h * 360, l, s


def _es_claro(hexv):
    return hexv is not None and _hls(hexv)[1] >= 0.70


_PALETA = {"A9CBF2", "8DB6E8", "CFE3FA", "EAF3FD", "F3F8FE", "DCE9FA", "FDF2F8",
           "F9A8D4", "FECACA", "BBF7D0", "DCE8F7", "E4ECF8", "FFFFFF"}


def _mapear_fill(hexv):
    """Devuelve (nuevo_fill, nuevo_font_color|None) o None si no cambia."""
    if hexv in _PALETA:
        return None
    h, l, s = _hls(hexv)
    if hexv in ("FFFFFF", "000000"):
        return None
    if s < 0.12 and l > 0.85:          # grises muy claros: se dejan
        return None
    rojo = h < 20 or h > 335
    verde = 90 <= h <= 170
    if l < 0.45:                        # oscuros
        if rojo and s > 0.25:
            return "FECACA", "7F1D1D"
        if verde and s > 0.25:
            return "BBF7D0", "065F46"
        return (HDR_2 if l < 0.22 else HDR_1), NAVY
    if l < 0.72 and s > 0.35:           # medios saturados (botones/encabezados)
        if rojo:
            return "FECACA", "7F1D1D"
        if verde:
            return "BBF7D0", "065F46"
        if 170 < h < 275:               # cian / cielo / azul / índigo
            return HDR_1, NAVY
        return None
    if 170 <= h <= 235 and l >= 0.72:   # tintes cian/cielo/azul -> azul muy claro
        return (TINT_A if l >= 0.93 else TINT_B if l >= 0.85 else TINT_C), None
    return None


def _color_font(hexv):
    h, l, s = _hls(hexv)
    if l > 0.92 and s < 0.15:           # blanco / casi blanco
        return NAVY
    if 160 <= h <= 235 and s > 0.35 and l > 0.25:   # cian/azul brillante
        return BLUE_TXT
    return None


def aplicar(wb):
    from openpyxl.styles import PatternFill, Font, Border, Side
    cache = {}
    for ws in wb.worksheets:
        try:
            ws.sheet_properties.tabColor = HDR_2
        except Exception:
            pass
        for row in ws.iter_rows():
            for c in row:
                fill = c.fill
                nuevo_font = None
                if fill is not None and fill.fill_type == "solid":
                    f_hex = _rgb(fill.fgColor)
                    if f_hex:
                        m = cache.get(f_hex)
                        if m is None:
                            m = cache[f_hex] = (_mapear_fill(f_hex) or (None, None))
                        if m[0]:
                            c.fill = PatternFill("solid", fgColor=m[0])
                            nuevo_font = m[1]
                        fondo_claro = _es_claro(m[0] or f_hex)
                    else:
                        fondo_claro = True
                else:
                    fondo_claro = True
                fnt = c.font
                if fnt is None:
                    continue
                f_hex = _rgb(fnt.color)
                color = None
                if nuevo_font:
                    color = nuevo_font
                elif f_hex:
                    color = _color_font(f_hex) if fondo_claro else None
                if color and color != f_hex:
                    nf = copy(fnt)
                    nf.color = color
                    c.font = nf
        _marcar_totales(ws, PatternFill, Font, Border, Side)
    return wb


def _marcar_totales(ws, PatternFill, Font, Border, Side):
    """Filas de TOTAL(ES) con valores/fórmulas numéricas: fondo rosa suave + línea fucsia."""
    max_col = ws.max_column
    if ws.max_row > 5000 or max_col > 60:
        return
    linea = Side(style="medium", color=PINK_LINE)
    for r in range(1, ws.max_row + 1):
        etiqueta = None
        nums = 0
        for col in range(1, max_col + 1):
            v = ws.cell(r, col).value
            if isinstance(v, str) and etiqueta is None and v.strip().upper().startswith("TOTAL") and col <= 5:
                etiqueta = col
            elif isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")):
                nums += 1
        if etiqueta is None or nums < 2:
            continue
        activas = [col for col in range(1, max_col + 1)
                   if ws.cell(r, col).value is not None or ws.cell(r, col).fill.fill_type == "solid"]
        for col in range(min(activas), max(activas) + 1):
            c = ws.cell(r, col)
            c.fill = PatternFill("solid", fgColor=PINK_BG)
            nf = copy(c.font)
            nf.color = NAVY
            nf.bold = True
            c.font = nf
            b = c.border
            c.border = Border(left=b.left, right=b.right, top=linea, bottom=b.bottom)


def aplicar_bytes(data: bytes) -> bytes:
    """Aplica el estilo a un .xlsx en bytes (p. ej. generado con xlsxwriter). Si algo falla, devuelve el original."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(data))
        aplicar(wb)
        out = BytesIO()
        wb.save(out)
        return out.getvalue()
    except Exception:
        return data


def instalar_hooks():
    """Aplica el estilo azul claro automáticamente a TODO Excel que guarde la app de escritorio:
    - openpyxl: antes de Workbook.save
    - xlsxwriter: después de Workbook.close (si el destino es una ruta de archivo)
    Un libro con el atributo `_sin_estilo = True` se guarda tal cual."""
    try:
        import openpyxl.workbook.workbook as _owb
        if not getattr(_owb.Workbook, "_estilo_hook", False):
            _orig_save = _owb.Workbook.save

            def _save(self, filename):
                if not getattr(self, "_sin_estilo", False):
                    try:
                        aplicar(self)
                    except Exception:
                        pass
                return _orig_save(self, filename)

            _owb.Workbook.save = _save
            _owb.Workbook._estilo_hook = True
    except Exception:
        pass
    try:
        import xlsxwriter.workbook as _xw
        if not getattr(_xw.Workbook, "_estilo_hook", False):
            _orig_close = _xw.Workbook.close

            def _close(self):
                _orig_close(self)
                ruta = getattr(self, "filename", None)
                if isinstance(ruta, str) and ruta.lower().endswith(".xlsx") and not getattr(self, "_sin_estilo", False):
                    try:
                        from openpyxl import load_workbook
                        wb = load_workbook(ruta)
                        aplicar(wb)
                        _orig_save = load_workbook  # noqa
                        wb.save(ruta)
                    except Exception:
                        pass

            _xw.Workbook.close = _close
            _xw.Workbook._estilo_hook = True
    except Exception:
        pass
