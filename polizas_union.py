"""
polizas_union.py — Une varias pólizas de depósitos (una por banco) en UNA sola hoja POLIZA.
Módulo COMPARTIDO (web y escritorio).

Entrada: archivos .xlsx generados por "Depósitos Bancarios" (hoja POLIZA: fila 2 = cuentas, fila 3 = encabezados,
datos desde la fila 4, columnas TOTAL CARGOS / TOTAL ABONOS / DIFERENCIA).
Salida: un .xlsx con una hoja POLIZA ordenada por fecha, una columna de cargo por banco, las cuentas de abono
unidas (mismo número de cuenta = misma columna), totales con fórmulas, filtros y estilo azul claro.
"""
import datetime as dt
from io import BytesIO

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

FIJAS = ["TIPO", "FECHA", "REFERENCIA", "CONCEPTO", "ERROR", "UIDD", "NÚM\nPÓLIZA", "PROCESADO"]
CARGO_INI = 9


def _norm(v):
    return str(v or "").replace("\n", " ").strip().upper()


def leer_poliza(origen, nombre=""):
    """Devuelve dict(cargos=[(clave, cuenta, titulo)], abonos=[...], filas=[...], nombre=...)."""
    wb = openpyxl.load_workbook(origen, data_only=False)
    ws = wb["POLIZA"] if "POLIZA" in wb.sheetnames else wb.active
    hdr = [c.value for c in ws[3]]
    cuentas = [c.value for c in ws[2]]
    col_tc = col_ta = None
    for i, h in enumerate(hdr, start=1):
        t = _norm(h)
        if t.startswith("TOTAL") and "CARGO" in t:
            col_tc = i
        elif t.startswith("TOTAL") and "ABONO" in t:
            col_ta = i
    if not col_tc or not col_ta:
        raise ValueError(f"{nombre or 'El archivo'} no parece una póliza de depósitos (no encontré TOTAL CARGOS / TOTAL ABONOS).")

    def col_def(i):
        cta = str(cuentas[i - 1]).strip() if i - 1 < len(cuentas) and cuentas[i - 1] else ""
        tit = str(hdr[i - 1] or "").strip()
        return (cta or _norm(tit), cta, tit)

    cargos = [col_def(i) + (i,) for i in range(CARGO_INI, col_tc)]
    abonos = [col_def(i) + (i,) for i in range(col_tc + 1, col_ta)]
    filas = []
    for r in range(4, ws.max_row + 1):
        fecha = ws.cell(r, 2).value
        if not isinstance(fecha, (dt.datetime, dt.date)) or str(ws.cell(r, 1).value or "").strip().upper() != "I":
            continue            # salta filas de totales, vacías o ajenas
        if not isinstance(fecha, dt.datetime):
            fecha = dt.datetime(fecha.year, fecha.month, fecha.day)
        def vals(cols):
            d = {}
            for clave, _c, _t, i in cols:
                v = ws.cell(r, i).value
                if isinstance(v, (int, float)) and v:
                    d[clave] = d.get(clave, 0.0) + float(v)
            return d
        filas.append(dict(fecha=fecha, ref=ws.cell(r, 3).value, conc=ws.cell(r, 4).value,
                          cargos=vals(cargos), abonos=vals(abonos), origen=nombre))
    return dict(cargos=[c[:3] for c in cargos], abonos=[a[:3] for a in abonos], filas=filas, nombre=nombre)


def unir(polizas):
    """polizas: lista de (nombre, origen[ruta|file-like]). Devuelve (bytes_xlsx, resumen:dict)."""
    leidas = [leer_poliza(o, n) for n, o in polizas]
    cargos, abonos, orden_c, orden_a = {}, {}, [], []
    for p in leidas:
        for clave, cta, tit in p["cargos"]:
            if clave not in cargos:
                cargos[clave] = (cta, tit); orden_c.append(clave)
        for clave, cta, tit in p["abonos"]:
            if clave not in abonos:
                abonos[clave] = (cta, tit); orden_a.append(clave)
    idx_arch = {p["nombre"]: i for i, p in enumerate(leidas)}
    filas = [f for p in leidas for f in p["filas"]]
    filas.sort(key=lambda f: (f["fecha"], idx_arch.get(f["origen"], 0)))

    n_c, n_a = len(orden_c), len(orden_a)
    col_tc = CARGO_INI + n_c
    ab_ini = col_tc + 1
    col_ta = ab_ini + n_a
    col_dif = col_ta + 1
    pos_c = {k: CARGO_INI + i for i, k in enumerate(orden_c)}
    pos_a = {k: ab_ini + i for i, k in enumerate(orden_a)}

    F = lambda **k: Font(name="Aptos Narrow", size=k.pop("size", 11), **k)
    HF = PatternFill("solid", fgColor="A9CBF2"); HF2 = PatternFill("solid", fgColor="8DB6E8")
    PINK = PatternFill("solid", fgColor="F9A8D4"); TOT = PatternFill("solid", fgColor="FDF2F8")
    ZEB = PatternFill("solid", fgColor="F3F8FE"); NUMBG = PatternFill("solid", fgColor="EAF3FD")
    thin = Side(style="thin", color="DCE8F7"); BR = Border(left=thin, right=thin, top=thin, bottom=thin)
    NUM = "#,##0.00"; DT = "DD/MM/YYYY"

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "POLIZA"
    for c in range(1, col_dif + 1):                       # fila 1: numeración
        x = ws.cell(1, c, c - 1); x.font = F(size=8, color="475569"); x.fill = NUMBG
        x.alignment = Alignment(horizontal="center")
    for c in range(1, col_dif + 1):                       # fila 2: cuentas
        x = ws.cell(2, c); x.fill = PatternFill("solid", fgColor="CFE3FA"); x.border = BR
        x.font = F(size=8, bold=True, color="1E3A8A"); x.alignment = Alignment(horizontal="center", vertical="center")
    for k in orden_c:
        ws.cell(2, pos_c[k], cargos[k][0] or None)
    for k in orden_a:
        ws.cell(2, pos_a[k], abonos[k][0] or None)
    heads = {i + 1: t for i, t in enumerate(FIJAS)}
    for k in orden_c: heads[pos_c[k]] = cargos[k][1]
    heads[col_tc] = "TOTAL\nCARGOS"
    for k in orden_a: heads[pos_a[k]] = abonos[k][1]
    heads[col_ta] = "TOTAL\nABONOS"; heads[col_dif] = "DIFERENCIA"
    for c, t in heads.items():
        x = ws.cell(3, c, t); x.border = BR
        x.fill = PINK if c == col_ta else (HF2 if c in (col_tc, col_dif) or CARGO_INI <= c < col_tc else HF)
        x.font = F(size=9, bold=True, color="500724" if c == col_ta else "0F2A52")
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    r = 4
    for n, f in enumerate(filas):
        fill = ZEB if n % 2 else PatternFill("solid", fgColor="FFFFFF")
        base = {1: "I", 2: f["fecha"], 3: f["ref"], 4: f["conc"]}
        for c in range(1, col_dif + 1):
            x = ws.cell(r, c, base.get(c)); x.fill = fill; x.border = BR; x.font = F(size=10, color="0B1B33")
            x.alignment = Alignment(horizontal="left" if c in (3, 4) else "center" if c < 9 else "right", vertical="center")
        ws.cell(r, 1).font = F(size=10, bold=True, color="1E3A8A"); ws.cell(r, 2).number_format = DT
        for k, v in f["cargos"].items(): ws.cell(r, pos_c[k], v).number_format = NUM
        for k, v in f["abonos"].items(): ws.cell(r, pos_a[k], v).number_format = NUM
        ws.cell(r, col_tc, f"=SUM({L(CARGO_INI)}{r}:{L(col_tc-1)}{r})").number_format = NUM
        ws.cell(r, col_ta, f"=SUM({L(ab_ini)}{r}:{L(col_ta-1)}{r})").number_format = NUM
        d = ws.cell(r, col_dif, f"={L(col_tc)}{r}-{L(col_ta)}{r}")
        d.number_format = '[Red]#,##0.00;[Red]-#,##0.00;"-"'; d.font = F(size=10, bold=True, color="047857")
        r += 1
    ult = r - 1
    if ult >= 4:                                          # fila de totales
        for c in range(1, col_dif + 1):
            x = ws.cell(r, c); x.fill = TOT; x.font = F(size=10, bold=True, color="0F2A52")
            x.border = Border(left=thin, right=thin, bottom=thin, top=Side(style="medium", color="DB2777"))
            x.alignment = Alignment(horizontal="right")
        ws.cell(r, 3, "TOTALES").alignment = Alignment(horizontal="left")
        for c in list(range(CARGO_INI, col_tc + 1)) + list(range(ab_ini, col_ta + 1)):
            ws.cell(r, c, f"=SUM({L(c)}4:{L(c)}{ult})").number_format = NUM
        x = ws.cell(r, col_dif, f"={L(col_tc)}{r}-{L(col_ta)}{r}")
        x.number_format = '[Red]#,##0.00;[Red]-#,##0.00;"-"'; x.font = F(size=10, bold=True, color="047857")
        ws.row_dimensions[r].height = 20
        ws.auto_filter.ref = f"A3:{L(col_dif)}{ult}"
    for c, w in {1: 5, 2: 13, 3: 38, 4: 30, 5: 7, 6: 6, 7: 11, 8: 12}.items(): ws.column_dimensions[L(c)].width = w
    for c in range(CARGO_INI, col_dif + 1): ws.column_dimensions[L(c)].width = 17 if c < col_dif else 13
    for c in list(range(ab_ini, col_ta)): ws.column_dimensions[L(c)].width = 22
    ws.row_dimensions[1].height = 12; ws.row_dimensions[2].height = 22; ws.row_dimensions[3].height = 50
    ws.freeze_panes = "E4"

    avisos = []
    for k in orden_c + orden_a:
        tits = {t for p in leidas for (kk, _c, t) in p["cargos"] + p["abonos"] if kk == k and t}
        if len(tits) > 1:
            avisos.append(f"La cuenta {k} aparece con nombres distintos ({', '.join(sorted(tits))}); se unió en una sola columna.")
    tot_c = {cargos[k][1] or k: round(sum(f["cargos"].get(k, 0) for f in filas), 2) for k in orden_c}
    out = BytesIO(); wb.save(out)
    return out.getvalue(), dict(movimientos=len(filas), cargos=tot_c, avisos=avisos,
                                total=round(sum(tot_c.values()), 2), cuentas_abono=len(orden_a))
