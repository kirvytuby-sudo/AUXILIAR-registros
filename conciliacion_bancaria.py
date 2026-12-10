"""
conciliacion_bancaria.py — Conciliación de estados de cuenta contra el auxiliar contable
(módulo COMPARTIDO: lo usan la página web y la app de escritorio).

Entradas:
  - Auxiliar de cuentas (.xlsx exportado del sistema contable: hoja "Datos", fila de encabezado 'Sucursal | Periodo | ...').
  - Estados de cuenta (.xlsx con hoja 'Movimientos'; columnas Fecha, Descripción, Depósito, Retiro [, Saldo]).
    Si un mes trae las columnas rotuladas CARGO/ABONO (depósito=CARGO, retiro=ABONO) también se entiende.
Salida: Excel de FALTANTES (depósitos y retiros del banco que no están en el auxiliar, y movimientos
del auxiliar que no están en el banco).
"""
import datetime as dt
import itertools
import collections
import re
import unicodedata
from io import BytesIO

import openpyxl

def conciliate(B,A):
    for i,x in enumerate(B): x['id']=i
    for i,x in enumerate(A): x['id']=i
    out={}
    for side in ['dep','ret']:
        bk='dep' if side=='dep' else 'ret'; ak='cargo' if side=='dep' else 'abono'
        bs=[x for x in B if x[bk]>0]; as_=[x for x in A if x[ak]>0]
        ub={x['id'] for x in bs}; ua={x['id'] for x in as_}; links=[]
        bucket=collections.defaultdict(list)
        for b in bs: bucket[round(b[bk]*100)].append(b)
        def take(bl,al,t):
            for i in bl: ub.discard(i)
            for i in al: ua.discard(i)
            links.append((bl,al,t))
        def single(win,tolc,label):
            cands=[]
            for a in as_:
                if a['id'] not in ua: continue
                k=round(a[ak]*100)
                for kk in range(k-tolc,k+tolc+1):
                    for b in bucket.get(kk,()):
                        if b['id'] not in ub: continue
                        d=abs((a['fecha']-b['fecha']).days)
                        if d<=win: cands.append((abs(kk-k),d,a['id'],b['id']))
            cands.sort()
            for _,d,ai,bi in cands:
                if ai in ua and bi in ub: take([bi],[ai],label)
        for win,label in [(0,'Exacto, mismo día'),(3,'Exacto, ±3 días'),(10,'Exacto, ±10 días'),(45,'Exacto, otra fecha (>10 días)')]:
            single(win,0,label)
        single(45,5,'Diferencia de centavos (≤ $0.05)')
        # grupos: varios movimientos de banco = 1 póliza (y viceversa), ventana corta
        def groups(win,maxn):
            byd=collections.defaultdict(list)
            for b in bs:
                if b['id'] in ub: byd[b['fecha'].date()].append(b)
            for a in sorted([x for x in as_ if x['id'] in ua],key=lambda x:x['fecha']):
                pool=[]
                for dd in range(-win,win+1):
                    pool+=[b for b in byd.get((a['fecha']+__import__('datetime').timedelta(days=dd)).date(),[]) if b['id'] in ub]
                pool=sorted(pool,key=lambda b:abs((a['fecha']-b['fecha']).days))[:16]
                found=None
                for n in range(2,maxn+1):
                    for c in itertools.combinations(pool,n):
                        if abs(sum(x[bk] for x in c)-a[ak])<=0.05: found=c;break
                    if found:break
                if found: take([x['id'] for x in found],[a['id']],'Varios movimientos de banco = 1 póliza')
        groups(3,5)
        # un movimiento de banco = varias pólizas
        byda=collections.defaultdict(list)
        for a in as_:
            if a['id'] in ua: byda[a['fecha'].date()].append(a)
        for b in sorted([x for x in bs if x['id'] in ub],key=lambda x:x['fecha']):
            pool=[]
            for dd in range(-3,4):
                pool+=[a for a in byda.get((b['fecha']+__import__('datetime').timedelta(days=dd)).date(),[]) if a['id'] in ua]
            pool=sorted(pool,key=lambda a:abs((a['fecha']-b['fecha']).days))[:16]
            found=None
            for n in range(2,6):
                for c in itertools.combinations(pool,n):
                    if abs(sum(x[ak] for x in c)-b[bk])<=0.05: found=c;break
                if found:break
            if found: take([b['id']],[x['id'] for x in found],'1 movimiento de banco = varias pólizas')
        single(5,100,'Diferencia ≤ $1.00')
        if side=='dep':
            STOP={'SA','DE','CV','LA','EL','LOS','LAS','Y','DEL','SC','AC','SAPI','RL','S','C','V','EN','PARA'}
            def nrm(s):
                s=unicodedata.normalize('NFKD',str(s or '')).encode('ascii','ignore').decode().upper()
                return re.sub(r'[^A-Z0-9 ]',' ',s)
            cands=[]
            for a in as_:
                if a['id'] not in ua: continue
                m=re.search(r'Cliente:(.*)$',a['desc'])
                t=[w for w in nrm(m.group(1) if m else '').split() if w not in STOP and len(w)>2][:2]
                if not t: continue
                for b in bs:
                    if b['id'] in ub and abs((a['fecha']-b['fecha']).days)<=30 and abs(a[ak]-b[bk])<=1100:
                        bd=nrm(b['desc'])
                        if all(w in bd for w in t): cands.append((abs(a[ak]-b[bk]),a['id'],b['id']))
            cands.sort()
            for _,ai,bi in cands:
                if ai in ua and bi in ub: take([bi],[ai],'Mismo cliente, importe con diferencia')
        out[side]=(links,ub,ua)
    return out



# ───────────────────────────── Lectura ─────────────────────────────
def leer_estado_cuenta(origen, nombre=""):
    """origen: ruta o file-like. Devuelve lista de dict(fecha, desc, dep, ret, archivo, fila)."""
    # PDF: se lee con el lector de estados de cuenta de la app (detecta Banorte, BBVA, Inbursa, Banamex, etc.)
    if str(nombre).lower().endswith(".pdf"):
        return _leer_estado_cuenta_pdf(origen, nombre)
    wb = openpyxl.load_workbook(origen, data_only=True, read_only=False)
    ws = wb["Movimientos"] if "Movimientos" in wb.sheetnames else wb.active
    # buscar fila de encabezado (la que contiene 'Fecha')
    fila_h = 2
    for i, r in enumerate(ws.iter_rows(min_row=1, max_row=6, values_only=True), start=1):
        if r and r[0] is not None and str(r[0]).strip().lower() == "fecha":
            fila_h = i
            break
    hdr = [str(c.value).strip().lower() if c.value is not None else "" for c in ws[fila_h]]
    def col(*nombres):
        for n in nombres:
            if n in hdr:
                return hdr.index(n)
        return None
    cd = col("depósito", "deposito", "depositos", "depósitos", "cargo")
    cr = col("retiro", "retiros", "abono")
    if cd is None or cr is None:
        raise ValueError(f"No encontré columnas de Depósito/Retiro en {nombre or 'el archivo'}")
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=fila_h + 1, values_only=True), start=fila_h + 1):
        if r and isinstance(r[0], dt.datetime):
            def num(x):
                try:
                    return float(x or 0)
                except (TypeError, ValueError):
                    return 0.0
            out.append(dict(fecha=r[0], desc=str(r[1] or ""), dep=num(r[cd]), ret=num(r[cr]),
                            archivo=nombre, fila=i))
    wb.close()
    return out


def _leer_estado_cuenta_pdf(origen, nombre=""):
    import os, sys
    import pdfplumber
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import ec_parser
    if isinstance(origen, (bytes, bytearray)):
        origen = BytesIO(origen)
    movs = ec_parser.leer_pdf(origen, pdfplumber, "")
    if not movs:
        raise ValueError(f"No pude extraer movimientos del PDF {nombre or ''} (¿es un PDF escaneado?)")
    out = []
    for i, m in enumerate(movs, start=1):
        f = m[0]
        if not isinstance(f, dt.datetime):
            f = dt.datetime(f.year, f.month, f.day)
        out.append(dict(fecha=f, desc=str(m[1] or ""), dep=float(m[2] or 0), ret=float(m[3] or 0),
                        archivo=nombre, fila=i))
    return out


def leer_auxiliar(origen):
    """Devuelve (movimientos, cuenta, nombre_cuenta, empresa). Cada mov: fecha, tipo, num, desc, cargo, abono."""
    wb = openpyxl.load_workbook(origen, data_only=True)
    ws = wb.active
    empresa = cuenta = ncuenta = ""
    fila_h = None
    for i, r in enumerate(ws.iter_rows(min_row=1, max_row=30, values_only=True), start=1):
        if r and r[0] == "Empresa:":
            empresa = str(r[1] or "")
        if r and r[0] == "Sucursal":
            fila_h = i
            break
    if fila_h is None:
        raise ValueError("No parece un auxiliar de cuentas (no encontré el encabezado 'Sucursal').")
    movs = []
    for i, r in enumerate(ws.iter_rows(min_row=fila_h + 1, values_only=True), start=fila_h + 1):
        if len(r) > 11 and isinstance(r[4], dt.datetime):
            cuenta = cuenta or str(r[5] or ""); ncuenta = ncuenta or str(r[6] or "")
            movs.append(dict(fecha=r[4], per=r[1], tipo=r[2], num=r[3], desc=str(r[8] or r[7] or ""),
                             cargo=float(r[9] or 0), abono=float(r[10] or 0), fila=i))
    wb.close()
    return movs, cuenta, ncuenta, empresa


# ───────────────────────────── Categorías ─────────────────────────────
def categoria(desc, lado):
    u = desc.upper()
    if "COMISION" in u or "I.V.A." in u or u.startswith("IVA") or "SERV BANCA" in u or u.startswith("COM ") or u.startswith("COM."):
        return "Comisiones e IVA bancarios"
    if "DEV.SPEI" in u or "DEVUELTO" in u or "RETORNADO" in u or u.startswith("DEV."):
        return "Devolución / SPEI retornado"
    if "PRESTAMO" in u:
        return "Préstamo"
    if "INTERESES" in u:
        return "Intereses"
    if "INVERSION" in u:
        return "Inversión"
    if "CONTRIBUCION" in u or "IMSS" in u or "IMPUESTO" in u or "PAGO REFERENCIADO" in u:
        return "Impuestos / IMSS"
    if "AMERICAN EXPRESS" in u or "DOMICILIACION" in u:
        return "Domiciliación"
    if "TRASPASO" in u or "CUENTA PROPIA" in u:
        return "Traspaso entre cuentas"
    if "CHQ" in u or "CHEQUE" in u:
        return "Cheque"
    if "VENTAS DEBITO" in u or "VENTAS CREDITO" in u or "TERMINALES" in u:
        return "Ventas con terminal (TPV)"
    if "SPEI RECIBIDO" in u:
        return "SPEI recibido"
    if "SPEI ENVIADO" in u or "ORDEN DE PAGO SPEI" in u or "CUENTA DE TERCERO" in u:
        return "SPEI enviado / pago a terceros" if lado == "ret" else "Depósito de cuenta de terceros"
    if "EFECTIVO" in u:
        return "Depósito en efectivo"
    return "Otros"


# ───────────────────────────── Conciliación ─────────────────────────────
def conciliar(banco, aux):
    """Devuelve dict con resultados; modifica (agrega 'id') en los movimientos."""
    R = conciliate(banco, aux)
    res = dict(
        dep_faltan=[banco[i] for i in sorted(R["dep"][1], key=lambda i: (banco[i]["fecha"], i))],
        ret_faltan=[banco[i] for i in sorted(R["ret"][1], key=lambda i: (banco[i]["fecha"], i))],
        aux_sin_banco=[aux[i] for i in sorted(R["dep"][2] | R["ret"][2], key=lambda i: (aux[i]["fecha"], i))],
        pares=len(R["dep"][0]) + len(R["ret"][0]),
    )
    # el auxiliar puede traer pólizas de cierre ("saldos finales") que no son movimientos reales
    res["aux_sin_banco"] = [a for a in res["aux_sin_banco"] if "saldos finales" not in a["desc"].lower()]
    return res


def generar_excel_faltantes(res, titulo="", incluir_comisiones=True):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter as L
    F = Font(name="Arial", size=10); FB = Font(name="Arial", size=10, bold=True)
    FH = Font(name="Arial", size=10, bold=True, color="0F2A52")
    HF = PatternFill("solid", fgColor="A9CBF2"); TF = PatternFill("solid", fgColor="FDF2F8")
    NUM = "#,##0.00;(#,##0.00);-"; DT = "dd/mm/yyyy"
    thin = Side(style="thin", color="DCE8F7"); BR = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = openpyxl.Workbook(); first = True

    def hoja(nombre, tit, cols, filas, total_col=None):
        nonlocal first
        ws = wb.active if first else wb.create_sheet(); first = False
        ws.title = nombre
        ws["A1"] = tit; ws["A1"].font = Font(name="Arial", size=12, bold=True, color="0F2A52")
        for j, (h, w) in enumerate(cols, 1):
            c = ws.cell(3, j, h); c.font = FH; c.fill = HF; c.border = BR
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[L(j)].width = w
        r = 4
        for fila in filas:
            for j, v in enumerate(fila, 1):
                c = ws.cell(r, j, v); c.font = F; c.border = BR
                if isinstance(v, dt.datetime): c.number_format = DT
                elif isinstance(v, float): c.number_format = NUM
            r += 1
        if total_col and r > 4:
            ws.cell(r, total_col - 1, "TOTAL").font = FB
            for cc in range(1, len(cols) + 1):
                ws.cell(r, cc).fill = TF
            cL = L(total_col)
            c = ws.cell(r, total_col, f"=SUM({cL}4:{cL}{r-1})"); c.number_format = NUM; c.font = FB
        ws.freeze_panes = "A4"
        if r > 4: ws.auto_filter.ref = f"A3:{L(len(cols))}{r-1}"
        return ws

    def filtra(lst, lado):
        return [b for b in lst if incluir_comisiones or categoria(b["desc"], lado) != "Comisiones e IVA bancarios"]

    dep = filtra(res["dep_faltan"], "dep"); ret = filtra(res["ret_faltan"], "ret")
    hoja("Depósitos faltantes", f"Depósitos del banco que faltan en el auxiliar {titulo}".strip(),
         [("Fecha", 12), ("Mes", 12), ("Descripción", 100), ("Depósito", 16), ("Categoría", 34)],
         [[b["fecha"], MESES_ES[b["fecha"].month], b["desc"][:300], float(b["dep"]), categoria(b["desc"], "dep")] for b in dep], 4)
    hoja("Retiros faltantes", f"Retiros del banco que faltan en el auxiliar {titulo}".strip(),
         [("Fecha", 12), ("Mes", 12), ("Descripción", 100), ("Retiro", 16), ("Categoría", 34)],
         [[b["fecha"], MESES_ES[b["fecha"].month], b["desc"][:300], float(b["ret"]), categoria(b["desc"], "ret")] for b in ret], 4)
    hoja("Auxiliar sin banco", f"Movimientos del auxiliar que no están en el estado de cuenta {titulo}".strip(),
         [("Fecha", 12), ("Póliza", 12), ("Descripción", 100), ("Cargo", 16), ("Abono", 16)],
         [[a["fecha"], f"{a['tipo']} {a['num']}", a["desc"], float(a["cargo"]) or None, float(a["abono"]) or None]
          for a in res["aux_sin_banco"]])
    try:
        import _estilo_excel as _ee; _ee.aplicar(wb)
    except Exception:
        pass
    out = BytesIO(); wb.save(out)
    return out.getvalue()


MESES_ES = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio",
            8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}
