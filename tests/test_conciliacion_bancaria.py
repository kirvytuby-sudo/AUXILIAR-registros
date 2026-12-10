import datetime as dt
import conciliacion_bancaria as cb

def _b(d, dep=0, ret=0, desc="X"):
    return dict(fecha=dt.datetime(2026, 1, d), desc=desc, dep=dep, ret=ret, archivo="t", fila=1)

def _a(d, cargo=0, abono=0, desc="P"):
    return dict(fecha=dt.datetime(2026, 1, d), tipo="IA", num=d, desc=desc, cargo=cargo, abono=abono, per=202601, fila=1)

def test_exacto_y_faltantes():
    banco = [_b(1, dep=100), _b(2, dep=250), _b(3, ret=40)]
    aux = [_a(1, cargo=100), _a(5, cargo=999)]
    r = cb.conciliar(banco, aux)
    assert [b["dep"] for b in r["dep_faltan"]] == [250]
    assert [b["ret"] for b in r["ret_faltan"]] == [40]
    assert [a["cargo"] for a in r["aux_sin_banco"]] == [999]

def test_varios_banco_una_poliza():
    banco = [_b(1, dep=60), _b(1, dep=40)]
    r = cb.conciliar(banco, [_a(1, cargo=100)])
    assert r["dep_faltan"] == [] and r["aux_sin_banco"] == []

def test_centavos():
    r = cb.conciliar([_b(1, dep=100.00)], [_a(1, cargo=100.03)])
    assert r["dep_faltan"] == []

def test_poliza_saldos_finales_se_ignora():
    r = cb.conciliar([], [_a(31, cargo=5000, desc="saldos finales 2024")])
    assert r["aux_sin_banco"] == []

def test_categoria():
    assert cb.categoria("COMISION ORDEN DE PAGO SPEI", "ret") == "Comisiones e IVA bancarios"
    assert cb.categoria("DEV.SPEI X", "dep") == "Devolución / SPEI retornado"

def test_excel_se_genera():
    from io import BytesIO; import openpyxl
    r = cb.conciliar([_b(2, dep=250)], [])
    wb = openpyxl.load_workbook(BytesIO(cb.generar_excel_faltantes(r, "t")))
    assert wb.sheetnames == ["Depósitos faltantes", "Retiros faltantes", "Auxiliar sin banco"]
