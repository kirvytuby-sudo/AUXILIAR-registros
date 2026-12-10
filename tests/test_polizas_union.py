import openpyxl, datetime as dt
from io import BytesIO
import polizas_union as pu


def _pol(banco, cta, dia, monto):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "POLIZA"
    ws.append(list(range(8)))
    ws.append([None]*8 + [cta, None, "101-01-0001", None, None])
    ws.append(["TIPO","FECHA","REF","CONC","E","U","N","P", banco, "TOTAL\nCARGOS", "CAJA", "TOTAL\nABONOS", "DIFERENCIA"])
    ws.append(["I", dt.datetime(2026,11,dia), "r", "c", None,None,None,None, monto, f"=SUM(I4:I4)", monto, "=SUM(K4:K4)", "=J4-L4"])
    ws.append([None, None, "TOTALES"])
    b = BytesIO(); wb.save(b); b.seek(0); return b


def test_union():
    data, r = pu.unir([("a", _pol("Banorte", "102-01-0001-0001", 5, 100)), ("b", _pol("BBVA", "102-01-0001-0002", 2, 50))])
    assert r["movimientos"] == 2 and r["total"] == 150
    ws = openpyxl.load_workbook(BytesIO(data))["POLIZA"]
    assert ws["B4"].value.day == 2          # ordenado por fecha
