import openpyxl
from openpyxl.styles import PatternFill, Font
import _estilo_excel as ee

def _wb():
    wb = openpyxl.Workbook(); ws = wb.active
    ws["A1"] = "ENCABEZADO"; ws["A1"].fill = PatternFill("solid", fgColor="0369A1"); ws["A1"].font = Font(color="FFFFFF")
    ws["A2"] = "dato"; ws["B2"] = 100
    ws["A3"] = "TOTAL"; ws["B3"] = "=SUM(B2:B2)"
    return wb

def test_encabezado_azul_claro():
    wb = ee.aplicar(_wb()); c = wb.active["A1"]
    assert c.fill.fgColor.rgb.endswith("A9CBF2") or c.fill.fgColor.rgb.endswith("8DB6E8")
    assert c.font.color.rgb.endswith("0F2A52")

def test_fila_totales_rosa_y_formula_intacta():
    wb = ee.aplicar(_wb()); ws = wb.active
    assert ws["B3"].fill.fgColor.rgb.endswith("FDF2F8")
    assert ws["B3"].value == "=SUM(B2:B2)"
    assert ws["B2"].value == 100

def test_idempotente():
    wb = ee.aplicar(ee.aplicar(_wb())); assert wb.active["A1"].fill.fgColor.rgb.endswith("A9CBF2")

def test_aplicar_bytes_devuelve_xlsx():
    from io import BytesIO
    b = BytesIO(); _wb().save(b)
    out = ee.aplicar_bytes(b.getvalue())
    assert openpyxl.load_workbook(BytesIO(out)).active["A1"].value == "ENCABEZADO"
    assert ee.aplicar_bytes(b"no es un excel") == b"no es un excel"
