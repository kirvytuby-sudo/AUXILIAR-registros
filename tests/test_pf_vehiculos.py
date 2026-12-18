import sys, pathlib, tempfile, os
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_app"))
import calc_impuestos_pf as c


def _xml(i, mes, sub, desc, clave, fp="03"):
    iva = round(sub * .16, 2)
    return f'''<?xml version="1.0" encoding="UTF-8"?>
<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital" Version="4.0" Serie="A" Folio="{i}" Fecha="2026-{mes:02d}-10T10:00:00" SubTotal="{sub}" Total="{sub+iva}" TipoDeComprobante="I" MetodoPago="PUE" FormaPago="{fp}">
<cfdi:Emisor Rfc="AAA010101AAA" Nombre="AGENCIA SA"/><cfdi:Receptor Rfc="GOFC7909293X6" Nombre="C"/>
<cfdi:Conceptos><cfdi:Concepto ClaveProdServ="{clave}" Descripcion="{desc}" Importe="{sub}"/></cfdi:Conceptos>
<cfdi:Impuestos TotalImpuestosTrasladados="{iva}"><cfdi:Traslados><cfdi:Traslado Impuesto="002" Importe="{iva}"/></cfdi:Traslados></cfdi:Impuestos>
<cfdi:Complemento><tfd:TimbreFiscalDigital UUID="00000000-0000-0000-0000-00000000000{i}"/></cfdi:Complemento></cfdi:Comprobante>'''


def test_compra_vehiculos():
    with tempfile.TemporaryDirectory() as d:
        rec, emi = os.path.join(d, "rec"), os.path.join(d, "emi")
        os.makedirs(rec); os.makedirs(emi)
        datos = [(3, 400000, "AUTOMOVIL SEDAN NUEVO", "25101503"), (4, 500000, "AUTOMOVIL ELECTRICO", "25101503"),
                 (5, 600000, "TRACTOCAMION KENWORTH", "25101700")]
        for i, (m, s, t, k) in enumerate(datos, 1):
            open(os.path.join(rec, f"{i}.xml"), "w").write(_xml(i, m, s, t, k))
        res, em, ded, noded = c.calcular_impuestos("GOFC7909293X6", 2026, carpetas_xml_emit=[emi],
                                                   carpetas_xml_rec=[rec], verificar_vigencia=False, log=lambda *a: None)
        # IVA acreditable proporcional al MOI deducible (175,000 / 250,000 / sin tope)
        assert res[2]["iva_acred"] == 28000.0
        assert res[3]["iva_acred"] == 40000.0
        assert res[4]["iva_acred"] == 96000.0
        # no se deduce de golpe: marzo = 175,000 × 25% ÷ 12
        assert res[2]["ded_m"] == 3645.83
        assert res[3]["ded_m"] == round(3645.83 + 250000 * .25 / 12, 2)
        # el Excel se genera
        out = os.path.join(d, "x.xlsx")
        c.generar_excel(res, em, ded, noded, "GOFC7909293X6", "Prueba", 2026, out, log=lambda *a: None)
        assert os.path.getsize(out) > 1000


def _xml_g(i, mes, tipo, sub, iva, desc, clave, fp="04", metodo="PUE"):
    return f'''<?xml version="1.0" encoding="UTF-8"?>
<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital" Version="4.0" Serie="A" Folio="{i}" Fecha="2026-{mes:02d}-30T10:00:00" SubTotal="{sub}" Total="{round(sub+iva,2)}" TipoDeComprobante="{tipo}" MetodoPago="{metodo}" FormaPago="{fp}">
<cfdi:Emisor Rfc="IMO010101AAA" Nombre="IZTACALCO MOTORS"/><cfdi:Receptor Rfc="GOFC7909293X6" Nombre="C"/>
<cfdi:Conceptos><cfdi:Concepto ClaveProdServ="{clave}" Descripcion="{desc}" Importe="{sub}"/></cfdi:Conceptos>
<cfdi:Impuestos TotalImpuestosTrasladados="{iva}"><cfdi:Traslados><cfdi:Traslado Impuesto="002" Importe="{iva}"/></cfdi:Traslados></cfdi:Impuestos>
<cfdi:Complemento><tfd:TimbreFiscalDigital UUID="00000000-0000-0000-0000-00000000010{i}"/></cfdi:Complemento></cfdi:Comprobante>'''


def test_vehiculo_con_anticipo_y_egreso():
    """Anticipo (I) + aplicación de anticipo (E) + factura final (I): el anticipo y el egreso se anulan."""
    with tempfile.TemporaryDirectory() as d:
        rec, emi = os.path.join(d, "rec"), os.path.join(d, "emi")
        os.makedirs(rec); os.makedirs(emi)
        docs = [("I", 215517.24, 34482.76, "Anticipo del bien o servicio", "84111506"),
                ("E", 215517.24, 34482.76, "Aplicación de Anticipo", "84111506"),
                ("I", 1282931.03, 42068.97, "Modelo SUBURBAN Modelo2023 Clave vehicular:0038315 GASOLINA", "25101503")]
        for i, (t, s, v, desc, k) in enumerate(docs, 1):
            open(os.path.join(rec, f"{i}.xml"), "w").write(_xml_g(i, 11, t, s, v, desc, k))
        res, em, ded, noded = c.calcular_impuestos("GOFC7909293X6", 2026, carpetas_xml_emit=[emi],
                                                   carpetas_xml_rec=[rec], verificar_vigencia=False, log=lambda *a: None)
        nov, dic = res[10], res[11]
        assert nov["ded_m"] == 3645.83 and dic["ded_m"] == 3645.83          # solo depreciación sobre $175,000
        assert nov["iva_acred"] == round(42068.97 * 175000 / 1282931.03, 2)  # IVA proporcional; anticipo y egreso se anulan


def test_excel_muestra_pue_ppd():
    import openpyxl
    with tempfile.TemporaryDirectory() as d:
        rec, emi = os.path.join(d, "rec"), os.path.join(d, "emi")
        os.makedirs(rec); os.makedirs(emi)
        open(os.path.join(rec, "1.xml"), "w").write(_xml_g(1, 11, "I", 1000.0, 160.0, "Servicio de internet", "81161700", "99", "PPD"))
        open(os.path.join(rec, "2.xml"), "w").write(_xml_g(2, 11, "I", 2000.0, 320.0, "Material de oficina", "44121600", "03", "PUE"))
        res, em, ded, noded = c.calcular_impuestos("GOFC7909293X6", 2026, carpetas_xml_emit=[emi],
                                                   carpetas_xml_rec=[rec], verificar_vigencia=False, log=lambda *a: None)
        out = os.path.join(d, "x.xlsx")
        c.generar_excel(res, em, ded, noded, "GOFC7909293X6", "Prueba", 2026, out, log=lambda *a: None)
        wb = openpyxl.load_workbook(out)
        ws = wb["GASTOS DEDUCIBLES"]
        assert ws.cell(3, 9).value == "PUE / PPD"
        vals = sorted(ws.cell(r, 9).value for r in range(4, 6))
        assert vals == ["PPD", "PUE"]
        ws = wb["NOV"]
        assert any(ws.cell(r, 11).value == "PPD" for r in range(1, ws.max_row + 1))
