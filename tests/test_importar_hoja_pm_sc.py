import io, sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1]))
import openpyxl
from _app import calc_impuestos_pm_sc as c


def test_importa_hoja_sin_hoja_de_datos():
    cfg = c.config_default(2026); cfg["coef_1"] = cfg["coef_2"] = 0.3
    doc = {"rfc": "X", "razon_social": "X", "config": cfg, "meses": {}}
    e = {"facturado": 100000.0, "devoluciones": 0.0, "cobrado": 90000.0, "iva_trasladado": 14400.0,
         "actos_0": 0.0, "actos_exentos": 0.0, "gastos_16": 10000.0, "iva_acreditable": 1600.0,
         "saldo_favor_aplicado": 0.0, "iva_ret_mes_anterior": 0.0, "iva_ret_216_10": 0.0, "iva_ret_ant_auto": True,
         "retenciones": {}, "iva_retenido_diot": 0.0, "sueldos": 0.0, "isr_sueldos": 0.0, "remanente": 0.0,
         "isr_remanente": 0.0, "ptu_pagada": 0.0, "isr_ret_bancos": 0.0, "isr_ret_honorarios": 0.0,
         "perdidas": 0.0, "otros_disminuyen": 0.0, "recargos": {"aplica": False, "fecha_pago": None}}
    doc["meses"]["1"] = {"entrada": e, "resultado": c.calcular_mes(doc, 1, e), "isr_pagado": None}
    data = c.generar_excel(doc)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    del wb[c.HOJA_DATOS]
    bio = io.BytesIO(); wb.save(bio)
    # sin valores calculados (openpyxl no recalcula): los acumulados se leen como capturas; debe importar sin error
    d = c.leer_papel(bio.getvalue())
    assert d["origen"] == "hoja_excel" and "1" in d["meses"]
    assert d["meses"]["1"]["entrada"]["cobrado"] == 90000.0
