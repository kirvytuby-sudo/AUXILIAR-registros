import json
import depositos_core as dc

def test_banamex_no_es_amex():
    # "AMEX" dentro de "BANAMEX" no debe mandarse a American Express
    assert dc.clasificar_bbva("SPEI RECIBIDO BANAMEX 1234", 100) != 12

def test_amex_real():
    assert dc.clasificar_bbva("DEPOSITO AMERICAN EXPRESS", 100) == 12

def test_banorte_destinos():
    assert dc.clasificar_banorte("SPEI RECIBIDO EFECTIVALE SA", 1) == 13
    assert dc.clasificar_banorte("SPEI RECIBIDO EDENRED", 1) == 14
    assert dc.clasificar_banorte("PLUXEE MEXICO", 1) == 20
    assert dc.clasificar_banorte("DEP.EFECTIVO 1/5", 1) == 15

def test_banorte_ignora():
    assert dc.clasificar_banorte("DEV.SPEI CUENTA BLOQUEADA", 1) is None
    assert dc.clasificar_banorte("CHEQUE SBC 0000464", 1) is None
    assert dc.clasificar_banorte("SPEI COMPENSACION DESFASE", 1) is None

def test_destino_ref():
    assert dc.destino_ref(12) == "AMERICAN EXPRESS"
    assert dc.destino_ref(14) == "EDENRED"

def test_reglas_usuario(tmp_path, monkeypatch):
    ruta = tmp_path / "reglas.json"
    ruta.write_text(json.dumps({
        "reglas": [{"banco": "BANORTE", "contiene": ["CLIENTE X"], "destino": "EFECTIVALE"}],
        "ignorar": [{"banco": "BANORTE", "contiene": ["PRESTAMO"]}]}), encoding="utf-8")
    monkeypatch.setattr(dc, "RUTA_REGLAS", str(ruta))
    dc._cache["mtime"] = None
    f = dc.CLASIFICADORES["BANORTE"]
    assert f("SPEI RECIBIDO CLIENTE X", 1) == 13
    assert f("EDENRED PRESTAMO", 1) is None      # ignorar gana
    assert f("EDENRED", 1) == 14                  # sin regla -> reglas incluidas
    dc._cache["mtime"] = None

def test_alertas():
    ok = [{"fecha": __import__("datetime").datetime(2026, 1, 1), "monto": 10.0, "desc": "A"}] * 2
    nc = [{"fecha": __import__("datetime").datetime(2026, 1, 1), "monto": 5.0, "desc": "B"}]
    niveles = [n for n, _ in dc.alertas(ok, nc)]
    assert "warning" in niveles           # sin clasificar + duplicados
    assert dc.alertas([], [])[0][0] == "info"


def test_guardar_reglas_valida(tmp_path, monkeypatch):
    monkeypatch.setattr(dc, "RUTA_REGLAS", str(tmp_path / "r.json"))
    assert dc.guardar_reglas([{"banco": "", "contiene": ["A"], "destino": "EDENRED"}], []) == []
    assert dc.guardar_reglas([{"banco": "", "contiene": [], "destino": "NADA"}], [])   # hay problemas
    assert dc.probar("BANORTE", "XX A YY")[1] == "EDENRED"
    dc._cache["mtime"] = None
