import pytest
import efirma_boveda as eb

EMP = {"ABC010101AAA": {"nombre": "EMPRESA", "cer_b64": "Y2Vy", "key_b64": "a2V5", "password": "pwd"}}


def test_ida_y_vuelta():
    assert eb.abrir(eb.empaquetar(EMP, "claveSegura1"), "claveSegura1") == EMP


def test_clave_incorrecta():
    with pytest.raises(ValueError):
        eb.abrir(eb.empaquetar(EMP, "claveSegura1"), "otra-clave")


def test_archivo_invalido_y_clave_corta():
    with pytest.raises(ValueError):
        eb.abrir(b"no es boveda", "x")
    with pytest.raises(ValueError):
        eb.empaquetar(EMP, "123")


def test_no_guarda_texto_plano():
    assert b"pwd" not in eb.empaquetar(EMP, "claveSegura1")
