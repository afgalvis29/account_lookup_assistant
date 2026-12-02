"""Prorrateo de notas por mes calendario y lectura de direcciones."""
import datetime as dt

from modulos import direcciones as D
from modulos import notas as N


def test_factura_que_cruza_dos_meses_se_parte_por_dias():
    # una factura de corte a corte (19-jun → 18-jul) toca dos meses calendario
    assert N.dias_por_mes(dt.date(2026, 6, 19), dt.date(2026, 7, 18)) == {"2606": 12, "2607": 18}


def test_dias_y_nombre_del_mes():
    assert N.dias_del_mes("2607") == 31
    assert N.nombre_mes("2607") == "julio 2026"


def test_direccion_con_torre_y_apartamento():
    p = D.partes("KR 54 D # 200-54 TO 3 AP 402")
    assert (p["base"], p["torre"], p["apto"]) == ("KR 54 D 200 54", "3", "402")


def test_direccion_incompleta():
    assert D.incompleta("CL 10")
