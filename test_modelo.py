"""Verifica que el modelo siga dando los mismos números que el Excel corregido.
Ejecutar: python -m pytest   (o simplemente: python test_modelo.py)"""
from modelo_tramo_oriental import EXCEL_FLUJO_NETO, EXCEL_METRICAS, Supuestos, correr


def test_flujo_igual_al_excel():
    r = correr(Supuestos())
    for p, e in zip(r.flujo["FLUJO NETO"], EXCEL_FLUJO_NETO):
        assert abs(p - e) < 1.0


def test_metricas_iguales_al_excel():
    m = correr(Supuestos()).metricas()
    assert abs(m["TIR"] - EXCEL_METRICAS["TIR"]) < 1e-6
    assert abs(m["VAN"] - EXCEL_METRICAS["VAN"]) < 1.0
    assert abs(m["Retorno VAN/VAE"] - EXCEL_METRICAS["Retorno VAN/VAE"]) < 1e-6
    assert m["Payback obras"] == EXCEL_METRICAS["Payback obras"]


if __name__ == "__main__":
    test_flujo_igual_al_excel()
    test_metricas_iguales_al_excel()
    print("OK")
