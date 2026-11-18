"""Gabarito oficial: casos de cálculo da Calculadora RTC da Receita (tests/dados_receita, extraídos por scripts/extrair_casos_receita.py).

Confere (1) a regra de cálculo por item que o simulador adota – IS na base do IBS/CBS, alíquota efetiva = alíquota × (1 − redução),
suspensão = zero – contra os valores esperados pela Receita, e (2) as reduções do nosso config/grupos_cclasstrib.csv contra a tabela
oficial. Casos de diferimento (CST 510), monofasia (620) e sem valor esperado ficam fora.
"""
from pathlib import Path

import pandas as pd
import pytest

from simulador import oficial
from simulador.config import Configuracao

CASOS = Path(__file__).parent / "dados_receita" / "casos_calculo_receita.csv"
pytestmark = pytest.mark.skipif(not (CASOS.exists() and oficial.disponivel()), reason="gabarito ou tabela oficial ausente")


def _casos():
    d = pd.read_csv(CASOS, sep=";", dtype={"cclasstrib": str, "cst": str, "ncm": str})
    d = d[d["esp_vbc"].notna() & ~d["cst"].isin(["510", "620"])]
    return [r for _, r in d.iterrows()]


@pytest.mark.parametrize("c", _casos(), ids=lambda c: c["caso"])
def test_caso_oficial(c):
    n = lambda x: None if pd.isna(x) else float(x)
    r = oficial.calcular_item(c["base"], c["cclasstrib"], c["cst"],
                              {"cbs": n(c["nom_cbs"]), "ibsuf": n(c["nom_ibsuf"]), "ibsmun": n(c["nom_ibsmun"])},
                              n(c["is_base"]), n(c["is_qtd"]), n(c["is_ad_valorem"]), n(c["is_ad_rem"]), n(c["is_informado"]) or 0.0)
    assert r["vbc"] == pytest.approx(c["esp_vbc"], abs=0.005)
    for campo, esp in (("vcbs", "esp_vcbs"), ("vibsuf", "esp_vibsuf"), ("vibsmun", "esp_vibsmun"), ("vis", "esp_vis")):
        if not pd.isna(c[esp]):
            assert r[campo] == pytest.approx(c[esp], abs=0.005), campo


def test_reducoes_do_simulador_iguais_as_oficiais():
    g = Configuracao().grupos()
    for cc, red in zip(g["cclasstrib"], g["reducao"]):
        of = oficial.reducao_oficial(cc)
        assert of is not None, f"cClassTrib {cc} não existe na tabela oficial"
        assert of == pytest.approx(red), f"cClassTrib {cc}: simulador {red} x oficial {of}"
