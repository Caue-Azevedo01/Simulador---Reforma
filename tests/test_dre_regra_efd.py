"""Regra da DRE com créditos (24/11/2026): conta com crédito de PIS/COFINS na EFD mantém o saldo; sem crédito, sai só o PIS/COFINS."""
import pandas as pd
import pytest

from simulador.dre_creditos import _regra_efd


def _calc(conta, valor, pce, ii, k, creditavel=1.0):
    return dict(conta=conta, ano=2033, tipo="despesa", valor=valor, pc_embutido=pce, pis_cofins_vigente=0.0, iss_icms_embutido=ii,
                fator_icms=0.0, k=k, ibs_cbs_cobrado_pleno=1.0, cred_ibs_cbs_pleno=creditavel, creditavel=creditavel, frac=1.0, estorno=0.0)


def test_conta_com_credito_mantem_valor_e_credita_sobre_ele():
    calc = pd.DataFrame([_calc("A", -9075.0, 0.0925, 0.05, 0.28)])
    ef = pd.DataFrame({"base": [10000.0], "cred": [925.0]}, index=["A"])
    r = _regra_efd(calc, ef).loc[("A", 2033)]
    assert r["red"] == pytest.approx(0.0)
    assert r["liq"] == pytest.approx(-9075.0)
    assert r["cred"] == pytest.approx(0.28 * 9075.0)


def test_conta_sem_credito_tira_so_pis_cofins_e_mantem_iss():
    calc = pd.DataFrame([_calc("B", -10000.0, 0.0925, 0.05, 0.28)])
    ef = pd.DataFrame({"base": [], "cred": []})
    r = _regra_efd(calc, ef).loc[("B", 2033)]
    assert r["red"] == pytest.approx(925.0)
    assert r["liq"] == pytest.approx(-9075.0)


def test_sem_credito_de_ibs_cbs_o_tributo_vira_custo():
    calc = pd.DataFrame([_calc("C", -10000.0, 0.0365, 0.0, 0.28, creditavel=0.0)])
    ef = pd.DataFrame({"base": [], "cred": []})
    r = _regra_efd(calc, ef).loc[("C", 2033)]
    assert r["liq"] == pytest.approx(-(9635.0 * 1.28))
    assert r["cred"] == pytest.approx(0.0)
