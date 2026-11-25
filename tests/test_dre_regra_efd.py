"""Regra da DRE com créditos (24/11/2026): conta com crédito de PIS/COFINS na EFD mantém o saldo (sem refazer o PIS/COFINS); sem crédito,
sai o PIS/COFINS embutido; ISS/ICMS embutidos saem com o cronograma (fator_icms) nas duas partes."""
import pandas as pd
import pytest

from simulador.dre_creditos import _regra_efd


def _calc(conta, valor, pce, ii, k, creditavel=1.0, f=0.0):
    return dict(conta=conta, ano=2033, tipo="despesa", valor=valor, pc_embutido=pce, pis_cofins_vigente=0.0, iss_icms_embutido=ii,
                fator_icms=f, base_cred_pc=1.0, k=k, ibs_cbs_cobrado_pleno=1.0, cred_ibs_cbs_pleno=creditavel, creditavel=creditavel,
                frac=1.0, estorno=0.0)


SEM_EFD = pd.DataFrame({"base": [], "cred": []})


def test_conta_com_credito_sem_iss_mantem_valor_e_credita_sobre_ele():
    calc = pd.DataFrame([_calc("A", -9075.0, 0.0925, 0.0, 0.28)])
    ef = pd.DataFrame({"base": [10000.0], "cred": [925.0]}, index=["A"])
    r = _regra_efd(calc, ef, bruto=False).loc[("A", 2033)]
    assert r["red"] == pytest.approx(0.0) and r["red_ii"] == pytest.approx(0.0)
    assert r["liq"] == pytest.approx(-9075.0)
    assert r["cred"] == pytest.approx(0.28 * 9075.0)


def test_conta_com_credito_perde_iss_sobre_o_preco_pago():
    calc = pd.DataFrame([_calc("A", -9075.0, 0.0925, 0.05, 0.28)])
    ef = pd.DataFrame({"base": [10000.0], "cred": [925.0]}, index=["A"])
    r = _regra_efd(calc, ef, bruto=False).loc[("A", 2033)]
    assert r["red_ii"] == pytest.approx(500.0)              # 5% de 10.000 (preço pago)
    assert r["liq"] == pytest.approx(-8575.0)


def test_conta_sem_credito_tira_pis_cofins_e_iss_em_2033():
    calc = pd.DataFrame([_calc("B", -10000.0, 0.0925, 0.05, 0.28)])
    r = _regra_efd(calc, SEM_EFD, bruto=False).loc[("B", 2033)]
    assert r["red"] == pytest.approx(925.0) and r["red_ii"] == pytest.approx(500.0)
    assert r["liq"] == pytest.approx(-8575.0)


def test_iss_fica_enquanto_existe_e_sai_da_base_do_cbs():
    calc = pd.DataFrame([_calc("B", -10000.0, 0.0925, 0.05, 0.10, f=1.0)])   # 2027–2028: ISS integral
    r = _regra_efd(calc, SEM_EFD, bruto=False).loc[("B", 2033)]
    assert r["red_ii"] == pytest.approx(0.0)
    assert r["liq"] == pytest.approx(-9075.0)
    assert r["cred"] == pytest.approx(0.10 * (9075.0 - 500.0))


def test_sem_credito_de_ibs_cbs_o_tributo_vira_custo():
    calc = pd.DataFrame([_calc("C", -10000.0, 0.0365, 0.0, 0.28, creditavel=0.0)])
    r = _regra_efd(calc, SEM_EFD, bruto=False).loc[("C", 2033)]
    assert r["liq"] == pytest.approx(-(9635.0 * 1.28))
    assert r["cred"] == pytest.approx(0.0)


# preço bruto mantido (decisões de 24 e 25/11/2026): valor bruto = contábil + crédito de PIS/COFINS de hoje; base = valor bruto − ICMS/ISS −
# PIS/COFINS embutidos; CBS/IBS dentro do valor bruto (sem gross-up) e crédito conforme o tratamento; sem estorno
def test_bruto_conta_com_credito_perde_o_pis_cofins_e_o_cbs_ibs_volta_como_credito():
    calc = pd.DataFrame([_calc("A", -9075.0, 0.0925, 0.0, 0.28)])
    ef = pd.DataFrame({"base": [10000.0], "cred": [925.0]}, index=["A"])
    r = _regra_efd(calc, ef).loc[("A", 2033)]
    assert r["vc25"] == pytest.approx(-10000.0) and r["cpc25"] == pytest.approx(925.0) and r["pcemb"] == pytest.approx(-925.0)
    assert r["base"] == pytest.approx(-9075.0) and r["cob"] == pytest.approx(-2541.0) and r["cr"] == pytest.approx(2541.0)
    assert r["liq"] == pytest.approx(-7459.0)                  # ganho = crédito de CBS/IBS (2.541) − crédito de PIS/COFINS de hoje (925)
    assert r["cred_pc_hoje"] == pytest.approx(-925.0)


def test_bruto_iss_e_pis_cofins_embutidos_saem_so_da_base():
    calc = pd.DataFrame([_calc("B", -10000.0, 0.0925, 0.05, 0.10, f=1.0)])
    r = _regra_efd(calc, SEM_EFD).loc[("B", 2033)]
    assert r["red"] == pytest.approx(0.0) and r["red_ii"] == pytest.approx(0.0)
    assert r["icms"] == pytest.approx(-500.0) and r["base"] == pytest.approx(-8575.0) and r["cr"] == pytest.approx(857.5)
    assert r["liq"] == pytest.approx(-9142.5)


def test_bruto_sem_credito_o_custo_fica_no_valor_bruto():
    calc = pd.DataFrame([_calc("C", -10000.0, 0.0365, 0.0, 0.28, creditavel=0.0)])
    r = _regra_efd(calc, SEM_EFD).loc[("C", 2033)]
    assert r["liq"] == pytest.approx(-10000.0)                 # sem gross-up: o CBS/IBS está dentro do valor pago
    assert r["vc"] + r["cr"] + r["est"] == pytest.approx(r["liq"])


def test_bruto_sem_estorno():
    linha = _calc("D", -1000.0, 0.0, 0.0, 0.0, creditavel=0.0)
    linha["estorno"] = 50.0
    r = _regra_efd(pd.DataFrame([linha]), SEM_EFD).loc[("D", 2033)]
    assert r["liq"] == pytest.approx(-1000.0) and r["estorno"] == pytest.approx(0.0)


def test_bruto_energia_preco_liquido_icms_e_pis_cofins_saem_cbs_ibs_por_fora():
    """Energia, água e gás (26/11/2026): preço líquido – ICMS (cronograma) e PIS/COFINS saem da tarifa, CBS/IBS por fora com crédito."""
    linha = _calc("E", -10000.0, 0.0925, 0.20, 0.28, f=0.0)        # 2033: ICMS extinto
    linha["tratamento"] = "energia"
    r = _regra_efd(pd.DataFrame([linha]), SEM_EFD).loc[("E", 2033)]
    assert r["pcemb"] == pytest.approx(-925.0) and r["isai"] == pytest.approx(-2000.0) and r["icms"] == pytest.approx(0.0)
    assert r["vc25"] == pytest.approx(-10000.0) and r["cpc25"] == pytest.approx(0.0)      # valor líquido: sem crédito hoje, sai o PIS/COFINS
    assert r["base"] == pytest.approx(-7075.0)
    assert r["cf"] == pytest.approx(-0.28 * 7075.0) and r["cr"] == pytest.approx(0.28 * 7075.0)
    assert r["liq"] == pytest.approx(-7075.0)                          # preço líquido; CBS/IBS por fora volta como crédito


def test_bruto_rubrica_sem_credito_por_premissa():
    linha = _calc("V", -10000.0, 0.0925, 0.0, 0.28)
    r = _regra_efd(pd.DataFrame([linha]), SEM_EFD, True, {"V"}).loc[("V", 2033)]
    assert r["cr"] == pytest.approx(0.0) and r["liq"] == pytest.approx(-10000.0)
