"""Aluguel de imóvel PJ por classe de locador (locacao_classes.csv da config do projeto – docs/prompt_ajuste_locacoes.md): uma conta de aluguel
dividida pelas proporções, efeito de cada classe, soma das proporções = 1, regressão com usar_classes_locacao = 0 e o cenário legal
(credito_pc_hoje_pr_integrou = 0)."""
import pandas as pd
import pytest

from simulador.despesas import classes_locacao
from simulador.dre_consolidada import calculo_contas
from test_tratamentos_lc214 import _cfg as _cfg_base, _m1

ANOS = [2025, 2026, 2027, 2029, 2033]
D = 1_000_000.0
META = {"share_pr_integrou": "0,5", "renovacao_imobilizado_ano": "0,1"}        # premissa antiga (50%) – o padrão passou a 0


def _cfg(tmp_path, gerais=None):
    """Config com o projeto de exemplo (tests/fixtures/projeto_exemplo): classes de locador anonimizadas, usar_classes_locacao = 1."""
    return _cfg_base(tmp_path, gerais, projeto=True)


def _cl():
    return pd.DataFrame([dict(conta="95000000010", descricao="ALUGUEL PJ", grupo_dre="Ocupação", tratamento="aluguel_imovel_pj",
                              tipo="despesa", valor=-D)])


def _por_classe(cfg, ano):
    x = calculo_contas(_cl(), cfg, ANOS, _m1())
    x = x[x["ano"] == ano].set_index("tratamento")
    return x


def test_soma_das_proporcoes(tmp_path):
    for sh in (0.5, 0.3, 0.95):
        lc = classes_locacao(_cfg(tmp_path, {"share_pr_integrou": str(sh).replace(".", ",")}))
        assert lc["proporcao"].sum() == pytest.approx(1.0 if sh <= 0.9076 else 1.0 + sh - 0.9076)
        assert lc.at["loc_pr", "proporcao"] == pytest.approx(max(0.9076 - sh, 0.0))
    assert classes_locacao(_cfg(tmp_path))["proporcao"].sum() == pytest.approx(1.0)


@pytest.mark.parametrize("classe,prop,efeito", [("loc_pr", 0.4076, -0.0617), ("loc_terceiro_regular", 0.0651, -0.0617),
                                                ("loc_imune", 0.0132, -0.1019), ("loc_isenta", 0.0095, -0.1019),
                                                ("loc_simples", 0.0046, -0.1019)])
def test_classe(tmp_path, classe, prop, efeito):
    x = _por_classe(_cfg(tmp_path, META), 2033)
    assert -x.at[classe, "valor"] == pytest.approx(D * prop)
    assert x.at[classe, "efeito_A"] / (D * prop) == pytest.approx(efeito, abs=5e-4)
    if classe in ("loc_imune", "loc_isenta", "loc_simples"):
        assert x.at[classe, "cred_ibs_cbs"] == 0 and x.at[classe, "ibs_cbs_cobrado"] == 0


def test_integrou_chave_oficial_e_legal(tmp_path):
    of = _por_classe(_cfg(tmp_path, META), 2033).loc["loc_pr_integrou"]           # 1 = como a EFD: crédito tomado → perde como as demais
    assert of["cred_pc_hoje"] > 0 and of["efeito_A"] / (D * 0.5) == pytest.approx(-0.0617, abs=5e-4)
    lg = _por_classe(_cfg(tmp_path, {**META, "credito_pc_hoje_pr_integrou": "0"}), 2033).loc["loc_pr_integrou"]   # 0 = sem crédito hoje → ganho
    assert lg["cred_pc_hoje"] == 0 and lg["efeito_A"] / (D * 0.5) == pytest.approx(0.0365, abs=5e-4)


def test_regressao_sem_classes(tmp_path):
    x0 = calculo_contas(_cl(), _cfg(tmp_path, {"usar_classes_locacao": "0"}), ANOS, _m1())
    assert set(x0["tratamento"]) == {"aluguel_imovel_pj"} and len(x0) == len(ANOS)
    x1 = calculo_contas(_cl(), _cfg(tmp_path), ANOS, _m1())
    assert x1.groupby("ano")["valor"].sum().to_dict() == pytest.approx(x0.set_index("ano")["valor"].to_dict())
    # efeito por ano (2033): tratamento único −6,17% × D; com as classes, 97,26% em −6,17% e 2,73% em −10,19%
    e0, e1 = x0.set_index("ano").at[2033, "efeito_A"], x1.groupby("ano")["efeito_A"].sum()[2033]
    assert e0 / D == pytest.approx(-0.0617, abs=5e-4)
    assert e1 / D == pytest.approx(-0.0617 * 0.9726 - 0.1019 * 0.0273, abs=1e-3)


def test_depreciacao_calibrada_pela_efd(tmp_path):
    """Crédito de PIS/COFINS de hoje na depreciação pela EFD (F120): na parte com crédito a reforma só troca o crédito (sem efeito)."""
    from simulador.dre_consolidada import credito_pc_deprec_efd
    cl = pd.DataFrame([dict(conta="D1", descricao="DEPRECIACAO", grupo_dre="Depreciação e amortização", tratamento="deprec_bens",
                            tipo="despesa", valor=-1000.0),
                       dict(conta="D2", descricao="DEPRECIACAO LOJA", grupo_dre="Depreciação e amortização", tratamento="deprec_bens",
                            tipo="despesa", valor=-1000.0)])
    efd = pd.DataFrame([dict(reg="F120", cod_cta="D1", bc_pis=1500.0), dict(reg="F120", cod_cta="D2", bc_pis=0.0)])
    s = credito_pc_deprec_efd(cl, efd)
    assert list(s) == [1.0, 0.0]                                            # limitado a 100%
    x = calculo_contas(cl.assign(cpa_efd=s), _cfg(tmp_path, META), ANOS, _m1())
    x = x[x["ano"] == 2033].set_index("conta")
    assert x.at["D1", "efeito_A"] == pytest.approx(0.0, abs=1e-6)           # já tinha crédito: só troca o crédito
    assert x.at["D2", "efeito_A"] == pytest.approx(1000 * 0.0925 * 0.7)     # sem crédito hoje: sai o PIS/COFINS embutido (70% renovado)
