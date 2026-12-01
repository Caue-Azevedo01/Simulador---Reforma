"""Correções da revisão de métricas (docs/revisao_metricas.md): tributos embutidos que saem do custo, itens sem NCM pela descrição,
receita não recorrente e depreciação com crédito gradual."""
import numpy as np
import pandas as pd
import pytest

from simulador.config import Configuracao


def _linha(**kw):
    base = dict(red=0.0, rb=100.0, di=0.0, dpc=0.0, dp=0.0, cliq=80.0, pcnc=0.0, ci=0.0, cpc=0.0, ipi=0.0, rl=100.0, base_is="custo",
                perc_base_is=1.0, aliquota_is=0.0, is_especifica=0.0, vintenas=0.0, icms_emb=0.0, mono=0.0)
    base.update(kw)
    return pd.DataFrame([base])


def _ano(cfg, a):
    return cfg.parametros_anos().set_index("ano").loc[a]


def test_icms_st_e_monofasico_saem_do_custo():
    from simulador.simulacao import calcular_ano
    cfg = Configuracao()
    b = _linha(icms_emb=15.0, mono=8.0)
    r25, r27, r33 = (calcular_ano(b, _ano(cfg, a)) for a in (2025, 2027, 2033))
    assert r25["custo_compra"][0] == pytest.approx(80.0)                 # ano-base: custo do cliente, sem mudança
    assert r27["custo_compra"][0] == pytest.approx(80.0 - 8.0)           # 2027: sai o PIS/COFINS monofásico
    assert r33["custo_compra"][0] == pytest.approx(80.0 - 8.0 - 15.0)    # 2033: sai também o ICMS-ST embutido
    p33 = _ano(cfg, 2033)
    assert r33["cbs_credito"][0] == pytest.approx((80.0 - 15.0 - 8.0) * p33["cbs"])   # crédito sem os embutidos


def test_item_sem_ncm_pela_descricao():
    from simulador.beneficios import enquadrar_por_descricao
    df = pd.DataFrame({"descricao": ["QUEIJO MUSS A", "QUEIJO MUSS B", "QUEIJO MUSS C", "QUEIJO MUSS SEM NCM", "OUTRA COISA"],
                       "ncm": ["04061010"] * 3 + ["00000000", "00000000"], "faturamento": [10.0, 10.0, 10.0, 5.0, 5.0]})
    cc, nota = enquadrar_por_descricao(df, pd.Series(["200003", "200003", "200003", "000001", "000001"]))
    assert list(cc) == ["", "", "", "200003", ""]
    assert "confirme a NCM" in nota[3]


def test_nao_recorrente_e_depreciacao_gradual(tmp_path):
    from simulador.dre_consolidada import calculo_contas
    from test_tratamentos_lc214 import ANTIGAS, _cfg
    cfg = _cfg(tmp_path, ANTIGAS)
    cl = pd.DataFrame({"conta": ["1", "2"], "descricao": ["RECUPERACAO FISCAL", "DEPRECIACAO MAQUINAS"],
                       "grupo_dre": ["Outras receitas operacionais", "Depreciação e amortização"],
                       "tratamento": ["nao_recorrente", "deprec_bens"], "tipo": ["nao_recorrente", "despesa"], "valor": [100.0, -100.0]})
    x = calculo_contas(cl, cfg, [2025, 2026, 2027, 2033]).set_index(["conta", "ano"])
    assert x.loc[("1", 2026), "valor_A"] == 100.0 and x.loc[("1", 2027), "valor_A"] == 100.0     # não recorrente: sem efeito
    assert x.loc[("2", 2027), "frac"] == pytest.approx(0.1) and x.loc[("2", 2033), "frac"] == pytest.approx(0.7)
    pleno = x.loc[("2", 2033), "cred_ibs_cbs_pleno"]
    assert x.loc[("2", 2033), "cred_ibs_cbs"] == pytest.approx(0.7 * pleno)
    assert x.loc[("2", 2025), "valor_A"] == pytest.approx(-100.0)


def test_dre_abre_custo_nos_embutidos():
    """Composição do CMV: custo de compra líquido = custo antes da reforma − ICMS-ST que sai − PIS/COFINS monofásico que sai."""
    from simulador.simulacao import embutidos_por_ano
    cfg = Configuracao()
    par = cfg.parametros_anos().set_index("ano")
    f, pc = par["fator_icms"], par["pis_cofins_vigente"]
    t = pd.DataFrame({"custo_compra": 1000.0 - 200.0 * (1 - f) - 40.0 * (1 - pc)})
    c0, st, mono = embutidos_por_ano(t, par)
    assert np.allclose(c0, 1000.0)
    assert st[2029] == pytest.approx(-20.0) and st[2033] == pytest.approx(-200.0) and st[2027] == pytest.approx(0.0)
    assert mono[2025] == pytest.approx(0.0) and mono[2027] == pytest.approx(-40.0)
    assert np.allclose(c0 + st + mono, t["custo_compra"])
