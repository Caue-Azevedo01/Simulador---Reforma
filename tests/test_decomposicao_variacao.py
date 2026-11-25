"""Abertura da variação de cada conta (2025 → ano) por componente – aba "O que muda o valor" da DRE com créditos: a soma dos
componentes é igual a valor_A − valor em despesas, receitas, doações (estorno), ICMS não recuperável e depreciação."""
import pandas as pd
import pytest

from simulador.dre_consolidada import calculo_contas
from simulador.dre_creditos import DEC, _decompor_calc
from test_tratamentos_lc214 import ANTIGAS, _cfg, _m1

ANOS = [2025, 2026, 2027, 2029, 2033]


def _cl():
    l = [("1", "SERVICO PJ", "servico_pj", "despesa", -1e6), ("2", "ENERGIA", "energia_eletrica", "despesa", -5e5),
         ("3", "DOACOES", "doacao", "despesa", -3e5), ("4", "RECEITA DE ALUGUEIS", "receita_aluguel", "receita", 1e5),
         ("5", "VENDA DE IMOBILIZADO", "receita_venda_imobilizado", "receita", 2e5),
         ("6", "ICMS NAO RECUPERAVEL", "icms_nao_recuperavel", "icms_custo", -4e5), ("7", "DEPRECIACAO", "deprec_bens", "despesa", -8e5),
         ("8", "SALARIOS", "pessoal", "sem_efeito", -9e5)]
    return pd.DataFrame([dict(conta=c, descricao=d, grupo_dre="G", tratamento=t, tipo=ti, valor=v) for c, d, t, ti, v in l])


def test_componentes_somam_a_variacao(tmp_path):
    x = calculo_contas(_cl(), _cfg(tmp_path, ANTIGAS), ANOS, _m1())
    d = _decompor_calc(x)
    var = x.assign(v=x["valor_A"] - x["valor"]).groupby(["conta", "ano"])["v"].sum()
    assert d[list(DEC)].sum(axis=1).reindex(var.index).values == pytest.approx(var.values, abs=1e-6)
    a = 2033
    assert d.at[("3", a), "estorno"] < 0 and abs(d.loc[("3", a)].drop("estorno")).sum() == pytest.approx(0.0)   # doação: só o estorno
    assert d.at[("5", a), "deb_rec"] < 0 and d.at[("5", a), "trib_rec"] == pytest.approx(0.0)                   # imobilizado: só o débito
    assert d.at[("6", a), "icms_nr"] == pytest.approx(4e5)                                                       # ICMS some em 2033
    assert abs(d.loc[("8", a)]).sum() == pytest.approx(0.0)                                                      # folha: sem efeito
