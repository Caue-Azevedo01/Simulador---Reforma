"""DRE gerencial do cliente: linhas pelo detalhamento (N), grupos (T) e blocos (U) da planilha do cliente, no lugar dos grupos do
vínculo da ECD."""
import pandas as pd
import pytest

from simulador.config import Configuracao
from simulador.dre_consolidada import montar_tudo
from simulador import dre_gerencial as dg

ANOS = [2025, 2026, 2027, 2033]


def _planilha(tmp_path):
    cols = [f"c{i}" for i in range(31)]
    lin = []

    def add(sistema, conta, desc, bandeira, n, t, u):
        r = [""] * 31
        r[0], r[1], r[3], r[8], r[13], r[19], r[20] = sistema, conta, desc, bandeira, n, t, u
        lin.append(r)
    add("RMS", "31810100001", "RECEITA REVENDA", "Cliente", "RECEITA BRUTA", "Receita Bruta Operacional", "Lucro Bruto")
    add("Consinco", "41101000001", "CMV", "Cliente", "CMV", "Custo da mercadoria vendida", "Lucro Bruto")
    add("Consinco", "41101000002", "PERDAS E AVARIAS", "Cliente", "QUEBRA", "Quebras e Perdas", "Lucro Bruto")
    add("Consinco", "51130100001", "ENERGIA ELETRICA", "Cliente", "UTILIDADES E ENERGIA", "Utilities", "Despesas Totais")
    add("Consinco", "51110100002", "ORDENADOS", "Cliente", "REMUNERAÇÕES", "Despesas com Pessoal", "Despesas Totais")
    add("Consinco", "51110100003", "MARKETING TV", "Cliente", "MARKETING", "Mkt e Trade Mkt", "Despesas Totais")
    add("Consinco", "51130600009", "MARKETING DIVERSOS", "Cliente", "MARKETING", "Outros custos op.", "Despesas Totais")
    add("Consinco", "00000000000", "DEPRECIACAO MAQUINAS", "Cliente", "DEPRECIAÇÃO E AMORTIZAÇÃO", "Depreciação & Amortização", "Lucro Liquido")
    add("Consinco", "52110100001", "JUROS", "Cliente", "DESPESAS FINANCEIRAS", "Resultado Financeiro", "Lucro Liquido")
    add("Consinco", "51130100001", "ENERGIA – OUTRA EMPRESA", "Península", "OUTRO", "Outro", "Despesas Totais")
    p = tmp_path / "tb_balancete.xlsx"
    pd.DataFrame(lin, columns=cols).to_excel(p, sheet_name="tb_bl_consolidado", index=False)
    return p


def test_dre_gerencial(tmp_path):
    m = dg.ler_planilha(_planilha(tmp_path))
    assert m["bandeira"].iloc[0] == "Cliente" and len(m) == 9            # só a bandeira com mais contas (coluna I)
    assert m.set_index("conta").at["51130100001", "grupo"] == "Utilities"
    cl = pd.DataFrame({
        "conta": ["31810100001", "41101000001", "41101000002", "51130100001", "51110100002", "51110100003", "51130600009", "00000000000", "52110100001"],
        "descricao": ["RECEITA REVENDA", "CUSTOS DAS MERCADORIAS VENDIDAS", "PERDAS E AVARIAS", "ENERGIA ELETRICA", "ORDENADOS", "MARKETING TV",
                      "MARKETING DIVERSOS", "DEPRECIACAO MAQUINAS", "JUROS"],
        "superiores": ["RECEITAS", "CUSTOS", "CUSTOS", "UTILIDADES", "PESSOAL", "MARKETING", "DESPESAS", "DEPRECIACAO", "FINANCEIRAS"],
        "grupo_dre": ["Lucro bruto (operação)"] * 3 + ["Utilidades e energia", "Despesas com pessoal", "Marketing", "Marketing",
                                                     "Depreciação e amortização", "Resultado financeiro"],
        "tratamento": ["operacao"] * 3 + ["energia", "pessoal", "servico_pj", "servico_pj", "deprec_bens", "financeiro"],
        "tipo": ["operacao"] * 3 + ["despesa", "sem_efeito", "despesa", "despesa", "despesa", "sem_efeito"],
        "valor": [1000.0, -600.0, -20.0, -50.0, -100.0, -10.0, -5.0, -30.0, -40.0]})
    cl = dg.aplicar(cl, m)
    assert cl.set_index("conta").at["51110100003", "grupo_dre"] == "MARKETING (Mkt e Trade Mkt)"   # mesmo N em dois grupos: rótulo único
    m1 = pd.DataFrame({"receita_bruta": 1000.0, "icms_debito": 100.0, "pis_cofins_debito": [50.0, 50.0, 0.0, 0.0], "ipi_debito": 0.0,
                       "cbs_debito": [0.0, 0.0, 60.0, 60.0], "ibs_debito": [0.0, 0.0, 1.0, 100.0], "receita_liquida": 850.0,
                       "cmv": [620.0, 620.0, 600.0, 580.0], "icms_credito": 70.0, "pis_cofins_credito": [40.0, 40.0, 0.0, 0.0],
                       "cbs_credito": [0.0, 0.0, 60.0, 60.0], "ibs_credito": [0.0, 0.0, 1.0, 90.0], "tributo_recolher": 0.0,
                       "imposto_seletivo": 0.0}, index=ANOS)
    R = montar_tudo(cl, m1, Configuracao())
    d = R["A"]["dre"].set_index("chave")
    assert {"t:Custo da mercadoria vendida", "t:Quebras e Perdas", "c:CMV", "c:QUEBRA", "t:Utilities", "t:Mkt e Trade Mkt",
            "t:Outros custos op.", "t:Depreciação & Amortização"} <= set(d.index)
    assert "t:Resultado Financeiro" not in d.index                                     # financeiro fica fora (a DRE para no EBIT)
    a = 2025
    assert d.at["lb", a] == pytest.approx(d.at["rl", a] - 600 - 20)
    assert d.at["ebitda", a] == pytest.approx(d.at["lb", a] - 50 - 100 - 10 - 5)
    assert d.at["ebit", a] == pytest.approx(d.at["ebitda", a] - 30)
    assert d.at["t:Mkt e Trade Mkt", a] == pytest.approx(-10) and d.at["t:Outros custos op.", a] == pytest.approx(-5)
    for k in ("lb", "ebitda", "ebit"):                                                  # subtotal = soma explícita das linhas (como no Excel)
        partes = d.at[k, "soma"].split("|")
        assert d.at[k, 2033] == pytest.approx(sum(d.at[p, 2033] for p in partes))
