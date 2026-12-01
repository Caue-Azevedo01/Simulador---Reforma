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
    add("ERP antigo", "93000000003", "RECEITA REVENDA", "Empresa A", "RECEITA BRUTA", "Receita Bruta Operacional", "Lucro Bruto")
    add("ERP novo", "94000000005", "CMV", "Empresa A", "CMV", "Custo da mercadoria vendida", "Lucro Bruto")
    add("ERP novo", "94000000006", "PERDAS E AVARIAS", "Empresa A", "QUEBRA", "Quebras e Perdas", "Lucro Bruto")
    add("ERP novo", "95000000012", "ENERGIA ELETRICA", "Empresa A", "UTILIDADES E ENERGIA", "Utilities", "Despesas Totais")
    add("ERP novo", "95000000007", "ORDENADOS", "Empresa A", "REMUNERAÇÕES", "Despesas com Pessoal", "Despesas Totais")
    add("ERP novo", "95000000008", "MARKETING TV", "Empresa A", "MARKETING", "Mkt e Trade Mkt", "Despesas Totais")
    add("ERP novo", "95000000013", "MARKETING DIVERSOS", "Empresa A", "MARKETING", "Outros custos op.", "Despesas Totais")
    add("ERP novo", "93000000004", "DEPRECIACAO MAQUINAS", "Empresa A", "DEPRECIAÇÃO E AMORTIZAÇÃO", "Depreciação & Amortização", "Lucro Liquido")
    add("ERP novo", "95000000015", "JUROS", "Empresa A", "DESPESAS FINANCEIRAS", "Resultado Financeiro", "Lucro Liquido")
    add("ERP novo", "95000000012", "ENERGIA – OUTRA EMPRESA", "Empresa B", "OUTRO", "Outro", "Despesas Totais")
    p = tmp_path / "tb_balancete.xlsx"
    pd.DataFrame(lin, columns=cols).to_excel(p, sheet_name="Balancete", index=False)
    return p


def test_dre_gerencial(tmp_path):
    m = dg.ler_planilha(_planilha(tmp_path))
    assert m["bandeira"].iloc[0] == "Empresa A" and len(m) == 9            # só a bandeira com mais contas (coluna I)
    assert m.set_index("conta").at["95000000012", "grupo"] == "Utilities"
    cl = pd.DataFrame({
        "conta": ["93000000003", "94000000005", "94000000006", "95000000012", "95000000007", "95000000008", "95000000013", "93000000004", "95000000015"],
        "descricao": ["RECEITA REVENDA", "CUSTOS DAS MERCADORIAS VENDIDAS", "PERDAS E AVARIAS", "ENERGIA ELETRICA", "ORDENADOS", "MARKETING TV",
                      "MARKETING DIVERSOS", "DEPRECIACAO MAQUINAS", "JUROS"],
        "superiores": ["RECEITAS", "CUSTOS", "CUSTOS", "UTILIDADES", "PESSOAL", "MARKETING", "DESPESAS", "DEPRECIACAO", "FINANCEIRAS"],
        "grupo_dre": ["Lucro bruto (operação)"] * 3 + ["Utilidades e energia", "Despesas com pessoal", "Marketing", "Marketing",
                                                     "Depreciação e amortização", "Resultado financeiro"],
        "tratamento": ["operacao"] * 3 + ["energia", "pessoal", "servico_pj", "servico_pj", "deprec_bens", "financeiro"],
        "tipo": ["operacao"] * 3 + ["despesa", "sem_efeito", "despesa", "despesa", "despesa", "sem_efeito"],
        "valor": [1000.0, -600.0, -20.0, -50.0, -100.0, -10.0, -5.0, -30.0, -40.0]})
    cl = dg.aplicar(cl, m)
    assert cl.set_index("conta").at["95000000008", "grupo_dre"] == "MARKETING (Mkt e Trade Mkt)"   # mesmo N em dois grupos: rótulo único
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


def test_letras_das_colunas_e_blocos_sem_acento(tmp_path):
    """Colunas além de AZ; bloco com acento ou outra caixa ("Lucro Líquido") entra no bloco certo; bloco desconhecido gera aviso;
    grupos fora da DRE e ordem pela config do projeto (dre_gerencial_grupos.csv)."""
    from simulador.config import Configuracao
    assert [dg._col(i) for i in (0, 25, 26, 51, 52, 701, 702)] == ["A", "Z", "AA", "AZ", "BA", "ZZ", "AAA"]
    pj = tmp_path / "proj" / "config"; pj.mkdir(parents=True)
    (pj / "dre_gerencial_grupos.csv").write_text("bloco;grupo;fora_da_dre\nDespesas Totais;Grupo B;0\nDespesas Totais;Grupo A;0\n"
                                                 ";Financeiro do Cliente;1\n", encoding="utf-8")
    cfg = Configuracao(projeto=tmp_path / "proj")
    assert dg.fora_da_dre(cfg) == ("Financeiro do Cliente",) and dg.fora_da_dre() == dg.FORA_DA_DRE
    assert dg.ordem_grupos("DESPESAS TOTAIS", ["Grupo A", "Outro", "Grupo B"], cfg) == ["Grupo B", "Grupo A", "Outro"]
    assert list(dg.eh_fora(pd.Series(["financeiro do cliente", "Grupo A"]), cfg)) == [True, False]
    with pytest.warns(UserWarning, match="desconhecido"):
        assert dg.avisa_blocos(["Lucro Líquido", "lucro bruto", "Outro Bloco"]) == ["Outro Bloco"]


def test_layout_da_planilha_pela_config(tmp_path):
    """Planilha da DRE gerencial com outro layout (config/dre_gerencial_layout.csv do projeto); sem a coluna de empresa, todas as contas."""
    from simulador.config import Configuracao
    p = tmp_path / "dre.xlsx"
    pd.DataFrame([["95000000012", "ENERGIA", "Energia", "Utilidades", "Despesas Totais"],
                  ["95000000015", "JUROS", "Juros", "Financeiro", "Lucro Líquido"]],
                 columns=["Conta", "Descrição", "Detalhe", "Grupo", "Bloco"]).to_excel(p, sheet_name="Mapa", index=False)
    pj = tmp_path / "proj" / "config"; pj.mkdir(parents=True)
    (pj / "dre_gerencial_layout.csv").write_text("parametro;valor\naba;Mapa\ncol_sistema;Z\ncol_conta;A\ncol_reduzido;Z\ncol_descricao;B\n"
                                                 "col_empresa;Z\ncol_pacote;C\ncol_grupo;D\ncol_bloco;E\n", encoding="utf-8")
    m = dg.ler_planilha(p, cfg=Configuracao(projeto=tmp_path / "proj")).set_index("conta")
    assert m.at["95000000012", "grupo"] == "Utilidades" and m.at["95000000015", "bloco"] == "Lucro Líquido" and len(m) == 2
