"""Produção interna: corte de carne sem compra própria custa o R$/kg da peça comprada da família."""
import pandas as pd

from pathlib import Path

from simulador import custo
from simulador.config import Configuracao

PROJETO_EXEMPLO = Path(__file__).parent / "fixtures" / "projeto_exemplo"     # famílias de produção interna ficam na config do projeto


def test_classificacao_familias():
    assert Configuracao().producao_interna().empty                           # global: sem famílias (dado de cliente)
    fam = Configuracao(projeto=PROJETO_EXEMPLO).producao_interna()
    d = pd.Series(["CARNE BOV TRASEIRO L3 COMPRA KG", "CARNE BOV ALCATRA KG", "CARNE BOV ACEM C OSS RESF KG",
                   "CARNE BOV MOIDA CONG CMP 500G", "CHARQUE PA KG", "KETCHUP PREDILECTA 400GR"])
    assert custo.classificar_producao(d, fam, "insumo").tolist()[0] == "bovino traseiro"
    v = [x if isinstance(x, str) else None for x in custo.classificar_producao(d, fam, "venda")]
    assert v[1:] == ["bovino traseiro", "bovino dianteiro", None, "charque pa", None]


def test_custo_producao_rkg_da_peca():
    pool = pd.DataFrame({"familia": ["a"], "mes_compra": [24300.0], "custo_unit": [20.0], "icms_unit": [0.0],
                         "ipi_unit": [0.0], "pc_unit": [0.0], "pcnc_unit": [0.0]})
    pool["mes_compra_k"] = pool["mes_compra"]
    s = pd.DataFrame({"id": [1, 2], "loja": ["1", "1"], "item": ["10", "11"], "quantidade": [2.0, 3.0],
                      "periodo": ["2025-01", "2025-01"]})
    prod = {"venda": pd.DataFrame({"item": ["10"], "periodo": ["2025-01"], "familia": ["a"]}), "pool": pool}
    out = custo._custo_vendas(s, [], [], 0, prod=prod).set_index("saida_id")
    assert out.loc[1, "cliq"] == 40.0 and out.loc[1, "status_custo"].startswith("Produção interna – a")
    assert out.loc[2, "com_custo"] == 0
