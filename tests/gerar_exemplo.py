"""Gera planilhas de EXEMPLO (dados fictícios) no LAYOUT PADRÃO do modelo.

    python tests/gerar_exemplo.py            -> grava em data/exemplo/
Serve para testar o sistema sem dados de cliente (também usado pelos testes automáticos).
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from simulador.config import Configuracao  # noqa: E402

ITENS = [  # item, descrição, NCM, cClassTrib, redução, preço unit., custo unit., CST PIS/COFINS da compra
    ("1001", "ARROZ TIPO 1 5KG", "10063021", "200003", "1", 25.0, 18.0, "73"),
    ("1002", "FEIJAO CARIOCA 1KG", "07133399", "200003", "1", 8.0, 5.5, "73"),
    ("1003", "OLEO SOJA 900ML", "15079011", "200034", "0,6", 7.0, 5.6, "50"),
    ("1004", "SABAO PO 1KG", "34022000", "200035", "0,6", 12.0, 8.0, "50"),
    ("1005", "CERVEJA LATA 350ML", "22030000", "000001", "0", 4.0, 2.6, "70"),
    ("1006", "REFRIGERANTE COLA 2L", "22021000", "000001", "0", 9.0, 5.0, "70"),
    ("1007", "CHOCOLATE BARRA 90G", "18063210", "000001", "0", 6.0, 3.9, "50"),
    ("1008", "BANANA PRATA KG", "08039000", "000001", "0", 5.0, 3.0, "73"),         # NCM do Anexo XV cadastrada no padrão -> oportunidade
    ("1009", "BISCOITO RECHEADO", "19053100", "200034", "Não aplicável", 3.0, 2.0, "50"),  # benefício sem lastro / redução incoerente
    ("1010", "CIGARRO MACO", "24022000", "000001", "0", 10.0, 7.5, "70"),
]


def _df(tipo: str, linhas: list[dict]) -> pd.DataFrame:
    """Monta a planilha com os nomes de coluna do modelo, a partir de dicionários {campo do sistema: valor}."""
    campos = Configuracao().layouts()[tipo]["campos"]
    return pd.DataFrame([{campos[k]["modelo"]: v for k, v in l.items()} for l in linhas])


def gerar(pasta: Path) -> dict:
    pasta.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(7)
    lojas = ["10", "20", "30"]
    # Entradas: 2 arquivos mensais
    arqs_ent = []
    for mes in ("Novembro", "Dezembro"):
        rows = []
        for loja in lojas:
            for it, desc, ncm, ct, red, pv, cu, cst in ITENS:
                if it == "1007" and loja == "30":
                    continue  # sem compra nessa loja -> custo pela média da empresa
                q = int(rng.integers(50, 200)); liq = cu * q
                icms = liq * 0.18; ipi = liq * 0.02 if it in ("1005", "1010") else 0.0; pc = liq * 0.0925
                rows.append(dict(loja=loja, periodo=f"2025-{11 if mes == 'Novembro' else 12}-15", item=it, descricao=desc, cfop=1102, cst_cofins=cst,
                                 quantidade=q, vl_liquido=round(liq, 2), icms=round(icms, 2), ipi=round(ipi, 2),
                                 pis=round(pc * 1.65 / 9.25, 2), cofins=round(pc * 7.6 / 9.25, 2)))
        arq = pasta / f"Entradas {mes} 2025.xlsx"
        _df("entradas", rows).to_excel(arq, index=False, sheet_name="Entradas")
        arqs_ent.append(arq)
    # Saídas
    rows = []
    for loja, uf in zip(lojas, ["BA", "BA", "SE"]):
        for it, desc, ncm, ct, red, pv, cu, cst in ITENS:
            q = int(rng.integers(80, 300)); rb = pv * q
            icms = rb * (0.18 if ct != "200003" else 0.07); pc = rb * 0.0925 if cst == "50" else 0.0
            rows.append(dict(loja=loja, periodo="2025-12", uf=uf, item=it, descricao=desc, ncm=ncm, cfop=5102, quantidade=q, vl_item=round(rb, 2),
                             valor_liquido=round(rb - icms - pc, 2), icms=round(icms, 2), ipi=0.0, pis=round(pc * 1.65 / 9.25, 2), cofins=round(pc * 7.6 / 9.25, 2)))
    arq_sai = pasta / "Saidas Dez 2025.xlsx"
    _df("saidas", rows).to_excel(arq_sai, index=False, sheet_name="Saídas")
    # Cadastro
    cad = _df("cadastro", [dict(item=it, descricao=desc, ncm=ncm, cst="200" if ct != "000001" else "000", cclasstrib=ct, reducao=red, base_legal="Base legal exemplo")
                           for it, desc, ncm, ct, red, *_ in ITENS])
    arq_cad = pasta / "Cadastro Itens.xlsx"
    cad.to_excel(arq_cad, index=False, sheet_name="Cadastro")
    return dict(entradas=arqs_ent, saidas=[arq_sai], cadastro=[arq_cad])


if __name__ == "__main__":
    for k, v in gerar(Path(__file__).resolve().parents[1] / "data" / "exemplo").items():
        print(k, *v, sep="\n  ")
