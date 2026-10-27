"""Gera planilhas de EXEMPLO (dados fictícios) nos mesmos layouts usados no projeto Cliente.

    python tests/gerar_exemplo.py            -> grava em data/exemplo/
Serve para testar o sistema sem dados de cliente (também usado pelos testes automáticos).
"""
from pathlib import Path

import numpy as np
import pandas as pd

ITENS = [  # item, descrição, NCM, cClassTrib, redução informada, preço unit., custo unit., CST COFINS
    ("1001", "ARROZ TIPO 1 5KG", "10063021", "200003", "1", 25.0, 18.0, "73"),
    ("1002", "FEIJAO CARIOCA 1KG", "07133399", "200003", "1", 8.0, 5.5, "73"),
    ("1003", "OLEO SOJA 900ML", "15079011", "200034", "0,6", 7.0, 5.6, "50"),
    ("1004", "SABAO PO 1KG", "34022000", "200035", "0,6", 12.0, 8.0, "50"),
    ("1005", "CERVEJA LATA 350ML", "22030000", "000001", "Não aplicável", 4.0, 2.6, "70"),
    ("1006", "REFRIGERANTE COLA 2L", "22021000", "000001", "Não aplicável", 9.0, 5.0, "70"),
    ("1007", "CHOCOLATE BARRA 90G", "18063210", "000001", "Não aplicável", 6.0, 3.9, "50"),
    ("1008", "BANANA PRATA KG", "08039000", "000001", "Não aplicável", 5.0, 3.0, "73"),   # NCM do Anexo XV no cadastro padrão -> oportunidade
    ("1009", "BISCOITO RECHEADO", "19053100", "200034", "Não aplicável", 3.0, 2.0, "50"),  # benefício sem lastro + redução incoerente
    ("1010", "CIGARRO MACO", "24022000", "000001", "Não aplicável", 10.0, 7.5, "70"),
]


def gerar(pasta: Path) -> dict:
    pasta.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(7)
    lojas = ["10", "20", "30"]
    # ---------------- entradas (2 arquivos mensais, com linhas de tabela dinâmica antes do cabeçalho)
    arqs_ent = []
    for mes in ("Novembro", "Dezembro"):
        rows = []
        for loja in lojas:
            for it, desc, ncm, ct, red, pv, cu, cst in ITENS:
                if it == "1007" and loja == "30":
                    continue  # sem compra nessa loja -> custo pela média da empresa
                q = int(rng.integers(50, 200))
                liq = cu * q; icms = liq * 0.18; ipi = liq * 0.02 if it in ("1005", "1010") else 0.0
                pc = liq * 0.0925 if cst in ("50", "70", "73") else 0.0
                rows.append([int(loja), 9000 + len(rows), 1102, int(it), desc, q, 0.18, 7.6, "000", int(cst), liq + icms + ipi + pc, icms, 0, 0, ipi,
                             pc * 1.65 / 9.25, pc * 7.6 / 9.25, liq + ipi + pc, liq + pc, liq, liq, cu, icms / q, ipi / q, pc / q])
        cab = ["NROEMPRESA", "NRONOTA", "CFOP", "CODPRODUTO", "DESC PRODUTO", "QUANTIDADE", "ALIQICMS", "ALIQCOFINSCALC", "CST", "CST COFINS",
               "Soma de VLRCONTABIL", "Soma de VLRICMS", "Soma de VLRICMSRET", "Soma de VLRICMSANTECIPADO", "Soma de VLRIPI", "Soma de VLRPISCALC",
               "Soma de VLRCOFINSCALC", "V.Liq de ICMS", "V.Liq de ICMS e IPI", "V.Liq de ICMS, IPI, PIS E COFINS", "Preço liquido", "Custo Unitário",
               "Custo ICMS Unit.", "Custo IPI Unit.", "Custo Pis e COFINS Unit."]
        df = pd.DataFrame(rows, columns=cab)
        arq = pasta / f"Compras {mes} 2025.xlsx"
        with pd.ExcelWriter(arq, engine="xlsxwriter") as w:
            pd.DataFrame([["Relatório de compras"], [None]]).to_excel(w, index=False, header=False, startrow=0)
            df.to_excel(w, index=False, startrow=3)
        arqs_ent.append(arq)
    # ---------------- saídas
    rows = []
    for loja, uf in zip(lojas, ["BA", "BA", "SE"]):
        for it, desc, ncm, ct, red, pv, cu, cst in ITENS:
            q = int(rng.integers(80, 300)); rb = pv * q
            icms = rb * (0.18 if ct != "200003" else 0.07); pc = rb * 0.0925 if cst == "50" else 0.0
            rows.append([loja, "00.000.000/0001-00", uf, "2025-12-01", 1, None, 65, it, desc, None, ncm, None, None, None, q, rb, None, None, 5102,
                         pc * 1.65 / 9.25, pc * 7.6 / 9.25, None, icms, None, 0, None, None, None, rb - icms, rb - icms, rb - icms - pc, rb - icms - pc, icms, 0, pc])
    cab = ["NFCC_LOJ", "cnpj", "Estado ", "dt_ini", "ind_oper", "cnpj_part", "cod_mod", "cod_item", "descr_item", "cod_barra", "cod_ncm", "ex_ipi", "cod_lst",
           "cod_comb", "qtd_c", "vl_item", "vl_desc", "vl_frt_seg_out_da", "cfop", "vl_pis", "vl_cofins", "vl_ipi", "vl_icms", "vl_icms_st", "vl_fcp", "vl_difal",
           "vl_iss", "vl_ii", "Liquido de ICMS", "Liquido de IPI", "Liquido de PIS /COFINS", "Valor Líquido", "Total ICMS", "Total IPI", "Total PIS e COFINS"]
    arq_sai = pasta / "Saidas Dez 2025.xlsx"
    pd.DataFrame(rows, columns=cab).to_excel(arq_sai, index=False, sheet_name="Saídas Dez.")
    # ---------------- cadastro (cabeçalho na linha 10, como a revisão de SKUs)
    cad = pd.DataFrame([[None, "Interno", it, it, desc, ncm, ncm, None, "200" if ct != "000001" else "000", ct, red, "Base legal exemplo"] for it, desc, ncm, ct, red, *_ in ITENS],
                       columns=[None, "TIPO", "CODACESSO", "SEQPRODUTO", "DESCCOMPLETA", "NCM Original", "NCM BMS", "Validação", "CST", "cClassTrib", "Redução de Alíquota", "Base Legal"])
    arq_cad = pasta / "Revisao SKUs cClassTrib.xlsx"
    with pd.ExcelWriter(arq_cad, engine="xlsxwriter") as w:
        pd.DataFrame([["Empresa: EXEMPLO"], ["Revisão de SKUs"]]).to_excel(w, index=False, header=False, startrow=4)
        cad.to_excel(w, index=False, startrow=9)
    return dict(entradas=arqs_ent, saidas=[arq_sai], cadastro=[arq_cad])


if __name__ == "__main__":
    for k, v in gerar(Path(__file__).resolve().parents[1] / "data" / "exemplo").items():
        print(k, *v, sep="\n  ")
