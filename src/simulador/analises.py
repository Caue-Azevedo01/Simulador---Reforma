"""Análises sobre o resultado agregado, comuns ao Excel e à apresentação.

Ponte da margem bruta entre o ano-base e o ano de comparação (2027, por padrão), por efeito. Como o preço ao consumidor é mantido,
a receita bruta é a mesma nos dois anos e a variação do lucro bruto se decompõe exatamente nas variações dos tributos:

  ΔLucro bruto = − ΔPIS/COFINS débito − (CBS + IBS débito)      -> troca de alíquota sobre a venda (aumento ou redução de carga)
                 − ΔIPI (venda e custo)                          -> fim do IPI (exceto janeiro/2027 nos produtos do IS)
                 − ΔImposto Seletivo                              -> IS sem crédito no custo
                 − ΔICMS débito                                   -> transição do ICMS (zero em 2027)
                 + outros (resíduo; deve ser ~0)
Em pontos percentuais: cada efeito ÷ receita bruta.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

EFEITOS = [("ef_aliquota", "PIS/COFINS → CBS/IBS"), ("ef_ipi", "Fim do IPI"), ("ef_is", "Imposto Seletivo"), ("ef_icms", "ICMS"),
           ("ef_outros", "Outros")]


def ano_comparacao(cfg, anos) -> int:
    """Ano da comparação principal (parametros_gerais: ano_comparacao, padrão 2027); se não houver na projeção, o último ano."""
    try:
        a = int(float(str(cfg.gerais().get("ano_comparacao", "2027")).replace(",", ".")))
    except ValueError:
        a = 2027
    anos = sorted(int(x) for x in anos)
    return a if a in anos else anos[-1]


def ponte_margem(agg: pd.DataFrame, dim: str, a0: int, a1: int) -> pd.DataFrame:
    """Uma linha por chave da dimensão: receita, lucro e margem nos dois anos e os efeitos (R$ e p.p. da receita bruta)."""
    d = agg[agg["dimensao"] == dim]
    b0 = d[d["ano"] == a0].set_index("chave"); b1 = d[d["ano"] == a1].set_index("chave").reindex(b0.index)
    v = lambda df, c: df[c].astype(float).fillna(0.0) if c in df else pd.Series(0.0, index=df.index)
    out = pd.DataFrame(index=b0.index)
    out["descricao"] = b0["descricao"].fillna("") if "descricao" in b0 else ""
    out["receita_bruta"] = v(b0, "receita_bruta")
    out["lucro_bruto_0"], out["lucro_bruto_1"] = v(b0, "lucro_bruto"), v(b1, "lucro_bruto")
    out["ef_aliquota"] = -(v(b1, "pis_cofins_debito") - v(b0, "pis_cofins_debito")) - (v(b1, "cbs_debito") + v(b1, "ibs_debito")
                                                                                       - v(b0, "cbs_debito") - v(b0, "ibs_debito"))
    out["ef_ipi"] = -(v(b1, "ipi_debito") - v(b0, "ipi_debito")) - (v(b1, "ipi_custo") - v(b0, "ipi_custo"))
    out["ef_is"] = -(v(b1, "imposto_seletivo") - v(b0, "imposto_seletivo"))
    out["ef_icms"] = -(v(b1, "icms_debito") - v(b0, "icms_debito"))
    out["variacao_lucro"] = out["lucro_bruto_1"] - out["lucro_bruto_0"]
    out["ef_outros"] = out["variacao_lucro"] - out[[c for c, _ in EFEITOS if c != "ef_outros"]].sum(axis=1)
    out["is_importado"] = v(b1, "is_importado")
    rb = out["receita_bruta"].where(out["receita_bruta"] != 0, np.nan)
    out["margem_0"], out["margem_1"] = out["lucro_bruto_0"] / rb, out["lucro_bruto_1"] / rb
    for c, _ in EFEITOS:
        out[c + "_pp"] = out[c] / rb
    out["variacao_margem_pp"] = out["margem_1"] - out["margem_0"]
    out["variacao_preco_margem"] = b1["variacao_preco_margem"] if "variacao_preco_margem" in b1 else np.nan
    # tributos sobre a venda: PIS/COFINS -> CBS/IBS e, a partir de 2029, ICMS -> IBS; faixa neutra: menos de 0,05 p.p. da receita
    e = out["ef_aliquota_pp"].fillna(0) + out["ef_icms_pp"].fillna(0)
    out["direcao"] = np.where(e < -0.0005, "Aumento de carga", np.where(e > 0.0005, "Redução de carga", "Neutro"))
    return out.reset_index().rename(columns={"index": "chave"})


def separa_categoria(df: pd.DataFrame) -> pd.DataFrame:
    """Chave 'capítulo|tratamento' (dimensão categoria_tratamento) em duas colunas."""
    p = df["chave"].astype(str).str.split("|", n=1)
    df.insert(1, "categoria", p.str[0]); df.insert(2, "tratamento", p.str[1].fillna(""))
    return df


DISCLAIMER_ELASTICIDADE = [
    ("Preço estático", "o preço ao consumidor de {a0} é mantido em todos os anos: o resultado mede o tamanho do efeito tributário, não é "
                       "previsão de preço."),
    ("Volume estático", "a quantidade vendida de cada item é a de {a0}: não há resposta da demanda (elasticidade-preço) a um eventual repasse."),
    ("Share de vendas por categoria fixo", "o mix de {a0} (participação de cada categoria na receita) é mantido; não há troca entre categorias "
                                           "nem migração para produtos de menor carga."),
    ("Leitura do repasse", "a variação de preço para manter a margem supõe volume constante; repassar em categorias elásticas (bebidas e "
                           "cigarros do Imposto Seletivo, por exemplo) tende a reduzir volume e o resultado efetivo."),
]


def dims_categoria(agg: pd.DataFrame) -> tuple[str, str, str, str]:
    """(categoria, subcategoria, categoria×tratamento, nome) – árvore do cliente (Grupo › Subgrupo) se houver; senão capítulo da NCM."""
    if (agg["dimensao"] == "arv_grupo").any():
        return "arv_grupo", "arv_subgrupo", "arv_grupo_tratamento", "Grupo (árvore do cliente)"
    return "capitulo", "categoria_tratamento", "categoria_tratamento", "Tipo mercadológico (capítulo da NCM)"


def share_categorias(agg: pd.DataFrame, a0: int, a1: int, dim: str = "capitulo", dim_trat: str = "categoria_tratamento") -> pd.DataFrame:
    """Share de vendas por categoria no ano-base, mantido constante na projeção, com margem e preço p/ manter a margem."""
    c = agg[agg["dimensao"] == dim]
    b0 = c[c["ano"] == a0].set_index("chave"); b1 = c[c["ano"] == a1].set_index("chave").reindex(b0.index)
    out = pd.DataFrame({"descricao": b0["descricao"].fillna("") if "descricao" in b0 else "", "receita_bruta": b0["receita_bruta"],
                        "linhas": b0["linhas"], "margem_0": b0["margem_bruta"], "margem_1": b1["margem_bruta"],
                        "variacao_preco_margem": b1["variacao_preco_margem"] if "variacao_preco_margem" in b1 else np.nan})
    out["share"] = out["receita_bruta"] / out["receita_bruta"].sum()
    ct = agg[(agg["dimensao"] == dim_trat) & (agg["ano"] == a0)]
    if len(ct):
        cap = ct["chave"].astype(str).str.split("|").str[0]
        is_ = ct[ct["chave"].astype(str).str.endswith("|Imposto Seletivo")].assign(cap=cap).groupby("cap")["receita_bruta"].sum()
        out["share_is"] = (is_.reindex(out.index).fillna(0.0) / out["receita_bruta"].where(out["receita_bruta"] != 0)).fillna(0.0)
    else:
        out["share_is"] = 0.0
    out = out.sort_values("receita_bruta", ascending=False)
    out["share_acumulado"] = out["share"].cumsum()
    return out.reset_index().rename(columns={"index": "chave"})


BASES_ANO = [("contabil", "Contábil (balancete ECD)"), ("notas", "Vendas recebidas (notas)"), ("simulada", "Base simulada (com custo)")]
LINHAS_ANO = [("receita_bruta", "Receita bruta de vendas", 1), ("canceladas", "(−) Vendas canceladas e devoluções", -1),
              ("icms", "(−) ICMS sobre vendas", -1), ("pis_cofins", "(−) PIS/COFINS sobre vendas", -1), ("ipi", "(−) IPI sobre vendas", -1),
              ("outras_deducoes", "(−) Outras deduções", -1), ("receita_liquida", "(=) Receita líquida", 0), ("cmv", "(−) CMV", -1),
              ("lucro_bruto", "(=) Lucro bruto", 0), ("margem", "Margem bruta (% receita bruta)", 0)]


def quadro_por_ano(bpa: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """{ano: quadro linha × base} com valores com sinal (deduções negativas); receita líquida, lucro e margem calculados.
    Notas: a receita bruta inclui as canceladas (que aparecem como dedução), como na contabilidade."""
    out = {}
    for ano, g in bpa.groupby("ano"):
        s = g.groupby("base")[["receita_bruta", "icms", "pis_cofins", "ipi", "canceladas", "outras_deducoes", "cmv"]].sum(min_count=1)
        q = pd.DataFrame(index=[k for k, _, _ in LINHAS_ANO], columns=[b for b, _ in BASES_ANO], dtype=float)
        canc_n = float(s.loc["canceladas_notas", "canceladas"]) if "canceladas_notas" in s.index else 0.0
        for base, src in (("contabil", "contabil"), ("notas", "vendas"), ("simulada", "simulada")):
            if src not in s.index:
                continue
            r = s.loc[src]
            for k, _, sinal in LINHAS_ANO:
                if sinal and k in r.index and pd.notna(r[k]):
                    q.loc[k, base] = sinal * float(r[k])
            if base == "notas":
                q.loc["receita_bruta", base] = float(r["receita_bruta"]) + canc_n
                q.loc["canceladas", base] = -canc_n
                q.loc["cmv", base] = np.nan                         # sem custo antes do cruzamento com as entradas
            q.loc["receita_liquida", base] = q.loc[["receita_bruta", "canceladas", "icms", "pis_cofins", "ipi", "outras_deducoes"], base].sum()
            if pd.notna(q.loc["cmv", base]):
                q.loc["lucro_bruto", base] = q.loc["receita_liquida", base] + q.loc["cmv", base]
                q.loc["margem", base] = q.loc["lucro_bruto", base] / q.loc["receita_bruta", base] if q.loc["receita_bruta", base] else np.nan
        out[str(ano)] = q
    return out
