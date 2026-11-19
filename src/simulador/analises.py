"""Análises sobre o resultado agregado, comuns ao Excel e à apresentação.

Margem bruta = lucro bruto ÷ ROB pós-reforma (receita bruta sem a CBS e o IBS, que são cobrados "por fora" do preço; até 2026 a ROB
é a própria receita bruta). Ponte da margem entre dois anos, por efeito (preço ao consumidor mantido):

  ΔLucro bruto = − ΔPIS/COFINS débito        -> fim do PIS/COFINS
                 − CBS débito, − IBS débito   -> entrada da CBS e do IBS sobre a venda (alíquota por tratamento do cClassTrib)
                 + ΔPIS/COFINS monofásico     -> o PIS/COFINS concentrado na indústria sai do custo de compra (a partir de 2027)
                 − ΔIPI (venda e custo)       -> fim do IPI (exceto janeiro/2027 nos produtos do IS)
                 − ΔImposto Seletivo          -> IS sem crédito no custo
                 + ΔICMS-ST embutido          -> o ICMS-ST pago antes na cadeia sai do custo de compra com o ICMS (2029–2033)
                 − ΔICMS débito               -> transição do ICMS (zero em 2027; extinto em 2033)
                 + outros (resíduo; ~0)
Em p.p.: cada efeito ÷ ROB do ano-base; mais o ajuste da ROB (a margem do ano final é medida sobre uma ROB menor, sem CBS/IBS):
  efeito ROB = LB₁ ÷ ROB₁ − LB₁ ÷ ROB₀.   A soma dos efeitos é exatamente a variação da margem.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

EFEITOS = [("ef_pis_cofins", "Fim do PIS/COFINS"), ("ef_mono", "PIS/COFINS monofásico fora do custo"), ("ef_cbs", "CBS"), ("ef_ibs", "IBS"), ("ef_ipi", "Fim do IPI"), ("ef_st", "ICMS-ST fora do custo"),
           ("ef_is", "Imposto Seletivo"), ("ef_icms", "ICMS"), ("ef_rob", "ROB sem CBS/IBS"), ("ef_outros", "Outros")]
EFEITOS_RS = [(c, r) for c, r in EFEITOS if c != "ef_rob"]       # o ajuste da ROB só existe em p.p.


def rob(df: pd.DataFrame) -> pd.Series:
    """ROB pós-reforma: receita bruta sem CBS/IBS (por fora)."""
    v = lambda c: df[c].astype(float).fillna(0.0) if c in df else 0.0
    return v("receita_bruta") - v("cbs_debito") - v("ibs_debito")


def ano_comparacao(cfg, anos) -> int:
    """Ano da comparação principal (parametros_gerais: ano_comparacao, padrão 2027); se não houver na projeção, o último ano."""
    try:
        a = int(float(str(cfg.gerais().get("ano_comparacao", "2027")).replace(",", ".")))
    except ValueError:
        a = 2027
    anos = sorted(int(x) for x in anos)
    return a if a in anos else anos[-1]


def ponte_margem(agg: pd.DataFrame, dim: str, a0: int, a1: int) -> pd.DataFrame:
    """Uma linha por chave da dimensão: ROB, lucro e margem nos dois anos e os efeitos (R$ e p.p. da ROB do ano-base)."""
    d = agg[agg["dimensao"] == dim]
    b0 = d[d["ano"] == a0].set_index("chave"); b1 = d[d["ano"] == a1].set_index("chave").reindex(b0.index)
    v = lambda df, c: df[c].astype(float).fillna(0.0) if c in df else pd.Series(0.0, index=df.index)
    out = pd.DataFrame(index=b0.index)
    out["descricao"] = b0["descricao"].fillna("") if "descricao" in b0 else ""
    out["receita_bruta"] = v(b0, "receita_bruta")
    out["rob_0"], out["rob_1"] = rob(b0), rob(b1)
    out["lucro_bruto_0"], out["lucro_bruto_1"] = v(b0, "lucro_bruto"), v(b1, "lucro_bruto")
    out["ef_pis_cofins"] = -(v(b1, "pis_cofins_debito") - v(b0, "pis_cofins_debito"))
    out["ef_cbs"] = -(v(b1, "cbs_debito") - v(b0, "cbs_debito"))
    out["ef_ibs"] = -(v(b1, "ibs_debito") - v(b0, "ibs_debito"))
    out["ef_aliquota"] = out["ef_pis_cofins"] + out["ef_cbs"] + out["ef_ibs"]
    out["ef_ipi"] = -(v(b1, "ipi_debito") - v(b0, "ipi_debito")) - (v(b1, "ipi_custo") - v(b0, "ipi_custo"))
    out["ef_is"] = -(v(b1, "imposto_seletivo") - v(b0, "imposto_seletivo"))
    out["ef_mono"] = v(b1, "mono_fora") - v(b0, "mono_fora")
    out["ef_st"] = v(b1, "st_fora") - v(b0, "st_fora")
    out["ef_icms"] = -(v(b1, "icms_debito") - v(b0, "icms_debito"))
    out["ef_rob"] = 0.0
    out["variacao_lucro"] = out["lucro_bruto_1"] - out["lucro_bruto_0"]
    out["ef_outros"] = out["variacao_lucro"] - out[[c for c, _ in EFEITOS_RS if c != "ef_outros"]].sum(axis=1)
    out["is_importado"] = v(b1, "is_importado")
    r0 = out["rob_0"].where(out["rob_0"] != 0, np.nan); r1 = out["rob_1"].where(out["rob_1"] != 0, np.nan)
    out["margem_0"], out["margem_1"] = out["lucro_bruto_0"] / r0, out["lucro_bruto_1"] / r1
    for c, _ in EFEITOS_RS:
        out[c + "_pp"] = out[c] / r0
    out["ef_rob_pp"] = out["lucro_bruto_1"] / r1 - out["lucro_bruto_1"] / r0
    out["ef_aliquota_pp"] = out["ef_aliquota"] / r0
    out["variacao_margem_pp"] = out["margem_1"] - out["margem_0"]
    out["variacao_preco_margem"] = b1["variacao_preco_margem"] if "variacao_preco_margem" in b1 else np.nan
    # tributos sobre a venda: PIS/COFINS -> CBS/IBS e, a partir de 2029, ICMS -> IBS; faixa neutra: menos de 0,05 p.p.
    e = out["ef_aliquota_pp"].fillna(0) + out["ef_icms_pp"].fillna(0)
    out["direcao"] = np.where(e < -0.0005, "Aumento de carga", np.where(e > 0.0005, "Redução de carga", "Neutro"))
    return out.reset_index().rename(columns={"index": "chave"})


def o_que_muda(p0, p1) -> str:
    """Texto curto do que muda de um ano para o outro no cronograma (parametros_anos)."""
    f = lambda x: f"{x * 100:.1f}".replace(".", ",") + "%"
    m = []
    if p1["pis_cofins_vigente"] < p0["pis_cofins_vigente"]:
        m.append("fim do PIS/COFINS")
    if p1["ipi_vigente"] < p0["ipi_vigente"]:
        m.append("fim do IPI")
    if p1["is_vigente"] > p0["is_vigente"]:
        m.append("entra o IS" + (" (fev)" if int(p1.get("is_mes_inicio", 1) or 1) > 1 else ""))
    elif p1["is_vigente"] and int(p0.get("is_mes_inicio", 1) or 1) > 1 and int(p1.get("is_mes_inicio", 1) or 1) <= 1:
        m.append("IS também em janeiro (ano todo) e sai o IPI de janeiro dos produtos do IS")
    if p1["teste_compensavel"] and not p0["teste_compensavel"]:
        m.append(f"CBS {f(p1['cbs'])} e IBS {f(p1['ibs'])} de teste (compensáveis)")
    elif p1["cbs"] != p0["cbs"] or (p0["teste_compensavel"] and not p1["teste_compensavel"]):
        m.append(f"CBS {f(p1['cbs'])}")
    if p1["ibs"] != p0["ibs"] and not p1["teste_compensavel"]:
        m.append(f"IBS {f(p1['ibs'])}")
    if p1["fator_icms"] != p0["fator_icms"]:
        m.append("ICMS extinto" if p1["fator_icms"] == 0 else f"ICMS {f(p1['fator_icms'])} do atual")
    return "; ".join(m) or "sem mudança de alíquota"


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
