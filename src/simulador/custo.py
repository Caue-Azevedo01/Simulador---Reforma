"""Custo de compra das mercadorias vendidas (parte do PASSO 3).

Regras (docs/03_premissas_e_formulas.md, itens 5 e 6):
- só CFOPs de compra para revenda (config/cfop_compras.csv), com valor líquido > 0 e quantidade > 0;
- arquivo bruto do ERP (com Valor Contábil): custo e crédito calculados pelas premissas do estudo (ver `premissas_entradas`);
- custo médio ponderado pela quantidade, por chave, para: valor líquido (sem ICMS, IPI, PIS/COFINS), ICMS, IPI,
  PIS/COFINS total e PIS/COFINS de CST sem crédito (config/cst_pis_cofins.csv);
- hierarquia de busca: loja + item  →  item (média da empresa, para lojas abastecidas por transferência de CD);
- linha sem compra localizada fica "Sem custo – fora da análise" (aparece na cobertura de custo).
Tudo vetorizado (groupby/merge do pandas), sem laço linha a linha.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from . import banco
from .config import Configuracao

METRICAS = ["custo_unit", "icms_unit", "ipi_unit", "pc_unit", "pcnc_unit"]
HIERARQUIA = [(["loja", "item"], "Loja + Item"), (["item"], "Só item (média da empresa)")]


def _medias(e: pd.DataFrame, chave: list[str]) -> pd.DataFrame:
    g = e.groupby(chave, sort=False)[["quantidade", "vl_liquido", "icms", "ipi", "pis_cofins", "pc_sem_credito"]].sum()
    q = g["quantidade"]
    return pd.DataFrame({"custo_unit": g["vl_liquido"] / q, "icms_unit": g["icms"] / q, "ipi_unit": g["ipi"] / q,
                         "pc_unit": g["pis_cofins"] / q, "pcnc_unit": g["pc_sem_credito"] / q}).reset_index()


def premissas_entradas(e: pd.DataFrame, uf_loja: dict[str, str], aliq_uf: dict[str, float], st_credita: bool = False) -> pd.DataFrame:
    """Crédito de ICMS e custo líquido da compra, pelas premissas do estudo Cliente (docs/03, item 5).

    - Crédito de ICMS = ICMS próprio. O ICMS-ST retido fica no custo (premissa do estudo, abr–nov/2025); com o parâmetro
      `icms_st_retido_credita` = 1 ele também vira crédito.
    - Compra com ST (CST ICMS final 60) estadual, ou sem ICMS destacado: ICMS próprio calculado
        * com alíquota do item:  alíquota × (valor contábil − ST retido − IPI);
        * sem alíquota:          alíquota interna da UF da loja × (valor contábil − ST retido).
    - Linhas com Valor Contábil: custo líquido = valor contábil − crédito de ICMS − IPI − PIS − COFINS.
      Sem Valor Contábil, vale o Valor Líquido informado.
    ICMS antecipado não é deduzido do custo nem creditado (premissa do estudo).
    """
    e = e.copy()
    for c in ("vl_contabil", "aliq_icms", "icms_st", "icms", "ipi", "pis_cofins"):
        e[c] = pd.to_numeric(e[c], errors="coerce")
    ret = e["icms_st"].fillna(0.0)
    uf = e["uf"].fillna("").where(e["uf"].fillna("") != "", e["loja"].map(uf_loja).fillna(""))
    a_uf = uf.map(aliq_uf)
    aliq = e["aliq_icms"].fillna(0.0)
    aliq = aliq.where(aliq <= 1, aliq / 100)                      # aceita 20,5 ou 0,205
    vc = e["vl_contabil"].fillna(0.0)
    st = (e["cst_icms"].fillna("").str.endswith("60")
          & (e["cfop"].str.startswith("1") | (e["icms"].fillna(0) <= 0)) & (vc > 0))
    proprio_st = np.where(aliq > 0, aliq * (vc - ret - e["ipi"].fillna(0)), a_uf.fillna(0.0) * (vc - ret))
    proprio = np.where(st, proprio_st, e["icms"].fillna(0.0))
    credito = proprio + (ret if st_credita else 0.0)
    calc = e["vl_contabil"].notna() & (vc != 0)
    e["vl_liquido"] = np.where(calc, vc - credito - e["ipi"].fillna(0) - e["pis_cofins"].fillna(0), e["vl_liquido"])
    e["icms"] = credito
    e["st_sem_aliquota"] = st & (aliq <= 0) & a_uf.isna()
    return e


def calcular_custos(con, cfg: Configuracao) -> pd.DataFrame:
    e = banco.ler(con, "SELECT loja, item, periodo, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins, "
                       "uf, vl_contabil, cst_icms, aliq_icms, icms_st FROM entradas")
    uf_loja = dict(con.execute("SELECT loja, MAX(uf) FROM saidas WHERE uf <> '' GROUP BY loja").fetchall())
    e = premissas_entradas(e, uf_loja, cfg.aliquota_icms_uf(), bool(cfg.gerais_num("icms_st_retido_credita", 0)))
    janela = int(cfg.gerais_num("custo_janela_meses", 0))
    if janela > 0:   # só compras de até N meses antes do início das vendas até o fim delas (notas sem data continuam)
        p0, p1 = con.execute("SELECT MIN(periodo), MAX(periodo) FROM saidas WHERE periodo NOT IN ('', 'INVALIDO')").fetchone()
        if p0:
            n0 = int(p0[:4]) * 12 + int(p0[5:7]) - 1 - janela
            ini = f"{n0 // 12:04d}-{n0 % 12 + 1:02d}"
            sem_data = e["periodo"].isna() | e["periodo"].isin(["", "INVALIDO"])
            e = e[sem_data | ((e["periodo"] >= ini) & (e["periodo"] <= p1))]
    cfops = set(cfg.cfop_compras()["cfop"].map(lambda x: str(int(x))))
    sem_cred = set(cfg.cst_pis_cofins().query("gera_credito == 0")["cst"].map(lambda x: str(int(x))))
    e = e[e["cfop"].isin(cfops) & (e["vl_liquido"] > 0) & (e["quantidade"] > 0)].copy()
    e["pc_sem_credito"] = np.where(e["cst_cofins"].isin(sem_cred), e["pis_cofins"], 0.0)
    s = banco.ler(con, "SELECT id, loja, item, quantidade FROM saidas")
    s["status_custo"] = ""
    for m in METRICAS:
        s[m] = np.nan
    for chave, rotulo in HIERARQUIA:
        falta = s["status_custo"] == ""
        if not falta.any() or e.empty:
            break
        x = s.loc[falta, ["id"] + chave].merge(_medias(e, chave), on=chave, how="left")
        x = x[x["custo_unit"].notna() & (x["custo_unit"] > 0)].set_index("id")
        idx = s.index[s["id"].isin(x.index)]
        for m in METRICAS:
            s.loc[idx, m] = s.loc[idx, "id"].map(x[m]).values
        s.loc[idx, "status_custo"] = rotulo
    s.loc[s["status_custo"] == "", "status_custo"] = "Sem custo – fora da análise"
    q = s["quantidade"]
    out = pd.DataFrame({"saida_id": s["id"], "status_custo": s["status_custo"],
                        "cliq": s["custo_unit"] * q, "ci": s["icms_unit"] * q, "ipi": s["ipi_unit"] * q,
                        "pcnc": s["pcnc_unit"] * q, "cpc": (s["pc_unit"] - s["pcnc_unit"]) * q}).fillna(0.0)
    out["com_custo"] = (~out["status_custo"].str.startswith("Sem custo")).astype(int)
    banco.gravar(con, "custos_saidas", out, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_custos_id ON custos_saidas(saida_id)")
    return out
