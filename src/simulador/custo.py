"""Custo de compra das mercadorias vendidas (parte do PASSO 3).

Regras (docs/03_premissas_e_formulas.md, itens 5 e 6):
- só CFOPs de compra para revenda (config/cfop_compras.csv), com valor líquido > 0 e quantidade > 0;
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


def calcular_custos(con, cfg: Configuracao) -> pd.DataFrame:
    e = banco.ler(con, "SELECT loja, item, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins FROM entradas")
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
