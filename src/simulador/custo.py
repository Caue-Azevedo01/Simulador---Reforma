"""Custo de compra das mercadorias vendidas (parte do PASSO 3).

Regras (docs/03_premissas_e_formulas.md, itens 5 a 7):
- só CFOPs de compra (config/cfop_compras.csv) com valor líquido > 0 e quantidade > 0;
- custo médio ponderado pela quantidade, por chave, para: valor líquido (sem ICMS, IPI, PIS/COFINS), ICMS, IPI,
  PIS/COFINS total, PIS/COFINS de CST sem crédito (config/cst_pis_cofins.csv);
- hierarquia de busca: ERP loja+item → ERP item (média da empresa) → CONSINCO loja+item → CONSINCO item → RMS por descrição;
- RMS só é aplicado se custo unitário ÷ preço de venda líquido unitário estiver na faixa configurada (padrão 70%–100%),
  porque a quantidade do RMS costuma vir por embalagem.
Tudo vetorizado (merge do pandas), sem laço linha a linha.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from . import banco
from .config import Configuracao

METRICAS = ["custo_unit", "icms_unit", "ipi_unit", "pc_unit", "pcnc_unit"]


def _medias(e: pd.DataFrame, chave: list[str]) -> pd.DataFrame:
    g = e.groupby(chave, sort=False)[["quantidade", "vl_liquido", "icms", "ipi", "pis_cofins", "pc_sem_credito"]].sum()
    q = g["quantidade"]
    return pd.DataFrame({"custo_unit": g["vl_liquido"] / q, "icms_unit": g["icms"] / q, "ipi_unit": g["ipi"] / q,
                         "pc_unit": g["pis_cofins"] / q, "pcnc_unit": g["pc_sem_credito"] / q}).reset_index()


def calcular_custos(con, cfg: Configuracao) -> pd.DataFrame:
    e = banco.ler(con, "SELECT loja, item, descricao, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins, origem FROM entradas")
    cf = cfg.cfop_compras()
    sem_cred = set(cfg.cst_pis_cofins().query("gera_credito == 0")["cst"].map(lambda x: str(int(x))))
    aceita = {(r.cfop, o.strip()) for r in cf.itertuples() for o in str(r.origem_aceita).split(",")}
    e = e[[(c, o) in aceita for c, o in zip(e["cfop"], e["origem"])]]
    e = e[(e["vl_liquido"] > 0) & (e["quantidade"] > 0)].copy()
    e["pc_sem_credito"] = np.where(e["cst_cofins"].isin(sem_cred), e["pis_cofins"], 0.0)
    s = banco.ler(con, "SELECT id, loja, item, descricao, quantidade, valor_liquido FROM saidas")
    s["status_custo"] = ""
    for m in METRICAS:
        s[m] = np.nan
    ordem = [("ERP", ["loja", "item"], "Loja + Item"), ("ERP", ["item"], "Só código (média da empresa)"),
             ("CONSINCO", ["loja", "item"], "CONSINCO – Loja + Item"), ("CONSINCO", ["item"], "CONSINCO – Só código"),
             ("RMS", ["descricao"], "RMS – Descrição")]
    fmin, fmax = cfg.gerais_num("rms_faixa_min", 0.70), cfg.gerais_num("rms_faixa_max", 1.00)
    for origem, chave, rotulo in ordem:
        sub = e[e["origem"] == origem]
        if sub.empty:
            continue
        med = _medias(sub, chave)
        falta = s["status_custo"] == ""
        if not falta.any():
            break
        x = s.loc[falta, ["id", "valor_liquido", "quantidade"] + [c for c in chave if c not in ("valor_liquido", "quantidade")]].merge(med, on=chave, how="left")
        ok = x["custo_unit"].notna() & (x["custo_unit"] > 0)
        if origem == "RMS":
            razao = x["custo_unit"] / (x["valor_liquido"] / x["quantidade"].replace(0, np.nan))
            fora = ok & ~((razao >= fmin) & (razao <= fmax))
            idx_fora = s.index[s["id"].isin(x.loc[fora, "id"])]
            s.loc[idx_fora, "status_custo"] = "RMS – fora da faixa (não aplicado)"
            ok &= ~fora
        x = x[ok].set_index("id")
        idx = s.index[s["id"].isin(x.index)]
        for m in METRICAS:
            s.loc[idx, m] = s.loc[idx, "id"].map(x[m]).values
        s.loc[idx, "status_custo"] = rotulo
    s.loc[s["status_custo"] == "", "status_custo"] = "Sem custo – fora da análise"
    q = s["quantidade"]
    out = pd.DataFrame({"saida_id": s["id"], "status_custo": s["status_custo"],
                        "cliq": s["custo_unit"] * q, "ci": s["icms_unit"] * q, "ipi": s["ipi_unit"] * q,
                        "pcnc": s["pcnc_unit"] * q, "cpc": (s["pc_unit"] - s["pcnc_unit"]) * q})
    out = out.fillna({"cliq": 0.0, "ci": 0.0, "ipi": 0.0, "pcnc": 0.0, "cpc": 0.0})
    com = ~out["status_custo"].str.startswith(("Sem custo", "RMS – fora"))
    out.loc[~com, ["cliq", "ci", "ipi", "pcnc", "cpc"]] = 0.0
    out["com_custo"] = com.astype(int)
    banco.gravar(con, "custos_saidas", out, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_custos_id ON custos_saidas(saida_id)")
    return out
