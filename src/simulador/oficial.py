"""Tabela oficial de enquadramento da Receita Federal (Calculadora RTC), importada em config/oficial/ por
scripts/atualizar_tabela_oficial.py.

Reproduz a crítica da calculadora oficial (NcmAplicavelService / NcmAplicavelRepository, erro REG-011):
  • cClassTrib com vínculo de NCM vigente (classificação com anexo) só admite NCM de 8 dígitos coberta pelo prefixo de um vínculo vigente
    que não esteja nas exceções vigentes desse vínculo;
  • cClassTrib sem vínculo (ex.: 000001, tributação integral) admite qualquer NCM.
O simulador continua decidindo o enquadramento pelas suas regras (config/regras_anexos_ncm.csv, que também usa a descrição); esta
tabela serve para CONFERIR as regras e as revisões manuais contra a lei. Sem a pasta config/oficial, tudo segue sem crítica.
"""
from __future__ import annotations

from functools import lru_cache

import numpy as np
from pathlib import Path

import pandas as pd

from .config import PASTA_CONFIG

PASTA_OFICIAL = PASTA_CONFIG / "oficial"
DATA_REF = "2027-01-01"


def _ler(nome: str, pasta: Path) -> pd.DataFrame:
    return pd.read_csv(pasta / nome, sep=";", decimal=",", dtype=str, keep_default_na=False, encoding="utf-8")


@lru_cache(maxsize=4)
def _tabelas(pasta: str = str(PASTA_OFICIAL)) -> dict | None:
    p = Path(pasta)
    if not (p / "enquadramento_oficial.csv").exists():
        return None
    v = _ler("enquadramento_oficial.csv", p)
    v["reducao"] = pd.to_numeric(v["reducao"].str.replace(",", "."), errors="coerce").fillna(0.0)
    e = _ler("excecoes_oficiais.csv", p)
    c = _ler("classificacoes_oficiais.csv", p)
    versao = (p / "versao_oficial.txt").read_text(encoding="utf-8").strip() if (p / "versao_oficial.txt").exists() else ""
    return dict(vinculos=v, excecoes=e, classificacoes=c, versao=versao)


def disponivel() -> bool:
    return _tabelas() is not None


def versao() -> str:
    t = _tabelas()
    return t["versao"] if t else ""


def _vigente(df: pd.DataFrame, data: str) -> pd.DataFrame:
    return df[(df["inicio"] <= data) & ((df["fim"] == "") | (df["fim"] >= data))]


@lru_cache(maxsize=20000)
def _vinculos_ncm(ncm: str, data: str) -> tuple[tuple[str, float, str, str, str], ...]:
    """Vínculos vigentes que cobrem a NCM (prefixo), sem exceção vigente: (cClassTrib, redução, anexo, item, texto)."""
    t = _tabelas()
    if t is None or len(ncm) != 8:
        return ()
    v = _vigente(t["vinculos"], data)
    v = v[np.array([ncm.startswith(p) for p in v["ncm"]], dtype=bool)]
    if v.empty:
        return ()
    ex = _vigente(t["excecoes"], data)
    ex = ex[np.array([ncm.startswith(p) for p in ex["ncm"]], dtype=bool)]
    v = v[~v["id_vinculo"].isin(ex["id_vinculo"])]
    return tuple((r.cclasstrib, float(r.reducao), r.anexo, r.item_anexo, r.texto) for r in v.itertuples())


@lru_cache(maxsize=1024)
def _tem_anexo(cclasstrib: str, data: str) -> bool:
    t = _tabelas()
    if t is None:
        return False
    v = _vigente(t["vinculos"], data)
    return bool((v["cclasstrib"] == cclasstrib).any())


def opcoes(ncm: str, data: str = DATA_REF) -> pd.DataFrame:
    """cClassTrib que a lei admite para a NCM (com redução e texto do anexo)."""
    return pd.DataFrame(list(_vinculos_ncm(str(ncm or "").strip(), data)), columns=["cclasstrib", "reducao", "anexo", "item_anexo", "texto"])


def ncm_admite(ncm: str, cclasstrib: str, data: str = DATA_REF) -> tuple[bool | None, str]:
    """(True, '') = admitido; (False, motivo) = a NCM não consta do anexo do cClassTrib (REG-011 da Receita);
    (None, '') = sem tabela oficial."""
    if not disponivel():
        return None, ""
    ncm, cc = str(ncm or "").strip(), str(cclasstrib or "").strip().zfill(6)
    if not _tem_anexo(cc, data):
        return True, ""                                  # cClassTrib sem anexo: aceita qualquer NCM
    if len(ncm) != 8 or ncm == "00000000":
        return False, f"Item sem NCM válida: não dá para conferir o cClassTrib {cc} com o anexo da LC 214 – confirme a NCM com o cliente"
    ok = [o for o in _vinculos_ncm(ncm, data) if o[0] == cc]
    if ok:
        return True, ""
    outros = sorted({f"{o[0]} ({o[1]:.0%})" for o in _vinculos_ncm(ncm, data)})
    msg = f"NCM {ncm} não consta do anexo do cClassTrib {cc} (LC 214/2025 – tabela oficial da Receita)"
    return False, msg + (f"; para esta NCM a lei prevê: {', '.join(outros)}" if outros else "; para esta NCM a lei não prevê redução")


def criticar(df: pd.DataFrame, col_ncm: str = "ncm", col_cc: str = "cclasstrib_final", data: str = DATA_REF) -> pd.Series:
    """Mensagem da crítica oficial para cada linha (vazia = admitido ou sem tabela)."""
    if not disponivel() or df.empty:
        return pd.Series("", index=df.index, dtype=object)
    pares = df[[col_ncm, col_cc]].astype(str).drop_duplicates()
    res = {(n, c): ncm_admite(n, c, data) for n, c in pares.itertuples(index=False)}
    return pd.Series([("" if res[(n, c)][0] is not False else res[(n, c)][1]) for n, c in df[[col_ncm, col_cc]].astype(str).itertuples(index=False)],
                     index=df.index, dtype=object)


def conferir_regras(regras: pd.DataFrame, data: str = DATA_REF) -> pd.DataFrame:
    """Confere config/regras_anexos_ncm.csv contra a tabela oficial (regra a regra). Colunas: ncm, cclasstrib, situacao."""
    t = _tabelas()
    if t is None:
        return pd.DataFrame(columns=["ncm", "cclasstrib", "situacao"])
    v = _vigente(t["vinculos"], data)
    ex = set(_vigente(t["excecoes"], data)["ncm"])
    sit = []
    for r in regras.itertuples():
        ncm, cc = str(r.ncm), str(r.cclasstrib).zfill(6)
        if cc == "000001":                                # exclusão expressa do anexo
            if ncm in ex:
                sit.append("exclusão igual à exceção oficial")
            elif any(ncm.startswith(e) or e.startswith(ncm) for e in ex):
                sit.append("exclusão coberta por exceção oficial")
            else:
                sit.append("exclusão sem exceção oficial")
            continue
        m = v[(v["cclasstrib"] == cc).to_numpy() & np.array([(p.startswith(ncm) or ncm.startswith(p)) for p in v["ncm"]], dtype=bool)]
        if m.empty:
            sit.append("sem vínculo oficial")
        elif (m["ncm"] == ncm).any():
            sit.append("igual")
        elif any(ncm.startswith(p) for p in m["ncm"]):
            sit.append("mais restrita que a oficial")
        else:
            sit.append("mais ampla que a oficial")
    return pd.DataFrame({"ncm": regras["ncm"].values, "cclasstrib": regras["cclasstrib"].values, "situacao": sit})
