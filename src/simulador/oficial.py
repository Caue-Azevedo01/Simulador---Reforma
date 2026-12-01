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


# ------------------------------------------------------------------ cálculo de referência de um item (regra da calculadora oficial)
ALIQ_REFERENCIA_2026 = {"cbs": 0.9, "ibsuf": 0.1, "ibsmun": 0.0}    # % – únicas alíquotas de referência no banco oficial (V0053 apagou 2027+)


def _arred(v: float) -> float:
    from decimal import ROUND_HALF_EVEN, Decimal
    return float(Decimal(str(round(v, 8))).quantize(Decimal("0.01"), rounding=ROUND_HALF_EVEN))


def reducao_oficial(cclasstrib: str) -> float | None:
    t = _tabelas()
    if t is None:
        return None
    c = t["classificacoes"]
    r = c[c["cclasstrib"] == str(cclasstrib).zfill(6)]
    return float(str(r["reducao"].iloc[0]).replace(",", ".")) if len(r) else None


def calcular_item(base: float, cclasstrib: str, cst: str = "000", aliquotas: dict | None = None, is_base: float | None = None,
                  is_qtd: float | None = None, is_ad_valorem: float | None = None, is_ad_rem: float | None = None,
                  is_informado: float = 0.0) -> dict:
    """CBS/IBS de um item como a calculadora oficial (CalculoTributoService + tratamentos 3/4): IS calculado primeiro e somado à base;
    alíquota efetiva = alíquota × (1 − redução do cClassTrib); CST 550 (suspensão) = zero. Alíquotas em %, valores arredondados a
    2 casas (HALF_EVEN). Diferimento, monofasia e compras governamentais não são tratados (fora do escopo do simulador)."""
    al = dict(ALIQ_REFERENCIA_2026, **{k: v for k, v in (aliquotas or {}).items() if v is not None and v == v})
    vis = 0.0
    if is_base is not None and is_base == is_base:
        vis = _arred((is_base or 0) * (is_ad_valorem or 0) / 100 + (is_qtd or 0) * (0 if is_ad_rem is None or is_ad_rem != is_ad_rem else is_ad_rem))
    vbc = _arred(float(base) - float(is_informado or 0) + vis)
    red = reducao_oficial(cclasstrib) or 0.0
    fator = 0.0 if str(cst) == "550" else (1 - red)
    v = {k: _arred(vbc * al[k] / 100 * fator) for k in ("cbs", "ibsuf", "ibsmun")}
    return dict(vbc=vbc, vis=vis, vcbs=v["cbs"], vibsuf=v["ibsuf"], vibsmun=v["ibsmun"], reducao=red)


SITUACOES_LEI = ["Redução prevista na lei", "Padrão nos dois", "Padrão – a lei prevê redução condicionada (conferir o texto do anexo)",
                 "Sem previsão legal para o cClassTrib usado", "Sem NCM – não dá para conferir"]


def tabela_enquadramento(con, data: str = DATA_REF) -> pd.DataFrame:
    """Enquadramento de cada par código + NCM vendido frente à tabela oficial (aba "Enquadramento x LC 214" do Excel)."""
    from . import banco
    tab = "beneficios_ncm" if banco.existe(con, "beneficios_ncm") else "beneficios"
    if not banco.existe(con, tab):
        return pd.DataFrame()
    cols = {r[1] for r in con.execute(f"PRAGMA table_info({tab})")}
    sel = ["item", "descricao", "ncm", "faturamento", "cclasstrib_final", "reducao_final"] + [c for c in ("origem", "critica_oficial") if c in cols]
    b = banco.ler(con, f"SELECT {', '.join(sel)} FROM {tab} WHERE faturamento > 0")
    if "origem" not in b:
        b["origem"] = "item"
    if "critica_oficial" not in b:
        b["critica_oficial"] = ""
    al = banco.ler(con, "SELECT item, alerta_ncm FROM beneficios") if "alerta_ncm" in {r[1] for r in con.execute("PRAGMA table_info(beneficios)")} \
        else pd.DataFrame(columns=["item", "alerta_ncm"])
    b = b.merge(al.drop_duplicates("item"), on="item", how="left")
    b["alerta_ncm"] = b["alerta_ncm"].fillna("")
    ncm = b["ncm"].fillna("").astype(str)
    valida = ncm.str.fullmatch(r"\d{8}") & (ncm != "00000000")
    prev, texto = {}, {}
    for n in ncm[valida].unique():
        o = opcoes(n, data)
        prev[n] = ", ".join(sorted({f"{r.cclasstrib} ({r.reducao:.0%})" for r in o.itertuples()}))
        texto[n] = " | ".join(sorted({f"Anexo {r.anexo} item {r.item_anexo}: {str(r.texto)[:140]}" for r in o.itertuples()}))[:400]
    b["previsto"] = ncm.map(prev).fillna("")
    b["texto_anexo"] = ncm.map(texto).fillna("")
    red = pd.to_numeric(b["reducao_final"], errors="coerce").fillna(0.0)
    sit = np.select([~valida, b["critica_oficial"].fillna("") != "", red > 0, b["previsto"].str.contains(r"\((?!0%)", regex=True)],
                    [SITUACOES_LEI[4], SITUACOES_LEI[3], SITUACOES_LEI[0], SITUACOES_LEI[2]], default=SITUACOES_LEI[1])
    b["situacao_lei"] = sit
    return b.sort_values("faturamento", ascending=False)[
        ["item", "descricao", "ncm", "faturamento", "cclasstrib_final", "reducao_final", "origem", "situacao_lei", "previsto", "texto_anexo",
         "critica_oficial", "alerta_ncm"]]


TIPOS_COM_REDUCAO = ("Padrão",)      # tipo de alíquota da tabela oficial em que a redução (0 a 1) é a do cálculo (alíquota × (1 − red))


def grupos_oficiais(data: str = DATA_REF) -> pd.DataFrame:
    """cClassTrib da tabela oficial (config/oficial/classificacoes_oficiais.csv) no formato de config/grupos_cclasstrib.csv: completa
    os grupos com os códigos da lei que a tabela local não traz. Só os de tipo de alíquota "Padrão" (alíquota de referência × (1 −
    redução)); os de alíquota fixa, uniforme ou sem alíquota ficam de fora (cálculo próprio – o item segue como cClassTrib desconhecido)."""
    cols = ["cclasstrib", "grupo", "reducao", "anexo", "artigo_lc214", "descricao"]
    t = _tabelas()
    if t is None:
        return pd.DataFrame(columns=cols)
    c = _vigente(t["classificacoes"], data)
    c = c[c["tipo_aliquota"].isin(TIPOS_COM_REDUCAO)].drop_duplicates("cclasstrib")
    red = pd.to_numeric(c["reducao"].astype(str).str.replace(",", "."), errors="coerce").fillna(0.0)
    grupo = np.where(red >= 0.9999, "Alíquota Zero", np.where(red <= 1e-9, "Alíquota Padrão",
                                                             [f"Redução {round(r * 100):.0f}%" for r in red]))
    an = t["vinculos"].drop_duplicates("cclasstrib").set_index("cclasstrib")["anexo"]
    anexo = c["cclasstrib"].map(an).fillna("")
    return pd.DataFrame({"cclasstrib": c["cclasstrib"].str.zfill(6).values, "grupo": grupo, "reducao": red.values,
                         "anexo": np.where(anexo != "", "Anexo " + anexo, "—"), "artigo_lc214": "—",
                         "descricao": c["descricao"].astype(str).values})
