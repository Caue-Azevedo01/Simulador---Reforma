"""Árvore mercadológica do cliente (Departamento > Seção > Grupo > Subgrupo > Categoria, por código do produto).

Substitui o "tipo mercadológico" (capítulo da NCM) nas visões por categoria quando o cliente informa a própria árvore. Cada item
vendido é ligado à árvore em camadas, e a forma do vínculo fica registrada (coluna `vinculo`):
  1. código do produto (exato);
  2. descrição: a descrição da venda é o início de uma descrição da árvore (ou de um item já ligado) e aponta um único grupo
     – cobre relatórios que cortam a descrição (ex.: cupom com 20 caracteres);
  3. descrição semelhante com a mesma NCM: palavras em comum (aceita abreviação), entre os itens já ligados com a mesma NCM;
  4. NCM: grupo de maior receita entre os itens já ligados com a mesma NCM (aproximação);
  5. sem vínculo: "Sem classificação na árvore".
"""
from __future__ import annotations

import re
import unicodedata

import pandas as pd

from . import banco

NIVEIS = ["departamento", "secao", "grupo", "subgrupo", "categoria"]
SEM_CLASSE = "Sem classificação na árvore"
VINCULOS = ["código do produto", "descrição", "descrição semelhante + NCM", "NCM (aproximação)", "sem vínculo"]
# nomes aceitos por nível (sem acento e pontuação; exato primeiro, depois "começa com"). Cada ERP chama os níveis de um jeito:
# departamento/divisão, seção/setor, grupo/família, subgrupo/subfamília, código do produto/item/SKU.
_COLS = {"departamento": ("DEPARTAMENTO", "DEPART", "DEPTO", "DIVISAO", "DIRETORIA", "NIVEL 1"),
         "secao": ("SEÇÃO", "SECAO", "SEÇAO", "SETOR", "NIVEL 2"),
         "grupo": ("GRUPO", "FAMILIA", "GRUPO MERCADOLOGICO", "NIVEL 3"),
         "subgrupo": ("SUBGRUPO", "SUB GRUPO", "SUB-GRUPO", "SUBFAMILIA", "SUB FAMILIA", "NIVEL 4"),
         "categoria": ("CATEGORIA", "NIVEL 5"),
         "item": ("COD PRODUTO", "CÓD PRODUTO", "CODPRODUTO", "CODIGO PRODUTO", "CÓDIGO PRODUTO", "COD. PRODUTO", "COD ITEM", "CODIGO ITEM",
                  "CODITEM", "ITEM", "SKU", "CODIGO", "COD", "SEQPRODUTO", "PLU"),
         "descricao": ("DESCRIÇÃO", "DESCRICAO", "DESC PRODUTO", "DESCRICAO PRODUTO", "NOME PRODUTO", "PRODUTO"),
         "status": ("STATUS", "SITUAÇÃO", "SITUACAO", "ATIVO")}


def _norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "").upper()).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9 ]", " ", s)).strip()


def ler_arvore(df: pd.DataFrame) -> pd.DataFrame:
    """Planilha da árvore -> item, departamento, seção, grupo, subgrupo, categoria, descrição, status (uma linha por código)."""
    from .leitura import chave
    up = {c: _norm(c) for c in df.columns}
    col, usadas = {}, set()
    for k, nomes in _COLS.items():
        alvos = [_norm(n) for n in nomes]
        livres = [c for c in up if c not in usadas and not (k == "grupo" and up[c].startswith("SUB"))]   # GRUPO, não SUBGRUPO
        achou = next((c for a in alvos for c in livres if up[c] == a), None)                            # nome exato, na ordem dos nomes
        if achou is None:
            achou = next((c for a in alvos for c in livres if up[c].startswith(a + " ") or (len(a) >= 5 and up[c].startswith(a))), None)
        if achou is not None:
            col[k] = achou; usadas.add(achou)
    falta = [k for k in ("item", "grupo") if k not in col]
    if falta:
        nomes = {"item": "código do produto (COD PRODUTO, CODIGO, ITEM, SKU…)", "grupo": "grupo (GRUPO, FAMILIA…)"}
        raise ValueError("colunas não encontradas na árvore: " + "; ".join(nomes[k] for k in falta)
                         + f". Colunas do arquivo: {', '.join(str(c) for c in list(df.columns)[:20])} – renomeie o cabeçalho para um desses nomes")
    out = pd.DataFrame({"item": df[col["item"]].map(chave)})
    for k in NIVEIS + ["descricao", "status"]:
        out[k] = df[col[k]].astype(str).str.strip().replace({"nan": "", "None": ""}) if k in col else ""
    out = out[out["item"] != ""]
    # código repetido: fica o ATIVO (se houver status)
    out["_ord"] = (~out["status"].str.upper().str.startswith("ATIV")).astype(int)
    return out.sort_values("_ord").drop_duplicates("item").drop(columns="_ord").reset_index(drop=True)


def vincular(con) -> pd.DataFrame:
    """Liga cada item vendido (view `saidas`) à árvore (view `arvore_produtos`), em camadas. Devolve uma linha por item."""
    arv = banco.ler(con, "SELECT * FROM arvore_produtos")
    if banco.existe(con, "beneficios"):      # no processamento: um registro por item já resumido (sem varrer as vendas de novo)
        itens = banco.ler(con, "SELECT item, descricao, ncm, faturamento AS rb FROM beneficios WHERE linhas > 0")
    else:
        vend = banco.ler(con, """SELECT item, descricao, ncm, SUM(receita_bruta) AS rb FROM saidas GROUP BY item, descricao, ncm""")
        vend = vend.sort_values("rb", ascending=False)
        itens = vend.groupby("item", as_index=False).agg(descricao=("descricao", "first"), ncm=("ncm", "first"), rb=("rb", "sum"))
    a = arv.set_index("item")
    out = itens[["item"]].copy()
    for k in NIVEIS:
        out[k] = itens["item"].map(a[k])
    out["vinculo"] = out["grupo"].notna().map({True: VINCULOS[0], False: ""})
    ok = out["grupo"].notna()
    # itens ligados (pelo código): referência para as demais camadas (descrição, NCM e receita)
    lig = itens[ok.values].merge(out[ok][["item"] + NIVEIS], on="item")
    ref = pd.concat([arv[["descricao"] + NIVEIS].assign(ncm="", rb=0.0), lig[["descricao"] + NIVEIS + ["ncm", "rb"]]], ignore_index=True)
    ref["d"] = ref["descricao"].map(_norm)
    falta = ~ok
    if falta.any():                                          # 2. descrição (prefixo único)
        q = itens[falta.values].assign(d=lambda x: x["descricao"].map(_norm))
        q["n"] = q["d"].str.len()
        achados = {}
        for n, g in q[q["n"] >= 8].groupby("n"):
            pre = ref.assign(k=ref["d"].str[:n]).groupby("k")
            uni = pre["grupo"].nunique()
            prim = pre[NIVEIS].first()
            for it, d in zip(g["item"], g["d"]):
                if uni.get(d, 0) == 1:
                    achados[it] = prim.loc[d]
        if achados:
            df_ = pd.DataFrame(achados).T
            out = out.set_index("item")
            out.loc[df_.index, NIVEIS] = df_[NIVEIS].values
            out.loc[df_.index, "vinculo"] = VINCULOS[1]
            out = out.reset_index()
    falta = out["grupo"].isna()
    if falta.any() and len(lig):                             # 3. descrição semelhante com a mesma NCM
        tok = lambda s: set(_norm(s).split())

        def sim(t1, t2):
            hit = sum(1 for x in t1 if any(y == x or (len(x) >= 3 and len(y) >= 3 and (y.startswith(x) or x.startswith(y))) for y in t2))
            return hit / max(len(t1), 1)
        # candidatos: itens ligados com a mesma NCM e a 1ª palavra começando igual (3 letras) – evita comparar com a NCM inteira
        prim = lambda s: (_norm(s).split() or [""])[0][:3]
        por_ncm = {}
        for (ncm_, p_), g in lig.assign(p=lig["descricao"].map(prim)).groupby(["ncm", "p"]):
            por_ncm[(ncm_, p_)] = list(zip(g["descricao"].map(tok), g["grupo"], g["rb"], g.index))
        q = itens[falta.values]
        novos = {}
        for it, d, ncm in zip(q["item"], q["descricao"], q["ncm"]):
            cand = por_ncm.get((ncm, prim(d)))
            if not cand:
                continue
            t = tok(d)
            notas = [(sim(t, tc), gr, rb, ix) for tc, gr, rb, ix in cand]
            melhor = max(n for n, *_ in notas)
            if melhor < 0.6:
                continue
            top = [x for x in notas if x[0] == melhor]          # empate: o grupo de maior receita entre os mais parecidos
            soma = {}
            for _, gr, rb, _ in top:
                soma[gr] = soma.get(gr, 0) + rb
            gr = max(soma, key=soma.get)
            ix = max((x for x in top if x[1] == gr), key=lambda x: x[2])[3]
            novos[it] = ix
        if novos:
            out = out.set_index("item")
            out.loc[list(novos), NIVEIS] = lig.loc[list(novos.values()), NIVEIS].values
            out.loc[list(novos), "vinculo"] = VINCULOS[2]
            out = out.reset_index()
    falta = out["grupo"].isna()
    if falta.any() and len(lig):                             # 4. NCM: grupo de maior receita da NCM
        g = lig.groupby(["ncm"] + NIVEIS, dropna=False)["rb"].sum().reset_index().sort_values("rb", ascending=False).drop_duplicates("ncm")
        g = g.set_index("ncm")
        ncm = out.loc[falta, "item"].map(itens.set_index("item")["ncm"])
        tem = ncm.isin(g.index)
        ix = falta[falta].index[tem.values]
        for k in NIVEIS:
            out.loc[ix, k] = ncm[tem].map(g[k]).values
        out.loc[ix, "vinculo"] = VINCULOS[3]
    falta = out["grupo"].isna()
    out.loc[falta, NIVEIS] = SEM_CLASSE
    out.loc[falta, "vinculo"] = VINCULOS[4]
    for k in NIVEIS:
        out[k] = out[k].fillna("").replace("", SEM_CLASSE)
    return out


def aplicar(con, b: pd.DataFrame) -> pd.DataFrame:
    """Colunas da árvore na base de vendas (arv_*), se o projeto tiver a árvore vinculada."""
    if not banco.existe(con, "arvore_itens") or b.empty:
        return b
    m = banco.ler(con, "SELECT item, departamento, secao, grupo, subgrupo FROM arvore_itens").set_index("item")
    for k in ("departamento", "secao", "grupo", "subgrupo"):
        b["arv_" + k] = b["item"].map(m[k]).fillna(SEM_CLASSE)
    return b
