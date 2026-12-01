"""Pendências para tratar com o cliente (Excel à parte, depois do processamento):

1. Itens com custo localizado, mas sem classificação pelo código na árvore do cliente – com o grupo/subgrupo sugerido pelo sistema
   (descrição ou NCM) e colunas em branco para o cliente informar o correto.
2. Itens sem custo localizado (toda ou parte da receita do item), com o motivo provável a partir das entradas do banco.
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter

from . import banco
from .config import Configuracao
from .exportacao import fechar_xlsx

NAVY = "#002366"


def _vendas_por_item(con) -> pd.DataFrame:
    v = banco.ler(con, """SELECT s.item, c.com_custo, COUNT(*) AS linhas, SUM(s.receita_bruta) AS receita, COUNT(DISTINCT s.loja) AS lojas,
                                 MIN(s.periodo) AS primeiro_mes, MAX(s.periodo) AS ultimo_mes
                          FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id GROUP BY s.item, c.com_custo""")
    p = v.pivot_table(index="item", columns="com_custo", values=["receita", "linhas"], aggfunc="sum", fill_value=0)
    out = pd.DataFrame(index=p.index)
    out["receita_com_custo"] = p[("receita", 1)] if ("receita", 1) in p else 0.0
    out["receita_sem_custo"] = p[("receita", 0)] if ("receita", 0) in p else 0.0
    out["linhas_sem_custo"] = p[("linhas", 0)] if ("linhas", 0) in p else 0
    g = v.groupby("item").agg(linhas=("linhas", "sum"), lojas=("lojas", "max"), primeiro_mes=("primeiro_mes", "min"), ultimo_mes=("ultimo_mes", "max"))
    out = out.join(g)
    out["receita"] = out["receita_com_custo"] + out["receita_sem_custo"]
    ben = banco.ler(con, "SELECT item, descricao, ncm, grupo AS grupo_cclasstrib, categoria_is FROM beneficios").drop_duplicates("item").set_index("item")
    return out.join(ben).reset_index()


def _motivo_sem_custo(con, cfg: Configuracao, itens: pd.DataFrame) -> pd.DataFrame:
    """Diagnóstico pelas entradas do banco: sem entrada; só entradas que não são compra para revenda; compra só depois da venda."""
    if itens.empty or not banco.existe(con, "entradas"):
        return itens.assign(motivo="")
    con.execute("DROP TABLE IF EXISTS temp.itens_pend")
    con.execute("CREATE TEMP TABLE itens_pend (item TEXT PRIMARY KEY)")
    con.executemany("INSERT OR IGNORE INTO temp.itens_pend VALUES (?)", [(str(i),) for i in itens["item"]])
    cfops = set(cfg.cfop_compras()["cfop"].map(lambda x: str(int(x)))) | set(cfg.cfop_transferencias()["cfop"].map(lambda x: str(int(x))))
    e = banco.ler(con, """SELECT item, cfop, COUNT(*) AS n, MIN(periodo) AS primeira, SUM(quantidade) AS q, SUM(vl_liquido) AS v
                          FROM entradas WHERE item IN (SELECT item FROM temp.itens_pend) GROUP BY item, cfop""")
    e["revenda"] = e["cfop"].isin(cfops)
    tot = e.groupby("item")["n"].sum()
    rev = e[e["revenda"]].groupby("item").agg(n=("n", "sum"), primeira=("primeira", "min"), q=("q", "sum"), v=("v", "sum"))
    outros = e[~e["revenda"]].sort_values("n", ascending=False).groupby("item")["cfop"].apply(lambda s: ", ".join(s.astype(str).head(4)))
    mot, det = [], []
    for r in itens.itertuples():
        it = r.item
        if it not in tot.index:
            mot.append("Nenhuma entrada do item"); det.append("código sem nota de compra no período importado (outro código na compra, "
                                                              "produção própria, transferência sem nota ou compra fora do período)")
        elif it not in rev.index:
            mot.append("Só entradas que não são compra nem transferência"); det.append(f"CFOP das entradas: {outros.get(it, '')}")
        elif (rev.loc[it, "q"] <= 0) or (rev.loc[it, "v"] <= 0):
            mot.append("Compra com quantidade ou valor zerado"); det.append("conferir a quantidade e o valor das notas de compra")
        elif str(rev.loc[it, "primeira"] or "") > str(r.ultimo_mes or ""):
            mot.append("Compra só depois da venda"); det.append(f"primeira compra para revenda em {rev.loc[it, 'primeira']}; última venda em {r.ultimo_mes}")
        else:
            mot.append("Compra fora do mês/janela da venda"); det.append("há compra para revenda, mas não até o mês da venda dentro da janela de custo")
    return itens.assign(motivo=mot, detalhe=det)


def _ncm_invalida(con, v: pd.DataFrame) -> pd.DataFrame:
    """Itens vendidos com NCM inválida (vazia, fora de 8 dígitos ou 00000000), com a NCM de item de mesma descrição, se houver."""
    if not banco.existe(con, "beneficios"):
        return pd.DataFrame()
    b = banco.ler(con, "SELECT item, descricao, ncm, faturamento, linhas, cclasstrib_final, situacao, descricao_situacao FROM beneficios")
    ncm = b["ncm"].fillna("").astype(str)
    ok = ncm.str.fullmatch(r"\d{8}") & (ncm != "00000000")
    inv = b[~ok & (b["linhas"].fillna(0) > 0)].copy()
    if inv.empty:
        return inv
    chave = b["descricao"].fillna("").astype(str).str.strip().str.upper()
    sug = (b[ok].assign(chave=chave[ok]).groupby(["chave", "ncm"])["faturamento"].sum().reset_index()
           .sort_values("faturamento", ascending=False).drop_duplicates("chave").set_index("chave")["ncm"])
    inv["ncm_mesma_descricao"] = inv["descricao"].fillna("").astype(str).str.strip().str.upper().map(sug).fillna("")
    inv["como"] = np.where(inv["situacao"] == "SISTEMA_POR_DESCRICAO", "Pela descrição (itens iguais com NCM)",
                           np.where(inv["situacao"] == "REVISADO", "Revisão do usuário", "Alíquota padrão (sem NCM)"))
    extra = [c for c in ("item", "lojas", "primeiro_mes", "ultimo_mes") if c in v.columns]
    if len(extra) > 1:
        inv = inv.merge(v[extra].drop_duplicates("item"), on="item", how="left")
    return inv.sort_values("faturamento", ascending=False)


def gerar_pendencias(con, destino: str | Path, cfg: Configuracao | None = None, cliente: str = "") -> dict:
    cfg = cfg or Configuracao(); destino = Path(destino)
    if not banco.existe(con, "custos_saidas"):
        raise RuntimeError("o projeto ainda não foi processado (o custo é apurado no processamento)")
    v = _vendas_por_item(con)
    tem_arv = banco.existe(con, "arvore_itens")
    if tem_arv:
        a = banco.ler(con, "SELECT * FROM arvore_itens").drop_duplicates("item")
        v = v.merge(a, on="item", how="left")
    # 1. com custo e sem classificação pelo código
    sc = v[(v["receita_com_custo"] > 0) & ((v["vinculo"] != "código do produto") if tem_arv else True)].copy()
    sc = sc.sort_values("receita_com_custo", ascending=False)
    # 2. sem custo (toda ou parte da receita do item)
    sem = v[v["receita_sem_custo"] > 0].copy().sort_values("receita_sem_custo", ascending=False)
    sem["pct_sem_custo"] = sem["receita_sem_custo"] / sem["receita"].where(sem["receita"] != 0)
    sem = _motivo_sem_custo(con, cfg, sem)
    inv = _ncm_invalida(con, v)

    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    tit = wb.add_format({"bold": True, "font_size": 14, "font_color": NAVY}); sub = wb.add_format({"italic": True, "font_color": "#667085"})
    hd = wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter"})
    hd_in = wb.add_format({"bold": True, "font_color": NAVY, "bg_color": "#FFF4CC", "border": 1, "text_wrap": True, "valign": "vcenter"})
    rs = wb.add_format({"num_format": "#,##0.00"}); pct = wb.add_format({"num_format": "0.0%"}); inp = wb.add_format({"bg_color": "#FFF4CC"})

    def aba(nome, titulo, nota, df, cols, entrada=()):
        ws = wb.add_worksheet(nome)
        ws.write(0, 0, titulo, tit); ws.write(1, 0, nota, sub)
        for j, (c, rot, f, larg) in enumerate(cols):
            ws.write(3, j, rot, hd_in if c in entrada else hd)
            ws.set_column(j, j, larg, f)
        for i, r in enumerate(df.itertuples(index=False), 4):
            d = r._asdict()
            for j, (c, _, f, _) in enumerate(cols):
                x = d.get(c, "")
                if c in entrada:
                    ws.write_blank(i, j, None, inp)
                elif isinstance(x, float) and pd.isna(x):
                    ws.write_blank(i, j, None)
                else:
                    ws.write(i, j, x if not hasattr(x, "item") else x.item(), f)
        ws.autofilter(3, 0, 3 + len(df), len(cols) - 1); ws.freeze_panes(4, 2)

    ws = wb.add_worksheet("Resumo")
    ws.write(0, 0, f"Pendências de classificação e de custo – {cliente}".strip(" –"), tit)
    tot = float(v["receita"].sum() or 0)
    lin = [("Itens com custo e sem classificação pelo código na árvore", len(sc), float(sc["receita_com_custo"].sum()))
           if tem_arv else ("Árvore do cliente não importada – importe em “Árvore de produtos…” e processe", 0, 0.0),
           ("Itens sem custo localizado (toda ou parte da receita)", len(sem), float(sem["receita_sem_custo"].sum())),
           ("Itens com NCM inválida (vazia, fora de 8 dígitos ou 00000000)", len(inv), float(inv["faturamento"].sum()) if len(inv) else 0.0)]
    for j, c in enumerate(("Lista", "Itens", "Receita bruta", "% da receita")):
        ws.write(2, j, c, hd)
    for i, (n, q, r) in enumerate(lin, 3):
        ws.write(i, 0, n); ws.write(i, 1, q); ws.write(i, 2, r, rs); ws.write(i, 3, r / tot if tot else 0, pct)
    ws.set_column(0, 0, 70); ws.set_column(1, 3, 16)
    if len(sem):
        ws.write(8, 0, "Sem custo por motivo", hd); ws.write(8, 1, "Itens", hd); ws.write(8, 2, "Receita sem custo", hd)
        g = sem.groupby("motivo").agg(itens=("item", "size"), receita=("receita_sem_custo", "sum")).sort_values("receita", ascending=False)
        for i, (m, r) in enumerate(g.iterrows(), 9):
            ws.write(i, 0, m); ws.write(i, 1, int(r["itens"])); ws.write(i, 2, float(r["receita"]), rs)

    base = [("item", "Código do item", None, 12), ("descricao", "Descrição", None, 40), ("ncm", "NCM", None, 11)]
    if tem_arv:
        aba("Sem classificação (com custo)", "Itens com custo localizado e sem classificação pelo código na árvore do cliente",
            "Grupo/subgrupo sugeridos pelo sistema (por descrição ou NCM). Preencha as colunas amarelas com a classificação correta.", sc,
            base + [("receita_com_custo", "Receita com custo", rs, 15), ("receita", "Receita total", rs, 15), ("linhas", "Linhas de venda", None, 10),
                    ("lojas", "Lojas", None, 7), ("primeiro_mes", "Primeiro mês", None, 10), ("ultimo_mes", "Último mês", None, 10),
                    ("vinculo", "Como o sistema ligou", None, 24), ("departamento", "Departamento sugerido", None, 22),
                    ("secao", "Seção sugerida", None, 22), ("grupo", "Grupo sugerido", None, 26), ("subgrupo", "Subgrupo sugerido", None, 26),
                    ("grupo_ok", "Grupo correto (cliente)", None, 24), ("subgrupo_ok", "Subgrupo correto (cliente)", None, 24),
                    ("codigo_ok", "Código do item no cadastro atual (cliente)", None, 22)],
            entrada=("grupo_ok", "subgrupo_ok", "codigo_ok"))
    aba("Sem custo", "Itens sem custo localizado – vendas que ficam fora da simulação",
        "Motivo provável pelas notas de entrada do banco do projeto. Informe o código de compra correspondente ou o custo, se houver.", sem,
        base + [("receita_sem_custo", "Receita sem custo", rs, 15), ("pct_sem_custo", "% da receita do item sem custo", pct, 12),
                ("receita", "Receita total do item", rs, 15), ("linhas_sem_custo", "Linhas sem custo", None, 10), ("lojas", "Lojas", None, 7),
                ("primeiro_mes", "Primeiro mês", None, 10), ("ultimo_mes", "Último mês", None, 10), ("motivo", "Motivo provável", None, 34),
                ("detalhe", "Detalhe", None, 60), ("grupo_cclasstrib", "Grupo cClassTrib", None, 16), ("categoria_is", "Categoria do IS", None, 18)]
        + ([("grupo", "Grupo (árvore)", None, 24), ("vinculo", "Ligação com a árvore", None, 22)] if tem_arv else [])
        + [("codigo_compra", "Código de compra correspondente (cliente)", None, 22), ("custo_ok", "Custo unitário (cliente)", None, 16)],
        entrada=("codigo_compra", "custo_ok"))
    if len(inv):
        aba("NCM inválida", "Itens vendidos com NCM inválida no cadastro fiscal (vazia, fora de 8 dígitos ou 00000000)",
            "Sem NCM não há como enquadrar redução da LC 214/2025: o item é simulado pela descrição (quando outros itens iguais têm NCM) "
            "ou na alíquota padrão. Informe a NCM correta nas colunas amarelas e reprocesse.",
            inv, base[:2] + [("ncm", "NCM informada", None, 13), ("faturamento", "Receita", rs, 15), ("linhas", "Linhas de venda", None, 10),
                             ("lojas", "Lojas", None, 7), ("primeiro_mes", "Primeiro mês", None, 10), ("ultimo_mes", "Último mês", None, 10),
                             ("cclasstrib_final", "cClassTrib usado", None, 12), ("como", "Como foi simulado", None, 40),
                             ("ncm_mesma_descricao", "NCM de outro item com a mesma descrição", None, 22),
                             ("ncm_ok", "NCM correta (cliente)", None, 16)], entrada=("ncm_ok",))
    # 3. enquadramento sem lastro na tabela oficial da Receita (NCM fora do anexo do cClassTrib usado – erro REG-011 da calculadora)
    lei = pd.DataFrame()
    if "critica_oficial" in [r[1] for r in con.execute("PRAGMA table_info(beneficios)")]:
        lei = banco.ler(con, """SELECT item, descricao, ncm, faturamento, cclasstrib_final, grupo, situacao, revisao, critica_oficial
                                FROM beneficios WHERE COALESCE(critica_oficial, '') <> '' ORDER BY faturamento DESC""")
    if len(lei):
        from . import oficial
        lei["tipo"] = np.where(lei["critica_oficial"].str.startswith("Item sem NCM"), "Sem NCM – confirmar", "NCM fora do anexo")
        aba("Enquadramento sem lastro", "Itens cujo cClassTrib não tem previsão na tabela oficial da Receita para a NCM",
            f"Crítica igual à da calculadora oficial (erro REG-011). Fonte: {oficial.versao()}. Corrija a revisão ou confirme a NCM com o cliente.",
            lei, base + [("faturamento", "Receita", rs, 15), ("cclasstrib_final", "cClassTrib usado", None, 12), ("grupo", "Grupo", None, 16),
                         ("tipo", "Tipo", None, 18), ("critica_oficial", "Crítica (tabela oficial)", None, 80), ("revisao", "Revisão do usuário", None, 50),
                         ("cclasstrib_ok", "cClassTrib correto (revisor)", None, 18)], entrada=("cclasstrib_ok",))
    # 4. NCM provavelmente incorreta pela descrição (config/ncm_suspeitas.csv) – assunto para o cliente revisar o cadastro fiscal
    sus = pd.DataFrame()
    if "alerta_ncm" in [r[1] for r in con.execute("PRAGMA table_info(beneficios)")]:
        sus = banco.ler(con, """SELECT item, descricao, ncm, faturamento, cclasstrib_final, grupo, alerta_ncm FROM beneficios
                                WHERE COALESCE(alerta_ncm, '') <> '' ORDER BY faturamento DESC""")
    if len(sus):
        aba("NCM a confirmar", "Itens cuja descrição sugere outra NCM – a NCM correta pode dar redução da LC 214/2025",
            "O cálculo segue a NCM informada. Confirme com o cliente e, se for o caso, corrija o cadastro e reprocesse.",
            sus, base + [("faturamento", "Receita", rs, 15), ("cclasstrib_final", "cClassTrib usado", None, 12), ("grupo", "Grupo", None, 16),
                         ("alerta_ncm", "Por quê", None, 90), ("ncm_ok", "NCM correta (cliente)", None, 16)], entrada=("ncm_ok",))
    fechar_xlsx(wb, destino)
    return dict(ncm_a_confirmar=len(sus), receita_ncm_a_confirmar=float(sus["faturamento"].sum()) if len(sus) else 0.0,
                sem_classificacao=len(sc) if tem_arv else None, receita_sem_classificacao=float(sc["receita_com_custo"].sum()) if tem_arv else 0.0,
                sem_custo=len(sem), receita_sem_custo=float(sem["receita_sem_custo"].sum()),
                ncm_invalida=len(inv), receita_ncm_invalida=float(inv["faturamento"].sum()) if len(inv) else 0.0,
                sem_lastro_oficial=len(lei), receita_sem_lastro_oficial=float(lei["faturamento"].sum()) if len(lei) else 0.0)
