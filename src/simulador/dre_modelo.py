"""Modelo de DRE do cliente: as linhas da DRE gerencial com os códigos reduzidos de cada rubrica e o plano de contas (conta contábil ×
código reduzido). Base da DRE com créditos (dre_creditos.py).

Layout (config/dre_modelo_layout.csv – parametro;valor; sem o arquivo, o padrão LAYOUT_PADRAO): aba do modelo e do plano, linha
inicial, colunas (letras do Excel) dos até três códigos reduzidos do sistema atual (red1–red3), do reduzido do sistema anterior
(red_anterior – troca de ERP no ano), da descrição e do valor do ano-base informado pelo cliente; colunas do plano (conta, descrição,
reduzido) e os rótulos dessas colunas no Excel. Internamente os códigos ficam em desp, prov, ver (reduzidos do sistema atual) e rms
(reduzido do sistema anterior) – nomes mantidos pela compatibilidade com os projetos já importados.
"""
from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd

from . import banco

T_LINHAS, T_PLANO = "dre_modelo_linhas", "dre_modelo_plano"
ARQ_LAYOUT = "dre_modelo_layout.csv"
LAYOUT_PADRAO = dict(aba_modelo="Modelo DRE", aba_plano="Plano de Contas", linha_inicial="3", col_red1="B", col_red2="C", col_red3="D",
                     col_red_anterior="F", col_descricao="G", col_valor="H", plano_linha_inicial="2", plano_col_conta="A",
                     plano_col_descricao="B", plano_col_reduzido="C", rotulo_red1="Reduzido 1", rotulo_red2="Reduzido 2",
                     rotulo_red3="Reduzido 3", rotulo_red_anterior="Reduzido (sistema anterior)", sistema_anterior="")


def layout(cfg=None) -> dict:
    from .dre_gerencial import parametros
    return parametros(ARQ_LAYOUT, LAYOUT_PADRAO, cfg)


def rotulos(cfg=None) -> list[str]:
    """Rótulos das colunas desp, prov, ver e rms no Excel."""
    p = layout(cfg)
    return [p["rotulo_red1"], p["rotulo_red2"], p["rotulo_red3"], p["rotulo_red_anterior"]]


def _idx(letra: str) -> int:
    """Letra da coluna do Excel → índice (A = 0)."""
    n = 0
    for ch in str(letra).strip().upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _aba(wb, *nomes):
    for n in wb.sheetnames:
        if n.strip().upper() in {x.strip().upper() for x in nomes}:
            return wb[n]
    raise ValueError(f"aba {nomes[0]!r} não encontrada no modelo de DRE (ajuste config/{ARQ_LAYOUT})")


def ler_planilha(arquivo: Path | str, cfg=None) -> tuple[pd.DataFrame, pd.DataFrame]:
    p = layout(cfg)
    wb = openpyxl.load_workbook(arquivo, read_only=True, data_only=True)
    ws = _aba(wb, p["aba_modelo"])
    red = lambda x: str(int(x)) if isinstance(x, (int, float)) else (str(x).strip() if x not in (None, "") else "")
    c1, c2, c3, ca, cd, cv = (_idx(p[k]) for k in ("col_red1", "col_red2", "col_red3", "col_red_anterior", "col_descricao", "col_valor"))
    larg = max(c1, c2, c3, ca, cd, cv) + 1
    linhas = []
    for i, r in enumerate(ws.iter_rows(min_row=int(p["linha_inicial"]), values_only=True), int(p["linha_inicial"])):
        r = list(r) + [None] * larg
        if all(v is None for v in r[:larg]):
            continue
        h, ds = r[cv], str(r[cd] or "").strip()
        # % só pela descrição: valor em texto (célula vazia formatada, "-") não vira linha de percentual
        linhas.append(dict(ordem=i, desp=red(r[c1]), prov=red(r[c2]), ver=red(r[c3]), rms=red(r[ca]), descricao=ds,
                           valor_cliente=float(h) if isinstance(h, (int, float)) else None, pct=int("(%)" in ds)))
    wp = _aba(wb, p["aba_plano"])
    pc, pdsc, pr = (_idx(p[k]) for k in ("plano_col_conta", "plano_col_descricao", "plano_col_reduzido"))
    plano = []
    for r in wp.iter_rows(min_row=int(p["plano_linha_inicial"]), values_only=True):
        r = list(r or ()) + [None] * (max(pc, pdsc, pr) + 1)
        if r[pc] and r[pr] not in (None, ""):
            plano.append(dict(conta=str(r[pc]).strip(), descricao=str(r[pdsc] or "").strip(), reduzido=red(r[pr])))
    wb.close()
    return pd.DataFrame(linhas), pd.DataFrame(plano, columns=["conta", "descricao", "reduzido"])


def importar(pasta: Path | str, arquivo: Path | str, cfg=None) -> dict:
    from .config import Configuracao
    from .documentos import conectar
    cfg = cfg if cfg is not None else Configuracao(projeto=Path(pasta))
    linhas, plano = ler_planilha(arquivo, cfg)
    linhas["arquivo"] = str(arquivo)
    con = conectar(pasta)
    try:
        banco.gravar(con, T_LINHAS, linhas, substituir=True)
        banco.gravar(con, T_PLANO, plano, substituir=True)
        con.commit()
    finally:
        con.close()
    folhas = linhas[(linhas[["desp", "prov", "ver", "rms"]] != "").any(axis=1)]
    return dict(linhas=int(len(linhas)), rubricas=int(len(folhas)), contas_plano=int(len(plano)))


def ler(pasta: Path | str) -> tuple[pd.DataFrame, pd.DataFrame]:
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(), pd.DataFrame()
    con = conectar(pasta)
    try:
        if not banco.existe(con, T_LINHAS):
            return pd.DataFrame(), pd.DataFrame()
        return banco.ler(con, f"SELECT * FROM {T_LINHAS} ORDER BY ordem"), banco.ler(con, f"SELECT * FROM {T_PLANO}")
    finally:
        con.close()
