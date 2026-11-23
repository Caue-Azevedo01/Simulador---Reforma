"""Modelo de DRE do cliente (planilha "Plano de Contas e Estrutura do DRE"): as linhas da DRE gerencial com os reduzidos de cada rubrica
(aba "Modelo DRE": B = Desp, C = Prov, D = Ver – reduzidos do Consinco; F = Conta – reduzido do RMS; G = descrição; H = 2025 do cliente)
e o plano de contas (aba "Plano de Contas": conta contábil × código reduzido). Base da DRE com créditos (dre_creditos.py)."""
from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd

from . import banco

T_LINHAS, T_PLANO = "dre_modelo_linhas", "dre_modelo_plano"


def _aba(wb, *nomes):
    for n in wb.sheetnames:
        if n.strip().upper() in {x.upper() for x in nomes}:
            return wb[n]
    raise ValueError(f"aba {nomes[0]!r} não encontrada no modelo de DRE")


def ler_planilha(arquivo: Path | str) -> tuple[pd.DataFrame, pd.DataFrame]:
    wb = openpyxl.load_workbook(arquivo, read_only=True, data_only=True)
    ws = _aba(wb, "Modelo DRE")
    red = lambda x: str(int(x)) if isinstance(x, (int, float)) else (str(x).strip() if x not in (None, "") else "")
    linhas = []
    for i, r in enumerate(ws.iter_rows(min_row=3, values_only=True), 3):
        r = list(r) + [None] * 12
        if all(v is None for v in r[:12]):
            continue
        h = r[7]
        linhas.append(dict(ordem=i, desp=red(r[1]), prov=red(r[2]), ver=red(r[3]), rms=red(r[5]), descricao=str(r[6] or "").strip(),
                           valor_cliente=float(h) if isinstance(h, (int, float)) else None, pct=int("(%)" in str(r[6] or "") or isinstance(h, str))))
    wp = _aba(wb, "Plano de Contas")
    plano = []
    for r in wp.iter_rows(min_row=2, values_only=True):
        if r and r[0] and r[2] not in (None, ""):
            plano.append(dict(conta=str(r[0]).strip(), descricao=str(r[1] or "").strip(), reduzido=red(r[2])))
    wb.close()
    return pd.DataFrame(linhas), pd.DataFrame(plano)


def importar(pasta: Path | str, arquivo: Path | str) -> dict:
    from .documentos import conectar
    linhas, plano = ler_planilha(arquivo)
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
