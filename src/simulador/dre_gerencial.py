"""DRE gerencial do cliente: cada conta contábil (rubrica) ligada ao grupo (coluna T – "Consolidação") e ao detalhamento (coluna N –
"PACOTE") da DRE gerencial. Quando o projeto tem o mapa, a DRE do módulo 2 é montada por ele (linhas = N, agrupadas por T),
no lugar dos grupos da DRE vindos do vínculo da ECD.

Planilha do cliente (tb_balancete.xlsx, aba tb_bl_consolidado): A = sistema (RMS até março, Consinco depois), B = código da conta,
I = bandeira (empresa), N = detalhamento, T = grupo, U = bloco da DRE (Lucro Bruto, Despesas Totais, Lucro Líquido).
Uma conta com mais de um N/T (o cliente abre a conta em sub-rubricas que a ECD não tem) fica com o mais frequente, com preferência
pelo sistema atual (Consinco); a conta é marcada como "dividida" para conferência.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from . import banco

TABELA = "dre_gerencial"
ABA_PADRAO = "tb_bl_consolidado"
BLOCO_LB, BLOCO_DESP, BLOCO_LL = "Lucro Bruto", "Despesas Totais", "Lucro Liquido"
# grupos (T) fora da DRE operacional: o módulo 2 para no resultado operacional (EBIT), sem financeiro e IR/CSLL
FORA_DA_DRE = ("Resultado Financeiro", "IRPJ/CSLL", "Ajuste a Valor Presente", "Antecipação a Fornecedores", "NÃO INCLUI")
ORDEM_T = {BLOCO_LB: ["Custo da mercadoria vendida", "Bonificações", "Quebras e Perdas", "Embalagens", "Deduções", "Receitas Serviços Financeiros"],
           BLOCO_DESP: ["Despesas com Pessoal", "PLR", "Aluguel", "Utilities", "Manutenção", "Mkt e Trade Mkt", "Outros custos op.",
                        "Outras Despesas/Receitas Op."],
           BLOCO_LL: ["Depreciação & Amortização", "G&A Holding Holding", "Receitas não Operacionais"]}
SEM_GRUPO = "Sem classificação gerencial"


def _col(i: int) -> str:
    return chr(65 + i) if i < 26 else "A" + chr(65 + i - 26)


def ler_planilha(arquivo: Path | str, bandeira: str | None = None, aba: str = ABA_PADRAO) -> pd.DataFrame:
    """Uma linha por conta: conta, descricao, sistema, grupo (T), pacote (N), bloco (U), dividida (mais de um N/T no cliente).
    bandeira = empresa da coluna I (sem informar: a de mais contas)."""
    d = pd.read_excel(arquivo, sheet_name=aba, dtype=str).fillna("")
    d.columns = [_col(i) for i in range(len(d.columns))]
    if not bandeira:
        bandeira = d.loc[d["I"].str.strip() != "", "I"].str.strip().value_counts().index[0]
    d = d[d["I"].str.strip().str.upper() == bandeira.strip().upper()].copy()
    d["conta"] = d["B"].str.replace(r"\D", "", regex=True)
    d = d[d["conta"] != ""]
    for c in ("N", "T", "U", "A", "D"):
        d[c] = d[c].str.strip()
    d["atual"] = (d["A"].str.upper() != "RMS").astype(int)      # RMS até março; o sistema atual prevalece no empate

    def escolhe(g: pd.DataFrame) -> pd.Series:
        g = g[(g["N"] != "") | (g["T"] != "")] if ((g["N"] != "") | (g["T"] != "")).any() else g
        cont = g.groupby(["N", "T", "U"]).agg(n=("A", "size"), atual=("atual", "max")).reset_index()
        top = cont.sort_values(["n", "atual"], ascending=False).iloc[0]
        return pd.Series(dict(descricao=g["D"].iloc[0], sistema="/".join(sorted(set(g["A"]))), pacote=top["N"], grupo=top["T"], bloco=top["U"],
                              dividida=int(len(cont) > 1)))

    m = d.groupby("conta").apply(escolhe, include_groups=False).reset_index()
    m["bandeira"] = bandeira
    # reduzido original (coluna C) de cada conta por sistema – a DRE do cliente é montada pelos reduzidos
    m.attrs["reduzidos"] = d[["A", "C", "conta", "D"]].rename(columns={"A": "sistema", "C": "reduzido", "D": "descricao"})         .assign(reduzido=lambda x: x["reduzido"].str.strip()).query("reduzido != ''").drop_duplicates(["sistema", "reduzido"])
    return m


def importar(pasta: Path | str, arquivo: Path | str, bandeira: str | None = None, aba: str = ABA_PADRAO) -> dict:
    from .documentos import conectar
    m = ler_planilha(arquivo, bandeira, aba)
    m["arquivo"] = str(arquivo)
    red = m.attrs.get("reduzidos", pd.DataFrame())
    con = conectar(pasta)
    try:
        banco.gravar(con, TABELA, m, substituir=True)
        if len(red):
            banco.gravar(con, TABELA + "_reduzido", red, substituir=True)
        con.commit()
    finally:
        con.close()
    return dict(contas=int(len(m)), divididas=int(m["dividida"].sum()), grupos=int(m["grupo"].nunique()), pacotes=int(m["pacote"].nunique()),
                bandeira=str(m["bandeira"].iloc[0]) if len(m) else "")


def reduzidos(pasta: Path | str) -> pd.DataFrame:
    """Reduzido original → conta contábil, por sistema (RMS/Consinco), da planilha da DRE gerencial."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA}_reduzido") if banco.existe(con, TABELA + "_reduzido") else pd.DataFrame()
    finally:
        con.close()


def ler(pasta: Path | str) -> pd.DataFrame:
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA}") if banco.existe(con, TABELA) else pd.DataFrame()
    finally:
        con.close()


def aplicar(cl: pd.DataFrame, mapa: pd.DataFrame) -> pd.DataFrame:
    """Acrescenta ger_grupo (T), ger_pacote (N), ger_bloco (U) e ger_linha (rótulo único da linha da DRE: o N, com o grupo entre
    parênteses quando o mesmo N aparece em mais de um grupo). O grupo da DRE (grupo_dre) passa a ser a linha gerencial; o grupo do
    vínculo da ECD fica em grupo_dre_ecd."""
    cl = cl.copy()
    m = mapa.drop_duplicates("conta").set_index("conta")
    cl["ger_grupo"] = cl["conta"].map(m["grupo"]).fillna("")
    cl["ger_pacote"] = cl["conta"].map(m["pacote"]).fillna("")
    cl["ger_bloco"] = cl["conta"].map(m["bloco"]).fillna("")
    sem = (cl["ger_grupo"] == "") & (cl["ger_pacote"] == "")
    # grupo vazio: financeiro pelo detalhamento; sem mapa nenhum: grupo próprio nas despesas
    fin = (cl["ger_grupo"] == "") & cl["ger_pacote"].str.upper().str.contains("FINANCEIR")
    cl.loc[fin, "ger_grupo"] = "Resultado Financeiro"
    cl.loc[sem, ["ger_grupo", "ger_pacote", "ger_bloco"]] = [SEM_GRUPO, SEM_GRUPO, BLOCO_DESP]
    cl.loc[cl["ger_grupo"] == "", "ger_grupo"] = cl["ger_pacote"]
    cl.loc[cl["ger_pacote"] == "", "ger_pacote"] = cl["ger_grupo"]
    cl.loc[(cl["ger_bloco"] == "") & ~cl["ger_grupo"].isin(FORA_DA_DRE), "ger_bloco"] = BLOCO_DESP
    # rótulo único (sem diferenciar maiúsculas, como o SOMASE do Excel)
    par = cl[["ger_grupo", "ger_pacote"]].drop_duplicates()
    rep = par.groupby(par["ger_pacote"].str.upper())["ger_grupo"].transform("nunique") > 1
    par["ger_linha"] = par["ger_pacote"].where(~rep, par["ger_pacote"] + " (" + par["ger_grupo"] + ")")
    # o rótulo não pode coincidir com o de outra linha (nem com nomes de grupo usados como linha)
    cl = cl.merge(par, on=["ger_grupo", "ger_pacote"], how="left")
    cl["grupo_dre_ecd"] = cl["grupo_dre"]
    nao_op = ~cl["tipo"].isin(["operacao", "fora"])
    cl.loc[nao_op, "grupo_dre"] = cl.loc[nao_op, "ger_linha"]
    return cl


def ordem_grupos(bloco: str, grupos) -> list[str]:
    pref = ORDEM_T.get(bloco, [])
    gs = list(dict.fromkeys(grupos))
    return [g for g in pref if g in gs] + sorted(g for g in gs if g not in pref)
