"""DRE gerencial do cliente: cada conta contábil (rubrica) ligada ao grupo e ao detalhamento da DRE gerencial. Quando o projeto tem o
mapa, a DRE do módulo 2 é montada por ele (linhas = detalhamento, agrupadas pelo grupo), no lugar dos grupos da DRE vindos do vínculo
da ECD.

Layout da planilha (config/dre_gerencial_layout.csv – parametro;valor; sem o arquivo, o padrão LAYOUT_PADRAO): aba, colunas (letras do
Excel) do sistema contábil, da conta, do código reduzido, da descrição, da empresa, do detalhamento, do grupo e do bloco da DRE (lucro
bruto, despesas, abaixo do EBITDA); sistema_anterior = sistema que perde no empate (troca de ERP no ano).
Grupos (config/dre_gerencial_grupos.csv – bloco;grupo;fora_da_dre): ordem dos grupos em cada bloco e os que ficam fora da DRE
operacional (resultado financeiro, IR/CSLL...). Sem o arquivo, o padrão genérico FORA_DA_DRE / ORDEM_T.
Uma conta com mais de um detalhamento/grupo (o cliente abre a conta em sub-rubricas que a ECD não tem) fica com o mais frequente, com
preferência pelo sistema atual; a conta é marcada como "dividida" para conferência.
"""
from __future__ import annotations

import warnings
from pathlib import Path

import pandas as pd

from . import banco

TABELA = "dre_gerencial"
ARQ_LAYOUT, ARQ_GRUPOS = "dre_gerencial_layout.csv", "dre_gerencial_grupos.csv"
LAYOUT_PADRAO = dict(aba="", col_sistema="A", col_conta="B", col_reduzido="C", col_descricao="D", col_empresa="I", col_pacote="N",
                     col_grupo="T", col_bloco="U", sistema_anterior="", bloco_lucro_bruto="Lucro Bruto",
                     bloco_despesas="Despesas Totais", bloco_lucro_liquido="Lucro Liquido")
BLOCO_LB, BLOCO_DESP, BLOCO_LL = LAYOUT_PADRAO["bloco_lucro_bruto"], LAYOUT_PADRAO["bloco_despesas"], LAYOUT_PADRAO["bloco_lucro_liquido"]
# padrão genérico (sem config/dre_gerencial_grupos.csv): grupos fora da DRE operacional – o módulo 2 para no resultado operacional (EBIT)
FORA_DA_DRE = ("Resultado Financeiro", "IRPJ/CSLL")
ORDEM_T = {BLOCO_LB: ["Custo da mercadoria vendida", "Quebras e Perdas", "Embalagens", "Deduções"],
           BLOCO_DESP: ["Despesas com Pessoal", "Aluguel", "Manutenção", "Outras Despesas/Receitas Op."],
           BLOCO_LL: ["Depreciação & Amortização", "Receitas não Operacionais"]}
SEM_GRUPO = "Sem classificação gerencial"
_SIM = ("1", "S", "SIM")


def _nz(s) -> str:
    from .despesas import normaliza
    return normaliza(s)


def _cfg(cfg=None, pasta=None):
    from .config import Configuracao
    if cfg is not None:
        return cfg
    return Configuracao(projeto=Path(pasta)) if pasta else Configuracao()


def parametros(arquivo: str, padrao: dict, cfg=None) -> dict:
    """Tabela parametro;valor da config (projeto ou global) sobre o padrão; valores vazios mantêm o padrão."""
    cfg = _cfg(cfg)
    p = dict(padrao)
    if cfg.existe(arquivo):
        t = cfg.ler(arquivo)
        p.update({str(k).strip(): str(v).strip() for k, v in zip(t["parametro"], t["valor"]) if str(k).strip() and str(v).strip()})
    return p


def layout(cfg=None) -> dict:
    return parametros(ARQ_LAYOUT, LAYOUT_PADRAO, cfg)


def blocos(cfg=None) -> tuple[str, str, str]:
    """Nomes dos blocos (lucro bruto, despesas, abaixo do EBITDA) como aparecem na planilha do cliente."""
    p = layout(cfg)
    return p["bloco_lucro_bruto"], p["bloco_despesas"], p["bloco_lucro_liquido"]


def grupos(cfg=None) -> tuple[tuple, dict]:
    """(grupos fora da DRE operacional, ordem dos grupos por bloco) – config/dre_gerencial_grupos.csv ou o padrão genérico."""
    cfg = _cfg(cfg)
    if not cfg.existe(ARQ_GRUPOS):
        lb, de, ll = blocos(cfg)
        return FORA_DA_DRE, {lb: list(ORDEM_T[BLOCO_LB]), de: list(ORDEM_T[BLOCO_DESP]), ll: list(ORDEM_T[BLOCO_LL])}
    t = cfg.ler(ARQ_GRUPOS)
    f_ = t["fora_da_dre"] if "fora_da_dre" in t.columns else pd.Series("0", index=t.index)
    fora = tuple(str(g).strip() for g, f in zip(t["grupo"], f_) if str(f).strip().upper() in _SIM)
    ordem: dict = {}
    for b, g, f in zip(t["bloco"], t["grupo"], f_):
        if str(b).strip() and str(f).strip().upper() not in _SIM:
            ordem.setdefault(str(b).strip(), []).append(str(g).strip())
    return fora, ordem


def fora_da_dre(cfg=None) -> tuple:
    return grupos(cfg)[0]


def ordem_t(cfg=None) -> dict:
    return grupos(cfg)[1]


def eh_fora(s: pd.Series, cfg=None) -> pd.Series:
    """Grupo fora da DRE operacional (comparação sem acento nem caixa)."""
    alvo = {_nz(g) for g in fora_da_dre(cfg)}
    return s.astype(str).map(_nz).isin(alvo)


def _col(i: int) -> str:
    """Índice da coluna (0 = A) → letra do Excel (A…Z, AA…AZ, BA…)."""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def ler_planilha(arquivo: Path | str, bandeira: str | None = None, aba: str | None = None, cfg=None) -> pd.DataFrame:
    """Uma linha por conta: conta, descricao, sistema, grupo, pacote (detalhamento), bloco, dividida (mais de um detalhamento/grupo no
    cliente). bandeira = empresa da coluna de empresa (sem informar: a de mais contas). Layout por config/dre_gerencial_layout.csv."""
    p = layout(cfg)
    aba = aba or p["aba"] or 0
    d = pd.read_excel(arquivo, sheet_name=aba, dtype=str).fillna("")
    d.columns = [_col(i) for i in range(len(d.columns))]
    col = {k: p[f"col_{k}"].strip().upper() for k in ("sistema", "conta", "reduzido", "descricao", "empresa", "pacote", "grupo", "bloco")}
    falta = [f"{k} ({c})" for k, c in col.items() if c not in d.columns and k not in ("reduzido", "empresa", "sistema")]
    if falta:
        raise ValueError("colunas da DRE gerencial não encontradas na planilha: " + ", ".join(falta) + f" – ajuste config/{ARQ_LAYOUT}")
    d = pd.DataFrame({k: (d[c] if c in d.columns else "") for k, c in col.items()})
    for c in col:
        d[c] = d[c].astype(str).str.strip()
    if not bandeira:
        emp = d.loc[d["empresa"] != "", "empresa"].value_counts()
        bandeira = str(emp.index[0]) if len(emp) else ""
    if bandeira:
        d = d[d["empresa"].str.upper() == bandeira.strip().upper()].copy()
    d["conta"] = d["conta"].str.replace(r"\D", "", regex=True)
    d = d[d["conta"] != ""]
    ant = _nz(p["sistema_anterior"])
    d["atual"] = (d["sistema"].map(_nz) != ant).astype(int) if ant else 1      # o sistema atual prevalece no empate

    def escolhe(g: pd.DataFrame) -> pd.Series:
        g = g[(g["pacote"] != "") | (g["grupo"] != "")] if ((g["pacote"] != "") | (g["grupo"] != "")).any() else g
        cont = g.groupby(["pacote", "grupo", "bloco"]).agg(n=("sistema", "size"), atual=("atual", "max")).reset_index()
        top = cont.sort_values(["n", "atual"], ascending=False).iloc[0]
        return pd.Series(dict(descricao=g["descricao"].iloc[0], sistema="/".join(sorted(set(g["sistema"]))), pacote=top["pacote"],
                              grupo=top["grupo"], bloco=top["bloco"], dividida=int(len(cont) > 1)))

    if d.empty:
        m = pd.DataFrame(columns=["conta", "descricao", "sistema", "pacote", "grupo", "bloco", "dividida"])
    else:
        m = d.groupby("conta").apply(escolhe, include_groups=False).reset_index()
    m["bandeira"] = bandeira
    # reduzido original de cada conta por sistema – o modelo de DRE do cliente pode ser montado pelos reduzidos
    m.attrs["reduzidos"] = (d[["sistema", "reduzido", "conta", "descricao"]].query("reduzido != ''")
                            .drop_duplicates(["sistema", "reduzido"]))
    return m


def importar(pasta: Path | str, arquivo: Path | str, bandeira: str | None = None, aba: str | None = None, cfg=None) -> dict:
    from .documentos import conectar
    m = ler_planilha(arquivo, bandeira, aba, _cfg(cfg, pasta))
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
    """Reduzido original → conta contábil, por sistema, da planilha da DRE gerencial."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA}_reduzido") if banco.existe(con, TABELA + "_reduzido") else pd.DataFrame()
    finally:
        con.close()


def ler(pasta: Path | str, cfg=None) -> pd.DataFrame:
    """Mapa conta → grupo/detalhamento/bloco. attrs['cfg'] = configuração do projeto (layout e grupos usados por aplicar)."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        m = banco.ler(con, f"SELECT * FROM {TABELA}") if banco.existe(con, TABELA) else pd.DataFrame()
    finally:
        con.close()
    m.attrs["cfg"] = _cfg(cfg, pasta)
    return m


def aplicar(cl: pd.DataFrame, mapa: pd.DataFrame, cfg=None) -> pd.DataFrame:
    """Acrescenta ger_grupo, ger_pacote (detalhamento), ger_bloco e ger_linha (rótulo único da linha da DRE: o detalhamento, com o grupo
    entre parênteses quando o mesmo detalhamento aparece em mais de um grupo). O grupo da DRE (grupo_dre) passa a ser a linha gerencial;
    o grupo do vínculo da ECD fica em grupo_dre_ecd."""
    cfg = cfg if cfg is not None else mapa.attrs.get("cfg")
    _, b_desp, _ = blocos(cfg)
    cl = cl.copy()
    m = mapa.drop_duplicates("conta").set_index("conta")
    cl["ger_grupo"] = cl["conta"].map(m["grupo"]).fillna("")
    cl["ger_pacote"] = cl["conta"].map(m["pacote"]).fillna("")
    cl["ger_bloco"] = cl["conta"].map(m["bloco"]).fillna("")
    sem = (cl["ger_grupo"] == "") & (cl["ger_pacote"] == "")
    # grupo vazio: financeiro pelo detalhamento; sem mapa nenhum: grupo próprio nas despesas
    fin = (cl["ger_grupo"] == "") & cl["ger_pacote"].map(_nz).str.contains("FINANCEIR")
    g_fin = next((g for g in fora_da_dre(cfg) if "FINANCEIR" in _nz(g)), "Resultado Financeiro")
    cl.loc[fin, "ger_grupo"] = g_fin
    cl.loc[sem, ["ger_grupo", "ger_pacote", "ger_bloco"]] = [SEM_GRUPO, SEM_GRUPO, b_desp]
    cl.loc[cl["ger_grupo"] == "", "ger_grupo"] = cl["ger_pacote"]
    cl.loc[cl["ger_pacote"] == "", "ger_pacote"] = cl["ger_grupo"]
    cl.loc[(cl["ger_bloco"] == "") & ~eh_fora(cl["ger_grupo"], cfg), "ger_bloco"] = b_desp
    # rótulo único (sem diferenciar maiúsculas, como o SOMASE do Excel)
    par = cl[["ger_grupo", "ger_pacote"]].drop_duplicates()
    rep = par.groupby(par["ger_pacote"].str.upper())["ger_grupo"].transform("nunique") > 1
    par["ger_linha"] = par["ger_pacote"].where(~rep, par["ger_pacote"] + " (" + par["ger_grupo"] + ")")
    # o rótulo não pode coincidir com o de outra linha (nem com nomes de grupo usados como linha)
    cl = cl.merge(par, on=["ger_grupo", "ger_pacote"], how="left")
    cl["grupo_dre_ecd"] = cl["grupo_dre"]
    nao_op = ~cl["tipo"].isin(["operacao", "fora"])
    cl.loc[nao_op, "grupo_dre"] = cl.loc[nao_op, "ger_linha"]
    if cfg is not None:
        cl.attrs["cfg_gerencial"] = cfg            # layout e grupos do projeto para quem monta a DRE sem a config do projeto
    return cl


def cfg_de(cl: pd.DataFrame, cfg=None):
    """Configuração para a DRE gerencial: a informada, se for de projeto; senão a guardada por aplicar(); senão a informada."""
    if cfg is not None and getattr(cfg, "projeto", None):
        return cfg
    return cl.attrs.get("cfg_gerencial", cfg) if hasattr(cl, "attrs") else cfg


def ordem_grupos(bloco: str, grupos_, cfg=None) -> list[str]:
    """Grupos do bloco na ordem da config (comparação sem acento nem caixa); os demais em ordem alfabética depois."""
    ordem = ordem_t(cfg)
    pref = next((v for k, v in ordem.items() if _nz(k) == _nz(bloco)), [])
    gs = list(dict.fromkeys(grupos_))
    pos = {_nz(g): i for i, g in enumerate(pref)}
    dentro = sorted((g for g in gs if _nz(g) in pos), key=lambda g: pos[_nz(g)])
    return dentro + sorted(g for g in gs if _nz(g) not in pos)


def avisa_blocos(blocos_dados, cfg=None) -> list[str]:
    """Blocos da planilha que não são nenhum dos três configurados (as linhas deles não entram na DRE): aviso."""
    conhecidos = {_nz(b) for b in blocos(cfg)}
    fora = sorted({str(b) for b in blocos_dados if str(b).strip() and _nz(b) not in conhecidos})
    if fora:
        warnings.warn("DRE gerencial: bloco(s) desconhecido(s) " + ", ".join(repr(b) for b in fora) + " – as linhas deles ficam fora da DRE; "
                      f"ajuste os nomes em config/{ARQ_LAYOUT} (bloco_lucro_bruto, bloco_despesas, bloco_lucro_liquido)", stacklevel=2)
    return fora
