"""PASSO 2 – Processar benefícios.

(a) Valida o enquadramento de cada item nos Anexos da LC 214/2025 (isenção/alíquota zero e reduções de base/alíquota),
    comparando o cClassTrib do cadastro com a tabela de regras por NCM (config/regras_anexos_ncm.csv) e com a tabela de
    grupos (config/grupos_cclasstrib.csv);
(b) define o cClassTrib FINAL usado na simulação, conforme a política escolhida;
(c) classifica os itens sujeitos ao Imposto Seletivo (config/imposto_seletivo.csv).

Situações (coluna `situacao`):
  OK_PADRAO                   item sem benefício e NCM fora da tabela de regras
  OK_BENEFICIO                cClassTrib de benefício confirmado pela tabela de regras da NCM
  BENEFICIO_NAO_APROVEITADO   NCM consta da tabela de regras, mas o item está na alíquota padrão (oportunidade)
  BENEFICIO_SEM_LASTRO        item com benefício, mas a NCM não consta da tabela de regras (risco)
  DIVERGENCIA_CCLASSTRIB      item com benefício diferente do previsto para a NCM (ex.: 60% x zero)
  REDUCAO_INCOERENTE          % de redução informado no cadastro ≠ % do cClassTrib
  CCLASSTRIB_DESCONHECIDO     cClassTrib não existe na tabela de grupos
  NCM_INVALIDA                NCM ausente ou diferente de 8 dígitos
  NCM_COM_CONFLITO            a regra da NCM tem condição a conferir (coluna `conflito`): analisar pela descrição
  SISTEMA_CONDICIONAL         enquadrado pelo sistema por regra com condição a conferir (ex.: "sem adição de açúcar")
  SEM_CADASTRO                item vendido que não está no cadastro (simulado na alíquota padrão)
  REVISADO                    item revisado pelo usuário no painel (tabela `revisoes`): o cClassTrib escolhido prevalece
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

from . import banco
from .config import Configuracao

ROTULOS = {
    "OK_PADRAO": "OK – padrão", "OK_BENEFICIO": "OK – benefício confirmado", "BENEFICIO_NAO_APROVEITADO": "Oportunidade – benefício não aproveitado",
    "BENEFICIO_SEM_LASTRO": "Risco – benefício sem lastro na tabela", "DIVERGENCIA_CCLASSTRIB": "Risco – cClassTrib diferente do previsto",
    "REDUCAO_INCOERENTE": "Inconsistência – % de redução incoerente", "CCLASSTRIB_DESCONHECIDO": "Inconsistência – cClassTrib desconhecido",
    "NCM_INVALIDA": "Inconsistência – NCM inválida", "NCM_COM_CONFLITO": "Atenção – NCM com mais de um enquadramento", "SEM_CADASTRO": "Pendência – item sem cadastro",
    "SISTEMA_BENEFICIO": "Enquadrado pelo sistema – benefício do Anexo", "SISTEMA_PADRAO": "Enquadrado pelo sistema – alíquota padrão",
    "NCM_DIVERGENTE_VENDAS": "Atenção – item vendido com mais de uma NCM",
    "SISTEMA_CONDICIONAL": "Enquadrado pelo sistema – conferir condição do Anexo",
    "REVISADO": "OK – revisado pelo usuário",
    "SISTEMA_POR_DESCRICAO": "Enquadrado pelo sistema – sem NCM, pela descrição de itens iguais",
}
SITUACOES_OK = ("OK_PADRAO", "OK_BENEFICIO", "SISTEMA_BENEFICIO", "SISTEMA_PADRAO", "REVISADO")
PADRAO = "000001"
POLITICA_LEGADA = {"regra": "sistema", "cadastro": "informado", "cadastro_validado": "informado_validado"}


def regra_por_ncm(ncm: pd.Series, regras: pd.DataFrame, descricao: pd.Series | None = None) -> tuple[pd.Series, pd.Series]:
    """Enquadramento previsto pela tabela de regras.

    1. Regras com `descricao_regex` (condição do anexo pela descrição, ex.: pão francês na NCM 1905.90.90) valem quando a NCM
       começa pelo prefixo e a descrição casa com o regex; o prefixo mais longo tem prioridade.
    2. Demais regras: prefixo mais longo da NCM (2 a 8 dígitos). cClassTrib 000001 numa regra = exceção do anexo ("exceto ...").
    """
    ct = pd.Series("", index=ncm.index, dtype=object)
    conf = pd.Series("", index=ncm.index, dtype=object)
    rx = regras["descricao_regex"].fillna("").str.strip() if "descricao_regex" in regras else pd.Series("", index=regras.index)
    if descricao is not None and (rx != "").any():
        desc = descricao.fillna("").astype(str)
        cond = regras[rx != ""].assign(_n=lambda d: d["ncm"].str.len()).sort_values("_n", ascending=False, kind="stable")
        for _, r in cond.iterrows():
            pat = re.compile(r["descricao_regex"], re.I)
            m = (ct == "") & ncm.str.startswith(r["ncm"]) & desc.map(lambda t: bool(pat.search(t)))
            ct[m] = r["cclasstrib"]; conf[m] = r.get("conflito", "")
    reg = regras[rx == ""].drop_duplicates("ncm").set_index("ncm")
    for n in range(8, 1, -1):
        falta = ct == ""
        if not falta.any():
            break
        chave = ncm[falta].str[:n]
        ct[falta] = chave.map(reg["cclasstrib"]).fillna("").values
        conf[falta] = chave.map(reg["conflito"]).fillna("").values
    return ct, conf


def _reducao_informada(s: pd.Series) -> pd.Series:
    t = s.astype(str).str.replace("%", "", regex=False).str.replace(",", ".", regex=False).str.strip()
    v = pd.to_numeric(t, errors="coerce")
    return v.where(v <= 1, v / 100)  # aceita 0,6 ou 60


def classificar_is(ncm: pd.Series, descricao: pd.Series, regras: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    cat = pd.Series("", index=ncm.index, dtype=object); aliq = pd.Series(0.0, index=ncm.index)
    for _, r in regras.iterrows():
        vals = [v.strip() for v in str(r["valores"]).split(",") if v.strip()]
        if r["regra"] == "prefixo":
            m = ncm.str[:0] == "x"
            for v in vals:
                m |= ncm.str.startswith(v)
        else:
            m = ncm.isin(vals)
        if str(r.get("excluir_descricao_regex", "")).strip():
            m &= ~descricao.str.contains(re.compile(r["excluir_descricao_regex"], re.I), na=False)
        for v in [v.strip() for v in str(r.get("excluir_ncm", "") or "").split(",") if v.strip() and v.strip().lower() != "nan"]:
            m &= ~ncm.str.startswith(v)                   # exceção do anexo (ex.: 88.02, exceto 8802.60.00)
        m &= cat == ""
        cat[m] = r["categoria"]; aliq[m] = r["aliquota"]
    return cat, aliq


def ler_revisoes(con) -> pd.DataFrame:
    """Revisões do usuário (item -> cClassTrib); cClassTrib vazio = revisão desfeita, ainda não reaplicada."""
    if not banco.existe(con, "revisoes"):
        return pd.DataFrame(columns=["item", "cclasstrib", "observacao", "revisado_em"])
    cols = {r[1] for r in con.execute("PRAGMA table_info(revisoes)")}
    ncm = "COALESCE(ncm, '') AS ncm" if "ncm" in cols else "'' AS ncm"
    rev = banco.ler(con, f"SELECT item, cclasstrib, observacao, revisado_em, {ncm} FROM revisoes WHERE COALESCE(cclasstrib, '') <> ''")
    rev["cclasstrib"] = rev["cclasstrib"].astype(str).str.zfill(6)
    rev["ncm"] = rev["ncm"].astype(str).str.replace(r"\D", "", regex=True)
    return rev


def _ncm_valida(s: pd.Series) -> pd.Series:
    s = s.fillna("").astype(str)
    return s.str.fullmatch(r"\d{8}") & (s != "00000000")


def grupos_completos(cfg: Configuracao) -> pd.DataFrame:
    """Grupos de cClassTrib: os da config (grupos_cclasstrib.csv, prevalecem) + os da tabela oficial da Receita que faltarem
    (oficial.grupos_oficiais – só alíquota "Padrão" com redução). Sem eles, um cClassTrib válido da lei fora da lista local virava
    000001 sem aviso, e nem a revisão manual valia."""
    from . import oficial
    g = cfg.grupos()
    of = oficial.grupos_oficiais()
    if len(of):
        of = of[~of["cclasstrib"].isin(set(g["cclasstrib"]))]
        g = pd.concat([g, of[[c for c in of.columns if c in g.columns]]], ignore_index=True)
    return g


def processar_beneficios(con=None, cfg: Configuracao | None = None, politica: str | None = None) -> pd.DataFrame:
    """Enquadramento de cada item (tabela beneficios e beneficios_ncm). Avisos (cClassTrib desconhecido etc.) em out.attrs['avisos']."""
    fechar = con is None
    con = con or banco.conectar(); cfg = cfg or Configuracao()
    try:
        return _processar_beneficios(con, cfg, politica)
    finally:
        if fechar:
            con.close()


def _processar_beneficios(con, cfg: Configuracao, politica: str | None) -> pd.DataFrame:
    politica = politica or cfg.gerais().get("politica_cclasstrib", "sistema")
    politica = POLITICA_LEGADA.get(politica, politica)
    grupos = grupos_completos(cfg); regras = cfg.regras_anexos()
    # itens a analisar = itens vendidos (com faturamento) + itens do cadastro
    # cadastro tirado das próprias Saídas: descrição e NCM mais vendidas de cada item (o Cadastro, se importado, complementa)
    vend = banco.ler(con, """SELECT item, descricao, ncm, SUM(receita_bruta) AS fat, COUNT(*) AS n FROM saidas GROUP BY item, descricao, ncm""")
    ncms_item = vend[vend["ncm"].fillna("").str.fullmatch(r"\d{8}") & (vend["ncm"] != "00000000")].groupby("item")["ncm"].nunique()
    vend = (vend.sort_values("fat", ascending=False).groupby("item")
            .agg(descricao_venda=("descricao", "first"), ncm_venda=("ncm", "first"), faturamento=("fat", "sum"), linhas=("n", "sum")).reset_index())
    vend["ncms_vendas"] = vend["item"].map(ncms_item).fillna(0).astype(int)
    cad = banco.ler(con, "SELECT * FROM cadastro")
    cad = cad.drop(columns=["doc_id"], errors="ignore").drop_duplicates("item", keep="last")   # item em dois documentos: o mais recente
    df = vend.merge(cad, on="item", how="outer")
    df["faturamento"] = df["faturamento"].fillna(0.0); df["linhas"] = df["linhas"].fillna(0).astype(int)
    df["descricao"] = df["descricao"].fillna(df["descricao_venda"]).fillna("")
    df["ncm"] = df["ncm"].where(df["ncm"].notna() & (df["ncm"] != "") & (df["ncm"] != "00000000"), df["ncm_venda"]).fillna("")
    df["cclasstrib_informado"] = df["cclasstrib"].fillna("")
    df["cclasstrib_regra"], df["conflito_regra"] = regra_por_ncm(df["ncm"].astype(str), regras, df["descricao"])
    tem_cadastro = len(cad) > 0
    gi = grupos.set_index("cclasstrib")
    df["reducao_cadastro"] = _reducao_informada(df["reducao_informada"].fillna(""))
    sit = pd.Series("OK_PADRAO", index=df.index, dtype=object)
    inf, rg = df["cclasstrib_informado"], df["cclasstrib_regra"]
    benef_inf = inf.isin(gi.index) & (inf != PADRAO)
    benef_rg = (rg != "") & (rg != PADRAO)   # regra 000001 = exceção expressa do anexo
    sit[benef_inf & (rg == inf)] = "OK_BENEFICIO"
    sit[(inf == PADRAO) & benef_rg] = "BENEFICIO_NAO_APROVEITADO"
    sit[benef_inf & (rg == "")] = "BENEFICIO_SEM_LASTRO"
    sit[benef_inf & (rg != "") & (rg != inf)] = "DIVERGENCIA_CCLASSTRIB"
    red_grupo = inf.map(gi["reducao"])
    tem_red = ~df["reducao_informada"].fillna("").astype(str).str.strip().str.lower().isin(["", "none", "nan"])
    incoer = benef_inf & tem_red &((df["reducao_cadastro"].isna()) | ((df["reducao_cadastro"] - red_grupo).abs() > 0.001))
    sit[incoer & sit.isin(["OK_BENEFICIO"])] = "REDUCAO_INCOERENTE"
    sit[(inf != "") & ~inf.isin(gi.index)] = "CCLASSTRIB_DESCONHECIDO"
    sit[(df["conflito_regra"] != "") & sit.isin(["OK_BENEFICIO", "DIVERGENCIA_CCLASSTRIB", "BENEFICIO_NAO_APROVEITADO"])] = "NCM_COM_CONFLITO"
    sit[~_ncm_valida(df["ncm"])] = "NCM_INVALIDA"            # vazia, fora de 8 dígitos ou 00000000
    # sem cClassTrib informado (cadastro opcional): o enquadramento é feito pelo sistema, pela NCM das vendas
    sem_inf = (inf == "") & _ncm_valida(df["ncm"])
    sit[sem_inf] = np.where(benef_rg[sem_inf], np.where(df["conflito_regra"][sem_inf] != "", "SISTEMA_CONDICIONAL", "SISTEMA_BENEFICIO"),
                            "SISTEMA_PADRAO")
    if tem_cadastro:   # cadastro importado, mas o item vendido não está nele
        sit[(inf == "") & sem_inf & df["linhas"].gt(0) & (sit == "SISTEMA_PADRAO")] = "SEM_CADASTRO"
    sit[df["ncms_vendas"].fillna(0) > 1] = "NCM_DIVERGENTE_VENDAS"
    df["situacao"] = sit; df["descricao_situacao"] = sit.map(ROTULOS)
    # cClassTrib final usado na simulação
    sistema = np.where(rg.isin(gi.index), rg, PADRAO)   # enquadramento do sistema: regra da NCM ou alíquota padrão
    # item sem NCM válida: enquadramento dos itens com NCM de mesma descrição, quando há consenso (revisão de métricas, achado 2.1)
    por_desc, nota_desc = enquadrar_por_descricao(df, pd.Series(sistema, index=df.index))
    sistema = np.where(por_desc != "", por_desc, sistema)
    sit[por_desc != ""] = "SISTEMA_POR_DESCRICAO"
    if politica == "informado":            # cClassTrib informado pelo cliente; sem informação, o do sistema
        final = np.where(inf.isin(gi.index), inf, sistema)
    elif politica == "informado_validado":  # informado, mas benefício sem lastro ou desconhecido volta ao padrão
        final = np.where(sit.isin(["BENEFICIO_SEM_LASTRO", "CCLASSTRIB_DESCONHECIDO"]), PADRAO, np.where(inf.isin(gi.index), inf, sistema))
    else:                                   # sistema (padrão)
        final = sistema
    # revisão do usuário: o cClassTrib escolhido prevalece sobre a política
    rev = ler_revisoes(con).drop_duplicates("item").set_index("item")
    ct_rev = df["item"].astype(str).map(rev["cclasstrib"])
    avisos = []
    m_desc = (inf != "") & ~inf.isin(gi.index)
    desc_inf = df.loc[m_desc, ["item", "faturamento"]].assign(cc=inf[m_desc])   # assign com a Series toda reconstrói o frame vazio (pandas 3)
    if len(desc_inf):
        top = desc_inf.groupby("cc")["faturamento"].sum().sort_values(ascending=False)
        avisos.append(f"{len(desc_inf)} item(ns) com cClassTrib informado fora da tabela de grupos e da tabela oficial (alíquota padrão com "
                      f"redução): {', '.join(top.index[:10])}{'…' if len(top) > 10 else ''} – simulados pelo enquadramento do sistema")
    rev_desc = ct_rev.notna() & ~ct_rev.isin(gi.index)
    if rev_desc.any():
        avisos.append(f"{int(rev_desc.sum())} revisão(ões) com cClassTrib fora da tabela de grupos e da tabela oficial "
                      f"({', '.join(sorted(set(ct_rev[rev_desc].astype(str)))[:10])}): não aplicada(s) – revise o código")
    ncm_rev = df["item"].astype(str).map(rev["ncm"]).fillna("")
    # códigos reaproveitados (ex.: períodos com e sem dígito verificador): a revisão vale para a NCM revisada; se ela não é a NCM principal
    # do item, vai só para as vendas daquela NCM (tabela beneficios_ncm) e o item segue com o enquadramento do sistema
    rev_outra_ncm = ct_rev.notna() & _ncm_valida(ncm_rev) & _ncm_valida(df["ncm"]) & (ncm_rev != df["ncm"].astype(str))
    revisado = ct_rev.notna() & ct_rev.isin(gi.index) & ~rev_outra_ncm
    final = np.where(revisado, ct_rev, final)
    sit[revisado] = "REVISADO"
    df["situacao"] = sit; df["descricao_situacao"] = sit.map(ROTULOS)
    df["cclasstrib_sistema"] = sistema
    df["cclasstrib_final"] = final
    df["grupo"] = df["cclasstrib_final"].map(gi["grupo"]); df["reducao_final"] = df["cclasstrib_final"].map(gi["reducao"])
    df["anexo"] = df["cclasstrib_final"].map(gi["anexo"]); df["artigo_lc214"] = df["cclasstrib_final"].map(gi["artigo_lc214"])
    df["mensagem"] = np.select(
        [sit == "BENEFICIO_NAO_APROVEITADO", sit == "BENEFICIO_SEM_LASTRO", sit == "DIVERGENCIA_CCLASSTRIB", sit == "REDUCAO_INCOERENTE", sit == "NCM_COM_CONFLITO"],
        ["NCM prevista no " + df["cclasstrib_regra"].map(gi["anexo"]).fillna("anexo") + " (cClassTrib " + rg + ") – revisar cadastro",
         "cClassTrib " + inf + " sem NCM correspondente na tabela de regras – confirmar enquadramento no anexo",
         "Cadastro " + inf + " x regra " + rg + " para a NCM",
         "Redução informada " + df["reducao_informada"].astype(str) + " x " + red_grupo.astype(str) + " do cClassTrib",
         "Condição do anexo a conferir: " + df["conflito_regra"]], default="")
    df.loc[por_desc != "", "mensagem"] = nota_desc[por_desc != ""]
    cond_sis = sit == "SISTEMA_CONDICIONAL"
    df.loc[cond_sis, "mensagem"] = "Conferir: " + df.loc[cond_sis, "conflito_regra"]
    obs = df["item"].astype(str).map(rev["observacao"]).fillna("").astype(str).str.strip()
    data = df["item"].astype(str).map(rev["revisado_em"]).fillna("").astype(str)
    df["revisao"] = np.where(revisado, "Revisado em " + data.str[8:10] + "/" + data.str[5:7] + "/" + data.str[:4] + ": cClassTrib "
                             + df["cclasstrib_final"].astype(str) + np.where(obs != "", " – " + obs, ""), "")
    df.loc[revisado, "mensagem"] = df.loc[revisado, "revisao"]
    df.loc[rev_outra_ncm, "mensagem"] = [f"Revisão (cClassTrib {c}) aplicada só às vendas com NCM {n} – outro produto com o mesmo código"
                                         for c, n in zip(ct_rev[rev_outra_ncm], ncm_rev[rev_outra_ncm])]
    # crítica oficial (tabela da Receita, config/oficial): o cClassTrib usado precisa admitir a NCM – como o erro REG-011 da calculadora
    from . import oficial
    df["critica_oficial"] = oficial.criticar(df, "ncm", "cclasstrib_final")
    tem_crit = df["critica_oficial"] != ""
    df.loc[tem_crit, "mensagem"] = "⚠ " + df.loc[tem_crit, "critica_oficial"] + np.where(
        df.loc[tem_crit, "mensagem"].astype(str) != "", " · " + df.loc[tem_crit, "mensagem"].astype(str), "")
    df["alerta_ncm"] = alertas_ncm(df["descricao"], df["ncm"], cfg)
    # Imposto Seletivo
    tis = cfg.imposto_seletivo()
    df["categoria_is"], df["aliquota_is"] = classificar_is(df["ncm"], df["descricao"], tis)
    par_is = tis.drop_duplicates("categoria").set_index("categoria")
    df["base_is"] = df["categoria_is"].map(par_is["base_calculo"]).fillna("custo")
    df["perc_base_is"] = df["categoria_is"].map(par_is["percentual_base"]).fillna(1.0)
    df["is_especifica"] = df["categoria_is"].map(par_is["especifica_rs"]).fillna(0.0)
    df["capitulo"] = df["ncm"].str[:2]
    cols = ["item", "descricao", "ncm", "capitulo", "linhas", "faturamento", "ncms_vendas", "cst", "cclasstrib_informado", "reducao_informada", "cclasstrib_regra", "cclasstrib_sistema",
            "cclasstrib_final", "grupo", "reducao_final", "anexo", "artigo_lc214", "situacao", "descricao_situacao", "mensagem", "revisao", "critica_oficial", "alerta_ncm", "categoria_is", "aliquota_is", "base_is", "perc_base_is", "is_especifica", "base_legal"]
    out = df[cols].sort_values(["situacao", "faturamento"], ascending=[True, False])
    out.attrs["avisos"] = avisos
    banco.gravar(con, "beneficios", out, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_benef_item ON beneficios(item)")
    por_ncm = beneficios_por_ncm(con, out, cfg, rev.reset_index(), gi, regras, tis, par_is)
    banco.gravar(con, "beneficios_ncm", por_ncm, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_benef_ncm ON beneficios_ncm(item, ncm_venda)")
    n_crit = int((out["critica_oficial"] != "").sum())
    nota = f"{len(out):,} itens – política '{politica}'".replace(",", ".")
    if oficial.disponivel():
        nota += f" – {n_crit} sem lastro na tabela oficial ({oficial.versao()})"
    if avisos:
        nota += " – " + " | ".join(avisos)
    banco.marcar_etapa(con, "2_beneficios", "concluída", nota)
    return out


def enquadrar_por_descricao(df: pd.DataFrame, sistema: pd.Series, min_itens: int = 3, consenso: float = 0.8) -> tuple[pd.Series, pd.Series]:
    """Itens sem NCM válida (ex.: 00000000): recebem o cClassTrib dos itens COM NCM de mesmas duas primeiras palavras da descrição,
    se houver ao menos `min_itens` itens e um mesmo cClassTrib (com benefício) em `consenso` da receita deles. Sem consenso, padrão."""
    import re
    vazio = pd.Series("", index=df.index, dtype=object)
    chave = df["descricao"].fillna("").astype(str).map(lambda s: " ".join(re.sub(r"[^A-Z ]", " ", s.upper()).split()[:2]))
    valida = _ncm_valida(df["ncm"])
    fat = pd.to_numeric(df["faturamento"], errors="coerce").fillna(0.0)
    ref = pd.DataFrame({"k": chave[valida], "cc": sistema[valida], "fat": fat[valida]})
    ref = ref[(ref["k"].str.len() > 3) & (ref["fat"] > 0)]
    if ref.empty:
        return vazio, vazio
    g = ref.groupby(["k", "cc"])["fat"].sum().reset_index()
    tot = ref.groupby("k").agg(fat=("fat", "sum"), n=("cc", "size"))
    g = g.sort_values("fat", ascending=False).drop_duplicates("k").set_index("k")
    g["share"] = g["fat"] / tot["fat"].reindex(g.index)
    g["n"] = tot["n"].reindex(g.index)
    ok = g[(g["share"] >= consenso) & (g["n"] >= min_itens) & (g["cc"] != PADRAO)]
    alvo = ~valida & chave.isin(ok.index)
    cc = vazio.copy(); nota = vazio.copy()
    cc[alvo] = chave[alvo].map(ok["cc"])
    nota[alvo] = [f"Sem NCM – enquadrado como os itens “{k}” com NCM: cClassTrib {ok.at[k, 'cc']} ({int(ok.at[k, 'n'])} itens, "
                  f"{ok.at[k, 'share']:.0%} da receita deles) – confirme a NCM com o cliente" for k in chave[alvo]]
    return cc, nota


def alertas_ncm(descricao: pd.Series, ncm: pd.Series, cfg: Configuracao) -> pd.Series:
    """NCM provavelmente incorreta pela descrição (config/ncm_suspeitas.csv): ex.: água sanitária com 2828.90.11, ovo de consumo com a
    NCM de ovo fertilizado, papel higiênico sem NCM. Só alerta (o cálculo segue a NCM informada) – é assunto para o cliente revisar."""
    import warnings
    out = pd.Series("", index=descricao.index, dtype=object)
    regras = cfg.ncm_suspeitas()
    d = descricao.fillna("").astype(str).str.upper().str.strip()
    n = ncm.fillna("").astype(str)
    for r in regras.itertuples():
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            m = d.str.contains(r.descricao_regex, regex=True) & ~n.str.startswith(str(r.ncm_esperada)) & (out == "")
        atuais = [x.strip() for x in str(r.ncm_atual or "").split(",") if x.strip()]
        if atuais:
            m &= n.apply(lambda v: any(v.startswith(a) for a in atuais))
        out[m] = [f"NCM {v or 'vazia'} – esperada {str(r.ncm_esperada)[:4]}.{str(r.ncm_esperada)[4:6]}.{str(r.ncm_esperada)[6:]}: {r.motivo}"
                  for v in n[m]]
    return out


COLS_NCM = ["item", "ncm_venda", "ncm", "capitulo", "descricao", "faturamento", "cclasstrib_final", "grupo", "reducao_final", "categoria_is",
            "aliquota_is", "base_is", "perc_base_is", "is_especifica", "situacao", "critica_oficial", "origem"]


def beneficios_por_ncm(con, item: pd.DataFrame, cfg: Configuracao, rev: pd.DataFrame, gi: pd.DataFrame, regras: pd.DataFrame,
                       tis: pd.DataFrame, par_is: pd.DataFrame) -> pd.DataFrame:
    """Enquadramento de cada par código do item + NCM da venda (tabela beneficios_ncm, usada pelo motor).

    Um mesmo código pode ser produtos diferentes (ERP que reaproveita códigos, ou arquivos de períodos com e sem dígito verificador:
    o mesmo número é um uísque num período e brócolis em outro). A NCM principal do item (a de `beneficios`) herda o enquadramento do item; cada outra NCM vendida com o
    mesmo código é enquadrada pela regra do sistema para aquela NCM e a descrição daquelas vendas; a revisão do usuário vale para a
    NCM gravada na revisão (sem NCM gravada, para o item todo).
    """
    from . import oficial
    v = banco.ler(con, """SELECT item, COALESCE(ncm, '') AS ncm_venda, descricao, SUM(receita_bruta) AS fat FROM saidas
                          GROUP BY item, COALESCE(ncm, ''), descricao""")
    v["item"] = v["item"].astype(str)
    v = (v.sort_values("fat", ascending=False).groupby(["item", "ncm_venda"])
         .agg(descricao=("descricao", "first"), faturamento=("fat", "sum")).reset_index())
    it = item.assign(item=item["item"].astype(str)).drop_duplicates("item").set_index("item")
    v = v[v["item"].isin(it.index)]
    ncm_item = v["item"].map(it["ncm"]).fillna("").astype(str)
    v["ncm"] = np.where(_ncm_valida(v["ncm_venda"]), v["ncm_venda"], ncm_item)
    herda = (v["ncm"] == ncm_item) | ~_ncm_valida(v["ncm_venda"])
    herdar = ["cclasstrib_final", "grupo", "reducao_final", "categoria_is", "aliquota_is", "base_is", "perc_base_is", "is_especifica",
              "situacao", "critica_oficial"]
    for c in herdar:
        v[c] = v["item"].map(it[c])
    v["origem"] = np.where(herda, "item", "NCM secundária do código")
    o = ~herda
    if o.any():
        cc, _ = regra_por_ncm(v.loc[o, "ncm"].astype(str), regras, v.loc[o, "descricao"].fillna(""))
        cc = pd.Series(np.where(cc.isin(gi.index), cc, PADRAO), index=cc.index)
        r = rev.drop_duplicates("item").set_index("item")
        rv_cc = v.loc[o, "item"].map(r["cclasstrib"]) if len(r) else pd.Series(np.nan, index=cc.index)
        rv_ncm = v.loc[o, "item"].map(r["ncm"]).fillna("") if len(r) else pd.Series("", index=cc.index)
        usa_rev = rv_cc.notna() & rv_cc.isin(gi.index) & (rv_ncm == v.loc[o, "ncm"])
        v.loc[o, "cclasstrib_final"] = np.where(usa_rev, rv_cc, cc)
        v.loc[o, "situacao"] = np.where(usa_rev, "REVISADO", "SISTEMA_NCM_SECUNDARIA")
        v.loc[o, "origem"] = np.where(usa_rev, "revisão da NCM", "NCM secundária do código")
        v.loc[o, "grupo"] = v.loc[o, "cclasstrib_final"].map(gi["grupo"])
        v.loc[o, "reducao_final"] = v.loc[o, "cclasstrib_final"].map(gi["reducao"])
        cat, aliq = classificar_is(v.loc[o, "ncm"].astype(str), v.loc[o, "descricao"].fillna(""), tis)
        v.loc[o, "categoria_is"] = cat.values; v.loc[o, "aliquota_is"] = aliq.values
        v.loc[o, "base_is"] = v.loc[o, "categoria_is"].map(par_is["base_calculo"]).fillna("custo")
        v.loc[o, "perc_base_is"] = v.loc[o, "categoria_is"].map(par_is["percentual_base"]).fillna(1.0)
        v.loc[o, "is_especifica"] = v.loc[o, "categoria_is"].map(par_is["especifica_rs"]).fillna(0.0)
        v.loc[o, "critica_oficial"] = oficial.criticar(v.loc[o], "ncm", "cclasstrib_final").values
    v["capitulo"] = v["ncm"].astype(str).str[:2]
    return v[COLS_NCM]


def resumo_beneficios(df: pd.DataFrame) -> pd.DataFrame:
    r = df.groupby(["situacao", "descricao_situacao"], dropna=False).agg(itens=("item", "count"), faturamento=("faturamento", "sum")).reset_index()
    r["% faturamento"] = r["faturamento"] / max(df["faturamento"].sum(), 1e-9)
    return r.sort_values("faturamento", ascending=False)
