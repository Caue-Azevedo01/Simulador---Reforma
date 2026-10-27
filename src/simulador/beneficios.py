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
  NCM_COM_CONFLITO            a própria tabela de regras tem mais de um enquadramento para a NCM (analisar pela descrição)
  SEM_CADASTRO                item vendido que não está no cadastro (simulado na alíquota padrão)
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
}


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
        m &= cat == ""
        cat[m] = r["categoria"]; aliq[m] = r["aliquota"]
    return cat, aliq


def processar_beneficios(con=None, cfg: Configuracao | None = None, politica: str | None = None) -> pd.DataFrame:
    fechar = con is None
    con = con or banco.conectar(); cfg = cfg or Configuracao()
    politica = politica or cfg.gerais().get("politica_cclasstrib", "cadastro")
    grupos = cfg.grupos(); regras = cfg.regras_anexos()
    # itens a analisar = itens vendidos (com faturamento) + itens do cadastro
    vend = banco.ler(con, "SELECT item, MAX(descricao) AS descricao_venda, MAX(ncm) AS ncm_venda, SUM(receita_bruta) AS faturamento, COUNT(*) AS linhas FROM saidas GROUP BY item")
    cad = banco.ler(con, "SELECT * FROM cadastro")
    df = vend.merge(cad, on="item", how="outer")
    df["faturamento"] = df["faturamento"].fillna(0.0); df["linhas"] = df["linhas"].fillna(0).astype(int)
    df["descricao"] = df["descricao"].fillna(df["descricao_venda"]).fillna("")
    df["ncm"] = df["ncm"].where(df["ncm"].notna() & (df["ncm"] != "") & (df["ncm"] != "00000000"), df["ncm_venda"]).fillna("")
    df["cclasstrib_informado"] = df["cclasstrib"].fillna("")
    reg = regras.drop_duplicates("ncm").set_index("ncm")
    df["cclasstrib_regra"] = df["ncm"].map(reg["cclasstrib"]).fillna("")
    df["conflito_regra"] = df["ncm"].map(reg["conflito"]).fillna("")
    gi = grupos.set_index("cclasstrib")
    df["reducao_cadastro"] = _reducao_informada(df["reducao_informada"].fillna(""))
    sit = pd.Series("OK_PADRAO", index=df.index, dtype=object)
    inf, rg = df["cclasstrib_informado"], df["cclasstrib_regra"]
    benef_inf = inf.isin(gi.index) & (inf != "000001")
    sit[benef_inf & (rg == inf)] = "OK_BENEFICIO"
    sit[(inf == "000001") & (rg != "")] = "BENEFICIO_NAO_APROVEITADO"
    sit[benef_inf & (rg == "")] = "BENEFICIO_SEM_LASTRO"
    sit[benef_inf & (rg != "") & (rg != inf)] = "DIVERGENCIA_CCLASSTRIB"
    red_grupo = inf.map(gi["reducao"])
    tem_red = ~df["reducao_informada"].fillna("").astype(str).str.strip().str.lower().isin(["", "none", "nan"])
    incoer = benef_inf & tem_red &((df["reducao_cadastro"].isna()) | ((df["reducao_cadastro"] - red_grupo).abs() > 0.001))
    sit[incoer & sit.isin(["OK_BENEFICIO"])] = "REDUCAO_INCOERENTE"
    sit[(inf != "") & ~inf.isin(gi.index)] = "CCLASSTRIB_DESCONHECIDO"
    sit[(df["conflito_regra"] != "") & sit.isin(["OK_BENEFICIO", "DIVERGENCIA_CCLASSTRIB", "BENEFICIO_NAO_APROVEITADO"])] = "NCM_COM_CONFLITO"
    sit[~df["ncm"].str.fullmatch(r"\d{8}")] = "NCM_INVALIDA"
    sit[inf == ""] = "SEM_CADASTRO"
    df["situacao"] = sit; df["descricao_situacao"] = sit.map(ROTULOS)
    # cClassTrib final usado na simulação
    if politica == "regra":
        final = np.where(rg != "", rg, np.where(inf.isin(gi.index), inf, "000001"))
    elif politica == "cadastro_validado":
        final = np.where(sit.isin(["BENEFICIO_SEM_LASTRO", "CCLASSTRIB_DESCONHECIDO", "SEM_CADASTRO"]), "000001", inf)
    else:  # cadastro
        final = np.where(inf.isin(gi.index), inf, "000001")
    df["cclasstrib_final"] = final
    df["grupo"] = df["cclasstrib_final"].map(gi["grupo"]); df["reducao_final"] = df["cclasstrib_final"].map(gi["reducao"])
    df["anexo"] = df["cclasstrib_final"].map(gi["anexo"]); df["artigo_lc214"] = df["cclasstrib_final"].map(gi["artigo_lc214"])
    df["mensagem"] = np.select(
        [sit == "BENEFICIO_NAO_APROVEITADO", sit == "BENEFICIO_SEM_LASTRO", sit == "DIVERGENCIA_CCLASSTRIB", sit == "REDUCAO_INCOERENTE", sit == "NCM_COM_CONFLITO"],
        ["NCM prevista no " + df["cclasstrib_regra"].map(gi["anexo"]).fillna("anexo") + " (cClassTrib " + rg + ") – revisar cadastro",
         "cClassTrib " + inf + " sem NCM correspondente na tabela de regras – confirmar enquadramento no anexo",
         "Cadastro " + inf + " x regra " + rg + " para a NCM",
         "Redução informada " + df["reducao_informada"].astype(str) + " x " + red_grupo.astype(str) + " do cClassTrib",
         "Tabela de regras com mais de um enquadramento: " + df["conflito_regra"]], default="")
    # Imposto Seletivo
    df["categoria_is"], df["aliquota_is"] = classificar_is(df["ncm"], df["descricao"], cfg.imposto_seletivo())
    df["capitulo"] = df["ncm"].str[:2]
    cols = ["item", "descricao", "ncm", "capitulo", "linhas", "faturamento", "cst", "cclasstrib_informado", "reducao_informada", "cclasstrib_regra",
            "cclasstrib_final", "grupo", "reducao_final", "anexo", "artigo_lc214", "situacao", "descricao_situacao", "mensagem", "categoria_is", "aliquota_is", "base_legal"]
    out = df[cols].sort_values(["situacao", "faturamento"], ascending=[True, False])
    banco.gravar(con, "beneficios", out, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_benef_item ON beneficios(item)")
    banco.marcar_etapa(con, "2_beneficios", "concluída", f"{len(out):,} itens – política '{politica}'".replace(",", "."))
    if fechar:
        con.close()
    return out


def resumo_beneficios(df: pd.DataFrame) -> pd.DataFrame:
    r = df.groupby(["situacao", "descricao_situacao"], dropna=False).agg(itens=("item", "count"), faturamento=("faturamento", "sum")).reset_index()
    r["% faturamento"] = r["faturamento"] / max(df["faturamento"].sum(), 1e-9)
    return r.sort_values("faturamento", ascending=False)
