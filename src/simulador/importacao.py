"""PASSO 1 – Importação: lê as planilhas, padroniza as colunas e grava no banco (SQLite)."""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .leitura import ResultadoLeitura, chave, ler_varios, numero

TIPOS = {"entradas": "Compras (notas de entrada)", "consinco": "Compras – base CONSINCO (complemento)", "rms": "Compras – base RMS (complemento)",
         "saidas": "Vendas (saídas)", "cadastro": "Cadastro / revisão de SKUs (NCM e cClassTrib)"}


def _col(df: pd.DataFrame, nome: str) -> pd.Series:
    return df[nome] if nome in df.columns else pd.Series(np.nan, index=df.index)


def padronizar_entradas(df: pd.DataFrame, origem: str) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    out = pd.DataFrame({"loja": _col(df, "loja").map(chave), "item": _col(df, "item").map(chave),
                        "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "cfop": _col(df, "cfop").map(chave), "cst_cofins": _col(df, "cst_cofins").map(chave)})
    icms, ipi = numero(_col(df, "icms")), numero(_col(df, "ipi"))
    pc = numero(_col(df, "pis")) + numero(_col(df, "cofins"))
    if "vl_liquido" in df.columns:
        vl = numero(df["vl_liquido"])
    elif "vl_contabil" in df.columns:
        vl = numero(df["vl_contabil"]) - icms - ipi - pc
        avisos.append("Valor líquido calculado: contábil − ICMS − IPI − PIS − COFINS")
    else:
        vl = pd.Series(0.0, index=df.index); avisos.append("Sem valor líquido nem contábil: custo não poderá ser apurado")
    if "quantidade" in df.columns:
        q = numero(df["quantidade"])
    else:
        cu = numero(_col(df, "custo_unit"))
        q = pd.Series(np.where(cu > 0, vl / cu.replace(0, np.nan), 0.0), index=df.index).fillna(0.0)
        avisos.append("Quantidade derivada: valor líquido ÷ custo unitário (recomenda-se trazer a QUANTIDADE da nota)")
    # se os tributos vierem só por unidade, converte para total
    if "icms" not in df.columns and "icms_unit" in df.columns: icms = numero(df["icms_unit"]) * q
    if "ipi" not in df.columns and "ipi_unit" in df.columns: ipi = numero(df["ipi_unit"]) * q
    if "pis" not in df.columns and "pc_unit" in df.columns: pc = numero(df["pc_unit"]) * q
    out["quantidade"], out["vl_liquido"], out["icms"], out["ipi"], out["pis_cofins"] = q, vl, icms, ipi, pc
    org = _col(df, "origem").astype(str).str.upper()
    out["origem"] = np.where(org.str.contains("RMS|RSM"), "RMS", origem) if origem != "ERP" else "ERP"
    out = out[(out["item"] != "") & (out["loja"] != "")]
    return out, avisos


def padronizar_saidas(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    icms, ipi = numero(_col(df, "icms")), numero(_col(df, "ipi"))
    pc = numero(df["pis_cofins"]) if "pis_cofins" in df.columns else numero(_col(df, "pis")) + numero(_col(df, "cofins"))
    if "valor_liquido" in df.columns:
        vliq = numero(df["valor_liquido"])
        rb = numero(df["vl_item"]) if "vl_item" in df.columns else vliq + icms + ipi + pc
    else:
        rb = numero(_col(df, "vl_item")); vliq = rb - icms - ipi - pc
        avisos.append("Valor líquido calculado: vl_item − ICMS − IPI − PIS/COFINS")
    dif = (rb - (vliq + icms + ipi + pc)).abs()
    if (dif > 0.05).sum():
        avisos.append(f"{int((dif > 0.05).sum())} linhas em que vl_item ≠ líquido + tributos (conferir)")
    out = pd.DataFrame({"loja": _col(df, "loja").map(chave), "uf": _col(df, "uf").astype(str).str.strip().str.upper().replace("NAN", ""),
                        "item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _col(df, "ncm").astype(str).str.replace(r"\D", "", regex=True).str.zfill(8).str[:8],
                        "cfop": _col(df, "cfop").map(chave), "quantidade": numero(_col(df, "quantidade")),
                        "receita_bruta": rb, "icms": icms, "ipi": ipi, "pis_cofins": pc, "valor_liquido": vliq})
    out = out[(out["item"] != "") & (out["receita_bruta"] != 0)]
    return out, avisos


def padronizar_cadastro(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    out = pd.DataFrame({"item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _col(df, "ncm").astype(str).str.replace(r"\D", "", regex=True).str.zfill(8).str[:8],
                        "ncm_original": _col(df, "ncm_original").astype(str).str.replace(r"\D", "", regex=True),
                        "cst": _col(df, "cst").map(chave).str.zfill(3),
                        "cclasstrib": _col(df, "cclasstrib").map(chave).str.zfill(6),
                        "reducao_informada": _col(df, "reducao").astype(str), "base_legal": _col(df, "base_legal").astype(str),
                        "ean": _col(df, "ean").map(chave)})
    out = out[out["item"] != ""]
    dup = int(out.duplicated("item").sum())
    return out.drop_duplicates("item", keep="last"), ([f"{dup} itens duplicados no cadastro (mantida a última linha)"] if dup else [])


def importar(caminhos: list[str | Path], tipo: str, con=None, substituir: bool = True) -> list[dict]:
    """Importa arquivos de um tipo. Devolve um resumo por arquivo/aba (linhas, mapeamento, campos faltando, avisos)."""
    fechar = con is None
    con = con or banco.conectar()
    tabela = {"entradas": "entradas", "consinco": "entradas", "rms": "entradas", "saidas": "saidas", "cadastro": "cadastro"}[tipo]
    layout = "entradas" if tipo in ("consinco", "rms") else tipo
    if substituir:
        if tabela == "entradas":
            con.execute("DELETE FROM entradas WHERE origem = ?", ({"entradas": "ERP", "consinco": "CONSINCO", "rms": "RMS"}[tipo],))
            if tipo == "consinco": con.execute("DELETE FROM entradas WHERE origem = 'RMS' AND arquivo IN (SELECT arquivo FROM importacoes WHERE tipo='consinco')")
            con.execute("DELETE FROM importacoes WHERE tipo = ?", (tipo,))
        else:
            banco.limpar(con, tabela)
    resumo = []
    leituras: list[ResultadoLeitura] = ler_varios(caminhos, layout)
    base_id = con.execute("SELECT COALESCE(MAX(id), 0) FROM saidas").fetchone()[0] if tabela == "saidas" else 0
    for r in leituras:
        if r.faltando:
            resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=0, situacao="ERRO – faltam colunas obrigatórias: " + ", ".join(r.faltando),
                               mapeamento=r.mapeamento, avisos=[]))
            continue
        if tipo in ("entradas", "consinco", "rms"):
            df, av = padronizar_entradas(r.dados, {"entradas": "ERP", "consinco": "CONSINCO", "rms": "RMS"}[tipo])
        elif tipo == "saidas":
            df, av = padronizar_saidas(r.dados)
            df.insert(0, "id", np.arange(base_id + 1, base_id + 1 + len(df))); base_id += len(df)
        else:
            df, av = padronizar_cadastro(r.dados)
        df["arquivo"] = Path(r.arquivo).name if tabela != "cadastro" else None
        if tabela == "cadastro":
            df = df.drop(columns=["arquivo"])
            con.execute("DELETE FROM cadastro WHERE item IN (SELECT value FROM json_each(?))", (json.dumps(df["item"].tolist()),))
        banco.gravar(con, tabela, df)
        con.execute("INSERT INTO importacoes(tipo, origem, arquivo, linhas, mapeamento, avisos) VALUES (?,?,?,?,?,?)",
                    (tipo, r.aba, Path(r.arquivo).name, len(df), json.dumps(r.mapeamento, ensure_ascii=False), json.dumps(av, ensure_ascii=False)))
        resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=len(df), situacao="OK", mapeamento=r.mapeamento, avisos=av))
    if not leituras:
        resumo.append(dict(arquivo=", ".join(Path(c).name for c in caminhos), aba="", linhas=0, situacao="ERRO – nenhuma aba com as colunas esperadas", mapeamento={}, avisos=[]))
    con.commit()
    banco.criar_indices(con)
    banco.marcar_etapa(con, "1_importacao", "concluída", f"{tipo}: {sum(x['linhas'] for x in resumo):,} linhas".replace(",", "."))
    if fechar:
        con.close()
    return resumo
