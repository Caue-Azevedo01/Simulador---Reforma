"""PASSO 1 – Importação: lê as planilhas no layout padrão (config/layouts.json), padroniza e grava no banco (SQLite)."""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .leitura import ResultadoLeitura, chave, ler_varios, numero

TIPOS = {"entradas": "Entradas – notas de compra", "saidas": "Saídas – vendas", "cadastro": "Cadastro – NCM e cClassTrib dos itens"}


def _col(df: pd.DataFrame, nome: str) -> pd.Series:
    return df[nome] if nome in df.columns else pd.Series(np.nan, index=df.index)


def _ncm(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True).str.zfill(8).str[:8]


def padronizar_entradas(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    out = pd.DataFrame({"loja": _col(df, "loja").map(chave), "item": _col(df, "item").map(chave),
                        "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "cfop": _col(df, "cfop").map(chave), "cst_cofins": _col(df, "cst_cofins").map(chave),
                        "quantidade": numero(_col(df, "quantidade")), "vl_liquido": numero(_col(df, "vl_liquido")),
                        "icms": numero(_col(df, "icms")), "ipi": numero(_col(df, "ipi")),
                        "pis_cofins": numero(_col(df, "pis")) + numero(_col(df, "cofins"))})
    sem_q = int((out["quantidade"] <= 0).sum())
    if sem_q:
        avisos.append(f"{sem_q} linhas com quantidade zero ou negativa (ficam fora do custo médio)")
    out = out[(out["item"] != "") & (out["loja"] != "")]
    return out, avisos


def padronizar_saidas(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    icms, ipi = numero(_col(df, "icms")), numero(_col(df, "ipi"))
    pc = numero(_col(df, "pis")) + numero(_col(df, "cofins"))
    rb = numero(_col(df, "vl_item"))
    if "valor_liquido" in df.columns and numero(df["valor_liquido"]).abs().sum() > 0:
        vliq = numero(df["valor_liquido"])
        dif = (rb - (vliq + icms + ipi + pc)).abs()
        if (dif > 0.05).sum():
            avisos.append(f"{int((dif > 0.05).sum())} linhas em que Valor do Item ≠ Valor Líquido + tributos (conferir)")
    else:
        vliq = rb - icms - ipi - pc
        avisos.append("Valor Líquido calculado: Valor do Item − ICMS − IPI − PIS − COFINS")
    out = pd.DataFrame({"loja": _col(df, "loja").map(chave), "uf": _col(df, "uf").astype(str).str.strip().str.upper().replace("NAN", ""),
                        "item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _ncm(_col(df, "ncm")), "cfop": _col(df, "cfop").map(chave), "quantidade": numero(_col(df, "quantidade")),
                        "receita_bruta": rb, "icms": icms, "ipi": ipi, "pis_cofins": pc, "valor_liquido": vliq})
    out = out[(out["item"] != "") & (out["receita_bruta"] != 0)]
    return out, avisos


def padronizar_cadastro(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    out = pd.DataFrame({"item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _ncm(_col(df, "ncm")), "cst": _col(df, "cst").map(chave).str.zfill(3),
                        "cclasstrib": _col(df, "cclasstrib").map(chave).str.zfill(6), "reducao_informada": _col(df, "reducao").astype(str),
                        "base_legal": _col(df, "base_legal").astype(str), "ean": _col(df, "ean").map(chave)})
    out = out[out["item"] != ""]
    dup = int(out.duplicated("item").sum())
    return out.drop_duplicates("item", keep="last"), ([f"{dup} itens duplicados no cadastro (mantida a última linha)"] if dup else [])


PADRONIZAR = {"entradas": padronizar_entradas, "saidas": padronizar_saidas, "cadastro": padronizar_cadastro}


def importar(caminhos: list[str | Path], tipo: str, con=None, substituir: bool = True) -> list[dict]:
    """Importa arquivos de um tipo. Devolve um resumo por arquivo/aba (linhas, mapeamento, campos faltando, avisos)."""
    fechar = con is None
    con = con or banco.conectar()
    if substituir:
        banco.limpar(con, tipo)
    resumo = []
    leituras: list[ResultadoLeitura] = ler_varios(caminhos, tipo)
    base_id = con.execute("SELECT COALESCE(MAX(id), 0) FROM saidas").fetchone()[0] if tipo == "saidas" else 0
    for r in leituras:
        if r.faltando:
            resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=0, situacao="ERRO – faltam colunas obrigatórias: " + ", ".join(r.faltando),
                               mapeamento=r.mapeamento, avisos=[]))
            continue
        df, av = PADRONIZAR[tipo](r.dados)
        if tipo == "saidas":
            df.insert(0, "id", np.arange(base_id + 1, base_id + 1 + len(df))); base_id += len(df)
        if tipo == "cadastro":
            con.execute("DELETE FROM cadastro WHERE item IN (SELECT value FROM json_each(?))", (json.dumps(df["item"].tolist()),))
        else:
            df["arquivo"] = Path(r.arquivo).name
        banco.gravar(con, tipo, df)
        con.execute("INSERT INTO importacoes(tipo, origem, arquivo, linhas, mapeamento, avisos) VALUES (?,?,?,?,?,?)",
                    (tipo, r.aba, Path(r.arquivo).name, len(df), json.dumps(r.mapeamento, ensure_ascii=False), json.dumps(av, ensure_ascii=False)))
        resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=len(df), situacao="OK", mapeamento=r.mapeamento, avisos=av))
    if not leituras:
        resumo.append(dict(arquivo=", ".join(Path(c).name for c in caminhos), aba="", linhas=0,
                           situacao="ERRO – nenhuma aba com as colunas do modelo (gere a planilha modelo no Passo 1)", mapeamento={}, avisos=[]))
    con.commit()
    banco.criar_indices(con)
    banco.marcar_etapa(con, "1_importacao", "concluída", f"{tipo}: {sum(x['linhas'] for x in resumo):,} linhas".replace(",", "."))
    if fechar:
        con.close()
    return resumo
