"""Banco de dados padrão do sistema: SQLite (arquivo único data/simulador.db, sem servidor).

Escolhido por ser o banco padrão embutido no Python: nada a instalar, roda no VS Code e o arquivo
pode ser aberto por qualquer cliente SQLite (DB Browser for SQLite, extensão "SQLite Viewer" do VS Code).
O modelo de dados está descrito em docs/04_modelo_dados.md.
"""
from __future__ import annotations

import sqlite3
from contextlib import contextmanager
from pathlib import Path

import pandas as pd

from .config import BANCO_PADRAO

ESQUEMA = """
CREATE TABLE IF NOT EXISTS importacoes (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT, origem TEXT, arquivo TEXT, linhas INTEGER,
    mapeamento TEXT, avisos TEXT, data_hora TEXT DEFAULT (datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS etapas (
    etapa TEXT PRIMARY KEY, situacao TEXT, detalhe TEXT, data_hora TEXT DEFAULT (datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS entradas (
    loja TEXT, cnpj TEXT, periodo TEXT, item TEXT, descricao TEXT, cfop TEXT, cst_cofins TEXT, quantidade REAL,
    vl_liquido REAL, icms REAL, ipi REAL, pis_cofins REAL, arquivo TEXT,
    uf TEXT, vl_contabil REAL, cst_icms TEXT, aliq_icms REAL, icms_st REAL);
CREATE TABLE IF NOT EXISTS saidas (
    id INTEGER PRIMARY KEY, loja TEXT, cnpj TEXT, periodo TEXT, uf TEXT, item TEXT, descricao TEXT, ncm TEXT, cfop TEXT, quantidade REAL,
    receita_bruta REAL, icms REAL, ipi REAL, pis_cofins REAL, valor_liquido REAL, arquivo TEXT);
CREATE TABLE IF NOT EXISTS cadastro (
    item TEXT PRIMARY KEY, descricao TEXT, ncm TEXT, cst TEXT, cclasstrib TEXT,
    reducao_informada TEXT, base_legal TEXT, ean TEXT);
"""
INDICES = [
    "CREATE INDEX IF NOT EXISTS ix_entradas_item ON entradas(item)",
    "CREATE INDEX IF NOT EXISTS ix_entradas_loja_item ON entradas(loja, item)",
    "CREATE INDEX IF NOT EXISTS ix_saidas_item ON saidas(item)",
]


def conectar(caminho: Path | str = BANCO_PADRAO) -> sqlite3.Connection:
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(caminho, check_same_thread=False)
    # Ajustes de desempenho para cargas em lote (o banco é local e pode ser recriado a partir dos arquivos):
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=OFF")
    con.execute("PRAGMA temp_store=MEMORY")
    con.execute("PRAGMA cache_size=-200000")  # ~200 MB de cache
    con.executescript(ESQUEMA)
    # bancos criados por versões anteriores: acrescenta as colunas novas
    novas = {"entradas": {"cnpj": "TEXT", "periodo": "TEXT", "uf": "TEXT", "vl_contabil": "REAL", "cst_icms": "TEXT",
                          "aliq_icms": "REAL", "icms_st": "REAL"},
             "saidas": {"cnpj": "TEXT", "periodo": "TEXT"}}
    for tabela, colunas in novas.items():
        existentes = {r[1] for r in con.execute(f"PRAGMA table_info({tabela})")}
        for c, t in colunas.items():
            if c not in existentes:
                con.execute(f"ALTER TABLE {tabela} ADD COLUMN {c} {t}")
    return con


@contextmanager
def sessao(caminho: Path | str = BANCO_PADRAO):
    con = conectar(caminho)
    try:
        yield con
        con.commit()
    finally:
        con.close()


def gravar(con: sqlite3.Connection, tabela: str, df: pd.DataFrame, substituir: bool = False) -> None:
    """Carga em lote (transação única, blocos de 50 mil linhas)."""
    df.to_sql(tabela, con, if_exists="replace" if substituir else "append", index=False, chunksize=50_000)


def ler(con: sqlite3.Connection, sql: str, params: tuple = ()) -> pd.DataFrame:
    return pd.read_sql_query(sql, con, params=params)


def criar_indices(con: sqlite3.Connection) -> None:
    for s in INDICES:
        con.execute(s)
    con.commit()


def marcar_etapa(con: sqlite3.Connection, etapa: str, situacao: str, detalhe: str = "") -> None:
    con.execute("INSERT OR REPLACE INTO etapas(etapa, situacao, detalhe, data_hora) VALUES (?, ?, ?, datetime('now','localtime'))",
                (etapa, situacao, detalhe))
    con.commit()


def situacao_etapas(con: sqlite3.Connection) -> dict[str, tuple[str, str, str]]:
    return {e: (s, d, h) for e, s, d, h in con.execute("SELECT etapa, situacao, detalhe, data_hora FROM etapas")}


def limpar(con: sqlite3.Connection, tipo: str) -> None:
    """Apaga os dados importados de um tipo (para reimportar)."""
    con.execute(f"DELETE FROM {tipo}")
    con.execute("DELETE FROM importacoes WHERE tipo = ?", (tipo,))
    con.commit()


def existe(con: sqlite3.Connection, tabela: str) -> bool:
    return con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (tabela,)).fetchone() is not None
