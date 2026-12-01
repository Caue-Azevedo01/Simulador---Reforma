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

ESQUEMA_CONTROLE = """
CREATE TABLE IF NOT EXISTS importacoes (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT, origem TEXT, arquivo TEXT, linhas INTEGER,
    mapeamento TEXT, avisos TEXT, data_hora TEXT DEFAULT (datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS etapas (
    etapa TEXT PRIMARY KEY, situacao TEXT, detalhe TEXT, data_hora TEXT DEFAULT (datetime('now','localtime')));
"""
# Dados importados. Num projeto do painel ficam no dados.db (persistente, um documento = um doc_id); o processamento lê daí.
ESQUEMA_BASE = """
CREATE TABLE IF NOT EXISTS documentos (
    doc_id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT, nome TEXT, origem TEXT, tamanho INTEGER, modificado INTEGER,
    mapeamento TEXT, situacao TEXT, linhas INTEGER DEFAULT 0, avisos TEXT, importado_em TEXT);
CREATE TABLE IF NOT EXISTS entradas (
    loja TEXT, cnpj TEXT, periodo TEXT, item TEXT, descricao TEXT, cfop TEXT, cst_cofins TEXT, quantidade REAL,
    vl_liquido REAL, icms REAL, ipi REAL, pis_cofins REAL, arquivo TEXT,
    uf TEXT, vl_contabil REAL, cst_icms TEXT, aliq_icms REAL, icms_st REAL);
CREATE TABLE IF NOT EXISTS saidas (
    id INTEGER PRIMARY KEY, loja TEXT, cnpj TEXT, periodo TEXT, uf TEXT, item TEXT, descricao TEXT, ncm TEXT, cfop TEXT, quantidade REAL,
    receita_bruta REAL, icms REAL, ipi REAL, pis_cofins REAL, valor_liquido REAL, arquivo TEXT, cod_sit TEXT);
CREATE TABLE IF NOT EXISTS cadastro (
    item TEXT, descricao TEXT, ncm TEXT, cst TEXT, cclasstrib TEXT,
    reducao_informada TEXT, base_legal TEXT, ean TEXT, doc_id INTEGER);
CREATE TABLE IF NOT EXISTS revisoes (
    item TEXT PRIMARY KEY, cclasstrib TEXT, observacao TEXT, descricao TEXT, ncm TEXT, faturamento REAL,
    cclasstrib_anterior TEXT, situacao_anterior TEXT, revisado_em TEXT, aplicado_em TEXT);
CREATE TABLE IF NOT EXISTS itens_excluidos (
    item TEXT PRIMARY KEY, descricao TEXT, ncm TEXT, faturamento REAL, motivo TEXT, ativo INTEGER DEFAULT 1,
    excluido_em TEXT, aplicado_em TEXT);
CREATE TABLE IF NOT EXISTS lojas_uf (
    loja TEXT PRIMARY KEY, uf TEXT, origem TEXT, atualizado_em TEXT);
CREATE TABLE IF NOT EXISTS cfops_projeto (
    cfop TEXT PRIMARY KEY, simular INTEGER, atualizado_em TEXT);
CREATE TABLE IF NOT EXISTS itens_importados (
    item TEXT PRIMARY KEY, descricao TEXT, receita REAL, arquivo TEXT, importado_em TEXT);
CREATE TABLE IF NOT EXISTS arvore_produtos (
    item TEXT PRIMARY KEY, departamento TEXT, secao TEXT, grupo TEXT, subgrupo TEXT, categoria TEXT, descricao TEXT, status TEXT);
CREATE TABLE IF NOT EXISTS contabil_mensal (
    periodo TEXT, grupo TEXT, conta TEXT, descricao TEXT, valor REAL, arquivo TEXT);
CREATE TABLE IF NOT EXISTS contabil_resultado (
    periodo TEXT, conta TEXT, descricao TEXT, nivel REAL, superiores TEXT, valor REAL, arquivo TEXT);
CREATE TABLE IF NOT EXISTS despesas_revisao (
    conta TEXT PRIMARY KEY, tratamento TEXT, grupo_dre TEXT, revisado_em TEXT);
"""
ESQUEMA = ESQUEMA_CONTROLE + ESQUEMA_BASE
INDICES = [
    "CREATE INDEX IF NOT EXISTS ix_entradas_item ON entradas(item)",
    "CREATE INDEX IF NOT EXISTS ix_entradas_loja_item ON entradas(loja, item)",
    "CREATE INDEX IF NOT EXISTS ix_saidas_item ON saidas(item)",
    "CREATE INDEX IF NOT EXISTS ix_saidas_doc ON saidas(doc_id)",
    "CREATE INDEX IF NOT EXISTS ix_saidas_periodo ON saidas(periodo)",
    "CREATE INDEX IF NOT EXISTS ix_entradas_doc ON entradas(doc_id)",
    "CREATE INDEX IF NOT EXISTS ix_cadastro_item ON cadastro(item)",
]
TABELAS_BASE = ("entradas", "saidas", "cadastro")
SITUACOES_FORA = ("02", "03", "04", "05")      # SPED COD_SIT: cancelada, cancelada extemporânea, denegada, inutilizada


def conectar(caminho: Path | str = BANCO_PADRAO, base: bool = True) -> sqlite3.Connection:
    """Abre (ou cria) o banco. base=False: banco só de resultados (os dados vêm de outro banco, ver anexar_dados)."""
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(caminho, check_same_thread=False)
    # Ajustes de desempenho para cargas em lote (o banco é local e pode ser recriado a partir dos arquivos):
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=OFF")
    con.execute("PRAGMA temp_store=MEMORY")
    con.execute("PRAGMA cache_size=-200000")  # ~200 MB de cache
    con.executescript(ESQUEMA if base else ESQUEMA_CONTROLE)
    if not base:
        return con
    # bancos criados por versões anteriores: acrescenta as colunas novas
    novas = {"entradas": {"cnpj": "TEXT", "periodo": "TEXT", "uf": "TEXT", "vl_contabil": "REAL", "cst_icms": "TEXT",
                          "aliq_icms": "REAL", "icms_st": "REAL", "doc_id": "INTEGER"},
             "saidas": {"cnpj": "TEXT", "periodo": "TEXT", "doc_id": "INTEGER", "cod_sit": "TEXT"},
             "cadastro": {"doc_id": "INTEGER"},
             "documentos": {"valor": "REAL", "periodo_ini": "TEXT", "periodo_fim": "TEXT"}}
    for tabela, colunas in novas.items():
        existentes = {r[1] for r in con.execute(f"PRAGMA table_info({tabela})")}
        for c, t in colunas.items():
            if c not in existentes:
                con.execute(f"ALTER TABLE {tabela} ADD COLUMN {c} {t}")
    _cadastro_por_documento(con)
    return con


def _cadastro_por_documento(con: sqlite3.Connection) -> None:
    """Bancos antigos: o cadastro tinha o item como chave primária – importar um documento apagava o mesmo item de OUTRO documento.
    Refaz a tabela sem a chave (um item pode estar em vários documentos; as views usam o do documento gravado por último)."""
    if not any(r[1] == "item" and r[5] for r in con.execute("PRAGMA table_info(cadastro)")):
        return
    cols = [r[1] for r in con.execute("PRAGMA table_info(cadastro)")]
    lista = ", ".join(cols)
    con.execute("ALTER TABLE cadastro RENAME TO cadastro_antigo")
    con.execute("""CREATE TABLE cadastro (item TEXT, descricao TEXT, ncm TEXT, cst TEXT, cclasstrib TEXT, reducao_informada TEXT,
                   base_legal TEXT, ean TEXT, doc_id INTEGER)""")
    con.execute(f"INSERT INTO cadastro ({lista}) SELECT {lista} FROM cadastro_antigo")
    con.execute("DROP TABLE cadastro_antigo")
    con.execute("CREATE INDEX IF NOT EXISTS ix_cadastro_item ON cadastro(item)")
    con.commit()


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


BLOCO_LEITURA = 250_000


def ler(con: sqlite3.Connection, sql: str, params: tuple = ()) -> pd.DataFrame:
    """Consulta -> DataFrame, lida em blocos e com os textos repetidos compartilhados na memória.

    O SQLite devolve um objeto de texto novo para cada linha: com milhões de vendas, loja/item/mês/NCM/UF repetidos ocupavam
    gigabytes (erro "Unable to allocate"). Cada bloco passa os textos por uma categoria e volta a texto: o valor é o mesmo, mas
    as linhas apontam para um único objeto por texto distinto. As colunas e tipos são os do pandas.read_sql_query.
    """
    cur = con.execute(sql, params)
    cols = [d[0] for d in cur.description]
    partes = []
    while True:
        linhas = cur.fetchmany(BLOCO_LEITURA)
        if not linhas:
            break
        df = pd.DataFrame.from_records(linhas, columns=cols, coerce_float=True)
        del linhas
        if len(df) > 1000:
            for c in df.columns[df.dtypes.eq(object)]:
                col = df[c]
                if not col.isna().all():
                    df[c] = col.astype("category").astype(object).where(col.notna(), None)
        partes.append(df)
    if not partes:
        return pd.DataFrame(columns=cols)
    if len(partes) == 1:
        return partes[0]
    # coluna só com nulos num bloco (object) e numérica em outro: o bloco vazio passa a float, como no read_sql_query
    for c in cols:
        if any(p[c].dtype != object for p in partes):
            for p in partes:
                if p[c].dtype == object and p[c].isna().all():
                    p[c] = p[c].astype(float)
    return pd.concat(partes, ignore_index=True)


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
    return con.execute("SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') AND name=? UNION ALL "
                       "SELECT 1 FROM sqlite_temp_master WHERE type IN ('table', 'view') AND name=?", (tabela, tabela)).fetchone() is not None


def anexar_dados(con: sqlite3.Connection, dados: Path | str, doc_ids: list[int] | None = None, periodos: list[str] | None = None,
                 cfops_fora: list[str] | None = None) -> None:
    """Liga o banco de resultados ao dados.db do projeto: as tabelas entradas/saidas/cadastro passam a ser views (TEMP) sobre ele.

    - doc_ids: só os documentos em uso (None = todos);
    - periodos: meses das Saídas a simular (None = todos). As Entradas NÃO são filtradas por mês: qualquer compra até o mês
      da venda serve de base de custo.
    - cfops_fora: CFOPs de Saídas que não são venda (transferência, devolução de compra, remessa, cupom já registrado no ECF…):
      ficam fora de `saidas` e `saidas_todas`; `saidas_importadas` guarda tudo o que foi importado (conciliação com o realizado).
    O código que lê "FROM saidas" funciona igual, sem saber de onde vêm os dados.
    """
    con.execute("ATTACH DATABASE ? AS d", (str(dados),))
    docs = "" if doc_ids is None else f"doc_id IN ({','.join(str(int(x)) for x in doc_ids) or 'NULL'})"
    meses = "" if not periodos else "periodo IN (" + ",".join("'" + p.replace("'", "") + "'" for p in periodos) + ")"
    tem = lambda t: con.execute("SELECT 1 FROM d.sqlite_master WHERE type = 'table' AND name = ?", (t,)).fetchone() is not None
    # itens excluídos da simulação pelo usuário (linhas indevidas): somem das Saídas; saidas_todas guarda todas (atualização parcial)
    excl = "item NOT IN (SELECT item FROM d.itens_excluidos WHERE ativo = 1)" if tem("itens_excluidos") else ""
    fora = ("COALESCE(cfop, '') NOT IN (" + ",".join("'" + str(c).replace("'", "") + "'" for c in cfops_fora) + ")") if cfops_fora else ""
    # notas canceladas, denegadas ou inutilizadas (situação do documento) nunca entram
    tem_sit = any(r[1] == "cod_sit" for r in con.execute("PRAGMA d.table_info(saidas)"))
    cancel = ("COALESCE(cod_sit, '') NOT IN (" + ",".join("'" + c + "'" for c in SITUACOES_FORA) + ")") if tem_sit else ""
    for t in TABELAS_BASE:
        cond = [c for c in (docs, meses if t == "saidas" else "") if c]
        if t == "saidas":
            con.execute("CREATE TEMP VIEW saidas_importadas AS SELECT * FROM d.saidas" + (" WHERE " + " AND ".join(cond) if cond else ""))
            cond += [c for c in (fora, cancel) if c]
            con.execute("CREATE TEMP VIEW saidas_todas AS SELECT * FROM d.saidas" + (" WHERE " + " AND ".join(cond) if cond else ""))
        if t in ("saidas", "cadastro"):
            cond += [excl] if excl else []
        where = (" WHERE " + " AND ".join(cond)) if cond else ""
        if t == "cadastro":       # item em mais de um documento: vale a linha gravada por último
            con.execute(f"CREATE TEMP VIEW cadastro AS SELECT * FROM d.cadastro WHERE rowid IN "
                        f"(SELECT MAX(rowid) FROM d.cadastro{where} GROUP BY item)")
            continue
        con.execute(f"CREATE TEMP VIEW {t} AS SELECT * FROM d.{t}" + where)
    for t in ("revisoes", "lojas_uf", "itens_excluidos", "itens_importados", "contabil_mensal", "arvore_produtos"):   # complementos
        if con.execute("SELECT 1 FROM d.sqlite_master WHERE type = 'table' AND name = ?", (t,)).fetchone():
            con.execute(f"CREATE TEMP VIEW {t} AS SELECT * FROM d.{t}")
