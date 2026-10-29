"""Documentos do projeto no banco de dados (dados.db): importação na entrada, uma vez por arquivo.

Fluxo (painel):
  1. adicionar o arquivo -> conferir o tipo e as colunas (com os primeiros valores);
  2. registrar(...) + importar_documento(...): o arquivo é lido UMA vez e só as colunas confirmadas, já tratadas (CFOP de saída,
     loja sem dígito verificador, período), vão para o dados.db, marcadas com o doc_id;
  3. o processamento lê direto do dados.db (banco.anexar_dados), sem abrir os arquivos de novo.
Para trocar uma coluna, remove-se o documento e importa-se de novo. O arquivo original não é copiado para o projeto.
"""
from __future__ import annotations

import json
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import banco
from .importacao import importar

DADOS = "dados.db"
ESPACO_MINIMO = int(1.5e9)   # bytes livres exigidos para importar (o SQLite precisa de espaço para a transação)


def caminho_dados(pasta: Path | str) -> Path:
    return Path(pasta) / DADOS


def conectar(pasta: Path | str):
    return banco.conectar(caminho_dados(pasta))


def registrar(pasta: Path | str, origem: str | Path, tipo: str, mapeamento: dict) -> int:
    """Cadastra o documento (ainda não importado) e devolve o doc_id."""
    origem = Path(origem)
    st = origem.stat()
    con = conectar(pasta)
    try:
        cur = con.execute("INSERT INTO documentos(tipo, nome, origem, tamanho, modificado, mapeamento, situacao) VALUES (?,?,?,?,?,?,?)",
                          (tipo, origem.name, str(origem), st.st_size, int(st.st_mtime), json.dumps(mapeamento, ensure_ascii=False), "pendente"))
        con.commit()
        return int(cur.lastrowid)
    finally:
        con.close()


def _apaga_linhas(con, doc_id: int) -> None:
    for t in banco.TABELAS_BASE:
        con.execute(f"DELETE FROM {t} WHERE doc_id = ?", (doc_id,))


def importar_documento(pasta: Path | str, doc_id: int, progresso=None) -> dict:
    """Lê o arquivo do documento com as colunas confirmadas e grava no dados.db (substitui o que havia desse documento)."""
    con = conectar(pasta)
    try:
        doc = con.execute("SELECT tipo, origem, mapeamento FROM documentos WHERE doc_id = ?", (doc_id,)).fetchone()
        if not doc:
            raise ValueError(f"documento {doc_id} não cadastrado")
        tipo, origem, mapa = doc[0], doc[1], json.loads(doc[2] or "{}")
        if not Path(origem).exists():
            con.execute("UPDATE documentos SET situacao = ? WHERE doc_id = ?", ("erro: arquivo não encontrado", doc_id))
            con.commit()
            return dict(situacao="ERRO – arquivo não encontrado: " + origem, linhas=0, avisos=[])
        livre = shutil.disk_usage(Path(pasta).resolve()).free
        precisa = max(ESPACO_MINIMO, Path(origem).stat().st_size // 2)   # banco + transação: ~metade do arquivo, no mínimo 1,5 GB
        if livre < precisa:
            msg = (f"erro: pouco espaço em disco ({livre / 1e9:.1f} GB livres; são necessários cerca de {precisa / 1e9:.1f} GB). "
                   "Libere espaço no disco do projeto e importe de novo")
            con.execute("UPDATE documentos SET situacao = ? WHERE doc_id = ?", (msg, doc_id))
            con.commit()
            return dict(situacao="ERRO – " + msg[6:], linhas=0, avisos=[])
        con.execute("UPDATE documentos SET situacao = 'importando' WHERE doc_id = ?", (doc_id,))
        _apaga_linhas(con, doc_id)
        con.commit()
        res = importar([origem], tipo, con, substituir=False, mapas={origem: mapa}, progresso=progresso, doc_id=doc_id)
        linhas = sum(r["linhas"] for r in res)
        ok = linhas > 0 and any(r["situacao"] == "OK" for r in res)
        avisos = [f"[{r['aba']}] {a}" for r in res for a in r["avisos"]] + [f"[{r['aba']}] {r['situacao']}" for r in res if r["situacao"] != "OK"]
        con.execute("UPDATE documentos SET situacao = ?, linhas = ?, avisos = ?, importado_em = ? WHERE doc_id = ?",
                    ("importado" if ok else "erro: nenhuma linha importada", linhas, json.dumps(avisos, ensure_ascii=False),
                     datetime.now().isoformat(timespec="seconds"), doc_id))
        _grava_totais(con, doc_id, tipo)
        con.commit()
        return dict(situacao="OK" if ok else "ERRO – nenhuma linha importada", linhas=linhas, avisos=avisos, abas=res)
    except Exception as e:
        con.execute("UPDATE documentos SET situacao = ? WHERE doc_id = ?", (f"erro: {e}"[:200], doc_id))
        con.commit()
        raise
    finally:
        con.close()


VALOR_DOC = {"saidas": "SUM(receita_bruta)", "entradas": "SUM(COALESCE(NULLIF(vl_contabil, 0), vl_liquido))"}


def _grava_totais(con, doc_id: int, tipo: str) -> None:
    """Valor (Saídas: receita bruta; Entradas: valor contábil ou líquido) e período do documento, guardados em documentos."""
    if tipo not in VALOR_DOC:
        return
    valor, ini, fim = con.execute(f"""SELECT {VALOR_DOC[tipo]}, MIN(NULLIF(NULLIF(periodo, ''), 'INVALIDO')),
                                         MAX(NULLIF(NULLIF(periodo, ''), 'INVALIDO')) FROM {tipo} WHERE doc_id = ?""", (doc_id,)).fetchone()
    con.execute("UPDATE documentos SET valor = ?, periodo_ini = ?, periodo_fim = ? WHERE doc_id = ?", (valor or 0.0, ini or "", fim or "", doc_id))


def completar_totais(pasta: Path | str) -> int:
    """Documentos importados antes desta versão: calcula o total e o período uma vez (depois só são lidos)."""
    if not caminho_dados(pasta).exists():
        return 0
    con = conectar(pasta)
    try:
        faltam = con.execute("SELECT doc_id, tipo FROM documentos WHERE situacao = 'importado' AND valor IS NULL").fetchall()
        for doc_id, tipo in faltam:
            _grava_totais(con, doc_id, tipo)
        con.commit()
        return len(faltam)
    finally:
        con.close()


def remover(pasta: Path | str, doc_id: int) -> None:
    """Apaga o documento e as linhas dele do banco."""
    con = conectar(pasta)
    try:
        _apaga_linhas(con, doc_id)
        con.execute("DELETE FROM documentos WHERE doc_id = ?", (doc_id,))
        con.commit()
    finally:
        con.close()


def listar(pasta: Path | str) -> pd.DataFrame:
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["doc_id", "tipo", "nome", "origem", "situacao", "linhas", "importado_em", "valor", "periodo_ini", "periodo_fim"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT doc_id, tipo, nome, origem, situacao, linhas, importado_em, avisos, valor, periodo_ini, periodo_fim "
                              "FROM documentos ORDER BY doc_id")
    finally:
        con.close()


def resumo_meses(pasta: Path | str, doc_ids: list[int] | None = None) -> pd.DataFrame:
    """Linhas e valor por mês, de Saídas (receita bruta) e Entradas (valor contábil ou líquido), direto do banco (SQL)."""
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["tipo", "periodo", "linhas", "valor"])
    filtro = "" if doc_ids is None else f" WHERE doc_id IN ({','.join(str(int(x)) for x in doc_ids) or 'NULL'})"
    con = conectar(pasta)
    try:
        return banco.ler(con, f"""
            SELECT 'saidas' AS tipo, COALESCE(periodo, '') AS periodo, COUNT(*) AS linhas, SUM(receita_bruta) AS valor FROM saidas{filtro}
            GROUP BY 2
            UNION ALL
            SELECT 'entradas', COALESCE(periodo, ''), COUNT(*), SUM(COALESCE(NULLIF(vl_contabil, 0), vl_liquido)) FROM entradas{filtro}
            GROUP BY 2
            ORDER BY 1, 2""")
    finally:
        con.close()
