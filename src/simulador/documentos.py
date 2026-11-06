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


# ---------------- revisões do usuário (aba Benefícios): ficam no dados.db e valem em todo processamento
def revisoes(pasta: Path | str) -> pd.DataFrame:
    """Revisões salvas. aplicado_em vazio = ainda não refletida no resultado; cclasstrib vazio = revisão desfeita (a reaplicar)."""
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["item", "cclasstrib", "observacao", "descricao", "ncm", "faturamento", "cclasstrib_anterior",
                                     "situacao_anterior", "revisado_em", "aplicado_em"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM revisoes ORDER BY revisado_em DESC")
    finally:
        con.close()


def gravar_revisao(pasta: Path | str, item: str, cclasstrib: str, observacao: str = "", descricao: str = "", ncm: str = "",
                   faturamento: float = 0.0, cclasstrib_anterior: str = "", situacao_anterior: str = "") -> None:
    con = conectar(pasta)
    try:
        con.execute("""INSERT INTO revisoes(item, cclasstrib, observacao, descricao, ncm, faturamento, cclasstrib_anterior, situacao_anterior,
                                            revisado_em, aplicado_em) VALUES (?,?,?,?,?,?,?,?,?,NULL)
                       ON CONFLICT(item) DO UPDATE SET cclasstrib = excluded.cclasstrib, observacao = excluded.observacao,
                                                       revisado_em = excluded.revisado_em, aplicado_em = NULL""",
                    (str(item), str(cclasstrib).zfill(6), observacao, descricao, ncm, float(faturamento or 0), cclasstrib_anterior,
                     situacao_anterior, datetime.now().isoformat(timespec="seconds")))
        con.commit()
    finally:
        con.close()


def gravar_revisoes(pasta: Path | str, revs: list[dict]) -> int:
    """Grava várias revisões de uma vez (aprovação em lote no painel). Cada dict: item, cclasstrib e, opcionais, os demais campos."""
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        con.executemany("""INSERT INTO revisoes(item, cclasstrib, observacao, descricao, ncm, faturamento, cclasstrib_anterior, situacao_anterior,
                                                revisado_em, aplicado_em) VALUES (?,?,?,?,?,?,?,?,?,NULL)
                           ON CONFLICT(item) DO UPDATE SET cclasstrib = excluded.cclasstrib, observacao = excluded.observacao,
                                                           revisado_em = excluded.revisado_em, aplicado_em = NULL""",
                        [(str(r["item"]), str(r["cclasstrib"]).zfill(6), r.get("observacao") or "", r.get("descricao") or "", r.get("ncm") or "",
                          float(r.get("faturamento") or 0), r.get("cclasstrib_anterior") or "", r.get("situacao_anterior") or "", agora)
                         for r in revs])
        con.commit()
        return len(revs)
    finally:
        con.close()


def desfazer_revisao(pasta: Path | str, item: str) -> None:
    """Marca a revisão como desfeita (cClassTrib vazio): a próxima atualização volta o item ao enquadramento do sistema."""
    con = conectar(pasta)
    try:
        con.execute("UPDATE revisoes SET cclasstrib = '', revisado_em = ?, aplicado_em = NULL WHERE item = ?",
                    (datetime.now().isoformat(timespec="seconds"), str(item)))
        con.commit()
    finally:
        con.close()


def marcar_revisoes_aplicadas(pasta: Path | str, ate: str) -> None:
    """Revisões e exclusões salvas até `ate` (início do processamento) já estão no resultado; as desfeitas saem da tabela."""
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        con.execute("DELETE FROM revisoes WHERE COALESCE(cclasstrib, '') = '' AND revisado_em <= ?", (ate,))
        con.execute("UPDATE revisoes SET aplicado_em = ? WHERE aplicado_em IS NULL AND revisado_em <= ?", (agora, ate))
        con.execute("DELETE FROM itens_excluidos WHERE ativo = 0 AND excluido_em <= ?", (ate,))
        con.execute("UPDATE itens_excluidos SET aplicado_em = ? WHERE aplicado_em IS NULL AND excluido_em <= ?", (agora, ate))
        con.commit()
    finally:
        con.close()


# ---------------- itens excluídos da simulação (linhas indevidas: "ISENTO", código genérico, NCM inválida...)
def itens_excluidos(pasta: Path | str) -> pd.DataFrame:
    """Exclusões salvas. ativo = 0: restaurado, a aplicar; aplicado_em vazio: ainda não refletida no resultado."""
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["item", "descricao", "ncm", "faturamento", "motivo", "ativo", "excluido_em", "aplicado_em"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM itens_excluidos ORDER BY excluido_em DESC, faturamento DESC")
    finally:
        con.close()


def excluir_itens(pasta: Path | str, itens: list[dict], motivo: str = "") -> int:
    """Tira os itens da simulação (as vendas deles deixam de entrar). Não apaga nada do banco: dá para restaurar."""
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        con.executemany("""INSERT INTO itens_excluidos(item, descricao, ncm, faturamento, motivo, ativo, excluido_em, aplicado_em)
                           VALUES (?,?,?,?,?,1,?,NULL)
                           ON CONFLICT(item) DO UPDATE SET motivo = excluded.motivo, ativo = 1, excluido_em = excluded.excluido_em,
                                                           aplicado_em = NULL""",
                        [(str(x["item"]), x.get("descricao") or "", x.get("ncm") or "", float(x.get("faturamento") or 0), motivo, agora)
                         for x in itens])
        con.commit()
        return len(itens)
    finally:
        con.close()


def restaurar_itens(pasta: Path | str, itens: list[str]) -> None:
    """Volta os itens para a simulação (exclusão ainda não aplicada some; aplicada fica marcada até o próximo processamento)."""
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        for i in itens:
            con.execute("DELETE FROM itens_excluidos WHERE item = ? AND aplicado_em IS NULL", (str(i),))
            con.execute("UPDATE itens_excluidos SET ativo = 0, excluido_em = ?, aplicado_em = NULL WHERE item = ?", (agora, str(i)))
        con.commit()
    finally:
        con.close()


# ---------------- UF de cada loja (estabelecimento da empresa)
def lojas_uf(pasta: Path | str) -> pd.DataFrame:
    """Lojas com venda, receita e UF (calculada pelas operações internas ou informada pelo usuário)."""
    from .importacao import atualizar_lojas_uf
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["loja", "linhas", "receita", "uf", "origem"])
    con = conectar(pasta)
    try:
        atualizar_lojas_uf(con)
        return banco.ler(con, """SELECT s.loja, s.linhas, s.receita, COALESCE(u.uf, '') AS uf, COALESCE(u.origem, '') AS origem
                                 FROM (SELECT loja, COUNT(*) AS linhas, SUM(receita_bruta) AS receita FROM saidas GROUP BY loja) s
                                 LEFT JOIN lojas_uf u ON u.loja = s.loja ORDER BY s.receita DESC""")
    finally:
        con.close()


def lojas_uf_informadas(pasta: Path | str) -> dict[str, str]:
    if not caminho_dados(pasta).exists():
        return {}
    con = conectar(pasta)
    try:
        return dict(con.execute("SELECT loja, uf FROM lojas_uf WHERE origem = 'informada' ORDER BY loja").fetchall())
    finally:
        con.close()


def informar_lojas_uf(pasta: Path | str, ufs: dict[str, str]) -> None:
    """UF informada pelo usuário por loja; UF vazia apaga a informada (volta a valer a das operações internas)."""
    from .importacao import atualizar_lojas_uf
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        for loja, uf in ufs.items():
            con.execute("DELETE FROM lojas_uf WHERE loja = ?", (str(loja),))
            if (uf or "").strip():
                con.execute("INSERT INTO lojas_uf(loja, uf, origem, atualizado_em) VALUES (?, ?, 'informada', ?)",
                            (str(loja), uf.strip().upper(), agora))
        con.commit()
        atualizar_lojas_uf(con)
    finally:
        con.close()


def resumo_meses(pasta: Path | str, doc_ids: list[int] | None = None, tipos: tuple[str, ...] = ("saidas", "entradas")) -> pd.DataFrame:
    """Linhas e valor por mês, de Saídas (receita bruta) e Entradas (valor contábil ou líquido), direto do banco (SQL)."""
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["tipo", "periodo", "linhas", "valor"])
    filtro = "" if doc_ids is None else f" WHERE doc_id IN ({','.join(str(int(x)) for x in doc_ids) or 'NULL'})"
    con = conectar(pasta)
    try:
        partes = {"saidas": f"""SELECT 'saidas' AS tipo, COALESCE(periodo, '') AS periodo, COUNT(*) AS linhas, SUM(receita_bruta) AS valor
                                FROM saidas{filtro} GROUP BY 2""",
                  "entradas": f"""SELECT 'entradas' AS tipo, COALESCE(periodo, '') AS periodo, COUNT(*) AS linhas,
                                  SUM(COALESCE(NULLIF(vl_contabil, 0), vl_liquido)) AS valor FROM entradas{filtro} GROUP BY 2"""}
        return banco.ler(con, " UNION ALL ".join(partes[t_] for t_ in tipos) + " ORDER BY 1, 2")
    finally:
        con.close()


# ---------------- natureza das Saídas pelo CFOP (o que é venda entra na simulação)
NATUREZA_SEM_CFOP = "CFOP não informado"


def natureza_cfops(cfops, cfg=None, informados: dict[str, int] | None = None) -> pd.DataFrame:
    """CFOP -> natureza, simular (1/0), descrição e origem da regra ('regra' = config/cfop_vendas.csv, 'usuário' = painel).

    Pelos 3 últimos dígitos (5/6/7xxx). Fora da tabela: x1xx e x4xx contam como venda; o resto é "outras saídas" (fora).
    Sem CFOP: entra (não há como classificar).
    """
    from .config import Configuracao
    cfg = cfg or Configuracao()
    tab = cfg.cfop_vendas().drop_duplicates("cfop_final").set_index("cfop_final")
    informados = informados or {}
    linhas = []
    for c in sorted({str(x or "").strip() for x in cfops}):
        if not c.isdigit() or len(c) != 4:
            nat, sim, desc = NATUREZA_SEM_CFOP, 1, ""
        elif c[1:] in tab.index:
            r = tab.loc[c[1:]]
            nat, sim, desc = r["natureza"], int(r["simular"]), r["descricao"]
        elif c[0] in "567" and c[1] in "14":
            nat, sim, desc = "Venda", 1, "Venda (regra geral: CFOP x1xx/x4xx)"
        else:
            nat, sim, desc = "Outras saídas (CFOP não listado)", 0, "Não é venda pela regra geral – inclua em config/cfop_vendas.csv se for"
        origem = "regra"
        if c in informados:
            sim, origem = int(informados[c]), "usuário"
        linhas.append(dict(cfop=c, natureza=nat, simular=sim, descricao=desc, origem=origem))
    return pd.DataFrame(linhas, columns=["cfop", "natureza", "simular", "descricao", "origem"])


def cfops_informados(pasta: Path | str) -> dict[str, int]:
    if not caminho_dados(pasta).exists():
        return {}
    con = conectar(pasta)
    try:
        return {c: int(s) for c, s in con.execute("SELECT cfop, simular FROM cfops_projeto ORDER BY cfop").fetchall()}
    finally:
        con.close()


def informar_cfops(pasta: Path | str, escolhas: dict[str, int | None]) -> None:
    """Simular (1) ou não (0) cada CFOP no projeto; None apaga a escolha (volta a valer a regra)."""
    agora = datetime.now().isoformat(timespec="seconds")
    con = conectar(pasta)
    try:
        for c, s in escolhas.items():
            con.execute("DELETE FROM cfops_projeto WHERE cfop = ?", (str(c),))
            if s is not None:
                con.execute("INSERT INTO cfops_projeto(cfop, simular, atualizado_em) VALUES (?, ?, ?)", (str(c), int(s), agora))
        con.commit()
    finally:
        con.close()


def resumo_vendas(pasta: Path | str, doc_ids: list[int] | None = None, cfg=None) -> pd.DataFrame:
    """Saídas importadas por mês e CFOP (linhas, receita, ICMS, PIS/COFINS, IPI), com a natureza e se entram na simulação."""
    cols = ["periodo", "cfop", "linhas", "receita_bruta", "icms", "pis_cofins", "ipi", "natureza", "simular", "descricao", "origem"]
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=cols)
    filtro = "" if doc_ids is None else f" WHERE doc_id IN ({','.join(str(int(x)) for x in doc_ids) or 'NULL'})"
    con = conectar(pasta)
    try:
        r = banco.ler(con, f"""SELECT COALESCE(periodo, '') AS periodo, COALESCE(cfop, '') AS cfop, COUNT(*) AS linhas,
                                      SUM(receita_bruta) AS receita_bruta, SUM(icms) AS icms, SUM(pis_cofins) AS pis_cofins, SUM(ipi) AS ipi
                               FROM saidas{filtro} GROUP BY 1, 2 ORDER BY 1, 2""")
        inf = {c: int(s) for c, s in con.execute("SELECT cfop, simular FROM cfops_projeto").fetchall()}
    finally:
        con.close()
    nat = natureza_cfops(r["cfop"], cfg, inf)
    return r.merge(nat, on="cfop", how="left")[cols]


def cfops_fora(pasta: Path | str, doc_ids: list[int] | None = None, cfg=None) -> list[str]:
    """CFOPs das Saídas em uso que não entram na simulação (não são venda, pela regra ou pela escolha do usuário)."""
    r = resumo_vendas(pasta, doc_ids, cfg)
    return sorted(r.loc[r["simular"] == 0, "cfop"].unique().tolist())
