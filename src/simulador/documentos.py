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


def importar_documento(pasta: Path | str, doc_id: int, progresso=None, cfg=None) -> dict:
    """Lê o arquivo do documento com as colunas confirmadas e grava no dados.db (substitui o que havia desse documento).

    `cfg`: configuração do projeto (padrão: Configuracao(projeto=pasta)) – os ajustes de ERP do cliente valem na importação."""
    from .config import Configuracao
    cfg = cfg or Configuracao(projeto=Path(pasta))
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
        res = importar([origem], tipo, con, substituir=False, mapas={origem: mapa}, progresso=progresso, doc_id=doc_id, cfg=cfg)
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
        # importação interrompida: desfaz a transação aberta e apaga as linhas já gravadas deste documento (arquivo a arquivo há commit)
        try:
            con.rollback()
            _apaga_linhas(con, doc_id)
            con.execute("UPDATE documentos SET situacao = ?, linhas = 0 WHERE doc_id = ?", (f"erro: {e}"[:200], doc_id))
            con.commit()
        except Exception:  # noqa: BLE001 – o erro original é o que importa
            pass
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
NATUREZA_CANCELADA = "Nota cancelada / denegada / inutilizada"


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
    canc = "(" + ",".join("'" + c + "'" for c in banco.SITUACOES_FORA) + ")"
    con = conectar(pasta)
    try:
        r = banco.ler(con, f"""SELECT COALESCE(periodo, '') AS periodo, COALESCE(cfop, '') AS cfop,
                                      CASE WHEN COALESCE(cod_sit, '') IN {canc} THEN 1 ELSE 0 END AS cancelada, COUNT(*) AS linhas,
                                      SUM(receita_bruta) AS receita_bruta, SUM(icms) AS icms, SUM(pis_cofins) AS pis_cofins, SUM(ipi) AS ipi
                               FROM saidas{filtro} GROUP BY 1, 2, 3 ORDER BY 1, 2, 3""")
        inf = {c: int(s) for c, s in con.execute("SELECT cfop, simular FROM cfops_projeto").fetchall()}
    finally:
        con.close()
    nat = natureza_cfops(r["cfop"], cfg, inf)
    r = r.merge(nat, on="cfop", how="left")
    c = r["cancelada"] == 1                  # nota cancelada/denegada/inutilizada: fora sempre, qualquer que seja o CFOP
    r.loc[c, "natureza"] = NATUREZA_CANCELADA
    r.loc[c, "simular"] = 0
    r.loc[c, "descricao"] = "Situação do documento 02 a 05 (cancelada, cancelada extemporânea, denegada ou inutilizada)"
    r.loc[c, "origem"] = "situação do documento"
    return r[cols + ["cancelada"]]


def cfops_fora(pasta: Path | str, doc_ids: list[int] | None = None, cfg=None) -> list[str]:
    """CFOPs das Saídas em uso que não entram na simulação (não são venda, pela regra ou pela escolha do usuário)."""
    r = resumo_vendas(pasta, doc_ids, cfg)
    r = r[r["cancelada"] == 0]                 # as canceladas saem pela situação do documento, não pelo CFOP
    return sorted(r.loc[r["simular"] == 0, "cfop"].unique().tolist())


# ---------------- complementos do projeto: itens importados pelo cliente e balancete contábil (ECD)
def _ler_planilha(arquivo: Path | str) -> pd.DataFrame:
    """Planilha de complemento (itens importados, balancete, árvore). CSV/TXT: separador e encoding detectados (UTF-8 ou cp1252) e
    linhas de título antes do cabeçalho ignoradas (o cabeçalho é a primeira linha com o número de colunas mais comum)."""
    arquivo = Path(arquivo)
    if arquivo.suffix.lower() in (".csv", ".txt"):
        from .leitura import topo_csv
        sep, enc, topo = topo_csv(arquivo, 60)
        n = [len(r) for r in topo if r]
        moda = max(set(n), key=n.count) if n else 0
        cab = next((i for i, r in enumerate(topo) if r and len(r) == moda), 0)
        return pd.read_csv(arquivo, sep=sep, dtype=str, encoding=enc, encoding_errors="replace", skiprows=cab, engine="python")
    return pd.read_excel(arquivo, dtype=object)


def importar_itens_importados(pasta: Path | str, arquivo: Path | str) -> dict:
    """Lista de itens que o próprio cliente importa (ex.: "Vendas 2025 de Itens de Importação.xlsx"). A coluna do código é a que mais
    casa com os itens das Saídas; descrição e valor de venda, se houver. Substitui a lista anterior. No IS, esses itens são 100%
    importados (fator de ajuste do art. 8º sobre toda a compra)."""
    from .leitura import chave, numero
    df = _ler_planilha(arquivo)
    con = conectar(pasta)
    try:
        vendidos = {r[0] for r in con.execute("SELECT DISTINCT item FROM saidas")}
        melhor, n_melhor = None, 0
        for c in df.columns:
            v = df[c].dropna().map(chave)
            n = int(v.isin(vendidos).sum())
            if n > n_melhor:
                melhor, n_melhor = c, n
        if melhor is None:
            raise ValueError("nenhuma coluna da planilha tem códigos de item que existam nas Saídas do projeto")
        cols = [str(c) for c in df.columns]
        desc = next((c for c in df.columns if c != melhor and df[c].dtype == object and df[c].astype(str).str.len().median() > 12), None)
        val = next((c for c in df.columns if any(p in str(c).upper() for p in ("VENDA", "RECEITA", "FATUR", "VALOR"))), None)
        it = pd.DataFrame({"item": df[melhor].map(chave), "descricao": df[desc].astype(str).str.strip() if desc is not None else "",
                           "receita": numero(df[val]) if val is not None else 0.0})
        it = it[it["item"] != ""].groupby("item", as_index=False).agg(descricao=("descricao", "first"), receita=("receita", "sum"))
        it["arquivo"] = str(arquivo); it["importado_em"] = datetime.now().isoformat(timespec="seconds")
        con.execute("DELETE FROM itens_importados")
        banco.gravar(con, "itens_importados", it)
        con.commit()
        casados = int(it["item"].isin(vendidos).sum())
    finally:
        con.close()
    return dict(itens=len(it), casados=casados, coluna_item=str(melhor), colunas=cols)


def itens_importados(pasta: Path | str) -> pd.DataFrame:
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["item", "descricao", "receita", "arquivo", "importado_em"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM itens_importados ORDER BY receita DESC")
    finally:
        con.close()


GRUPOS_CONTABEIS = {"receita": "Receita bruta de vendas", "icms": "(−) ICMS sobre vendas", "pis_cofins": "(−) PIS/COFINS sobre vendas",
                    "canceladas": "(−) Vendas canceladas e devoluções", "outras_deducoes": "(−) Outras deduções", "cmv": "(−) CMV"}


def classificar_contas(df: pd.DataFrame) -> pd.Series:
    """Grupo de cada conta do balancete, pela descrição e pelas contas sintéticas acima dela (prefixo do código, sem os zeros à
    direita), no mesmo período (o plano de contas pode mudar no ano): receita de venda/revenda de mercadorias; deduções (ICMS,
    PIS/COFINS, cancelamentos/devoluções, outras); CMV. Palavras comuns de planos de contas (sem acento, maiúsculas)."""
    import unicodedata
    tira = lambda x: unicodedata.normalize("NFKD", str(x if x is not None else "").upper()).encode("ascii", "ignore").decode()
    grupo = pd.Series("", index=df.index, dtype=object)
    for _, g in df.groupby(df["periodo"].fillna(""), sort=False):
        cod = g["conta"].astype(str)
        desc = g["descricao"].map(tira)
        sint = g[g["tipo"].astype(str).str.upper().str.startswith("S")].drop_duplicates("conta")
        pref = [(str(c).rstrip("0") or str(c), tira(d)) for c, d in zip(sint["conta"], sint["descricao"])]
        cache = {}
        for ix, c, d in zip(g.index, cod, desc):
            if c not in cache:
                cache[c] = " | ".join(dd for k, dd in pref if c.startswith(k) and c != k.ljust(len(c), "0") and c != k)
            acima = cache[c]
            if ("CANCEL" in d or "DEVOL" in d) and "VENDA" in d:
                grupo[ix] = "canceladas"
            elif "DEDU" in acima or "IMPOSTOS INCIDENTES" in acima:
                grupo[ix] = "icms" if "ICMS" in d else ("pis_cofins" if ("PIS" in d or "COFINS" in d) else "outras_deducoes")
            elif ("CUSTO" in acima and "MERCADORIA" in acima) or "CMV" in acima or ("CUSTO" in d and "MERCADORIA" in d):
                grupo[ix] = "cmv"
            elif "RECEITA" in d and ("REVENDA" in d or "VENDA DE MERC" in d or "VENDAS DE MERC" in d or "MERCADORIA" in d):
                grupo[ix] = "receita"
    return grupo


COLUNAS_BALANCETE = {   # nome exato (normalizado) primeiro; depois, partes do nome (sem pegar CONTA SUPERIOR, DESCRIÇÃO DA CONTA…)
    "periodo": (("PERIODO", "DTINI", "DATA", "COMPETENCIA", "MES", "DTFIN"), ("PER", "DATA", "DT")),
    "conta": (("CONTA", "CODCTA", "CODIGOCONTA", "CODCONTA", "CONTACONTABIL", "CODIGO"), ("CONTA", "CTA")),
    "descricao": (("DESCRICAO", "DESCRICAOCONTA", "NOMECONTA", "NOME", "CTA"), ("DESC", "NOME")),
    "tipo": (("TIPO", "INDCTA", "TIPOCONTA"), ("TIPO", "INDCTA")),
    "debito": (("DEBITO", "DEBITOS", "VLDEB", "VALORDEBITO"), ("DEB",)),
    "credito": (("CREDITO", "CREDITOS", "VLCRED", "VALORCREDITO"), ("CRED",)),
}
FORA_COLUNA = {"conta": ("DESC", "NAT", "TIPO", "NIVEL", "SUP", "PAI", "NOME", "REFER"), "descricao": ("SUP", "PAI"),
               "tipo": (), "periodo": (), "debito": ("SALDO",), "credito": ("SALDO",)}


def colunas_balancete(colunas) -> dict:
    """Coluna do arquivo para cada campo do balancete: nome exato (sem acento, espaço e pontuação) antes de parte do nome."""
    from .leitura import normalizar_texto
    up = {c: normalizar_texto(c) for c in colunas}
    usadas, col = set(), {}
    for k, (exatos, partes) in COLUNAS_BALANCETE.items():
        achou = next((c for e in exatos for c, u in up.items() if u == e and c not in usadas), None)
        if achou is None:
            fora = FORA_COLUNA.get(k, ())
            achou = next((c for p in partes for c, u in up.items()
                          if p in u and c not in usadas and not any(f in u for f in fora)), None)
        if achou is not None:
            col[k] = achou; usadas.add(achou)
    return col


def importar_balancete(pasta: Path | str, arquivo: Path | str) -> dict:
    """Balancete contábil mensal (ECD I150/I155: período, conta, descrição, tipo, débito, crédito). Guarda, por mês, receita de
    venda de mercadorias, deduções e CMV (tabela contabil_mensal) para conferir a base recebida com a contabilidade do cliente.
    Devolve também `avisos` (grupo sem conta, período não reconhecido, módulo 2 sem as contas de resultado)."""
    from .importacao import periodo as _periodo
    from .leitura import numero
    df = _ler_planilha(arquivo)
    col = colunas_balancete(df.columns)
    falta = [k for k in COLUNAS_BALANCETE if k not in col]
    if falta:
        raise ValueError("colunas não encontradas no balancete: " + ", ".join(falta)
                         + f" (colunas do arquivo: {', '.join(str(c) for c in df.columns[:20])})")
    avisos = []
    b = pd.DataFrame({k: df[v] for k, v in col.items()})
    b["tipo"] = b["tipo"].astype(str)
    b["conta"] = b["conta"].astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
    # data da ECD (DDMMAAAA: 01012025 – ou 1012025, sem o zero à esquerda, se a planilha tratou como número), 01/2025, 2025-01…
    bruto = b["periodo"].map(lambda v: v if hasattr(v, "year") else str(v).strip())
    bruto = bruto.map(lambda v: v.zfill(8) if isinstance(v, str) and v.isdigit() and len(v) == 7 else v)
    per = _periodo(bruto)
    ruins = per.isin(["", "INVALIDO"])
    if ruins.any():
        avisos.append(f"{int(ruins.sum())} linha(s) do balancete com período não reconhecido (ex.: {bruto[ruins].astype(str).iloc[0]}) – ficaram fora")
    b["periodo"] = per.where(~ruins, None)
    b["grupo"] = classificar_contas(b)
    a = b[(b["grupo"] != "") & b["tipo"].str.upper().str.startswith("A") & b["periodo"].notna()].copy()
    deb, cred = numero(a["debito"]), numero(a["credito"])
    a["valor"] = (cred - deb).where(a["grupo"] == "receita", deb - cred)       # movimento do mês (receita a crédito; o resto a débito)
    a["arquivo"] = str(arquivo)
    out = a[["periodo", "grupo", "conta", "descricao", "valor", "arquivo"]]
    vazios = [GRUPOS_CONTABEIS[g] for g in ("receita", "icms", "pis_cofins", "cmv") if g not in set(out["grupo"])]
    if vazios:
        avisos.append("Nenhuma conta classificada em: " + "; ".join(vazios) + " – confira se o plano de contas usa outras palavras "
                      "(a conferência com a contabilidade fica sem esses grupos)")
    con = conectar(pasta)
    try:
        con.execute("DELETE FROM contabil_mensal")
        banco.gravar(con, "contabil_mensal", out)
        con.commit()
    finally:
        con.close()
    try:                                       # módulo 2: todas as contas de resultado (despesas e outras receitas)
        from .despesas import importar_resultado
        importar_resultado(pasta, arquivo, df)
    except ValueError as e:
        avisos.append(f"Contas de resultado do módulo 2 não importadas: {e}")
    g = out.groupby("grupo")["valor"].sum()
    return dict(meses=sorted(out["periodo"].unique().tolist()), contas=int(out["conta"].nunique()), totais=g.to_dict(), avisos=avisos)


def contabil_mensal(pasta: Path | str) -> pd.DataFrame:
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["periodo", "grupo", "conta", "descricao", "valor", "arquivo"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM contabil_mensal ORDER BY periodo, grupo, conta")
    finally:
        con.close()


def complementos_assinatura(pasta: Path | str) -> dict:
    """O que dos complementos muda o resultado (para o painel saber que precisa processar de novo)."""
    if not caminho_dados(pasta).exists():
        return {}
    con = conectar(pasta)
    try:
        imp = [r[0] for r in con.execute("SELECT item FROM itens_importados ORDER BY item")]
        ctb = con.execute("SELECT COUNT(*), ROUND(SUM(valor), 2) FROM contabil_mensal").fetchone()
        arv = con.execute("SELECT COUNT(*), COUNT(DISTINCT grupo), COUNT(DISTINCT subgrupo) FROM arvore_produtos").fetchone()
    finally:
        con.close()
    out = {}
    if imp:
        import hashlib
        out["itens_importados"] = [len(imp), hashlib.sha1("|".join(imp).encode()).hexdigest()[:12]]
    if ctb and ctb[0]:
        out["contabil"] = list(ctb)
    if arv and arv[0]:
        out["arvore"] = list(arv)
    return out


# ---------------- árvore mercadológica do cliente (departamento > seção > grupo > subgrupo > categoria por código do produto)
def importar_arvore(pasta: Path | str, arquivo: Path | str) -> dict:
    """Árvore de produtos do cliente (ex.: "Árvore atualizada - Ativo e Inativo.xlsx"). Substitui a anterior. No processamento,
    cada item vendido é ligado à árvore (código, descrição, descrição semelhante + NCM, NCM) e as visões por categoria passam a
    usar o Grupo e o Subgrupo do cliente no lugar do capítulo da NCM."""
    from .arvore import ler_arvore
    df = _ler_planilha(arquivo)
    arv = ler_arvore(df)
    con = conectar(pasta)
    try:
        con.execute("DELETE FROM arvore_produtos")
        banco.gravar(con, "arvore_produtos", arv)
        con.commit()
        vend = banco.ler(con, "SELECT item, SUM(receita_bruta) AS rb FROM saidas GROUP BY item")
    finally:
        con.close()
    casa = vend["item"].isin(set(arv["item"]))
    tot = float(vend["rb"].sum() or 0)
    return dict(produtos=len(arv), grupos=int(arv["grupo"].nunique()), subgrupos=int(arv["subgrupo"].nunique()),
                receita_codigo=(float(vend.loc[casa, "rb"].sum()) / tot) if tot else 0.0)


def arvore_produtos(pasta: Path | str) -> pd.DataFrame:
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["item", "departamento", "secao", "grupo", "subgrupo", "categoria", "descricao", "status"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM arvore_produtos")
    finally:
        con.close()
