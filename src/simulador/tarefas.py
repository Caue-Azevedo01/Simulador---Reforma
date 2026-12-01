"""Tarefas do painel, rodadas em processo separado (a janela não trava e mostra o log):

    python -m simulador.tarefas processar "<pasta do projeto>"
    python -m simulador.tarefas exportar  "<pasta do projeto>" "<arquivo .xlsx>" [--csv]

A pasta do projeto tem o projeto.json (documentos, tipos e política) e a pasta arquivos/. O processamento recria o banco do
projeto (simulador.db), roda os três passos e grava o resumo.json que o painel mostra. Linhas "## <0-100> <texto>" são o
progresso; as demais vão para o log.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco, documentos
from .beneficios import SITUACOES_OK, processar_beneficios
from .config import Configuracao
from .exportacao import exportar_tudo
from .importacao import TIPOS, completar_uf, conferir_base, corrige_unidade, corrigir_quantidade_repetida, importar
from .relatorio import gerar_excel
from .simulacao import atualizar_itens, processar_resultado

OBRIGATORIOS = ("entradas", "saidas")
GRUPOS_SITUACAO = {"oportunidades": ["BENEFICIO_NAO_APROVEITADO"], "riscos": ["BENEFICIO_SEM_LASTRO", "DIVERGENCIA_CCLASSTRIB"],
                   "inconsistencias": ["REDUCAO_INCOERENTE", "CCLASSTRIB_DESCONHECIDO", "NCM_INVALIDA", "NCM_COM_CONFLITO", "NCM_DIVERGENTE_VENDAS"],
                   "enquadrados_sistema": ["SISTEMA_BENEFICIO", "SISTEMA_CONDICIONAL"],
                   "pendencias": ["SEM_CADASTRO", "SISTEMA_CONDICIONAL"], "revisados": ["REVISADO"]}


def passo(pct: float, texto: str) -> None:
    print(f"## {int(pct)} {texto}", flush=True)


def _registros(df: pd.DataFrame) -> list[dict]:
    return json.loads(df.replace({np.inf: None, -np.inf: None}).to_json(orient="records", force_ascii=False))


def _arquivos(pasta: Path, proj: dict) -> dict[str, list[str]]:
    arqs = {t: [] for t in TIPOS}
    for it in proj.get("itens", []):
        if it.get("usar"):
            for t in it.get("tipos", []):
                arqs[t].append(str(pasta / "arquivos" / it["arquivo"]))
    return arqs


def _mapas(pasta: Path, proj: dict, tipo: str) -> dict[str, dict]:
    """Colunas confirmadas na conferência do painel: {caminho: {campo: coluna}}."""
    return {str(pasta / "arquivos" / it["arquivo"]): it["mapeamento"][tipo]
            for it in proj.get("itens", []) if it.get("usar") and (it.get("mapeamento") or {}).get(tipo)}


def beneficios_painel(ben: pd.DataFrame) -> dict:
    """Resumo dos benefícios mostrado no painel (KPIs, situações e maiores itens a revisar)."""
    fat = float(ben["faturamento"].sum())
    sit = (ben.groupby(["situacao", "descricao_situacao"]).agg(itens=("item", "count"), faturamento=("faturamento", "sum"))
           .reset_index().sort_values("faturamento", ascending=False))
    sit["pct"] = sit["faturamento"] / max(fat, 1e-9)
    kpis = {k: dict(itens=int(ben["situacao"].isin(v).sum()), faturamento=float(ben.loc[ben["situacao"].isin(v), "faturamento"].sum()))
            for k, v in GRUPOS_SITUACAO.items()}
    destaques = ben[~ben["situacao"].isin(SITUACOES_OK)].sort_values("faturamento", ascending=False).head(60)
    return dict(itens=len(ben), faturamento=fat, kpis=kpis, situacoes=_registros(sit),
                destaques=_registros(destaques[["item", "descricao", "ncm", "faturamento", "situacao", "descricao_situacao", "mensagem",
                                                "cclasstrib_final", "cclasstrib_regra", "cclasstrib_informado"]].fillna("")))


def montar_resumo(con, ben: pd.DataFrame, importacao: dict, politica: str, segundos: float) -> dict:
    tot = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano")
    a0, a1 = int(tot["ano"].min()), int(tot["ano"].max())
    dims = {}
    for dim in ("grupo", "uf", "categoria_is", "periodo"):
        d = banco.ler(con, "SELECT chave, ano, receita_bruta, lucro_bruto, margem_bruta, carga_com_is FROM resultado_agregado WHERE dimensao=? AND ano IN (?, ?)",
                      (dim, a0, a1))
        b, f = d[d["ano"] == a0].set_index("chave"), d[d["ano"] == a1].set_index("chave")
        x = pd.DataFrame({"receita_bruta": b["receita_bruta"], "margem_base": b["margem_bruta"], "margem_final": f["margem_bruta"],
                          "carga_base": b["carga_com_is"], "carga_final": f["carga_com_is"],
                          "variacao": f["lucro_bruto"] - b["lucro_bruto"]}).reset_index().sort_values("receita_bruta", ascending=False)
        dims[dim] = _registros(x)
    dre = banco.ler(con, "SELECT linha, ano, valor, ordem FROM dre ORDER BY ordem, ano")
    linhas_dre = [dict(linha=l, valores=[None if pd.isna(v) else float(v) for v in g["valor"]]) for (_, l), g in dre.groupby(["ordem", "linha"], sort=True)]
    custo = banco.ler(con, "SELECT status_custo, linhas, receita_bruta FROM resumo_custo ORDER BY receita_bruta DESC")
    return dict(
        gerado_em=datetime.now().isoformat(timespec="seconds"), politica=politica, segundos=round(segundos, 1), ano_base=a0, ano_final=a1,
        importacao=importacao,
        beneficios=beneficios_painel(ben),
        anos=_registros(tot[["ano", "receita_bruta", "receita_liquida", "cmv", "lucro_bruto", "margem_bruta", "tributo_recolher", "imposto_seletivo",
                             "carga_com_is", "variacao_lucro_vs_base", "variacao_teorica_preco"]]),
        dimensoes=dims, custo=_registros(custo), dre=dict(anos=sorted(int(a) for a in dre["ano"].unique()), linhas=linhas_dre))


TRAVA = "processando.json"   # processamento em andamento no projeto: {"pid", "inicio"}


def processo_vivo(pid: int) -> bool:
    """O processo (Windows) ainda está rodando?"""
    if not pid:
        return False
    if os.name != "nt":
        try:
            os.kill(pid, 0)
            return True
        except OSError:
            return False
    import ctypes
    k = ctypes.windll.kernel32
    h = k.OpenProcess(0x1000, False, int(pid))          # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    try:
        cod = ctypes.c_ulong()
        return bool(k.GetExitCodeProcess(h, ctypes.byref(cod))) and cod.value == 259   # STILL_ACTIVE
    finally:
        k.CloseHandle(h)


def _processos_do_projeto(pasta: Path) -> list[dict]:
    """Processos 'simulador.tarefas processar <pasta>' rodando (inclusive de versões sem trava ou de um painel já fechado)."""
    if os.name != "nt":
        return []
    cmd = ("Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | "
           "Select-Object ProcessId, CreationDate, CommandLine | ConvertTo-Json -Compress")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, text=True, timeout=20)
        dados = json.loads(r.stdout or "[]")
    except (OSError, ValueError, subprocess.SubprocessError):
        return []
    dados = dados if isinstance(dados, list) else [dados]
    alvo = os.path.normcase(str(pasta.resolve()))
    achados = []
    for d in dados:
        linha = os.path.normcase(str(d.get("CommandLine") or ""))
        if "simulador.tarefas" in linha and any(f" {c} " in linha for c in ("processar", "revisar", "triagem")) and alvo in linha and d.get("ProcessId") != os.getpid():
            m = re.search(r"\d{10,}", str(d.get("CreationDate") or ""))      # /Date(1793203481876)/ = ms desde 1970
            inicio = datetime.fromtimestamp(int(m.group()) / 1000).strftime("%d/%m %H:%M") if m else "?"
            achados.append(dict(pid=d["ProcessId"], inicio=inicio))
    return achados


def processamento_em_andamento(pasta: Path) -> dict | None:
    """Outro processamento deste projeto ainda rodando (pela trava ou pela linha de comando), ou None."""
    try:
        t = json.loads((pasta / TRAVA).read_text(encoding="utf-8-sig"))
        if t.get("pid") != os.getpid() and processo_vivo(int(t.get("pid") or 0)):
            return t
    except (OSError, ValueError):
        pass
    outros = _processos_do_projeto(pasta)
    return outros[0] if outros else None


def encerrar(pasta: Path) -> int:
    """Encerra o processamento anterior do projeto (o da trava) e o que ele abriu."""
    n = 0
    while n < 10:
        t = processamento_em_andamento(pasta)
        if not t:
            break
        subprocess.run(["taskkill", "/PID", str(t["pid"]), "/T", "/F"], capture_output=True)
        for _ in range(20):
            if not processo_vivo(int(t["pid"])):
                break
            time.sleep(0.25)
        print(f"Processamento anterior encerrado (processo {t['pid']}, iniciado em {t.get('inicio', '?')}).")
        n += 1
    (pasta / TRAVA).unlink(missing_ok=True)
    if not n:
        print("Nenhum processamento em andamento neste projeto.")
    _limpa_temporarios(pasta)
    return 0


def _gb(v: float) -> str:
    """Bytes em GB no formato brasileiro (1 casa)."""
    return f"{max(v, 0) / 1e9:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _apaga_banco(caminho: Path) -> None:
    """Apaga um banco temporário e os arquivos -wal/-shm dele (o que estiver preso fica para a limpeza seguinte)."""
    for f in (caminho, Path(str(caminho) + "-wal"), Path(str(caminho) + "-shm")):
        try:
            f.unlink(missing_ok=True)
        except OSError:
            pass


def _limpa_temporarios(pasta: Path) -> None:
    """Apaga bancos temporários de processamentos anteriores; o que estiver preso fica para a próxima vez."""
    for f in [*pasta.glob("simulador.novo*.db*"), *pasta.glob("triagem.novo*.db*")]:
        try:
            f.unlink()
        except OSError:
            pass


def processar(pasta: Path, periodos: list[str] | None = None) -> int:
    return _com_trava(pasta, lambda: _processar(pasta, periodos))


def _com_trava(pasta: Path, tarefa) -> int:
    outro = processamento_em_andamento(pasta)
    if outro:
        print(f"ERRO: OUTRO_PROCESSAMENTO – já há um processamento deste projeto rodando (processo {outro['pid']}, "
              f"iniciado em {outro.get('inicio', '?')}).")
        return 6
    (pasta / TRAVA).write_text(json.dumps(dict(pid=os.getpid(), inicio=datetime.now().strftime("%d/%m %H:%M"))), encoding="utf-8")
    try:
        return tarefa()
    finally:
        try:
            t = json.loads((pasta / TRAVA).read_text(encoding="utf-8-sig"))
            if t.get("pid") == os.getpid():
                (pasta / TRAVA).unlink(missing_ok=True)
        except (OSError, ValueError):
            pass


def _docs_em_uso(proj: dict, docs: pd.DataFrame) -> pd.DataFrame:
    """Documentos importados no dados.db e marcados para usar no projeto."""
    usar = set()
    for it in proj.get("itens", []):
        if it.get("usar"):
            usar |= {int(d) for d in (it.get("doc_ids") or {}).values()}          # painel: um doc_id por tipo do arquivo
            if it.get("doc_id") is not None:
                usar.add(int(it["doc_id"]))
    return docs[docs["doc_id"].isin(usar) & (docs["situacao"] == "importado")]


def _uso_validado(pasta: Path):
    """(projeto, documentos em uso) ou o código de erro (com a mensagem impressa)."""
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8-sig"))
    uso = _docs_em_uso(proj, documentos.listar(pasta))
    if uso.empty:
        print("ERRO: nenhum documento importado para o banco do projeto. Adicione os arquivos (Entradas e Saídas) e confirme as colunas.")
        return 7
    faltam = [TIPOS[t] for t in OBRIGATORIOS if t not in set(uso["tipo"])]   # o Cadastro é opcional
    if faltam:
        print("ERRO: faltam documentos obrigatórios: " + "; ".join(faltam))
        return 2
    return proj, uso


TRIAGEM_DB, TRIAGEM_JSON = "triagem.db", "triagem.json"


def _anexa_selecao(con, pasta: Path, cfg: Configuracao, doc_ids: list[int], periodos: list[str] | None, avisar: bool = False) -> None:
    """Liga o dados.db (documentos, meses e CFOPs de venda) e grava a seleção, para reabrir o resultado com a mesma base."""
    fora = documentos.cfops_fora(pasta, doc_ids, cfg)
    banco.anexar_dados(con, documentos.caminho_dados(pasta), doc_ids, periodos, fora)
    banco.gravar(con, "selecao", pd.DataFrame([dict(doc_ids=json.dumps(doc_ids), periodos=json.dumps(periodos or []),
                                                    cfops_fora=json.dumps(fora))]), substituir=True)
    if avisar and fora:
        n, v = con.execute("SELECT COUNT(*), SUM(receita_bruta) FROM saidas_importadas WHERE COALESCE(cfop, '') IN ("
                           + ",".join("'" + c + "'" for c in fora) + ")").fetchone()
        print(f"   {n:,} linhas de Saídas que não são venda ficaram fora (R$ {v or 0:,.2f}) – CFOPs ".replace(",", "X").replace(".", ",").replace("X", ".")
              + ", ".join(fora[:15]) + ("…" if len(fora) > 15 else ""))


def triagem(pasta: Path, periodos: list[str] | None = None) -> int:
    return _com_trava(pasta, lambda: _triagem(pasta, periodos))


def _triagem(pasta: Path, periodos: list[str] | None = None) -> int:
    """Etapa 1 do processamento: só o enquadramento dos benefícios (sem custo nem projeção), para revisar antes de rodar tudo.

    Grava triagem.db (tabela beneficios, para a lista de revisão do painel) e triagem.json (resumo). O resultado completo
    (simulador.db) não é tocado.
    """
    t0 = time.time()
    v = _uso_validado(pasta)
    if isinstance(v, int):
        return v
    proj, uso = v
    cfg = Configuracao(projeto=pasta)
    passo(5, "Lendo os itens vendidos do banco do projeto…")
    _limpa_temporarios(pasta)
    novo = pasta / f"triagem.novo.{os.getpid()}.db"
    con = banco.conectar(novo, base=False)
    doc_ids = [int(x) for x in uso["doc_id"]]
    _anexa_selecao(con, pasta, cfg, doc_ids, periodos)
    if not con.execute("SELECT 1 FROM saidas LIMIT 1").fetchone():
        con.close(); novo.unlink(missing_ok=True)
        print("ERRO: nenhuma venda nos meses escolhidos.")
        return 3
    politica = proj.get("politica") or cfg.gerais().get("politica_cclasstrib", "sistema")
    passo(30, f"Avaliando o enquadramento dos benefícios (política: {politica})…")
    ben = processar_beneficios(con, cfg, politica)
    for a in ben.attrs.get("avisos", []):
        print(f"   ATENÇÃO: {a}")
    pend = int((~ben["situacao"].isin(SITUACOES_OK)).sum())
    fat_pend = float(ben.loc[~ben["situacao"].isin(SITUACOES_OK), "faturamento"].sum())
    con.execute("PRAGMA wal_checkpoint(TRUNCATE)")
    con.close()
    for sufixo in ("-wal", "-shm"):
        try:
            Path(str(novo) + sufixo).unlink(missing_ok=True)
        except OSError:
            pass
    novo.replace(pasta / TRIAGEM_DB)
    res = dict(gerado_em=datetime.now().isoformat(timespec="seconds"), politica=politica, periodos_selecionados=periodos or [],
               segundos=round(time.time() - t0, 1), pendentes=pend, faturamento_pendente=fat_pend, beneficios=beneficios_painel(ben))
    tmp = pasta / (TRIAGEM_JSON + ".tmp")
    tmp.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
    tmp.replace(pasta / TRIAGEM_JSON)
    print(f"   {len(ben):,} itens avaliados · {pend:,} para revisar".replace(",", "."))
    passo(100, f"Benefícios avaliados em {time.time() - t0:,.1f} s".replace(",", "X").replace(".", ",").replace("X", "."))
    return 0


def _processar(pasta: Path, periodos: list[str] | None = None) -> int:
    """Processa a simulação a partir do dados.db do projeto (os arquivos já foram importados, um a um, na entrada).

    `periodos`: meses das Saídas a simular (AAAA-MM; None = todos). Todas as compras importadas servem de base de custo.
    """
    t0 = time.time()
    inicio = datetime.now().isoformat(timespec="seconds")
    v = _uso_validado(pasta)
    if isinstance(v, int):
        return v
    proj, uso = v
    dados = documentos.caminho_dados(pasta)
    cfg = Configuracao(projeto=pasta)
    passo(3, "Verificando a versão anterior e o espaço em disco…")
    # 1) há versão anterior? 2) dá para gerar a nova? 3) só se faltar espaço, apaga a anterior antes; 4) gera a nova (troca no fim)
    _limpa_temporarios(pasta)
    anterior = [f for f in (pasta / "simulador.db", pasta / "simulador.db-wal", pasta / "simulador.db-shm", pasta / "resumo.json") if f.exists()]
    tam_ant = sum(f.stat().st_size for f in anterior)
    livre, precisa = shutil.disk_usage(pasta).free, 0.3e9 + 1.3 * dados.stat().st_size     # custo + resultado + temporários do SQLite
    if livre + tam_ant < precisa:
        print(f"ERRO: ESPAÇO – faltam {_gb(precisa - livre - tam_ant)} GB no disco para processar esta base (livres: {_gb(livre)} GB; "
              f"necessários cerca de {_gb(precisa)} GB, já contando a versão anterior). Libere espaço (projetos e cópias antigas, Lixeira, "
              "pasta Temp) e processe de novo. Nada foi apagado.")
        return 5
    if anterior and livre < precisa:          # sem espaço para as duas versões ao mesmo tempo: a anterior sai antes
        quando = datetime.fromtimestamp(anterior[0].stat().st_mtime).strftime("%d/%m/%Y %H:%M")
        print(f"   Versão anterior encontrada (processada em {quando}, {_gb(tam_ant)} GB): apagada antes de gerar a nova, por falta de espaço "
              f"para as duas (livres: {_gb(livre)} GB).")
        for f in anterior:
            try:
                f.unlink()
            except OSError:
                print(f"   aviso: {f.name} está em uso – a versão nova substitui no fim.")
    elif anterior:
        print("   Versão anterior mantida até a nova ficar pronta (substituída só no fim, com sucesso).")
    passo(4, "Preparando os dados do banco do projeto…")
    con_dados = documentos.conectar(pasta)
    ratear = bool(cfg.gerais_num("ratear_quantidade_repetida", 0))
    unidade = corrige_unidade(cfg)
    ja_corrigido = any(r[1] == "quantidade_original" for r in con_dados.execute("PRAGMA table_info(saidas)"))
    if ratear or unidade or ja_corrigido:     # desligados: volta a quantidade original de uma correção anterior
        n_rat = corrigir_quantidade_repetida(con_dados, ratear=ratear, unidade=unidade)
        if n_rat:
            print(f"   {n_rat:,} linhas de Saídas com quantidade corrigida (".replace(",", ".")
                  + "; ".join(t for t, on in (("total repetido em cada CFOP, rateado pela receita – ratear_quantidade_repetida", ratear),
                                               ("quantidade em outra unidade, refeita pelo preço típico do item no mês – corrigir_unidade_quantidade",
                                                unidade)) if on)
                  + ") – original em quantidade_original")
    n_uf = completar_uf(con_dados, cfg.gerais().get("uf_padrao", ""))
    sem_uf = con_dados.execute("SELECT loja, SUM(receita_bruta) FROM saidas WHERE COALESCE(uf, '') = '' GROUP BY loja ORDER BY 2 DESC").fetchall()
    con_dados.close()
    if n_uf:
        print(f"   UF da loja atribuída a {n_uf:,} linhas de Saídas (UF da loja pelas operações internas ou informada no painel)".replace(",", "."))
    if sem_uf:
        print(f"   ATENÇÃO: {len(sem_uf)} loja(s) sem UF ({', '.join(str(l) for l, _ in sem_uf[:20])}) – informe em 'UF das lojas…' (aba Documentos)")
    # Resultados num banco NOVO, trocado pelo atual só no fim, com sucesso (o anterior e o resumo continuam íntegros se falhar)
    _limpa_temporarios(pasta)
    novo = pasta / f"simulador.novo.{os.getpid()}.db"      # nome próprio: um temporário preso por outro processo não bloqueia
    con = banco.conectar(novo, base=False)
    doc_ids = [int(x) for x in uso["doc_id"]]
    _anexa_selecao(con, pasta, cfg, doc_ids, periodos, avisar=True)
    importacao = {t: dict(linhas=int(g["linhas"].sum()), arquivos=[dict(arquivo=r.nome, aba="", linhas=int(r.linhas), situacao="OK",
                                                                       avisos=json.loads(r.avisos or "[]")) for r in g.itertuples()])
                  for t, g in uso.groupby("tipo")}
    n_vendas = con.execute("SELECT COUNT(*) FROM saidas").fetchone()[0]
    print(f"   {len(uso)} documento(s) em uso · {n_vendas:,} linhas de venda".replace(",", ".")
          + (f" nos meses {', '.join(periodos)}" if periodos else " (todos os meses)"))
    if not n_vendas:
        con.close(); _apaga_banco(novo)
        print("ERRO: nenhuma venda nos meses escolhidos.")
        return 3
    avisos_base = conferir_base(con)
    for a in avisos_base:
        print(f"   ATENÇÃO: {a}")
    politica = proj.get("politica") or cfg.gerais().get("politica_cclasstrib", "sistema")
    passo(40, f"Processando benefícios (política: {politica})…")
    ben = processar_beneficios(con, cfg, politica)
    print(f"   {len(ben):,} itens analisados".replace(",", "."))
    for a in ben.attrs.get("avisos", []):
        print(f"   ATENÇÃO: {a}")
    passo(50, "Calculando custo médio e projetando 2025–2033…")
    try:
        info = processar_resultado(con, cfg, progresso=lambda p, m: passo(50 + 45 * p, m))
    except RuntimeError as e:
        con.close(); _apaga_banco(novo)
        print(f"ERRO: {e}")
        return 4
    except sqlite3.OperationalError as e:
        con.close(); _apaga_banco(novo)
        if "full" not in str(e).lower():
            raise
        _limpa_temporarios(pasta)
        print(f"ERRO: DISCO CHEIO – o disco do projeto ficou sem espaço durante o processamento (agora livres: "
              f"{_gb(shutil.disk_usage(pasta).free)} GB). Libere espaço (projetos e cópias antigas, Lixeira, pasta Temp) e processe de novo.")
        return 5
    print(f"   {info['linhas']:,} linhas de venda com custo × {info['anos']} anos".replace(",", "."))
    passo(97, "Gravando o resumo…")
    resumo = montar_resumo(con, ben, importacao, politica, time.time() - t0)
    resumo["avisos_base"] = avisos_base
    resumo["periodos_selecionados"] = periodos or []
    info = banco.ler(con, "SELECT * FROM base_info")
    resumo["base"] = _registros(info)[0] if len(info) else {}
    con.execute("PRAGMA wal_checkpoint(TRUNCATE)")
    con.close()
    atual = pasta / "simulador.db"
    for tentativa in range(10):               # troca atômica do banco (o banco atual pode estar sendo lido numa exportação)
        try:
            for sufixo in ("-wal", "-shm"):   # WAL/SHM do banco anterior (preso enquanto alguém lê o resultado: tenta de novo)
                Path(str(atual) + sufixo).unlink(missing_ok=True)
            novo.replace(atual)
            break
        except PermissionError:
            if tentativa == 9:
                guardado = pasta / "simulador.gerado.db"
                try:
                    novo.replace(guardado)
                except OSError:
                    guardado = novo
                print(f"ERRO: arquivo em uso – o resultado anterior (simulador.db) está aberto em outro programa; o resultado novo ficou em "
                      f"{guardado.name}. Feche o Excel/exportação que usa o projeto e processe de novo.")
                return 5
            time.sleep(1)
    for sufixo in ("-wal", "-shm"):
        try:
            Path(str(novo) + sufixo).unlink(missing_ok=True)
        except OSError:
            pass
    tmp = pasta / "resumo.json.tmp"
    tmp.write_text(json.dumps(resumo, ensure_ascii=False), encoding="utf-8")
    tmp.replace(pasta / "resumo.json")
    documentos.marcar_revisoes_aplicadas(pasta, inicio)
    for f in (TRIAGEM_DB, TRIAGEM_JSON):          # a avaliação prévia já foi absorvida pelo resultado completo
        try:
            (pasta / f).unlink(missing_ok=True)
        except OSError:
            pass
    passo(100, f"Concluído em {time.time() - t0:,.1f} s".replace(",", "X").replace(".", ",").replace("X", "."))
    return 0


def revisar(pasta: Path) -> int:
    return _com_trava(pasta, lambda: _revisar(pasta))


def _revisar(pasta: Path) -> int:
    """Aplica as revisões de itens feitas no painel ao resultado já processado, recalculando só os itens que mudaram."""
    t0 = time.time()
    inicio = datetime.now().isoformat(timespec="seconds")
    if not (pasta / "simulador.db").exists() or not (pasta / "resumo.json").exists():
        print("ERRO: o projeto ainda não foi processado – clique em Processar (as revisões já salvas serão aplicadas).")
        return 2
    resumo = json.loads((pasta / "resumo.json").read_text(encoding="utf-8-sig"))
    cfg = Configuracao(projeto=pasta)
    con = abrir_resultado(pasta)
    try:
        passo(5, "Reaplicando o enquadramento dos itens…")
        cols = {r[1] for r in con.execute("PRAGMA table_info(resultado_agregado)")}
        cols_b = {r[1] for r in con.execute("PRAGMA table_info(beneficios)")}
        if "is_importado" not in cols or "base_is" not in cols_b:     # resultado de versão anterior do simulador
            print("ERRO: VERSAO – o resultado é de uma versão anterior do simulador: clique em Processar (as revisões salvas são aplicadas).")
            return 9
        por_ncm = banco.existe(con, "beneficios_ncm")
        antes = banco.ler(con, "SELECT * FROM beneficios_ncm" if por_ncm else "SELECT * FROM beneficios")
        if banco.existe(con, "itens_excluidos"):     # item restaurado depois de excluído no processamento: não tem custo calculado
            rest = [r[0] for r in con.execute("SELECT item FROM itens_excluidos WHERE ativo = 0").fetchall()]
            rest = sorted(set(rest) - set(antes["item"].astype(str)))
            if rest:
                print(f"ERRO: RESTAURADOS – {len(rest)} item(ns) restaurado(s) ({', '.join(rest[:5])}) precisam do processamento completo: "
                      "clique em Processar.")
                return 8
        ben = processar_beneficios(con, cfg, resumo.get("politica"))
        depois = banco.ler(con, "SELECT * FROM beneficios_ncm")
        chave = ["cclasstrib_final", "reducao_final", "grupo", "aliquota_is", "categoria_is"]
        if por_ncm:                 # compara par a par (código + NCM da venda); o item muda se qualquer par mudou
            k = ["item", "ncm_venda"]
            a = antes.drop_duplicates(k).set_index(k)[chave].fillna("").astype(str)
            d = depois.drop_duplicates(k).set_index(k)[chave].fillna("").astype(str).reindex(a.index).fillna("<excluído>")
            mudou = sorted({i for i, _ in a.index[(a != d).any(axis=1)]})
        else:                       # resultado de versão anterior (só por código): recalcula os itens que mudaram, já por código + NCM
            a = antes.drop_duplicates("item").set_index("item")[chave].fillna("").astype(str)
            d = ben.drop_duplicates("item").set_index("item")[chave].fillna("").astype(str).reindex(a.index).fillna("<excluído>")
            mudou = a.index[(a != d).any(axis=1)].tolist()
            mudou += sorted(set(depois.loc[depois["origem"] != "item", "item"].astype(str)) - set(mudou))
        if banco.existe(con, "itens_excluidos"):   # exclusões ainda não aplicadas (o item pode ter ficado só pelo cadastro)
            pend = {r[0] for r in con.execute("SELECT item FROM itens_excluidos WHERE aplicado_em IS NULL").fetchall()}
            mudou += sorted(pend & set(a.index) - set(mudou))
        print(f"   {len(mudou):,} item(ns) com enquadramento alterado".replace(",", "."))
        passo(20, f"Recalculando {len(mudou)} item(ns) em todos os anos…")
        info = atualizar_itens(con, cfg, antes, depois, mudou, progresso=lambda p, m: passo(20 + 70 * p, m))
        print(f"   {info['linhas']:,} linhas de venda recalculadas".replace(",", "."))
        passo(95, "Gravando o resumo…")
        novo = montar_resumo(con, ben, resumo.get("importacao", {}), resumo.get("politica", ""), resumo.get("segundos", 0))
        for k in ("avisos_base", "periodos_selecionados", "base", "gerado_em"):
            if k in resumo:
                novo[k] = resumo[k]
        novo["revisado_em"] = datetime.now().isoformat(timespec="seconds")
        con.commit()
    finally:
        con.close()
    tmp = pasta / "resumo.json.tmp"
    tmp.write_text(json.dumps(novo, ensure_ascii=False), encoding="utf-8")
    tmp.replace(pasta / "resumo.json")
    documentos.marcar_revisoes_aplicadas(pasta, inicio)
    passo(100, f"Análises atualizadas em {time.time() - t0:,.1f} s".replace(",", "X").replace(".", ",").replace("X", "."))
    return 0


def abrir_resultado(pasta: Path):
    """Banco de resultados do projeto, com entradas/saidas/cadastro vindos do dados.db (mesma seleção do processamento)."""
    con = banco.conectar(pasta / "simulador.db", base=False)
    dados = documentos.caminho_dados(pasta)
    if dados.exists() and banco.existe(con, "selecao"):
        sel = banco.ler(con, "SELECT * FROM selecao").iloc[0]
        fora = json.loads(sel["cfops_fora"]) if "cfops_fora" in sel and sel["cfops_fora"] else None
        banco.anexar_dados(con, dados, json.loads(sel["doc_ids"]), json.loads(sel["periodos"]) or None, fora)
    return con


def importar_doc(pasta: Path, doc_id: int) -> int:
    """Importa um documento do projeto para o dados.db (linha de comando usada pelo painel)."""
    t0 = time.time()
    passo(5, "Lendo o arquivo…")
    res = documentos.importar_documento(pasta, doc_id, progresso=lambda m: print(m, flush=True))
    for a in res["avisos"]:
        print(f"   aviso: {a}")
    passo(100, f"{res['situacao']}: {res['linhas']:,} linhas em {time.time() - t0:,.0f} s".replace(",", "."))
    return 0 if res["situacao"] == "OK" else 3


def exportar(pasta: Path, destino: Path, csv: bool = False, pptx: bool = False, modelo: str = "resumido") -> int:
    """modelo da apresentação: resumido (mesmo nome do Excel), completo (nome + " (completa)") ou ambos."""
    db = pasta / "simulador.db"
    if not db.exists():
        print("ERRO: o projeto ainda não foi processado.")
        return 2
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8-sig"))
    resumo = json.loads((pasta / "resumo.json").read_text(encoding="utf-8-sig")) if (pasta / "resumo.json").exists() else {}
    con = abrir_resultado(pasta); cfg = Configuracao(projeto=pasta)
    try:
        passo(10, "Montando o Excel…")
        gerar_excel(con, destino, cfg, cliente=proj.get("nome", ""), politica=resumo.get("politica", ""))
        print(f"   {destino}")
        if pptx:
            from .apresentacao import gerar_pptx
            for mod in (["resumido", "completo"] if modelo == "ambos" else [modelo]):
                passo(50 if mod == "resumido" else 60, f"Montando a apresentação {mod} (PowerPoint)…")
                apr = destino.with_suffix(".pptx") if mod == "resumido" else destino.with_name(destino.stem + " (completa).pptx")
                gerar_pptx(con, apr, cfg, cliente=proj.get("nome", ""), politica=resumo.get("politica", ""), modelo=mod)
                print(f"   {apr}")
        if csv:
            passo(70, "Gravando os CSVs…")
            pasta_csv = destino.with_name(destino.stem + " (CSV)")
            for f in exportar_tudo(con, pasta_csv, cfg):
                print(f"   {f}")
    finally:
        con.close()
    passo(100, "Exportação concluída")
    return 0


def pendencias(pasta: Path, destino: Path) -> int:
    """Excel de pendências: itens com custo e sem classificação pelo código na árvore do cliente, e itens sem custo (com o motivo)."""
    if not (pasta / "simulador.db").exists():
        print("ERRO: o projeto ainda não foi processado (o custo e a ligação com a árvore são feitos no processamento).")
        return 2
    from .pendencias import gerar_pendencias
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8-sig"))
    con = abrir_resultado(pasta)
    try:
        passo(20, "Levantando itens sem classificação e sem custo…")
        r = gerar_pendencias(con, destino, Configuracao(projeto=pasta), proj.get("nome", ""))
    finally:
        con.close()
    if r["sem_classificacao"] is not None:
        print(f"   {r['sem_classificacao']:,} itens com custo e sem classificação pelo código na árvore".replace(",", "."))
    print(f"   {r['sem_custo']:,} itens sem custo localizado".replace(",", "."))
    if r.get("ncm_invalida"):
        print(f"   {r['ncm_invalida']:,} itens com NCM inválida".replace(",", "."))
    print(f"   {destino}")
    passo(100, "Pendências exportadas")
    return 0


def resultado_completo(pasta: Path, destino: Path) -> int:
    """Módulo 2: DRE completa até o lucro líquido (despesas e outras receitas da ECD + operação do módulo 1)."""
    if not (pasta / "simulador.db").exists():
        print("ERRO: processe o projeto antes (o módulo 2 usa o resultado das vendas e compras do módulo 1).")
        return 2
    from .resultado_completo import gerar
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8-sig"))
    passo(20, "Vinculando as contas da ECD e calculando o resultado completo…")
    try:
        r = gerar(pasta, destino, Configuracao(projeto=pasta), proj.get("nome", ""))
    except ValueError as ex:
        print(f"ERRO: {ex}")
        return 3
    print(f"   {r['contas']} contas de resultado; {r['a_revisar']} a revisar ({r['pct_a_revisar']:.1%} do valor)".replace(".", ","))
    print(f"   {destino}")
    passo(100, "Resultado completo exportado")
    return 0


def efd(pasta: Path, fontes: list[str]) -> int:
    """Créditos de PIS/COFINS sobre despesas da EFD-Contribuições (por conta contábil) – base da DRE com créditos do módulo 2."""
    from . import efd_contribuicoes
    passo(5, "Lendo a EFD-Contribuições (créditos sobre despesas)…")
    n = [0]

    def prog(txt):
        n[0] += 1
        passo(min(95, 5 + n[0] * 7), txt.strip())
    try:
        r = efd_contribuicoes.importar(pasta, fontes, progresso=prog)
    except ValueError as e:
        print(f"ERRO: {e}")
        return 3
    for a in r.get("avisos", []):
        print(f"   ATENÇÃO: {a}")
    passo(100, f"EFD-Contribuições: {len(r['meses'])} mês(es), base de crédito R$ {r['base']:,.2f}, crédito de PIS/COFINS R$ {r['credito']:,.2f}"
          .replace(",", "X").replace(".", ",").replace("X", "."))
    return 0


def main() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(prog="simulador.tarefas")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("processar"); p.add_argument("pasta"); p.add_argument("--periodos", default="", help="meses das Saídas, ex.: 2025-01,2025-02")
    m = sub.add_parser("importar"); m.add_argument("pasta"); m.add_argument("doc_id", type=int)
    e = sub.add_parser("exportar"); e.add_argument("pasta"); e.add_argument("destino"); e.add_argument("--csv", action="store_true")
    k = sub.add_parser("encerrar"); k.add_argument("pasta")
    v = sub.add_parser("revisar"); v.add_argument("pasta")
    g = sub.add_parser("triagem"); g.add_argument("pasta"); g.add_argument("--periodos", default="")
    x = sub.add_parser("pendencias"); x.add_argument("pasta"); x.add_argument("destino")
    rc_ = sub.add_parser("resultado"); rc_.add_argument("pasta"); rc_.add_argument("destino")
    ef_ = sub.add_parser("efd"); ef_.add_argument("pasta"); ef_.add_argument("fontes", nargs="+")
    e.add_argument("--pptx", action="store_true", help="gera também a apresentação em PowerPoint (mesmo nome, .pptx)")
    e.add_argument("--modelo", default="resumido", choices=["resumido", "completo", "ambos"],
                   help="apresentação resumida (padrão), completa (balões na trajetória, todos os grupos e subgrupos, preço por subgrupo) ou ambas")
    a = ap.parse_args()
    try:
        if a.cmd == "processar":
            rc = processar(Path(a.pasta), [p.strip() for p in a.periodos.split(",") if p.strip()] or None)
        elif a.cmd == "importar":
            rc = importar_doc(Path(a.pasta), a.doc_id)
        elif a.cmd == "triagem":
            rc = triagem(Path(a.pasta), [p.strip() for p in a.periodos.split(",") if p.strip()] or None)
        elif a.cmd == "revisar":
            rc = revisar(Path(a.pasta))
        elif a.cmd == "encerrar":
            rc = encerrar(Path(a.pasta))
        elif a.cmd == "resultado":
            rc = resultado_completo(Path(a.pasta), Path(a.destino))
        elif a.cmd == "efd":
            rc = efd(Path(a.pasta), a.fontes)
        elif a.cmd == "pendencias":
            rc = pendencias(Path(a.pasta), Path(a.destino))
        else:
            rc = exportar(Path(a.pasta), Path(a.destino), a.csv, a.pptx, a.modelo)
    except PermissionError as ex:
        print(f"ERRO: arquivo em uso por outro programa (Excel ou outro processamento) – feche-o e tente de novo ({ex.filename})")
        rc = 5
    except Exception as ex:  # noqa: BLE001 – o painel lê a linha "ERRO:" e o código de saída
        if type(ex).__name__ == "FileCreateError":            # xlsxwriter: o Excel de destino está aberto
            print(f"ERRO: arquivo em uso por outro programa (Excel aberto?) – feche-o e tente de novo ({ex})")
            rc = 5
        else:
            import traceback
            traceback.print_exc()
            print(f"ERRO: {type(ex).__name__}: {ex}")
            rc = 1
    sys.exit(rc)


if __name__ == "__main__":
    main()
