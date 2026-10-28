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
import sys
import time
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .beneficios import processar_beneficios
from .config import Configuracao
from .exportacao import exportar_tudo
from .importacao import TIPOS, completar_uf, conferir_base, importar
from .relatorio import gerar_excel
from .simulacao import processar_resultado

OBRIGATORIOS = ("entradas", "saidas")
SITUACOES_OK = ("OK_PADRAO", "OK_BENEFICIO", "SISTEMA_BENEFICIO", "SISTEMA_PADRAO")
GRUPOS_SITUACAO = {"oportunidades": ["BENEFICIO_NAO_APROVEITADO"], "riscos": ["BENEFICIO_SEM_LASTRO", "DIVERGENCIA_CCLASSTRIB"],
                   "inconsistencias": ["REDUCAO_INCOERENTE", "CCLASSTRIB_DESCONHECIDO", "NCM_INVALIDA", "NCM_COM_CONFLITO", "NCM_DIVERGENTE_VENDAS"],
                   "enquadrados_sistema": ["SISTEMA_BENEFICIO", "SISTEMA_CONDICIONAL"],
                   "pendencias": ["SEM_CADASTRO", "SISTEMA_CONDICIONAL"]}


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


def montar_resumo(con, ben: pd.DataFrame, importacao: dict, politica: str, segundos: float) -> dict:
    tot = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano")
    a0, a1 = int(tot["ano"].min()), int(tot["ano"].max())
    fat = float(ben["faturamento"].sum())
    sit = (ben.groupby(["situacao", "descricao_situacao"]).agg(itens=("item", "count"), faturamento=("faturamento", "sum"))
           .reset_index().sort_values("faturamento", ascending=False))
    sit["pct"] = sit["faturamento"] / max(fat, 1e-9)
    kpis = {k: dict(itens=int(ben["situacao"].isin(v).sum()), faturamento=float(ben.loc[ben["situacao"].isin(v), "faturamento"].sum()))
            for k, v in GRUPOS_SITUACAO.items()}
    destaques = ben[~ben["situacao"].isin(SITUACOES_OK)].sort_values("faturamento", ascending=False).head(60)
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
        beneficios=dict(itens=len(ben), faturamento=fat, kpis=kpis, situacoes=_registros(sit),
                        destaques=_registros(destaques[["item", "descricao", "ncm", "faturamento", "descricao_situacao", "mensagem"]].fillna(""))),
        anos=_registros(tot[["ano", "receita_bruta", "receita_liquida", "cmv", "lucro_bruto", "margem_bruta", "tributo_recolher", "imposto_seletivo",
                             "carga_com_is", "variacao_lucro_vs_base", "variacao_teorica_preco"]]),
        dimensoes=dims, custo=_registros(custo), dre=dict(anos=sorted(int(a) for a in dre["ano"].unique()), linhas=linhas_dre))


def processar(pasta: Path) -> int:
    t0 = time.time()
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8"))
    arqs = _arquivos(pasta, proj)
    faltam = [TIPOS[t] for t, l in arqs.items() if not l and t in OBRIGATORIOS]   # o Cadastro é opcional
    if faltam:
        print("ERRO: faltam documentos obrigatórios: " + "; ".join(faltam))
        return 2
    # O banco é recriado a cada processamento (o projeto é a fonte, o banco é derivado). Grava num banco NOVO e só troca pelo
    # atual no fim, com sucesso: se falhar no meio, o banco e o resumo anteriores continuam íntegros e coerentes entre si.
    novo = pasta / "simulador.novo.db"
    for sufixo in ("", "-wal", "-shm"):
        Path(str(novo) + sufixo).unlink(missing_ok=True)
    con = banco.conectar(novo); cfg = Configuracao()
    importacao = {}
    for i, (tipo, lista) in enumerate((t, l) for t, l in arqs.items() if l):
        passo(3 + 12 * i, f"Importando {TIPOS[tipo]} ({len(lista)} arquivo(s))…")
        res = importar(lista, tipo, con, mapas=_mapas(pasta, proj, tipo))
        for r in res:
            print(f"   {'OK ' if r['situacao'] == 'OK' else '!! '} {r['arquivo']} [{r['aba']}]: {r['linhas']:,} linhas".replace(",", ".")
                  + ("" if r["situacao"] == "OK" else f" – {r['situacao']}"))
            for a in r["avisos"]:
                print(f"      aviso: {a}")
        n = sum(r["linhas"] for r in res)
        importacao[tipo] = dict(linhas=n, arquivos=[dict(arquivo=r["arquivo"], aba=r["aba"], linhas=r["linhas"], situacao=r["situacao"], avisos=r["avisos"])
                                                    for r in res])
        if not n:
            print(f"ERRO: nenhuma linha de {TIPOS[tipo]} foi importada (confira as colunas na aba Manual).")
            return 3
    n_uf = completar_uf(con, cfg.gerais().get("uf_padrao", ""))
    if n_uf:
        print(f"   UF da loja completada em {n_uf:,} linhas de Saídas (pela UF nas Entradas ou o parâmetro uf_padrao)".replace(",", "."))
    avisos_base = conferir_base(con)
    for a in avisos_base:
        print(f"   ATENÇÃO: {a}")
    politica = proj.get("politica") or cfg.gerais().get("politica_cclasstrib", "sistema")
    passo(40, f"Processando benefícios (política: {politica})…")
    ben = processar_beneficios(con, cfg, politica)
    print(f"   {len(ben):,} itens analisados".replace(",", "."))
    passo(50, "Calculando custo médio e projetando 2025–2033…")
    try:
        info = processar_resultado(con, cfg, progresso=lambda p, m: passo(50 + 45 * p, m))
    except RuntimeError as e:
        print(f"ERRO: {e}")
        return 4
    print(f"   {info['linhas']:,} linhas de venda com custo × {info['anos']} anos".replace(",", "."))
    passo(97, "Gravando o resumo…")
    resumo = montar_resumo(con, ben, importacao, politica, time.time() - t0)
    resumo["avisos_base"] = avisos_base
    info = banco.ler(con, "SELECT * FROM base_info")
    resumo["base"] = _registros(info)[0] if len(info) else {}
    con.execute("PRAGMA wal_checkpoint(TRUNCATE)")
    con.close()
    atual = pasta / "simulador.db"
    for sufixo in ("-wal", "-shm"):
        Path(str(atual) + sufixo).unlink(missing_ok=True)
    novo.replace(atual)                       # troca atômica do banco…
    for sufixo in ("-wal", "-shm"):
        Path(str(novo) + sufixo).unlink(missing_ok=True)
    tmp = pasta / "resumo.json.tmp"
    tmp.write_text(json.dumps(resumo, ensure_ascii=False), encoding="utf-8")
    tmp.replace(pasta / "resumo.json")
    passo(100, f"Concluído em {time.time() - t0:,.1f} s".replace(",", "X").replace(".", ",").replace("X", "."))
    return 0


def exportar(pasta: Path, destino: Path, csv: bool = False, pptx: bool = False) -> int:
    db = pasta / "simulador.db"
    if not db.exists():
        print("ERRO: o projeto ainda não foi processado.")
        return 2
    proj = json.loads((pasta / "projeto.json").read_text(encoding="utf-8"))
    resumo = json.loads((pasta / "resumo.json").read_text(encoding="utf-8")) if (pasta / "resumo.json").exists() else {}
    con = banco.conectar(db); cfg = Configuracao()
    passo(10, "Montando o Excel…")
    gerar_excel(con, destino, cfg, cliente=proj.get("nome", ""), politica=resumo.get("politica", ""))
    print(f"   {destino}")
    if pptx:
        from .apresentacao import gerar_pptx
        passo(50, "Montando a apresentação (PowerPoint)…")
        apr = destino.with_suffix(".pptx")
        gerar_pptx(con, apr, cfg, cliente=proj.get("nome", ""), politica=resumo.get("politica", ""))
        print(f"   {apr}")
    if csv:
        passo(70, "Gravando os CSVs…")
        pasta_csv = destino.with_name(destino.stem + " (CSV)")
        for f in exportar_tudo(con, pasta_csv, cfg):
            print(f"   {f}")
    con.close()
    passo(100, "Exportação concluída")
    return 0


def main() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(prog="simulador.tarefas")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("processar"); p.add_argument("pasta")
    e = sub.add_parser("exportar"); e.add_argument("pasta"); e.add_argument("destino"); e.add_argument("--csv", action="store_true")
    e.add_argument("--pptx", action="store_true", help="gera também a apresentação em PowerPoint (mesmo nome, .pptx)")
    a = ap.parse_args()
    try:
        rc = processar(Path(a.pasta)) if a.cmd == "processar" else exportar(Path(a.pasta), Path(a.destino), a.csv, a.pptx)
    except PermissionError as ex:
        print(f"ERRO: arquivo em uso – feche-o no Excel e tente de novo ({ex.filename})")
        rc = 5
    sys.exit(rc)


if __name__ == "__main__":
    main()
