"""Reconhecimento rápido do tipo de cada planilha (usado pelo painel ao adicionar arquivos).

Lê só as primeiras linhas de cada aba (openpyxl em modo leitura para .xlsx/.xlsm; calamine para .xls; pandas para .csv/.txt)
e confere, para cada tipo do layout padrão (config/layouts.json), se todas as colunas obrigatórias estão no cabeçalho.
Planilha no padrão do modelo (abas "Entradas", "Saídas", "Cadastro") traz um tipo por aba preenchida.
"""
from __future__ import annotations

from itertools import islice
from pathlib import Path

import pandas as pd

from .config import Configuracao
from .leitura import encoding_csv, mapear_colunas, normalizar_texto

EXTENSOES = (".xlsx", ".xlsm", ".xls", ".csv", ".txt")
LINHAS_CABECALHO = 40


def _amostras(caminho: Path) -> dict[str, list[list]]:
    """{aba: primeiras linhas} sem carregar o arquivo inteiro."""
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        try:
            return {ws.title: [list(r) for r in islice(ws.iter_rows(values_only=True), LINHAS_CABECALHO + 1)] for ws in wb.worksheets}
        finally:
            wb.close()
    if ext == ".xls":
        abas = pd.read_excel(caminho, sheet_name=None, header=None, nrows=LINHAS_CABECALHO + 1, engine="calamine")
        return {a: df.values.tolist() for a, df in abas.items()}
    enc = encoding_csv(caminho)
    for sep in (";", ",", "\t", "|"):
        df = pd.read_csv(caminho, sep=sep, header=None, dtype=str, encoding=enc, nrows=LINHAS_CABECALHO + 1, on_bad_lines="skip")
        if df.shape[1] > 3:
            break
    return {"csv": df.values.tolist()}


def _avalia(linhas: list[list], campos: dict) -> tuple[int, list, int]:
    """Melhor linha de cabeçalho para o tipo: (colunas reconhecidas, obrigatórias faltando, linhas de dados na amostra)."""
    melhor = (0, [c for c, s in campos.items() if s.get("obrigatorio")], 0)
    for i, ln in enumerate(linhas[:LINHAS_CABECALHO]):
        mapa, faltando = mapear_colunas([v for v in ln if v is not None], campos)
        if (len(mapa), -len(faltando)) > (melhor[0], -len(melhor[1])):
            dados = sum(1 for x in linhas[i + 1:] if any(v not in (None, "") and str(v) != "nan" for v in x))
            melhor = (len(mapa), faltando, dados)
    return melhor


def reconhecer(caminho: str | Path, cfg: Configuracao | None = None) -> dict:
    """{'tipos': [...], 'abas': {tipo: aba}, 'obs': texto}. Lista vazia = arquivo não reconhecido."""
    caminho = Path(caminho)
    if caminho.suffix.lower() not in EXTENSOES:
        return dict(tipos=[], abas={}, obs="Extensão não usada pelo simulador")
    lay = (cfg or Configuracao()).layouts()
    tipos = [t for t, v in lay.items() if isinstance(v, dict) and "campos" in v]
    try:
        amostras = _amostras(caminho)
    except Exception as e:  # noqa: BLE001
        return dict(tipos=[], abas={}, obs=f"Não consegui abrir: {e}")
    modelo = {normalizar_texto(lay[t]["aba_modelo"]): t for t in tipos}
    if any(normalizar_texto(a) in modelo for a in amostras):
        # mesmo critério da importação: no padrão do modelo, cada tipo vem só da aba de mesmo nome
        achados, avisos = {}, []
        for aba, linhas in amostras.items():
            t = modelo.get(normalizar_texto(aba))
            if not t:
                continue
            n, faltando, dados = _avalia(linhas, lay[t]["campos"])
            if faltando:
                avisos.append(f"aba {aba}: faltam {', '.join(faltando)}")
            elif dados:
                achados[t] = aba
        obs = "Planilha modelo: " + (", ".join(achados.values()) if achados else "nenhuma aba preenchida")
        return dict(tipos=list(achados), abas=achados, obs=obs + ("  ·  " + "; ".join(avisos) if avisos else ""))
    melhor = None   # (tipo, aba, reconhecidas, faltando)
    for aba, linhas in amostras.items():
        for t in tipos:
            n, faltando, _ = _avalia(linhas, lay[t]["campos"])
            chave = (not faltando, n / len(lay[t]["campos"]))
            if melhor is None or chave > melhor[0]:
                melhor = (chave, t, aba, faltando)
    if melhor is None or melhor[0][1] == 0:
        return dict(tipos=[], abas={}, obs="Nenhuma coluna do layout encontrada (gere a planilha modelo)")
    _, t, aba, faltando = melhor
    if faltando:
        return dict(tipos=[], abas={}, obs=f"Parece {lay[t]['aba_modelo']}, mas faltam colunas obrigatórias: {', '.join(faltando)}")
    return dict(tipos=[t], abas={t: aba}, obs=f"aba {aba}" if aba != "csv" else "")
