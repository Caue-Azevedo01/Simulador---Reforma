"""Leitura rápida das planilhas de entrada e identificação automática das colunas.

Desempenho:
- .xlsx/.xls lidos com o motor "calamine" (Rust), ~10x mais rápido que o openpyxl; .csv/.txt com o leitor do pandas;
- cada arquivo é lido em um processo separado (ProcessPoolExecutor) quando há mais de um arquivo;
- o cabeçalho é localizado automaticamente (linhas de título/tabela dinâmica antes dele são ignoradas).
"""
from __future__ import annotations

import os
import re
import unicodedata
from concurrent.futures import ProcessPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd

from .config import Configuracao


def normalizar_texto(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def chave(v) -> str:
    """Normaliza códigos (loja, item, CFOP, CST): '00123', 123.0 e ' 123 ' viram '123'."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    s = str(v).strip()
    try:
        return str(int(float(s.replace(",", "."))))
    except ValueError:
        return s.upper()


def numero(s: pd.Series) -> pd.Series:
    if s.dtype.kind in "fiu":
        return s.astype(float).fillna(0.0)
    t = s.astype(str).str.strip()
    # formato brasileiro (1.234,56) -> 1234.56 ; mantém formato americano (1234.56)
    br = t.str.contains(",", regex=False)
    t = t.where(~br, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    return pd.to_numeric(t, errors="coerce").fillna(0.0)


@dataclass
class ResultadoLeitura:
    arquivo: str
    aba: str
    dados: pd.DataFrame
    mapeamento: dict = field(default_factory=dict)
    faltando: list = field(default_factory=list)
    avisos: list = field(default_factory=list)


def encoding_csv(caminho: Path) -> str:
    """UTF-8 (inclusive o "CSV UTF-8" do Excel, com BOM) ou, se não for, Latin-1 (ANSI do Windows)."""
    with open(caminho, "rb") as f:
        amostra = f.read(1_000_000)
    try:
        amostra.decode("utf-8")
        return "utf-8-sig"
    except UnicodeDecodeError as e:
        return "utf-8-sig" if e.start > len(amostra) - 4 else "latin-1"   # corte no meio de um caractere no fim da amostra


def _ler_bruto(caminho: Path, aba=None) -> dict[str, pd.DataFrame]:
    ext = caminho.suffix.lower()
    if ext in (".csv", ".txt"):
        enc = encoding_csv(caminho)
        for sep in (";", ",", "\t", "|"):
            df = pd.read_csv(caminho, sep=sep, header=None, dtype=str, encoding=enc, on_bad_lines="skip", low_memory=False)
            if df.shape[1] > 3:
                return {"csv": df}
        return {"csv": df}
    try:
        return pd.read_excel(caminho, sheet_name=aba, header=None, engine="calamine")
    except Exception:  # fallback para arquivos que o calamine não abre
        return pd.read_excel(caminho, sheet_name=aba, header=None)


def _achar_cabecalho(df: pd.DataFrame, aliases_norm: set[str], max_linhas: int = 40) -> tuple[int, int]:
    melhor, pont = 0, -1
    for i in range(min(max_linhas, len(df))):
        vals = {normalizar_texto(v) for v in df.iloc[i].tolist() if v is not None and str(v) != "nan"}
        p = len(vals & aliases_norm)
        if p > pont:
            melhor, pont = i, p
    return melhor, pont


def nomes_aceitos(spec: dict) -> list[str]:
    """Nome da planilha modelo primeiro, depois os nomes alternativos."""
    return [spec["modelo"]] + [a for a in spec.get("aliases", []) if a != spec["modelo"]]


def mapear_colunas(colunas: list, campos: dict) -> tuple[dict, list]:
    norm = {normalizar_texto(c): c for c in colunas if c is not None and str(c) != "nan"}
    mapa, faltando = {}, []
    for campo, spec in campos.items():
        alvo = next((norm[normalizar_texto(a)] for a in nomes_aceitos(spec) if normalizar_texto(a) in norm), None)
        if alvo is not None:
            mapa[campo] = alvo
    for campo, spec in campos.items():
        # obrigatória, salvo se o campo alternativo veio (ex.: "CNPJ da Loja" no lugar de "Loja")
        if spec.get("obrigatorio") and campo not in mapa and spec.get("alternativa") not in mapa:
            faltando.append(campo)
    return mapa, faltando


def ler_planilha(caminho: str | Path, tipo: str, pasta_config: str | Path | None = None) -> list[ResultadoLeitura]:
    """Lê um arquivo (todas as abas) e devolve, por aba reconhecida, os dados já com as colunas padronizadas."""
    cfg = Configuracao(Path(pasta_config)) if pasta_config else Configuracao()
    layouts = cfg.layouts()
    campos = layouts[tipo]["campos"]
    aliases = {normalizar_texto(a) for spec in campos.values() for a in nomes_aceitos(spec)}
    caminho = Path(caminho)
    res = []
    abas = _ler_bruto(caminho)
    # Planilha no padrão do modelo (abas "Entradas", "Saídas", "Cadastro"): lê só a aba do tipo importado
    nomes_modelo = {normalizar_texto(v["aba_modelo"]): k for k, v in layouts.items() if isinstance(v, dict) and "aba_modelo" in v}
    if any(normalizar_texto(a) in nomes_modelo for a in abas):
        abas = {a: d for a, d in abas.items() if nomes_modelo.get(normalizar_texto(a)) == tipo}
    for aba, bruto in abas.items():
        if bruto.empty:
            continue
        i, pont = _achar_cabecalho(bruto, aliases)
        if pont < 2:
            continue  # aba sem as colunas esperadas (ex.: tabela auxiliar)
        cab = [str(c) if c is not None else "" for c in bruto.iloc[i].tolist()]
        corpo = bruto.iloc[i + 1:]
        mapa, faltando = mapear_colunas(cab, campos)
        # por posição: cabeçalho repetido (duas colunas "CFOP", por exemplo) usa a primeira ocorrência
        dados = pd.DataFrame({campo: corpo.iloc[:, cab.index(col)].values for campo, col in mapa.items()})
        dados = dados.dropna(how="all")
        res.append(ResultadoLeitura(str(caminho), str(aba), dados, mapa, faltando))
    return res


def ler_varios(caminhos: list[str | Path], tipo: str, paralelo: bool = True) -> list[ResultadoLeitura]:
    caminhos = [Path(c) for c in caminhos]
    if paralelo and len(caminhos) > 1:
        with ProcessPoolExecutor(max_workers=min(len(caminhos), max(1, (os.cpu_count() or 2) - 1))) as ex:
            partes = list(ex.map(ler_planilha, caminhos, [tipo] * len(caminhos)))
    else:
        partes = [ler_planilha(c, tipo) for c in caminhos]
    return [r for p in partes for r in p]
