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
from itertools import islice
from pathlib import Path

import numpy as np
import pandas as pd

from .config import Configuracao


def normalizar_texto(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s.upper())


_RX_INTEIRO = re.compile(r"^[+-]?\d+(?:[.,]0+)?$")


def chave(v) -> str:
    """Normaliza códigos (loja, item, CFOP, CST): '00123', 123.0, '123,0' e ' 123 ' viram '123'.

    Só número inteiro de fato perde os zeros à esquerda e o ',0'/'.0'; texto como '1.5', '1E3' ou um código de 20 dígitos
    fica como veio (sem passar por float, que perderia precisão)."""
    if v is None:
        return ""
    if isinstance(v, (bool, np.bool_)):
        return str(int(v))
    if isinstance(v, (int, np.integer)):
        return str(int(v))
    if isinstance(v, (float, np.floating)):
        if np.isnan(v):
            return ""
        f = float(v)
        return str(int(f)) if f.is_integer() else repr(f).upper()
    s = str(v).strip()
    if s.lower() in ("nan", "none", "<na>", "nat"):
        return ""
    if _RX_INTEIRO.match(s):
        return str(int(re.split(r"[.,]", s)[0]))
    return s.upper()


def numero(s: pd.Series) -> pd.Series:
    """Valores numéricos: aceita célula já numérica, formato brasileiro (1.234,56 e 1.500 = mil e quinhentos), americano
    (1234.56 e 1,234.56), 'R$', espaços e negativo entre parênteses ((5,00) = −5). Não reconhecido = 0."""
    if s.dtype.kind in "fiub":
        return s.astype(float).fillna(0.0)
    tipo = s.map(type)
    ja_num = tipo.isin([int, float, np.float64, np.float32, np.int64, np.int32])
    out = pd.Series(np.nan, index=s.index, dtype=float)
    if ja_num.any():
        out[ja_num] = pd.to_numeric(s[ja_num], errors="coerce")
    txt = ~ja_num & s.notna()
    if txt.any():
        t = s[txt].astype(str).str.replace(r"(?i)R\$", "", regex=True).str.replace("\xa0", "", regex=False).str.replace(r"\s", "", regex=True)
        neg = t.str.fullmatch(r"\(.*\)") | t.str.endswith("-") & ~t.str.startswith("-")
        t = t.where(~neg, t.str.strip("()-"))
        virg, pto = t.str.rfind(","), t.str.rfind(".")
        americano = (virg >= 0) & (pto > virg)                                   # 1,234.56
        br = (virg >= 0) & ~americano                                            # 1.234,56 | 12,5
        milhar = (virg < 0) & t.str.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+")       # 1.500 | 1.234.567
        t = t.where(~americano, t.str.replace(",", "", regex=False))
        t = t.where(~(br | milhar), t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
        v = pd.to_numeric(t, errors="coerce")
        out[txt] = v.where(~neg, -v)
    return out.fillna(0.0)


@dataclass
class ResultadoLeitura:
    arquivo: str
    aba: str
    dados: pd.DataFrame
    mapeamento: dict = field(default_factory=dict)
    faltando: list = field(default_factory=list)
    avisos: list = field(default_factory=list)


def encoding_csv(caminho: Path) -> str:
    """UTF-8 (inclusive o "CSV UTF-8" do Excel, com BOM) ou, se não for, cp1252 (ANSI do Windows – inclui –, “ ” e €).

    Confere o início e o fim do arquivo; a leitura usa encoding_errors="replace" (um byte fora do padrão no meio do arquivo vira
    '�' na descrição, sem interromper a importação)."""
    tam = Path(caminho).stat().st_size
    with open(caminho, "rb") as f:
        amostras = [f.read(1_000_000)]
        if tam > 2_000_000:
            f.seek(tam - 1_000_000)
            amostras.append(f.read())
    for k, amostra in enumerate(amostras):
        try:
            amostra.decode("utf-8")
        except UnicodeDecodeError as e:
            corte = (k == 0 and e.start > len(amostra) - 4) or (k == 1 and e.start < 4)   # corte no meio de um caractere
            if not corte:
                return "cp1252"
    return "utf-8-sig"


def celula_texto(c) -> str:
    """Texto de uma célula de cabeçalho, igual em todos os leitores: 2025 (openpyxl) e 2025.0 (calamine) viram '2025'."""
    if c is None:
        return ""
    if isinstance(c, (float, np.floating)):
        if np.isnan(c):
            return ""
        if float(c).is_integer():
            return str(int(c))
    s = str(c).strip()
    return "" if s.lower() == "nan" else s


SEPARADORES = (";", ",", "\t", "|")


def topo_csv(caminho: Path, linhas: int, enc: str | None = None) -> tuple[str, str, list[list]]:
    """(separador, encoding, primeiras linhas) de um CSV/TXT, uma lista por linha FÍSICA do arquivo (linha em branco = []).

    O separador é o que aparece mais vezes, de forma constante, nas ~50 primeiras linhas não vazias (linha de título antes do
    cabeçalho não atrapalha). As linhas são separadas pelo módulo csv (aspas respeitadas), sem exigir o mesmo número de colunas."""
    import csv
    enc = enc or encoding_csv(caminho)
    brutas = []
    with open(caminho, encoding=enc, errors="replace", newline="") as f:
        for _ in range(linhas):
            ln = f.readline()
            if not ln:
                break
            brutas.append(ln.rstrip("\r\n"))
    cheias = [b for b in brutas if b.strip()][:50]
    sep, melhor = ";", -1.0
    for s_ in SEPARADORES:
        cont = [b.count(s_) for b in cheias]
        if not cont or max(cont) == 0:
            continue
        moda = max(set(cont), key=cont.count)
        nota = moda * cont.count(moda) / len(cont) + 0.01 * max(cont)        # constância entre as linhas, depois a quantidade
        if nota > melhor:
            sep, melhor = s_, nota
    linhas_out = []
    for b in brutas:
        if not b.strip():
            linhas_out.append([])
            continue
        campos = next(csv.reader([b], delimiter=sep), [])
        linhas_out.append([c if c.strip() != "" else None for c in campos])
    return sep, enc, linhas_out


def nomes_aceitos(spec: dict) -> list[str]:
    """Nome da planilha modelo primeiro, depois os nomes alternativos."""
    return [spec["modelo"]] + [a for a in spec.get("aliases", []) if a != spec["modelo"]]


UFS = {"AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN", "RO",
       "RR", "RS", "SC", "SE", "SP", "TO"}
LINHAS_AMOSTRA = 100   # linhas de dados usadas para conferir o conteúdo de uma coluna


def tokens(nome) -> list[str]:
    """Partes do nome da coluna: 'FISI_ICM_VAL' -> ['FISI', 'ICM', 'VAL']; 'Valor ICMS' -> ['VALOR', 'ICMS']."""
    s = unicodedata.normalize("NFKD", str(nome or "")).encode("ascii", "ignore").decode().upper()
    return [t for t in re.split(r"[^A-Z0-9]+", s) if t]


def _bate_palavras(toks: list[str], grupo: list[str]) -> bool:
    """Todas as palavras do grupo aparecem entre as partes do nome (a parte pode começar pela palavra: DESC ~ DESCRICAO)."""
    return all(any(t == p or (len(p) >= 3 and t.startswith(p)) for t in toks) for p in grupo)


def _texto(v) -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none", "-") else s


def confere_conteudo(valores: list, tipo: str) -> float:
    """Fração das linhas preenchidas (até 100) compatível com o tipo esperado. 1.0 sem tipo ou sem dados."""
    originais = [v for v in valores[:LINHAS_AMOSTRA] if _texto(v)]
    vals = [_texto(v) for v in originais]
    if not tipo or not vals:
        return 1.0
    dig = [re.sub(r"\.0+$", "", v.replace(" ", "")) for v in vals]
    if tipo == "texto":      # descrição: letras, mais de uma palavra ou >= 6 letras, valores variados
        ok = [bool(re.search(r"[A-Za-zÀ-ÿ]{2}", v)) and len(v) >= 6 for v in vals]
        variados = len(set(vals)) / len(vals)
        return (sum(ok) / len(vals)) * (1.0 if variados >= 0.2 else 0.5)
    if tipo == "ncm":
        return sum(bool(re.fullmatch(r"\d{7,8}", re.sub(r"\D", "", d))) and len(re.sub(r"[\d.]", "", d)) == 0 for d in dig) / len(vals)
    if tipo == "cfop":
        return sum(bool(re.fullmatch(r"[1-7]\d{3}", re.sub(r"\D", "", d))) for d in dig) / len(vals)
    if tipo == "uf":
        return sum(v.upper() in UFS for v in vals) / len(vals)
    if tipo == "cnpj":
        return sum(len(re.sub(r"\D", "", v)) in (13, 14) for v in vals) / len(vals)
    if tipo == "data":
        return sum(bool(re.match(r"^(\d{4}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4}|\d{1,2}[-/.]\d{4}$|(19|20)\d{2}(0[1-9]|1[0-2])(\d{2})?$|[A-Za-zç]{3,}[\s/.-]*\d{4}$"
                                r"|[01]\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(\.0)?$)", v))
                   or hasattr(o, "year") for v, o in zip(vals, originais)) / len(vals)
    if tipo in ("numero", "codigo"):
        num = 0
        for v in vals:
            try:
                float(v.replace(".", "").replace(",", ".") if "," in v else v)
                num += 1
            except ValueError:
                pass
        return num / len(vals)
    return 1.0


def mapear_detalhado(colunas: list, campos: dict, amostra: dict | None = None) -> tuple[dict, list, dict]:
    """Identifica as colunas do layout. Devolve (mapa campo->coluna, obrigatórios faltando, origem campo->'nome'|'sugestão'|'conteúdo').

    1. nome igual ao do modelo ou a um nome alternativo (aliases);
    2. sugestão pelas palavras do nome (`palavras` no layout: FISI_DCR -> DCR -> descrição), conferida pelo conteúdo;
    3. pelo conteúdo das 100 primeiras linhas (`descobrir` no layout): a coluna de texto variado é a descrição, a de 8 dígitos é a NCM.
    `amostra` = {coluna: [valores]} (sem ela, só os passos 1 e 2, sem conferir o conteúdo).
    """
    cols = [c for c in colunas if c is not None and str(c) != "nan" and str(c).strip()]
    norm = {}
    for c in cols:
        norm.setdefault(normalizar_texto(c), c)
    mapa, origem = {}, {}
    usadas = set()
    for campo, spec in campos.items():                       # 1. nome exato
        alvo = next((norm[normalizar_texto(a)] for a in nomes_aceitos(spec) if normalizar_texto(a) in norm), None)
        if alvo is not None and alvo not in usadas:
            mapa[campo], origem[campo] = alvo, "nome"; usadas.add(alvo)

    def conteudo_ok(campo, col, minimo=0.8):
        tipo = campos[campo].get("conteudo", "")
        return amostra is None or col not in amostra or confere_conteudo(amostra[col], tipo) >= minimo

    for campo, spec in campos.items():                       # 2. sugestão pelas palavras do nome
        if campo in mapa or not spec.get("palavras"):
            continue
        excl = set(spec.get("excluir", []))
        achou = None
        for g in spec["palavras"]:                         # a ordem dos grupos é a prioridade (QTD_UNI antes de QTD)
            achou = next((c for c in cols if c not in usadas and not (excl & set(tokens(c)))
                          and _bate_palavras(tokens(c), g) and conteudo_ok(campo, c)), None)
            if achou:
                break
        if achou:
            mapa[campo], origem[campo] = achou, "sugestão"; usadas.add(achou)
    if amostra:                                              # 3. pelo conteúdo
        for campo, spec in campos.items():
            if campo in mapa or not spec.get("descobrir"):
                continue
            notas = [(confere_conteudo(amostra.get(c, []), spec["conteudo"]), c) for c in cols if c not in usadas and amostra.get(c)]
            notas = [(n, c) for n, c in notas if n >= 0.8]
            if spec["conteudo"] == "texto":                  # descrição: o texto mais longo em média
                notas = [(n * min(1.0, np.mean([len(_texto(v)) for v in amostra[c][:LINHAS_AMOSTRA] if _texto(v)] or [0]) / 15), c)
                         for n, c in notas]
            if notas:
                n, c = max(notas, key=lambda x: x[0])
                mapa[campo], origem[campo] = c, "conteúdo"; usadas.add(c)
    faltando = [campo for campo, spec in campos.items()
                if spec.get("obrigatorio") and campo not in mapa and spec.get("alternativa") not in mapa]
    return mapa, faltando, origem


def mapear_colunas(colunas: list, campos: dict, amostra: dict | None = None) -> tuple[dict, list]:
    mapa, faltando, _ = mapear_detalhado(colunas, campos, amostra)
    return mapa, faltando


def _aliases_cabecalho(campos: dict) -> tuple[set, list]:
    """Nomes exatos e grupos de palavras do layout, para achar a linha de cabeçalho."""
    nomes = {normalizar_texto(a) for spec in campos.values() for a in nomes_aceitos(spec)}
    grupos = [g for spec in campos.values() for g in spec.get("palavras", [])]
    return nomes, grupos


def _pontua_linha(valores: list, nomes: set, grupos: list) -> int:
    vals = [v for v in valores if v is not None and str(v) != "nan" and str(v).strip()]
    exatos = sum(1 for v in vals if normalizar_texto(v) in nomes)
    sugeridos = sum(1 for v in vals if normalizar_texto(v) not in nomes and any(_bate_palavras(tokens(v), g) for g in grupos))
    return exatos + sugeridos


def achar_cabecalho(df: pd.DataFrame, campos: dict, max_linhas: int = 40) -> tuple[int, int]:
    nomes, grupos = _aliases_cabecalho(campos)
    melhor, pont = 0, -1
    for i in range(min(max_linhas, len(df))):
        p = _pontua_linha(df.iloc[i].tolist(), nomes, grupos)
        if p > pont:
            melhor, pont = i, p
    return melhor, pont


def amostra_colunas(cab: list, corpo: pd.DataFrame, n: int = LINHAS_AMOSTRA) -> dict:
    """{coluna: primeiros valores} – base da conferência pelo conteúdo."""
    sub = corpo.iloc[:n]
    out = {}
    for j, c in enumerate(cab):
        if c and c not in out and j < sub.shape[1]:
            out[c] = sub.iloc[:, j].tolist()
    return out


LINHAS_TOPO = 40 + LINHAS_AMOSTRA + 1          # linhas lidas para achar o cabeçalho e conferir o conteúdo
LIMITE_PARALELO_MB = 20                          # arquivos maiores são lidos um de cada vez (memória)
BYTES_POR_CELULA = 60                            # memória do calamine por célula da aba (medido: aba de 414 mil x 78 = 2,4 GB)
LIMITE_LINHAS_EXCEL = 1_048_576


def memoria_livre() -> int:
    """Memória física livre, em bytes (Windows); sem informação, um valor alto (não restringe)."""
    if os.name != "nt":
        return 1 << 40
    import ctypes

    class MEMORYSTATUSEX(ctypes.Structure):
        _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong), ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong), ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong), ("sullAvailExtendedVirtual", ctypes.c_ulonglong)]
    m = MEMORYSTATUSEX()
    m.dwLength = ctypes.sizeof(m)
    return m.ullAvailPhys if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m)) else 1 << 40


def _dimensoes_xlsx(caminho: Path) -> dict[str, tuple[int, int]]:
    """{aba: (linhas, colunas)} pelo cabeçalho de cada aba do .xlsx (sem ler as células)."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True)
        try:
            return {ws.title: (ws.max_row or 0, ws.max_column or 0) for ws in wb.worksheets}
        finally:
            wb.close()
    except Exception:  # noqa: BLE001
        return {}


def _abas_em_partes(caminho: Path):
    """Percorre as abas sem carregar a planilha inteira em memória.

    Para cada aba devolve (nome, primeiras linhas, ler), em que ler(indices, inicio) traz só as colunas pedidas, a partir da
    linha seguinte a `inicio`. Excel: uma aba por vez (python-calamine), liberada antes da próxima. CSV/TXT: lido em blocos,
    só com as colunas pedidas.
    """
    ext = caminho.suffix.lower()
    if ext in (".csv", ".txt"):
        sep, enc, primeiras = topo_csv(caminho, LINHAS_TOPO)

        def ler_csv(indices, inicio):
            """Colunas pedidas, da linha física seguinte a `inicio` em diante (skiprows conta as linhas físicas, inclusive as em
            branco – o mesmo índice de topo_csv). Linha que o leitor descarta (aspas abertas, colunas a mais) é contada em
            '_descartadas' para o aviso da importação."""
            import warnings
            out = {j: [] for j in indices}
            with warnings.catch_warnings(record=True) as avisos_pd:
                warnings.simplefilter("always")
                for bloco in pd.read_csv(caminho, sep=sep, header=None, dtype=str, encoding=enc, encoding_errors="replace",
                                         skiprows=inicio + 1, usecols=list(indices), on_bad_lines="warn", chunksize=500_000,
                                         low_memory=False):
                    for j in indices:
                        out[j].extend(bloco[j].tolist() if j in bloco else [None] * len(bloco))
            out["_descartadas"] = sum(str(w.message).count("Skipping line") for w in avisos_pd)
            return out
        yield "csv", primeiras, ler_csv
        return
    dims = _dimensoes_xlsx(caminho) if ext in (".xlsx", ".xlsm") else {}
    try:
        import python_calamine as pc
        wb = pc.CalamineWorkbook.from_path(str(caminho))
    except Exception:  # noqa: BLE001 – arquivo que o calamine não abre: leitura antiga (aba inteira)
        for aba, df in pd.read_excel(caminho, sheet_name=None, header=None).items():
            linhas = df.where(df.notna(), None).values.tolist()
            yield aba, linhas[:LINHAS_TOPO], (lambda idx, ini, linhas=linhas: {j: [r[j] if j < len(r) else None for r in linhas[ini + 1:]]
                                                                               for j in idx})
        return
    for aba in wb.sheet_names:
        linhas, colunas = dims.get(aba, (0, 0))
        if linhas * colunas * BYTES_POR_CELULA > 0.6 * memoria_livre():
            # a aba inteira não cabe com folga na memória livre: lê linha a linha (mais lento, memória mínima)
            yield from _aba_linha_a_linha(caminho, aba)
            continue
        sh = wb.get_sheet_by_name(aba)
        primeiras = [list(r) for r in islice(sh.iter_rows(), LINHAS_TOPO)]

        def ler_aba(indices, inicio, sh=sh):
            out = {j: [] for j in indices}
            for n, r in enumerate(sh.iter_rows()):
                if n <= inicio:
                    continue
                for j in indices:
                    out[j].append(r[j] if j < len(r) else None)
            return out
        yield aba, primeiras, ler_aba
        del sh                                       # libera a aba antes de abrir a próxima


def _aba_linha_a_linha(caminho: Path, aba: str):
    """Uma aba do .xlsx lida linha a linha (openpyxl, modo leitura): memória mínima, para abas que não cabem na memória livre."""
    import openpyxl
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    ws = wb[aba]
    primeiras = [list(r) for r in islice(ws.iter_rows(values_only=True), LINHAS_TOPO)]

    def ler(indices, inicio):
        out = {j: [] for j in indices}
        for r in ws.iter_rows(min_row=inicio + 2, values_only=True):
            for j in indices:
                out[j].append(r[j] if j < len(r) else None)
        return out
    try:
        yield aba, primeiras, ler
    finally:
        wb.close()


def ler_planilha(caminho: str | Path, tipo: str, pasta_config: str | Path | None = None, mapa_fixo: dict | None = None,
                 cfg: Configuracao | None = None) -> list[ResultadoLeitura]:
    """Lê um arquivo (todas as abas) e devolve, por aba reconhecida, os dados já com as colunas padronizadas.

    `mapa_fixo` = {campo: coluna} confirmado pelo usuário na conferência (vale para todas as abas que tiverem essas colunas);
    os campos não informados seguem o reconhecimento automático. Guarda só as colunas usadas (arquivos de ERP têm dezenas).
    `cfg` = configuração do projeto (layouts e parâmetros do cliente); sem ela, `pasta_config` ou a global.
    """
    cfg = cfg or (Configuracao(Path(pasta_config)) if pasta_config else Configuracao())
    layouts = cfg.layouts()
    campos = layouts[tipo]["campos"]
    supridos = campos_supridos(campos, cfg)
    caminho = Path(caminho)
    res = []
    nomes_modelo = {normalizar_texto(v["aba_modelo"]): k for k, v in layouts.items() if isinstance(v, dict) and "aba_modelo" in v}
    fixo = {k: celula_texto(v) for k, v in (mapa_fixo or {}).items() if v}
    partes = list(_nomes_abas(caminho))
    so_modelo = any(normalizar_texto(a) in nomes_modelo for a in partes)
    for aba, primeiras, ler in _abas_em_partes(caminho):
        # planilha no padrão do modelo (abas "Entradas", "Saídas", "Cadastro"): lê só a aba do tipo importado
        if so_modelo and nomes_modelo.get(normalizar_texto(aba)) != tipo:
            continue
        if not primeiras:
            continue
        topo = pd.DataFrame([list(r) for r in primeiras])
        i, pont = achar_cabecalho(topo, campos)
        cab = [celula_texto(c) for c in topo.iloc[i].tolist()]
        if fixo and sum(c in cab for c in fixo.values()) >= max(2, len(fixo) // 2):
            pont = max(pont, 2)
        if pont < 2:
            continue  # aba sem as colunas esperadas (ex.: tabela auxiliar)
        mapa, faltando, origem = mapear_detalhado(cab, campos, amostra_colunas(cab, topo.iloc[i + 1:]))
        mapa = aplicar_escolhas(mapa, fixo, campos, cab)
        mes_nome = mes_unico_pelo_nome(str(aba), caminho.name) if "periodo" in campos and "periodo" not in mapa else ""
        faltando = [c for c, spec in campos.items() if spec.get("obrigatorio") and c not in mapa and spec.get("alternativa") not in mapa
                    and not (c == "periodo" and mes_nome) and c not in supridos]
        # por posição: cabeçalho repetido (duas colunas "CFOP", por exemplo) usa a primeira ocorrência
        indices = {campo: cab.index(col) for campo, col in mapa.items()}
        avisos = []
        if {"pis", "cofins"} <= set(indices) and "pis_cofins" in campos and "pis_cofins" not in indices \
                and indices["pis"] == indices["cofins"]:          # a mesma coluna nos dois: é o total (PIS + COFINS), não soma duas vezes
            indices["pis_cofins"] = indices.pop("pis"); indices.pop("cofins")
            avisos.append(f"A coluna {cab[indices['pis_cofins']]} foi indicada para PIS e para COFINS: usada uma vez, como PIS + COFINS (total)")
        brutos = ler(sorted(set(indices.values())), i)
        descartadas, a_mais = int(brutos.pop("_descartadas", 0) or 0), int(brutos.pop("_colunas_a_mais", 0) or 0)
        dados = pd.DataFrame({campo: brutos[j] for campo, j in indices.items()})
        del brutos
        total_linhas = i + 1 + len(dados)
        dados = dados.dropna(how="all")
        mil = lambda n: f"{n:,}".replace(",", ".")
        if descartadas:
            avisos.append(f"{mil(descartadas)} linha(s) do arquivo descartada(s) na leitura (formato inválido: aspas abertas ou colunas a mais)")
        if a_mais:
            avisos.append(f"{mil(a_mais)} linha(s) com mais colunas que o cabeçalho (separador dentro do texto, sem aspas?): "
                          "os valores podem ter deslocado de coluna – confira o arquivo")
        if caminho.suffix.lower() != ".csv" and total_linhas >= LIMITE_LINHAS_EXCEL - 100:
            avisos.append(f"A aba tem {mil(total_linhas)} linhas, no limite do Excel ({mil(LIMITE_LINHAS_EXCEL)}): confira se o arquivo não foi "
                          "cortado (se foi, peça a extração em CSV ou dividida por período)")
        if mes_nome:   # planilha de um mês só, sem coluna de data: o mês vem do nome da aba ou do arquivo
            dados["periodo"] = mes_nome
            avisos.append(f"Período pelo nome da aba/arquivo: {mes_nome}")
        res.append(ResultadoLeitura(str(caminho), str(aba), dados, mapa, faltando, avisos))
    return res


def campos_supridos(campos: dict, cfg: Configuracao | None) -> set:
    """Campos obrigatórios sem coluna que um parâmetro do projeto supre (`padrao_parametro` no layout, ex.: CST PIS/COFINS das
    Entradas pelo parâmetro cst_pis_cofins_padrao_entradas)."""
    if cfg is None:
        return set()
    g = cfg.gerais()
    return {c for c, spec in campos.items() if spec.get("padrao_parametro") and str(g.get(spec["padrao_parametro"], "") or "").strip()}


def aplicar_escolhas(mapa: dict, fixo: dict, campos: dict, cab: list) -> dict:
    """Colunas escolhidas pelo usuário prevalecem. A coluna escolhida sai dos campos achados AUTOMATICAMENTE; se o próprio usuário
    indicou a mesma coluna em dois campos (ex.: CNPJ como Loja e como CNPJ), as duas escolhas valem."""
    escolhidas = {col for campo, col in fixo.items() if campo in campos and col in cab}
    mapa = {k: v for k, v in mapa.items() if v not in escolhidas or k in fixo}
    for campo, col in fixo.items():
        if campo in campos and col in cab:
            mapa[campo] = col
    return mapa


def _nomes_abas(caminho: Path) -> list[str]:
    if caminho.suffix.lower() in (".csv", ".txt"):
        return ["csv"]
    try:
        import python_calamine as pc
        return list(pc.CalamineWorkbook.from_path(str(caminho)).sheet_names)
    except Exception:  # noqa: BLE001
        return list(pd.ExcelFile(caminho).sheet_names)


def _ler_um(args):
    caminho, tipo, fixo, cfg = args
    return ler_planilha(caminho, tipo, None, fixo, cfg)


def ler_varios(caminhos: list[str | Path], tipo: str, paralelo: bool = True, mapas: dict | None = None,
               cfg: Configuracao | None = None) -> list[ResultadoLeitura]:
    """`mapas` = {caminho: {campo: coluna}} confirmados na conferência dos documentos.

    Arquivos pequenos (até LIMITE_PARALELO_MB) são lidos em paralelo; os grandes, um de cada vez, para não faltar memória.
    """
    return [r for p in iter_leituras(caminhos, tipo, paralelo, mapas, cfg) for r in p]


def iter_leituras(caminhos: list[str | Path], tipo: str, paralelo: bool = True, mapas: dict | None = None,
                  cfg: Configuracao | None = None):
    """Como ler_varios, mas devolve arquivo por arquivo (lista de abas), para gravar e liberar a memória entre um e outro."""
    caminhos = [Path(c) for c in caminhos]
    fixo = lambda c: (mapas or {}).get(str(c)) or (mapas or {}).get(c.name)
    pequenos = [c for c in caminhos if c.stat().st_size <= LIMITE_PARALELO_MB * 1e6]
    grandes = [c for c in caminhos if c not in pequenos]
    if paralelo and len(pequenos) > 1:
        with ProcessPoolExecutor(max_workers=min(len(pequenos), 4)) as ex:
            yield from ex.map(_ler_um, [(c, tipo, fixo(c), cfg) for c in pequenos])
    else:
        for c in pequenos:
            yield ler_planilha(c, tipo, None, fixo(c), cfg)
    for c in grandes:
        yield ler_planilha(c, tipo, None, fixo(c), cfg)


# ---------------------------------------------------------------- pistas no nome do arquivo / da aba
MESES_NOME = {"JAN": 1, "JANEIRO": 1, "FEV": 2, "FEVEREIRO": 2, "MAR": 3, "MARCO": 3, "ABR": 4, "ABRIL": 4, "MAI": 5, "MAIO": 5,
              "JUN": 6, "JUNHO": 6, "JUL": 7, "JULHO": 7, "AGO": 8, "AGOSTO": 8, "SET": 9, "SETEMBRO": 9, "OUT": 10, "OUTUBRO": 10,
              "NOV": 11, "NOVEMBRO": 11, "DEZ": 12, "DEZEMBRO": 12}
TIPO_NOME = (("entradas", ("COMPRA", "ENTRADA", "AQUISI")), ("saidas", ("VENDA", "SAIDA", "FATURAMENT", "NFCE")),
             ("cadastro", ("CADASTR",)))


def _sem_extensao(nome: str) -> str:
    """Tira só extensões de planilha ('01.2024' é nome de aba, não arquivo '.2024')."""
    n = Path(str(nome)).name
    return re.sub(r"\.(xlsx|xlsm|xls|csv|txt)$", "", n, flags=re.I)


def tipo_pelo_nome(nome: str) -> str:
    """'entradas' / 'saidas' / 'cadastro' pelas palavras do nome (Compras, Vendas, Saídas…); '' se não indicar ou indicar mais de um."""
    toks = tokens(_sem_extensao(nome))
    achados = {t for t, raizes in TIPO_NOME if any(tk.startswith(r) for tk in toks for r in raizes)}
    return achados.pop() if len(achados) == 1 else ""


def periodo_pelo_nome(nome: str) -> dict | None:
    """Período indicado no nome: {'ini': 'AAAA-MM', 'fim': 'AAAA-MM'} ou None.

    Aceita 'DEZEMBRO.2025', 'Abril 2025', '04.25', '01.2024', '01 a 03.25', 'DE 04 A 12.2025', 'Abr-Dez 2025' e só o ano ('2024').
    """
    toks = tokens(_sem_extensao(nome))

    def mes(t):
        if t in MESES_NOME:
            return MESES_NOME[t]
        return int(t) if t.isdigit() and len(t) <= 2 and 1 <= int(t) <= 12 else None

    def ano(t, depois_de_mes):
        if t.isdigit() and len(t) == 4 and 2000 <= int(t) <= 2099:
            return int(t)
        if depois_de_mes and t.isdigit() and len(t) == 2 and 15 <= int(t) <= 49:
            return 2000 + int(t)
        return None

    fmt = lambda a, m: f"{a:04d}-{m:02d}"
    for i, t in enumerate(toks):
        m1 = mes(t)
        if m1 is None:
            continue
        j = i + 1 + (1 if i + 1 < len(toks) and toks[i + 1] in ("A", "ATE") else 0)
        if j + 1 < len(toks) and mes(toks[j]) is not None and ano(toks[j + 1], True):          # intervalo: 01 a 03.25 / Abr-Dez 2025
            a, m2 = ano(toks[j + 1], True), mes(toks[j])
            if m2 >= m1:
                return dict(ini=fmt(a, m1), fim=fmt(a, m2))
        if i + 1 < len(toks) and ano(toks[i + 1], True):                                          # um mês: DEZEMBRO.2025 / 04.25
            a = ano(toks[i + 1], True)
            return dict(ini=fmt(a, m1), fim=fmt(a, m1))
    for t in toks:                                                                                 # só o ano
        a = ano(t, False)
        if a:
            return dict(ini=fmt(a, 1), fim=fmt(a, 12))
    return None


def mes_unico_pelo_nome(*nomes: str) -> str:
    """Primeiro nome (aba, depois arquivo) que indica um único mês: 'AAAA-MM'; '' se nenhum."""
    for n in nomes:
        p = periodo_pelo_nome(n) if n else None
        if p and p["ini"] == p["fim"]:
            return p["ini"]
    return ""
