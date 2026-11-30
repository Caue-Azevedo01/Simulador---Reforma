"""Reconhecimento rápido do tipo de cada planilha e das colunas (usado pelo painel ao adicionar arquivos e na conferência).

Lê só as primeiras linhas de cada aba (openpyxl em modo leitura para .xlsx/.xlsm; calamine para .xls; pandas para .csv/.txt).
Para cada tipo do layout (config/layouts.json) identifica as colunas pelo nome, por sugestão (palavras do nome) e pelo conteúdo das
100 primeiras linhas (ver leitura.mapear_detalhado).

Regras de tipo:
- planilha no padrão do modelo (abas "Entradas", "Saídas", "Cadastro"): um tipo por aba preenchida;
- planilha de movimento (tem quantidade e valor) nunca é Cadastro; entre Entradas e Saídas, o CFOP decide (1/2/3xxx = entrada,
  5/6/7xxx = saída) mesmo que o outro layout tenha mais colunas; sem CFOP, vale quantas colunas de cada layout foram achadas;
- tipo com coluna obrigatória faltando fica como "provável" e pede a conferência das colunas.
"""
from __future__ import annotations

import re
from functools import lru_cache
from itertools import islice
from pathlib import Path

import pandas as pd

from .config import Configuracao
from .leitura import (LINHAS_AMOSTRA, _aliases_cabecalho, _pontua_linha, amostra_colunas, aplicar_escolhas, campos_supridos, celula_texto,
                      mapear_detalhado, mes_unico_pelo_nome, normalizar_texto, periodo_pelo_nome, tipo_pelo_nome, topo_csv)

EXTENSOES = (".xlsx", ".xlsm", ".xls", ".csv", ".txt")
LINHAS_CABECALHO = 40
VALORES = ("vl_item", "vl_liquido", "vl_contabil", "valor_liquido")


def _amostras(caminho: Path, linhas: int = LINHAS_CABECALHO + LINHAS_AMOSTRA) -> dict[str, list[list]]:
    """{aba: primeiras linhas} sem carregar o arquivo inteiro (guardado em memória enquanto o arquivo não mudar)."""
    st = Path(caminho).stat()
    return _amostras_cache(str(caminho), st.st_size, int(st.st_mtime), linhas)


@lru_cache(maxsize=64)
def _amostras_cache(caminho: str, _tamanho: int, _mtime: int, linhas: int) -> dict[str, list[list]]:
    caminho = Path(caminho)
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        try:
            return {ws.title: [list(r) for r in islice(ws.iter_rows(values_only=True), linhas)] for ws in wb.worksheets}
        finally:
            wb.close()
    if ext == ".xls":
        abas = pd.read_excel(caminho, sheet_name=None, header=None, nrows=linhas, engine="calamine")
        return {a: df.values.tolist() for a, df in abas.items()}
    _, _, linhas_csv = topo_csv(caminho, linhas)     # mesma leitura da importação (linha de título e linha em branco antes do cabeçalho)
    return {"csv": linhas_csv}


def _cabecalho(linhas: list[list], campos: dict) -> int:
    nomes, grupos = _aliases_cabecalho(campos)
    notas = [_pontua_linha(ln, nomes, grupos) for ln in linhas[:LINHAS_CABECALHO]]
    return max(range(len(notas)), key=lambda i: (notas[i], -i)) if notas else 0


def analisar_aba(linhas: list[list], campos: dict, mapa_fixo: dict | None = None, mes_nome: str = "", cfg: Configuracao | None = None) -> dict:
    """Colunas da aba para um tipo: cabeçalho, amostra, mapa, origem de cada coluna e obrigatórias faltando.

    `mes_nome`: mês indicado no nome da aba/arquivo (AAAA-MM); supre a coluna de período quando ela não existe.
    `cfg`: parâmetros do projeto que suprem campos obrigatórios sem coluna (ex.: CST PIS/COFINS padrão das Entradas)."""
    i = _cabecalho(linhas, campos)
    cab = [celula_texto(c) for c in (linhas[i] if linhas else [])]
    corpo = pd.DataFrame([list(ln) + [None] * (len(cab) - len(ln)) for ln in linhas[i + 1:]]) if len(linhas) > i + 1 else pd.DataFrame()
    amostra = amostra_colunas(cab, corpo) if not corpo.empty else {}
    mapa, _, origem = mapear_detalhado(cab, campos, amostra)
    fixo = {k: celula_texto(v) for k, v in (mapa_fixo or {}).items() if v}
    mapa = aplicar_escolhas(mapa, fixo, campos, cab)      # escolha do usuário prevalece (a mesma coluna pode ir a dois campos escolhidos)
    origem = {k: ("usuário" if fixo.get(k) == v else origem.get(k, "")) for k, v in mapa.items()}
    for campo, col in (mapa_fixo or {}).items():
        if col == "" and campo in mapa:                     # usuário marcou "não usar"
            mapa.pop(campo); origem.pop(campo, None)
    periodo_nome = mes_nome if "periodo" in campos and "periodo" not in mapa else ""
    supridos = campos_supridos(campos, cfg)
    faltando = [c for c, spec in campos.items() if spec.get("obrigatorio") and c not in mapa and spec.get("alternativa") not in mapa
                and not (c == "periodo" and periodo_nome) and c not in supridos]
    dados = sum(1 for x in linhas[i + 1:] if any(v not in (None, "") and str(v) != "nan" for v in x))
    return dict(linha_cabecalho=i, cabecalho=[c for c in cab if c], amostra={c: v[:5] for c, v in amostra.items()},
                mapa=mapa, origem=origem, faltando=faltando, dados=dados, periodo_nome=periodo_nome)


def _sentido_cfop(analise: dict, linhas: list[list]) -> str:
    """'entradas' / 'saidas' pela maioria dos CFOP da amostra; '' se não der para dizer."""
    col = analise["mapa"].get("cfop")
    if not col:
        return ""
    cab = [celula_texto(c) for c in linhas[analise["linha_cabecalho"]]]
    j = cab.index(col)
    dig = [re.sub(r"\D", "", str(ln[j]))[:1] for ln in linhas[analise["linha_cabecalho"] + 1:] if j < len(ln) and ln[j] not in (None, "")]
    ent, sai = sum(d in "123" for d in dig if d), sum(d in "567" for d in dig if d)
    return "" if ent == sai else ("entradas" if ent > sai else "saidas")


def reconhecer(caminho: str | Path, cfg: Configuracao | None = None) -> dict:
    """{'tipos': [...], 'abas': {tipo: aba}, 'obs': texto, 'provavel': tipo, 'faltando': [...]}. tipos vazio = não reconhecido."""
    caminho = Path(caminho)
    vazio = dict(tipos=[], abas={}, provavel="", faltando=[])
    if caminho.suffix.lower() not in EXTENSOES:
        return dict(vazio, obs="Extensão não usada pelo simulador")
    cfg = cfg or Configuracao()
    lay = cfg.layouts()
    tipos = [t for t, v in lay.items() if isinstance(v, dict) and "campos" in v]
    try:
        amostras = _amostras(caminho)
    except Exception as e:  # noqa: BLE001
        return dict(vazio, obs=f"Não consegui abrir: {e}")
    modelo = {normalizar_texto(lay[t]["aba_modelo"]): t for t in tipos}
    if any(normalizar_texto(a) in modelo for a in amostras):
        # mesmo critério da importação: no padrão do modelo, cada tipo vem só da aba de mesmo nome
        achados, avisos = {}, []
        for aba, linhas in amostras.items():
            t = modelo.get(normalizar_texto(aba))
            if not t:
                continue
            an = analisar_aba(linhas, lay[t]["campos"], cfg=cfg)
            if an["faltando"]:
                avisos.append(f"aba {aba}: faltam {', '.join(an['faltando'])}")
            elif an["dados"]:
                achados[t] = aba
        obs = "Planilha modelo: " + (", ".join(achados.values()) if achados else "nenhuma aba preenchida")
        return dict(vazio, tipos=list(achados), abas=achados, obs=obs + ("  ·  " + "; ".join(avisos) if avisos else ""))
    pelo_nome = tipo_pelo_nome(caminho.name)
    melhor, divergencia = None, ""   # (chave, tipo, aba, análise)
    for aba, linhas in amostras.items():
        mes_nome = mes_unico_pelo_nome(str(aba), caminho.name)
        analises = {t: analisar_aba(linhas, lay[t]["campos"], mes_nome=mes_nome, cfg=cfg) for t in tipos}
        movimento = any(analises[t]["mapa"].get("quantidade") and any(v in analises[t]["mapa"] for v in VALORES)
                        for t in ("entradas", "saidas") if t in analises)
        base = analises.get("entradas") or analises.get("saidas")
        sentido = _sentido_cfop(base, linhas) if movimento and base else ""
        if sentido and pelo_nome in ("entradas", "saidas") and pelo_nome != sentido:
            divergencia = (f"  ·  ⚠ o nome indica {lay[pelo_nome]['aba_modelo']}, mas os CFOP são de "
                           f"{lay[sentido]['aba_modelo']} – confira")
        sentido = sentido or (pelo_nome if pelo_nome in ("entradas", "saidas") else "")   # sem CFOP, vale o nome do arquivo
        for t in tipos:
            an = analises[t]
            if movimento and t == "cadastro":
                continue
            if sentido and t in ("entradas", "saidas") and t != sentido:   # o CFOP decide: 5/6/7xxx nunca é Entradas
                continue
            n = len(an["mapa"]) / len(lay[t]["campos"])
            chave = (not an["faltando"] and an["dados"] > 0, t == sentido, t == pelo_nome, n)
            if melhor is None or chave > melhor[0]:
                melhor = (chave, t, aba, an)
    if melhor is None or not melhor[3]["mapa"]:
        return dict(vazio, obs="Nenhuma coluna do layout encontrada (gere a planilha modelo)")
    _, t, aba, an = melhor
    sug = sum(1 for o in an["origem"].values() if o != "nome")
    nota = (f"  ·  {sug} coluna(s) por sugestão – confira" if sug else "") + divergencia
    p_nome = periodo_pelo_nome(caminho.name)
    if p_nome:
        nota += f"  ·  período pelo nome: {p_nome['ini']}" + (f" a {p_nome['fim']}" if p_nome["fim"] != p_nome["ini"] else "")
    if an["faltando"]:
        nomes = ", ".join(lay[t]["campos"][c]["modelo"] for c in an["faltando"])
        return dict(tipos=[], abas={t: aba}, provavel=t, faltando=an["faltando"], periodo_nome=p_nome,
                    obs=f"Parece {lay[t]['aba_modelo']}: indique a coluna de {nomes} (duplo clique){nota}")
    return dict(tipos=[t], abas={t: aba}, provavel=t, faltando=[], periodo_nome=p_nome, obs=(f"aba {aba}" if aba != "csv" else "") + nota)


def detalhar(caminho: str | Path, tipo: str, mapa_fixo: dict | None = None, cfg: Configuracao | None = None) -> dict:
    """Para a conferência: a aba de dados do tipo (a que tem mais colunas reconhecidas) e a análise das colunas."""
    cfg = cfg or Configuracao()
    lay = cfg.layouts()
    campos = lay[tipo]["campos"]
    amostras = _amostras(Path(caminho))
    modelo = normalizar_texto(lay[tipo]["aba_modelo"])
    opcoes = {a: l for a, l in amostras.items() if normalizar_texto(a) == modelo} or amostras
    res = None
    for aba, linhas in opcoes.items():
        an = analisar_aba(linhas, campos, mapa_fixo, mes_nome=mes_unico_pelo_nome(str(aba), Path(caminho).name), cfg=cfg)
        chave = (not an["faltando"], len(an["mapa"]), an["dados"])
        if res is None or chave > res[0]:
            res = (chave, dict(an, aba=aba, abas=len(amostras), periodo_arquivo=periodo_pelo_nome(Path(caminho).name)))
    return res[1] if res else dict(aba="", abas=0, cabecalho=[], amostra={}, mapa={}, origem={}, faltando=list(campos), dados=0,
                                   periodo_nome="", periodo_arquivo=None)


VALOR_POR_TIPO = {"saidas": ("vl_item",), "entradas": ("vl_contabil", "vl_liquido")}


def meses_documento(caminho: str | Path, tipo: str, mapa_fixo: dict | None = None, cfg: Configuracao | None = None) -> pd.DataFrame:
    """Linhas e valor por mês (AAAA-MM) de um documento, lendo o arquivo inteiro com as colunas conferidas.

    Saídas: valor do item (receita bruta). Entradas: valor contábil (ou valor líquido). Mês vazio = sem data.
    """
    from .importacao import periodo
    from .leitura import ler_planilha, numero
    st = Path(caminho).stat()
    chave = (str(caminho), st.st_size, int(st.st_mtime), tipo, tuple(sorted((mapa_fixo or {}).items())),
             str(cfg.projeto) if cfg is not None else "")
    if chave in _CACHE_MESES:
        return _CACHE_MESES[chave]
    partes = []
    rms = str((cfg or Configuracao()).gerais().get("data_7_digitos_rms", "0")).strip() == "1"
    for r in ler_planilha(caminho, tipo, None, mapa_fixo, cfg):
        d = r.dados
        if tipo == "saidas" and "cfop" in d:   # relatório fiscal misto: nas Saídas só contam CFOP 5/6/7xxx (como na importação)
            dig = d["cfop"].astype(str).str.strip().str[:1]
            d = d[(dig == "") | dig.isin(["5", "6", "7"]) | (d["cfop"].isna())]
        if d.empty:
            continue
        if "periodo" in d:
            unicos = pd.unique(d["periodo"].astype(object))
            mapa = dict(zip(unicos, periodo(pd.Series(unicos, dtype=object), data_7_digitos=rms)))   # normaliza só os valores distintos
            per = d["periodo"].astype(object).map(mapa).fillna("")
        else:
            per = pd.Series("", index=d.index)
        mes_nome = mes_unico_pelo_nome(r.aba, Path(caminho).name)   # data não reconhecida: mês do nome (como na importação)
        if mes_nome:
            per = per.where(~per.isin(["", "INVALIDO"]), mes_nome)
        col = next((c for c in VALOR_POR_TIPO.get(tipo, ()) if c in d), None)
        val = numero(d[col]) if col else pd.Series(0.0, index=d.index)
        partes.append(pd.DataFrame({"periodo": per.values, "valor": val.values}))
    if partes:
        x = pd.concat(partes, ignore_index=True)
        res = x.groupby("periodo").agg(linhas=("valor", "size"), valor=("valor", "sum")).reset_index()
    else:
        res = pd.DataFrame(columns=["periodo", "linhas", "valor"])
    _CACHE_MESES[chave] = res
    return res


_CACHE_MESES: dict = {}
