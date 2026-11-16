"""PASSO 1 – Importação: lê as planilhas no layout padrão (config/layouts.json), padroniza e grava no banco (SQLite)."""
from __future__ import annotations

from datetime import datetime

import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .leitura import ResultadoLeitura, chave, iter_leituras, mes_unico_pelo_nome, numero

TIPOS = {"entradas": "Entradas – notas de compra", "saidas": "Saídas – vendas", "cadastro": "Cadastro – NCM e cClassTrib dos itens"}
MESES = {"JAN": 1, "FEV": 2, "MAR": 3, "ABR": 4, "MAI": 5, "JUN": 6, "JUL": 7, "AGO": 8, "SET": 9, "OUT": 10, "NOV": 11, "DEZ": 12}


def _col(df: pd.DataFrame, nome: str) -> pd.Series:
    return df[nome] if nome in df.columns else pd.Series(np.nan, index=df.index)


def _ncm(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True).str.zfill(8).str[:8]


def _um_periodo(v) -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() in ("", "nan", "NaT", "None"):
        return ""
    if hasattr(v, "year") and hasattr(v, "month"):
        return f"{v.year:04d}-{v.month:02d}"
    t = str(v).strip().upper()
    t = re.sub(r"\.0$", "", t)
    m = re.match(r"^([01])(\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$", t)   # RMS: 1250101 = 01/01/2025 (século + AAMMDD)
    if m:
        return f"{1900 + 100 * int(m[1]) + int(m[2]):04d}-{m[3]}"
    m = re.match(r"^(\d{4})[-/.](\d{1,2})", t)                    # 2025-12 | 2025-12-01 | 2025-12-01 00:00:00
    if m:
        return f"{int(m[1]):04d}-{int(m[2]):02d}"
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", t)      # 01/12/2025
    if m:
        return f"{int(m[3]):04d}-{int(m[2]):02d}"
    m = re.match(r"^(\d{1,2})[-/.](\d{4})$", t)                    # 12/2025
    if m:
        return f"{int(m[2]):04d}-{int(m[1]):02d}"
    m = re.match(r"^((?:19|20)\d{2})(0[1-9]|1[0-2])(\d{2})?$", t)    # 202512 | 20251201 (ano 1900–2099; NCM não vira data)
    if m:
        return f"{m[1]}-{m[2]}"
    m = re.match(r"^([A-ZÇ]{3})[A-ZÇ]*[\s/.\-]*(\d{4})$", t)       # DEZEMBRO/2025 | DEZ/2025 | Dezembro 2025
    if m and m[1] in MESES:
        return f"{m[2]}-{MESES[m[1]]:02d}"
    try:                                                            # número de série de data do Excel
        f = float(t.replace(",", "."))
        if 20000 < f < 80000:
            d = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(f))
            return f"{d.year:04d}-{d.month:02d}"
    except ValueError:
        pass
    return "INVALIDO"


def periodo(s: pd.Series) -> pd.Series:
    """Normaliza datas e competências para 'AAAA-MM' (vazio se não informado; 'INVALIDO' se não reconhecido)."""
    return s.map(_um_periodo)


def _loja(df: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """Chave da loja: coluna Loja; se a planilha não tiver Loja, o CNPJ (só dígitos, 14 posições)."""
    cnpj = _col(df, "cnpj").astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
    cnpj = cnpj.where(cnpj == "", cnpj.str.zfill(14))
    loja = _col(df, "loja").map(chave) if "loja" in df.columns else cnpj
    return loja, cnpj


def dac_rms(base: str) -> str:
    """Dígito verificador do código de loja do RMS: módulo 11, pesos 2, 3, 4… da direita para a esquerda; resto 10/11 vira 0.
    Ex.: loja 1 -> 9 (código 19), 2 -> 7 (27), 12 -> 4 (124), 31 -> 0 (310)."""
    soma = sum(int(d) * p for d, p in zip(reversed(base), range(2, 2 + len(base))))
    r = 11 - soma % 11
    return "0" if r >= 10 else str(r)


def tira_dac_loja(loja: pd.Series, cabecalho: str = "") -> tuple[pd.Series, bool]:
    """Retira o dígito verificador da loja quando a coluna inteira usa o código com DAC (ex.: RMS).

    Decide pelos códigos distintos: pelo menos 5 e 95% batendo com o DAC (por acaso, cada código bate só 1 vez em 10),
    ou o cabeçalho cita o DAC (ex.: 'C.FISC_ORG||RMS.DAC(C.FISC_ORG') e 80% batem. Códigos de um dígito ficam como estão.
    """
    vals = pd.Series(pd.unique(loja.astype(str)))
    vals = vals[vals.str.fullmatch(r"\d{2,}")]
    if vals.empty:
        return loja, False
    bate = vals.map(lambda v: dac_rms(v[:-1]) == v[-1]).mean()
    if (len(vals) >= 5 and bate >= 0.95) or ("DAC" in str(cabecalho).upper() and bate >= 0.8):
        return loja.astype(str).map(lambda v: v[:-1] if v.isdigit() and len(v) >= 2 else v), True
    return loja, False


def padronizar_entradas(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    loja, cnpj = _loja(df)
    out = pd.DataFrame({"loja": loja, "cnpj": cnpj, "periodo": periodo(_col(df, "periodo")), "item": _col(df, "item").map(chave),
                        "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "cfop": _col(df, "cfop").map(chave), "cst_cofins": _col(df, "cst_cofins").map(chave),
                        "quantidade": numero(_col(df, "quantidade")), "vl_liquido": numero(_col(df, "vl_liquido")),
                        "icms": numero(_col(df, "icms")), "ipi": numero(_col(df, "ipi")),
                        "pis_cofins": numero(_col(df, "pis")) + numero(_col(df, "cofins")),
                        "uf": _col(df, "uf").astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""}).str[:2],
                        "vl_contabil": numero(_col(df, "vl_contabil")) if "vl_contabil" in df.columns else np.nan,
                        "cst_icms": _col(df, "cst_icms").map(chave).map(lambda c: c.zfill(3) if c else ""),
                        "aliq_icms": numero(_col(df, "aliq_icms")), "icms_st": numero(_col(df, "icms_st"))})
    if "vl_contabil" in df.columns:
        avisos.append("Custo calculado pelo sistema a partir do Valor Contábil (premissas do estudo: na compra com ST, ICMS próprio "
                      "pela alíquota interna da UF como crédito; ST retido no custo)")
    if "loja" not in df.columns:
        avisos.append("Loja identificada pelo CNPJ (sem coluna Loja)")
    inv = int((out["periodo"] == "INVALIDO").sum())
    if inv:
        avisos.append(f"{inv} linhas com Data de Entrada não reconhecida (use data ou AAAA-MM)")
    sem_q = int((out["quantidade"] <= 0).sum())
    if sem_q:
        avisos.append(f"{sem_q} linhas com quantidade zero ou negativa (ficam fora do custo médio)")
    out = out[(out["item"] != "") & (out["loja"] != "")]
    return out, avisos


def _br(v: float, casas: int) -> str:
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def padronizar_saidas(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    icms, ipi = numero(_col(df, "icms")), numero(_col(df, "ipi"))
    if "pis_cofins" in df.columns:   # total apurado (ex.: "Total PIS e COFINS") prevalece sobre os destaques do SPED
        pc = numero(df["pis_cofins"])
        avisos.append("PIS/COFINS da venda pela coluna de total (PIS + COFINS)")
    else:
        pc = numero(_col(df, "pis")) + numero(_col(df, "cofins"))
    rb = numero(_col(df, "vl_item"))
    if "valor_liquido" in df.columns and numero(df["valor_liquido"]).abs().sum() > 0:
        vliq = numero(df["valor_liquido"])
        dif = (rb - (vliq + icms + ipi + pc)).abs()
        if (dif > 0.05).sum():
            avisos.append(f"{int((dif > 0.05).sum())} linhas em que Valor do Item ≠ Valor Líquido + tributos (conferir)")
    else:
        vliq = rb - icms - ipi - pc
        avisos.append("Valor Líquido calculado: Valor do Item − ICMS − IPI − PIS − COFINS")
    loja, cnpj = _loja(df)
    if "loja" not in df.columns:
        avisos.append("Loja identificada pelo CNPJ (sem coluna Loja)")
    out = pd.DataFrame({"loja": loja, "cnpj": cnpj, "periodo": periodo(_col(df, "periodo")),
                        "uf": _col(df, "uf").astype(str).str.strip().str.upper().replace("NAN", ""),
                        "item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _ncm(_col(df, "ncm")), "cfop": _col(df, "cfop").map(chave), "quantidade": numero(_col(df, "quantidade")),
                        "receita_bruta": rb, "icms": icms, "ipi": ipi, "pis_cofins": pc, "valor_liquido": vliq,
                        "cod_sit": _col(df, "situacao_doc").map(chave).map(lambda c: c.zfill(2) if c.isdigit() else c)})
    out = out[(out["item"] != "") & (out["receita_bruta"] != 0)]
    canc = out["cod_sit"].isin(["02", "03", "04", "05"])
    if canc.any():
        avisos.append(f"{_br(canc.sum(), 0)} linhas de notas canceladas/denegadas/inutilizadas (situação do documento 02 a 05), "
                      f"R$ {_br(out.loc[canc, 'receita_bruta'].sum(), 2)} – ficam fora da análise")
    dig = out["cfop"].astype(str).str[:1]
    fora = (dig != "") & ~dig.isin(["5", "6", "7"])
    if fora.any():   # relatório fiscal com entradas e saídas juntas (ex.: livro do RMS): só as saídas entram
        g = out[fora].groupby(dig[fora].map(lambda d: "entrada (1/2/3xxx)" if d in "123" else f"fora do padrão ({d}xxx)"))["receita_bruta"]
        avisos.append("Linhas ignoradas por CFOP que não é de saída: "
                      + "; ".join(f"{k}: {_br(n, 0)} linhas, R$ {_br(v, 2)}" for k, n, v in zip(g.size().index, g.size().values, g.sum().values)))
        out = out[~fora]
    inv = int(out["periodo"].isin(["", "INVALIDO"]).sum())
    if inv:
        avisos.append(f"{inv} linhas sem Período válido (AAAA-MM) – ficam como período não informado")
    meses = sorted(set(out["periodo"]) - {"", "INVALIDO"})
    if meses:
        avisos.append(f"Período das vendas: {meses[0]} a {meses[-1]} ({len(meses)} mês(es))")
    return out, avisos


FATOR_UNIDADE = 5.0      # preço unitário 5x abaixo (ou acima) do preço típico do item no mês = quantidade em outra unidade


def ratear_quantidade_repetida(df: pd.DataFrame, chave: tuple[str, ...] = ("periodo", "loja", "item")) -> tuple[pd.DataFrame, int]:
    """Planilha agregada por loja × item × CFOP que repete a quantidade TOTAL da loja em cada linha de CFOP (ex.: RMS jan–mar/2025:
    1.926 un. no 5405 com R$ 4.777 e de novo 1.926 un. no 5102 com R$ 5,18): rateia a quantidade pela receita de cada linha.

    Grupo (mesma chave) com 2+ linhas, todas com a mesma quantidade (> 0) e receita > 0, em que a menor receita é menos da metade
    da maior (vendas iguais de verdade teriam receitas parecidas). Devolve o DataFrame corrigido e o número de linhas rateadas."""
    k = [c for c in chave if c in df.columns]
    if df.empty or len(k) < len(chave):
        return df, 0
    q, rb = df["quantidade"].astype(float), df["receita_bruta"].astype(float)
    g = df.groupby(k, sort=False)
    n = g["quantidade"].transform("size")
    if not (n > 1).any():
        return df, 0
    qmin, qmax = g["quantidade"].transform("min"), g["quantidade"].transform("max")
    rbmin, srb, rbmax = g["receita_bruta"].transform("min"), g["receita_bruta"].transform("sum"), g["receita_bruta"].transform("max")
    rat = (n > 1) & (qmin == qmax) & (qmin > 0) & (rbmin > 0) & (rbmin < 0.5 * rbmax)
    if not rat.any():
        return df, 0
    df = df.copy()
    df.loc[rat, "quantidade"] = q[rat] * rb[rat] / srb[rat]
    return df, int(rat.sum())


def corrigir_unidade_quantidade(df: pd.DataFrame, fator: float = FATOR_UNIDADE, min_linhas: int = 3) -> tuple[pd.DataFrame, int]:
    """Quantidade numa unidade diferente da usual do item (ex.: NF-e da loja 44 em mar/2025 com 862.400 "unidades" de um pacote
    de R$ 2,45 a R$ 0,07 cada): quando o preço unitário da linha fica `fator` vezes abaixo ou acima do preço típico do item no mês
    (mediana das linhas, com pelo menos `min_linhas`), a quantidade é refeita pela receita ÷ preço típico."""
    if df.empty:
        return df, 0
    q, rb = df["quantidade"].astype(float), df["receita_bruta"].astype(float)
    ok = (q > 0) & (rb > 0)
    pu = (rb / q).where(ok)
    g = pu.groupby([df["item"], df["periodo"]])
    ref, cnt = g.transform("median"), g.transform("count")
    r = pu / ref
    fora = ok & (cnt >= min_linhas) & ref.notna() & ((r < 1 / fator) | (r > fator))
    if not fora.any():
        return df, 0
    df = df.copy()
    df.loc[fora, "quantidade"] = rb[fora] / ref[fora]
    return df, int(fora.sum())


def corrigir_quantidade_repetida(con) -> int:
    """Corrige a quantidade das Saídas já importadas (dados.db): 1) quantidade total repetida em cada CFOP (rateio pela receita,
    arquivo por arquivo); 2) quantidade em outra unidade (pelo preço típico do item no mês, em todas as Saídas). A quantidade
    original fica em `quantidade_original`; a cada execução a correção é refeita a partir dela (as regras podem mudar).
    Devolve as linhas corrigidas."""
    cols = [r[1] for r in con.execute("PRAGMA table_info(saidas)")]
    if "quantidade_original" in cols:
        con.execute("UPDATE saidas SET quantidade = quantidade_original WHERE quantidade_original IS NOT NULL")
        con.execute("UPDATE saidas SET quantidade_original = NULL")
    else:
        con.execute("ALTER TABLE saidas ADD COLUMN quantidade_original REAL")
    con.commit()
    s = pd.read_sql("SELECT id, COALESCE(arquivo, '') arquivo, periodo, loja, item, quantidade, receita_bruta FROM saidas", con)
    q0 = s["quantidade"].copy()
    partes = []
    for _, x in s.groupby("arquivo", sort=False):
        partes.append(ratear_quantidade_repetida(x)[0])
    s = pd.concat(partes).loc[s.index] if partes else s
    s, _ = corrigir_unidade_quantidade(s)
    m = (s["quantidade"] - q0).abs() > 1e-9
    con.executemany("UPDATE saidas SET quantidade_original = quantidade, quantidade = ? WHERE id = ?",
                    list(zip(s.loc[m, "quantidade"].astype(float), s.loc[m, "id"].astype(int))))
    con.commit()
    return int(m.sum())


def padronizar_cadastro(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    out = pd.DataFrame({"item": _col(df, "item").map(chave), "descricao": _col(df, "descricao").astype(str).str.strip().str.upper(),
                        "ncm": _ncm(_col(df, "ncm")), "cst": _col(df, "cst").map(chave).str.zfill(3),
                        "cclasstrib": _col(df, "cclasstrib").map(chave).str.zfill(6), "reducao_informada": _col(df, "reducao").astype(str),
                        "base_legal": _col(df, "base_legal").astype(str), "ean": _col(df, "ean").map(chave)})
    out = out[out["item"] != ""]
    dup = int(out.duplicated("item").sum())
    return out.drop_duplicates("item", keep="last"), ([f"{dup} itens duplicados no cadastro (mantida a última linha)"] if dup else [])


PADRONIZAR = {"entradas": padronizar_entradas, "saidas": padronizar_saidas, "cadastro": padronizar_cadastro}


def importar(caminhos: list[str | Path], tipo: str, con=None, substituir: bool = True, mapas: dict | None = None,
             progresso=None, doc_id: int | None = None) -> list[dict]:
    """Importa arquivos de um tipo. Devolve um resumo por arquivo/aba (linhas, mapeamento, campos faltando, avisos).

    `mapas` = {caminho: {campo: coluna}} confirmados na conferência dos documentos (painel).
    Lê e grava arquivo por arquivo (a memória de um é liberada antes do próximo); `progresso(texto)` acompanha."""
    fechar = con is None
    con = con or banco.conectar()
    if substituir:
        banco.limpar(con, tipo)
    resumo = []
    base_id = con.execute("SELECT COALESCE(MAX(id), 0) FROM saidas").fetchone()[0] if tipo == "saidas" else 0
    algum = False
    for n_arq, leituras in enumerate(iter_leituras(caminhos, tipo, mapas=mapas), 1):
        algum = algum or bool(leituras)
        base_id = _grava_leituras(con, tipo, leituras, resumo, base_id, doc_id)
        del leituras
        con.commit()
        if progresso:
            progresso(f"   {n_arq}/{len(caminhos)} arquivo(s) lido(s)")
    if not algum:
        resumo.append(dict(arquivo=", ".join(Path(c).name for c in caminhos), aba="", linhas=0,
                           situacao="ERRO – nenhuma aba com as colunas do modelo (gere a planilha modelo no Passo 1)", mapeamento={}, avisos=[]))
    con.commit()
    banco.criar_indices(con)
    banco.marcar_etapa(con, "1_importacao", "concluída", f"{tipo}: {sum(x['linhas'] for x in resumo):,} linhas".replace(",", "."))
    if fechar:
        con.close()
    return resumo


def _grava_leituras(con, tipo: str, leituras: list[ResultadoLeitura], resumo: list, base_id: int, doc_id: int | None = None) -> int:
    """Padroniza e grava as abas de um arquivo; devolve o último id de Saídas usado."""
    validas = {r.arquivo for r in leituras if not r.faltando}
    for r in leituras:
        if r.faltando:
            # outra aba do mesmo arquivo foi importada: esta é de outro tipo (ex.: aba de Saídas num arquivo de Entradas)
            sit = "IGNORADA – aba de outro tipo" if r.arquivo in validas else "ERRO – faltam colunas obrigatórias: " + ", ".join(r.faltando)
            resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=0, situacao=sit, mapeamento=r.mapeamento, avisos=[]))
            continue
        df, av = PADRONIZAR[tipo](r.dados)
        av = list(r.avisos) + av
        if "loja" in df and (r.mapeamento or {}).get("loja"):
            df["loja"], tirou = tira_dac_loja(df["loja"], r.mapeamento["loja"])
            if tirou:
                av.append("Código da loja com dígito verificador (RMS): dígito retirado – ex.: 19 vira loja 1")
        mes_nome = mes_unico_pelo_nome(r.aba, Path(r.arquivo).name)
        if mes_nome and "periodo" in df:
            ruins = df["periodo"].isin(["", "INVALIDO"])
            if ruins.any():
                df.loc[ruins, "periodo"] = mes_nome
                av.append(f"{int(ruins.sum()):,} linhas sem data reconhecida: período pelo nome do arquivo ({mes_nome})".replace(",", "."))
        if tipo == "saidas":
            df, n_rat = ratear_quantidade_repetida(df)
            if n_rat:
                av.append(f"{n_rat:,} linhas com a quantidade total da loja repetida em cada CFOP: quantidade rateada pela receita".replace(",", "."))
            df, n_un = corrigir_unidade_quantidade(df)
            if n_un:
                av.append(f"{n_un:,} linhas com preço unitário 5x fora do preço típico do item no mês (quantidade em outra unidade): "
                          "quantidade refeita pelo preço típico".replace(",", "."))
            df.insert(0, "id", np.arange(base_id + 1, base_id + 1 + len(df))); base_id += len(df)
        if tipo == "cadastro":
            con.execute("DELETE FROM cadastro WHERE item IN (SELECT value FROM json_each(?))", (json.dumps(df["item"].tolist()),))
        else:
            df["arquivo"] = Path(r.arquivo).name
        if doc_id is not None:
            df["doc_id"] = doc_id
        banco.gravar(con, tipo, df)
        con.execute("INSERT INTO importacoes(tipo, origem, arquivo, linhas, mapeamento, avisos) VALUES (?,?,?,?,?,?)",
                    (tipo, r.aba, Path(r.arquivo).name, len(df), json.dumps(r.mapeamento, ensure_ascii=False), json.dumps(av, ensure_ascii=False)))
        resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=len(df), situacao="OK", mapeamento=r.mapeamento, avisos=av))
    return base_id


def atualizar_lojas_uf(con) -> dict[str, str]:
    """UF de cada loja (estabelecimento da empresa), gravada na tabela lojas_uf do banco de dados.

    A UF que vem nas planilhas é a do PARTICIPANTE: nas Entradas, a do fornecedor; nas Saídas (ex.: FISC_EST do RMS), a do cliente.
    Nas operações INTERNAS ela coincide com a da loja: compras com CFOP 1xxx e vendas com CFOP 5xxx. A UF da loja é a mais
    frequente nessas operações. UF informada pelo usuário no painel (origem 'informada') prevalece e não é recalculada.
    """
    # nas Saídas, só os documentos com coluna de UF no arquivo (a UF das demais linhas é preenchida aqui mesmo, não vem do arquivo)
    docs_uf = ""
    if banco.existe(con, "documentos"):
        ids = [i for i, m in con.execute("SELECT doc_id, mapeamento FROM documentos WHERE tipo = 'saidas'").fetchall()
               if (json.loads(m or "{}").get("uf") or "").strip()]
        docs_uf = f" AND doc_id IN ({','.join(str(int(i)) for i in ids) or 'NULL'})"
    d = pd.read_sql_query(f"""
        SELECT loja, uf, SUM(n) AS n FROM (
            SELECT loja, uf, COUNT(*) AS n FROM entradas WHERE substr(cfop, 1, 1) = '1' AND COALESCE(uf, '') <> '' GROUP BY loja, uf
            UNION ALL
            SELECT loja, uf, COUNT(*) FROM saidas WHERE substr(cfop, 1, 1) = '5' AND COALESCE(uf, '') <> ''{docs_uf} GROUP BY loja, uf)
        GROUP BY loja, uf""", con)
    agora = datetime.now().isoformat(timespec="seconds")
    if len(d):
        d["uf"] = d["uf"].str.strip().str.upper()
        der = d.sort_values("n", ascending=False).drop_duplicates("loja")
        con.execute("DELETE FROM lojas_uf WHERE origem <> 'informada'")
        con.executemany("INSERT OR IGNORE INTO lojas_uf(loja, uf, origem, atualizado_em) VALUES (?, ?, 'operações internas', ?)",
                        [(r.loja, r.uf, agora) for r in der.itertuples()])
    con.commit()
    return dict(con.execute("SELECT loja, uf FROM lojas_uf WHERE COALESCE(uf, '') <> ''").fetchall())


def completar_uf(con, uf_padrao: str = "") -> int:
    """Todas as Saídas passam a ter a UF da LOJA que vendeu (lojas_uf; sem ela, o parâmetro uf_padrao; sem ele, fica em branco).

    Substitui a UF que veio no arquivo, que é a do cliente. Devolve as linhas alteradas.
    """
    atualizar_lojas_uf(con)
    padrao = (uf_padrao or "").strip().upper()
    nova = "COALESCE((SELECT u.uf FROM lojas_uf u WHERE u.loja = saidas.loja AND COALESCE(u.uf, '') <> ''), ?)"
    cur = con.execute(f"UPDATE saidas SET uf = {nova} WHERE COALESCE(uf, '') <> {nova}", (padrao, padrao))
    con.commit()
    return cur.rowcount


def _mes_num(p: str) -> int:
    return int(p[:4]) * 12 + int(p[5:7]) - 1


def _mes_txt(n: int) -> str:
    return f"{n // 12:04d}-{n % 12 + 1:02d}"


def conferir_base(con) -> list[str]:
    """Conferências entre as planilhas importadas (depois de importar os três tipos). Devolve avisos em texto."""
    av = []
    ls = {r[0] for r in con.execute("SELECT DISTINCT loja FROM saidas")}
    le = {r[0] for r in con.execute("SELECT DISTINCT loja FROM entradas")}
    if ls and le:
        sem = ls - le
        if len(sem) == len(ls):
            av.append("NENHUMA loja das Saídas aparece nas Entradas – confira se as duas planilhas usam o mesmo identificador (Loja ou CNPJ). "
                      "O custo será calculado só pela média do item na empresa.")
        elif sem:
            av.append(f"{len(sem)} de {len(ls)} lojas das Saídas sem compras próprias nas Entradas (custo pela média da empresa): "
                      + ", ".join(sorted(sem)[:8]) + ("…" if len(sem) > 8 else ""))
    ms = sorted(r[0] for r in con.execute("SELECT DISTINCT periodo FROM saidas WHERE periodo NOT IN ('', 'INVALIDO')"))
    me = sorted(r[0] for r in con.execute("SELECT DISTINCT periodo FROM entradas WHERE periodo NOT IN ('', 'INVALIDO')"))
    if ms:
        faltam = [_mes_txt(m) for m in range(_mes_num(ms[0]), _mes_num(ms[-1]) + 1) if _mes_txt(m) not in ms]
        if faltam:
            av.append(f"Meses sem vendas dentro do período {ms[0]} a {ms[-1]}: {', '.join(faltam)}")
    if ms and me:
        if me[-1] < ms[0]:
            av.append(f"As compras ({me[0]} a {me[-1]}) terminam antes do início das vendas ({ms[0]}) – custo pode estar defasado.")
        elif me[0] >= ms[0]:
            av.append(f"As compras começam em {me[0]}, no mesmo mês ou depois do início das vendas ({ms[0]}) – "
                      "parte do estoque vendido pode ter sido comprada antes (recomenda-se trazer de 6 a 12 meses de compras anteriores).")
    elif ms and not me:
        av.append("Entradas sem Data de Entrada: não é possível conferir se as compras cobrem o período das vendas.")
    dup = con.execute("""SELECT COUNT(*) FROM (SELECT periodo, loja, item, cfop, quantidade, receita_bruta, COUNT(DISTINCT arquivo) n
                         FROM saidas GROUP BY 1, 2, 3, 4, 5, 6 HAVING n > 1)""").fetchone()[0]
    if dup:
        av.append(f"{dup} linhas de venda repetidas em arquivos diferentes (mesmo período, loja, item, CFOP, quantidade e valor) – "
                  "possível importação em dobro.")
    return av
