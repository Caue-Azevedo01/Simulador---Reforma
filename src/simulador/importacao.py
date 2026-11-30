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
    """NCM só com dígitos, 8 posições (7 dígitos = zero à esquerda perdido no Excel). Vazia continua vazia (vira NCM inválida)."""
    d = s.map(lambda v: "" if v is None or (isinstance(v, float) and np.isnan(v)) else str(v))
    d = d.str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
    return d.where(d == "", d.str.zfill(8).str[:8])


def _texto(s: pd.Series) -> pd.Series:
    """Texto em maiúsculas, sem 'NAN'/'NONE' das células vazias."""
    t = s.map(lambda v: "" if v is None or (isinstance(v, float) and np.isnan(v)) else str(v)).str.strip()
    return t.where(~t.str.upper().isin(["NAN", "NONE", "<NA>", "NAT"]), "").str.upper()


def _uf(s: pd.Series) -> pd.Series:
    return _texto(s).str[:2]


def _cst(s: pd.Series) -> pd.Series:
    """CST de PIS/COFINS com 2 dígitos ('4' e '04' viram '04'; '50' fica '50')."""
    return s.map(chave).map(lambda c: c.zfill(2) if c.isdigit() else c)


def _param(cfg, chave_: str, padrao: str = "") -> str:
    if cfg is None:
        return padrao
    return str(cfg.gerais().get(chave_, padrao) or padrao).strip()


def _ligado(cfg, chave_: str) -> bool:
    return _param(cfg, chave_, "0") in ("1", "1.0", "1,0", "SIM", "sim")


def corrige_unidade(cfg) -> bool:
    """Parâmetro corrigir_unidade_quantidade; vazio = segue ratear_quantidade_repetida (que antes ligava as duas correções)."""
    return _ligado(cfg, "corrigir_unidade_quantidade") if _param(cfg, "corrigir_unidade_quantidade") else _ligado(cfg, "ratear_quantidade_repetida")


def _mes_ok(m) -> bool:
    return 1 <= int(m) <= 12


def _um_periodo(v, data_7_digitos: bool = False) -> str:
    """Data ou competência -> 'AAAA-MM'. `data_7_digitos`: aceita a data de 7 dígitos do ERP RMS (século + AAMMDD: 1250101 =
    01/01/2025) – parâmetro data_7_digitos_rms; desligado, esse formato é inválido."""
    if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() in ("", "nan", "NaT", "None"):
        return ""
    if hasattr(v, "year") and hasattr(v, "month"):
        return f"{v.year:04d}-{v.month:02d}"
    t = str(v).strip().upper()
    t = re.sub(r"\.0$", "", t)
    if data_7_digitos:
        m = re.match(r"^([01])(\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$", t)   # 1250101 = 01/01/2025 (século + AAMMDD)
        if m:
            return f"{1900 + 100 * int(m[1]) + int(m[2]):04d}-{m[3]}"
    m = re.match(r"^(\d{4})[-/.](\d{1,2})(?:$|[-/.\sT])", t)        # 2025-12 | 2025-12-01 | 2025-12-01 00:00:00
    if m:
        return f"{int(m[1]):04d}-{int(m[2]):02d}" if _mes_ok(m[2]) else "INVALIDO"
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", t)      # 01/12/2025
    if m:
        return f"{int(m[3]):04d}-{int(m[2]):02d}" if _mes_ok(m[2]) and 1 <= int(m[1]) <= 31 else "INVALIDO"
    m = re.match(r"^(\d{1,2})[-/.](\d{4})$", t)                    # 12/2025
    if m:
        return f"{int(m[2]):04d}-{int(m[1]):02d}" if _mes_ok(m[1]) else "INVALIDO"
    m = re.match(r"^((?:19|20)\d{2})(0[1-9]|1[0-2])(\d{2})?$", t)    # 202512 | 20251201 (ano 1900–2099; NCM não vira data)
    if m:
        return f"{m[1]}-{m[2]}"
    m = re.match(r"^(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])((?:19|20)\d{2})$", t)   # 01122025 (DDMMAAAA – ECD, SPED)
    if m:
        return f"{m[3]}-{m[2]}"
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


def periodo(s: pd.Series, data_7_digitos: bool = False) -> pd.Series:
    """Normaliza datas e competências para 'AAAA-MM' (vazio se não informado; 'INVALIDO' se não reconhecido ou mês fora de 1–12)."""
    return s.map(lambda v: _um_periodo(v, data_7_digitos))


def _loja(df: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """Chave da loja: coluna Loja; se a planilha não tiver Loja, o CNPJ (só dígitos, 14 posições)."""
    cnpj = _col(df, "cnpj").astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
    cnpj = cnpj.where(cnpj == "", cnpj.str.zfill(14))
    loja = _col(df, "loja").map(chave) if "loja" in df.columns else cnpj
    return loja, cnpj


def dac_rms(base: str) -> str:
    """Dígito verificador (módulo 11, pesos 2, 3, 4… da direita para a esquerda; resto 10/11 vira 0) usado no código de loja de
    alguns ERPs (ex.: RMS). Ex.: loja 1 -> 9 (código 19), 2 -> 7 (27), 12 -> 4 (124), 31 -> 0 (310)."""
    soma = sum(int(d) * p for d, p in zip(reversed(base), range(2, 2 + len(base))))
    r = 11 - soma % 11
    return "0" if r >= 10 else str(r)


def tira_dac_loja(loja: pd.Series, cabecalho: str = "") -> tuple[pd.Series, bool]:
    """Retira o dígito verificador da loja quando a coluna inteira usa o código com DAC (ex.: ERP RMS). Só roda com o parâmetro
    loja_digito_verificador = 1 (ver _grava_leituras).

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


def padronizar_entradas(df: pd.DataFrame, cfg=None, data_7_digitos: bool = False) -> tuple[pd.DataFrame, list[str]]:
    avisos = []
    loja, cnpj = _loja(df)
    if "pis_cofins" in df.columns and "pis" not in df.columns and "cofins" not in df.columns:   # PIS + COFINS numa coluna só
        pc = numero(df["pis_cofins"])
        avisos.append("PIS/COFINS da compra pela coluna de total (PIS + COFINS)")
    else:
        pc = numero(_col(df, "pis")) + numero(_col(df, "cofins"))
    if "cst_cofins" in df.columns:
        cst = _cst(df["cst_cofins"])
    else:                            # sem coluna de CST: o padrão do projeto (parâmetro cst_pis_cofins_padrao_entradas)
        padrao = _param(cfg, "cst_pis_cofins_padrao_entradas")
        cst = pd.Series(chave(padrao).zfill(2) if padrao else "", index=df.index, dtype=object)
        if padrao:
            avisos.append(f"Sem coluna de CST PIS/COFINS: todas as linhas com o CST {cst.iloc[0] if len(cst) else padrao} "
                          "(parâmetro cst_pis_cofins_padrao_entradas)")
    out = pd.DataFrame({"loja": loja, "cnpj": cnpj, "periodo": periodo(_col(df, "periodo"), data_7_digitos), "item": _col(df, "item").map(chave),
                        "descricao": _texto(_col(df, "descricao")),
                        "cfop": _col(df, "cfop").map(chave), "cst_cofins": cst,
                        "quantidade": numero(_col(df, "quantidade")), "vl_liquido": numero(_col(df, "vl_liquido")),
                        "icms": numero(_col(df, "icms")), "ipi": numero(_col(df, "ipi")),
                        "pis_cofins": pc,
                        "uf": _uf(_col(df, "uf")),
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


def padronizar_saidas(df: pd.DataFrame, cfg=None, data_7_digitos: bool = False) -> tuple[pd.DataFrame, list[str]]:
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
    out = pd.DataFrame({"loja": loja, "cnpj": cnpj, "periodo": periodo(_col(df, "periodo"), data_7_digitos),
                        "uf": _uf(_col(df, "uf")),
                        "item": _col(df, "item").map(chave), "descricao": _texto(_col(df, "descricao")),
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
    if fora.any():   # relatório fiscal com entradas e saídas juntas (livro fiscal do ERP): só as saídas entram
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
    """Planilha agregada por loja × item × CFOP que repete a quantidade TOTAL da loja em cada linha de CFOP (extração de alguns ERPs:
    1.926 un. no 5405 com R$ 4.777 e de novo 1.926 un. no 5102 com R$ 5,18): rateia a quantidade pela receita de cada linha.
    Só roda com o parâmetro ratear_quantidade_repetida = 1.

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
    """Quantidade numa unidade diferente da usual do item (ex.: NF-e com 862.400 "unidades" de um pacote de R$ 2,45 a R$ 0,07 cada):
    quando o preço unitário da linha fica `fator` vezes abaixo ou acima do preço típico do item no mês (mediana das linhas, com pelo
    menos `min_linhas`), a quantidade é refeita pela receita ÷ preço típico. Só roda com o parâmetro corrigir_unidade_quantidade = 1."""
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


def corrigir_quantidade_repetida(con, ratear: bool = True, unidade: bool = True) -> int:
    """Corrige a quantidade das Saídas já importadas (dados.db): 1) `ratear`: quantidade total repetida em cada CFOP (rateio pela
    receita, arquivo por arquivo); 2) `unidade`: quantidade em outra unidade (pelo preço típico do item no mês, em todas as Saídas).
    A quantidade original fica em `quantidade_original`; a cada execução a correção é refeita a partir dela (as regras podem mudar).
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
    if ratear:
        partes = [ratear_quantidade_repetida(x)[0] for _, x in s.groupby("arquivo", sort=False)]
        s = pd.concat(partes).loc[s.index] if partes else s
    if unidade:
        s, _ = corrigir_unidade_quantidade(s)
    m = (s["quantidade"] - q0).abs() > 1e-9
    con.executemany("UPDATE saidas SET quantidade_original = quantidade, quantidade = ? WHERE id = ?",
                    list(zip(s.loc[m, "quantidade"].astype(float), s.loc[m, "id"].astype(int))))
    con.commit()
    return int(m.sum())


def padronizar_cadastro(df: pd.DataFrame, cfg=None, data_7_digitos: bool = False) -> tuple[pd.DataFrame, list[str]]:
    out = pd.DataFrame({"item": _col(df, "item").map(chave), "descricao": _texto(_col(df, "descricao")),
                        "ncm": _ncm(_col(df, "ncm")), "cst": _col(df, "cst").map(chave).str.zfill(3),
                        "cclasstrib": _col(df, "cclasstrib").map(chave).str.zfill(6), "reducao_informada": _col(df, "reducao").astype(str),
                        "base_legal": _col(df, "base_legal").astype(str), "ean": _col(df, "ean").map(chave)})
    out = out[out["item"] != ""]
    dup = int(out.duplicated("item").sum())
    return out.drop_duplicates("item", keep="last"), ([f"{dup} itens duplicados no cadastro (mantida a última linha)"] if dup else [])


PADRONIZAR = {"entradas": padronizar_entradas, "saidas": padronizar_saidas, "cadastro": padronizar_cadastro}


def importar(caminhos: list[str | Path], tipo: str, con=None, substituir: bool = True, mapas: dict | None = None,
             progresso=None, doc_id: int | None = None, cfg=None) -> list[dict]:
    """Importa arquivos de um tipo. Devolve um resumo por arquivo/aba (linhas, mapeamento, campos faltando, avisos).

    `mapas` = {caminho: {campo: coluna}} confirmados na conferência dos documentos (painel).
    `cfg` = configuração do projeto (Configuracao(projeto=pasta)): layouts e parâmetros do cliente (ajustes de ERP específicos,
    ver loja_digito_verificador, data_7_digitos_rms, ratear_quantidade_repetida, corrigir_unidade_quantidade).
    Lê e grava arquivo por arquivo (a memória de um é liberada antes do próximo); `progresso(texto)` acompanha."""
    fechar = con is None
    con = con or banco.conectar()
    if substituir:
        banco.limpar(con, tipo)
    resumo = []
    algum = False
    for n_arq, leituras in enumerate(iter_leituras(caminhos, tipo, mapas=mapas, cfg=cfg), 1):
        algum = algum or bool(leituras)
        _grava_leituras(con, tipo, leituras, resumo, doc_id, cfg)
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


def _grava_leituras(con, tipo: str, leituras: list[ResultadoLeitura], resumo: list, doc_id: int | None = None, cfg=None) -> None:
    """Padroniza e grava as abas de um arquivo. O id das Saídas é atribuído pelo SQLite (INTEGER PRIMARY KEY)."""
    validas = {r.arquivo for r in leituras if not r.faltando}
    data7 = _ligado(cfg, "data_7_digitos_rms")
    for r in leituras:
        if r.faltando:
            # outra aba do mesmo arquivo foi importada: esta é de outro tipo (ex.: aba de Saídas num arquivo de Entradas)
            sit = "IGNORADA – aba de outro tipo" if r.arquivo in validas else "ERRO – faltam colunas obrigatórias: " + ", ".join(r.faltando)
            resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=0, situacao=sit, mapeamento=r.mapeamento, avisos=[]))
            continue
        df, av = PADRONIZAR[tipo](r.dados, cfg, data7)
        av = list(r.avisos) + av
        if "loja" in df and (r.mapeamento or {}).get("loja"):
            novo, tirou = tira_dac_loja(df["loja"], r.mapeamento["loja"])
            if tirou and _ligado(cfg, "loja_digito_verificador"):
                n_alt = int((novo.astype(str) != df["loja"].astype(str)).sum())
                df["loja"] = novo
                av.append(f"Código da loja com dígito verificador (módulo 11): dígito retirado em {n_alt:,} linhas – ex.: 19 vira loja 1 "
                          "(parâmetro loja_digito_verificador)".replace(",", "."))
            elif tirou:
                av.append("Os códigos de loja parecem ter dígito verificador (módulo 11, ex.: 19 = loja 1): mantidos como vieram – se as "
                          "lojas não casarem com as Entradas, ligue o parâmetro loja_digito_verificador na config do projeto e importe de novo")
        mes_nome = mes_unico_pelo_nome(r.aba, Path(r.arquivo).name)
        if mes_nome and "periodo" in df:
            ruins = df["periodo"].isin(["", "INVALIDO"])
            if ruins.any():
                df.loc[ruins, "periodo"] = mes_nome
                av.append(f"{int(ruins.sum()):,} linhas sem data reconhecida: período pelo nome do arquivo ({mes_nome})".replace(",", "."))
        if tipo == "saidas":
            if _ligado(cfg, "ratear_quantidade_repetida"):
                df, n_rat = ratear_quantidade_repetida(df)
                if n_rat:
                    av.append(f"{n_rat:,} linhas com a quantidade total da loja repetida em cada CFOP: quantidade rateada pela receita "
                              "(parâmetro ratear_quantidade_repetida)".replace(",", "."))
            if corrige_unidade(cfg):
                df, n_un = corrigir_unidade_quantidade(df)
                if n_un:
                    av.append(f"{n_un:,} linhas com preço unitário 5x fora do preço típico do item no mês (quantidade em outra unidade): "
                              "quantidade refeita pelo preço típico (parâmetro corrigir_unidade_quantidade)".replace(",", "."))
        if tipo == "cadastro":
            # o mesmo item em outra importação sem documento é substituído; o de outro documento fica (a view usa o mais recente)
            if doc_id is None:
                con.execute("DELETE FROM cadastro WHERE doc_id IS NULL AND item IN (SELECT value FROM json_each(?))",
                            (json.dumps(df["item"].tolist()),))
        else:
            df["arquivo"] = Path(r.arquivo).name
        if doc_id is not None:
            df["doc_id"] = doc_id
        banco.gravar(con, tipo, df)
        con.execute("INSERT INTO importacoes(tipo, origem, arquivo, linhas, mapeamento, avisos) VALUES (?,?,?,?,?,?)",
                    (tipo, r.aba, Path(r.arquivo).name, len(df), json.dumps(r.mapeamento, ensure_ascii=False), json.dumps(av, ensure_ascii=False)))
        resumo.append(dict(arquivo=Path(r.arquivo).name, aba=r.aba, linhas=len(df), situacao="OK", mapeamento=r.mapeamento, avisos=av))


def atualizar_lojas_uf(con) -> dict[str, str]:
    """UF de cada loja (estabelecimento da empresa), gravada na tabela lojas_uf do banco de dados.

    A UF que vem nas planilhas é a do PARTICIPANTE: nas Entradas, a do fornecedor; nas Saídas (ex.: coluna FISC_EST), a do cliente.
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
