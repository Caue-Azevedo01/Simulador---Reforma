"""PASSO 3 – Processar resultado: custo → margem atual → projeção 2025–2033 → agregações → DRE.

Motor linha a linha, 100% vetorizado em NumPy (todas as linhas de um ano são calculadas de uma vez; ~0,1 s por ano para
500 mil linhas). As fórmulas são exatamente as do "tabelão" (docs/03_premissas_e_formulas.md, item 10):

  aCBS = CBS(a)·(1−red)·(1−teste)        aIBS = IBS(a)·(1−red)·(1−teste)
  ICMSd = ICMS_venda·fator(a)            PCd = PISCOFINS_venda·pc(a)          IPIs = IPI_venda·ipi(a)
  Vliq  = (RB − ICMSd − PCd − IPIs) ÷ (1 + aCBS + aIBS)                       (preço ao consumidor constante)
  custo = custo_líquido + PIS/COFINS sem crédito                                (constante em todos os anos)
  IS    = custo_líquido · alíquota_IS · is(a)          IPIc = IPI_compra·ipi(a)  CMV = custo + IPIc + IS
  ICMSc = ICMS_compra·fator(a)   PCc = PISCOFINS_crédito·pc(a)   CBSc = (custo+IS)·aCBS   IBSc = (custo+IS)·aIBS
  Recolher = (ICMSd−ICMSc) + (PCd−PCc) + (Vliq·aCBS−CBSc) + (Vliq·aIBS−IBSc) + IPIs
  Lucro bruto = Vliq − CMV
"""
from __future__ import annotations

import gc
import time
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .config import PASTA_DADOS, Configuracao
from .custo import calcular_custos

SOMAS = ["receita_bruta", "icms_debito", "pis_cofins_debito", "ipi_debito", "cbs_debito", "ibs_debito", "receita_liquida", "custo_compra", "ipi_custo",
         "imposto_seletivo", "cmv", "icms_credito", "pis_cofins_credito", "cbs_credito", "ibs_credito", "tributo_recolher", "lucro_bruto",
         "receita_req_preco", "receita_req_margem", "cbs_ibs_teste"]


COLS_VENDA = """s.id, s.loja, s.periodo, s.uf, s.item, s.descricao, s.ncm AS ncm_venda, s.quantidade, s.receita_bruta AS rb, s.icms AS di,
               s.ipi AS dp, s.pis_cofins AS dpc, s.valor_liquido AS rl, c.status_custo, c.com_custo, c.cliq, c.ci, c.ipi, c.pcnc, c.cpc"""
COLS_BENEFICIO = {"ncm": "ncm", "capitulo": "capitulo", "cclasstrib_final": "cclasstrib", "grupo": "grupo", "reducao_final": "red",
                  "categoria_is": "categoria_is", "aliquota_is": "aliquota_is", "situacao": "situacao", "base_is": "base_is",
                  "perc_base_is": "perc_base_is", "is_especifica": "is_especifica"}
# maços (vintenas) por unidade vendida, pela descrição: "PCT 10", "C/10", "CX 10", "PACOTE 10", "CARTEIRA 10"…; sem indicação, 1 maço
RX_MACOS = r"\b(?:C/|CX\.?|CAIXA|PCT|PACOTE|PAC|PC|CART(?:EIRA|UCHO)?)\s*0?(\d{1,2})\b"


def macos_por_unidade(descricao: pd.Series) -> pd.Series:
    """Vintenas (maços de 20 cigarros) por unidade vendida. 20 não conta (é o número de cigarros do maço)."""
    n = pd.to_numeric(descricao.fillna("").astype(str).str.upper().str.extract(RX_MACOS, expand=False), errors="coerce")
    return n.where((n >= 2) & (n < 20), 1.0).fillna(1.0)


def montar_base(con, cfg: Configuracao, so_com_custo: bool = False) -> pd.DataFrame:
    calcular_custos(con, cfg)
    gc.collect()                                   # o custo deixa muita memória livre para trás: devolve antes da base
    ben = ", ".join(f"b.{c} AS {a}" if c != a else f"b.{c}" for c, a in COLS_BENEFICIO.items())
    filtro = " WHERE c.com_custo = 1" if so_com_custo else ""    # filtra no banco (sem copiar a base inteira na memória)
    b = banco.ler(con, f"SELECT {COLS_VENDA}, {ben} FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id "
                       f"LEFT JOIN beneficios b ON b.item = s.item{filtro}")
    return _prepara_base(b)


def _prepara_base(b: pd.DataFrame) -> pd.DataFrame:
    if b["grupo"].isna().any():
        raise RuntimeError("Há itens sem benefício processado. Execute o Passo 2 (Processar benefícios) antes do Passo 3.")
    b["ncm"] = b["ncm"].where(b["ncm"].fillna("") != "", b["ncm_venda"])
    b["capitulo"] = b["ncm"].fillna("").str[:2]
    b["categoria_is"] = b["categoria_is"].fillna(""); b["aliquota_is"] = b["aliquota_is"].fillna(0.0)
    for c, v in (("base_is", "custo"), ("perc_base_is", 1.0), ("is_especifica", 0.0)):
        b[c] = b[c].fillna(v) if c in b else v
    b["vintenas"] = 0.0                               # parcela específica do IS (cigarros): R$ por vintena
    esp = b["is_especifica"].to_numpy(float) > 0
    if esp.any():
        b.loc[esp, "vintenas"] = b.loc[esp, "quantidade"].fillna(0).to_numpy(float) * macos_por_unidade(b.loc[esp, "descricao"]).to_numpy()
    p = b["periodo"].fillna("").astype(str)          # mês da venda (1–12); sem mês válido = 13 (o ano todo)
    b["mes_venda"] = pd.to_numeric(p.str[5:7].where(p.str.fullmatch(r"\d{4}-\d{2}"), "13"), errors="coerce").fillna(13).astype("int8")
    return b


def calcular_ano(b: pd.DataFrame, p: pd.Series) -> dict[str, np.ndarray]:
    red = b["red"].to_numpy(float); rb = b["rb"].to_numpy(float)
    teste = p["teste_compensavel"]; f = p["fator_icms"]; pc = p["pis_cofins_vigente"]; ip = p["ipi_vigente"]; isf = p["is_vigente"]
    inicio = int(p.get("is_mes_inicio", 1) or 1)
    if isf and inicio > 1 and "mes_venda" in b:      # IS começa no meio do ano (2027: fevereiro); antes, o IPI dos produtos do IS continua
        antes = b["mes_venda"].to_numpy() < inicio
        isf = np.where(antes, 0.0, isf)
        ip = np.where(antes & (b["aliquota_is"].to_numpy(float) > 0), 1.0, ip)
    ac = p["cbs"] * (1 - red) * (1 - teste); ai = p["ibs"] * (1 - red) * (1 - teste)
    di, dpc, dp = b["di"].to_numpy(float), b["dpc"].to_numpy(float), b["dp"].to_numpy(float)
    icmsd, pcd, ipis = di * f, dpc * pc, dp * ip
    V = (rb - icmsd - pcd - ipis) / (1 + ac + ai)
    cliq, pcnc = b["cliq"].to_numpy(float), b["pcnc"].to_numpy(float)
    custo = cliq + pcnc
    # IS: ad valorem sobre o custo de compra ou, nos cigarros, sobre o valor de referência (15% do preço de varejo = receita da venda),
    # mais a parcela específica por vintena; isf zera os meses antes do início (2027: janeiro)
    base_is = np.where(b["base_is"].to_numpy() == "varejo", rb * b["perc_base_is"].to_numpy(float), cliq)
    isv = (base_is * b["aliquota_is"].to_numpy(float) + b["is_especifica"].to_numpy(float) * b["vintenas"].to_numpy(float)) * isf
    ipic = b["ipi"].to_numpy(float) * ip
    cmv = custo + ipic + isv
    icc, pcc = b["ci"].to_numpy(float) * f, b["cpc"].to_numpy(float) * pc
    cbsd, ibsd = V * ac, V * ai
    cbsc, ibsc = (custo + isv) * ac, (custo + isv) * ai
    rec = (icmsd - icc) + (pcd - pcc) + (cbsd - cbsc) + (ibsd - ibsc) + ipis
    lb = V - cmv
    # variação teórica de preço para preservar o lucro bruto de 2025 (ICMS "por dentro" proporcional ao preço)
    base_t = rb - dpc
    t = np.divide(di, base_t, out=np.zeros_like(di), where=base_t != 0) * f
    lb25 = b["rl"].to_numpy(float) - (cliq + pcnc + b["ipi"].to_numpy(float))
    por_dentro = np.divide(1.0, 1 - t, out=np.zeros_like(t), where=(1 - t) > 0)     # ICMS >= base (dado atípico): sem fórmula
    rb_req = np.where((1 - t) > 0, (cmv + lb25) * (por_dentro + ac + ai) + dpc * pc, rb)
    # preço para manter a MARGEM de 2025 (lucro bruto ÷ receita bruta): com D = 1/(1−t) + aCBS + aIBS, a receita líquida é (P − PIS/COFINS)/D,
    # e (P − c0)/D − CMV = m0·P  =>  P = (CMV·D + c0) / (1 − m0·D). Margem tão alta que 1 − m0·D ~ 0 (dado atípico): vale o preço do lucro.
    D = por_dentro + ac + ai
    m0 = np.divide(lb25, rb, out=np.zeros_like(rb), where=rb > 0)
    den = 1 - m0 * D
    ok = ((1 - t) > 0) & (rb > 0) & (den > 0.05)
    rb_marg = np.where(ok, (cmv * D + dpc * pc) / np.where(ok, den, 1.0), rb_req)
    return dict(receita_bruta=rb, icms_debito=icmsd, pis_cofins_debito=pcd, ipi_debito=ipis, cbs_debito=cbsd, ibs_debito=ibsd, receita_liquida=V,
                custo_compra=custo, ipi_custo=ipic, imposto_seletivo=isv, cmv=cmv, icms_credito=icc, pis_cofins_credito=pcc, cbs_credito=cbsc,
                ibs_credito=ibsc, tributo_recolher=rec, lucro_bruto=lb, receita_req_preco=rb_req, receita_req_margem=rb_marg,
                cbs_ibs_teste=(p["cbs"] + p["ibs"]) * (1 - red) * teste * V, aliq_cbs=ac, aliq_ibs=ai)


def _agrega(b: pd.DataFrame, r: dict, ano: int, dims: dict[str, pd.Series]) -> pd.DataFrame:
    df = pd.DataFrame({k: r[k] for k in SOMAS})
    partes = []
    for dim, chave in dims.items():
        g = df.groupby(chave.values, sort=False).sum()
        g.insert(0, "linhas", pd.Series(chave.values).value_counts().reindex(g.index).values)
        g = g.reset_index().rename(columns={"index": "chave"})
        g.insert(0, "dimensao", dim); g.insert(2, "ano", ano)
        partes.append(g)
    return pd.concat(partes, ignore_index=True)


def _dimensoes(b: pd.DataFrame) -> dict[str, pd.Series]:
    return {"total": pd.Series("TOTAL", index=b.index), "grupo": b["grupo"], "capitulo": b["capitulo"], "uf": b["uf"].replace("", "N/I"),
            "categoria_is": b["categoria_is"].replace("", "Fora do IS"), "item": b["item"],
            "periodo": b["periodo"].fillna("").replace({"": "Não informado", "INVALIDO": "Não informado"})}


def _indicadores(agg: pd.DataFrame, ano_base: int) -> pd.DataFrame:
    """Margem, carga e variações, a partir das somas do agregado."""
    agg["margem_bruta"] = agg["lucro_bruto"] / agg["receita_bruta"].replace(0, np.nan)
    agg["carga_liquida"] = agg["tributo_recolher"] / agg["receita_bruta"].replace(0, np.nan)
    agg["carga_com_is"] = (agg["tributo_recolher"] + agg["imposto_seletivo"]) / agg["receita_bruta"].replace(0, np.nan)
    agg["variacao_teorica_preco"] = agg["receita_req_preco"] / agg["receita_bruta"].replace(0, np.nan) - 1
    agg["variacao_preco_margem"] = agg["receita_req_margem"] / agg["receita_bruta"].replace(0, np.nan) - 1   # p/ manter a margem do ano-base
    base25 = agg[agg["ano"] == ano_base].set_index(["dimensao", "chave"])["lucro_bruto"]
    agg["variacao_lucro_vs_base"] = agg["lucro_bruto"] - pd.MultiIndex.from_frame(agg[["dimensao", "chave"]]).map(base25).values
    return agg


def processar_resultado(con=None, cfg: Configuracao | None = None, progresso=None) -> dict:
    t0 = time.time()
    fechar = con is None
    con = con or banco.conectar(); cfg = cfg or Configuracao()
    if progresso: progresso(0.05, "Calculando custo médio e cruzando com as vendas…")
    b = montar_base(con, cfg, so_com_custo=True)
    resumo_custo = banco.ler(con, """SELECT c.status_custo, COUNT(*) AS linhas, SUM(s.receita_bruta) AS receita_bruta
                                     FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id GROUP BY c.status_custo""")
    banco.gravar(con, "resumo_custo", resumo_custo, substituir=True)
    tipi = cfg.tipi()
    dims = _dimensoes(b)
    params = cfg.parametros_anos()
    partes = []
    for i, (_, p) in enumerate(params.iterrows()):
        if progresso: progresso(0.1 + 0.8 * i / len(params), f"Projetando {int(p['ano'])}…")
        partes.append(_agrega(b, calcular_ano(b, p), int(p["ano"]), dims))
        gc.collect()
    agg = pd.concat(partes, ignore_index=True)
    agg = _indicadores(agg, int(params["ano"].min()))
    desc_item = b.drop_duplicates("item").set_index("item")["descricao"]
    agg["descricao"] = np.where(agg["dimensao"] == "capitulo", agg["chave"].map(tipi), np.where(agg["dimensao"] == "item", agg["chave"].map(desc_item), ""))
    banco.gravar(con, "resultado_agregado", agg, substituir=True)
    validos = b["periodo"].fillna("")
    validos = validos[~validos.isin(["", "INVALIDO"])]
    meses = int(validos.nunique()) or 1
    fator = fator_dre(cfg, meses)
    dre = montar_dre(agg[agg["dimensao"] == "total"], fator)
    banco.gravar(con, "base_info", pd.DataFrame([dict(meses=meses, periodo_inicial=validos.min() if len(validos) else "",
                                                       periodo_final=validos.max() if len(validos) else "", fator_dre=fator)]), substituir=True)
    banco.gravar(con, "dre", dre, substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_res_dim ON resultado_agregado(dimensao, ano)")
    banco.marcar_etapa(con, "3_resultado", "concluída", f"{len(b):,} linhas com custo × {len(params)} anos em {time.time() - t0:,.1f} s".replace(",", "."))
    if progresso: progresso(1.0, "Concluído")
    if fechar:
        con.close()
    return dict(linhas=len(b), anos=len(params), segundos=time.time() - t0)


def atualizar_itens(con, cfg: Configuracao, antes: pd.DataFrame, depois: pd.DataFrame, itens: list[str], progresso=None) -> dict:
    """Recalcula o resultado só dos itens cujo enquadramento mudou (revisão do usuário), sem refazer o custo nem a base toda.

    O agregado é somável: tira-se a contribuição das vendas desses itens com o enquadramento anterior (`antes`, tabela beneficios
    antiga) e soma-se a do novo (`depois`). Custo, meses e demais itens ficam como estavam.
    """
    t0 = time.time()
    if not itens:
        return dict(itens=0, linhas=0, segundos=0.0)
    con.execute("DROP TABLE IF EXISTS temp.itens_revisao")
    con.execute("CREATE TEMP TABLE itens_revisao (item TEXT PRIMARY KEY)")
    con.executemany("INSERT OR IGNORE INTO temp.itens_revisao VALUES (?)", [(str(i),) for i in itens])
    origem = "saidas_todas" if banco.existe(con, "saidas_todas") else "saidas"     # inclui os itens excluídos (para tirar a contribuição)
    vendas = banco.ler(con, f"""SELECT {COLS_VENDA} FROM {origem} s JOIN custos_saidas c ON c.saida_id = s.id
                                WHERE s.item IN (SELECT item FROM temp.itens_revisao) AND c.com_custo = 1""")
    params = cfg.parametros_anos()
    somas = ["linhas"] + SOMAS
    agg = banco.ler(con, "SELECT * FROM resultado_agregado")
    if any(c not in agg.columns for c in somas):
        raise RuntimeError("o resultado é de uma versão anterior do simulador – clique em Processar para refazê-lo.")
    partes = [agg[["dimensao", "chave", "ano"] + somas]]
    for k, (sinal, ben) in enumerate(((-1, antes), (1, depois))):
        cols = ben[["item"] + list(COLS_BENEFICIO)].drop_duplicates("item").rename(columns=COLS_BENEFICIO)
        b = _prepara_base(vendas.merge(cols, on="item", how="inner"))     # item excluído: sem linha em `depois`, não soma nada
        dims = _dimensoes(b)
        for i, (_, p) in enumerate(params.iterrows()):
            if progresso: progresso(0.1 + 0.4 * k + 0.4 * i / len(params), f"Recalculando {int(p['ano'])}…")
            g = _agrega(b, calcular_ano(b, p), int(p["ano"]), dims)
            g[somas] = g[somas] * sinal
            partes.append(g)
    novo = pd.concat(partes, ignore_index=True).groupby(["dimensao", "chave", "ano"], sort=False)[somas].sum().reset_index()
    novo = novo[novo["linhas"].round() > 0].copy()          # grupo que ficou sem vendas sai do agregado
    novo["linhas"] = novo["linhas"].round().astype(int)
    novo = _indicadores(novo, int(params["ano"].min()))
    desc = agg.drop_duplicates(["dimensao", "chave"]).set_index(["dimensao", "chave"])["descricao"]
    novo["descricao"] = pd.MultiIndex.from_frame(novo[["dimensao", "chave"]]).map(desc).values
    tipi = novo["chave"].map(cfg.tipi())
    novo["descricao"] = novo["descricao"].where(novo["descricao"].notna(), tipi.where(novo["dimensao"] == "capitulo")).fillna("")
    banco.gravar(con, "resultado_agregado", novo[agg.columns], substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_res_dim ON resultado_agregado(dimensao, ano)")
    fator = float(banco.ler(con, "SELECT fator_dre FROM base_info")["fator_dre"].iloc[0])
    banco.gravar(con, "dre", montar_dre(novo[novo["dimensao"] == "total"], fator), substituir=True)
    banco.marcar_etapa(con, "3_resultado", "concluída",
                       f"atualizado para {len(itens)} item(ns) revisado(s) ({len(vendas):,} linhas)".replace(",", "."))
    if progresso: progresso(1.0, "Concluído")
    return dict(itens=len(itens), linhas=len(vendas), segundos=time.time() - t0)


def fator_dre(cfg: Configuracao, meses: int) -> float:
    """fator_anualizacao: número (1 = valores do período importado), ANUAL (12 ÷ meses da base) ou MENSAL (1 ÷ meses = média mensal)."""
    v = str(cfg.gerais().get("fator_anualizacao", "1")).strip().upper()
    if v == "ANUAL":
        return 12 / max(meses, 1)
    if v == "MENSAL":
        return 1 / max(meses, 1)
    return cfg.gerais_num("fator_anualizacao", 1.0)


def montar_dre(tot: pd.DataFrame, fator: float = 1.0) -> pd.DataFrame:
    """DRE contábil + composição do CMV (reconciliação) + apuração fiscal (memória)."""
    t = tot.set_index("ano")
    linhas = [
        ("1. DRE (visão contábil)", None), ("Receita bruta de vendas", t["receita_bruta"]), ("(−) ICMS sobre vendas", -t["icms_debito"]),
        ("(−) PIS/COFINS sobre vendas", -t["pis_cofins_debito"]), ("(−) IPI sobre vendas", -t["ipi_debito"]), ("(−) CBS sobre vendas", -t["cbs_debito"]),
        ("(−) IBS sobre vendas", -t["ibs_debito"]), ("(=) Receita líquida", t["receita_liquida"]), ("(−) CMV – líquido de tributos recuperáveis", -t["cmv"]),
        ("(=) Lucro bruto", t["lucro_bruto"]), ("Margem bruta (% receita bruta)", t["lucro_bruto"] / t["receita_bruta"]),
        ("2. Composição do CMV (reconciliação)", None), ("Custo de compra líquido (constante)", t["custo_compra"]),
        ("(+) ICMS + PIS/COFINS recuperáveis", t["icms_credito"] + t["pis_cofins_credito"]), ("(+) CBS + IBS recuperáveis", t["cbs_credito"] + t["ibs_credito"]),
        ("(+) IPI + Imposto Seletivo – não recuperáveis", t["ipi_custo"] + t["imposto_seletivo"]),
        ("(=) Valor bruto das compras", t["custo_compra"] + t["icms_credito"] + t["pis_cofins_credito"] + t["cbs_credito"] + t["ibs_credito"] + t["ipi_custo"] + t["imposto_seletivo"]),
        ("(−) Créditos recuperáveis (ativo fiscal)", -(t["icms_credito"] + t["pis_cofins_credito"] + t["cbs_credito"] + t["ibs_credito"])), ("(=) CMV levado à DRE", t["cmv"]),
        ("Conferência CMV (deve ser zero)", t["custo_compra"] + t["ipi_custo"] + t["imposto_seletivo"] - t["cmv"]),
        ("3. Apuração fiscal (memória)", None),
        ("Débitos sobre vendas", t["icms_debito"] + t["pis_cofins_debito"] + t["ipi_debito"] + t["cbs_debito"] + t["ibs_debito"]),
        ("(−) Créditos sobre compras", -(t["icms_credito"] + t["pis_cofins_credito"] + t["cbs_credito"] + t["ibs_credito"])),
        ("(=) Tributo líquido a recolher", t["tributo_recolher"]), ("Imposto Seletivo (embutido no custo)", t["imposto_seletivo"]),
        ("Carga total c/ IS (% receita bruta)", (t["tributo_recolher"] + t["imposto_seletivo"]) / t["receita_bruta"]),
        ("Conferência apuração (deve ser zero)", t["icms_debito"] + t["pis_cofins_debito"] + t["ipi_debito"] + t["cbs_debito"] + t["ibs_debito"]
         - (t["icms_credito"] + t["pis_cofins_credito"] + t["cbs_credito"] + t["ibs_credito"]) - t["tributo_recolher"]),
    ]
    rows = []
    for ordem, (rot, s) in enumerate(linhas):
        for ano in t.index:
            v = None if s is None else float(s.loc[ano])
            if v is not None and "%" not in rot:
                v *= fator
            rows.append(dict(ordem=ordem, linha=rot, ano=int(ano), valor=v))
    return pd.DataFrame(rows)


def exportar_linhas(con, cfg: Configuracao, anos: list[int], pasta: Path | None = None) -> list[Path]:
    """Tabelão linha a linha por ano (CSV, gravado em blocos para não estourar a memória)."""
    pasta = Path(pasta or PASTA_DADOS / "saida"); pasta.mkdir(parents=True, exist_ok=True)
    b = montar_base(con, cfg, so_com_custo=True)
    params = cfg.parametros_anos().set_index("ano")
    sep, dec = cfg.separador_csv(), cfg.gerais().get("decimal_csv", ",")
    saida = []
    ident = b[["id", "loja", "uf", "item", "descricao", "ncm", "capitulo", "cclasstrib", "grupo", "red", "categoria_is", "aliquota_is", "status_custo"]]
    for ano in anos:
        r = calcular_ano(b, params.loc[ano])
        df = pd.concat([ident.reset_index(drop=True), pd.DataFrame(r)], axis=1)
        df["margem_bruta"] = df["lucro_bruto"] / df["receita_bruta"].replace(0, np.nan)
        arq = pasta / f"resultado_linhas_{ano}.csv"
        df.to_csv(arq, sep=sep, decimal=dec, index=False, encoding="utf-8-sig", chunksize=100_000, float_format="%.2f")
        saida.append(arq)
    return saida
