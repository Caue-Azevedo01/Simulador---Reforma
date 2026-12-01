"""PASSO 3 – Processar resultado: custo → margem atual → projeção 2025–2033 → agregações → DRE.

Motor linha a linha, 100% vetorizado em NumPy (todas as linhas de um ano são calculadas de uma vez; ~0,1 s por ano para
500 mil linhas). As fórmulas são exatamente as do "tabelão" (docs/03_premissas_e_formulas.md, item 10):

  aCBS = CBS(a)·(1−red)·(1−teste)        aIBS = IBS(a)·(1−red)·(1−teste)
  ICMSd = ICMS_venda·fator(a)            PCd = PISCOFINS_venda·pc(a)          IPIs = IPI_venda·ipi(a)
  Vliq  = (RB − ICMSd − PCd − IPIs) ÷ (1 + aCBS + aIBS)                       (preço ao consumidor constante)
  custo = custo_líquido + PIS/COFINS sem crédito − ICMS-ST embutido·(1−fator) − monofásico·(1−pc)   (embutidos saem com a reforma)
  base do crédito de CBS/IBS = custo sem ICMS-ST e sem monofásico embutidos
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
from . import arvore
from .custo import calcular_custos

SOMAS = ["receita_bruta", "icms_debito", "pis_cofins_debito", "ipi_debito", "cbs_debito", "ibs_debito", "receita_liquida", "custo_compra", "ipi_custo",
         "imposto_seletivo", "cmv", "icms_credito", "pis_cofins_credito", "cbs_credito", "ibs_credito", "tributo_recolher", "lucro_bruto",
         "receita_req_preco", "receita_req_margem", "cbs_ibs_teste", "is_importado", "mono_fora", "st_fora"]
ORIGEM_ESTRANGEIRA = ("1", "2", "6", "7")         # 1º dígito do CST do ICMS: mercadoria estrangeira (importação direta ou no mercado interno)
TRATAMENTO_IS = "Imposto Seletivo"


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
    preparar_importados(con, cfg)
    preparar_embutidos(con, cfg)
    return _ler_base(con, cfg, so_com_custo)


def _ler_base(con, cfg: Configuracao, so_com_custo: bool = True, periodo: str | None = None) -> pd.DataFrame:
    """Linhas de venda com custo e enquadramento; `periodo` = só um mês (a projeção roda mês a mês para caber na memória)."""
    ben = ", ".join(f"b.{c} AS {a}" if c != a else f"b.{c}" for c, a in COLS_BENEFICIO.items())
    cond = (["c.com_custo = 1"] if so_com_custo else []) + (["COALESCE(s.periodo, '') = ?"] if periodo is not None else [])
    filtro = (" WHERE " + " AND ".join(cond)) if cond else ""    # filtra no banco (sem copiar a base inteira na memória)
    b = banco.ler(con, f"SELECT {COLS_VENDA}, {ben} FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id "
                       f"LEFT JOIN {_junta_beneficio(con)}{filtro}", (periodo,) if periodo is not None else ())
    return arvore.aplicar(con, aplicar_embutidos(con, cfg, aplicar_importados(con, cfg, _prepara_base(b))))


def preparar_embutidos(con, cfg: Configuracao) -> None:
    """Tributos embutidos no preço do fornecedor que saem do custo com a reforma (revisão de métricas, achados 4.1 e 4.2):
    - embutidos_item: por item, fração do valor comprado com ICMS-ST (CST ICMS final 60) e com PIS/COFINS monofásico (CST 70);
    - embutidos_param: carga efetiva de ICMS na venda dos itens SEM ST de cada grupo de cClassTrib – estimativa do ICMS que a cadeia
      já pagou nos itens com ST (o substituto recolhe sobre o preço presumido de venda ao consumidor)."""
    for t in ("embutidos_item", "embutidos_param"):
        con.execute(f"DROP TABLE IF EXISTS {t}")
    if not banco.existe(con, "entradas"):
        return
    # embutidos_so_compras = 1: só as compras para revenda (config/cfop_compras.csv), como no custo; 0 (padrão, comportamento anterior):
    # todas as entradas com valor (inclui transferências e outras naturezas) – decisão de método em aberto.
    # CST de PIS/COFINS com ou sem o zero à esquerda ('04' e '4')
    if int(cfg.gerais_num("embutidos_so_compras", 0)):
        cfops = ",".join("'" + str(int(c)) + "'" for c in cfg.cfop_compras()["cfop"]) or "''"
        filtro_cfop = f" AND cfop IN ({cfops})"
    else:
        filtro_cfop = ""
    e = banco.ler(con, f"""SELECT item, SUM(vl_contabil) AS tot,
                                 SUM(CASE WHEN SUBSTR(TRIM(COALESCE(cst_icms, '')), -2) = '60' THEN vl_contabil ELSE 0 END) AS st,
                                 SUM(CASE WHEN TRIM(COALESCE(cst_cofins, '')) IN ('70', '04', '4') THEN vl_contabil ELSE 0 END) AS mono
                          FROM entradas WHERE vl_contabil > 0{filtro_cfop} GROUP BY item""")
    if e.empty:
        return
    e["item"] = e["item"].astype(str)
    e["f_st"] = (e["st"] / e["tot"]).clip(0, 1)
    e["f_mono"] = (e["mono"] / e["tot"]).clip(0, 1)
    banco.gravar(con, "embutidos_item", e[["item", "f_st", "f_mono"]], substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_emb_item ON embutidos_item(item)")
    tab = "beneficios_ncm" if banco.existe(con, "beneficios_ncm") else "beneficios"
    junta = "b.item = s.item AND b.ncm_venda = COALESCE(s.ncm, '')" if tab == "beneficios_ncm" else "b.item = s.item"
    t = banco.ler(con, f"""SELECT b.grupo, SUM(s.icms) AS icms, SUM(s.receita_bruta) AS rb FROM saidas s
                           JOIN custos_saidas c ON c.saida_id = s.id JOIN {tab} b ON {junta}
                           LEFT JOIN embutidos_item ei ON ei.item = s.item
                           WHERE c.com_custo = 1 AND COALESCE(ei.f_st, 0) < 0.5 GROUP BY b.grupo""")
    t["t_icms"] = (t["icms"] / t["rb"].where(t["rb"] > 0)).fillna(0.0).clip(0, 0.35)
    banco.gravar(con, "embutidos_param", t[["grupo", "t_icms"]], substituir=True)


def aplicar_embutidos(con, cfg: Configuracao, b: pd.DataFrame) -> pd.DataFrame:
    """Colunas icms_emb (ICMS-ST embutido) e mono (PIS/COFINS monofásico embutido) de cada linha, em R$ (mesma base de cliq)."""
    b["icms_emb"] = 0.0
    b["mono"] = 0.0
    if b.empty or not banco.existe(con, "embutidos_item"):
        return b
    ei = banco.ler(con, "SELECT * FROM embutidos_item").drop_duplicates("item").set_index("item")
    custo = b["cliq"].to_numpy(float) + b["pcnc"].to_numpy(float)
    item = b["item"].astype(str)
    if int(cfg.gerais_num("st_sai_do_custo_na_reforma", 1)) and banco.existe(con, "embutidos_param"):
        tg = banco.ler(con, "SELECT * FROM embutidos_param").set_index("grupo")["t_icms"]
        f = item.map(ei["f_st"]).fillna(0.0).to_numpy(float)
        t = b["grupo"].map(tg).fillna(0.0).to_numpy(float)
        teto = cfg.gerais_num("icms_embutido_teto_custo", 0.3)
        b["icms_emb"] = np.clip(np.minimum(f * t * b["rb"].to_numpy(float), teto * custo), 0, None)
    if int(cfg.gerais_num("monofasico_sai_do_custo_na_reforma", 1)):
        mono = cfg.monofasico_ncm()
        ncm = b["ncm"].fillna("").astype(str)
        aliq = pd.Series(0.0, index=b.index)
        for p_, a_ in sorted(zip(mono["prefixo"].astype(str), mono["aliquota"]), key=lambda x: -len(x[0])):
            aliq = aliq.where((aliq > 0) | ~ncm.str.startswith(p_), a_)
        fm = item.map(ei["f_mono"]).fillna(0.0).to_numpy(float)
        b["mono"] = np.clip(fm * aliq.to_numpy(float) * cfg.gerais_num("monofasico_fracao_preco_industria", 0.85) * custo, 0, None)
    return b


def _junta_beneficio(con) -> str:
    """Enquadramento por código + NCM da venda (beneficios_ncm); projetos antigos, só por código (beneficios)."""
    if banco.existe(con, "beneficios_ncm"):
        return "beneficios_ncm b ON b.item = s.item AND b.ncm_venda = COALESCE(s.ncm, '')"
    return "beneficios b ON b.item = s.item"


def preparar_arvore(con) -> None:
    """Vínculo de cada item vendido com a árvore do cliente (tabela arvore_itens), se o projeto tiver a árvore."""
    con.execute("DROP TABLE IF EXISTS arvore_itens")
    if banco.existe(con, "arvore_produtos") and con.execute("SELECT 1 FROM arvore_produtos LIMIT 1").fetchone():
        banco.gravar(con, "arvore_itens", arvore.vincular(con), substituir=True)


def preparar_importados(con, cfg: Configuracao) -> None:
    """Parcela importada de todos os itens do IS com fator de importação (tabela importados_item, com a categoria do item)."""
    isel = cfg.imposto_seletivo()
    cats = [c for c, f in zip(isel["categoria"], isel["fator_importado"]) if abs(float(f) - 1) > 1e-9]
    tab = "beneficios_ncm" if banco.existe(con, "beneficios_ncm") else "beneficios"
    ben = banco.ler(con, f"SELECT item, categoria_is FROM {tab} WHERE aliquota_is > 0") if banco.existe(con, tab) else pd.DataFrame()
    ben = ben[ben["categoria_is"].isin(cats)].drop_duplicates("item") if len(ben) else ben
    sh = share_importado(con, cfg, ben["item"].tolist() if len(ben) else [])
    sh = sh.merge(ben, on="item", how="left") if len(sh) else sh.assign(categoria_is=pd.Series(dtype=object))
    sh["origem"] = "CST do ICMS das compras"
    if banco.existe(con, "itens_importados") and len(ben):       # lista do cliente: o próprio cliente importa o item
        lista = set(banco.ler(con, "SELECT item FROM itens_importados")["item"].astype(str))
        alvo = ben[ben["item"].astype(str).isin(lista)]
        if len(alvo):
            sh = sh[~sh["item"].astype(str).isin(set(alvo["item"].astype(str)))]
            sh = pd.concat([sh, pd.DataFrame({"item": alvo["item"], "periodo": "", "compras": np.nan, "importado": np.nan, "share": 1.0,
                                              "categoria_is": alvo["categoria_is"], "origem": "lista de itens importados do cliente"})],
                           ignore_index=True)
    banco.gravar(con, "importados_item", sh, substituir=True)


def share_importado(con, cfg: Configuracao, itens) -> pd.DataFrame:
    """Parcela das compras de origem estrangeira por item e mês (valor contábil das compras para revenda), tabela `importados_item`.

    periodo = '' é a parcela do item em todas as compras (usada no mês sem compra). Só para itens das categorias do IS com fator de
    importação diferente de 1 (bebidas: 1,45).
    """
    vazio = pd.DataFrame(columns=["item", "periodo", "compras", "importado", "share"])
    if not len(itens) or not banco.existe(con, "entradas"):
        return vazio
    cols = {r[1] for r in con.execute("PRAGMA table_info(entradas)")}
    if "cst_icms" not in cols:
        return vazio
    con.execute("DROP TABLE IF EXISTS temp.itens_is")
    con.execute("CREATE TEMP TABLE itens_is (item TEXT PRIMARY KEY)")
    con.executemany("INSERT OR IGNORE INTO temp.itens_is VALUES (?)", [(str(i),) for i in itens])
    cfops = ",".join("'" + str(int(c)) + "'" for c in cfg.cfop_compras()["cfop"])
    est = ",".join("'" + o + "'" for o in ORIGEM_ESTRANGEIRA)
    valor = "COALESCE(NULLIF(vl_contabil, 0), vl_liquido)" if "vl_contabil" in cols else "vl_liquido"
    # só os arquivos de compras que informam a origem no CST (algum 1º dígito diferente de 0); nos outros a origem vem sempre "0"
    # e zeraria a parcela importada: os meses deles ficam com a parcela média do item
    com_origem = ""
    if "arquivo" in cols:
        arqs = [r[0] for r in con.execute("""SELECT arquivo FROM entradas GROUP BY arquivo
                                              HAVING MAX(LENGTH(TRIM(cst_icms)) = 3 AND SUBSTR(TRIM(cst_icms), 1, 1) <> '0') = 1""")]
        if not arqs:
            return vazio
        com_origem = " AND arquivo IN (" + ",".join("'" + str(a).replace("'", "''") + "'" for a in arqs) + ")"
    e = banco.ler(con, f"""SELECT item, COALESCE(periodo, '') AS periodo, SUM({valor}) AS compras,
                                  SUM(CASE WHEN LENGTH(TRIM(cst_icms)) = 3 AND SUBSTR(TRIM(cst_icms), 1, 1) IN ({est})
                                           THEN {valor} ELSE 0 END) AS importado
                           FROM entradas WHERE item IN (SELECT item FROM temp.itens_is) AND cfop IN ({cfops}){com_origem} GROUP BY 1, 2""")
    if e.empty:
        return vazio
    tot = e.groupby("item", as_index=False)[["compras", "importado"]].sum().assign(periodo="")
    e = pd.concat([e, tot[e.columns]], ignore_index=True)
    e["share"] = np.where(e["compras"] > 0, e["importado"] / e["compras"].where(e["compras"] > 0, 1), 0.0).clip(0, 1)
    return e


def aplicar_importados(con, cfg: Configuracao, b: pd.DataFrame, recalcular: bool = False) -> pd.DataFrame:
    """Fator de ajuste da importação do IS (MP 1.399/2026, art. 8º) na parcela importada das compras de cada item, mês a mês
    (sazonalidade): alíquota efetiva = alíquota × (1 + parcela importada × (fator − 1)). Sem compra no mês, vale a parcela do item."""
    b["fator_imp"] = 1.0; b["share_imp"] = 0.0
    isel = cfg.imposto_seletivo()
    fat = dict(zip(isel["categoria"], isel["fator_importado"]))
    cats = [c for c, f in fat.items() if abs(float(f) - 1) > 1e-9]
    m = b["categoria_is"].isin(cats).to_numpy() & (b["aliquota_is"].to_numpy(float) > 0)
    if not m.any():
        return b
    itens = pd.unique(b.loc[m, "item"])
    if recalcular or not banco.existe(con, "importados_item"):
        sh = share_importado(con, cfg, itens)
        banco.gravar(con, "importados_item", sh, substituir=True)
    else:
        sh = banco.ler(con, "SELECT * FROM importados_item")
    if sh.empty:
        return b
    sh["periodo"] = sh["periodo"].fillna("")
    mes = sh[sh["periodo"] != ""].set_index(["item", "periodo"])["share"]
    item = sh[sh["periodo"] == ""].set_index("item")["share"]
    sub = b.loc[m, ["item", "periodo"]].fillna("")
    s = pd.Series(pd.MultiIndex.from_frame(sub).map(mes), index=sub.index)
    # item sem nenhuma compra com origem informada (ex.: código de item de outro sistema): parcela média da categoria do IS
    ic = sh[(sh["periodo"] == "") & sh["compras"].notna()] if "compras" in sh else sh[sh["periodo"] == ""]
    if "categoria_is" not in ic or ic["categoria_is"].isna().all():
        ic = ic.drop(columns="categoria_is", errors="ignore").merge(b.loc[m, ["item", "categoria_is"]].drop_duplicates("item"), on="item")
    g = ic.groupby("categoria_is")[["importado", "compras"]].sum()
    cat = (g["importado"] / g["compras"].where(g["compras"] > 0)).fillna(0.0)
    s = s.fillna(sub["item"].map(item)).fillna(b.loc[m, "categoria_is"].map(cat)).fillna(0.0)
    b.loc[m, "share_imp"] = s.to_numpy(float)
    b.loc[m, "fator_imp"] = b.loc[m, "categoria_is"].map(fat).astype(float).to_numpy()
    return b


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
    b["tratamento"] = np.where(b["categoria_is"].to_numpy() != "", TRATAMENTO_IS, b["grupo"].fillna("").to_numpy())
    for c, v in (("fator_imp", 1.0), ("share_imp", 0.0)):
        if c not in b:
            b[c] = v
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
    # tributos embutidos no preço do fornecedor que acabam com a reforma (fornecedor mantém o preço líquido): ICMS-ST sai com o fator
    # do ICMS (2029–2033), PIS/COFINS monofásico sai em 2027; nenhum dos dois entra na base do crédito de IBS/CBS (LC 214, art. 12)
    emb = b["icms_emb"].to_numpy(float) if "icms_emb" in b else np.zeros_like(cliq)
    mono = b["mono"].to_numpy(float) if "mono" in b else np.zeros_like(cliq)
    custo = cliq + pcnc - emb * (1 - f) - mono * (1 - pc)
    base_cred = np.clip(cliq + pcnc - emb - mono, 0, None)
    # IS: ad valorem sobre o custo de compra ou, nos cigarros, sobre o valor de referência (15% do preço de varejo = receita da venda),
    # mais a parcela específica por vintena; isf zera os meses antes do início (2027: janeiro)
    base_is = np.where(b["base_is"].to_numpy() == "varejo", rb * b["perc_base_is"].to_numpy(float), np.clip(cliq - emb, 0, None))
    # importados (bebidas): fator de ajuste do art. 8º na parcela das compras de origem estrangeira do item no mês
    adic = (b["share_imp"].to_numpy(float) * (b["fator_imp"].to_numpy(float) - 1)) if "share_imp" in b and "fator_imp" in b else 0.0
    adv = base_is * b["aliquota_is"].to_numpy(float)
    isimp = adv * adic * isf
    isv = (adv * (1 + adic) + b["is_especifica"].to_numpy(float) * b["vintenas"].to_numpy(float)) * isf
    ipic = b["ipi"].to_numpy(float) * ip
    cmv = custo + ipic + isv
    icc, pcc = b["ci"].to_numpy(float) * f, b["cpc"].to_numpy(float) * pc
    cbsd, ibsd = V * ac, V * ai
    cbsc, ibsc = (base_cred + isv) * ac, (base_cred + isv) * ai
    rec = (icmsd - icc) + (pcd - pcc) + (cbsd - cbsc) + (ibsd - ibsc) + ipis
    lb = V - cmv
    # Preço novo com a MESMA premissa do preço mantido (25/11/2026): CBS/IBS DENTRO da base do ICMS (questão não pacificada; os estados
    # defendem a inclusão) – o ICMS acompanha o preço cheio: ICMS = t·(P − PIS/COFINS₂₀₂₅), t = ICMS₂₀₂₅·fator ÷ (RB − PIS/COFINS₂₀₂₅).
    # Vliq = (P − ICMS − PCd − IPIs) ÷ (1 + k) = a·P + c,  a = (1 − t) ÷ (1 + k),  c = (t·dpc − PCd − IPIs) ÷ (1 + k),  k = aCBS + aIBS.
    base_t = rb - dpc
    t = np.clip(np.divide(di, base_t, out=np.zeros_like(di), where=base_t > 0) * f, 0.0, 0.95)
    lb25 = b["rl"].to_numpy(float) - (cliq + pcnc + b["ipi"].to_numpy(float))
    k = ac + ai
    a = (1 - t) / (1 + k)
    c = (t * dpc - pcd - ipis) / (1 + k)
    # variação teórica de preço para preservar o lucro bruto de 2025: a·P + c − CMV = LB₂₀₂₅
    rb_req = (cmv + lb25 - c) / a
    # preço para manter a MARGEM de 2025 sobre a ROB pós-reforma (sem CBS/IBS): V − CMV = m0·(P − k·V)
    #   =>  P = (CMV − c·(1 + m0·k)) ÷ (a·(1 + m0·k) − m0). Denominador ~0 (dado atípico): preço do lucro.
    m0 = np.divide(lb25, rb, out=np.zeros_like(rb), where=rb > 0)
    den = a * (1 + m0 * k) - m0
    ok = (rb > 0) & (den > 0.05)
    rb_marg = np.where(ok, (cmv - c * (1 + m0 * k)) / np.where(ok, den, 1.0), rb_req)
    return dict(receita_bruta=rb, icms_debito=icmsd, pis_cofins_debito=pcd, ipi_debito=ipis, cbs_debito=cbsd, ibs_debito=ibsd, receita_liquida=V,
                custo_compra=custo, ipi_custo=ipic, imposto_seletivo=isv, cmv=cmv, icms_credito=icc, pis_cofins_credito=pcc, cbs_credito=cbsc,
                ibs_credito=ibsc, tributo_recolher=rec, lucro_bruto=lb, receita_req_preco=rb_req, receita_req_margem=rb_marg,
                mono_fora=mono * (1 - pc), st_fora=emb * (1 - f),
                cbs_ibs_teste=(p["cbs"] + p["ibs"]) * (1 - red) * teste * V, is_importado=isimp * np.ones_like(rb), aliq_cbs=ac, aliq_ibs=ai)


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
    return {"total": pd.Series("TOTAL", index=b.index), "grupo": b["grupo"], "capitulo": b["capitulo"],
            "uf": b["uf"].fillna("").astype(str).replace("", "N/I"),
            "categoria_is": b["categoria_is"].replace("", "Fora do IS"), "item": b["item"],
            "categoria_tratamento": b["capitulo"].astype(str) + "|" + b["tratamento"].astype(str),
            "periodo": b["periodo"].fillna("").replace({"": "Não informado", "INVALIDO": "Não informado"}),
            **_dimensoes_arvore(b)}


def _dimensoes_arvore(b: pd.DataFrame) -> dict[str, pd.Series]:
    """Árvore do cliente: departamento, seção, grupo, grupo|subgrupo (subcategoria) e grupo|tratamento (parte no IS)."""
    if "arv_grupo" not in b:
        return {}
    g = b["arv_grupo"].astype(str)
    return {"arv_departamento": b["arv_departamento"], "arv_secao": b["arv_secao"], "arv_grupo": g,
            "arv_subgrupo": g + "|" + b["arv_subgrupo"].astype(str), "arv_grupo_tratamento": g + "|" + b["tratamento"].astype(str)}


def _indicadores(agg: pd.DataFrame, ano_base: int) -> pd.DataFrame:
    """Margem, carga e variações, a partir das somas do agregado."""
    rob = agg["receita_bruta"] - agg["cbs_debito"].fillna(0) - agg["ibs_debito"].fillna(0)      # ROB pós-reforma (sem CBS/IBS)
    agg["margem_bruta"] = agg["lucro_bruto"] / rob.replace(0, np.nan)
    agg["carga_liquida"] = agg["tributo_recolher"] / agg["receita_bruta"].replace(0, np.nan)
    agg["carga_com_is"] = (agg["tributo_recolher"] + agg["imposto_seletivo"]) / agg["receita_bruta"].replace(0, np.nan)
    agg["variacao_teorica_preco"] = agg["receita_req_preco"] / agg["receita_bruta"].replace(0, np.nan) - 1
    agg["variacao_preco_margem"] = agg["receita_req_margem"] / agg["receita_bruta"].replace(0, np.nan) - 1   # p/ manter a margem do ano-base
    base25 = agg[agg["ano"] == ano_base].set_index(["dimensao", "chave"])["lucro_bruto"]
    agg["variacao_lucro_vs_base"] = agg["lucro_bruto"] - pd.MultiIndex.from_frame(agg[["dimensao", "chave"]]).map(base25).values
    return agg


def _descricoes(agg: pd.DataFrame, tipi: dict, desc_item: pd.Series) -> np.ndarray:
    cap = agg["chave"].astype(str).str.split("|").str[0]
    return np.where(agg["dimensao"] == "capitulo", agg["chave"].map(tipi),
                    np.where(agg["dimensao"] == "item", agg["chave"].map(desc_item),
                             np.where(agg["dimensao"] == "categoria_tratamento", cap.map(tipi), "")))


def processar_resultado(con=None, cfg: Configuracao | None = None, progresso=None) -> dict:
    fechar = con is None
    con = con or banco.conectar(); cfg = cfg or Configuracao()
    try:
        return _processar_resultado(con, cfg, progresso)
    finally:
        if fechar:
            con.close()


def _processar_resultado(con, cfg: Configuracao, progresso=None) -> dict:
    t0 = time.time()
    if progresso: progresso(0.05, "Calculando custo médio e cruzando com as vendas…")
    calcular_custos(con, cfg)
    gc.collect()                                   # o custo deixa muita memória livre para trás: devolve antes da projeção
    preparar_importados(con, cfg)
    preparar_embutidos(con, cfg)
    if progresso: progresso(0.08, "Ligando os itens à árvore de produtos do cliente…")
    preparar_arvore(con)
    resumo_custo = banco.ler(con, """SELECT c.status_custo, COUNT(*) AS linhas, SUM(s.receita_bruta) AS receita_bruta
                                     FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id GROUP BY c.status_custo""")
    banco.gravar(con, "resumo_custo", resumo_custo, substituir=True)
    tipi = cfg.tipi()
    params = cfg.parametros_anos()
    # projeção MÊS A MÊS: o agregado é somável, então o resultado é o mesmo da base inteira, com uma fração da memória
    # (a base inteira de milhões de linhas forçava o Windows a crescer o arquivo de paginação e enchia o disco)
    periodos = [r[0] for r in con.execute("""SELECT DISTINCT COALESCE(s.periodo, '') FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id
                                             WHERE c.com_custo = 1 ORDER BY 1""")]
    chave = ["dimensao", "chave", "ano"]
    agg, n, desc_item = None, 0, {}
    for k, per in enumerate(periodos):
        if progresso: progresso(0.1 + 0.8 * k / max(len(periodos), 1), f"Projetando 2025–2033 – mês {k + 1} de {len(periodos)}…")
        b = _ler_base(con, cfg, True, per)
        if b.empty:
            continue
        n += len(b)
        for it, ds in b.drop_duplicates("item")[["item", "descricao"]].itertuples(index=False):
            desc_item.setdefault(it, ds)
        dims = _dimensoes(b)
        parte = pd.concat([_agrega(b, calcular_ano(b, p), int(p["ano"]), dims) for _, p in params.iterrows()], ignore_index=True)
        del b, dims
        agg = parte if agg is None else pd.concat([agg, parte], ignore_index=True).groupby(chave, sort=False).sum(numeric_only=True).reset_index()
        del parte
        gc.collect()
    if agg is None:
        raise RuntimeError("Nenhuma venda com custo para simular.")
    agg = _indicadores(agg, int(params["ano"].min()))
    agg["descricao"] = _descricoes(agg, tipi, pd.Series(desc_item, dtype=object))
    banco.gravar(con, "resultado_agregado", agg, substituir=True)
    validos = pd.Series([p_ for p_ in periodos if p_ not in ("", "INVALIDO")], dtype=object)
    meses = int(validos.nunique()) or 1
    fator = fator_dre(cfg, meses)
    dre = montar_dre(agg[agg["dimensao"] == "total"], fator, cfg.parametros_anos().set_index("ano"))
    from . import oficial
    banco.gravar(con, "base_info", pd.DataFrame([dict(meses=meses, periodo_inicial=validos.min() if len(validos) else "",
                                                       periodo_final=validos.max() if len(validos) else "", fator_dre=fator,
                                                       versao_tabela_oficial=oficial.versao())]), substituir=True)
    banco.gravar(con, "dre", dre, substituir=True)
    banco.gravar(con, "conciliacao_base", conciliar_base(con, cfg, agg), substituir=True)
    banco.gravar(con, "base_por_ano", base_por_ano(con), substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_res_dim ON resultado_agregado(dimensao, ano)")
    banco.marcar_etapa(con, "3_resultado", "concluída", f"{n:,} linhas com custo × {len(params)} anos em {time.time() - t0:,.1f} s".replace(",", "."))
    if progresso: progresso(1.0, "Concluído")
    return dict(linhas=n, anos=len(params), segundos=time.time() - t0)


def atualizar_itens(con, cfg: Configuracao, antes: pd.DataFrame, depois: pd.DataFrame, itens: list[str], progresso=None) -> dict:
    """Recalcula o resultado só dos itens cujo enquadramento mudou (revisão do usuário), sem refazer o custo nem a base toda.

    O agregado é somável: tira-se a contribuição das vendas desses itens com o enquadramento anterior (`antes`, tabela beneficios
    antiga) e soma-se a do novo (`depois`). Custo, meses e demais itens ficam como estavam. Os embutidos (ICMS-ST pela carga de ICMS
    do grupo) são refeitos com o enquadramento novo antes de somar a parte nova (a parte antiga sai com os embutidos de antes);
    os demais itens do grupo só pegam a carga nova no próximo processamento completo.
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
        if k == 1:
            preparar_embutidos(con, cfg)          # carga de ICMS por grupo com o enquadramento novo
        if "ncm_venda" in ben:      # enquadramento por código + NCM da venda
            cols = ben[["item", "ncm_venda"] + list(COLS_BENEFICIO)].drop_duplicates(["item", "ncm_venda"]).rename(columns=COLS_BENEFICIO)
            cols = cols.rename(columns={"ncm_venda": "_ncm_venda"})
            base_v = vendas.assign(_ncm_venda=vendas["ncm_venda"].fillna("").astype(str))
            b = base_v.merge(cols, on=["item", "_ncm_venda"], how="inner").drop(columns="_ncm_venda")
        else:
            cols = ben[["item"] + list(COLS_BENEFICIO)].drop_duplicates("item").rename(columns=COLS_BENEFICIO)
            b = vendas.merge(cols, on="item", how="inner")
        b = arvore.aplicar(con, aplicar_embutidos(con, cfg, aplicar_importados(con, cfg, _prepara_base(b))))   # excluído: sem linha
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
    desc_nova = pd.Series(_descricoes(novo, cfg.tipi(), pd.Series(dtype=object)), index=novo.index)
    novo["descricao"] = novo["descricao"].where(novo["descricao"].notna(), desc_nova).fillna("")
    banco.gravar(con, "resultado_agregado", novo[agg.columns], substituir=True)
    con.execute("CREATE INDEX IF NOT EXISTS ix_res_dim ON resultado_agregado(dimensao, ano)")
    fator = float(banco.ler(con, "SELECT fator_dre FROM base_info")["fator_dre"].iloc[0])
    banco.gravar(con, "dre", montar_dre(novo[novo["dimensao"] == "total"], fator, cfg.parametros_anos().set_index("ano")), substituir=True)
    if banco.existe(con, "conciliacao_base"):
        banco.gravar(con, "conciliacao_base", conciliar_base(con, cfg, novo), substituir=True)
    banco.marcar_etapa(con, "3_resultado", "concluída",
                       f"atualizado para {len(itens)} item(ns) revisado(s) ({len(vendas):,} linhas)".replace(",", "."))
    if progresso: progresso(1.0, "Concluído")
    return dict(itens=len(itens), linhas=len(vendas), segundos=time.time() - t0)


CONC_COLS = ["linhas", "receita_bruta", "icms", "pis_cofins", "ipi", "receita_liquida", "cmv", "lucro_bruto"]


def conciliar_base(con, cfg: Configuracao, agg: pd.DataFrame) -> pd.DataFrame:
    """Do realizado (todas as Saídas importadas nos meses escolhidos) à base simulada e à DRE do ano-base, linha a linha do P&L.

    Etapas: importado -> (−) CFOPs que não são venda, por natureza -> (−) itens excluídos -> (=) vendas realizadas -> (−) vendas sem
    custo -> (=) base simulada; por fim a DRE do ano-base do simulador e a diferença (deve ser zero).
    """
    from .documentos import natureza_cfops
    soma = ("COUNT(*) AS linhas, SUM(s.receita_bruta) AS receita_bruta, SUM(s.icms) AS icms, SUM(s.pis_cofins) AS pis_cofins, "
            "SUM(s.ipi) AS ipi")
    lin = []

    def add(etapa, detalhe, r, sinal=1):
        d = {k: (float(r[k]) if r.get(k) is not None and not pd.isna(r.get(k)) else (0.0 if k in ("linhas", "receita_bruta", "icms", "pis_cofins", "ipi") else np.nan)) * sinal
             for k in CONC_COLS}
        if r.get("receita_liquida") is None:
            d["receita_liquida"] = d["receita_bruta"] - d["icms"] - d["pis_cofins"] - d["ipi"]
        lin.append(dict(ordem=len(lin), etapa=etapa, detalhe=detalhe, **d))

    tot = lambda sql: banco.ler(con, sql).iloc[0].to_dict()
    orig = "saidas_importadas" if banco.existe(con, "saidas_importadas") else ("saidas_todas" if banco.existe(con, "saidas_todas") else "saidas")
    add("Saídas importadas (todos os CFOPs)", "Notas de saída dos documentos e meses em uso", tot(f"SELECT {soma} FROM {orig} s"))
    tem_sit = orig == "saidas_importadas" and any(r[1] == "cod_sit" for r in con.execute("PRAGMA table_info(saidas_importadas)"))
    canc = "(" + ",".join("'" + c + "'" for c in banco.SITUACOES_FORA) + ")"
    if tem_sit:
        cn = tot(f"SELECT {soma} FROM saidas_importadas s WHERE COALESCE(s.cod_sit, '') IN {canc}")
        if cn["linhas"]:
            add("(−) Notas canceladas, denegadas ou inutilizadas", "Situação do documento (CODSITDOC / COD_SIT) 02 a 05", cn, -1)
    if orig == "saidas_importadas":
        por = banco.ler(con, f"SELECT COALESCE(s.cfop, '') AS cfop, {soma} FROM saidas_importadas s "
                             "WHERE s.id NOT IN (SELECT id FROM saidas_todas)"
                             + (f" AND COALESCE(s.cod_sit, '') NOT IN {canc}" if tem_sit else "") + " GROUP BY 1")
        if len(por):
            nat = natureza_cfops(por["cfop"], cfg).set_index("cfop")["natureza"]
            por["natureza"] = por["cfop"].map(nat).fillna("Outras saídas").replace({"Venda": "CFOP de venda desmarcado no painel"})
            for n, g in sorted(por.groupby("natureza"), key=lambda x: -x[1]["receita_bruta"].sum()):
                add(f"(−) {n}", "CFOP " + ", ".join(sorted(g["cfop"])), g.sum(numeric_only=True).to_dict(), -1)
    if banco.existe(con, "saidas_todas"):
        ex = tot(f"SELECT {soma} FROM saidas_todas s WHERE s.id NOT IN (SELECT id FROM saidas)")
        if ex["linhas"]:
            add("(−) Itens excluídos da simulação", "Excluídos pelo usuário no painel (linhas indevidas)", ex, -1)
    add("(=) Vendas realizadas do período", "Base de vendas do projeto (realizado)", tot(f"SELECT {soma} FROM saidas s"))
    sem = tot(f"SELECT {soma} FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id WHERE c.com_custo = 0")
    add("(−) Vendas sem custo de compra apurado", "Fora da simulação: item sem compra localizada", sem, -1)
    base = tot(f"""SELECT {soma}, SUM(c.cliq + c.pcnc + c.ipi) AS cmv FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id
                   WHERE c.com_custo = 1""")
    base = {k: (0.0 if v is None else v) for k, v in base.items()}
    base["receita_liquida"] = base["receita_bruta"] - base["icms"] - base["pis_cofins"] - base["ipi"]
    base["lucro_bruto"] = base["receita_liquida"] - base["cmv"]
    add("(=) Base simulada", "Vendas com custo – entram na simulação", base)
    a0 = int(agg["ano"].min())
    t0 = agg[(agg["dimensao"] == "total") & (agg["ano"] == a0)].iloc[0]
    sim = dict(linhas=t0["linhas"], receita_bruta=t0["receita_bruta"], icms=t0["icms_debito"], pis_cofins=t0["pis_cofins_debito"],
               ipi=t0["ipi_debito"], receita_liquida=t0["receita_liquida"], cmv=t0["cmv"], lucro_bruto=t0["lucro_bruto"])
    add(f"DRE {a0} do simulador", "Total da simulação no ano-base", sim)
    add("Diferença (deve ser zero)", "Base simulada − DRE do simulador", {k: base.get(k, 0) - sim[k] for k in CONC_COLS})
    return pd.DataFrame(lin)


LINHAS_BASE_ANO = ["receita_bruta", "icms", "pis_cofins", "ipi", "canceladas", "outras_deducoes", "cmv"]


def base_por_ano(con) -> pd.DataFrame:
    """Por ano e mês: contabilidade do cliente (balancete ECD, se importado), vendas recebidas (notas de venda, sem canceladas e sem
    CFOP que não é venda) e base simulada (vendas com custo). Os meses são os das vendas simuladas.

    contábil: receita de revenda, ICMS, PIS/COFINS, cancelamentos/devoluções, outras deduções e CMV contábil (margem bruta ANTES do
    cruzamento com as entradas); vendas recebidas: receita e tributos das notas (sem CMV – o custo só existe depois do cruzamento);
    base simulada: receita, tributos e CMV das vendas com custo apurado.
    """
    canc = "(" + ",".join("'" + c + "'" for c in banco.SITUACOES_FORA) + ")"
    tem_sit = banco.existe(con, "saidas_importadas") and any(r[1] == "cod_sit" for r in con.execute("PRAGMA table_info(saidas_importadas)"))
    v = banco.ler(con, """SELECT COALESCE(s.periodo, '') AS periodo, SUM(s.receita_bruta) AS receita_bruta, SUM(s.icms) AS icms,
                                 SUM(s.pis_cofins) AS pis_cofins, SUM(s.ipi) AS ipi FROM saidas s GROUP BY 1""").assign(base="vendas")
    partes = [v]
    if tem_sit:
        c = banco.ler(con, f"""SELECT COALESCE(periodo, '') AS periodo, SUM(receita_bruta) AS canceladas FROM saidas_importadas
                               WHERE COALESCE(cod_sit, '') IN {canc} GROUP BY 1""")
        if len(c):
            partes.append(c.assign(base="canceladas_notas"))
    b = banco.ler(con, """SELECT COALESCE(s.periodo, '') AS periodo, SUM(s.receita_bruta) AS receita_bruta, SUM(s.icms) AS icms,
                                 SUM(s.pis_cofins) AS pis_cofins, SUM(s.ipi) AS ipi, SUM(c.cliq + c.pcnc + c.ipi) AS cmv
                          FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id WHERE c.com_custo = 1 GROUP BY 1""").assign(base="simulada")
    partes.append(b)
    meses = set(v["periodo"])
    if banco.existe(con, "contabil_mensal"):
        k = banco.ler(con, "SELECT periodo, grupo, SUM(valor) AS valor FROM contabil_mensal GROUP BY 1, 2")
        k = k[k["periodo"].isin(meses)]
        if len(k):
            k = k.pivot_table(index="periodo", columns="grupo", values="valor", aggfunc="sum").reset_index()
            k = k.rename(columns={"receita": "receita_bruta"})
            partes.append(k.assign(base="contabil"))
    out = pd.concat(partes, ignore_index=True)
    for c in LINHAS_BASE_ANO:
        if c not in out:
            out[c] = np.nan
    out["ano"] = out["periodo"].str[:4].where(out["periodo"].str.fullmatch(r"\d{4}-\d{2}"), "s/ data")
    return out[["base", "ano", "periodo"] + LINHAS_BASE_ANO]


def fator_dre(cfg: Configuracao, meses: int) -> float:
    """fator_anualizacao: número (1 = valores do período importado), ANUAL (12 ÷ meses da base) ou MENSAL (1 ÷ meses = média mensal)."""
    v = str(cfg.gerais().get("fator_anualizacao", "1")).strip().upper()
    if v == "ANUAL":
        return 12 / max(meses, 1)
    if v == "MENSAL":
        return 1 / max(meses, 1)
    return cfg.gerais_num("fator_anualizacao", 1.0)


def embutidos_por_ano(t: pd.DataFrame, par: pd.DataFrame | None) -> tuple[pd.Series, pd.Series, pd.Series]:
    """Abre o custo de compra líquido do ano em: custo antes da reforma (C0), ICMS-ST embutido que sai (−E·(1 − fator do ICMS)) e
    PIS/COFINS monofásico que sai (−M·(1 − PIS/COFINS vigente)). E e M são os totais da base (iguais em todos os anos), tirados
    de custo_ano = C0 − E·(1 − f) − M·(1 − pc) pelos anos do cronograma (mínimos quadrados – exato com os dados do cálculo)."""
    zero = pd.Series(0.0, index=t.index)
    if par is None or t.empty:
        return t["custo_compra"], zero, zero
    p = par.reindex(t.index)
    x1, x2 = (1 - p["fator_icms"].fillna(1.0)).to_numpy(float), (1 - p["pis_cofins_vigente"].fillna(1.0)).to_numpy(float)
    y = t["custo_compra"].to_numpy(float)
    A = np.column_stack([np.ones_like(y), -x1, -x2])
    cols = [0] + [j for j, x in ((1, x1), (2, x2)) if np.abs(x).max() > 0]
    sol = np.zeros(3)
    sol[cols] = np.linalg.lstsq(A[:, cols], y, rcond=None)[0]
    c0, e, m = sol
    st = pd.Series(-e * x1, index=t.index); mono = pd.Series(-m * x2, index=t.index)
    return t["custo_compra"] - st - mono, st, mono


def montar_dre(tot: pd.DataFrame, fator: float = 1.0, par: pd.DataFrame | None = None) -> pd.DataFrame:
    """DRE contábil + composição do CMV (reconciliação) + apuração fiscal (memória). par = parâmetros por ano (fator do ICMS e
    PIS/COFINS vigente) para abrir o custo de compra nos tributos embutidos que saem com a reforma."""
    t = tot.set_index("ano")
    c0, st_fora, mono_fora = embutidos_por_ano(t, par)
    linhas = [
        ("1. DRE (visão contábil)", None), ("Receita bruta de vendas", t["receita_bruta"]), ("(−) ICMS sobre vendas", -t["icms_debito"]),
        ("(−) PIS/COFINS sobre vendas", -t["pis_cofins_debito"]), ("(−) IPI sobre vendas", -t["ipi_debito"]), ("(−) CBS sobre vendas", -t["cbs_debito"]),
        ("(−) IBS sobre vendas", -t["ibs_debito"]), ("(=) Receita líquida", t["receita_liquida"]), ("(−) CMV – líquido de tributos recuperáveis", -t["cmv"]),
        ("(=) Lucro bruto", t["lucro_bruto"]),
        ("ROB pós-reforma (receita bruta sem CBS/IBS)", t["receita_bruta"] - t["cbs_debito"] - t["ibs_debito"]),
        ("Margem bruta (% ROB pós-reforma)", t["lucro_bruto"] / (t["receita_bruta"] - t["cbs_debito"] - t["ibs_debito"])),
        ("2. Composição do CMV (reconciliação)", None), ("Custo de compra líquido (sem os tributos embutidos que acabam)", t["custo_compra"]),
        ("   Custo de compra antes da reforma (com ICMS-ST e PIS/COFINS monofásico embutidos)", c0),
        ("   (−) ICMS-ST embutido que sai do custo (cai com o ICMS: um décimo por ano de 2029 a 2032, todo em 2033)", st_fora),
        ("   (−) PIS/COFINS monofásico que sai do custo (a partir de 2027)", mono_fora),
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
    fora = [a for a in anos if a not in params.index]
    if fora:
        raise ValueError(f"ano(s) {', '.join(map(str, fora))} fora de config/parametros_anos.csv "
                         f"(anos disponíveis: {', '.join(map(str, params.index))})")
    for ano in anos:
        r = calcular_ano(b, params.loc[ano])
        df = pd.concat([ident.reset_index(drop=True), pd.DataFrame(r)], axis=1)
        df["margem_bruta"] = df["lucro_bruto"] / df["receita_bruta"].replace(0, np.nan)
        arq = pasta / f"resultado_linhas_{ano}.csv"
        df.to_csv(arq, sep=sep, decimal=dec, index=False, encoding="utf-8-sig", chunksize=100_000, float_format="%.2f")
        saida.append(arq)
    return saida
