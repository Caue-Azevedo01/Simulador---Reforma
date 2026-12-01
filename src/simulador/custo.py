"""Custo de compra das mercadorias vendidas (parte do PASSO 3).

Regras (docs/03_premissas_e_formulas.md, itens 5 e 6):
- só CFOPs de compra para revenda (config/cfop_compras.csv), com valor líquido > 0 e quantidade > 0;
- arquivo bruto do ERP (com Valor Contábil): custo e crédito calculados pelas premissas do estudo (ver `premissas_entradas`);
- custo médio ponderado pela quantidade, por chave, para: valor líquido (sem ICMS, IPI, PIS/COFINS), ICMS, IPI,
  PIS/COFINS total e PIS/COFINS de CST sem crédito (config/cst_pis_cofins.csv);
- custo da venda do mês M = compras do mês M; sem compra no mês, volta mês a mês até a entrada mais recente do item
  (por isso as Entradas trazem meses ANTERIORES ao período das vendas). Em cada mês: loja + item → item (média da empresa,
  para lojas abastecidas por transferência de CD); vence o mês mais recente. Limite opcional: custo_janela_meses;
- venda ou compra sem data: média de todas as compras (loja + item → item);
- produção interna (config/producao_interna.csv, parâmetro producao_interna): corte de carne desossado/fracionado na loja, sem
  compra do próprio código, custa o R$/kg médio da peça comprada (código "COMPRA") da família no mês da venda ou no mais recente
  antes – como o custo do cliente, sem absorver a perda da desossa;
- linha sem compra localizada fica "Sem custo – fora da análise" (aparece na cobertura de custo).
Tudo vetorizado (groupby/merge do pandas), sem laço linha a linha.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from . import banco
from .config import Configuracao

METRICAS = ["custo_unit", "icms_unit", "ipi_unit", "pc_unit", "pcnc_unit"]
HIERARQUIA = [(["loja", "item"], "Loja + Item"), (["item"], "Só item (média da empresa)")]


def _medias(e: pd.DataFrame, chave: list[str]) -> pd.DataFrame:
    g = e.groupby(chave, sort=False)[["quantidade", "vl_liquido", "icms", "ipi", "pis_cofins", "pc_sem_credito"]].sum()
    q = g["quantidade"]
    return pd.DataFrame({"custo_unit": g["vl_liquido"] / q, "icms_unit": g["icms"] / q, "ipi_unit": g["ipi"] / q,
                         "pc_unit": g["pis_cofins"] / q, "pcnc_unit": g["pc_sem_credito"] / q}).reset_index()


def premissas_entradas(e: pd.DataFrame, uf_loja: dict[str, str], aliq_uf: dict[str, float], st_credita: bool = False,
                       proprio_st_credita: bool = True, uf_padrao: str = "") -> pd.DataFrame:
    """Crédito de ICMS e custo líquido da compra, pelas premissas de custo (docs/03, item 5).

    - Crédito de ICMS = ICMS próprio. O ICMS-ST retido fica no custo (premissa padrão); com o parâmetro
      `icms_st_retido_credita` = 1 ele também vira crédito.
    - Compra com ST (CST ICMS final 60) estadual, ou sem ICMS destacado: ICMS próprio calculado
        * com alíquota do item:  alíquota × (valor contábil − ST retido − IPI);
        * sem alíquota:          alíquota interna da UF da loja × (valor contábil − ST retido).
    - Linhas com Valor Contábil: custo líquido = valor contábil − crédito de ICMS − IPI − PIS − COFINS.
      Sem Valor Contábil, vale o Valor Líquido informado.
    - `icms_proprio_st_credita` = 0 (proprio_st_credita=False): na compra com ST o ICMS próprio NÃO é calculado nem creditado –
      o custo fica com o valor contábil inteiro (menos IPI e PIS/COFINS), como no CMV do relatório de lucro do cliente.
    - A alíquota interna é a da UF da LOJA (uf_loja; sem ela, `uf_padrao`). Loja sem UF conhecida: sem alíquota interna (linha
      marcada em st_sem_aliquota) – a UF da nota é a do fornecedor e não serve para a alíquota interna da loja.
    ICMS antecipado não é deduzido do custo nem creditado (premissa padrão).
    """
    e = e.copy()
    for c in ("vl_contabil", "aliq_icms", "icms_st", "icms", "ipi", "pis_cofins"):
        e[c] = pd.to_numeric(e[c], errors="coerce")
    ret = e["icms_st"].fillna(0.0)
    uf = e["loja"].map(uf_loja).fillna("")                       # UF da LOJA (a de e["uf"] é a do fornecedor)
    uf = uf.where(uf != "", (uf_padrao or "").strip().upper())
    a_uf = uf.map(aliq_uf)
    aliq = e["aliq_icms"].fillna(0.0)
    aliq = aliq.where(aliq <= 1, aliq / 100)                      # aceita 20,5 ou 0,205
    vc = e["vl_contabil"].fillna(0.0)
    st = (e["cst_icms"].fillna("").str.endswith("60")
          & (e["cfop"].str.startswith("1") | (e["icms"].fillna(0) <= 0)) & (vc > 0))
    proprio_st = np.where(aliq > 0, aliq * (vc - ret - e["ipi"].fillna(0)), a_uf.fillna(0.0) * (vc - ret))
    proprio = np.where(st, proprio_st if proprio_st_credita else 0.0, e["icms"].fillna(0.0))
    credito = proprio + (ret if st_credita else 0.0)
    calc = e["vl_contabil"].notna() & (vc != 0)
    e["vl_liquido"] = np.where(calc, vc - credito - e["ipi"].fillna(0) - e["pis_cofins"].fillna(0), e["vl_liquido"])
    e["icms"] = credito
    e["st_sem_aliquota"] = st & (aliq <= 0) & a_uf.isna()
    return e


def _mes(periodo: pd.Series) -> pd.Series:
    """'AAAA-MM' -> número do mês (ano*12 + mês); vazio ou inválido -> NaN."""
    p = periodo.fillna("").astype(str)
    ok = p.str.fullmatch(r"\d{4}-\d{2}")
    return pd.Series(np.where(ok, pd.to_numeric(p.str[:4], errors="coerce") * 12 + pd.to_numeric(p.str[5:7], errors="coerce") - 1, np.nan),
                     index=periodo.index)


def _faixa(meses_antes: float) -> str:
    if meses_antes == 0:
        return "mês da venda"
    if meses_antes <= 3:
        return "1 a 3 meses antes"
    if meses_antes <= 12:
        return "4 a 12 meses antes"
    return "mais de 12 meses antes"


def tabelas_mensais(e: pd.DataFrame) -> list[tuple[list[str], str, pd.DataFrame]]:
    """Médias de compra por mês, em cada nível da hierarquia (loja + item; item), prontas para o merge_asof."""
    e = e.assign(mes=_mes(e["periodo"]))
    ed = e[e["mes"].notna()]
    out = []
    for chave, rotulo in HIERARQUIA:
        if ed.empty:
            break
        m = _medias(ed, chave + ["mes"])
        m = m[m["custo_unit"] > 0].rename(columns={"mes": "mes_compra"}).sort_values("mes_compra")
        m["mes_compra_k"] = m["mes_compra"]
        out.append((chave, rotulo, m))
    return out


def custo_por_mes(s: pd.DataFrame, e: pd.DataFrame | None, janela: int = 0, tabelas=None) -> pd.DataFrame:
    """Custo de cada venda pela compra mais recente até o mês da venda.

    Para a venda do mês M: compras do próprio mês M; se não houver, volta mês a mês (M-1, M-2, …) até a entrada mais recente
    do item, até `janela` meses (0 = sem limite). Em cada mês vale a média da loja + item; sem compra da loja, a média do item
    na empresa naquele mês. Entre os dois níveis, vence o mês mais recente (empate: loja + item).
    Devolve, por id de venda: métricas unitárias, status e meses entre a compra e a venda.
    """
    s = s.assign(mes=_mes(s["periodo"]))
    tabelas = tabelas if tabelas is not None else tabelas_mensais(e)
    chaves = s.loc[s["mes"].notna(), ["loja", "item", "mes"]].drop_duplicates().sort_values("mes")
    melhores = []
    for chave, rotulo, m in tabelas:
        if chaves.empty:
            break
        x = pd.merge_asof(chaves, m, left_on="mes", right_on="mes_compra_k", by=chave, direction="backward",
                          tolerance=janela if janela > 0 else None)
        x["nivel"] = rotulo
        melhores.append(x.drop(columns=["mes_compra_k"]))
    if not melhores:
        return pd.DataFrame(columns=["id", "status_custo", "meses_antes"] + METRICAS)
    tudo = pd.concat(melhores, ignore_index=True)
    tudo = tudo[tudo["mes_compra"].notna()]
    if tudo.empty:                                   # nenhuma compra até o mês dessas vendas
        return pd.DataFrame(columns=["id", "status_custo", "meses_antes"] + METRICAS)
    tudo["ordem"] = tudo["nivel"].map({r: i for i, (_, r) in enumerate(HIERARQUIA)})
    # o mês mais recente vence; no mesmo mês, loja + item antes da média da empresa
    tudo = tudo.sort_values(["mes_compra", "ordem"], ascending=[False, True]).drop_duplicates(["loja", "item", "mes"])
    tudo["meses_antes"] = tudo["mes"] - tudo["mes_compra"]
    tudo["status_custo"] = tudo["nivel"] + " – " + tudo["meses_antes"].map(_faixa)
    r = s[["id", "loja", "item", "mes"]].merge(tudo[["loja", "item", "mes", "status_custo", "meses_antes"] + METRICAS],
                                               on=["loja", "item", "mes"], how="inner")
    return r.drop(columns=["loja", "item", "mes"])


def calcular_custos(con, cfg: Configuracao) -> pd.DataFrame:
    """Custo de cada linha de venda (tabela custos_saidas). As compras viram tabelas de médias uma vez; as vendas são processadas
    mês a mês (com milhões de linhas, a base inteira na memória fazia o Windows crescer o arquivo de paginação e encher o disco).
    Devolve o resumo por origem do custo (linhas e quantidade)."""
    import gc
    if banco.existe(con, "lojas_uf"):         # UF de cada loja (operações internas ou informada no painel)
        uf_loja = dict(con.execute("SELECT loja, uf FROM lojas_uf WHERE COALESCE(uf, '') <> ''").fetchall())
    else:
        uf_loja = dict(con.execute("SELECT loja, MAX(uf) FROM saidas WHERE uf <> '' GROUP BY loja").fetchall())
    uf_padrao = str(cfg.gerais().get("uf_padrao", "") or "").strip().upper()
    if uf_padrao:
        lojas = [r[0] for r in con.execute("SELECT DISTINCT loja FROM entradas")]
        uf_loja = {**{l: uf_padrao for l in lojas}, **uf_loja}
    janela = int(cfg.gerais_num("custo_janela_meses", 0))
    # CST de PIS/COFINS com 2 dígitos dos dois lados ('4' de bancos antigos e '04' casam)
    cst2 = lambda x: str(int(x)).zfill(2) if str(x).strip().isdigit() else str(x).strip()
    sem_cred = set(cfg.cst_pis_cofins().query("gera_credito == 0")["cst"].map(cst2))
    sem_aliquota = [0, 0.0]                      # compras com ST sem alíquota interna (loja sem UF): linhas, valor contábil

    # produção interna: famílias (peça comprada -> cortes vendidos) pela descrição de cada item NO PERÍODO – quando o ERP reaproveita
    # códigos, o mesmo código pode ser outro produto em outro período
    prod = None
    fam = cfg.producao_interna() if hasattr(cfg, "producao_interna") else pd.DataFrame()
    if int(cfg.gerais_num("producao_interna", 0)) and len(fam):
        dv = banco.ler(con, "SELECT item, periodo, MAX(NULLIF(descricao, '')) AS descricao, SUM(quantidade) AS q FROM saidas "
                            "GROUP BY item, periodo")
        dv = _descricao_proxima(dv)
        dv["familia"] = classificar_producao(dv["descricao"], fam, "venda")
        de = banco.ler(con, "SELECT item, periodo, MAX(NULLIF(descricao, '')) AS descricao FROM entradas GROUP BY item, periodo")
        de = _descricao_proxima(de)
        de["familia"] = classificar_producao(de["descricao"], fam, "insumo")
        prod = {"venda": dv[dv["familia"].notna()][["item", "periodo", "familia", "q"]],
                "insumo": de[de["familia"].notna()][["item", "periodo", "familia"]], "pool": None}
    qtd_compra: dict[str, float] = {}

    def tabelas(cfops: set[str], com_pool: bool = False):
        """Entradas desses CFOPs -> médias por mês (merge_asof) e de todas as entradas (sem data), nos dois níveis da hierarquia."""
        if not cfops:
            return [], []
        lista = ",".join("'" + c + "'" for c in sorted(cfops))
        e = banco.ler(con, "SELECT loja, item, periodo, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins, "
                           f"uf, vl_contabil, cst_icms, aliq_icms, icms_st FROM entradas WHERE cfop IN ({lista})")
        e["item"] = e["item"].astype(str)
        e = premissas_entradas(e, uf_loja, cfg.aliquota_icms_uf(), bool(cfg.gerais_num("icms_st_retido_credita", 0)),
                                bool(cfg.gerais_num("icms_proprio_st_credita", 1)), uf_padrao)
        sa = e["st_sem_aliquota"].fillna(False).astype(bool)
        sem_aliquota[0] += int(sa.sum()); sem_aliquota[1] += float(e.loc[sa, "vl_contabil"].fillna(0).sum())
        e = e[e["cfop"].isin(cfops) & (e["vl_liquido"] > 0) & (e["quantidade"] > 0)]
        e = pd.DataFrame({"loja": e["loja"], "item": e["item"], "periodo": e["periodo"], "quantidade": e["quantidade"],
                          "vl_liquido": e["vl_liquido"], "icms": e["icms"], "ipi": e["ipi"], "pis_cofins": e["pis_cofins"],
                          "pc_sem_credito": np.where(e["cst_cofins"].fillna("").map(cst2).isin(sem_cred), e["pis_cofins"], 0.0)})
        m = tabelas_mensais(e)
        g = [(chave, rotulo, _medias(e, chave)) for chave, rotulo in HIERARQUIA] if len(e) else []
        if com_pool and prod is not None:
            p = e.merge(prod["insumo"], on=["item", "periodo"], how="inner")
            p = p.assign(mes=_mes(p["periodo"]))
            p = p[p["mes"].notna()]
            if len(p):
                pm = _medias(p, ["familia", "mes"])
                pm = pm[pm["custo_unit"] > 0].rename(columns={"mes": "mes_compra"}).sort_values("mes_compra")
                pm["mes_compra_k"] = pm["mes_compra"]
                pm["familia"] = pm["familia"].astype(str)
                prod["pool"] = pm
        del e
        gc.collect()
        return m, g

    cfops = set(cfg.cfop_compras()["cfop"].map(lambda x: str(int(x))))
    mensais, gerais = tabelas(cfops, com_pool=True)               # compras para revenda (fonte principal)
    if prod is not None:
        # corte com compra própria relevante (>= producao_cobertura_max da quantidade vendida) fica com o custo da compra
        lim = cfg.gerais_num("producao_cobertura_max", 0.2)
        v = prod["venda"]
        vend = v.groupby("item")["q"].sum()
        fam_item = v.groupby("item")["familia"].agg(lambda x: x.mode().iat[0])
        # compra própria do corte: só as notas do mesmo código cuja descrição também é da família do corte
        lista = ",".join("'" + c + "'" for c in sorted(cfops))
        cq = banco.ler(con, f"SELECT item, descricao, SUM(quantidade) AS q FROM entradas WHERE cfop IN ({lista}) "
                            "AND quantidade > 0 GROUP BY item, descricao")
        cq["item"] = cq["item"].astype(str)
        cq = cq[cq["item"].isin(fam_item.index)].reset_index(drop=True)
        if len(cq):
            casa = classificar_producao(cq["descricao"], fam, "venda") == cq["item"].map(fam_item)
            qtd_compra.update(cq[casa].groupby("item")["q"].sum().to_dict())
        cob = pd.Series({i: qtd_compra.get(i, 0.0) / q if q else 1.0 for i, q in vend.items()})
        prod["venda"] = v[v["item"].isin(cob.index[cob < lim])][["item", "periodo", "familia"]]
        if prod["pool"] is None or prod["venda"].empty:
            prod = None
    # transferências recebidas (CD, produção própria): preço de transferência como custo, só para o que ficou sem compra
    transf = set(cfg.cfop_transferencias()["cfop"].map(lambda x: str(int(x)))) if hasattr(cfg, "cfop_transferencias") else set()
    mensais_t, gerais_t = tabelas(transf)
    periodos = [r[0] for r in con.execute("SELECT DISTINCT COALESCE(periodo, '') FROM saidas ORDER BY 1")]
    resumo, alertas = [], []
    for k, per in enumerate(periodos or [""]):
        s = banco.ler(con, "SELECT id, loja, item, quantidade, receita_bruta, periodo FROM saidas WHERE COALESCE(periodo, '') = ?", (per,))
        out = _custo_vendas(s, mensais, gerais, janela, mensais_t, gerais_t, prod)
        alertas.append(alerta_unidade(s, out))
        banco.gravar(con, "custos_saidas", out, substituir=(k == 0))
        resumo.append(out.groupby("status_custo").agg(linhas=("saida_id", "size")))
        del s, out
        gc.collect()
    con.execute("CREATE INDEX IF NOT EXISTS ix_custos_id ON custos_saidas(saida_id)")
    _avisa_custo(con, alertas, sem_aliquota)
    return pd.concat(resumo).groupby(level=0).sum() if resumo else pd.DataFrame()


FATOR_ALERTA_UNIDADE = 3.0      # custo unitário da compra acima de 3x o preço unitário da venda: unidade de compra ≠ de venda?


def alerta_unidade(s: pd.DataFrame, out: pd.DataFrame) -> pd.DataFrame:
    """Vendas com custo unitário de compra acima de FATOR_ALERTA_UNIDADE × o preço unitário de venda – sinal de unidade diferente
    entre compra e venda (caixa × unidade, kg × g). Só alerta: o cálculo não muda (não há conversão de unidade)."""
    x = pd.DataFrame({"item": s["item"].astype(str).values, "q": s["quantidade"].astype(float).values,
                      "rb": s["receita_bruta"].astype(float).values, "cliq": out["cliq"].astype(float).values,
                      "pcnc": out["pcnc"].astype(float).values, "com": out["com_custo"].values})
    m = (x["com"] == 1) & (x["q"] > 0) & (x["rb"] > 0) & ((x["cliq"] + x["pcnc"]) > FATOR_ALERTA_UNIDADE * x["rb"])
    if not m.any():
        return pd.DataFrame(columns=["item", "linhas", "receita_bruta", "custo"])
    return x[m].groupby("item").agg(linhas=("q", "size"), receita_bruta=("rb", "sum"), custo=("cliq", "sum")).reset_index()


def _avisa_custo(con, alertas: list[pd.DataFrame], sem_aliquota: list) -> None:
    """Grava a tabela alerta_unidade_custo e escreve os avisos no log do processamento."""
    a = pd.concat([x for x in alertas if len(x)], ignore_index=True) if any(len(x) for x in alertas) else \
        pd.DataFrame(columns=["item", "linhas", "receita_bruta", "custo"])
    if len(a):
        a = a.groupby("item", as_index=False).sum().sort_values("receita_bruta", ascending=False)
    banco.gravar(con, "alerta_unidade_custo", a, substituir=True)
    br = lambda v: f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if len(a):
        print(f"   ATENÇÃO: {int(a['linhas'].sum()):,} venda(s) de {len(a):,} item(ns) com custo de compra acima de ".replace(",", ".")
              + f"{FATOR_ALERTA_UNIDADE:.0f}x o preço de venda (R$ {br(a['receita_bruta'].sum())} de receita) – unidade da compra diferente "
              f"da venda? Confira (tabela alerta_unidade_custo): {', '.join(a['item'].astype(str).head(8))}", flush=True)
    if sem_aliquota[0]:
        print(f"   ATENÇÃO: {sem_aliquota[0]:,} compra(s) com ST sem alíquota de ICMS no item e loja sem UF (R$ ".replace(",", ".")
              + f"{br(sem_aliquota[1])}): ICMS próprio não calculado – informe a UF das lojas ou o parâmetro uf_padrao", flush=True)


PREFIXO_TRANSF = "Transferência recebida – "
PREFIXO_PROD = "Produção interna – "
_EMBALAGEM = r"\d+[,.]?\d*\s?(?:G|GR|KG|ML|L|LT)\b"   # corte vendido em pacote (500G, 2,5KG): não é a peça por kg


def classificar_producao(descricao: pd.Series, fam: pd.DataFrame, coluna: str) -> pd.Series:
    """Família de produção interna de cada descrição (primeira regex da tabela que casa; coluna 'insumo' = peça comprada,
    'venda' = corte vendido). O corte não pode ter "COMPRA" nem tamanho de embalagem (500G, 2,5KG) na descrição."""
    import warnings
    d = descricao.fillna("").astype(str).str.upper().str.strip()
    out = pd.Series(None, index=descricao.index, dtype=object)
    ok = pd.Series(True, index=d.index)
    if coluna == "venda":
        ok = ~d.str.contains("COMPRA", regex=False) & ~d.str.contains(_EMBALAGEM, regex=True)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        for _, f in fam.iterrows():
            rx = str(f[coluna]).strip()
            if rx:
                out[out.isna() & ok & d.str.contains(rx, regex=True)] = str(f["familia"]).strip()
    return out


def _descricao_proxima(df: pd.DataFrame) -> pd.DataFrame:
    """(item, periodo, descricao): período sem descrição usa a do período mais próximo do mesmo item."""
    df = df.assign(item=df["item"].astype(str), mes=_mes(df["periodo"]))
    com = df[df["descricao"].notna() & df["mes"].notna()][["item", "mes", "descricao"]].sort_values("mes")
    sem = df[df["descricao"].isna() & df["mes"].notna()].drop(columns=["descricao"]).sort_values("mes")
    if len(sem) and len(com):
        sem = pd.merge_asof(sem, com.rename(columns={"mes": "mes_d"}).assign(mes=lambda x: x["mes_d"]).drop(columns="mes_d"),
                            on="mes", by="item", direction="nearest")
        df = pd.concat([df[df["descricao"].notna() | df["mes"].isna()], sem], ignore_index=True)
    return df.drop(columns=["mes"])


def _custo_producao(s: pd.DataFrame, prod: dict, janela: int) -> None:
    """Corte de produção interna: R$/kg médio da peça comprada da família, no mês da venda ou no mais recente antes."""
    x = s[["id", "item", "periodo"]].assign(item=s["item"].astype(str)).merge(prod["venda"], on=["item", "periodo"], how="inner")
    if x.empty:
        return
    x = x.assign(mes=_mes(x["periodo"]), familia=x["familia"].astype(str))[["id", "familia", "mes"]]
    x = x[x["mes"].notna()].sort_values("mes")
    if x.empty:
        return
    y = pd.merge_asof(x, prod["pool"], left_on="mes", right_on="mes_compra_k", by="familia", direction="backward",
                      tolerance=janela if janela > 0 else None)
    y = y[y["mes_compra"].notna()].set_index("id")
    if y.empty:
        return
    y["meses_antes"] = y["mes"] - y["mes_compra"]
    y["status"] = PREFIXO_PROD + y["familia"].astype(str) + " – R$/kg da peça – " + y["meses_antes"].map(_faixa)
    idx = s.index[s["id"].isin(y.index)]
    ids = s.loc[idx, "id"]
    for c in METRICAS + ["meses_antes"]:
        s.loc[idx, c] = ids.map(y[c]).values
    s.loc[idx, "status_custo"] = ids.map(y["status"]).values


def _custo_vendas(s: pd.DataFrame, mensais, gerais, janela: int, mensais_t=(), gerais_t=(), prod=None) -> pd.DataFrame:
    s["status_custo"] = ""
    s["meses_antes"] = np.nan
    for m in METRICAS:
        s[m] = np.nan
    if prod is not None:
        _custo_producao(s, prod, janela)                      # cortes de carne desossados/fracionados na loja

    def aplica(mens, gers, prefixo=""):
        falta = s["status_custo"] == ""
        if not falta.any():
            return
        # 1. entrada do mês da venda ou a mais recente antes dela
        if mens:
            x = custo_por_mes(s[falta], None, janela, mens).set_index("id")
            idx = s.index[s["id"].isin(x.index) & falta]
            for c in METRICAS + ["status_custo", "meses_antes"]:
                s.loc[idx, c] = s.loc[idx, "id"].map(x[c]).values
            s.loc[idx, "status_custo"] = prefixo + s.loc[idx, "status_custo"].astype(str)
        # 2. venda ou entradas sem data: média de todas as entradas, só para o que ficou sem custo
        for chave, rotulo, med in gers:
            falta = s["status_custo"] == ""
            if not falta.any():
                break
            y = s.loc[falta, ["id"] + chave].merge(med, on=chave, how="left")
            y = y[y["custo_unit"].notna() & (y["custo_unit"] > 0)].set_index("id")
            ix = s.index[s["id"].isin(y.index) & falta]
            for m in METRICAS:
                s.loc[ix, m] = s.loc[ix, "id"].map(y[m]).values
            s.loc[ix, "status_custo"] = prefixo + rotulo + " – sem data (média de todas as " + ("transferências)" if prefixo else "compras)")

    aplica(mensais, gerais)                                   # compras para revenda
    aplica(mensais_t, gerais_t, PREFIXO_TRANSF)               # sem compra: preço de transferência recebida
    s.loc[s["status_custo"] == "", "status_custo"] = "Sem custo – fora da análise"
    q = s["quantidade"]
    out = pd.DataFrame({"saida_id": s["id"], "status_custo": s["status_custo"],
                        "cliq": s["custo_unit"] * q, "ci": s["icms_unit"] * q, "ipi": s["ipi_unit"] * q,
                        "pcnc": s["pcnc_unit"] * q, "cpc": (s["pc_unit"] - s["pcnc_unit"]) * q})
    out = out.fillna({c: 0.0 for c in ("cliq", "ci", "ipi", "pcnc", "cpc")})
    out["meses_antes"] = s["meses_antes"].values
    out["com_custo"] = (~out["status_custo"].str.startswith("Sem custo")).astype(int)
    return out
