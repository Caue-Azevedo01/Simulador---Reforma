"""Módulo 2 – resultado completo: despesas e outras receitas da ECD com o efeito do IBS/CBS, somadas ao resultado da operação (módulo 1).

Fluxo:
  1. contas de resultado do balancete da ECD (I155, saldos periódicos) do ano-base: contabil_resultado (dados.db);
  2. vínculo de cada conta a um tratamento (config/despesas_regras.csv → config/despesas_tratamentos.csv), com % de confiança;
     abaixo da confiança mínima, a conta é marcada para revisão manual (painel ou Excel); a revisão fica em despesas_revisao;
  3. multiplicador por tratamento e ano (premissas do módulo 1: alíquotas do cronograma; despesas – o fornecedor mantém o preço
     líquido de tributos; outras receitas – o preço ao cliente é mantido) aplicado ao valor contábil de cada conta;
  4. DRE completa por ano: lucro bruto contábil + variação do módulo 1 + outras receitas e despesas ajustadas → resultado e lucro líquido.
"""
from __future__ import annotations

import re
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .config import Configuracao, _csv, _num

PC_CHEIO = 0.0925                       # PIS/COFINS não cumulativo: crédito sobre o valor da aquisição
TIPOS = ("operacao", "despesa", "receita", "icms_custo", "sem_efeito", "nao_recorrente", "fora")
ORDEM_GRUPOS = ["Outras receitas operacionais", "Despesas com pessoal", "Ocupação", "Utilidades e energia", "Serviços de terceiros",
                "Manutenção e materiais", "Marketing", "Despesas comerciais", "Depreciação e amortização", "Tributos e taxas",
                "Outras despesas", "Provisões e contingências", "Resultado financeiro", "Não operacional"]
GRUPO_OPERACAO, GRUPO_IR, GRUPO_FORA = "Lucro bruto (operação)", "IR e CSLL", "Fora do resultado"
A_IDENTIFICAR = "a_identificar"          # conta que o cliente precisa indicar do que se trata (fora do cálculo do IBS/CBS)


def normaliza(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s.upper()).strip()


# ------------------------------------------------------------------ 1. contas de resultado da ECD
def _acha(cols, *ps, fora=()):
    up = {c: normaliza(c) for c in cols}
    return next((c for c, u in up.items() if all(p in u for p in ps) and not any(f in u for f in fora)), None)


def _um_periodo(v) -> str | None:
    """Um valor de data → AAAA-MM (None se não for data)."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    if isinstance(v, (pd.Timestamp, datetime)):
        return None if pd.isna(v) else f"{v.year:04d}-{v.month:02d}"
    t = re.sub(r"\.0$", "", str(v).strip())
    m = None
    if re.fullmatch(r"\d{8}", t):
        # DDMMAAAA (ECD: DT_INI/DT_FIN) ou AAAAMMDD
        m = (t[4:8], t[2:4]) if t[4:6] in ("19", "20") else ((t[:4], t[4:6]) if t[:2] in ("19", "20") else None)
    elif re.fullmatch(r"\d{1,2}[/\-.]\d{4}", t):            # MM/AAAA
        a, b = re.split(r"[/\-.]", t)
        m = (b, a.zfill(2))
    elif re.fullmatch(r"\d{4}-\d{1,2}", t):                   # AAAA-MM
        a, b = t.split("-")
        m = (a, b.zfill(2))
    elif re.match(r"^\d{4}-\d{2}-\d{2}", t):                  # AAAA-MM-DD (com hora ou não)
        m = (t[:4], t[5:7])
    else:
        d = pd.to_datetime(t, errors="coerce", dayfirst=True)
        m = None if pd.isna(d) else (f"{d.year:04d}", f"{d.month:02d}")
    if not m or not (1 <= int(m[1]) <= 12):
        return None
    return f"{m[0]}-{m[1]}"


def _periodo(s: pd.Series) -> pd.Series:
    """Período (AAAA-MM) de datas em vários formatos: data do Excel, DD/MM/AAAA, DDMMAAAA (ECD), AAAAMMDD, MM/AAAA, AAAA-MM."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.strftime("%Y-%m")
    vals = s.astype(object)
    mapa = {}
    for v in pd.unique(vals):
        try:
            mapa[v] = _um_periodo(v)
        except (TypeError, ValueError):
            mapa[v] = None
    return pd.Series([mapa.get(v) for v in vals], index=s.index, dtype=object)


def extrair_resultado(df: pd.DataFrame, arquivo: str = "") -> pd.DataFrame:
    """Balancete da ECD (I050/I155 – período, conta, descrição, natureza, tipo, nível, débito, crédito) → contas analíticas de
    resultado por mês, com a cadeia de contas sintéticas acima de cada uma (no mesmo período: o plano pode mudar no ano)."""
    from .leitura import numero
    c = dict(periodo=_acha(df.columns, "PER") or _acha(df.columns, "DATA"), conta=_acha(df.columns, "CONTA", fora=("DESC", "NAT", "TIPO", "NIVEL")),
             descricao=_acha(df.columns, "DESC"), tipo=_acha(df.columns, "TIPO"), nivel=_acha(df.columns, "NIVEL"),
             natureza=_acha(df.columns, "NATUREZA"), debito=_acha(df.columns, "DEB"), credito=_acha(df.columns, "CRED"))
    falta = [k for k in ("periodo", "conta", "descricao", "tipo", "debito", "credito") if c[k] is None]
    if falta:
        raise ValueError("colunas não encontradas no balancete: " + ", ".join(falta))
    b = pd.DataFrame({k: (df[v] if v is not None else "") for k, v in c.items()})
    b["conta"] = b["conta"].astype(str).str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True)
    b["periodo"] = _periodo(b["periodo"])
    b["tipo"] = b["tipo"].astype(str).str.strip().str.upper().str[:1]
    b["nivel"] = pd.to_numeric(b["nivel"], errors="coerce")
    b["descricao"] = b["descricao"].astype(str).str.strip()
    b["natureza"] = b["natureza"].astype(str)
    b = b[b["periodo"].notna() & (b["conta"] != "")]
    nat = b["natureza"].str.strip().str.replace(r"\.0$", "", regex=True).str.zfill(2)
    res = nat.str.startswith("04") if c["natureza"] else pd.Series(True, index=b.index)
    if c["natureza"] and len(b) and not res.any():
        warnings.warn("balancete da ECD sem contas de resultado (natureza 04 – COD_NAT): nenhuma conta de despesa ou receita importada; "
                      "confira a coluna de natureza do arquivo", stacklevel=2)
    if not len(b):
        warnings.warn("balancete da ECD sem linhas com período e conta válidos (datas aceitas: DD/MM/AAAA, DDMMAAAA, MM/AAAA, AAAA-MM)",
                      stacklevel=2)
    out = []
    for per, g in b[res].groupby("periodo", sort=True):
        sint = g[g["tipo"] == "S"]
        an = g[g["tipo"] == "A"]
        if an.empty:
            continue
        larg = int(an["conta"].str.len().max())
        # sintéticas "cheias" (mesmo tamanho das analíticas, zeros à direita) e "curtas" (outro plano de contas no mesmo arquivo)
        cheias = [(str(k).rstrip("0") or str(k), n, normaliza(d)) for k, n, d in zip(sint["conta"], sint["nivel"], sint["descricao"]) if len(str(k)) == larg]
        curtas = [(str(k), n, normaliza(d)) for k, n, d in zip(sint["conta"], sint["nivel"], sint["descricao"]) if len(str(k)) != larg]
        cache = {}
        for conta, nivel in zip(an["conta"], an["nivel"]):
            if conta in cache:
                continue
            cad = None
            for cand in (cheias, curtas):
                acima = [(p, n, d) for p, n, d in cand if conta.startswith(p) and p != conta and (pd.isna(nivel) or pd.isna(n) or n < nivel)]
                if acima:
                    melhor = {}
                    for p, n, d in acima:
                        if n not in melhor or len(p) > len(melhor[n][0]):
                            melhor[n] = (p, d)
                    if cad is None or len(max((v[0] for v in melhor.values()), key=len)) > len(max((v[0] for v in cad.values()), key=len)):
                        cad = melhor
            cache[conta] = " > ".join(d for _, (_, d) in sorted(cad.items())) if cad else ""
        deb, cred = numero(an["debito"]), numero(an["credito"])
        out.append(pd.DataFrame({"periodo": per, "conta": an["conta"].values, "descricao": an["descricao"].values,
                                 "nivel": an["nivel"].values, "superiores": an["conta"].map(cache).values,
                                 "valor": (cred - deb).values}))          # valor > 0 aumenta o resultado (receita); < 0 reduz (despesa)
    r = pd.concat(out, ignore_index=True) if out else pd.DataFrame(columns=["periodo", "conta", "descricao", "nivel", "superiores", "valor"])
    r["arquivo"] = str(arquivo)
    return r


def importar_resultado(pasta: Path | str, arquivo: Path | str, df: pd.DataFrame | None = None) -> dict:
    from .documentos import _ler_planilha, conectar
    df = _ler_planilha(arquivo) if df is None else df
    r = extrair_resultado(df, str(arquivo))
    con = conectar(pasta)
    try:
        con.execute("DELETE FROM contabil_resultado")
        banco.gravar(con, "contabil_resultado", r)
        con.commit()
    finally:
        con.close()
    return dict(contas=int(r["conta"].nunique()), meses=sorted(r["periodo"].unique().tolist()))


def contas_resultado(pasta: Path | str, ano: int | None = None) -> pd.DataFrame:
    """Contas de resultado do ano-base, somadas no ano. Se o balancete foi importado antes do módulo 2, relê o mesmo arquivo."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        n = con.execute("SELECT COUNT(*) FROM contabil_resultado").fetchone()[0]
        arq = con.execute("SELECT arquivo FROM contabil_mensal LIMIT 1").fetchone()
    finally:
        con.close()
    if not n and arq and arq[0] and Path(arq[0]).exists():
        importar_resultado(pasta, arq[0])
    con = conectar(pasta)
    try:
        r = banco.ler(con, "SELECT * FROM contabil_resultado")
    finally:
        con.close()
    if r.empty:
        return r
    if ano is None:
        ano = int(r["periodo"].str[:4].astype(int).mode().iloc[0])
    r = r[r["periodo"].str[:4] == str(ano)]
    ult = r.sort_values("periodo").groupby("conta").last()
    g = r.groupby("conta").agg(valor=("valor", "sum"), meses=("periodo", "nunique"), primeiro=("periodo", "min"), ultimo=("periodo", "max"))
    g["descricao"] = ult["descricao"]; g["superiores"] = ult["superiores"]
    g = g.reset_index()
    g["ano"] = ano
    return g[["conta", "descricao", "superiores", "valor", "meses", "primeiro", "ultimo", "ano"]]


# ------------------------------------------------------------------ 2. vínculo (classificação) com confiança
PARAM_TRAT = ("creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "reducao", "icms_na_base_pc", "fracao_simples",
              "estorno_mix", "estorno_icms_hoje")


def chave_ligada(cfg: Configuracao, nome: str) -> bool:
    """Parâmetro geral 0/1 (ausente = ligado)."""
    return not nome or cfg.gerais_num(nome, 1.0) != 0


TRAT_ALUGUEL_PJ = "aluguel_imovel_pj"
PR_CLASSES = ("loc_pr_integrou", "loc_pr")   # partes relacionadas: as demais classes têm proporção própria; loc_pr fecha os 100%


def classes_locacao(cfg: Configuracao | None = None) -> pd.DataFrame:
    """Classes de locador do aluguel de imóvel PJ (locacao_classes.csv da config do projeto), índice = classe, com os parâmetros efetivos:
    • proporção de loc_pr_integrou = share_pr_integrou e de loc_pr = 1 − demais classes − share (nunca negativa);
    • crédito de PIS/COFINS de hoje de loc_pr_integrou = credito_pc_hoje_pr_integrou (1 = como a EFD mostra, crédito tomado – oficial;
      0 = sem crédito, como manda a Lei 10.865, art. 31, §3º);
    • fração do crédito de loc_art487 = credito_locatario_art487.
    Vazio sem o arquivo."""
    cfg = cfg or Configuracao()
    if not cfg.existe("locacao_classes.csv"):
        return pd.DataFrame()
    lc = cfg.ler("locacao_classes.csv")
    for c in ("proporcao", "credito_pc_atual", "pc_embutido", "creditavel", "fracao_credito", "reducao"):
        lc[c] = _num(lc[c])
    lc = lc.set_index("classe")
    sh = cfg.gerais_num("share_pr_integrou", float(lc.at["loc_pr_integrou", "proporcao"]) if "loc_pr_integrou" in lc.index else 0.5)
    if "loc_pr_integrou" in lc.index:
        lc.at["loc_pr_integrou", "proporcao"] = sh
        lc.at["loc_pr_integrou", "credito_pc_atual"] = cfg.gerais_num("credito_pc_hoje_pr_integrou", 1.0)
    if "loc_pr" in lc.index:
        outras = float(lc.loc[[k for k in lc.index if k not in PR_CLASSES], "proporcao"].sum())
        lc.at["loc_pr", "proporcao"] = max(1.0 - outras - sh, 0.0)
    if "loc_art487" in lc.index:
        lc.at["loc_art487", "fracao_credito"] = cfg.gerais_num("credito_locatario_art487", 0.0)
    return lc


def usa_classes_locacao(cfg: Configuracao) -> bool:
    return cfg.gerais_num("usar_classes_locacao", 0.0) == 1 and len(classes_locacao(cfg)) > 0


def tratamentos(cfg: Configuracao | None = None, efetivo: bool = True) -> pd.DataFrame:
    """Tratamentos de config/despesas_tratamentos.csv. Com efetivo=True, já com as chaves de parametros_gerais aplicadas:
    • tratamento com `liga` desligado usa os parâmetros (e o tipo) do `alternativo`;
    • creditavel = creditável da tabela × fração do Simples × condição (produto dos parâmetros de `condicao_credito`, ex.:
      convenção coletiva × parcela da empresa no plano de saúde);
    • Tema 69: com icms_na_base_pc = 1, o PIS/COFINS embutido sai da base do ICMS (pc_embutido × (1 − ICMS)) e o crédito de
      PIS/COFINS de hoje também (base_cred_pc = 1 − ICMS, Lei 14.592/2023)."""
    cfg = cfg or Configuracao()
    t = cfg.ler("despesas_tratamentos.csv")
    lc = classes_locacao(cfg)
    if len(lc):                             # classes de locador do aluguel de imóvel PJ (config/locacao_classes.csv) como tratamentos
        t = pd.concat([t, pd.DataFrame({"tratamento": lc.index, "tipo": "despesa", "grupo_padrao": "Ocupação",
                                        "creditavel": (lc["creditavel"] * lc["fracao_credito"]).map(str), "credito_pc_atual": lc["credito_pc_atual"].map(str),
                                        "pc_embutido": lc["pc_embutido"].map(str), "iss_icms_embutido": "0", "reducao": lc["reducao"].map(str),
                                        "descricao": lc["descricao"], "base_legal": lc["base_legal"]})], ignore_index=True).fillna("")
    for c, pad in (("icms_na_base_pc", "0"), ("fracao_simples", "1"), ("estorno_mix", "0"), ("estorno_icms_hoje", "0"),
                   ("condicao_credito", ""), ("liga", ""), ("alternativo", "")):
        if c not in t.columns:
            t[c] = pad
    t["fracao_simples"] = t["fracao_simples"].replace("", "1")
    for c in PARAM_TRAT:
        t[c] = _num(t[c])
    t = t.set_index("tratamento")
    if not efetivo:
        return t
    t["situacao"] = ""
    for k in t.index:
        lg, alt = str(t.at[k, "liga"]).strip(), str(t.at[k, "alternativo"]).strip()
        if lg and alt in t.index and not chave_ligada(cfg, lg):
            for c in PARAM_TRAT + ("tipo",):
                t.at[k, c] = t.at[alt, c]
            t.at[k, "condicao_credito"] = t.at[alt, "condicao_credito"]
            t.at[k, "situacao"] = f"desligado ({lg} = 0): calcula como {alt}"
    if not chave_ligada(cfg, "tema69_pis_cofins_sem_icms"):
        t["icms_na_base_pc"] = 0.0
    t["pc_embutido_tabela"] = t["pc_embutido"]
    t["base_cred_pc"] = np.where(t["icms_na_base_pc"] == 1, 1 - t["iss_icms_embutido"], 1.0)
    t["pc_embutido"] = t["pc_embutido_tabela"] * t["base_cred_pc"]
    if not chave_ligada(cfg, "fracao_simples_ativa"):
        t["fracao_simples"] = 1.0
    t["condicao"] = [float(np.prod([cfg.gerais_num(p_.strip(), 1.0) for p_ in str(cc).split("*") if p_.strip()])) if str(cc).strip() else 1.0
                     for cc in t["condicao_credito"]]
    t["creditavel_tabela"] = t["creditavel"]
    t["creditavel"] = t["creditavel_tabela"] * t["fracao_simples"] * t["condicao"]
    return t


def regras(cfg: Configuracao | None = None) -> pd.DataFrame:
    cfg = cfg or Configuracao()
    r = cfg.ler("despesas_regras.csv")
    r["ordem"] = _num(r["ordem"]); r["confianca"] = _num(r["confianca"])
    return r.sort_values("ordem", kind="stable").reset_index(drop=True)


def _padrao(expr: str):
    """'A+B|C' → lista de alternativas, cada uma lista de termos (todos têm de aparecer, no início de uma palavra; termos de até 4
    letras, como GAS, ISS, PIS, EPI, só como palavra inteira – GAS não casa com GASTOS)."""
    alts = [a for a in (normaliza(x) for x in str(expr or "").split("|")) if a]
    return [[re.compile(r"(?<![A-Z0-9])" + re.escape(t.strip()) + (r"(?![A-Z0-9])" if len(t.strip()) <= 4 else ""))
             for t in a.split("+") if t.strip()] for a in alts]


def _casa(pads, texto: str) -> bool:
    return any(all(p.search(texto) for p in alt) for alt in pads)


def classificar(contas: pd.DataFrame, cfg: Configuracao | None = None, revisao: pd.DataFrame | None = None) -> pd.DataFrame:
    """Tratamento, grupo da DRE e confiança de cada conta. A primeira regra que casa (palavras na descrição da conta, contexto nas
    contas sintéticas acima dela, exceto) vale. A revisão manual (despesas_revisao) prevalece e tem confiança 100%."""
    cfg = cfg or Configuracao()
    trat = tratamentos(cfg)
    rg = regras(cfg)
    comp = [(r, _padrao(r.palavras), _padrao(r.contexto), _padrao(r.exceto)) for r in rg.itertuples()]
    lim = cfg.gerais_num("confianca_minima_despesas", 0.7)
    out = []
    for c in contas.itertuples():
        d, s = normaliza(c.descricao), normaliza(c.superiores)
        achou = None
        for r, pal, ctx, exc in comp:
            if pal and not _casa(pal, d):
                continue
            if ctx and not _casa(ctx, s):
                continue
            if exc and _casa(exc, d):
                continue
            achou = r
            break
        tr = achou.tratamento if achou is not None else "servico_pj"
        out.append(dict(conta=c.conta, tratamento=tr, grupo_dre=(achou.grupo_dre if achou is not None and achou.grupo_dre else
                                                                  trat.loc[tr, "grupo_padrao"]),
                        confianca=float(achou.confianca) if achou is not None else 0.2,
                        regra=(f"{int(achou.ordem)}: " + (achou.palavras or (f"pelo grupo: {achou.contexto}" if achou.contexto else "sem regra")))
                        if achou is not None else "sem regra",
                        observacao=achou.observacao if achou is not None else "", origem="regra"))
    cl = contas.merge(pd.DataFrame(out), on="conta", how="left")
    if revisao is not None and len(revisao):
        rv = revisao.set_index("conta")
        m = cl["conta"].isin(rv.index)
        for ix in cl.index[m]:
            k = cl.at[ix, "conta"]
            t_ = str(rv.at[k, "tratamento"] or "").strip()
            if t_ in trat.index:
                cl.at[ix, "tratamento"] = t_
                g_ = str(rv.at[k, "grupo_dre"] or "").strip() if "grupo_dre" in rv.columns else ""
                antes = cl.at[ix, "grupo_dre"]
                manter = trat.loc[t_, "tipo"] not in ("operacao", "fora") and antes not in (GRUPO_OPERACAO, GRUPO_FORA)
                cl.at[ix, "grupo_dre"] = g_ or (antes if manter else trat.loc[t_, "grupo_padrao"])   # saiu da operação: grupo do tratamento
                cl.at[ix, "confianca"] = 1.0
                cl.at[ix, "origem"] = "revisão manual"
    cl["tipo"] = cl["tratamento"].map(trat["tipo"])
    cl["revisar"] = (cl["confianca"] < lim) & (cl["valor"].abs() >= 0.5)
    return cl


def revisao(pasta: Path | str) -> pd.DataFrame:
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame(columns=["conta", "tratamento", "grupo_dre", "revisado_em"])
    con = conectar(pasta)
    try:
        return banco.ler(con, "SELECT * FROM despesas_revisao")
    finally:
        con.close()


def salvar_revisao(pasta: Path | str, itens: dict[str, tuple[str, str]]) -> None:
    """itens = {conta: (tratamento, grupo_dre)}; tratamento vazio desfaz a revisão da conta."""
    from .documentos import conectar
    con = conectar(pasta)
    try:
        agora = datetime.now().isoformat(timespec="seconds")
        for conta, (t_, g_) in itens.items():
            if t_:
                con.execute("INSERT OR REPLACE INTO despesas_revisao (conta, tratamento, grupo_dre, revisado_em) VALUES (?, ?, ?, ?)",
                            (conta, t_, g_ or "", agora))
            else:
                con.execute("DELETE FROM despesas_revisao WHERE conta = ?", (conta,))
        con.commit()
    finally:
        con.close()


def vinculo(pasta: Path | str, cfg: Configuracao | None = None, ano: int | None = None) -> pd.DataFrame:
    c = contas_resultado(pasta, ano)
    if c.empty:
        return c
    return classificar(c, cfg, revisao(pasta))


# ------------------------------------------------------------------ 3. multiplicadores por tratamento e ano
def multiplicadores(cfg: Configuracao | None = None, anos: list[int] | None = None) -> pd.DataFrame:
    """Valor do ano = valor contábil do ano-base × multiplicador. Por R$ 1 do ano-base:
    despesa: G0 = 1/(1 − 9,25%·créd. PIS/COFINS atual); preço líquido B = G0·(1 − PIS/COFINS embutido − ISS/ICMS embutido);
             no ano: V = B/(1 − PC·vigente − ISS/ICMS·fator ICMS); IBS/CBS = k·V·(1 − ISS/ICMS·fator); k = (CBS+IBS)·(1 − redução)
             (zero no ano de teste compensável); despesa = V + IBS/CBS·(1 − creditável) − 9,25%·créd. atual·PC vigente·V.
    receita: preço ao cliente mantido: V = 1/(1 + k·(1 − ISS·fator)); líquido = V·(1 − PC·vigente − ISS·fator); o efeito é a variação
             do líquido frente ao ano-base (1 − PC − ISS), somada ao valor contábil (os tributos da receita ficam nas contas próprias).
    icms_custo: × fator do ICMS do ano.  sem_efeito: × 1."""
    cfg = cfg or Configuracao()
    par = cfg.parametros_anos().set_index("ano")
    anos = anos or list(par.index)
    trat = tratamentos(cfg)
    rows = []
    for t_, r in trat.iterrows():
        for a in anos:
            p = par.loc[a]
            f, pcv = float(p["fator_icms"]), float(p["pis_cofins_vigente"])
            k = 0.0 if p["teste_compensavel"] else (float(p["cbs"]) + float(p["ibs"])) * (1 - r["reducao"])
            pce, ii, cpa, cr = r["pc_embutido"], r["iss_icms_embutido"], r["credito_pc_atual"] * r["base_cred_pc"], r["creditavel"]
            mult = {"sem_efeito": 1.0, "icms_custo": f}.get(r["tipo"], np.nan)
            cred = deb = 0.0
            if r["tipo"] == "despesa":
                g0 = 1 / (1 - PC_CHEIO * cpa)
                b = g0 * (1 - pce - ii)
                v = b / (1 - pce * pcv - ii * f)
                tr_ = k * v * (1 - ii * f)
                cred = cr * tr_
                mult = v + tr_ - cred - PC_CHEIO * cpa * pcv * v
            elif r["tipo"] == "receita":
                v = 1 / (1 + k * (1 - ii * f))
                deb = k * v * (1 - ii * f)
                mult = 1 + v * (1 - pce * pcv - ii * f) - (1 - pce - ii)
            rows.append(dict(tratamento=t_, ano=int(a), multiplicador=mult, cbs_ibs_credito=cred, cbs_ibs_debito=deb))
    return pd.DataFrame(rows)


# ------------------------------------------------------------------ 4. resultado completo
def calcular(cl: pd.DataFrame, cfg: Configuracao | None = None, anos: list[int] | None = None) -> pd.DataFrame:
    """Conta × ano: valor ajustado, efeito (valor do ano − valor contábil; > 0 melhora o resultado), créditos e débitos de IBS/CBS."""
    m = multiplicadores(cfg, anos)
    x = cl[["conta", "descricao", "tratamento", "tipo", "grupo_dre", "valor"]].merge(m, on="tratamento", how="left")
    calc = x["tipo"].isin(["despesa", "receita", "icms_custo", "sem_efeito"])
    x["valor_ano"] = np.where(calc, x["valor"] * x["multiplicador"], x["valor"])
    x["efeito"] = x["valor_ano"] - x["valor"]
    x["cbs_ibs_credito"] = np.where(x["tipo"] == "despesa", -x["valor"] * x["cbs_ibs_credito"], 0.0)   # despesa: valor < 0
    x["cbs_ibs_debito"] = np.where(x["tipo"] == "receita", x["valor"] * x["cbs_ibs_debito"], 0.0)
    return x


def resultado_modulo1(con_sim) -> pd.DataFrame:
    t = banco.ler(con_sim, "SELECT ano, receita_bruta, lucro_bruto FROM resultado_agregado WHERE dimensao = 'total' ORDER BY ano")
    fator = 1.0
    if banco.existe(con_sim, "base_info"):
        fator = float(banco.ler(con_sim, "SELECT fator_dre FROM base_info")["fator_dre"].iloc[0] or 1)
    t[["receita_bruta", "lucro_bruto"]] *= fator
    return t.set_index("ano")


def dre_completa(cl: pd.DataFrame, calc: pd.DataFrame, m1: pd.DataFrame, cfg: Configuracao | None = None) -> pd.DataFrame:
    """Linhas × anos. Lucro bruto = contábil do ano-base + variação do módulo 1 (e a extrapolação para a receita fora da base
    simulada, se ligada); demais linhas = valor contábil ajustado pelo multiplicador; IR/CSLL = contábil − alíquota × variação."""
    cfg = cfg or Configuracao()
    anos = sorted(int(a) for a in m1.index)
    a0 = anos[0]
    lb0 = float(cl.loc[cl["tipo"] == "operacao", "valor"].sum())
    desc_n = cl["descricao"].map(normaliza)
    eh_rec = (cl["tipo"] == "operacao") & desc_n.str.contains("RECEITA", regex=False) & ~desc_n.str.contains("DEDU", regex=False)
    rec_ctb = float(cl.loc[eh_rec, "valor"].sum())                      # receita bruta de vendas contábil
    rb_sim = float(m1.loc[a0, "receita_bruta"])
    extrap = cfg.gerais_num("extrapolar_cobertura_resultado", 1.0) > 0
    fator_cob = rec_ctb / rb_sim if rb_sim and extrap else 1.0
    aliq_ir = cfg.gerais_num("aliquota_ir_csll", 0.34)
    lin = []

    def add(rot, vals, nivel=1, tipo="valor"):
        lin.append(dict(linha=rot, nivel=nivel, tipo=tipo, **{str(a): v for a, v in zip(anos, vals)}))

    d1 = [float(m1.loc[a, "lucro_bruto"] - m1.loc[a0, "lucro_bruto"]) for a in anos]
    add(f"Lucro bruto contábil {a0} (ECD: vendas − deduções − CMV, com bonificações e perdas)", [lb0] * len(anos), 1)
    add("(+/−) Variação do lucro bruto – módulo 1 (base simulada de vendas e compras)", d1, 2)
    dx = [v * (fator_cob - 1) for v in d1]
    add(f"(+/−) Extrapolação para as vendas fora da base simulada (× {fator_cob - 1:.1%} da variação)".replace(".", ","), dx, 2)
    lb = [lb0 + a + b for a, b in zip(d1, dx)]
    add("(=) Lucro bruto", lb, 0, "subtotal")
    piv = calc[calc["tipo"].isin(["despesa", "receita", "icms_custo", "sem_efeito"]) & (calc["grupo_dre"] != GRUPO_IR)] \
        .pivot_table(index="grupo_dre", columns="ano", values="valor_ano", aggfunc="sum").reindex(columns=anos).fillna(0.0)
    grupos = [g for g in ORDEM_GRUPOS if g in piv.index] + [g for g in piv.index if g not in ORDEM_GRUPOS]
    op = [g for g in grupos if g not in ("Resultado financeiro", "Não operacional")]
    tot_op = piv.loc[op].sum() if op else pd.Series(0.0, index=anos)
    for g in op:
        add(g, piv.loc[g].tolist(), 2)
    ro = [l + float(tot_op[a]) for l, a in zip(lb, anos)]
    add("(=) Resultado operacional", ro, 0, "subtotal")
    rf = [g for g in ("Resultado financeiro", "Não operacional") if g in piv.index]
    for g in rf:
        add(g, piv.loc[g].tolist(), 2)
    rai = [r + float(piv.loc[rf, a].sum() if rf else 0.0) for r, a in zip(ro, anos)]
    add("(=) Resultado antes do IR e da CSLL", rai, 0, "subtotal")
    ir0 = float(cl.loc[cl["grupo_dre"] == GRUPO_IR, "valor"].sum())
    ir = [ir0 - aliq_ir * (r - rai[0]) for r in rai]
    add(f"(−) IR e CSLL ({a0} contábil; nos demais anos, {aliq_ir:.0%} sobre a variação do resultado)", ir, 2)
    ll = [r + i for r, i in zip(rai, ir)]
    add("(=) Lucro líquido", ll, 0, "subtotal")
    add("Margem líquida (% da receita bruta de vendas contábil)", [v / rec_ctb if rec_ctb else np.nan for v in ll], 1, "pct")
    # variações
    add("Variação do lucro líquido frente ao ano-base", [v - ll[0] for v in ll], 1, "variacao")
    add("   da qual: operação (vendas e compras – módulo 1)", [(a + b) * (1 - aliq_ir) for a, b in zip(d1, dx)], 2, "variacao")
    ef = calc[calc["grupo_dre"] != GRUPO_IR].groupby("ano")["efeito"].sum().reindex(anos).fillna(0.0)
    add("   da qual: despesas e outras receitas (módulo 2)", [float(ef[a]) * (1 - aliq_ir) for a in anos], 2, "variacao")
    # memória fiscal
    cred = calc.groupby("ano")["cbs_ibs_credito"].sum().reindex(anos).fillna(0.0)
    deb = calc.groupby("ano")["cbs_ibs_debito"].sum().reindex(anos).fillna(0.0)
    add("Memória: créditos de CBS/IBS sobre despesas (reduzem o tributo a recolher)", cred.tolist(), 1, "memoria")
    add("Memória: débitos de CBS/IBS sobre outras receitas", deb.tolist(), 1, "memoria")
    return pd.DataFrame(lin)


def resumo_vinculo(cl: pd.DataFrame) -> dict:
    v = cl[~cl["tipo"].isin(["fora"])]
    tot = float(v["valor"].abs().sum()) or 1.0
    rev = v[v["revisar"]]
    return dict(contas=int(len(v)), a_revisar=int(len(rev)), valor_a_revisar=float(rev["valor"].abs().sum()), pct_a_revisar=float(rev["valor"].abs().sum()) / tot,
                revisadas=int((v["origem"] == "revisão manual").sum()), confianca_media=float((v["confianca"] * v["valor"].abs()).sum() / tot))
