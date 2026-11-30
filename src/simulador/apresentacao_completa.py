"""Apresentação do módulo 2 em PowerPoint (identidade visual BMS): DRE consolidada do cliente com a reforma tributária.

Foco: categorizar as contas da ECD, mostrar o crédito adicional de IBS/CBS sobre as outras despesas e o débito sobre as outras
receitas, e levar tudo a uma DRE única (operação + outras despesas e receitas) ano a ano, nos dois cenários de receita
(A · receita bruta estática; B · receita líquida estática), com indicadores e a explicação do que gera cada impacto.
Os números vêm de `resultado_completo.montar` – os mesmos do Excel (que traz o cálculo em fórmulas).
"""
from __future__ import annotations

import re

from datetime import date
from pathlib import Path

import pandas as pd
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from .despesas import normaliza
from .apresentacao import CAPA, GOLD, GREEN, LIGHT, LOGO_COR, MESES, MUTED, NAVY, NAVY_L, RED, WHITE, Deck, beneficios_txt, br, curto, salvar_pptx
from .apresentacao import pp as _pp
from .config import Configuracao
from .despesas import A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, resumo_vinculo, tratamentos
from .dre_consolidada import CENARIOS
from .resultado_completo import contas_a_identificar, montar


GANHO = "Ganho no resultado das outras despesas e receitas"
EBIT = "Resultado operacional (EBIT)"


def _corta(texto, n: int) -> str:
    t = str(texto or "").strip()
    return t if len(t) <= n else t[:n - 1].rsplit(" ", 1)[0].rstrip(" –-,;(") + "…"


def _m(v: float) -> str:
    """R$ milhões com 2 casas, sinal de menos tipográfico."""
    return ("−" if v < -0.005e6 else "") + br(abs(v) / 1e6, 2)


def pp(x: float, d: int = 2) -> str:
    """Percentual com 2 casas (padrão da apresentação consolidada)."""
    return _pp(x, d)


def _capa(d: Deck, cliente: str, base: str) -> None:
    s = d.prs.slides.add_slide(d.layout); d.n += 1
    d.registro.append((s, "capa", None))
    s.background.fill.solid(); s.background.fill.fore_color.rgb = CAPA
    d.box(s, 0, 0, 13.333, 0.1, GOLD, radius=False); d.box(s, 0, 7.4, 13.333, 0.1, GOLD, radius=False)
    d.box(s, 5.1, 0.95, 3.13, 1.85, WHITE)
    d.logo(s, LOGO_COR, 5.365, 1.54, 2.6)
    d.box(s, 5.92, 3.3, 1.5, 0.03, GOLD, radius=False)
    d.tb(s, 0.8, 3.6, 11.73, 0.5, "SIMULAÇÃO DA REFORMA TRIBUTÁRIA DO CONSUMO:", size=22, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.15, 11.73, 0.7, "DRE consolidada: crédito e débito de IBS/CBS até o resultado operacional", size=30, bold=True, color=WHITE,
         align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.95, 11.73, 0.45, cliente.upper(), size=17, bold=True, color=NAVY_L, align=PP_ALIGN.CENTER)
    pill = d.box(s, 3.67, 5.55, 6.0, 0.45, CAPA, line=GOLD); pill.adjustments[0] = 0.5
    d.tb(s, 3.67, 5.55, 6.0, 0.45, "SIMULAÇÃO SUJEITA À VALIDAÇÃO DE PREMISSAS", size=13, bold=True, color=GOLD, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)
    d.tb(s, 0.8, 6.2, 11.73, 0.4, f"Base: {base}  |  {MESES[date.today().month - 1].capitalize()} de {date.today().year}", size=13,
         color=RGBColor(0xC9, 0xD3, 0xE3), align=PP_ALIGN.CENTER)


def _verbo(v: float, tol: float = 1e-9) -> str:
    """Verbo pelo sinal da variação: sobe / cai / não muda."""
    return "sobe" if v > tol else ("cai" if v < -tol else "não muda")


def _mov(v: float, fmt) -> str:
    """“sobe R$ x mi” / “cai R$ x mi” / “fica praticamente estável” (abaixo de R$ 0,005 mi)."""
    return "fica praticamente estável" if abs(v) < 0.005e6 else f"{_verbo(v)} {fmt(v).lstrip('+−')}"


def _origem_ebit(dE: float, dlb: float, ganho: float) -> str:
    """De onde vem a variação do EBIT (lucro bruto x outras despesas e receitas), sem supor o sinal nem o tamanho de cada parte."""
    sg_ = lambda v: ("+" if v >= 0 else "−") + f"R$ {_m(abs(v))} mi"
    if abs(dE) < 0.005e6:
        return f"o EBIT praticamente não muda: lucro bruto {sg_(dlb)} e outras despesas e receitas {sg_(ganho)}."
    if abs(dlb) >= 0.8 * abs(dE) and (dlb >= 0) == (dE >= 0) and abs(ganho) <= 0.2 * abs(dE):
        return f"quase toda a variação vem do lucro bruto (operação, {sg_(dlb)}); as outras despesas e receitas somam {sg_(ganho)}."
    return f"variação = lucro bruto {sg_(dlb)} + outras despesas e receitas {sg_(ganho)}."


def _esquerda(tb_, col: int, n: int) -> None:
    for i in range(n):
        tb_.cell(i, col).text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT


POR_PAGINA_DRE = 28


def _slide_dre(d: Deck, R: dict, cen: str, anos_mostra: list[int], titulo: str, com_expl: bool = True) -> None:
    """DRE em uma ou mais páginas (até POR_PAGINA_DRE linhas cada; a página não termina num grupo sem as linhas dele)."""
    dre = R[cen]["dre"]
    pags, atual = [], []
    for i in range(len(dre)):
        atual.append(i)
        prox_grupo = i + 1 < len(dre) and dre.iloc[i + 1]["nivel"] != 2
        if len(atual) >= POR_PAGINA_DRE - 6 and prox_grupo or len(atual) >= POR_PAGINA_DRE:
            pags.append(atual); atual = []
    if atual:
        pags.append(atual)
    for n_p, idx in enumerate(pags, 1):
        tit = titulo + (f" ({n_p}/{len(pags)})" if len(pags) > 1 else "")
        _slide_dre_pag(d, R, cen, anos_mostra, tit, com_expl, dre.iloc[idx])


def _slide_dre_pag(d: Deck, R: dict, cen: str, anos_mostra: list[int], titulo: str, com_expl: bool, dre) -> None:
    sub = "DRE gerencial do cliente (grupo e detalhamento de cada conta). " if "ger" in str(R.get("estrutura", "")) else ""
    s = d.slide("DRE consolidada", titulo, f"{sub}{CENARIOS[cen]}. R$ milhões. ECD de {R['anos'][0]} = cenário atual.")
    linhas, dest = [], []
    for x in dre.itertuples():
        rot = ("   " if x.nivel == 2 else "") + _corta(x.linha.replace("(=) ", "= ").replace("(−) ", "− "), 44)
        lin = [rot] + [_m(float(dre.at[x.Index, a])) for a in anos_mostra]
        if com_expl:
            lin.append(_corta(x.explicacao, 100) or " ")
        linhas.append(lin); dest.append(x.tipo in ("subtotal", "grupo"))
    n = len(linhas)
    wn = 1.05 if com_expl else 1.45
    larg = [3.2] + [wn] * len(anos_mostra)
    if com_expl:
        larg.append(12.1 - sum(larg))
    else:
        larg[0] = 12.1 - wn * len(anos_mostra)
    cab = ["Linha"] + [str(a) for a in anos_mostra] + (["O que gera o impacto"] if com_expl else [])
    tb_ = d.tabela(s, 0.6, 1.74, 12.1, min(0.172 * (n + 1), 5.2), cab, linhas, larg, size=8, destaque=lambda i: dest[i],
                   cores=lambda i, j: MUTED if com_expl and j == len(cab) - 1 else None)
    if com_expl:
        _esquerda(tb_, len(cab) - 1, n + 1)
    from pptx.util import Inches
    for i, row in enumerate(tb_.rows):            # linhas finas: a DRE inteira cabe no slide
        row.height = Inches(0.172)
        for c in row.cells:
            c.margin_top = c.margin_bottom = Inches(0.01)



def _leitura_ab(d: Deck, s, y: float, txt: str, rotulo: str = "Leitura", size: int = 12, h: float | None = None) -> None:
    """Explicação do slide (receita bruta estática)."""
    d.tb(s, 0.6, y, 12.1, h or (7.0 - y), [[(f"{rotulo}: ", {"bold": True, "color": NAVY}), (txt, {})]], size=size)


def _subtexto(tb_, i: int, texto: str, tam: int = 8) -> None:
    """Segunda linha, em fonte pequena e cinza, na 1ª coluna da linha i (detalhe do que há no grupo)."""
    from pptx.util import Pt
    if not texto:
        return
    tf = tb_.cell(i, 0).text_frame
    p = tf.add_paragraph()
    r = p.add_run(); r.text = texto; r.font.size = Pt(tam); r.font.color.rgb = MUTED; r.font.italic = True


def gerar_pptx_completo(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "",
                        modelo: str = "resumido") -> Path:
    """modelo = "resumido" (anos-chave: ano-base, 2027 e regime pleno) ou "completo" (acrescenta a DRE e os indicadores de todos os
    anos nos dois cenários e a lista inteira de contas a identificar)."""
    from pptx.util import Inches
    cfg = cfg or Configuracao(projeto=Path(pasta)); destino = Path(destino)
    COMPLETO = modelo == "completo"
    R = montar(pasta, cfg)
    cl, calc, anos = R["cl"], R["calc"], R["anos"]
    a0, a1 = anos[0], anos[-1]
    F = int(cfg.gerais_num("ano_comparacao", 2027))
    F = F if F in anos else anos[min(2, len(anos) - 1)]
    A3 = list(dict.fromkeys([a0, F, a1]))
    trat = tratamentos(cfg)
    rv = resumo_vinculo(cl)
    par = cfg.parametros_anos().set_index("ano")
    IA = R["A"]["indicadores"].set_index("indicador")
    APA = R["A"]["apuracao"]
    renov = cfg.gerais_num("renovacao_imobilizado_ano", 0.1)
    # aluguel em imóvel que já integrou o patrimônio (classe loc_pr_integrou): só com valor o texto cita o PIS/COFINS perdido nele
    loc_pr = float(calc.loc[calc["tratamento"] == "loc_pr_integrou", "valor"].abs().sum()) if "tratamento" in calc else 0.0
    perdido_aluguel = ", menos o PIS/COFINS perdido no aluguel de imóveis que já integraram o patrimônio" if loc_pr > 0.5e3 else ""
    # anexos de redução e alíquota zero com receita no módulo 1 (para não citar o que o cliente não vende)
    try:
        from . import banco
        _con = banco.conectar(Path(pasta) / "simulador.db", base=False)
        try:
            ben_txt = beneficios_txt(_con, cfg)
        finally:
            _con.close()
    except Exception:  # noqa: BLE001
        ben_txt = ""
    d = Deck(f"{cliente or 'Cliente'} · DRE consolidada com a reforma tributária (operação + outras despesas e receitas) · BMS Consultoria Tributária".strip(" ·"))
    _capa(d, cliente or "Cliente", f"ECD {a0} e simulação da operação")

    # ---- premissas (no começo)
    s = d.slide("Premissas", "Premissas do resultado consolidado")
    itens = [
        f"DRE de {a0}: contas de resultado da ECD (cenário atual). Vendas, tributos sobre vendas e CMV de cada ano = valor contábil de {a0} × "
        "variação da simulação das vendas e compras (módulo 1).",
        "Receita bruta estática (mesma métrica do módulo 1): o preço ao consumidor é mantido; a receita líquida varia com a troca dos "
        "tributos.",
        "Compras e despesas: o fornecedor mantém o preço líquido de tributos. Os tributos embutidos que acabam saem do custo (IPI e PIS/COFINS "
        "monofásico em 2027, ICMS-ST e ICMS de 2029 a 2033); o IBS/CBS cobrado gera crédito conforme o tratamento.",
        "Outras receitas: débito de IBS/CBS por fora.",
        (f"Depreciação: o crédito de IBS/CBS entra conforme o imobilizado é renovado ({br(renov * 100, 0)}% ao ano a partir de 2027)."
         if renov > 0 else "Depreciação: sem crédito de IBS/CBS na simulação (renovação do imobilizado não considerada – chave "
                           "renovacao_imobilizado_ano = 0)."),
        "A DRE para no resultado operacional (EBIT), depois das outras despesas e receitas: o foco são os tributos indiretos. Resultado "
        "financeiro e IR/CSLL ficam fora; receitas não recorrentes ficam pelo valor contábil, sem efeito.",
        "Alíquotas: cronograma da LC 214/2025 (teste em 2026, CBS em 2027, IBS gradual de 2029 a 2032, regime pleno em 2033); volume e "
        "estrutura de despesas do ano-base constantes. Crédito das despesas mantido mesmo com vendas em alíquota zero (tabela oficial da Receita).",
        "Tributos no balanço: cada saldo a recuperar ou a recolher acompanha o fluxo do próprio tributo no ano.",
        "O Excel que acompanha traz o cálculo conta a conta e ano a ano em fórmulas.",
    ]
    d.tb(s, 0.6, 1.75, 12.1, 5.2, [[("•  ", {"color": GOLD, "bold": True}), (t_, {})] for t_ in itens], size=12)

    # ---- metodologia
    s = d.slide("Metodologia", "Como chegamos à DRE com a reforma",
                "Três passos sobre a contabilidade do cliente (ECD) e a simulação das vendas e compras (módulo 1).")
    passos = [("1", "Categorizar as contas da ECD",
               [[(f"Cada uma das {rv['contas']} contas de resultado de {a0} recebe um tratamento de IBS/CBS: operação (vendas e CMV), despesa que "
                  "gera crédito, despesa sem crédito, outra receita que gera débito, ICMS que acaba ou sem efeito.", {})]]),
              ("2", "Calcular o crédito e o débito adicional",
               [[("Despesas: o fornecedor mantém o preço líquido e passa a cobrar IBS/CBS, que a empresa credita conforme a regra da LC 214/2025 "
                  "(hoje, só parte das despesas gera crédito de PIS/COFINS). Outras receitas: débito de IBS/CBS por fora.", {})]]),
              ("3", "Montar a DRE ano a ano",
               [[(f"Operação (módulo 1) + outras despesas e receitas até o resultado operacional (EBIT), de {a0} a {a1}, com a receita bruta estática "
                  "(preço ao consumidor mantido – mesma métrica do módulo 1).", {})]])]
    for k, (n_, t_, x_) in enumerate(passos):
        y = 1.9 + k * 1.6
        d.circ(s, 0.7, y + 0.1, 0.7, NAVY, n_, 20)
        d.tb(s, 1.6, y, 10.8, 0.4, t_, size=17, bold=True, color=NAVY)
        d.tb(s, 1.6, y + 0.42, 10.8, 1.15, x_, size=13)

    # ---- categorização (sem IR/CSLL: tributo sobre o lucro, fora do IBS/CBS)
    s = d.slide("Categorização", f"Contas de resultado da ECD de {a0} por efeito de IBS/CBS",
                "Valor contábil do ano-base (R$ milhões). Despesas em negativo, receitas em positivo.")
    cr = trat["creditavel"]
    cat = pd.Series("Sem efeito de IBS/CBS", index=cl.index)
    cat[cl["tipo"] == "operacao"] = "Operação – vendas, tributos e CMV (módulo 1)"
    cat[(cl["tipo"] == "despesa") & (cl["tratamento"].map(cr) > 0)] = "Despesa que gera crédito de IBS/CBS"
    cat[(cl["tipo"] == "despesa") & (cl["tratamento"].map(cr) <= 0)] = "Despesa sem crédito (uso e consumo pessoal)"
    cat[cl["tipo"] == "receita"] = "Outra receita que gera débito de IBS/CBS"
    cat[cl["tipo"] == "icms_custo"] = "ICMS não recuperável (acaba com o ICMS)"
    cat[cl["tratamento"] == A_IDENTIFICAR] = "A identificar com a empresa"
    cat[cl["tipo"] == "fora"] = "Compensação (fora do resultado)"
    if "ger_grupo" in cl.columns:                                               # DRE gerencial: financeiro e IR pelo grupo do cliente
        from .dre_gerencial import eh_fora
        cat[eh_fora(cl["ger_grupo"], cfg) & (cl["tipo"] != "operacao")] = ""
    else:
        cat[cl["grupo_dre"].isin([GRUPO_IR, "Resultado financeiro"])] = ""          # fora da DRE operacional
    ordem = ["Operação – vendas, tributos e CMV (módulo 1)", "Despesa que gera crédito de IBS/CBS", "Despesa sem crédito (uso e consumo pessoal)",
             "Outra receita que gera débito de IBS/CBS", "ICMS não recuperável (acaba com o ICMS)",
             "Sem efeito de IBS/CBS", "A identificar com a empresa", "Compensação (fora do resultado)"]
    g = cl[cat != ""].groupby(cat[cat != ""])["valor"].agg(["count", "sum"]).reindex(ordem).dropna()
    linhas = [[k, str(int(r_["count"])), _m(r_["sum"])] for k, r_ in g.iterrows()]
    d.tabela(s, 0.6, 1.8, 7.4, 0.36 * (len(linhas) + 1), ["Categoria", "Contas", "Valor (R$ mi)"], linhas, [5.0, 0.9, 1.5], size=11,
             destaque=lambda i: linhas[i][0].startswith("Despesa que gera") or linhas[i][0].startswith("Outra receita"))
    cred_base = float(-cl.loc[cat == "Despesa que gera crédito de IBS/CBS", "valor"].sum())
    tc = (cl[cat == "Despesa que gera crédito de IBS/CBS"].assign(av=lambda t: -t["valor"]).groupby("tratamento")["av"].sum()
          .sort_values(ascending=False))
    nomes_tc = [_corta(str(trat.loc[k, "descricao"]).split(":")[0], 34).lower() for k in tc[tc > 0].index[:6] if k in trat.index]
    lista_tc = (" – " + ", ".join(nomes_tc)) if nomes_tc else ""
    d.box(s, 8.3, 1.8, 4.4, 4.6, LIGHT)
    d.tb(s, 8.5, 1.9, 4.0, 4.4, [[("Ponto de atenção", {"bold": True, "color": NAVY, "size": 15})],
                                 [(f"R$ {_m(cred_base)} mi", {"bold": True, "color": GREEN, "size": 22})],
                                 [(f"de despesas passam a gerar crédito de IBS/CBS{lista_tc}.", {})],
                                 [("Folha, tributos e provisões não são aquisição de bem ou serviço: ficam sem efeito. Resultado financeiro e IR/CSLL ficam fora "
                                   "da DRE operacional.", {})]],
         size=12)

    # ---- crédito sobre despesas (só grupos de despesa; abaixo de cada grupo, o que há nele)
    fora = [GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO, "Outras receitas operacionais"]
    gcol = "grupo_dre"
    if "ger_grupo" in calc.columns:                       # DRE gerencial: crédito por grupo do cliente (T)
        from .dre_gerencial import fora_da_dre
        gcol, fora = "ger_grupo", list(fora_da_dre(cfg))
    de = calc[(calc["tipo"] == "despesa") & ~calc[gcol].isin(fora)]
    pv = de.pivot_table(index=gcol, columns="ano", values="cred_ibs_cbs", aggfunc="sum").fillna(0.0)
    hoje = de[de["ano"] == a0].groupby(gcol)["cred_pc_hoje"].sum()
    base_g = de[de["ano"] == a0].groupby(gcol)["valor"].sum()
    if gcol == "ger_grupo":
        from .dre_gerencial import ordem_t
        ordem_g = [g for b in ordem_t(cfg).values() for g in b]
        grupos = [x for x in ordem_g if x in pv.index] + sorted(x for x in pv.index if x not in ordem_g)
        grupos = [x for x in grupos if abs(float(base_g.get(x, 0))) >= 0.5e3 or float(pv.loc[x].abs().max()) >= 0.5e3]
    else:
        grupos = [x for x in ORDEM_GRUPOS if x in pv.index] + [x for x in pv.index if x not in ORDEM_GRUPOS]
    contas_g = cl[(cl["tipo"] == "despesa")].assign(av=lambda t: t["valor"].abs()).sort_values("av", ascending=False)
    def _principais(g_):
        x = contas_g[(contas_g[gcol] == g_) & (contas_g["valor"] < 0)]["descricao"].astype(str).str.strip()
        x = x[~x.str.match(r"^\s*\(\s*-\s*\)|^\s*\(-")]
        x = x[~x.map(lambda v: normaliza(v).replace(" ", "")[:8]).duplicated()].head(4)
        return ", ".join(_corta(v[:1].upper() + v[1:].lower(), 30) for v in x)
    detalhe = {g_: _principais(g_) for g_ in grupos}
    s = d.slide("Crédito sobre despesas", "Crédito adicional de IBS/CBS sobre as outras despesas",
                "R$ milhões. Crédito adicional = IBS/CBS creditado − crédito de PIS/COFINS que a despesa já gera hoje (acaba em 2027).")
    MAX_G = 11                                            # cabe no slide: maiores grupos (pela despesa) + “Demais”
    resto = []
    if len(grupos) > MAX_G + 1:
        maiores = set(sorted(grupos, key=lambda x: -abs(float(base_g.get(x, 0))))[:MAX_G])
        resto = [x for x in grupos if x not in maiores]
    vis = [x for x in grupos if x not in resto]
    linhas = [[x, _m(float(base_g.get(x, 0))), _m(float(hoje.get(x, 0))), _m(float(pv.at[x, F])), _m(float(pv.at[x, a1])),
               _m(float(pv.at[x, a1]) - float(hoje.get(x, 0)))] for x in vis]
    if resto:
        linhas.append([f"Demais grupos ({len(resto)})", _m(float(base_g.reindex(resto).sum())), _m(float(hoje.reindex(resto).sum())),
                       _m(float(pv.loc[resto, F].sum())), _m(float(pv.loc[resto, a1].sum())),
                       _m(float(pv.loc[resto, a1].sum() - hoje.reindex(resto).sum()))])
    linhas.append(["Total", _m(float(base_g.reindex(grupos).sum())), _m(float(hoje.reindex(grupos).sum())), _m(float(pv.loc[grupos, F].sum())),
                   _m(float(pv.loc[grupos, a1].sum())), _m(float(pv.loc[grupos, a1].sum() - hoje.reindex(grupos).sum()))])
    tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.36 * (len(linhas) + 1),
                   ["Grupo da DRE (principais contas)", f"Despesa {a0}", "Crédito PIS/COFINS hoje", f"Crédito IBS/CBS {F}", f"Crédito IBS/CBS {a1}",
                    f"Adicional {a1}"], linhas, [4.6, 1.5, 1.5, 1.5, 1.5, 1.5], size=10, destaque=lambda i: i == len(linhas) - 1,
                   cores=lambda i, j: (GREEN if not linhas[i][j].startswith("−") else RED) if j == 5 else None)
    for i, x in enumerate(vis, 1):
        _subtexto(tb_, i, f"({detalhe.get(x, '')})" if detalhe.get(x) else "", 7)
    for row in tb_.rows:
        row.height = Inches(0.36)
    top = de[de["ano"] == a1].groupby("tratamento")["cred_ibs_cbs"].sum().sort_values(ascending=False).head(3)
    d.leitura(s, 2.0 + 0.36 * (len(linhas) + 1),
              "crédito amplo da LC 214/2025 (art. 47): o que é adquirido de contribuinte e usado na atividade gera crédito, exceto uso e consumo "
              f"pessoal. Maiores fontes em {a1}: " +
              ", ".join(f"{_corta(trat.loc[k, 'descricao'].split(':')[0], 40).lower()} (R$ {_m(v)} mi)" for k, v in top.items()) +
              f". O crédito é efeito de caixa (o fornecedor cobra e a empresa recupera); o ganho no resultado vem do fim dos tributos embutidos "
              f"no preço{perdido_aluguel}: R$ {_m(IA.at[GANHO, F])} mi em {F} e R$ {_m(IA.at[GANHO, a1])} mi em {a1}.",
              rotulo="O que gera: ")

    # ---- débito sobre outras receitas: tributo de hoje x tributos do ano (CBS/IBS por fora e o ISS que ainda existe)
    rc = calc[calc["tipo"] == "receita"].copy()
    s = d.slide("Débito sobre outras receitas", "Débito de IBS/CBS sobre as outras receitas",
                f"R$ milhões, com 3 casas. Preço ao cliente mantido: efeito no resultado = tributo de hoje − tributos do ano. "
                f"{F}: CBS cheia e IBS de teste; {a1}: regime pleno.")
    pr_ok = False
    if not rc.empty:
        pr0 = rc.pivot_table(index="tratamento", columns="ano", aggfunc="sum", values=["valor", "deb_A"]).fillna(0.0)
        pr_ok = bool(((pr0[("valor", a0)].abs() >= 0.0005e6) | (pr0[("deb_A", a1)].abs() >= 0.0005e6)).any())
    if not pr_ok:
        d.tb(s, 0.6, 2.0, 12.1, 1.0, "Não há outras receitas tributáveis no ano-base.", size=16, color=MUTED)
    else:
        rc["pc_hoje"] = rc["valor"] * rc["pc_embutido"]
        rc["iss_hoje"] = rc["valor"] * rc["iss_icms_embutido"]
        rc["pc_ano"] = rc["base_A"] * rc["pc_embutido"] * rc["pis_cofins_vigente"]
        rc["iss_ano"] = rc["base_A"] * rc["iss_icms_embutido"] * rc["fator_icms"]
        pr = rc.pivot_table(index="tratamento", columns="ano", aggfunc="sum",
                            values=["valor", "pc_hoje", "iss_hoje", "pc_ano", "iss_ano", "deb_A", "efeito_A"]).fillna(0.0)
        pr = pr[(pr[("valor", a0)].abs() >= 0.0005e6) | (pr[("deb_A", a1)].abs() >= 0.0005e6)]
        m2 = lambda v: ("−" if v < -0.0005e6 else "") + br(abs(v) / 1e6, 3)
        kk = rc.groupby(["tratamento", "ano"])["k"].first()                       # alíquota efetiva (inclui as específicas)
        v_ = lambda t_, c, a: float(pr.at[t_, (c, a)])

        def muda(t_):
            r = trat.loc[t_]
            k_ = lambda a, red: float(kk.get((t_, a), (par.at[a, "cbs"] + par.at[a, "ibs"]) * (1 - red)))
            hoje_ = []
            if r["pc_embutido"] > 0:
                hoje_.append(f"PIS/COFINS {pp(r['pc_embutido'], 2)}")
            if r["iss_icms_embutido"] > 0:
                hoje_.append(f"ISS {pp(r['iss_icms_embutido'], 2)}")
            red = f" (red. {pp(r['reducao'], 0)})" if r["reducao"] > 0 else ""
            iss_f = " + ISS" if r["iss_icms_embutido"] > 0 else ""
            return (f"Hoje {' + '.join(hoje_) if hoje_ else 'sem tributo'} → {F}: CBS {pp(k_(F, r['reducao']), 2)}{iss_f}; "
                    f"{a1}: IBS/CBS {pp(k_(a1, r['reducao']), 2)}{red}")

        def lin(t_):
            return [_corta(trat.loc[t_, "descricao"].split(":")[0], 28), m2(v_(t_, "valor", a0)), m2(v_(t_, "pc_hoje", a0)),
                    m2(v_(t_, "iss_hoje", a0)),
                    m2(v_(t_, "deb_A", F) + v_(t_, "pc_ano", F)), m2(v_(t_, "iss_ano", F)), m2(v_(t_, "efeito_A", F)),
                    m2(v_(t_, "deb_A", a1) + v_(t_, "pc_ano", a1)), m2(v_(t_, "iss_ano", a1)), m2(v_(t_, "efeito_A", a1)), muda(t_)]
        linhas = [lin(k) for k in pr.index]
        tot = lambda c, a: float(pr[(c, a)].sum())
        linhas.append(["Total", m2(tot("valor", a0)), m2(tot("pc_hoje", a0)), m2(tot("iss_hoje", a0)),
                       m2(tot("deb_A", F) + tot("pc_ano", F)), m2(tot("iss_ano", F)), m2(tot("efeito_A", F)),
                       m2(tot("deb_A", a1) + tot("pc_ano", a1)), m2(tot("iss_ano", a1)), m2(tot("efeito_A", a1)), ""])
        cab = ["Receita", f"Valor {a0}", "Hoje: PIS/COFINS", "Hoje: ISS", f"{F}: CBS/IBS", f"{F}: ISS", f"{F}: efeito",
               f"{a1}: CBS/IBS", f"{a1}: ISS", f"{a1}: efeito", "Alíquotas"]
        larg = [1.85, 0.75, 0.8, 0.7, 0.8, 0.7, 0.8, 0.8, 0.7, 0.8, 3.4]
        tb_ = d.tabela(s, 0.6, 1.75, sum(larg), 0.42 * (len(linhas) + 1), cab, linhas, larg, size=9,
                       destaque=lambda i: i == len(linhas) - 1,
                       cores=lambda i, j: ((RED if linhas[i][j].startswith("−") else GREEN) if j in (6, 9) and linhas[i][j] not in ("0,000", "") else None))
        _esquerda(tb_, 0, len(linhas) + 1); _esquerda(tb_, 10, len(linhas) + 1)
        y = 2.0 + 0.42 * (len(linhas) + 1)
        # exemplo: a receita com ISS (a mais confusa) ou a maior
        com_iss = [k for k in pr.index if v_(k, "iss_hoje", a0) > 0]
        ex = max(com_iss, key=lambda k: v_(k, "valor", a0)) if com_iss else pr[("valor", a0)].abs().idxmax()
        nome = _corta(trat.loc[ex, "descricao"].split(":")[0], 34).lower()
        txt = [[("Como ler: ", {"bold": True, "color": NAVY}),
                ("o cliente paga o mesmo valor total. O IBS/CBS é por fora (débito = valor ÷ (1 + alíquota) × alíquota) e não entra na base do "
                 "ISS. O efeito no resultado é a diferença entre o tributo de hoje e os tributos do ano: tributo maior reduz a receita líquida "
                 "(vermelho); menor, aumenta (verde).", {})]]
        if com_iss:
            pc0, is0 = v_(ex, "pc_hoje", a0), v_(ex, "iss_hoje", a0)
            cF, iF, eF = v_(ex, "deb_A", F) + v_(ex, "pc_ano", F), v_(ex, "iss_ano", F), v_(ex, "efeito_A", F)
            c1, i1, e1 = v_(ex, "deb_A", a1) + v_(ex, "pc_ano", a1), v_(ex, "iss_ano", a1), v_(ex, "efeito_A", a1)
            txt.append([(f"Exemplo – {nome}: ", {"bold": True, "color": NAVY}),
                        (f"em {F} a CBS ({m2(cF)}) é {'maior' if cF > pc0 else ('menor' if cF < pc0 else 'igual')} que o PIS/COFINS de hoje "
                         f"({m2(pc0)}) e o ISS {_verbo(iF - is0, 0.0005e6).replace('não muda', 'vai')} de {m2(is0)} para {m2(iF)} "
                         f"(o ISS passa a incidir sobre o preço sem a CBS): total {m2(cF + iF)} contra {m2(pc0 + is0)} hoje, efeito {m2(eF)}. "
                         f"Em {a1} o ISS acaba e o IBS/CBS ({m2(c1 + i1)}) "
                         f"{'supera' if c1 + i1 > pc0 + is0 else 'fica abaixo de'} os {m2(pc0 + is0)} de hoje: efeito {m2(e1)}.", {})])
        d.tb(s, 0.6, y, 12.1, 7.0 - y, txt, size=11)

    # ---- apuração (com a receita bruta para dar a escala)
    s = d.slide("Apuração", "Tributos sobre o consumo a recolher, ano a ano",
                "R$ milhões. Operação na escala contábil + crédito sobre outras despesas e débito sobre outras receitas.")
    rot = [("Débitos de CBS + IBS sobre vendas", "deb_ibs_cbs_vendas", 1), ("+ Débitos de CBS + IBS sobre outras receitas", "deb_ibs_cbs_outras", 1),
           ("− Créditos de CBS + IBS nas compras", "cred_ibs_cbs_compras", -1), ("− Créditos de CBS + IBS sobre outras despesas", "cred_ibs_cbs_despesas", -1),
           ("= CBS + IBS a recolher", "ibs_cbs_recolher", 1), ("= ICMS + PIS/COFINS a recolher", "atual_recolher", 1),
           ("= Total a recolher", "total_recolher", 1)]
    linhas = [["Receita bruta de vendas (base dos percentuais abaixo)"] + [_m(IA.at["Receita bruta de vendas", a]) for a in anos]]
    linhas += [[r_] + [_m(sg * float(APA.at[a, k])) for a in anos] for r_, k, sg in rot]
    linhas.append(["Tributos recolhidos pela empresa (% da receita bruta)"] +
                  [pp(IA.at["Tributos recolhidos pela empresa (% da receita bruta)", a]) for a in anos])
    linhas.append(["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)"] +
                  [pp(IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a]) for a in anos])
    d.tabela(s, 0.6, 1.75, 12.1, 0.34 * (len(linhas) + 1), ["Linha"] + [str(a) for a in anos], linhas,
             [3.95] + [8.15 / len(anos)] * len(anos), size=10, destaque=lambda i: linhas[i][0].startswith("=") or i == 0)
    d.leitura(s, 1.95 + 0.34 * (len(linhas) + 1),
              f"o crédito de IBS/CBS sobre outras despesas reduz o tributo a recolher em R$ {_m(APA.at[F, 'cred_ibs_cbs_despesas'])} mi em {F} e "
              f"R$ {_m(APA.at[a1, 'cred_ibs_cbs_despesas'])} mi em {a1}, compensado pelo IBS/CBS pago aos fornecedores (efeito de caixa). "
              f"O recolhido pela empresa {_verbo(float(APA.at[a1, 'total_recolher']) - float(APA.at[a0, 'total_recolher']), 0.005e6)} "
              f"de {a0} a {a1} (com crédito amplo, o tributo passa a ser pago ao longo da cadeia); a carga sobre o preço ao consumidor é a última linha.",
              rotulo="O que gera: ")

    # ---- tributos no balanço (a recuperar e a recolher)
    bal = R.get("balanco")
    if bal is not None and len(bal):
        per = R["balanco_contas"]["periodo"].max()
        anos_b = [a for a in anos if a >= F]
        tot_ = lambda c, nome: bal[(bal["cenario"] == c) & (bal["tributo"] == nome)].iloc[0]
        lin_ = lambda c, nome: float(bal[(bal["cenario"] == c) & (bal["tributo"] == nome)][str(a1)].sum())

        def _var(v, v0, bom_sobe):
            if abs(v0) < 1:
                return "–", MUTED
            x = v / v0 - 1
            return ("▲ " if x >= 0 else "▼ ") + pp(abs(x)), (GREEN if (x >= 0) == bom_sobe else RED)

        for c in ("A",):
            s = d.slide("Balanço", "Tributos a recuperar (ativo) e a recolher (passivo)",
                        f"R$ milhões. Posição da ECD em {per:%m/%Y} e projeção pelo fluxo de cada tributo.")
            x = bal[bal["cenario"] == c].reset_index(drop=True)
            linhas, dest = [], []
            for _, r in x.iterrows():
                tt = str(r["tributo"]).startswith(("Total", "Posição"))
                nome = r["tributo"] if tt else f"{r['lado']} – {re.sub(r' *[(].*[)]', '', str(r['tributo']))}"
                linhas.append([_corta(nome, 50), _m(r["atual"])] + [_m(r[str(a)]) for a in anos_b])
                dest.append(tt)
            larg = [3.3] + [round(4.6 / (len(anos_b) + 1), 2)] * (len(anos_b) + 1)
            tb_ = d.tabela(s, 0.6, 1.75, sum(larg), 0.3 * (len(linhas) + 1), ["Conta", f"ECD {per:%m/%Y}"] + [str(a) for a in anos_b],
                           linhas, larg, size=8, destaque=lambda i: dest[i])
            for row in tb_.rows:
                row.height = Inches(0.3)
            at, ps = tot_(c, "Total ativo"), tot_(c, "Total passivo")
            va, ca = _var(float(at[str(a1)]), float(at["atual"]), True)
            vp, cp = _var(float(ps[str(a1)]), float(ps["atual"]), False)
            cred = lin_(c, "CBS/IBS a recuperar (saldo credor, 2 meses)")
            expl = (f"O ICMS a recuperar acaba com o ICMS; o saldo do fim de 2032 (R$ {_m(lin_(c, 'Saldo credor de ICMS a compensar com IBS (EC 132)'))} "
                    f"mi) vira crédito a compensar com o IBS em até 240 meses. O PIS/COFINS a recuperar é usado contra a CBS de {F}. "
                    f"A recolher {_verbo(float(ps[str(a1)]) - float(ps['atual']), 0.005e6)} até {a1} (o IBS/CBS tem crédito amplo e é apurado mês a mês).")
            if cred > 0.005e6:
                expl += f" Com os créditos acima dos débitos, surge CBS/IBS a recuperar (R$ {_m(cred)} mi)."
            X0 = 0.6 + sum(larg) + 0.25; W0 = 13.333 - 0.6 - X0
            d.box(s, X0, 1.75, W0, 4.75, LIGHT)
            d.tb(s, X0 + 0.2, 1.85, W0 - 0.35, 4.6, [
                [("Ponto de atenção", {"bold": True, "color": NAVY, "size": 15})],
                [(va, {"bold": True, "color": ca, "size": 22})],
                [(f"a recuperar (ativo) em {a1}: R$ {_m(at['atual'])} → R$ {_m(at[str(a1)])} mi", {})],
                [(vp, {"bold": True, "color": cp, "size": 22})],
                [(f"a recolher (passivo) em {a1}: R$ {_m(ps['atual'])} → R$ {_m(ps[str(a1)])} mi", {})],
                [(expl, {"size": 11})]], size=12)

    # ---- DRE
    for cen in ("A",):
        _slide_dre(d, R, cen, A3, "DRE do cliente com a reforma")
        if COMPLETO:
            for bloco in [anos[i:i + 5] for i in range(0, len(anos), 5)]:
                _slide_dre(d, R, cen, bloco, f"DRE ano a ano ({bloco[0]} a {bloco[-1]})", com_expl=False)

    # ---- indicadores
    anos_i = list(dict.fromkeys([a0, F, 2029, 2031, a1]))
    anos_i = [a for a in anos_i if a in anos]
    s = d.slide("Indicadores", f"Indicadores do impacto ({', '.join(map(str, anos_i))})",
                "Receita bruta estática. Margens sobre a receita líquida de vendas; carga sobre a receita bruta. Valores em R$ milhões.")
    sel = ["Receita líquida de vendas", "Margem bruta (% da receita líquida)", "Variação do lucro bruto frente ao ano-base", "EBITDA",
           "Margem EBITDA (% da receita líquida)", EBIT, "Margem operacional – EBIT (% da receita líquida)", "Variação do EBIT frente ao ano-base",
           GANHO, "Crédito de IBS/CBS sobre outras despesas", "Débito de IBS/CBS sobre outras receitas",
           "Carga sobre o preço ao consumidor (débitos ÷ receita bruta)"]
    fmt_ = lambda I, n_, a: pp(I.at[n_, a]) if I.at[n_, "formato"] == "pct" else _m(I.at[n_, a])
    linhas = [[_corta(n_, 60)] + [fmt_(IA, n_, a) for a in anos_i] for n_ in sel]
    tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.29 * (len(linhas) + 1),
                   ["Indicador"] + [f"{a} (atual)" if a == a0 else str(a) for a in anos_i], linhas,
                   [4.6] + [7.5 / len(anos_i)] * len(anos_i), size=10)
    for row in tb_.rows:
        row.height = Inches(0.29)
    vlb = IA.at["Variação do lucro bruto frente ao ano-base", a1]
    _leitura_ab(d, s, 1.85 + 0.29 * (len(linhas) + 1),
                f"sem repasse ao preço, o resultado operacional (EBIT) vai de R$ {_m(IA.at[EBIT, a0])} mi para R$ {_m(IA.at[EBIT, F])} mi "
                f"em {F} e R$ {_m(IA.at[EBIT, a1])} mi em {a1}: lucro bruto {'+' if vlb >= 0 else '−'}R$ {_m(abs(vlb))} mi (troca dos "
                f"tributos sobre vendas e custo sem os tributos embutidos) e outras despesas e receitas R$ {_m(IA.at[GANHO, a1])} mi.", size=11)
    if COMPLETO:
        todas = [[_corta(n_, 60)] + [fmt_(IA, n_, a) for a in anos] for n_ in IA.index]
        POR = 14                                          # 14 linhas × 0,3" por página: não sai do slide
        blocos = [todas[i:i + POR] for i in range(0, len(todas), POR)]
        for k, linhas in enumerate(blocos, 1):
            s = d.slide("Indicadores", "Indicadores ano a ano" + (f" ({k}/{len(blocos)})" if len(blocos) > 1 else ""),
                        CENARIOS["A"] + ". Valores em R$ milhões.")
            d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(linhas) + 1), ["Indicador"] + [str(a) for a in anos], linhas,
                     [3.95] + [8.15 / len(anos)] * len(anos), size=9)

    # ---- impacto por indicador: linha (receitas, lucro bruto, margens, carga) e cartões (EBITDA/EBIT, ganho das outras despesas)
    import math
    from pptx.util import Pt
    cats = [str(a) for a in anos]
    serie = lambda n_, k=1e6: [IA.at[n_, a] / k for a in anos]
    sg = lambda v: ("+" if v >= 0 else "−") + f"R$ {_m(abs(v))} mi"
    marcos_c = [a for a in dict.fromkeys([a0, F, 2029, a1]) if a in anos]
    marco_txt = {a0: "ano-base", F: "entra a CBS", 2029: "ICMS começa a cair", a1: "regime pleno"}

    def _quadro(s, blocos):
        X0, W0 = 9.05, 3.65
        d.box(s, X0, 1.75, W0, 4.75, LIGHT)
        d.tb(s, X0 + 0.2, 1.85, W0 - 0.35, 4.6, [[("Ponto de atenção", {"bold": True, "color": NAVY, "size": 15})]] + blocos, size=12)

    def _grande(txt, bom=True):
        return [(txt, {"bold": True, "color": GREEN if bom else RED, "size": 22})]

    def _linha(s, series, fmt, pct=False, cores=None, abaixo=()):
        """Gráfico de linha (eixo ajustado aos dados, sem barras negativas) com os marcos anotados embaixo."""
        ch = d.grafico(s, XL_CHART_TYPE.LINE_MARKERS, 0.6, 1.75, 8.2, 4.2, cats, series, fmt=fmt, cores=cores or [NAVY, GOLD, GREEN])
        from pptx.enum.chart import XL_LABEL_POSITION
        vals = [v for vs in series.values() for v in vs]
        lo, hi = min(vals), max(vals)
        if pct:                                   # percentuais: eixo de 0% em degraus de 5%
            ch.value_axis.minimum_scale = 0.0
            ch.value_axis.maximum_scale = math.ceil((hi + 0.02) * 20) / 20
            ch.value_axis.major_unit = 0.05
        else:
            folga = (hi - lo) * 0.25 or abs(hi) * 0.1 or 1
            passo = 10 ** math.floor(math.log10(folga))
            ch.value_axis.minimum_scale = max(0.0, math.floor((lo - folga) / passo) * passo)
            ch.value_axis.maximum_scale = math.ceil((hi + folga) / passo) * passo
        ch.value_axis.tick_labels.number_format = "0%" if pct else "#,##0"
        ch.value_axis.has_major_gridlines = True
        for k, ser in enumerate(ch.series):
            ser.data_labels.font.size = Pt(8)
            ser.data_labels.position = XL_LABEL_POSITION.BELOW if k in abaixo else XL_LABEL_POSITION.ABOVE
        d.tb(s, 0.6, 6.0, 8.2, 0.3, "  ·  ".join(f"{a}: {marco_txt.get(a, '')}" for a in marcos_c), size=9, color=MUTED)
        return ch

    def _cartoes(s, y, rotulo, nome_, cor):
        """Uma fila de cartões (ano-marco): valor e variação frente ao ano-base."""
        n = len(marcos_c); gap = 0.15; w = (8.2 - gap * (n - 1)) / n
        d.tb(s, 0.6, y, 8.2, 0.3, rotulo, size=12, bold=True, color=cor)
        for k, a in enumerate(marcos_c):
            x = 0.6 + k * (w + gap)
            d.box(s, x, y + 0.32, w, 1.0, LIGHT)
            v, dv = IA.at[nome_, a], IA.at[nome_, a] - IA.at[nome_, a0]
            var = [("base", {"color": MUTED, "size": 10})] if a == a0 else \
                [(("▲ " if dv >= 0 else "▼ ") + f"{_m(abs(dv))}", {"color": GREEN if dv >= 0 else RED, "size": 10, "bold": True})]
            d.tb(s, x + 0.12, y + 0.36, w - 0.2, 0.95, [[(f"{a} · {marco_txt.get(a, '')}", {"color": MUTED, "size": 9})],
                                                       [(f"R$ {_m(v)} mi", {"bold": True, "color": NAVY, "size": 16})], var], size=10)

    # 1) receitas (linha)
    s = d.slide("Impacto por indicador", "Receita bruta x receita líquida",
                f"R$ milhões, {a0} a {a1}. Receita bruta estática: o preço ao consumidor é mantido; muda o que fica de tributo.")
    _linha(s, {"Receita bruta": serie("Receita bruta de vendas"), "Receita líquida": serie("Receita líquida de vendas")}, "#,##0.00", abaixo=(1,))
    trib0, trib1 = -IA.at["Tributos sobre vendas", a0], -IA.at["Tributos sobre vendas", a1]
    drl = IA.at["Variação da receita líquida frente ao ano-base", a1]
    rb0 = IA.at["Receita bruta de vendas", a0]
    _quadro(s, [_grande(sg(drl), drl >= 0),
                [(f"de receita líquida em {a1}, com a mesma receita bruta (R$ {_m(rb0)} mi).", {})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (f"os tributos sobre vendas passam de R$ {_m(trib0)} mi ({pp(trib0 / rb0)} da receita bruta) para R$ {_m(trib1)} mi "
                  f"({pp(trib1 / rb0)}) em {a1}: ICMS e PIS/COFINS saem, CBS e IBS entram"
                  + (f" com as reduções e a alíquota zero dos produtos vendidos – {ben_txt} (módulo 1). " if ben_txt else " (módulo 1). ")
                  + f"Em {F}: receita líquida {sg(IA.at['Variação da receita líquida frente ao ano-base', F])}.",
                  {"size": 11})]])

    # 2) lucro bruto (linha)
    s = d.slide("Impacto por indicador", "Lucro bruto", f"R$ milhões, {a0} a {a1}. Receita líquida − custo das mercadorias vendidas (módulo 1).")
    _linha(s, {"Lucro bruto": serie("Lucro bruto")}, "#,##0.00")
    dlb = IA.at["Variação do lucro bruto frente ao ano-base", a1]
    dcmv = drl - dlb                                     # lucro bruto = receita líquida − CMV
    _quadro(s, [_grande(sg(dlb), dlb >= 0),
                [(f"de lucro bruto em {a1}: R$ {_m(IA.at['Lucro bruto', a0])} → R$ {_m(IA.at['Lucro bruto', a1])} mi.", {})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (f"a receita líquida {_mov(drl, sg)} e o custo {_mov(dcmv, sg)} (tributos embutidos que acabam saem do custo). "
                  f"Em {F}: {sg(IA.at['Variação do lucro bruto frente ao ano-base', F])}.", {"size": 11})]])

    # 3) margens (linha)
    s = d.slide("Impacto por indicador", "Margens bruta, EBITDA e operacional (EBIT)", "% da receita líquida de vendas.")
    _linha(s, {"Margem bruta": serie("Margem bruta (% da receita líquida)", 1),
               "Margem EBITDA": serie("Margem EBITDA (% da receita líquida)", 1),
               "Margem EBIT": serie("Margem operacional – EBIT (% da receita líquida)", 1)}, "0.00%", pct=True, abaixo=(2,))
    mb0, mb1 = IA.at["Margem bruta (% da receita líquida)", a0], IA.at["Margem bruta (% da receita líquida)", a1]
    me0, me1 = IA.at["Margem operacional – EBIT (% da receita líquida)", a0], IA.at["Margem operacional – EBIT (% da receita líquida)", a1]
    _quadro(s, [_grande(("▲ " if me1 >= me0 else "▼ ") + br(abs(me1 - me0) * 100, 2) + " p.p.", me1 >= me0),
                [(f"de margem EBIT em {a1}: {pp(me0)} → {pp(me1)}.", {})],
                [(f"Margem bruta {pp(mb0)} → {pp(mb1)}; margem EBITDA {pp(IA.at['Margem EBITDA (% da receita líquida)', a0])} → "
                  f"{pp(IA.at['Margem EBITDA (% da receita líquida)', a1])}.", {"size": 11})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (f"a margem bruta {'sobe' if mb1 >= mb0 else 'cai'} com a troca dos tributos sobre vendas e o custo sem os tributos embutidos; "
                  + (f"as outras despesas e receitas variam pouco ({sg(IA.at[GANHO, a1])}), então o efeito do lucro bruto chega quase inteiro "
                     "ao EBITDA e ao EBIT." if abs(IA.at[GANHO, a1]) <= 0.2 * max(abs(dlb), 1.0) else
                     f"as outras despesas e receitas somam {sg(IA.at[GANHO, a1])} ao EBITDA e ao EBIT."), {"size": 11})]])

    # 4) EBITDA e EBIT (cartões)
    s = d.slide("Impacto por indicador", "EBITDA e resultado operacional (EBIT)", f"R$ milhões nos anos-marco; variação frente a {a0}.")
    _cartoes(s, 1.7, "EBITDA", "EBITDA", GOLD)
    _cartoes(s, 3.15, "Resultado operacional (EBIT)", EBIT, NAVY)
    mot = []
    for a in marcos_c[1:]:
        mot.append([(f"{a}: ", {"bold": True, "color": NAVY}),
                    (f"EBIT {sg(IA.at['Variação do EBIT frente ao ano-base', a])} = lucro bruto {sg(IA.at['Variação do lucro bruto frente ao ano-base', a])}"
                     f" + outras despesas e receitas {sg(IA.at[GANHO, a])}", {})])
    d.tb(s, 0.6, 4.65, 8.2, 1.6, mot, size=11)
    dE = IA.at["Variação do EBIT frente ao ano-base", a1]
    _quadro(s, [_grande(sg(dE), dE >= 0),
                [(f"de EBIT em {a1}: R$ {_m(IA.at[EBIT, a0])} → R$ {_m(IA.at[EBIT, a1])} mi; EBITDA "
                  f"{sg(IA.at['Variação do EBITDA frente ao ano-base', a1])}.", {})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (_origem_ebit(dE, dlb, IA.at[GANHO, a1]) + f" Em {F} o EBIT {_verbo(IA.at['Variação do EBIT frente ao ano-base', F], 0.005e6)} "
                  f"({sg(IA.at['Variação do EBIT frente ao ano-base', F])}).", {"size": 11})]])

    # 5) ganho das outras despesas e receitas (cartões)
    s = d.slide("Impacto por indicador", "Ganho das outras despesas e receitas",
                f"R$ milhões nos anos-marco. Crédito de IBS/CBS (caixa) e ganho no resultado (tributos embutidos que saem do preço).")
    _cartoes(s, 1.7, "Ganho no resultado", GANHO, GREEN)
    _cartoes(s, 3.15, "Crédito de IBS/CBS sobre outras despesas", "Crédito de IBS/CBS sobre outras despesas", NAVY)
    g1 = IA.at[GANHO, a1]
    _quadro(s, [_grande(sg(g1), g1 >= 0),
                [(f"no resultado em {a1} ({sg(IA.at[GANHO, F])} em {F}).", {})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (f"o crédito de IBS/CBS (R$ {_m(IA.at['Crédito de IBS/CBS sobre outras despesas', a1])} mi em {a1}) é caixa – o fornecedor cobra "
                  "e a empresa recupera. O ganho no resultado vem dos tributos embutidos que saem do preço (PIS/COFINS cumulativo, ISS, ICMS)"
                  f"{perdido_aluguel}, menos o débito sobre outras receitas (R$ {_m(IA.at['Débito de IBS/CBS sobre outras receitas', a1])} mi).",
                  {"size": 11})]])

    # 6) carga (linha)
    s = d.slide("Impacto por indicador", "Carga dos tributos sobre o consumo",
                "% da receita bruta. Carga sobre o preço = débitos ÷ receita bruta; recolhido = o que a empresa paga depois dos créditos.")
    _linha(s, {"Carga sobre o preço ao consumidor": serie("Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", 1),
               "Tributos recolhidos pela empresa": serie("Tributos recolhidos pela empresa (% da receita bruta)", 1)}, "0.00%", pct=True)
    c0, c1 = IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a0], IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a1]
    r0_, r1_ = IA.at["Tributos recolhidos pela empresa (% da receita bruta)", a0], IA.at["Tributos recolhidos pela empresa (% da receita bruta)", a1]
    _quadro(s, [_grande(("▼ " if c1 < c0 else "▲ ") + br(abs(c1 - c0) * 100, 2) + " p.p.", c1 <= c0),
                [(f"de carga sobre o preço ao consumidor: {pp(c0)} → {pp(c1)} em {a1}.", {})],
                [(f"Recolhido pela empresa: {pp(r0_)} → {pp(r1_)} da receita bruta.", {"size": 11})],
                [("Por quê: ", {"bold": True, "color": NAVY}),
                 (("a carga fica praticamente estável" if abs(c1 - c0) < 0.00005 else f"a carga {_verbo(c1 - c0)}") + (f" com as reduções e a alíquota zero dos produtos vendidos ({ben_txt})" if ben_txt else "")
                  + f" (módulo 1). O recolhido {_verbo(r1_ - r0_, 0.00005)} "
                  + ("mais " if (r1_ - r0_) < (c1 - c0) < 0 else "") + "porque, com crédito amplo, o tributo passa a ser pago ao longo da "
                  "cadeia: a empresa recolhe só a diferença entre débitos e créditos.", {"size": 11})]])

    # ---- contas a identificar
    ai = contas_a_identificar(cl)
    so_ai = ai[ai["tratamento"] == A_IDENTIFICAR]
    s = d.slide("Pendências", "Contas a identificar com a empresa",
                "Mantidas no resultado pelo valor contábil, sem efeito de IBS/CBS, até a indicação da natureza (lista completa no Excel).")
    if so_ai.empty:
        d.tb(s, 0.6, 2.0, 12.1, 1.0, "Nenhuma conta marcada como “a identificar” nesta versão.", size=16, color=MUTED)
    else:
        n_pg = len(so_ai) if COMPLETO else 16
        for k in range(0, min(len(so_ai), n_pg), 16):
            if k:
                s = d.slide("Pendências", "Contas a identificar – continuação")
            pg = so_ai.iloc[k:k + 16]
            linhas = [[str(x.conta), curto(x.descricao, 48), curto(x.superiores, 50), _m(float(x.valor))] for x in pg.itertuples()]
            d.tabela(s, 0.6, 1.8, 12.1, 0.31 * (len(linhas) + 1), ["Conta", "Descrição", "Contas superiores", f"R$ mi {a0}"], linhas,
                     [1.6, 4.3, 4.4, 1.8], size=10)
    d.encerramento()
    destino.parent.mkdir(parents=True, exist_ok=True)
    salvar_pptx(d.prs, destino)
    return destino
