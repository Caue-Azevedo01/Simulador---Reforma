"""Apresentação do módulo 2 em PowerPoint (identidade visual BMS): DRE consolidada do cliente com a reforma tributária.

Foco: categorizar as contas da ECD, mostrar o crédito adicional de IBS/CBS sobre as outras despesas e o débito sobre as outras
receitas, e levar tudo a uma DRE única (operação + outras despesas e receitas) ano a ano, nos dois cenários de receita
(A · receita bruta estática; B · receita líquida estática), com indicadores e a explicação do que gera cada impacto.
Os números vêm de `resultado_completo.montar` – os mesmos do Excel (que traz o cálculo em fórmulas).
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from .apresentacao import CAPA, GOLD, GREEN, LIGHT, LOGO_COR, MESES, MUTED, NAVY, NAVY_L, RED, WHITE, Deck, br, curto, pp
from .config import Configuracao
from .despesas import A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, resumo_vinculo, tratamentos
from .dre_consolidada import CENARIOS
from .resultado_completo import contas_a_identificar, montar


GANHO = "Ganho no resultado das outras despesas e receitas (antes do IR)"


def _corta(texto, n: int) -> str:
    t = str(texto or "").strip()
    return t if len(t) <= n else t[:n - 1].rsplit(" ", 1)[0].rstrip(" –-,;(") + "…"


def _m(v: float) -> str:
    """R$ milhões com 1 casa, sinal de menos tipográfico."""
    return ("−" if v < -0.05e6 else "") + br(abs(v) / 1e6, 1)


def _capa(d: Deck, cliente: str, base: str) -> None:
    s = d.prs.slides.add_slide(d.layout); d.n += 1
    d.registro.append((s, "capa", None))
    s.background.fill.solid(); s.background.fill.fore_color.rgb = CAPA
    d.box(s, 0, 0, 13.333, 0.1, GOLD, radius=False); d.box(s, 0, 7.4, 13.333, 0.1, GOLD, radius=False)
    d.box(s, 5.1, 0.95, 3.13, 1.85, WHITE)
    d.logo(s, LOGO_COR, 5.365, 1.54, 2.6)
    d.box(s, 5.92, 3.3, 1.5, 0.03, GOLD, radius=False)
    d.tb(s, 0.8, 3.6, 11.73, 0.5, "SIMULAÇÃO DA REFORMA TRIBUTÁRIA DO CONSUMO:", size=22, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.15, 11.73, 0.7, "DRE consolidada: crédito e débito de IBS/CBS até o lucro líquido", size=30, bold=True, color=WHITE,
         align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.95, 11.73, 0.45, cliente.upper(), size=17, bold=True, color=NAVY_L, align=PP_ALIGN.CENTER)
    pill = d.box(s, 3.67, 5.55, 6.0, 0.45, CAPA, line=GOLD); pill.adjustments[0] = 0.5
    d.tb(s, 3.67, 5.55, 6.0, 0.45, "SIMULAÇÃO SUJEITA À VALIDAÇÃO DE PREMISSAS", size=13, bold=True, color=GOLD, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)
    d.tb(s, 0.8, 6.2, 11.73, 0.4, f"Base: {base}  |  {MESES[date.today().month - 1].capitalize()} de {date.today().year}", size=13,
         color=RGBColor(0xC9, 0xD3, 0xE3), align=PP_ALIGN.CENTER)


def _esquerda(tb_, col: int, n: int) -> None:
    for i in range(n):
        tb_.cell(i, col).text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT


def _slide_dre(d: Deck, R: dict, cen: str, anos_mostra: list[int], titulo: str, com_expl: bool = True) -> None:
    dre = R[cen]["dre"]
    s = d.slide("DRE consolidada", titulo, f"Cenário {cen} – {CENARIOS[cen]}. R$ milhões. ECD de {R['anos'][0]} = cenário atual.")
    linhas, dest = [], []
    for x in dre.itertuples():
        rot = ("   " if x.nivel == 2 else "") + _corta(x.linha.replace("(=) ", "= ").replace("(−) ", "− "), 44)
        lin = [rot] + [_m(float(dre.at[x.Index, a])) for a in anos_mostra]
        if com_expl:
            lin.append(_corta(x.explicacao, 100) or " ")
        linhas.append(lin); dest.append(x.tipo == "subtotal")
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


def gerar_pptx_completo(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "",
                        modelo: str = "resumido") -> Path:
    """modelo = "resumido" (anos-chave: ano-base, 2027 e regime pleno) ou "completo" (acrescenta a DRE e os indicadores de todos os
    anos nos dois cenários e a lista inteira de contas a identificar)."""
    cfg = cfg or Configuracao(); destino = Path(destino)
    COMPLETO = modelo == "completo"
    R = montar(pasta, cfg)
    cl, calc, anos = R["cl"], R["calc"], R["anos"]
    a0, a1 = anos[0], anos[-1]
    F = int(cfg.gerais_num("ano_comparacao", 2027))
    F = F if F in anos else anos[min(2, len(anos) - 1)]
    A3 = list(dict.fromkeys([a0, F, a1]))
    trat = tratamentos(cfg)
    rv = resumo_vinculo(cl)
    IA, IB = R["A"]["indicadores"].set_index("indicador"), R["B"]["indicadores"].set_index("indicador")
    APA, APB = R["A"]["apuracao"], R["B"]["apuracao"]
    d = Deck(f"{cliente} · DRE consolidada com a reforma tributária (operação + outras despesas e receitas) · BMS Consultoria Tributária".strip(" ·"))
    _capa(d, cliente, f"ECD {a0} e simulação da operação")

    # ---- 1. como lemos
    s = d.slide("Metodologia", "Como chegamos à DRE com a reforma",
                "Três passos sobre a contabilidade do cliente (ECD) e a simulação das vendas e compras (módulo 1).")
    passos = [("1", "Categorizar as contas da ECD",
               f"Cada uma das {rv['contas']} contas de resultado de {a0} recebe um tratamento de IBS/CBS: operação (vendas e CMV), despesa que "
               "gera crédito, despesa sem crédito, outra receita que gera débito, ICMS que acaba ou sem efeito."),
              ("2", "Calcular o crédito e o débito adicional",
               "Despesas: o fornecedor mantém o preço líquido e passa a cobrar IBS/CBS, que a empresa credita conforme a regra da LC 214/2025 "
               "(hoje, só parte das despesas gera crédito de PIS/COFINS). Outras receitas: débito de IBS/CBS por fora."),
              ("3", "Montar a DRE ano a ano, em dois cenários",
               f"Operação (módulo 1) + outras despesas e receitas até o lucro líquido, de {a0} a {a1}. A · receita bruta estática "
               "(preço ao consumidor mantido). B · receita líquida estática (a receita bruta se ajusta para manter a líquida).")]
    for k, (n_, t_, x_) in enumerate(passos):
        y = 1.9 + k * 1.6
        d.circ(s, 0.7, y + 0.1, 0.7, NAVY, n_, 20)
        d.tb(s, 1.6, y, 10.8, 0.4, t_, size=17, bold=True, color=NAVY)
        d.tb(s, 1.6, y + 0.42, 10.8, 1.1, x_, size=13)

    # ---- 2. categorização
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
    cat[cl["grupo_dre"] == GRUPO_IR] = "IR e CSLL"
    ordem = ["Operação – vendas, tributos e CMV (módulo 1)", "Despesa que gera crédito de IBS/CBS", "Despesa sem crédito (uso e consumo pessoal)",
             "Outra receita que gera débito de IBS/CBS", "ICMS não recuperável (acaba com o ICMS)", "Sem efeito de IBS/CBS", "IR e CSLL",
             "A identificar com a empresa", "Compensação (fora do resultado)"]
    g = cl.groupby(cat)["valor"].agg(["count", "sum"]).reindex(ordem).dropna()
    linhas = [[k, str(int(r_["count"])), _m(r_["sum"])] for k, r_ in g.iterrows()]
    d.tabela(s, 0.6, 1.8, 7.4, 0.36 * (len(linhas) + 1), ["Categoria", "Contas", "Valor (R$ mi)"], linhas, [5.0, 0.9, 1.5], size=11,
             destaque=lambda i: linhas[i][0].startswith("Despesa que gera") or linhas[i][0].startswith("Outra receita"))
    cred_base = float(-cl.loc[cat == "Despesa que gera crédito de IBS/CBS", "valor"].sum())
    d.box(s, 8.3, 1.8, 4.4, 4.6, LIGHT)
    d.tb(s, 8.5, 1.9, 4.0, 4.4, [[("O que olhar", {"bold": True, "color": NAVY, "size": 15})],
                                 [(f"R$ {_m(cred_base)} mi", {"bold": True, "color": GREEN, "size": 22})],
                                 [("de despesas passam a gerar crédito de IBS/CBS – energia, serviços de terceiros, materiais, fretes, "
                                   "aluguel de PJ, tarifas e depreciação dos bens.", {})],
                                 [("Folha, tributos, provisões e resultado financeiro não são aquisição de bem ou serviço: ficam sem efeito.", {})],
                                 [(f"Vínculo automático com confiança média de {pp(rv['confianca_media'], 0)}; {rv['revisadas']} contas revisadas "
                                   "manualmente.", {"color": MUTED, "size": 11})]], size=12)

    # ---- 3. crédito sobre despesas
    fora = [GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO]
    de = calc[(calc["tipo"] == "despesa") & ~calc["grupo_dre"].isin(fora)]
    pv = de.pivot_table(index="grupo_dre", columns="ano", values="cred_ibs_cbs", aggfunc="sum").fillna(0.0)
    hoje = de[de["ano"] == a0].groupby("grupo_dre")["cred_pc_hoje"].sum()
    base_g = de[de["ano"] == a0].groupby("grupo_dre")["valor"].sum()
    grupos = [x for x in ORDEM_GRUPOS if x in pv.index] + [x for x in pv.index if x not in ORDEM_GRUPOS]
    s = d.slide("Crédito sobre despesas", "Crédito adicional de IBS/CBS sobre as outras despesas",
                "R$ milhões. Crédito adicional = IBS/CBS creditado − crédito de PIS/COFINS que a despesa já gera hoje (acaba em 2027).")
    linhas = [[x, _m(float(base_g.get(x, 0))), _m(float(hoje.get(x, 0))), _m(float(pv.at[x, F])), _m(float(pv.at[x, a1])),
               _m(float(pv.at[x, a1]) - float(hoje.get(x, 0)))] for x in grupos]
    linhas.append(["Total", _m(float(base_g.sum())), _m(float(hoje.sum())), _m(float(pv[F].sum())), _m(float(pv[a1].sum())),
                   _m(float(pv[a1].sum() - hoje.sum()))])
    d.tabela(s, 0.6, 1.8, 12.1, 0.31 * (len(linhas) + 1),
             ["Grupo da DRE", f"Despesa {a0}", "Crédito PIS/COFINS hoje", f"Crédito IBS/CBS {F}", f"Crédito IBS/CBS {a1}", f"Adicional {a1}"],
             linhas, [4.1, 1.6, 1.6, 1.6, 1.6, 1.6], size=11, destaque=lambda i: i == len(linhas) - 1,
             cores=lambda i, j: (GREEN if not linhas[i][j].startswith("−") else RED) if j == 5 else None)
    top = de[de["ano"] == a1].groupby("tratamento")["cred_ibs_cbs"].sum().sort_values(ascending=False).head(3)
    d.leitura(s, 2.0 + 0.31 * (len(linhas) + 1),
              "o crédito vem da regra de crédito amplo da LC 214/2025 (art. 47): o que é adquirido de contribuinte e usado na atividade "
              f"gera crédito, exceto uso e consumo pessoal. Maiores fontes em {a1}: " +
              ", ".join(f"{_corta(trat.loc[k, 'descricao'].split(':')[0], 40).lower()} (R$ {_m(v)} mi)" for k, v in top.items()) +
              f". Em {F} o crédito é só da CBS (IBS de 0,1%); cresce com o IBS de 2029 a 2033. O crédito é efeito de caixa (o fornecedor "
              f"cobra o IBS/CBS e a empresa recupera); o ganho no resultado vem do fim dos tributos embutidos no preço (PIS/COFINS cumulativo, "
              f"ISS, ICMS), menos o crédito de PIS/COFINS perdido no aluguel: R$ {_m(IA.at[GANHO, F])} mi em {F} e "
              f"R$ {_m(IA.at[GANHO, a1])} mi em {a1}, antes do IR.", rotulo="O que gera: ")

    # ---- 4. débito sobre outras receitas
    rc = calc[calc["tipo"] == "receita"]
    s = d.slide("Débito sobre outras receitas", "Débito de IBS/CBS sobre as outras receitas",
                "R$ milhões. A · o cliente paga o mesmo valor (a receita líquida cai); B · a receita líquida é mantida (o cliente paga o IBS/CBS).")
    if rc.empty:
        d.tb(s, 0.6, 2.0, 12.1, 1.0, "Não há outras receitas tributáveis no ano-base.", size=16, color=MUTED)
    else:
        pr = rc.pivot_table(index="tratamento", columns="ano", values=["valor", "deb_A", "deb_B", "efeito_A"], aggfunc="sum").fillna(0.0)
        linhas = [[_corta(trat.loc[k, "descricao"].split(":")[0], 48), _m(pr.at[k, ("valor", a0)]), _m(pr.at[k, ("deb_A", a1)]),
                   _m(pr.at[k, ("efeito_A", a1)]), _m(pr.at[k, ("deb_B", a1)])] for k in pr.index]
        linhas.append(["Total", _m(rc[rc["ano"] == a0]["valor"].sum()), _m(APA.at[a1, "deb_ibs_cbs_outras"]),
                       _m(rc[rc["ano"] == a1]["efeito_A"].sum()), _m(APB.at[a1, "deb_ibs_cbs_outras"])])
        tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.36 * (len(linhas) + 1),
                       ["Receita", f"Valor {a0}", f"A · débito {a1}", f"A · efeito no resultado {a1}", f"B · débito {a1}"], linhas,
                       [5.3, 1.6, 1.7, 1.8, 1.7], size=11, destaque=lambda i: i == len(linhas) - 1)
        _esquerda(tb_, 0, len(linhas) + 1)
        hoje_pc = rc[(rc["ano"] == a0) & ((rc["pc_embutido"] + rc["iss_icms_embutido"]) > 0)]["valor"].sum()
        d.leitura(s, 2.0 + 0.36 * (len(linhas) + 1),
                  f"essas receitas passam a ter IBS/CBS por fora. Das R$ {_m(rc[rc['ano'] == a0]['valor'].sum())} mi do ano-base, "
                  f"R$ {_m(hoje_pc)} mi já pagam PIS/COFINS ou ISS hoje; a diferença entre o tributo de hoje e o IBS/CBS é o efeito no resultado "
                  "do cenário A. No B, o valor cobrado sobe e o resultado não muda.", rotulo="O que gera: ")

    # ---- 5. apuração
    s = d.slide("Apuração", "Tributos sobre o consumo a recolher, ano a ano (cenário A)",
                "R$ milhões. Operação na escala contábil + crédito sobre outras despesas e débito sobre outras receitas.")
    rot = [("Débitos de CBS + IBS sobre vendas", "deb_ibs_cbs_vendas", 1), ("+ Débitos de CBS + IBS sobre outras receitas", "deb_ibs_cbs_outras", 1),
           ("− Créditos de CBS + IBS nas compras", "cred_ibs_cbs_compras", -1), ("− Créditos de CBS + IBS sobre outras despesas", "cred_ibs_cbs_despesas", -1),
           ("= CBS + IBS a recolher", "ibs_cbs_recolher", 1), ("= ICMS + PIS/COFINS a recolher", "atual_recolher", 1),
           ("= Total a recolher", "total_recolher", 1)]
    linhas = [[r_] + [_m(sg * float(APA.at[a, k])) for a in anos] for r_, k, sg in rot]
    linhas.append(["Tributos recolhidos pela empresa (% da receita bruta)"] +
                  [pp(IA.at["Tributos recolhidos pela empresa (% da receita bruta)", a]) for a in anos])
    linhas.append(["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)"] +
                  [pp(IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a]) for a in anos])
    d.tabela(s, 0.6, 1.8, 12.1, 0.36 * (len(linhas) + 1), ["Linha"] + [str(a) for a in anos], linhas,
             [3.95] + [8.15 / len(anos)] * len(anos), size=10, destaque=lambda i: linhas[i][0].startswith("="))
    d.leitura(s, 2.0 + 0.36 * (len(linhas) + 1),
              f"o crédito de IBS/CBS sobre outras despesas reduz o tributo a recolher em R$ {_m(APA.at[F, 'cred_ibs_cbs_despesas'])} mi em {F} e "
              f"R$ {_m(APA.at[a1, 'cred_ibs_cbs_despesas'])} mi em {a1}, compensado pelo IBS/CBS pago aos fornecedores (efeito de caixa). "
              f"Hoje só há crédito de PIS/COFINS de R$ {_m(APA.at[a0, 'cred_pc_despesas_hoje'])} mi/ano (energia, aluguel, locações). O recolhido "
              "pela empresa cai porque o tributo passa a ser pago ao longo da cadeia; a carga sobre o preço ao consumidor é a linha de baixo.",
              rotulo="O que gera: ")

    # ---- 6/7. DRE nos dois cenários
    for cen in ("A", "B"):
        _slide_dre(d, R, cen, A3, f"DRE do cliente com a reforma – cenário {cen}")
        if COMPLETO:
            for bloco in [anos[i:i + 5] for i in range(0, len(anos), 5)]:
                _slide_dre(d, R, cen, bloco, f"DRE ano a ano – cenário {cen} ({bloco[0]} a {bloco[-1]})", com_expl=False)

    # ---- 8. indicadores A x B
    s = d.slide("Indicadores", f"Indicadores do impacto – cenário A x cenário B ({', '.join(map(str, A3))})",
                "Margens sobre a receita líquida de vendas; carga sobre a receita bruta. Valores em R$ milhões.")
    sel = ["Reajuste da receita bruta frente ao ano-base", "Margem bruta (% da receita líquida)", "EBITDA", "Margem EBITDA (% da receita líquida)",
           "Margem operacional – EBIT (% da receita líquida)", "Lucro líquido", "Margem líquida (% da receita líquida)",
           "Variação do lucro líquido frente ao ano-base", "Variação do lucro bruto frente ao ano-base", GANHO,
           "Receita não recorrente que sai (antes do IR)",
           "Carga sobre o preço ao consumidor (débitos ÷ receita bruta)"]
    fmt_ = lambda I, n_, a: pp(I.at[n_, a]) if I.at[n_, "formato"] == "pct" else _m(I.at[n_, a])
    a_ = [a for a in A3 if a != a0]
    linhas = [[_corta(n_, 52), fmt_(IA, n_, a0)] + [fmt_(IA, n_, a) for a in a_] + [fmt_(IB, n_, a) for a in a_] for n_ in sel]
    tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.3 * (len(linhas) + 1),
                   ["Indicador", f"{a0} (atual)"] + [f"A · {a}" for a in a_] + [f"B · {a}" for a in a_], linhas,
                   [4.5] + [7.6 / (1 + 2 * len(a_))] * (1 + 2 * len(a_)), size=10)
    from pptx.util import Inches
    for row in tb_.rows:
        row.height = Inches(0.3)
    rj = IB.at["Reajuste da receita bruta frente ao ano-base", a1]
    d.leitura(s, 1.85 + 0.3 * (len(linhas) + 1),
              f"sem repasse (A), o lucro líquido vai de R$ {_m(IA.at['Lucro líquido', a0])} mi para R$ {_m(IA.at['Lucro líquido', F])} mi em {F} e "
              f"R$ {_m(IA.at['Lucro líquido', a1])} mi em {a1}. Mantendo a receita líquida (B), a receita bruta varia "
              f"{('+' if rj >= 0 else '−') + pp(abs(rj))} em {a1} e o lucro líquido fica em R$ {_m(IB.at['Lucro líquido', a1])} mi – a diferença "
              f"frente a {a0} vem do custo das mercadorias, que perde o ICMS-ST e o PIS/COFINS monofásico embutidos "
              f"(lucro bruto {('+' if IB.at['Variação do lucro bruto frente ao ano-base', a1] >= 0 else '−')}R$ "
              f"{_m(abs(IB.at['Variação do lucro bruto frente ao ano-base', a1]))} mi), das outras despesas e receitas "
              f"(R$ {_m(IB.at[GANHO, a1])} mi) e da receita não recorrente que sai (R$ {_m(IB.at['Receita não recorrente que sai (antes do IR)', a1])} mi), "
              "antes do IR.", rotulo="Leitura: ")
    if COMPLETO:
        for cen, I in (("A", IA), ("B", IB)):
            s = d.slide("Indicadores", f"Indicadores ano a ano – cenário {cen}", CENARIOS[cen] + ". Valores em R$ milhões.")
            linhas = [[_corta(n_, 60)] + [fmt_(I, n_, a) for a in anos] for n_ in I.index]
            d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(linhas) + 1), ["Indicador"] + [str(a) for a in anos], linhas,
                     [3.95] + [8.15 / len(anos)] * len(anos), size=9)

    # ---- 9. trajetória
    s = d.slide("Trajetória", f"Lucro líquido por ano nos dois cenários ({a0}–{a1})", "R$ milhões.")
    ch = d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 1.85, 12.1, 4.3, [str(a) for a in anos],
                   {"A · receita bruta estática": [IA.at["Lucro líquido", a] / 1e6 for a in anos],
                    "B · receita líquida estática": [IB.at["Lucro líquido", a] / 1e6 for a in anos]}, fmt="#,##0.0", cores=[NAVY, GOLD])
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    d.leitura(s, 6.3, "a distância entre as barras é o efeito da troca de tributos sobre as vendas (módulo 1), que o preço absorve (A) ou "
                      f"repassa (B); no B, o que fica acima de {a0} é o ganho das outras despesas e receitas.", rotulo="Leitura: ")

    # ---- 10. contas a identificar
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

    # ---- 11. premissas
    s = d.slide("Premissas", "Premissas do resultado consolidado")
    itens = [
        f"DRE de {a0}: contas de resultado da ECD (cenário atual). Vendas, tributos sobre vendas e CMV de cada ano = valor contábil de {a0} × "
        "variação da simulação das vendas e compras (módulo 1).",
        f"Cenário A – receita bruta estática: preço ao consumidor mantido. Cenário B – receita líquida estática: receita bruta e tributos "
        f"ajustados para manter a receita líquida de {a0}.",
        "Despesas: o fornecedor mantém o preço líquido de tributos; o IBS/CBS cobrado gera crédito conforme o tratamento (crédito amplo, uso e "
        "consumo pessoal sem crédito, regimes específicos). O crédito de PIS/COFINS de hoje acaba em 2027.",
        "Outras receitas: débito de IBS/CBS por fora (A – valor cobrado mantido; B – receita líquida mantida).",
        f"IR e CSLL: contábil de {a0}; nos demais anos, {pp(cfg.gerais_num('aliquota_ir_csll', 0.34), 0)} sobre a variação do resultado.",
        "Alíquotas: cronograma da LC 214/2025 (teste em 2026, CBS em 2027, IBS gradual de 2029 a 2032, regime pleno em 2033); volume e "
        "estrutura de despesas do ano-base constantes.",
        "Crédito das despesas mantido integralmente, mesmo com parte das vendas em alíquota zero: a tabela oficial da Receita marca a cesta "
        "básica (cClassTrib 200003) e os hortícolas (200014) com manutenção do crédito da operação antecedente.",
        "O Excel que acompanha traz o cálculo conta a conta e ano a ano em fórmulas (abas Cálculo, Operação, DRE, Apuração e Indicadores).",
    ]
    d.tb(s, 0.6, 1.8, 12.1, 5.0, [[("•  ", {"color": GOLD, "bold": True}), (t_, {})] for t_ in itens], size=13)
    d.encerramento()
    destino.parent.mkdir(parents=True, exist_ok=True)
    d.prs.save(str(destino))
    return destino
