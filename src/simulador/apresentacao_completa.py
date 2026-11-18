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
from .apresentacao import CAPA, GOLD, GREEN, LIGHT, LOGO_COR, MESES, MUTED, NAVY, NAVY_L, RED, WHITE, Deck, br, curto
from .apresentacao import pp as _pp
from .config import Configuracao
from .despesas import A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, resumo_vinculo, tratamentos
from .dre_consolidada import CENARIOS
from .resultado_completo import contas_a_identificar, montar


GANHO = "Ganho no resultado das outras despesas e receitas (antes do IR)"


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



def _leitura_ab(d: Deck, s, y: float, txt_a: str, txt_b: str, rotulo: str = "Leitura", size: int = 12, h: float | None = None) -> None:
    """Explicação com uma linha para o cenário A e outra para o B."""
    d.tb(s, 0.6, y, 12.1, h or (7.0 - y), [[(f"{rotulo} – cenário A: ", {"bold": True, "color": NAVY}), (txt_a, {})],
                                          [(f"{rotulo} – cenário B: ", {"bold": True, "color": GOLD}), (txt_b, {})]], size=size)


def _subtexto(tb_, i: int, texto: str, tam: int = 8) -> None:
    """Segunda linha, em fonte pequena e cinza, na 1ª coluna da linha i (detalhe do que há no grupo)."""
    from pptx.util import Pt
    if not texto:
        return
    tf = tb_.cell(i, 0).text_frame
    p = tf.add_paragraph()
    r = p.add_run(); r.text = texto; r.font.size = Pt(tam); r.font.color.rgb = MUTED; r.font.italic = True


def _baloes(d: Deck, s, ch, anos, IA, IB, par, marcos, X=0.6, Y=1.85, W=12.1, H=4.3) -> None:
    """Balões com o motivo da variação do lucro líquido nos anos-marco (A e B em linhas separadas)."""
    import math
    from lxml import etree
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt
    from .apresentacao import _tributos_ano
    vals = [IA.at["Lucro líquido", a] / 1e6 for a in anos] + [IB.at["Lucro líquido", a] / 1e6 for a in anos]
    passo = 50 if max(vals) > 200 else 20
    topo = math.ceil(max(vals) * 1.7 / passo) * passo
    base = min(0.0, math.floor(min(vals) * 1.2 / passo) * passo)
    ch.value_axis.minimum_scale = base; ch.value_axis.maximum_scale = topo
    ch.value_axis.tick_labels.number_format = "#,##0"
    px0, py0, pw, ph = 0.06, 0.05, 0.92, 0.78
    plot = ch._chartSpace.chart.plotArea
    lay = plot.find(qn("c:layout"))
    if lay is None:
        lay = etree.Element(qn("c:layout")); plot.insert(0, lay)
    for c in list(lay):
        lay.remove(c)
    ml = etree.SubElement(lay, qn("c:manualLayout"))
    for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", px0), ("y", py0), ("w", pw), ("h", ph)):
        etree.SubElement(ml, qn(f"c:{tag}")).set("val", str(val))
    n = len(anos); slot = W * pw / n
    marcos = [a for a in marcos if a in anos]
    m = len(marcos)
    bw, bh = min(3.9, (W - 0.2 * (m - 1)) / max(m, 1)), 0.52
    a0 = anos[0]
    for k_, a in enumerate(marcos):
        i = anos.index(a)
        cx = X + W * px0 + slot * (i + 0.5)
        alto = max(IA.at["Lucro líquido", a], IB.at["Lucro líquido", a]) / 1e6
        py = Y + H * py0 + H * ph * (1 - (alto - base) / (topo - base))
        bx = X + (k_ * (W - bw) / (m - 1) if m > 1 else min(max(cx - bw / 2, 0), W - bw))
        # o balão desce até logo acima das barras que ele cobre (rabicho curto)
        ys = [Y + H * py0 + H * ph * (1 - (max(IA.at["Lucro líquido", b_], IB.at["Lucro líquido", b_]) / 1e6 - base) / (topo - base))
              for j_, b_ in enumerate(anos) if bx - slot / 2 <= X + W * px0 + slot * (j_ + 0.5) <= bx + bw + slot / 2]
        by = max(Y + 0.02, min(ys + [py]) - bh - 0.45)
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, Inches(bx), Inches(by), Inches(bw), Inches(bh))
        b.fill.solid(); b.fill.fore_color.rgb = LIGHT; b.line.color.rgb = NAVY; b.line.width = Pt(1); b.shadow.inherit = False
        b.adjustments[0] = (cx - (bx + bw / 2)) / bw
        b.adjustments[1] = (py - 0.25 - (by + bh / 2)) / bh
        tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = Inches(0.02); tf.margin_bottom = Inches(0.01)
        anterior = anos[i - 1] if i else a
        cab = f"{a} · " + (_tributos_ano(par.loc[anterior], par.loc[a], 2) if a in par.index and anterior in par.index else "")
        linhas = [(cab, 8, True, NAVY)]
        for cen, I, cor in (("A", IA, NAVY), ("B", IB, GOLD)):
            dll = I.at["Lucro líquido", a] - I.at["Lucro líquido", a0]
            dlb = I.at["Variação do lucro bruto frente ao ano-base", a]
            gd = I.at[GANHO, a]
            nr = I.at["Receita não recorrente que sai (antes do IR)", a]
            ir = dll - (dlb + gd + nr)
            sinal = lambda v: ("+" if v >= 0 else "−") + br(abs(v) / 1e6, 2)
            linhas.append((f"{cen}: lucro {sinal(dll)} = bruto {sinal(dlb)} · desp. {sinal(gd)} · não rec. {sinal(nr)} · IR {sinal(ir)}",
                           7, False, cor))
        for k, (tx, tam, neg, c) in enumerate(linhas):
            pg = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            pg.alignment = PP_ALIGN.LEFT
            r = pg.add_run(); r.text = tx; r.font.size = Pt(tam); r.font.bold = neg; r.font.color.rgb = c


def gerar_pptx_completo(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "",
                        modelo: str = "resumido") -> Path:
    """modelo = "resumido" (anos-chave: ano-base, 2027 e regime pleno) ou "completo" (acrescenta a DRE e os indicadores de todos os
    anos nos dois cenários e a lista inteira de contas a identificar)."""
    from pptx.util import Inches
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
    par = cfg.parametros_anos().set_index("ano")
    IA, IB = R["A"]["indicadores"].set_index("indicador"), R["B"]["indicadores"].set_index("indicador")
    APA, APB = R["A"]["apuracao"], R["B"]["apuracao"]
    d = Deck(f"{cliente} · DRE consolidada com a reforma tributária (operação + outras despesas e receitas) · BMS Consultoria Tributária".strip(" ·"))
    _capa(d, cliente, f"ECD {a0} e simulação da operação")

    # ---- premissas (no começo)
    s = d.slide("Premissas", "Premissas do resultado consolidado")
    itens = [
        f"DRE de {a0}: contas de resultado da ECD (cenário atual). Vendas, tributos sobre vendas e CMV de cada ano = valor contábil de {a0} × "
        "variação da simulação das vendas e compras (módulo 1).",
        "Cenário A – receita bruta estática: o preço ao consumidor é mantido; a receita líquida varia com a troca dos tributos.",
        f"Cenário B – receita líquida estática: a receita bruta e os tributos sobre vendas se ajustam para manter a receita líquida de {a0}.",
        "Compras e despesas: o fornecedor mantém o preço líquido de tributos. Os tributos embutidos que acabam saem do custo (IPI e PIS/COFINS "
        "monofásico em 2027, ICMS-ST e ICMS de 2029 a 2033); o IBS/CBS cobrado gera crédito conforme o tratamento.",
        "Outras receitas: débito de IBS/CBS por fora. Receitas não recorrentes do sistema atual (recuperação de créditos) saem a partir de 2027.",
        "Depreciação: o crédito de IBS/CBS entra conforme o imobilizado é renovado (10% ao ano a partir de 2027).",
        f"IR e CSLL: contábil de {a0}; nos demais anos, {pp(cfg.gerais_num('aliquota_ir_csll', 0.34), 0)} sobre a variação do resultado.",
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
              ("3", "Montar a DRE ano a ano, em dois cenários",
               [[(f"Operação (módulo 1) + outras despesas e receitas até o lucro líquido, de {a0} a {a1}.", {})],
                [("Cenário A: ", {"bold": True, "color": NAVY}), ("receita bruta estática (preço ao consumidor mantido).", {})],
                [("Cenário B: ", {"bold": True, "color": GOLD}), ("receita líquida estática (a receita bruta se ajusta para manter a líquida).", {})]])]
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
    cat[cl["tipo"] == "nao_recorrente"] = "Receita não recorrente (sai a partir de 2027)"
    cat[cl["tipo"] == "icms_custo"] = "ICMS não recuperável (acaba com o ICMS)"
    cat[cl["tratamento"] == A_IDENTIFICAR] = "A identificar com a empresa"
    cat[cl["tipo"] == "fora"] = "Compensação (fora do resultado)"
    cat[cl["grupo_dre"] == GRUPO_IR] = ""
    ordem = ["Operação – vendas, tributos e CMV (módulo 1)", "Despesa que gera crédito de IBS/CBS", "Despesa sem crédito (uso e consumo pessoal)",
             "Outra receita que gera débito de IBS/CBS", "Receita não recorrente (sai a partir de 2027)", "ICMS não recuperável (acaba com o ICMS)",
             "Sem efeito de IBS/CBS", "A identificar com a empresa", "Compensação (fora do resultado)"]
    g = cl[cat != ""].groupby(cat[cat != ""])["valor"].agg(["count", "sum"]).reindex(ordem).dropna()
    linhas = [[k, str(int(r_["count"])), _m(r_["sum"])] for k, r_ in g.iterrows()]
    d.tabela(s, 0.6, 1.8, 7.4, 0.36 * (len(linhas) + 1), ["Categoria", "Contas", "Valor (R$ mi)"], linhas, [5.0, 0.9, 1.5], size=11,
             destaque=lambda i: linhas[i][0].startswith("Despesa que gera") or linhas[i][0].startswith("Outra receita"))
    cred_base = float(-cl.loc[cat == "Despesa que gera crédito de IBS/CBS", "valor"].sum())
    d.box(s, 8.3, 1.8, 4.4, 4.6, LIGHT)
    d.tb(s, 8.5, 1.9, 4.0, 4.4, [[("O que olhar", {"bold": True, "color": NAVY, "size": 15})],
                                 [(f"R$ {_m(cred_base)} mi", {"bold": True, "color": GREEN, "size": 22})],
                                 [("de despesas passam a gerar crédito de IBS/CBS – energia, serviços de terceiros, materiais, fretes, "
                                   "aluguel de PJ, tarifas e depreciação dos bens.", {})],
                                 [("Folha, tributos, provisões e resultado financeiro não são aquisição de bem ou serviço: ficam sem efeito.", {})]],
         size=12)

    # ---- crédito sobre despesas (só grupos de despesa; abaixo de cada grupo, o que há nele)
    fora = [GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO, "Outras receitas operacionais"]
    de = calc[(calc["tipo"] == "despesa") & ~calc["grupo_dre"].isin(fora)]
    pv = de.pivot_table(index="grupo_dre", columns="ano", values="cred_ibs_cbs", aggfunc="sum").fillna(0.0)
    hoje = de[de["ano"] == a0].groupby("grupo_dre")["cred_pc_hoje"].sum()
    base_g = de[de["ano"] == a0].groupby("grupo_dre")["valor"].sum()
    grupos = [x for x in ORDEM_GRUPOS if x in pv.index] + [x for x in pv.index if x not in ORDEM_GRUPOS]
    contas_g = cl[(cl["tipo"] == "despesa")].assign(av=lambda t: t["valor"].abs()).sort_values("av", ascending=False)
    def _principais(g_):
        x = contas_g[(contas_g["grupo_dre"] == g_) & (contas_g["valor"] < 0)]["descricao"].astype(str).str.strip()
        x = x[~x.str.match(r"^\s*\(\s*-\s*\)|^\s*\(-")]
        x = x[~x.map(lambda v: normaliza(v).replace(" ", "")[:8]).duplicated()].head(4)
        return ", ".join(_corta(v[:1].upper() + v[1:].lower(), 30) for v in x)
    detalhe = {g_: _principais(g_) for g_ in grupos}
    s = d.slide("Crédito sobre despesas", "Crédito adicional de IBS/CBS sobre as outras despesas",
                "R$ milhões. Crédito adicional = IBS/CBS creditado − crédito de PIS/COFINS que a despesa já gera hoje (acaba em 2027).")
    linhas = [[x, _m(float(base_g.get(x, 0))), _m(float(hoje.get(x, 0))), _m(float(pv.at[x, F])), _m(float(pv.at[x, a1])),
               _m(float(pv.at[x, a1]) - float(hoje.get(x, 0)))] for x in grupos]
    linhas.append(["Total", _m(float(base_g.reindex(grupos).sum())), _m(float(hoje.reindex(grupos).sum())), _m(float(pv.loc[grupos, F].sum())),
                   _m(float(pv.loc[grupos, a1].sum())), _m(float(pv.loc[grupos, a1].sum() - hoje.reindex(grupos).sum()))])
    tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.36 * (len(linhas) + 1),
                   ["Grupo da DRE (principais contas)", f"Despesa {a0}", "Crédito PIS/COFINS hoje", f"Crédito IBS/CBS {F}", f"Crédito IBS/CBS {a1}",
                    f"Adicional {a1}"], linhas, [4.6, 1.5, 1.5, 1.5, 1.5, 1.5], size=10, destaque=lambda i: i == len(linhas) - 1,
                   cores=lambda i, j: (GREEN if not linhas[i][j].startswith("−") else RED) if j == 5 else None)
    for i, x in enumerate(grupos, 1):
        _subtexto(tb_, i, f"({detalhe.get(x, '')})" if detalhe.get(x) else "", 7)
    for row in tb_.rows:
        row.height = Inches(0.36)
    top = de[de["ano"] == a1].groupby("tratamento")["cred_ibs_cbs"].sum().sort_values(ascending=False).head(3)
    d.leitura(s, 2.0 + 0.36 * (len(linhas) + 1),
              "crédito amplo da LC 214/2025 (art. 47): o que é adquirido de contribuinte e usado na atividade gera crédito, exceto uso e consumo "
              f"pessoal. Maiores fontes em {a1}: " +
              ", ".join(f"{_corta(trat.loc[k, 'descricao'].split(':')[0], 40).lower()} (R$ {_m(v)} mi)" for k, v in top.items()) +
              f". O crédito é efeito de caixa (o fornecedor cobra e a empresa recupera); o ganho no resultado vem do fim dos tributos embutidos "
              f"no preço, menos o PIS/COFINS perdido no aluguel: R$ {_m(IA.at[GANHO, F])} mi em {F} e R$ {_m(IA.at[GANHO, a1])} mi em {a1}.",
              rotulo="O que gera: ")

    # ---- débito sobre outras receitas (sem as linhas zeradas; o que muda em cada receita)
    rc = calc[calc["tipo"] == "receita"]
    s = d.slide("Débito sobre outras receitas", "Débito de IBS/CBS sobre as outras receitas", f"R$ milhões, com 3 casas. {F}: CBS cheia e IBS de teste; {a1}: regime pleno.")
    if rc.empty:
        d.tb(s, 0.6, 2.0, 12.1, 1.0, "Não há outras receitas tributáveis no ano-base.", size=16, color=MUTED)
    else:
        pr = rc.pivot_table(index="tratamento", columns="ano", values=["valor", "liq_base", "deb_A", "deb_B", "efeito_A"],
                            aggfunc="sum").fillna(0.0)
        pr = pr[(pr[("valor", a0)].abs() >= 0.0005e6) | (pr[("deb_A", a1)].abs() >= 0.0005e6)]
        m2 = lambda v: ("−" if v < -0.0005e6 else "") + br(abs(v) / 1e6, 3)
        k_ = lambda a, red: (par.at[a, "cbs"] + par.at[a, "ibs"]) * (1 - red)
        hoje = lambda t_: pr.at[t_, ("valor", a0)] - pr.at[t_, ("liq_base", a0)]

        def muda(t_):
            r = trat.loc[t_]
            hoje_ = []
            if r["pc_embutido"] > 0:
                hoje_.append(f"PIS/COFINS {pp(r['pc_embutido'], 2)}")
            if r["iss_icms_embutido"] > 0:
                hoje_.append(f"ISS {pp(r['iss_icms_embutido'], 2)}")
            red = f" (redução de {pp(r['reducao'], 0)})" if r["reducao"] > 0 else ""
            return (f"Hoje: {' + '.join(hoje_) if hoje_ else 'sem PIS/COFINS'} dentro do preço → IBS/CBS por fora de "
                    f"{pp(k_(F, r['reducao']), 2)} em {F} e {pp(k_(a1, r['reducao']), 2)} em {a1}{red}")

        cols = [("deb_A", F), ("efeito_A", F), ("deb_B", F), ("deb_A", a1), ("efeito_A", a1), ("deb_B", a1)]
        linhas = [[_corta(trat.loc[k, "descricao"].split(":")[0], 32), m2(pr.at[k, ("valor", a0)]), m2(hoje(k)), muda(k)] +
                  [m2(pr.at[k, c_]) for c_ in cols] for k in pr.index]
        linhas.append(["Total", m2(pr[("valor", a0)].sum()), m2(sum(hoje(k) for k in pr.index)), ""] +
                      [m2(pr[c_].sum()) for c_ in cols])
        cab = ["Receita", f"Valor {a0}", f"Tributo hoje {a0}", "O que muda"] + \
              [f"{c} · {t_} {a}" for a in (F, a1) for c, t_ in (("A", "débito"), ("A", "efeito"), ("B", "débito"))]
        tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.42 * (len(linhas) + 1), cab, linhas,
                       [2.15, 0.8, 0.85, 3.5] + [0.8] * 6, size=9, destaque=lambda i: i == len(linhas) - 1)
        _esquerda(tb_, 0, len(linhas) + 1); _esquerda(tb_, 3, len(linhas) + 1)
        y = 2.0 + 0.42 * (len(linhas) + 1)
        # exemplo com a maior receita
        ex = pr[("valor", a0)].abs().idxmax()
        nome = _corta(trat.loc[ex, "descricao"].split(":")[0], 30).lower()
        kx = k_(a1, trat.loc[ex, "reducao"])
        vx, lx = pr.at[ex, ("valor", a0)], pr.at[ex, ("liq_base", a0)]
        d.tb(s, 0.6, y, 12.1, 0.55,
             [[("Por que o débito é menor que o valor × a alíquota: ", {"bold": True, "color": NAVY}),
               (f"o débito é o tributo, não a receita. Em {a0} essas receitas não têm IBS/CBS (o tributo de hoje é o PIS/COFINS e o ISS dentro "
                f"do preço, coluna \"Tributo hoje\"). A alíquota sobe de {pp(k_(F, 0), 2)} em {F} para {pp(k_(a1, 0), 2)} em {a1}, e o débito "
                f"sobe junto.", {})]], size=10)
        _leitura_ab(d, s, y + 0.6,
                    f"o cliente paga o mesmo valor total, que passa a incluir o IBS/CBS por fora: débito = valor ÷ (1 + alíquota) × alíquota – "
                    f"{nome}: R$ {m2(vx)} ÷ {br(1 + kx, 2)} × {pp(kx, 2)} = R$ {m2(pr.at[ex, ('deb_A', a1)])} mi em {a1}. A receita líquida "
                    f"cai nesse valor, menos o tributo de hoje que deixa de existir – é o efeito no resultado.",
                    f"a receita líquida é mantida e o IBS/CBS é somado ao preço: débito = receita líquida × alíquota – {nome}: "
                    f"R$ {m2(lx)} × {pp(kx, 2)} = R$ {m2(pr.at[ex, ('deb_B', a1)])} mi em {a1}. O resultado não muda, só o débito na apuração.",
                    rotulo="O que gera", size=11)

    # ---- apuração (com a receita bruta para dar a escala)
    s = d.slide("Apuração", "Tributos sobre o consumo a recolher, ano a ano (cenário A)",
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
              "O recolhido pela empresa cai porque o tributo passa a ser pago ao longo da cadeia; a carga sobre o preço ao consumidor é a última linha.",
              rotulo="O que gera: ")

    # ---- tributos no balanço (a recuperar e a recolher): um slide por cenário e um confronto A x B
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

        for c in ("A", "B"):
            s = d.slide("Balanço", f"Tributos a recuperar e a recolher – cenário {c}",
                        f"{CENARIOS[c]}. R$ milhões. Posição da ECD em {per:%m/%Y} e projeção pelo fluxo de cada tributo.")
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
                    "A recolher cai porque o IBS/CBS tem crédito amplo e é apurado mês a mês.")
            if cred > 0.005e6:
                expl += f" Com os créditos acima dos débitos, surge CBS/IBS a recuperar (R$ {_m(cred)} mi)."
            X0 = 0.6 + sum(larg) + 0.25; W0 = 13.333 - 0.6 - X0
            d.box(s, X0, 1.75, W0, 4.75, LIGHT)
            d.tb(s, X0 + 0.2, 1.85, W0 - 0.35, 4.6, [
                [("O que olhar", {"bold": True, "color": NAVY, "size": 15})],
                [(va, {"bold": True, "color": ca, "size": 22})],
                [(f"a recuperar (ativo) em {a1}: R$ {_m(at['atual'])} → R$ {_m(at[str(a1)])} mi", {})],
                [(vp, {"bold": True, "color": cp, "size": 22})],
                [(f"a recolher (passivo) em {a1}: R$ {_m(ps['atual'])} → R$ {_m(ps[str(a1)])} mi", {})],
                [(expl, {"size": 11})]], size=12)

        # confronto A x B
        s = d.slide("Balanço", "Tributos a recuperar e a recolher – confronto cenário A x cenário B",
                    f"R$ milhões. Diferença = B − A. Posição da ECD em {per:%m/%Y}.")
        ba = bal[bal["cenario"] == "A"].reset_index(drop=True)
        bb = bal[bal["cenario"] == "B"].reset_index(drop=True)
        linhas, dest = [], []
        for i, r in ba.iterrows():
            rb_ = bb.iloc[i]
            tt = str(r["tributo"]).startswith(("Total", "Posição"))
            if not tt and max(abs(r[str(F)]), abs(r[str(a1)]), abs(rb_[str(F)]), abs(rb_[str(a1)]), abs(r["atual"])) < 0.005e6:
                continue
            nome = r["tributo"] if tt else f"{r['lado']} – {re.sub(r' *[(].*[)]', '', str(r['tributo']))}"
            linhas.append([_corta(nome, 46), _m(r["atual"]), _m(r[str(F)]), _m(rb_[str(F)]), _m(rb_[str(F)] - r[str(F)]),
                           _m(r[str(a1)]), _m(rb_[str(a1)]), _m(rb_[str(a1)] - r[str(a1)])])
            dest.append(tt)
        larg = [3.1, 0.8, 0.7, 0.7, 0.75, 0.7, 0.7, 0.75]
        tb_ = d.tabela(s, 0.6, 1.75, sum(larg), 0.3 * (len(linhas) + 1),
                       ["Conta", f"ECD {per:%m/%Y}", f"A · {F}", f"B · {F}", "B − A", f"A · {a1}", f"B · {a1}", "B − A"], linhas, larg,
                       size=8, destaque=lambda i: dest[i])
        for row in tb_.rows:
            row.height = Inches(0.3)
        pa, pb = tot_("A", "Posição líquida (ativo − passivo)"), tot_("B", "Posição líquida (ativo − passivo)")
        dif = float(pb[str(a1)] - pa[str(a1)])
        rj1 = float(IB.at["Reajuste da receita bruta frente ao ano-base", a1])
        rjF = float(IB.at["Reajuste da receita bruta frente ao ano-base", F])
        pcA = float(ba.loc[ba["tributo"] == "PIS/COFINS a recuperar", str(F)].sum())
        pcB = float(bb.loc[bb["tributo"] == "PIS/COFINS a recuperar", str(F)].sum())
        X0 = 0.6 + sum(larg) + 0.25; W0 = 13.333 - 0.6 - X0
        d.box(s, X0, 1.75, W0, 4.75, LIGHT)
        d.tb(s, X0 + 0.2, 1.85, W0 - 0.35, 4.6, [
            [("O que olhar", {"bold": True, "color": NAVY, "size": 15})],
            [(("+" if dif >= 0 else "−") + f"R$ {_m(abs(dif))} mi", {"bold": True, "color": GREEN if dif >= 0 else RED, "size": 22})],
            [(f"de posição líquida em {a1} no cenário B (R$ {_m(pb[str(a1)])} mi) frente ao A (R$ {_m(pa[str(a1)])} mi).", {})],
            [("Por quê: ", {"bold": True, "color": NAVY}),
             (f"no B a receita bruta se ajusta para manter a líquida ({'+' if rjF >= 0 else '−'}{pp(abs(rjF))} em {F} e "
              f"{'+' if rj1 >= 0 else '−'}{pp(abs(rj1))} em {a1}). Em {F}, receita maior gera mais CBS, que consome mais PIS/COFINS a "
              f"recuperar (A R$ {_m(pcA)} x B R$ {_m(pcB)} mi). Em {a1}, receita menor reduz os débitos de IBS/CBS: menos a recolher e, "
              "se os créditos superam os débitos, saldo a recuperar. O ICMS a compensar com o IBS é igual nos dois (vem dos créditos).", {"size": 11})]],
             size=12)

    # ---- DRE nos dois cenários
    for cen in ("A", "B"):
        _slide_dre(d, R, cen, A3, f"DRE do cliente com a reforma – cenário {cen}")
        if COMPLETO:
            for bloco in [anos[i:i + 5] for i in range(0, len(anos), 5)]:
                _slide_dre(d, R, cen, bloco, f"DRE ano a ano – cenário {cen} ({bloco[0]} a {bloco[-1]})", com_expl=False)

    # ---- comparativo A x B dos impactos na DRE
    def _dre_v(c, chaves, a):
        dr = R[c]["dre"].set_index("chave")
        return float(sum(dr.at[k, a] for k in chaves if k in dr.index))
    lb_ = [("Receita bruta de vendas", ["rb"]), ("− Tributos sobre vendas", ["icms", "pc", "ipi", "cbs", "ibs"]),
           ("− Devoluções e cancelamentos", ["dev"]), ("= Receita líquida de vendas", ["rl"]), ("− Custo das mercadorias vendidas", ["cmv"]),
           ("= Lucro bruto", ["lb"]), ("Outras despesas e receitas (líquido)", ["lair", "-lb"]), ("= Resultado antes do IR e da CSLL", ["lair"]),
           ("− IR e CSLL", ["ir"]), ("= Lucro líquido", ["ll"])]

    def _v(c, ch, a):
        return sum((-1 if k.startswith("-") else 1) * _dre_v(c, [k.lstrip("-")], a) for k in ch)
    s = d.slide("DRE consolidada", "Impactos na DRE – cenário A x cenário B",
                f"R$ milhões. A: {CENARIOS['A'].lower()}; B: {CENARIOS['B'].lower()}. Diferença = B − A.")
    linhas, dest = [], []
    for rot, ch in lb_:
        lin = [rot, _m(_v("A", ch, a0))]
        for a in (F, a1):
            va_, vb_ = _v("A", ch, a), _v("B", ch, a)
            lin += [_m(va_), _m(vb_), _m(vb_ - va_)]
        linhas.append(lin); dest.append(rot.startswith("="))
    ml = lambda c, a: _v(c, ["ll"], a) / _v(c, ["rl"], a) if _v(c, ["rl"], a) else 0.0
    linhas.append(["Margem líquida (% da receita líquida)", pp(ml("A", a0))] +
                  sum([[pp(ml("A", a)), pp(ml("B", a)), ("−" if ml("B", a) < ml("A", a) else "") + pp(abs(ml("B", a) - ml("A", a)))] for a in (F, a1)], []))
    dest.append(False)
    larg = [3.0, 0.75, 0.72, 0.72, 0.72, 0.72, 0.72, 0.72]
    d.tabela(s, 0.6, 1.75, sum(larg), 0.34 * (len(linhas) + 1),
             ["Linha", f"{a0}", f"A · {F}", f"B · {F}", "B − A", f"A · {a1}", f"B · {a1}", "B − A"], linhas, larg, size=9,
             destaque=lambda i: dest[i])
    llA, llB = _v("A", ["ll"], a1), _v("B", ["ll"], a1)
    rbd = _v("B", ["rb"], a1) - _v("A", ["rb"], a1)
    lbd = _v("B", ["lb"], a1) - _v("A", ["lb"], a1)
    odd = _v("B", ["lair", "-lb"], a1) - _v("A", ["lair", "-lb"], a1)
    rj1 = float(IB.at["Reajuste da receita bruta frente ao ano-base", a1])
    cA = float(IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a1])
    c0 = float(IA.at["Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", a0])
    X0 = 0.6 + sum(larg) + 0.25; W0 = 13.333 - 0.6 - X0
    dif = llB - llA
    d.box(s, X0, 1.75, W0, 4.75, LIGHT)
    d.tb(s, X0 + 0.2, 1.85, W0 - 0.35, 4.6, [
        [("O que olhar", {"bold": True, "color": NAVY, "size": 15})],
        [(("+" if dif >= 0 else "−") + f"R$ {_m(abs(dif))} mi", {"bold": True, "color": GREEN if dif >= 0 else RED, "size": 22})],
        [(f"de lucro líquido em {a1} no cenário B (R$ {_m(llB)} mi) frente ao A (R$ {_m(llA)} mi).", {})],
        [("Cenário A: ", {"bold": True, "color": NAVY}),
         (f"o preço ao consumidor é mantido; a queda da carga sobre o preço ({pp(c0)} → {pp(cA)}) fica com a empresa.", {"size": 11})],
        [("Cenário B: ", {"bold": True, "color": GOLD}),
         (f"o preço cai {pp(abs(rj1))} para manter a receita líquida; a redução vai para o consumidor.", {"size": 11})],
        [("Diferença: ", {"bold": True, "color": NAVY}),
         (f"receita bruta R$ {_m(rbd)} mi, lucro bruto R$ {_m(lbd)} mi; outras despesas e receitas R$ {_m(odd)} mi (só o débito sobre "
          f"outras receitas muda); o IR/CSLL acompanha a diferença.", {"size": 11})]], size=12)

    # ---- indicadores A x B
    s = d.slide("Indicadores", f"Indicadores do impacto – cenário A x cenário B ({', '.join(map(str, A3))})",
                "Margens sobre a receita líquida de vendas; carga sobre a receita bruta. Valores em R$ milhões.")
    sel = ["Reajuste da receita bruta frente ao ano-base", "Margem bruta (% da receita líquida)", "EBITDA", "Margem EBITDA (% da receita líquida)",
           "Margem operacional – EBIT (% da receita líquida)", "Lucro líquido", "Margem líquida (% da receita líquida)",
           "Variação do lucro líquido frente ao ano-base", "Variação do lucro bruto frente ao ano-base", GANHO,
           "Receita não recorrente que sai (antes do IR)", "Carga sobre o preço ao consumidor (débitos ÷ receita bruta)"]
    fmt_ = lambda I, n_, a: pp(I.at[n_, a]) if I.at[n_, "formato"] == "pct" else _m(I.at[n_, a])
    a_ = [a for a in A3 if a != a0]
    linhas = [[_corta(n_, 52), fmt_(IA, n_, a0)] + [fmt_(IA, n_, a) for a in a_] + [fmt_(IB, n_, a) for a in a_] for n_ in sel]
    tb_ = d.tabela(s, 0.6, 1.75, 12.1, 0.29 * (len(linhas) + 1),
                   ["Indicador", f"{a0} (atual)"] + [f"A · {a}" for a in a_] + [f"B · {a}" for a in a_], linhas,
                   [4.5] + [7.6 / (1 + 2 * len(a_))] * (1 + 2 * len(a_)), size=10)
    for row in tb_.rows:
        row.height = Inches(0.29)
    rj = IB.at["Reajuste da receita bruta frente ao ano-base", a1]
    _leitura_ab(d, s, 1.85 + 0.29 * (len(linhas) + 1),
                f"sem repasse ao preço, o lucro líquido vai de R$ {_m(IA.at['Lucro líquido', a0])} mi para R$ {_m(IA.at['Lucro líquido', F])} mi "
                f"em {F} e R$ {_m(IA.at['Lucro líquido', a1])} mi em {a1}.",
                f"mantendo a receita líquida, a receita bruta varia {('+' if rj >= 0 else '−') + pp(abs(rj))} em {a1} e o lucro líquido fica em "
                f"R$ {_m(IB.at['Lucro líquido', a1])} mi: custo das mercadorias sem ICMS-ST e monofásico (lucro bruto "
                f"{('+' if IB.at['Variação do lucro bruto frente ao ano-base', a1] >= 0 else '−')}R$ "
                f"{_m(abs(IB.at['Variação do lucro bruto frente ao ano-base', a1]))} mi), outras despesas e receitas (R$ {_m(IB.at[GANHO, a1])} mi) "
                f"e receita não recorrente que sai (R$ {_m(IB.at['Receita não recorrente que sai (antes do IR)', a1])} mi), antes do IR.", size=11)
    if COMPLETO:
        for cen, I in (("A", IA), ("B", IB)):
            s = d.slide("Indicadores", f"Indicadores ano a ano – cenário {cen}", CENARIOS[cen] + ". Valores em R$ milhões.")
            linhas = [[_corta(n_, 60)] + [fmt_(I, n_, a) for a in anos] for n_ in I.index]
            d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(linhas) + 1), ["Indicador"] + [str(a) for a in anos], linhas,
                     [3.95] + [8.15 / len(anos)] * len(anos), size=9)

    # ---- trajetória (com balões do motivo da variação)
    s = d.slide("Trajetória", f"Lucro líquido por ano nos dois cenários ({a0}–{a1})", "R$ milhões. Nos balões, o que explica a variação frente a "
                f"{a0}: lucro bruto, outras despesas e receitas, receita não recorrente e IR/CSLL.")
    ch = d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 1.85, 12.1, 4.3, [str(a) for a in anos],
                   {"A · receita bruta estática": [IA.at["Lucro líquido", a] / 1e6 for a in anos],
                    "B · receita líquida estática": [IB.at["Lucro líquido", a] / 1e6 for a in anos]}, fmt="#,##0.00", cores=[NAVY, GOLD])
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    marcos = [a for a in (F, 2029, a1) if a in anos]
    _baloes(d, s, ch, anos, IA, IB, par, list(dict.fromkeys(marcos)))
    _leitura_ab(d, s, 6.25, "o preço ao consumidor não muda, então a troca de tributos sobre as vendas fica no resultado.",
                f"o preço se ajusta para manter a receita líquida; o que fica acima de {a0} é o custo sem os tributos embutidos e as outras "
                "despesas e receitas.", size=11)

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
    d.prs.save(str(destino))
    return destino
