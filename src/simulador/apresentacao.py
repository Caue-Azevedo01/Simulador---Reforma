"""Apresentação da simulação em PowerPoint (identidade visual BMS), gerada a partir do banco do projeto.

Mesma estrutura do deck do estudo Cliente: capa, premissas (alíquotas, legislação x hipóteses, base considerada), resumo
executivo, metodologia, resultados (mix, trajetória, DRE, reconciliação, grupos, tipo mercadológico, UF, itens, Imposto
Seletivo, preço), enquadramento e próximos passos. Todos os números vêm das tabelas `dre`, `resultado_agregado`,
`resumo_custo`, `beneficios` e `base_info`; os textos de leitura são montados a partir deles.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from . import banco
from .beneficios import SITUACOES_OK
from .config import Configuracao

ASSETS = Path(__file__).resolve().parents[2] / "assets"
NAVY, CAPA, GOLD = RGBColor(0x00, 0x23, 0x66), RGBColor(0x04, 0x19, 0x3A), RGBColor(0xE5, 0x9A, 0x19)
INK, MUTED, WHITE = RGBColor(0x40, 0x40, 0x40), RGBColor(0x6B, 0x72, 0x80), RGBColor(0xFF, 0xFF, 0xFF)
LIGHT, NAVY_L, GOLD_L = RGBColor(0xF6, 0xF8, 0xFB), RGBColor(0xEA, 0xF0, 0xF8), RGBColor(0xFD, 0xEB, 0xD8)
RED, BLUE, GREEN = RGBColor(0xBF, 0x4F, 0x4D), RGBColor(0x0F, 0x52, 0xBA), RGBColor(0x2E, 0x7D, 0x5B)
HEAD, BODY = "Arial Narrow", "Calibri"
SERIES = [NAVY, GOLD, BLUE, RED, GREEN, MUTED]


# ------------------------------------------------------------------ formatação pt-BR
def br(x: float, d: int = 1) -> str:
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pp(x: float, d: int = 1) -> str:
    v = round(float(x) * 100, d)
    return br(0.0 if abs(v) < 10 ** -d / 2 else v, d) + "%"


def sg(x: float, d: int = 1) -> str:
    v = round(float(x) * 100, d)
    v = 0.0 if abs(v) < 10 ** -d / 2 else v
    return ("+" if v > 0 else "") + br(v, d) + "%"


def curto(texto, n: int) -> str:
    """Nome curto para rótulo: até o primeiro ';' ou ',' (descrições da TIPI) e, se ainda longo, corta na palavra com '…'."""
    t = str(texto or "").strip()
    for sep in (";", ","):
        if sep in t and len(t) > n:
            t = t.split(sep)[0].strip()
    if len(t) <= n:
        return t
    t = t[:n - 1].rsplit(" ", 1)[0].rstrip(" –-,;")
    return t + "…"


def nao_inverter(serie) -> None:
    """Cor própria nos pontos negativos: cada <c:dPt> precisa de invertIfNegative=0 (sem ele o PowerPoint pinta a barra de branco)."""
    from pptx.oxml.ns import qn
    for dpt in serie._element.findall(qn("c:dPt")):
        if dpt.find(qn("c:invertIfNegative")) is None:
            el = dpt.makeelement(qn("c:invertIfNegative"), {"val": "0"})
            dpt.find(qn("c:idx")).addnext(el)


def mi(x: float, d: int = 1) -> str:
    return ("−" if x < -0.5 * 10 ** (6 - d) else "") + "R$ " + br(abs(x) / 1e6, d) + " mi"


class Deck:
    """Primitivas de layout (16:9, polegadas)."""

    def __init__(self, rodape: str):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.layout = self.prs.slide_layouts[6]
        self.rodape = rodape
        self.n = 0

    # ---- elementos básicos
    def tb(self, s, x, y, w, h, text, size=14, color=INK, bold=False, font=BODY, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False):
        b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = Inches(0.03)
        paras = text if isinstance(text, list) else [[(text, {})]]
        for i, para in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align; p.space_after = Pt(4)
            for t, o in para:
                r = p.add_run(); r.text = t; f = r.font
                f.size = Pt(o.get("size", size)); f.bold = o.get("bold", bold); f.italic = o.get("italic", italic)
                f.name = o.get("font", font); f.color.rgb = o.get("color", color)
        return b

    def box(self, s, x, y, w, h, fill, line=None, radius=True):
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid(); sh.fill.fore_color.rgb = fill; sh.shadow.inherit = False
        if line is not None:
            sh.line.color.rgb = line; sh.line.width = Pt(1)
        else:
            sh.line.fill.background()
        if radius:
            sh.adjustments[0] = 0.08
        return sh

    def circ(self, s, x, y, d, fill, text, size=14):
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        c.fill.solid(); c.fill.fore_color.rgb = fill; c.line.fill.background(); c.shadow.inherit = False
        tf = c.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = BODY

    def logo(self, s, nome, x, y, w):
        arq = ASSETS / nome
        if arq.exists():
            s.shapes.add_picture(str(arq), Inches(x), Inches(y), width=Inches(w))

    # ---- slides
    def slide(self, secao: str, titulo: str, sub: str = ""):
        s = self.prs.slides.add_slide(self.layout); self.n += 1
        s.background.fill.solid(); s.background.fill.fore_color.rgb = WHITE
        self.box(s, 0, 0, 13.333, 0.82, NAVY, radius=False)
        self.box(s, 0, 0.82, 13.333, 0.04, GOLD, radius=False)
        self.logo(s, "logo_bms_branco.png", 0.45, 0.14, 1.1)
        self.tb(s, 2.3, 0.16, 10.4, 0.5, secao.upper(), size=20, bold=True, color=GOLD, font=HEAD, anchor=MSO_ANCHOR.MIDDLE)
        self.tb(s, 0.6, 0.97, 12.1, 0.48, titulo, size=26, bold=True, color=NAVY, font=HEAD)
        if sub:
            self.tb(s, 0.6, 1.43, 12.1, 0.3, sub, size=13, color=MUTED)
        self.box(s, 0, 7.42, 13.333, 0.08, NAVY, radius=False)
        self.tb(s, 0.6, 7.02, 10.5, 0.3, self.rodape, size=10, color=MUTED)
        self.tb(s, 12.0, 7.02, 0.75, 0.3, str(self.n), size=10, color=MUTED, align=PP_ALIGN.RIGHT)
        return s

    def capa(self, cliente: str, base: str):
        s = self.prs.slides.add_slide(self.layout); self.n += 1
        s.background.fill.solid(); s.background.fill.fore_color.rgb = CAPA
        self.box(s, 0, 0, 13.333, 0.1, GOLD, radius=False); self.box(s, 0, 7.4, 13.333, 0.1, GOLD, radius=False)
        self.box(s, 5.1, 0.95, 3.13, 1.85, WHITE)
        self.logo(s, "logo_bms_colorido.png", 5.36, 1.12, 2.6)
        self.box(s, 5.92, 3.3, 1.5, 0.03, GOLD, radius=False)
        self.tb(s, 0.8, 3.6, 11.73, 0.5, "SIMULAÇÃO DA REFORMA TRIBUTÁRIA DO CONSUMO:", size=22, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
        self.tb(s, 0.8, 4.15, 11.73, 0.7, "IBS/CBS por cClassTrib e Imposto Seletivo", size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        self.tb(s, 0.8, 4.95, 11.73, 0.45, cliente.upper(), size=17, bold=True, color=NAVY_L, align=PP_ALIGN.CENTER)
        pill = self.box(s, 3.67, 5.55, 6.0, 0.45, CAPA, line=GOLD); pill.adjustments[0] = 0.5
        self.tb(s, 3.67, 5.55, 6.0, 0.45, "SIMULAÇÃO SUJEITA À VALIDAÇÃO DE PREMISSAS", size=13, bold=True, color=GOLD, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)
        self.tb(s, 0.8, 6.2, 11.73, 0.4, f"Base: {base}  |  {MESES[date.today().month - 1].capitalize()} de {date.today().year}", size=13,
                color=RGBColor(0xC9, 0xD3, 0xE3), align=PP_ALIGN.CENTER)

    def encerramento(self):
        s = self.prs.slides.add_slide(self.layout); self.n += 1
        s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
        self.logo(s, "logo_bms_branco.png", 4.67, 2.6, 4.0)

    # ---- tabela e gráficos
    def tabela(self, s, x, y, w, h, cab, linhas, larguras, size=12, destaque=None, cores=None):
        """linhas: lista de listas de texto. destaque(i) -> True pinta a linha; cores(i, j) -> RGB do texto (ou None)."""
        t = s.shapes.add_table(len(linhas) + 1, len(cab), Inches(x), Inches(y), Inches(w), Inches(h)).table
        for j, lw in enumerate(larguras):
            t.columns[j].width = Inches(lw)
        for j, c in enumerate(cab):
            self._cel(t.cell(0, j), c, True, WHITE, NAVY, PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER, size)
        for i, lin in enumerate(linhas):
            dest = bool(destaque and destaque(i))
            fill = NAVY_L if dest else (LIGHT if i % 2 else WHITE)
            for j, v in enumerate(lin):
                cor = (cores(i, j) if cores else None) or (NAVY if dest else INK)
                self._cel(t.cell(i + 1, j), v, dest or j > 0 and dest, cor, fill, PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT, size)
        return t

    @staticmethod
    def _cel(c, text, bold, color, fill, align, size):
        c.text = ""; p = c.text_frame.paragraphs[0]; p.alignment = align
        r = p.add_run(); r.text = str(text); r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = BODY
        c.fill.solid(); c.fill.fore_color.rgb = fill; c.vertical_anchor = MSO_ANCHOR.MIDDLE
        c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.03)

    def grafico(self, s, tipo, x, y, w, h, categorias, series: dict, fmt="0.0%", legenda=True, rotulos=True, cores=None):
        cd = CategoryChartData(); cd.categories = list(categorias)
        for nome, vals in series.items():
            cd.add_series(nome, [None if pd.isna(v) else float(v) for v in vals])
        ch = s.shapes.add_chart(tipo, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
        ch.has_title = False
        ch.font.size = Pt(11); ch.font.name = BODY; ch.font.color.rgb = INK
        ch.has_legend = legenda and len(series) > 1
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(11)
        if tipo not in (XL_CHART_TYPE.DOUGHNUT, XL_CHART_TYPE.PIE):
            va = ch.value_axis; va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE7, 0xEB)
            va.format.line.fill.background(); va.tick_labels.font.size = Pt(10); va.tick_labels.font.color.rgb = MUTED
            va.tick_labels.number_format = fmt; va.tick_labels.number_format_is_linked = False
            ca = ch.category_axis; ca.tick_labels.font.size = Pt(10); ca.tick_labels.font.color.rgb = INK
            ca.format.line.color.rgb = RGBColor(0xD1, 0xD5, 0xDB)
        cores = cores or SERIES
        for k, ser in enumerate(ch.series):
            c = cores[k % len(cores)]
            if tipo in (XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.LINE):
                ser.format.line.color.rgb = c; ser.format.line.width = Pt(3); ser.smooth = False
                ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = c; ser.marker.format.line.color.rgb = c
            elif tipo not in (XL_CHART_TYPE.DOUGHNUT, XL_CHART_TYPE.PIE):
                ser.format.fill.solid(); ser.format.fill.fore_color.rgb = c
                ser.invert_if_negative = False          # sem isso o PowerPoint pinta a barra negativa de branco
            if rotulos:
                dl = ser.data_labels; dl.show_value = True; dl.number_format = fmt; dl.number_format_is_linked = False
                dl.font.size = Pt(9)
                dl.font.color.rgb = WHITE if tipo == XL_CHART_TYPE.DOUGHNUT else (c if tipo == XL_CHART_TYPE.LINE_MARKERS else INK)
                if tipo == XL_CHART_TYPE.DOUGHNUT:
                    dl.font.size = Pt(12); dl.font.bold = True
                elif tipo == XL_CHART_TYPE.LINE_MARKERS:   # rótulos acima da 1ª linha e abaixo das demais: não ficam sobre a linha
                    dl.position = XL_LABEL_POSITION.ABOVE if k == 0 else XL_LABEL_POSITION.BELOW
        return ch

    def cartao(self, s, x, y, w, h, valor, texto, cor=NAVY, fundo=LIGHT, tam=26):
        self.box(s, x, y, w, h, fundo)
        self.tb(s, x + 0.2, y + 0.1, w - 0.4, 0.6, valor, size=tam, bold=True, color=cor, font=HEAD)
        self.tb(s, x + 0.2, y + 0.72, w - 0.4, h - 0.8, texto, size=12, color=INK)

    def leitura(self, s, y, texto, rotulo="Leitura: "):
        self.tb(s, 0.6, y, 12.1, 7.0 - y, [[(rotulo, {"bold": True, "color": NAVY}), (texto, {})]], size=12)


MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]


def _periodo_txt(info: dict) -> str:
    ini, fim, meses = info.get("periodo_inicial", ""), info.get("periodo_final", ""), int(info.get("meses", 0) or 0)
    if not ini:
        return "período importado"
    f = lambda p: f"{MESES[int(p[5:7]) - 1][:3]}/{p[:4]}"
    return f"saídas de {f(ini)}" if ini == fim else f"saídas de {f(ini)} a {f(fim)} ({meses} meses)"


def _unidade(info: dict) -> str:
    meses, fator = int(info.get("meses", 0) or 0), float(info.get("fator_dre", 1) or 1)
    tot = meses * fator
    if meses and abs(tot - 1) < 0.01:
        return "R$/mês" if meses == 1 else "R$/mês (média)"
    if meses and abs(tot - 12) < 0.01:
        return "R$/ano"
    return "R$ no período"


def gerar_pptx(con, destino: str | Path, cfg: Configuracao | None = None, cliente: str = "", politica: str = "") -> Path:
    cfg = cfg or Configuracao(); destino = Path(destino)
    info = banco.ler(con, "SELECT * FROM base_info").iloc[0].to_dict() if banco.existe(con, "base_info") else {}
    fator = float(info.get("fator_dre", 1) or 1)
    un = _unidade(info); base_txt = _periodo_txt(info)
    un_txt = {"R$/mês": "por mês", "R$/mês (média)": "média mensal", "R$/ano": "por ano"}.get(un, "no período")
    agg = banco.ler(con, "SELECT * FROM resultado_agregado")
    for c in agg.columns:
        if c not in ("dimensao", "chave", "ano", "linhas", "descricao", "margem_bruta", "carga_liquida", "carga_com_is", "variacao_teorica_preco",
                     "variacao_preco_margem"):
            agg[c] = agg[c] * fator
    tot = agg[agg["dimensao"] == "total"].set_index("ano").sort_index()
    anos = list(tot.index); a0, a1 = anos[0], anos[-1]
    resto = tot.loc[[a for a in anos if a > a0]]
    acrit = int(resto["lucro_bruto"].idxmin()) if len(resto) else a0
    anos_tab = [a for a in (a0, 2027, 2029, 2031, a1) if a in anos]
    dre = banco.ler(con, "SELECT ordem, linha, ano, valor FROM dre")
    D = dre.pivot_table(index=["ordem", "linha"], columns="ano", values="valor").reset_index()
    rb = float(tot.loc[a0, "receita_bruta"])

    d = Deck(f"Simulação Reforma Tributária – {cliente} – base {base_txt} ({un}) – sujeita à validação de premissas")
    d.capa(cliente or "Cliente", base_txt)

    # ---------------------------------------------------------------- premissas: alíquotas
    par = cfg.parametros_anos()
    s = d.slide("Premissas da simulação", "Alíquotas consideradas: IBS e CBS ano a ano",
                "Cronograma da EC 132/2023 e LC 214/2025 – alíquotas de referência estimadas")
    lin = []
    for _, p in par.iterrows():
        lin.append([str(int(p["ano"])), pp(p["cbs"], 2), pp(p["ibs"], 2), pp(p["cbs"] + p["ibs"], 2), pp(p["fator_icms"], 0),
                    "Sim" if p["pis_cofins_vigente"] else "Não", "Sim" if p["ipi_vigente"] else "Não",
                    ("Não" if not p["is_vigente"] else (f"Sim, desde {MESES[int(p['is_mes_inicio']) - 1][:3]}" if int(p["is_mes_inicio"]) > 1 else "Sim"))])
    d.tabela(s, 0.6, 1.9, 12.1, 4.35, ["Ano", "CBS", "IBS", "CBS + IBS", "ICMS (fator)", "PIS/COFINS", "IPI", "Imposto Seletivo"], lin,
             [1.3, 1.5, 1.5, 1.6, 1.6, 1.5, 1.4, 1.7], destaque=lambda i: int(par.iloc[i]["ano"]) in (acrit, a1))
    d.tb(s, 0.6, 6.4, 12.1, 0.55, "Reduções: 60% (Anexos IV, VII, VIII e IX) e alíquota zero (Anexos I e XV) aplicadas por cClassTrib. "
         "CBS de referência 11,3% (TCU). Imposto Seletivo pela MP 1.399/2026 a partir de 02/02/2027 (próximo slide).", size=12, color=GOLD, bold=True)

    # ---------------------------------------------------------------- premissas: Imposto Seletivo
    isel = cfg.imposto_seletivo()
    cis0 = agg[(agg["dimensao"] == "categoria_is") & (agg["ano"] == a0) & (agg["chave"] != "Fora do IS")].set_index("chave")["receita_bruta"]
    s = d.slide("Premissas da simulação", "Imposto Seletivo: alíquotas da MP 1.399/2026, a partir de 02/02/2027",
                "Alíquota do IS = alíquota inicial × fator de conversão (Anexos IV e V) – categorias com venda na base do cliente")
    tem = isel[isel["categoria"].isin(cis0.index)].copy()
    tem["receita"] = tem["categoria"].map(cis0)
    tem = tem.sort_values("receita", ascending=False) if len(tem) else isel.head(8).assign(receita=0.0)
    num = lambda x: float(str(x).replace(",", ".") or 0)
    casas = lambda a: 0 if abs(a * 100 - round(a * 100)) < 1e-9 else (1 if abs(a * 1000 - round(a * 1000)) < 1e-9 else 2)
    lin = [[r_.categoria, curto(str(r_.valores).replace(",", ", "), 26), pp(num(r_.aliquota_inicial), casas(num(r_.aliquota_inicial))),
            br(num(r_.fator), 2), pp(r_.aliquota, casas(r_.aliquota)), mi(r_.receita) if r_.receita else "–"]
           for r_ in tem.head(9).itertuples()]
    rh = 0.42 if len(lin) <= 6 else 0.34
    d.tabela(s, 0.6, 1.9, 8.4, rh * (len(lin) + 1), ["Categoria", "NCM", "Inicial", "Fator", "Alíquota IS", f"Receita {a0}"], lin,
             [2.75, 1.85, 0.85, 0.75, 1.0, 1.2], size=11 if len(lin) <= 6 else 10)
    regras = [("Início", "02/02/2027 (noventena). Em janeiro de 2027 não há IS e o IPI desses produtos continua."),
              ("Base no modelo", "custo de compra: o IS é pago pelo fabricante e chega embutido no preço, sem crédito."),
              ("2028 em diante", "alíquotas de 2027 mantidas por hipótese, até a lei (projeto até 31/05/2027)."),
              ("Cigarros", "66,7% sobre 15% do preço de varejo + R$ 3,50 por maço (vintena)."),
              ("Não simulado", "ajustes de veículos (eficiência, fonte de energia).")]
    for i, (t_, x_) in enumerate(regras):
        y = 1.9 + i * 0.92
        d.box(s, 9.25, y, 3.5, 0.84, LIGHT)
        d.tb(s, 9.4, y + 0.04, 3.25, 0.78, [[(t_ + ": ", {"bold": True, "color": NAVY}), (x_, {})]], size=10)
    d.tb(s, 0.6, 6.45, 8.4, 0.4, "Tabela completa (todas as categorias e NCM) na aba “Premissas” da planilha.", size=10, italic=True, color=MUTED)

    # ---------------------------------------------------------------- premissas: legislação x hipóteses
    t0 = tot.loc[a0]
    compra = t0["custo_compra"] + t0["icms_credito"] + t0["pis_cofins_credito"] + t0["ipi_custo"]
    s = d.slide("Premissas da simulação", "Premissas: legislação vigente e hipóteses econômicas",
                "O que vem da lei (vigente ou já aprovada) e o que é hipótese de modelagem")
    d.tb(s, 0.6, 1.85, 6.0, 0.4, f"Alíquotas médias efetivas apuradas ({a0})", size=15, bold=True, color=NAVY)
    d.tabela(s, 0.6, 2.3, 6.0, 2.0, ["Tributo", "Nas vendas", "Nas compras"],
             [["ICMS", pp(t0["icms_debito"] / rb, 2), pp(t0["icms_credito"] / compra, 2)],
              ["PIS + COFINS", pp(t0["pis_cofins_debito"] / rb, 2), pp(t0["pis_cofins_credito"] / compra, 2)],
              ["IPI (custo)", "–", pp(t0["ipi_custo"] / compra, 2)]], [2.8, 1.6, 1.6])
    d.tb(s, 0.6, 4.6, 6.0, 1.9, [[("Lei aprovada: ", {"bold": True, "color": NAVY}),
                                 ("EC 132/2023 e LC 214/2025 – transição, reduções de 60% e alíquota zero por cClassTrib; MP 1.399/2026 – "
                                  "alíquotas do Imposto Seletivo de 2027. ", {})],
                                [("Ainda a definir: ", {"bold": True, "color": RED}),
                                 ("alíquota de referência do IBS (Senado) e alíquotas do Imposto Seletivo a partir de 2028 (lei).", {})]], size=12)
    hip = [("Preço ao consumidor constante", "mede o tamanho do efeito; não é previsão de preço."),
           ("Volume e mix constantes", "sem elasticidade de demanda."),
           ("Custo de compra líquido constante", "o fornecedor mantém o preço líquido de tributos; o IPI sai em 2027."),
           ("ICMS da compra com ST", "calculado pela alíquota interna da UF e creditado; o ST retido fica no custo."),
           ("PIS/COFINS sem crédito no custo", "CST 70/72/73/75 permanece no valor de compra."),
           ("Crédito de entrada pelo CMV vendido", "proxy das compras do período; sem créditos de despesas.")]
    d.tb(s, 7.0, 1.85, 5.75, 0.4, "Hipóteses econômicas da modelagem", size=15, bold=True, color=NAVY)
    for i, (t, x) in enumerate(hip):
        y = 2.3 + i * 0.75
        d.box(s, 7.0, y, 5.75, 0.65, LIGHT); d.circ(s, 7.12, y + 0.15, 0.34, GOLD, str(i + 1), size=11)
        d.tb(s, 7.6, y + 0.03, 5.05, 0.6, [[(t + ": ", {"bold": True, "color": NAVY}), (x, {})]], size=12, anchor=MSO_ANCHOR.MIDDLE)

    # ---------------------------------------------------------------- base considerada
    if banco.existe(con, "resumo_custo"):
        cus = banco.ler(con, "SELECT status_custo, linhas, receita_bruta FROM resumo_custo ORDER BY receita_bruta DESC")
        tl, tr = cus["linhas"].sum(), cus["receita_bruta"].sum()
        ok = cus[~cus["status_custo"].str.startswith("Sem custo")]
        itens_tot = con.execute("SELECT COUNT(DISTINCT item) FROM saidas").fetchone()[0]
        itens_ok = int(agg.loc[(agg["dimensao"] == "item") & (agg["ano"] == a0), "chave"].nunique())
        s = d.slide("Premissas da simulação", f"Base considerada: {br(ok['linhas'].sum(), 0)} de {br(tl, 0)} linhas e {br(itens_ok, 0)} de {br(itens_tot, 0)} itens",
                    "Item = código do produto. Linhas sem custo de compra apurado ficam fora da simulação")
        faixas = ["mês da venda", "1 a 3 meses antes", "4 a 12 meses antes", "mais de 12 meses antes", "sem data", "Sem custo"]
        rot_faixa = {"mês da venda": "Compra do mês da venda", "1 a 3 meses antes": "Compra de 1 a 3 meses antes",
                     "4 a 12 meses antes": "Compra de 4 a 12 meses antes", "mais de 12 meses antes": "Compra de mais de 12 meses antes",
                     "sem data": "Sem data (média de todas as compras)", "Sem custo": "Sem custo – fora da análise"}
        cus["faixa"] = cus["status_custo"].map(lambda t: next((f for f in faixas if f in t), "Outros"))
        gf = cus.groupby("faixa")[["linhas", "receita_bruta"]].sum()
        gf = gf.reindex([f for f in faixas + ["Outros"] if f in gf.index])
        lin = [[rot_faixa.get(f, f), br(r.linhas, 0), pp(r.linhas / tl), mi(r.receita_bruta * fator), pp(r.receita_bruta / tr)]
               for f, r in zip(gf.index, gf.itertuples())]
        lin.append(["Total da base", br(tl, 0), "100,0%", mi(tr * fator), "100,0%"])
        d.tabela(s, 0.6, 1.95, 8.3, 0.42 * (len(lin) + 1), ["Origem do custo", "Linhas de venda", "% das linhas", "Receita bruta", "% da receita"], lin,
                 [3.4, 1.2, 1.1, 1.5, 1.1], destaque=lambda i: i == len(lin) - 1,
                 cores=lambda i, j: RED if lin[i][0].startswith("Sem custo") and j > 0 else None)
        d.tb(s, 0.6, 1.95 + 0.42 * (len(lin) + 1) + 0.08, 8.3, 0.3, "Em cada faixa: média da loja + item; sem compra da loja, média do item na "
             "empresa. O detalhe por nível está na aba “Cobertura de custo” da planilha.", size=10, italic=True, color=MUTED)
        cob = ok["receita_bruta"].sum() / max(tr, 1e-9)
        for i, (v, t, c) in enumerate([(pp(cob, 0), "da receita bruta coberta pela simulação", NAVY),
                                       (pp(1 - cob, 0), "da receita sem custo de compra (fora da análise)", RED),
                                       (br(tl - ok["linhas"].sum(), 0), "linhas de venda excluídas", NAVY)]):
            d.cartao(s, 9.2, 1.95 + i * 1.3, 3.55, 1.15, v, t, cor=c)
        d.leitura(s, 5.95, "o custo de cada venda vem da compra do mesmo mês ou, sem ela, da entrada mais recente do item (loja + item; na falta, média do item na empresa). "
                           "A receita sem custo tem margem e regime próprios: se relevante, completar o custo antes da decisão.", "Atenção: ")

    # ---------------------------------------------------------------- resumo executivo
    lb = tot["lucro_bruto"]; mg = tot["margem_bruta"]
    s = d.slide("Resumo executivo", f"Lucro bruto de {mi(lb[a0])} em {a0} a {mi(lb[a1])} em {a1}; {acrit} é o ano crítico",
                f"Preço ao consumidor mantido – valores em {un}")
    for i, (a, rot) in enumerate([(a0, "hoje"), (acrit, "ano crítico"), (a1, "regime pleno")]):
        cor = RED if a == acrit and lb[a] < lb[a0] else NAVY
        d.cartao(s, 0.6 + i * 4.1, 1.95, 3.9, 1.6, mi(lb[a]), f"Lucro bruto {a} ({rot}) – margem {pp(mg[a])}", cor=cor, tam=30)
    is_ = tot["imposto_seletivo"]
    txt = [f"Em {acrit}, o lucro bruto varia {mi(lb[acrit] - lb[a0])} ({sg(lb[acrit] / lb[a0] - 1)}) frente a {a0}: "
           f"CBS cheia, fim do PIS/COFINS e do IPI e entrada do Imposto Seletivo ({mi(is_[acrit])}, sem crédito).",
           f"Em {a1}, com o ICMS extinto e IBS/CBS plenos, o lucro bruto chega a {mi(lb[a1])} ({sg(lb[a1] / lb[a0] - 1)}).",
           f"A variação teórica de preço para preservar o lucro bruto de {a0} é de {sg(tot.loc[acrit, 'variacao_teorica_preco'])} em {acrit} "
           f"e {sg(tot.loc[a1, 'variacao_teorica_preco'])} em {a1}."]
    for i, t in enumerate(txt):
        y = 3.9 + i * 0.95
        d.circ(s, 0.6, y + 0.12, 0.45, GOLD, str(i + 1)); d.tb(s, 1.25, y, 11.45, 0.85, t, size=14, anchor=MSO_ANCHOR.MIDDLE)

    # ---------------------------------------------------------------- metodologia
    s = d.slide("Metodologia", "Como a simulação foi construída", "Da nota fiscal de venda à DRE por ano, item a item")
    etapas = [("Vendas", "Saídas por loja × item × CFOP: receita, ICMS, PIS/COFINS e IPI."),
              ("Custo", "Custo médio das compras para revenda (loja + item → item), líquido dos tributos recuperáveis."),
              ("Enquadramento", "cClassTrib por NCM nos Anexos da LC 214/2025 (ou informado pelo cliente) e Imposto Seletivo."),
              ("Projeção", f"Cada linha projetada de {a0} a {a1} pelo cronograma de transição, com preço constante."),
              ("DRE", "Soma das linhas: receita líquida, CMV, lucro bruto, apuração e reconciliação.")]
    for i, (t, x) in enumerate(etapas):
        xx = 0.6 + i * 2.48
        d.box(s, xx, 2.1, 2.3, 3.6, NAVY_L if i % 2 else LIGHT)
        d.circ(s, xx + 0.85, 2.3, 0.6, NAVY, str(i + 1), size=16)
        d.tb(s, xx + 0.1, 3.05, 2.1, 0.45, t, size=17, bold=True, color=NAVY, align=PP_ALIGN.CENTER, font=HEAD)
        d.tb(s, xx + 0.15, 3.55, 2.0, 2.0, x, size=12, align=PP_ALIGN.CENTER)
    d.leitura(s, 6.0, "o modelo é linear por linha de venda: a soma das linhas é igual ao total por grupo, tipo mercadológico, UF e empresa. "
                      "Planilha de apoio com todas as visões exportada junto com esta apresentação.", "Rastreabilidade: ")

    # ---------------------------------------------------------------- mix por grupo
    grp = agg[(agg["dimensao"] == "grupo") & (agg["ano"] == a0)].sort_values("receita_bruta", ascending=False)
    if len(grp):
        zero = grp.loc[grp["chave"].str.contains("Zero"), "receita_bruta"].sum() / rb
        s = d.slide("Resultados da simulação", f"{pp(zero)} do faturamento terá alíquota zero", "Mix de vendas por tratamento do cClassTrib")
        ch = d.grafico(s, XL_CHART_TYPE.DOUGHNUT, 0.6, 1.9, 6.0, 4.9, grp["chave"], {"Receita": grp["receita_bruta"] / rb}, legenda=True)
        ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
        cores_g = {"Alíquota Padrão": NAVY, "Alíquota Zero": GREEN, "Redução 60%": GOLD}
        for k, pt in enumerate(ch.plots[0].series[0].points):
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = cores_g.get(grp.iloc[k]["chave"], SERIES[k % len(SERIES)])
        lin = [[g.chave, mi(g.receita_bruta), pp(g.receita_bruta / rb), pp(g.margem_bruta)] for g in grp.itertuples()]
        d.tabela(s, 7.0, 2.1, 5.75, 0.5 * (len(lin) + 1), ["Grupo", "Receita bruta", "% receita", f"Margem {a0}"], lin, [2.15, 1.4, 1.1, 1.1])
        d.tb(s, 7.0, 4.3, 5.75, 2.5, "Alíquota zero: Cesta Básica (Anexo I) e hortícolas, frutas e ovos (Anexo XV). Redução de 60%: alimentos (Anexo VII), "
             "higiene e limpeza (Anexo VIII) e demais anexos. O enquadramento por item está na aba Benefícios da planilha.", size=12)

    # ---------------------------------------------------------------- trajetória
    s = d.slide("Resultados da simulação", f"A margem bruta vai de {pp(mg[a0])} em {a0} a {pp(mg[acrit])} em {acrit} e {pp(mg[a1])} em {a1}",
                "Margem bruta e carga tributária total (com IS), % da receita bruta – preço ao consumidor mantido")
    d.grafico(s, XL_CHART_TYPE.LINE_MARKERS, 0.5, 1.85, 12.3, 4.9, [str(a) for a in anos],
              {"Margem bruta": mg.values, "Carga tributária c/ IS": tot["carga_com_is"].values}, cores=[NAVY, GOLD])
    d.leitura(s, 6.75, "a carga sobe na transição (CBS cheia + IS, ICMS ainda integral) e cai com a extinção do ICMS em 2033.")

    # ---------------------------------------------------------------- DRE e reconciliação
    def linhas_dre(ordens):
        out = []
        for o in ordens:
            r = D[D["ordem"] == o]
            if r.empty:
                continue
            r = r.iloc[0]; nome = r["linha"]
            vals = []
            for a in anos_tab:
                v = r.get(a, 0.0)
                vals.append(pp(v) if "Margem" in nome or "%" in nome else ("–" if abs(v) < 0.05e6 else br(v / 1e6)))
            out.append([nome] + vals)
        return out

    cab = dre.drop_duplicates("ordem").sort_values("ordem")      # inclui as linhas de seção (sem valor), que o pivot descarta
    ordens = list(cab["ordem"])
    nomes = dict(zip(cab["ordem"], cab["linha"]))
    secoes, atual = {}, None                       # blocos da tabela `dre`, separados pelas linhas "1.", "2.", "3."
    for o in ordens:
        if nomes[o][:2] in ("1.", "2.", "3."):
            atual = nomes[o][:1]; continue
        if atual and "Conferência" not in nomes[o]:
            secoes.setdefault(atual, []).append(o)
    sec1, sec2, sec3 = secoes.get("1", []), secoes.get("2", []), secoes.get("3", [])
    for titulo, sub, ords in [(f"DRE: lucro bruto de {mi(lb[a0])} em {a0} a {mi(lb[a1])} em {a1}",
                               "Visão contábil – tributos sobre vendas deduzidos da receita; CMV líquido dos tributos recuperáveis", sec1),
                              ("Reconciliação: custo de compra, créditos e tributo a recolher",
                               "Compra bruta (nota fiscal) − créditos recuperáveis = CMV; apuração fiscal como memória, fora da DRE", sec2 + sec3)]:
        lin = linhas_dre(ords)
        if not lin:
            continue
        s = d.slide("Resultados da simulação", titulo, sub)
        n = len(lin)
        d.tabela(s, 0.6, 1.9, 12.1, min(4.9, 0.36 * (n + 1)), [f"R$ mi ({un_txt})"] + [str(a) for a in anos_tab], lin,
                 [4.6] + [1.5] * len(anos_tab), size=12 if n <= 10 else 11,
                 destaque=lambda i, lin=lin: lin[i][0].startswith(("(=)", "Receita bruta", "Lucro")),
                 cores=lambda i, j, lin=lin: RED if j > 0 and anos_tab[j - 1] == acrit and "Lucro" in lin[i][0] else None)
        if ords is sec1:
            d.leitura(s, 6.25, "a margem evolui pelas deduções da receita (ICMS sai, CBS/IBS entram por fora) e pela composição do CMV (sai o IPI, "
                               "entra o IS). O custo de compra líquido é constante por hipótese – a reconciliação com os créditos está no próximo slide.")

    # ---------------------------------------------------------------- margem por grupo
    g = agg[agg["dimensao"] == "grupo"]
    if len(g):
        piv = g.pivot_table(index="chave", columns="ano", values="margem_bruta")
        ordem = grp["chave"].tolist()
        piv = piv.reindex(ordem)
        s = d.slide("Resultados da simulação", "Margem bruta por grupo de cClassTrib", "% do faturamento do grupo – preço ao consumidor mantido")
        d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.5, 1.85, 8.0, 5.0, piv.index, {str(a): piv[a] for a in (a0, acrit, a1) if a in piv.columns},
                  cores=[MUTED, RED, NAVY])
        pg = g[g["ano"].isin([acrit, a1])].pivot_table(index="chave", columns="ano", values="variacao_teorica_preco").reindex(ordem)
        lin = [[k, sg(pg.loc[k, acrit]), sg(pg.loc[k, a1])] for k in pg.index]
        d.tb(s, 8.8, 1.9, 4.0, 0.4, "Variação teórica de preço p/ preservar o lucro", size=13, bold=True, color=NAVY)
        d.tabela(s, 8.8, 2.4, 4.0, 0.45 * (len(lin) + 1), ["Grupo", str(acrit), str(a1)], lin, [2.0, 1.0, 1.0],
                 cores=lambda i, j: (RED if lin[i][j].startswith("+") else GREEN) if j else None)

    # ---------------------------------------------------------------- tipo mercadológico (capítulo NCM)
    cap = agg[agg["dimensao"] == "capitulo"]
    if len(cap):
        b0 = cap[cap["ano"] == a0].set_index("chave"); b1 = cap[cap["ano"] == a1].set_index("chave"); bc = cap[cap["ano"] == acrit].set_index("chave")
        top = b0.sort_values("receita_bruta", ascending=False).head(12).index
        dl = ((b1.loc[top, "lucro_bruto"] - b0.loc[top, "lucro_bruto"]) / 1e6).sort_values()
        rot = [f"{c} – {curto(b0.loc[c, 'descricao'], 34)}" for c in dl.index]
        s = d.slide("Resultados por tipo mercadológico", f"Variação do lucro bruto em {a1} x {a0} nos 12 maiores tipos mercadológicos",
                    f"Tipo mercadológico = capítulo da NCM (2 primeiros dígitos) – R$ mi ({un_txt})")
        ch = d.grafico(s, XL_CHART_TYPE.BAR_CLUSTERED, 0.4, 1.8, 7.6, 5.1, rot, {"Variação do lucro bruto": dl.values}, fmt="#,##0.0", legenda=False)
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW   # rótulos à esquerda, fora das barras negativas
        for k, pt in enumerate(ch.plots[0].series[0].points):
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = RED if dl.values[k] < 0 else NAVY
        nao_inverter(ch.plots[0].series[0])
        lin = [[f"{c} – {curto(b0.loc[c, 'descricao'], 20)}", mi(b0.loc[c, "receita_bruta"]), pp(b0.loc[c, "margem_bruta"]),
                pp(bc.loc[c, "margem_bruta"]) if c in bc.index else "–", pp(b1.loc[c, "margem_bruta"])] for c in top[:10]]
        d.tabela(s, 8.2, 1.85, 4.6, 4.6, ["Tipo", "Receita", f"Mg {a0}", f"Mg {acrit}", f"Mg {a1}"], lin, [1.9, 0.9, 0.6, 0.6, 0.6], size=9,
                 cores=lambda i, j: RED if j == 3 and lin[i][3] != "–" and float(lin[i][3].rstrip("%").replace(".", "").replace(",", ".")) < 0 else None)
        d.tb(s, 8.2, 6.5, 4.6, 0.45, "Abertura completa na aba “Por tipo mercadológico” da planilha.", size=10, italic=True, color=MUTED)

        # ------------------------------------------------------------ preço para manter a margem do ano-base
        if "variacao_preco_margem" in agg:
            vm = lambda dim, ano: agg[(agg["dimensao"] == dim) & (agg["ano"] == ano)].set_index("chave")["variacao_preco_margem"]
            top8 = list(b0.sort_values("receita_bruta", ascending=False).head(10).index)
            vc, v1 = vm("capitulo", acrit).reindex(top8), vm("capitulo", a1).reindex(top8)
            ordem = v1.sort_values().index
            s = d.slide("Resultados por tipo mercadológico", f"Quanto o preço precisa variar para manter a margem de {a0}",
                        f"Variação teórica do preço ao consumidor que preserva a margem bruta de {a0} – 10 maiores tipos mercadológicos e visões gerais")
            rot = [f"{c} – {curto(b0.loc[c, 'descricao'], 30)}" for c in ordem]
            ch = d.grafico(s, XL_CHART_TYPE.BAR_CLUSTERED, 0.4, 1.8, 7.6, 5.0, rot,
                           {str(acrit): (vc.reindex(ordem)).values, str(a1): (v1.reindex(ordem)).values}, fmt="+0.0%;-0.0%", cores=[GOLD, NAVY])
            ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            tg = vm("total", acrit), vm("total", a1)
            gr_c, gr_1 = vm("grupo", acrit), vm("grupo", a1)
            is_c, is_1 = vm("categoria_is", acrit), vm("categoria_is", a1)
            lin = [["Empresa (total)", sg(float(tg[0].iloc[0])), sg(float(tg[1].iloc[0]))]]
            lin += [[g, sg(float(gr_c.get(g, np.nan))), sg(float(gr_1.get(g, np.nan)))] for g in gr_1.index]
            cis_top = [k for k in cis0.sort_values(ascending=False).index[:4] if k in is_1.index]
            lin += [[curto(f"IS – {k}", 30), sg(float(is_c.get(k, np.nan))), sg(float(is_1.get(k, np.nan)))] for k in cis_top]
            d.tabela(s, 8.2, 1.85, 4.6, 0.38 * (len(lin) + 1), ["Visão", str(acrit), str(a1)], lin, [2.6, 1.0, 1.0], size=10,
                     destaque=lambda i: i == 0, cores=lambda i, j: (RED if lin[i][j].startswith("+") else GREEN) if j else None)
            d.tb(s, 8.2, min(1.95 + 0.38 * (len(lin) + 1), 6.0), 4.6, 0.85,
                 "Positivo = aumento necessário; negativo = há espaço para reduzir o preço sem perder margem. Todas as visões, ano a ano, "
                 "nas abas da planilha (coluna “Variação de preço p/ manter a margem”).", size=10, italic=True, color=MUTED)

    # ---------------------------------------------------------------- UF
    uf = agg[(agg["dimensao"] == "uf") & (agg["chave"] != "N/I")]
    if uf["chave"].nunique() > 1:
        piv = uf.pivot_table(index="ano", columns="chave", values="margem_bruta")
        rec = uf[uf["ano"] == a0].set_index("chave")["receita_bruta"].sort_values(ascending=False)
        ufs = list(rec.index[:5])
        s = d.slide("Resultados por estado", "Margem bruta por UF", "% do faturamento – preço ao consumidor mantido")
        d.grafico(s, XL_CHART_TYPE.LINE_MARKERS, 0.5, 1.85, 7.2, 5.0, [str(a) for a in piv.index], {u: piv[u] for u in ufs})
        lin = [[u, mi(rec[u]), pp(rec[u] / rec.sum()), pp(piv.loc[a0, u]), pp(piv.loc[acrit, u]), pp(piv.loc[a1, u])] for u in ufs]
        d.tabela(s, 7.9, 1.95, 4.9, 0.5 * (len(lin) + 1), ["UF", "Receita", "%", f"Mg {a0}", f"Mg {acrit}", f"Mg {a1}"], lin, [0.6, 1.2, 0.7, 0.8, 0.8, 0.8], size=11)

    # ---------------------------------------------------------------- top itens
    it = agg[agg["dimensao"] == "item"]
    if len(it):
        i0 = it[it["ano"] == a0].set_index("chave"); i1 = it[it["ano"] == a1].set_index("chave")
        k = pd.DataFrame({"desc": i0["descricao"], "rb": i0["receita_bruta"], "m0": i0["margem_bruta"], "m1": i1["margem_bruta"].reindex(i0.index),
                          "dl": i1["lucro_bruto"].reindex(i0.index) - i0["lucro_bruto"]}).dropna(subset=["dl"])
        s = d.slide("Resultados por item", f"Top 10 itens: maiores ganhos e perdas de lucro bruto em {a1}",
                    f"Variação do lucro bruto {a1} x {a0}, R$ mil ({un_txt}) por item – preço ao consumidor mantido")
        for j, (nome, df, c) in enumerate([("Maiores impactos positivos", k.sort_values("dl", ascending=False).head(10), NAVY),
                                           ("Maiores impactos negativos", k.sort_values("dl").head(10), RED)]):
            x0 = 0.6 + j * 6.15
            d.tb(s, x0, 1.8, 5.95, 0.35, nome, size=14, bold=True, color=c)
            lin = [[str(r.desc)[:34], ("+" if r.dl > 0 else "") + br(r.dl / 1e3, 0), pp(r.m0), pp(r.m1)] for r in df.itertuples()]
            d.tabela(s, x0, 2.2, 5.95, 4.4, ["Item", "Δ (R$ mil)", f"Mg {a0}", f"Mg {a1}"], lin, [3.35, 0.9, 0.85, 0.85], size=10,
                     cores=lambda i, jj, c=c: c if jj in (1, 3) else None)

    # ---------------------------------------------------------------- Imposto Seletivo
    cis = agg[(agg["dimensao"] == "categoria_is") & (agg["chave"] != "Fora do IS")]
    if len(cis) and float(tot["imposto_seletivo"].max()) > 0:
        aliq = cfg.imposto_seletivo().set_index("categoria")["aliquota"]
        c0 = cis[cis["ano"] == a0].set_index("chave"); cc = cis[cis["ano"] == acrit].set_index("chave"); c1 = cis[cis["ano"] == a1].set_index("chave")
        s = d.slide("Imposto Seletivo", f"Imposto Seletivo: {mi(tot.loc[acrit, 'imposto_seletivo'])} sem crédito em {acrit} (MP 1.399/2026)",
                    f"Impacto por categoria ({un}) – o IS chega embutido no custo de compra; alíquotas de 2027 da MP 1.399/2026, a partir de 02/02/2027")
        casas = lambda a: 0 if abs(a * 100 - round(a * 100)) < 1e-9 else (1 if abs(a * 1000 - round(a * 1000)) < 1e-9 else 2)
        lin = [[k, pp(aliq.get(k, 0), casas(aliq.get(k, 0))), mi(c0.loc[k, "receita_bruta"]), mi(cc.loc[k, "imposto_seletivo"]),
                pp(c0.loc[k, "margem_bruta"]), pp(cc.loc[k, "margem_bruta"]), pp(c1.loc[k, "margem_bruta"]), sg(cc.loc[k, "variacao_teorica_preco"])]
               for k in c0.sort_values("receita_bruta", ascending=False).index]
        rh, tam = (0.5, 12) if len(lin) <= 5 else (0.34, 10)      # muitas categorias: linhas mais baixas para caber no slide
        d.tabela(s, 0.6, 1.95, 12.1, rh * (len(lin) + 1), ["Categoria", "Alíquota MP 1.399", f"Receita {a0}", f"IS {acrit}", f"Margem {a0}",
                                                           f"Margem {acrit}", f"Margem {a1}", f"Preço p/ preservar lucro ({acrit})"], lin,
                 [2.9, 1.3, 1.4, 1.2, 1.1, 1.2, 1.1, 1.9], size=tam, cores=lambda i, j: RED if j in (3, 5) else None)
        d.leitura(s, min(2.15 + rh * (len(lin) + 1), 6.0),
                  "o IS incide sobre o custo de compra e não gera crédito. Alíquota = alíquota inicial × fator de conversão (MP 1.399/2026, "
                  "Anexos IV e V). Em 2027 o IS começa em 02/02 (janeiro ainda com IPI); de 2028 em diante, mantidas as alíquotas de 2027 por "
                  "hipótese, até a lei prevista para 2028. Cigarros: 66,7% sobre 15% do preço de varejo + R$ 3,50 por maço.")

    # ---------------------------------------------------------------- enquadramento (benefícios)
    if banco.existe(con, "beneficios"):
        ben = banco.ler(con, "SELECT situacao, descricao_situacao, faturamento, item, descricao, mensagem FROM beneficios")
        fat = ben["faturamento"].sum()
        r = (ben.groupby("descricao_situacao").agg(itens=("item", "count"), fat=("faturamento", "sum")).reset_index()
             .sort_values("fat", ascending=False))
        s = d.slide("Enquadramento", "Enquadramento dos itens nos Anexos da LC 214/2025",
                    f"Situação do cClassTrib por item – política: {politica or 'sistema'}")
        lin = [[x.descricao_situacao, br(x.itens, 0), mi(x.fat * fator), pp(x.fat / max(fat, 1e-9))] for x in r.itertuples()]
        d.tabela(s, 0.6, 1.95, 7.6, min(4.8, 0.42 * (len(lin) + 1)), ["Situação", "Itens", "Faturamento", "%"], lin, [4.3, 0.9, 1.4, 1.0], size=11,
                 cores=lambda i, j: RED if lin[i][0].startswith(("Risco", "Inconsist")) else (GOLD if lin[i][0].startswith(("Atenção", "Enquadrado pelo sistema – conferir", "Oportunidade")) else None))
        rev = ben[~ben["situacao"].isin(SITUACOES_OK)].sort_values("faturamento", ascending=False).head(8)
        d.tb(s, 8.5, 1.95, 4.3, 0.4, "Maiores itens a revisar", size=14, bold=True, color=NAVY)
        d.tb(s, 8.5, 2.4, 4.3, 4.4, [[(f"{str(x.descricao)[:30]} – ", {"bold": True, "color": NAVY}), (str(x.mensagem)[:70] or str(x.situacao), {})]
                                     for x in rev.itertuples()] or "Nenhum item pendente de revisão.", size=10)

    # ---------------------------------------------------------------- próximos passos
    s = d.slide("Próximos passos", "Próximos passos", "Do diagnóstico ao plano de ação")
    nx = [("Validar", "cadastro dos itens de maior faturamento (NCM e cClassTrib) e os itens marcados para revisão"),
          ("Completar", "custo dos itens sem compra localizada e itens transformados"),
          ("Conciliar", "CMV × créditos por regime de fornecedor (Simples, produtor rural, monofásico/ST)"),
          ("Simular", "créditos de despesas e efeito do split payment no caixa"),
          ("Planejar", f"preços de {acrit} por família de produtos, com elasticidade nas categorias do IS"),
          ("Negociar", "repasse do fim do PIS/COFINS e do IPI com fornecedores"),
          ("Reprocessar", "com as alíquotas de referência e do IS definitivas"),
          ("Acompanhar", "regulamentação (CGIBS/RFB) e tabela oficial de cClassTrib")]
    for i, (v, t) in enumerate(nx):
        x = 0.6 + (i % 4) * 3.07; y = 1.95 + (i // 4) * 2.45
        d.box(s, x, y, 2.87, 2.2, GOLD_L if i < 2 else LIGHT)
        d.circ(s, x + 0.25, y + 0.25, 0.55, GOLD, str(i + 1), size=15)
        d.tb(s, x + 0.9, y + 0.27, 1.9, 0.5, v, size=16, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
        d.tb(s, x + 0.25, y + 0.95, 2.45, 1.2, t, size=12)
    d.encerramento()

    d.prs.core_properties.title = f"Simulação Reforma Tributária – {cliente}"
    d.prs.core_properties.author = "BMS Consultoria Tributária"
    destino.parent.mkdir(parents=True, exist_ok=True)
    d.prs.save(str(destino))
    return destino
