"""Apresentação da simulação em PowerPoint (identidade visual BMS), gerada a partir do banco do projeto.

Estrutura do deck: capa, premissas (alíquotas, legislação x hipóteses, base considerada), resumo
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
from .analises import (BASES_ANO, DISCLAIMER_ELASTICIDADE, EFEITOS, LINHAS_ANO, ano_comparacao, dims_categoria, o_que_muda, ponte_margem,
                       quadro_por_ano, separa_categoria, share_categorias)
from .arvore import SEM_CLASSE
from .beneficios import SITUACOES_OK
from .config import Configuracao
from .relatorio import inicio_is as inicio_is_cfg

ASSETS = Path(__file__).resolve().parents[2] / "assets"
# logo BMS 2026 (largura ~3,9x a altura): branco (marinho -> branco, faixas laranja) para fundo escuro; colorido para fundo claro
LOGO_BRANCO, LOGO_COR = "logo_bms_2026_branco.png", "logo_bms_2026_colorido.png"
NAVY, CAPA, GOLD = RGBColor(0x00, 0x23, 0x66), RGBColor(0x04, 0x19, 0x3A), RGBColor(0xE5, 0x9A, 0x19)
INK, MUTED, WHITE = RGBColor(0x40, 0x40, 0x40), RGBColor(0x6B, 0x72, 0x80), RGBColor(0xFF, 0xFF, 0xFF)
LIGHT, NAVY_L, GOLD_L = RGBColor(0xF6, 0xF8, 0xFB), RGBColor(0xEA, 0xF0, 0xF8), RGBColor(0xFD, 0xEB, 0xD8)
RED, BLUE, GREEN = RGBColor(0xBF, 0x4F, 0x4D), RGBColor(0x0F, 0x52, 0xBA), RGBColor(0x2E, 0x7D, 0x5B)
HEAD, BODY = "Arial Narrow", "Calibri"
SERIES = [NAVY, GOLD, BLUE, RED, GREEN, MUTED]


# ------------------------------------------------------------------ formatação pt-BR
def _nan(x) -> bool:
    try:
        return x is None or bool(pd.isna(x)) or not np.isfinite(float(x))
    except (TypeError, ValueError):
        return True


def br(x: float, d: int = 1) -> str:
    if _nan(x):
        return "–"
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pp(x: float, d: int = 1) -> str:
    if _nan(x):
        return "–"
    v = round(float(x) * 100, d)
    return br(0.0 if abs(v) < 10 ** -d / 2 else v, d) + "%"


def sg(x: float, d: int = 1) -> str:
    if _nan(x):
        return "–"
    v = round(float(x) * 100, d)
    v = 0.0 if abs(v) < 10 ** -d / 2 else v
    return ("+" if v > 0 else ("−" if v < 0 else "")) + br(abs(v), d) + "%"


def sgp(x: float, d: int = 1) -> str:
    """Como sg, sem o "%" (pontos percentuais); "–" sem valor."""
    t = sg(x, d)
    return t[:-1] if t.endswith("%") else t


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
    if _nan(x):
        return "–"
    return ("−" if x < -0.5 * 10 ** (6 - d) else "") + "R$ " + br(abs(x) / 1e6, d) + " mi"


class Deck:
    """Primitivas de layout (16:9, polegadas)."""

    def __init__(self, rodape: str):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.layout = self.prs.slide_layouts[6]
        self.rodape = rodape
        self.n = 0
        self.chave = ""                 # chave do slide em criação (ordem configurável: config/apresentacao_ordem.csv)
        self.registro = []              # (slide, chave, caixa do número da página)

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
        self.logo(s, LOGO_BRANCO, 0.45, 0.2, 1.65)
        self.tb(s, 2.3, 0.16, 10.4, 0.5, secao.upper(), size=20, bold=True, color=GOLD, font=HEAD, anchor=MSO_ANCHOR.MIDDLE)
        self.tb(s, 0.6, 0.97, 12.1, 0.48, titulo, size=26 if len(titulo) <= 70 else (22 if len(titulo) <= 85 else 19), bold=True, color=NAVY,
                font=HEAD)
        if sub:
            self.tb(s, 0.6, 1.43, 12.1, 0.3, sub, size=13, color=MUTED)
        self.box(s, 0, 7.42, 13.333, 0.08, NAVY, radius=False)
        self.tb(s, 0.6, 7.02, 10.5, 0.3, self.rodape, size=10, color=MUTED)
        num = self.tb(s, 12.0, 7.02, 0.75, 0.3, str(self.n), size=10, color=MUTED, align=PP_ALIGN.RIGHT)
        self.registro.append((s, self.chave, num))
        return s

    def capa(self, cliente: str, base: str):
        s = self.prs.slides.add_slide(self.layout); self.n += 1
        self.registro.append((s, "capa", None))
        s.background.fill.solid(); s.background.fill.fore_color.rgb = CAPA
        self.box(s, 0, 0, 13.333, 0.1, GOLD, radius=False); self.box(s, 0, 7.4, 13.333, 0.1, GOLD, radius=False)
        self.box(s, 5.1, 0.95, 3.13, 1.85, WHITE)
        self.logo(s, LOGO_COR, 5.365, 1.54, 2.6)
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
        self.registro.append((s, "encerramento", None))
        s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
        self.logo(s, LOGO_BRANCO, 4.37, 2.99, 4.6)

    def ordenar(self, ordem: list[str]) -> None:
        """Reordena os slides pela lista de chaves (na ordem de criação dentro da mesma chave), exclui os que não estão na lista
        e renumera as páginas."""
        if not ordem:
            return
        lst = self.prs.slides._sldIdLst
        ids = list(lst)
        por_slide = {id(s): ids[i] for i, s in enumerate(self.prs.slides)}
        novo = []
        for k in ordem:
            novo += [(s, num) for s, c, num in self.registro if c == k]
        manter = {id(s) for s, _ in novo}
        for s, c, _ in self.registro:
            if id(s) not in manter:
                el = por_slide[id(s)]
                self.prs.part.drop_rel(el.rId)
                lst.remove(el)
        for el in list(lst):
            lst.remove(el)
        for s, _ in novo:
            lst.append(por_slide[id(s)])
        for n, (s, num) in enumerate(novo, 1):
            if num is not None:
                num.text_frame.paragraphs[0].runs[0].text = str(n)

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


def naturezas_fora(con) -> list[str]:
    """Naturezas das saídas que não são venda e saíram da base (conciliacao_base: etapas “(−)”, sem a de vendas sem custo), por receita."""
    if not banco.existe(con, "conciliacao_base"):
        return []
    cc = banco.ler(con, "SELECT etapa, receita_bruta FROM conciliacao_base")
    cc = cc[cc["etapa"].astype(str).str.startswith("(−)") & ~cc["etapa"].astype(str).str.contains("sem custo")]
    cc = cc[cc["receita_bruta"].fillna(0).abs() > 0].sort_values("receita_bruta", key=lambda v: v.abs(), ascending=False)
    return [str(e)[4:].split(" (")[0].strip().lower() for e in cc["etapa"]]


def beneficios_com_receita(con, cfg: Configuracao) -> list[tuple[str, list[str], float]]:
    """Grupos de cClassTrib com redução ou alíquota zero que têm receita na base, com os anexos vendidos (maior receita primeiro):
    [(grupo, ["Anexo I – Cesta Básica…", …], share da receita)]."""
    if not banco.existe(con, "beneficios"):
        return []
    ben = banco.ler(con, "SELECT * FROM beneficios")
    if not {"grupo", "faturamento"} <= set(ben.columns) or ben.empty:
        return []
    tot = float(ben["faturamento"].sum()) or 1.0
    red = pd.to_numeric(ben.get("reducao_final", pd.Series(0.0, index=ben.index)), errors="coerce").fillna(0.0)
    ben = ben[(ben["faturamento"] > 0) & (red > 0)]
    try:
        gr = cfg.grupos()
        desc = gr.drop_duplicates("anexo").set_index("anexo")["descricao"].to_dict()
    except Exception:  # noqa: BLE001
        desc = {}
    out = []
    for g, x in ben.groupby("grupo"):
        anexos = []
        if "anexo" in x:
            for an, v in x.groupby(x["anexo"].fillna("").astype(str))["faturamento"].sum().sort_values(ascending=False).items():
                if an.strip() and an.strip() not in ("—", "-"):
                    anexos.append(f"{an} ({desc[an].lower()})" if desc.get(an) else an)
        out.append((str(g), anexos, float(x["faturamento"].sum()) / tot))
    return sorted(out, key=lambda t: -t[2])


def beneficios_txt(con, cfg: Configuracao, com_share: bool = False) -> str:
    """Texto dos benefícios com receita: “Alíquota Zero: Anexo I (cesta básica…); Redução 60%: Anexo VII (…)”. Vazio sem benefício."""
    return "; ".join(f"{g}" + (f" ({pp(sh)} da receita)" if com_share else "") + (": " + ", ".join(an) if an else "")
                     for g, an, sh in beneficios_com_receita(con, cfg))


def agrupa_demais(agg: pd.DataFrame, dim: str, manter, rotulo: str = "Demais") -> pd.DataFrame:
    """Junta as chaves da dimensão fora de `manter` numa linha “Demais (n)” por ano (soma dos valores em R$; razões ficam vazias),
    para tabelas que precisam caber no slide. As outras dimensões ficam como estão."""
    d = agg[agg["dimensao"] == dim]
    resto = d[~d["chave"].isin(list(manter))]
    n = resto["chave"].nunique()
    if n <= 1:
        return agg
    num = [c for c in resto.columns if c not in ("dimensao", "chave", "ano", "descricao") and pd.api.types.is_numeric_dtype(resto[c])]
    soma = resto.groupby("ano")[num].sum(min_count=1).reset_index()
    for c in ("margem_bruta", "carga_liquida", "carga_com_is", "variacao_teorica_preco", "variacao_preco_margem"):
        if c in soma:
            soma[c] = np.nan
    soma["dimensao"], soma["chave"], soma["descricao"] = dim, f"{rotulo} ({n})", ""
    return pd.concat([agg[~((agg["dimensao"] == dim) & ~agg["chave"].isin(list(manter)))], soma[agg.columns.intersection(soma.columns)]],
                     ignore_index=True)


def _ponte_grafico(d: "Deck", s, x, y, w, h, m0: float, efeitos: list[tuple[str, float]], m1: float, a0: int, a1: int):
    """Ponte (cascata) da margem: barra cheia nos extremos, degraus por efeito (verde = melhora, vermelho = piora)."""
    cats = [f"Margem {a0}"] + [n for n, _ in efeitos] + [f"Margem {a1}"]
    base, sobe, desce, total = [], [], [], []
    run = m0
    for i, c in enumerate(cats):
        if i == 0 or i == len(cats) - 1:
            v = m0 if i == 0 else m1
            base.append(0); sobe.append(0); desce.append(0); total.append(v)
            continue
        e = efeitos[i - 1][1]
        if e >= 0:
            base.append(run); sobe.append(e); desce.append(0)
        else:
            base.append(run + e); sobe.append(0); desce.append(-e)
        total.append(0); run += e
    ch = d.grafico(s, XL_CHART_TYPE.COLUMN_STACKED, x, y, w, h, cats, {"base": base, "Total": total, "Melhora": sobe, "Piora": desce},
                   legenda=False, rotulos=False, cores=[WHITE, NAVY, GREEN, RED])
    ser = list(ch.plots[0].series)
    ser[0].format.fill.background(); ser[0].format.line.fill.background()
    ch.plots[0].gap_width = 60
    baixo = min([m0, m1] + [b_ for b_, t_ in zip(base, total) if not t_])     # eixo a partir de perto do menor degrau: degraus visíveis
    ch.value_axis.minimum_scale = max(0.0, np.floor((baixo - 0.01) * 100) / 100)
    vals = [total, sobe, desce]
    for k, sr in enumerate(ser[1:]):
        for i, v in enumerate(vals[k]):
            if abs(v) < 1e-9:
                continue
            dl = sr.points[i].data_label
            dl.has_text_frame = True
            txt = pp(v) if k == 0 else (("+" if k == 1 else "−") + br(abs(v) * 100, 1) + " p.p.")
            dl.text_frame.text = txt
            dl.position = XL_LABEL_POSITION.INSIDE_END if k == 0 else XL_LABEL_POSITION.CENTER
            fino = k > 0 and abs(v) < 0.04 * max(abs(m0), abs(m1), 1e-9)      # degrau fino: texto escuro, acima da barra
            if fino:
                dl.position = XL_LABEL_POSITION.INSIDE_BASE
            for p_ in dl.text_frame.paragraphs:
                for r_ in p_.runs:
                    r_.font.size = Pt(11); r_.font.bold = True; r_.font.color.rgb = INK if fino else WHITE
    return ch


def _tributos_ano(p0, p1, casas: int = 1) -> str:
    """Rótulo curto do que muda no ano, para o balão do gráfico da trajetória."""
    f = lambda x: f"{x * 100:.{casas}f}".replace(".", ",") + "%"
    m = []
    if p1["teste_compensavel"] and not p0["teste_compensavel"]:
        return f"Teste: CBS {f(p1['cbs'])} + IBS {f(p1['ibs'])} (compensável)"
    if p1["pis_cofins_vigente"] < p0["pis_cofins_vigente"]:
        m.append(f"Sai PIS/COFINS, entra CBS {f(p1['cbs'])}")
    elif p1["cbs"] != p0["cbs"] and not p0["teste_compensavel"]:
        m.append(f"CBS {f(p1['cbs'])}")
    if p1["ipi_vigente"] < p0["ipi_vigente"]:
        m.append("IPI zero")
    if p1["is_vigente"] > p0["is_vigente"]:
        m.append("entra o IS" + (" (fev)" if int(p1.get("is_mes_inicio", 1) or 1) > 1 else ""))
    elif p1["is_vigente"] and int(p0.get("is_mes_inicio", 1) or 1) > 1 and int(p1.get("is_mes_inicio", 1) or 1) <= 1:
        m.append("IS o ano todo")
    if p1["fator_icms"] != p0["fator_icms"]:
        m.append("ICMS extinto, IBS pleno" if p1["fator_icms"] == 0 else f"ICMS {f(p1['fator_icms'])} · IBS {f(p1['ibs'])}")
    return " · ".join(m) or "sem mudança de alíquota"


def baloes_trajetoria(d, s, ch, anos, mg, tot, par, a0, X=0.5, Y=1.85, W=12.3, H=4.9) -> None:
    """Um balão por ano no gráfico da margem, com o tributo que muda e o impacto na margem (p.p. contra o ano anterior).
    O eixo e a área de plotagem ficam fixos para o bico do balão apontar para o ponto da margem."""
    import math
    from lxml import etree
    from pptx.oxml.ns import qn
    top = math.ceil(max(float(mg.max()), float(tot["carga_com_is"].max())) * 1.12 / 0.05) * 0.05
    ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = top
    px0, py0, pw, ph = 0.06, 0.27, 0.92, 0.56            # área interna do gráfico (fração do quadro)
    plot = ch._chartSpace.chart.plotArea
    lay = plot.find(qn("c:layout"))
    if lay is None:
        lay = etree.Element(qn("c:layout")); plot.insert(0, lay)
    for c in list(lay):
        lay.remove(c)
    ml = etree.SubElement(lay, qn("c:manualLayout"))
    for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", px0), ("y", py0), ("w", pw), ("h", ph)):
        etree.SubElement(ml, qn(f"c:{tag}")).set("val", str(val))
    for cb in ch._chartSpace.findall(".//" + qn("c:crossBetween")):
        cb.set("val", "between")                            # pontos no centro de cada ano
    n = len(anos)
    slot = W * pw / n
    bw, bh, by = min(slot - 0.06, 1.5), 0.74, Y + 0.0
    for i, a in enumerate(anos):
        cx = X + W * px0 + slot * (i + 0.5)
        py = Y + H * py0 + H * ph * (1 - float(mg[a]) / top)
        if i == 0:
            cab, txt, fundo, cor = f"{a} · base", f"Margem {pp(mg[a])} – realizado", NAVY_L, NAVY
        else:
            dv = float(mg[a] - mg[anos[i - 1]])
            cab = f"{a}  " + ("±0,0 p.p." if abs(dv) < 0.00005 else sgp(dv, 2 if abs(dv) < 0.0005 else 1) + " p.p.")
            txt = _tributos_ano(par.loc[anos[i - 1]], par.loc[a]) if a in par.index and anos[i - 1] in par.index else ""
            fundo, cor = (RGBColor(0xE6, 0xF2, 0xEC), GREEN) if dv > 0.00005 else ((RGBColor(0xF8, 0xE3, 0xE3), RED) if dv < -0.00005 else (LIGHT, INK))
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, Inches(cx - bw / 2), Inches(by), Inches(bw), Inches(bh))
        b.fill.solid(); b.fill.fore_color.rgb = fundo; b.line.color.rgb = cor; b.line.width = Pt(1); b.shadow.inherit = False
        b.adjustments[0] = 0.0
        b.adjustments[1] = (py - 0.3 - (by + bh / 2)) / bh        # bico até logo acima do rótulo do ponto da margem
        tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = tf.margin_right = Inches(0.04); tf.margin_top = Inches(0.03); tf.margin_bottom = Inches(0.02)
        for k, (tx, tam, neg, c) in enumerate(((cab, 10, True, cor), (txt, 8, False, INK))):
            pg = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            pg.alignment = PP_ALIGN.CENTER
            r = pg.add_run(); r.text = tx; r.font.size = Pt(tam); r.font.bold = neg; r.font.color.rgb = c; r.font.name = BODY


MODELOS = ("resumido", "completo")

PROXIMOS_PASSOS_PADRAO = [("Validar", "cadastro dos itens de maior faturamento (NCM e cClassTrib) e os itens marcados para revisão"),
                          ("Completar", "custo dos itens sem compra localizada"),
                          ("Reprocessar", "com as alíquotas de referência definitivas"),
                          ("Acompanhar", "regulamentação (CGIBS/RFB) e tabela oficial de cClassTrib")]


def proximos_passos(cfg: Configuracao, F: int) -> list[tuple[str, str]]:
    """Próximos passos do slide final: config/proximos_passos.csv (colunas passo;texto; {ano_comparacao} vira o ano de comparação);
    a do projeto substitui a global. Sem arquivo: lista genérica."""
    if cfg.existe("proximos_passos.csv"):
        df = cfg.ler("proximos_passos.csv")
        if {"passo", "texto"} <= set(df.columns):
            out = [(str(p_).strip(), str(t_).strip().replace("{ano_comparacao}", str(F))) for p_, t_ in zip(df["passo"], df["texto"])
                   if str(p_).strip()]
            if out:
                return out
    return list(PROXIMOS_PASSOS_PADRAO)


def salvar_pptx(prs, destino: Path) -> None:
    """Grava o .pptx; arquivo aberto no PowerPoint vira PermissionError com mensagem clara."""
    from .exportacao import arquivo_em_uso
    try:
        prs.save(str(destino))
    except PermissionError as ex:
        raise arquivo_em_uso(destino) from ex


def gerar_pptx(con, destino: str | Path, cfg: Configuracao | None = None, cliente: str = "", politica: str = "",
               modelo: str = "resumido") -> Path:
    """modelo = "resumido" (padrão) ou "completo" (os dois põem balões por ano no gráfico da trajetória da margem); o completo lista todos os
    grupos e subgrupos nas subcategorias (várias páginas) e abre o preço para manter a margem até o subgrupo."""
    cfg = cfg or Configuracao(); destino = Path(destino)
    COMPLETO = modelo == "completo"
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
    F = ano_comparacao(cfg, anos)                   # ano da comparação principal (2027)
    anos_cmp = [F] + ([a1] if a1 != F else [])       # comparações: a0 x 2027 x 2033 (regime pleno)
    A3 = [a0] + anos_cmp
    a3txt = " x ".join(str(a) for a in A3)
    DC, DS, DT, nome_cat = dims_categoria(agg)        # categoria / subcategoria: árvore do cliente (Grupo › Subgrupo) ou capítulo da NCM
    ARV = DC == "arv_grupo"
    rotc = lambda c, desc, n: (curto(c, n + 6) if not str(desc or "").strip() else f"{c} – {curto(desc, n)}")
    # efeitos da ponte com a alíquota aberta por motivo (fim do PIS/COFINS, CBS, IBS) e o ajuste da ROB pós-reforma
    CAB_EF = ["PIS/COF", "Monof.", "CBS", "IBS", "IPI", "IS", "ICMS-ST", "ICMS/out.", "ROB"]
    efs = lambda r, cs=1: [sgp(r["ef_pis_cofins_pp"], cs), sgp(r.get("ef_mono_pp", 0.0), cs), sgp(r["ef_cbs_pp"], cs), sgp(r["ef_ibs_pp"], cs),
                           sgp(r["ef_ipi_pp"], cs), sgp(r["ef_is_pp"], cs), sgp(r.get("ef_st_pp", 0.0), cs),
                           sgp(r["ef_icms_pp"] + r["ef_outros_pp"], cs),
                           sgp(r["ef_rob_pp"], cs)]
    LEG_EF = ("PIS/COF = fim do PIS/COFINS na venda; Monof. = PIS/COFINS monofásico que sai do custo de compra; CBS e IBS = alíquota sobre a venda conforme o cClassTrib (padrão, redução de 60% ou zero); "
              "IPI = fim do IPI; IS = Imposto Seletivo sem crédito; ICMS-ST = ICMS-ST embutido no preço do fornecedor que sai do custo com o ICMS (2029–2033); ICMS/out. = transição do ICMS sobre a venda (zero em 2027; extinto em 2033); "
              "ROB = margem medida sobre a receita bruta sem CBS/IBS (por fora). Efeitos em p.p.; somam a variação da margem.")
    cor_pp = lambda v: RED if v.startswith(("−", "Aumento")) else (GREEN if v.startswith(("+", "Redução")) else None)
    escala = lambda ws, tot: [w_ * tot / sum(ws) for w_ in ws]
    dre = banco.ler(con, "SELECT ordem, linha, ano, valor FROM dre")
    D = dre.pivot_table(index=["ordem", "linha"], columns="ano", values="valor").reset_index()
    rb = float(tot.loc[a0, "receita_bruta"])
    par = cfg.parametros_anos().set_index("ano")
    inicio_is = int(par.loc[F, "is_mes_inicio"]) if F in par.index and "is_mes_inicio" in par else 1
    lb = tot["lucro_bruto"]; mg = tot["margem_bruta"]; is_ = tot["imposto_seletivo"]
    isel = cfg.imposto_seletivo()
    num = lambda x: float(str(x).replace(",", ".") or 0)
    casas = lambda a: 0 if abs(a * 100 - round(a * 100)) < 1e-9 else (1 if abs(a * 1000 - round(a * 1000)) < 1e-9 else 2)

    def paginar(lin, nivel, por=21):
        """Fatia a tabela grupo/subgrupo em páginas; a página que começa no meio de um grupo repete a linha do grupo ("cont.")."""
        pags, atual, niv, grupo = [], [], [], None
        for l_, n_ in zip(lin, nivel):
            if n_ == 0:
                grupo = l_
            if len(atual) >= por or (n_ == 0 and len(atual) >= por - 1):     # não deixa grupo sozinho no pé da página
                pags.append((atual, niv)); atual, niv = [], []
                if n_ == 1 and grupo is not None:
                    atual.append([grupo[0] + " (cont.)"] + grupo[1:]); niv.append(0)
            atual.append(l_); niv.append(n_)
        if atual:
            pags.append((atual, niv))
        return pags

    nome_cli = cliente or "Cliente"
    chave = lambda k, pad: cfg.gerais_num(k, pad) == 1
    ano_is, mes_is = inicio_is_cfg(cfg)                       # início do IS pelo cronograma (parametros_anos.csv)
    is_ini = f"{MESES[mes_is - 1][:3]}/{ano_is}" if ano_is else "–"
    cis0 = agg[(agg["dimensao"] == "categoria_is") & (agg["ano"] == a0) & (agg["chave"] != "Fora do IS")].set_index("chave")["receita_bruta"]
    cisF = agg[(agg["dimensao"] == "categoria_is") & (agg["ano"] == F) & (agg["chave"] != "Fora do IS")].set_index("chave")
    tem_is = float(cis0.abs().sum()) > 0 or float(tot["imposto_seletivo"].abs().max()) > 0     # o cliente vende produtos do IS
    imp_F = float(tot.loc[F, "is_importado"]) if "is_importado" in tot else 0.0
    fat_imp = {r_.categoria: float(r_.fator_importado) for r_ in isel.itertuples() if r_.categoria in cis0.index and float(r_.fator_importado) > 1}
    fat_imp_txt = ", ".join(f"{k.lower()} × {br(v, 2)}" for k, v in fat_imp.items())
    naturezas = naturezas_fora(con)

    d = Deck(f"Simulação Reforma Tributária – {nome_cli} – base {base_txt} ({un}) – sujeita à validação de premissas")
    d.capa(nome_cli, base_txt)

    # ---------------------------------------------------------------- premissas: alíquotas
    d.chave = "aliquotas"
    pa = cfg.parametros_anos()
    s = d.slide("Premissas da simulação", "Alíquotas consideradas: IBS e CBS ano a ano",
                f"Cronograma da EC 132/2023 e LC 214/2025 – alíquotas de referência estimadas; comparação principal: {a0} x {F}")
    lin = []
    for _, p in pa.iterrows():
        lin.append([str(int(p["ano"])), pp(p["cbs"], 2), pp(p["ibs"], 2), pp(p["cbs"] + p["ibs"], 2), pp(p["fator_icms"], 0),
                    "Sim" if p["pis_cofins_vigente"] else "Não", "Sim" if p["ipi_vigente"] else ((("Só jan" if inicio_is == 2 else f"Até {MESES[inicio_is - 2][:3]}") + " (IS)") if int(p["ano"]) == F and inicio_is > 1 else "Não"),
                    ("Não" if not p["is_vigente"] else (f"Sim, desde {MESES[int(p['is_mes_inicio']) - 1][:3]}" if int(p["is_mes_inicio"]) > 1 else "Sim"))])
    d.tabela(s, 0.6, 1.9, 12.1, 4.35, ["Ano", "CBS", "IBS", "CBS + IBS", "ICMS (fator)", "PIS/COFINS", "IPI", "Imposto Seletivo"], lin,
             [1.3, 1.5, 1.5, 1.6, 1.6, 1.5, 1.4, 1.7], destaque=lambda i: int(pa.iloc[i]["ano"]) in (a0, F))
    try:                                            # reduções por anexo, pela tabela de grupos do cClassTrib
        gr_ = cfg.grupos()
        an_ = lambda m: list(dict.fromkeys(str(x).replace("Anexo ", "") for x in gr_.loc[m, "anexo"] if str(x).strip() not in ("", "—", "-")))
        red_txt = (f"Reduções: 60% (Anexos {', '.join(an_(gr_['reducao'].between(0.59, 0.61)))}) e alíquota zero "
                   f"(Anexos {', '.join(an_(gr_['reducao'] >= 0.999))}) aplicadas por cClassTrib. ")
    except Exception:  # noqa: BLE001
        red_txt = "Reduções e alíquota zero aplicadas por cClassTrib. "
    cbs_ref = cfg.gerais_num("aliquota_modal_cbs", 0.0)
    d.tb(s, 0.6, 6.4, 12.1, 0.55, red_txt + (f"CBS de referência {pp(cbs_ref, 1)}. " if cbs_ref else "")
         + (f"Imposto Seletivo pela MP 1.399/2026 a partir de {is_ini} (próximo slide)." if tem_is and ano_is else
            "Sem vendas de produtos do Imposto Seletivo na base." if not tem_is else ""), size=12, color=GOLD, bold=True)

    # ---------------------------------------------------------------- premissas: Imposto Seletivo (só se o cliente vende produtos do IS)
    d.chave = "is_premissa"
    imp_pct = (cisF["is_importado"] / cisF["imposto_seletivo"].where(cisF["imposto_seletivo"] > 0)).fillna(0) if "is_importado" in cisF else pd.Series(dtype=float)
    if tem_is:
        s = d.slide("Premissas da simulação", f"Imposto Seletivo: alíquotas da MP 1.399/2026, a partir de {is_ini}",
                    "Alíquota do IS = alíquota inicial × fator de conversão (Anexos IV e V); importados × fator de ajuste (art. 8º)")
        tem = isel[isel["categoria"].isin(cis0.index)].copy()
        tem["receita"] = tem["categoria"].map(cis0)
        tem = tem.sort_values("receita", ascending=False)
        lin = [[r_.categoria, curto(str(r_.valores).replace(",", ", "), 22), pp(num(r_.aliquota_inicial), casas(num(r_.aliquota_inicial))),
                br(num(r_.fator), 2), pp(r_.aliquota, casas(r_.aliquota)), br(float(r_.fator_importado), 2),
                (pp(float(imp_pct.get(r_.categoria, 0) or 0)) if float(r_.fator_importado) > 1 else "–"),
                mi(r_.receita) if r_.receita else "–"]
               for r_ in tem.head(9).itertuples()]
        rh = 0.42 if len(lin) <= 6 else 0.34
        d.tabela(s, 0.6, 1.9, 8.4, rh * (len(lin) + 1), ["Categoria", "NCM", "Inicial", "Fator", "Alíquota IS", "Fator imp.", "Adic. imp.", f"Receita {a0}"],
                 lin, [2.25, 1.45, 0.7, 0.6, 0.85, 0.75, 0.75, 1.05], size=10 if len(lin) <= 6 else 9)
        lista_imp = banco.existe(con, "itens_importados") and con.execute("SELECT COUNT(*) FROM itens_importados").fetchone()[0] > 0
        regras = []
        if ano_is:
            regras.append(("Início", f"{MESES[mes_is - 1]} de {ano_is}" + (f". Antes disso, em {ano_is}, não há IS e o IPI desses produtos continua."
                                                                          if mes_is > 1 else ".")))
        regras.append(("Base no modelo", "custo de compra: o IS é pago pelo fabricante ou importador e chega embutido no preço, sem crédito."))
        if fat_imp:
            regras.append(("Importados", f"{fat_imp_txt} (art. 8º): " + ("itens da lista de importados informada = 100%; demais, " if lista_imp else "")
                           + "parcela das compras de origem estrangeira (CST 1, 2, 6, 7), mês a mês."))
        anos_is = [a for a in anos if a in par.index and par.loc[a, "is_vigente"]]
        if ano_is and len(anos_is) > 1:
            regras.append((f"{ano_is + 1} em diante", f"alíquotas de {ano_is} mantidas por hipótese, até a lei."))
        esp = tem[tem["especifica_rs"] > 0] if "especifica_rs" in tem else tem.iloc[0:0]
        for r_ in esp.itertuples():
            regras.append((r_.categoria, f"{pp(r_.aliquota, casas(r_.aliquota))} sobre {pp(r_.percentual_base, 0)} do preço de varejo + "
                                         f"R$ {br(r_.especifica_rs, 2)} por vintena."))
        for i, (t_, x_) in enumerate(regras[:5]):
            y = 1.9 + i * 0.92
            d.box(s, 9.25, y, 3.5, 0.84, LIGHT)
            d.tb(s, 9.4, y + 0.04, 3.25, 0.78, [[(t_ + ": ", {"bold": True, "color": NAVY}), (x_, {})]], size=10)
        d.tb(s, 0.6, 6.45, 8.4, 0.4, f"Adic. imp. = IS a mais pelo fator dos importados, em % do IS da categoria em {F}. Tabela completa na aba “Premissas”.",
             size=10, italic=True, color=MUTED)

    # ---------------------------------------------------------------- premissas: legislação x hipóteses
    d.chave = "hipoteses"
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
                                 ("EC 132/2023 e LC 214/2025 – transição, reduções de 60% e alíquota zero por cClassTrib"
                                  + ("; MP 1.399/2026 – alíquotas do Imposto Seletivo" if tem_is else "") + ". Enquadramento conferido com a tabela oficial "
                                  f"da Receita ({info.get('versao_tabela_oficial') or 'Calculadora RTC'}). ", {})],
                                [("Ainda a definir: ", {"bold": True, "color": RED}),
                                 ("alíquota de referência do IBS (Senado)" + (" e alíquotas do Imposto Seletivo dos anos seguintes (lei). "
                                                                              "Riscos quantificados no fim da apresentação (premissas de risco)." if tem_is else "."),
                                  {})]], size=12)
    # hipóteses montadas pelos parâmetros efetivos do projeto (parametros_gerais.csv)
    sai = ["IPI"] + (["PIS/COFINS monofásico"] if chave("monofasico_sai_do_custo_na_reforma", 1) else [])
    forn = f"os tributos embutidos que acabam saem do custo: {' e '.join(sai)} em {F}"
    if chave("st_sai_do_custo_na_reforma", 1):
        forn += ", ICMS-ST com a transição do ICMS"
    st_txt = (("ICMS próprio calculado pela alíquota interna da UF e creditado" if chave("icms_proprio_st_credita", 0) else
               "ICMS próprio não é abatido do custo (custo como no CMV do cliente)") + "; " +
              ("o ST retido vira crédito de ICMS." if chave("icms_st_retido_credita", 0) else "o ST retido fica no custo."))
    hip = [("Preço ao consumidor constante", "mede o tamanho do efeito; não é previsão de preço."),
           ("Volume e mix constantes", "sem elasticidade de demanda."),
           ("Fornecedor mantém o preço líquido", forn + "."),
           ("ICMS da compra com ST", st_txt),
           ("Só vendas", "ficam fora as saídas que não são venda, pela natureza do CFOP"
                         + (f" ({', '.join(naturezas[:5])})" if naturezas else "") + "."),
           ("Crédito das compras sobre o vendido", "calculado sobre o custo do que foi vendido (estoque estável); sem créditos de despesas – conservador.")]
    d.tb(s, 7.0, 1.85, 5.75, 0.4, "Hipóteses econômicas da modelagem", size=15, bold=True, color=NAVY)
    for i, (t, x) in enumerate(hip):
        y = 2.3 + i * 0.75
        d.box(s, 7.0, y, 5.75, 0.65, LIGHT); d.circ(s, 7.12, y + 0.15, 0.34, GOLD, str(i + 1), size=11)
        d.tb(s, 7.6, y + 0.03, 5.05, 0.6, [[(t + ": ", {"bold": True, "color": NAVY}), (x, {})]], size=12 if len(t + x) <= 120 else 11,
             anchor=MSO_ANCHOR.MIDDLE)

    # ---------------------------------------------------------------- premissas de risco (quantificadas; só com IS)
    d.chave = "riscos"
    per = agg[agg["dimensao"] == "periodo"]
    meses_antes = [k for k in per["chave"].unique() if len(str(k)) == 7 and str(k)[4] == "-" and int(str(k)[5:7]) < inicio_is]
    pF = per[(per["ano"] == F) & per["chave"].isin(meses_antes)]
    ipi_jan = float(pF["ipi_custo"].sum() + pF["ipi_debito"].sum())
    ano_cheio = next((a for a in anos if a > F and a in par.index and par.loc[a, "is_vigente"] and int(par.loc[a, "is_mes_inicio"]) <= 1), None)
    is_jan = float(per[(per["ano"] == ano_cheio) & per["chave"].isin(meses_antes)]["imposto_seletivo"].sum()) if ano_cheio else 0.0
    red_fator = 0.0                                  # decreto pode reduzir o fator de conversão até 1,00 (art. 3º, §§ 3º e 4º)
    for r_ in isel.itertuples():
        if r_.categoria in cisF.index and float(r_.aliquota) > 0:
            adv = float(cisF.loc[r_.categoria, "imposto_seletivo"])
            red_fator += adv * (1 - min(1.0, num(r_.aliquota_inicial) / float(r_.aliquota))) if num(r_.aliquota_inicial) > 0 else 0.0
    risco_ipi = inicio_is > 1 and bool(ipi_jan or is_jan)
    if tem_is:
        s = d.slide("Premissas da simulação", f"Premissas de risco: o que pode mudar o resultado de {F}",
                    f"Impacto estimado no lucro bruto de {F} ({un}) – positivo = melhora; negativo = piora")
        riscos = []
        if risco_ipi:
            m_ini = MESES[inicio_is - 1][:3]
            riscos.append((f"Manutenção do IPI antes do IS ({F})", f"Hipótese do modelo: o IS começa em {m_ini}/{F} e o IPI dos produtos do IS "
                           f"continua nos meses anteriores ({mi(ipi_jan)}).",
                           [(f"Se o IPI zerar em 1º/01 sem IS até {m_ini}", ipi_jan), ("Se o IS valer desde 1º/01 (sem IPI)", ipi_jan - is_jan)]))
        riscos.append(("Fator de conversão do IS", "Decreto pode reduzir o fator até 1,00 conforme a arrecadação (art. 3º, §§ 3º e 4º).",
                       [("Se todos os fatores forem a 1,00", red_fator)] if red_fator else []))
        if imp_F:
            riscos.append((f"Importados ({fat_imp_txt or 'fator de ajuste'})", "Parcela importada pela origem do CST do ICMS nas compras de cada item, "
                           "mês a mês (sem a origem no arquivo: média do item ou da categoria).", [("Sem o adicional dos importados", imp_F)]))
        riscos.append(("Alíquotas dos anos seguintes", (f"IS de {ano_is} mantido até a lei; " if ano_is else "") + "IBS de referência ainda a definir pelo Senado.", []))
        for i, (tit, txt, cen) in enumerate(riscos):
            y = 1.9 + i * 1.22
            d.box(s, 0.6, y, 12.1, 1.1, GOLD_L if i == 0 and risco_ipi else LIGHT)
            d.circ(s, 0.75, y + 0.3, 0.5, RED if i == 0 and risco_ipi else GOLD, str(i + 1), size=14)
            d.tb(s, 1.45, y + 0.08, 5.6, 0.95, [[(tit, {"bold": True, "color": NAVY, "size": 14})], [(txt, {"size": 11})]], size=12)
            for j, (rot, v) in enumerate(cen[:2]):
                xx = 7.2 + j * 2.75
                d.tb(s, xx, y + 0.1, 2.6, 0.45, ("+" if v > 0 else "") + mi(v), size=18, bold=True, color=GREEN if v >= 0 else RED, font=HEAD)
                d.tb(s, xx, y + 0.55, 2.6, 0.5, rot, size=10, color=INK)
        d.tb(s, 0.6, 6.8, 12.1, 0.25, f"Valores do período simulado ({un_txt})."
             + (" O risco 1 é a premissa adotada; os demais são sensibilidades do resultado." if risco_ipi else " Sensibilidades do resultado."),
             size=10, italic=True, color=MUTED)

    # ---------------------------------------------------------------- base considerada
    d.chave = "base_considerada"
    if banco.existe(con, "resumo_custo"):
        cus = banco.ler(con, "SELECT status_custo, linhas, receita_bruta FROM resumo_custo ORDER BY receita_bruta DESC")
        tl, tr = cus["linhas"].sum(), cus["receita_bruta"].sum()
        ok = cus[~cus["status_custo"].str.startswith("Sem custo")]
        itens_tot = con.execute("SELECT COUNT(DISTINCT item) FROM saidas").fetchone()[0]
        itens_ok = int(agg.loc[(agg["dimensao"] == "item") & (agg["ano"] == a0), "chave"].nunique())
        s = d.slide("Premissas da simulação", f"Base considerada: {br(ok['linhas'].sum(), 0)} de {br(tl, 0)} linhas e {br(itens_ok, 0)} de {br(itens_tot, 0)} itens",
                    "Item = código do produto. Linhas de venda sem custo de compra apurado ficam fora da simulação")
        faixas = ["mês da venda", "1 a 3 meses antes", "4 a 12 meses antes", "mais de 12 meses antes", "sem data", "Sem custo"]
        rot_faixa = {"mês da venda": "Compra do mês da venda", "1 a 3 meses antes": "Compra de 1 a 3 meses antes",
                     "4 a 12 meses antes": "Compra de 4 a 12 meses antes", "mais de 12 meses antes": "Compra de mais de 12 meses antes",
                     "sem data": "Sem data (média de todas as compras)", "Sem custo": "Sem custo – fora da análise"}
        rot_faixa["Transferência"] = "Transferência recebida (sem compra do item)"
        faixas = ["Transferência"] + faixas
        cus["faixa"] = cus["status_custo"].map(lambda t: "Transferência" if str(t).startswith("Transferência") else
                                               next((f for f in faixas if f in t), "Outros"))
        gf = cus.groupby("faixa")[["linhas", "receita_bruta"]].sum()
        gf = gf.reindex([f for f in faixas + ["Outros"] if f in gf.index])
        lin = [[rot_faixa.get(f, f), br(r.linhas, 0), pp(r.linhas / tl), mi(r.receita_bruta * fator), pp(r.receita_bruta / tr)]
               for f, r in zip(gf.index, gf.itertuples())]
        lin.append(["Total de vendas", br(tl, 0), "100,0%", mi(tr * fator), "100,0%"])
        d.tabela(s, 0.6, 1.95, 8.3, 0.42 * (len(lin) + 1), ["Origem do custo", "Linhas de venda", "% das linhas", "Receita bruta", "% da receita"], lin,
                 [3.4, 1.2, 1.1, 1.5, 1.1], destaque=lambda i: i == len(lin) - 1,
                 cores=lambda i, j: RED if lin[i][0].startswith("Sem custo") and j > 0 else None)
        d.tb(s, 0.6, 1.95 + 0.42 * (len(lin) + 1) + 0.08, 8.3, 0.3, "Em cada faixa: média da loja + item; sem compra da loja, média do item na "
             "empresa.", size=10, italic=True, color=MUTED)
        cob = ok["receita_bruta"].sum() / max(tr, 1e-9)
        for i, (v, t, c) in enumerate([(pp(cob, 0), "da receita de vendas coberta pela simulação", NAVY),
                                       (pp(1 - cob, 0), "da receita sem custo de compra (fora da análise)", RED),
                                       (br(tl - ok["linhas"].sum(), 0), "linhas de venda excluídas", NAVY)]):
            d.cartao(s, 9.2, 1.95 + i * 1.3, 3.55, 1.15, v, t, cor=c)
        d.leitura(s, 5.95, "o custo de cada venda vem da compra do mesmo mês ou, sem ela, da entrada mais recente do item (loja + item; na falta, média do item na empresa). "
                           "A receita sem custo tem margem e regime próprios: se relevante, completar o custo antes da decisão.", "Atenção: ")

    # ---------------------------------------------------------------- conciliação com o realizado
    d.chave = "conciliacao"
    if banco.existe(con, "conciliacao_base"):
        cc = banco.ler(con, "SELECT * FROM conciliacao_base ORDER BY ordem")
        val = lambda v, k: "–" if pd.isna(v) or (abs(v * fator) < 0.05e6 and k != "linhas") else (br(v, 0) if k == "linhas" else br(v * fator / 1e6, 1))
        ks = ["linhas", "receita_bruta", "icms", "pis_cofins", "ipi", "receita_liquida", "cmv", "lucro_bruto"]
        dif = cc[cc["etapa"].str.startswith("Diferença")]
        ok_dif = dif.empty or bool(np.allclose(dif[ks[1:]].fillna(0).astype(float), 0, atol=1.0))
        cc = cc[~cc["etapa"].str.startswith("Diferença")]
        # naturezas pequenas (< 1% da receita importada) numa linha só, para a tabela caber no slide
        rb_imp = abs(float(cc["receita_bruta"].iloc[0])) or 1.0
        peq = cc["etapa"].str.startswith("(−)") & ~cc["etapa"].str.contains("sem custo") & (cc["receita_bruta"].abs() < 0.01 * rb_imp)
        if peq.sum() > 1:
            soma = cc[peq][ks].sum(min_count=1)
            nomes = " / ".join(e[4:].split(" (")[0].lower() for e in cc.loc[peq, "etapa"])
            linha = pd.DataFrame([dict(etapa="(−) Demais: " + nomes, **soma.to_dict())])
            pos = int(np.flatnonzero(peq.to_numpy())[0])
            cc = pd.concat([cc[~peq].iloc[:pos], linha, cc[~peq].iloc[pos:]], ignore_index=True)
        lin = [[curto(r_["etapa"].replace(",", ""), 58)] + [val(r_[k], k) for k in ks] for _, r_ in cc.iterrows()]
        fora = cc[cc["etapa"].str.startswith("(−)") & ~cc["etapa"].str.contains("sem custo")]["receita_bruta"].sum() * fator
        realiz = cc[cc["etapa"].str.startswith("(=) Vendas")]
        s = d.slide("Premissas da simulação", f"Conciliação com o realizado {a0}: das notas de saída à DRE simulada",
                    f"R$ mi ({un_txt}) – cada linha do P&L do ano-base reconciliada com as notas importadas")
        n = len(lin)
        d.tabela(s, 0.6, 1.9, 12.1, min(4.6, 0.33 * (n + 1)), ["Etapa", "Linhas", "Receita bruta", "ICMS", "PIS/COFINS", "IPI", "Receita líquida", "CMV",
                                                              "Lucro bruto"], lin,
                 [4.3, 1.05, 1.1, 0.95, 1.0, 0.7, 1.1, 0.95, 0.95], size=10 if n <= 11 else 9,
                 destaque=lambda i: lin[i][0].startswith(("(=)", "DRE")),
                 cores=lambda i, j: (RED if lin[i][0].startswith("(−)") and j > 0 else (GREEN if lin[i][0].startswith("Diferença") and j > 0 else None)))
        txt = (f"{mi(abs(fora))} de saídas que não são venda" + (f" ({', '.join(naturezas[:6])})" if naturezas else "")
               + " saem da base pela natureza do CFOP. " if abs(fora) > 0.05e6 else "")
        d.leitura(s, min(2.1 + 0.33 * (n + 1), 6.2), txt + (f"A base simulada é igual à DRE de {a0} do simulador em todas as linhas (diferença zero); "
                  if ok_dif else f"ATENÇÃO: a base simulada difere da DRE de {a0} do simulador; ") +
                  "CMV e lucro bruto só existem para as vendas com custo apurado.")

    # ---------------------------------------------------------------- base por ano: contábil x notas recebidas x base simulada
    d.chave = "base_ano"
    if banco.existe(con, "base_por_ano"):
        bpa = banco.ler(con, "SELECT * FROM base_por_ano")
        for ano, q in quadro_por_ano(bpa).items():
            if ano == "s/ data":
                continue
            tem_ctb = q["contabil"].notna().any()
            bases = [(b, r) for b, r in BASES_ANO if b != "contabil" or tem_ctb]
            fm = lambda k, v: "–" if pd.isna(v) else (pp(v) if k == "margem" else ("–" if abs(v * fator) < 0.05e6 else br(v * fator / 1e6)))
            lin = []
            for k, rot, _ in LINHAS_ANO:
                if k in ("outras_deducoes", "ipi") and q.loc[k].fillna(0).abs().max() * fator < 0.05e6:
                    continue
                row = [rot] + [fm(k, q.loc[k, b]) for b, _ in bases]
                if tem_ctb:
                    a_, n_ = q.loc[k, "contabil"], q.loc[k, "notas"]
                    row.append("–" if k == "margem" or pd.isna(a_) or pd.isna(n_) or not a_ else sg(n_ / a_ - 1))
                lin.append(row)
            cab = [f"R$ mi ({un_txt}) – {ano}"] + [r for _, r in bases] + (["Notas x contábil"] if tem_ctb else [])
            larg = [3.9] + [2.15] * len(bases) + ([1.6] if tem_ctb else [])
            esc = 12.1 / sum(larg); larg = [l_ * esc for l_ in larg]
            mg_c, mg_s = q.loc["margem", "contabil"], q.loc["margem", "simulada"]
            rec_n, rec_c = q.loc["receita_bruta", "notas"], q.loc["receita_bruta", "contabil"]
            s = d.slide("Premissas da simulação", f"Base {ano}: receita e margem antes e depois do cruzamento com as entradas",
                        ("Contábil = balancete (ECD) do cliente; notas = vendas recebidas (sem canceladas e sem o que não é venda); base simulada = "
                         "vendas com custo") if tem_ctb else "Notas = vendas recebidas (sem canceladas e sem o que não é venda); base simulada = vendas com custo")
            d.tabela(s, 0.6, 1.9, 12.1, 0.36 * (len(lin) + 1), cab, lin, larg, size=11,
                     destaque=lambda i, lin=lin: lin[i][0].startswith(("(=)", "Receita bruta", "Margem")))
            txt = []
            if tem_ctb and pd.notna(rec_c) and rec_c:
                txt.append(f"as notas recebidas somam {mi(rec_n * fator)} de receita bruta, {sg(rec_n / rec_c - 1)} frente à contabilidade "
                           f"({mi(rec_c * fator)}).")
            if pd.notna(mg_c):
                txt.append(f"Margem bruta contábil (antes do cruzamento): {pp(mg_c)}; na base simulada: {pp(mg_s)}.")
            elif not tem_ctb:
                txt.append("importe o balancete contábil (ECD) no painel para comparar a receita e a margem com a contabilidade do cliente.")
            txt.append(f"A base simulada cobre {pp(q.loc['receita_bruta', 'simulada'] / rec_n) if rec_n else '–'} da receita das notas. "
                       "")
            d.leitura(s, min(2.1 + 0.36 * (len(lin) + 1), 6.0), " ".join(txt), "Leitura: ")

    # ---------------------------------------------------------------- resumo executivo
    d.chave = "resumo"
    s = d.slide("Resumo executivo", "Lucro bruto: " + " → ".join(f"{mi(lb[a])} em {a}" for a in A3),
                f"Preço mantido, {un} – {a0} realizado; {F}: CBS cheia, fim do PIS/COFINS e IPI" + (", entrada do IS" if tem_is else "")
                + (f"; {a1}: ICMS extinto e IBS/CBS plenos" if a1 != F else ""))
    for i, a in enumerate(A3):
        dlb = lb[a] - lb[a0]
        rot = (f"Lucro bruto {a} (realizado) – margem {pp(mg[a])}" if a == a0 else
               f"Lucro bruto {a} – margem {pp(mg[a])}; {('+' if dlb > 0 else '') + mi(dlb)} ({sgp(mg[a] - mg[a0])} p.p.) x {a0}")
        d.cartao(s, 0.6 + i * 4.1, 1.95, 3.9, 1.6, mi(lb[a]), rot, cor=NAVY if a == a0 or dlb >= 0 else RED, tam=30)
    pg = ponte_margem(agg, "total", a0, F).iloc[0]
    # da margem do ano-base à do ano de comparação: quadro-resumo da ponte (variação do lucro em R$ e p.p. da ROB)
    rs_ = lambda v: (("+" if v > 0 else "") + mi(v)) if abs(v) >= 0.05e6 else "–"
    ponte_lin = [[f"Margem bruta {a0}", "", pp(pg["margem_0"], 2)],
                 ["Troca de alíquota sobre a venda (sai PIS/COFINS, entra CBS/IBS)", rs_(pg["ef_aliquota"]), sgp(pg["ef_aliquota_pp"], 2) + " p.p."],
                 ["PIS/COFINS monofásico que sai do custo de compra", rs_(pg.get("ef_mono", 0.0)), sgp(pg.get("ef_mono_pp", 0.0), 2) + " p.p."],
                 ["Fim do IPI no custo de compra", rs_(pg["ef_ipi"]), sgp(pg["ef_ipi_pp"], 2) + " p.p."]]
    if tem_is:
        ponte_lin.append(["Imposto Seletivo sem crédito" + (f" (dos quais {mi(-imp_F)} pelo fator de ajuste dos importados)" if imp_F else ""),
                          rs_(pg["ef_is"]), sgp(pg["ef_is_pp"], 2) + " p.p."])
    if abs(float(pg.get("ef_st_pp", 0.0))) >= 0.00005:
        ponte_lin.append(["ICMS-ST embutido que sai do custo de compra", rs_(pg["ef_st"]), sgp(pg["ef_st_pp"], 2) + " p.p."])
    if abs(float(pg["ef_icms_pp"] + pg["ef_outros_pp"])) >= 0.00005:
        ponte_lin.append(["ICMS e outros", rs_(pg["ef_icms"] + pg["ef_outros"]), sgp(pg["ef_icms_pp"] + pg["ef_outros_pp"], 2) + " p.p."])
    ponte_lin += [["Ajuste da ROB (receita sem a CBS/IBS cobrada por fora)", "", sgp(pg["ef_rob_pp"], 2) + " p.p."],
                  [f"Margem bruta {F}", rs_(pg["variacao_lucro"]), pp(pg["margem_1"], 2)]]
    d.tabela(s, 0.6, 3.75, 9.3, 0.31 * (len(ponte_lin) + 1), [f"Da margem de {a0} à de {F}", "Variação do lucro", "Margem (p.p.)"], ponte_lin,
             [6.4, 1.45, 1.45], size=11, destaque=lambda i: i in (0, len(ponte_lin) - 1),
             cores=lambda i, j: (RED if ponte_lin[i][j].startswith("−") else (GREEN if ponte_lin[i][j].startswith("+") else None))
             if 0 < i < len(ponte_lin) - 1 else None)
    nota_is = ""
    if tem_is:                                   # nos produtos do IS: IPI do ano-base x IS do ano de comparação (valores, sem conclusão fixa)
        cis_ = agg[(agg["dimensao"] == "categoria_is") & (agg["chave"] != "Fora do IS")]
        ipi_is0 = float(cis_.loc[cis_["ano"] == a0, [c for c in ("ipi_custo", "ipi_debito") if c in cis_]].sum().sum())
        is_isF = float(cis_.loc[cis_["ano"] == F, "imposto_seletivo"].sum())
        nota_is = f" Nos produtos do IS: IPI de {mi(ipi_is0)} em {a0} e IS de {mi(is_isF)} em {F}."
    d.tb(s, 10.1, 3.75, 2.65, 2.3, "A CBS creditada nas compras não muda a margem: pela premissa, o fornecedor mantém o preço líquido e o crédito "
         "reduz o tributo a recolher (reconciliação)." + nota_is, size=10, italic=True, color=MUTED)
    y3 = 3.75 + 0.31 * (len(ponte_lin) + 1) + 0.25
    d.box(s, 0.6, y3, 12.1, 0.6, GOLD_L)
    d.tb(s, 0.8, y3 + 0.02, 11.8, 0.56, [[("Preço: ", {"bold": True, "color": NAVY}),
                                          (f"para manter a margem de {a0}, o preço ao consumidor precisaria variar {sg(tot.loc[F, 'variacao_preco_margem'])} "
                                           f"em {F} (em {a1}, com ICMS extinto: {sg(tot.loc[a1, 'variacao_preco_margem'])}).", {})]],
         size=14, anchor=MSO_ANCHOR.MIDDLE)

    # ---------------------------------------------------------------- metodologia
    d.chave = "metodologia"
    s = d.slide("Metodologia", "Como a simulação foi construída", "Da nota fiscal de venda à DRE por ano, item a item")
    etapas = [("Vendas", "Saídas de venda por loja × item × CFOP: receita, ICMS, PIS/COFINS e IPI (sem transferências e devoluções)."),
              ("Custo", "Custo médio das compras para revenda (loja + item → item), líquido dos tributos recuperáveis."),
              ("Enquadramento", "cClassTrib por NCM nos Anexos da LC 214/2025 (ou informado pelo cliente) e Imposto Seletivo."),
              ("Projeção", f"Cada linha projetada de {a0} a {a1} pelo cronograma de transição, com preço constante; foco em {F}."),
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
    d.chave = "mix"
    grp = agg[(agg["dimensao"] == "grupo") & (agg["ano"] == a0)].sort_values("receita_bruta", ascending=False)
    if len(grp):
        zero = grp.loc[grp["chave"].str.contains("Zero"), "receita_bruta"].sum() / rb
        s = d.slide("Resultados da simulação", f"{pp(zero)} do faturamento terá alíquota zero", "Mix de vendas por tratamento do cClassTrib")
        ch = d.grafico(s, XL_CHART_TYPE.DOUGHNUT, 0.6, 1.9, 6.0, 4.9, grp["chave"], {"Receita": grp["receita_bruta"] / rb}, legenda=True)
        ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
        cores_g = {"Alíquota Padrão": NAVY, "Alíquota Zero": GREEN, "Redução 60%": GOLD}
        for k, pt in enumerate(ch.plots[0].series[0].points):
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = cores_g.get(grp.iloc[k]["chave"], SERIES[k % len(SERIES)])
        mgg = agg[agg["dimensao"] == "grupo"].pivot_table(index="chave", columns="ano", values="margem_bruta")
        lin = [[g.chave, mi(g.receita_bruta), pp(g.receita_bruta / rb)] + [pp(mgg.loc[g.chave, a]) if a in mgg.columns else "–" for a in A3]
               for g in grp.itertuples()]
        rh_m = min(0.5, 3.0 / (len(lin) + 1))           # muitos grupos: linhas mais baixas, a tabela não sai do slide
        d.tabela(s, 7.0, 2.1, 5.75, rh_m * (len(lin) + 1), ["Grupo", "Receita bruta", "% receita"] + [f"Mg {a}" for a in A3], lin,
                 [1.75, 1.1, 0.8] + [2.1 / len(A3)] * len(A3), size=12 if rh_m >= 0.4 else 9)
        btxt = beneficios_txt(con, cfg)
        d.tb(s, 7.0, 2.25 + rh_m * (len(lin) + 1), 5.75, max(0.6, 4.65 - rh_m * (len(lin) + 1)), (btxt + ". " if btxt else "Sem vendas com redução ou alíquota zero na base. ")
             + "O enquadramento por item está na aba Benefícios da planilha.", size=12 if len(btxt) <= 220 else 10)

    # ---------------------------------------------------------------- trajetória
    d.chave = "trajetoria"
    s = d.slide("Resultados da simulação", f"A margem bruta vai de {pp(mg[a0])} em {a0} a " + " e ".join(f"{pp(mg[a])} em {a}" for a in anos_cmp),
                f"Margem bruta e carga tributária total (com IS), % da receita bruta – preço ao consumidor mantido; trajetória até {a1} como referência")
    ch_t = d.grafico(s, XL_CHART_TYPE.LINE_MARKERS, 0.5, 1.85, 12.3, 4.72, [str(a) for a in anos],
                     {"Margem bruta": mg.values, "Carga tributária c/ IS": tot["carga_com_is"].values}, cores=[NAVY, GOLD])
    baloes_trajetoria(d, s, ch_t, anos, mg, tot, par, a0, H=4.72)          # balões por ano nos dois modelos
    d.leitura(s, 6.57, f"em {F} entram a CBS cheia" + (" e o IS" if tem_is else "") + f", com o ICMS ainda integral; depois, a margem acompanha a troca do ICMS pelo IBS até {a1}. "
                       "Margem sobre a ROB pós-reforma (sem CBS/IBS).")

    # ---------------------------------------------------------------- evolução ano a ano: o que muda e quanto pesa na margem
    d.chave = "evolucao"
    pa_i = pa.set_index("ano")
    lin = [[str(a0), pp(mg[a0], 2), "–"] + ["–"] * len(CAB_EF) + ["realizado (base)"]]   # 2 casas: mostra efeitos pequenos (ex.: IS de janeiro em 2028)
    for a_ant, a in zip(anos[:-1], anos[1:]):
        r_ = ponte_margem(agg, "total", a_ant, a).iloc[0]
        lin.append([str(a), pp(r_["margem_1"], 2), sgp(r_["variacao_margem_pp"], 2)] + efs(r_, 2)
                   + [o_que_muda(pa_i.loc[a_ant], pa_i.loc[a]) if a in pa_i.index and a_ant in pa_i.index else ""])
    s = d.slide("Resultados da simulação", "Evolução da margem ano a ano: o que muda em cada ano",
                "Variação da margem bruta contra o ano anterior, por efeito (p.p.) – preço ao consumidor mantido; margem sobre a ROB pós-reforma")
    d.tabela(s, 0.6, 1.85, 12.1, 0.42 * (len(lin) + 1), ["Ano", "Margem", "Δ p.p."] + CAB_EF + ["O que muda no ano"], lin,
             escala([0.55, 0.75, 0.7] + [0.68] * len(CAB_EF) + [3.6], 12.1), size=9,
             destaque=lambda i: lin[i][0] in (str(a0), str(F), str(a1)),
             cores=lambda i, j: cor_pp(lin[i][j]) if 2 <= j <= 2 + len(CAB_EF) else None)
    d.tb(s, 0.6, min(2.0 + 0.42 * (len(lin) + 1), 6.4), 12.1, 0.55, LEG_EF, size=9, italic=True, color=MUTED)

    # ---------------------------------------------------------------- DRE e reconciliação: a0 x F
    def linhas_dre(ordens):
        out = []
        for o in ordens:
            r = D[D["ordem"] == o]
            if r.empty:
                continue
            r = r.iloc[0]; nome = r["linha"]
            vals = [float(r.get(a, 0.0) or 0.0) for a in A3]
            v0 = vals[0]
            pct = "Margem" in nome or "%" in nome
            fm = (lambda v: pp(v)) if pct else (lambda v: "–" if abs(v) < 0.05e6 else br(v / 1e6))
            dvs = [(sgp(v1 - v0) + " p.p.") if pct else ("–" if abs(v1 - v0) < 0.05e6 else ("+" if v1 > v0 else "−") + br(abs(v1 - v0) / 1e6))
                   for v1 in vals[1:]]
            out.append([nome] + [fm(v) for v in vals] + dvs)
        return out

    cab = dre.drop_duplicates("ordem").sort_values("ordem")
    ordens = list(cab["ordem"])
    nomes = dict(zip(cab["ordem"], cab["linha"]))
    secoes, atual = {}, None
    for o in ordens:
        if nomes[o][:2] in ("1.", "2.", "3."):
            atual = nomes[o][:1]; continue
        if atual and "Conferência" not in nomes[o]:
            secoes.setdefault(atual, []).append(o)
    sec1, sec2, sec3 = secoes.get("1", []), secoes.get("2", []), secoes.get("3", [])
    for titulo, sub, ords in [(f"DRE: lucro bruto de {mi(lb[a0])} em {a0}, " + " e ".join(f"{mi(lb[a])} em {a}" for a in anos_cmp),
                               f"Visão contábil – {a0} = realizado da base simulada (conciliado com as notas); tributos sobre vendas deduzidos da receita", sec1),
                              (f"Reconciliação {a3txt}: custo de compra, créditos e tributo a recolher",
                               "Compra bruta (nota fiscal) − créditos recuperáveis = CMV; apuração fiscal como memória, fora da DRE", sec2 + sec3)]:
        lin = linhas_dre(ords)
        if not lin:
            continue
        d.chave = "dre" if ords is sec1 else "reconciliacao"
        s = d.slide("Resultados da simulação", titulo, sub)
        n = len(lin)
        cab_d = [f"R$ mi ({un_txt})", f"{a0} (realizado)"] + [str(a) for a in anos_cmp] + [f"Var. {a} x {a0}" for a in anos_cmp]
        larg_d = [4.3] + [1.4] * len(A3) + [1.5] * len(anos_cmp)
        larg_d = [l_ * 12.1 / sum(larg_d) for l_ in larg_d]
        d.tabela(s, 0.6, 1.9, 12.1, min(4.9, 0.36 * (n + 1)), cab_d, lin, larg_d, size=12 if n <= 10 else 11,
                 destaque=lambda i, lin=lin: lin[i][0].startswith(("(=)", "Receita bruta", "Lucro")),
                 cores=lambda i, j, lin=lin: (RED if lin[i][j].startswith("−") else (GREEN if lin[i][j].startswith("+") else None)) if j > len(A3) else None)
        if ords is sec1:
            d.leitura(s, 6.25, f"a receita bruta é a mesma (preço mantido). Em {F} saem o PIS/COFINS e o IPI e entram a CBS/IBS por fora; no CMV sai o IPI"
                               + (" e entra o IS" if tem_is else "") + (f"; em {a1} o ICMS é extinto e o IBS é pleno" if a1 != F else "")
                               + ". O custo de compra líquido é constante por hipótese – a reconciliação com os créditos está no próximo slide.")

    # ---------------------------------------------------------------- ponte da margem (empresa e UF) e fatores por UF e grupo
    rec_uf = agg[(agg["dimensao"] == "uf") & (agg["ano"] == a0) & (agg["chave"] != "N/I")].sort_values("receita_bruta", ascending=False)["chave"]
    rec_gr = agg[(agg["dimensao"] == "grupo") & (agg["ano"] == a0)].sort_values("receita_bruta", ascending=False)["chave"]
    N_UF, N_GR = 6, 6                        # tabelas que crescem com o nº de UFs/grupos: maiores + “Demais”
    agg_p = agrupa_demais(agrupa_demais(agg, "uf", list(rec_uf[:N_UF]) + ["N/I"], "Demais UFs"),
                          "grupo", list(rec_gr[:N_GR]), "Demais grupos")
    for AF in anos_cmp:
        pt_ = ponte_margem(agg, "total", a0, AF).iloc[0]
        ef = [(rot, float(pt_[c + "_pp"])) for c, rot in EFEITOS if abs(float(pt_[c + "_pp"])) >= 0.0005]
        pu = ponte_margem(agg_p, "uf", a0, AF)
        pu = pu[pu["chave"] != "N/I"]
        pu = pd.concat([pu[~pu["chave"].str.startswith("Demais")].sort_values("receita_bruta", ascending=False),
                        pu[pu["chave"].str.startswith("Demais")]])
        if AF != F:                        # a ponte do ano de comparação (2027) está no quadro do resumo executivo
            d.chave = "ponte"
            s = d.slide("Resultados da simulação", f"Ponte da margem: {pp(pt_['margem_0'])} em {a0} para {pp(pt_['margem_1'])} em {AF}",
                        "Efeito de cada mudança, em p.p. da ROB – alíquota aberta por motivo; margem sobre a ROB pós-reforma (sem CBS/IBS)"
                        + (" – ICMS extinto e IBS/CBS plenos" if AF == a1 and AF != F else ""))
            _ponte_grafico(d, s, 0.5, 1.85, 7.9, 4.95, float(pt_["margem_0"]), ef, float(pt_["margem_1"]), a0, AF)
            lin = [["Empresa", pp(pt_["margem_0"]), pp(pt_["margem_1"]), sgp(pt_["variacao_margem_pp"])]]
            lin += [[r_.chave, pp(r_.margem_0), pp(r_.margem_1), sgp(r_.variacao_margem_pp)] for r_ in pu.itertuples()]
            d.tb(s, 8.6, 1.9, 4.2, 0.35, f"Margem por UF – {a0} x {AF}", size=13, bold=True, color=NAVY)
            d.tabela(s, 8.6, 2.3, 4.2, 0.42 * (len(lin) + 1), ["Visão", f"Mg {a0}", f"Mg {AF}", "Δ p.p."], lin, [1.35, 0.95, 0.95, 0.95], size=10,
                     destaque=lambda i: i == 0, cores=lambda i, j, lin=lin: cor_pp(lin[i][j]) if j == 3 else None)
            d.tb(s, 8.6, min(2.45 + 0.42 * (len(lin) + 1), 5.2), 4.2, 1.6, "Os fatores de cada UF e de cada grupo de cClassTrib estão no próximo "
                 "slide. ROB = a margem do ano final é medida sobre a receita bruta sem CBS/IBS (cobrados por fora do preço).", size=10, italic=True,
                 color=MUTED)

        # fatores da variação: empresa, UF e grupo de cClassTrib
        pg_ = ponte_margem(agg_p, "grupo", a0, AF)
        pg_ = pd.concat([pg_[~pg_["chave"].str.startswith("Demais")].sort_values("receita_bruta", ascending=False),
                         pg_[pg_["chave"].str.startswith("Demais")]])
        lin, nivel = [], []
        for rot_, df_ in (("Empresa", ponte_margem(agg, "total", a0, AF)), ("UF", pu), ("Grupo cClassTrib", pg_)):
            for r_ in df_.to_dict("records"):
                nome_ = "Empresa (total)" if rot_ == "Empresa" else f"{rot_}: {curto(r_['chave'], 24)}"
                lin.append([nome_, pp(r_["receita_bruta"] / rb), pp(r_["margem_0"])] + efs(r_) + [pp(r_["margem_1"]), sgp(r_["variacao_margem_pp"])])
                nivel.append(rot_)
        d.chave = "fatores"
        s = d.slide("Resultados da simulação", f"Fatores da variação da margem {a0} x {AF}: empresa, UF e grupo de cClassTrib",
                    "Efeitos em p.p. da ROB de cada visão – alíquota aberta por motivo (fim do PIS/COFINS, CBS, IBS)")
        rh_f = min(0.4, 4.45 / (len(lin) + 1))           # cabe no slide com até 6 UFs e 6 grupos + “Demais”
        d.tabela(s, 0.6, 1.85, 12.1, rh_f * (len(lin) + 1), ["Visão", "Share", f"Mg {a0}"] + CAB_EF + [f"Mg {AF}", "Δ p.p."], lin,
                 escala([2.7, 0.65, 0.75] + [0.72] * len(CAB_EF) + [0.75, 0.75], 12.1), size=10 if rh_f >= 0.32 else 9,
                 destaque=lambda i, nivel=nivel: nivel[i] == "Empresa",
                 cores=lambda i, j, lin=lin: cor_pp(lin[i][j]) if 3 <= j <= 2 + len(CAB_EF) or j == len(lin[i]) - 1 else None)
        d.tb(s, 0.6, min(2.0 + rh_f * (len(lin) + 1), 6.3), 12.1, 0.6, LEG_EF, size=9, italic=True, color=MUTED)

    # ---------------------------------------------------------------- disclaimer de elasticidade + share de vendas por categoria
    d.chave = "disclaimer"
    shc = share_categorias(agg, a0, F, DC, DT)
    if len(shc):
        s = d.slide("Resultados da simulação", "Disclaimer: elasticidade não considerada – preço, volume e mix estáticos",
                    f"Os resultados não incluem reação da demanda; o share de vendas por categoria de {a0} é mantido em todos os anos")
        for i, (tit, txt) in enumerate(DISCLAIMER_ELASTICIDADE):
            y = 1.95 + i * 1.18
            d.box(s, 0.6, y, 5.6, 1.06, GOLD_L if i == 0 else LIGHT)
            d.circ(s, 0.75, y + 0.28, 0.48, GOLD, str(i + 1), size=13)
            d.tb(s, 1.4, y + 0.06, 4.7, 0.96, [[(tit, {"bold": True, "color": NAVY, "size": 13})], [(txt.format(a0=a0), {"size": 10})]], size=11)
        top = shc.head(10)
        resto = shc.iloc[10:]
        capm = agg[agg["dimensao"] == DC].pivot_table(index="chave", columns="ano", values="margem_bruta")
        capp = agg[agg["dimensao"] == DC].pivot_table(index="chave", columns="ano", values="variacao_preco_margem")
        mgc = lambda c, a: pp(capm.loc[c, a]) if c in capm.index and a in capm.columns else "–"
        lin = [[rotc(r_.chave, r_.descricao, 18), pp(r_.share)] + [mgc(r_.chave, a) for a in A3]
               + [sg(capp.loc[r_.chave, a]) if r_.chave in capp.index and a in capp.columns else "–" for a in anos_cmp]
               + [pp(r_.share_is, 0) if r_.share_is >= 0.005 else "–"] for r_ in top.itertuples()]
        if len(resto):
            rr = resto["receita_bruta"].sum()
            mg_r = lambda a: pp(sum(capm.loc[c, a] * w for c, w in zip(resto["chave"], resto["receita_bruta"]) if c in capm.index) / rr)
            lin.append([f"Demais ({len(resto)})", pp(rr / shc["receita_bruta"].sum())] + [mg_r(a) for a in A3]
                       + [""] * len(anos_cmp) + [""])
        d.tb(s, 6.45, 1.9, 6.35, 0.35, f"Share de vendas por categoria ({a0}, mantido na projeção)", size=13, bold=True, color=NAVY)
        cab_s = ["Categoria", "Share"] + [f"Mg {a}" for a in A3] + [f"Preço {a}" for a in anos_cmp] + ["% IS"]
        larg_s = [1.85, 0.55] + [0.52] * len(A3) + [0.55] * len(anos_cmp) + [0.42]
        larg_s = [l_ * 6.35 / sum(larg_s) for l_ in larg_s]
        jp = list(range(2 + len(A3), 2 + len(A3) + len(anos_cmp)))
        d.tabela(s, 6.45, 2.3, 6.35, 0.36 * (len(lin) + 1), cab_s, lin, larg_s, size=8, destaque=lambda i: lin[i][0].startswith("Demais"),
                 cores=lambda i, j: (RED if lin[i][j].startswith("+") else (GREEN if lin[i][j].startswith("−") else None)) if j in jp else None)
        d.tb(s, 6.45, min(2.4 + 0.36 * (len(lin) + 1), 6.55), 6.35, 0.4, f"Preço = variação de preço no ano para manter a margem de {a0}, "
             "com volume constante. % no IS = parte da receita da categoria sujeita ao Imposto Seletivo. Todas as categorias na aba "
             "“Share e elasticidade”.", size=9, italic=True, color=MUTED)

    # ---------------------------------------------------------------- margem por grupo + preço
    d.chave = "margem_grupo"
    g = agg[agg["dimensao"] == "grupo"]
    if len(g):
        piv = g.pivot_table(index="chave", columns="ano", values="margem_bruta")
        ordem = grp["chave"].tolist()
        piv = piv.reindex(ordem)
        s = d.slide("Resultados da simulação", f"Margem bruta por grupo de cClassTrib: {a3txt}", "% do faturamento do grupo – preço ao consumidor mantido")
        ch = d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.5, 1.85, 8.0, 5.0, piv.index, {str(a): piv[a] for a in A3 if a in piv.columns},
                       cores=[MUTED, NAVY, GOLD])
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        pvm = g.pivot_table(index="chave", columns="ano", values="variacao_preco_margem").reindex(ordem)
        lin = [[k] + [sg(pvm.loc[k, a]) for a in anos_cmp] for k in pvm.index]
        d.tb(s, 8.8, 1.9, 4.0, 0.4, f"Variação de preço p/ manter a margem de {a0}", size=13, bold=True, color=NAVY)
        rh_g = min(0.45, 4.4 / (len(lin) + 1))
        d.tabela(s, 8.8, 2.4, 4.0, rh_g * (len(lin) + 1), ["Grupo"] + [str(a) for a in anos_cmp], lin, [1.8] + [2.2 / len(anos_cmp)] * len(anos_cmp),
                 size=12 if rh_g >= 0.4 else 9, cores=lambda i, j: (RED if lin[i][j].startswith("+") else GREEN) if j else None)

    # ---------------------------------------------------------------- tipo mercadológico (capítulo NCM)
    d.chave = "var_lucro_categoria"
    cap = agg[agg["dimensao"] == DC]
    if len(cap):
        b0 = cap[cap["ano"] == a0].set_index("chave")
        bA = {a: cap[cap["ano"] == a].set_index("chave") for a in A3}
        b0_ok = b0[b0.index != SEM_CLASSE]                 # totais com tudo; nos rankings, só o que tem categoria
        top = b0_ok.sort_values("receita_bruta", ascending=False).head(12).index
        dls = {a: ((bA[a]["lucro_bruto"].reindex(top) - b0.loc[top, "lucro_bruto"]) / 1e6) for a in anos_cmp}
        ordem_c = dls[F].sort_values().index
        rot = [rotc(c, b0.loc[c, "descricao"], 34) for c in ordem_c]
        s = d.slide("Resultados por categoria", f"Variação do lucro bruto em {' e '.join(str(a) for a in anos_cmp)} x {a0} nas 12 maiores categorias",
                    (f"Categoria = Grupo da árvore mercadológica do cliente – R$ mi ({un_txt})" if ARV else
                     f"Categoria = tipo mercadológico (capítulo da NCM, 2 primeiros dígitos) – R$ mi ({un_txt})"))
        ch = d.grafico(s, XL_CHART_TYPE.BAR_CLUSTERED, 0.4, 1.8, 7.6, 5.1, rot, {f"{a} x {a0}": dls[a].reindex(ordem_c).values for a in anos_cmp},
                       fmt="#,##0.0", cores=[NAVY, GOLD])
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        mgA = lambda c, a: pp(bA[a].loc[c, "margem_bruta"]) if c in bA[a].index else "–"
        lin = [[rotc(c, b0.loc[c, "descricao"], 18), mi(b0.loc[c, "receita_bruta"])] + [mgA(c, a) for a in A3] for c in top[:10]]
        d.tabela(s, 8.2, 1.85, 4.6, 4.6, ["Categoria", "Receita"] + [f"Mg {a}" for a in A3], lin,
                 [1.7, 0.9] + [2.0 / len(A3)] * len(A3), size=9)
        nota = "Abertura completa na aba “Por tipo mercadológico” da planilha."
        if SEM_CLASSE in b0.index:
            nota = (f"Sem classificação na árvore: {pp(b0.loc[SEM_CLASSE, 'receita_bruta'] / rb)} da receita (fica nos totais, fora do ranking). "
                    + nota)
        if ARV and banco.existe(con, "arvore_itens"):          # como os itens foram ligados à árvore do cliente (% da receita)
            vi = banco.ler(con, "SELECT vinculo, item FROM arvore_itens").set_index("item")["vinculo"]
            it0 = agg[(agg["dimensao"] == "item") & (agg["ano"] == a0)].set_index("chave")["receita_bruta"]
            pv = it0.groupby(it0.index.map(vi).fillna("sem vínculo")).sum() / max(float(it0.sum()), 1e-9)
            nota = ("Itens ligados à árvore: " + "; ".join(f"{k} {pp(v)}" for k, v in pv.sort_values(ascending=False).items() if v >= 0.0005)
                    + ". " + nota)
        d.tb(s, 8.2, 6.45, 4.6, 0.55, nota, size=9, italic=True, color=MUTED)

        # ------------------------------------------------------------ ponte por categoria e subcategorias: 2025 x 2027 e 2025 x 2033
        disc = ("Sem elasticidade: preço, volume e share de vendas por categoria de {a0} mantidos (repasse em categorias elásticas tende a "
                "reduzir volume – ver slide de disclaimer).").format(a0=a0)
        for AF in anos_cmp:
            pc = ponte_margem(agg, DC, a0, AF).set_index("chave")
            top10 = [c for c in b0_ok.sort_values("receita_bruta", ascending=False).head(10).index if c in pc.index]
            rb_cat = float(pc["receita_bruta"].sum()) or 1.0          # share de vendas da categoria no total
            d.chave = "categoria"
            s = d.slide("Resultados por categoria", f"Margem {a0} x {AF} por categoria: o que explica a variação",
                        "Efeitos em p.p. da ROB da categoria, alíquota aberta por motivo – 10 maiores categorias; margem sobre a ROB pós-reforma")
            lin = []
            for c in top10:
                r_ = pc.loc[c]
                lin.append([rotc(c, r_["descricao"], 24), pp(r_["receita_bruta"] / rb_cat), pp(r_["margem_0"])] + efs(r_)
                           + [pp(r_["margem_1"]), sgp(r_["variacao_margem_pp"]), r_["direcao"]])
            nc = len(CAB_EF)
            d.tabela(s, 0.6, 1.9, 12.1, 0.4 * (len(lin) + 1), ["Categoria", "Share", f"Mg {a0}"] + CAB_EF + [f"Mg {AF}", "Δ p.p.", "Troca de alíquota"],
                     lin, escala([2.6, 0.6, 0.68] + [0.66] * nc + [0.68, 0.62, 1.2], 12.1), size=9,
                     cores=lambda i, j, lin=lin: cor_pp(lin[i][j]) if 3 <= j <= 2 + nc or j >= 4 + nc else None)
            d.leitura(s, min(2.1 + 0.4 * (len(lin) + 1), 6.0), LEG_EF + " Troca de alíquota = efeito dos tributos sobre a venda (alíquota + ICMS). "
                      "Share = participação da categoria na receita bruta. " + disc, "Leitura: ")

            sc = ponte_margem(agg, DS, a0, AF)
            if not len(sc):
                continue
            sc = separa_categoria(sc)
            lin, nivel = [], []
            for c in ([] if COMPLETO else top10):
                r_ = pc.loc[c]
                sub = sc[sc["categoria"] == c].sort_values("receita_bruta", ascending=False)
                sub = sub[sub["receita_bruta"] >= 0.01 * r_["receita_bruta"]].head(4)     # até 4 subcategorias por categoria
                if lin and len(lin) + 1 + len(sub) > 15:          # cabe no slide: até 15 linhas
                    break
                lin.append([rotc(c, r_["descricao"], 30), pp(r_["receita_bruta"] / rb_cat), pp(r_["margem_0"])] + efs(r_)
                           + [pp(r_["margem_1"]), sgp(r_["variacao_margem_pp"])])
                nivel.append(0)
                for r2 in sub.itertuples(index=False):
                    r2 = r2._asdict()
                    lin.append([f"     {curto(r2['tratamento'], 34)}", pp(r2["receita_bruta"] / rb_cat), pp(r2["margem_0"])] + efs(r2)
                               + [pp(r2["margem_1"]), sgp(r2["variacao_margem_pp"])])
                    nivel.append(1)
            d.chave = "subcategoria"
            nc = len(CAB_EF)
            if COMPLETO:                       # todos os grupos (por receita) e todos os subgrupos de cada um, em várias páginas
                ordem_g = [c for c in pc.sort_values("receita_bruta", ascending=False).index if c != SEM_CLASSE] + \
                          [c for c in pc.index if c == SEM_CLASSE]
                for c in ordem_g:
                    r_ = pc.loc[c]
                    lin.append([rotc(c, r_["descricao"], 30), pp(r_["receita_bruta"] / rb_cat), pp(r_["margem_0"])] + efs(r_)
                               + [pp(r_["margem_1"]), sgp(r_["variacao_margem_pp"])])
                    nivel.append(0)
                    for r2 in sc[sc["categoria"] == c].sort_values("receita_bruta", ascending=False).itertuples(index=False):
                        r2 = r2._asdict()
                        lin.append([f"     {curto(r2['tratamento'], 34)}", pp(r2["receita_bruta"] / rb_cat), pp(r2["margem_0"])] + efs(r2)
                                   + [pp(r2["margem_1"]), sgp(r2["variacao_margem_pp"])])
                        nivel.append(1)
                pags = paginar(lin, nivel, por=20)
                for k, (lp, nv) in enumerate(pags, 1):
                    s = d.slide("Resultados por categoria", f"Subcategorias: margem {a0} x {AF} – todos os grupos e subgrupos ({k}/{len(pags)})",
                                "Árvore mercadológica do cliente, grupos por receita e subgrupos dentro de cada grupo – efeitos em p.p. da ROB pós-reforma"
                                if ARV else "Todas as categorias abertas pelo tratamento do item – efeitos em p.p. da ROB pós-reforma")
                    d.tabela(s, 0.6, 1.85, 12.1, 0.225 * (len(lp) + 1), ["Grupo / subgrupo" if ARV else "Categoria / tratamento", "Share", f"Mg {a0}"]
                             + CAB_EF + [f"Mg {AF}", "Δ p.p."], lp, escala([3.2, 0.62, 0.7] + [0.68] * nc + [0.7, 0.68], 12.1), size=8,
                             destaque=lambda i, nv=nv: nv[i] == 0,
                             cores=lambda i, j, lp=lp: cor_pp(lp[i][j]) if 3 <= j <= 2 + nc or j == 4 + nc else None)
                    d.tb(s, 0.6, 6.72, 12.1, 0.3, disc + " Share = participação na receita bruta total. " + LEG_EF[:LEG_EF.index(";")] + "…",
                         size=8, italic=True, color=MUTED)
                continue
            n = len(lin)
            s = d.slide("Resultados por categoria", (f"Subcategorias: margem {a0} x {AF} por grupo e subgrupo" if ARV else
                                                     f"Subcategorias: margem {a0} x {AF} por tratamento tributário"),
                        ("Árvore mercadológica do cliente: cada grupo aberto pelos subgrupos de maior receita – efeitos em p.p. da receita" if ARV else
                         "Cada categoria aberta pelo tratamento do item: alíquota zero, redução de 60%, alíquota padrão (aumento de carga) e Imposto Seletivo"))
            d.tabela(s, 0.6, 1.85, 12.1, 0.27 * (n + 1), ["Grupo / subgrupo" if ARV else "Categoria / tratamento", "Share", f"Mg {a0}"] + CAB_EF
                     + [f"Mg {AF}", "Δ p.p."], lin, escala([3.2, 0.62, 0.7] + [0.68] * nc + [0.7, 0.68], 12.1), size=9,
                     destaque=lambda i, nivel=nivel: nivel[i] == 0,
                     cores=lambda i, j, lin=lin: cor_pp(lin[i][j]) if 3 <= j <= 2 + nc or j == 4 + nc else None)
            d.tb(s, 0.6, min(1.9 + 0.305 * (n + 1), 6.35), 12.1, 0.6, disc + " Share = participação na receita bruta total. "
                 + ("Maiores grupos que cabem no slide; até 4 subgrupos por grupo, com ao menos 1% da receita do grupo. Todos os grupos e "
                    "subgrupos na aba “Por subgrupo (árvore)”." if ARV else
                    "Maiores categorias que cabem no slide; tratamentos com menos de 1% da receita da categoria omitidos. "
                    "Todas as categorias na aba “Por tipo mercadológico”."), size=10, italic=True, color=MUTED)

        # ------------------------------------------------------------ preço para manter a margem do ano-base
        d.chave = "preco"
        if "variacao_preco_margem" in agg:
            vm = lambda dim, ano: agg[(agg["dimensao"] == dim) & (agg["ano"] == ano)].set_index("chave")["variacao_preco_margem"]
            top8 = list(b0_ok.sort_values("receita_bruta", ascending=False).head(10).index)
            # tabela categoria × ano: % que o preço ao consumidor precisa subir (+) ou pode cair (−) frente ao de 2025 para manter a margem
            anos_p = [a for a in anos if a > a0]
            top12 = list(b0_ok.sort_values("receita_bruta", ascending=False).head(10).index)
            vmA = {a: vm(DC, a) for a in anos_p}
            fv = lambda v: "–" if pd.isna(v) else ("0,0%" if abs(v) < 0.0005 else sg(v))
            lin = [["Empresa (total)", "100,0%"] + [fv(float(vm("total", a).iloc[0])) for a in anos_p]]
            lin += [[rotc(c, b0.loc[c, "descricao"], 30), pp(b0.loc[c, "receita_bruta"] / rb)] + [fv(vmA[a].get(c, np.nan)) for a in anos_p]
                    for c in top12]
            if COMPLETO:                       # empresa, todos os grupos e todos os subgrupos, em várias páginas
                vmS = {a: vm(DS, a) for a in anos_p}
                s0 = separa_categoria(agg[(agg["dimensao"] == DS) & (agg["ano"] == a0)][["chave", "receita_bruta"]].copy())
                lin, nivel = [], []
                for c in [c for c in b0.sort_values("receita_bruta", ascending=False).index if c != SEM_CLASSE] + \
                         [c for c in b0.index if c == SEM_CLASSE]:
                    lin.append([rotc(c, b0.loc[c, "descricao"], 30), pp(b0.loc[c, "receita_bruta"] / rb)] + [fv(vmA[a].get(c, np.nan)) for a in anos_p])
                    nivel.append(0)
                    for r2 in s0[s0["categoria"] == c].sort_values("receita_bruta", ascending=False).itertuples(index=False):
                        lin.append([f"     {curto(r2.tratamento, 34)}", pp(r2.receita_bruta / rb)] + [fv(vmS[a].get(r2.chave, np.nan)) for a in anos_p])
                        nivel.append(1)
                emp = [["Empresa (total)", "100,0%"] + [fv(float(vm("total", a).iloc[0])) for a in anos_p]]
                pags = paginar(lin, nivel, por=19)
                for k, (lp, nv) in enumerate(pags, 1):
                    lp, nv = emp + lp, [2] + nv
                    s = d.slide("Resultados por categoria", f"Preço para manter a margem de {a0}: grupos e subgrupos ({k}/{len(pags)})",
                                f"Variação do preço ao consumidor frente a {a0}, por ano – vermelho = subir; verde = espaço para reduzir; volume constante")
                    d.tabela(s, 0.6, 1.85, 12.1, 0.225 * (len(lp) + 1), ["Grupo / subgrupo" if ARV else "Categoria / tratamento", f"Share {a0}"]
                             + [str(a) for a in anos_p], lp, escala([3.3, 0.85] + [0.9] * len(anos_p), 12.1), size=8,
                             destaque=lambda i, nv=nv: nv[i] in (0, 2),
                             cores=lambda i, j, lp=lp: (RED if lp[i][j].startswith("+") else (GREEN if lp[i][j].startswith("−") else None)) if j >= 2 else None)
                    d.tb(s, 0.6, 6.72, 12.1, 0.3, f"Cada célula compara com o preço de {a0} (não é acumulado). Share = participação na receita bruta total.",
                         size=8, italic=True, color=MUTED)
            if not COMPLETO:
                s = d.slide("Resultados por categoria", f"Quanto o preço precisa subir ou cair, ano a ano, para manter a margem de {a0}",
                            f"Variação do preço ao consumidor frente ao preço de {a0} que preserva a margem bruta de {a0} – empresa e 10 maiores categorias")
                d.tabela(s, 0.6, 1.85, 12.1, 0.36 * (len(lin) + 1), ["Categoria", f"Share {a0}"] + [str(a) for a in anos_p], lin,
                         escala([3.3, 0.85] + [0.9] * len(anos_p), 12.1), size=10, destaque=lambda i: i == 0,
                         cores=lambda i, j: (RED if lin[i][j].startswith("+") else (GREEN if lin[i][j].startswith("−") else None)) if j >= 2 else None)
                d.tb(s, 0.6, min(1.95 + 0.395 * (len(lin) + 1), 6.3), 12.1, 0.7,
                     [[("Leitura: ", {"bold": True, "color": NAVY}),
                       (f"cada célula compara com o preço de {a0} (não é acumulado ano a ano). Vermelho = o preço precisa subir; verde = há espaço "
                        f"para reduzir sem perder margem. Em {F} pesa{'m' if tem_is else ''} a CBS cheia{' e o IS' if tem_is else ''}; de 2029 a {a1}, a troca do ICMS pelo IBS. Volume constante "
                        "(sem elasticidade). Todas as categorias e visões na planilha (coluna “Variação de preço p/ manter a margem”).", {})]],
                     size=10)

    # ---------------------------------------------------------------- UF
    d.chave = "uf"
    uf = agg[(agg["dimensao"] == "uf") & (agg["chave"] != "N/I")]
    if uf["chave"].nunique() > 1:
        piv = uf.pivot_table(index="ano", columns="chave", values="margem_bruta")
        rec = uf[uf["ano"] == a0].set_index("chave")["receita_bruta"].sort_values(ascending=False)
        ufs = list(rec.index[:5])
        s = d.slide("Resultados por estado", f"Margem bruta por UF: {a3txt}", "% do faturamento – preço ao consumidor mantido")
        d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.5, 1.85, 7.2, 5.0, ufs, {str(a): [piv.loc[a, u] for u in ufs] for a in A3}, cores=[MUTED, NAVY, GOLD])
        lin = [[u, mi(rec[u]), pp(rec[u] / rec.sum())] + [pp(piv.loc[a, u]) for a in A3] for u in ufs]
        d.tabela(s, 7.9, 1.95, 4.9, 0.5 * (len(lin) + 1), ["UF", "Receita", "%"] + [f"Mg {a}" for a in A3], lin,
                 [0.55, 1.1, 0.6] + [2.65 / len(A3)] * len(A3), size=11)

    # ---------------------------------------------------------------- top itens
    d.chave = "itens"
    it = agg[agg["dimensao"] == "item"]
    if len(it):
        iA = {a: it[it["ano"] == a].set_index("chave") for a in A3}
        i0 = iA[a0]
        k = pd.DataFrame({"desc": i0["descricao"], "rb": i0["receita_bruta"]})
        for a in A3:
            k[f"m{a}"] = iA[a]["margem_bruta"].reindex(i0.index)
        for a in anos_cmp:
            k[f"d{a}"] = iA[a]["lucro_bruto"].reindex(i0.index) - i0["lucro_bruto"]
        k = k.dropna(subset=[f"d{F}"])
        s = d.slide("Resultados por item", f"Top 10 itens: maiores ganhos e perdas de lucro bruto em {F} (e {a1})" if a1 != F else
                    f"Top 10 itens: maiores ganhos e perdas de lucro bruto em {F}",
                    f"Variação do lucro bruto x {a0}, R$ mil ({un_txt}) por item; ordem pela variação de {F} – preço ao consumidor mantido")
        dlt = lambda v: "–" if pd.isna(v) or abs(v) < 500 else ("+" if v > 0 else "−") + br(abs(v) / 1e3, 0)
        for j, (nome, df, c) in enumerate([("Maiores impactos positivos", k.sort_values(f"d{F}", ascending=False).head(10), NAVY),
                                           ("Maiores impactos negativos", k.sort_values(f"d{F}").head(10), RED)]):
            x0 = 0.6 + j * 6.15
            d.tb(s, x0, 1.8, 5.95, 0.35, nome, size=14, bold=True, color=c)
            lin = [[str(r["desc"])[:26]] + [dlt(r[f"d{a}"]) for a in anos_cmp] + [pp(r[f"m{a}"]) if pd.notna(r[f"m{a}"]) else "–" for a in A3]
                   for _, r in df.iterrows()]
            cab_i = ["Item"] + [f"Δ {a}" for a in anos_cmp] + [f"Mg {a}" for a in A3]
            larg_i = [2.25] + [0.65] * len(anos_cmp) + [0.6] * len(A3)
            larg_i = [l_ * 5.95 / sum(larg_i) for l_ in larg_i]
            d.tabela(s, x0, 2.2, 5.95, 4.4, cab_i, lin, larg_i, size=9,
                     cores=lambda i, jj, lin=lin: (RED if lin[i][jj].startswith("−") else (NAVY if lin[i][jj].startswith("+") else None))
                     if 1 <= jj <= len(anos_cmp) else None)

    # ---------------------------------------------------------------- Imposto Seletivo
    d.chave = "is"
    cis = agg[(agg["dimensao"] == "categoria_is") & (agg["chave"] != "Fora do IS")]
    if tem_is and len(cis) and float(tot["imposto_seletivo"].max()) > 0:
        aliq = isel.set_index("categoria")["aliquota"]
        cA = {a: cis[cis["ano"] == a].set_index("chave") for a in A3}
        c0, cF = cA[a0], cA[F]
        s = d.slide("Imposto Seletivo", f"Imposto Seletivo sem crédito: {mi(tot.loc[F, 'imposto_seletivo'])} em {F}"
                    + (f" e {mi(tot.loc[a1, 'imposto_seletivo'])} em {a1}" if a1 != F else ""),
                    f"MP 1.399/2026 – impacto por categoria ({un}); o IS chega embutido no custo de compra, de {is_ini} em diante"
                    + (f"; importados: {fat_imp_txt}" if fat_imp_txt else ""))
        gv = lambda a, k_, col: cA[a].loc[k_, col] if k_ in cA[a].index else np.nan
        lin = [[k_, pp(aliq.get(k_, 0), casas(aliq.get(k_, 0))), mi(c0.loc[k_, "receita_bruta"])]
               + [mi(gv(a, k_, "imposto_seletivo")) for a in anos_cmp]
               + [(mi(cF.loc[k_, "is_importado"]) if "is_importado" in cF and abs(cF.loc[k_, "is_importado"]) >= 0.05e6 else "–")]
               + [pp(gv(a, k_, "margem_bruta")) for a in A3] + [sg(gv(a, k_, "variacao_preco_margem")) for a in anos_cmp]
               for k_ in c0.sort_values("receita_bruta", ascending=False).index if k_ in cF.index]
        rh, tam = (0.5, 11) if len(lin) <= 5 else (0.34, 9)
        cab_is = (["Categoria", "Alíquota", f"Receita {a0}"] + [f"IS {a}" for a in anos_cmp] + [f"Importados {F}"]
                  + [f"Mg {a}" for a in A3] + [f"Preço {a}" for a in anos_cmp])
        larg_is = [2.5, 0.8, 1.1] + [0.95] * len(anos_cmp) + [1.0] + [0.8] * len(A3) + [0.85] * len(anos_cmp)
        larg_is = [l_ * 12.1 / sum(larg_is) for l_ in larg_is]
        j_is = set(range(3, 3 + len(anos_cmp) + 1))
        d.tabela(s, 0.6, 1.95, 12.1, rh * (len(lin) + 1), cab_is, lin, larg_is, size=tam, cores=lambda i, j: RED if j in j_is else None)
        d.leitura(s, min(2.15 + rh * (len(lin) + 1), 6.0),
                  "o IS incide sobre o custo de compra e não gera crédito. Alíquota = alíquota inicial × fator de conversão (MP 1.399/2026, "
                  "Anexos IV e V)" + (f"; nas compras de origem estrangeira, {fat_imp_txt} (art. 8º), pela parcela importada de cada item no mês"
                                      if fat_imp_txt else "") + ". "
                  + (f"Em {ano_is} o IS começa em {MESES[mes_is - 1]} (antes, ainda com IPI); depois, ano cheio com as alíquotas de {ano_is} "
                     "mantidas por hipótese. " if ano_is and mes_is > 1 else (f"IS desde {ano_is}, com as alíquotas de {ano_is} mantidas por hipótese "
                                                                           "nos anos seguintes. " if ano_is else ""))
                  + "Preço = variação para manter a margem do ano-base."
                  + "".join(f" {r_.categoria}: {pp(r_.aliquota, casas(r_.aliquota))} sobre {pp(r_.percentual_base, 0)} do preço de varejo + "
                            f"R$ {br(r_.especifica_rs, 2)} por vintena." for r_ in isel.itertuples()
                            if r_.categoria in c0.index and float(r_.especifica_rs) > 0))

    # ---------------------------------------------------------------- enquadramento (benefícios)
    d.chave = "enquadramento"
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
        d.tb(s, 8.5, 2.4, 4.3, 4.4, [[(f"{str(x.descricao)[:30]} – ", {"bold": True, "color": NAVY}), (str(x.mensagem or x.situacao or "")[:70], {})]
                                     for x in rev.itertuples()] or "Nenhum item pendente de revisão.", size=10)

    # ---------------------------------------------------------------- próximos passos
    d.chave = "proximos"
    s = d.slide("Próximos passos", "Próximos passos", "Do diagnóstico ao plano de ação")
    nx = proximos_passos(cfg, F)             # config/proximos_passos.csv (a do projeto substitui a global)
    for i, (v, t) in enumerate(nx[:8]):
        x = 0.6 + (i % 4) * 3.07; y = 1.95 + (i // 4) * 2.45
        d.box(s, x, y, 2.87, 2.2, GOLD_L if i < 2 else LIGHT)
        d.circ(s, x + 0.25, y + 0.25, 0.55, GOLD, str(i + 1), size=15)
        d.tb(s, x + 0.9, y + 0.27, 1.9, 0.5, v, size=16 if len(v) <= 12 else 13, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
        d.tb(s, x + 0.25, y + 0.95, 2.45, 1.2, t, size=12)
    d.encerramento()
    d.ordenar(cfg.ordem_apresentacao())       # ordem e seleção dos slides (config/apresentacao_ordem.csv)

    d.prs.core_properties.title = f"Simulação Reforma Tributária – {nome_cli}"
    d.prs.core_properties.author = "BMS Consultoria Tributária"
    destino.parent.mkdir(parents=True, exist_ok=True)
    salvar_pptx(d.prs, destino)
    return destino
