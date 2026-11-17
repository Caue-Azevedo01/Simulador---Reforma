"""Apresentação do resultado consolidado (módulo 1 + módulo 2) em PowerPoint, na identidade visual BMS.

Capa, resumo executivo, trajetória do lucro líquido, de onde vem a variação (operação x despesas), DRE consolidada,
efeito por grupo de despesa, principais tratamentos, contas a identificar com o cliente e premissas. Os números vêm de
`resultado_completo.montar` (o mesmo cálculo do Excel do resultado completo); o deck do módulo 1 não muda.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from .apresentacao import (CAPA, GOLD, GREEN, INK, LIGHT, MESES, MUTED, NAVY, NAVY_L, RED, WHITE, Deck, br, curto, mi, pp)
from .config import Configuracao
from .despesas import A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, resumo_vinculo, tratamentos
from .resultado_completo import contas_a_identificar, montar


def _capa(d: Deck, cliente: str, base: str) -> None:
    s = d.prs.slides.add_slide(d.layout); d.n += 1
    d.registro.append((s, "capa", None))
    s.background.fill.solid(); s.background.fill.fore_color.rgb = CAPA
    d.box(s, 0, 0, 13.333, 0.1, GOLD, radius=False); d.box(s, 0, 7.4, 13.333, 0.1, GOLD, radius=False)
    d.box(s, 5.1, 0.95, 3.13, 1.85, WHITE)
    d.logo(s, "logo_bms_colorido.png", 5.36, 1.12, 2.6)
    d.box(s, 5.92, 3.3, 1.5, 0.03, GOLD, radius=False)
    d.tb(s, 0.8, 3.6, 11.73, 0.5, "SIMULAÇÃO DA REFORMA TRIBUTÁRIA DO CONSUMO:", size=22, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.15, 11.73, 0.7, "Resultado consolidado até o lucro líquido", size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    d.tb(s, 0.8, 4.95, 11.73, 0.45, cliente.upper(), size=17, bold=True, color=NAVY_L, align=PP_ALIGN.CENTER)
    pill = d.box(s, 3.67, 5.55, 6.0, 0.45, CAPA, line=GOLD); pill.adjustments[0] = 0.5
    d.tb(s, 3.67, 5.55, 6.0, 0.45, "SIMULAÇÃO SUJEITA À VALIDAÇÃO DE PREMISSAS", size=13, bold=True, color=GOLD, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)
    d.tb(s, 0.8, 6.2, 11.73, 0.4, f"Base: {base}  |  {MESES[date.today().month - 1].capitalize()} de {date.today().year}", size=13,
         color=RGBColor(0xC9, 0xD3, 0xE3), align=PP_ALIGN.CENTER)


def _corta(texto, n: int) -> str:
    t = str(texto or "").strip()
    return t if len(t) <= n else t[:n - 1].rsplit(" ", 1)[0].rstrip(" –-,;(") + "…"


def _linha(dre: pd.DataFrame, inicio: str) -> pd.Series:
    return dre.loc[dre["linha"].str.startswith(inicio)].iloc[0]


def gerar_pptx_completo(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "",
                        modelo: str = "resumido") -> Path:
    """modelo = "resumido" (anos-chave: ano-base, 2027 e regime pleno) ou "completo" (acrescenta a DRE e o efeito por grupo em
    todos os anos, todos os tratamentos e a lista inteira de contas a identificar)."""
    cfg = cfg or Configuracao(); destino = Path(destino)
    COMPLETO = modelo == "completo"
    r = montar(pasta, cfg)
    cl, calc, dre, anos = r["cl"], r["calc"], r["dre"], r["anos"]
    a0, a1 = anos[0], anos[-1]
    F = int(cfg.gerais_num("ano_comparacao", 2027))
    F = F if F in anos else anos[min(2, len(anos) - 1)]
    A3 = list(dict.fromkeys([a0, F, a1]))
    trat = tratamentos(cfg)
    rv = resumo_vinculo(cl)
    ll, ml = _linha(dre, "(=) Lucro líquido"), _linha(dre, "Margem líquida")
    lb, rai = _linha(dre, "(=) Lucro bruto"), _linha(dre, "(=) Resultado antes")
    v_op, v_dp = _linha(dre, "   da qual: operação"), _linha(dre, "   da qual: despesas")
    cred = _linha(dre, "Memória: créditos")
    v = lambda lin, a: float(lin[str(a)])
    d = Deck(f"{cliente} · Resultado consolidado da reforma tributária (operação + despesas) · BMS Consultoria Tributária".strip(" ·"))

    _capa(d, cliente, f"ECD {a0} e simulação da operação")

    # ---- resumo executivo
    s = d.slide("Resumo executivo", f"Lucro líquido de {a0} a {a1}: operação e despesas com a reforma",
                "Valores anuais em R$. Operação = vendas e compras simuladas (módulo 1); despesas e outras receitas = contas da ECD (módulo 2).")
    w = 12.1 / len(A3)
    for k, a in enumerate(A3):
        txt = f"Lucro líquido {a} · margem líquida {pp(v(ml, a))}"
        if a != a0:
            dv = v(ll, a) - v(ll, a0)
            txt += f"\n{'+' if dv >= 0 else '−'}{mi(abs(dv))} frente a {a0}"
        d.cartao(s, 0.6 + k * w, 1.95, w - 0.2, 1.5, mi(v(ll, a)), txt, cor=NAVY if a == a0 else (GREEN if v(ll, a) >= v(ll, a0) else RED))
    linhas = []
    for a in [x for x in A3 if x != a0]:
        linhas.append([str(a), mi(v(v_op, a)), mi(v(v_dp, a)), mi(v(ll, a) - v(ll, a0)), mi(v(cred, a))])
    d.tabela(s, 0.6, 3.75, 12.1, 0.4 * (len(linhas) + 1),
             ["Ano", "Variação – operação (após IR/CSLL)", "Variação – despesas e outras receitas (após IR/CSLL)", f"Variação do lucro líquido x {a0}",
              "Créditos de CBS/IBS sobre despesas"], linhas, [1.4, 2.7, 3.2, 2.5, 2.3], size=12)
    pior = min((a for a in anos if a != a0), key=lambda a: v(ll, a)) if len(anos) > 1 else a0
    d.leitura(s, 3.95 + 0.4 * (len(linhas) + 1),
              f"o lucro líquido parte de {mi(v(ll, a0))} em {a0}; o menor valor da transição é em {pior} ({mi(v(ll, pior))}) e, no regime pleno "
              f"({a1}), fica em {mi(v(ll, a1))}. Nas despesas, o crédito amplo de CBS/IBS (energia, serviços, materiais, aluguel) "
              f"{'compensa parte' if v(v_dp, a1) > 0 else 'não compensa'} do efeito da operação.")

    # ---- trajetória
    s = d.slide("Trajetória", f"Lucro líquido e margem líquida por ano ({a0}–{a1})", "R$ milhões por ano.")
    ch = d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 1.85, 12.1, 3.6, [str(a) for a in anos],
                   {"Lucro líquido (R$ mi)": [v(ll, a) / 1e6 for a in anos]}, fmt="#,##0.0", legenda=False)
    linhas = [[str(a), mi(v(lb, a)), mi(v(rai, a)), mi(v(ll, a)), pp(v(ml, a))] for a in anos]
    d.tabela(s, 0.6, 5.55, 12.1, 1.3, ["Ano", "Lucro bruto", "Resultado antes do IR/CSLL", "Lucro líquido", "Margem líquida"],
             [l_ for l_ in linhas if int(l_[0]) in A3], [1.6, 2.6, 3.3, 2.6, 2.0], size=11)

    # ---- de onde vem a variação
    s = d.slide("Composição", f"De onde vem a variação do lucro líquido frente a {a0}",
                "Após IR/CSLL. Operação = margem de vendas e compras (módulo 1); despesas = contas da ECD ajustadas (módulo 2).")
    an = [a for a in anos if a != a0]
    ch = d.grafico(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 1.85, 12.1, 4.3, [str(a) for a in an],
              {"Operação (vendas e compras)": [v(v_op, a) / 1e6 for a in an], "Despesas e outras receitas": [v(v_dp, a) / 1e6 for a in an]},
              fmt="#,##0.0", cores=[NAVY, GOLD])
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW       # anos embaixo, fora das barras negativas
    d.leitura(s, 6.3, f"em {F}, a operação responde por {mi(v(v_op, F))} e as despesas por {mi(v(v_dp, F))}; em {a1}, "
                      f"{mi(v(v_op, a1))} e {mi(v(v_dp, a1))}. Valores em R$ milhões no gráfico.")

    # ---- DRE consolidada
    s = d.slide("DRE consolidada", f"Do lucro bruto ao lucro líquido – {', '.join(str(a) for a in A3)}", "R$ por ano.")
    sel = dre[~dre["tipo"].isin(["memoria"])]
    sel = sel[~sel["linha"].str.startswith(("Variação", "   da qual"))]
    linhas, dest = [], []
    for _, x in sel.iterrows():
        rot = curto(x["linha"].replace("(+/−) ", "").replace("(=) ", "= ").replace("(−) ", "− "), 62)
        linhas.append([("   " if x["nivel"] == 2 else "") + rot] +
                      [pp(float(x[str(a)])) if x["tipo"] == "pct" else mi(float(x[str(a)])) for a in A3])
        dest.append(x["tipo"] == "subtotal")
    n = len(linhas)
    d.tabela(s, 0.6, 1.8, 12.1, min(0.25 * (n + 1), 5.1), ["Linha"] + [str(a) for a in A3], linhas,
             [12.1 - 2.2 * len(A3)] + [2.2] * len(A3), size=9 if n > 18 else 10, destaque=lambda i: dest[i])
    if COMPLETO:
        for bloco in [anos[i:i + 5] for i in range(0, len(anos), 5)]:
            s = d.slide("DRE consolidada", f"DRE consolidada ano a ano – {bloco[0]} a {bloco[-1]}", "R$ por ano.")
            lin_ = [[l_[0]] + [pp(float(x[str(a)])) if x["tipo"] == "pct" else mi(float(x[str(a)])) for a in bloco]
                    for l_, (_, x) in zip(linhas, sel.iterrows())]
            d.tabela(s, 0.6, 1.8, 12.1, min(0.25 * (n + 1), 5.1), ["Linha"] + [str(a) for a in bloco], lin_,
                     [12.1 - 1.55 * len(bloco)] + [1.55] * len(bloco), size=9 if n > 18 else 10, destaque=lambda i: dest[i])

    # ---- efeito por grupo
    s = d.slide("Despesas", f"Efeito da reforma por grupo de despesa – {F} e {a1} frente a {a0}",
                "Positivo = melhora o resultado (crédito de CBS/IBS, fim do ICMS não recuperável); negativo = piora.")
    fora = [GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO]
    ef = calc[~calc["grupo_dre"].isin(fora)].pivot_table(index="grupo_dre", columns="ano", values="efeito", aggfunc="sum").fillna(0.0)
    base = cl[~cl["grupo_dre"].isin(fora)].groupby("grupo_dre")["valor"].sum()
    ordem = [g for g in ORDEM_GRUPOS if g in ef.index] + [g for g in ef.index if g not in ORDEM_GRUPOS]
    linhas = [[g, mi(float(base.get(g, 0))), mi(float(ef.loc[g, F])), mi(float(ef.loc[g, a1]))] for g in ordem]
    linhas.append(["Total", mi(float(base.reindex(ordem).sum())), mi(float(ef[F].sum())), mi(float(ef[a1].sum()))])
    cor = lambda i, j: (RED if linhas[i][j].startswith("−") else GREEN) if j >= 2 else None
    d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(linhas) + 1), ["Grupo da DRE", f"Valor contábil {a0}", f"Efeito {F}", f"Efeito {a1}"], linhas,
             [5.5, 2.2, 2.2, 2.2], size=11, destaque=lambda i: i == len(linhas) - 1, cores=cor)
    if COMPLETO:
        an_ = [a for a in anos if a != a0]
        for bloco in [an_[i:i + 4] for i in range(0, len(an_), 4)]:
            s = d.slide("Despesas", f"Efeito por grupo de despesa ano a ano – {bloco[0]} a {bloco[-1]}", f"Variação frente a {a0}, em R$.")
            lin_ = [[g, mi(float(base.get(g, 0)))] + [mi(float(ef.loc[g, a])) for a in bloco] for g in ordem]
            lin_.append(["Total", mi(float(base.reindex(ordem).sum()))] + [mi(float(ef[a].sum())) for a in bloco])
            d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(lin_) + 1), ["Grupo da DRE", f"Valor contábil {a0}"] + [f"Efeito {a}" for a in bloco], lin_,
                     [4.1, 2.0] + [6.0 / len(bloco)] * len(bloco), size=11, destaque=lambda i, k=len(lin_): i == k - 1,
                     cores=lambda i, j, L=lin_: (RED if L[i][j].startswith("−") else GREEN) if j >= 2 else None)

    # ---- principais tratamentos
    s = d.slide("Despesas", f"Principais tratamentos de IBS/CBS – efeito em {a1}", "Os 12 tratamentos de maior efeito (em valor absoluto).")
    tt = calc[~calc["grupo_dre"].isin(fora)].pivot_table(index="tratamento", columns="ano", values="efeito", aggfunc="sum").fillna(0.0)
    bt = cl[~cl["grupo_dre"].isin(fora)].groupby("tratamento")["valor"].sum()
    top = tt[a1].abs().sort_values(ascending=False).index[:12]
    linhas = [[x, _corta(trat.loc[x, "descricao"].split(":")[0], 80), mi(float(bt.get(x, 0))), mi(float(tt.loc[x, a1]))] for x in top]
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.36 * (len(linhas) + 1), ["Tratamento", "O que é", f"Valor contábil {a0}", f"Efeito {a1}"], linhas,
                   [2.2, 6.3, 1.8, 1.8], size=10,
                   cores=lambda i, j: (RED if linhas[i][j].startswith("−") else GREEN) if j == 3 else None)
    for i in range(len(linhas) + 1):
        tb_.cell(i, 1).text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    if COMPLETO:
        todos = list(tt[a1].abs().sort_values(ascending=False).index)
        for k in range(0, len(todos), 13):
            pg = todos[k:k + 13]
            s = d.slide("Despesas", f"Todos os tratamentos de IBS/CBS ({k // 13 + 1}/{(len(todos) - 1) // 13 + 1})",
                        f"Efeito em {F} e {a1} frente a {a0}.")
            lin_ = [[x, _corta(trat.loc[x, "descricao"].split(":")[0], 62), mi(float(bt.get(x, 0))), mi(float(tt.loc[x, F])),
                     mi(float(tt.loc[x, a1]))] for x in pg]
            tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.36 * (len(lin_) + 1), ["Tratamento", "O que é", f"Valor contábil {a0}", f"Efeito {F}", f"Efeito {a1}"],
                           lin_, [2.2, 4.9, 1.7, 1.65, 1.65], size=10,
                           cores=lambda i, j, L=lin_: (RED if L[i][j].startswith("−") else GREEN) if j >= 3 else None)
            for i in range(len(lin_) + 1):
                tb_.cell(i, 1).text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT

    # ---- contas a identificar
    ai = contas_a_identificar(cl)
    so_ai = ai[ai["tratamento"] == A_IDENTIFICAR]
    s = d.slide("Pendências", "Contas a identificar com a empresa",
                "Mantidas no resultado pelo valor contábil, sem efeito de CBS/IBS, até a indicação da natureza (lista completa no Excel).")
    if so_ai.empty:
        d.tb(s, 0.6, 2.0, 12.1, 1.0, "Nenhuma conta marcada como “a identificar” nesta versão.", size=16, color=MUTED)
    else:
        top = so_ai.head(14)
        linhas = [[str(x.conta), curto(x.descricao, 48), curto(x.superiores, 50), mi(float(x.valor), 2)] for x in top.itertuples()]
        d.tabela(s, 0.6, 1.8, 12.1, 0.33 * (len(linhas) + 1), ["Conta", "Descrição", "Contas superiores", f"Valor {a0}"], linhas,
                 [1.6, 4.3, 4.4, 1.8], size=10)
        d.leitura(s, 2.0 + 0.33 * (len(linhas) + 1),
                  f"{len(so_ai)} conta(s), {mi(float(so_ai['valor'].abs().sum()))} em valor absoluto. Pedimos que indiquem do que se trata cada uma "
                  "(coluna “Do que se trata?” da aba Contas a identificar do Excel) para concluir o tratamento.", rotulo="Próximo passo: ")
        if COMPLETO and len(so_ai) > 14:
            resto = so_ai.iloc[14:]
            for k in range(0, len(resto), 16):
                pg = resto.iloc[k:k + 16]
                s = d.slide("Pendências", f"Contas a identificar – continuação ({k // 16 + 1}/{(len(resto) - 1) // 16 + 1})")
                lin_ = [[str(x.conta), curto(x.descricao, 48), curto(x.superiores, 50), mi(float(x.valor), 2)] for x in pg.itertuples()]
                d.tabela(s, 0.6, 1.6, 12.1, 0.31 * (len(lin_) + 1), ["Conta", "Descrição", "Contas superiores", f"Valor {a0}"], lin_,
                         [1.6, 4.3, 4.4, 1.8], size=10)

    # ---- premissas
    s = d.slide("Premissas", "Premissas do resultado consolidado")
    itens = [
        f"Lucro bruto: contábil da ECD de {a0} + variação do lucro bruto simulada na operação (módulo 1), estendida proporcionalmente às vendas sem custo.",
        "Despesas: o fornecedor mantém o preço líquido de tributos; o IBS/CBS cobrado gera crédito conforme o tratamento (crédito amplo, "
        "uso e consumo pessoal sem crédito, regimes específicos).",
        "Outras receitas e vendas: preço ao cliente mantido; volume e estrutura de despesas do ano-base constantes.",
        f"IR e CSLL: contábil de {a0}; nos demais anos, {pp(cfg.gerais_num('aliquota_ir_csll', 0.34), 0)} sobre a variação do resultado.",
        f"Vínculo das contas: {rv['contas']} contas de resultado, confiança média {pp(rv['confianca_media'], 0)} ponderada pelo valor; "
        f"{rv['a_revisar']} ainda a revisar ({pp(rv['pct_a_revisar'])} do valor) e {rv['revisadas']} revisadas manualmente.",
        "Alíquotas: cronograma da transição da LC 214/2025 (teste em 2026, CBS em 2027, IBS gradual de 2029 a 2032 e regime pleno em 2033).",
    ]
    d.tb(s, 0.6, 1.8, 12.1, 5.0, [[("•  ", {"color": GOLD, "bold": True}), (t_, {})] for t_ in itens], size=14)
    d.encerramento()
    destino.parent.mkdir(parents=True, exist_ok=True)
    d.prs.save(str(destino))
    return destino
