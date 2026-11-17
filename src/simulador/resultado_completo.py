"""Módulo 2 – Excel do resultado completo (DRE até o lucro líquido) e da fase de vínculo das contas da ECD (revisão manual)."""
from __future__ import annotations

from pathlib import Path

import pandas as pd
import xlsxwriter

from . import banco
from .config import Configuracao
from .despesas import (A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, calcular, dre_completa, multiplicadores, resultado_modulo1,
                       resumo_vinculo, salvar_revisao, tratamentos, vinculo)

NAVY, GOLD = "#002366", "#E59A19"
ABA_VINCULO = "Vínculo de contas"
COL_TRAT_REV, COL_GRUPO_REV = "Tratamento revisado", "Grupo DRE revisado"


def _fmt(wb):
    return dict(tit=wb.add_format({"bold": True, "font_size": 15, "font_color": NAVY}),
                sub=wb.add_format({"italic": True, "font_color": "#667085", "text_wrap": False}),
                hd=wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter"}),
                rs=wb.add_format({"num_format": "#,##0;[Red]-#,##0"}), rs2=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"}),
                pct=wb.add_format({"num_format": "0.0%;[Red]-0.0%"}), mult=wb.add_format({"num_format": "0.0000"}),
                sub_rs=wb.add_format({"num_format": "#,##0;[Red]-#,##0", "bold": True, "bg_color": "#E8EDF7", "top": 1}),
                sub_tx=wb.add_format({"bold": True, "bg_color": "#E8EDF7", "top": 1, "font_color": NAVY}),
                memo=wb.add_format({"num_format": "#,##0;[Red]-#,##0", "italic": True, "font_color": "#667085"}),
                memo_tx=wb.add_format({"italic": True, "font_color": "#667085"}),
                var=wb.add_format({"num_format": "+#,##0;[Red]-#,##0;0", "bold": True, "font_color": NAVY}),
                txt=wb.add_format({"text_wrap": True, "valign": "top"}), rev=wb.add_format({"bg_color": "#FDEBD0"}),
                edit=wb.add_format({"bg_color": "#FFF8E1", "border": 1, "border_color": GOLD}))


def _tabela(ws, df: pd.DataFrame, lin: int, fmt: dict, formatos: dict | None = None, larguras: dict | None = None) -> int:
    formatos = formatos or {}
    for j, c in enumerate(df.columns):
        ws.write(lin, j, c, fmt["hd"])
        if larguras and c in larguras:
            ws.set_column(j, j, larguras[c])
    for i, row in enumerate(df.itertuples(index=False), lin + 1):
        for j, v in enumerate(row):
            c = df.columns[j]
            if v is None or (isinstance(v, float) and pd.isna(v)):
                ws.write_blank(i, j, None)
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.write_number(i, j, float(v), fmt[formatos.get(c, "rs")])
            else:
                ws.write(i, j, str(v))
    return lin + len(df) + 2


def montar(pasta: Path | str, cfg: Configuracao | None = None, cl: pd.DataFrame | None = None) -> dict:
    """Vínculo + operação (módulo 1) → cálculo por conta e DRE completa. Usado pelo Excel e pela aba Resultado do painel."""
    cfg = cfg or Configuracao(); pasta = Path(pasta)
    cl = vinculo(pasta, cfg) if cl is None else cl
    if cl.empty:
        raise ValueError("o projeto não tem o balancete contábil (ECD) importado – use “Balancete contábil (ECD)…” no painel")
    if not (pasta / "simulador.db").exists():
        raise ValueError("processe o projeto no módulo 1 antes: o resultado completo parte das vendas e compras")
    con = banco.conectar(pasta / "simulador.db", base=False)
    try:
        m1 = resultado_modulo1(con)
    finally:
        con.close()
    anos = [int(a) for a in m1.index]
    calc = calcular(cl, cfg, anos)
    return dict(cl=cl, m1=m1, anos=anos, calc=calc, dre=dre_completa(cl, calc, m1, cfg))


def contas_a_identificar(cl: pd.DataFrame) -> pd.DataFrame:
    """Contas marcadas como “a identificar” (o cliente indica do que se tratam) e as de compensação (fora do resultado)."""
    m = (cl["tratamento"] == A_IDENTIFICAR) | (cl["tipo"] == "fora")
    v = cl[m].copy()
    v["ordem"] = (v["tratamento"] != A_IDENTIFICAR).astype(int)
    return v.sort_values(["ordem", "valor"], key=lambda s: s if s.name == "ordem" else -s.abs()).drop(columns="ordem")


def gerar(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "") -> dict:
    cfg = cfg or Configuracao(); pasta = Path(pasta); destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    r_ = montar(pasta, cfg)
    cl, m1, anos, calc, dre = r_["cl"], r_["m1"], r_["anos"], r_["calc"], r_["dre"]
    a0 = anos[0]
    trat = tratamentos(cfg)
    rv = resumo_vinculo(cl)

    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    fmt = _fmt(wb)

    # ---- DRE completa
    ws = wb.add_worksheet("DRE completa")
    ws.write(0, 0, f"Resultado completo com a reforma tributária – DRE {a0} a {anos[-1]}", fmt["tit"])
    ws.write(1, 0, f"{cliente}   ·   módulo 2: despesas e outras receitas da ECD {a0} + operação (módulo 1)   ·   BMS Consultoria Tributária".strip(" ·"), fmt["sub"])
    ws.write(2, 0, "Premissas: alíquotas do cronograma da transição; nas despesas, o fornecedor mantém o preço líquido de tributos; nas outras "
                   "receitas e nas vendas, o preço ao cliente é mantido; volume e estrutura de despesas do ano-base constantes. Valores em R$.", fmt["sub"])
    ws.set_column(0, 0, 78); ws.set_column(1, len(anos), 15)
    lin = 4
    ws.write(lin, 0, "Linha", fmt["hd"])
    for j, a in enumerate(anos, 1):
        ws.write(lin, j, a, fmt["hd"])
    i_ll = None
    for _, r in dre.iterrows():
        lin += 1
        st = r["tipo"]
        ws.write(lin, 0, ("    " * max(int(r["nivel"]) - 1, 0)) + r["linha"],
                 fmt["sub_tx"] if st == "subtotal" else (fmt["memo_tx"] if st == "memoria" else None))
        f_ = {"subtotal": "sub_rs", "pct": "pct", "memoria": "memo", "variacao": "var"}.get(st, "rs")
        for j, a in enumerate(anos, 1):
            v = r[str(a)]
            ws.write_number(lin, j, float(v), fmt[f_]) if pd.notna(v) else ws.write_blank(lin, j, None, fmt[f_])
        if r["linha"] == "(=) Lucro líquido":
            i_ll = lin
        if r["linha"].startswith("Margem líquida"):
            lin += 1                                             # linha em branco antes das variações
    ws.freeze_panes(5, 1)
    # gráfico: lucro líquido por ano
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "Lucro líquido", "categories": ["DRE completa", 4, 1, 4, len(anos)], "values": ["DRE completa", i_ll, 1, i_ll, len(anos)],
                   "fill": {"color": NAVY}, "data_labels": {"value": True, "num_format": '#,##0,,"mi"'}})
    ch.set_title({"name": "Lucro líquido por ano (R$)"}); ch.set_legend({"none": True}); ch.set_y_axis({"num_format": '#,##0,,"mi"'})
    ch.set_size({"width": 900, "height": 320})
    ws.insert_chart(lin + 3, 0, ch)

    # ---- contas a identificar (para o cliente indicar do que se trata)
    ai = contas_a_identificar(cl)
    ws = wb.add_worksheet("Contas a identificar")
    ws.write(0, 0, "Contas a identificar – pedimos que indiquem do que se trata cada conta", fmt["tit"])
    ws.write(1, 0, f"{len(ai)} conta(s). “A identificar”: mantidas no resultado pelo valor contábil de {a0}, sem efeito de IBS/CBS, até a "
                   "indicação. “Compensação”: fora do resultado. Preencha a coluna amarela.", fmt["sub"])
    tab = pd.DataFrame({"Conta": ai["conta"], "Descrição": ai["descricao"], "Contas superiores": ai["superiores"], "Meses": ai["meses"],
                        f"Valor {a0} (resultado)": ai["valor"],
                        "Situação": ai["tratamento"].map(lambda x: "A identificar" if x == A_IDENTIFICAR else "Compensação (fora do resultado)"),
                        "Do que se trata? (cliente)": ""})
    _tabela(ws, tab, 3, fmt, {"Meses": "mult"}, {"Conta": 13, "Descrição": 42, "Contas superiores": 56, "Meses": 7,
                                                 f"Valor {a0} (resultado)": 17, "Situação": 30, "Do que se trata? (cliente)": 60})
    ws.set_column(3, 3, 7, wb.add_format({"num_format": "0"}))
    for i in range(len(tab)):
        ws.write_blank(4 + i, len(tab.columns) - 1, None, fmt["edit"])
    if len(tab):
        ws.autofilter(3, 0, 3 + len(tab), len(tab.columns) - 1)
    ws.freeze_panes(4, 2)

    # ---- efeito por grupo (variação frente ao ano-base)
    ws = wb.add_worksheet("Efeito por grupo")
    ws.write(0, 0, f"Efeito da reforma nas despesas e outras receitas – variação frente a {a0} (R$; positivo melhora o resultado)", fmt["tit"])
    ef = calc[~calc["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].pivot_table(index="grupo_dre", columns="ano", values="efeito", aggfunc="sum").reindex(columns=anos).fillna(0.0)
    base = cl[~cl["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].groupby("grupo_dre")["valor"].sum()
    ordem = [g for g in ORDEM_GRUPOS if g in ef.index] + [g for g in ef.index if g not in ORDEM_GRUPOS]
    ef = ef.loc[ordem]
    t_ = pd.DataFrame({"Grupo": ordem, f"Valor contábil {a0}": [float(base.get(g, 0)) for g in ordem]})
    for a in anos[1:]:
        t_[f"Efeito {a}"] = ef[a].values
    t_.loc[len(t_)] = ["Total"] + t_.iloc[:, 1:].sum().tolist()
    _tabela(ws, t_, 2, fmt, larguras={"Grupo": 34, **{c: 15 for c in t_.columns[1:]}})
    tt = calc[~calc["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].pivot_table(index="tratamento", columns="ano", values="efeito", aggfunc="sum").reindex(columns=anos).fillna(0.0)
    bt = cl[~cl["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].groupby("tratamento")["valor"].sum()
    t2 = pd.DataFrame({"Tratamento": tt.index, "Descrição": [trat.loc[x, "descricao"] for x in tt.index], f"Valor contábil {a0}": [float(bt.get(x, 0)) for x in tt.index]})
    for a in anos[1:]:
        t2[f"Efeito {a}"] = tt[a].values
    t2 = t2.reindex(t2[f"Efeito {anos[-1]}"].abs().sort_values(ascending=False).index)
    lin2 = len(t_) + 5
    ws.write(lin2 - 1, 0, "Por tratamento", fmt["tit"])
    _tabela(ws, t2, lin2, fmt, larguras={"Descrição": 60})
    ws.freeze_panes(3, 1)

    # ---- vínculo de contas (fase intermediária: revisão manual)
    ws = wb.add_worksheet(ABA_VINCULO)
    ws.write(0, 0, "Vínculo das contas de resultado da ECD ao tratamento de IBS/CBS – revisão manual", fmt["tit"])
    lim = cfg.gerais_num("confianca_minima_despesas", 0.7)
    ws.write(1, 0, f"{rv['contas']} contas · {rv['a_revisar']} a revisar (confiança abaixo de {lim:.0%}: {rv['pct_a_revisar']:.1%} do valor) · confiança média "
                   f"ponderada pelo valor {rv['confianca_media']:.0%}. Para corrigir: preencha “{COL_TRAT_REV}” (e, se quiser, “{COL_GRUPO_REV}”) e importe "
                   "esta planilha no painel (aba Resultado completo › Importar revisão).", fmt["sub"])
    v = cl.copy()
    v["ordem_rev"] = (~v["revisar"]).astype(int)
    v = v.sort_values(["ordem_rev", "valor"], key=lambda s: s if s.name == "ordem_rev" else -s.abs())
    tab = pd.DataFrame({"Conta": v["conta"], "Descrição": v["descricao"], "Contas superiores": v["superiores"], "Meses": v["meses"],
                        f"Valor {a0} (resultado)": v["valor"], "Tratamento": v["tratamento"], "Grupo DRE": v["grupo_dre"],
                        "Confiança": v["confianca"], "Revisar": v["revisar"].map({True: "Sim", False: ""}), "Regra": v["regra"],
                        "Observação": v["observacao"], "Origem": v["origem"], COL_TRAT_REV: "", COL_GRUPO_REV: ""})
    lin = 3
    _tabela(ws, tab, lin, fmt, {"Confiança": "pct", "Meses": "mult"},
            {"Conta": 13, "Descrição": 38, "Contas superiores": 46, "Meses": 7, f"Valor {a0} (resultado)": 16, "Tratamento": 22, "Grupo DRE": 26,
             "Confiança": 10, "Revisar": 8, "Regra": 34, "Observação": 50, "Origem": 13, COL_TRAT_REV: 22, COL_GRUPO_REV: 26})
    ws.set_column(3, 3, 7, wb.add_format({"num_format": "0"}))
    n = len(tab)
    jt, jg = list(tab.columns).index(COL_TRAT_REV), list(tab.columns).index(COL_GRUPO_REV)
    ws.conditional_format(lin + 1, 0, lin + n, len(tab.columns) - 3, {"type": "formula", "criteria": f'=$I{lin + 2}="Sim"', "format": fmt["rev"]})
    ls = wb.add_worksheet("Listas"); ls.hide()
    for i, t__ in enumerate(trat.index):
        ls.write(i, 0, t__)
    grupos = ORDEM_GRUPOS + [GRUPO_OPERACAO, GRUPO_IR, GRUPO_FORA]
    for i, g in enumerate(grupos):
        ls.write(i, 1, g)
    ws.data_validation(lin + 1, jt, lin + n, jt, {"validate": "list", "source": f"=Listas!$A$1:$A${len(trat)}"})
    ws.data_validation(lin + 1, jg, lin + n, jg, {"validate": "list", "source": f"=Listas!$B$1:$B${len(grupos)}"})
    for i in range(n):
        ws.write_blank(lin + 1 + i, jt, None, fmt["edit"]); ws.write_blank(lin + 1 + i, jg, None, fmt["edit"])
    ws.autofilter(lin, 0, lin + n, len(tab.columns) - 1)
    ws.freeze_panes(lin + 1, 2)

    # ---- por conta e ano
    ws = wb.add_worksheet("Por conta e ano")
    ws.write(0, 0, f"Valor de cada conta por ano (valor contábil de {a0} × multiplicador do tratamento) – positivo = receita; negativo = despesa", fmt["tit"])
    pv = calc.pivot_table(index="conta", columns="ano", values="valor_ano", aggfunc="sum").reindex(columns=anos)
    pc = calc.pivot_table(index="conta", columns="ano", values="cbs_ibs_credito", aggfunc="sum").reindex(columns=anos)
    w = cl.set_index("conta")
    w = w[~w["tipo"].isin(["operacao", "fora"])]
    tab = pd.DataFrame({"Conta": w.index, "Descrição": w["descricao"].values, "Tratamento": w["tratamento"].values, "Grupo DRE": w["grupo_dre"].values})
    for a in anos:
        tab[f"{a}"] = pv.reindex(w.index)[a].values
    a_cmp = [a for a in (int(cfg.gerais_num("ano_comparacao", 2027)), anos[-1]) if a in anos]
    for a in dict.fromkeys(a_cmp):
        tab[f"Efeito {a}"] = tab[f"{a}"] - tab[f"{a0}"]
        tab[f"Crédito CBS/IBS {a}"] = pc.reindex(w.index)[a].values
    _tabela(ws, tab, 2, fmt, larguras={"Conta": 13, "Descrição": 40, "Tratamento": 22, "Grupo DRE": 26})
    ws.autofilter(2, 0, 2 + len(tab), len(tab.columns) - 1)
    ws.freeze_panes(3, 2)

    # ---- premissas e multiplicadores
    ws = wb.add_worksheet("Premissas")
    ws.write(0, 0, "Tratamentos (config/despesas_tratamentos.csv) e multiplicador por ano: valor do ano = valor contábil × multiplicador", fmt["tit"])
    formulas = [
        "Despesa: G0 = 1 ÷ (1 − 9,25% × crédito de PIS/COFINS atual) – valor bruto pago por R$ 1 de despesa contábil.",
        "Preço líquido do fornecedor (mantido): B = G0 × (1 − PIS/COFINS embutido − ISS/ICMS embutido).",
        "No ano: V = B ÷ (1 − PIS/COFINS embutido × PIS/COFINS vigente − ISS/ICMS embutido × fator do ICMS); CBS/IBS = k × V × (1 − ISS/ICMS × fator), "
        "com k = (CBS + IBS do ano) × (1 − redução); no ano de teste compensável (2026), k = 0.",
        "Despesa no ano = V + CBS/IBS × (1 − creditável) − 9,25% × crédito atual × PIS/COFINS vigente × V. Crédito de CBS/IBS = creditável × CBS/IBS.",
        "Outras receitas (preço ao cliente mantido): V = 1 ÷ (1 + k × (1 − ISS × fator)); líquido = V × (1 − PIS/COFINS × vigente − ISS × fator); "
        "multiplicador = 1 + líquido do ano − líquido do ano-base (1 − PIS/COFINS − ISS). Os tributos da receita seguem nas contas próprias.",
        "ICMS não recuperável: × fator do ICMS do ano (some em 2033). Sem efeito: × 1. Operação (vendas, deduções, CMV): variação do módulo 1.",
        f"Lucro bruto = contábil de {a0} + variação do lucro bruto do módulo 1 + extrapolação proporcional para as vendas sem custo (parâmetro "
        "extrapolar_cobertura_resultado). IR/CSLL = contábil − alíquota (aliquota_ir_csll) × variação do resultado antes do IR/CSLL.",
    ]
    for i, f_ in enumerate(formulas):
        ws.write(2 + i, 0, f_)
    m = multiplicadores(cfg, anos).pivot(index="tratamento", columns="ano", values="multiplicador").reindex(columns=anos)
    pr = trat.reset_index()[["tratamento", "tipo", "grupo_padrao", "creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "reducao",
                             "descricao", "base_legal"]].rename(columns={
        "tratamento": "Tratamento", "tipo": "Tipo", "grupo_padrao": "Grupo padrão", "creditavel": "Creditável (CBS/IBS)",
        "credito_pc_atual": "Crédito PIS/COFINS hoje", "pc_embutido": "PIS/COFINS embutido", "iss_icms_embutido": "ISS/ICMS embutido",
        "reducao": "Redução de alíquota", "descricao": "Descrição", "base_legal": "Base legal"})
    for a in anos:
        pr[f"Mult. {a}"] = m.reindex(pr["Tratamento"])[a].values
    fm = {c: "pct" for c in ("Creditável (CBS/IBS)", "Crédito PIS/COFINS hoje", "PIS/COFINS embutido", "ISS/ICMS embutido", "Redução de alíquota")}
    fm.update({f"Mult. {a}": "mult" for a in anos})
    _tabela(ws, pr, 3 + len(formulas), fmt, fm, {"Tratamento": 24, "Descrição": 60, "Base legal": 40, "Grupo padrão": 26})
    wb.close()
    return dict(destino=str(destino), **rv, a_identificar=int((cl["tratamento"] == A_IDENTIFICAR).sum()), lucro_liquido={a: float(dre.loc[dre["linha"] == "(=) Lucro líquido", str(a)].iloc[0]) for a in anos})


def importar_revisao(pasta: Path | str, arquivo: Path | str) -> dict:
    """Lê a aba “Vínculo de contas” revisada (colunas Tratamento revisado / Grupo DRE revisado) e grava a revisão manual."""
    df = pd.read_excel(arquivo, sheet_name=ABA_VINCULO, header=None, dtype=object)
    cab = next(i for i in range(min(len(df), 20)) if "Conta" in [str(x).strip() for x in df.iloc[i].tolist()])
    df.columns = [str(x).strip() for x in df.iloc[cab]]
    df = df.iloc[cab + 1:]
    if COL_TRAT_REV not in df.columns:
        raise ValueError(f"coluna “{COL_TRAT_REV}” não encontrada na aba “{ABA_VINCULO}”")
    validos = set(tratamentos().index)
    itens, invalidos = {}, []
    for _, r in df.iterrows():
        t_ = str(r.get(COL_TRAT_REV) or "").strip()
        g_ = str(r.get(COL_GRUPO_REV) or "").strip() if COL_GRUPO_REV in df.columns else ""
        t_ = "" if t_.lower() == "nan" else t_
        g_ = "" if g_.lower() == "nan" else g_
        if not t_:
            continue
        conta = str(r["Conta"]).strip().replace(".0", "")
        if t_ not in validos:
            invalidos.append(f"{conta}: {t_}")
            continue
        itens[conta] = (t_, g_)
    salvar_revisao(pasta, itens)
    return dict(revisadas=len(itens), invalidos=invalidos)
