"""Relatório da simulação em Excel (um arquivo, uma aba por visão), gerado a partir do banco do projeto."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter

from . import banco
from .config import Configuracao
from .exportacao import tabela

NAVY, GOLD = "#002366", "#E59A19"   # identidade visual BMS
DIMENSOES = [("grupo", "Por grupo", "Grupo (cClassTrib)"), ("capitulo", "Por tipo mercadológico", "Tipo mercadológico (cap. NCM)"),
             ("uf", "Por UF", "UF"), ("periodo", "Por mês", "Período"), ("categoria_is", "Imposto Seletivo", "Categoria do IS"),
             ("item", "Por item", "Código do Item")]
COLUNAS_ANO = [("receita_bruta", "Receita bruta"), ("receita_liquida", "Receita líquida"), ("cmv", "CMV"), ("lucro_bruto", "Lucro bruto"),
               ("margem_bruta", "Margem bruta"), ("tributo_recolher", "Tributo a recolher"), ("imposto_seletivo", "Imposto Seletivo"),
               ("carga_com_is", "Carga c/ IS (% receita)"), ("variacao_lucro_vs_base", "Variação do lucro vs ano-base"),
               ("variacao_teorica_preco", "Variação de preço p/ manter o lucro")]
COLUNAS_BENEFICIOS = {"item": "Código do Item", "descricao": "Descrição", "ncm": "NCM", "faturamento": "Faturamento",
                      "descricao_situacao": "Situação", "mensagem": "O que revisar", "cclasstrib_informado": "cClassTrib do cadastro",
                      "cclasstrib_regra": "cClassTrib previsto p/ NCM", "cclasstrib_final": "cClassTrib simulado", "grupo": "Grupo",
                      "reducao_final": "Redução", "anexo": "Anexo", "artigo_lc214": "Artigo LC 214", "categoria_is": "Categoria do IS",
                      "aliquota_is": "Alíquota IS", "cst": "CST", "base_legal": "Base legal informada", "revisao": "Revisão do usuário"}
PERCENTUAIS = ("Margem", "Carga", "Variação de preço", "Redução", "Alíquota", "% ", "CBS", "IBS", "Fator ICMS")


def _por_dimensao(con, dim: str, rotulo: str) -> pd.DataFrame:
    d = banco.ler(con, "SELECT chave, descricao, ano, receita_bruta, lucro_bruto, margem_bruta, carga_com_is FROM resultado_agregado WHERE dimensao=?", (dim,))
    if d.empty:
        return d
    a0, a1 = int(d["ano"].min()), int(d["ano"].max())
    lb = d.pivot_table(index="chave", columns="ano", values="lucro_bruto", aggfunc="sum")
    base, fim = d[d["ano"] == a0].set_index("chave"), d[d["ano"] == a1].set_index("chave")
    out = pd.DataFrame({rotulo: lb.index, "Descrição": base["descricao"].reindex(lb.index).fillna("").values,
                        f"Receita bruta {a0}": base["receita_bruta"].reindex(lb.index).values})
    for ano in lb.columns:
        out[f"Lucro bruto {ano}"] = lb[ano].values
    out[f"Margem {a0}"] = base["margem_bruta"].reindex(lb.index).values
    out[f"Margem {a1}"] = fim["margem_bruta"].reindex(lb.index).values
    out[f"Carga c/ IS {a0}"] = base["carga_com_is"].reindex(lb.index).values
    out[f"Carga c/ IS {a1}"] = fim["carga_com_is"].reindex(lb.index).values
    out[f"Variação do lucro {a1} x {a0}"] = (lb[a1] - lb[a0]).values
    if not out["Descrição"].astype(bool).any():
        out = out.drop(columns="Descrição")
    if dim == "item" and banco.existe(con, "beneficios"):   # identificação do item: NCM, tipo mercadológico, enquadramento e IS
        ben = banco.ler(con, "SELECT item, ncm, capitulo, cclasstrib_final, grupo, categoria_is FROM beneficios").drop_duplicates("item").set_index("item")
        ident = pd.DataFrame({"NCM": ben["ncm"], "Tipo mercadológico (cap. NCM)": ben["capitulo"], "cClassTrib": ben["cclasstrib_final"],
                              "Grupo": ben["grupo"], "Categoria do IS": ben["categoria_is"]}).reindex(out[rotulo].values)
        for k, c in enumerate(ident.columns):
            out.insert(2 + k, c, ident[c].fillna("").values)
    return out.sort_values(rotulo) if dim == "periodo" else out.sort_values(f"Receita bruta {a0}", ascending=False)


def _escreve(wb, ws, df: pd.DataFrame, lin: int, fmt: dict, titulo: str = "") -> int:
    """Tabela com cabeçalho, formatos por coluna (R$ / % / texto), filtro e painel congelado. Devolve a próxima linha livre."""
    if titulo:
        ws.write(lin, 0, titulo, fmt["sec"]); lin += 1
    for j, c in enumerate(df.columns):
        ws.write(lin, j, str(c), fmt["hd"])
        pct = str(c).startswith(PERCENTUAIS)
        num = pd.api.types.is_numeric_dtype(df[c])
        larg = df[c].astype(object).where(df[c].notna(), "").astype(str).str.len().quantile(0.9) if len(df) else 0
        larg = 0 if pd.isna(larg) else int(larg)   # coluna toda vazia (ex.: cst sem Cadastro) dá NaN
        ws.set_column(j, j, 14 if num else min(48, max(12, larg + 2, len(str(c)) + 2)),
                      fmt["pct"] if pct else (fmt["rs"] if num else None))
    vals = df.astype(object).where(df.notna(), None).to_numpy(dtype=object)   # NaN/NA/NaT -> célula vazia
    for i, row in enumerate(vals, start=lin + 1):
        ws.write_row(i, 0, row)
    ws.autofilter(lin, 0, lin + len(df), len(df.columns) - 1)
    return lin + len(df) + 2


def gerar_excel(con, destino: str | Path, cfg: Configuracao | None = None, cliente: str = "", politica: str = "") -> Path:
    cfg = cfg or Configuracao(); destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    fmt = dict(tit=wb.add_format({"bold": True, "font_size": 15, "font_color": NAVY}),
               sub=wb.add_format({"italic": True, "font_color": "#667085"}),
               sec=wb.add_format({"bold": True, "font_size": 11, "font_color": NAVY}),
               hd=wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter"}),
               rs=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"}), pct=wb.add_format({"num_format": "0.0%;[Red]-0.0%"}),
               lin=wb.add_format({"bold": True, "bg_color": "#F2F4F7"}))

    # ---- Resumo: indicadores por ano + gráficos
    tot = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano")
    ws = wb.add_worksheet("Resumo")
    ws.write(0, 0, "Simulação da Reforma Tributária do Consumo – IBS/CBS e Imposto Seletivo", fmt["tit"])
    ws.write(1, 0, f"{cliente}   ·   política de cClassTrib: {politica}   ·   BMS Consultoria Tributária".strip(" ·"), fmt["sub"])
    ws.set_column(0, 0, 40)
    ws.write(3, 0, "Indicador", fmt["hd"])
    for j, ano in enumerate(tot["ano"], 1):
        ws.write(3, j, int(ano), fmt["hd"]); ws.set_column(j, j, 16)
    for i, (col, rot) in enumerate(COLUNAS_ANO, 4):
        ws.write(i, 0, rot, fmt["lin"])
        f = fmt["pct"] if col in ("margem_bruta", "carga_com_is", "variacao_teorica_preco") else fmt["rs"]
        for j, v in enumerate(tot[col], 1):
            ws.write(i, j, None if pd.isna(v) else float(v), f)
    n = len(tot)
    if n:
        linha_de = {c: 4 + i for i, (c, _) in enumerate(COLUNAS_ANO)}
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Lucro bruto", "categories": ["Resumo", 3, 1, 3, n], "values": ["Resumo", linha_de["lucro_bruto"], 1, linha_de["lucro_bruto"], n],
                       "fill": {"color": NAVY}})
        ch.add_series({"name": "Tributo a recolher", "categories": ["Resumo", 3, 1, 3, n],
                       "values": ["Resumo", linha_de["tributo_recolher"], 1, linha_de["tributo_recolher"], n], "fill": {"color": GOLD}})
        ln = wb.add_chart({"type": "line"})
        ln.add_series({"name": "Margem bruta", "categories": ["Resumo", 3, 1, 3, n], "values": ["Resumo", linha_de["margem_bruta"], 1, linha_de["margem_bruta"], n],
                       "y2_axis": True, "line": {"color": "#B42318", "width": 2.25}, "marker": {"type": "circle"}})
        ch.combine(ln)
        ch.set_title({"name": "Lucro bruto, tributo e margem por ano"}); ch.set_legend({"position": "bottom"})
        ch.set_y_axis({"num_format": "#,##0"}); ln.set_y2_axis({"num_format": "0%"})
        ch.set_size({"width": 900, "height": 380})
        ws.insert_chart(4 + len(COLUNAS_ANO) + 2, 0, ch)

    # ---- DRE
    dre = tabela(con, "dre")
    ws = wb.add_worksheet("DRE")
    ws.write(0, 0, "DRE, composição do CMV e apuração fiscal", fmt["tit"])
    lin = 2
    for j, c in enumerate(dre.columns):
        ws.write(lin, j, c, fmt["hd"]); ws.set_column(j, j, 52 if j == 0 else 16)
    for i, row in enumerate(dre.itertuples(index=False), lin + 1):
        rot = row[0]
        secao = all(pd.isna(v) for v in row[1:])
        ws.write(i, 0, rot, fmt["sec"] if secao else None)
        for j, v in enumerate(row[1:], 1):
            if not pd.isna(v):
                ws.write(i, j, float(v), fmt["pct"] if "%" in rot else fmt["rs"])
    ws.freeze_panes(lin + 1, 1)

    # ---- visões por dimensão
    for dim, aba, rot in DIMENSOES:
        df = _por_dimensao(con, dim, rot)
        if df.empty:
            continue
        ws = wb.add_worksheet(aba)
        _escreve(wb, ws, df.head(1_048_000), 0, fmt)
        ws.freeze_panes(1, 1)

    # ---- benefícios
    if banco.existe(con, "beneficios"):
        ben = banco.ler(con, "SELECT * FROM beneficios ORDER BY situacao, faturamento DESC")
        res = (ben.groupby("descricao_situacao", dropna=False).agg(Itens=("item", "count"), Faturamento=("faturamento", "sum"))
               .reset_index().rename(columns={"descricao_situacao": "Situação"}).sort_values("Faturamento", ascending=False))
        res["% do faturamento"] = res["Faturamento"] / max(ben["faturamento"].sum(), 1e-9)
        ws = wb.add_worksheet("Benefícios")
        ws.write(0, 0, "Enquadramento nos Anexos da LC 214/2025", fmt["tit"])
        lin = _escreve(wb, ws, res, 2, fmt, "Resumo por situação")
        _escreve(wb, ws, ben[[c for c in COLUNAS_BENEFICIOS if c in ben.columns]].rename(columns=COLUNAS_BENEFICIOS), lin, fmt, "Itens")
        ws.freeze_panes(lin + 2, 2)

    # ---- cobertura de custo e premissas
    if banco.existe(con, "resumo_custo"):
        cus = banco.ler(con, "SELECT status_custo AS 'Origem do custo', linhas AS 'Linhas de venda', receita_bruta AS 'Receita bruta' FROM resumo_custo ORDER BY receita_bruta DESC")
        cus["% da receita"] = cus["Receita bruta"] / max(cus["Receita bruta"].sum(), 1e-9)
        ws = wb.add_worksheet("Cobertura de custo")
        _escreve(wb, ws, cus, 0, fmt)
    par = cfg.parametros_anos().rename(columns={"ano": "Ano", "cbs": "CBS", "ibs": "IBS", "fator_icms": "Fator ICMS", "pis_cofins_vigente": "PIS/COFINS vigente",
                                                "ipi_vigente": "IPI vigente", "teste_compensavel": "Teste compensável", "is_vigente": "IS vigente",
                                                "observacao": "Observação"})
    ws = wb.add_worksheet("Premissas")
    ws.write(0, 0, "Cronograma da transição usado na simulação (config/parametros_anos.csv)", fmt["tit"])
    _escreve(wb, ws, par, 2, fmt)
    wb.close()
    return destino

