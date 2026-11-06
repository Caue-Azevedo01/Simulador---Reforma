"""Relatório da simulação em Excel (um arquivo, uma aba por visão), gerado a partir do banco do projeto."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter

from . import banco
from .analises import DISCLAIMER_ELASTICIDADE, EFEITOS, ano_comparacao, ponte_margem, separa_categoria, share_categorias
from .config import Configuracao
from .exportacao import tabela

NAVY, GOLD = "#002366", "#E59A19"   # identidade visual BMS
DIMENSOES = [("grupo", "Por grupo", "Grupo (cClassTrib)"), ("capitulo", "Por tipo mercadológico", "Tipo mercadológico (cap. NCM)"),
             ("uf", "Por UF", "UF"), ("periodo", "Por mês", "Período"), ("categoria_is", "Imposto Seletivo", "Categoria do IS"),
             ("item", "Por item", "Código do Item")]
COLUNAS_ANO = [("receita_bruta", "Receita bruta"), ("receita_liquida", "Receita líquida"), ("cmv", "CMV"), ("lucro_bruto", "Lucro bruto"),
               ("margem_bruta", "Margem bruta"), ("tributo_recolher", "Tributo a recolher"), ("imposto_seletivo", "Imposto Seletivo"),
               ("is_importado", "IS – adicional dos importados (fator 1,45)"),
               ("carga_com_is", "Carga c/ IS (% receita)"), ("variacao_lucro_vs_base", "Variação do lucro vs ano-base"),
               ("variacao_teorica_preco", "Variação de preço p/ manter o lucro"),
               ("variacao_preco_margem", "Variação de preço p/ manter a margem")]
COLUNAS_BENEFICIOS = {"item": "Código do Item", "descricao": "Descrição", "ncm": "NCM", "faturamento": "Faturamento",
                      "descricao_situacao": "Situação", "mensagem": "O que revisar", "cclasstrib_informado": "cClassTrib do cadastro",
                      "cclasstrib_regra": "cClassTrib previsto p/ NCM", "cclasstrib_final": "cClassTrib simulado", "grupo": "Grupo",
                      "reducao_final": "Redução", "anexo": "Anexo", "artigo_lc214": "Artigo LC 214", "categoria_is": "Categoria do IS",
                      "aliquota_is": "Alíquota IS", "cst": "CST", "base_legal": "Base legal informada", "revisao": "Revisão do usuário"}
PERCENTUAIS = ("Margem", "Carga", "Variação de preço", "Redução", "Alíquota", "% ", "CBS", "IBS", "Fator ICMS", "Efeito", "Δ margem",
               "Parcela importada")


def _por_dimensao(con, dim: str, rotulo: str) -> pd.DataFrame:
    d = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao=?", (dim,))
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
    if "variacao_preco_margem" in d:      # quanto o preço precisa subir (ou pode cair) para manter a margem do ano-base, ano a ano
        vm = d.pivot_table(index="chave", columns="ano", values="variacao_preco_margem", aggfunc="first")
        for ano in [a for a in vm.columns if a > a0]:
            out[f"Variação de preço p/ manter a margem {ano}"] = vm[ano].reindex(lb.index).values
    if not out["Descrição"].astype(bool).any():
        out = out.drop(columns="Descrição")
    if dim == "item" and banco.existe(con, "beneficios"):   # identificação do item: NCM, tipo mercadológico, enquadramento e IS
        ben = banco.ler(con, "SELECT item, ncm, capitulo, cclasstrib_final, grupo, categoria_is FROM beneficios").drop_duplicates("item").set_index("item")
        ident = pd.DataFrame({"NCM": ben["ncm"], "Tipo mercadológico (cap. NCM)": ben["capitulo"], "cClassTrib": ben["cclasstrib_final"],
                              "Grupo": ben["grupo"], "Categoria do IS": ben["categoria_is"]}).reindex(out[rotulo].values)
        for k, c in enumerate(ident.columns):
            out.insert(2 + k, c, ident[c].fillna("").values)
    if dim == "categoria_is":            # IS e adicional dos importados (fator de ajuste 1,45 na parcela importada das compras)
        for ano in [a for a in sorted(d["ano"].unique()) if a > a0]:
            s = d[d["ano"] == ano].set_index("chave")
            if float(s["imposto_seletivo"].abs().sum()) > 0:
                out[f"Imposto Seletivo {ano}"] = s["imposto_seletivo"].reindex(lb.index).values
                if "is_importado" in s:
                    out[f"IS adicional importados {ano}"] = s["is_importado"].reindex(lb.index).values
    if dim == "item":
        out["Por que a margem é negativa"] = motivos_margem_negativa(con, d, out[rotulo].values, a0)
    return out.sort_values(rotulo) if dim == "periodo" else out.sort_values(f"Receita bruta {a0}", ascending=False)


def _rs(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def motivos_margem_negativa(con, agg_item: pd.DataFrame, itens, a0: int) -> np.ndarray:
    """Explicação, item a item, de lucro bruto negativo (no ano-base ou na projeção). Vazio quando o lucro é positivo em todos os anos.

    Ano-base: compara o preço médio de venda com o custo médio de compra por unidade (com os tributos da nota). Custo acima do preço
    indica, em geral, unidade diferente entre compra e venda (caixa × unidade, kg × un) ou custo de outro mês/da média da empresa.
    Custo abaixo do preço com lucro negativo: os tributos da venda (ICMS, PIS/COFINS) menos os créditos da compra consomem o spread.
    Projeção: o que muda em relação ao ano-base (IS sem crédito, CBS/IBS sobre o preço mantido maior que os tributos atuais).
    """
    v = banco.ler(con, """SELECT s.item, SUM(s.quantidade) AS q, SUM(s.receita_bruta) AS rb, SUM(s.icms) AS icms, SUM(s.pis_cofins) AS pc,
                                 SUM(c.cliq) AS cliq, SUM(c.ci) AS ci, SUM(c.ipi) AS ipi, SUM(c.pcnc) AS pcnc, SUM(c.cpc) AS cpc
                          FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id WHERE c.com_custo = 1 GROUP BY s.item""").set_index("item")
    st = banco.ler(con, """SELECT s.item, c.status_custo, SUM(s.receita_bruta) AS rb FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id
                           WHERE c.com_custo = 1 GROUP BY s.item, c.status_custo""")
    origem = st.sort_values("rb", ascending=False).drop_duplicates("item").set_index("item")["status_custo"] if len(st) else pd.Series(dtype=str)
    a = agg_item.set_index(["chave", "ano"])
    lbw = agg_item.pivot_table(index="chave", columns="ano", values="lucro_bruto", aggfunc="sum")
    com_neg = set(lbw.index[(lbw < -0.005).any(axis=1)])        # só esses itens precisam de explicação
    out = []
    for item in itens:
        if item not in com_neg or item not in v.index:
            out.append(""); continue
        lbs = {int(ano): float(x) for ano, x in lbw.loc[item].items() if pd.notna(x)}
        neg = [ano for ano, x in lbs.items() if x < -0.005]
        x = v.loc[item]
        q = float(x["q"] or 0)
        bruto = float(x["cliq"] + x["ci"] + x["ipi"] + x["pcnc"] + x["cpc"])        # compra com os tributos da nota
        orig = str(origem.get(item, ""))
        partes = []
        if a0 in neg:
            if q > 0 and bruto >= float(x["rb"]):
                pv, pc_ = float(x["rb"]) / q, bruto / q
                vezes = pc_ / pv if pv > 0 else 0
                txt = f"Custo médio de compra ({_rs(pc_)}/un) maior que o preço médio de venda ({_rs(pv)}/un)"
                if vezes >= 2.5:
                    txt += f": {vezes:.0f}× o preço – provável unidade diferente entre compra e venda (caixa/fardo × unidade, kg × un)"
                elif orig and "mês da venda" not in orig:
                    txt += " – o custo veio de outra referência (outro mês ou média da empresa)"
                else:
                    txt += " – venda abaixo do custo (promoção, item de atração, perda) ou diferença de embalagem entre compra e venda"
                txt += f". Origem do custo: {orig}." if orig else "."
                partes.append(txt + " Conferir a quantidade/unidade das notas de compra do item.")
            else:
                spread = float(x["rb"]) - bruto
                icms_l, pc_l = float(x["icms"] - x["ci"]), float(x["pc"] - x["cpc"])
                motivo = []
                if icms_l > 0:
                    motivo.append(f"ICMS da venda {_rs(float(x['icms']))} − crédito da compra {_rs(float(x['ci']))}")
                if pc_l > 0:
                    motivo.append(f"PIS/COFINS da venda {_rs(float(x['pc']))} − crédito {_rs(float(x['cpc']))}")
                if float(x["pcnc"]) > 0:
                    motivo.append(f"PIS/COFINS sem crédito no custo {_rs(float(x['pcnc']))}")
                txt = (f"Preço de venda maior que a compra (spread {_rs(spread)} no ano), mas os tributos consomem o spread: "
                       + "; ".join(motivo) if motivo else f"Spread de {_rs(spread)} no ano não cobre os tributos não recuperados")
                if float(x["ci"]) < 0.3 * float(x["icms"]) and float(x["icms"]) > 0:
                    txt += ". A compra quase não gera crédito de ICMS (ST, isenta ou de fornecedor do Simples) e a venda é tributada"
                partes.append(txt + f". Origem do custo: {orig}." if orig else txt + ".")
        proj = [ano for ano in neg if ano > a0]
        if proj and a0 not in neg:
            f = proj[0]
            r0, rf = a.loc[(item, a0)], a.loc[(item, f)]
            txt = f"Lucro positivo em {a0} ({_rs(lbs[a0])}), negativo a partir de {f} ({_rs(lbs[f])}) com o preço mantido"
            causas = []
            if float(rf["imposto_seletivo"]) > 0:
                causas.append(f"Imposto Seletivo de {_rs(float(rf['imposto_seletivo']))} entra no custo sem crédito")
            dv = float(rf["receita_liquida"] - r0["receita_liquida"])
            if dv < 0:
                causas.append(f"a receita líquida cai {_rs(-dv)} (CBS/IBS por fora sobre o mesmo preço)")
            dc = float(rf["cmv"] - r0["cmv"]) - float(rf["imposto_seletivo"])
            if dc > 0.005:
                causas.append(f"o CMV sobe {_rs(dc)}")
            partes.append(txt + (": " + "; ".join(causas) if causas else "") + ".")
        elif proj:
            partes.append(f"Também negativo na projeção ({', '.join(str(p) for p in proj[:3])}{'…' if len(proj) > 3 else ''}).")
        out.append(" ".join(partes))
    return np.array(out, dtype=object)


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
        f = fmt["pct"] if col in ("margem_bruta", "carga_com_is", "variacao_teorica_preco", "variacao_preco_margem") else fmt["rs"]
        for j, v in enumerate(tot[col] if col in tot else [None] * len(tot), 1):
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

    # ---- ponte da margem por categoria e tratamento (ano-base x ano de comparação)
    agg = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao IN ('total', 'capitulo', 'categoria_tratamento', 'grupo')")
    if len(agg):
        a0 = int(agg["ano"].min()); a1 = ano_comparacao(cfg, agg["ano"].unique())
        ws = wb.add_worksheet("Margem por categoria")
        ws.write(0, 0, f"Margem bruta {a0} x {a1} por categoria (capítulo da NCM) e tratamento tributário – efeitos em pontos percentuais "
                       "da receita bruta", fmt["tit"])
        ws.write(1, 0, "Preço ao consumidor mantido: a variação da margem é a soma dos efeitos. PIS/COFINS → CBS/IBS = troca de alíquota sobre a "
                       "venda (negativo = aumento de carga; positivo = redução). Tratamento: grupo do cClassTrib ou Imposto Seletivo.", fmt["sub"])

        def bloco(dim, chave_rot):
            df = ponte_margem(agg, dim, a0, a1)
            if df.empty:
                return df
            if dim == "categoria_tratamento":
                df = separa_categoria(df)
            cols = {"chave": chave_rot, "categoria": "Categoria (cap. NCM)", "tratamento": "Tratamento", "descricao": "Descrição",
                    "receita_bruta": f"Receita bruta {a0}", "margem_0": f"Margem {a0}"}
            cols.update({c + "_pp": f"Efeito {rot} (p.p.)" for c, rot in EFEITOS})
            cols.update({"margem_1": f"Margem {a1}", "variacao_margem_pp": "Δ margem (p.p.)", "direcao": "Troca de alíquota",
                         "lucro_bruto_0": f"Lucro bruto {a0}", "lucro_bruto_1": f"Lucro bruto {a1}", "variacao_lucro": f"Variação do lucro {a1} x {a0}"})
            cols.update({c: f"{rot} (R$)" for c, rot in EFEITOS})
            cols.update({"is_importado": f"IS adicional importados {a1}", "variacao_preco_margem": f"Variação de preço p/ manter a margem {a1}"})
            df = df[[c for c in cols if c in df.columns]].rename(columns=cols)
            if dim == "categoria_tratamento":
                df = df.drop(columns=[chave_rot])
            return df.sort_values(f"Receita bruta {a0}", ascending=False)

        lin = 3
        for dim, rot, titulo in (("total", "Empresa", "Empresa"), ("grupo", "Grupo (cClassTrib)", "Por grupo de cClassTrib"),
                                 ("capitulo", "Categoria (cap. NCM)", "Por categoria"),
                                 ("categoria_tratamento", "Chave", "Por categoria e tratamento (subcategoria)")):
            df = bloco(dim, rot)
            if len(df):
                lin = _escreve(wb, ws, df, lin, fmt, titulo)
        ws.freeze_panes(4, 1)

    # ---- share de vendas por categoria e disclaimer de elasticidade
    agg_c = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao IN ('capitulo', 'categoria_tratamento')")
    if len(agg_c):
        a0 = int(agg_c["ano"].min()); a1 = ano_comparacao(cfg, agg_c["ano"].unique())
        shc = share_categorias(agg_c, a0, a1)
        ws = wb.add_worksheet("Share e elasticidade")
        ws.write(0, 0, "Disclaimer: elasticidade não considerada – preço, volume e share de vendas por categoria estáticos", fmt["tit"])
        lin = 2
        for tit, txt in DISCLAIMER_ELASTICIDADE:
            ws.write(lin, 0, tit, fmt["sec"]); ws.write(lin, 1, txt.format(a0=a0)); lin += 1
        ws.set_column(0, 0, 36)
        df = shc.rename(columns={"chave": "Categoria (cap. NCM)", "descricao": "Descrição", "receita_bruta": f"Receita bruta {a0}",
                                 "linhas": "Linhas de venda", "share": "% Share de vendas", "share_acumulado": "% Share acumulado",
                                 "margem_0": f"Margem {a0}", "margem_1": f"Margem {a1}",
                                 "variacao_preco_margem": f"Variação de preço p/ manter a margem {a1}", "share_is": "% da receita no Imposto Seletivo"})
        df = df[["Categoria (cap. NCM)", "Descrição", f"Receita bruta {a0}", "Linhas de venda", "% Share de vendas", "% Share acumulado",
                 f"Margem {a0}", f"Margem {a1}", f"Variação de preço p/ manter a margem {a1}", "% da receita no Imposto Seletivo"]]
        _escreve(wb, ws, df, lin + 1, fmt, f"Share de vendas por categoria ({a0}) – mantido constante em todos os anos da projeção")
        ws.set_column(1, 1, 48)

    # ---- conciliação com o realizado (ano-base)
    if banco.existe(con, "conciliacao_base"):
        cc = banco.ler(con, "SELECT * FROM conciliacao_base ORDER BY ordem")
        fat = float(banco.ler(con, "SELECT fator_dre FROM base_info")["fator_dre"].iloc[0]) if banco.existe(con, "base_info") else 1.0
        for c in ("receita_bruta", "icms", "pis_cofins", "ipi", "receita_liquida", "cmv", "lucro_bruto"):
            cc[c] = cc[c] * fat
        cc = cc.drop(columns="ordem").rename(columns={"etapa": "Etapa", "detalhe": "Detalhe", "linhas": "Linhas de venda", "receita_bruta": "Receita bruta",
                                                      "icms": "ICMS", "pis_cofins": "PIS/COFINS", "ipi": "IPI", "receita_liquida": "Receita líquida",
                                                      "cmv": "CMV", "lucro_bruto": "Lucro bruto"})
        ws = wb.add_worksheet("Conciliação realizado")
        ws.write(0, 0, "Do realizado (notas de saída importadas) à base simulada e à DRE do ano-base", fmt["tit"])
        ws.write(1, 0, "Linhas que não são venda (transferências, devoluções de compra, remessas, cupom já registrado no ECF…) saem pela natureza do "
                       "CFOP (config/cfop_vendas.csv ou escolha no painel). CMV e lucro bruto só existem para as vendas com custo.", fmt["sub"])
        _escreve(wb, ws, cc, 3, fmt)
        ws.set_column(0, 0, 42); ws.set_column(1, 1, 60)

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
                                                "is_mes_inicio": "Mês de início do IS", "observacao": "Observação"})
    ws = wb.add_worksheet("Premissas")
    ws.write(0, 0, "Cronograma da transição usado na simulação (config/parametros_anos.csv)", fmt["tit"])
    lin = _escreve(wb, ws, par, 2, fmt)
    isel = cfg.imposto_seletivo()
    isel = isel[[c for c in ("categoria", "valores", "excluir_ncm", "aliquota_inicial", "fator", "aliquota", "fator_importado", "base_calculo",
                             "percentual_base", "especifica_rs", "observacao") if c in isel]].rename(
        columns={"categoria": "Categoria", "valores": "NCM (prefixos)", "excluir_ncm": "Exceto NCM", "aliquota_inicial": "Alíquota inicial",
                 "fator": "Fator de conversão", "aliquota": "Alíquota IS", "fator_importado": "Fator de ajuste do importado (art. 8º)",
                 "base_calculo": "Base de cálculo (custo / varejo)",
                 "percentual_base": "% do preço de varejo na base", "especifica_rs": "Parcela específica (R$ por vintena)",
                 "observacao": "Base legal / observação"})
    for c in ("Alíquota inicial", "Fator de conversão"):
        if c in isel:
            isel[c] = pd.to_numeric(isel[c].astype(str).str.replace(",", "."), errors="coerce")
    _escreve(wb, ws, isel, lin + 1, fmt, "Imposto Seletivo – MP 1.399/2026 (config/imposto_seletivo.csv): alíquota = inicial × fator; "
                                            "efeitos a partir de 02/02/2027")
    wb.close()
    return destino

