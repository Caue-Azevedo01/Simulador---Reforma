"""Relatório da simulação em Excel (um arquivo, uma aba por visão), gerado a partir do banco do projeto."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import banco
from .analises import (BASES_ANO, DISCLAIMER_ELASTICIDADE, EFEITOS, EFEITOS_RS, LINHAS_ANO, ano_comparacao, dims_categoria, ponte_margem,
                       quadro_por_ano, separa_categoria, share_categorias)
from .config import Configuracao
from .exportacao import fechar_xlsx, tabela

NAVY, GOLD = "#002366", "#E59A19"   # identidade visual BMS
DIMENSOES = [("grupo", "Por grupo", "Grupo (cClassTrib)"), ("capitulo", "Por tipo mercadológico", "Tipo mercadológico (cap. NCM)"),
             ("uf", "Por UF", "UF"), ("periodo", "Por mês", "Período"), ("categoria_is", "Imposto Seletivo", "Categoria do IS"),
             ("arv_departamento", "Por departamento", "Departamento"), ("arv_secao", "Por seção", "Seção"),
             ("arv_grupo", "Por grupo (árvore)", "Grupo"), ("arv_subgrupo", "Por subgrupo (árvore)", "Grupo | Subgrupo"),
             ("item", "Por item", "Código do Item")]
COLUNAS_ANO = [("receita_bruta", "Receita bruta"), ("receita_liquida", "Receita líquida"), ("cmv", "CMV"), ("lucro_bruto", "Lucro bruto"),
               ("margem_bruta", "Margem bruta"), ("tributo_recolher", "Tributo a recolher"), ("imposto_seletivo", "Imposto Seletivo"),
               ("is_importado", "IS – adicional dos importados (fator de ajuste)"),
               ("carga_com_is", "Carga c/ IS (% receita)"), ("variacao_lucro_vs_base", "Variação do lucro vs ano-base"),
               ("variacao_teorica_preco", "Variação de preço p/ manter o lucro"),
               ("variacao_preco_margem", "Variação de preço p/ manter a margem")]
COLUNAS_BENEFICIOS = {"item": "Código do Item", "descricao": "Descrição", "ncm": "NCM", "faturamento": "Faturamento",
                      "descricao_situacao": "Situação", "mensagem": "O que revisar", "cclasstrib_informado": "cClassTrib do cadastro",
                      "cclasstrib_regra": "cClassTrib previsto p/ NCM", "cclasstrib_final": "cClassTrib simulado", "grupo": "Grupo",
                      "reducao_final": "Redução", "anexo": "Anexo", "artigo_lc214": "Artigo LC 214", "categoria_is": "Categoria do IS",
                      "aliquota_is": "Alíquota IS", "cst": "CST", "base_legal": "Base legal informada", "revisao": "Revisão do usuário"}
# colunas de resultado_agregado que não são valor em R$ (não recebem o fator de anualização da DRE)
NAO_MONETARIAS = ("dimensao", "chave", "ano", "linhas", "descricao", "margem_bruta", "carga_liquida", "carga_com_is", "variacao_teorica_preco",
                  "variacao_preco_margem")


def fator_dre(con) -> float:
    """Fator de anualização da DRE (base_info.fator_dre): as tabelas do Excel ficam na mesma escala da aba DRE."""
    if not banco.existe(con, "base_info"):
        return 1.0
    v = banco.ler(con, "SELECT fator_dre FROM base_info")["fator_dre"]
    return float(v.iloc[0] or 1) if len(v) and pd.notna(v.iloc[0]) else 1.0


def escala_agg(df: pd.DataFrame, fator: float) -> pd.DataFrame:
    """Valores em R$ de resultado_agregado × fator da DRE (percentuais e contagens ficam como estão)."""
    if fator == 1 or df.empty:
        return df
    df = df.copy()
    for c in df.columns:
        if c not in NAO_MONETARIAS and pd.api.types.is_numeric_dtype(df[c]):
            df[c] = df[c] * fator
    return df


MESES_ABREV = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def inicio_is(cfg: Configuracao) -> tuple[int | None, int]:
    """(ano, mês) em que o Imposto Seletivo começa, pelo cronograma (parametros_anos.csv: is_vigente e is_mes_inicio)."""
    pa = cfg.parametros_anos()
    v = pa[pa["is_vigente"] > 0]
    if v.empty:
        return None, 1
    r = v.iloc[0]
    return int(r["ano"]), int(r.get("is_mes_inicio", 1) or 1)


def inicio_is_txt(cfg: Configuracao) -> str:
    ano, mes = inicio_is(cfg)
    return "–" if ano is None else f"{MESES_ABREV[mes - 1]}/{ano}"


PERCENTUAIS = ("Margem", "Carga", "Variação de preço", "Redução", "Alíquota", "% ", "CBS", "IBS", "Fator ICMS", "Efeito", "Δ margem",
               "Parcela importada")


def _por_dimensao(con, dim: str, rotulo: str, fator: float = 1.0) -> pd.DataFrame:
    d = escala_agg(banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao=?", (dim,)), fator)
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
    if dim == "categoria_is":            # IS e adicional dos importados (fator de ajuste do art. 8º na parcela importada das compras)
        for ano in [a for a in sorted(d["ano"].unique()) if a > a0]:
            s = d[d["ano"] == ano].set_index("chave")
            if float(s["imposto_seletivo"].abs().sum()) > 0:
                out[f"Imposto Seletivo {ano}"] = s["imposto_seletivo"].reindex(lb.index).values
                if "is_importado" in s:
                    out[f"IS adicional importados {ano}"] = s["is_importado"].reindex(lb.index).values
    if dim == "arv_subgrupo":            # chave grupo|subgrupo em duas colunas
        p_ = out[rotulo].astype(str).str.split("|", n=1)
        out.insert(0, "Grupo", p_.str[0]); out.insert(1, "Subgrupo", p_.str[1].fillna(""))
        out = out.drop(columns=[rotulo]); rotulo = "Subgrupo"
    if dim == "item" and banco.existe(con, "arvore_itens"):   # árvore do cliente e como o item foi ligado a ela
        av = banco.ler(con, "SELECT * FROM arvore_itens").drop_duplicates("item").set_index("item")
        pos = list(out.columns).index("Descrição") + 1 if "Descrição" in out.columns else 1
        for k, (c, r_) in enumerate((("departamento", "Departamento"), ("secao", "Seção"), ("grupo", "Grupo (árvore)"),
                                     ("subgrupo", "Subgrupo (árvore)"), ("categoria", "Categoria (árvore)"), ("vinculo", "Vínculo com a árvore"))):
            out.insert(pos + k, r_, out[rotulo].map(av[c]).fillna("").values)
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


# subtotal -> parcelas (rótulos da tabela `dre`); as linhas "(−)" já vêm com sinal negativo
FORMULAS_DRE = {
    "(=) Receita líquida": ["Receita bruta de vendas", "(−) ICMS sobre vendas", "(−) PIS/COFINS sobre vendas", "(−) IPI sobre vendas",
                            "(−) CBS sobre vendas", "(−) IBS sobre vendas"],
    "(=) Lucro bruto": ["(=) Receita líquida", "(−) CMV – líquido de tributos recuperáveis"],
    "(=) Valor bruto das compras": ["Custo de compra líquido (sem os tributos embutidos que acabam)", "(+) ICMS + PIS/COFINS recuperáveis", "(+) CBS + IBS recuperáveis",
                                    "(+) IPI + Imposto Seletivo – não recuperáveis"],
    "(=) CMV levado à DRE": ["(=) Valor bruto das compras", "(−) Créditos recuperáveis (ativo fiscal)"],
    "Custo de compra líquido (sem os tributos embutidos que acabam)": [
        "   Custo de compra antes da reforma (com ICMS-ST e PIS/COFINS monofásico embutidos)",
        "   (−) ICMS-ST embutido que sai do custo (cai com o ICMS: um décimo por ano de 2029 a 2032, todo em 2033)",
        "   (−) PIS/COFINS monofásico que sai do custo (a partir de 2027)"],
    "(=) Tributo líquido a recolher": ["Débitos sobre vendas", "(−) Créditos sobre compras"],
    "ROB pós-reforma (receita bruta sem CBS/IBS)": ["Receita bruta de vendas", "(−) CBS sobre vendas", "(−) IBS sobre vendas"],
}


def _dre_com_formulas(ws, dre: pd.DataFrame, lin: int, fmt: dict) -> None:
    """DRE com os valores de entrada e os subtotais/indicadores como fórmulas do Excel (com o valor calculado gravado junto)."""
    linha_de = {r[0]: lin + 1 + i for i, r in enumerate(dre.itertuples(index=False))}
    for i, row in enumerate(dre.itertuples(index=False), lin + 1):
        rot = row[0]
        secao = all(pd.isna(v) for v in row[1:])
        ws.write(i, 0, rot, fmt["sec"] if secao else None)
        for j, v in enumerate(row[1:], 1):
            if pd.isna(v):
                continue
            f = fmt["pct"] if "%" in rot else fmt["rs"]
            c = lambda nome: xl_rowcol_to_cell(linha_de[nome], j)
            formula = None
            if rot in FORMULAS_DRE and all(n in linha_de for n in FORMULAS_DRE[rot]):
                formula = "=" + "+".join(c(n) for n in FORMULAS_DRE[rot])
            elif rot.startswith("Margem bruta") and {"(=) Lucro bruto", "ROB pós-reforma (receita bruta sem CBS/IBS)"} <= set(linha_de):
                r_ = c("ROB pós-reforma (receita bruta sem CBS/IBS)")
                formula = f"=IF({r_}=0,0,{c('(=) Lucro bruto')}/{r_})"
            elif rot.startswith("Margem bruta") and {"(=) Lucro bruto", "Receita bruta de vendas"} <= set(linha_de):
                formula = f"=IF({c('Receita bruta de vendas')}=0,0,{c('(=) Lucro bruto')}/{c('Receita bruta de vendas')})"
            elif rot.startswith("Carga total") and {"(=) Tributo líquido a recolher", "Imposto Seletivo (embutido no custo)"} <= set(linha_de):
                formula = (f"=IF({c('Receita bruta de vendas')}=0,0,({c('(=) Tributo líquido a recolher')}+"
                           f"{c('Imposto Seletivo (embutido no custo)')})/{c('Receita bruta de vendas')})")
            elif rot.startswith("Conferência CMV") and {"Custo de compra líquido (sem os tributos embutidos que acabam)", "(+) IPI + Imposto Seletivo – não recuperáveis",
                                                        "(=) CMV levado à DRE"} <= set(linha_de):
                formula = (f"={c('Custo de compra líquido (sem os tributos embutidos que acabam)')}+{c('(+) IPI + Imposto Seletivo – não recuperáveis')}"
                           f"-{c('(=) CMV levado à DRE')}")
            elif rot.startswith("Conferência apuração") and {"Débitos sobre vendas", "(−) Créditos sobre compras",
                                                             "(=) Tributo líquido a recolher"} <= set(linha_de):
                formula = f"={c('Débitos sobre vendas')}+{c('(−) Créditos sobre compras')}-{c('(=) Tributo líquido a recolher')}"
            if formula:
                ws.write_formula(i, j, formula, f, float(v))
            else:
                ws.write(i, j, float(v), f)


def _memoria_calculo(wb, con, cfg: Configuracao, fmt: dict) -> None:
    """Aba com o cálculo do ano de comparação item a item em fórmulas do Excel, a partir das entradas do ano-base.

    Entradas por item (somas das linhas de venda com custo): receita, ICMS, PIS/COFINS e IPI da venda; custo líquido, IPI e créditos da
    compra. O Imposto Seletivo e o IPI que sobra em janeiro (produtos do IS) vêm do simulador (dependem do mês, da parcela importada e
    dos maços); todo o resto é fórmula sobre os parâmetros do topo da aba. A última linha confere o total com o resultado do simulador.
    """
    if not (banco.existe(con, "custos_saidas") and banco.existe(con, "beneficios") and banco.existe(con, "resultado_agregado")):
        return
    anos = [int(a) for a in banco.ler(con, "SELECT DISTINCT ano FROM resultado_agregado")["ano"]]
    if not anos:
        return
    a0, F = min(anos), ano_comparacao(cfg, anos)
    par = cfg.parametros_anos().set_index("ano")
    if F not in par.index:
        return
    p = par.loc[F]
    # uma linha por código + NCM da venda (como o motor: beneficios_ncm), com os tributos embutidos que saem do custo
    por_ncm = banco.existe(con, "beneficios_ncm")
    tab = "beneficios_ncm" if por_ncm else "beneficios"
    junta = "b.item = s.item AND b.ncm_venda = COALESCE(s.ncm, '')" if por_ncm else "b.item = s.item"
    chave_ncm = "COALESCE(s.ncm, '')" if por_ncm else "''"
    tem_emb = banco.existe(con, "embutidos_item") and banco.existe(con, "embutidos_param")
    st_on = tem_emb and int(cfg.gerais_num("st_sai_do_custo_na_reforma", 1))
    mono_on = tem_emb and int(cfg.gerais_num("monofasico_sai_do_custo_na_reforma", 1))
    teto, fr = cfg.gerais_num("icms_embutido_teto_custo", 0.3), cfg.gerais_num("monofasico_fracao_preco_industria", 0.85)
    mono_tab = cfg.monofasico_ncm()
    casos = " ".join(f"WHEN b.ncm LIKE '{str(px)}%' THEN {float(al)}" for px, al in
                     sorted(zip(mono_tab["prefixo"].astype(str), mono_tab["aliquota"]), key=lambda x: -len(x[0])))
    aliq_mono = f"(CASE {casos} ELSE 0 END)" if casos else "0"
    emb_sql = (f"SUM(MIN(COALESCE(ei.f_st, 0) * COALESCE(ep.t_icms, 0) * s.receita_bruta, {teto} * (c.cliq + c.pcnc)))" if st_on else "0")
    mono_sql = (f"SUM(COALESCE(ei.f_mono, 0) * {aliq_mono} * {fr} * (c.cliq + c.pcnc))" if mono_on else "0")
    extra_j = (" LEFT JOIN embutidos_item ei ON ei.item = s.item LEFT JOIN embutidos_param ep ON ep.grupo = b.grupo" if tem_emb else "")
    ent = banco.ler(con, f"""SELECT s.item, {chave_ncm} AS ncm_venda, MAX(b.descricao) AS descricao, MAX(b.grupo) AS grupo,
                                    MAX(b.reducao_final) AS red, SUM(s.receita_bruta) AS rb, SUM(s.icms) AS icms, SUM(s.pis_cofins) AS pc,
                                    SUM(s.ipi) AS ipi_v, SUM(c.cliq + c.pcnc) AS custo, SUM(c.ipi) AS ipi_c, SUM(c.ci) AS ci, SUM(c.cpc) AS cpc,
                                    {emb_sql} AS emb, {mono_sql} AS mono
                             FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id JOIN {tab} b ON {junta}{extra_j}
                             WHERE c.com_custo = 1 GROUP BY s.item, {chave_ncm}""")
    if ent.empty:
        return
    res = banco.ler(con, "SELECT chave AS item, imposto_seletivo, ipi_custo, ipi_debito FROM resultado_agregado WHERE dimensao='item' AND ano=?",
                    (F,)).set_index("item")
    ent = ent.sort_values("rb", ascending=False).reset_index(drop=True)
    ws = wb.add_worksheet("Memória de cálculo")
    ws.write(0, 0, f"Memória de cálculo – {F} item a item, em fórmulas, a partir das entradas de {a0}", fmt["tit"])
    ws.write(1, 0, "Altere um parâmetro (células amarelas) e o Excel recalcula todos os itens. IS e IPI de janeiro vêm do simulador "
                   "(dependem do mês da venda, da parcela importada e dos maços).", fmt["sub"])
    amarelo = wb.add_format({"bg_color": "#FFF4CC", "border": 1, "num_format": "0.0000"})
    params = [("Ano", "ANO_CALC", F, "Ano projetado nesta aba (ano_comparacao)"),
              ("CBS", "CBS_ANO", float(p["cbs"]), "Alíquota da CBS no ano (parametros_anos.csv)"),
              ("IBS", "IBS_ANO", float(p["ibs"]), "Alíquota do IBS no ano"),
              ("Fator ICMS", "FICMS_ANO", float(p["fator_icms"]), "Parcela do ICMS que permanece (1 = integral)"),
              ("PIS/COFINS vigente", "PC_ANO", float(p["pis_cofins_vigente"]), "1 = PIS/COFINS ainda existe; 0 = extinto"),
              ("Teste compensável", "TESTE_ANO", float(p["teste_compensavel"]), "1 = CBS/IBS só de teste (compensados), 2026")]
    for i, (rot, nome, v, desc) in enumerate(params):
        r = 3 + i
        ws.write(r, 0, rot, fmt["lin"]); ws.write(r, 1, v, amarelo); ws.write(r, 2, desc, fmt["sub"])
        wb.define_name(nome, f"='Memória de cálculo'!$B${r + 1}")
    cols = [  # (título, chave de entrada ou fórmula com {c[nome]} e {r}, formato)
        ("Código do item", "item", None), ("Descrição", "descricao", None), ("Grupo", "grupo", None), ("Redução (cClassTrib)", "red", "pct"),
        (f"Receita bruta {a0}", "rb", "rs"), (f"ICMS venda {a0}", "icms", "rs"), (f"PIS/COFINS venda {a0}", "pc", "rs"),
        (f"IPI venda {a0}", "ipi_v", "rs"), (f"Custo líquido {a0}", "custo", "rs"), (f"IPI no custo {a0}", "ipi_c", "rs"),
        (f"Crédito ICMS {a0}", "ci", "rs"), (f"Crédito PIS/COFINS {a0}", "cpc", "rs"),
        ("ICMS-ST embutido no custo", "emb", "rs"), ("PIS/COFINS monofásico embutido", "mono", "rs"),
        (f"Receita líquida {a0}", "={rb}-{icms}-{pc}-{ipi_v}", "rs"), (f"CMV {a0}", "={custo}+{ipi_c}", "rs"),
        (f"Lucro bruto {a0}", "={rl0}-{cmv0}", "rs"), (f"Margem {a0}", "=IF({rb}=0,0,{lb0}/{rb})", "pct"),
        (f"Imposto Seletivo {F} (simulador)", "is_", "rs"), (f"IPI no custo {F} (jan, produtos do IS)", "ipi_cf", "rs"),
        (f"IPI venda {F}", "ipi_vf", "rs"),
        ("Alíquota CBS efetiva", "=CBS_ANO*(1-{red})*(1-TESTE_ANO)", "pct"), ("Alíquota IBS efetiva", "=IBS_ANO*(1-{red})*(1-TESTE_ANO)", "pct"),
        (f"ICMS débito {F}", "={icms}*FICMS_ANO", "rs"), (f"PIS/COFINS débito {F}", "={pc}*PC_ANO", "rs"),
        (f"Receita líquida {F}", "=({rb}-{icmsd}-{pcd}-{ipi_vf})/(1+{acbs}+{aibs})", "rs"),
        (f"CBS débito {F}", "={rl1}*{acbs}", "rs"), (f"IBS débito {F}", "={rl1}*{aibs}", "rs"),
        (f"CMV {F}", "={custo}-{emb}*(1-FICMS_ANO)-{mono}*(1-PC_ANO)+{ipi_cf}+{is_}", "rs"), (f"Lucro bruto {F}", "={rl1}-{cmv1}", "rs"),
        (f"Margem {F} (% ROB sem CBS/IBS)", "=IF({rb}-{cbsd}-{ibsd}=0,0,{lb1}/({rb}-{cbsd}-{ibsd}))", "pct"),
        (f"Variação do lucro {F} x {a0}", "={lb1}-{lb0}", "rs"),
        (f"Tributo a recolher {F}", "=({icmsd}-{ci}*FICMS_ANO)+({pcd}-{cpc}*PC_ANO)+({cbsd}-(MAX({custo}-{emb}-{mono},0)+{is_})*{acbs})"
                                    "+({ibsd}-(MAX({custo}-{emb}-{mono},0)+{is_})*{aibs})+{ipi_vf}", "rs"),
    ]
    apelido = ["item", "descricao", "grupo", "red", "rb", "icms", "pc", "ipi_v", "custo", "ipi_c", "ci", "cpc", "emb", "mono", "rl0", "cmv0", "lb0", "mg0",
               "is_", "ipi_cf", "ipi_vf", "acbs", "aibs", "icmsd", "pcd", "rl1", "cbsd", "ibsd", "cmv1", "lb1", "mg1", "dlb", "rec"]
    letra = {a: xl_col_to_name(j) for j, a in enumerate(apelido)}
    h = 3 + len(params) + 2
    ws.write(h - 1, 0, "Item a item (ordem de receita) – colunas brancas = entradas; colunas com fórmula a partir de “Receita líquida”", fmt["sec"])
    for j, (tit, _, f) in enumerate(cols):
        ws.write(h, j, tit, fmt["hd"])
        ws.set_column(j, j, 40 if j == 1 else (14 if j else 12), fmt.get(f) if f else None)
    # IS e IPI de janeiro vêm do simulador por item: rateados entre as NCMs do item pela receita
    peso = ent["rb"] / ent.groupby("item")["rb"].transform("sum").replace(0, 1)
    d = ent.assign(descricao=ent["descricao"].fillna(""), grupo=ent["grupo"].fillna(""), red=pd.to_numeric(ent["red"], errors="coerce").fillna(0.0),
                   is_=ent["item"].map(res["imposto_seletivo"]).fillna(0.0) * peso, ipi_cf=ent["item"].map(res["ipi_custo"]).fillna(0.0) * peso,
                   ipi_vf=ent["item"].map(res["ipi_debito"]).fillna(0.0) * peso)
    pr = h + 1
    for k, r_ in enumerate(d.itertuples(index=False)):
        r = pr + k
        ref = {a: f"{letra[a]}{r + 1}" for a in apelido}
        for j, ((_, chave, f), a) in enumerate(zip(cols, apelido)):
            if chave.startswith("="):
                ws.write_formula(r, j, chave.format(**ref), fmt.get(f) if f else None)
            else:
                v = getattr(r_, chave)
                ws.write(r, j, v if isinstance(v, str) else float(v or 0), fmt.get(f) if f else None)
    ult = pr + len(d) - 1
    tot = ult + 1
    ws.write(tot, 0, "Total", fmt["lin"])
    for j, (tit, chave, f) in enumerate(cols):
        if f == "rs":
            ws.write_formula(tot, j, f"=SUBTOTAL(9,{xl_col_to_name(j)}{pr + 1}:{xl_col_to_name(j)}{ult + 1})", fmt["rs"])
    for a in ("mg0", "mg1"):
        lb, rb = ("lb0" if a == "mg0" else "lb1"), "rb"
        ws.write_formula(tot, apelido.index(a), f"=IF({letra[rb]}{tot + 1}=0,0,{letra[lb]}{tot + 1}/{letra[rb]}{tot + 1})", fmt["pct"])
    # conferência com o resultado do simulador
    t0 = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' AND ano IN (?, ?)", (a0, F)).set_index("ano")
    conf = {"rb": t0.loc[a0, "receita_bruta"], "rl0": t0.loc[a0, "receita_liquida"], "cmv0": t0.loc[a0, "cmv"], "lb0": t0.loc[a0, "lucro_bruto"],
            "is_": t0.loc[F, "imposto_seletivo"], "rl1": t0.loc[F, "receita_liquida"], "cbsd": t0.loc[F, "cbs_debito"],
            "ibsd": t0.loc[F, "ibs_debito"], "cmv1": t0.loc[F, "cmv"], "lb1": t0.loc[F, "lucro_bruto"], "rec": t0.loc[F, "tributo_recolher"]}
    ws.write(tot + 1, 0, "Simulador (resultado)", fmt["lin"]); ws.write(tot + 2, 0, "Diferença (deve ser zero)", fmt["lin"])
    for a, v in conf.items():
        j = apelido.index(a)
        ws.write(tot + 1, j, float(v), fmt["rs"])
        ws.write_formula(tot + 2, j, f"={letra[a]}{tot + 1}-{letra[a]}{tot + 2}", fmt["rs"])
    ws.autofilter(h, 0, ult, len(cols) - 1)
    ws.freeze_panes(h + 1, 2)


def _base_por_ano(wb, con, fmt: dict) -> None:
    """Receita e margem por ano antes do cruzamento (contabilidade do cliente e notas recebidas) e da base simulada, com fórmulas."""
    bpa = banco.ler(con, "SELECT * FROM base_por_ano")
    if bpa.empty:
        return
    ws = wb.add_worksheet("Base por ano")
    ws.write(0, 0, "Base recebida x base utilizada, por ano – receita, deduções, CMV e margem bruta", fmt["tit"])
    ws.write(1, 0, "Contábil = balancete (ECD) do cliente: margem bruta ANTES do cruzamento com as entradas. Notas = vendas recebidas (sem "
                   "canceladas e sem CFOP que não é venda; sem custo). Base simulada = vendas com custo apurado. Valores com sinal.", fmt["sub"])
    ws.set_column(0, 0, 40); ws.set_column(1, 8, 18)
    lin = 3
    linha_de = {}
    for ano, q in quadro_por_ano(bpa).items():
        ws.write(lin, 0, f"Ano {ano}", fmt["sec"]); lin += 1
        cab = ["Linha"] + [r for _, r in BASES_ANO] + ["Notas − contábil", "Notas ÷ contábil − 1", "Cobertura (simulada ÷ notas)"]
        for j, c in enumerate(cab):
            ws.write(lin, j, c, fmt["hd"])
        lin += 1
        ini = lin
        for k, rot, _ in LINHAS_ANO:
            linha_de[k] = lin
            ws.write(lin, 0, rot, fmt["lin"] if rot.startswith(("(=)", "Receita bruta", "Margem")) else None)
            lin += 1
        for j, (b, _) in enumerate(BASES_ANO, 1):
            col = lambda k, j=j: xl_rowcol_to_cell(linha_de[k], j)
            for k, _, _ in LINHAS_ANO:
                v = q.loc[k, b]
                r = linha_de[k]
                if k == "receita_liquida":
                    if pd.notna(v):
                        ws.write_formula(r, j, "=" + "+".join(col(x) for x in ("receita_bruta", "canceladas", "icms", "pis_cofins", "ipi",
                                                                                    "outras_deducoes")), fmt["rs"], float(v))
                elif k == "lucro_bruto":
                    if pd.notna(v):
                        ws.write_formula(r, j, f"={col('receita_liquida')}+{col('cmv')}", fmt["rs"], float(v))
                elif k == "margem":
                    if pd.notna(v):
                        ws.write_formula(r, j, f"=IF({col('receita_bruta')}=0,0,{col('lucro_bruto')}/{col('receita_bruta')})", fmt["pct"], float(v))
                elif pd.notna(v):
                    ws.write(r, j, float(v), fmt["rs"])
                elif k == "cmv" and b == "notas":
                    ws.write(r, j, "sem custo antes do cruzamento")
        cc, cn, cs = (xl_col_to_name(j) for j in (1, 2, 3))
        for k, _, _ in LINHAS_ANO:
            r = linha_de[k] + 1
            if k in ("margem", "cmv", "lucro_bruto"):
                continue
            if pd.notna(q.loc[k, "contabil"]) and pd.notna(q.loc[k, "notas"]):
                ws.write_formula(r - 1, 4, f"={cn}{r}-{cc}{r}", fmt["rs"])
                ws.write_formula(r - 1, 5, f"=IF({cc}{r}=0,\"\",{cn}{r}/{cc}{r}-1)", fmt["pct"])
            if pd.notna(q.loc[k, "simulada"]) and pd.notna(q.loc[k, "notas"]):
                ws.write_formula(r - 1, 6, f"=IF({cn}{r}=0,\"\",{cs}{r}/{cn}{r})", fmt["pct"])
        lin += 1
        if q["contabil"].isna().all():
            ws.write(lin, 0, "Sem balancete contábil no projeto: importe o balancete (ECD) no painel – botão “Balancete contábil (ECD)…”.", fmt["sub"])
            lin += 2
    # ---- mês a mês
    m = bpa[bpa["base"].isin(["contabil", "vendas", "simulada"])].pivot_table(index="periodo", columns="base",
                                                                              values=["receita_bruta", "cmv"], aggfunc="sum")
    ws.write(lin, 0, "Mês a mês – receita bruta e CMV", fmt["sec"]); lin += 1
    cab = ["Mês", "Receita contábil", "Receita notas (vendas)", "Notas − contábil", "Receita base simulada", "Cobertura",
           "CMV contábil", "Margem bruta contábil (antes do cruzamento)", "CMV base simulada", "Margem bruta base simulada"]
    for j, c in enumerate(cab):
        ws.write(lin, j, c, fmt["hd"])
    lin += 1
    g = lambda col, base, per: float(m[(col, base)].get(per, np.nan)) if (col, base) in m.columns else np.nan
    for per in m.index:
        r = lin + 1
        ws.write(lin, 0, per)
        for j, v in ((1, g("receita_bruta", "contabil", per)), (2, g("receita_bruta", "vendas", per)), (4, g("receita_bruta", "simulada", per)),
                     (6, g("cmv", "contabil", per)), (8, g("cmv", "simulada", per))):
            if pd.notna(v):
                ws.write(lin, j, v, fmt["rs"])
        ws.write_formula(lin, 3, f"=IF(B{r}=\"\",\"\",C{r}-B{r})", fmt["rs"])
        ws.write_formula(lin, 5, f"=IF(C{r}=0,\"\",E{r}/C{r})", fmt["pct"])
        ws.write_formula(lin, 7, f"=IF(OR(B{r}=\"\",G{r}=\"\"),\"\",(B{r}-G{r})/B{r})", fmt["pct"])
        ws.write_formula(lin, 9, f"=IF(E{r}=0,\"\",(E{r}-I{r})/E{r})", fmt["pct"])
        lin += 1
    ws.write(lin + 1, 0, "Margem bruta mensal simplificada = (receita − CMV) ÷ receita; o quadro anual acima desconta as deduções.", fmt["sub"])
    ws.freeze_panes(3, 1)


# abas fora do Excel (relatório mais enxuto) – padrão; o projeto pode trocar pela chave abas_fora_excel de parametros_gerais.csv
# (nomes separados por "|"; vazio = todas as abas)
ABAS_FORA = {"Por grupo", "Por UF", "Por mês", "Por departamento", "Por grupo (árvore)", "Margem por categoria", "Base por ano",
             "Conciliação realizado", "Cobertura de custo"}


def abas_fora(cfg: Configuracao) -> set[str]:
    g = cfg.gerais()
    if "abas_fora_excel" not in g:
        return set(ABAS_FORA)
    return {x.strip() for x in str(g["abas_fora_excel"]).split("|") if x.strip()}


def gerar_excel(con, destino: str | Path, cfg: Configuracao | None = None, cliente: str = "", politica: str = "") -> Path:
    cfg = cfg or Configuracao(); destino = Path(destino)
    ABAS_FORA = abas_fora(cfg)
    fator = fator_dre(con)                  # todas as abas em R$ na escala da DRE (fator_anualizacao)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    fmt = dict(tit=wb.add_format({"bold": True, "font_size": 15, "font_color": NAVY}),
               sub=wb.add_format({"italic": True, "font_color": "#667085"}),
               sec=wb.add_format({"bold": True, "font_size": 11, "font_color": NAVY}),
               hd=wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter"}),
               rs=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"}), pct=wb.add_format({"num_format": "0.0%;[Red]-0.0%"}),
               lin=wb.add_format({"bold": True, "bg_color": "#F2F4F7"}))

    # ---- Resumo: indicadores por ano + gráficos
    tot = escala_agg(banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano"), fator)
    ws = wb.add_worksheet("Resumo")
    ws.write(0, 0, "Simulação da Reforma Tributária do Consumo – IBS/CBS e Imposto Seletivo", fmt["tit"])
    ws.write(1, 0, f"{cliente}   ·   política de cClassTrib: {politica}   ·   BMS Consultoria Tributária".strip(" ·"), fmt["sub"])
    ws.set_column(0, 0, 40)
    if abs(fator - 1) > 1e-9:
        ws.write(2, 0, "Valores em R$ na escala da DRE: período importado × fator de anualização "
                       f"({str(round(fator, 4)).replace('.', ',')} – chave fator_anualizacao).", fmt["sub"])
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
    _dre_com_formulas(ws, dre, lin, fmt)
    ws.write(lin + len(dre) + 2, 0, "Subtotais, margem, carga e conferências são fórmulas do Excel sobre as linhas acima; o cálculo item a item "
                                    "está na aba “Memória de cálculo”.", fmt["sub"])
    ws.freeze_panes(lin + 1, 1)

    # ---- memória de cálculo (fórmulas item a item do ano de comparação)
    _memoria_calculo(wb, con, cfg, fmt)

    # ---- visões por dimensão
    for dim, aba, rot in DIMENSOES:
        if aba in ABAS_FORA:
            continue
        df = _por_dimensao(con, dim, rot, fator)
        if df.empty:
            continue
        ws = wb.add_worksheet(aba)
        _escreve(wb, ws, df.head(1_048_000), 0, fmt)
        ws.freeze_panes(1, 1)

    # ---- ponte da margem por categoria e tratamento (ano-base x ano de comparação)
    agg = escala_agg(banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao IN ('total', 'capitulo', 'categoria_tratamento', 'grupo', "
                                    "'arv_departamento', 'arv_secao', 'arv_grupo', 'arv_subgrupo', 'arv_grupo_tratamento')"), fator)
    if len(agg) and "Margem por categoria" not in ABAS_FORA:
        a0 = int(agg["ano"].min()); a1 = ano_comparacao(cfg, agg["ano"].unique())
        a_fim = int(agg["ano"].max())
        anos_cmp = [a1] + ([a_fim] if a_fim != a1 else [])
        ws = wb.add_worksheet("Margem por categoria")
        ws.write(0, 0, f"Margem bruta {a0} x " + " e ".join(str(a) for a in anos_cmp) + " por categoria (capítulo da NCM) e tratamento tributário – "
                       "efeitos em pontos percentuais da receita bruta", fmt["tit"])
        ws.write(1, 0, "Preço ao consumidor mantido: a variação da margem é a soma dos efeitos. PIS/COFINS → CBS/IBS = troca de alíquota sobre a "
                       "venda (negativo = aumento de carga; positivo = redução). ICMS: zero em 2027; em 2033, ICMS extinto. Tratamento: grupo do "
                       "cClassTrib ou Imposto Seletivo.", fmt["sub"])

        def bloco(dim, chave_rot):
            fixas = None
            partes = []
            for AF in anos_cmp:
                df = ponte_margem(agg, dim, a0, AF)
                if df.empty:
                    return df
                if dim in ("categoria_tratamento", "arv_subgrupo"):
                    df = separa_categoria(df)
                base = {"chave": chave_rot, "categoria": "Categoria (cap. NCM)", "tratamento": "Tratamento", "descricao": "Descrição",
                        "receita_bruta": f"Receita bruta {a0}", "margem_0": f"Margem {a0}", "lucro_bruto_0": f"Lucro bruto {a0}"}
                cols = {c + "_pp": f"Efeito {rot} {AF} (p.p.)" for c, rot in EFEITOS}
                cols.update({"margem_1": f"Margem {AF}", "variacao_margem_pp": f"Δ margem {AF} (p.p.)", "direcao": f"Troca de alíquota {AF}",
                             "lucro_bruto_1": f"Lucro bruto {AF}", "variacao_lucro": f"Variação do lucro {AF} x {a0}"})
                cols.update({c: f"{rot} {AF} (R$)" for c, rot in EFEITOS_RS})
                cols.update({"rob_1": f"ROB pós-reforma {AF}"})
                cols.update({"is_importado": f"IS adicional importados {AF}", "variacao_preco_margem": f"Variação de preço p/ manter a margem {AF}"})
                if fixas is None:
                    fixas = df[[c for c in base if c in df.columns]].rename(columns=base)
                partes.append(df[[c for c in cols if c in df.columns]].rename(columns=cols))
            out = pd.concat([fixas] + partes, axis=1)
            if dim in ("categoria_tratamento", "arv_subgrupo"):
                out = out.drop(columns=[chave_rot])
                if dim == "arv_subgrupo":
                    out = out.rename(columns={"Categoria (cap. NCM)": "Grupo", "Tratamento": "Subgrupo"})
            return out.sort_values(f"Receita bruta {a0}", ascending=False)

        lin = 3
        for dim, rot, titulo in (("total", "Empresa", "Empresa"), ("grupo", "Grupo (cClassTrib)", "Por grupo de cClassTrib"),
                                 ("arv_departamento", "Departamento", "Por departamento (árvore do cliente)"),
                                 ("arv_secao", "Seção", "Por seção (árvore do cliente)"), ("arv_grupo", "Grupo (árvore)", "Por grupo (árvore do cliente)"),
                                 ("arv_subgrupo", "Chave", "Por grupo e subgrupo (árvore do cliente)"),
                                 ("capitulo", "Categoria (cap. NCM)", "Por categoria"),
                                 ("categoria_tratamento", "Chave", "Por categoria e tratamento (subcategoria)")):
            df = bloco(dim, rot)
            if len(df):
                lin = _escreve(wb, ws, df, lin, fmt, titulo)
        ws.freeze_panes(4, 1)

    # ---- share de vendas por categoria e disclaimer de elasticidade
    agg_c = escala_agg(banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao IN ('capitulo', 'categoria_tratamento', 'arv_grupo', "
                                      "'arv_grupo_tratamento')"), fator)
    if len(agg_c):
        a0 = int(agg_c["ano"].min()); a1 = ano_comparacao(cfg, agg_c["ano"].unique())
        dc_, _, dt_, nome_c = dims_categoria(agg_c)
        shc = share_categorias(agg_c, a0, a1, dc_, dt_)
        ws = wb.add_worksheet("Share e elasticidade")
        ws.write(0, 0, "Disclaimer: elasticidade não considerada – preço, volume e share de vendas por categoria estáticos", fmt["tit"])
        lin = 2
        for tit, txt in DISCLAIMER_ELASTICIDADE:
            ws.write(lin, 0, tit, fmt["sec"]); ws.write(lin, 1, txt.format(a0=a0)); lin += 1
        ws.set_column(0, 0, 36)
        df = shc.rename(columns={"chave": "Categoria (cap. NCM)" if dc_ == "capitulo" else "Grupo (árvore do cliente)", "descricao": "Descrição", "receita_bruta": f"Receita bruta {a0}",
                                 "linhas": "Linhas de venda", "share": "% Share de vendas",
                                 "margem_0": f"Margem {a0}", "margem_1": f"Margem {a1}",
                                 "variacao_preco_margem": f"Variação de preço p/ manter a margem {a1}", "share_is": "% da receita no Imposto Seletivo"})
        df = df[[df.columns[0] if False else ("Categoria (cap. NCM)" if dc_ == "capitulo" else "Grupo (árvore do cliente)"), "Descrição", f"Receita bruta {a0}", "Linhas de venda", "% Share de vendas",
                 f"Margem {a0}", f"Margem {a1}", f"Variação de preço p/ manter a margem {a1}", "% da receita no Imposto Seletivo"]]
        _escreve(wb, ws, df, lin + 1, fmt, f"Share de vendas por categoria ({a0}) – mantido constante em todos os anos da projeção")
        ws.set_column(1, 1, 48)

    # ---- base por ano: contábil (ECD) x notas recebidas x base simulada
    if banco.existe(con, "base_por_ano") and "Base por ano" not in ABAS_FORA:
        _base_por_ano(wb, con, fmt)

    # ---- conciliação com o realizado (ano-base)
    if banco.existe(con, "conciliacao_base") and "Conciliação realizado" not in ABAS_FORA:
        cc = banco.ler(con, "SELECT * FROM conciliacao_base ORDER BY ordem")
        fat = fator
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

    # ---- enquadramento frente à tabela oficial da Receita (LC 214/2025)
    from . import oficial
    if oficial.disponivel():
        enq = oficial.tabela_enquadramento(con)
        if len(enq):
            res = (enq.groupby("situacao_lei").agg(Itens=("item", "count"), Receita=("faturamento", "sum")).reindex(oficial.SITUACOES_LEI)
                   .dropna(how="all").reset_index().rename(columns={"situacao_lei": "Situação frente à lei"}))
            res["% da receita"] = res["Receita"] / max(enq["faturamento"].sum(), 1e-9)
            ws = wb.add_worksheet("Enquadramento x LC 214")
            ws.write(0, 0, "Enquadramento de cada item vendido frente à tabela oficial da Receita (NCM × cClassTrib × anexo da LC 214/2025)", fmt["tit"])
            ws.write(1, 0, f"Fonte: {oficial.versao()}. Um código vendido com mais de uma NCM aparece uma vez por NCM. "
                           "“Redução condicionada”: a lei só reduz se o produto atender o texto do anexo (ex.: pão francês, sem sal, uso agropecuário).")
            lin = _escreve(wb, ws, res, 3, fmt, "Resumo")
            det = enq.rename(columns={"item": "Código", "descricao": "Descrição", "ncm": "NCM", "faturamento": "Receita bruta",
                                      "cclasstrib_final": "cClassTrib usado", "reducao_final": "Redução usada", "origem": "Origem do enquadramento",
                                      "situacao_lei": "Situação frente à lei", "previsto": "cClassTrib previstos na lei para a NCM",
                                      "texto_anexo": "Texto do anexo", "critica_oficial": "Crítica (tabela oficial)",
                                      "alerta_ncm": "NCM a confirmar com o cliente"})
            _escreve(wb, ws, det, lin, fmt, "Itens")
            ws.set_column(1, 1, 34); ws.set_column(8, 11, 45)
            ws.freeze_panes(lin + 2, 2)

    # ---- cobertura de custo e premissas
    if banco.existe(con, "resumo_custo") and "Cobertura de custo" not in ABAS_FORA:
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
    lin = _escreve(wb, ws, isel, lin + 1, fmt, "Imposto Seletivo – MP 1.399/2026 (config/imposto_seletivo.csv): alíquota = inicial × fator; "
                                                  f"efeitos a partir de {inicio_is_txt(cfg)}")
    from . import oficial
    if oficial.disponivel():
        ws.write(lin + 1, 0, f"Enquadramento conferido com a tabela oficial da Receita: {oficial.versao()} (config/oficial).", fmt.get("sub"))
    fechar_xlsx(wb, destino)
    return destino

