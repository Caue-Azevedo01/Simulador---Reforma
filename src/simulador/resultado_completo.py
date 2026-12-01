"""Módulo 2 – Excel do resultado consolidado (DRE do cliente ano a ano com a reforma, em dois cenários de receita) e da fase de
vínculo das contas da ECD (revisão manual).

O Excel mostra o cálculo com fórmulas vivas: parâmetros (alíquotas por ano e tratamentos) → cálculo por conta e ano (despesas,
outras receitas, demais contas) → operação (ECD × variação do módulo 1) → DRE nos dois cenários (SOMASES por grupo) →
apuração de IBS/CBS e indicadores. Os valores calculados pelo Python vão junto (cache), então o arquivo abre com os números
mesmo antes de o Excel recalcular.
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import banco
from .config import Configuracao, _csv
from .exportacao import fechar_xlsx
from .despesas import (A_IDENTIFICAR, GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, PC_CHEIO, PR_CLASSES, chave_ligada, classes_locacao,
                       resumo_vinculo, usa_classes_locacao,
                       salvar_revisao, tratamentos, vinculo)
from .dre_consolidada import (CENARIOS, GRUPO_DEPREC, NAO_OPER, aliquotas_especificas, combustiveis, mix_credito, modulo1_anos, montar_tudo,
                              parametros_ano)

NAVY, GOLD = "#002366", "#E59A19"
ABA_VINCULO = "Vínculo de contas"
COL_TRAT_REV, COL_GRUPO_REV = "Tratamento revisado", "Grupo DRE revisado"
ABA_DRE = {"A": "DRE – RB estática"}
ABA_PAR, ABA_OP, ABA_AP, ABA_IND = "Parâmetros", "Operação (módulo 1)", "Apuração IBS-CBS", "Indicadores"
ABA_CD, ABA_CR, ABA_CO = "Cálculo – despesas", "Cálculo – outras receitas", "Cálculo – demais contas"
ABA_PREM = "Premissas a confirmar"
ABA_LOC = "Aluguel por tipo de locador"
# pendências da locação que valem para qualquer cliente; as do cliente (locadores, contas, contingências) ficam em
# <projeto>/config/pendencias_locacao.csv (coluna "pendencia"; sem o arquivo, nenhuma)
PENDENCIAS_LOCACAO = ["Lista dos imóveis que já integraram o patrimônio {do_cliente} (confirma a fração informada em share_pr_integrou: {share}).",
                      "Opção do locador pelo art. 487 da LC 214 (contratos por prazo determinado até 16/01/2025, registrados até 31/12/2025).",
                      "Locadores imunes (art. 9º), isentos ou do Simples Nacional: confirmar o regime de cada um.",
                      "Aluguéis entre partes relacionadas a valor de mercado.",
                      "Separar o condomínio dentro da conta de aluguel (condomínio edilício não é contribuinte – sem crédito)."]


def pendencias_locacao(cfg: Configuracao, cliente: str = "") -> list[str]:
    """Pendências genéricas da locação (com o nome do cliente e a fração informada) + as do projeto (pendencias_locacao.csv)."""
    share = cfg.gerais_num("share_pr_integrou", 0.0)
    out = [t.format(do_cliente=f"de {cliente}" if cliente else "do cliente", share=f"{share * 100:.1f}%".replace(".", ",")) for t in PENDENCIAS_LOCACAO]
    if cfg.existe("pendencias_locacao.csv"):
        df = cfg.ler("pendencias_locacao.csv")
        if "pendencia" in df:
            out += [str(x).strip() for x in df["pendencia"] if str(x).strip()]
    return out
CHAVES_MODULO2 = ("servicos_financeiros_aliquota", "combustivel_ad_rem", "ibs_combustivel_fator", "tema69_pis_cofins_sem_icms", "imunidade_midia",
                  "reducao_restaurante_hotelaria", "reducao_profissional", "tarifa_bancaria_separada", "frete_venda_credito_hoje", "brinde_debito",
                  "estorno_credito_doacoes", "verbas_por_natureza", "estorno_credito_perdas", "estorno_icms_perdas_hoje", "convencao_saude",
                  "parcela_empresa_saude", "convencao_educacao", "fracao_simples_ativa", "renovacao_imobilizado_ano")


def br_pct(x: float) -> str:
    return f"{x * 100:.2f}".rstrip("0").rstrip(".").replace(".", ",") + "%"


def _fmt(wb):
    return dict(tit=wb.add_format({"bold": True, "font_size": 15, "font_color": NAVY}),
                sub=wb.add_format({"italic": True, "font_color": "#667085", "text_wrap": False}),
                hd=wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter"}),
                hd2=wb.add_format({"bold": True, "font_color": NAVY, "bg_color": "#FDEBD0", "border": 1, "text_wrap": True, "valign": "vcenter"}),
                rs=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"}), rs2=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"}),
                pct=wb.add_format({"num_format": "0.00%;[Red]-0.00%"}), pct2=wb.add_format({"num_format": "0.00%;[Red]-0.00%"}),
                mult=wb.add_format({"num_format": "0.0000"}), int=wb.add_format({"num_format": "0"}),
                sub_rs=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00", "bold": True, "bg_color": "#E8EDF7", "top": 1}),
                sub_tx=wb.add_format({"bold": True, "bg_color": "#E8EDF7", "top": 1, "font_color": NAVY}),
                sub_pct=wb.add_format({"num_format": "0.00%;[Red]-0.00%", "bold": True, "bg_color": "#E8EDF7", "top": 1}),
                sec=wb.add_format({"bold": True, "font_color": NAVY, "font_size": 12, "bottom": 2, "bottom_color": GOLD}),
                memo=wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00", "italic": True, "font_color": "#667085"}),
                memo_tx=wb.add_format({"italic": True, "font_color": "#667085"}),
                expl=wb.add_format({"italic": True, "font_color": "#475467", "text_wrap": False, "font_size": 9}),
                txt=wb.add_format({"text_wrap": True, "valign": "top"}), rev=wb.add_format({"bg_color": "#FDEBD0"}),
                edit=wb.add_format({"bg_color": "#FFF8E1", "border": 1, "border_color": GOLD}),
                inp=wb.add_format({"num_format": "0.00%", "bg_color": "#FFF8E1", "border": 1, "border_color": GOLD}))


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
    """Vínculo + operação (módulo 1) → cálculo por conta e DRE consolidada nos cenários A e B. Usado pelo Excel, pelo painel e
    pela apresentação."""
    pasta = Path(pasta); cfg = cfg or Configuracao(projeto=pasta)
    cl = vinculo(pasta, cfg) if cl is None else cl
    if cl.empty:
        raise ValueError("o projeto não tem o balancete contábil (ECD) importado – use “Balancete contábil (ECD)…” no painel")
    from . import dre_gerencial
    mapa = dre_gerencial.ler(pasta)
    if not mapa.empty and "ger_linha" not in cl.columns:          # DRE gerencial do cliente: linhas pelo N, grupos pelo T
        cl = dre_gerencial.aplicar(cl, mapa)
    if cfg.gerais_num("credito_pc_deprec_pela_efd", 0.0) == 1:
        from . import efd_contribuicoes
        from .dre_consolidada import credito_pc_deprec_efd
        efd = efd_contribuicoes.ler(pasta)
        if len(efd):
            cl = cl.assign(cpa_efd=credito_pc_deprec_efd(cl, efd))
    if not (pasta / "simulador.db").exists():
        raise ValueError("processe o projeto no módulo 1 antes: o resultado completo parte das vendas e compras")
    con = banco.conectar(pasta / "simulador.db", base=False)
    try:
        m1 = modulo1_anos(con)
    finally:
        con.close()
    r = montar_tudo(cl, m1, cfg)
    r.update(cl=cl, m1=m1, estrutura='gerencial' if 'ger_linha' in cl.columns else 'ecd')
    # tributos sobre o consumo no balanço (a recuperar / a recolher): posição da ECD e projeção
    from .tributos_balanco import contas_ecd, projetar
    try:
        ct = contas_ecd(pasta)
        r["balanco_contas"], r["balanco"] = ct, projetar(ct, r, cfg)
    except Exception:  # noqa: BLE001
        r["balanco_contas"], r["balanco"] = pd.DataFrame(), pd.DataFrame()
    return r


def contas_a_identificar(cl: pd.DataFrame) -> pd.DataFrame:
    """Contas marcadas como “a identificar” (o cliente indica do que se tratam) e as de compensação (fora do resultado)."""
    m = (cl["tratamento"] == A_IDENTIFICAR) | (cl["tipo"] == "fora")
    v = cl[m].copy()
    v["ordem"] = (v["tratamento"] != A_IDENTIFICAR).astype(int)
    return v.sort_values(["ordem", "valor"], key=lambda s: s if s.name == "ordem" else -s.abs()).drop(columns="ordem")


# ------------------------------------------------------------------ utilidades de fórmula
def _ref(aba: str, lin: int, col: int, abs_=True) -> str:
    return f"'{aba}'!" + xl_rowcol_to_cell(lin, col, row_abs=abs_, col_abs=abs_)


def _colref(aba: str, col: int, l0: int, l1: int) -> str:
    c = xl_col_to_name(col)
    return f"'{aba}'!${c}${l0 + 1}:${c}${l1 + 1}"


def _crit(txt: str) -> str:
    """Critério literal do SOMASES (sem curinga e com aspas escapadas)."""
    t = str(txt).replace("~", "~~").replace("*", "~*").replace("?", "~?").replace('"', '""')
    return f'"{t}"'


def _f(ws, lin, col, formula, fmt, valor):
    v = float(valor) if valor is not None and pd.notna(valor) else 0.0
    ws.write_formula(lin, col, formula, fmt, v)


# ------------------------------------------------------------------ abas
def _aba_parametros(wb, fmt, cfg, anos, a0, m1=None) -> dict:
    ws = wb.get_worksheet_by_name(ABA_PAR)
    _, mix0 = mix_credito(m1, cfg, anos)
    ws.write(0, 0, "Parâmetros do cálculo – alíquotas por ano e tratamento de cada tipo de conta", fmt["tit"])
    ws.write(1, 0, "Células amarelas são entradas: alterar aqui recalcula todo o arquivo (cálculo por conta, DRE, apuração e indicadores).", fmt["sub"])
    from . import oficial
    ws.write(2, 0, "Crédito das despesas mantido integralmente mesmo com vendas em alíquota zero: a tabela oficial da Receita marca a cesta básica "
                   "(200003) e os hortícolas (200014) com manutenção do crédito da operação antecedente."
                   + (f" Fonte: {oficial.versao()}." if oficial.disponivel() else ""), fmt["sub"])
    ws.set_column(0, 0, 26); ws.set_column(1, 8, 19); ws.set_column(9, 10, 60)
    ws.write(3, 0, "Constantes", fmt["sec"])
    ws.write(4, 0, "PIS/COFINS cheio (não cumulativo)"); ws.write_number(4, 1, PC_CHEIO, fmt["inp"]); wb.define_name("PC_CHEIO", f"='{ABA_PAR}'!$B$5")
    ws.write(4, 3, "Renovação do imobilizado por ano (depreciação)"); ws.write_number(4, 4, cfg.gerais_num("renovacao_imobilizado_ano", 0.1), fmt["inp"])
    wb.define_name("RENOV", f"='{ABA_PAR}'!$E$5")
    ws.write(5, 0, "Mix de crédito de ICMS das compras no ano-base (módulo 1: ICMS ÷ CMV)"); ws.write_number(5, 1, mix0, fmt["inp"])
    wb.define_name("MIX_ICMS0", f"='{ABA_PAR}'!$B$6")
    ws.write(5, 3, "Estorno de ICMS nas perdas já no valor contábil (1 = sim)")
    ws.write_number(5, 4, cfg.gerais_num("estorno_icms_perdas_hoje", 1.0), fmt["inp"])
    wb.define_name("E_ICMS_PERDAS", f"='{ABA_PAR}'!$E$6")
    ws.write(5, 6, "IBS dos combustíveis (fração do IBS do ano)"); ws.write_number(5, 7, cfg.gerais_num("ibs_combustivel_fator", 1.0), fmt["inp"])
    wb.define_name("IBS_COMB_FATOR", f"='{ABA_PAR}'!$H$6")
    ws.write(7, 0, "Alíquotas por ano (config/parametros_anos.csv) e mix de crédito das compras (módulo 1: CBS + IBS ÷ CMV)", fmt["sec"])
    pa = parametros_ano(cfg, anos, m1)
    ibs = cfg.parametros_anos().set_index("ano")["ibs"].reindex(anos)
    l0 = 8
    for j, c in enumerate(["Ano", "CBS + IBS", "PIS/COFINS vigente (1 = sim)", "Fator do ICMS", "Ano de teste compensável (1 = sim)",
                           "Mix de crédito de IBS/CBS das compras (estorno)", "IBS do ano"]):
        ws.write(l0, j, c, fmt["hd"])
    for i, a in enumerate(anos, l0 + 1):
        ws.write_number(i, 0, a, fmt["int"])
        ws.write_number(i, 1, pa.at[a, "cbs_ibs"], fmt["inp"]); ws.write_number(i, 2, pa.at[a, "pis_cofins_vigente"], fmt["inp"])
        ws.write_number(i, 3, pa.at[a, "fator_icms"], fmt["inp"]); ws.write_number(i, 4, pa.at[a, "teste"], fmt["inp"])
        ws.write_number(i, 5, pa.at[a, "mix_credito"], fmt["inp"]); ws.write_number(i, 6, float(ibs[a]), fmt["inp"])
    l1 = l0 + len(anos)
    for nome, col in (("P_ANO", 0), ("P_CBSIBS", 1), ("P_PCV", 2), ("P_FICMS", 3), ("P_TESTE", 4), ("P_MIX", 5), ("P_IBS", 6)):
        wb.define_name(nome, "=" + _colref(ABA_PAR, col, l0 + 1, l1))
    t0 = l1 + 3
    ws.write(t0 - 1, 0, "Tratamentos (config/despesas_tratamentos.csv) – já com as chaves de config/parametros_gerais.csv aplicadas "
                        "(aba Premissas a confirmar)", fmt["sec"])
    trat = tratamentos(cfg).reset_index()
    cab = ["Tratamento", "Tipo", "Creditável (tabela)", "Fração do Simples", "Condição (convenção × parcela)", "Creditável efetivo",
           "Crédito PIS/COFINS hoje", "PIS/COFINS embutido (tabela)", "ICMS fora da base do PIS/COFINS (Tema 69)", "ISS/ICMS embutido",
           "PIS/COFINS embutido efetivo", "Base do crédito de PIS/COFINS (1 − ICMS)", "Redução de alíquota", "Estorno do crédito (1 = sim)",
           "Estorno de ICMS hoje (1 = sim)", "Grupo padrão", "Situação", "Descrição", "Base legal"]
    for j, c in enumerate(cab):
        ws.write(t0, j, c, fmt["hd"])
    ws.set_row(t0, 45)
    for i, r in enumerate(trat.itertuples(), t0 + 1):
        n = i + 1
        ws.write(i, 0, r.tratamento); ws.write(i, 1, r.tipo)
        for j, v in ((2, r.creditavel_tabela), (3, r.fracao_simples), (4, r.condicao), (6, r.credito_pc_atual), (7, r.pc_embutido_tabela),
                     (8, r.icms_na_base_pc), (9, r.iss_icms_embutido), (12, r.reducao), (13, r.estorno_mix), (14, r.estorno_icms_hoje)):
            ws.write_number(i, j, float(v), fmt["inp"])
        _f(ws, i, 5, f"=C{n}*D{n}*E{n}", fmt["pct"], r.creditavel)
        _f(ws, i, 10, f"=H{n}*(1-I{n}*J{n})", fmt["pct2"], r.pc_embutido)
        _f(ws, i, 11, f"=1-I{n}*J{n}", fmt["pct"], r.base_cred_pc)
        ws.write(i, 15, r.grupo_padrao); ws.write(i, 16, r.situacao); ws.write(i, 17, r.descricao); ws.write(i, 18, r.base_legal)
    t1 = t0 + len(trat)
    for nome, col in (("T_NOME", 0), ("T_CRED", 5), ("T_CPA", 6), ("T_PCE", 10), ("T_II", 9), ("T_RED", 12), ("T_BCP", 11), ("T_EST", 13),
                      ("T_EICMS", 14)):
        wb.define_name(nome, "=" + _colref(ABA_PAR, col, t0 + 1, t1))
    # combustíveis ad rem e alíquotas específicas (k no lugar de (CBS + IBS) × (1 − redução))
    c0 = t1 + 3
    ws.write(c0 - 1, 0, "Combustíveis no monofásico ad rem (config/combustiveis_ad_rem.csv – Portaria MF 3.074/2026)", fmt["sec"])
    for j, c in enumerate(["Tratamento", "Combustível", "Unidade", "CBS (R$ por unidade)", "Preço médio por unidade (R$)",
                           "CBS equivalente (% do preço)", "", "Fonte"]):
        if c:
            ws.write(c0, j, c, fmt["hd"])
    cb = combustiveis(cfg)
    lin_comb = {}
    for i, r in enumerate(cb.itertuples(), c0 + 1):
        n = i + 1; lin_comb[r.tratamento] = n
        ws.write(i, 0, r.tratamento); ws.write(i, 1, r.combustivel); ws.write(i, 2, r.unidade)
        ws.write_number(i, 3, r.cbs_rs_unidade, fmt["inp"]); ws.write_number(i, 4, r.preco_medio_unidade, fmt["inp"])
        _f(ws, i, 5, f"=IF(E{n}=0,0,D{n}/E{n})", fmt["pct2"], r.cbs_rs_unidade / r.preco_medio_unidade if r.preco_medio_unidade else 0.0)
        ws.write(i, 7, r.fonte)
    e0 = c0 + len(cb) + 3
    ws.write(e0 - 1, 0, "Alíquotas específicas por tratamento e ano (config/aliquotas_especificas.csv e combustíveis ad rem) – só nos anos com IBS/CBS",
             fmt["sec"])
    for j, c in enumerate(["Tratamento", "Ano", "Alíquota efetiva (k)", "Origem"]):
        ws.write(e0, j, c, fmt["hd"])
    esp = aliquotas_especificas(cfg, anos)
    if esp.empty:
        esp = pd.DataFrame([dict(tratamento="—", ano=0, aliquota=0.0, origem="sem alíquota específica")])
    ad_rem = set(cb["tratamento"]) if chave_ligada(cfg, "combustivel_ad_rem") else set()
    for i, r in enumerate(esp.itertuples(), e0 + 1):
        n = i + 1
        ws.write(i, 0, r.tratamento); ws.write_number(i, 1, r.ano, fmt["int"])
        if r.tratamento in ad_rem and r.tratamento in lin_comb:
            _f(ws, i, 2, f"=$F${lin_comb[r.tratamento]}+INDEX(P_IBS,MATCH(B{n},P_ANO,0))*IBS_COMB_FATOR", fmt["pct2"], r.aliquota)
        else:
            ws.write_number(i, 2, r.aliquota, fmt["inp"])
        ws.write(i, 3, str(r.origem))
    e1 = e0 + len(esp)
    for nome, col in (("AE_TRAT", 0), ("AE_ANO", 1), ("AE_ALIQ", 2)):
        wb.define_name(nome, "=" + _colref(ABA_PAR, col, e0 + 1, e1))
    ws.set_column(0, 0, 30); ws.set_column(1, 14, 14); ws.set_column(15, 16, 26); ws.set_column(17, 18, 60)
    ws.freeze_panes(1, 1)
    return {}


def _aba_premissas(wb, fmt, cfg):
    """Chaves do módulo 2 (config/parametros_gerais.csv): valor, se está a confirmar e o que faz."""
    ws = wb.get_worksheet_by_name(ABA_PREM)
    ws.write(0, 0, "Premissas do tratamento das despesas (LC 214/2025 com a LC 227/2026) – chaves e pontos a confirmar", fmt["tit"])
    ws.write(1, 0, "Cada ajuste tem uma chave em config/parametros_gerais.csv (1 = ligado, 0 = desligado: o tratamento calcula como o alternativo). "
                   "Os marcados “A confirmar” entram com a premissa da planilha docs/tratamentos_despesas_LC214.xlsx.", fmt["sub"])
    g = cfg.ler("parametros_gerais.csv")
    g = g[g["parametro"].isin(CHAVES_MODULO2)]
    tab = pd.DataFrame({"Chave": g["parametro"], "Valor": g["valor"].map(lambda v: float(str(v).replace(",", ".") or 0)),
                        "Status": g["descricao"].map(lambda d: "A confirmar" if "a confirmar" in d.lower() else "Premissa da planilha"),
                        "O que faz": g["descricao"]})
    _tabela(ws, tab, 3, fmt, {"Valor": "mult"}, {"Chave": 32, "Valor": 9, "Status": 20, "O que faz": 150})
    t = tratamentos(cfg).reset_index()
    t = t[(t["liga"] != "") | (t["condicao_credito"] != "") | (t["estorno_mix"] > 0)]
    lin = 3 + len(tab) + 3
    ws.write(lin - 1, 0, "Tratamentos ligados a uma chave", fmt["sec"])
    tab2 = pd.DataFrame({"Tratamento": t["tratamento"], "Chave": t["liga"].where(t["liga"] != "", t["condicao_credito"]),
                         "Alternativo (chave desligada)": t["alternativo"], "Situação": t["situacao"].replace("", "ligado"), "Base legal": t["base_legal"]})
    _tabela(ws, tab2, lin, fmt)
    ws.freeze_panes(4, 1)


_LOOK_T = lambda col, nome: f"INDEX({nome},MATCH(${col}{{n}},T_NOME,0))"
_LOOK_P = lambda col, nome: f"INDEX({nome},MATCH(${col}{{n}},P_ANO,0))"


def _cabecalho_calculo(ws, fmt, cab, larg):
    for j, (c, w_) in enumerate(zip(cab, larg)):
        ws.write(3, j, c, fmt["hd"] if j < 16 else fmt["hd2"])
        ws.set_column(j, j, w_)
    ws.set_row(3, 45)
    ws.freeze_panes(4, 2)


def _aba_locacao(wb, fmt, cfg, calc, anos, a0, cliente: str = "") -> None:
    """Aluguel de imóvel PJ por classe de locador: proporção editável (a de loc_pr_integrou pela fração informada; loc_pr = 0,9075 − ela),
    valor alocado e efeito por ano com fórmulas sobre a aba Cálculo – despesas, base legal, pendências e a nota da visão do grupo."""
    ws = wb.get_worksheet_by_name(ABA_LOC)
    lc = classes_locacao(cfg)
    ws.write(0, 0, "Aluguel de imóvel PJ por tipo de locador – proporção da despesa de aluguel da ECD por classe (config/locacao_classes.csv)", fmt["tit"])
    ws.write(1, 0, "Células amarelas são entradas. A proporção alimenta a coluna Valor contábil das linhas de aluguel na aba Cálculo – despesas "
                   "(valor da conta × proporção); créditos e efeito vêm de lá (SOMASES por classe).", fmt["sub"])
    ws.set_column(0, 0, 24); ws.set_column(1, 1, 46); ws.set_column(2, 10, 15); ws.set_column(11, 12, 70)
    ws.write(3, 0, "Imóveis que já integraram o patrimônio (fração do aluguel)"); ws.write_number(3, 2, cfg.gerais_num("share_pr_integrou", 0.0), fmt["inp"])
    wb.define_name("LOC_SHARE", f"='{ABA_LOC}'!$C$4")
    cpa = cfg.gerais_num("credito_pc_hoje_pr_integrou", 1.0)
    ws.write(4, 0, "Crédito de PIS/COFINS hoje nos imóveis que já integraram o patrimônio")
    ws.write(4, 2, "1 – como a EFD (oficial)" if cpa == 1 else "0 – sem crédito (Lei 10.865, art. 31, §3º)")
    ws.write(4, 3, "chave credito_pc_hoje_pr_integrou (aba Parâmetros, tratamento loc_pr_integrou, coluna Crédito PIS/COFINS hoje)", fmt["sub"])
    a1 = int(cfg.gerais_num("ano_comparacao", 2027))
    a1 = a1 if a1 in anos else anos[min(2, len(anos) - 1)]
    a2 = anos[-1]
    cab = ["Classe", "Locadores", "Proporção", f"Valor alocado {a0}", f"Crédito PIS/COFINS hoje ({a0})", f"Crédito IBS/CBS {a1}",
           f"Crédito IBS/CBS {a2}", f"Efeito no resultado {a1}", f"Efeito no resultado {a2}", f"Efeito ÷ despesa ({a2})", "",
           "Descrição", "Base legal"]
    l0 = 6
    for j, c in enumerate(cab):
        ws.write(l0, j, c, fmt["hd"])
    ws.set_row(l0, 45)
    CD = f"'{ABA_CD}'!"
    soma = lambda col, ano, n: f"SUMIFS({CD}${col}:${col},{CD}$D:$D,$A{n},{CD}$E:$E,{ano})"
    tot = [0.0] * 10
    for i, (k, r) in enumerate(lc.iterrows(), l0 + 1):
        n = i + 1
        ws.write(i, 0, k); ws.write(i, 1, r["locadores"])
        if k == "loc_pr_integrou":
            _f(ws, i, 2, "=LOC_SHARE", fmt["pct2"], r["proporcao"])
        elif k == "loc_pr":                         # fecha os 100%: 1 − demais classes − imóveis que já integraram o patrimônio
            outras = [l0 + 2 + j for j, k_ in enumerate(lc.index) if k_ not in PR_CLASSES]
            _f(ws, i, 2, "=MAX(" + "-".join(["1"] + [f"C{x}" for x in outras] + ["LOC_SHARE"]) + ",0)", fmt["pct2"], r["proporcao"])
        else:
            ws.write_number(i, 2, float(r["proporcao"]), fmt["inp"])
        x = calc[calc["tratamento"] == k]
        v = lambda col, ano: float(x.loc[x["ano"] == ano, col].sum())
        _f(ws, i, 3, "=-" + soma("F", a0, n), fmt["rs"], -v("valor", a0))
        _f(ws, i, 4, "=" + soma("T", a0, n), fmt["rs"], v("cred_pc_hoje", a0))
        _f(ws, i, 5, "=" + soma("AD", a1, n), fmt["rs"], v("cred_ibs_cbs", a1))
        _f(ws, i, 6, "=" + soma("AD", a2, n), fmt["rs"], v("cred_ibs_cbs", a2))
        _f(ws, i, 7, "=" + soma("AB", a1, n), fmt["rs"], v("efeito_A", a1))
        _f(ws, i, 8, "=" + soma("AB", a2, n), fmt["rs"], v("efeito_A", a2))
        _f(ws, i, 9, f"=IF(D{n}=0,0,I{n}/D{n})", fmt["pct2"], v("efeito_A", a2) / -v("valor", a0) if v("valor", a0) else 0.0)
        for j, val in ((3, -v("valor", a0)), (4, v("cred_pc_hoje", a0)), (5, v("cred_ibs_cbs", a1)), (6, v("cred_ibs_cbs", a2)),
                       (7, v("efeito_A", a1)), (8, v("efeito_A", a2))):
            tot[j] += val
        ws.write(i, 11, r["descricao"]); ws.write(i, 12, r["base_legal"])
    l1 = l0 + len(lc)
    wb.define_name("LOC_NOME", "=" + _colref(ABA_LOC, 0, l0 + 1, l1))
    wb.define_name("LOC_PROP", "=" + _colref(ABA_LOC, 2, l0 + 1, l1))
    t = l1 + 1
    ws.write(t, 0, "Total", fmt["sub_tx"]); ws.write(t, 1, "", fmt["sub_tx"])
    for j in range(2, 9):
        c = xl_col_to_name(j)
        _f(ws, t, j, f"=SUM({c}{l0 + 2}:{c}{l1 + 1})", fmt["sub_pct"] if j == 2 else fmt["sub_rs"],
           float(lc["proporcao"].sum()) if j == 2 else tot[j])
    _f(ws, t, 9, f"=IF(D{t + 1}=0,0,I{t + 1}/D{t + 1})", fmt["sub_pct"], tot[8] / tot[3] if tot[3] else 0.0)
    ws.write(t + 1, 0, "Conferência: a soma das proporções tem de ser 100%.", fmt["expl"])
    _f(ws, t + 1, 2, f"=IF(ABS(C{t + 1}-1)<0.000001,\"ok\",\"≠ 100%\")", fmt["expl"], None)
    p0 = t + 4
    ws.write(p0, 0, "Pendências a confirmar com o cliente", fmt["sec"])
    pend = pendencias_locacao(cfg, cliente)
    for i, txt in enumerate(pend, p0 + 1):
        ws.write(i, 0, f"{i - p0}."); ws.write(i, 1, txt)
    q = p0 + len(pend) + 2
    do_cli = f"de {cliente}" if cliente else "do cliente"
    ws.write(q, 0, f"Nota – visão do grupo (fora do resultado {do_cli})", fmt["sec"])
    ws.write(q + 1, 1, f"Nas partes relacionadas, o IBS/CBS que o locador do grupo recolhe é igual ao crédito {do_cli}: o custo fiscal líquido "
                       "do grupo cai do PIS/COFINS cumulativo de 3,65% para perto de zero, exceto pelo caixa do split payment.")
    ws.freeze_panes(l0 + 1, 1)


def _aba_calc_despesas(wb, fmt, calc, a0, renov: float = 0.1) -> tuple[int, int]:
    ws = wb.get_worksheet_by_name(ABA_CD)
    ws.write(0, 0, "Cálculo por conta e ano – despesas (o fornecedor mantém o preço líquido de tributos; o IBS/CBS cobrado gera crédito "
                   "conforme o tratamento)", fmt["tit"])
    ws.write(1, 0, "Custo no ano = despesa + (pago no ano + IBS/CBS cobrado − crédito de IBS/CBS − crédito de PIS/COFINS do ano − despesa) × "
                   f"fração renovada (1, exceto depreciação: {br_pct(renov)} ao ano a partir de 2027 – aba Parâmetros) + estorno (doação: despesa × mix de crédito das compras). Pago no ano = preço líquido ÷ (1 − PIS/COFINS embutido × "
                   "vigente − ISS/ICMS embutido × fator do ICMS). Em laranja, as colunas calculadas.", fmt["sub"])
    cab = ["Conta", "Descrição", "Grupo da DRE", "Tratamento", "Ano", f"Valor contábil {a0} (DRE)", "Creditável", "Crédito PIS/COFINS hoje",
           "PIS/COFINS embutido", "ISS/ICMS embutido", "Redução", "CBS + IBS do ano", "PIS/COFINS vigente", "Fator do ICMS", "Teste (1 = sim)",
           "k = alíquota efetiva", "Despesa (positiva)", "G0 = 1 ÷ (1 − 9,25% × créd. hoje)", "Pago hoje (bruto)", "Crédito PIS/COFINS hoje",
           "Preço líquido do fornecedor", "Pago no ano", "IBS/CBS cobrado", "Crédito de IBS/CBS", "Crédito PIS/COFINS no ano", "Custo no ano",
           "Valor no ano (DRE)", "Efeito no resultado", "Fração renovada (depreciação)", "Crédito de IBS/CBS apropriado",
           "Base do crédito de PIS/COFINS (Tema 69)", "Estorno do crédito (1 = sim)", "Estorno de ICMS hoje (1 = sim)", "Mix de crédito IBS/CBS do ano",
           "Estorno de crédito (custo)", "Estorno – IBS/CBS", "Estorno – variação do ICMS"]
    _cabecalho_calculo(ws, fmt, cab, [13, 34, 24, 20, 6, 15] + [10] * 10 + [14] * 21)
    x = calc[calc["tipo"] == "despesa"].reset_index(drop=True)
    for i, r in enumerate(x.itertuples(), 4):
        n = i + 1
        ws.write(i, 0, r.conta); ws.write(i, 1, r.descricao); ws.write(i, 2, r.grupo_dre); ws.write(i, 3, r.tratamento)
        ws.write_number(i, 4, r.ano, fmt["int"])
        if getattr(r, "proporcao", 1.0) != 1.0 or str(r.tratamento).startswith("loc_"):
            _f(ws, i, 5, f"={float(r.valor_conta)!r}*INDEX(LOC_PROP,MATCH(D{n},LOC_NOME,0))", fmt["rs"], r.valor)
        else:
            ws.write_number(i, 5, r.valor, fmt["rs"])
        cpa_f = f"{float(r.credito_pc_atual)!r}" if pd.notna(getattr(r, "cpa_efd", np.nan)) else _LOOK_T("D", "T_CPA")   # depreciação: EFD
        F = [(6, _LOOK_T("D", "T_CRED"), r.creditavel, "pct"), (7, cpa_f, r.credito_pc_atual, "pct"),
             (8, _LOOK_T("D", "T_PCE"), r.pc_embutido, "pct2"), (9, _LOOK_T("D", "T_II"), r.iss_icms_embutido, "pct2"),
             (10, _LOOK_T("D", "T_RED"), r.reducao, "pct"), (11, _LOOK_P("E", "P_CBSIBS"), r.cbs_ibs, "pct2"),
             (12, _LOOK_P("E", "P_PCV"), r.pis_cofins_vigente, "int"), (13, _LOOK_P("E", "P_FICMS"), r.fator_icms, "pct"),
             (14, _LOOK_P("E", "P_TESTE"), r.teste, "int"), (15, "IF(O{n}=1,0,IF(COUNTIFS(AE_TRAT,D{n},AE_ANO,E{n})>0,SUMIFS(AE_ALIQ,AE_TRAT,D{n},AE_ANO,E{n}),L{n}*(1-K{n})))", r.k, "pct2"),
             (16, "-F{n}", -r.valor, "rs"), (17, "1/(1-PC_CHEIO*H{n}*AE{n})", r.g0, "mult"), (18, "Q{n}*R{n}", r.pago_hoje, "rs"),
             (19, "S{n}*PC_CHEIO*H{n}*AE{n}", r.cred_pc_hoje, "rs"), (20, "S{n}*(1-I{n}-J{n})", r.preco_liquido, "rs"),
             (21, "U{n}/(1-I{n}*M{n}-J{n}*N{n})", r.pago_ano, "rs"), (22, "P{n}*V{n}*(1-J{n}*N{n})", r.ibs_cbs_cobrado_pleno, "rs"),
             (23, "G{n}*W{n}", r.cred_ibs_cbs_pleno, "rs"), (24, "PC_CHEIO*H{n}*M{n}*V{n}*AE{n}", r.cred_pc_ano, "rs"),
             (25, "Q{n}+(V{n}+W{n}-X{n}-Y{n}-Q{n})*AC{n}+AI{n}", r.custo_ano, "rs"), (26, "-Z{n}", r.valor_A, "rs"),
             (27, "AA{n}-F{n}", r.efeito_A, "rs"),
             (28, 'IF(OR(D{n}="deprec_bens",D{n}="deprec_benfeitorias",D{n}="deprec_software"),MIN(MAX(E{n}-2026,0)*RENOV,1),1)', r.frac, "pct"),
             (29, "X{n}*AC{n}", r.cred_ibs_cbs, "rs"),
             (30, _LOOK_T("D", "T_BCP"), r.base_cred_pc, "pct"), (31, _LOOK_T("D", "T_EST"), r.estorno_mix, "int"),
             (32, _LOOK_T("D", "T_EICMS"), r.estorno_icms_hoje, "int"), (33, _LOOK_P("E", "P_MIX"), r.mix_credito, "pct2"),
             (34, "AJ{n}+AK{n}", r.estorno, "rs"), (35, "Q{n}*AF{n}*AH{n}", r.estorno_ibs_cbs, "rs"),
             (36, "-Q{n}*AF{n}*AG{n}*MIX_ICMS0*(1-N{n})", r.estorno_icms_var, "rs")]
        for j, f_, v, fm in F:
            _f(ws, i, j, "=" + f_.format(n=n), fmt[fm], v)
    if len(x):
        ws.autofilter(3, 0, 3 + len(x), len(cab) - 1)
    return 4, 3 + len(x)


def _aba_calc_receitas(wb, fmt, calc, a0) -> tuple[int, int]:
    ws = wb.get_worksheet_by_name(ABA_CR)
    ws.write(0, 0, "Cálculo por conta e ano – outras receitas (débito de IBS/CBS por fora)", fmt["tit"])
    ws.write(1, 0, "Receita bruta estática: o cliente paga o mesmo valor total, que passa a incluir o IBS/CBS – a receita líquida cai.",
             fmt["sub"])
    cab = ["Conta", "Descrição", "Grupo da DRE", "Tratamento", "Ano", f"Valor contábil {a0} (receita)", "Creditável", "Crédito PIS/COFINS hoje",
           "PIS/COFINS embutido", "ISS embutido", "Redução", "CBS + IBS do ano", "PIS/COFINS vigente", "Fator do ICMS/ISS", "Teste (1 = sim)",
           "k = alíquota efetiva", f"Líquido no ano-base", "Base sem IBS/CBS", "Débito de IBS/CBS", "Líquido no ano",
           "Valor no ano (DRE)", "Estorno do crédito (1 = sim)", "Mix de crédito IBS/CBS do ano", "Redução do crédito das compras (verba-desconto)"]
    _cabecalho_calculo(ws, fmt, cab, [13, 34, 24, 20, 6, 15] + [10] * 10 + [14] * 8)
    x = calc[calc["tipo"] == "receita"].reset_index(drop=True)
    for i, r in enumerate(x.itertuples(), 4):
        n = i + 1
        ws.write(i, 0, r.conta); ws.write(i, 1, r.descricao); ws.write(i, 2, r.grupo_dre); ws.write(i, 3, r.tratamento)
        ws.write_number(i, 4, r.ano, fmt["int"]); ws.write_number(i, 5, r.valor, fmt["rs"])
        F = [(6, _LOOK_T("D", "T_CRED"), r.creditavel, "pct"), (7, _LOOK_T("D", "T_CPA"), r.credito_pc_atual, "pct"),
             (8, _LOOK_T("D", "T_PCE"), r.pc_embutido, "pct2"), (9, _LOOK_T("D", "T_II"), r.iss_icms_embutido, "pct2"),
             (10, _LOOK_T("D", "T_RED"), r.reducao, "pct"), (11, _LOOK_P("E", "P_CBSIBS"), r.cbs_ibs, "pct2"),
             (12, _LOOK_P("E", "P_PCV"), r.pis_cofins_vigente, "int"), (13, _LOOK_P("E", "P_FICMS"), r.fator_icms, "pct"),
             (14, _LOOK_P("E", "P_TESTE"), r.teste, "int"), (15, "IF(O{n}=1,0,IF(COUNTIFS(AE_TRAT,D{n},AE_ANO,E{n})>0,SUMIFS(AE_ALIQ,AE_TRAT,D{n},AE_ANO,E{n}),L{n}*(1-K{n})))", r.k, "pct2"),
             (16, "F{n}*(1-I{n}-J{n})", r.liq_base, "rs"), (17, "F{n}/(1+P{n}*(1-J{n}*N{n}))", r.base_A, "rs"),
             (18, "P{n}*R{n}*(1-J{n}*N{n})", r.deb_A, "rs"), (19, "R{n}*(1-I{n}*M{n}-J{n}*N{n})", r.liq_A, "rs"),
             (20, "F{n}+T{n}-Q{n}-X{n}", r.valor_A, "rs"), (21, _LOOK_T("D", "T_EST"), r.estorno_mix, "int"),
             (22, _LOOK_P("E", "P_MIX"), r.mix_credito, "pct2"), (23, "F{n}*V{n}*W{n}", r.estorno_receita, "rs")]
        for j, f_, v, fm in F:
            _f(ws, i, j, "=" + f_.format(n=n), fmt[fm], v)
    if len(x):
        ws.autofilter(3, 0, 3 + len(x), len(cab) - 1)
    return 4, 3 + len(x)


def _aba_calc_demais(wb, fmt, calc, a0) -> tuple[int, int]:
    ws = wb.get_worksheet_by_name(ABA_CO)
    ws.write(0, 0, "Cálculo por conta e ano – ICMS não recuperável (× fator do ICMS) e contas sem efeito de IBS/CBS (valor contábil)", fmt["tit"])
    ws.write(1, 0, "Sem efeito: folha, tributos e taxas, provisões, financeiro, IFRS 16, aluguel de PF, condomínio, IR/CSLL e contas a identificar.", fmt["sub"])
    cab = ["Conta", "Descrição", "Grupo da DRE", "Tratamento", "Ano", f"Valor contábil {a0}", "Tipo", "Fator do ICMS", "Valor no ano (DRE)"]
    for j, (c, w_) in enumerate(zip(cab, [13, 34, 24, 20, 6, 15, 12, 10, 15])):
        ws.write(3, j, c, fmt["hd"] if j < 7 else fmt["hd2"]); ws.set_column(j, j, w_)
    x = calc[calc["tipo"].isin(["icms_custo", "sem_efeito", "nao_recorrente"])].reset_index(drop=True)
    for i, r in enumerate(x.itertuples(), 4):
        n = i + 1
        ws.write(i, 0, r.conta); ws.write(i, 1, r.descricao); ws.write(i, 2, r.grupo_dre); ws.write(i, 3, r.tratamento)
        ws.write_number(i, 4, r.ano, fmt["int"]); ws.write_number(i, 5, r.valor, fmt["rs"]); ws.write(i, 6, r.tipo)
        _f(ws, i, 7, "=" + _LOOK_P("E", "P_FICMS").format(n=n), fmt["pct"], r.fator_icms)
        _f(ws, i, 8, f'=IF(G{n}="icms_custo",F{n}*H{n},F{n})', fmt["rs"], r.valor_A)
    if len(x):
        ws.autofilter(3, 0, 3 + len(x), len(cab) - 1)
    ws.freeze_panes(4, 2)
    return 4, 3 + len(x)


def _aba_operacao(wb, fmt, R, anos, a0) -> dict:
    """Operação: ECD do ano-base × variação do módulo 1. Devolve {chave: linha} para as referências da DRE e da apuração."""
    ws = wb.get_worksheet_by_name(ABA_OP)
    op, m1 = R["op"], R["m1"]
    ws.write(0, 0, "Operação (vendas, tributos sobre vendas e CMV): ECD do ano-base projetada pela variação simulada no módulo 1", fmt["tit"])
    ws.write(1, 0, f"Linha do ano = valor contábil de {a0} × (linha simulada do ano ÷ linha simulada de {a0}). Receita bruta estática "
                   "(preço ao cliente mantido).", fmt["sub"])
    ws.set_column(0, 0, 58); ws.set_column(1, len(anos) + 1, 18)
    ws.write(3, 0, "Linha", fmt["hd"]); ws.write(3, 1, f"Contábil {a0}", fmt["hd"])
    for j, a in enumerate(anos, 2):
        ws.write_number(3, j, a, fmt["hd"])
    L = {}
    lin = [4]

    def sec(t):
        lin[0] += 1; ws.write(lin[0], 0, t, fmt["sec"]); lin[0] += 1

    def val(chave, rot, base, serie, f="rs"):
        i = lin[0]; L[chave] = i
        ws.write(i, 0, rot)
        if base is not None:
            ws.write_number(i, 1, float(base), fmt[f])
        for j, a in enumerate(anos, 2):
            ws.write_number(i, j, float(serie[a]), fmt[f])
        lin[0] += 1

    def frm(chave, rot, gera, serie, f="rs", base_f=None, base_v=None, sub=False):
        i = lin[0]; L[chave] = i
        ws.write(i, 0, rot, fmt["sub_tx"] if sub else None)
        ff = fmt["sub_rs"] if sub and f == "rs" else fmt[f]
        if base_f:
            _f(ws, i, 1, "=" + base_f, ff, base_v)
        for j, a in enumerate(anos, 2):
            c = xl_col_to_name(j)
            _f(ws, i, j, "=" + gera(c), ff, serie[a])
        lin[0] += 1

    C = lambda k, c: f"{c}{L[k] + 1}"            # célula da linha k na coluna c
    B_ = lambda k: f"$B${L[k] + 1}"
    C0 = lambda k: f"$C${L[k] + 1}"              # coluna do ano-base
    base = op["base"]; fat = op["fatores"]; A = op["A"]; ap = op["apuracao"]
    sec("1 · Módulo 1 – simulação das vendas e compras (base com custo)")
    val("s_rb", "Receita bruta de vendas", None, m1["receita_bruta"])
    for k, rot, c in (("s_icms", "ICMS sobre vendas", "icms_debito"), ("s_pc", "PIS/COFINS sobre vendas", "pis_cofins_debito"),
                      ("s_ipi", "IPI sobre vendas", "ipi_debito"), ("s_cbs", "CBS sobre vendas", "cbs_debito"), ("s_ibs", "IBS sobre vendas", "ibs_debito")):
        val(k, rot, None, m1[c])
    frm("s_trib", "Tributos sobre vendas (soma)", lambda c: f"SUM({C('s_icms', c)}:{C('s_ibs', c)})", fat["trib_sim"])
    val("s_rl", "Receita líquida", None, m1["receita_liquida"])
    val("s_cmv", "CMV (líquido de créditos)", None, m1["cmv"])
    val("s_cred_ic", "Créditos de CBS + IBS nas compras", None, m1["cbs_credito"] + m1["ibs_credito"])
    val("s_cred_at", "Créditos de ICMS + PIS/COFINS nas compras", None, m1["icms_credito"] + m1["pis_cofins_credito"])
    val("s_cred_icms", "   dos quais: créditos de ICMS nas compras", None, m1["icms_credito"])
    sec(f"2 · Contas de operação da ECD de {a0} (aba Vínculo de contas: tratamento “operacao”)")
    for k, rot in (("c_rb", "Receita bruta de vendas (contábil)"), ("c_trib", "Tributos sobre vendas (contábil)"),
                   ("c_dev", "Devoluções e cancelamentos (contábil)"), ("c_cmv", "CMV (contábil, com perdas e bonificações)"),
                   ("c_perdas", "   das quais: perdas de estoque (base do estorno de crédito; 0 = estorno desligado)")):
        i = lin[0]; L[k] = i; ws.write(i, 0, rot)
        ws.write_number(i, 1, {"c_rb": base["receita"], "c_trib": base["tributo"], "c_dev": base["devolucao"], "c_cmv": base["cmv"],
                               "c_perdas": base.get("perdas", 0.0)}[k], fmt["rs"])
        lin[0] += 1
    sec(f"3 · Fatores de variação (simulado do ano ÷ simulado de {a0})")
    frm("f_rb", "Receita bruta", lambda c: f"{C('s_rb', c)}/{C0('s_rb')}", fat["f_rb"], "mult")
    frm("f_trib", "Tributos sobre vendas", lambda c: f"{C('s_trib', c)}/{C0('s_trib')}", fat["f_trib"], "mult")
    frm("f_cmv", "CMV", lambda c: f"{C('s_cmv', c)}/{C0('s_cmv')}", fat["f_cmv"], "mult")
    for cen, O in (("A", A),):
        sec(f"4 · Receita bruta estática – {CENARIOS[cen]} (escala contábil)")
        p = cen.lower() + "_"
        frm(p + "rb", "Receita bruta de vendas", lambda c: f"{B_('c_rb')}*{C('f_rb', c)}", O["receita_bruta"])
        for k, s in (("icms", "s_icms"), ("pc", "s_pc"), ("ipi", "s_ipi"), ("cbs", "s_cbs"), ("ibs", "s_ibs")):
            rot = {"icms": "(−) ICMS", "pc": "(−) PIS/COFINS", "ipi": "(−) IPI", "cbs": "(−) CBS", "ibs": "(−) IBS"}[k] + " sobre vendas"
            frm(p + k, rot, lambda c, s=s: f"IF({C('s_trib', c)}=0,0,{B_('c_trib')}*{C('f_trib', c)}*{C(s, c)}/{C('s_trib', c)})",
                O[{"pc": "pis_cofins"}.get(k, k)])
        frm(p + "dev", "(−) Devoluções e cancelamentos", lambda c: f"{B_('c_dev')}*{C('f_rb', c)}", O["devolucao"])
        frm(p + "rl", "(=) Receita líquida de vendas", lambda c, p=p: f"SUM({C(p + 'rb', c)}:{C(p + 'dev', c)})", O["receita_liquida"], sub=True)
        frm(p + "cmv", "(−) CMV", lambda c: f"{B_('c_cmv')}*{C('f_cmv', c)}", O["cmv"])
        for lab, dl in op.get("cmv_linhas", {}).items():          # DRE gerencial: CMV contábil por linha do cliente × variação do CMV
            i = lin[0]; L[p + "c:" + lab] = i
            ws.write(i, 0, f"   CMV – {dl['grupo']} / {dl.get('rotulo') or lab}")
            ws.write_number(i, 1, dl["base"], fmt["rs"])
            for j, a in enumerate(anos, 2):
                c = xl_col_to_name(j)
                _f(ws, i, j, f"=$B${i + 1}*{C('f_cmv', c)}", fmt["rs"], O["c:" + lab][a])
            lin[0] += 1
        ano_ = lambda c: f"{c}$4"
        frm(p + "est_ic", "   Estorno de crédito de IBS/CBS sobre as perdas (perdas × mix do ano)",
            lambda c: f"{B_('c_perdas')}*INDEX(P_MIX,MATCH({ano_(c)},P_ANO,0))", O["estorno_perdas_ibs_cbs"])
        frm(p + "est_icms", "   Estorno de ICMS de hoje que cai com o ICMS (perdas × mix de ICMS do ano-base × (1 − fator do ICMS))",
            lambda c: f"-{B_('c_perdas')}*E_ICMS_PERDAS*MIX_ICMS0*(1-INDEX(P_FICMS,MATCH({ano_(c)},P_ANO,0)))", O["estorno_perdas_icms_var"])
        frm(p + "est", "(−) Estorno de crédito sobre perdas de estoque", lambda c, p=p: f"{C(p + 'est_ic', c)}+{C(p + 'est_icms', c)}",
            O["estorno_perdas"])
        frm(p + "lb", "(=) Lucro bruto", lambda c, p=p: f"{C(p + 'rl', c)}+{C(p + 'cmv', c)}+{C(p + 'est', c)}", O["lucro_bruto"], sub=True)
    sec("5 · Apuração da operação na escala contábil (débitos pela escala dos tributos; créditos pela escala do CMV)")
    frm("esc_deb", "Escala dos débitos = receita contábil ÷ receita simulada", lambda c: f"{B_('c_rb')}/{C0('s_rb')}",
        pd.Series(op["esc_deb"], index=anos), "mult")
    frm("esc_cred", "Escala dos créditos = a mesma dos débitos (cobertura de receita)", lambda c: f"{B_('c_rb')}/{C0('s_rb')}",
        pd.Series(op["esc_cred"], index=anos), "mult")
    frm("ap_deb_ic", "Débitos de CBS + IBS sobre vendas", lambda c: f"({C('s_cbs', c)}+{C('s_ibs', c)})*{C('esc_deb', c)}",
        ap["deb_ibs_cbs_vendas"])
    frm("ap_deb_at", "Débitos de ICMS + PIS/COFINS sobre vendas", lambda c: f"({C('s_icms', c)}+{C('s_pc', c)})*{C('esc_deb', c)}",
        ap["deb_atual_vendas"])
    frm("ap_cred_ic", "Créditos de CBS + IBS nas compras", lambda c: f"{C('s_cred_ic', c)}*{C('esc_cred', c)}", ap["cred_ibs_cbs_compras"])
    frm("ap_cred_at", "Créditos de ICMS + PIS/COFINS nas compras", lambda c: f"{C('s_cred_at', c)}*{C('esc_cred', c)}", ap["cred_atual_compras"])
    ws.freeze_panes(4, 1)
    return L


def _aba_dre(wb, fmt, R, cen, anos, a0, L_op, faixas) -> dict:
    """DRE com fórmulas: operação da aba Operação; grupos por SOMASES nas abas de cálculo; subtotais até o resultado operacional."""
    ws = wb.get_worksheet_by_name(ABA_DRE[cen])
    dre = R[cen]["dre"]
    ws.write(0, 0, f"DRE consolidada – {CENARIOS[cen]}", fmt["tit"])
    ws.write(1, 0, f"ECD de {a0} (cenário atual) e evolução ano a ano com a reforma: operação (módulo 1) + outras despesas e receitas (módulo 2). "
                   "Valores em R$. Clique nas células para ver a origem do cálculo.", fmt["sub"])
    ws.set_column(0, 0, 50); ws.set_column(1, len(anos), 18); ws.set_column(len(anos) + 1, len(anos) + 1, 110)
    h = 3
    ws.write(h, 0, "Linha", fmt["hd"])
    for j, a in enumerate(anos, 1):
        ws.write_number(h, j, a, fmt["hd"])
    ws.write(h, len(anos) + 1, "O que gera o impacto", fmt["hd"])
    p = cen.lower() + "_"
    mapa_op = {"rb": "rb", "icms": "icms", "pc": "pc", "ipi": "ipi", "cbs": "cbs", "ibs": "ibs", "dev": "dev", "rl": "rl", "cmv": "cmv", "est": "est",
               "lb": "lb"}
    L = {r_.chave: i_ for i_, r_ in enumerate(dre.itertuples(), h + 1)}      # linhas de grupo somam linhas abaixo delas
    (d0, d1), (r0, r1), (o0, o1) = faixas["CD"], faixas["CR"], faixas["CO"]
    col_cr = 20 if cen == "A" else 24
    subt = []
    for i, r in enumerate(dre.itertuples(), h + 1):
        L[r.chave] = i
        sub = r.tipo == "subtotal"
        ws.write(i, 0, ("    " if r.nivel == 2 else "") + r.linha, fmt["sub_tx"] if sub else None)
        for j, a in enumerate(anos, 1):
            c = xl_col_to_name(j); cab = f"{c}${h + 1}"
            v = dre.at[r.Index, a]
            k = r.chave
            soma = str(getattr(r, "soma", "") or "") if "soma" in dre.columns else ""
            if soma and soma != "nan":
                f_ = "=" + "+".join(f"{c}{L[x] + 1}" for x in soma.split("|"))
            elif k in mapa_op:
                f_ = "=" + _ref(ABA_OP, L_op[p + mapa_op[k]], j + 1, abs_=False)
            elif k.startswith("c:"):
                f_ = "=" + _ref(ABA_OP, L_op[p + k], j + 1, abs_=False)
            elif k.startswith("g:"):
                gtxt = _crit(k[2:])
                f_ = (f"=SUMIFS({_colref(ABA_CD, 26, d0, d1)},{_colref(ABA_CD, 2, d0, d1)},{gtxt},{_colref(ABA_CD, 4, d0, d1)},{cab})"
                      f"+SUMIFS({_colref(ABA_CR, col_cr, r0, r1)},{_colref(ABA_CR, 2, r0, r1)},{gtxt},{_colref(ABA_CR, 4, r0, r1)},{cab})"
                      f"+SUMIFS({_colref(ABA_CO, 8, o0, o1)},{_colref(ABA_CO, 2, o0, o1)},{gtxt},{_colref(ABA_CO, 4, o0, o1)},{cab})")
            elif k == "ebitda":
                linhas_g = [L[x] for x in L if x.startswith("g:") and x != "g:" + GRUPO_DEPREC]
                f_ = f"={c}{L['lb'] + 1}" + "".join(f"+{c}{x + 1}" for x in linhas_g)
            elif k == "ebit":
                f_ = f"={c}{L['ebitda'] + 1}+{c}{L['g:' + GRUPO_DEPREC] + 1}" if "g:" + GRUPO_DEPREC in L else f"={c}{L['ebitda'] + 1}"
            else:
                f_ = None
            ff = fmt["sub_rs"] if sub else fmt["rs"]
            if f_ is None:
                ws.write_number(i, j, float(v), ff)
            else:
                _f(ws, i, j, f_, ff, v)
        ws.write(i, len(anos) + 1, r.explicacao or "", fmt["expl"])
    # indicadores rápidos abaixo
    i = h + len(dre) + 2
    ws.write(i, 0, "Margens (% da receita líquida de vendas)", fmt["sec"])
    for rot, k in (("Margem bruta", "lb"), ("Margem EBITDA", "ebitda"), ("Margem operacional (EBIT)", "ebit")):
        i += 1
        ws.write(i, 0, rot)
        for j, a in enumerate(anos, 1):
            c = xl_col_to_name(j)
            vv = dre.loc[dre["chave"] == k, a].iloc[0] / dre.loc[dre["chave"] == "rl", a].iloc[0]
            _f(ws, i, j, f"={c}{L[k] + 1}/{c}{L['rl'] + 1}", fmt["pct"], vv)
    i += 1; ws.write(i, 0, "Variação do resultado operacional (EBIT) frente ao ano-base")
    for j, a in enumerate(anos, 1):
        c = xl_col_to_name(j)
        vv = dre.loc[dre["chave"] == "ebit", a].iloc[0] - dre.loc[dre["chave"] == "ebit", anos[0]].iloc[0]
        _f(ws, i, j, f"={c}{L['ebit'] + 1}-$B{L['ebit'] + 1}", fmt["rs"], vv)
    ws.freeze_panes(h + 1, 1)
    return L


def _aba_apuracao(wb, fmt, R, anos, a0, L_op, faixas) -> dict:
    ws = wb.get_worksheet_by_name(ABA_AP)
    ws.write(0, 0, "Apuração dos tributos sobre o consumo – crédito adicional sobre outras despesas e débito sobre outras receitas", fmt["tit"])
    ws.write(1, 0, "Operação na escala contábil (aba Operação) + crédito de IBS/CBS das despesas e débito das outras receitas (abas de cálculo). "
                   "Positivo = a recolher; crédito adicional = IBS/CBS das despesas + PIS/COFINS do ano − PIS/COFINS que já se credita hoje.", fmt["sub"])
    ws.set_column(0, 0, 62); ws.set_column(1, len(anos), 18)
    (d0, d1), (r0, r1) = faixas["CD"], faixas["CR"]
    out = {}
    lin = 3
    for cen in CENARIOS:
        ap = R[cen]["apuracao"]
        ws.write(lin, 0, CENARIOS[cen], fmt["sec"]); lin += 1
        ws.write(lin, 0, "Linha", fmt["hd"])
        for j, a in enumerate(anos, 1):
            ws.write_number(lin, j, a, fmt["hd"])
        h = lin; lin += 1
        L = {}

        def row(k, rot, gera, serie, sub=False):
            nonlocal lin
            L[k] = lin
            ws.write(lin, 0, rot, fmt["sub_tx"] if sub else None)
            for j, a in enumerate(anos, 1):
                c = xl_col_to_name(j)
                _f(ws, lin, j, "=" + gera(c, j), fmt["sub_rs"] if sub else fmt["rs"], serie[a])
            lin += 1

        cab = lambda c: f"{c}${h + 1}"
        fb = lambda c, j: ""
        row("deb_v", "Débitos de CBS + IBS sobre vendas", lambda c, j: _ref(ABA_OP, L_op["ap_deb_ic"], j + 1, abs_=False) + fb(c, j),
            ap["deb_ibs_cbs_vendas"])
        col_deb = 18
        row("deb_o", "(+) Débitos de CBS + IBS sobre outras receitas",
            lambda c, j: f"SUMIFS({_colref(ABA_CR, col_deb, r0, r1)},{_colref(ABA_CR, 4, r0, r1)},{cab(c)})", ap["deb_ibs_cbs_outras"])
        row("cred_c", "(−) Créditos de CBS + IBS nas compras", lambda c, j: "-" + _ref(ABA_OP, L_op["ap_cred_ic"], j + 1, abs_=False),
            -ap["cred_ibs_cbs_compras"])
        row("cred_d", "(−) Créditos de CBS + IBS sobre outras despesas",
            lambda c, j: f"-SUMIFS({_colref(ABA_CD, 29, d0, d1)},{_colref(ABA_CD, 4, d0, d1)},{cab(c)})", -ap["cred_ibs_cbs_despesas"])
        row("est_ic", "(+) Estorno de créditos de CBS + IBS (perdas de estoque, doações, verbas-desconto)",
            lambda c, j: (f"-{_ref(ABA_OP, L_op['a_est_ic'], j + 1, abs_=False)}"
                          f"+SUMIFS({_colref(ABA_CD, 35, d0, d1)},{_colref(ABA_CD, 4, d0, d1)},{cab(c)})"
                          f"+SUMIFS({_colref(ABA_CR, 23, r0, r1)},{_colref(ABA_CR, 4, r0, r1)},{cab(c)})"), ap["estorno_ibs_cbs"])
        row("ic", "(=) CBS + IBS a recolher", lambda c, j: f"SUM({c}{L['deb_v'] + 1}:{c}{L['est_ic'] + 1})", ap["ibs_cbs_recolher"], sub=True)
        row("deb_at", "Débitos de ICMS + PIS/COFINS sobre vendas", lambda c, j: _ref(ABA_OP, L_op["ap_deb_at"], j + 1, abs_=False) + fb(c, j),
            ap["deb_atual_vendas"])
        row("cred_at", "(−) Créditos de ICMS + PIS/COFINS nas compras", lambda c, j: "-" + _ref(ABA_OP, L_op["ap_cred_at"], j + 1, abs_=False),
            -ap["cred_atual_compras"])
        row("cred_pc", "(−) Créditos de PIS/COFINS sobre despesas (enquanto existir)",
            lambda c, j: f"-SUMIFS({_colref(ABA_CD, 24, d0, d1)},{_colref(ABA_CD, 4, d0, d1)},{cab(c)})", -ap["cred_pc_despesas_ano"])
        row("est_icms", "(−) Estorno de ICMS de hoje que cai com o ICMS (perdas e doações)",
            lambda c, j: (f"-{_ref(ABA_OP, L_op['a_est_icms'], j + 1, abs_=False)}"
                          f"+SUMIFS({_colref(ABA_CD, 36, d0, d1)},{_colref(ABA_CD, 4, d0, d1)},{cab(c)})"), ap["estorno_icms_var"])
        row("at", "(=) ICMS + PIS/COFINS a recolher", lambda c, j: f"SUM({c}{L['deb_at'] + 1}:{c}{L['est_icms'] + 1})", ap["atual_recolher"], sub=True)
        row("tot", "(=) Total de tributos sobre o consumo a recolher", lambda c, j: f"{c}{L['ic'] + 1}+{c}{L['at'] + 1}", ap["total_recolher"], sub=True)
        lin += 1
        row("hoje", "Crédito de PIS/COFINS que as despesas geram hoje (referência)",
            lambda c, j: f"SUMIFS({_colref(ABA_CD, 19, d0, d1)},{_colref(ABA_CD, 4, d0, d1)},{cab(c)})", ap["cred_pc_despesas_hoje"])
        row("adic", "(=) Crédito adicional líquido sobre despesas (IBS/CBS + PIS/COFINS do ano − PIS/COFINS de hoje)",
            lambda c, j: f"-{c}{L['cred_d'] + 1}-{c}{L['cred_pc'] + 1}-{c}{L['hoje'] + 1}", ap["credito_adicional"], sub=True)
        out[cen] = L
        lin += 2
    ws.freeze_panes(0, 1)
    return out


def _aba_indicadores(wb, fmt, R, anos, a0, L_dre, L_ap, faixas):
    ws = wb.get_worksheet_by_name(ABA_IND)
    ws.write(0, 0, "Indicadores do impacto da reforma – receita bruta estática (preço ao cliente mantido)", fmt["tit"])
    ws.set_column(0, 0, 66); ws.set_column(1, len(anos), 17)
    lin = 2
    for cen in CENARIOS:
        D = ABA_DRE[cen]; Ld = L_dre[cen]; La = L_ap[cen]
        ind = R[cen]["indicadores"].set_index("indicador")
        ws.write(lin, 0, CENARIOS[cen], fmt["sec"]); lin += 1
        ws.write(lin, 0, "Indicador", fmt["hd"])
        for j, a in enumerate(anos, 1):
            ws.write_number(lin, j, a, fmt["hd"])
        lin += 1
        dref = lambda k, j: _ref(D, Ld[k], j, abs_=False)
        d0 = lambda k: _ref(D, Ld[k], 1)
        aref = lambda k, j: _ref(ABA_AP, La[k], j, abs_=False)
        grupos = [k for k in Ld if k.startswith("g:")]
        o0, o1 = faixas["CO"]
        trib = [k for k in ("icms", "pc", "ipi", "cbs", "ibs") if k in Ld]
        tv = lambda j: "(" + "+".join(dref(k, j) for k in trib) + ")"
        defs = [("Receita bruta de vendas", lambda j: dref("rb", j), "rs"),
                ("Tributos sobre vendas", lambda j: tv(j), "rs"),
                ("Receita líquida de vendas", lambda j: dref("rl", j), "rs"),
                ("Variação da receita líquida frente ao ano-base", lambda j: f"{dref('rl', j)}-{d0('rl')}", "rs"),
                ("Lucro bruto", lambda j: dref("lb", j), "rs"),
                ("Margem bruta (% da receita líquida)", lambda j: f"{dref('lb', j)}/{dref('rl', j)}", "pct"),
                ("Variação do lucro bruto frente ao ano-base", lambda j: f"{dref('lb', j)}-{d0('lb')}", "rs"),
                ("EBITDA", lambda j: dref("ebitda", j), "rs"),
                ("Margem EBITDA (% da receita líquida)", lambda j: f"{dref('ebitda', j)}/{dref('rl', j)}", "pct"),
                ("Variação do EBITDA frente ao ano-base", lambda j: f"{dref('ebitda', j)}-{d0('ebitda')}", "rs"),
                ("Resultado operacional (EBIT)", lambda j: dref("ebit", j), "rs"),
                ("Margem operacional – EBIT (% da receita líquida)", lambda j: f"{dref('ebit', j)}/{dref('rl', j)}", "pct"),
                ("Variação do EBIT frente ao ano-base", lambda j: f"{dref('ebit', j)}-{d0('ebit')}", "rs"),
                ("Crédito de IBS/CBS sobre outras despesas", lambda j: f"-{aref('cred_d', j)}", "rs"),
                ("Ganho no resultado das outras despesas e receitas",
                 lambda j: ("+".join(dref(k, j) for k in grupos) + "-(" + "+".join(_ref(D, Ld[k], 1) for k in grupos) + ")") if grupos else "0",
                 "rs"),
                ("Crédito adicional líquido sobre despesas – caixa (IBS/CBS − PIS/COFINS de hoje)", lambda j: aref("adic", j), "rs"),
                ("Débito de IBS/CBS sobre outras receitas", lambda j: aref("deb_o", j), "rs"),
                ("Tributos sobre o consumo recolhidos pela empresa (ICMS, PIS/COFINS, CBS, IBS)", lambda j: aref("tot", j), "rs"),
                ("Tributos recolhidos pela empresa (% da receita bruta)", lambda j: f"{aref('tot', j)}/{dref('rb', j)}", "pct"),
                ("Carga sobre o preço ao consumidor (débitos ÷ receita bruta)",
                 lambda j: "(-(" + "+".join(dref(k, j) for k in trib) + f")+{aref('deb_o', j)})/{dref('rb', j)}", "pct")]
        for rot, g, f_ in defs:
            ws.write(lin, 0, rot)
            for j, a in enumerate(anos, 1):
                _f(ws, lin, j, "=" + g(j), fmt[f_], ind.at[rot, a])
            lin += 1
        lin += 2
    ws.freeze_panes(0, 1)


def _aba_grupos(wb, fmt, R, anos, a0, faixas):
    """Crédito e débito por grupo da DRE (o que gera crédito, o que gera débito), com SOMASES."""
    ws = wb.get_worksheet_by_name("Crédito e débito por grupo")
    calc = R["calc"]
    ws.write(0, 0, "Onde está o crédito e o débito de IBS/CBS – por grupo da DRE e ano", fmt["tit"])
    ws.write(1, 0, "Crédito sobre outras despesas (reduz o tributo a recolher) e débito sobre outras receitas; referência: crédito de PIS/COFINS "
                   "que as mesmas despesas geram hoje.", fmt["sub"])
    ws.set_column(0, 0, 34); ws.set_column(1, 2 + 2 * len(anos), 16)
    (d0, d1), (r0, r1) = faixas["CD"], faixas["CR"]
    grupos = [g for g in ORDEM_GRUPOS if g in set(calc["grupo_dre"])] + sorted(set(calc["grupo_dre"]) - set(ORDEM_GRUPOS) - {GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO})
    lin = 3
    for titulo, col_v, aba, fa, chave in (("Crédito de IBS/CBS sobre outras despesas", 29, ABA_CD, (d0, d1), "cred_ibs_cbs"),
                                          ("Débito de IBS/CBS sobre outras receitas", 18, ABA_CR, (r0, r1), "deb_A")):
        ws.write(lin, 0, titulo, fmt["sec"]); lin += 1
        ws.write(lin, 0, "Grupo da DRE", fmt["hd"]); ws.write(lin, 1, f"Crédito PIS/COFINS hoje" if chave == "cred_ibs_cbs" else "", fmt["hd"])
        for j, a in enumerate(anos, 2):
            ws.write_number(lin, j, a, fmt["hd"])
        h = lin; lin += 1
        piv = calc.pivot_table(index="grupo_dre", columns="ano", values=chave, aggfunc="sum").reindex(columns=anos).fillna(0.0)
        hoje = calc[(calc["tipo"] == "despesa") & (calc["ano"] == anos[0])].groupby("grupo_dre")["cred_pc_hoje"].sum()
        gs = [g for g in grupos if g in piv.index and piv.loc[g].abs().sum() > 0.5]
        ini = lin
        for g in gs:
            ws.write(lin, 0, g)
            if chave == "cred_ibs_cbs":
                _f(ws, lin, 1, f"=SUMIFS({_colref(ABA_CD, 19, d0, d1)},{_colref(ABA_CD, 2, d0, d1)},$A{lin + 1},{_colref(ABA_CD, 4, d0, d1)},{a0})",
                   fmt["rs"], hoje.get(g, 0.0))
            for j, a in enumerate(anos, 2):
                c = xl_col_to_name(j)
                _f(ws, lin, j, f"=SUMIFS({_colref(aba, col_v, *fa)},{_colref(aba, 2, *fa)},$A{lin + 1},{_colref(aba, 4, *fa)},{c}${h + 1})",
                   fmt["rs"], piv.at[g, a])
            lin += 1
        ws.write(lin, 0, "Total", fmt["sub_tx"])
        for j in range(1 if chave == "cred_ibs_cbs" else 2, 2 + len(anos)):
            c = xl_col_to_name(j)
            tot = (hoje.reindex(gs).sum() if j == 1 else piv.loc[gs, anos[j - 2]].sum()) if gs else 0.0
            _f(ws, lin, j, f"=SUM({c}{ini + 1}:{c}{lin})", fmt["sub_rs"], tot)
        lin += 3
    ws.freeze_panes(0, 1)


def _aba_balanco(wb, fmt, R, anos, a0):
    """Tributos sobre o consumo a recuperar (ativo) e a recolher (passivo): posição atual da ECD e projeção por ano nos dois cenários."""
    ws = wb.get_worksheet_by_name("Tributos no balanço")
    bal, ct = R.get("balanco"), R.get("balanco_contas")
    ws.write(0, 0, "Tributos sobre o consumo no balanço – a recuperar (ativo) e a recolher (passivo), por tributo", fmt["tit"])
    if bal is None or bal.empty:
        ws.write(2, 0, "O balancete importado não traz as contas patrimoniais (ativo/passivo) – importe o balancete completo da ECD.", fmt["sub"])
        return
    per = ct["periodo"].max()
    notas = [f"Posição atual: saldo final de {per:%m/%Y} na ECD. Fora: retenções, IRPJ/CSLL, INSS, parcelamentos e depósitos judiciais.",
             "ICMS a recuperar acompanha o crédito de ICMS do ano; o saldo do fim de 2032 vira crédito a compensar com o IBS (EC 132/2023, "
             "em até 240 meses).",
             "PIS/COFINS a recuperar é compensado com a CBS a recolher de 2027; o restante vai para ressarcimento.",
             "CBS/IBS: a recolher = 1 mês do tributo líquido do ano; a recuperar = 2 meses do saldo credor, quando os créditos superam os "
             "débitos (ressarcimento em até 60 dias). ICMS e ISS a recolher acompanham o tributo líquido do ano."]
    for i, n in enumerate(notas, 1):
        ws.write(i, 0, n, fmt["sub"])
    ws.set_column(0, 0, 62); ws.set_column(1, len(anos) + 1, 17)
    lin = len(notas) + 2
    for cen in CENARIOS:
        ws.write(lin, 0, f"{CENARIOS[cen]} (R$)", fmt["sec"]); lin += 1
        ws.write(lin, 0, "Conta", fmt["hd"]); ws.write(lin, 1, f"ECD {per:%m/%Y}", fmt["hd"])
        for j, a in enumerate(anos, 2):
            ws.write_number(lin, j, a, fmt["hd"])
        lin += 1
        x = bal[bal["cenario"] == cen]
        for r in x.itertuples():
            tot = str(r.tributo).startswith(("Total", "Posição"))
            ws.write(lin, 0, ("" if tot else "    ") + f"{r.lado} – {r.tributo}" if not tot else r.tributo, fmt["sub_tx"] if tot else None)
            ws.write_number(lin, 1, float(r.atual), fmt["sub_rs"] if tot else fmt["rs"])
            for j, a in enumerate(anos, 2):
                ws.write_number(lin, j, float(getattr(r, f"_{list(x.columns).index(str(a)) + 1}")), fmt["sub_rs"] if tot else fmt["rs"])
            lin += 1
        lin += 2
    ws.write(lin, 0, f"Contas da ECD consideradas (saldo de {per:%m/%Y})", fmt["sec"]); lin += 1
    d = ct.rename(columns={"conta": "Conta", "descricao": "Descrição", "lado": "Lado", "tributo": "Tributo", "valor": "Saldo (R$)"})
    _tabela(ws, d[["Conta", "Descrição", "Lado", "Tributo", "Saldo (R$)"]], lin, fmt)
    ws.freeze_panes(0, 1)


def _aba_contas_identificar(wb, fmt, cl, a0):
    ai = contas_a_identificar(cl)
    ws = wb.get_worksheet_by_name("Contas a identificar")
    ws.write(0, 0, "Contas a identificar – pedimos que indiquem do que se trata cada conta", fmt["tit"])
    ws.write(1, 0, f"{len(ai)} conta(s). “A identificar”: mantidas no resultado pelo valor contábil de {a0}, sem efeito de IBS/CBS, até a "
                   "indicação. “Compensação”: fora do resultado. Preencha a coluna amarela.", fmt["sub"])
    tab = pd.DataFrame({"Conta": ai["conta"], "Descrição": ai["descricao"], "Contas superiores": ai["superiores"], "Meses": ai["meses"],
                        f"Valor {a0} (resultado)": ai["valor"],
                        "Situação": ai["tratamento"].map(lambda x: "A identificar" if x == A_IDENTIFICAR else "Compensação (fora do resultado)"),
                        "Do que se trata? (cliente)": ""})
    _tabela(ws, tab, 3, fmt, {"Meses": "int"}, {"Conta": 13, "Descrição": 42, "Contas superiores": 56, "Meses": 7,
                                                f"Valor {a0} (resultado)": 17, "Situação": 30, "Do que se trata? (cliente)": 60})
    for i in range(len(tab)):
        ws.write_blank(4 + i, len(tab.columns) - 1, None, fmt["edit"])
    if len(tab):
        ws.autofilter(3, 0, 3 + len(tab), len(tab.columns) - 1)
    ws.freeze_panes(4, 2)
    return int((cl["tratamento"] == A_IDENTIFICAR).sum())


def _aba_vinculo(wb, fmt, cl, cfg, a0, rv):
    ws = wb.get_worksheet_by_name(ABA_VINCULO)
    trat = tratamentos(cfg)
    ws.write(0, 0, "Vínculo das contas de resultado da ECD ao tratamento de IBS/CBS – revisão manual", fmt["tit"])
    lim = cfg.gerais_num("confianca_minima_despesas", 0.7)
    ws.write(1, 0, f"{rv['contas']} contas · {rv['a_revisar']} a revisar (confiança abaixo de {lim:.0%}: {rv['pct_a_revisar']:.1%} do valor) · confiança média "
                   f"ponderada pelo valor {rv['confianca_media']:.0%}. Para corrigir: preencha “{COL_TRAT_REV}” (e, se quiser, “{COL_GRUPO_REV}”) e importe "
                   "esta planilha no painel (módulo 2 › Importar revisão).", fmt["sub"])
    v = cl.copy()
    v["ordem_rev"] = (~v["revisar"]).astype(int)
    v = v.sort_values(["ordem_rev", "valor"], key=lambda s: s if s.name == "ordem_rev" else -s.abs())
    tab = pd.DataFrame({"Conta": v["conta"], "Descrição": v["descricao"], "Contas superiores": v["superiores"], "Meses": v["meses"],
                        f"Valor {a0} (resultado)": v["valor"], "Tratamento": v["tratamento"], "Grupo DRE": v["grupo_dre"],
                        "Confiança": v["confianca"], "Revisar": v["revisar"].map({True: "Sim", False: ""}), "Regra": v["regra"],
                        "Observação": v["observacao"], "Origem": v["origem"], COL_TRAT_REV: "", COL_GRUPO_REV: ""})
    if "ger_grupo" in v.columns:                     # DRE gerencial do cliente: grupo (T) e detalhamento (N) de cada conta
        tab.insert(7, "Grupo gerencial (cliente)", v["ger_grupo"].values)
        tab.insert(8, "Detalhamento gerencial (cliente)", v["ger_pacote"].values)
    lin = 3
    _tabela(ws, tab, lin, fmt, {"Confiança": "pct", "Meses": "int"},
            {"Conta": 13, "Descrição": 38, "Contas superiores": 46, "Meses": 7, f"Valor {a0} (resultado)": 16, "Tratamento": 22, "Grupo DRE": 26,
             "Confiança": 10, "Revisar": 8, "Regra": 34, "Observação": 50, "Origem": 13, COL_TRAT_REV: 22, COL_GRUPO_REV: 26,
             "Grupo gerencial (cliente)": 24, "Detalhamento gerencial (cliente)": 30})
    n = len(tab)
    jt, jg = list(tab.columns).index(COL_TRAT_REV), list(tab.columns).index(COL_GRUPO_REV)
    col_rev = xl_col_to_name(list(tab.columns).index("Revisar"))
    ws.conditional_format(lin + 1, 0, lin + n, len(tab.columns) - 3, {"type": "formula", "criteria": f'=${col_rev}{lin + 2}="Sim"', "format": fmt["rev"]})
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


def gerar(pasta: Path | str, destino: Path | str, cfg: Configuracao | None = None, cliente: str = "") -> dict:
    pasta = Path(pasta); cfg = cfg or Configuracao(projeto=pasta); destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    R = montar(pasta, cfg)
    cl, anos = R["cl"], R["anos"]
    a0 = anos[0]
    rv = resumo_vinculo(cl)
    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    fmt = _fmt(wb)
    loc = usa_classes_locacao(cfg)
    ordem = [ABA_DRE["A"], ABA_IND, ABA_AP, "Tributos no balanço", "Crédito e débito por grupo", ABA_OP, ABA_CD, ABA_CR, ABA_CO, ABA_PAR,
             ABA_PREM] + ([ABA_LOC] if loc else []) + ["Contas a identificar", ABA_VINCULO]
    for nome in ordem:                      # abas criadas na ordem de leitura; preenchidas depois (fórmulas entre abas)
        wb.add_worksheet(nome)
    _aba_parametros(wb, fmt, cfg, anos, a0, R["m1"])
    _aba_premissas(wb, fmt, cfg)
    if loc:
        _aba_locacao(wb, fmt, cfg, R["calc"], anos, a0, cliente)
    faixas = {"CD": _aba_calc_despesas(wb, fmt, R["calc"], a0, cfg.gerais_num("renovacao_imobilizado_ano", 0.1)), "CR": _aba_calc_receitas(wb, fmt, R["calc"], a0),
              "CO": _aba_calc_demais(wb, fmt, R["calc"], a0)}
    L_op = _aba_operacao(wb, fmt, R, anos, a0)
    L_dre = {c: _aba_dre(wb, fmt, R, c, anos, a0, L_op, faixas) for c in CENARIOS}
    L_ap = _aba_apuracao(wb, fmt, R, anos, a0, L_op, faixas)
    _aba_indicadores(wb, fmt, R, anos, a0, L_dre, L_ap, faixas)
    _aba_grupos(wb, fmt, R, anos, a0, faixas)
    _aba_balanco(wb, fmt, R, anos, a0)
    n_ai = _aba_contas_identificar(wb, fmt, cl, a0)
    _aba_vinculo(wb, fmt, cl, cfg, a0, rv)
    wb.get_worksheet_by_name(ABA_DRE["A"]).activate()
    fechar_xlsx(wb, destino)
    ro = {a: float(R["A"]["dre"].loc[R["A"]["dre"]["chave"] == "ebit", a].iloc[0]) for a in anos}
    return dict(destino=str(destino), **rv, a_identificar=n_ai, resultado_operacional=ro)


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
