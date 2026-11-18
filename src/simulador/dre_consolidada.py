"""Módulo 2 – DRE consolidada do cliente (ECD do ano-base) ano a ano com a reforma, em dois cenários de receita.

  A · receita bruta estática: o preço ao cliente (com os tributos) é mantido; a receita líquida varia com a troca dos tributos;
  B · receita líquida estática: a receita bruta é ajustada para manter a receita líquida do ano-base (repasse integral).

Peças:
  • operação (vendas, tributos sobre vendas, devoluções e CMV): contas da ECD do ano-base projetadas pela variação do módulo 1
    (linha contábil do ano = linha contábil do ano-base × linha simulada do ano ÷ linha simulada do ano-base);
  • despesas: o fornecedor mantém o preço líquido de tributos; o IBS/CBS cobrado gera crédito conforme o tratamento da conta;
    hoje, parte das despesas já gera crédito de PIS/COFINS (que acaba em 2027);
  • outras receitas: débito de IBS/CBS por fora; no cenário A o valor cobrado do cliente é mantido (a receita líquida cai),
    no B a receita líquida é mantida (o cliente paga o IBS/CBS);
  • ICMS não recuperável nas despesas: × fator do ICMS do ano; demais contas sem efeito: valor contábil;
  • IR/CSLL: contábil do ano-base − alíquota × variação do resultado antes dos tributos sobre o lucro.

Tudo por conta e ano em `calculo_contas` (mesmas fórmulas do Excel, aba “Cálculo – despesas” / “Cálculo – outras receitas”).
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

from .config import Configuracao
from .despesas import GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, PC_CHEIO, normaliza, tratamentos

CENARIOS = {"A": "Receita bruta estática (preço ao cliente mantido)", "B": "Receita líquida estática (receita bruta ajustada)"}
GRUPO_DEPREC = "Depreciação e amortização"
NAO_OPER = ("Resultado financeiro", "Não operacional")


# ------------------------------------------------------------------ operação: contas da ECD em receita / tributos / devoluções / CMV
def linha_operacao(cl: pd.DataFrame) -> pd.Series:
    """Para as contas de operação: 'receita', 'tributo', 'devolucao' ou 'cmv' (pela cadeia de contas sintéticas e a descrição)."""
    o = cl["tipo"] == "operacao"
    sup = cl["superiores"].map(normaliza)
    des = cl["descricao"].map(normaliza)
    cmv = sup.str.contains("CUSTO") | des.str.contains(r"^(CUSTO|CMV|PERDAS?|PROVISAO PERDA)", regex=True)
    trib = des.str.contains(r"\b(ICMS|PIS|COFINS|IPI|ISS|CBS|IBS)\b", regex=True) & ~cmv
    ded = (sup.str.contains("DEDU") | sup.str.contains("DEVOLU") | des.str.contains(r"DEVOLU|CANCELAD|ABATIMENT", regex=True)) & ~cmv
    out = pd.Series(np.where(cmv, "cmv", np.where(trib, "tributo", np.where(ded, "devolucao", "receita"))), index=cl.index)
    return out.where(o)


def modulo1_anos(con_sim) -> pd.DataFrame:
    from . import banco
    t = banco.ler(con_sim, "SELECT * FROM resultado_agregado WHERE dimensao = 'total' ORDER BY ano").set_index("ano")
    fator = 1.0
    if banco.existe(con_sim, "base_info"):
        fator = float(banco.ler(con_sim, "SELECT fator_dre FROM base_info")["fator_dre"].iloc[0] or 1)
    cols = ["receita_bruta", "icms_debito", "pis_cofins_debito", "ipi_debito", "cbs_debito", "ibs_debito", "receita_liquida", "cmv",
            "icms_credito", "pis_cofins_credito", "cbs_credito", "ibs_credito", "tributo_recolher", "imposto_seletivo"]
    t = t[cols].astype(float) * fator
    t.index = t.index.astype(int)
    return t


def operacao(cl: pd.DataFrame, m1: pd.DataFrame) -> dict:
    """Linhas da operação por ano nos dois cenários, já na escala contábil."""
    anos = list(m1.index); a0 = anos[0]
    lo = linha_operacao(cl)
    base = {k: float(cl.loc[lo == k, "valor"].sum()) for k in ("receita", "tributo", "devolucao", "cmv")}
    trib_sim = m1[["icms_debito", "pis_cofins_debito", "ipi_debito", "cbs_debito", "ibs_debito"]].sum(axis=1)
    r = pd.DataFrame(index=anos)
    r["rb_sim"], r["trib_sim"], r["rl_sim"], r["cmv_sim"] = m1["receita_bruta"], trib_sim, m1["receita_liquida"], m1["cmv"]
    r["f_rb"] = r["rb_sim"] / r.at[a0, "rb_sim"]
    r["f_trib"] = r["trib_sim"] / r.at[a0, "trib_sim"]
    r["f_cmv"] = r["cmv_sim"] / r.at[a0, "cmv_sim"]
    A = pd.DataFrame(index=anos)
    A["receita_bruta"] = base["receita"] * r["f_rb"]
    trib = base["tributo"] * r["f_trib"]
    for k, col in (("icms", "icms_debito"), ("pis_cofins", "pis_cofins_debito"), ("ipi", "ipi_debito"), ("cbs", "cbs_debito"), ("ibs", "ibs_debito")):
        A[k] = trib * (m1[col] / trib_sim).fillna(0.0)
    A["devolucao"] = base["devolucao"] * r["f_rb"]
    A["receita_liquida"] = A["receita_bruta"] + trib + A["devolucao"]
    A["cmv"] = base["cmv"] * r["f_cmv"]
    A["lucro_bruto"] = A["receita_liquida"] + A["cmv"]
    fB = A.at[a0, "receita_liquida"] / A["receita_liquida"]            # B: receita bruta ajustada para manter a líquida
    B = A.copy()
    for c in ("receita_bruta", "icms", "pis_cofins", "ipi", "cbs", "ibs", "devolucao"):
        B[c] = A[c] * fB
    B["receita_liquida"] = A.at[a0, "receita_liquida"]
    B["lucro_bruto"] = B["receita_liquida"] + B["cmv"]
    # apuração da operação (escala contábil): débitos pela escala dos tributos sobre vendas; créditos pela escala do CMV
    # escala única (cobertura de receita contábil ÷ simulada) para débitos e créditos – revisão de métricas 7.2
    esc_deb = esc_cred = base["receita"] / r.at[a0, "rb_sim"] if r.at[a0, "rb_sim"] else 1.0
    ap = pd.DataFrame(index=anos)
    ap["deb_ibs_cbs_vendas"] = (m1["cbs_debito"] + m1["ibs_debito"]) * esc_deb
    ap["deb_atual_vendas"] = (m1["icms_debito"] + m1["pis_cofins_debito"]) * esc_deb
    ap["cred_ibs_cbs_compras"] = (m1["cbs_credito"] + m1["ibs_credito"]) * esc_cred
    ap["cred_atual_compras"] = (m1["icms_credito"] + m1["pis_cofins_credito"]) * esc_cred
    return dict(A=A, B=B, fB=fB, fatores=r, base=base, linha=lo, apuracao=ap, esc_deb=esc_deb, esc_cred=esc_cred)


# ------------------------------------------------------------------ despesas e outras receitas: cálculo por conta e ano
def parametros_ano(cfg: Configuracao, anos: list[int]) -> pd.DataFrame:
    p = cfg.parametros_anos().set_index("ano").reindex(anos)
    return pd.DataFrame({"cbs_ibs": p["cbs"] + p["ibs"], "pis_cofins_vigente": p["pis_cofins_vigente"], "fator_icms": p["fator_icms"],
                         "teste": p["teste_compensavel"].astype(int)}, index=anos)


def calculo_contas(cl: pd.DataFrame, cfg: Configuracao, anos: list[int]) -> pd.DataFrame:
    """Uma linha por conta (despesa, outra receita, ICMS não recuperável, sem efeito) e ano, com todos os passos do cálculo."""
    trat = tratamentos(cfg)
    pa = parametros_ano(cfg, anos)
    c = cl[~cl["tipo"].isin(["operacao", "fora"])][["conta", "descricao", "grupo_dre", "tratamento", "tipo", "valor"]]
    x = c.merge(pd.DataFrame({"ano": anos}), how="cross")
    x = x.join(trat[["creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "reducao"]], on="tratamento")
    x = x.join(pa, on="ano")
    x["k"] = np.where(x["teste"] == 1, 0.0, x["cbs_ibs"] * (1 - x["reducao"]))
    cr, cpa, pce, ii, pcv, f, k = (x[c_] for c_ in ("creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "pis_cofins_vigente",
                                                   "fator_icms", "k"))
    desp = x["tipo"] == "despesa"; rec = x["tipo"] == "receita"
    # despesa (D = valor da despesa, positivo)
    D = -x["valor"]
    x["g0"] = 1 / (1 - PC_CHEIO * cpa)
    x["pago_hoje"] = np.where(desp, D * x["g0"], 0.0)
    x["cred_pc_hoje"] = np.where(desp, x["pago_hoje"] * PC_CHEIO * cpa, 0.0)
    x["preco_liquido"] = np.where(desp, x["pago_hoje"] * (1 - pce - ii), 0.0)
    x["pago_ano"] = np.where(desp, x["preco_liquido"] / (1 - pce * pcv - ii * f), 0.0)
    x["ibs_cbs_cobrado"] = np.where(desp, k * x["pago_ano"] * (1 - ii * f), 0.0)
    x["cred_ibs_cbs_pleno"] = cr * x["ibs_cbs_cobrado"]
    x["cred_pc_ano"] = np.where(desp, PC_CHEIO * cpa * pcv * x["pago_ano"], 0.0)
    # depreciação: o efeito entra conforme o imobilizado é renovado (bens comprados antes de 2027 não tiveram IBS/CBS) – revisão 9.2
    renov = cfg.gerais_num("renovacao_imobilizado_ano", 0.1)
    deprec = x["tratamento"].isin(["deprec_bens", "deprec_benfeitorias", "deprec_software"])
    x["frac"] = np.where(deprec, np.clip((x["ano"] - 2026) * renov, 0, 1), 1.0)
    custo_pleno = x["pago_ano"] + x["ibs_cbs_cobrado"] - x["cred_ibs_cbs_pleno"] - x["cred_pc_ano"]
    x["custo_ano"] = np.where(desp, D + (custo_pleno - D) * x["frac"], 0.0)
    x["cred_ibs_cbs"] = x["cred_ibs_cbs_pleno"] * x["frac"]
    x["ibs_cbs_cobrado_pleno"] = x["ibs_cbs_cobrado"]
    x["ibs_cbs_cobrado"] = x["ibs_cbs_cobrado"] * x["frac"]
    # outra receita (R = valor contábil, positivo): A – valor cobrado mantido; B – receita líquida mantida
    R = x["valor"]
    x["liq_base"] = np.where(rec, R * (1 - pce - ii), 0.0)
    x["base_A"] = np.where(rec, R / (1 + k * (1 - ii * f)), 0.0)
    x["deb_A"] = np.where(rec, k * x["base_A"] * (1 - ii * f), 0.0)
    x["liq_A"] = np.where(rec, x["base_A"] * (1 - pce * pcv - ii * f), 0.0)
    x["base_B"] = np.where(rec, x["liq_base"] / (1 - pce * pcv - ii * f), 0.0)
    x["deb_B"] = np.where(rec, k * x["base_B"] * (1 - ii * f), 0.0)
    x["cobrado_B"] = x["base_B"] + x["deb_B"]
    # valor no ano (sinal da DRE) e efeito
    ate = int(cfg.gerais_num("nao_recorrente_ate", 2026))
    outro = np.where(x["tipo"] == "icms_custo", x["valor"] * f,
                     np.where((x["tipo"] == "nao_recorrente") & (x["ano"] > ate), 0.0, x["valor"]))
    x["valor_A"] = np.where(desp, -x["custo_ano"], np.where(rec, R + x["liq_A"] - x["liq_base"], outro))
    x["valor_B"] = np.where(desp, -x["custo_ano"], np.where(rec, R, outro))
    x["efeito_A"] = x["valor_A"] - x["valor"]
    x["efeito_B"] = x["valor_B"] - x["valor"]
    return x


# ------------------------------------------------------------------ DRE e indicadores
def _txt_grupo(g: str, calc: pd.DataFrame, a1: int, a0: int) -> str:
    """O que gera o impacto da linha (números do regime pleno)."""
    from .apresentacao import mi as _mi
    mi = lambda v: _mi(v, 2)
    x = calc[(calc["grupo_dre"] == g) & (calc["ano"] == a1)]
    if x.empty:
        return ""
    partes = []
    d = x[x["tipo"] == "despesa"]
    if len(d):
        D = -d["valor"]
        efeito = (D - d["custo_ano"]).sum()                       # > 0 melhora o resultado
        perda_pc = (d["cred_pc_hoje"] - d["cred_pc_ano"]).sum()     # crédito de PIS/COFINS que deixa de existir
        embutidos = efeito + perda_pc                                # tributos não recuperáveis embutidos no preço que saem
        if abs(efeito) > 5e3:
            partes.append(f"{'ganho' if efeito > 0 else 'perda'} de {mi(abs(efeito))} em {a1}")
        if embutidos > 5e3:
            partes.append(f"saem {mi(embutidos)} de tributos embutidos no preço do fornecedor (PIS/COFINS cumulativo, ISS, ICMS)")
        if perda_pc > 5e3:
            partes.append(f"perde-se o crédito de PIS/COFINS de hoje ({mi(perda_pc)})")
        ci = d["cred_ibs_cbs"].sum()
        if ci > 5e3:
            partes.append(f"IBS/CBS de {mi(ci)} pago ao fornecedor e recuperado como crédito (neutro)")
    nr = x[x["tipo"] == "nao_recorrente"]
    if len(nr):
        partes.append(f"receita não recorrente de {mi(calc[(calc['grupo_dre'] == g) & (calc['ano'] == a0) & (calc['tipo'] == 'nao_recorrente')]['valor'].sum())}"
                      " (recuperação de créditos do sistema atual) sai a partir de 2027")
    ic = x[x["tipo"] == "icms_custo"]["valor"].sum()
    if abs(ic) > 5e3:
        partes.append(f"ICMS não recuperável ({mi(-ic)}) some com o ICMS")
    rec = x[x["tipo"] == "receita"]
    if len(rec) and abs(rec["valor"].sum()) > 5e3:
        partes.append(f"débito de IBS/CBS sobre {mi(rec['valor'].sum())} de receitas: A – preço mantido reduz a receita líquida; B – receita líquida mantida")
    sem = x[x["tipo"] == "sem_efeito"]["valor"].sum()
    if abs(sem) > 5e3 and not partes:
        partes.append("sem efeito de IBS/CBS (folha, tributos, financeiro, provisões…)")
    elif abs(sem) > 5e3:
        partes.append(f"{mi(abs(sem))} sem efeito")
    txt = "; ".join(partes)
    return (txt[:1].upper() + txt[1:]) if txt else ""


def montar_dre(cl: pd.DataFrame, calc: pd.DataFrame, op: dict, cfg: Configuracao, cenario: str) -> pd.DataFrame:
    """Linhas × anos da DRE consolidada no cenário 'A' ou 'B'. Colunas: linha, nivel, tipo, chave, explicacao, <anos>."""
    O = op[cenario]
    anos = list(O.index); a0, a1 = anos[0], anos[-1]
    col = f"valor_{cenario}"
    aliq = cfg.gerais_num("aliquota_ir_csll", 0.34)
    piv = calc[~calc["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].pivot_table(
        index="grupo_dre", columns="ano", values=col, aggfunc="sum").reindex(columns=anos).fillna(0.0)
    # contas de operação (tipo operacao) com grupo fora da operação não existem; contas sem efeito com grupo "operação" ficam aqui
    lin = []

    def add(rot, vals, nivel=1, tipo="valor", chave="", expl=""):
        r_ = dict(linha=rot, nivel=nivel, tipo=tipo, chave=chave, explicacao=expl)
        r_.update({a: float(v) for a, v in zip(anos, vals)})
        lin.append(r_)

    fB = op["fB"]
    expl_rb = ("Mantida: o preço ao consumidor não muda." if cenario == "A" else
               f"Ajustada para manter a receita líquida de {a0} ({(fB.iloc[-1] - 1):+.2%} em {a1}).".replace(".", ",", 1))
    add("Receita bruta de vendas", O["receita_bruta"], 1, "valor", "rb", expl_rb)
    add("(−) ICMS sobre vendas", O["icms"], 2, "valor", "icms", "Reduzido a 90%, 80%, 70% e 60% da alíquota de 2029 a 2032; extinto em 2033.")
    add("(−) PIS/COFINS sobre vendas", O["pis_cofins"], 2, "valor", "pc", "Extinto em 2027 (substituído pela CBS).")
    if O["ipi"].abs().sum() > 0.5:
        add("(−) IPI sobre vendas", O["ipi"], 2, "valor", "ipi", "Zerado em 2027 (exceto Zona Franca).")
    add("(−) CBS sobre vendas", O["cbs"], 2, "valor", "cbs", "CBS do cronograma × cClassTrib de cada produto (reduções de 60% e alíquota zero) – módulo 1.")
    add("(−) IBS sobre vendas", O["ibs"], 2, "valor", "ibs", "IBS de 0,10% (2027) a 17,70% (2033) × cClassTrib – módulo 1.")
    add("(−) Devoluções e cancelamentos", O["devolucao"], 2, "valor", "dev", "Acompanham a receita bruta.")
    add("(=) Receita líquida de vendas", O["receita_liquida"], 0, "subtotal", "rl",
        "Mantida no cenário B." if cenario == "B" else "Varia com a troca de ICMS e PIS/COFINS por CBS e IBS.")
    add("(−) Custo das mercadorias vendidas", O["cmv"], 2, "valor", "cmv",
        "Créditos de CBS/IBS nas compras substituem os de ICMS e PIS/COFINS; IPI e Imposto Seletivo ficam no custo – módulo 1.")
    lb = O["lucro_bruto"]
    add("(=) Lucro bruto", lb, 0, "subtotal", "lb", "")
    grupos = [g for g in ORDEM_GRUPOS if g in piv.index] + [g for g in piv.index if g not in ORDEM_GRUPOS]
    oper = [g for g in grupos if g not in NAO_OPER and g != GRUPO_DEPREC]
    for g in oper:
        add(g, piv.loc[g], 2, "valor", "g:" + g, _txt_grupo(g, calc, a1, a0))
    ebitda = lb + piv.loc[oper].sum() if oper else lb
    add("(=) EBITDA (resultado antes da depreciação)", ebitda, 0, "subtotal", "ebitda", "")
    dep = piv.loc[GRUPO_DEPREC] if GRUPO_DEPREC in piv.index else pd.Series(0.0, index=anos)
    add(GRUPO_DEPREC, dep, 2, "valor", "g:" + GRUPO_DEPREC, _txt_grupo(GRUPO_DEPREC, calc, a1, a0))
    ebit = ebitda + dep
    add("(=) Resultado operacional (EBIT)", ebit, 0, "subtotal", "ebit", "")
    nop = [g for g in NAO_OPER if g in piv.index]
    for g in nop:
        add(g, piv.loc[g], 2, "valor", "g:" + g, _txt_grupo(g, calc, a1, a0) or "Sem efeito (operações financeiras – conservador).")
    lair = ebit + (piv.loc[nop].sum() if nop else 0.0)
    add("(=) Resultado antes do IR e da CSLL", lair, 0, "subtotal", "lair", "")
    ir0 = float(cl.loc[cl["grupo_dre"] == GRUPO_IR, "valor"].sum())
    ir = ir0 - aliq * (lair - lair[a0])
    add("(−) IR e CSLL", ir, 2, "valor", "ir", f"Contábil de {a0}; nos demais anos, {aliq:.0%} sobre a variação do resultado antes do IR/CSLL.")
    ll = lair + ir
    add("(=) Lucro líquido", ll, 0, "subtotal", "ll", "")
    return pd.DataFrame(lin)


def apuracao(calc: pd.DataFrame, op: dict, cenario: str) -> pd.DataFrame:
    """Apuração dos tributos sobre o consumo por ano: operação (escala contábil) + crédito/débito adicional de despesas e outras receitas."""
    ap = op["apuracao"].copy()
    anos = list(ap.index)
    fB = op["fB"] if cenario == "B" else pd.Series(1.0, index=anos)
    g = calc.groupby("ano")
    d = calc["tipo"] == "despesa"
    ap["deb_ibs_cbs_vendas"] *= fB
    ap["deb_atual_vendas"] *= fB
    ap["cred_ibs_cbs_despesas"] = calc[d].groupby("ano")["cred_ibs_cbs"].sum().reindex(anos).fillna(0.0)
    ap["cred_pc_despesas_hoje"] = calc[d].groupby("ano")["cred_pc_hoje"].sum().reindex(anos).fillna(0.0)
    ap["cred_pc_despesas_ano"] = calc[d].groupby("ano")["cred_pc_ano"].sum().reindex(anos).fillna(0.0)
    ap["deb_ibs_cbs_outras"] = g[f"deb_{cenario}"].sum().reindex(anos).fillna(0.0)
    ap["credito_adicional"] = ap["cred_ibs_cbs_despesas"] + ap["cred_pc_despesas_ano"] - ap["cred_pc_despesas_hoje"]
    ap["ibs_cbs_recolher"] = ap["deb_ibs_cbs_vendas"] + ap["deb_ibs_cbs_outras"] - ap["cred_ibs_cbs_compras"] - ap["cred_ibs_cbs_despesas"]
    ap["atual_recolher"] = ap["deb_atual_vendas"] - ap["cred_atual_compras"] - ap["cred_pc_despesas_ano"]
    ap["total_recolher"] = ap["ibs_cbs_recolher"] + ap["atual_recolher"]
    return ap


def indicadores(dre: pd.DataFrame, ap: pd.DataFrame, op: dict, cenario: str, calc: pd.DataFrame | None = None) -> pd.DataFrame:
    anos = [c for c in dre.columns if isinstance(c, (int, np.integer))]
    a0 = anos[0]
    L = dre.set_index("chave")
    v = lambda k: L.loc[k, anos].astype(float)
    rl, rb = v("rl"), v("rb")
    grp = dre[dre["chave"].str.startswith("g:")]
    nr = pd.Series(0.0, index=anos)                                     # receita não recorrente que sai (recuperação de créditos)
    if calc is not None and len(calc):
        x = calc[calc["tipo"] == "nao_recorrente"]
        nr = (x[f"valor_{cenario}"] - x["valor"]).groupby(x["ano"]).sum().reindex(anos).fillna(0.0)
    ganho = grp[anos].sum() - grp[anos[0]].sum() - nr                   # outras despesas e receitas, sem a receita não recorrente
    trib_v = dre[dre["chave"].isin(["icms", "pc", "ipi", "cbs", "ibs"])][anos].sum()
    deb_preco = -trib_v + ap["deb_ibs_cbs_outras"].reindex(anos).fillna(0.0)
    out = [
        ("Receita bruta de vendas", rb, "rs"),
        ("Reajuste da receita bruta frente ao ano-base", rb / rb[a0] - 1, "pct"),
        ("Receita líquida de vendas", rl, "rs"),
        ("Margem bruta (% da receita líquida)", v("lb") / rl, "pct"),
        ("EBITDA", v("ebitda"), "rs"),
        ("Margem EBITDA (% da receita líquida)", v("ebitda") / rl, "pct"),
        ("Margem operacional – EBIT (% da receita líquida)", v("ebit") / rl, "pct"),
        ("Lucro líquido", v("ll"), "rs"),
        ("Margem líquida (% da receita líquida)", v("ll") / rl, "pct"),
        ("Variação do lucro líquido frente ao ano-base", v("ll") - v("ll")[a0], "rs"),
        ("Crédito de IBS/CBS sobre outras despesas", ap["cred_ibs_cbs_despesas"], "rs"),
        ("Ganho no resultado das outras despesas e receitas (antes do IR)", ganho, "rs"),
        ("Receita não recorrente que sai (antes do IR)", nr, "rs"),
        ("Variação do lucro bruto frente ao ano-base", v("lb") - v("lb")[a0], "rs"),
        ("Crédito adicional líquido sobre despesas – caixa (IBS/CBS − PIS/COFINS de hoje)", ap["credito_adicional"], "rs"),
        ("Débito de IBS/CBS sobre outras receitas", ap["deb_ibs_cbs_outras"], "rs"),
        ("Tributos sobre o consumo recolhidos pela empresa (ICMS, PIS/COFINS, CBS, IBS)", ap["total_recolher"], "rs"),
        ("Tributos recolhidos pela empresa (% da receita bruta)", ap["total_recolher"] / rb, "pct"),
        ("Carga sobre o preço ao consumidor (débitos ÷ receita bruta)", deb_preco / rb, "pct"),
    ]
    return pd.DataFrame([{"indicador": n, "formato": f, **{a: float(s[a]) for a in anos}} for n, s, f in out])


def montar_tudo(cl: pd.DataFrame, m1: pd.DataFrame, cfg: Configuracao | None = None) -> dict:
    cfg = cfg or Configuracao()
    anos = [int(a) for a in m1.index]
    op = operacao(cl, m1)
    calc = calculo_contas(cl, cfg, anos)
    r = dict(anos=anos, op=op, calc=calc)
    for c in ("A", "B"):
        dre = montar_dre(cl, calc, op, cfg, c)
        ap = apuracao(calc, op, c)
        r[c] = dict(dre=dre, apuracao=ap, indicadores=indicadores(dre, ap, op, c, calc))
    return r
