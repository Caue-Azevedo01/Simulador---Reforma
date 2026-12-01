"""Módulo 2 – DRE consolidada do cliente (ECD do ano-base) ano a ano com a reforma, com a receita bruta estática.

  Receita bruta estática: o preço ao cliente (com os tributos) é mantido; a receita líquida varia com a troca dos tributos
  (mesma métrica do módulo 1).

Peças:
  • operação (vendas, tributos sobre vendas, devoluções e CMV): contas da ECD do ano-base projetadas pela variação do módulo 1
    (linha contábil do ano = linha contábil do ano-base × linha simulada do ano ÷ linha simulada do ano-base);
  • despesas: o fornecedor mantém o preço líquido de tributos; o IBS/CBS cobrado gera crédito conforme o tratamento da conta;
    hoje, parte das despesas já gera crédito de PIS/COFINS (que acaba em 2027);
  • outras receitas: débito de IBS/CBS por fora; o valor cobrado do cliente é mantido (a receita líquida cai);
  • ICMS não recuperável nas despesas: × fator do ICMS do ano; demais contas sem efeito: valor contábil;
  • a DRE para no resultado operacional (EBIT), depois das outras despesas e receitas: foco nos tributos indiretos – sem resultado
    financeiro, IR/CSLL e receitas não recorrentes (ficam pelo valor contábil, sem efeito).

Tudo por conta e ano em `calculo_contas` (mesmas fórmulas do Excel, aba “Cálculo – despesas” / “Cálculo – outras receitas”).
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

from .config import Configuracao
from .despesas import (GRUPO_FORA, GRUPO_IR, GRUPO_OPERACAO, ORDEM_GRUPOS, PC_CHEIO, TRAT_ALUGUEL_PJ, chave_ligada, classes_locacao, normaliza,
                       tratamentos, usa_classes_locacao)

CENARIOS = {"A": "Receita bruta estática (preço ao cliente mantido)"}
GRUPO_DEPREC = "Depreciação e amortização"
NAO_OPER = ("Resultado financeiro",)        # fora da DRE operacional (sem tributo indireto)


# ------------------------------------------------------------------ operação: contas da ECD em receita / tributos / devoluções / CMV
def _blocos_cfg(cl, cfg):
    from .dre_gerencial import blocos, cfg_de
    return blocos(cfg_de(cl, cfg))


def linha_operacao(cl: pd.DataFrame) -> pd.Series:
    """Para as contas de operação: 'receita', 'tributo', 'devolucao' ou 'cmv' (pela cadeia de contas sintéticas e a descrição)."""
    o = cl["tipo"] == "operacao"
    sup = cl["superiores"].map(normaliza)
    des = cl["descricao"].map(normaliza)
    cmv = sup.str.contains("CUSTO") | des.str.contains(r"^(?:CUSTO|CMV|PERDAS?|PROVISAO PERDA)", regex=True)
    trib = des.str.contains(r"\b(?:ICMS|PIS|COFINS|IPI|ISS|CBS|IBS)\b", regex=True) & ~cmv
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


def contas_perdas(cl: pd.DataFrame, lo: pd.Series | None = None) -> pd.Series:
    """Contas de perdas de estoque dentro do CMV (perecimento, avaria, furto, ajuste de inventário) – não as provisões."""
    lo = linha_operacao(cl) if lo is None else lo
    des = cl["descricao"].map(normaliza)
    return (lo == "cmv") & des.str.contains(r"\bPERDAS?\b", regex=True) & ~des.str.contains("PROVIS", regex=False)


def operacao(cl: pd.DataFrame, m1: pd.DataFrame, cfg: Configuracao | None = None) -> dict:
    """Linhas da operação por ano nos dois cenários, já na escala contábil."""
    cfg = cfg or Configuracao()
    anos = list(m1.index); a0 = anos[0]
    lo = linha_operacao(cl)
    base = {k: float(cl.loc[lo == k, "valor"].sum()) for k in ("receita", "tributo", "devolucao", "cmv")}
    base["perdas"] = float(cl.loc[contas_perdas(cl, lo), "valor"].sum()) if chave_ligada(cfg, "estorno_credito_perdas") else 0.0
    trib_sim = m1[["icms_debito", "pis_cofins_debito", "ipi_debito", "cbs_debito", "ibs_debito"]].sum(axis=1)
    r = pd.DataFrame(index=anos)
    r["rb_sim"], r["trib_sim"], r["rl_sim"], r["cmv_sim"] = m1["receita_bruta"], trib_sim, m1["receita_liquida"], m1["cmv"]
    # variação do ano frente ao ano-base (base simulada zerada: sem variação, fator 1 – nada de divisão por zero)
    fator = lambda s: (s / s[a0]) if s[a0] else pd.Series(1.0, index=s.index)
    r["f_rb"], r["f_trib"], r["f_cmv"] = fator(r["rb_sim"]), fator(r["trib_sim"]), fator(r["cmv_sim"])
    A = pd.DataFrame(index=anos)
    A["receita_bruta"] = base["receita"] * r["f_rb"]
    trib = base["tributo"] * r["f_trib"]
    for k, col in (("icms", "icms_debito"), ("pis_cofins", "pis_cofins_debito"), ("ipi", "ipi_debito"), ("cbs", "cbs_debito"), ("ibs", "ibs_debito")):
        A[k] = trib * (m1[col] / trib_sim.replace(0, np.nan)).fillna(0.0)
    A["devolucao"] = base["devolucao"] * r["f_rb"]
    A["receita_liquida"] = A["receita_bruta"] + trib + A["devolucao"]
    A["cmv"] = base["cmv"] * r["f_cmv"]
    # DRE gerencial: o CMV contábil aberto pelas linhas do cliente (cada conta × variação do CMV do módulo 1)
    cmv_linhas = {}
    if "ger_linha" in cl.columns:
        cc = cl[lo == "cmv"]
        for lab, g in cc.groupby("ger_linha", sort=False):
            cmv_linhas[lab] = dict(grupo=g["ger_grupo"].iloc[0], bloco=g["ger_bloco"].iloc[0] or _blocos_cfg(cl, cfg)[0], base=float(g["valor"].sum()),
                                   rotulo=g["ger_pacote"].iloc[0])
            A["c:" + lab] = cmv_linhas[lab]["base"] * r["f_cmv"]
    # estorno do crédito sobre as perdas de estoque (art. 47, §§6º e 7º): perdas × mix de IBS/CBS do ano; o estorno de ICMS de hoje
    # (já no valor contábil, se estorno_icms_perdas_hoje = 1) cai com o ICMS
    mix, mix0 = mix_credito(m1, cfg, anos)
    f_icms = cfg.parametros_anos().set_index("ano")["fator_icms"].reindex(anos).fillna(1.0)
    e_icms = cfg.gerais_num("estorno_icms_perdas_hoje", 1.0)
    A["estorno_perdas_ibs_cbs"] = base["perdas"] * mix
    A["estorno_perdas_icms_var"] = -base["perdas"] * e_icms * mix0 * (1 - f_icms)
    A["estorno_perdas"] = A["estorno_perdas_ibs_cbs"] + A["estorno_perdas_icms_var"]
    A["lucro_bruto"] = A["receita_liquida"] + A["cmv"] + A["estorno_perdas"]
    # apuração da operação (escala contábil): débitos pela escala dos tributos sobre vendas; créditos pela escala do CMV
    # escala única (cobertura de receita contábil ÷ simulada) para débitos e créditos – revisão de métricas 7.2
    esc_deb = esc_cred = base["receita"] / r.at[a0, "rb_sim"] if r.at[a0, "rb_sim"] else 1.0
    ap = pd.DataFrame(index=anos)
    ap["deb_ibs_cbs_vendas"] = (m1["cbs_debito"] + m1["ibs_debito"]) * esc_deb
    ap["deb_atual_vendas"] = (m1["icms_debito"] + m1["pis_cofins_debito"]) * esc_deb
    ap["cred_ibs_cbs_compras"] = (m1["cbs_credito"] + m1["ibs_credito"]) * esc_cred
    ap["cred_atual_compras"] = (m1["icms_credito"] + m1["pis_cofins_credito"]) * esc_cred
    ap["estorno_perdas_ibs_cbs"] = -A["estorno_perdas_ibs_cbs"]
    ap["estorno_perdas_icms_var"] = -A["estorno_perdas_icms_var"]
    return dict(A=A, fatores=r, base=base, linha=lo, apuracao=ap, esc_deb=esc_deb, esc_cred=esc_cred, mix=mix, mix0=mix0, cmv_linhas=cmv_linhas)


# ------------------------------------------------------------------ despesas e outras receitas: cálculo por conta e ano
def mix_credito(m1: pd.DataFrame | None, cfg: Configuracao, anos: list[int]) -> tuple[pd.Series, float]:
    """Alíquota média de crédito das compras de mercadorias (módulo 1): CBS + IBS ÷ CMV do ano (zero no ano de teste) e
    ICMS ÷ CMV do ano-base. Base do estorno de crédito nas perdas, doações e verbas-desconto (LC 214, art. 47, §§6º e 7º)."""
    if m1 is None or m1.empty:
        return pd.Series(0.0, index=anos), 0.0
    m = m1.reindex(anos)
    cmv = m["cmv"].abs().replace(0, np.nan)
    teste = cfg.parametros_anos().set_index("ano")["teste_compensavel"].reindex(anos).fillna(0)
    mix = ((m["cbs_credito"] + m["ibs_credito"]) / cmv).fillna(0.0).where(teste == 0, 0.0)
    a0 = anos[0]
    mix0 = float(m.at[a0, "icms_credito"] / cmv[a0]) if pd.notna(cmv[a0]) else 0.0
    return mix.astype(float), mix0


def parametros_ano(cfg: Configuracao, anos: list[int], m1: pd.DataFrame | None = None) -> pd.DataFrame:
    p = cfg.parametros_anos().set_index("ano").reindex(anos)
    mix, _ = mix_credito(m1, cfg, anos)
    return pd.DataFrame({"cbs_ibs": p["cbs"] + p["ibs"], "pis_cofins_vigente": p["pis_cofins_vigente"], "fator_icms": p["fator_icms"],
                         "teste": p["teste_compensavel"].astype(int), "mix_credito": mix}, index=anos)


def combustiveis(cfg: Configuracao) -> pd.DataFrame:
    """config/combustiveis_ad_rem.csv: CBS em R$ por unidade e preço médio por unidade de cada tratamento de combustível."""
    p = cfg.arquivo("combustiveis_ad_rem.csv")
    if not p.exists():
        return pd.DataFrame(columns=["tratamento", "combustivel", "unidade", "cbs_rs_unidade", "preco_medio_unidade", "fonte"])
    from .config import _num
    c = cfg.ler("combustiveis_ad_rem.csv")
    c["cbs_rs_unidade"], c["preco_medio_unidade"] = _num(c["cbs_rs_unidade"]), _num(c["preco_medio_unidade"])
    return c


def aliquotas_especificas(cfg: Configuracao, anos: list[int]) -> pd.DataFrame:
    """Alíquota efetiva k por tratamento e ano no lugar de (CBS + IBS) × (1 − redução): config/aliquotas_especificas.csv (serviços
    financeiros, imunes, não incidência) e combustíveis ad rem (CBS = R$ por unidade ÷ preço médio + IBS do ano × fator).
    Só nos anos com IBS/CBS (fora do ano de teste). Colunas: tratamento, ano, aliquota, origem."""
    from .config import _num
    par = cfg.parametros_anos().set_index("ano").reindex(anos)
    vale = [a for a in anos if (par.at[a, "cbs"] + par.at[a, "ibs"]) > 0 and not par.at[a, "teste_compensavel"]]
    out = []
    if cfg.existe("aliquotas_especificas.csv"):
        e = cfg.ler("aliquotas_especificas.csv")
        e["ano"] = _num(e["ano"]).astype(int); e["aliquota"] = _num(e["aliquota"])
        liga = e["liga"] if "liga" in e.columns else pd.Series("", index=e.index)
        e = e[e["ano"].isin(vale) & liga.map(lambda n: chave_ligada(cfg, str(n).strip()))]
        out.append(pd.DataFrame({"tratamento": e["tratamento"], "ano": e["ano"], "aliquota": e["aliquota"], "origem": e.get("fonte", "")}))
    if chave_ligada(cfg, "combustivel_ad_rem"):
        fib = cfg.gerais_num("ibs_combustivel_fator", 1.0)
        for r in combustiveis(cfg).itertuples():
            if r.preco_medio_unidade > 0:
                for a in vale:
                    out.append(pd.DataFrame([dict(tratamento=r.tratamento, ano=a,
                                                  aliquota=r.cbs_rs_unidade / r.preco_medio_unidade + float(par.at[a, "ibs"]) * fib,
                                                  origem=f"Ad rem: CBS R$ {r.cbs_rs_unidade:.4f}/{r.unidade} ÷ R$ {r.preco_medio_unidade:.2f} + IBS do ano × {fib:g}")]))
    if not out:
        return pd.DataFrame(columns=["tratamento", "ano", "aliquota", "origem"])
    e = pd.concat(out, ignore_index=True)
    return e.drop_duplicates(["tratamento", "ano"], keep="last").reset_index(drop=True)


TRAT_DEPREC = ("deprec_bens", "deprec_benfeitorias", "deprec_software")


def credito_pc_deprec_efd(cl: pd.DataFrame, efd: pd.DataFrame) -> pd.Series:
    """Fração da depreciação/amortização de cada conta que hoje gera crédito de PIS/COFINS, pela EFD-Contribuições: base do F120 da conta
    (COD_CTA) ÷ despesa da conta no ano, limitada a 0–1 (vazio nas contas que não são de depreciação). Usada no lugar da coluna
    credito_pc_atual do tratamento (chave credito_pc_deprec_pela_efd): na parte com crédito hoje, a reforma só troca o crédito – o
    PIS/COFINS dos bens antigos continua como crédito presumido da CBS (LC 214, art. 380) e o bem novo tem crédito de CBS/IBS na compra."""
    if efd is None or efd.empty:
        return pd.Series(np.nan, index=cl.index)
    base = efd[efd["reg"] == "F120"].groupby("cod_cta")["bc_pis"].sum()
    m = cl["tratamento"].isin(TRAT_DEPREC) & (cl["valor"] < 0)
    s = (cl["conta"].map(base).fillna(0.0) / -cl["valor"]).clip(0, 1)
    return s.where(m)


def dividir_aluguel(c: pd.DataFrame, cfg: Configuracao) -> pd.DataFrame:
    """Aluguel de imóvel PJ por classe de locador (usar_classes_locacao = 1): cada conta com o tratamento aluguel_imovel_pj vira uma
    linha por classe (config/locacao_classes.csv), com o valor × proporção da classe e o tratamento = classe. As demais contas ficam
    iguais. Colunas novas: valor_conta (valor da conta inteira) e proporcao (1 nas contas não divididas)."""
    c = c.assign(valor_conta=c["valor"], proporcao=1.0)
    if not usa_classes_locacao(cfg):
        return c
    lc = classes_locacao(cfg)
    lc = lc[lc["proporcao"] > 0]
    m = c["tratamento"] == TRAT_ALUGUEL_PJ
    if not m.any():
        return c
    partes = [c[~m]] + [c[m].assign(tratamento=k, proporcao=float(p_), valor=c.loc[m, "valor"] * float(p_)) for k, p_ in lc["proporcao"].items()]
    return pd.concat(partes).sort_index(kind="stable").reset_index(drop=True)


def calculo_contas(cl: pd.DataFrame, cfg: Configuracao, anos: list[int], m1: pd.DataFrame | None = None) -> pd.DataFrame:
    """Uma linha por conta (despesa, outra receita, ICMS não recuperável, sem efeito) e ano, com todos os passos do cálculo."""
    trat = tratamentos(cfg)
    pa = parametros_ano(cfg, anos, m1)
    _, mix0 = mix_credito(m1, cfg, anos)
    c = cl[~cl["tipo"].isin(["operacao", "fora"])][["conta", "descricao", "grupo_dre", "tratamento", "tipo", "valor"]
                                                   + [c_ for c_ in ("ger_grupo", "cpa_efd") if c_ in cl.columns]]
    c = dividir_aluguel(c, cfg)
    x = c.merge(pd.DataFrame({"ano": anos}), how="cross")
    sem_trat = sorted(set(x["tratamento"].astype(str)) - set(trat.index))
    if sem_trat:                                   # tratamento sem linha em despesas_tratamentos.csv: aviso e cálculo sem efeito (zeros)
        import warnings
        warnings.warn("tratamento(s) sem linha em despesas_tratamentos.csv (calculados sem efeito): " + ", ".join(sem_trat), stacklevel=2)
    x = x.join(trat[["creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "reducao", "base_cred_pc", "estorno_mix",
                     "estorno_icms_hoje"]], on="tratamento")
    if sem_trat:
        for c_ in ("creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido", "reducao", "estorno_mix", "estorno_icms_hoje"):
            x[c_] = x[c_].fillna(0.0)
        x["base_cred_pc"] = x["base_cred_pc"].fillna(1.0)
    x = x.join(pa, on="ano")
    # rubricas sem crédito de CBS/IBS por premissa do projeto (config/dre_sem_credito.csv do projeto – grupo da DRE ou descrição da conta)
    if cfg.existe("dre_sem_credito.csv"):
        from .despesas import normaliza as _nz
        alvo_sc = {_nz(r_) for r_ in cfg.ler("dre_sem_credito.csv")["rubrica"]}
        sc_ = x["grupo_dre"].astype(str).map(_nz).isin(alvo_sc) | x["descricao"].astype(str).map(_nz).isin(alvo_sc)
        x.loc[sc_, "creditavel"] = 0.0
    if "cpa_efd" in x.columns:                     # depreciação: crédito de PIS/COFINS de hoje pela EFD (F120) – credito_pc_deprec_pela_efd
        x["credito_pc_atual"] = x["cpa_efd"].where(x["cpa_efd"].notna(), x["credito_pc_atual"])
    esp = {(t_, int(a_)): v_ for t_, a_, v_ in aliquotas_especificas(cfg, anos)[["tratamento", "ano", "aliquota"]].itertuples(index=False)}
    x["aliq_especifica"] = [esp.get((t_, int(a_)), np.nan) for t_, a_ in zip(x["tratamento"], x["ano"])]
    x["k"] = np.where(x["teste"] == 1, 0.0, np.where(x["aliq_especifica"].notna(), x["aliq_especifica"], x["cbs_ibs"] * (1 - x["reducao"])))
    cr, cpa, pce, ii, pcv, f, k, bcp = (x[c_] for c_ in ("creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido",
                                                        "pis_cofins_vigente", "fator_icms", "k", "base_cred_pc"))
    desp = x["tipo"] == "despesa"; rec = x["tipo"] == "receita"
    # despesa (D = valor da despesa, positivo); crédito de PIS/COFINS sobre o valor sem o ICMS quando há ICMS embutido (Tema 69)
    D = -x["valor"]
    x["g0"] = 1 / (1 - PC_CHEIO * cpa * bcp)
    x["pago_hoje"] = np.where(desp, D * x["g0"], 0.0)
    x["cred_pc_hoje"] = np.where(desp, x["pago_hoje"] * PC_CHEIO * cpa * bcp, 0.0)
    x["preco_liquido"] = np.where(desp, x["pago_hoje"] * (1 - pce - ii), 0.0)
    x["pago_ano"] = np.where(desp, x["preco_liquido"] / (1 - pce * pcv - ii * f), 0.0)
    x["ibs_cbs_cobrado"] = np.where(desp, k * x["pago_ano"] * (1 - ii * f), 0.0)
    x["cred_ibs_cbs_pleno"] = cr * x["ibs_cbs_cobrado"]
    x["cred_pc_ano"] = np.where(desp, PC_CHEIO * cpa * bcp * pcv * x["pago_ano"], 0.0)
    # estorno do crédito das compras (doação de mercadorias): IBS/CBS = D × mix do ano; ICMS de hoje (se estornado) cai com o ICMS
    em, ei, mix = x["estorno_mix"], x["estorno_icms_hoje"], x["mix_credito"]
    x["estorno_ibs_cbs"] = np.where(desp, D * em * mix, 0.0)
    x["estorno_icms_var"] = np.where(desp, -D * em * ei * mix0 * (1 - f), 0.0)
    x["estorno"] = x["estorno_ibs_cbs"] + x["estorno_icms_var"]
    # depreciação: o efeito entra conforme o imobilizado é renovado (bens comprados antes de 2027 não tiveram IBS/CBS) – revisão 9.2
    renov = cfg.gerais_num("renovacao_imobilizado_ano", 0.1)
    deprec = x["tratamento"].isin(["deprec_bens", "deprec_benfeitorias", "deprec_software"])
    x["frac"] = np.where(deprec, np.clip((x["ano"] - 2026) * renov, 0, 1), 1.0)
    custo_pleno = x["pago_ano"] + x["ibs_cbs_cobrado"] - x["cred_ibs_cbs_pleno"] - x["cred_pc_ano"]
    x["custo_ano"] = np.where(desp, D + (custo_pleno - D) * x["frac"] + x["estorno"], 0.0)
    x["cred_ibs_cbs"] = x["cred_ibs_cbs_pleno"] * x["frac"]
    x["ibs_cbs_cobrado_pleno"] = x["ibs_cbs_cobrado"]
    x["ibs_cbs_cobrado"] = x["ibs_cbs_cobrado"] * x["frac"]
    # outra receita (R = valor contábil, positivo): valor cobrado do cliente mantido
    R = x["valor"]
    x["liq_base"] = np.where(rec, R * (1 - pce - ii), 0.0)
    x["base_A"] = np.where(rec, R / (1 + k * (1 - ii * f)), 0.0)
    x["deb_A"] = np.where(rec, k * x["base_A"] * (1 - ii * f), 0.0)
    x["liq_A"] = np.where(rec, x["base_A"] * (1 - pce * pcv - ii * f), 0.0)
    # verba-desconto: reduz o crédito das compras (R × mix do ano)
    x["estorno_receita"] = np.where(rec, R * em * mix, 0.0)
    x["estorno_ibs_cbs"] = x["estorno_ibs_cbs"] + x["estorno_receita"]
    # valor no ano (sinal da DRE) e efeito
    outro = np.where(x["tipo"] == "icms_custo", x["valor"] * f, x["valor"])      # não recorrente: valor contábil (sem efeito)
    x["valor_A"] = np.where(desp, -x["custo_ano"], np.where(rec, R + x["liq_A"] - x["liq_base"] - x["estorno_receita"], outro))
    x["efeito_A"] = x["valor_A"] - x["valor"]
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
            partes.append(f"IBS/CBS de {mi(ci)} pago ao fornecedor e recuperado como crédito: muda só a apuração (neutro no resultado)")
        sem_cred = (d["ibs_cbs_cobrado"] - d["cred_ibs_cbs"]).sum()
        if sem_cred > 5e3:
            partes.append(f"IBS/CBS de {mi(sem_cred)} sem crédito (vedação, benefício sem convenção ou uso pessoal) vira custo")
        est = d["estorno"].sum()
        if abs(est) > 5e3:
            partes.append(f"estorno do crédito das mercadorias doadas ({mi(est)})")
        loc = d[d["tratamento"].astype(str).str.startswith("loc_")]
        if len(loc):                                                 # aluguel por classe de locador
            ef_ = lambda z: float((-z["valor"] - z["custo_ano"]).sum())
            it, dm = loc[loc["tratamento"] == "loc_pr_integrou"], loc[loc["tratamento"] != "loc_pr_integrou"]
            if len(it):
                pr = float(it["valor"].sum() / loc["valor"].sum()) if loc["valor"].sum() else 0.0
                hoje = ("hoje com crédito de PIS/COFINS tomado na EFD, vedado pela Lei 10.865, art. 31, §3º (risco)"
                        if float(it["credito_pc_atual"].max()) > 0 else "hoje sem crédito de PIS/COFINS (Lei 10.865, art. 31, §3º)")
                e1 = ef_(it)
                partes.append(f"imóveis que já foram da empresa ({pr:.0%} do aluguel): {hoje}; na reforma, crédito integral de IBS/CBS – "
                              f"{'ganho' if e1 > 0 else 'perda'} de {mi(abs(e1))}")
            e2 = ef_(dm)
            partes.append(f"demais aluguéis (partes relacionadas, terceiros, imunes e Simples): {'ganho' if e2 > 0 else 'perda'} de {mi(abs(e2))}")
    ic = x[x["tipo"] == "icms_custo"]["valor"].sum()
    if abs(ic) > 5e3:
        partes.append(f"ICMS não recuperável ({mi(-ic)}) some com o ICMS")
    rec = x[x["tipo"] == "receita"]
    if len(rec) and abs(rec["valor"].sum()) > 5e3:
        partes.append(f"débito de IBS/CBS sobre {mi(rec['valor'].sum())} de receitas: o preço mantido reduz a receita líquida")
        er = rec["estorno_receita"].sum()
        if abs(er) > 5e3:
            partes.append(f"verbas-desconto reduzem o crédito das compras em {mi(er)}")
    sem = x[x["tipo"].isin(["sem_efeito", "nao_recorrente"])]["valor"].sum()
    if abs(sem) > 5e3 and not partes:
        partes.append("sem efeito de IBS/CBS (folha, tributos, financeiro, provisões…)")
    elif abs(sem) > 5e3:
        partes.append(f"{mi(abs(sem))} sem efeito")
    txt = "; ".join(partes)
    return (txt[:1].upper() + txt[1:]) if txt else ""


def montar_dre(cl: pd.DataFrame, calc: pd.DataFrame, op: dict, cfg: Configuracao, cenario: str) -> pd.DataFrame:
    """Linhas × anos da DRE consolidada. Colunas: linha, nivel, tipo, chave, explicacao, soma, <anos>. Com o mapa da DRE gerencial do
    cliente (cl.ger_linha), as linhas são os detalhamentos (N) agrupados pelos grupos (T) do cliente."""
    if "ger_linha" in cl.columns:
        return montar_dre_gerencial(cl, calc, op, cfg, cenario)
    O = op[cenario]
    anos = list(O.index); a0, a1 = anos[0], anos[-1]
    col = f"valor_{cenario}"
    from .apresentacao import mi as _mi
    _mi2 = lambda v: _mi(v, 2)
    piv = calc[~calc["grupo_dre"].isin([GRUPO_IR, GRUPO_FORA, GRUPO_OPERACAO])].pivot_table(
        index="grupo_dre", columns="ano", values=col, aggfunc="sum").reindex(columns=anos).fillna(0.0)
    # contas de operação (tipo operacao) com grupo fora da operação não existem; contas sem efeito com grupo "operação" ficam aqui
    lin = []

    def add(rot, vals, nivel=1, tipo="valor", chave="", expl=""):
        r_ = dict(linha=rot, nivel=nivel, tipo=tipo, chave=chave, explicacao=expl)
        r_.update({a: float(v) for a, v in zip(anos, vals)})
        lin.append(r_)

    expl_rb = "Mantida: o preço ao consumidor não muda."
    add("Receita bruta de vendas", O["receita_bruta"], 1, "valor", "rb", expl_rb)
    add("(−) ICMS sobre vendas", O["icms"], 2, "valor", "icms", "Reduzido a 90%, 80%, 70% e 60% da alíquota de 2029 a 2032; extinto em 2033.")
    add("(−) PIS/COFINS sobre vendas", O["pis_cofins"], 2, "valor", "pc", "Extinto em 2027 (substituído pela CBS).")
    if O["ipi"].abs().sum() > 0.5:
        add("(−) IPI sobre vendas", O["ipi"], 2, "valor", "ipi", "Zerado em 2027 (exceto Zona Franca).")
    add("(−) CBS sobre vendas", O["cbs"], 2, "valor", "cbs", "CBS do cronograma × cClassTrib de cada produto (reduções de 60% e alíquota zero) – módulo 1.")
    add("(−) IBS sobre vendas", O["ibs"], 2, "valor", "ibs", "IBS de 0,10% (2027) a 17,70% (2033) × cClassTrib – módulo 1.")
    add("(−) Devoluções e cancelamentos", O["devolucao"], 2, "valor", "dev", "Acompanham a receita bruta.")
    add("(=) Receita líquida de vendas", O["receita_liquida"], 0, "subtotal", "rl",
        "Varia com a troca de ICMS e PIS/COFINS por CBS e IBS.")
    add("(−) Custo das mercadorias vendidas", O["cmv"], 2, "valor", "cmv",
        "Créditos de CBS/IBS nas compras substituem os de ICMS e PIS/COFINS; IPI e Imposto Seletivo ficam no custo – módulo 1.")
    if op["base"].get("perdas", 0.0):
        add("(−) Estorno de crédito sobre perdas de estoque", O["estorno_perdas"], 2, "valor", "est",
            f"Perdas de estoque do CMV ({_mi2(-op['base']['perdas'])}) × alíquota média de crédito de IBS/CBS das compras do ano "
            "(LC 214, art. 47, §§6º e 7º); o estorno de ICMS de hoje cai com o ICMS.")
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
    add("(=) Resultado operacional (EBIT)", ebit, 0, "subtotal", "ebit",
        "Resultado depois das outras despesas e receitas. A DRE para aqui: resultado financeiro e IR/CSLL ficam fora (foco nos tributos indiretos).")
    return pd.DataFrame(lin)


def _topo_dre(O, add) -> None:
    add("Receita bruta de vendas", O["receita_bruta"], 1, "valor", "rb", "Mantida: o preço ao consumidor não muda.")
    add("(−) ICMS sobre vendas", O["icms"], 2, "valor", "icms", "Reduzido a 90%, 80%, 70% e 60% da alíquota de 2029 a 2032; extinto em 2033.")
    add("(−) PIS/COFINS sobre vendas", O["pis_cofins"], 2, "valor", "pc", "Extinto em 2027 (substituído pela CBS).")
    if O["ipi"].abs().sum() > 0.5:
        add("(−) IPI sobre vendas", O["ipi"], 2, "valor", "ipi", "Zerado em 2027 (exceto Zona Franca).")
    add("(−) CBS sobre vendas", O["cbs"], 2, "valor", "cbs", "CBS do cronograma × cClassTrib de cada produto (reduções de 60% e alíquota zero) – módulo 1.")
    add("(−) IBS sobre vendas", O["ibs"], 2, "valor", "ibs", "IBS de 0,10% (2027) a 17,70% (2033) × cClassTrib – módulo 1.")
    add("(−) Devoluções e cancelamentos", O["devolucao"], 2, "valor", "dev", "Acompanham a receita bruta.")
    add("(=) Receita líquida de vendas", O["receita_liquida"], 0, "subtotal", "rl", "Varia com a troca de ICMS e PIS/COFINS por CBS e IBS.")


def montar_dre_gerencial(cl: pd.DataFrame, calc: pd.DataFrame, op: dict, cfg: Configuracao, cenario: str) -> pd.DataFrame:
    """DRE pela estrutura gerencial do cliente: receita e tributos sobre vendas (módulo 1); bloco do lucro bruto com o CMV aberto
    pelas linhas do cliente (módulo 1) e as demais contas do bloco (módulo 2); despesas totais por grupo (T) e detalhamento (N) →
    EBITDA; abaixo do EBITDA (depreciação, holding, não operacionais) → resultado operacional (EBIT). Financeiro e IR/CSLL ficam fora."""
    from . import dre_gerencial as dg
    from .apresentacao import mi as _mi
    _mi2 = lambda v: _mi(v, 2)
    O = op[cenario]
    anos = list(O.index); a0, a1 = anos[0], anos[-1]
    col = f"valor_{cenario}"
    lin = []

    def add(rot, vals, nivel=1, tipo="valor", chave="", expl="", soma=""):
        r_ = dict(linha=rot, nivel=nivel, tipo=tipo, chave=chave, explicacao=expl, soma=soma)
        r_.update({a: float(v) for a, v in zip(anos, vals)})
        lin.append(r_)
        return pd.Series([float(v) for v in vals], index=anos)

    _topo_dre(O, add)
    cfg = dg.cfg_de(cl, cfg)                                           # layout e grupos da DRE gerencial do projeto
    b_lb, b_desp, b_ll = dg.blocos(cfg)
    fora_n = {normaliza(g_) for g_ in dg.fora_da_dre(cfg)}           # grupos fora da DRE operacional (config do projeto)
    info = cl[~cl["tipo"].isin(["operacao", "fora"])].drop_duplicates("ger_linha").set_index("ger_linha")[["ger_grupo", "ger_bloco", "ger_pacote"]]
    piv = calc.pivot_table(index="grupo_dre", columns="ano", values=col, aggfunc="sum").reindex(columns=anos).fillna(0.0)
    base0 = calc[calc["ano"] == a0].groupby("grupo_dre")["valor"].sum()
    linhas = []
    rot_cmv = {k.upper() for k in op.get("cmv_linhas", {})}
    for lab, d in op.get("cmv_linhas", {}).items():
        linhas.append((d["bloco"] or b_lb, d["grupo"], "c:" + lab, d.get("rotulo") or lab, O["c:" + lab], d["base"],
                       "Contas do CMV contábil × variação do custo simulado no módulo 1 (créditos de CBS/IBS no lugar de ICMS e PIS/COFINS)."))
    for lab in piv.index:
        if lab not in info.index:
            continue
        g, b = info.at[lab, "ger_grupo"], info.at[lab, "ger_bloco"]
        if normaliza(g) in fora_n:
            continue
        rot = info.at[lab, "ger_pacote"] or lab
        rot = f"{rot} – demais contas" if lab.upper() in rot_cmv else rot
        linhas.append((b or b_desp, g, "g:" + lab, rot, piv.loc[lab], float(base0.get(lab, 0.0)), _txt_grupo(lab, calc, a1, a0)))
    L = pd.DataFrame(linhas, columns=["bloco", "grupo", "chave", "rot", "serie", "base", "expl"])
    L = L[[float(s_.abs().max()) >= 0.5 for s_ in L["serie"]]]          # linhas zeradas em todos os anos ficam fora
    dg.avisa_blocos(L["bloco"], cfg)                                   # bloco com outro nome: aviso (as linhas dele ficariam fora)
    val = {}
    nb_ = L["bloco"].astype(str).map(normaliza)

    def bloco(nome):
        chaves = []
        x = L[nb_ == normaliza(nome)]                                  # sem acento nem caixa ("Lucro Líquido" = "Lucro Liquido")
        for g in dg.ordem_grupos(nome, x.sort_values("base", key=abs, ascending=False)["grupo"], cfg):
            filhos = x[x["grupo"] == g].sort_values("base", key=abs, ascending=False)
            tot = pd.Series(0.0, index=anos)
            for f in filhos.itertuples():
                tot = tot + f.serie.reindex(anos).astype(float)
            val["t:" + g] = add(g, tot, 1, "grupo", "t:" + g, "", "|".join(filhos["chave"]))
            for f in filhos.itertuples():
                add(f.rot, f.serie.reindex(anos), 2, "valor", f.chave, f.expl)
            chaves.append("t:" + g)
        return chaves

    soma_ = lambda ks: sum((val[k] for k in ks), pd.Series(0.0, index=anos))
    t_lb = bloco(b_lb)
    partes = ["rl"] + t_lb
    lb = O["receita_liquida"] + soma_(t_lb)
    if op["base"].get("perdas", 0.0):
        add("(−) Estorno de crédito sobre perdas de estoque", O["estorno_perdas"], 2, "valor", "est",
            f"Perdas de estoque do CMV ({_mi2(-op['base']['perdas'])}) × alíquota média de crédito de IBS/CBS das compras do ano "
            "(LC 214, art. 47, §§6º e 7º); o estorno de ICMS de hoje cai com o ICMS.")
        lb = lb + O["estorno_perdas"]
        partes.append("est")
    val["lb"] = add("(=) Lucro bruto", lb, 0, "subtotal", "lb", "Bloco do lucro bruto da DRE gerencial do cliente.", "|".join(partes))
    t_d = bloco(b_desp)
    val["ebitda"] = add("(=) EBITDA", val["lb"] + soma_(t_d), 0, "subtotal", "ebitda", "Lucro bruto menos as despesas totais da DRE gerencial.",
                        "|".join(["lb"] + t_d))
    t_l = bloco(b_ll)
    add("(=) Resultado operacional (EBIT)", val["ebitda"] + soma_(t_l), 0, "subtotal", "ebit",
        "Depois da depreciação, da holding e dos não operacionais. A DRE para aqui: resultado financeiro e IR/CSLL ficam fora "
        "(foco nos tributos indiretos).", "|".join(["ebitda"] + t_l))
    return pd.DataFrame(lin)


def apuracao(calc: pd.DataFrame, op: dict, cenario: str) -> pd.DataFrame:
    """Apuração dos tributos sobre o consumo por ano: operação (escala contábil) + crédito/débito adicional de despesas e outras receitas."""
    ap = op["apuracao"].copy()
    anos = list(ap.index)
    g = calc.groupby("ano")
    d = calc["tipo"] == "despesa"
    ap["cred_ibs_cbs_despesas"] = calc[d].groupby("ano")["cred_ibs_cbs"].sum().reindex(anos).fillna(0.0)
    ap["cred_pc_despesas_hoje"] = calc[d].groupby("ano")["cred_pc_hoje"].sum().reindex(anos).fillna(0.0)
    ap["cred_pc_despesas_ano"] = calc[d].groupby("ano")["cred_pc_ano"].sum().reindex(anos).fillna(0.0)
    ap["deb_ibs_cbs_outras"] = g[f"deb_{cenario}"].sum().reindex(anos).fillna(0.0)
    ap["credito_adicional"] = ap["cred_ibs_cbs_despesas"] + ap["cred_pc_despesas_ano"] - ap["cred_pc_despesas_hoje"]
    # estorno de créditos (perdas de estoque, doações, verbas-desconto): IBS/CBS a mais; ICMS estornado hoje cai com o ICMS
    ap["estorno_ibs_cbs"] = ap["estorno_perdas_ibs_cbs"] + calc.groupby("ano")["estorno_ibs_cbs"].sum().reindex(anos).fillna(0.0)
    ap["estorno_icms_var"] = ap["estorno_perdas_icms_var"] + calc[d].groupby("ano")["estorno_icms_var"].sum().reindex(anos).fillna(0.0)
    ap["ibs_cbs_recolher"] = (ap["deb_ibs_cbs_vendas"] + ap["deb_ibs_cbs_outras"] - ap["cred_ibs_cbs_compras"] - ap["cred_ibs_cbs_despesas"]
                              + ap["estorno_ibs_cbs"])
    ap["atual_recolher"] = ap["deb_atual_vendas"] - ap["cred_atual_compras"] - ap["cred_pc_despesas_ano"] + ap["estorno_icms_var"]
    ap["total_recolher"] = ap["ibs_cbs_recolher"] + ap["atual_recolher"]
    return ap


def indicadores(dre: pd.DataFrame, ap: pd.DataFrame, op: dict, cenario: str, calc: pd.DataFrame | None = None) -> pd.DataFrame:
    anos = [c for c in dre.columns if isinstance(c, (int, np.integer))]
    a0 = anos[0]
    L = dre.set_index("chave")
    v = lambda k: L.loc[k, anos].astype(float)
    rl, rb = v("rl"), v("rb")
    grp = dre[dre["chave"].str.startswith("g:")]
    ganho = grp[anos].sum() - grp[anos[0]].sum()                       # outras despesas e receitas frente ao ano-base
    trib_v = dre[dre["chave"].isin(["icms", "pc", "ipi", "cbs", "ibs"])][anos].sum()
    deb_preco = -trib_v + ap["deb_ibs_cbs_outras"].reindex(anos).fillna(0.0)
    out = [
        ("Receita bruta de vendas", rb, "rs"),
        ("Tributos sobre vendas", trib_v, "rs"),
        ("Receita líquida de vendas", rl, "rs"),
        ("Variação da receita líquida frente ao ano-base", rl - rl[a0], "rs"),
        ("Lucro bruto", v("lb"), "rs"),
        ("Margem bruta (% da receita líquida)", v("lb") / rl, "pct"),
        ("Variação do lucro bruto frente ao ano-base", v("lb") - v("lb")[a0], "rs"),
        ("EBITDA", v("ebitda"), "rs"),
        ("Margem EBITDA (% da receita líquida)", v("ebitda") / rl, "pct"),
        ("Variação do EBITDA frente ao ano-base", v("ebitda") - v("ebitda")[a0], "rs"),
        ("Resultado operacional (EBIT)", v("ebit"), "rs"),
        ("Margem operacional – EBIT (% da receita líquida)", v("ebit") / rl, "pct"),
        ("Variação do EBIT frente ao ano-base", v("ebit") - v("ebit")[a0], "rs"),
        ("Crédito de IBS/CBS sobre outras despesas", ap["cred_ibs_cbs_despesas"], "rs"),
        ("Ganho no resultado das outras despesas e receitas", ganho, "rs"),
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
    op = operacao(cl, m1, cfg)
    calc = calculo_contas(cl, cfg, anos, m1)
    r = dict(anos=anos, op=op, calc=calc)
    for c in CENARIOS:
        dre = montar_dre(cl, calc, op, cfg, c)
        ap = apuracao(calc, op, c)
        r[c] = dict(dre=dre, apuracao=ap, indicadores=indicadores(dre, ap, op, c, calc))
    return r
