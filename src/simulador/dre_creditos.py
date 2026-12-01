"""DRE do cliente com os créditos sobre despesas: 2025 = PIS/COFINS apropriado na EFD-Contribuições (base do crédito), ao lado do saldo
da ECD de cada conta e da diferença; 2027 = CBS + IBS de teste; 2029–2033 = CBS e IBS – da simulação do módulo 2.

Estrutura: modelo de DRE do cliente (dre_modelo.py – linhas com os códigos reduzidos de cada rubrica); reduzido → conta contábil pelo
plano de contas do modelo (sistema atual) e pela planilha da DRE gerencial (reduzido do sistema anterior, quando houve troca de ERP).
Créditos da EFD por conta contábil (efd_contribuicoes.py). Créditos lançados em contas que não são rubricas da DRE: só o de aluguel lançado
em conta de receita de aluguéis ganha linha própria; os lançados em contas de ativo (imobilizado, almoxarifado), estoque, CMV e receita de
vendas ficam fora da DRE com créditos – aparecem na aba "EFD x ECD por conta" e a diferença está em gerar()["credito_efd_fora_dre"].

Saídas: Excel (DRE com créditos, EFD × ECD por conta, notas) e apresentação com um slide de comentário por grupo de contas
(textos_despesas.py) e o slide da locação de imóveis por classe de locador (config/locacao_classes.csv; parâmetro share_pr_integrou).
"""
from __future__ import annotations

import re
from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc_

from . import dre_gerencial, dre_modelo, efd_contribuicoes
from .config import Configuracao
from .despesas import normaliza
from .textos_despesas import LOCACAO, ORDEM, TEXTOS, alias as _alias, textos as _textos

ANOS_PLENOS = [2029, 2030, 2031, 2032, 2033]
# créditos da EFD em contas que não são rubricas da DRE: só o aluguel lançado em conta de receita de aluguéis vira linha própria (rubrica
# âncora, rótulo, palavra no nome da conta na EFD). Contas de ativo (imobilizado, almoxarifado), estoque, CMV e receita de vendas ficam fora
# da DRE com créditos (aba "EFD x ECD por conta")
SINTETICAS = [("ALUGUEIS E CONDOMINIOS", "Aluguel – crédito lançado em conta de receita de aluguéis", "ALUGUE")]
# rótulos do topo da DRE (config/dre_creditos_rotulos.csv do projeto – parametro;valor) e grupo das bonificações na DRE gerencial
ARQ_ROTULOS = "dre_creditos_rotulos.csv"
ROTULOS_PADRAO = dict(receita="Receita com vendas", devolucoes="Devoluções e vendas canceladas", vendas_brutas="Vendas brutas",
                      impostos="Impostos sobre vendas", receita_liquida="Receita líquida", cmv="Custo das mercadorias vendidas",
                      margem_pdv="Margem bruta de vendas", bonificacoes="Bonificações e outras receitas comerciais",
                      margem_comercial="Margem Comercial", grupo_bonificacoes="Bonificações",
                      nota_bonificacoes="Bonificações mantidas no valor de 2025 – tratamento das verbas comerciais a definir com a empresa.")


def _h(x) -> float:
    """Valor do ano-base do modelo do cliente: vazio (None/NaN) = 0."""
    return 0.0 if x is None or pd.isna(x) else float(x)


def disponivel(pasta) -> bool:
    linhas, _ = dre_modelo.ler(pasta)
    return not linhas.empty and not efd_contribuicoes.ler(pasta).empty


def montar(pasta, cfg: Configuracao | None = None) -> dict:
    from .resultado_completo import montar as montar_rc
    cfg = cfg or Configuracao(projeto=Path(pasta))           # config do projeto (premissas e tabelas do cliente)
    R = montar_rc(pasta, cfg)
    cl, calc, op = R["cl"], R["calc"], R["op"]
    linhas, plano = dre_modelo.ler(pasta)
    efd = efd_contribuicoes.ler(pasta)
    if linhas.empty or efd.empty:
        raise ValueError("importe o modelo de DRE do cliente e a EFD-Contribuições (Complementos) antes de gerar a DRE com créditos")
    red = dre_gerencial.reduzidos(pasta)
    red_cons = dict(zip(plano["reduzido"], plano["conta"]))
    red_sis = {(r.sistema.strip().upper(), str(r.reduzido)): r.conta for r in red.itertuples()} if len(red) else {}
    par = cfg.parametros_anos().set_index("ano")
    frac = cfg.gerais_num("share_pr_integrou", 0.5)
    ecd = cl.set_index("conta")["valor"]
    trat = cl.set_index("conta")["tratamento"]
    ef = efd.groupby("cod_cta").agg(base=("bc_pis", "sum"), pis=("vl_pis", "sum"), cofins=("vl_cofins", "sum"))
    ef["cred"] = ef["pis"] + ef["cofins"]
    origem = efd.assign(o=efd["reg"] + " nat. " + efd["nat"]).groupby("cod_cta")["o"].agg(lambda s: ", ".join(sorted(set(s))))
    nome_efd = efd.drop_duplicates("cod_cta").set_index("cod_cta")["nome_cta"] if "nome_cta" in efd else pd.Series(dtype=str)
    from .dre_consolidada import contas_perdas, linha_operacao
    perdas = cl[contas_perdas(cl, linha_operacao(cl))].set_index("conta")["valor"]
    cbs_frac = {a: float(par.at[a, "cbs"] / (par.at[a, "cbs"] + par.at[a, "ibs"])) if (par.at[a, "cbs"] + par.at[a, "ibs"]) else 1.0 for a in par.index}

    # linhas do modelo → contas
    from .dre_gerencial import layout as _lay_g
    sis_ant = (dre_modelo.layout(cfg)["sistema_anterior"] or _lay_g(cfg)["sistema_anterior"]).strip().upper()
    red_qq = {}                                             # sem sistema anterior informado: o reduzido em qualquer sistema da planilha
    for (s_, r_), c_ in red_sis.items():
        red_qq.setdefault(r_, c_)
    L = []
    for r in linhas.itertuples():
        reds = [x for x in (r.desp, r.prov, r.ver) if x]
        if not reds and not r.rms and not str(r.descricao).strip():
            continue                                        # linha sem nome no modelo do cliente (total auxiliar)
        cs = [red_cons.get(x) for x in reds]               # sistema atual: só o plano de contas (sub-reduzido do cliente não puxa a conta inteira)
        if r.rms:                                           # reduzido do sistema anterior: pela planilha da DRE gerencial
            cs.append(red_sis.get((sis_ant, r.rms)) if sis_ant else red_qq.get(str(r.rms)))
        cs = list(dict.fromkeys(c for c in cs if c))
        L.append(dict(desp=r.desp, prov=r.prov, ver=r.ver, rms=r.rms, descr=r.descricao, h=r.valor_cliente, contas=cs,
                      folha=bool(reds or r.rms), pct=bool(r.pct), sint=False))
    # contas da ECD que o modelo do cliente não liga a nenhuma rubrica (config/dre_contas_extras.csv: conta;rubrica)
    if cfg.existe("dre_contas_extras.csv"):
        for r in cfg.ler("dre_contas_extras.csv").itertuples():
            alvo = next((l for l in L if l["folha"] and normaliza(l["descr"]) == normaliza(r.rubrica)), None)
            if alvo is not None and r.conta not in alvo["contas"]:
                alvo["contas"].append(r.conta)
    # rubricas que o modelo do cliente não tem (config/dre_linhas_extras.csv do projeto: rubrica;depois_de;contas;pc_sobre_contabil)
    if cfg.existe("dre_linhas_extras.csv"):
        for r in cfg.ler("dre_linhas_extras.csv").itertuples():
            pos = [i for i, l in enumerate(L) if normaliza(l["descr"]) == normaliza(r.depois_de)]
            if pos:
                L.insert(pos[-1] + 1, dict(desp="", prov="", ver="", rms="", descr=str(r.rubrica), h=0.0,
                                           contas=[c.strip() for c in str(r.contas).split(",") if c.strip()], folha=True, pct=False, sint=False, extra=True,
                                           pc_contabil=_num_br(getattr(r, "pc_sobre_contabil", ""))))
    # conta repetida em mais de uma rubrica do modelo: fica na rubrica com a mesma descrição da conta; senão, só na primeira
    desc_c = cl.drop_duplicates("conta").set_index("conta")["descricao"].astype(str).map(normaliza).to_dict()
    from collections import Counter
    cont_ = Counter(c for l in L if l["folha"] for c in l["contas"])
    for c, n_ in cont_.items():
        if n_ < 2:
            continue
        donas = [l for l in L if l["folha"] and c in l["contas"] and normaliza(l["descr"]) == desc_c.get(c)]
        if donas:
            for l in L:
                if l["folha"] and c in l["contas"] and l is not donas[0]:
                    l["contas"] = [x for x in l["contas"] if x != c]
    vistas = set()
    for l in L:
        l["repetidas"] = [c for c in l["contas"] if c in vistas]
        l["contas"] = [c for c in l["contas"] if c not in vistas]
        vistas.update(l["contas"])
    # créditos da EFD em contas que não são rubricas: linhas próprias
    usadas = {c for l in L if l["folha"] for c in l["contas"]}
    fora = [c for c in ef.index if c not in usadas and abs(ef.at[c, "cred"]) > 0.005]
    for ancora, rot, palavra in SINTETICAS:
        cs = [c for c in fora if palavra in normaliza(nome_efd.get(c, ""))]
        fora = [c for c in fora if c not in cs]
        if not cs:
            continue
        cand = [i for i, l in enumerate(L) if l["folha"] and normaliza(l["descr"]) == ancora] or [i for i, l in enumerate(L) if l["folha"]]
        ia = max(cand)
        L.insert(ia + 1, dict(desp="", prov="", ver="", rms="", descr=rot, h=0.0, contas=cs, folha=True, pct=False, sint=True, ancora=ia))
        for l in L[ia + 2:]:
            if l.get("sint") and l["ancora"] > ia:
                l["ancora"] += 1
    # hierarquia: subtotal = folhas seguintes cuja soma do 2025 do cliente bate com ele; senão (lucro bruto, EBITDA, lucro), as folhas acima
    filhos_de, casado = _hierarquia(L)
    # grupo de comentário de cada rubrica: o subtotal casado mais interno com texto
    grupo = {}
    ALIAS = _alias(cfg)                                     # nomes do modelo do cliente → grupo de texto (config do projeto)
    for j, l in enumerate(L):
        if not l["folha"]:
            continue
        cands = sorted([i for i in casado if j in filhos_de[i]], key=lambda i: len(filhos_de[i]))
        k = next((ALIAS[normaliza(L[i]["descr"])] for i in cands if normaliza(L[i]["descr"]) in ALIAS), None)
        grupo[j] = k or ALIAS.get(normaliza(l["descr"]), "OUTRAS")

    estorno_perdas = int(cfg.gerais_num("dre_estorno_perdas", 0))
    # rubricas sem crédito de CBS/IBS por premissa (config/dre_sem_credito.csv do projeto – rubrica ou subtotal do modelo): o CBS/IBS fica
    # dentro do valor e não volta como crédito
    sem_cred, motivo_sem_cred, rub_sem_cred = set(), {}, []
    if cfg.existe("dre_sem_credito.csv"):
        for r in cfg.ler("dre_sem_credito.csv").itertuples():
            for i, l in enumerate(L):
                if normaliza(l["descr"]) != normaliza(r.rubrica):
                    continue
                fs = [l] if l["folha"] else [L[j] for j in filhos_de.get(i, [])]
                for f_ in fs:
                    sem_cred.update(f_["contas"])
                    motivo_sem_cred[normaliza(f_["descr"])] = str(r.motivo)
                    if f_["descr"] not in rub_sem_cred:
                        rub_sem_cred.append(f_["descr"])
    # depreciação e amortização: bens comprados até 2026 seguem a apropriação de crédito de hoje (crédito presumido – LC 214, art. 380) –
    # sem efeito na DRE (parâmetro dre_deprec_mantida). Sem renovação (frac = 0): valor do ano = contábil, sem CBS/IBS nem crédito – também
    # no custo do módulo 2 (dre_regra_credito_efd = 0), que já vem calculado com a renovação
    deprec_mantida = bool(int(cfg.gerais_num("dre_deprec_mantida", 1)))
    if deprec_mantida:
        from .dre_consolidada import TRAT_DEPREC as _TD
        calc = calc.copy()
        md_ = calc["tratamento"].isin(_TD)
        calc.loc[md_, "frac"] = 0.0
        if md_.any():
            est_d = calc.loc[md_, "estorno"] if "estorno" in calc else 0.0
            calc.loc[md_, "custo_ano"] = np.where(calc.loc[md_, "tipo"].eq("despesa"), -calc.loc[md_, "valor"] + est_d, 0.0)
            calc.loc[md_, "valor_A"] = np.where(calc.loc[md_, "tipo"].eq("despesa"), -calc.loc[md_, "custo_ano"], calc.loc[md_, "valor"])
            calc.loc[md_, "efeito_A"] = calc.loc[md_, "valor_A"] - calc.loc[md_, "valor"]
            for c_ in ("cred_ibs_cbs", "ibs_cbs_cobrado"):
                if c_ in calc:
                    calc.loc[md_, c_] = 0.0
    cred = calc.pivot_table(index="conta", columns="ano", values="cred_ibs_cbs", aggfunc="sum").fillna(0.0)
    # PIS/COFINS de hoje sobre outras receitas e receitas financeiras (EFD, F100 com IND_OPER 1/2 – na ECD fica nas deduções da receita bruta,
    # fora das rubricas): entra na própria rubrica em 2025 (contábil = receita − PIS/COFINS; coluna do crédito de PIS/COFINS, negativa) e acaba em 2027
    deb_efd = efd_contribuicoes.ler_debitos(pasta)
    deb_pc = pd.Series(dtype=float)
    if len(deb_efd):
        deb_pc = (deb_efd["vl_pis"] + deb_efd["vl_cofins"]).groupby(deb_efd["cod_cta"]).sum()
        alvo_ = cl.drop_duplicates("conta").set_index("conta")
        ok_ = [c for c in deb_pc.index if c in alvo_.index and float(alvo_.at[c, "valor"]) > 0
               and str(alvo_.at[c, "tratamento"]) in (RECEITA_PC_HOJE | {"financeiro"}) and abs(deb_pc[c]) > 0.5
               and float(ef["cred"].get(c, 0.0)) <= 0.0]          # conta com crédito na EFD (linha própria de crédito) fica de fora
        deb_pc = deb_pc.reindex(ok_)
    # embalagens (dre_embalagens_do_modelo): sem saldo próprio na ECD (o consumo sai no CMV) – entram pelo 2025 do modelo do cliente, numa
    # conta do modelo por rubrica (MODELO-<reduzido>), com o tratamento de material de uso e consumo; o mesmo valor sai do CMV no topo
    emb_tot = 0.0
    if int(cfg.gerais_num("dre_embalagens_do_modelo", 1)):
        tpl_ = calc[calc["tratamento"].eq("material_consumo") & calc["tipo"].eq("despesa")]
        if len(tpl_):
            c_tpl = tpl_.groupby("conta")["valor"].sum().abs().idxmax()
            tpl_ = tpl_[tpl_["conta"].eq(c_tpl)]
            moeda = [c for c in calc.columns if c not in ("conta", "descricao", "grupo_dre", "tratamento", "tipo", "ger_grupo", "cpa_efd", "ano",
                                                         "proporcao", "creditavel", "credito_pc_atual", "pc_embutido", "iss_icms_embutido",
                                                         "reducao", "base_cred_pc", "estorno_mix", "estorno_icms_hoje", "cbs_ibs",
                                                         "pis_cofins_vigente", "fator_icms", "teste", "mix_credito", "aliq_especifica", "k", "g0",
                                                         "frac") and pd.api.types.is_numeric_dtype(calc[c])]
            novos, ecd, trat = [], ecd.copy(), trat.copy()
            for i, l in enumerate(L):
                if not (l["folha"] and grupo.get(i) == "EMBALAGENS") or not l["h"] or abs(sum(float(ecd.get(c, 0.0)) for c in l["contas"])) > 1:
                    continue
                c_ = f"MODELO-{l['desp'] or i}"
                h_ = float(l["h"])
                for a_, t_ in tpl_.groupby("ano"):
                    tot_t = float(t_["valor"].sum())
                    if abs(tot_t) < 1e-9:                     # conta modelo zerada no ano: sem proporção (nada a copiar)
                        continue
                    f_ = h_ / tot_t
                    n_ = t_.copy()
                    n_[moeda] = n_[moeda] * f_
                    for e_ in ("estorno", "estorno_ibs_cbs", "estorno_icms_var", "estorno_receita"):
                        if e_ in n_:
                            n_[e_] = 0.0
                    n_["conta"] = c_; n_["descricao"] = l["descr"].upper()
                    novos.append(n_)
                l["contas"] = l["contas"] + [c_]
                ecd.loc[c_] = h_; trat.loc[c_] = "material_consumo"
                emb_tot += h_
            if novos:
                calc = pd.concat([calc] + novos, ignore_index=True)
    # rubrica com o PIS/COFINS de hoje pela alíquota sobre o contábil (dre_linhas_extras.csv do projeto, coluna pc_sobre_contabil) – quando a
    # base da EFD não corresponde à conta
    for l in L:
        if l.get("pc_contabil"):
            for c in l["contas"]:
                deb_pc.loc[c] = float(l["pc_contabil"]) * float(ecd.get(c, 0.0))
    # o PIS/COFINS de hoje sobre essas receitas não mexe no contábil (2025 = 2027 = valor bruto): é só o ganho avulso na última coluna

    def cred_ano(c, a):
        if c in perdas.index:
            if not estorno_perdas:
                return 0.0
            tot = float(perdas.sum()) or 1.0
            return float(op["A"].at[a, "estorno_perdas_ibs_cbs"]) * float(perdas[c]) / tot
        return float(cred.at[c, a]) if c in cred.index else 0.0

    renov = 0.0 if deprec_mantida else cfg.gerais_num("renovacao_imobilizado_ano", 0.1)
    # F130 com base ≈ valor de aquisição = crédito integral no mês (nada continua depois de 2027); só o parcelado (1/48 etc.) continua
    integral = (efd["reg"] == "F130") & (efd["bc_pis"] >= 0.5 * efd["valor"])
    ef_reg = (efd.assign(cr=efd["vl_pis"] + efd["vl_cofins"], reg=efd["reg"].where(~integral, "F130_integral"))
              .pivot_table(index="cod_cta", columns="reg", values="cr", aggfunc="sum")
              .reindex(columns=["F120", "F130"]).fillna(0.0))

    def presumido(c, a):
        """Crédito de PIS/COFINS de bens comprados até 2026 que continua como crédito presumido da CBS (LC 214, art. 380; Decreto
        12.955/2026, art. 604): depreciação/amortização (F120) × parte do imobilizado ainda não renovada; quota mensal de 1/48 (F130) até
        acabarem as quotas (média do ano: 2027 87,5%, 2028 62,5%, 2029 37,5%, 2030 12,5%) – o F130 integral (base = valor de aquisição)
        já foi todo aproveitado no mês da compra."""
        if c not in ef_reg.index or a < 2027:
            return 0.0
        fr = min(max((a - 2026) * renov, 0.0), 1.0)
        q = max(0.0, 1 - ((a - 2026) - 0.5) / 4)
        return float(ef_reg.at[c, "F120"]) * (1 - fr) + float(ef_reg.at[c, "F130"]) * q

    # custo do ano pelo módulo 2: a ECD das contas com crédito hoje já vem líquida do crédito (lançado em PIS/COFINS a recuperar) – o preço pago
    # é reconstituído; sai o PIS/COFINS embutido pelo fornecedor e o ISS/ICMS conforme o cronograma; CBS/IBS por fora, com crédito
    custo_m2 = calc.pivot_table(index="conta", columns="ano", values="valor_A", aggfunc="sum")
    dec_calc = _decompor_calc(calc)
    red_tab = red_ii_tab = pd.Series(dtype=float)
    bruto = bool(int(cfg.gerais_num("dre_preco_bruto_mantido", 1)))
    det = pd.DataFrame(columns=DET)
    tr_rows = pd.DataFrame()
    if int(cfg.gerais_num("dre_regra_credito_efd", 1)):
        # regra da DRE com créditos (dre_regra_credito_efd): conta com crédito de PIS/COFINS na EFD = saldo da ECD já líquido – mantém o
        # valor; parte sem crédito = saldo bruto – sai só o PIS/COFINS embutido (ISS e ICMS ficam como custo); CBS/IBS calculado sobre o valor
        rg = _regra_efd(calc, ef, bruto, sem_cred)
        det = rg[DET]
        nd = calc[~calc["tipo"].eq("despesa")]
        soma_ = lambda s1, s2: pd.concat([s1, s2]).groupby(level=[0, 1]).sum()
        if bruto:
            # valor bruto: receitas e ICMS não recuperável mantêm o valor; conta sem CBS/IBS com crédito de PIS/COFINS hoje perde o crédito
            ndv = nd.assign(cr_pc=np.where(nd["tipo"].eq("sem_efeito"), nd["conta"].map(ef["cred"]).fillna(0.0).clip(lower=0.0), 0.0))
            ndv["cr_pc"] = ndv["cr_pc"] * ndv["valor"] / ndv.groupby(["conta", "ano"])["valor"].transform("sum").replace(0, np.nan)
            ndv["cr_pc"] = ndv["cr_pc"].fillna(0.0)
            # receitas tributadas (aluguel, reembolso de IPTU, serviços): mesmo valor cobrado; o débito de CBS/IBS sai de dentro dele
            trib_ = ndv["tipo"].eq("receita") & ndv["tratamento"].isin(RECEITA_TRIBUTADA)
            ndv["deb_br"] = np.where(trib_, ndv["k"] * ndv["valor"] * (1 - ndv["iss_icms_embutido"] * ndv["fator_icms"] - _pce_rec(ndv, deb_pc)), 0.0)
            # PIS/COFINS e ISS sobre receitas de serviço (linhas próprias na DRE): o PIS/COFINS acaba em 2027, o ISS cai pelo cronograma
            tor_ = ndv["tratamento"].eq("tributo_outras_receitas")
            iss_ = ndv["descricao"].astype(str).map(normaliza).str.contains(r"\bISS\b", regex=True)   # não pega "COMISSOES"
            ndv["sai_trib"] = np.where(tor_, ndv["valor"] * (1 - np.where(iss_, ndv["fator_icms"], 0.0)), 0.0)
            ndv["valor_A"] = ndv["valor"] - ndv["cr_pc"] - ndv["deb_br"] - ndv["sai_trib"]
            ndv["cred_ibs_cbs"] = 0.0
            dnd = ndv[["conta", "ano"]].copy()
            for k_ in DEC:
                dnd[k_] = 0.0
            dnd["cred_pc_hoje"] = -ndv["cr_pc"]
            dnd["deb_rec"] = -ndv["deb_br"]
            dnd["trib_rec"] = -ndv["sai_trib"]
            tr_rows = ndv[tor_]
            dnd = dnd.groupby(["conta", "ano"])[list(DEC)].sum()
            nd = ndv
        else:
            dnd = _decompor_calc(nd)
        custo_m2 = soma_(nd.groupby(["conta", "ano"])["valor_A"].sum(), rg["liq"]).unstack("ano")
        cred = soma_(nd.groupby(["conta", "ano"])["cred_ibs_cbs"].sum(), rg["cred"]).unstack("ano").fillna(0.0)
        dec_calc = pd.concat([dnd, rg[list(DEC)]]).groupby(level=[0, 1]).sum()
        red_tab, red_ii_tab = rg["red"], rg["red_ii"]

    rec_ = calc[calc["tipo"].eq("receita")]
    if len(rec_):
        R_ = rec_["valor"]
        pc_r = 0.0 * R_
        if bruto:                                        # valor bruto: receitas tributadas com débito dentro do valor cobrado
            tr_ = rec_["tratamento"].isin(RECEITA_TRIBUTADA).astype(float)
            icms_r = R_ * rec_["iss_icms_embutido"] * rec_["fator_icms"] * tr_
            pc_r = R_ * _pce_rec(rec_, deb_pc) * tr_
            base_r = (R_ - icms_r - pc_r) * tr_
            cob_r = rec_["k"] * base_r                      # débito (positivo na receita)
        else:
            base_r, cob_r, icms_r = rec_["base_A"], -rec_["deb_A"], 0.0 * R_
        cpc_r = 0.0 * R_
        det_r = pd.DataFrame({"conta": rec_["conta"], "ano": rec_["ano"], "vc25": R_, "cpc25": cpc_r, "emb_pc25": R_ * rec_["pc_embutido"],
                              "emb_ii25": R_ * rec_["iss_icms_embutido"], "vc": R_, "icms": icms_r, "pcemb": pc_r, "ret": 0.0, "base": base_r,
                              "cob": cob_r, "cr": 0.0, "cf": 0.0, "est": 0.0, "isai": 0.0, "pl": 0.0,
                              "tr": 0.0}).groupby(["conta", "ano"])[DET].sum()
        det = pd.concat([det.astype(float), det_r]) if len(det) else det_r
    if bruto and int(cfg.gerais_num("dre_regra_credito_efd", 1)) and len(tr_rows):
        # tributos sobre receitas de serviço: o que sai (PIS/COFINS em 2027; ISS pelo cronograma) na coluna dos tributos que saem
        V_ = tr_rows["valor"]
        iss_t = tr_rows["descricao"].astype(str).map(normaliza).str.contains(r"\bISS\b", regex=True)
        det_t = pd.DataFrame({"conta": tr_rows["conta"], "ano": tr_rows["ano"], "vc25": V_, "cpc25": 0.0, "emb_pc25": 0.0, "emb_ii25": 0.0,
                              "vc": V_ - tr_rows["sai_trib"], "icms": np.where(iss_t, tr_rows["sai_trib"], 0.0),
                              "pcemb": np.where(iss_t, 0.0, tr_rows["sai_trib"]), "ret": 0.0, "base": 0.0, "cob": 0.0, "cr": 0.0, "cf": 0.0,
                              "est": 0.0, "isai": 0.0, "pl": 0.0, "tr": 1.0}).groupby(["conta", "ano"])[DET].sum()
        det = pd.concat([det.astype(float), det_t])

    def memoria(cs, a, sint, liq):
        """Memória da DRE 2025 × ano (sinal da DRE): valor contábil com os tributos, crédito de hoje, base e CBS/IBS do ano; o que não é
        explicado pelas colunas (estornos, ICMS não recuperável, crédito presumido, IR/CSLL) fica em 'est'."""
        m = dict.fromkeys(DET, 0.0)
        for c in cs:
            if not sint and (c, a) in det.index:
                for k_ in DET:
                    m[k_] += float(det.at[(c, a), k_])
            else:                                           # sem memória: valor bruto = saldo + crédito de hoje, mantido no ano
                e_, c_ = (0.0 if sint else float(ecd.get(c, 0.0))), float(ef["cred"].get(c, 0.0))
                m["vc25"] += e_ - c_; m["cpc25"] += c_; m["vc"] += e_ - c_
        m["liq"] = liq
        m["est"] = liq - m["vc"] - m["cr"] - m["cf"]   # outros efeitos: estornos, presumido, ICMS não rec., IR/CSLL
        return m

    def valores(l):
        cs = l["contas"]
        v = dict(h=float(l["h"] or 0.0) if not l["pct"] else 0.0, ecd=float(sum(ecd.get(c, 0.0) for c in cs)),
                 base=float(sum(ef["base"].get(c, 0.0) for c in cs)), c25=float(sum(ef["cred"].get(c, 0.0) for c in cs)))
        if l.get("sint"):                                   # linha só de crédito (contas de ativo, receita, CMV): sem o saldo da conta
            v["ecd"] = 0.0
        v["dif"] = v["base"] - (-v["ecd"])
        v["pres"] = {}
        for a in [2027] + ANOS_PLENOS:
            v["pres"][a] = float(sum(presumido(c, a) for c in cs))
            v[a] = (0.0 if l.get("sint") else float(sum(cred_ano(c, a) for c in cs))) + v["pres"][a]
        # despesa líquida do ano: custo do módulo 2 nas contas calculadas; nas demais (perdas do CMV etc.), despesa − crédito de hoje + crédito
        v["liq"] = {}
        for a in [2027] + ANOS_PLENOS:
            t_ = 0.0
            for c in cs:
                if l.get("sint"):
                    continue
                if c in custo_m2.index and a in custo_m2.columns and pd.notna(custo_m2.at[c, a]):
                    t_ += float(custo_m2.at[c, a])
                else:
                    t_ += float(ecd.get(c, 0.0)) - float(ef["cred"].get(c, 0.0)) + cred_ano(c, a) + presumido(c, a)
            v["liq"][a] = t_ + ((v[a] - v["c25"]) if l.get("sint") else 0.0)
        # o que muda o valor de 2025 para o ano (soma = despesa líquida do ano − saldo da ECD de 2025)
        v["dec"] = {}
        for a in [2027] + ANOS_PLENOS:
            d_ = dict.fromkeys(DEC, 0.0)
            for c in cs:
                if l.get("sint"):
                    break
                if (c, a) in dec_calc.index:
                    for k_ in DEC:
                        d_[k_] += float(dec_calc.at[(c, a), k_])
                else:
                    ca = cred_ano(c, a)
                    d_["cred_pc_hoje"] -= float(ef["cred"].get(c, 0.0))
                    d_["cred_ibs_cbs" if ca >= 0 else "estorno"] += ca
                    d_["presumido"] += presumido(c, a)
            if l.get("sint"):
                d_["cred_pc_hoje"] = -v["c25"]; d_["presumido"] = v["pres"][a]
            v["dec"][a] = d_
        # PIS/COFINS embutido retirado do preço (R$, positivo = despesa menor) – só a parte da despesa sem crédito hoje
        v["red"] = {a: 0.0 if l.get("sint") else float(sum(red_tab.get((c, a), 0.0) for c in cs)) for a in [2027] + ANOS_PLENOS}
        v["red_ii"] = {a: 0.0 if l.get("sint") else float(sum(red_ii_tab.get((c, a), 0.0) for c in cs)) for a in [2027] + ANOS_PLENOS}
        if bruto:                                           # preço bruto mantido: nada sai do preço; o crédito de PIS/COFINS de hoje acaba (−)
            v["red"] = {a: v["dec"][a]["cred_pc_hoje"] + v["dec"][a]["pc_preco"] for a in [2027] + ANOS_PLENOS}
            v["red_ii"] = {a: v["dec"][a]["iss_icms_preco"] for a in [2027] + ANOS_PLENOS}
        v["aluguel"] = any(trat.get(c) == "aluguel_imovel_pj" for c in cs)
        v["gx"] = 0.0 if l.get("sint") else float(sum(deb_pc.get(c, 0.0) for c in cs))   # PIS/COFINS de hoje que deixa de ser pago (ganho avulso)
        v["mem"] = {a: memoria(cs, a, l.get("sint"), v["liq"][a]) for a in [2027] + ANOS_PLENOS}
        return v

    for l in L:
        if l["folha"]:
            l["v"] = valores(l)
            l["vc"] = {c: valores(dict(l, contas=[c])) for c in l["contas"]}
    # energia: meses com base de crédito muito abaixo do padrão – indício (a confirmar) de energia fora da EFD
    en = efd[(efd["reg"] == "C500") | ((efd["nat"] == "04") & ~efd["nome_cta"].fillna("").str.upper().str.contains("DIESEL"))] \
        .groupby("mes")["bc_pis"].sum() if "nome_cta" in efd else pd.Series(dtype=float)
    ref = float(en.nlargest(4).mean()) if len(en) >= 6 else 0.0          # padrão = média dos 4 maiores meses
    meses_en = [m for m, v in en.items() if v < 0.6 * ref] if ref else []
    # reduzido de cada conta (sistema atual pelo plano do modelo; sistema anterior pelo principal – o mais curto – da DRE gerencial)
    cod_conta = {}
    if len(red):
        for r in red.sort_values("reduzido", key=lambda x: x.str.len()).itertuples():
            cod_conta.setdefault(r.conta, str(r.reduzido))
    cod_conta.update({c: r_ for r_, c in red_cons.items()})
    R["embutidos"] = _embutidos_m1(pasta)
    from .dre_gerencial import parametros as _par_rot
    rot_ = _par_rot(ARQ_ROTULOS, ROTULOS_PADRAO, cfg)
    topo = _topo(R, cl, cod_conta, emb_tot, rot_)
    from .despesas import classes_locacao
    calc_loc = calc[calc["tratamento"].astype(str).str.startswith("loc_")].copy()
    calc_loc["efeito_m2"] = calc_loc["efeito_A"]                        # cálculo do módulo 2 (locador presumido tira só 3,65%)
    regra_ = int(cfg.gerais_num("dre_regra_credito_efd", 1))
    rl_ = _regra_efd_linhas(calc, ef, bruto, sem_cred) if regra_ else None

    def pela_regra(sub):
        """Slides de detalhe (locação, combustíveis, depreciação) com os mesmos números da DRE: crédito e efeito pela regra da EFD."""
        sub = sub.copy()
        if rl_ is not None and len(sub):
            sub["cred_ibs_cbs"] = rl_.loc[sub.index, "cred"]
            sub["efeito_A"] = rl_.loc[sub.index, "efeito"]
        return sub
    calc_loc = pela_regra(calc_loc)
    obs = cfg.ler("observacoes_rubricas.csv") if cfg.existe("observacoes_rubricas.csv") else pd.DataFrame(columns=["chave", "observacao"])
    obs = sorted(((normaliza(k), t) for k, t in zip(obs["chave"], obs["observacao"])), key=lambda x: -len(x[0]))
    from .despesas import tratamentos as _trat_tab
    ajustes = efd_contribuicoes.ler_ajustes(pasta)
    from .dre_consolidada import TRAT_DEPREC
    calc_dep = pela_regra(calc[calc["tratamento"].isin(TRAT_DEPREC)])
    from .dre_consolidada import combustiveis
    comb = combustiveis(cfg)
    calc_comb = pela_regra(calc[calc["tratamento"].isin(set(comb["tratamento"]))])
    pres_tot = {a: sum(presumido(c, a) for c in ef_reg.index) for a in range(2027, 2034)}
    from .config import _num
    pr_loc = cfg.ler("locacao_partes_relacionadas.csv") if cfg.existe("locacao_partes_relacionadas.csv") else pd.DataFrame()
    if len(pr_loc):
        pr_loc["proporcao_12m"] = _num(pr_loc["proporcao_12m"])
    simples = {}
    if cfg.existe("textos_simples_tratamentos.csv"):
        ts_ = cfg.ler("textos_simples_tratamentos.csv")
        simples = {str(t): (str(x), str(b)) for t, x, b in zip(ts_["tratamento"], ts_["texto"], ts_["base"])}
    extras_ = [str(r_.rubrica) for r_ in cfg.ler("dre_linhas_extras.csv").itertuples()] if cfg.existe("dre_linhas_extras.csv") else []
    M = dict(sem_cred=sem_cred, motivo_sem_cred=motivo_sem_cred, deb_pc=deb_pc, deprec_mantida=deprec_mantida, textos_simples=simples, bruto=bruto, L=L, filhos=filhos_de, grupo=grupo, frac=frac, calc_loc=calc_loc, calc_dep=calc_dep, obs=obs, trat_tab=_trat_tab(cfg), ajustes=ajustes,
             estorno_perdas=estorno_perdas, textos=_textos(cfg), rub_sem_cred=rub_sem_cred, rot=rot_, cod_rot=dre_modelo.rotulos(cfg), linhas_extras=extras_,
             contas_extras=cfg.existe("dre_contas_extras.csv"), aliq_ir=cfg.gerais_num("aliquota_ir_csll_marginal", 0.34),
                revisar=set(cl.loc[cl["revisar"].astype(bool), "conta"]) if "revisar" in cl.columns else set(), calc_comb=calc_comb, comb=comb,
                ibs_anos={a: float(par.at[a, "ibs"]) for a in par.index}, ibs_comb_fator=cfg.gerais_num("ibs_combustivel_fator", 1.0),
                aliq33=(float(par.at[2033, "cbs"]), float(par.at[2033, "ibs"])), ef_reg=ef_reg, pres_tot=pres_tot, renov=renov, classes_loc=classes_locacao(cfg), pr_loc=pr_loc, cbs_frac=cbs_frac, efd=efd, ef=ef, ef_v=ef, origem=origem, ecd=ecd, cl=cl,
                meses_energia=meses_en, energia_mes=en, trat=trat, casado=casado, topo=topo, cod_conta=cod_conta,
                nome_efd=nome_efd)
    _ajusta_ir(M, cfg)
    for l in L:                                         # IR/CSLL recalculado: 'outros' da memória fecha com o valor do ano
        if l["folha"]:
            for a, m in l["v"]["mem"].items():
                dl = l["v"]["liq"][a] - m["liq"]
                m["est"] += dl; m["liq"] += dl
    return M


def _hierarquia(L: list[dict]) -> tuple[dict, set]:
    """Filhos de cada subtotal do modelo (índices em L) e os subtotais casados pelo 2025 do cliente. Valor vazio (None/NaN) conta como
    zero; rubricas extras da config do projeto (extra=True, sem valor do cliente) logo depois da última filha entram no mesmo subtotal."""
    filhos_de, casado = {}, set()
    for i, l in enumerate(L):
        if l["folha"] or l["pct"] or l["h"] is None or pd.isna(l["h"]):
            continue
        acum, fs = 0.0, []
        for j in range(i + 1, len(L)):
            if not L[j]["folha"] or L[j]["sint"]:
                continue
            acum += _h(L[j]["h"]); fs.append(j)
            if abs(acum - l["h"]) <= max(1.0, abs(l["h"]) * 1e-6):
                # rubricas extras (dre_linhas_extras.csv, sem 2025 do cliente) logo depois da última filha: do mesmo subtotal. Linhas do
                # próprio modelo com valor zero (ex.: IFRS 16, JCP) seguem fora – o cliente não as soma nesse subtotal
                for k in range(j + 1, len(L)):
                    if L[k]["sint"]:
                        continue
                    if not (L[k]["folha"] and L[k].get("extra")):
                        break
                    fs.append(k)
                filhos_de[i] = fs; casado.add(i); break
        if i not in filhos_de and abs(float(l["h"])) < 1.0:
            # título zerado no modelo do cliente sem rubricas que somem zero (ex.: bloco "Overhead Margem Total"): fica zerado
            filhos_de[i] = []; casado.add(i)
        if i not in filhos_de:
            base = next((k for k in range(i) if "|" in l["descr"] and L[k]["descr"].strip().lower() == l["descr"].split("|")[0].strip().lower()), None)
            # "EBITDA | ex-IFRS16" = o EBITDA de cima (as linhas de IFRS 16 já estão fora); senão, as folhas acima
            filhos_de[i] = list(filhos_de[base]) if base is not None and base in filhos_de else [j for j in range(i) if L[j]["folha"]]
            if "IFRS" in normaliza(l["descr"]):           # "ex-IFRS16": sem o estorno do aluguel, a amortização do direito de uso e os juros
                filhos_de[i] = [j for j in filhos_de[i] if not _ifrs16(L[j]["descr"])]
    for j, l in enumerate(L):
        if l["sint"]:
            for fs in filhos_de.values():
                if l["ancora"] in fs and j not in fs:
                    fs.append(j)
    return filhos_de, casado

def _premissas(M: dict) -> dict:
    """Premissas efetivas do projeto em texto curto, montadas pelos parâmetros (nada fixo do cliente): perdas, doações, depreciação,
    rubricas sem crédito, receitas com PIS/COFINS de hoje, energia/água/gás e IR/CSLL."""
    renov = float(M.get("renov", 0.0) or 0.0)
    nomes_sc = [_nome_rubrica(n) for n in M.get("rub_sem_cred", [])]
    gx = any(abs(l.get("v", {}).get("gx", 0.0)) > 0.5 for l in M.get("L", []) if l.get("folha"))
    aliq = float(M.get("aliq_ir", 0.34))
    return dict(
        perdas=("Perdas de estoque: estorno do crédito de CBS/IBS (LC 214/2025, art. 47, §§6º e 7º)." if M.get("estorno_perdas") else
                "Perdas de estoque: sem estorno do crédito (tese de não estorno nas quebras)."),
        doacoes=("Sem estorno de crédito nas doações (doação em dinheiro)." if M.get("bruto") else ""),
        estorno=(("sem estorno de crédito (doação em dinheiro" + ("" if M.get("estorno_perdas") else "; tese de não estorno nas quebras") + ")")
                 if M.get("bruto") else "estornos de crédito pelo tratamento"),
        deprec=("Depreciação: sem efeito – os bens comprados até 2026 mantêm a apropriação de crédito de hoje (LC 214/2025, art. 380)."
                if M.get("deprec_mantida") else
                f"Depreciação: efeito pela renovação do imobilizado ({renov:.0%} ao ano) e crédito presumido de CBS dos bens antigos "
                "(LC 214/2025, art. 380)."),
        sem_cred=("Sem crédito de CBS/IBS por premissa do estudo: " + ", ".join(nomes_sc) + "." if nomes_sc else ""),
        receitas_pc=("Receitas com PIS/COFINS de hoje (EFD): o contábil fica igual em 2025 e no ano – o PIS/COFINS que acaba em 2027 é ganho "
                     "avulso." if gx else ""),
        energia=("Energia, água e gás: ganho = crédito de CBS/IBS − crédito de PIS/COFINS de hoje; o ICMS de energia e gás sai da tarifa pelo "
                 "cronograma (2029 a 2033); ressarcimentos cobrados de terceiros perdem só o PIS/COFINS embutido, sem ICMS." if M.get("bruto") else ""),
        ir=(f"IR/CSLL: {aliq:.0%} sobre a variação do lucro antes dos impostos (estimativa)." if M.get("ir_recalculado") else
            "IR/CSLL: mantido no valor de 2025 (não recalculado)."),
    )


def _borda_esq(cel, cor="E59A19", largura=19050, lado="lnL"):
    """Linha vertical na célula (divisão entre os anos na tabela da DRE): lnL à esquerda, lnR à direita."""
    from pptx.oxml.ns import qn
    tcPr = cel._tc.get_or_add_tcPr()
    for e in tcPr.findall(qn(f"a:{lado}")):
        tcPr.remove(e)
    ln = tcPr.makeelement(qn(f"a:{lado}"), {"w": str(largura), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": cor}))
    ln.append(sf)
    ln.append(ln.makeelement(qn("a:prstDash"), {"val": "solid"}))
    tcPr.insert(0 if lado == "lnL" else len(tcPr.findall(qn("a:lnL"))), ln)


def _outros(v: dict, a: int) -> float:
    """Parte da variação 2025 → ano que não é PIS/COFINS nem ICMS/ISS retirado nem IR/CSLL: CBS/IBS que vira custo (sem crédito), estorno
    de crédito (perdas, doações), débito sobre receitas e crédito de PIS/COFINS de hoje lançado fora da despesa. Sinal da DRE."""
    return float(v["liq"][a] - v["ecd"] - v.get("red", {}).get(a, 0.0) - v.get("red_ii", {}).get(a, 0.0)
                 - v.get("dec", {}).get(a, {}).get("ir_csll", 0.0))


def _embutidos_m1(pasta) -> dict:
    """PIS/COFINS monofásico e ICMS-ST embutidos que saem do custo das mercadorias, por ano (módulo 1 – simulador.db), na mesma escala das
    demais linhas do módulo 1 na DRE (× fator_dre da base, como em dre_consolidada.modulo1_anos)."""
    import sqlite3
    arq = Path(pasta) / "simulador.db"
    if not arq.exists():
        return {}
    try:
        with sqlite3.connect(f"file:{arq.as_posix()}?mode=ro", uri=True) as con:
            t = pd.read_sql("SELECT ano, SUM(mono_fora) AS mono, SUM(st_fora) AS st FROM resultado_agregado WHERE dimensao = 'total' GROUP BY ano", con)
            try:
                f = pd.read_sql("SELECT fator_dre FROM base_info", con)["fator_dre"]
                fator = float(f.iloc[0] or 1.0) if len(f) else 1.0
            except Exception:  # noqa: BLE001
                fator = 1.0
    except Exception:  # noqa: BLE001
        return {}
    return {int(r.ano): (float(r.mono or 0.0) * fator, float(r.st or 0.0) * fator) for r in t.itertuples()}


def _ifrs16(descr: str) -> bool:
    n = normaliza(descr)
    return "IFRS" in n or n == "DIREITO DE USO"


def _ajusta_ir(M: dict, cfg: Configuracao) -> None:
    """IR/CSLL dos anos simulados = IR/CSLL de 2025 + alíquota marginal (34%: IRPJ 25% e CSLL 9%) × variação do lucro antes dos impostos
    (estimativa: sem prejuízo fiscal, incentivos ou JCP adicional). JCP e diferidos ficam no valor de 2025. Parâmetros recalcular_ir_csll e
    aliquota_ir_csll_marginal."""
    M["ir_recalculado"] = False
    if not int(cfg.gerais_num("recalcular_ir_csll", 1)):
        return
    import warnings
    aliq = cfg.gerais_num("aliquota_ir_csll_marginal", 0.34)
    dre_ = _linhas_dre(M)
    lair = (next((x for x in dre_ if normaliza(x["rot"]).startswith("LUCRO LIQUIDO ANTES")), None)
            or next((x for x in dre_ if not x.get("pct") and re.match(r"^(?:LUCRO ANTES|RESULTADO ANTES D[OE]S? (?:IMPOSTOS|IR)|LAIR\b)",
                                                                       normaliza(x["rot"]))), None))

    def parte(n: str) -> float:
        """Fração do IR/CSLL da rubrica (IRPJ 25% e CSLL 9% de 34%): pelo nome, sem acento nem caixa."""
        ir = bool(re.search(r"IMPOSTO DE RENDA|\bIRPJ\b|\bIR\b", n))
        cs = bool(re.search(r"CONTRIBUICAO SOCIAL|\bCSLL\b", n))
        return 1.0 if ir and cs else (0.25 / 0.34 if ir else (0.09 / 0.34 if cs else 0.0))
    exatos = {"IMPOSTO DE RENDA", "CONTRIBUICAO SOCIAL", "IRPJ", "CSLL", "IRPJ E CSLL", "IR E CSLL"}
    alvo = [l for l in M["L"] if l["folha"] and normaliza(l["descr"]) in exatos]
    if not alvo:                                       # outros nomes (ex.: "Provisão para IRPJ"); diferidos e JCP ficam no valor de 2025
        alvo = [l for l in M["L"] if l["folha"] and parte(normaliza(l["descr"]))
                and not re.search(r"DIFERID|JCP|CAPITAL PROPRIO", normaliza(l["descr"]))]
    if lair is None or not alvo:
        warnings.warn("DRE com créditos: IR/CSLL não recalculado – o modelo de DRE não tem " + ("a linha do lucro antes dos impostos"
                      if lair is None else "rubricas de IRPJ/CSLL") + " (fica no valor de 2025)", stacklevel=2)
        return
    M["ir_recalculado"] = True
    for l in alvo:
        n = normaliza(l["descr"])
        for a in [2027] + ANOS_PLENOS:
            adj = -aliq * parte(n) * (lair["val"][a] - lair["val"][ANOS_DRE[0]])
            for v in [l["v"]] + ([l["vc"][l["contas"][0]]] if l["contas"] and l["contas"][0] in l["vc"] else []):
                v["liq"][a] += adj
                v["dec"][a]["ir_csll"] += adj


ANOS_DRE = [2025, 2027] + ANOS_PLENOS

# componentes da variação de cada rubrica (2025 → ano), no sinal da DRE (+ melhora o resultado)
DEC = {"pc_preco": "PIS/COFINS embutido que sai do preço do fornecedor",
       "iss_icms_preco": "ISS/ICMS embutido que sai do preço",
       "cred_pc_hoje": "Crédito de PIS/COFINS de hoje que acaba",
       "ibs_cbs": "CBS/IBS cobrado por fora",
       "cred_ibs_cbs": "Crédito de CBS/IBS",
       "estorno": "Estorno de crédito (doação, perdas, verbas)",
       "deb_rec": "Débito de CBS/IBS na receita (preço mantido)",
       "trib_rec": "PIS/COFINS/ISS de hoje na receita que sai",
       "icms_nr": "ICMS não recuperável que some",
       "presumido": "Crédito presumido de CBS (bens antigos)",
       "ir_csll": "IR/CSLL sobre a variação do lucro (alíquota marginal)"}


DET = ["vc25", "cpc25", "emb_pc25", "emb_ii25", "vc", "icms", "pcemb", "ret", "base", "cob", "cr", "cf", "est", "isai", "pl", "tr"]
# energia, água e gás: tarifa sem contrato de preço fixo – com o preço bruto mantido, o ICMS de energia e gás sai da tarifa pelo cronograma;
# ressarcimentos cobrados de terceiros perdem só o PIS/COFINS (regra em _regra_efd_linhas)
PRECO_LIQUIDO = {"energia", "agua", "gas"}
ICMS_SAI_DO_PRECO = PRECO_LIQUIDO
# receitas com débito de CBS/IBS dentro do mesmo valor cobrado (aluguel e reembolso de IPTU, serviços, verbas de serviço, venda de
# imobilizado). A sucata fica fora: é vendida com nota fiscal e já está nas vendas do módulo 1 (PIS/COFINS de hoje e
# CBS/IBS da reforma nas linhas de tributos sobre vendas) – a linha mantém o valor para não contar duas vezes
RECEITA_TRIBUTADA = {"receita_aluguel", "receita_servico", "receita_verbas", "verba_ressarcimento", "receita_venda_imobilizado"}
# receitas cujo PIS/COFINS de hoje (EFD) entra na própria rubrica: as de serviço têm PIS/COFINS em linhas próprias da DRE
RECEITA_PC_HOJE = RECEITA_TRIBUTADA - {"receita_servico"}


def _num_br(x) -> float:
    try:
        return float(str(x).replace(".", "").replace(",", ".")) if str(x).strip() else 0.0
    except ValueError:
        return 0.0


def _pce_rec(x: pd.DataFrame, deb_pc: pd.Series) -> pd.Series:
    """PIS/COFINS de hoje embutido na receita (fração do valor), tirado da base do CBS/IBS: receita de serviço – alíquota do tratamento
    (PIS/COFINS em linhas próprias da DRE); demais – PIS/COFINS da EFD (F100) ÷ receita da conta (zero se a EFD não tem débito)."""
    tot = x.groupby(["conta", "ano"])["valor"].transform("sum").replace(0, np.nan)
    efd_ = (x["conta"].map(deb_pc).fillna(0.0) / tot).fillna(0.0).clip(0.0, 0.0925)
    return pd.Series(np.where(x["tratamento"].eq("receita_servico"), x["pc_embutido"], efd_), index=x.index)


def _regra_efd(calc: pd.DataFrame, ef: pd.DataFrame, bruto: bool = True, sem_cred=frozenset()) -> pd.DataFrame:
    """Regra por conta e ano (soma das linhas de _regra_efd_linhas)."""
    o = _regra_efd_linhas(calc, ef, bruto, sem_cred)
    return o.groupby(["conta", "ano"])[["liq", "red", "red_ii", "cred"] + list(DEC) + DET].sum()


def _regra_efd_linhas(calc: pd.DataFrame, ef: pd.DataFrame, bruto: bool = True, sem_cred=frozenset()) -> pd.DataFrame:
    """Custo das despesas pela regra da DRE com créditos, índice (conta, ano):
    - parte da conta com crédito de PIS/COFINS na EFD (base − crédito, limitada ao saldo): o saldo da ECD já está líquido – valor mantido;
    - parte sem crédito (saldo bruto): sai o PIS/COFINS embutido pelo fornecedor (pc_embutido: 9,25%, 3,65% ou 4,65%) a partir de 2027;
    - ISS e ICMS embutidos (custo hoje: o comércio não credita ICMS de uso e consumo nem de energia) saem do preço com o cronograma
      (fator_icms: 100% em 2027–2028, 90% a 60% de 2029 a 2032, extintos em 2033 – ADCT, art. 128, EC 132/2023), nas duas partes – sobre o
      preço pago (a parte com crédito é reconstituída: saldo ÷ (1 − 9,25% × base_cred_pc));
    - CBS/IBS por fora sobre o valor do ano (base sem o ISS/ICMS que ainda existe); crédito na proporção do tratamento (creditável, convenção,
      redução); sem crédito, o CBS/IBS vira custo. Depreciação: efeito pela renovação do imobilizado (frac); estornos do módulo 2 mantidos.
    bruto=True (dre_preco_bruto_mantido): contratos a preço bruto – o valor de aquisição de cada ano é o
    valor bruto de 2025 (saldo da ECD + crédito de PIS/COFINS da EFD), sem nada retirado; o crédito de PIS/COFINS de hoje acaba em 2027;
    base = valor bruto − ICMS/ISS embutido (cronograma) − PIS/COFINS embutido; CBS/IBS = base × alíquota, dentro do valor bruto (sem gross-up;
    valor bruto de aquisição do ano = valor bruto + CBS/IBS); crédito conforme o tratamento; custo do ano = valor bruto do ano − crédito.
    Sem estorno de crédito (doação em dinheiro; tese de não estorno nas perdas)."""
    x = calc[calc["tipo"].eq("despesa")].copy()
    D = -x["valor"]
    Dc = D.groupby([x["conta"], x["ano"]]).transform("sum")
    bcp = x["base_cred_pc"] if "base_cred_pc" in x else 1.0
    ii, f = x["iss_icms_embutido"], x["fator_icms"]
    if bruto:                                                           # tributo dentro do valor contábil: saldo + crédito da EFD
        cred_c = x["conta"].map(ef["cred"]).fillna(0.0)
        preco = D + np.where(Dc > 0, cred_c * D / Dc.where(Dc > 0, 1.0), 0.0)
        # energia, água e gás: preço bruto como as demais (crédito de PIS/COFINS de hoje na coluna própria; ganho = crédito de CBS/IBS −
        # crédito de PIS/COFINS de hoje); energia e gás: o ICMS sai da tarifa pelo cronograma. Ressarcimentos cobrados de terceiros
        # (valor positivo): perda = só o PIS/COFINS (pc_embutido do valor), sem ICMS e sem CBS/IBS
        tr_ = x.get("tratamento", pd.Series("", index=x.index)).isin(PRECO_LIQUIDO)
        ress = tr_ & x.get("descricao", pd.Series("", index=x.index)).astype(str).map(normaliza).str.contains("RESSARC")
        sai = tr_ & ~ress
        red_ii = np.where(sai, ii * (1 - f) * preco, 0.0)
        red = pd.Series(np.where(ress, x["pc_embutido"] * D, 0.0), index=x.index)
        val = pd.Series(np.where(ress, D - red, preco - red_ii), index=x.index)
    else:
        # parte da conta com crédito de PIS/COFINS na EFD (base − crédito, limitada ao saldo): já líquida; o resto perde o PIS/COFINS embutido
        liq_efd = x["conta"].map(ef["base"] - ef["cred"]).fillna(0.0)
        s = np.where(Dc > 0, np.clip(liq_efd / Dc.where(Dc > 0, 1.0), 0.0, 1.0), 0.0)
        red = D * (1 - s) * x["pc_embutido"] * (1 - x["pis_cofins_vigente"])
        preco = D * (1 - s) + D * s / (1 - 0.0925 * bcp)                # preço pago em 2025 (com ISS/ICMS)
        red_ii = ii * (1 - f) * preco                                   # ISS/ICMS que sai do preço com o cronograma
        val = D - red - red_ii
    pce = x["pc_embutido"]
    if bruto:
        sai_ = sai
        base = pd.Series(np.where(ress, 0.0, val - ii * f * preco - pce * preco), index=x.index)
    else:
        sai_ = ress = pd.Series(False, index=x.index)
        base = val - ii * f * preco
    cob = x["k"] * base
    cobp, credp = x["ibs_cbs_cobrado_pleno"], x["cred_ibs_cbs_pleno"]
    ratio = np.where(cobp.abs() > 1e-9, credp / cobp.where(cobp.abs() > 1e-9, 1.0), x["creditavel"])
    ratio = np.where(x["conta"].isin(sem_cred), 0.0, ratio)           # rubrica sem crédito por premissa (config/dre_sem_credito.csv)
    cr = ratio * cob
    fr = x["frac"]
    cf_ = 0.0 * cob                                                    # CBS/IBS dentro do preço (sem cobrança por fora)
    # preço bruto: compra pelo mesmo valor bruto de hoje, sem gross-up – o CBS/IBS está dentro desse valor e o crédito sai dele;
    # sem estorno (doação em dinheiro, tese de não estorno nas perdas). Regra anterior: CBS/IBS por fora
    est_ = 0.0 * x["estorno"] if bruto else x["estorno"]
    custo = D + ((val + cf_ - cr - D) if bruto else (val + cob - cr - D)) * fr + est_
    o = pd.DataFrame({"conta": x["conta"], "ano": x["ano"], "liq": -custo, "red": red * fr, "red_ii": red_ii * fr, "cred": cr * fr})
    for k_ in DEC:
        o[k_] = 0.0
    o["pc_preco"] = red * fr
    o["iss_icms_preco"] = red_ii * fr
    if bruto:
        o["cred_pc_hoje"] = -(preco - D) * fr                          # crédito de PIS/COFINS de hoje que acaba (preço mantido)
    o["ibs_cbs"] = -cf_ * fr if bruto else -cob * fr
    o["cred_ibs_cbs"] = cr * fr
    o["estorno"] = -est_
    o["efeito"] = o["liq"] - x["valor"]
    # memória (sinal da DRE: despesa negativa, crédito positivo)
    o["vc25"] = -preco; o["cpc25"] = preco - D
    o["emb_pc25"] = -preco * x["pc_embutido"]; o["emb_ii25"] = -preco * ii
    o["vc"] = -(D + (val - D) * fr); o["base"] = -base * fr
    o["icms"] = np.where(ress, 0.0, -ii * f * preco)
    o["pcemb"] = np.where(ress, -red * fr, -pce * preco) if bruto else 0.0     # ressarcimento: PIS/COFINS que sai (perda)
    o["isai"] = np.where(sai_, -red_ii * fr, 0.0)                     # energia e gás: ICMS que sai da tarifa pelo cronograma
    o["pl"] = np.where(sai_, 1.0, 0.0); o["tr"] = np.where(ress, 1.0, 0.0); o["ret"] = 0.0
    o["cob"] = -cob * fr; o["cr"] = cr * fr; o["cf"] = -cf_ * fr; o["est"] = -est_
    return o


def _decompor_calc(calc: pd.DataFrame) -> pd.DataFrame:
    """Variação de cada conta do módulo 2 (valor_A − valor de 2025) aberta por componente, índice (conta, ano)."""
    x = calc
    desp, rec, icm = x["tipo"].eq("despesa"), x["tipo"].eq("receita"), x["tipo"].eq("icms_custo")
    pce, ii, pcv, f, fr = x["pc_embutido"], x["iss_icms_embutido"], x["pis_cofins_vigente"], x["fator_icms"], x["frac"]
    T = x["pago_hoje"] - x["pago_ano"]                                  # tributos embutidos que saem do preço
    wpc, wii = pce * (1 - pcv), ii * (1 - f)
    sw = (wpc + wii).replace(0, np.nan)
    o = pd.DataFrame({"conta": x["conta"], "ano": x["ano"]})
    z = lambda m, v: np.where(m, v, 0.0)
    o["pc_preco"] = z(desp, (fr * T * wpc / sw).fillna(0.0))
    o["iss_icms_preco"] = z(desp, (fr * T * wii / sw).fillna(0.0))
    o["cred_pc_hoje"] = z(desp, -fr * (x["cred_pc_hoje"] - x["cred_pc_ano"]))
    o["ibs_cbs"] = z(desp, -fr * x["ibs_cbs_cobrado_pleno"])
    o["cred_ibs_cbs"] = z(desp, fr * x["cred_ibs_cbs_pleno"])
    o["estorno"] = z(desp, -x["estorno"]) + z(rec, -x["estorno_receita"])
    R = x["valor"]
    o["deb_rec"] = z(rec, x["base_A"] - R)
    o["trib_rec"] = z(rec, R * pce - x["base_A"] * pce * pcv + R * ii - x["base_A"] * ii * f)
    o["icms_nr"] = z(icm, x["valor"] * f - x["valor"])
    o["presumido"] = 0.0
    o["ir_csll"] = 0.0
    return o.groupby(["conta", "ano"])[list(DEC)].sum()


def _topo(R: dict, cl: pd.DataFrame, cod_conta: dict, emb_tot: float = 0.0, rot: dict | None = None) -> list[dict]:
    """Topo da DRE gerencial (de Vendas Brutas à Margem Comercial), conta a conta pelo reduzido: receita e cancelamentos × variação da
    receita do módulo 1, tributos sobre vendas por tributo (módulo 1), CMV × variação do custo e bonificações; crédito das compras de
    mercadorias no CMV (PIS/COFINS em 2025, CBS + IBS a partir de 2027). Rótulos: config/dre_creditos_rotulos.csv do projeto; cada
    subtotal tem uma chave interna (rl = receita líquida, mc = margem comercial…) usada no lugar do rótulo."""
    from .dre_consolidada import contas_perdas, linha_operacao
    rot = dict(ROTULOS_PADRAO, **(rot or {}))
    op, m1 = R["op"], R["m1"]
    A, fat, ap = op["A"], op["fatores"], op["apuracao"]
    lo = linha_operacao(cl)
    perd = contas_perdas(cl, lo)
    g_bon = normaliza(rot["grupo_bonificacoes"])               # grupo das bonificações na DRE gerencial (sem acento nem caixa)
    bon = (lo == "cmv") & (cl["ger_grupo"].astype(str).map(normaliza).eq(g_bon) if "ger_grupo" in cl
                           else cl["descricao"].map(normaliza).str.contains("BONIFIC"))
    ser = lambda v: {a: float(v[a]) for a in ANOS_DRE}
    zero = {a: 0.0 for a in ANOS_DRE}
    linhas = []

    def folhas(mask, fator):
        out = []
        for r in cl[mask].sort_values("valor", key=abs, ascending=False).itertuples():
            if abs(r.valor) < 1:
                continue
            out.append(dict(cod=cod_conta.get(r.conta, ""), rot=str(r.descricao).title(), folha=True,
                            val={a: float(r.valor) * (float(fat.at[a, fator]) if fator else 1.0) for a in ANOS_DRE}, cr=dict(zero)))
        return out

    def sub(chave, filhos, cod=""):
        val = {a: sum(f["val"][a] for f in filhos) for a in ANOS_DRE}
        cr = {a: sum(f["cr"][a] for f in filhos) for a in ANOS_DRE}
        x_ = dict(cod=cod, rot=rot[chave], chave=chave, folha=False, val=val, cr=cr)
        for k_ in ("rd", "ri", "cu"):
            x_[k_] = {a: sum(f[k_][a] for f in filhos) for a in ANOS_DRE}
        return x_

    def decompoe(f, pc=0.0, ii=0.0):
        """Variação 2025 → ano de uma linha do topo: PIS/COFINS e ICMS que saem (pc, ii – frações da variação ou valores) e o resto."""
        f["rd"], f["ri"], f["cu"] = {}, {}, {}
        for a in ANOS_DRE:
            dv = f["val"][a] - f["val"][ANOS_DRE[0]]
            rd_ = pc(a) if callable(pc) else pc * dv
            ri_ = ii(a) if callable(ii) else ii * dv
            f["rd"][a], f["ri"][a], f["cu"][a] = rd_, ri_, dv - rd_ - ri_
        return f

    rec = folhas(lo == "receita", "f_rb"); dev = folhas(lo == "devolucao", "f_rb")
    for f in rec + dev:
        decompoe(f)
    s_rec = sub("receita", rec); s_dev = sub("devolucoes", dev)
    vb = sub("vendas_brutas", [s_rec, s_dev])
    trib = cl[lo == "tributo"]
    cods = lambda pal: " ".join(sorted({cod_conta.get(c, "") for c, d in zip(trib["conta"], trib["descricao"].map(normaliza)) if pal in d} - {""}))[:24]
    imp = [dict(cod=cods("ICMS"), rot="ICMS s/ Vendas", folha=True, val=ser(A["icms"]), cr=dict(zero)),
           dict(cod=cods("PIS") or cods("COFINS"), rot="PIS/COFINS s/ Vendas", folha=True, val=ser(A["pis_cofins"]), cr=dict(zero))]
    if float(A["ipi"].abs().sum()) > 0.5:
        imp.append(dict(cod="", rot="IPI s/ Vendas", folha=True, val=ser(A["ipi"]), cr=dict(zero)))
    imp += [dict(cod="", rot="CBS s/ Vendas", folha=True, val=ser(A["cbs"]), cr=dict(zero)),
            dict(cod="", rot="IBS s/ Vendas", folha=True, val=ser(A["ibs"]), cr=dict(zero))]
    for f in imp:
        decompoe(f, pc=1.0 if f["rot"].startswith("PIS") else 0.0, ii=1.0 if f["rot"].startswith("ICMS") else 0.0)
    s_imp = sub("impostos", imp)
    rl = sub("receita_liquida", [vb, s_imp])
    cmv = folhas((lo == "cmv") & ~perd & ~bon, "f_cmv")
    # crédito das compras de mercadorias (escala contábil): PIS/COFINS hoje; CBS + IBS na reforma – rateado pelas contas do CMV
    esc = float(op["esc_cred"])
    cred_compras = {a: (float(m1.at[a, "pis_cofins_credito"]) * esc if a == ANOS_DRE[0] else float(ap.at[a, "cred_ibs_cbs_compras"]))
                    for a in ANOS_DRE}
    tot_cmv = sum(f["val"][ANOS_DRE[0]] for f in cmv) or 1.0
    # PIS/COFINS monofásico e ICMS-ST embutidos que saem do custo (módulo 1, mesma escala do CMV da DRE: valor de 2025 × fração do custo simulado)
    emb = R.get("embutidos", {})
    c0 = float(fat.at[ANOS_DRE[0], "cmv_sim"]) if "cmv_sim" in fat.columns else 0.0
    for f in cmv:
        f["cr"] = {a: cred_compras[a] * f["val"][ANOS_DRE[0]] / tot_cmv for a in ANOS_DRE}
        v0 = -f["val"][ANOS_DRE[0]]
        decompoe(f, pc=lambda a, v0=v0: v0 * emb.get(a, (0.0, 0.0))[0] / c0 if c0 else 0.0,
                 ii=lambda a, v0=v0: v0 * emb.get(a, (0.0, 0.0))[1] / c0 if c0 else 0.0)
    if abs(emb_tot) > 0.5:                              # embalagens reclassificadas para a linha própria (modelo do cliente)
        cmv.append(decompoe(dict(cod="", rot="(−) Embalagens reclassificadas para a linha Embalagens", folha=True,
                                 val={a: -emb_tot for a in ANOS_DRE}, cr=dict(zero))))
    s_cmv = sub("cmv", cmv)
    mpdv = sub("margem_pdv", [rl, s_cmv])
    bonf = [decompoe(f) for f in folhas(bon, None)]  # bonificações mantidas no valor de 2025
    s_bon = sub("bonificacoes", bonf)
    mc = sub("margem_comercial", [mpdv, s_bon])
    for x in [vb, s_rec] + rec + [s_dev] + dev + [s_imp] + imp + [rl, s_cmv] + cmv + [mpdv, s_bon] + bonf + [mc]:
        linhas.append(x)
    return linhas


# ---------------------------------------------------------------------------------------------------------------- apresentação
def _mi(v):
    """Valor em milhares de reais para a apresentação (1 = mil reais; 10 = dez mil): inteiro com ponto de milhar; abaixo de mil reais,
    uma casa decimal para não aparecer 0 onde há valor."""
    x = float(v or 0.0) / 1e3
    if abs(x) < 0.05:
        return "0"
    if abs(x) < 1:
        return f"{x:.1f}".replace(".", ",")
    return f"{round(x):,.0f}".replace(",", ".")


def _texto_dec(d: dict, minimo: float = 500.0) -> str:
    """Componentes da variação em texto (R$ mil, sinal da DRE: + melhora o resultado), do maior para o menor."""
    it = sorted(((k, x) for k, x in d.items() if abs(x) >= minimo), key=lambda t: -abs(t[1]))
    return "; ".join(f"{DEC[k]} {'+' if x > 0 else '−'}{_mi(abs(x))}" for k, x in it)


MEM_ANOS = (2027, 2033)
MK = ("c25", "cpc", "vb25", "icms", "pc", "base", "calc", "cf", "cib", "ca", "gx", "isai")


def _mem_linha(l: dict, a: int) -> dict:
    """DRE 2025 × ano de uma rubrica (sinal da DRE: despesa negativa, crédito positivo): contábil 2025 e crédito de PIS/COFINS de hoje;
    cálculo do CBS/IBS: valor bruto (contábil − crédito: o PIS/COFINS volta para dentro do valor), ICMS que sai do preço (energia), ICMS/ISS e
    PIS/COFINS embutidos, base e CBS/IBS calculado (dentro do valor bruto – sem gross-up); DRE do ano: crédito de CBS/IBS e contábil do ano
    (valor bruto − ICMS que sai + crédito). 'esp' = linha recalculada fora da regra (IR/CSLL)."""
    v = l["v"]
    m = v.get("mem", {}).get(a)
    c25, ca = v["ecd"], v["liq"][a]
    esp = bool(v.get("dec", {}).get(a, {}).get("ir_csll"))
    if m is None:
        return dict(c25=c25, cpc=0.0, vb25=c25, icms=0.0, pc=0.0, base=0.0, calc=0.0, cf=0.0, cib=0.0, ca=ca, gx=float(v.get("gx", 0.0)),
                    isai=0.0, tipo="n", esp=True, base_f=True)
    gx = float(v.get("gx", 0.0))
    if m.get("tr", 0.0) > 0 and not esp:               # PIS/COFINS e ISS sobre serviços: o que sai fica na coluna do próprio tributo
        return dict(c25=c25, cpc=0.0, vb25=c25, icms=m["icms"], pc=m["pcemb"], base=0.0, calc=0.0, cf=0.0, cib=0.0, ca=ca, gx=gx, isai=0.0,
                    tipo="tr", esp=False, base_f=True)
    calc = 0.0 if esp else m["cob"]
    cf = 0.0 if esp else m.get("cf", 0.0)
    if m.get("pl", 0.0) > 0 and not esp:               # energia, água e gás: preço bruto; ICMS ainda embutido + ICMS que sai da tarifa
        cpc, pc, isai = m["cpc25"], m["pcemb"], m.get("isai", 0.0)
        vb25 = c25 - cpc
        icms = m["icms"] + isai                        # 2027: só o embutido; 2033: só o que sai
        cib = ca - vb25 + isai - cf
        return dict(c25=c25, cpc=cpc, vb25=vb25, icms=icms, pc=pc, base=m["base"], calc=calc, cf=cf, cib=cib, ca=ca, gx=gx, isai=isai,
                    tipo="pl", esp=False, base_f=abs(m["base"] - (vb25 - icms - pc)) < 1.0)
    cpc = m["cpc25"]
    vb25 = c25 - cpc
    tem = abs(calc) > 1e-9
    icms, pc, base = (m["icms"], m["pcemb"], m["base"]) if tem else (0.0, 0.0, 0.0)
    cib = 0.0 if esp else ca - vb25 - cf
    return dict(c25=c25, cpc=cpc, vb25=vb25, icms=icms, pc=pc, base=base, calc=calc, cf=cf, cib=cib, ca=ca, gx=gx, isai=0.0, tipo="n", esp=esp,
                base_f=(not tem) or abs(base - (vb25 - icms - pc)) < 1.0)


def _linhas_dre(M: dict) -> list[dict]:
    """DRE completa (mesclada): topo da DRE gerencial (Vendas Brutas → Margem Comercial) + modelo do cliente (quebras, despesas…).
    Cada linha: cod (reduzido), rot, folha, val {ano} e cr {ano}. Rubricas do modelo: 2025 = saldo da ECD e crédito de PIS/COFINS (EFD);
    anos seguintes = despesa sem o crédito de hoje + crédito de CBS/IBS. Totais sem subtotal casado (Lucro Bruto, EBITDA, Lucro) = Margem
    Comercial + rubricas acima."""
    L, filhos, casado = M["L"], M["filhos"], M["casado"]
    topo = M["topo"]
    ANOS = ANOS_DRE
    # topo (receita, tributos sobre vendas, CMV): a variação vem do módulo 1 – entra inteira na coluna "CBS/IBS sem crédito e outros"
    out = [dict(x) for x in topo]
    for x in out:                                         # topo: variação do módulo 1 em 'outros' (crédito das mercadorias incluído)
        x["mm"] = {a: dict(c25=x["val"][2025], cpc=x["cr"][2025], vb25=x["val"][2025] - x["cr"][2025], icms=0.0, pc=0.0, base=0.0,
                           calc=0.0, cf=0.0, cib=0.0, ca=x["val"][a], gx=0.0, isai=0.0) for a in MEM_ANOS}
    mc = next(x for x in out if x.get("chave") == "margem_comercial")

    def vals(l):
        v = l["v"]
        val = {ANOS[0]: v["ecd"]}; cr = {ANOS[0]: v["c25"]}; rd = {ANOS[0]: 0.0}; ri = {ANOS[0]: 0.0}
        for a in ANOS[1:]:
            val[a] = v["liq"][a] if "liq" in v else v["ecd"] - v["c25"] + v[a]
            cr[a] = v[a]
            rd[a] = v.get("red", {}).get(a, 0.0)
            ri[a] = v.get("red_ii", {}).get(a, 0.0)
        cu = {ANOS[0]: 0.0}
        for a in ANOS[1:]:
            cu[a] = _outros(v, a) if "liq" in v else 0.0
        return val, cr, rd, ri, cu

    vc, mmv = {}, {}
    for i, l in enumerate(L):
        if l["folha"]:
            vc[i] = vals(l)
            mmv[i] = {a: _mem_linha(l, a) for a in MEM_ANOS}
    for i, l in enumerate(L):
        if l["pct"]:
            continue
        if l["folha"]:
            val, cr, rd, ri, cu = vc[i]
            mm = mmv[i]
        else:
            fs = filhos.get(i, [])
            val = {a: sum(vc[j][0][a] for j in fs) for a in ANOS}
            cr = {a: sum(vc[j][1][a] for j in fs) for a in ANOS}
            rd = {a: sum(vc[j][2][a] for j in fs) for a in ANOS}
            ri = {a: sum(vc[j][3][a] for j in fs) for a in ANOS}
            cu = {a: sum(vc[j][4][a] for j in fs) for a in ANOS}
            mm = {a: {k: sum(mmv[j][a][k] for j in fs) for k in MK} for a in MEM_ANOS}
            if i not in casado:
                mm = {a: {k: mm[a][k] + mc["mm"][a][k] for k in MK} for a in MEM_ANOS}                       # total da DRE: parte da margem comercial do topo
                val = {a: val[a] + mc["val"][a] for a in ANOS}
                cr = {a: cr[a] + mc["cr"][a] for a in ANOS}
                cu = {a: cu[a] + mc["cu"][a] for a in ANOS}
                rd = {a: rd[a] + mc["rd"][a] for a in ANOS}
                ri = {a: ri[a] + mc["ri"][a] for a in ANOS}
        if max(abs(x) for x in list(val.values()) + list(cr.values())) < 500:
            continue
        cod = l["desp"] or l["rms"]
        if l["desp"] and l["rms"]:
            cod = f"{l['desp']} · {l['rms']}"
        out.append(dict(cod=cod or "", rot=l["descr"], folha=l["folha"], val=val, cr=cr, rd=rd, ri=ri, cu=cu, idx=i, mm=mm))
    # margens em % da receita líquida (margem comercial, lucro bruto, EBITDA e lucro líquido – primeira ocorrência)
    rl = (next((x for x in out if x.get("chave") == "receita_liquida"), None)
          or next((x for x in out if normaliza(x["rot"]).startswith("RECEITA LIQUIDA")), None))
    if rl:
        final, vistos = [], set()
        for x in out:
            final.append(x)
            nn = normaliza(x["rot"])
            chave = ("MARGEM COMERCIAL" if x.get("chave") == "margem_comercial"
                     else next((k for k in ("MARGEM COMERCIAL", "LUCRO BRUTO", "EBITDA", "LUCRO LIQUIDO") if nn == k), None))
            if chave and chave not in vistos:
                vistos.add(chave)
                final.append(dict(cod="", rot=f"{x['rot']} (% da receita líquida)", folha=False, pct=True, idx=None,
                                  val={a: (x["val"][a] / rl["val"][a]) if rl["val"][a] else 0.0 for a in ANOS}, cr={a: None for a in ANOS}))
        out = final
    return out


def _efeito_rubrica(l) -> dict | None:
    """Valor de 2025 e de cada ano e os fatores da variação (PIS/COFINS e ICMS/ISS que saem, CBS/IBS sem crédito e outros) – sinal da DRE."""
    v = l["v"]
    if l.get("sint") or "liq" not in v:
        return None
    e = {"ecd": v["ecd"]}
    for a in (2027, 2033):
        e[a] = dict(v=v["liq"][a], pc=v.get("red", {}).get(a, 0.0), ii=v.get("red_ii", {}).get(a, 0.0), cu=_outros(v, a))
    return e


def _soma_efeito(x, e):
    if e is None:
        return x
    if x is None:
        return {"ecd": e["ecd"], 2027: dict(e[2027]), 2033: dict(e[2033])}
    x["ecd"] += e["ecd"]
    for a in (2027, 2033):
        for k in ("v", "pc", "ii", "cu"):
            x[a][k] += e[a][k]
    return x


def _texto_custo(e) -> str:
    """Por que o custo muda: valor de 2025, 2027 e 2033, o que sai do custo (PIS/COFINS, ICMS/ISS) e o que aumenta (CBS/IBS sem crédito,
    estornos) – R$ mil."""
    if e is None or max(abs(e[a]["v"] - e["ecd"]) for a in (2027, 2033)) < 500:
        return ""
    desp = e["ecd"] <= 0
    val = (lambda x: _mi(-x)) if desp else _mi
    nome = "Custo" if desp else "Valor"
    t = f" {nome} (R$ mil): 2025 {val(e['ecd'])} → 2027 {val(e[2027]['v'])} → 2033 {val(e[2033]['v'])}."
    saem = []
    if max(e[2027]["pc"], e[2033]["pc"]) >= 500:
        saem.append(f"PIS/COFINS {_mi(e[2033]['pc'])} (a partir de 2027)")
    if e[2033]["ii"] >= 500:
        saem.append(f"ICMS/ISS {_mi(e[2033]['ii'])} (de 2029 a 2033)")
    if saem:
        t += " Sai do custo: " + " e ".join(saem) + "."
    if min(e[2027]["pc"], e[2033]["pc"]) <= -500:
        t += f" Aumenta o custo: crédito de PIS/COFINS de hoje que acaba ({_mi(-e[2027]['pc'])} a partir de 2027 – o preço do fornecedor é mantido)."
    sobe = -e[2033]["cu"] if desp else e[2033]["cu"]
    if abs(e[2033]["cu"]) >= 500 or abs(e[2027]["cu"]) >= 500:
        if e[2033]["cu"] < 0:
            t += f" Aumenta o custo: CBS/IBS sem crédito {_mi(-e[2027]['cu'])} em 2027 e {_mi(-e[2033]['cu'])} em 2033."
        else:
            t += f" Crédito de CBS/IBS reduz o custo: {_mi(e[2027]['cu'])} em 2027 e {_mi(e[2033]['cu'])} em 2033."
    d33 = e[2033]["v"] - e["ecd"]
    if abs(d33) >= 500:
        if desp:
            t += (f" Por isso o custo {'sobe' if d33 < 0 else 'cai'} R$ {_mi(abs(d33))} mil em 2033"
                  + (" – o CBS/IBS sem crédito supera os tributos que saem." if d33 < 0 and saem else "."))
        else:
            t += f" Por isso o valor {'sobe' if d33 > 0 else 'cai'} R$ {_mi(abs(d33))} mil em 2033."
    return t


def _comentarios(M, js):
    """Comentários das despesas de um slide: agrupa as rubricas pelo tratamento da conta principal (descrição e base legal do tratamento),
    observações específicas (config/observacoes_rubricas.csv – a confirmar, quebras, ICMS), crédito de hoje pela EFD e por que o custo muda
    (tributos que saem do custo e CBS/IBS que vira custo)."""
    L, tt, obs = M["L"], M["trat_tab"], M["obs"]
    simples = M.get("textos_simples", {})
    grupos, especiais = {}, {}
    for j in js:
        l = L[j]; v = l["v"]; nome = l["descr"]; nn = normaliza(nome)
        o = M.get("motivo_sem_cred", {}).get(nn) or next((t for k, t in obs if k and k in nn), None)   # sem crédito por premissa prevalece
        conf = any(c in M["revisar"] for c in l["contas"])
        ef_ = _efeito_rubrica(l)
        if o:
            e = especiais.setdefault(o.rstrip(), dict(nomes=[], ef=None))
            e["nomes"].append(nome); e["ef"] = _soma_efeito(e["ef"], ef_)
            continue
        cs = sorted(l["contas"], key=lambda c: -abs(float(M["ecd"].get(c, 0.0))))
        cs = [c for c in cs if str(M["trat"].get(c)) != "fora"] or cs      # conta de compensação não define o texto da rubrica
        t_ = str(M["trat"].get(cs[0])) if cs else ""
        if l.get("sint"):
            chave, txt = ("sint", nome), ("Crédito de PIS/COFINS de aluguel lançado em conta de receita de aluguéis (sem despesa na DRE): "
                                         "mostrado em linha própria (Lei 10.833/2003, art. 3º, IV).")
        elif t_ not in tt.index:
            chave, txt = ("sem_trat", nome), "Tratamento da conta não cadastrado – classificação a confirmar."
        else:
            chave = t_
            if t_ in simples:                               # explicação simples (leigo) + base legal curta
                tx_, bl = simples[t_]
            else:
                tx_, bl = str(tt.at[t_, "descricao"]).strip(chr(34)), str(tt.at[t_, "base_legal"]).strip(chr(34)).strip()
            txt = tx_.rstrip(".") + (f" ({bl})." if bl and bl not in ("—", "-", "nan") else ".")
        g = grupos.setdefault(chave, dict(nomes=[], txt=txt, c25=0.0, cr33=0.0, conf=False, sint=bool(l.get("sint")), ef=None))
        g["nomes"].append(nome); g["c25"] += v["c25"]; g["cr33"] += v[2033]; g["conf"] |= conf
        g["ef"] = _soma_efeito(g["ef"], ef_)
    out = []
    for g in grupos.values():
        nomes = ", ".join(g["nomes"][:6]) + (f" e mais {len(g['nomes']) - 6}" if len(g["nomes"]) > 6 else "")
        txt = g["txt"]
        if g["c25"] > 500:
            txt += f" Hoje a empresa recupera R$ {_mi(g['c25'])} mil de PIS/COFINS."
        if g["cr33"] > 500:
            txt += f" Em 2033 recupera R$ {_mi(g['cr33'])} mil de CBS/IBS."
        txt += _texto_custo(g["ef"])
        if g["conf"]:
            txt += " Classificação a confirmar com o cliente."
        txt = re.sub(r"\s*\((?:ver )?config/[^)]*\)", "", txt)          # referências internas do cadastro não vão para o cliente
        txt = re.sub(r"\s*\(parâmetros? [^)]*\)", "", txt)
        txt = re.sub(r":\s*tratamento [a-z_]+\)", ")", txt)
        out.append((nomes, txt))
    for o, e in especiais.items():                  # observações iguais (ex.: viagens a serviço) num só comentário
        out.append((", ".join(e["nomes"]), o + _texto_custo(e["ef"])))
    return out


def _link_run(run, origem, destino):
    """Hiperlink de um trecho de texto para outro slide (célula de tabela: o python-pptx não tem atalho para isso)."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml.ns import qn
    rid = origem.part.relate_to(destino.part, RT.SLIDE)
    rpr = run._r.get_or_add_rPr()
    for h in rpr.findall(qn("a:hlinkClick")):
        rpr.remove(h)
    h = rpr.makeelement(qn("a:hlinkClick"), {qn("r:id"): rid, "action": "ppaction://hlinksldjump"})
    ext = rpr.find(qn("a:extLst"))
    (ext.addprevious(h) if ext is not None else rpr.append(h))


def _cor_hiperlink(prs, hexa="002366"):
    """Hiperlinks na cor da BMS (no tema), no lugar do azul padrão do PowerPoint."""
    import re as _re
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    th = prs.slide_master.part.part_related_by(RT.THEME)
    xml = th.blob.decode("utf-8")
    for tag in ("hlink", "folHlink"):
        xml = _re.sub(rf"<a:{tag}>.*?</a:{tag}>", f'<a:{tag}><a:srgbClr val="{hexa}"/></a:{tag}>', xml, flags=_re.S)
    th._blob = xml.encode("utf-8")


def gerar_pptx(M: dict, destino, cliente: str = "") -> dict:
    """Capa, resumo por grupo, DRE completa (slide 3 em diante) e, por grupo, o slide de comentário com as rubricas e, abaixo de cada uma,
    as contas contábeis (continua nos slides seguintes se não couber) e, após o de ocupação, o da premissa de locação de imóveis.
    Navegação: cada rubrica da DRE leva ao slide do grupo onde ela está (e cada subtotal de grupo ao primeiro slide do grupo); nos slides
    dos grupos, o botão e o nome da rubrica voltam à página da DRE onde ela está."""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    from .apresentacao import GOLD, Deck, LIGHT, NAVY
    L, grupo, frac = M["L"], M["grupo"], M["frac"]
    d = Deck(f"{cliente} · Créditos sobre despesas: PIS/COFINS hoje × CBS/IBS na reforma · BMS Consultoria Tributária".strip(" ·"))
    d.capa(cliente, "EFD-Contribuições, ECD e simulação 2027–2033")
    for sh in d.prs.slides[0].shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("IBS/CBS por cClassTrib"):
            sh.text_frame.paragraphs[0].runs[0].text = "Créditos sobre despesas – comentários por grupo"
    _cor_hiperlink(d.prs)
    TX = M.get("textos", TEXTOS)
    M["cliente"] = cliente
    chaves = [k for k in ORDEM if k in set(grupo.values())]
    dre = _linhas_dre(M)
    POR_PAG = 24
    pags = [dre[i:i + POR_PAG] for i in range(0, len(dre), POR_PAG)]
    pag_de = {r["idx"]: k for k, pg in enumerate(pags) for r in pg if r.get("idx") is not None}     # índice da página da DRE
    relev = lambda v: max(abs(v[c]) for c in ("ecd", "base", "c25", 2027, 2033)) >= 0.5e3
    NL = 24                                                      # linhas por slide na tabela do grupo

    def partes(k):
        """Rubricas do grupo na ordem da DRE e, abaixo de cada uma, as contas contábeis; quebra em slides de NL linhas."""
        ps = [[]]
        for j in sorted(j for j, kk in grupo.items() if kk == k and relev(L[j]["v"])):
            bloco = [("R", j)] + [("C", j, c) for c in L[j]["contas"] if relev(L[j]["vc"][c])]
            if ps[-1] and len(ps[-1]) + len(bloco) > NL and len(bloco) <= NL:
                ps.append([])
            for x in bloco:
                if len(ps[-1]) >= NL:
                    ps.append([])
                ps[-1].append(x)
        if len(ps[-1]) >= NL:
            ps.append([])
        ps[-1].append(("T",))
        return ps
    part = {k: partes(k) for k in chaves}
    chaves = [k for k in chaves if any(x[0] == "R" for ps in part[k] for x in ps)]      # grupo sem despesa (ex.: embalagens) fica de fora
    NP = len(pags)                                               # páginas de cada DRE (2025 × 2027 e 2025 × 2033)
    n, slide_de = 5 + 2 * NP, {"_DRE": 4, "_CONC": 4 + 2 * NP}
    for k in chaves:
        slide_de[k] = n
        for ps in part[k]:
            for x in ps:
                if x[0] == "R":
                    slide_de[("R", x[1])] = n
            n += 1
        if k == LOCACAO:
            slide_de["_LOCACAO"] = n; n += 1
        if k == DEPREC and not M.get("deprec_mantida"):          # mesmas condições da criação dos slides (abaixo)
            slide_de["_DEPREC"] = n; n += 2
        if k == UTIL and len(M["calc_comb"]):
            slide_de["_COMB"] = n; n += 1
    idx_grupo = lambda k: sorted([j for j, kk in grupo.items() if kk == k], key=lambda j: -abs(L[j]["v"]["ecd"]))
    folhas = lambda k: [L[j] for j in idx_grupo(k)]
    soma = lambda ls, c: sum(l["v"][c] for l in ls)
    obj, links = {}, []                     # slides por chave; (slide de origem, run ou forma, chave de destino) – ligados no fim

    def botao(s, x, w, txt, destino_):
        b = d.box(s, x, 0.24, w, 0.34, GOLD)
        tf = b.text_frame; tf.text = txt
        tf.margin_top = tf.margin_bottom = Inches(0)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        f = p.runs[0].font; f.size = Pt(10); f.bold = True; f.color.rgb = NAVY
        links.append((s, b, destino_))

    def liga_celula(s, cel, destino_):
        if cel.text_frame.paragraphs[0].runs:
            links.append((s, cel.text_frame.paragraphs[0].runs[0], destino_))

    _slide_fluxo(d, M)
    # resumo
    s = d.slide("Créditos sobre despesas", "Resumo por grupo – crédito de PIS/COFINS hoje (EFD) e de CBS/IBS na reforma",
                "Valores em R$ mil. Despesa e base de crédito de 2025 pela ECD e pela EFD; 2027 = CBS + IBS de teste; 2033 = regime pleno. Clique no grupo.")
    lin = [[TX[k]["titulo"], _mi(soma(folhas(k), "ecd")), _mi(soma(folhas(k), "base")), _mi(soma(folhas(k), "c25")), _mi(soma(folhas(k), 2027)),
            _mi(soma(folhas(k), 2033)), str(slide_de[k])] for k in chaves]
    lin.append(["Total"] + [_mi(sum(soma(folhas(k), c_) for k in chaves)) for c_ in ("ecd", "base", "c25", 2027, 2033)] + [" "])
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.158 * (len(lin) + 1), ["Grupo de contas", "Despesa 2025 (ECD)", "Base de crédito 2025 (EFD)",
                                                               "Cred 2025 (PIS/COFINS)", "Cred 2027 (CBS + IBS)", "Cred 2033 (CBS + IBS)", "Slide"],
                   lin, [4.4, 1.45, 1.45, 1.4, 1.4, 1.4, 0.6], size=8, destaque=lambda i: i == len(lin) - 1)
    for r_, row in enumerate(tb_.rows):
        row.height = Inches(0.158)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
        if 0 < r_ <= len(chaves):
            liga_celula(s, row.cells[0], chaves[r_ - 1])
    botao(s, 10.95, 1.8, "Ver a DRE ▸", ("_PAG", 0))
    # DRE montada, completa
    cod_ = lambda c: (c if len(c) <= 13 else c[:12] + "…") or " "      # célula vazia herdaria a fonte padrão (linha alta)
    pc_ = lambda v: f"{v:.1%}".replace(".", ",")
    larg_ = [0.82, 2.4] + [0.74] * 12
    COLS = [("c25", "Contábil 2025"), ("cpc", "(+) Crédito PIS/COFINS 2025"),
            ("vb25", "Valor bruto (contábil + créd. PIS/COFINS)"), ("icms", "(−) ICMS/ISS embutido"),
            ("pc", "(−) PIS/COFINS embutido"), ("base", "(=) Base CBS/IBS"), ("aliq", "Alíquota CBS/IBS"), ("calc", "(=) CBS/IBS calculado"),
            ("cf", "(+) CBS/IBS por fora (energia, água, gás)"), ("cib", "(+) Crédito CBS/IBS {a}"), ("ca", "Contábil {a}"), ("gp", "Ganho ou perda na operação")]
    for ka, a in enumerate(MEM_ANOS):
        cab = ["Reduzido", "Rubrica"] + [t.format(a=a) for _, t in COLS]
        for k_, pg in enumerate(pags, 1):
            s = d.slide("DRE com créditos", f"DRE 2025 × {a} – ganho ou perda comprando pelo mesmo valor de hoje ({k_}/{NP})",
                        "R$ mil. Valor bruto = contábil + crédito PIS/COFINS. Base = valor bruto − ICMS/ISS − PIS/COFINS; CBS/IBS dentro do "
                        "valor bruto. Clique na rubrica.")
            obj[("_PAG", ka * NP + k_ - 1)] = s

            def cels(r):
                if r.get("pct"):
                    return [pc_(r["val"][2025])] + [" "] * 9 + [pc_(r["val"][a]), " "]
                m = r["mm"][a]
                al = m["calc"] / m["base"] if abs(m["base"]) > 1e-6 else 0.0
                vv = dict(m, gp=m["ca"] - m["c25"] + m.get("gx", 0.0))
                return [((pc_(al) if al else "-") if k == "aliq" else _mi(vv[k])) for k, _ in COLS]
            def marca(r):                              # ¹ energia, água e gás; ² ganho avulso do PIS/COFINS de hoje que acaba
                i_ = r.get("idx")
                if i_ is None or not r["folha"]:
                    return ""
                l_ = M["L"][i_]
                if any(str(M["trat"].get(c)) in PRECO_LIQUIDO for c in l_["contas"]):
                    return " ¹"
                return " ²" if abs(l_.get("v", {}).get("gx", 0.0)) > 0.5 else ""
            lin = [[cod_(r["cod"]), r["rot"][:36] + marca(r)] + cels(r) for r in pg]
            tb_ = d.tabela(s, 0.6, 1.7, 12.1, 0.185 * (len(lin) + 1), cab, lin, larg_, size=6, destaque=lambda i, pg=pg: not pg[i]["folha"])
            for row in tb_.rows:                       # divisão: 2025 | ano | cálculo do crédito
                for k_c in (2, 4, 10):                 # 2025 | cálculo do CBS/IBS | DRE do ano
                    _borda_esq(row.cells[k_c])
                    _borda_esq(row.cells[k_c - 1], lado="lnR")
            for k_r, row in enumerate(tb_.rows):
                row.height = Inches(0.185)
                for k_c, c_ in enumerate(row.cells):
                    c_.margin_top = c_.margin_bottom = Inches(0.0)
                    if k_c in (0, 1) and k_r:
                        for p_ in c_.text_frame.paragraphs:
                            p_.alignment = PP_ALIGN.LEFT
                    if k_c == 13 and k_r and not pg[k_r - 1].get("pct"):         # ganho ou perda em destaque
                        for p_ in c_.text_frame.paragraphs:
                            for run_ in p_.runs:
                                run_.font.bold = True
                                run_.font.color.rgb = NAVY
                if not k_r:
                    continue
                r = pg[k_r - 1]; i = r.get("idx")
                if r["folha"]:
                    row.cells[1].margin_left = Inches(0.25)
                    if (abs(r["mm"][a]["cib"]) >= 500 or abs(r["mm"][a]["cpc"]) >= 500) if not r.get("pct") else False:   # rubrica com crédito
                        for c_ in row.cells:
                            for p_ in c_.text_frame.paragraphs:
                                for run_ in p_.runs:
                                    run_.font.bold = True
                if r.get("pct"):
                    for c_ in row.cells:
                        for p_ in c_.text_frame.paragraphs:
                            for run_ in p_.runs:
                                run_.font.italic = True
                if i is None:
                    continue
                if r["folha"] and ("R", i) in slide_de:
                    liga_celula(s, row.cells[1], ("R", i))
                elif not r["folha"] and i in M["casado"]:
                    ks = {grupo.get(j) for j in M["filhos"].get(i, []) if grupo.get(j) in chaves}
                    if len(ks) == 1:
                        liga_celula(s, row.cells[1], ks.pop())
            y_m = 1.7 + 0.185 * (len(lin) + 1) + 0.16
            x_ = [0.6 + sum(larg_[:j]) for j in range(len(larg_) + 1)]
            for c0, c1, rot_ in ((2, 4, "2025 – hoje"), (4, 10, f"Cálculo do CBS/IBS – {a}"),
                                 (10, 14, f"DRE {a} – comprando pelo mesmo valor")):
                d.box(s, x_[c0] + 0.03, y_m, x_[c1] - x_[c0] - 0.06, 0.025, GOLD, radius=False)
                d.tb(s, x_[c0], y_m + 0.03, x_[c1] - x_[c0], 0.2, rot_, size=7, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
            notas_ = []
            if any(marca(r) == " ¹" for r in pg):
                notas_.append("¹ Energia, água e gás: ganho = crédito de CBS/IBS − crédito de PIS/COFINS de hoje; em energia e gás o ICMS sai da "
                              "tarifa pelo cronograma (2029 a 2033). Ressarcimentos cobrados de terceiros: a perda é o PIS/COFINS embutido, "
                              "sem ICMS.")
            if any(marca(r) == " ²" for r in pg):
                notas_.append("² Receita com PIS/COFINS de hoje (EFD): o contábil fica igual em 2025 e no ano; o ganho é o PIS/COFINS que deixa de "
                              "ser pago a partir de 2027 – destacado só na coluna do ganho.")
            if notas_:
                d.tb(s, 0.6, y_m + 0.24, 12.1, 0.3, " ".join(notas_), size=7, italic=True, color=NAVY)
                y_m += 0.3
            nota_bon = str(M.get("rot", {}).get("nota_bonificacoes", "")).strip()
            if nota_bon and any("BONIFIC" in normaliza(r["rot"]) or r.get("chave") == "bonificacoes" for r in pg):
                d.tb(s, 0.6, y_m + 0.24, 12.1, 0.3, nota_bon, size=7, italic=True)     # bonificações no valor de 2025 (texto do projeto)
            if k_ > 1:
                botao(s, 9.1, 1.75, "◂ Página anterior", ("_PAG", ka * NP + k_ - 2))
            outro = 1 - ka
            botao(s, 7.25, 1.75, f"DRE 2025 × {MEM_ANOS[outro]} ▸", ("_PAG", outro * NP + k_ - 1))
            botao(s, 10.95, 1.8, "Resumo por grupo", "_RESUMO")
    obj["_RESUMO"] = d.prs.slides[2]
    s = _slide_conciliacao(d, M, dre)                   # 2025: ECD (base da apresentação) × DRE gerencial do cliente
    obj["_CONC"] = s
    botao(s, 9.1, 1.75, "◂ Ver a DRE", ("_PAG", 0))
    botao(s, 10.95, 1.8, "Resumo por grupo", "_RESUMO")
    # grupos: comentário + rubricas com as contas contábeis abaixo
    desc = M["cl"].drop_duplicates("conta").set_index("conta")["descricao"].astype(str).to_dict()
    nome_efd = M.get("nome_efd", {})
    from .apresentacao import MUTED
    cols = ("ecd", "base", "c25", 2027, 2033)
    cab_g = ["Rubrica / conta contábil", "ECD 2025", "Base EFD", "Cred 2025", "Cred 2027", "Cred 2033"]
    for k in chaves:
        t = TX[k]
        ls = folhas(k)
        np_ = len(part[k])
        for p_, ps in enumerate(part[k]):
            s = d.slide("Créditos sobre despesas", t["titulo"] + (f" ({p_ + 1}/{np_})" if np_ > 1 else ""),
                        "Crédito hoje e na reforma, com o comentário de cada despesa. Valores em R$ mil; base e crédito de 2025 pela EFD."
                        if p_ == 0 else "Rubricas do grupo e contas contábeis (continuação), com o comentário de cada despesa. Valores em R$ mil; base e crédito "
                                        "de 2025 pela EFD.")
            if p_ == 0:
                obj[k] = s
            for x in ps:
                if x[0] == "R":
                    obj[("R", x[1])] = s
            lin, tipo = [], []
            for x in ps:
                if x[0] == "R":
                    l = L[x[1]]
                    lin.append([l["descr"][:58]] + [_mi(l["v"][c]) for c in cols]); tipo.append("R")
                elif x[0] == "C":
                    c = x[2]; v = L[x[1]]["vc"][c]
                    lin.append([f"{c} · {desc.get(c) or nome_efd.get(c, '')}"[:62]] + [_mi(v[c_]) for c_ in cols]); tipo.append("C")
                else:
                    lin.append(["Total do grupo"] + [_mi(soma(ls, c)) for c in cols]); tipo.append("T")
            larg = [2.5, 0.7, 0.7, 0.7, 0.7, 0.7]
            tb_ = d.tabela(s, 0.6, 1.8, sum(larg), 0.2 * (len(lin) + 1), cab_g, lin, larg, size=7,
                           destaque=lambda i, tipo=tipo: tipo[i] != "C", cores=lambda i, j, tipo=tipo: MUTED if tipo[i] == "C" else None)
            for r_, row in enumerate(tb_.rows):
                row.height = Inches(0.2)
                for c_ in row.cells:
                    c_.margin_top = c_.margin_bottom = Inches(0.0)
                if r_ and tipo[r_ - 1] == "C":
                    row.cells[0].margin_left = Inches(0.25)
                if r_ and tipo[r_ - 1] == "R" and ps[r_ - 1][1] in pag_de:
                    liga_celula(s, row.cells[0], ("_PAG", pag_de[ps[r_ - 1][1]]))
            y = 1.8
            if p_ == 0:                                  # regra geral do grupo (hoje, reforma e atenção) – compacta
                aten = list(t["atencao"])
                if k == "UTILIDADES" and M["meses_energia"]:
                    en_, ms_ = M["energia_mes"], M["meses_energia"]
                    ref_ = float(en_.nlargest(4).mean())
                    falta = sum(ref_ - float(en_[m]) for m in ms_) * 0.0925
                    aten.insert(0, "A confirmar – base de crédito de energia na EFD bem abaixo dos demais meses em " + ", ".join(f"{m[4:]}/{m[:4]}" for m in ms_)
                                + ": indício de energia (ex.: mercado livre, NF-e da comercializadora – CFOP 1.252/1.253) fora da EFD. Se "
                                f"confirmado, o crédito não tomado é estimado em R$ {_mi(falta)} mil em 2025 (recuperável em até 5 anos – Lei "
                                "9.430/1996, art. 74 e Lei 10.833/2003, art. 3º, §4º).")
                if k == LOCACAO and M.get("frac"):        # premissa de imóveis que já integraram o patrimônio (share_pr_integrou)
                    aten.insert(0, f"Premissa: {M['frac']:.0%} do aluguel é de imóveis que já integraram o patrimônio da empresa (ver o "
                                   "slide da premissa de locação).")
                if k == DEPREC and M.get("deprec_mantida"):   # parâmetro dre_deprec_mantida
                    aten.insert(0, "Premissa do estudo: os bens comprados até 2026 não são tratados como compra de 2027 – seguem a "
                                   "apropriação de crédito de hoje (crédito presumido da CBS, LC 214, art. 380). Sem efeito no resultado.")
                if np_ > 1:
                    aten.append("Rubricas e contas do grupo continuam " + ("no slide seguinte." if np_ == 2 else f"nos {np_ - 1} slides seguintes."))
                par = ([[("Hoje (PIS/COFINS): ", {"bold": True, "color": NAVY})] + [(" ".join(t["hoje"]), {})]]
                       + [[("Na reforma (CBS/IBS): ", {"bold": True, "color": NAVY})] + [(" ".join(t["reforma"]), {})]]
                       + [[("Atenção: ", {"bold": True, "color": RGBColor(0xB4, 0x5F, 0x06)})] + [(" ".join(aten), {})]])
                ch = sum(len(" ".join(x)) for x in (t["hoje"], t["reforma"], aten)) + 60
                tam_r = 8 if ch < 1150 else 7
                h_ = min(3.6, max(1.1, 0.4 + ch / (100 if tam_r == 8 else 118) * (0.15 if tam_r == 8 else 0.132)))
                d.box(s, 6.8, y, 5.9, h_, LIGHT)
                d.tb(s, 6.9, y + 0.04, 5.7, h_ - 0.08, [[("Regra do grupo", {"bold": True, "color": NAVY, "size": 10})]] + par, size=tam_r)
                y += h_ + 0.08
            com = _comentarios(M, [x[1] for x in ps if x[0] == "R"])
            if com:
                ch = sum(len(a_) + len(b_) for a_, b_ in com)
                disp = 6.95 - y
                tam = 8 if ch < disp * 300 else (7 if ch < disp * 400 else (6.5 if ch < disp * 460 else (6 if ch < disp * 540 else 5.5)))
                lin_ = sum((len(a_) + len(b_)) // {8: 100, 7: 118, 6.5: 128, 6: 140, 5.5: 152}[tam] + 1 for a_, b_ in com)
                h_c = min(disp, 0.45 + lin_ * {8: 0.15, 7: 0.132, 6.5: 0.122, 6: 0.112, 5.5: 0.103}[tam] + 0.06 * len(com))
                d.box(s, 6.8, y, 5.9, h_c, RGBColor(0xFD, 0xF4, 0xE6))
                d.tb(s, 6.9, y + 0.04, 5.7, h_c - 0.08, [[("Comentários por despesa", {"bold": True, "color": NAVY, "size": 10})]]
                     + [[(a_ + ": ", {"bold": True, "color": NAVY}), (b_, {})] for a_, b_ in com], size=tam)
            pr = [x[1] for x in ps if x[0] == "R" and x[1] in pag_de]
            botao(s, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de[pr[0]] if pr else 0))
            botao(s, 10.95, 1.8, "Resumo por grupo", "_RESUMO")
        if k == LOCACAO:
            s_l = _slide_locacao(d, M, [l for l in ls if l["v"]["aluguel"]])
            pr = [j for j in sorted(j for j, kk in grupo.items() if kk == k) if j in pag_de and L[j]["v"]["aluguel"]]
            botao(s_l, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de[pr[0]] if pr else 0))
            botao(s_l, 10.95, 1.8, "Grupo ▸", k)
            obj["_LOCACAO"] = s_l
        if k == UTIL and len(M["calc_comb"]):
            s_c = _slide_combustiveis(d, M)
            pr = [j for j in sorted(j for j, kk in grupo.items() if kk == k) if j in pag_de]
            botao(s_c, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de[pr[0]] if pr else 0))
            botao(s_c, 10.95, 1.8, "Grupo ▸", k)
        if k == DEPREC and not M.get("deprec_mantida"):        # depreciação sem efeito (dre_deprec_mantida): sem os slides de regra e cenários
            s_d = _slide_depreciacao(d, M)
            pr = [j for j in sorted(j for j, kk in grupo.items() if kk == k) if j in pag_de]
            botao(s_d, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de[pr[0]] if pr else 0))
            botao(s_d, 10.95, 1.8, "Grupo ▸", k)
            obj["_DEPREC"] = s_d
            s_c = _slide_depreciacao_cenarios(d, M)
            botao(s_c, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de[pr[0]] if pr else 0))
            botao(s_c, 10.95, 1.8, "Grupo ▸", k)
    d.encerramento()
    for x in links:
        s, alvo, chave_ = x
        if chave_ not in obj:
            continue
        if hasattr(alvo, "click_action"):
            alvo.click_action.target_slide = obj[chave_]
        else:
            _link_run(alvo, s, obj[chave_])
    Path(destino).parent.mkdir(parents=True, exist_ok=True)
    d.prs.save(str(destino))
    return slide_de


def _slide_fluxo(d, M):
    """Como o trabalho foi montado: estrutura da DRE, valores da ECD, créditos da EFD cruzados pela conta contábil, simulação da reforma e
    leitura dos slides."""
    from .apresentacao import GOLD, LIGHT, NAVY
    s = d.slide("Créditos sobre despesas", "Como o trabalho foi montado",
                "Da DRE gerencial do cliente aos créditos de PIS/COFINS (EFD) e de CBS/IBS (reforma), conta contábil por conta contábil.")
    aj = M.get("ajustes", pd.DataFrame())
    est = float(aj.loc[aj["ind_aj"].astype(str) == "0", "valor"].sum()) if len(aj) else 0.0
    P = _premissas(M)
    extra = " ".join(x for x in (P["deprec"], P["perdas"], P["sem_cred"], P["receitas_pc"], P["energia"]) if x)
    passos = [
        ("1. Estrutura da DRE", "Modelo de DRE gerencial do cliente: cada rubrica com seus códigos reduzidos, ligados às contas contábeis pelo "
                                "plano de contas do modelo e pela planilha da DRE gerencial."),
        ("2. Valores de 2025", "Saldo de cada conta contábil na ECD de 2025 (registro I155). Subtotais e margens seguem a hierarquia do modelo do "
                               "cliente."),
        ("3. Crédito de hoje", "EFD-Contribuições de 2025 (última retificadora de cada mês) cruzada pela conta contábil informada em cada registro "
                               "(COD_CTA): F100, F120, F130, C500/C501/C505, A170, D100/D105 e C170 de uso e consumo (Lei 10.833/2003, art. 3º)."
                               + (f" Estornos de crédito na EFD (M110/M510): R$ {_mi(est)} mil em 2025 – consumo interno, devoluções e perdas."
                                  if est else "")),
        ("4. Reforma (2027 e 2033)", ("Cada conta recebe um tratamento de CBS/IBS pela LC 214/2025 (com a LC 227/2026 e o Decreto 12.955/2026), com as "
                                     "alíquotas do cronograma. Contratos a preço bruto: o fornecedor não tira do preço o PIS/COFINS, o ICMS e o ISS – o valor "
                                     "contábil de 2025 com os tributos dentro (saldo da ECD + crédito de PIS/COFINS da EFD) é mantido em 2027 e 2033. O crédito "
                                     "de PIS/COFINS de hoje acaba em 2027 (coluna 'PIS/COFINS', negativa). base do CBS/IBS = valor bruto − ICMS/ISS embutido (100% em 2027–2028, 90% a 60% de 2029 a 2032, extinto em 2033) − PIS/COFINS embutido; CBS/IBS = base × alíquota, dentro do mesmo valor bruto (sem gross-up); o crédito (art. 47) reduz o custo – sem crédito (uso pessoal, bares e restaurantes), o custo fica no valor bruto; " + P["estorno"] + ". Ganho ou perda por rubrica = crédito de CBS/IBS "
                                     "− crédito de PIS/COFINS de hoje. " + extra + " Memória por rubrica nas abas 'DRE 2025 x 2027' e 'DRE 2025 x 2033' do "
                                     "Excel (cálculo do crédito em colunas). 'vlr. cont.' = valor do lançamento na DRE; o crédito de CBS/IBS é informativo (já compensado no valor).")
                                     if M.get("bruto") else
                                     "Cada conta recebe um tratamento de CBS/IBS pela LC 214/2025 (com a LC 227/2026 e o Decreto 12.955/2026), com as "
                                     "alíquotas do cronograma. Contas com crédito de PIS/COFINS hoje: o saldo da ECD já está líquido do crédito (PIS/COFINS "
                                     "a recuperar) – o valor é mantido em 2027 e 2033. Contas sem crédito hoje: o saldo está bruto – sai do preço só o PIS/COFINS "
                                     "embutido (9,25% no lucro real; 3,65% no presumido e nos serviços do art. 10 da Lei 10.833/2003; 4,65% nos financeiros), "
                                     "na coluna 'PIS/COFINS retirado'. ICMS e ISS embutidos (custo hoje: o comércio não credita o ICMS de uso e consumo "
                                     "nem de energia) saem com o cronograma – 100% de custo em 2027–2028, 90% a 60% de 2029 a 2032, extintos em 2033 (ADCT, "
                                     "art. 128) – na coluna 'ICMS/ISS retirado'. O CBS/IBS vem por fora sobre esse valor e volta "
                                     "como crédito (art. 47) – sem crédito (uso pessoal, bares e restaurantes), vira custo: coluna 'CBS/IBS sem "
                                     "crédito e outros' (inclui estornos em perdas e doações). Valor do ano = 2025 + retirados + essa coluna (exceto IR/CSLL). 'vlr. cont.' = valor do lançamento "
                                     "na DRE; o crédito de CBS/IBS é informativo (já compensado no valor). " + extra),
        ("5. Leitura dos slides", "Valores em R$ mil (1 = mil reais; 10 = dez mil reais). Na DRE, as rubricas em negrito têm crédito (PIS/COFINS hoje ou CBS/IBS na reforma); clique na "
                                  "rubrica para ir ao slide do grupo, com as contas contábeis e os comentários de cada despesa (base legal e pontos "
                                  "a confirmar)."),
    ]
    y = 1.8
    for tit, txt in passos:
        h = 0.52 + 0.17 * max(1, -(-len(txt) // 210))         # altura pelo tamanho do texto (~210 caracteres por linha)
        d.box(s, 0.6, y, 0.12, h, GOLD, radius=False)
        d.box(s, 0.8, y, 11.9, h, LIGHT)
        d.tb(s, 0.95, y + 0.05, 11.6, h - 0.08, [[(tit, {"bold": True, "color": NAVY, "size": 12})], [(txt, {})]], size=10)
        y += h + 0.06
    return s


DEPREC = "DEPRECIACAO"
UTIL = "UTILIDADES"


def _slide_combustiveis(d, M):
    """Diesel e GLP: regra do monofásico hoje e na reforma (CBS ad rem em R$ por litro/kg, crédito para uso na atividade), exemplo de
    cálculo de CBS e IBS e o efeito na empresa (nome pelo parâmetro cliente)."""
    from pptx.util import Inches
    from .apresentacao import LIGHT, NAVY
    emp = str(M.get("cliente") or "").strip() or "Empresa"
    s = d.slide("Créditos sobre despesas", "Diesel e gás (GLP) – monofásico na reforma: regra do crédito e exemplo",
                f"Exemplo em reais; tabela da empresa em R$ mil (1 = mil reais). CBS em R$ por litro/kg (Portaria MF 3.074/2026); preço médio por litro/kg é premissa.")
    comb = M["comb"].set_index("tratamento")
    d.box(s, 0.6, 1.8, 5.9, 2.9, LIGHT)
    d.tb(s, 0.72, 1.85, 5.7, 2.85, [
        [("Regra", {"bold": True, "color": NAVY, "size": 11})],
        [("Hoje: ", {"bold": True, "color": NAVY}),
         ("PIS/COFINS e ICMS monofásicos, cobrados na refinaria ou no importador e embutidos no preço. No comércio, o diesel do gerador e da frota "
          "e o GLP não dão crédito. A EFD de 2025 credita parte do diesel como energia térmica (F100, nat. 04) – base frágil: o art. 3º, III, "
          "da Lei 10.833 trata da energia consumida, não do combustível que a gera (risco de glosa).", {})],
        [("Na reforma (LC 214, arts. 172 a 180): ", {"bold": True, "color": NAVY}),
         ("CBS e IBS cobrados uma única vez, na produção ou importação, em valor fixo por litro ou kg (ad rem). Quem compra para usar na "
          "atividade toma crédito do valor cobrado – é integral, mas sobre o valor fixo, não sobre uma alíquota cheia. Combustível de veículo de "
          "uso pessoal não dá crédito.", {})],
        [("IBS: ", {"bold": True, "color": NAVY}),
         ("0,1% em 2027–2028; o valor fixo (R$ por litro/kg) do IBS a partir de 2029 e da CBS a partir de 2028 ainda não foi definido. ", {}),
         ("Estimativa: IBS igual à alíquota do ano sobre o preço e CBS no valor de 2027 – o crédito de 2033 depende desses valores.",
          {"bold": True})]], size=9)
    # exemplo
    lin = []
    for t_, rot, q in (("combustivel", "1.000 litros de diesel", 1000.0), ("gas", "1.000 kg de GLP", 1000.0)):
        if t_ not in comb.index:
            continue
        pr, cbs_u = float(comb.at[t_, "preco_medio_unidade"]), float(comb.at[t_, "cbs_rs_unidade"])
        for a in (2027, 2033):
            ibs = M["ibs_anos"].get(a, 0.0) * M["ibs_comb_fator"] * pr * q
            cbs = cbs_u * q
            lin.append([f"{rot} ({a})", f"{pr * q:,.0f}".replace(",", "."), f"{cbs:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
                        f"{ibs:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
                        f"{cbs + ibs:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
                        f"{(cbs + ibs) / (pr * q):.1%}".replace(".", ",")])
    d.tb(s, 6.7, 1.8, 6.0, 0.3, [[("Exemplo de cálculo (R$)", {"bold": True, "color": NAVY, "size": 10})]], size=10)
    t = d.tabela(s, 6.7, 2.1, 6.0, 0.34 * (len(lin) + 1), ["Compra", "Valor (preço médio)", "CBS (ad rem)", "IBS", "Crédito na compra", "% do valor"],
                 lin, [1.75, 0.95, 0.8, 0.75, 0.95, 0.8], size=8)
    for row in t.rows:
        row.height = Inches(0.34)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
    y = 2.1 + 0.34 * (len(lin) + 1) + 0.05
    txt = "; ".join(f"{r.combustivel}: CBS R$ {r.cbs_rs_unidade:.4f}/{r.unidade}, preço médio R$ {r.preco_medio_unidade:.2f}".replace(".", ",")
                    for r in M["comb"].itertuples() if r.tratamento in ("combustivel", "gas"))
    d.tb(s, 6.7, y, 6.0, 4.75 - y, txt + ". IBS 2033 = alíquota do IBS do ano × preço e CBS no valor de 2027 – ESTIMATIVA: os valores ad rem de 2033 ainda não foram "
         "definidos. O crédito é do valor cobrado na nota.", size=7, italic=True)
    # empresa
    cc, ef = M["calc_comb"], M["ef"]
    nomes = {"combustivel": "Diesel e combustíveis", "gas": "Gás (GLP)", "combustivel_gasolina": "Gasolina", "combustivel_etanol": "Etanol"}
    lin2 = []
    tot = [0.0] * 6
    for t_ in [x for x in nomes if x in set(cc["tratamento"])]:
        x = cc[cc["tratamento"] == t_]
        a0 = int(x["ano"].min())
        contas = list(x["conta"].unique())
        c25 = float(sum(float(ef.at[c, "cred"]) for c in contas if c in ef.index))
        g = lambda col, a: float(x.loc[x["ano"] == a, col].sum())
        vals = [-g("valor", a0), c25, g("cred_ibs_cbs", 2027), g("cred_ibs_cbs", 2033), g("efeito_A", 2027), g("efeito_A", 2033)]
        tot = [a_ + b_ for a_, b_ in zip(tot, vals)]
        lin2.append([nomes[t_]] + [_mi(v) for v in vals])
    lin2.append(["Total"] + [_mi(v) for v in tot])
    d.tb(s, 0.6, 4.85, 12.1, 0.3, [[(f"{emp} – despesa de 2025 e crédito (R$ mil)", {"bold": True, "color": NAVY, "size": 10})]], size=10)
    t2 = d.tabela(s, 0.6, 5.15, 12.1, 0.28 * (len(lin2) + 1), ["Combustível", "Despesa 2025 (ECD)", "Crédito PIS/COFINS hoje (EFD)", "Crédito CBS/IBS 2027",
                                                               "Crédito CBS/IBS 2033", "Efeito no resultado 2027", "Efeito no resultado 2033"], lin2,
                  [2.5, 1.5, 1.7, 1.55, 1.55, 1.65, 1.65], size=9, destaque=lambda i: i == len(lin2) - 1)
    for row in t2.rows:
        row.height = Inches(0.28)
    d.tb(s, 0.6, 5.2 + 0.28 * (len(lin2) + 1), 12.1, 0.4,
         "Efeito positivo: sai o PIS/COFINS e o ICMS monofásicos embutidos no preço (hoje sem crédito) e entra CBS/IBS com crédito. Conferir a "
         "parte do diesel já creditada na EFD como energia térmica.", size=8, italic=True)
    return s


def _slide_depreciacao(d, M):
    """Depreciação e amortização: regra do crédito (hoje, bens já no ativo – crédito presumido da CBS – e bens novos), exemplo de cálculo
    de CBS e IBS e o efeito na empresa (nome pelo parâmetro cliente) com o crédito de hoje calibrado pela EFD."""
    from pptx.dml.color import RGBColor
    from pptx.util import Inches
    from .apresentacao import LIGHT, NAVY
    s = d.slide("Créditos sobre despesas", "Depreciação e amortização – regra do crédito e exemplo de cálculo",
                "Bens já no ativo continuam com o crédito de hoje (como crédito presumido da CBS); bens novos têm crédito de CBS/IBS na compra.")
    d.box(s, 0.6, 1.8, 5.9, 2.75, LIGHT)
    d.tb(s, 0.72, 1.85, 5.7, 2.7, [
        [("Regra", {"bold": True, "color": NAVY, "size": 11})],
        [("Hoje: ", {"bold": True, "color": NAVY}),
         ("PIS/COFINS de 9,25% pela depreciação (F120) ou pela aquisição em 1/48 ou integral (F130) – bens da produção e edificações e "
          "benfeitorias (Lei 10.833, art. 3º, VI e VII). ICMS pelo CIAP em 1/48.", {})],
        [("Bens já no ativo em 2026: ", {"bold": True, "color": NAVY}),
         ("o crédito que vinha sendo apropriado pela depreciação, amortização ou quota mensal continua, como crédito presumido da CBS, "
          "calculado do mesmo jeito (LC 214, art. 380; Decreto 12.955/2026, art. 604).", {})],
        [("Bens comprados a partir de 2027: ", {"bold": True, "color": NAVY}),
         ("crédito de CBS e IBS integral sobre o valor cobrado na compra, no mês da aquisição (art. 47). A depreciação não gera crédito; o bem "
          "entra no ativo pelo preço sem o tributo. O ICMS (CIAP 1/48) segue até 2032, caindo com o ICMS.", {})]], size=9)
    # exemplo: bem de R$ 100.000 (preço líquido), vida útil de 10 anos
    ex = [["Hoje – bem da loja (sem crédito de PIS/COFINS)", "110.193", "—", "—", "11.019"],
          ["Hoje – bem com crédito (produção/edificação)", "110.193", "—", "1.019 (crédito presumido de CBS a partir de 2027)", "10.000"],
          ["Comprado em 2029 (CBS 11,3% + IBS 1,77%)", "113.070", "13.070 (CBS 11.300 + IBS 1.770)", "—", "10.000"],
          ["Comprado em 2033 (CBS 11,3% + IBS 17,7%)", "129.000", "29.000 (CBS 11.300 + IBS 17.700)", "—", "10.000"]]
    d.tb(s, 6.7, 1.8, 6.0, 0.3, [[("Exemplo – bem de R$ 100.000 (preço líquido), vida útil de 10 anos", {"bold": True, "color": NAVY, "size": 10})]], size=10)
    t = d.tabela(s, 6.7, 2.1, 6.0, 0.36 * 5, ["Situação", "Nota fiscal", "Crédito na compra", "Crédito por ano", "Custo líquido por ano"], ex,
                 [1.9, 0.75, 1.35, 1.25, 0.75], size=7)
    for row in t.rows:
        row.height = Inches(0.36)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
    d.tb(s, 6.7, 3.95, 6.0, 0.5, "Sem ICMS (recuperado pelo CIAP). Hoje o fornecedor embute 9,25% de PIS/COFINS: R$ 100.000 ÷ (1 − 9,25%) = R$ 110.193; "
                                 "na reforma o bem novo custa R$ 100.000 e o tributo volta como crédito na compra.", size=7, italic=True)
    # empresa: crédito de hoje calibrado pela EFD
    cd, pres = M["calc_dep"], M["pres_tot"]
    emp = str(M.get("cliente") or "").strip() or "Empresa"
    if len(cd):
        D = float(-cd.loc[cd["ano"] == cd["ano"].min(), "valor"].sum())
        cl_ = M["cl"]
        mdep = cl_["cpa_efd"].notna() if "cpa_efd" in cl_.columns else pd.Series(False, index=cl_.index)
        sh = float((cl_.loc[mdep, "cpa_efd"] * -cl_.loc[mdep, "valor"]).sum() / D) if D and mdep.any() else 0.0
        hoje = float(M["efd"].loc[M["efd"]["reg"] == "F120", ["vl_pis", "vl_cofins"]].sum().sum())
        lin = []
        for a in (2027, 2033):
            x = cd[cd["ano"] == a]
            fr = min(max((a - 2026) * M["renov"], 0.0), 1.0)
            lin.append([str(a), f"{fr:.0%}", _mi(pres.get(a, 0.0)), _mi(float(x["cred_ibs_cbs"].sum())), _mi(float(x["efeito_A"].sum()))])
        d.tb(s, 0.6, 4.65, 12.1, 0.3, [[(f"{emp} – depreciação e amortização com crédito (R$ {_mi(D)} mil em 2025); crédito de PIS/COFINS de hoje "
                                         f"pela EFD (F120): R$ {_mi(hoje)} mil – ~{min(sh, 1):.0%} da depreciação já tem crédito", {"bold": True, "color": NAVY, "size": 10})]], size=10)
        t2 = d.tabela(s, 0.6, 4.95, 12.1, 0.27 * 5, ["Ano", f"Bens novos (renovação de {M['renov']:.0%} ao ano)", "Crédito presumido de CBS – bens antigos (R$ mil)",
                                                    "CBS/IBS na compra de bens novos (R$ mil)", "Efeito no resultado (R$ mil)"], lin,
                      [1.2, 2.6, 3.0, 2.8, 2.5], size=9)
        for row in t2.rows:
            row.height = Inches(0.27)
        d.tb(s, 0.6, 6.35, 12.1, 0.5, "Ganho no resultado só na parte que hoje não tem crédito de PIS/COFINS (o bem novo entra sem o PIS/COFINS "
                                      f"embutido); na parte com crédito, a reforma só troca o crédito. Os {M['renov']:.0%} ao ano equivalem à vida útil média do imobilizado – "
                                      "base do crédito pela EFD (F120 e F130).", size=8, italic=True)
    return s


def _slide_depreciacao_cenarios(d, M):
    """Os dois cenários do imobilizado: (1) bens comprados até 2024, com crédito pela depreciação/1/48 – continua como crédito presumido da
    CBS; (2) bens adquiridos em 2025 (variação do custo bruto na ECD) pela regra nova – crédito integral de CBS e IBS na compra."""
    from pptx.util import Inches
    from .apresentacao import LIGHT, NAVY
    s = d.slide("Créditos sobre despesas", "Depreciação – bens já no ativo × bens adquiridos em 2025 pela regra nova",
                "Valores em R$ mil (1 = mil reais). EFD de 2025: cenário 1 pelo F120; cenário 2 pelo F130 (aquisições), alíquotas de 2033.")
    ef_reg, pres, renov = M["ef_reg"], M["pres_tot"], M["renov"]
    f120 = float(ef_reg["F120"].sum())
    # cenário 1
    d.box(s, 0.6, 1.8, 5.75, 4.3, LIGHT)
    d.tb(s, 0.72, 1.86, 5.5, 1.3, [
        [("Cenário 1 – bens comprados até 2024 (já no ativo)", {"bold": True, "color": NAVY, "size": 11})],
        [(f"Hoje o crédito de PIS/COFINS vem pela depreciação de edificações, benfeitorias e máquinas (F120: R$ {_mi(f120)} mil em 2025). "
          "A partir de 2027 ele continua como crédito presumido da CBS, do mesmo jeito (LC 214, art. 380; Decreto 12.955/2026, art. 604), e "
          "acaba quando os bens terminam de depreciar.", {})]], size=9)
    lin = []
    lin.append(["2025 (hoje)", "100%", _mi(f120) + " (PIS/COFINS)"])
    for a in (2027, 2033):
        fr = min(max((a - 2026) * renov, 0.0), 1.0)
        lin.append([str(a), f"{1 - fr:.0%}", _mi(pres.get(a, 0.0)) + " (crédito presumido de CBS)"])
    t = d.tabela(s, 0.75, 2.9, 5.45, 0.3 * (len(lin) + 1), ["Ano", "Bens antigos ainda depreciando", "Crédito do ano (R$ mil)"], lin,
                 [0.9, 2.15, 2.4], size=9)
    for row in t.rows:
        row.height = Inches(0.3)
    d.tb(s, 0.75, 5.1, 5.45, 0.9, f"A parte ainda depreciando cai {renov:.0%} ao ano (vida útil média de 10 anos). O crédito presumido só abate a CBS. "
                                   "Quotas de 1/48 (F130 parcelado) entrariam aqui até acabarem; em 2025 o F130 é todo integral.", size=8, italic=True)
    # cenário 2: bens adquiridos em 2025 (F130 da EFD)
    f13 = M["efd"][M["efd"]["reg"] == "F130"]
    desc = dict(M.get("nome_efd", {}))
    cbs, ibs = M["aliq33"]
    d.tb(s, 6.55, 1.8, 6.2, 0.6, [[("Cenário 2 – bens adquiridos em 2025 (F130), pela regra nova", {"bold": True, "color": NAVY, "size": 11})],
                                  [("Crédito integral de CBS e IBS no mês da compra (art. 47) sobre o preço sem o PIS/COFINS embutido.", {})]], size=9)
    g = f13.groupby("cod_cta").agg(valor=("valor", "sum"), cred=("vl_pis", "sum"), cof=("vl_cofins", "sum"))
    g["cred"] = g["cred"] + g["cof"]
    g = g.sort_values("valor", ascending=False)
    lin, tot = [], [0.0] * 5
    for c, r in g.iterrows():
        liq = r["valor"] * (1 - 0.0925)
        vals = [r["valor"], r["cred"], liq * cbs, liq * ibs, liq * (cbs + ibs)]
        tot = [t_ + v_ for t_, v_ in zip(tot, vals)]
        lin.append([f"{c} · {desc.get(c, '')}"[:36].title()] + [_mi(v_) for v_ in vals])
    lin.append(["Total"] + [_mi(v_) for v_ in tot])
    t2 = d.tabela(s, 6.55, 2.5, 6.2, 0.33 * (len(lin) + 1),
                  ["Conta do imobilizado", "Aquisições 2025", "Hoje: PIS/COFINS (F130)", f"CBS ({cbs:.1%})".replace(".", ","),
                   f"IBS ({ibs:.1%})".replace(".", ","), "Crédito integral na compra"], lin, [2.05, 0.8, 0.85, 0.8, 0.8, 0.9], size=8,
                  destaque=lambda i: i == len(lin) - 1)
    for row in t2.rows:
        row.height = Inches(0.33)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
    y = 2.5 + 0.33 * (len(lin) + 1) + 0.08
    d.tb(s, 6.55, y, 6.2, 6.9 - y,
         f"Na EFD de 2025 o F130 já é crédito integral no mês da aquisição (base = valor de aquisição: R$ {_mi(tot[0])} mil, crédito de "
         f"R$ {_mi(tot[1])} mil) – nada fica para depois de 2027. Pela regra nova, o crédito passa de 9,25% para CBS + IBS "
         f"({f'{(cbs + ibs) * 100:.1f}'.replace('.', ',')}% em 2033) sobre o preço sem o PIS/COFINS: R$ {_mi(tot[4])} mil. "
         + "Benfeitorias e obras de 2025 (crédito hoje pela depreciação – F120) estão no cenário 1; pela regra nova também teriam crédito "
           "integral na compra (construção civil pode ter regra própria – a confirmar). Risco hoje: no comércio, o crédito do F130 só cabe para "
           "máquinas e equipamentos usados na produção de bens ou serviços (Lei 10.833/2003, art. 3º, VI) – no varejo, a produção própria "
           f"(padaria, açougue). Do crédito de R$ {_mi(tot[1])} mil tomado em 2025, a parte de ativo imobilizado genérico, móveis e utensílios e "
           "computadores da loja tem risco de glosa (5 anos) – separar o que é de produção.", size=7, italic=True)
    return s


_ACENTOS = {"SALARIOS": "Salários", "ALUGUEIS": "Aluguéis", "CONDOMINIOS": "Condomínios", "RECUPERACAO": "Recuperação",
            "OPERACIONAIS": "Operacionais", "DEPRECIACAO": "Depreciação", "AMORTIZACAO": "Amortização", "ENERGIA": "Energia",
            "ELETRICA": "Elétrica", "COMISSAO": "Comissão", "CARTAO": "Cartão", "CREDITO": "Crédito", "APLICACOES": "Aplicações",
            "INVENTARIO": "Inventário", "PROVISAO": "Provisão", "FERIAS": "Férias", "ATUALIZACAO": "Atualização", "MONETARIA": "Monetária"}


def _nome_rubrica(n: str) -> str:
    """Nome da rubrica do cliente para texto corrido: sem o '(-)', com acento nas palavras comuns e preposições em minúscula."""
    out = []
    for i, w in enumerate(re.sub(r"^\(-\)\s*", "", str(n).strip()).split()):
        k = normaliza(w)
        if i and k in ("E", "DE", "DO", "DA", "DOS", "DAS", "S/", "P/"):
            out.append(w.lower())
        else:
            out.append(_ACENTOS.get(k, w.capitalize() if w.isupper() or w.islower() else w))
    return " ".join(out)


def _slide_conciliacao(d, M, dre):
    """2025 – DRE gerencial do cliente (modelo) × saldos da ECD usados na apresentação: as linhas que mais pesam, a diferença e o porquê
    (IFRS 16, JCP, reclassificações entre rubricas e IR/CSLL)."""
    from .apresentacao import LIGHT, NAVY, RED
    L = M["L"]
    a0 = ANOS_DRE[0]

    def linha(nome):
        x = next((r for r in dre if r.get("idx") is not None and not r.get("pct") and normaliza(r["rot"]) == nome), None)
        if x is None:
            return None, None
        h = L[x["idx"]]["h"]
        h = None if h is None or (isinstance(h, float) and np.isnan(h)) else float(h)
        return h, float(x["val"][a0])

    folhas = [l for l in L if l["folha"] and not l.get("sint")]
    soma_h = lambda f: sum(float(l["h"] or 0.0) for l in folhas if f(l) and not (isinstance(l["h"], float) and np.isnan(l["h"])))
    soma_e = lambda f: sum(l["v"]["ecd"] for l in folhas if f(l))
    jcp = lambda l: "CAPITAL PROPRIO" in normaliza(l["descr"])
    ifrs = lambda l: _ifrs16(l["descr"])
    lin_ = []
    for rot, nome in (("EBITDA", "EBITDA"), ("EBITDA ex-IFRS 16", "EBITDA | EX-IFRS16"), ("Depreciação e amortização (sem IFRS 16)", "DEPRECIACAO/AMORTIZACAO"),
                      ("Resultado financeiro (sem IFRS 16)", "RESULTADO FINANCEIRO"), ("Lucro antes dos impostos", "LUCRO LIQUIDO ANTES DOS IMPOSTOS"),
                      ("IR/CSLL", "IMPOSTO DE RENDA E CONTRIBUICAO")):
        h, e = linha(nome)
        if h is not None:
            lin_.append([rot, _mi(h), _mi(e), _mi(e - h)])
    lin_.append(["Juros sobre capital próprio", _mi(soma_h(jcp)), _mi(soma_e(jcp)), _mi(soma_e(jcp) - soma_h(jcp))])
    h, e = linha("LUCRO LIQUIDO")
    if h is not None:
        lin_.append(["Lucro líquido", _mi(h), _mi(e), _mi(e - h)])
    s = d.slide("DRE com créditos", "Conciliação 2025 – DRE gerencial do cliente × ECD (base da apresentação)",
                "Valores em R$ mil (1 = mil reais). A apresentação parte dos saldos da ECD de 2025 (conta a conta); a DRE do cliente é gerencial.")
    d.tabela(s, 0.6, 1.8, 6.4, 0.3 * (len(lin_) + 1), ["Linha", "DRE do cliente", "ECD (apresentação)", "Diferença"], lin_,
             [2.8, 1.2, 1.2, 1.2], size=9, destaque=lambda i: lin_[i][0] in ("Lucro antes dos impostos", "Lucro líquido"),
             cores=lambda i, j: RED if j == 3 and lin_[i][3].startswith("-") else None)
    h_lair, e_lair = linha("LUCRO LIQUIDO ANTES DOS IMPOSTOS")
    est = soma_e(lambda l: ifrs(l) and "ALUGUE" in normaliza(l["descr"]))
    amort = soma_e(lambda l: normaliza(l["descr"]) == "DIREITO DE USO")
    juros = soma_e(lambda l: ifrs(l) and "JUROS" in normaliza(l["descr"]))
    dif = sorted(((l["v"]["ecd"] - float(l["h"] or 0.0), l["descr"]) for l in folhas
                  if not ifrs(l) and not jcp(l) and not (isinstance(l["h"], float) and np.isnan(l["h"]))), key=lambda t: -abs(t[0]))[:6]
    top = "; ".join(f"{_nome_rubrica(n_)} {'+' if v_ > 0 else '−'}{_mi(abs(v_))}" for v_, n_ in dif)
    txt = [
        [("Mesmo resultado antes dos impostos: ", {"bold": True, "color": NAVY}),
         (f"R$ {_mi(h_lair)} mil no cliente e R$ {_mi(e_lair)} mil na ECD (diferença de R$ {_mi(e_lair - h_lair)} mil) – as duas partem da mesma "
          "contabilidade; as diferenças por linha são de classificação.", {})] if h_lair is not None else [("", {})],
        [("IFRS 16: ", {"bold": True, "color": NAVY}),
         (f"a DRE do cliente é gerencial, com o aluguel como despesa; a ECD traz os lançamentos do IFRS 16 – estorno do aluguel "
          f"(+{_mi(est)} no EBITDA), amortização do direito de uso (−{_mi(abs(amort))}) e juros do arrendamento (−{_mi(abs(juros))}). Para comparar, "
          "use as linhas ex-IFRS 16 da apresentação.", {})],
        [("Juros sobre capital próprio: ", {"bold": True, "color": NAVY}),
         (f"a ECD registra o JCP (−{_mi(abs(soma_e(jcp)))}) no resultado; a DRE do cliente não o deduz do lucro líquido – é a maior parte da "
          "diferença no lucro líquido.", {})],
        [("Reclassificações entre linhas (maiores, ECD − cliente): ", {"bold": True, "color": NAVY}), (top + ".", {})],
        [("IR/CSLL: ", {"bold": True, "color": NAVY}),
         ("a diferença vem do valor usado na DRE gerencial (estimativa ou apuração do cliente) – a conciliar com a ECF.", {})],
        [("Efeito no estudo: ", {"bold": True, "color": NAVY}),
         ("nenhum – os créditos e a variação de 2027 e 2033 são calculados conta a conta sobre a ECD; a diferença é só de apresentação.", {})]]
    d.box(s, 7.2, 1.8, 5.5, 5.1, LIGHT)
    d.tb(s, 7.35, 1.9, 5.2, 4.9, txt, size=9)
    return s


def _slide_locacao(d, M, ls):
    """Locação de imóveis por classe de locador (módulo 2): proporção, aluguel, crédito de PIS/COFINS hoje, CBS/IBS e efeito no resultado;
    a premissa dos imóveis que já integraram o patrimônio e o crédito tomado na EFD sobre essa parte (vedado)."""
    from .apresentacao import LIGHT, NAVY, RED
    frac = M["frac"]; f_ = f"{frac:.0%}"
    s = d.slide("Créditos sobre despesas", "Locação de imóveis por tipo de locador",
                "Valores em R$ mil (1 = mil reais). Aluguel de 2025 pela ECD por classe de locador (planilha do cliente); CBS/IBS e efeito pela regra da DRE (crédito de PIS/COFINS na EFD).")
    cl_, lc = M["calc_loc"], M["classes_loc"]
    nomes = {"loc_pr_integrou": "Partes relacionadas – imóvel já foi da empresa", "loc_pr": "Partes relacionadas – demais imóveis",
             "loc_terceiro_regular": "Terceiros (lucro presumido)", "loc_imune": "Entidade imune", "loc_isenta": "Entidade isenta (a confirmar)",
             "loc_simples": "Locador do Simples", "loc_art487": "Locador no art. 487"}
    lin, tot = [], [0.0] * 6
    if len(cl_):
        a0 = int(cl_["ano"].min())
        for k in [k for k in lc.index if k in set(cl_["tratamento"]) and float(lc.at[k, "proporcao"]) > 0]:
            x = cl_[cl_["tratamento"] == k]
            g = lambda col, a: float(x.loc[x["ano"] == a, col].sum())
            vals = [-g("valor", a0), g("cred_pc_hoje", a0), g("cred_ibs_cbs", 2027), g("cred_ibs_cbs", 2033), g("efeito_A", 2027), g("efeito_A", 2033)]
            tot = [t + v for t, v in zip(tot, vals)]
            lin.append([nomes.get(k, k), f"{float(lc.at[k, 'proporcao']):.2%}".replace(".", ",")] + [_mi(v) for v in vals])
        lin.append(["Total do aluguel de imóvel PJ", "100,00%"] + [_mi(v) for v in tot])
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.3 * (len(lin) + 1),
                   ["Classe de locador", "Proporção", "Aluguel 2025 (ECD)", "Crédito PIS/COFINS hoje (modelo)", "CBS/IBS 2027", "CBS/IBS 2033",
                    "Efeito no resultado 2027", "Efeito no resultado 2033"], lin, [3.7, 1.0, 1.2, 1.25, 1.2, 1.2, 1.3, 1.25], size=9,
                   destaque=lambda i: i == len(lin) - 1, cores=lambda i, j: RED if j >= 6 and lin[i][j].startswith("-") else None)
    c25 = sum(l["v"]["c25"] for l in ls)
    ef_m2 = float(cl_.loc[cl_["ano"] == 2027, "efeito_m2"].sum()) if len(cl_) and "efeito_m2" in cl_ else 0.0
    it = cl_[cl_["tratamento"] == "loc_pr_integrou"] if len(cl_) else cl_
    r27 = float(it.loc[it["ano"] == 2027, "cred_ibs_cbs"].sum()) if len(it) else 0.0
    r33 = float(it.loc[it["ano"] == 2033, "cred_ibs_cbs"].sum()) if len(it) else 0.0
    y = 2.0 + 0.3 * (len(lin) + 1)
    pr = M.get("pr_loc", pd.DataFrame())
    novos = pr[pr["bloco"] == "novo"] if len(pr) else pr
    w = 7.35 if len(novos) else 12.1
    if not frac:
        novos = novos.iloc[0:0] if len(novos) else novos
        w = 12.1
    if len(novos):                      # a confirmar: locadores do grupo com CNPJ aberto perto da reestruturação
        from pptx.dml.color import RGBColor
        x0 = 0.6 + w + 0.15
        d.box(s, x0, y, 12.7 - x0, 6.9 - y, RGBColor(0xFD, 0xEB, 0xD0))
        pares = [(r.locador.title()[:30], f"{r.proporcao_12m * 100:.1f}%".replace(".", ",")) for r in novos.itertuples()]
        itens = []
        for i in range(0, len(pares), 2):              # dois locadores por linha
            ln = []
            for nm, pc in pares[i:i + 2]:
                ln += [((" · " if ln else "• ") + nm + ": ", {}), (pc, {"bold": True})]
            itens.append(ln)
        tot_ = f"{novos['proporcao_12m'].sum() * 100:.1f}%".replace(".", ",")
        d.tb(s, x0 + 0.1, y + 0.06, 12.7 - x0 - 0.2, 6.8 - y,
             [[("A confirmar – quais imóveis já foram da empresa", {"bold": True, "color": NAVY, "size": 10})],
              [(f"Locadores do grupo marcados como novos na planilha de partes relacionadas (CNPJ aberto perto da reestruturação): {tot_} do "
                f"aluguel de 12 meses da planilha – frente aos {f_} da premissa. Inferência pela data do CNPJ; confirmar loja a loja com o cliente.",
                {})]] + itens, size=8)
    d.box(s, 0.6, y, w, 6.9 - y, LIGHT)
    regra_ = [("Regra da DRE: ", {"bold": True, "color": NAVY}),
              ("contrato a preço bruto – o valor de 2025 com o PIS/COFINS dentro (saldo da ECD + crédito da EFD) é mantido; o crédito de "
               "PIS/COFINS de hoje acaba e o CBS/IBS (redução de 70%) vem por fora, somado ao aluguel, e volta como crédito. Efeito no resultado: "
               f"R$ {_mi(tot[4])} mil em 2027 e R$ {_mi(tot[5])} mil em 2033.", {})]
    if not frac:                        # sem a premissa dos imóveis que já integraram o patrimônio (share_pr_integrou = 0)
        d.tb(s, 0.75, y + 0.08, w - 0.3, 6.75 - y, [
            [("Premissa: ", {"bold": True, "color": NAVY}),
             ("proporções por classe de locador pela planilha de aluguéis; sem a premissa de imóveis que já integraram o patrimônio da "
              "empresa – todo o aluguel das empresas do grupo segue a regra geral. A confirmar: a imunidade ou isenção dos locadores "
              "classificados como imunes ou isentos, o regime de cada locador e a opção dos locadores pelo art. 487.", {})],
            [("Hoje (PIS/COFINS): ", {"bold": True, "color": NAVY}), (f"a EFD de 2025 mostra crédito de R$ {_mi(c25)} mil sobre o aluguel.", {})],
            regra_,
            [("Na reforma (CBS/IBS): ", {"bold": True, "color": NAVY}),
             ("crédito ao locatário com redução de 70% (LC 214/2025, art. 261). Imune, isenta e Simples: sem CBS/IBS e sem crédito – o "
              "crédito de PIS/COFINS de hoje se perde.", {})]], size=9)
        return s
    d.tb(s, 0.75, y + 0.08, w - 0.3, 6.75 - y, [
        [("Premissa: ", {"bold": True, "color": NAVY}),
         (f"{f_} do aluguel é de imóveis que já integraram o patrimônio da empresa, hoje alugados de empresas do grupo (premissa do estudo); "
          "as demais proporções vêm da planilha de aluguéis por locador. A confirmar: a lista dos imóveis, a imunidade ou isenção dos "
          "locadores classificados como imunes ou isentos, o regime de cada locador e a opção dos locadores pelo art. 487.", {})],
        [("Hoje (PIS/COFINS): ", {"bold": True, "color": NAVY}),
         (f"a EFD de 2025 mostra crédito de R$ {_mi(c25)} mil sobre a base cheia do aluguel. Sobre os imóveis que já foram da empresa o crédito é "
          f"vedado (Lei 10.865/2004, art. 31, §3º): cerca de R$ {_mi(c25 * frac)} mil por ano expostos (contingência de até 5 anos). "
          "O cálculo oficial segue a EFD (crédito tomado); o cenário legal (sem esse crédito) está calculado à parte.", {})],
        [("Regra da DRE: ", {"bold": True, "color": NAVY}),
         ((f"contrato a preço bruto – o locador não tira o PIS/COFINS do aluguel: o valor de 2025 com o tributo dentro (saldo da ECD + crédito "
           f"da EFD) é mantido, o crédito de PIS/COFINS de hoje acaba e o CBS/IBS embutido no aluguel (redução de 70%) volta como crédito." if M.get("bruto") else
           f"a parte do aluguel com crédito de PIS/COFINS na EFD já está líquida na ECD e mantém o valor; a parte sem crédito perde o PIS/COFINS "
           f"embutido pelo locador; o CBS/IBS vem por fora e volta como crédito.") + f" Efeito no resultado: R$ {_mi(tot[4])} mil em 2027 e "
          f"R$ {_mi(tot[5])} mil em 2033.", {})],
        [("Risco não refletido na DRE: ", {"bold": True, "color": RED}),
         (f"os locadores do grupo estão no lucro presumido e embutem só 3,65% de PIS/COFINS. Se tirarem do preço só esses 3,65%, a empresa "
          f"perde o crédito de 9,25% sem compensação e o aluguel sobe ~6,2%: R$ {_mi(-ef_m2)} mil por ano a partir de 2027 – negociar o "
          "preço líquido nos contratos.", {})],
        [("Na reforma (CBS/IBS): ", {"bold": True, "color": NAVY}),
         ("crédito ao locatário com redução de 70% (LC 214/2025, art. 261); a LC 214 não repete a vedação. Imune, isenta e Simples: sem CBS/IBS "
          f"e sem crédito – o valor de hoje se mantém (o crédito de PIS/COFINS de hoje já está fora do saldo). Se vier restrição equivalente, perde-se o CBS/IBS dos imóveis que já foram da empresa: R$ {_mi(r27)} mil em 2027 e "
          f"R$ {_mi(r33)} mil em 2033.", {})]], size=9 if w > 10 else 8)
    return s


# ---------------------------------------------------------------------------------------------------------------- Excel
def _aba_dre_ano(wb, F, M: dict, a: int) -> None:
    """DRE 2025 × ano (uma aba por ano; sinal da DRE: despesa negativa, crédito positivo) – compra pelo mesmo valor bruto de hoje.
    2025 – hoje: contábil e crédito de PIS/COFINS. Cálculo do CBS/IBS: valor bruto (contábil + crédito), ICMS que sai do preço (energia),
    ICMS/ISS e PIS/COFINS embutidos, base, alíquota, CBS/IBS calculado (dentro do valor bruto – sem gross-up) e % de crédito. DRE do ano:
    crédito de CBS/IBS, contábil do ano (valor bruto − ICMS que sai + crédito) e ganho ou perda."""
    L, filhos = M["L"], M["filhos"]
    P = _premissas(M)
    NAVY = "#002366"
    hdo = wb.add_format({"bold": True, "font_color": "white", "bg_color": "#E59A19", "border": 1, "align": "center", "valign": "vcenter",
                         "text_wrap": True})
    pct = wb.add_format({"num_format": '0.00%;-0.00%;"-"'})
    pctb = wb.add_format({"num_format": '0.00%;-0.00%;"-"', "bold": True, "bg_color": "#E8EDF7"})
    gp = wb.add_format({"num_format": '#,##0.00;[Red]-#,##0.00;"-"', "bold": True, "font_color": NAVY, "bg_color": "#FDEBD0"})
    gpb = wb.add_format({"num_format": '#,##0.00;[Red]-#,##0.00;"-"', "bold": True, "font_color": NAVY, "bg_color": "#F9D9A8"})
    ws = wb.add_worksheet(f"DRE 2025 x {a}")
    ws.write(0, 0, f"DRE 2025 × {a} – ganho ou perda comprando pelo mesmo valor bruto de hoje", F["tit"])
    ws.write(1, 0, "Despesas negativas e créditos positivos. Valor bruto = contábil 2025 + crédito de PIS/COFINS (o fornecedor mantém o preço com "
                   "PIS/COFINS, ICMS e ISS dentro). Base do CBS/IBS = valor bruto − ICMS/ISS embutido − PIS/COFINS embutido; CBS/IBS = base × "
                   "alíquota, dentro do mesmo valor bruto (sem gross-up); crédito = CBS/IBS × % de crédito do tratamento (LC 214/2025, art. 47). "
                   "Contábil do ano = valor bruto + crédito; ganho ou perda = contábil do ano − contábil 2025. " + P["energia"] + " " + P["receitas_pc"]
                   + " Serviços, aluguel e reembolsos cobrados de terceiros com débito de CBS/IBS dentro do mesmo valor; receitas financeiras sem "
                   "CBS/IBS.", F["sub"])
    ws.write(2, 0, f"ICMS/ISS embutido em {a}: {'100% (como hoje)' if a <= 2028 else 'extinto (ADCT, art. 128)' if a >= 2033 else 'reduzido pelo cronograma'}. "
                   + " ".join(x for x in (P["doacoes"], P["perdas"], P["deprec"], P["sem_cred"]) if x)
                   + " Topo (receita, CMV) pelo módulo 1. " + P["ir"], F["sub"])
    cab = list(M.get("cod_rot") or ["Reduzido 1", "Reduzido 2", "Reduzido 3", "Reduzido (sistema anterior)"]) + ["Descrição",
           "Contábil 2025", "(+) Crédito PIS/COFINS 2025",
           "Valor bruto (contábil 2025 + crédito PIS/COFINS)",
           "(−) ICMS/ISS embutido (energia e gás: em 2029–2033 o ICMS que sai da tarifa)", "(−) PIS/COFINS embutido (ressarcimentos: PIS/COFINS que sai)", "(=) Base do CBS/IBS", "Alíquota CBS/IBS", "(=) CBS/IBS calculado", "% de crédito",
           f"(+) CBS/IBS cobrado por fora {a} (energia, água e gás)", f"(+) Crédito CBS/IBS {a}", f"Contábil {a}", "Ganho ou perda na operação",
           "Contas contábeis", f"O que muda de 2025 para {a} (R$ mil)"]
    n = dict(c25=5, cpc=6, vb25=7, icms=8, pc=9, base=10, aliq=11, calc=12, pcr=13, cf=14, cib=15, ca=16, gp=17)
    H0 = 5
    ws.merge_range(H0 - 1, 5, H0 - 1, 6, "2025 – hoje", F["hd"])
    ws.merge_range(H0 - 1, 7, H0 - 1, 13, f"Cálculo do CBS/IBS – {a}", hdo)
    ws.merge_range(H0 - 1, 14, H0 - 1, 17, f"DRE {a}", F["hd"])
    for j, c in enumerate(cab):
        ws.write(H0, j, c, hdo if 7 <= j <= 13 else F["hd"])
    ws.set_row(H0, 60)
    col = lambda r, k: rc_(r, n[k])

    def linha(r, m, fn, fp, g, sub_fs=None):
        """Folha: números e fórmulas da regra; subtotal (sub_fs = linhas filhas): soma das filhas."""
        if sub_fs is not None:
            for k_ in ("c25", "cpc", "vb25", "icms", "pc", "base", "calc", "cf", "cib", "ca"):
                f_ = "=" + "+".join(rc_(rr, n[k_]) for rr in sub_fs) if sub_fs else "=0"
                f_ = f_ if len(f_) < 8000 else f"=SUM({rc_(min(sub_fs), n[k_])}:{rc_(max(sub_fs), n[k_])})"
                ws.write_formula(r, n[k_], f_, fn)
            ws.write_formula(r, n["aliq"], f"=IFERROR({col(r, 'calc')}/{col(r, 'base')},0)", fp)
            ws.write_formula(r, n["pcr"], f"=IFERROR(-{col(r, 'cib')}/{col(r, 'calc')},0)", fp)
            f_ = "=" + "+".join(rc_(rr, n["gp"]) for rr in sub_fs) if sub_fs else "=0"
            f_ = f_ if len(f_) < 8000 else f"=SUM({rc_(min(sub_fs), n['gp'])}:{rc_(max(sub_fs), n['gp'])})"
            ws.write_formula(r, n["gp"], f_, g)
            return
        ws.write_number(r, n["c25"], float(m["c25"]), fn)
        ws.write_number(r, n["cpc"], float(m["cpc"]), fn)
        tp = m.get("tipo", "n")
        # preço líquido (energia, água, gás): valor bruto = contábil − PIS/COFINS retirado; base = valor líquido − ICMS
        ws.write_formula(r, n["vb25"], f"={col(r, 'c25')}-{col(r, 'cpc')}", fn)
        ws.write_number(r, n["icms"], float(m["icms"]), fn)
        ws.write_number(r, n["pc"], float(m["pc"]), fn)
        tem = abs(m["calc"]) > 1e-9
        if tem and m["base_f"]:
            ws.write_formula(r, n["base"], f"={col(r, 'vb25')}-{col(r, 'icms')}-{col(r, 'pc')}", fn)
        else:
            ws.write_number(r, n["base"], float(m["base"]), fn)
        ws.write_number(r, n["aliq"], float(m["calc"] / m["base"]) if tem and m["base"] else 0.0, fp)
        ws.write_formula(r, n["calc"], f"={col(r, 'base')}*{col(r, 'aliq')}", fn)
        fora_ = abs(m.get("cf", 0.0)) > 1e-9 and tem
        if fora_:
            ws.write_formula(r, n["cf"], f"={col(r, 'calc')}", fn)
        else:
            ws.write_number(r, n["cf"], float(m.get("cf", 0.0)), fn)
        if tem:
            ws.write_number(r, n["pcr"], float(m["cib"] / -m["calc"]), fp)
            ws.write_formula(r, n["cib"], f"=-{col(r, 'calc')}*{col(r, 'pcr')}", fn)
        else:
            ws.write_number(r, n["pcr"], 0.0, fp)
            ws.write_number(r, n["cib"], float(m["cib"]), fn)
        isai_, rest_ = float(m.get("isai", 0.0)), float(m["icms"]) - float(m.get("isai", 0.0))
        if m.get("esp"):
            ws.write_number(r, n["ca"], float(m["ca"]), fn)
        elif tp == "tr":                               # PIS/COFINS e ISS sobre serviços: sai o tributo
            ws.write_formula(r, n["ca"], f"={col(r, 'vb25')}-{col(r, 'pc')}-{col(r, 'icms')}", fn)
        elif tp == "pl" and abs(isai_) > 0.5 and abs(rest_) > 0.5:      # ICMS em parte embutido, em parte saindo (2029–2032)
            ws.write_number(r, n["ca"], float(m["ca"]), fn)
        elif tp == "pl" and abs(isai_) > 0.5:          # ICMS todo fora da tarifa (2033)
            ws.write_formula(r, n["ca"], f"={col(r, 'vb25')}-{col(r, 'icms')}+{col(r, 'cf')}+{col(r, 'cib')}", fn)
        else:
            ws.write_formula(r, n["ca"], f"={col(r, 'vb25')}+{col(r, 'cf')}+{col(r, 'cib')}", fn)
        gx_ = float(m.get("gx", 0.0))
        ws.write_formula(r, n["gp"], f"={col(r, 'ca')}-{col(r, 'c25')}" + (f"+{gx_:.2f}" if abs(gx_) > 0.005 else ""), g)

    x = H0 + 1
    x_mc = None
    for t in M["topo"]:
        folha = t["folha"]
        fn, ft = (F["rs"], None) if folha else (F["rsb"], F["txb"])
        ws.write(x, 0, t["cod"] or "", F["cod"] if folha else F["codb"])
        ws.write(x, 4, ("    " if folha else "") + t["rot"], ft)
        m = dict(c25=t["val"][2025], cpc=t["cr"][2025], icms=0.0, pc=0.0, base=0.0, calc=0.0, cf=0.0, cib=0.0, ca=t["val"][a], esp=True,
                 base_f=True)
        linha(x, m, fn, pct if folha else pctb, gp if folha else gpb)
        ws.write(x, len(cab) - 1, "Topo da DRE gerencial pela simulação do módulo 1 (receita, tributos sobre vendas, CMV e crédito das compras "
                                  "de mercadorias)", F["com"])
        if t.get("chave") == "margem_comercial":
            x_mc = x
        x += 1
    lx = {}
    for i, l in enumerate(L):
        lx[i] = x
        x += 1
    for i, l in enumerate(L):
        r = lx[i]
        folha = l["folha"]
        fn, ft = (F["rs"], F["sint"] if l["sint"] else None) if folha else (F["rsb"], F["txb"])
        fp = pct if folha else pctb
        for j, k in enumerate(("desp", "prov", "ver", "rms")):
            ws.write(r, j, int(l[k]) if str(l[k]).isdigit() else (l[k] or ""), F["cod"] if folha else F["codb"])
        ws.write(r, 4, ("    " if folha else "") + l["descr"], ft)
        if l["pct"]:
            continue
        if folha:
            m = _mem_linha(l, a)
            linha(r, m, fn, fp, gp)
            ws.write(r, len(cab) - 2, ", ".join(l["contas"]), F["com"])
            pref_ = ""
            if any(str(M["trat"].get(c)) in PRECO_LIQUIDO for c in l["contas"]):
                pref_ = ("Energia, água e gás: ganho = crédito de CBS/IBS − crédito de PIS/COFINS de hoje; energia e gás: ICMS sai da tarifa pelo "
                         "cronograma (2029 a 2033); ressarcimentos cobrados de terceiros: perda = PIS/COFINS embutido, sem ICMS. ")
            elif abs(m.get("gx", 0.0)) > 0.5:
                pref_ = (f"Ganho avulso: PIS/COFINS de hoje (EFD 2025) que deixa de ser pago – R$ {m['gx']:,.2f}".replace(",", "X").replace(".", ",")
                         .replace("X", ".") + "; o contábil fica igual em 2025 e no ano. ")
            ws.write(r, len(cab) - 1, pref_ + (f"IR/CSLL recalculado: {M.get('aliq_ir', 0.34):.0%} sobre a variação do lucro antes dos impostos. "
                                               if m.get("esp") and M.get("ir_recalculado") else "")
                     + _texto_dec(l["v"]["dec"][a]), F["com"])
        else:
            fs = [lx[j] for j in filhos.get(i, [])]
            if i not in M["casado"] and x_mc is not None:
                fs = fs + [x_mc]
            linha(r, None, fn, fp, gpb, sub_fs=fs)
    ws.set_column(0, 3, 7)
    ws.set_column(4, 4, 46)
    ws.set_column(5, 17, 15)
    ws.set_column(len(cab) - 2, len(cab) - 2, 24)
    ws.set_column(len(cab) - 1, len(cab) - 1, 90)
    ws.freeze_panes(H0 + 1, 5)


def gerar_excel(M: dict, destino, slide_de: dict, arquivo_pptx: str = "") -> None:
    L, filhos, frac, cbs_frac = M["L"], M["filhos"], M["frac"], M["cbs_frac"]
    P = _premissas(M)
    TX = M.get("textos", TEXTOS)
    cod_rot = list(M.get("cod_rot") or ["Reduzido 1", "Reduzido 2", "Reduzido 3", "Reduzido (sistema anterior)"])
    wb = xlsxwriter.Workbook(str(destino))
    NAVY = "#002366"
    F = dict(tit=wb.add_format({"bold": True, "font_size": 14, "font_color": NAVY}), sub=wb.add_format({"italic": True, "font_color": "#667085"}),
             hd=wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True}),
             hd2=wb.add_format({"bold": True, "font_color": NAVY, "bg_color": "#FDEBD0", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True}),
             rs=wb.add_format({"num_format": '#,##0.00;[Red]-#,##0.00'}),
             rsb=wb.add_format({"num_format": '#,##0.00;[Red]-#,##0.00', "bold": True, "bg_color": "#E8EDF7"}),
             txb=wb.add_format({"bold": True, "bg_color": "#E8EDF7"}), cod=wb.add_format({"align": "center", "font_color": "#475467"}),
             codb=wb.add_format({"align": "center", "bg_color": "#E8EDF7"}), com=wb.add_format({"font_size": 9, "font_color": "#475467"}),
             memo=wb.add_format({"italic": True, "font_color": "#667085", "num_format": '#,##0.00;[Red]-#,##0.00'}),
             memot=wb.add_format({"italic": True, "font_color": "#667085"}), sint=wb.add_format({"italic": True, "font_color": NAVY}))
    ws = wb.add_worksheet("DRE com créditos")
    ws.write(0, 0, "DRE gerencial com os créditos: PIS/COFINS de 2025 pela EFD-Contribuições (base do crédito) × saldo da ECD; CBS/IBS de 2027 a 2033 "
                   "pela simulação", F["tit"])
    if M.get("bruto"):
        ws.write(1, 0, "Despesas negativas e créditos positivos. Diferença = base de crédito na EFD − despesa na ECD (a confirmar com o cliente). "
                       "2025 Ex. Cred = valor contábil com o PIS/COFINS dentro (saldo da ECD + crédito). 'ano vlr. cont.' = valor do lançamento na DRE "
                       "no ano. Contratos a preço bruto: o fornecedor não tira o PIS/COFINS, o ICMS e o ISS do preço – o valor de 2025 com os tributos "
                       "é mantido; o crédito de PIS/COFINS de hoje acaba (coluna 'PIS/COFINS', negativa; positiva no topo = monofásico que sai do CMV); "
                       "base do CBS/IBS = valor bruto − ICMS/ISS embutido (100% em 2027–2028, 90% a 60% de 2029 a 2032, extinto em 2033) − PIS/COFINS embutido; CBS/IBS = base × alíquota, dentro do mesmo valor bruto (sem gross-up); o crédito (art. 47) reduz o custo – sem crédito (uso pessoal, bares e restaurantes), o custo fica no valor bruto; " + P["estorno"] + ". Cálculo completo nas abas 'DRE 2025 x 2027' e 'DRE 2025 x 2033'. " + P["ir"],
                       F["sub"])
    else:
      ws.write(1, 0, "Despesas negativas e créditos positivos. Diferença = base de crédito na EFD − despesa na ECD (a confirmar com o cliente). "
                   "2025 Ex. Cred = saldo da ECD sem o crédito de PIS/COFINS. 'ano vlr. cont.' = valor do lançamento na DRE no ano: conta com crédito "
                   "de PIS/COFINS na EFD mantém o saldo (já líquido do crédito); parte sem crédito perde o PIS/COFINS embutido (9,25% no lucro real; "
                   "3,65% no presumido e nos serviços do art. 10 da Lei 10.833; 4,65% nos financeiros) – coluna 'PIS/COFINS retirado'; ICMS/ISS embutido "
                   "sai com o cronograma (2029–2032 e extinto em 2033) – coluna 'ICMS/ISS retirado'; CBS/IBS por fora, compensado pelo crédito (sem "
                   "crédito, vira custo). " + P["ir"], F["sub"])
    cab = cod_rot + ["Descrição", "2025 – modelo do cliente", "Saldo ECD 2025", "Base de crédito EFD 2025",
           "Diferença (base EFD − despesa ECD)", "Cred 2025 (PIS/COFINS – EFD)", "2025 Ex. Cred", "Cred 2027 (CBS + IBS)", "2027 + Cred",
           "PIS/COFINS retirado 2027", "ICMS/ISS retirado 2027", "CBS/IBS sem crédito e outros 2027"]
    for a in ANOS_PLENOS:
        cab += [f"Cred CBS {a}", f"Cred IBS {a}", f"{a} + Cred", f"PIS/COFINS retirado {a}", f"ICMS/ISS retirado {a}", f"CBS/IBS sem crédito e outros {a}"]
    ANOS_R = [2027] + ANOS_PLENOS
    nome_cab = {f"{a} + Cred": f"{a} vlr. cont." for a in ANOS_R}
    nome_cab["Saldo ECD 2025"] = "2025 vlr. cont. (ECD)"
    if M.get("bruto"):
        nome_cab.update({f"PIS/COFINS retirado {a}": f"PIS/COFINS {a} (crédito que acaba −; sai do custo +)" for a in ANOS_R})
    cab += ["Contas contábeis", "Origem do crédito na EFD", "Comentários (slide do grupo)"]
    CJ = {c: j for j, c in enumerate(cab)}
    H0 = 3
    p0, p1 = CJ[f"Cred CBS {ANOS_PLENOS[0]}"], CJ[f"CBS/IBS sem crédito e outros {ANOS_PLENOS[-1]}"]
    for j, c in enumerate(cab):
        ws.write(H0, j, nome_cab.get(c, c), F["hd2"] if p0 <= j <= p1 else F["hd"])
    ws.set_row(H0, 45)
    # topo da DRE gerencial (Vendas Brutas → Margem Comercial): valores da simulação por ano (receita, impostos e CMV mudam com a reforma)
    topo = M["topo"]
    x = H0 + 1
    for t in topo:
        fn, ft = (F["rs"], None) if t["folha"] else (F["rsb"], F["txb"])
        ws.write(x, 0, t["cod"] or "", F["cod"] if t["folha"] else F["codb"])
        for j in (1, 2, 3, 5, CJ["Base de crédito EFD 2025"], CJ["Diferença (base EFD − despesa ECD)"]):
            ws.write_blank(x, j, None, fn)
        ws.write(x, 4, ("    " if t["folha"] else "") + t["rot"], ft)
        ws.write_number(x, CJ["Saldo ECD 2025"], t["val"][2025], fn)
        ws.write_number(x, CJ["Cred 2025 (PIS/COFINS – EFD)"], t["cr"][2025], fn)
        ws.write_formula(x, CJ["2025 Ex. Cred"], f"={rc_(x, CJ['Saldo ECD 2025'])}-{rc_(x, CJ['Cred 2025 (PIS/COFINS – EFD)'])}", fn,
                         t["val"][2025] - t["cr"][2025])
        ws.write_number(x, CJ["Cred 2027 (CBS + IBS)"], t["cr"][2027], fn)
        ws.write_number(x, CJ["2027 + Cred"], t["val"][2027], fn)
        for a in ANOS_R:
            ws.write_number(x, CJ[f"PIS/COFINS retirado {a}"], 0.0, fn)
            ws.write_number(x, CJ[f"ICMS/ISS retirado {a}"], 0.0, fn)
            ws.write_blank(x, CJ[f"CBS/IBS sem crédito e outros {a}"], None, fn)
        for a in ANOS_PLENOS:
            ws.write_number(x, CJ[f"Cred CBS {a}"], t["cr"][a] * cbs_frac[a], fn)
            ws.write_number(x, CJ[f"Cred IBS {a}"], t["cr"][a] * (1 - cbs_frac[a]), fn)
            ws.write_number(x, CJ[f"{a} + Cred"], t["val"][a], fn)
        ws.write(x, CJ["Comentários (slide do grupo)"], "Topo da DRE gerencial: 2025 pela ECD (contas da DRE gerencial) e anos seguintes pela simulação "
                 "(módulo 1: receita, tributos sobre vendas, CMV e crédito das compras de mercadorias)", F["com"])
        if t.get("chave") == "margem_comercial":
            x_mc = x
        x += 1
    # posição de cada linha do modelo (rubricas de locação ganham 1 linha de memória)
    lx = {}
    for i, l in enumerate(L):
        lx[i] = x; x += 1
        if l["folha"] and l["v"]["aluguel"] and frac:
            x += 1
    num_cols = ["Saldo ECD 2025", "Base de crédito EFD 2025", "Diferença (base EFD − despesa ECD)", "Cred 2025 (PIS/COFINS – EFD)",
                "Cred 2027 (CBS + IBS)"] + [f"Cred {t} {a}" for a in ANOS_PLENOS for t in ("CBS", "IBS")]
    for i, l in enumerate(L):
        r = lx[i]; folha = l["folha"]
        fn, ft = (F["rs"], F["sint"] if l["sint"] else None) if folha else (F["rsb"], F["txb"])
        for j, k in enumerate(("desp", "prov", "ver", "rms")):
            ws.write(r, j, int(l[k]) if str(l[k]).isdigit() else (l[k] or ""), F["cod"] if folha else F["codb"])
        ws.write(r, 4, ("    " if folha else "") + l["descr"], ft)
        if l["pct"]:
            continue
        if l["h"] is not None and not pd.isna(l["h"]):
            ws.write_number(r, 5, float(l["h"]), fn)
        c = lambda col: rc_(r, CJ[col])
        if folha:
            v = l["v"]
            ws.write_number(r, CJ["Saldo ECD 2025"], v["ecd"], fn)
            ws.write_number(r, CJ["Base de crédito EFD 2025"], v["base"], fn)
            ws.write_formula(r, CJ["Diferença (base EFD − despesa ECD)"], f"={c('Base de crédito EFD 2025')}+{c('Saldo ECD 2025')}", fn, v["dif"])
            ws.write_number(r, CJ["Cred 2025 (PIS/COFINS – EFD)"], v["c25"], fn)
            ws.write_number(r, CJ["Cred 2027 (CBS + IBS)"], v[2027], fn)
            for a in ANOS_PLENOS:
                pr_ = v.get("pres", {}).get(a, 0.0)                 # crédito presumido dos bens antigos: só CBS
                ws.write_number(r, CJ[f"Cred CBS {a}"], (v[a] - pr_) * cbs_frac[a] + pr_, fn)
                ws.write_number(r, CJ[f"Cred IBS {a}"], (v[a] - pr_) * (1 - cbs_frac[a]), fn)
            ws.write(r, CJ["Contas contábeis"], ", ".join(l["contas"]), F["com"])
            ws.write(r, CJ["Origem do crédito na EFD"], ", ".join(sorted({M["origem"].get(c_) for c_ in l["contas"] if M["origem"].get(c_)})), F["com"])
            k = M["grupo"].get(i, "OUTRAS")
            ref = f"Ver slide {slide_de.get(('R', i), slide_de.get(k, ''))} – {TX[k]['titulo']}"
            if l["v"]["aluguel"] and frac:
                ref += f"; premissa de locação: slide {slide_de.get('_LOCACAO', '')}"
            ws.write(r, CJ["Comentários (slide do grupo)"], ref + (f" ({arquivo_pptx})" if arquivo_pptx else ""), F["com"])
        else:                                           # subtotal: soma das folhas; total sem subtotal casado (Lucro Bruto, EBITDA, Lucro) + Margem Comercial
            fs = [lx[j] for j in filhos.get(i, [])]
            for col in num_cols + ["2025 Ex. Cred", "2027 + Cred"] + [f"{a} + Cred" for a in ANOS_PLENOS] +                     [f"{t_} retirado {a}" for a in ANOS_R for t_ in ("PIS/COFINS", "ICMS/ISS")] +                     [f"CBS/IBS sem crédito e outros {a}" for a in ANOS_R]:
                j = CJ[col]
                f_ = "=" + "+".join(rc_(rr, j) for rr in fs) if fs else "=0"
                f_ = f_ if len(f_) < 8000 else f"=SUM({rc_(min(fs), j)}:{rc_(max(fs), j)})"
                if i not in M["casado"] and col not in ("Base de crédito EFD 2025", "Diferença (base EFD − despesa ECD)") and "retirado" not in col:
                    f_ += f"+{rc_(x_mc, j)}"
                ws.write_formula(r, j, f_, fn)
        if folha:
            ws.write_formula(r, CJ["2025 Ex. Cred"], f"={c('Saldo ECD 2025')}-{c('Cred 2025 (PIS/COFINS – EFD)')}", fn)
            ws.write_number(r, CJ["2027 + Cred"], l["v"]["liq"][2027], fn)          # despesa líquida do módulo 2 (preço sem tributos embutidos)
            for a in ANOS_PLENOS:
                ws.write_number(r, CJ[f"{a} + Cred"], l["v"]["liq"][a], fn)
            for a in ANOS_R:                                # tributos que saem do preço (R$, + = despesa menor)
                ws.write_number(r, CJ[f"PIS/COFINS retirado {a}"], l["v"].get("red", {}).get(a, 0.0), fn)
                ws.write_number(r, CJ[f"ICMS/ISS retirado {a}"], l["v"].get("red_ii", {}).get(a, 0.0), fn)
                ws.write_number(r, CJ[f"CBS/IBS sem crédito e outros {a}"], _outros(l["v"], a), fn)
        if folha and l["v"]["aluguel"] and frac:        # memória da premissa de locação (não entra nos totais)
            v = l["v"]; rm = r + 1
            ws.write(rm, 4, f"        dos quais {frac:.0%} em imóveis que já integraram o patrimônio da empresa (premissa – não somado)", F["memot"])
            ws.write_number(rm, CJ["Saldo ECD 2025"], v["ecd"] * frac, F["memo"])
            ws.write_number(rm, CJ["Base de crédito EFD 2025"], v["base"] * frac, F["memo"])
            ws.write_number(rm, CJ["Cred 2025 (PIS/COFINS – EFD)"], v["c25"] * frac, F["memo"])
            ws.write_number(rm, CJ["Cred 2027 (CBS + IBS)"], v[2027] * frac, F["memo"])
            for a in ANOS_PLENOS:
                ws.write_number(rm, CJ[f"Cred CBS {a}"], v[a] * frac * cbs_frac[a], F["memo"])
                ws.write_number(rm, CJ[f"Cred IBS {a}"], v[a] * frac * (1 - cbs_frac[a]), F["memo"])
            ws.write(rm, CJ["Comentários (slide do grupo)"], "Hoje: crédito de PIS/COFINS vedado nessa parte (Lei 10.865, art. 31, §3º). Na reforma: "
                                                              "crédito de CBS/IBS que deixaria de existir se a restrição valer – variação no slide da premissa.",
                     F["com"])
    ws.set_column(0, 3, 8); ws.set_column(4, 4, 44); ws.set_column(5, p1, 15)
    ws.set_column(p0, p1, 15, None, {"level": 1})
    ws.set_column(CJ["Contas contábeis"], CJ["Origem do crédito na EFD"], 26); ws.set_column(CJ["Comentários (slide do grupo)"], CJ["Comentários (slide do grupo)"], 80)
    ws.freeze_panes(H0 + 1, 5)

    for a_ in (2027, 2033):
        _aba_dre_ano(wb, F, M, a_)
    # EFD × ECD por conta contábil (para confirmar com o cliente)
    we = wb.add_worksheet("EFD x ECD por conta")
    we.write(0, 0, "Base de crédito de PIS/COFINS na EFD × saldo da ECD, por conta contábil (2025) – diferenças a confirmar com o cliente", F["tit"])
    ef, ecd, cl = M["ef"], M["ecd"], M["cl"]
    rub = {c_: l["descr"] for l in L if l["folha"] for c_ in l["contas"]}
    desc = cl.set_index("conta")["descricao"]
    nome_efd = M["efd"].drop_duplicates("cod_cta").set_index("cod_cta")["nome_cta"]
    contas = sorted(set(ef.index), key=lambda c_: -abs(float(ef.at[c_, "base"])))
    cab2 = ["Conta contábil", "Descrição", "Rubrica da DRE", "Saldo ECD 2025", "Base de crédito EFD 2025", "Diferença (base EFD − despesa ECD)",
            "PIS", "COFINS", "Origem na EFD"]
    for j, c_ in enumerate(cab2):
        we.write(2, j, c_, F["hd"])
    for i, ct in enumerate(contas, 3):
        e_ = float(ecd.get(ct, 0.0)); b_ = float(ef.at[ct, "base"])
        we.write(i, 0, ct); we.write(i, 1, str(desc.get(ct, nome_efd.get(ct, "")))); we.write(i, 2, rub.get(ct, "—"))
        for j, v in ((3, e_), (4, b_), (6, float(ef.at[ct, "pis"])), (7, float(ef.at[ct, "cofins"]))):
            we.write_number(i, j, v, F["rs"])
        we.write_formula(i, 5, f"={rc_(i, 4)}+{rc_(i, 3)}", F["rs"], b_ + e_)
        we.write(i, 8, str(M["origem"].get(ct, "")), F["com"])
    n2 = 3 + len(contas)
    we.write(n2, 1, "Total", F["txb"])
    for j in (3, 4, 5, 6, 7):
        we.write_formula(n2, j, f"=SUM({rc_(3, j)}:{rc_(n2 - 1, j)})", F["rsb"])
    we.set_column(0, 0, 14); we.set_column(1, 2, 38); we.set_column(3, 7, 18); we.set_column(8, 8, 30)
    we.autofilter(2, 0, n2 - 1, len(cab2) - 1); we.freeze_panes(3, 2)
    # o que muda o valor de cada rubrica (2025 → 2027 e 2033)
    wv = wb.add_worksheet("O que muda o valor")
    wv.write(0, 0, "O que muda o valor de cada rubrica de 2025 (saldo da ECD) para 2027 e 2033 – por componente e por conta contábil", F["tit"])
    wv.write(1, 0, "Sinal da DRE: positivo melhora o resultado (despesa menor ou receita maior). Saldo ECD 2025 + componentes = valor do ano na DRE. "
                   "Topo da DRE (receita, tributos sobre vendas, CMV e bonificações) vem do módulo 1 e não está aqui.", F["sub"])
    anos_v = [2027, 2033]
    cab3 = cod_rot + ["Rubrica / conta contábil", "Tratamento", "Saldo ECD 2025"]
    for a in anos_v:
        cab3 += [f"{DEC[k]} {a}" for k in DEC] + [f"Valor {a} (DRE)"]
    cab3 += ["O que muda (2033)"]
    for j, c_ in enumerate(cab3):
        wv.write(3, j, c_, F["hd2"] if 7 <= j < len(cab3) - 1 and "Valor" not in c_ else F["hd"])
    wv.set_row(3, 60)
    r = 4
    desc = cl.set_index("conta")["descricao"]
    for l in L:
        if not l["folha"]:
            continue
        v = l["v"]
        mexe = any(abs(v["liq"][a] - (0.0 if l["sint"] else v["ecd"])) >= 0.5 for a in anos_v)
        if abs(v["ecd"]) < 0.5 and not mexe:
            continue
        itens = [(l, v, True)] + ([(dict(l, descr=f"    {c_} – {desc.get(c_, '')}", conta=c_), l["vc"][c_], False) for c_ in l["contas"]]
                                    if len(l["contas"]) > 1 else [])
        for it, vv, rub in itens:
            fn, ft = (F["rsb"], F["txb"]) if rub else (F["memo"], F["memot"])
            if rub:
                for j, k in enumerate(("desp", "prov", "ver", "rms")):
                    wv.write(r, j, int(l[k]) if str(l[k]).isdigit() else (l[k] or ""), F["codb"])
            wv.write(r, 4, it["descr"], ft)
            c0 = it.get("conta") or (sorted(l["contas"], key=lambda c_: -abs(float(ecd.get(c_, 0.0))))[0] if l["contas"] else "")
            wv.write(r, 5, str(M["trat"].get(c0, "")) if c0 else "", F["com"])
            base = 0.0 if l["sint"] else vv["ecd"]
            wv.write_number(r, 6, base, fn)
            j = 7
            for a in anos_v:
                j0 = j
                for k in DEC:
                    wv.write_number(r, j, vv["dec"][a][k], fn); j += 1
                wv.write_formula(r, j, f"={rc_(r, 6)}+SUM({rc_(r, j0)}:{rc_(r, j - 1)})", fn, vv["liq"][a]); j += 1
            wv.write(r, j, _texto_dec(vv["dec"][2033]), F["com"])
            r += 1
    wv.set_column(0, 3, 7); wv.set_column(4, 4, 46); wv.set_column(5, 5, 22); wv.set_column(6, len(cab3) - 2, 14)
    wv.set_column(len(cab3) - 1, len(cab3) - 1, 90)
    wv.autofilter(3, 0, r - 1, len(cab3) - 1); wv.freeze_panes(4, 7)
    # notas
    wn = wb.add_worksheet("Notas")
    fol_ = [l for l in L if l["folha"]]
    efd_tot = float(M["ef"]["cred"].sum())
    fora_dre = efd_tot - sum(float(l["v"]["c25"]) for l in fol_)
    notas = ["Estrutura e 2025 do cliente: modelo de DRE do cliente. Códigos reduzidos do sistema atual (" + ", ".join(cod_rot[:3]) + ") ligados "
             "à conta contábil pelo plano de contas do modelo; reduzido do sistema anterior (" + cod_rot[3] + ") pela planilha da DRE gerencial.",
             "Base e crédito de 2025: EFD-Contribuições (última retificadora de cada mês), pelo código da conta contábil (COD_CTA) dos registros F100, "
             "F120, F130, C500, A170, D100 e C170 de uso e consumo (sem as compras para revenda), com CST de crédito.",
             "Saldo da ECD: valor da conta no ano (I155). A diferença entre a base de crédito da EFD e a despesa da ECD é apresentada por conta para "
             "confirmação do cliente (timing de documentos, contas trocadas, partes sem crédito).",
             "Créditos da EFD em contas que não são rubricas da DRE: só o crédito de aluguel lançado em conta de receita de aluguéis tem linha própria "
             "(em itálico). Os lançados em contas de ativo (imobilizado, almoxarifado), estoque, CMV e receita de vendas ficam fora da DRE com "
             f"créditos – R$ {fora_dre:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
             + f" de R$ {efd_tot:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
             + " de crédito na EFD de 2025; estão na aba 'EFD x ECD por conta'.",
             (f"Locação de imóveis: premissa de {frac:.0%} de imóveis que já integraram o patrimônio da empresa (crédito de PIS/COFINS vedado – "
             "Lei 10.865/2004, art. 31, §3º) – linha de memória abaixo de cada rubrica de aluguel e slide próprio por tipo de locador, com o risco "
             "do locador no lucro presumido.") if frac else ("Locação de imóveis: sem a premissa de imóveis que já integraram o patrimônio da "
             "empresa; proporções por classe de locador pela planilha de aluguéis – slide próprio por tipo de locador."),
             ("Regra da DRE de 2027 a 2033: contratos a preço bruto – o fornecedor não tira do preço o PIS/COFINS, o ICMS e "
              "o ISS; o valor contábil de 2025 com os tributos dentro (saldo da ECD + crédito de PIS/COFINS da EFD) é mantido; o crédito de "
              "PIS/COFINS de hoje acaba em 2027; base do CBS/IBS = valor bruto − ICMS/ISS embutido (100% em 2027–2028, 90% a 60% de 2029 a 2032, "
              "extinto em 2033) − PIS/COFINS embutido; CBS/IBS = base × alíquota, dentro do mesmo valor bruto (sem gross-up); o crédito (art. 47) "
              "reduz o custo – sem crédito (uso pessoal, bares e restaurantes), o custo fica no valor bruto; " + P["estorno"] + ", pelo tratamento "
              "de cada conta (LC 214/2025 com a LC 227/2026). DRE 2025 × ano (contábil 2025, crédito de PIS/COFINS, valor bruto de aquisição com "
              "CBS/IBS, crédito de CBS/IBS, ganho ou perda) e cálculo do crédito (valor bruto, ICMS/ISS, PIS/COFINS, base, alíquota, CBS/IBS "
              "calculado, % de crédito) nas abas 'DRE 2025 x 2027' e 'DRE 2025 x 2033'." if M.get("bruto") else
             "Regra da DRE de 2027 a 2033: conta com crédito de PIS/COFINS na EFD mantém o saldo da ECD (já líquido do crédito); a parte sem crédito "
             "perde o PIS/COFINS embutido (colunas 'PIS/COFINS retirado'); ICMS/ISS embutido sai com o cronograma (colunas 'ICMS/ISS retirado'); CBS e "
             "IBS sobre esse valor pelo tratamento de cada conta (LC 214/2025 com a LC 227/2026), com crédito quando permitido – divisão CBS × IBS pela "
             "proporção das alíquotas do ano."),
             " ".join(x for x in (P["perdas"], P["deprec"], P["sem_cred"], P["receitas_pc"], P["energia"]) if x),
             ((f"IR/CSLL de 2027 a 2033: IR/CSLL de 2025 + {M.get('aliq_ir', 0.34):.0%} sobre a variação do lucro antes dos impostos – estimativa, "
               "sem prejuízo fiscal, incentivos ou JCP adicional." if M.get("ir_recalculado") else
               "IR/CSLL de 2027 a 2033: mantido no valor de 2025 (não recalculado – sem a linha do lucro antes dos impostos ou sem rubricas de "
               "IRPJ/CSLL no modelo, ou recalcular_ir_csll = 0).")
              + " Linhas ex-IFRS 16: sem o estorno do aluguel, a amortização do direito de uso e os juros do arrendamento."),
             ("Contas da ECD fora do modelo do cliente incluídas nas rubricas pela configuração do projeto (dre_contas_extras.csv). " if M.get("contas_extras") else "")
             + ("Rubricas que o modelo do cliente não tem, incluídas pela configuração do projeto (dre_linhas_extras.csv): "
                + ", ".join(M.get("linhas_extras", [])) + ". " if M.get("linhas_extras") else "")
             + "Conciliação de 2025 com a DRE gerencial do cliente (IFRS 16, JCP, reclassificações e IR/CSLL) no slide próprio."]
    for i, n_ in enumerate(notas):
        wn.write(i, 0, n_)
    wn.set_column(0, 0, 180)
    wb.close()


def gerar(pasta, destino_xlsx, destino_pptx=None, cfg: Configuracao | None = None, cliente: str = "") -> dict:
    """DRE com créditos: Excel e (com destino_pptx) apresentação. cfg ausente = config do projeto (pasta). cliente = nome nos slides."""
    M = montar(pasta, cfg)
    slide_de = gerar_pptx(M, destino_pptx, cliente) if destino_pptx else {}
    M["cliente"] = cliente
    gerar_excel(M, destino_xlsx, slide_de, Path(destino_pptx).name if destino_pptx else "")
    fol = [l for l in M["L"] if l["folha"]]
    c25 = sum(l["v"]["c25"] for l in fol)
    # credito_efd_total = todo o crédito da EFD; credito_2025 = o que está nas rubricas da DRE; a diferença (credito_efd_fora_dre) são os
    # créditos lançados em contas de ativo, estoque, CMV e receita de vendas, fora da DRE com créditos (aba "EFD x ECD por conta")
    return dict(rubricas=len(fol), credito_2025=c25, base_2025=sum(l["v"]["base"] for l in fol),
                ecd_2025=sum(l["v"]["ecd"] for l in fol), credito_2027=sum(l["v"][2027] for l in fol), credito_2033=sum(l["v"][2033] for l in fol),
                credito_efd_total=float(M["ef"]["cred"].sum()), credito_efd_fora_dre=float(M["ef"]["cred"].sum()) - c25)
