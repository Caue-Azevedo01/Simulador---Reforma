"""DRE do cliente com os créditos sobre despesas: 2025 = PIS/COFINS apropriado na EFD-Contribuições (base do crédito), ao lado do saldo
da ECD de cada conta e da diferença; 2027 = CBS + IBS de teste; 2029–2033 = CBS e IBS – da simulação do módulo 2.

Estrutura: modelo de DRE do cliente (dre_modelo.py – linhas com os reduzidos de cada rubrica); reduzido → conta contábil pelo plano de
contas do modelo (Consinco) e pela planilha da DRE gerencial (RMS). Créditos da EFD por conta contábil (efd_contribuicoes.py); os lançados
em contas que não são rubricas de despesa (ativo, receita, estoque) ganham linhas próprias – nada da EFD fica fora.

Saídas: Excel (DRE com créditos, EFD × ECD por conta, notas) e apresentação com um slide de comentário por grupo de contas
(textos_despesas.py) e o slide da premissa de locação de imóveis (parâmetro aluguel_imoveis_proprios_frac).
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc_

from . import dre_gerencial, dre_modelo, efd_contribuicoes
from .config import Configuracao
from .despesas import normaliza
from .textos_despesas import ALIAS, LOCACAO, ORDEM, TEXTOS

ANOS_PLENOS = [2029, 2030, 2031, 2032, 2033]
SINTETICAS = [("DEPRECIACAO", "Crédito sobre aquisição do imobilizado (F130, F100 e C170 – contas do ativo)", lambda c: c.startswith("1302") or c.startswith("1303")),
              ("MATERIAL OPERACIONAL - CONSUMO", "Insumos e uso e consumo pelo almoxarifado (C170 – contas de estoque de consumo)",
               lambda c: c.startswith("11060100") and c != "11060100001"),
              ("ALUGUEIS E CONDOMINIOS", "Aluguel – crédito lançado em conta de receita de aluguéis", lambda c: "ALUGUE" in c),
              ("OUTRAS RECEITAS", "Créditos lançados em contas de receita, estoque e CMV (a reclassificar)", lambda c: True)]


def disponivel(pasta) -> bool:
    linhas, _ = dre_modelo.ler(pasta)
    return not linhas.empty and not efd_contribuicoes.ler(pasta).empty


def montar(pasta, cfg: Configuracao | None = None) -> dict:
    from .resultado_completo import montar as montar_rc
    cfg = cfg or Configuracao()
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
    frac = cfg.gerais_num("aluguel_imoveis_proprios_frac", 0.5)
    ecd = cl.set_index("conta")["valor"]
    trat = cl.set_index("conta")["tratamento"]
    cred = calc.pivot_table(index="conta", columns="ano", values="cred_ibs_cbs", aggfunc="sum").fillna(0.0)
    ef = efd.groupby("cod_cta").agg(base=("bc_pis", "sum"), pis=("vl_pis", "sum"), cofins=("vl_cofins", "sum"))
    ef["cred"] = ef["pis"] + ef["cofins"]
    origem = efd.assign(o=efd["reg"] + " nat. " + efd["nat"]).groupby("cod_cta")["o"].agg(lambda s: ", ".join(sorted(set(s))))
    nome_efd = efd.drop_duplicates("cod_cta").set_index("cod_cta")["nome_cta"] if "nome_cta" in efd else pd.Series(dtype=str)
    from .dre_consolidada import contas_perdas, linha_operacao
    perdas = cl[contas_perdas(cl, linha_operacao(cl))].set_index("conta")["valor"]
    cbs_frac = {a: float(par.at[a, "cbs"] / (par.at[a, "cbs"] + par.at[a, "ibs"])) if (par.at[a, "cbs"] + par.at[a, "ibs"]) else 1.0 for a in par.index}

    # linhas do modelo → contas
    L = []
    for r in linhas.itertuples():
        reds = [x for x in (r.desp, r.prov, r.ver) if x]
        cs = [red_cons.get(x) or red_sis.get(("CONSINCO", x)) for x in reds]
        if r.rms:
            cs.append(red_sis.get(("RMS", r.rms)))
        cs = list(dict.fromkeys(c for c in cs if c))
        L.append(dict(desp=r.desp, prov=r.prov, ver=r.ver, rms=r.rms, descr=r.descricao, h=r.valor_cliente, contas=cs,
                      folha=bool(reds or r.rms), pct=bool(r.pct), sint=False))
    # conta repetida em mais de uma rubrica do modelo (ex.: reduzido do RMS usado em duas linhas): fica só na primeira
    vistas = set()
    for l in L:
        l["repetidas"] = [c for c in l["contas"] if c in vistas]
        l["contas"] = [c for c in l["contas"] if c not in vistas]
        vistas.update(l["contas"])
    # créditos da EFD em contas que não são rubricas: linhas próprias
    usadas = {c for l in L if l["folha"] for c in l["contas"]}
    fora = [c for c in ef.index if c not in usadas and abs(ef.at[c, "cred"]) > 0.005]
    for ancora, rot, filtro in SINTETICAS:
        cs = [c for c in fora if filtro(c) or (ancora == "ALUGUEIS E CONDOMINIOS" and "ALUGUE" in normaliza(nome_efd.get(c, "")))]
        cs = [c for c in cs if ancora != "ALUGUEIS E CONDOMINIOS" or "ALUGUE" in normaliza(nome_efd.get(c, ""))]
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
    filhos_de, casado = {}, set()
    for i, l in enumerate(L):
        if l["folha"] or l["pct"] or l["h"] is None or (isinstance(l["h"], float) and np.isnan(l["h"])):
            continue
        acum, fs = 0.0, []
        for j in range(i + 1, len(L)):
            if not L[j]["folha"] or L[j]["sint"]:
                continue
            acum += float(L[j]["h"] or 0); fs.append(j)
            if abs(acum - l["h"]) <= max(1.0, abs(l["h"]) * 1e-6):
                filhos_de[i] = fs; casado.add(i); break
        if i not in filhos_de:
            filhos_de[i] = [j for j in range(i) if L[j]["folha"]]
    for j, l in enumerate(L):
        if l["sint"]:
            for fs in filhos_de.values():
                if l["ancora"] in fs and j not in fs:
                    fs.append(j)
    # grupo de comentário de cada rubrica: o subtotal casado mais interno com texto
    grupo = {}
    for j, l in enumerate(L):
        if not l["folha"]:
            continue
        cands = sorted([i for i in casado if j in filhos_de[i]], key=lambda i: len(filhos_de[i]))
        k = next((ALIAS[normaliza(L[i]["descr"])] for i in cands if normaliza(L[i]["descr"]) in ALIAS), None)
        grupo[j] = k or ALIAS.get(normaliza(l["descr"]), "OUTRAS")

    def cred_ano(c, a):
        if c in perdas.index:
            tot = float(perdas.sum()) or 1.0
            return float(op["A"].at[a, "estorno_perdas_ibs_cbs"]) * float(perdas[c]) / tot
        return float(cred.at[c, a]) if c in cred.index else 0.0

    def valores(l):
        cs = l["contas"]
        v = dict(h=float(l["h"] or 0.0) if not l["pct"] else 0.0, ecd=float(sum(ecd.get(c, 0.0) for c in cs)),
                 base=float(sum(ef["base"].get(c, 0.0) for c in cs)), c25=float(sum(ef["cred"].get(c, 0.0) for c in cs)))
        v["dif"] = v["base"] - (-v["ecd"])
        for a in [2027] + ANOS_PLENOS:
            v[a] = float(sum(cred_ano(c, a) for c in cs))
        v["aluguel"] = any(trat.get(c) == "aluguel_imovel_pj" for c in cs)
        return v

    for l in L:
        if l["folha"]:
            l["v"] = valores(l)
    # energia: meses com base de crédito muito abaixo do padrão (contas da distribuidora fora da EFD?)
    en = efd[(efd["reg"] == "C500") | ((efd["nat"] == "04") & ~efd["nome_cta"].fillna("").str.upper().str.contains("DIESEL"))] \
        .groupby("mes")["bc_pis"].sum() if "nome_cta" in efd else pd.Series(dtype=float)
    ref = float(en.nlargest(4).mean()) if len(en) >= 6 else 0.0          # padrão = média dos 4 maiores meses
    meses_en = [m for m, v in en.items() if v < 0.6 * ref] if ref else []
    return dict(L=L, filhos=filhos_de, grupo=grupo, frac=frac, cbs_frac=cbs_frac, efd=efd, ef=ef, origem=origem, ecd=ecd, cl=cl,
                meses_energia=meses_en, energia_mes=en, trat=trat)


# ---------------------------------------------------------------------------------------------------------------- apresentação
def _mi(v):
    return f"{v / 1e6:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def gerar_pptx(M: dict, destino, cliente: str = "") -> dict:
    """Capa, resumo por grupo, um slide de comentário por grupo e, após o de ocupação, o da premissa de locação de imóveis."""
    from pptx.dml.color import RGBColor
    from pptx.util import Inches
    from .apresentacao import Deck, LIGHT, NAVY
    L, grupo, frac = M["L"], M["grupo"], M["frac"]
    d = Deck(f"{cliente} · Créditos sobre despesas: PIS/COFINS hoje × CBS/IBS na reforma · BMS Consultoria Tributária".strip(" ·"))
    d.capa(cliente, "EFD-Contribuições, ECD e simulação 2027–2033")
    for sh in d.prs.slides[0].shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("IBS/CBS por cClassTrib"):
            sh.text_frame.paragraphs[0].runs[0].text = "Créditos sobre despesas – comentários por grupo"
    chaves = [k for k in ORDEM if k in set(grupo.values())]
    n, slide_de = 3, {}
    for k in chaves:
        slide_de[k] = n; n += 1
        if k == LOCACAO:
            slide_de["_LOCACAO"] = n; n += 1
    folhas = lambda k: sorted([L[j] for j, kk in grupo.items() if kk == k], key=lambda l: -abs(l["v"]["ecd"]))
    soma = lambda ls, c: sum(l["v"][c] for l in ls)
    # resumo
    s = d.slide("Créditos sobre despesas", "Resumo por grupo – crédito de PIS/COFINS hoje (EFD) e de CBS/IBS na reforma",
                "R$ milhões. Despesa e base de crédito de 2025 pela ECD e pela EFD; 2027 = CBS + IBS de teste; 2033 = regime pleno.")
    lin = [[TEXTOS[k]["titulo"], _mi(soma(folhas(k), "ecd")), _mi(soma(folhas(k), "base")), _mi(soma(folhas(k), "c25")), _mi(soma(folhas(k), 2027)),
            _mi(soma(folhas(k), 2033)), str(slide_de[k])] for k in chaves]
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.158 * (len(lin) + 1), ["Grupo de contas", "Despesa 2025 (ECD)", "Base de crédito 2025 (EFD)",
                                                               "Cred 2025 (PIS/COFINS)", "Cred 2027 (CBS + IBS)", "Cred 2033 (CBS + IBS)", "Slide"],
                   lin, [4.4, 1.45, 1.45, 1.4, 1.4, 1.4, 0.6], size=8)
    for row in tb_.rows:
        row.height = Inches(0.158)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
    for k in chaves:
        t = TEXTOS[k]
        s = d.slide("Créditos sobre despesas", t["titulo"],
                    "Possibilidade de crédito hoje e na reforma e pontos de atenção na legislação. R$ milhões; base e crédito de 2025 pela EFD.")
        ls = folhas(k)
        mostra = [l for l in ls if max(abs(l["v"]["ecd"]), abs(l["v"]["base"]), abs(l["v"][2027])) >= 0.5e3][:13]
        resto = [l for l in ls if l not in mostra]
        lin = [[l["descr"][:30], _mi(l["v"]["ecd"]), _mi(l["v"]["base"]), _mi(l["v"]["c25"]), _mi(l["v"][2027]), _mi(l["v"][2033])] for l in mostra]
        if resto:
            lin.append([f"Demais rubricas ({len(resto)})"] + [_mi(soma(resto, c)) for c in ("ecd", "base", "c25", 2027, 2033)])
        lin.append(["Total do grupo"] + [_mi(soma(ls, c)) for c in ("ecd", "base", "c25", 2027, 2033)])
        tb_ = d.tabela(s, 0.6, 1.8, 6.0, 0.27 * (len(lin) + 1), ["Rubrica", "ECD 2025", "Base EFD", "Cred 2025", "Cred 2027", "Cred 2033"], lin,
                       [2.1, 0.8, 0.8, 0.75, 0.75, 0.8], size=8, destaque=lambda i, n_=len(lin): i == n_ - 1)
        for row in tb_.rows:
            row.height = Inches(0.27)
        aten = list(t["atencao"])
        if k == "UTILIDADES" and M["meses_energia"]:
            aten.insert(0, "Na EFD, base de crédito de energia abaixo do padrão em " + ", ".join(f"{m[4:]}/{m[:4]}" for m in M["meses_energia"])
                        + " – conferir as faturas da distribuidora (NF3e).")
        blocos = [("Hoje – PIS/COFINS", t["hoje"], LIGHT), ("Na reforma – CBS/IBS (LC 214/2025)", t["reforma"], LIGHT),
                  ("Pontos de atenção", aten, RGBColor(0xFD, 0xEB, 0xD0))]
        pesos = [max(1, sum(len(x) for x in b[1])) for b in blocos]
        alt = [max(1.0, 5.15 * p / sum(pesos)) for p in pesos]
        alt = [a * 5.15 / sum(alt) for a in alt]
        y = 1.8
        for (tit, itens, cor), h_ in zip(blocos, alt):
            d.box(s, 6.8, y, 5.9, h_ - 0.08, cor)
            d.tb(s, 6.9, y + 0.04, 5.7, h_ - 0.16, [[(tit, {"bold": True, "color": NAVY, "size": 11})]] + [[("• " + x, {})] for x in itens], size=9)
            y += h_
        if k == LOCACAO:
            _slide_locacao(d, M, [l for l in ls if l["v"]["aluguel"]])
    d.encerramento()
    Path(destino).parent.mkdir(parents=True, exist_ok=True)
    d.prs.save(str(destino))
    return slide_de


def _slide_locacao(d, M, ls):
    """Premissa de locação: parte dos imóveis já pertenceu à sociedade – hoje sem crédito de PIS/COFINS nessa parte; na reforma, crédito
    de CBS/IBS com e sem a mesma restrição."""
    from .apresentacao import LIGHT, NAVY, RED
    frac = M["frac"]; f_ = f"{frac:.0%}"
    s = d.slide("Créditos sobre despesas", f"Locação de imóveis – premissa de {f_} de imóveis que já pertenceram à sociedade",
                "R$ milhões. Crédito de 2025 pela EFD; CBS/IBS da simulação. Variação = crédito que deixaria de existir se a restrição valer na reforma.")
    soma = lambda c: sum(l["v"][c] for l in ls)
    lin = []
    for l in ls + [dict(descr="Total da locação", v={c: soma(c) for c in ("ecd", "base", "c25", 2027, 2033)})]:
        v = l["v"]
        lin.append([l["descr"][:30], _mi(v["ecd"]), _mi(v["base"]), _mi(v["c25"]), _mi(v["c25"] * frac), _mi(v[2027]), _mi(v[2027] * (1 - frac)),
                    _mi(-v[2027] * frac), _mi(v[2033]), _mi(v[2033] * (1 - frac)), _mi(-v[2033] * frac)])
    d.tabela(s, 0.6, 1.8, 12.1, 0.36 * (len(lin) + 1),
             ["Rubrica", "ECD 2025", "Base EFD", "Cred PIS/COFINS 2025", f"dos quais em imóveis próprios ({f_})", "CBS/IBS 2027 sem restrição",
              "com restrição", "Variação 2027", "CBS/IBS 2033 sem restrição", "com restrição", "Variação 2033"], lin,
             [2.3, 0.95, 0.95, 1.0, 1.1, 1.0, 0.95, 0.95, 1.0, 0.95, 0.95], size=8, destaque=lambda i: i == len(lin) - 1,
             cores=lambda i, j: RED if j in (7, 10) else None)
    y = 2.2 + 0.36 * (len(lin) + 1)
    d.box(s, 0.6, y, 12.1, 6.9 - y, LIGHT)
    d.tb(s, 0.75, y + 0.08, 11.8, 6.75 - y, [
        [("Premissa adotada: ", {"bold": True, "color": NAVY}),
         (f"{f_} do aluguel corresponde a imóveis que pertenceram à sociedade em algum momento (venda e locação de volta, imóveis de sócios "
          "ou empresas ligadas).", {})],
        [("Hoje (PIS/COFINS): ", {"bold": True, "color": NAVY}),
         ("o crédito sobre o aluguel de imóvel que já integrou o patrimônio da empresa é vedado (Lei 10.865/2004, art. 31, §3º). A coluna "
          f"“dos quais em imóveis próprios” mostra o crédito tomado na EFD que fica exposto a essa vedação.", {})],
        [("Na reforma (CBS/IBS): ", {"bold": True, "color": NAVY}),
         ("a LC 214/2025 dá crédito ao locatário (locação com redução de 70% – art. 261) e não reproduz expressamente essa vedação. Ainda não se "
          "sabe se haverá restrição equivalente: a simulação considera o crédito integral e as colunas “com restrição” e “variação” mostram o "
          f"efeito se {f_} do aluguel deixar de gerar crédito.", {})]], size=11)


# ---------------------------------------------------------------------------------------------------------------- Excel
def gerar_excel(M: dict, destino, slide_de: dict, arquivo_pptx: str = "") -> None:
    L, filhos, frac, cbs_frac = M["L"], M["filhos"], M["frac"], M["cbs_frac"]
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
    ws.write(1, 0, "Despesas negativas e créditos positivos. Diferença = base de crédito na EFD − despesa na ECD (a confirmar com o cliente). "
                   "2025 Ex. Cred = saldo da ECD sem o crédito de PIS/COFINS; ano + Cred = 2025 Ex. Cred + crédito de CBS/IBS do ano.", F["sub"])
    cab = ["Desp", "Prov", "Ver", "Conta (RMS)", "Descrição", "2025 – modelo do cliente", "Saldo ECD 2025", "Base de crédito EFD 2025",
           "Diferença (base EFD − despesa ECD)", "Cred 2025 (PIS/COFINS – EFD)", "2025 Ex. Cred", "Cred 2027 (CBS + IBS)", "2027 + Cred"]
    for a in ANOS_PLENOS:
        cab += [f"Cred CBS {a}", f"Cred IBS {a}", f"{a} + Cred"]
    cab += ["Contas contábeis", "Origem do crédito na EFD", "Comentários (slide do grupo)"]
    CJ = {c: j for j, c in enumerate(cab)}
    H0 = 3
    for j, c in enumerate(cab):
        ws.write(H0, j, c, F["hd2"] if 13 <= j < 13 + 3 * len(ANOS_PLENOS) else F["hd"])
    ws.set_row(H0, 45)
    # posição de cada linha (rubricas de locação ganham 1 linha de memória)
    lx, x = {}, H0 + 1
    for i, l in enumerate(L):
        lx[i] = x; x += 1
        if l["folha"] and l["v"]["aluguel"]:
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
        if l["h"] is not None and not (isinstance(l["h"], float) and np.isnan(l["h"])):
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
                ws.write_number(r, CJ[f"Cred CBS {a}"], v[a] * cbs_frac[a], fn)
                ws.write_number(r, CJ[f"Cred IBS {a}"], v[a] * (1 - cbs_frac[a]), fn)
            ws.write(r, CJ["Contas contábeis"], ", ".join(l["contas"]), F["com"])
            ws.write(r, CJ["Origem do crédito na EFD"], ", ".join(sorted({M["origem"].get(c_) for c_ in l["contas"] if M["origem"].get(c_)})), F["com"])
            k = M["grupo"].get(i, "OUTRAS")
            ref = f"Ver slide {slide_de.get(k, '')} – {TEXTOS[k]['titulo']}"
            if l["v"]["aluguel"]:
                ref += f"; premissa de locação: slide {slide_de.get('_LOCACAO', '')}"
            ws.write(r, CJ["Comentários (slide do grupo)"], ref + (f" ({arquivo_pptx})" if arquivo_pptx else ""), F["com"])
        else:
            fs = [lx[j] for j in filhos.get(i, [])]
            for col in num_cols:
                j = CJ[col]
                f_ = "=" + "+".join(rc_(rr, j) for rr in fs) if fs else "=0"
                ws.write_formula(r, j, f_ if len(f_) < 8000 else f"=SUM({rc_(min(fs), j)}:{rc_(max(fs), j)})", fn)
        ws.write_formula(r, CJ["2025 Ex. Cred"], f"={c('Saldo ECD 2025')}-{c('Cred 2025 (PIS/COFINS – EFD)')}", fn)
        ws.write_formula(r, CJ["2027 + Cred"], f"={c('2025 Ex. Cred')}+{c('Cred 2027 (CBS + IBS)')}", fn)
        for a in ANOS_PLENOS:
            ws.write_formula(r, CJ[f"{a} + Cred"], f"={c('2025 Ex. Cred')}+{c(f'Cred CBS {a}')}+{c(f'Cred IBS {a}')}", fn)
        if folha and l["v"]["aluguel"]:                 # memória da premissa de locação (não entra nos totais)
            v = l["v"]; rm = r + 1
            ws.write(rm, 4, f"        dos quais {frac:.0%} em imóveis que já pertenceram à sociedade (premissa – não somado)", F["memot"])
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
    ws.set_column(0, 3, 8); ws.set_column(4, 4, 44); ws.set_column(5, 12 + 3 * len(ANOS_PLENOS), 15)
    ws.set_column(13, 12 + 3 * len(ANOS_PLENOS), 15, None, {"level": 1})
    ws.set_column(CJ["Contas contábeis"], CJ["Origem do crédito na EFD"], 26); ws.set_column(CJ["Comentários (slide do grupo)"], CJ["Comentários (slide do grupo)"], 80)
    ws.freeze_panes(H0 + 1, 5)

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
    # notas
    wn = wb.add_worksheet("Notas")
    notas = ["Estrutura e 2025 do cliente: modelo de DRE do cliente. Reduzidos do Consinco (Desp, Prov, Ver) ligados à conta contábil pelo plano de "
             "contas do modelo; reduzido do RMS (Conta) pela planilha da DRE gerencial.",
             "Base e crédito de 2025: EFD-Contribuições (última retificadora de cada mês), pelo código da conta contábil (COD_CTA) dos registros F100, "
             "F120, F130, C500, A170, D100 e C170 de uso e consumo (sem as compras para revenda), com CST de crédito.",
             "Saldo da ECD: valor da conta no ano (I155). A diferença entre a base de crédito da EFD e a despesa da ECD é apresentada por conta para "
             "confirmação do cliente (timing de documentos, contas trocadas, partes sem crédito).",
             "Créditos da EFD em contas que não são rubricas de despesa (ativo, receita, estoque) estão em linhas próprias (em itálico).",
             f"Locação de imóveis: premissa de {frac:.0%} de imóveis que já pertenceram à sociedade – linha de memória abaixo de cada rubrica de aluguel "
             "e slide próprio com a variação do crédito de CBS/IBS com e sem a restrição.",
             "Crédito de 2027 a 2033: CBS e IBS sobre a despesa na simulação do módulo 2 (tratamento de cada conta pela LC 214/2025 com a LC 227/2026); "
             "divisão CBS × IBS pela proporção das alíquotas do ano. Perdas: estorno do crédito (negativo)."]
    for i, n_ in enumerate(notas):
        wn.write(i, 0, n_)
    wn.set_column(0, 0, 180)
    wb.close()


def gerar(pasta, destino_xlsx, destino_pptx=None, cfg: Configuracao | None = None, cliente: str = "") -> dict:
    M = montar(pasta, cfg)
    slide_de = gerar_pptx(M, destino_pptx, cliente) if destino_pptx else {}
    gerar_excel(M, destino_xlsx, slide_de, Path(destino_pptx).name if destino_pptx else "")
    fol = [l for l in M["L"] if l["folha"]]
    return dict(rubricas=len(fol), credito_2025=sum(l["v"]["c25"] for l in fol), base_2025=sum(l["v"]["base"] for l in fol),
                ecd_2025=sum(l["v"]["ecd"] for l in fol), credito_2027=sum(l["v"][2027] for l in fol), credito_2033=sum(l["v"][2033] for l in fol),
                credito_efd_total=float(M["ef"]["cred"].sum()))
