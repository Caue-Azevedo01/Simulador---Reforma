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

from . import dre_gerencial, dre_modelo, ecd_lancamentos, efd_contribuicoes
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
        cs = [red_cons.get(x) for x in reds]               # Consinco: só o plano de contas (sub-reduzido do cliente não puxa a conta inteira)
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
            base = next((k for k in range(i) if "|" in l["descr"] and L[k]["descr"].strip().lower() == l["descr"].split("|")[0].strip().lower()), None)
            # "EBITDA | ex-IFRS16" = o EBITDA de cima (as linhas de IFRS 16 já estão fora); senão, as folhas acima
            filhos_de[i] = list(filhos_de[base]) if base is not None and base in filhos_de else [j for j in range(i) if L[j]["folha"]]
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
        if l.get("sint"):                                   # linha só de crédito (contas de ativo, receita, CMV): sem o saldo da conta
            v["ecd"] = 0.0
        v["dif"] = v["base"] - (-v["ecd"])
        for a in [2027] + ANOS_PLENOS:
            v[a] = 0.0 if l.get("sint") else float(sum(cred_ano(c, a) for c in cs))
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
    # reduzido de cada conta (Consinco pelo plano do modelo; RMS pelo principal – o mais curto – da DRE gerencial)
    cod_conta = {}
    if len(red):
        for r in red.sort_values("reduzido", key=lambda x: x.str.len()).itertuples():
            cod_conta.setdefault(r.conta, str(r.reduzido))
    cod_conta.update({c: r_ for r_, c in red_cons.items()})
    topo = _topo(R, cl, cod_conta)
    return dict(L=L, filhos=filhos_de, grupo=grupo, frac=frac, cbs_frac=cbs_frac, efd=efd, ef=ef, origem=origem, ecd=ecd, cl=cl,
                meses_energia=meses_en, energia_mes=en, trat=trat, casado=casado, topo=topo, cod_conta=cod_conta,
                comp=ecd_lancamentos.ler(pasta), cfg=cfg)


ANOS_DRE = [2025, 2027] + ANOS_PLENOS


def _topo(R: dict, cl: pd.DataFrame, cod_conta: dict) -> list[dict]:
    """Topo da DRE gerencial (de Vendas Brutas à Margem Comercial), conta a conta pelo reduzido: receita e cancelamentos × variação da
    receita do módulo 1, tributos sobre vendas por tributo (módulo 1), CMV × variação do custo e bonificações; crédito das compras de
    mercadorias no CMV (PIS/COFINS em 2025, CBS + IBS a partir de 2027)."""
    from .dre_consolidada import contas_perdas, linha_operacao
    op, m1 = R["op"], R["m1"]
    A, fat, ap = op["A"], op["fatores"], op["apuracao"]
    lo = linha_operacao(cl)
    perd = contas_perdas(cl, lo)
    bon = (lo == "cmv") & (cl["ger_grupo"].eq("Bonificações") if "ger_grupo" in cl else cl["descricao"].map(normaliza).str.contains("BONIFIC"))
    ser = lambda v: {a: float(v[a]) for a in ANOS_DRE}
    zero = {a: 0.0 for a in ANOS_DRE}
    linhas = []

    def folhas(mask, fator):
        out = []
        for r in cl[mask].sort_values("valor", key=abs, ascending=False).itertuples():
            if abs(r.valor) < 1:
                continue
            out.append(dict(cod=cod_conta.get(r.conta, ""), rot=str(r.descricao).title(), folha=True,
                            val={a: float(r.valor) * float(fat.at[a, fator]) for a in ANOS_DRE}, cr=dict(zero)))
        return out

    def sub(rot, filhos, cod=""):
        val = {a: sum(f["val"][a] for f in filhos) for a in ANOS_DRE}
        cr = {a: sum(f["cr"][a] for f in filhos) for a in ANOS_DRE}
        return dict(cod=cod, rot=rot, folha=False, val=val, cr=cr)

    rec = folhas(lo == "receita", "f_rb"); dev = folhas(lo == "devolucao", "f_rb")
    s_rec = sub("Receita com Venda", rec); s_dev = sub("Descontos e Vendas Canceladas", dev)
    vb = sub("Vendas Brutas", [s_rec, s_dev])
    trib = cl[lo == "tributo"]
    cods = lambda pal: " ".join(sorted({cod_conta.get(c, "") for c, d in zip(trib["conta"], trib["descricao"].map(normaliza)) if pal in d} - {""}))[:24]
    imp = [dict(cod=cods("ICMS"), rot="ICMS s/ Vendas", folha=True, val=ser(A["icms"]), cr=dict(zero)),
           dict(cod=cods("PIS") or cods("COFINS"), rot="PIS/COFINS s/ Vendas", folha=True, val=ser(A["pis_cofins"]), cr=dict(zero))]
    if float(A["ipi"].abs().sum()) > 0.5:
        imp.append(dict(cod="", rot="IPI s/ Vendas", folha=True, val=ser(A["ipi"]), cr=dict(zero)))
    imp += [dict(cod="", rot="CBS s/ Vendas", folha=True, val=ser(A["cbs"]), cr=dict(zero)),
            dict(cod="", rot="IBS s/ Vendas", folha=True, val=ser(A["ibs"]), cr=dict(zero))]
    s_imp = sub("Impostos sobre vendas", imp)
    rl = sub("Receita Líquida", [vb, s_imp])
    cmv = folhas((lo == "cmv") & ~perd & ~bon, "f_cmv")
    # crédito das compras de mercadorias (escala contábil): PIS/COFINS hoje; CBS + IBS na reforma – rateado pelas contas do CMV
    esc = float(op["esc_cred"])
    cred_compras = {a: (float(m1.at[a, "pis_cofins_credito"]) * esc if a == ANOS_DRE[0] else float(ap.at[a, "cred_ibs_cbs_compras"]))
                    for a in ANOS_DRE}
    tot_cmv = sum(f["val"][ANOS_DRE[0]] for f in cmv) or 1.0
    for f in cmv:
        f["cr"] = {a: cred_compras[a] * f["val"][ANOS_DRE[0]] / tot_cmv for a in ANOS_DRE}
    s_cmv = sub("Custo das Mercadorias Vendidas", cmv)
    mpdv = sub("Margem de PDV", [rl, s_cmv])
    bonf = folhas(bon, "f_cmv")
    s_bon = sub("Recomposição da Margem e Outras Receitas Comerciais (bonificações)", bonf)
    mc = sub("Margem Comercial", [mpdv, s_bon])
    for x in [vb, s_rec] + rec + [s_dev] + dev + [s_imp] + imp + [rl, s_cmv] + cmv + [mpdv, s_bon] + bonf + [mc]:
        linhas.append(x)
    return linhas


# ---------------------------------------------------------------------------------------------------------------- apresentação
def _mi(v):
    return f"{v / 1e6:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _linhas_dre(M: dict) -> list[dict]:
    """DRE completa (mesclada): topo da DRE gerencial (Vendas Brutas → Margem Comercial) + modelo do cliente (quebras, despesas…).
    Cada linha: cod (reduzido), rot, folha, val {ano} e cr {ano}. Rubricas do modelo: 2025 = saldo da ECD e crédito de PIS/COFINS (EFD);
    anos seguintes = despesa sem o crédito de hoje + crédito de CBS/IBS. Totais sem subtotal casado (Lucro Bruto, EBITDA, Lucro) = Margem
    Comercial + rubricas acima."""
    L, filhos, casado = M["L"], M["filhos"], M["casado"]
    topo = M["topo"]
    mc = next(x for x in topo if x["rot"] == "Margem Comercial")
    out = [dict(x) for x in topo]
    ANOS = ANOS_DRE

    def vals(l):
        v = l["v"]
        val = {ANOS[0]: v["ecd"]}; cr = {ANOS[0]: v["c25"]}
        for a in ANOS[1:]:
            val[a] = v["ecd"] - v["c25"] + v[a]; cr[a] = v[a]
        return val, cr

    vc = {}
    for i, l in enumerate(L):
        if l["folha"]:
            vc[i] = vals(l)
    for i, l in enumerate(L):
        if l["pct"]:
            continue
        if l["folha"]:
            val, cr = vc[i]
        else:
            fs = filhos.get(i, [])
            val = {a: sum(vc[j][0][a] for j in fs) for a in ANOS}
            cr = {a: sum(vc[j][1][a] for j in fs) for a in ANOS}
            if i not in casado:                       # total da DRE: parte da margem comercial do topo
                val = {a: val[a] + mc["val"][a] for a in ANOS}
                cr = {a: cr[a] + mc["cr"][a] for a in ANOS}
        if max(abs(x) for x in list(val.values()) + list(cr.values())) < 500:
            continue
        cod = l["desp"] or l["rms"]
        if l["desp"] and l["rms"]:
            cod = f"{l['desp']} · {l['rms']}"
        out.append(dict(cod=cod or "", rot=l["descr"], folha=l["folha"], val=val, cr=cr, idx=i))
    return out


def _mil(v):
    return f"{v / 1e3:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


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
    """Capa, resumo por grupo, DRE completa (slide 3 em diante), e por grupo: o slide de comentário, o da premissa de locação (após o de
    ocupação) e um slide de detalhamento por rubrica (o que tem dentro pelos lançamentos da ECD, contas, crédito hoje e na reforma).
    Navegação: cada rubrica da DRE leva ao seu detalhamento (e cada subtotal de grupo ao slide do grupo); cada slide tem o botão de volta
    para a página da DRE onde a rubrica está."""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    from .apresentacao import GOLD, Deck, LIGHT, NAVY
    L, grupo, frac = M["L"], M["grupo"], M["frac"]
    d = Deck(f"{cliente} · Créditos sobre despesas: PIS/COFINS hoje × CBS/IBS na reforma · BMS Consultoria Tributária".strip(" ·"))
    d.capa(cliente, "EFD-Contribuições, ECD e simulação 2027–2033")
    for sh in d.prs.slides[0].shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("IBS/CBS por cClassTrib"):
            sh.text_frame.paragraphs[0].runs[0].text = "Créditos sobre despesas – comentários por grupo e detalhamento por rubrica"
    _cor_hiperlink(d.prs)
    chaves = [k for k in ORDEM if k in set(grupo.values())]
    dre = _linhas_dre(M)
    POR_PAG = 26
    pags = [dre[i:i + POR_PAG] for i in range(0, len(dre), POR_PAG)]
    pag_de = {r["idx"]: k for k, pg in enumerate(pags) for r in pg if r.get("idx") is not None}     # índice da página da DRE
    na_dre = {r["idx"]: r for r in dre if r.get("idx") is not None and r["folha"]}
    det = {k: sorted([i for i in na_dre if grupo.get(i) == k],
                     key=lambda i: -max(abs(L[i]["v"]["ecd"]), abs(L[i]["v"]["c25"]), abs(L[i]["v"][2033]))) for k in chaves}
    n, slide_de = 3 + len(pags), {"_DRE": 3}
    for k in chaves:
        slide_de[k] = n; n += 1
        if k == LOCACAO:
            slide_de["_LOCACAO"] = n; n += 1
        for i in det[k]:
            slide_de[("R", i)] = n; n += 1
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

    # resumo
    s = d.slide("Créditos sobre despesas", "Resumo por grupo – crédito de PIS/COFINS hoje (EFD) e de CBS/IBS na reforma",
                "R$ milhões. Despesa e base de crédito de 2025 pela ECD e pela EFD; 2027 = CBS + IBS de teste; 2033 = regime pleno. Clique no grupo para abrir.")
    lin = [[TEXTOS[k]["titulo"], _mi(soma(folhas(k), "ecd")), _mi(soma(folhas(k), "base")), _mi(soma(folhas(k), "c25")), _mi(soma(folhas(k), 2027)),
            _mi(soma(folhas(k), 2033)), str(slide_de[k])] for k in chaves]
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.158 * (len(lin) + 1), ["Grupo de contas", "Despesa 2025 (ECD)", "Base de crédito 2025 (EFD)",
                                                               "Cred 2025 (PIS/COFINS)", "Cred 2027 (CBS + IBS)", "Cred 2033 (CBS + IBS)", "Slide"],
                   lin, [4.4, 1.45, 1.45, 1.4, 1.4, 1.4, 0.6], size=8)
    for r_, row in enumerate(tb_.rows):
        row.height = Inches(0.158)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
        if r_:
            liga_celula(s, row.cells[0], chaves[r_ - 1])
    botao(s, 10.95, 1.8, "Ver a DRE ▸", ("_PAG", 0))
    # DRE montada, completa
    cab = ["Reduzido", "Rubrica", "2025", "Cred 2025 PIS/COFINS"]
    for a in (2027, 2029, 2031, 2033):
        cab += [str(a), f"Cred {a} CBS/IBS"]
    cod_ = lambda c: (c if len(c) <= 13 else c[:12] + "…") or " "      # célula vazia herdaria a fonte padrão (linha alta)
    for k_, pg in enumerate(pags, 1):
        s = d.slide("DRE com créditos", f"DRE com os créditos – 2025 (PIS/COFINS) e 2027 a 2033 (CBS/IBS) ({k_}/{len(pags)})",
                    "R$ milhões. 2025 pela ECD e EFD; anos seguintes pela simulação (módulos 1 e 2). Clique na rubrica para ver o detalhamento.")
        obj[("_PAG", k_ - 1)] = s
        lin = [[cod_(r["cod"]), r["rot"][:44]] + [x for a in (2025, 2027, 2029, 2031, 2033) for x in (_mi(r["val"][a]), _mi(r["cr"][a]))]
               for r in pg]
        tb_ = d.tabela(s, 0.6, 1.7, 12.1, 0.185 * (len(lin) + 1), cab, lin, [0.95, 3.05] + [0.81] * 10, size=7,
                       destaque=lambda i, pg=pg: not pg[i]["folha"])
        for k_r, row in enumerate(tb_.rows):
            row.height = Inches(0.185)
            for k_c, c_ in enumerate(row.cells):
                c_.margin_top = c_.margin_bottom = Inches(0.0)
                if k_c in (0, 1) and k_r:
                    for p_ in c_.text_frame.paragraphs:
                        p_.alignment = PP_ALIGN.LEFT
            if not k_r:
                continue
            r = pg[k_r - 1]; i = r.get("idx")
            if r["folha"]:
                row.cells[1].margin_left = Inches(0.25)
            if i is None:
                continue
            if r["folha"] and ("R", i) in slide_de:
                liga_celula(s, row.cells[1], ("R", i))
            elif not r["folha"] and i in M["casado"]:
                ks = {grupo.get(j) for j in M["filhos"].get(i, []) if grupo.get(j) in chaves}
                if len(ks) == 1:
                    liga_celula(s, row.cells[1], ks.pop())
        if k_ > 1:
            botao(s, 9.1, 1.75, "◂ Página anterior", ("_PAG", k_ - 2))
        botao(s, 10.95, 1.8, "Resumo por grupo", "_RESUMO")
    obj["_RESUMO"] = d.prs.slides[1]
    # grupos e rubricas
    comp = M.get("comp", pd.DataFrame())
    for k in chaves:
        t = TEXTOS[k]
        s = d.slide("Créditos sobre despesas", t["titulo"],
                    "Possibilidade de crédito hoje e na reforma e pontos de atenção na legislação. R$ milhões; base e crédito de 2025 pela EFD.")
        obj[k] = s
        ids = idx_grupo(k); ls = [L[j] for j in ids]
        mostra = [j for j in ids if max(abs(L[j]["v"]["ecd"]), abs(L[j]["v"]["base"]), abs(L[j]["v"][2027])) >= 0.5e3][:13]
        resto = [L[j] for j in ids if j not in mostra]
        lin = [[L[j]["descr"][:30], _mi(L[j]["v"]["ecd"]), _mi(L[j]["v"]["base"]), _mi(L[j]["v"]["c25"]), _mi(L[j]["v"][2027]), _mi(L[j]["v"][2033])]
               for j in mostra]
        if resto:
            lin.append([f"Demais rubricas ({len(resto)})"] + [_mi(soma(resto, c)) for c in ("ecd", "base", "c25", 2027, 2033)])
        lin.append(["Total do grupo"] + [_mi(soma(ls, c)) for c in ("ecd", "base", "c25", 2027, 2033)])
        tb_ = d.tabela(s, 0.6, 1.8, 6.0, 0.27 * (len(lin) + 1), ["Rubrica", "ECD 2025", "Base EFD", "Cred 2025", "Cred 2027", "Cred 2033"], lin,
                       [2.1, 0.8, 0.8, 0.75, 0.75, 0.8], size=8, destaque=lambda i, n_=len(lin): i == n_ - 1)
        for r_, row in enumerate(tb_.rows):
            row.height = Inches(0.27)
            if 0 < r_ <= len(mostra) and ("R", mostra[r_ - 1]) in slide_de:
                liga_celula(s, row.cells[0], ("R", mostra[r_ - 1]))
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
        pg0 = min((pag_de[i] for i in det[k] if i in pag_de), default=0)
        botao(s, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pg0))
        botao(s, 10.95, 1.8, "Resumo por grupo", "_RESUMO")
        if k == LOCACAO:
            s_l = _slide_locacao(d, M, [l for l in ls if l["v"]["aluguel"]])
            botao(s_l, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pg0))
            botao(s_l, 10.95, 1.8, "Grupo ▸", k)
            obj["_LOCACAO"] = s_l
        for i in det[k]:
            s_r = _slide_rubrica(d, M, i, na_dre[i], k, comp, slide_de)
            obj[("R", i)] = s_r
            botao(s_r, 9.1, 1.75, "◂ Voltar à DRE", ("_PAG", pag_de.get(i, 0)))
            botao(s_r, 10.95, 1.8, "Grupo ▸", k)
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


def _slide_rubrica(d, M, i, r, k, comp, slide_de):
    """Detalhamento de uma rubrica: valores por ano, contas contábeis (ECD × EFD), o que tem dentro (lançamentos da ECD) e o crédito
    hoje e na reforma (tratamento do módulo 2)."""
    from pptx.util import Inches
    from .apresentacao import LIGHT, NAVY
    L = M["L"]; l = L[i]; v = l["v"]
    cod = l["desp"] or l["rms"]
    if l["desp"] and l["rms"]:
        cod = f"{l['desp']} · {l['rms']}"
    tit = (f"{cod} – " if cod else "") + l["descr"]
    s = d.slide("Detalhamento da rubrica", tit[:64],
                f"{TEXTOS[k]['titulo']}. R$ milhões; 2025 pela ECD e EFD, anos seguintes pela simulação (módulos 1 e 2).")
    cab = ["Valores da rubrica", "2025", "Cred 2025 PIS/COFINS"]
    for a in (2027, 2029, 2031, 2033):
        cab += [str(a), f"Cred {a} CBS/IBS"]
    lin = [["Despesa e crédito"] + [x for a in (2025, 2027, 2029, 2031, 2033) for x in (_mi(r["val"][a]), _mi(r["cr"][a]))]]
    tb_ = d.tabela(s, 0.6, 1.8, 12.1, 0.5, cab, lin, [1.7] + [1.04] * 10, size=9)
    tb_.rows[0].height = Inches(0.3); tb_.rows[1].height = Inches(0.22)
    # contas contábeis
    cl = M["cl"].drop_duplicates("conta").set_index("conta")
    ef, origem = M["ef"], M["origem"]
    nome_efd = M["efd"].drop_duplicates("cod_cta").set_index("cod_cta")["nome_cta"] if "nome_cta" in M["efd"] else {}
    cts = sorted(l["contas"], key=lambda c: -abs(float(M["ecd"].get(c, 0.0)) if not isinstance(M["ecd"].get(c, 0.0), pd.Series) else 0.0))
    linc = []
    for c in cts[:7]:
        e_ = M["ecd"].get(c, 0.0); e_ = float(e_.sum() if isinstance(e_, pd.Series) else e_)
        b_ = float(ef.at[c, "base"]) if c in ef.index else 0.0
        cr_ = float(ef.at[c, "cred"]) if c in ef.index else 0.0
        ds = str(cl.at[c, "descricao"]) if c in cl.index else str(nome_efd.get(c, ""))
        linc.append([c, ds[:26], _mi(e_), _mi(b_), _mi(cr_), str(origem.get(c, "") or "—")[:20]])
    if len(cts) > 7:
        linc.append([f"+ {len(cts) - 7} contas", "", "", "", "", ""])
    d.tb(s, 0.6, 2.42, 6.4, 0.3, [[("Contas contábeis da rubrica", {"bold": True, "color": NAVY, "size": 11})]], size=11)
    hc = 0.24
    tc = d.tabela(s, 0.6, 2.72, 6.4, hc * (len(linc) + 1), ["Conta", "Descrição", "ECD 2025", "Base EFD", "Cred EFD", "Origem na EFD"], linc,
                  [1.05, 1.9, 0.8, 0.8, 0.7, 1.15], size=8)
    from pptx.enum.text import PP_ALIGN
    for row in tc.rows:
        row.height = Inches(hc)
        for j_, c_ in enumerate(row.cells):
            c_.margin_top = c_.margin_bottom = Inches(0.0)
            if j_ in (1, 5):
                c_.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    # crédito hoje e na reforma
    from .despesas import tratamentos
    if "_trat_tab" not in M:
        M["_trat_tab"] = tratamentos(M.get("cfg"))
    tt = M["_trat_tab"]
    trs = [t_ for t_ in dict.fromkeys(str(M["trat"].get(c, "")) for c in l["contas"]) if t_ and t_ in tt.index]
    y = 2.72 + hc * (len(linc) + 1) + 0.15
    ecd_ = v["ecd"]
    p25 = f" ({abs(v['c25'] / v['base']):.2%} da base)".replace(".", ",") if v["base"] else ""
    itens = []
    if v["c25"]:
        itens.append(("Hoje: ", f"crédito de PIS/COFINS na EFD de R$ {_mi(v['c25'])} mi sobre base de R$ {_mi(v['base'])} mi{p25}; "
                                f"diferença base EFD × despesa ECD de R$ {_mi(v['base'] + ecd_)} mi."))
    else:
        itens.append(("Hoje: ", "sem crédito de PIS/COFINS na EFD para as contas da rubrica."))
    pc = f" ({abs(v[2033] / ecd_):.1%} da despesa)".replace(".", ",") if ecd_ else ""
    itens.append(("Na reforma: ", f"crédito de CBS/IBS de R$ {_mi(v[2027])} mi em 2027 (teste) e R$ {_mi(v[2033])} mi em 2033{pc}."))
    for t_ in trs[:2]:
        itens.append(("Tratamento: ", f"{tt.at[t_, 'descricao']} ({tt.at[t_, 'base_legal']})."))
    if v["aluguel"]:
        itens.append(("Locação: ", f"premissa de {M['frac']:.0%} em imóveis que já pertenceram à sociedade – ver slide {slide_de.get('_LOCACAO', '')}."))
    d.box(s, 0.6, y, 6.4, 6.9 - y, LIGHT)
    d.tb(s, 0.72, y + 0.06, 6.15, 6.8 - y, [[("Crédito hoje e na reforma", {"bold": True, "color": NAVY, "size": 11})]]
         + [[(a, {"bold": True, "color": NAVY}), (b, {})] for a, b in itens], size=9)
    # o que tem dentro
    d.tb(s, 7.2, 2.42, 5.5, 0.3, [[("O que tem dentro – lançamentos da ECD 2025", {"bold": True, "color": NAVY, "size": 11})]], size=11)
    cp = comp[comp["conta"].isin(l["contas"])] if len(comp) else pd.DataFrame()
    if cp.empty:
        d.tb(s, 7.2, 2.8, 5.5, 1.0, "Sem lançamentos de resultado na ECD para as contas da rubrica (crédito em conta patrimonial ou ECD não "
                                    "importada em Complementos).", size=9)
        return s
    g = cp.groupby("chave", as_index=False).agg(valor=("valor", "sum"), n=("n", "sum"))
    g["valor"] = -g["valor"]                                                   # sinal da DRE (despesa negativa)
    tot = float(g["valor"].sum())
    g = g.assign(a=g["valor"].abs()).sort_values("a", ascending=False)
    top = g[g["chave"] != "(demais lançamentos)"].head(12)
    dem = g[~g.index.isin(top.index)]
    pct = lambda x: f"{x / tot:.0%}" if tot else ""
    lin = [[str(x.chave)[:46], _mil(x.valor), pct(x.valor), f"{int(x.n):,}".replace(",", ".")] for x in top.itertuples()]
    if len(dem):
        lin.append([f"Demais ({len(dem)} históricos)", _mil(dem["valor"].sum()), pct(dem["valor"].sum()), f"{int(dem['n'].sum()):,}".replace(",", ".")])
    lin.append(["Total dos lançamentos", _mil(tot), "100%" if tot else "", f"{int(g['n'].sum()):,}".replace(",", ".")])
    hr = 0.235
    tr = d.tabela(s, 7.2, 2.72, 5.5, hr * (len(lin) + 1), ["Fornecedor / histórico", "R$ mil", "%", "Lanç."], lin, [3.65, 0.8, 0.5, 0.55], size=8,
                  destaque=lambda i_, n_=len(lin): i_ == n_ - 1)
    for row in tr.rows:
        row.height = Inches(hr)
        for c_ in row.cells:
            c_.margin_top = c_.margin_bottom = Inches(0.0)
    d.tb(s, 7.2, 2.78 + hr * (len(lin) + 1), 5.5, 0.4,
         "Histórico resumido do lançamento: jan–mar (RMS) traz o fornecedor; abr–dez (Consinco) traz a natureza do gasto. Sem os lançamentos de "
         "encerramento do exercício.", size=7, italic=True)
    return s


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
    return s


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
        for a in ANOS_PLENOS:
            ws.write_number(x, CJ[f"Cred CBS {a}"], t["cr"][a] * cbs_frac[a], fn)
            ws.write_number(x, CJ[f"Cred IBS {a}"], t["cr"][a] * (1 - cbs_frac[a]), fn)
            ws.write_number(x, CJ[f"{a} + Cred"], t["val"][a], fn)
        ws.write(x, CJ["Comentários (slide do grupo)"], "Topo da DRE gerencial: 2025 pela ECD (contas da DRE gerencial) e anos seguintes pela simulação "
                 "(módulo 1: receita, tributos sobre vendas, CMV e crédito das compras de mercadorias)", F["com"])
        if t["rot"] == "Margem Comercial":
            x_mc = x
        x += 1
    # posição de cada linha do modelo (rubricas de locação ganham 1 linha de memória)
    lx = {}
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
            ref = (f"Ver slide {slide_de[('R', i)]} (detalhamento da rubrica) e {slide_de.get(k, '')} – {TEXTOS[k]['titulo']}" if ('R', i) in slide_de
                   else f"Ver slide {slide_de.get(k, '')} – {TEXTOS[k]['titulo']}")
            if l["v"]["aluguel"]:
                ref += f"; premissa de locação: slide {slide_de.get('_LOCACAO', '')}"
            ws.write(r, CJ["Comentários (slide do grupo)"], ref + (f" ({arquivo_pptx})" if arquivo_pptx else ""), F["com"])
        else:                                           # subtotal: soma das folhas; total sem subtotal casado (Lucro Bruto, EBITDA, Lucro) + Margem Comercial
            fs = [lx[j] for j in filhos.get(i, [])]
            for col in num_cols + ["2025 Ex. Cred", "2027 + Cred"] + [f"{a} + Cred" for a in ANOS_PLENOS]:
                j = CJ[col]
                f_ = "=" + "+".join(rc_(rr, j) for rr in fs) if fs else "=0"
                f_ = f_ if len(f_) < 8000 else f"=SUM({rc_(min(fs), j)}:{rc_(max(fs), j)})"
                if i not in M["casado"] and col not in ("Base de crédito EFD 2025", "Diferença (base EFD − despesa ECD)"):
                    f_ += f"+{rc_(x_mc, j)}"
                ws.write_formula(r, j, f_, fn)
        if folha:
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
