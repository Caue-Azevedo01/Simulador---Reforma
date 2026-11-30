"""Módulo 2 – tributos sobre o consumo no balanço: tributos a recuperar (ativo) e a recolher (passivo), posição atual (ECD) e projeção.

Posição atual: saldo final do último mês da ECD (I155) das contas analíticas de ICMS, PIS/COFINS, ISS (ativo e passivo). Retenções,
IRPJ/CSLL, INSS, parcelamentos e depósitos judiciais ficam fora (não são apuração do tributo sobre o consumo).

Projeção (premissa): cada saldo acompanha o fluxo do próprio tributo no ano (escala contábil do módulo 2):
  ICMS a recuperar (inclui antecipação parcial e CIAP)  × crédito de ICMS do ano ÷ crédito de 2025; o que existir no fim de 2032
                                                        vira saldo credor de ICMS a compensar com o IBS (EC 132/2023, até 240 meses);
  PIS/COFINS a recuperar                                 compensado com a CBS a recolher de 2027; o restante, ressarcimento;
  CBS/IBS a recuperar                                    só quando os créditos superam os débitos: 2 meses do saldo credor
                                                        (ressarcimento em até 60 dias);
  ICMS, PIS/COFINS e ISS a recolher                      × tributo líquido do ano ÷ o de 2025 (ISS × fator do ISS);
  CBS/IBS a recolher                                     1 mês do tributo líquido do ano (apuração mensal).
"""
from __future__ import annotations

import warnings
from pathlib import Path

import numpy as np
import pandas as pd

from . import banco
from .despesas import normaliza

CLASSES = [  # (lado, tributo, regex na descrição normalizada)
    ("Ativo", "ICMS a recuperar (inclui antecipação parcial e CIAP)", r"ICMS|CIAP"),
    ("Ativo", "PIS/COFINS a recuperar", r"\bPIS\b|COFINS"),
    ("Passivo", "ICMS a recolher (inclui ST e antecipação parcial)", r"ICMS|ANTECIPACAO PARCIAL"),
    ("Passivo", "PIS/COFINS a recolher", r"^(?:PIS|COFINS)\b"),
    ("Passivo", "ISS a recolher", r"\bISS\b"),
]
FORA = r"RET\.|RETID|PARCELAMENTO|DEPOSITO|IRPJ|^CSLL|INSS|IRRF|FGTS|FUNRURAL|IPTU|SUBVENC"


def contas_ecd(pasta: Path | str) -> pd.DataFrame:
    """Contas de tributos sobre o consumo no ativo e no passivo, com o saldo do último mês da ECD (positivo = saldo da natureza)."""
    from .documentos import _ler_planilha, conectar
    con = conectar(pasta)
    try:
        arq = con.execute("SELECT arquivo FROM contabil_mensal LIMIT 1").fetchone() if banco.existe(con, "contabil_mensal") else None
    finally:
        con.close()
    if not arq or not arq[0]:
        return pd.DataFrame()
    if not Path(arq[0]).exists():                 # o balancete foi importado de um caminho que não existe mais
        warnings.warn(f"tributos no balanço: o balancete da ECD importado ({arq[0]}) não foi encontrado – importe-o de novo para "
                      "ver a posição dos tributos a recuperar e a recolher", stacklevel=2)
        return pd.DataFrame()
    df = _ler_planilha(arq[0])
    col = {c: normaliza(c) for c in df.columns}
    pega = lambda *ps: next((c for c, u in col.items() if all(p in u for p in ps)), None)
    c_per, c_desc = pega("PER") or pega("DATA"), pega("DESC")
    c_conta = next((c for c, u in col.items() if "CONTA" in u and not any(x in u for x in ("DESC", "NAT", "TIPO", "NIVEL"))), None)
    c_nat, c_tipo, c_sf, c_dc = pega("NATUREZA"), pega("TIPO"), pega("SALDO", "FINAL"), pega("D/C", "FINAL")
    if not all((c_per, c_conta, c_desc, c_nat, c_tipo, c_sf)):
        warnings.warn("tributos no balanço: o balancete da ECD não tem as colunas de período, conta, descrição, natureza, tipo e saldo "
                      "final", stacklevel=2)
        return pd.DataFrame()
    from .leitura import numero
    b = pd.DataFrame({"periodo": pd.to_datetime(df[c_per], errors="coerce", dayfirst=True), "conta": df[c_conta].astype(str),
                      "descricao": df[c_desc].astype(str).str.strip(), "natureza": df[c_nat].astype(str).str.strip().str.replace(r"\.0$", "", regex=True).str.zfill(2).str[:2],
                      "tipo": df[c_tipo].astype(str).str.strip().str[:1].str.upper(),
                      "saldo": numero(df[c_sf]),                        # texto no formato brasileiro (1.234,56) também
                      "dc": df[c_dc].astype(str).str.strip().str[:1].str.upper() if c_dc else "D"})
    b = b[b["natureza"].isin(["01", "02"]) & (b["tipo"] == "A") & b["periodo"].notna()]
    b = b[b["periodo"] == b["periodo"].max()]
    d = b["descricao"].map(normaliza)
    b = b[~d.str.contains(FORA, regex=True)]
    d = b["descricao"].map(normaliza)
    lado = np.where(b["natureza"] == "01", "Ativo", "Passivo")
    trib = pd.Series("", index=b.index, dtype=object)
    for ld, nome, rx in CLASSES:
        m = (lado == ld) & d.str.contains(rx, regex=True) & (trib == "")
        trib[m] = nome
    b = b.assign(lado=lado, tributo=trib)
    b = b[b["tributo"] != ""]
    sinal = np.where(b["lado"] == "Ativo", np.where(b["dc"] == "C", -1, 1), np.where(b["dc"] == "D", -1, 1))
    b["valor"] = b["saldo"] * sinal
    return b[["periodo", "conta", "descricao", "lado", "tributo", "valor"]].reset_index(drop=True)


def projetar(contas: pd.DataFrame, R: dict, cfg=None) -> pd.DataFrame:
    """Saldo por tributo: posição atual (ECD) e por ano (receita bruta estática). Linhas: lado, tributo; colunas: atual, A_<ano>, B_<ano>."""
    from .config import Configuracao
    cfg = cfg or Configuracao()
    if contas is None or contas.empty:
        return pd.DataFrame()
    anos = R["anos"]; a0 = anos[0]
    m1 = R["m1"]; op = R["op"]
    esc = op["esc_deb"]
    par = cfg.parametros_anos().set_index("ano").reindex(anos)
    atual = contas.groupby(["lado", "tributo"])["valor"].sum()
    g = lambda lado, nome: float(atual.get((lado, nome), 0.0))
    icms_at, pc_at = g("Ativo", CLASSES[0][1]), g("Ativo", CLASSES[1][1])
    icms_ps, pc_ps, iss_ps = g("Passivo", CLASSES[2][1]), g("Passivo", CLASSES[3][1]), g("Passivo", CLASSES[4][1])
    linhas = []
    for c in ("A",):
        ap = R[c]["apuracao"]
        icms_cred = m1["icms_credito"] * esc
        icms_liq = m1["icms_debito"] * esc - icms_cred
        pc_liq = m1["pis_cofins_debito"] * esc - m1["pis_cofins_credito"] * esc
        r = lambda s, base: (s / base if base else s * 0.0)
        out = {}
        # ICMS a recuperar: acompanha o crédito; saldo de 2032 vira crédito a compensar com IBS
        icms_r = icms_at * r(icms_cred, icms_cred[a0])
        ult = [a for a in anos if par.at[a, "fator_icms"] > 0]
        saldo_ibs = pd.Series(0.0, index=anos)
        if ult and ult[-1] != anos[-1]:
            for a in anos:
                if par.at[a, "fator_icms"] == 0:
                    saldo_ibs[a] = float(icms_r[ult[-1]]) * max(0.0, 1 - 12 * (a - ult[-1]) / 240)
        out[("Ativo", CLASSES[0][1])] = icms_r.where(par["fator_icms"] > 0, 0.0)
        out[("Ativo", "Saldo credor de ICMS a compensar com IBS (EC 132)")] = saldo_ibs
        # PIS/COFINS a recuperar: compensado com a CBS de 2027; restante ressarcido
        ibscbs = ap["ibs_cbs_recolher"]
        pc_r = pd.Series(pc_at, index=anos)
        fim_pc = [a for a in anos if par.at[a, "pis_cofins_vigente"] == 0]
        if fim_pc:
            a1 = fim_pc[0]
            pc_r[a1] = max(0.0, pc_at - max(0.0, float(ibscbs[a1])))
            pc_r[[a for a in anos if a > a1]] = 0.0
        out[("Ativo", CLASSES[1][1])] = pc_r
        out[("Ativo", "CBS/IBS a recuperar (saldo credor, 2 meses)")] = (-ibscbs).clip(lower=0) * 2 / 12
        out[("Passivo", CLASSES[2][1])] = icms_ps * r(icms_liq, icms_liq[a0])
        out[("Passivo", CLASSES[3][1])] = pc_ps * r(pc_liq, pc_liq[a0]) if abs(pc_liq[a0]) > 1 else pd.Series(0.0, index=anos)
        out[("Passivo", CLASSES[4][1])] = iss_ps * par["fator_icms"]
        out[("Passivo", "CBS/IBS a recolher (1 mês de apuração)")] = ibscbs.clip(lower=0) / 12
        for (lado, nome), s in out.items():
            linhas.append(dict(cenario=c, lado=lado, tributo=nome, atual=g(lado, nome), **{str(a): float(s[a]) for a in anos}))
    df = pd.DataFrame(linhas)
    tot = []
    for c in ("A",):
        x = df[df["cenario"] == c]
        for lado in ("Ativo", "Passivo"):
            y = x[x["lado"] == lado]
            tot.append(dict(cenario=c, lado=lado, tributo=f"Total {lado.lower()}", atual=y["atual"].sum(),
                            **{str(a): y[str(a)].sum() for a in anos}))
        at, ps = [t_ for t_ in tot if t_["cenario"] == c]
        tot.append(dict(cenario=c, lado="Posição", tributo="Posição líquida (ativo − passivo)", atual=at["atual"] - ps["atual"],
                        **{str(a): at[str(a)] - ps[str(a)] for a in anos}))
    return pd.concat([df, pd.DataFrame(tot)], ignore_index=True)
