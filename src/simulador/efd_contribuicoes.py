"""Créditos de PIS/COFINS sobre despesas declarados na EFD-Contribuições, por conta contábil (COD_CTA) e mês.

Lê só os registros de crédito sobre despesas (arquivos de ~1 GB): F100 (demais operações), F120 (depreciação), F130 (aquisição do
imobilizado), C500/C501/C505 (energia, água, gás), A100/A170 (serviços), D100/D101/D105 (fretes) – com CST de crédito (50 a 66) –
e o plano de contas (0500). Mercadorias para revenda (C170) ficam no módulo 1.

Uso no módulo 2: o crédito de PIS/COFINS de hoje de cada conta vem da EFD (parametros_gerais: credito_pc_pela_efd), no lugar da
premissa por tratamento.
"""
from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pandas as pd

from . import banco

TABELA = "efd_creditos"
TABELA_AJ = "efd_ajustes"          # ajustes do crédito (M110/M510): estornos (redução) e acréscimos
TABELA_DEB = "efd_debitos"         # PIS/COFINS devido sobre outras receitas e receitas financeiras (F100 com IND_OPER 1 ou 2)
CRED = {str(c) for c in range(50, 67)}
REGS = (b"A100", b"A170", b"C100", b"C170", b"C500", b"C501", b"C505", b"D100", b"D101", b"D105", b"F100", b"F120", b"F130", b"0500",
        b"M110", b"M510")
# C170 de entrada que não é revenda: uso e consumo, insumos e ativo (a revenda é do módulo 1)
CFOP_USO_CONSUMO = {"1556", "2556", "1407", "2407", "1551", "2551", "1101", "2101", "1406", "2406"}
NAT = {"02": "Bens utilizados como insumo", "03": "Serviços utilizados como insumo", "04": "Energia elétrica e térmica",
       "05": "Aluguéis de prédios", "06": "Aluguéis de máquinas e equipamentos", "07": "Armazenagem e frete na operação de venda",
       "09": "Máquinas e equipamentos (depreciação)", "10": "Máquinas e equipamentos (aquisição)", "11": "Edificações e benfeitorias (depreciação)",
       "13": "Outras operações com direito a crédito"}


def _longo(p: Path) -> str:
    """Caminho longo (> 260 caracteres) no Windows: prefixo \\\\?\\ (com letra de unidade) ou \\\\?\\UNC\\ (caminho de rede)."""
    s = str(p)
    if len(s) <= 240 or s.startswith("\\\\?\\"):
        return s
    return "\\\\?\\UNC\\" + s[2:] if s.startswith("\\\\") else "\\\\?\\" + s


def _eh_arquivo(f) -> bool:
    import os
    return os.path.isfile(_longo(Path(f)))


def localizar(pastas, ano: int) -> dict[str, Path]:
    """Um arquivo por mês do ano: a última retificadora (data de geração no nome), sem as cópias."""
    arqs = {}
    for p in pastas:
        p = Path(p)
        if not p.exists():
            continue
        for f in p.glob(f"PISCOFINS_{ano}*.txt"):
            if "copia" in f.name.lower():
                continue
            m = re.match(r"PISCOFINS_(\d{6})01_\d{8}_\d+_\w+?_(\d{14})_", f.name)
            if m and (m.group(1) not in arqs or m.group(2) > arqs[m.group(1)][0]):
                arqs[m.group(1)] = (m.group(2), f)
    return {k: v[1] for k, v in sorted(arqs.items())}


def ler_arquivo(f: Path, mes: str) -> tuple[pd.DataFrame, dict]:
    num = lambda s: float(s.replace(",", ".")) if s else 0.0
    det = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    aj = defaultdict(float)
    deb = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    contas = {}
    a100 = d100 = c100 = None
    with open(_longo(f), "rb") as fh:
        for raw in fh:
            if raw[1:5] not in REGS:
                continue
            c = raw.decode("latin-1").rstrip("\r\n").split("|")
            reg = c[1]
            if reg == "0500":
                contas[c[6]] = c[7]
            elif reg == "A100":
                a100 = c[2]
            elif reg == "A170" and a100 == "0" and c[9] in CRED:
                v = det[("A170", c[7], c[17])]; v[0] += num(c[5]); v[1] += num(c[10]); v[2] += num(c[12]); v[3] += num(c[16])
            elif reg == "C100":
                c100 = c[2]
            elif reg == "C170" and c100 == "0" and c[11] in CFOP_USO_CONSUMO and c[25] in CRED:
                v = det[("C170", "02", c[37])]; v[0] += num(c[7]); v[1] += num(c[26]); v[2] += num(c[30]); v[3] += num(c[36])
            elif reg == "C501" and c[2] in CRED:
                v = det[("C500", c[4], c[8])]; v[0] += num(c[3]); v[1] += num(c[5]); v[2] += num(c[7])
            elif reg == "C505" and c[2] in CRED:
                det[("C500", c[4], c[8])][3] += num(c[7])
            elif reg == "D100":
                d100 = c[2]
            elif reg == "D101" and d100 == "0" and c[4] in CRED:
                v = det[("D100", c[5], c[9])]; v[0] += num(c[3]); v[1] += num(c[6]); v[2] += num(c[8])
            elif reg == "D105" and d100 == "0" and c[4] in CRED:
                det[("D100", c[5], c[9])][3] += num(c[8])
            elif reg == "F100" and c[2] in ("1", "2"):                # receita (outras receitas e financeiras): PIS/COFINS devido
                v = deb[(c[7], c[17])]; v[0] += num(c[6]); v[1] += num(c[8]); v[2] += num(c[10]); v[3] += num(c[14])
            elif reg == "F100" and c[2] == "0" and c[7] in CRED:
                v = det[("F100", c[15], c[17])]; v[0] += num(c[6]); v[1] += num(c[8]); v[2] += num(c[10]); v[3] += num(c[14])
            elif reg == "F120" and c[8] in CRED:
                v = det[("F120", c[2], c[16])]; v[0] += num(c[6]); v[1] += num(c[9]); v[2] += num(c[11]); v[3] += num(c[15])
            elif reg in ("M110", "M510"):                       # ajuste do crédito: IND_AJ (0 = redução/estorno, 1 = acréscimo), descrição
                desc = re.split(r" - NAT|\s+-\s+//", c[6])[0]
                aj[(reg, c[2], re.sub(r"\d", "", desc).strip()[:80])] += num(c[3])
            elif reg == "F130" and c[11] in CRED:
                v = det[("F130", c[2], c[19])]; v[0] += num(c[7]); v[1] += num(c[12]); v[2] += num(c[14]); v[3] += num(c[18])
    d = pd.DataFrame([dict(mes=mes, reg=k[0], nat=k[1], cod_cta=k[2], valor=v[0], bc_pis=v[1], vl_pis=v[2], vl_cofins=v[3]) for k, v in det.items()])
    d.attrs["debitos"] = [dict(mes=mes, cst=k[0], cod_cta=k[1], valor=v[0], bc_pis=v[1], vl_pis=v[2], vl_cofins=v[3]) for k, v in deb.items()]
    d.attrs["ajustes"] = [dict(mes=mes, reg=k[0], ind_aj=k[1], descricao=k[2], valor=v) for k, v in aj.items()]   # M110/M510 (lista)
    return d, contas


def importar(pasta: Path | str, fontes, ano: int | None = None, progresso=print) -> dict:
    """fontes = pastas e/ou arquivos .txt da EFD-Contribuições; um arquivo por mês (a última retificadora). Sem ano: o ano com mais meses."""
    from .documentos import conectar
    pastas = sorted({str(Path(f).parent) if _eh_arquivo(f) else str(f) for f in fontes})
    so = {Path(f).name for f in fontes if _eh_arquivo(f)}
    if ano is None:
        nomes = so or {f.name for p in pastas for f in Path(_longo(Path(p))).glob("PISCOFINS_*.txt")}
        anos = [m.group(1) for n_ in nomes if (m := re.match(r"PISCOFINS_(\d{4})", n_))]
        if not anos:
            raise ValueError("nenhum arquivo PISCOFINS_*.txt da EFD-Contribuições nas fontes indicadas")
        ano = int(max(set(anos), key=anos.count))
    if so:                                      # arquivos indicados: usa exatamente eles (de cada mês, a última retificadora entre eles)
        sel = {}
        for f in (Path(x) for x in fontes if _eh_arquivo(x)):
            m = re.match(r"PISCOFINS_(\d{6})01_\d{8}_\d+_\w+?_(\d{14})_", f.name)
            if m and m.group(1).startswith(str(ano)) and (m.group(1) not in sel or m.group(2) > sel[m.group(1)][0]):
                sel[m.group(1)] = (m.group(2), f)
        arqs = {k: v[1] for k, v in sorted(sel.items())}
    else:
        arqs = localizar(pastas, ano)
    partes, contas, ajs, debs = [], {}, [], []
    for mes, f in arqs.items():
        d, c = ler_arquivo(f, mes)
        ajs += d.attrs.pop("ajustes", [])
        debs += d.attrs.pop("debitos", [])
        partes.append(d.assign(arquivo=f.name)); contas.update(c)
        if progresso:
            progresso(f"   EFD {mes[4:]}/{mes[:4]}: {len(d)} linhas de crédito")
    d = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame()
    if not d.empty:
        d["nome_cta"] = d["cod_cta"].map(contas).fillna("")
    con = conectar(pasta)
    try:
        banco.gravar(con, TABELA, d, substituir=True)
        aj = pd.DataFrame(ajs, columns=["mes", "reg", "ind_aj", "descricao", "valor"])
        banco.gravar(con, TABELA_AJ, aj, substituir=True)
        banco.gravar(con, TABELA_DEB, pd.DataFrame(debs, columns=["mes", "cst", "cod_cta", "valor", "bc_pis", "vl_pis", "vl_cofins"]), substituir=True)
        con.commit()
    finally:
        con.close()
    return dict(meses=list(arqs), linhas=int(len(d)), base=float(d["bc_pis"].sum()) if len(d) else 0.0,
                credito=float((d["vl_pis"] + d["vl_cofins"]).sum()) if len(d) else 0.0)


def ler(pasta: Path | str) -> pd.DataFrame:
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA}") if banco.existe(con, TABELA) else pd.DataFrame()
    finally:
        con.close()


def ler_ajustes(pasta: Path | str) -> pd.DataFrame:
    """Ajustes do crédito da EFD (M110 – PIS, M510 – COFINS): ind_aj 0 = estorno (redução), 1 = acréscimo."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA_AJ}") if banco.existe(con, TABELA_AJ) else pd.DataFrame()
    finally:
        con.close()


def ler_debitos(pasta: Path | str) -> pd.DataFrame:
    """PIS/COFINS devido sobre outras receitas e receitas financeiras (F100 com IND_OPER 1 ou 2), por mês, CST e conta contábil."""
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA_DEB}") if banco.existe(con, TABELA_DEB) else pd.DataFrame()
    finally:
        con.close()


def por_conta(efd: pd.DataFrame) -> pd.DataFrame:
    """Crédito do ano por conta: base, PIS, COFINS, crédito (PIS + COFINS) e os registros/naturezas de origem."""
    if efd.empty:
        return pd.DataFrame(columns=["base", "pis", "cofins", "credito", "origem"])
    g = efd.groupby("cod_cta").agg(base=("bc_pis", "sum"), pis=("vl_pis", "sum"), cofins=("vl_cofins", "sum"))
    g["credito"] = g["pis"] + g["cofins"]
    o = efd.assign(o=efd["reg"] + " nat. " + efd["nat"]).groupby("cod_cta")["o"].agg(lambda s: ", ".join(sorted(set(s))))
    g["origem"] = o
    return g
