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
# C170 de entrada que não é revenda: uso e consumo, insumos e ativo (a revenda é do módulo 1). A lista fica em
# config/cfop_uso_consumo_efd.csv (por projeto, se o cliente usar outros CFOPs); esta é a padrão, se o arquivo não existir.
CFOP_USO_CONSUMO = {"1556", "2556", "1407", "2407", "1551", "2551", "1101", "2101", "1406", "2406"}
# registros com crédito que este módulo ainda não lê (consolidações e documentos de outros modelos): só contados, para avisar
NAO_LIDOS = (b"C190", b"C191", b"C195", b"C395", b"C396", b"D500", b"D501", b"D505", b"F150")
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


RX_NOME = re.compile(r"PISCOFINS_(\d{6})01_\d{8}_\d+_\w+?_(\d{14})_")


def identificar(f: Path) -> dict | None:
    """Período, CNPJ e tipo da escrituração pelo registro 0000 da EFD-Contribuições (|0000|COD_VER|TIPO_ESCRIT|IND_SIT_ESP|
    NUM_REC_ANTERIOR|DT_INI|DT_FIN|NOME|CNPJ|…). None se o arquivo não for uma EFD-Contribuições."""
    try:
        with open(_longo(Path(f)), "rb") as fh:
            ln = fh.readline().decode("latin-1").rstrip("\r\n")
    except OSError:
        return None
    c = ln.split("|")
    if len(c) < 8 or c[1] != "0000" or not re.fullmatch(r"\d{8}", c[6] or "") or not re.fullmatch(r"\d{8}", c[7] or ""):
        return None
    m = RX_NOME.match(Path(f).name)
    return dict(mes=c[6][4:8] + c[6][2:4], cnpj=re.sub(r"\D", "", c[9]) if len(c) > 9 else "", retificadora=c[3] == "1",
                gerado=m.group(2) if m else "", mtime=Path(_longo(Path(f))).stat().st_mtime, arquivo=Path(f))


def _escolher(cands: list[dict], ano: int | None) -> dict[tuple[str, str], Path]:
    """Um arquivo por (mês, CNPJ): a retificadora antes da original; entre iguais, a gerada por último (data no nome do PVA ou, sem
    ela, a data do arquivo)."""
    sel = {}
    for d in cands:
        if ano is not None and not d["mes"].startswith(str(ano)):
            continue
        k = (d["mes"], d["cnpj"])
        ordem = (d["retificadora"], d["gerado"], d["mtime"])
        if k not in sel or ordem > sel[k][0]:
            sel[k] = (ordem, d["arquivo"])
    return {k: v[1] for k, v in sorted(sel.items())}


def localizar(pastas, ano: int | None) -> dict[str, Path]:
    """Um arquivo por mês e CNPJ do ano (identificados pelo registro 0000, não pelo nome), sem as cópias. Chave 'AAAAMM'; com mais
    de um CNPJ, 'AAAAMM-CNPJ' (um arquivo de cada estabelecimento, sem um esconder o outro)."""
    cands = []
    for p in pastas:
        p = Path(p)
        if not p.exists():
            continue
        for f in Path(_longo(p)).glob("*.txt"):
            if "copia" in f.name.lower() or "cópia" in f.name.lower():
                continue
            d = identificar(f)
            if d:
                cands.append(d)
    sel = _escolher(cands, ano)
    varios = len({k[1] for k in sel}) > 1
    return {(f"{m}-{c}" if varios else m): f for (m, c), f in sel.items()}


COLS_CRED = ["mes", "reg", "nat", "cod_cta", "valor", "bc_pis", "vl_pis", "vl_cofins"]


def cfops_uso_consumo(cfg=None) -> set[str]:
    """CFOPs de entrada (C170) de uso e consumo, insumo e ativo: config/cfop_uso_consumo_efd.csv (coluna cfop) ou a lista padrão."""
    try:
        if cfg is not None and cfg.existe("cfop_uso_consumo_efd.csv"):
            return {str(c).strip() for c in cfg.ler("cfop_uso_consumo_efd.csv")["cfop"] if str(c).strip()}
    except (KeyError, ValueError, OSError):
        pass
    return set(CFOP_USO_CONSUMO)


def ler_arquivo(f: Path, mes: str, cfops_uso: set[str] | None = None) -> tuple[pd.DataFrame, dict]:
    """Créditos (attrs: ajustes M110/M510, débitos F100, linhas_truncadas, nao_lidos {registro: linhas}) de um arquivo."""
    num = lambda s: float(s.replace(",", ".")) if s else 0.0
    cfops_uso = cfops_uso if cfops_uso is not None else CFOP_USO_CONSUMO
    truncadas, nao_lidos = 0, defaultdict(int)
    det = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    aj = {}
    deb = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0])
    contas = {}
    estado = {"a100": None, "c100": None, "d100": None}
    with open(_longo(f), "rb") as fh:
        for raw in fh:
            if raw[1:5] not in REGS:
                if raw[1:5] in NAO_LIDOS:
                    nao_lidos[raw[1:5].decode()] += 1
                continue
            c = raw.decode("latin-1").rstrip("\r\n").split("|")
            reg = c[1]
            try:
                _registro(reg, c, num, det, aj, deb, contas, estado, cfops_uso)
            except (IndexError, ValueError):            # linha truncada ou campo numérico inválido: pula e conta
                truncadas += 1
    d = pd.DataFrame([dict(mes=mes, reg=k[0], nat=k[1], cod_cta=k[2], valor=v[0], bc_pis=v[1], vl_pis=v[2], vl_cofins=v[3])
                      for k, v in det.items()], columns=COLS_CRED)
    d.attrs["debitos"] = [dict(mes=mes, cst=k[0], cod_cta=k[1], valor=v[0], bc_pis=v[1], vl_pis=v[2], vl_cofins=v[3]) for k, v in deb.items()]
    d.attrs["ajustes"] = [dict(mes=mes, reg=k[0], ind_aj=k[1], cod_aj=k[2], descricao=v[1], valor=v[0]) for k, v in aj.items()]   # M110/M510
    d.attrs["linhas_truncadas"] = truncadas
    d.attrs["nao_lidos"] = dict(nao_lidos)
    return d, contas


def _registro(reg, c, num, det, aj, deb, contas, estado, cfops_uso) -> None:
    """Acumula um registro da EFD. `estado` guarda o indicador de operação do último A100/C100/D100 (0 = entrada). Os campos são
    lidos todos antes de somar: linha truncada (IndexError) ou valor inválido (ValueError) não deixa soma parcial."""
    def soma(alvo, chave_, *idx, ini=0):
        vals = [num(c[i]) for i in idx]
        v = alvo[chave_]
        for k, x in enumerate(vals, ini):
            v[k] += x

    if reg == "0500":
        contas[c[6]] = c[7]
    elif reg == "A100":
        estado["a100"] = c[2]
    elif reg == "A170" and estado["a100"] == "0" and c[9] in CRED:
        soma(det, ("A170", c[7], c[17]), 5, 10, 12, 16)
    elif reg == "C100":
        estado["c100"] = c[2]
    elif reg == "C170" and estado["c100"] == "0" and c[11] in cfops_uso and c[25] in CRED:
        soma(det, ("C170", "02", c[37]), 7, 26, 30, 36)
    elif reg == "C501" and c[2] in CRED:
        soma(det, ("C500", c[4], c[8]), 3, 5, 7)
    elif reg == "C505" and c[2] in CRED:
        soma(det, ("C500", c[4], c[8]), 7, ini=3)
    elif reg == "D100":
        estado["d100"] = c[2]
    elif reg == "D101" and estado["d100"] == "0" and c[4] in CRED:
        soma(det, ("D100", c[5], c[9]), 3, 6, 8)
    elif reg == "D105" and estado["d100"] == "0" and c[4] in CRED:
        soma(det, ("D100", c[5], c[9]), 8, ini=3)
    elif reg == "F100" and c[2] in ("1", "2"):                # receita (outras receitas e financeiras): PIS/COFINS devido
        soma(deb, (c[7], c[17]), 6, 8, 10, 14)
    elif reg == "F100" and c[2] == "0" and c[7] in CRED:
        soma(det, ("F100", c[15], c[17]), 6, 8, 10, 14)
    elif reg == "F120" and c[8] in CRED:
        soma(det, ("F120", c[2], c[16]), 6, 9, 11, 15)
    elif reg in ("M110", "M510"):     # ajuste do crédito: IND_AJ (0 = redução/estorno, 1 = acréscimo), agrupado pelo COD_AJ
        desc = re.sub(r"\d", "", re.split(r" - NAT|\s+-\s+//", c[6])[0]).strip()[:80]
        valor = num(c[3])
        aj.setdefault((reg, c[2], c[4]), [0.0, desc])[0] += valor
    elif reg == "F130" and c[11] in CRED:
        soma(det, ("F130", c[2], c[19]), 7, 12, 14, 18)


def importar(pasta: Path | str, fontes, ano: int | None = None, progresso=print, cfg=None) -> dict:
    """fontes = pastas e/ou arquivos .txt da EFD-Contribuições. O mês e o CNPJ de cada arquivo vêm do registro 0000 (o nome do arquivo
    só desempata as retificadoras); um arquivo por mês e CNPJ – a retificadora mais recente. Sem ano: o ano com mais arquivos.
    `avisos` no retorno: linhas truncadas puladas e registros com crédito ainda não lidos (C190/C191/C195, C395/C396, D500…, F150)."""
    from .config import Configuracao
    from .documentos import conectar
    cfg = cfg or Configuracao(projeto=Path(pasta))
    indicados = [Path(f) for f in fontes if _eh_arquivo(f)]
    if indicados:                               # arquivos indicados: usa exatamente eles (de cada mês e CNPJ, a última retificadora)
        cands = [d for d in (identificar(f) for f in indicados) if d]
    else:
        cands = [d for d in (identificar(f) for p in fontes for f in Path(_longo(Path(p))).glob("*.txt")
                             if "copia" not in f.name.lower() and "cópia" not in f.name.lower()) if d]
    if not cands:
        raise ValueError("nenhum arquivo da EFD-Contribuições (registro 0000) nas fontes indicadas")
    if ano is None:
        anos = [d["mes"][:4] for d in cands]
        ano = int(max(set(anos), key=anos.count))
    arqs = _escolher(cands, ano)
    cnpjs = sorted({k[1] for k in arqs})
    uso = cfops_uso_consumo(cfg)
    partes, contas, ajs, debs, avisos = [], {}, [], [], []
    truncadas, nao_lidos = 0, defaultdict(int)
    for (mes, cnpj), f in arqs.items():
        d, c = ler_arquivo(f, mes, uso)
        ajs += d.attrs.pop("ajustes", [])
        debs += d.attrs.pop("debitos", [])
        truncadas += d.attrs.pop("linhas_truncadas", 0)
        for r, n in d.attrs.pop("nao_lidos", {}).items():
            nao_lidos[r] += n
        partes.append(d.assign(arquivo=f.name)); contas.update(c)
        if progresso:
            progresso(f"   EFD {mes[4:]}/{mes[:4]}" + (f" (CNPJ {cnpj})" if len(cnpjs) > 1 else "") + f": {len(d)} linhas de crédito")
    d = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame(columns=COLS_CRED + ["arquivo"])
    d["nome_cta"] = d["cod_cta"].map(contas).fillna("") if len(d) else pd.Series(dtype=object)
    if truncadas:
        avisos.append(f"{truncadas} linha(s) da EFD incompleta(s) ou com valor inválido foram puladas")
    if nao_lidos:
        avisos.append("Registros com crédito que o simulador ainda não lê (o crédito deles não entra): "
                      + ", ".join(f"{r} ({n} linhas)" for r, n in sorted(nao_lidos.items())))
    if len(cnpjs) > 1:
        avisos.append(f"{len(cnpjs)} CNPJs na EFD ({', '.join(cnpjs)}): créditos somados por mês")
    if progresso:
        for a in avisos:
            progresso(f"   aviso: {a}")
    con = conectar(pasta)
    try:
        banco.gravar(con, TABELA, d, substituir=True)
        aj = pd.DataFrame(ajs, columns=["mes", "reg", "ind_aj", "cod_aj", "descricao", "valor"])
        banco.gravar(con, TABELA_AJ, aj, substituir=True)
        banco.gravar(con, TABELA_DEB, pd.DataFrame(debs, columns=["mes", "cst", "cod_cta", "valor", "bc_pis", "vl_pis", "vl_cofins"]), substituir=True)
        con.commit()
    finally:
        con.close()
    return dict(meses=sorted({k[0] for k in arqs}), linhas=int(len(d)), base=float(d["bc_pis"].sum()) if len(d) else 0.0,
                credito=float((d["vl_pis"] + d["vl_cofins"]).sum()) if len(d) else 0.0, cnpjs=cnpjs, avisos=avisos)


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
