"""Composição das contas de resultado pelos lançamentos da ECD (I200/I250): o que tem dentro de cada rubrica da DRE.

Lê os arquivos da ECD do ano (podem ser vários períodos – ex.: RMS jan–mar e Consinco abr–dez), sem os lançamentos de encerramento
(I200 com IND_LCTO = E), só das contas da DRE gerencial (ou das indicadas), e agrupa por conta e histórico resumido:
- RMS: o histórico traz o fornecedor ("FF 98223-B54 (259-413) 84558324 10896-0 CENTRO DE MEDICINA HUMANA S/C") → "CENTRO DE MEDICINA HUMANA S/C";
- Consinco: "ASSESSORIA EM SAUDE - Lançamento integração Orçamento. - REF. NF 4459 REF. SERVIÇOS MEDICOS…" → o texto após o REF.,
  sem números, notas e meses.
Guarda as principais composições de cada conta (valor D − C) – base do slide de detalhamento de cada rubrica (dre_creditos.py).
"""
from __future__ import annotations

import re
import unicodedata
from collections import defaultdict
from pathlib import Path

import pandas as pd

from . import banco

TABELA = "ecd_composicao"
MAX_POR_CONTA = 25

_MESES = r"JANEIRO|FEVEREIRO|MARCO|ABRIL|MAIO|JUNHO|JULHO|AGOSTO|SETEMBRO|OUTUBRO|NOVEMBRO|DEZEMBRO|JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ"
_RUIDO = re.compile(rf"\b(REF|REFERENTE|REFERENCIA|NF|NFS|NFE|NFSE|NFC|NOTA|FISCAL|FATURA|MES|MESES|DE|DO|DA|DOS|DAS|NO|NA|A|AO|E|EM|"
                    rf"PERIODO|COMPETENCIA|LOJA|LJ|PGTO|PAGTO|PAGAMENTO|VALOR|VLR|N|NR|NO|NUM|{_MESES})\b")
_RMS = re.compile(r"\(\d+-\d+\)\s+\d+\s+\d+-\d\s+(.+)$")


def _sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def chave(hist: str, conta_desc: str = "") -> str:
    """Histórico resumido: fornecedor (RMS) ou a natureza do gasto (Consinco), sem números, notas, meses e conectivos."""
    h = " ".join(hist.split())
    m = _RMS.search(h)
    if m:
        return m.group(1).strip().upper()[:70]
    h = _sem_acento(h).upper()
    h = re.sub(r"LANCAMENTO INTEGRACAO ORCAMENTO\.?", " ", h)
    partes = re.split(r"\s-\s*REF\.?\s*", h, maxsplit=1)
    txt = partes[1] if len(partes) > 1 and partes[1].strip() else partes[0]
    cab = _sem_acento(conta_desc).upper().strip()
    if cab and txt.startswith(cab):
        txt = txt[len(cab):]
    txt = re.sub(r"[^A-Z ]", " ", re.sub(r"\d", " ", txt))
    txt = " ".join(w for w in _RUIDO.sub(" ", txt).split() if len(w) > 1)
    if not txt:
        txt = " ".join(re.sub(r"[^A-Z ]", " ", partes[0]).split())
    return txt[:70] or "(sem histórico)"


def ler_arquivo(f: Path, contas: set[str] | None, progresso=None) -> pd.DataFrame:
    from .efd_contribuicoes import _longo
    num = lambda s: float(s.replace(",", ".")) if s else 0.0
    ag = defaultdict(lambda: [0.0, 0, ""])
    desc = {}
    encerr = False
    n = 0
    with open(_longo(f), "rb") as fh:
        for raw in fh:
            r = raw[1:5]
            if r == b"I250":
                if encerr:
                    continue
                c = raw.decode("latin-1").rstrip("\r\n").split("|")
                if contas is not None and c[2] not in contas:
                    continue
                v = num(c[4]) * (1 if c[5] == "D" else -1)
                k = (c[2], chave(c[8], desc.get(c[2], "")))
                a = ag[k]; a[0] += v; a[1] += 1
                if not a[2]:
                    a[2] = " ".join(c[8].split())[:160]
            elif r == b"I200":
                c = raw.decode("latin-1").split("|")
                encerr = c[5].strip() == "E"
                n += 1
                if progresso and n % 2_000_000 == 0:
                    progresso(f"   {f.name[:40]}…: {n:,} lançamentos".replace(",", "."))
            elif r == b"I050":
                c = raw.decode("latin-1").split("|")
                desc[c[6]] = c[8]
    return pd.DataFrame([dict(conta=k[0], chave=k[1], valor=v[0], n=v[1], exemplo=v[2]) for k, v in ag.items()])


def importar(pasta: Path | str, arquivos, contas: set[str] | None = None, progresso=print) -> dict:
    """arquivos = .txt da ECD (um ou mais períodos do ano). contas = contas a ler (padrão: as da DRE gerencial do projeto)."""
    from .documentos import conectar
    if contas is None:
        con = conectar(pasta)
        try:
            contas = set(banco.ler(con, "SELECT conta FROM dre_gerencial")["conta"].astype(str)) if banco.existe(con, "dre_gerencial") else None
        finally:
            con.close()
    partes = []
    for f in arquivos:
        f = Path(f)
        if progresso:
            progresso(f"   lendo {f.name}…")
        d = ler_arquivo(f, contas, progresso)
        partes.append(d.assign(arquivo=f.name))
    d = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame(columns=["conta", "chave", "valor", "n", "exemplo", "arquivo"])
    # um período por arquivo → soma por conta e chave (o exemplo do maior valor)
    d = d.sort_values("valor", key=abs, ascending=False)
    g = d.groupby(["conta", "chave"], as_index=False).agg(valor=("valor", "sum"), n=("n", "sum"), exemplo=("exemplo", "first"))
    g["ordem"] = g.assign(a=g["valor"].abs()).groupby("conta")["a"].rank(method="first", ascending=False)
    resto = g[g["ordem"] > MAX_POR_CONTA].groupby("conta", as_index=False).agg(valor=("valor", "sum"), n=("n", "sum"))
    resto = resto.assign(chave="(demais lançamentos)", exemplo="", ordem=MAX_POR_CONTA + 1)
    g = pd.concat([g[g["ordem"] <= MAX_POR_CONTA], resto], ignore_index=True)
    con = conectar(pasta)
    try:
        banco.gravar(con, TABELA, g, substituir=True)
        con.commit()
    finally:
        con.close()
    return dict(contas=int(g["conta"].nunique()), linhas=int(len(g)), arquivos=len(partes))


def ler(pasta: Path | str) -> pd.DataFrame:
    from .documentos import caminho_dados, conectar
    if not caminho_dados(pasta).exists():
        return pd.DataFrame()
    con = conectar(pasta)
    try:
        return banco.ler(con, f"SELECT * FROM {TABELA}") if banco.existe(con, TABELA) else pd.DataFrame()
    finally:
        con.close()
