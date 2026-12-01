"""Importa a tabela oficial de enquadramento (NCM × cClassTrib × redução) da Calculadora RTC da Receita Federal.

Uso:  python scripts/atualizar_tabela_oficial.py [pasta do clone]
      (padrão: Desktop\\calculadora-rtc-regime-regular; para atualizar: `git pull` no clone e rodar de novo)

Lê só os scripts SQL do Flyway do repositório (flyway/sql/criacao e manutencao), monta o banco em memória com o sqlite3 do Python,
na mesma ordem do Flyway (beforeMigrate, B0001, V0002…, afterMigrate), e grava em config/oficial/:
  enquadramento_oficial.csv  – vínculos NCM (prefixo) × cClassTrib de CBS/IBS, com redução, anexo, item, texto e vigência
  excecoes_oficiais.csv      – NCMs excluídas de cada vínculo (EXCECAO_NCM_APLICAVEL)
  classificacoes_oficiais.csv – cClassTrib de CBS/IBS: descrição, tipo de alíquota, redução, crédito da operação antecedente
  versao_oficial.txt         – versão do banco (última migração), commit e data do repositório
Nenhum código Java é executado. As chaves estrangeiras ficam desligadas durante a carga (no Flyway cada script roda na própria
transação) e são conferidas no fim.
"""
from __future__ import annotations

import glob
import os
import re
import sqlite3
import subprocess
import sys
from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parents[1]
DESTINO = RAIZ / "config" / "oficial"
CLONE_PADRAO = Path.home() / "Desktop" / "calculadora-rtc-regime-regular"
DATA_REF = "2027-01-01"        # vigência de referência: regime da reforma (2026 é ano de teste)


def montar_banco(clone: Path) -> sqlite3.Connection:
    base = clone / "flyway" / "sql"
    con = sqlite3.connect(":memory:")
    con.isolation_level = None

    def roda(arq: Path):
        sql = arq.read_text(encoding="utf-8")
        sql = re.sub(r"(?im)^\s*PRAGMA\s+foreign_keys\s*=\s*ON\s*;", "", sql)
        con.execute("PRAGMA foreign_keys = OFF")
        con.executescript(sql)

    roda(base / "criacao" / "beforeMigrate.sql")
    roda(base / "criacao" / "B0001__sistema_tributario_completo.sql")
    for f in sorted(glob.glob(str(base / "manutencao" / "V*.sql")), key=lambda p: int(re.search(r"V(\d+)__", p).group(1))):
        roda(Path(f))
    roda(base / "criacao" / "afterMigrate.sql")
    if con.execute("PRAGMA foreign_key_check").fetchall():
        raise RuntimeError("o banco oficial montado tem chaves estrangeiras inconsistentes")
    return con


def exportar(con: sqlite3.Connection, clone: Path, destino: Path = DESTINO) -> dict:
    destino.mkdir(parents=True, exist_ok=True)
    combinada = "Alíquotas Combinadas (Ad Valorem e Ad Rem)"      # cClassTrib do Imposto Seletivo (códigos repetidos)
    red = f"""(SELECT MAX(p.PERE_VALOR) FROM PERCENTUAL_REDUCAO p WHERE p.PERE_CLTR_ID = cl.CLTR_ID AND p.PERE_TBTO_ID = 2
               AND p.PERE_INICIO_VIGENCIA <= '{DATA_REF}' AND COALESCE(p.PERE_FIM_VIGENCIA, '9999') >= '{DATA_REF}')"""
    vinc = pd.read_sql(f"""
        SELECT n.NCMA_ID AS id_vinculo, n.NCMA_NCM_CD AS ncm, cl.CLTR_CD AS cclasstrib, COALESCE({red}, 0) / 100.0 AS reducao,
               a.ANXO_NUMERO AS anexo, a.ANXO_NUMERO_ITEM AS item_anexo, a.ANXO_TEXTO_ITEM AS texto,
               n.NCMA_INICIO_VIGENCIA AS inicio, COALESCE(n.NCMA_FIM_VIGENCIA, '') AS fim
        FROM NCM_APLICAVEL n JOIN CLASSIFICACAO_TRIBUTARIA cl ON cl.CLTR_ID = n.NCMA_CLTR_ID
        LEFT JOIN ANEXO a ON a.ANXO_ID = n.NCMA_ANXO_ID
        WHERE cl.CLTR_TIPO_ALIQUOTA <> '{combinada}'
        ORDER BY n.NCMA_NCM_CD, cl.CLTR_CD""", con)
    exc = pd.read_sql("""SELECT ENCM_NCMA_ID AS id_vinculo, ENCM_NCM_CD AS ncm, ENCM_INICIO_VIGENCIA AS inicio,
                                COALESCE(ENCM_FIM_VIGENCIA, '') AS fim FROM EXCECAO_NCM_APLICAVEL ORDER BY 1, 2""", con)
    cls = pd.read_sql(f"""
        SELECT cl.CLTR_CD AS cclasstrib, cl.CLTR_DESCRICAO AS descricao, cl.CLTR_TIPO_ALIQUOTA AS tipo_aliquota,
               COALESCE({red}, 0) / 100.0 AS reducao, cl.CLTR_NOMENCLATURA AS nomenclatura,
               COALESCE(cl.CLTR_CREDITO_OPERACAO_ANTECEDENTE, '') AS credito_operacao_antecedente,
               cl.CLTR_IN_APROPRIACAO_CREDITOS_ADQUIRENTES_CBS AS apropria_credito_adquirente,
               (SELECT COUNT(*) FROM NCM_APLICAVEL n WHERE n.NCMA_CLTR_ID = cl.CLTR_ID) AS vinculos_ncm,
               cl.CLTR_INICIO_VIGENCIA AS inicio, COALESCE(cl.CLTR_FIM_VIGENCIA, '') AS fim
        FROM CLASSIFICACAO_TRIBUTARIA cl WHERE cl.CLTR_TIPO_ALIQUOTA <> '{combinada}' ORDER BY 1""", con)
    for nome, df in (("enquadramento_oficial.csv", vinc), ("excecoes_oficiais.csv", exc), ("classificacoes_oficiais.csv", cls)):
        df.to_csv(destino / nome, sep=";", decimal=",", index=False, encoding="utf-8")
    # versão = maior migração aplicada (algumas migrações gravam a data do momento da carga, então a data não ordena)
    vs = [r[0] for r in con.execute("SELECT VRBD_VERSAO_BASE_DADO FROM VERSAO_BASE_DADO")]
    versao = max(vs, key=lambda v: int(re.sub(r"\D", "", str(v)) or 0)).upper()
    try:
        commit = subprocess.run(["git", "-C", str(clone), "log", "-1", "--format=%h %cd", "--date=short"], capture_output=True,
                                text=True, timeout=30).stdout.strip()
    except Exception:  # noqa: BLE001
        commit = ""
    linha = f"Calculadora RTC (Receita Federal) · banco {versao} · repositório {commit}".strip()
    (destino / "versao_oficial.txt").write_text(linha + "\n", encoding="utf-8")
    return dict(vinculos=len(vinc), excecoes=len(exc), classificacoes=len(cls), versao=linha)


def main():
    clone = Path(sys.argv[1]) if len(sys.argv) > 1 else CLONE_PADRAO
    if not (clone / "flyway" / "sql").is_dir():
        sys.exit(f"Repositório da calculadora não encontrado em {clone} (clone https://github.com/ReceitaFederal/calculadora-rtc-regime-regular)")
    con = montar_banco(clone)
    r = exportar(con, clone)
    print(f"{r['vinculos']} vínculos NCM × cClassTrib, {r['excecoes']} exceções, {r['classificacoes']} cClassTrib")
    print(r["versao"])
    print(f"Gravado em {DESTINO}")


if __name__ == "__main__":
    os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    main()
