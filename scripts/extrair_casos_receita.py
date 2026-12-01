"""Extrai os casos de cálculo oficiais da Calculadora RTC (Receita Federal) para um gabarito em CSV usado nos testes do simulador.

Uso:  python scripts/extrair_casos_receita.py [pasta do clone]   (padrão: Desktop\\calculadora-rtc-regime-regular)
Saída: tests/dados_receita/casos_calculo_receita.csv

Cada caso = um teste de `src/test/java/.../calculoscorretos/cbsibs` com um item: a entrada vem do JSON em
`src/test/resources/entradas/calculoscorretos` e os valores esperados das asserções literais do teste Java
(`isEqualByComparingTo(..., "8.31")`). Só leitura de texto: nenhum código da Receita é executado.
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parents[1]
DESTINO = RAIZ / "tests" / "dados_receita" / "casos_calculo_receita.csv"
CLONE_PADRAO = Path.home() / "Desktop" / "calculadora-rtc-regime-regular"
CAMPOS = {"getValorBaseCalculoIBSCBS": "esp_vbc", "getPCBS": "esp_pcbs", "getVCBS": "esp_vcbs", "getPIBSUF": "esp_pibsuf",
          "getVIBSUF": "esp_vibsuf", "getPIBSMun": "esp_pibsmun", "getVIBSMun": "esp_vibsmun", "getVIS": "esp_vis"}


def extrair(clone: Path) -> pd.DataFrame:
    testes = clone / "src" / "test" / "java" / "br" / "gov" / "serpro" / "rtc" / "testesintegracao" / "calculoscorretos" / "cbsibs"
    linhas = []
    for jv in sorted(testes.rglob("Teste_*.java")):
        src = jv.read_text(encoding="utf-8")
        m = re.search(r'classpath:(entradas/calculoscorretos/[^"]+\.json)', src)
        if not m:
            continue
        arq = clone / "src" / "test" / "resources" / m.group(1)
        if not arq.exists():
            continue
        op = json.loads(arq.read_text(encoding="utf-8"))
        if len(op.get("itens", [])) != 1:
            continue
        it = op["itens"][0]
        an = it.get("aliquotasNominais") or {}
        is_ = it.get("impostoSeletivo") or {}
        isn = an.get("impostoSeletivo") or {}
        r = dict(caso=jv.stem, data=str(op.get("dataHoraEmissao") or op.get("dhFatoGerador") or "")[:10], ncm=it.get("ncm") or "",
                 cst=it.get("cst"), cclasstrib=it.get("cClassTrib"), base=it.get("baseCalculo"), quantidade=it.get("quantidade"),
                 nom_cbs=an.get("cbs"), nom_ibsuf=an.get("ibsEstadual"), nom_ibsmun=an.get("ibsMunicipal"),
                 is_base=is_.get("baseCalculo"), is_qtd=is_.get("quantidade"), is_informado=is_.get("impostoInformado"),
                 is_ad_valorem=isn.get("adValorem"), is_ad_rem=isn.get("adRem"))
        for getter, col in CAMPOS.items():
            mm = re.search(rf'{getter}\(\)\s*,\s*"([\d.]+)"', src)
            r[col] = float(mm.group(1)) if mm else None
            if mm is None and re.search(rf'{getter}\(\)\s*,\s*ZERO', src):
                r[col] = 0.0
        linhas.append(r)
    return pd.DataFrame(linhas)


def main():
    clone = Path(sys.argv[1]) if len(sys.argv) > 1 else CLONE_PADRAO
    df = extrair(clone)
    DESTINO.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(DESTINO, sep=";", index=False, encoding="utf-8")
    print(f"{len(df)} casos gravados em {DESTINO}")


if __name__ == "__main__":
    main()
