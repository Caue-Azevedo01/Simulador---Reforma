"""Gera config/regras_anexos_ncm.csv a partir do texto dos Anexos I, VII, VIII e XV da LC 214/2025.

Transcrição item a item (publicação de 16/01/2025, republicada em 23/01/2025). Cada regra é um prefixo de NCM (2 a 8 dígitos);
vale o prefixo mais longo, então as exceções ("exceto ...", "ressalvados ...") entram como prefixos mais longos:
  - cClassTrib 000001 = exceção expressa (volta à alíquota padrão);
  - `descricao_regex` = a regra só vale se a descrição do item casar (condição do anexo que a NCM sozinha não resolve);
  - `conflito` = condição a conferir (o sistema aplica o benefício e sinaliza "SISTEMA_CONDICIONAL").

Anexos IV, V, VI e IX (dispositivos médicos, acessibilidade, nutrição enteral, insumos agropecuários) NÃO entram como regra
automática (exceto 2 itens inequívocos): dependem de destinação/uso e dariam falso positivo só pela NCM. Para esses, informe o
cClassTrib no Cadastro.

Uso:  python scripts/gerar_regras_anexos.py
"""
from __future__ import annotations

import csv
from pathlib import Path

ZERO_CESTA, ZERO_HORTI, ALIM_60, HIG_60, PADRAO = "200003", "200014", "200034", "200035", "000001"
A1, A7, A8, A15 = "LC 214/2025 Anexo I", "LC 214/2025 Anexo VII", "LC 214/2025 Anexo VIII", "LC 214/2025 Anexo XV"

REGRAS: list[tuple] = []   # (ncm, cclasstrib, fonte, observacao, conflito, descricao_regex)


def r(ncms, ct, fonte, obs="", conflito="", regex=""):
    for n in ncms.split():
        REGRAS.append((n.replace(".", ""), ct, fonte, obs, conflito, regex))


# ---------------------------------------------------------------- Anexo I – Cesta Básica (alíquota zero, art. 125)
r("1006.20 1006.30 1006.40.00", ZERO_CESTA, A1 + " item 1", "Arroz")
r("0401.10.10 0401.10.90 0401.20.10 0401.20.90 0401.40.10 0401.50.10", ZERO_CESTA, A1 + " item 2", "Leite")
r("0402.10.10 0402.10.90 0402.21.10 0402.21.20 0402.29.10 0402.29.20", ZERO_CESTA, A1 + " item 3", "Leite em pó")
r("1901.10.10 1901.10.90", ZERO_CESTA, A1 + " item 4", "Fórmulas infantis")
r("2106.90.90", ZERO_CESTA, A1 + " itens 4 e 26", "Fórmulas infantis / dietoterápicas (só pela descrição)",
  regex=r"F[OÓ]RM(ULA|\.)?\s*(INFANT|DIETOT|L[AÁ]CTEA\s+INFANT)|DIETOTER[AÁ]PIC|APTAMIL|NESTOGENO|ENFAMIL|MILNUTRI|\bNAN\b")
r("0405.10.00", ZERO_CESTA, A1 + " item 5", "Manteiga")
r("1517.10.00", ZERO_CESTA, A1 + " item 6", "Margarina")
r("0713.33.19 0713.33.29 0713.33.99 0713.35.90", ZERO_CESTA, A1 + " item 7", "Feijões")
r("09.01 2101.1", ZERO_CESTA, A1 + " item 8", "Café")
r("1513.21.20", ZERO_CESTA, A1 + " item 9", "Óleo de babaçu")
r("1106.20.00 1903.00.00", ZERO_CESTA, A1 + " item 10", "Farinha de mandioca e tapioca")
r("1102.20.00 1103.13.00", ZERO_CESTA, A1 + " item 11", "Farinha, grumos e sêmolas de milho")
r("1104.19.00 1104.23.00", ZERO_CESTA, A1 + " item 12", "Grãos de milho")
r("1101.00.10", ZERO_CESTA, A1 + " item 13", "Farinha de trigo")
r("1701.14.00 1701.99.00", ZERO_CESTA, A1 + " item 14", "Açúcar")
r("1902.1", ZERO_CESTA, A1 + " itens 15 e 25", "Massas alimentícias")
r("1905.90.90", ZERO_CESTA, A1 + " item 16", "Pão francês (só pela descrição)",
  regex=r"P(A|Ã)O\s*(FRANC|FR\b|DE\s+SAL|SAL\b|CARIOQ)|CARIOQUINHA|P(A|Ã)OZINHO|\bP\.?\s?FRANC")
r("1901.20.10 1901.20.90", ZERO_CESTA, A1 + " item 16", "Pré-mistura do pão francês (só pela descrição)",
  regex=r"FRANC|CARIOQ|P(A|Ã)O\s*(DE\s+)?SAL")
r("1104.12.00 1104.22.00", ZERO_CESTA, A1 + " item 17", "Grãos de aveia")
r("1102.90.00", ZERO_CESTA, A1 + " item 18", "Farinha de aveia")
# item 19 – carnes (exceto foies gras)
r("02.01 02.02 0206.10.00 0206.2 0210.20.00", ZERO_CESTA, A1 + " item 19 a)", "Carnes bovinas")
r("02.03 0206.30.00 0206.4 0209.10 0210.1", ZERO_CESTA, A1 + " item 19 b)", "Carnes suínas")
r("02.04 0210.99.20 0210.99.90 0206.80.00 0206.90.00", ZERO_CESTA, A1 + " item 19 c)", "Carnes ovinas e caprinas")
r("02.07 0209.90.00 0210.99.1", ZERO_CESTA, A1 + " item 19 d)", "Carnes de aves")
r("0207.43.00 0207.53.00", PADRAO, A1 + " item 19 d)", "Exceção: foies gras")
# item 20 – peixes (exceto salmonídeos, atuns, bacalhaus, hadoque, saithe e ovas e outros subprodutos)
r("03.02 03.03 03.04", ZERO_CESTA, A1 + " item 20", "Peixes")
r("0302.1 0302.3 0302.51.00 0302.52.00 0302.53.00 0302.9", PADRAO, A1 + " item 20 a)", "Exceção: salmonídeos, atuns, bacalhau, hadoque, saithe, subprodutos")
r("0303.1 0303.4 0303.63.00 0303.64.00 0303.65.00 0303.9", PADRAO, A1 + " item 20 b)", "Exceção: salmonídeos, atuns, bacalhau, hadoque, saithe, subprodutos")
# 03.04: a exceção é por espécie dentro das subposições 0304.4/.5/.7/.8/.9; subposições só dessas espécies entram direto
r("0304.41 0304.42 0304.52 0304.71 0304.72 0304.73 0304.81 0304.82 0304.87", PADRAO, A1 + " item 20 c)",
  "Exceção: filés de salmonídeos, atuns, bacalhau, hadoque, saithe")
r("0304", PADRAO, A1 + " item 20 c)", "Exceção por espécie (subposições 0304.4, .5, .7, .8 e .9)",
  regex=r"SALM(A|Ã)O|TRUTA|ATUM|BACALH|HADOQUE|SAITHE|ZARBO|POLACA")
r("0406.10.10 0406.10.90 0406.20.00 0406.90.10 0406.90.20 0406.90.30", ZERO_CESTA, A1 + " item 21", "Queijos")
r("2501.00.20 2501.00.90", ZERO_CESTA, A1 + " item 22", "Sal")
r("09.03", ZERO_CESTA, A1 + " item 23", "Mate")
r("1901.90.90", ZERO_CESTA, A1 + " item 24", "Farinha com baixo teor de proteína (só pela descrição)",
  regex=r"BAIXO\s+TEOR\s+DE\s+PROT|HIPOPROT|APROT|FENILCET|\bPKU\b")

# ---------------------------------------------------------------- Anexo VII – Alimentos (redução de 60%, art. 135)
r("0306.1 0306.3", ALIM_60, A7 + " item 1 a)", "Crustáceos")
r("0306.11 0306.15.00 0306.31.00 0306.34.00 0306.39.10", PADRAO, A7 + " item 1 a)", "Exceção: lagostas e lagostim")
r("0307.31.00 0307.32.00 0307.42.00 0307.43 0307.51.00 0307.52.00 0307.91.00 0307.92.00", ALIM_60, A7 + " item 1 b)", "Moluscos")
r("0403.20.00 0403.90.00", ALIM_60, A7 + " item 2", "Leite fermentado, bebidas e compostos lácteos")
r("2202.99.00", ALIM_60, A7 + " item 2", "Bebidas e compostos lácteos (só pela descrição)",
  regex=r"L(A|Á)CTE|\bBEB(IDA)?\.?\s+L(AC(T(EA)?)?)?\b|IOG|YOG|LEITE|COMPOSTO\s+L|ACHOC|TODDYNHO|NESCAU")
r("0409.00.00", ALIM_60, A7 + " item 3", "Mel natural")
r("1101.00 11.02 11.05 11.06 12.08", ALIM_60, A7 + " item 4", "Farinhas (ressalvado o Anexo I)")
r("1103.11.00 1103.19.00", ALIM_60, A7 + " item 5", "Grumos e sêmolas de cereais")
r("1104.1 1104.2", ALIM_60, A7 + " item 6", "Grãos de cereais (ressalvado o Anexo I)")
r("1108.12.00", ALIM_60, A7 + " item 7", "Amido de milho")
r("1507.90 15.08 15.11 15.12 15.13 15.14 15.15", ALIM_60, A7 + " item 8", "Óleos vegetais")
r("1902.20.00 1902.30.00", ALIM_60, A7 + " item 9", "Massas alimentícias")
r("20.09", ALIM_60, A7 + " item 10", "Sucos naturais", conflito="sem adição de açúcar/edulcorantes e sem conservantes")
r("20.08", ALIM_60, A7 + " item 11", "Polpas de frutas (só pela descrição)", regex=r"POLPA")
r("2008.1", ALIM_60, A7 + " item 17", "Fruta de casca rija regional, amendoins e sementes",
  conflito="apenas torrados ou cozidos, sem sal ou outros produtos; casca rija regional")
r("1905.90.10", ALIM_60, A7 + " item 12", "Pão de forma")
r("2002.90.00", ALIM_60, A7 + " item 13", "Extrato de tomate")
r("07 08", ALIM_60, A7 + " item 14", "Frutas e produtos hortícolas (ressalvados Anexos I e XV)",
  conflito="sem adição de açúcar ou outros edulcorantes")
r("07.11 08.12 0814.00.00", PADRAO, A7 + " item 14", "Exceção: posições 07.11, 08.12 e 0814.00.00")
r("08.02", PADRAO, A7 + " item 14", "Exceção: frutas de casca rija não regionais (nozes, amêndoas, avelãs, pistaches...)")
r("08.02", ALIM_60, A7 + " item 14", "Fruta de casca rija regional (só pela descrição)",
  conflito="confirmar que é fruta de casca rija regional", regex=r"MACAD|PEC(A|Ã)|PINH(A|Ã)O|BARU|SAPUCAIA")
r("10", ALIM_60, A7 + " item 15", "Cereais (ressalvado o Anexo I)")
r("12.01 12.02 12.03 12.04 12.05 12.06 12.07", ALIM_60, A7 + " item 15", "Sementes e frutos oleaginosos")
r("20.04 20.05", ALIM_60, A7 + " item 16", "Hortícolas apenas cozidos (só pela descrição)",
  conflito="apenas pré-cozidos ou cozidos em água ou vapor, sem sal ou outros produtos", regex=r"COZID|PR(E|É).?COZ|VAPOR")
r("2002.10.00", ALIM_60, A7 + " item 16", "Tomates apenas cozidos", conflito="sem adição de sal ou outros produtos")

# ---------------------------------------------------------------- Anexo VIII – Higiene e limpeza (redução de 60%, art. 136)
r("3401.11.90", HIG_60, A8 + " item 1", "Sabões de toucador")
r("3306.10.00", HIG_60, A8 + " item 2", "Dentifrícios")
r("9603.21.00", HIG_60, A8 + " item 3", "Escovas de dentes")
r("4818.10.00", HIG_60, A8 + " item 4", "Papel higiênico")
r("3808.94.19", HIG_60, A8 + " item 5", "Água sanitária")
r("3401.19.00", HIG_60, A8 + " item 6", "Sabões em barra")
r("9619.00.00", HIG_60, A8 + " item 7", "Fraldas e artigos higiênicos")

# ---------------------------------------------------------------- Anexo XV – Hortícolas, frutas e ovos (alíquota zero, art. 148)
r("0407.2", ZERO_HORTI, A15 + " item 1", "Ovos")
r("07.01 0702.00.00 07.03 07.04 07.05 07.06 0707.00.00 07.08 07.09 07.10", ZERO_HORTI, A15 + " item 2", "Produtos hortícolas")
r("0709.5", ALIM_60, A15 + " item 2 / " + A7 + " item 14", "Exceção do Anexo XV: cogumelos e trufas (vão para o Anexo VII)")
r("0710.80.00", ALIM_60, A15 + " item 2 / " + A7 + " item 14", "Exceção do Anexo XV: cogumelos e trufas congelados (só pela descrição)",
  regex=r"COGUMEL|TRUFA|CHAMPIGNON|SHIMEJI|SHI+TAKE|FUNGHI|PORTOBELLO")
r("08.03 08.04 08.05 08.06 08.07 08.08 08.09 08.10", ZERO_HORTI, A15 + " item 3", "Frutas frescas ou refrigeradas")
r("08.11", ZERO_HORTI, A15 + " item 3", "Frutas congeladas", conflito="sem adição de açúcar ou outros edulcorantes")
r("06", ZERO_HORTI, A15 + " item 4", "Plantas e produtos de floricultura")
r("07.14", ZERO_HORTI, A15 + " item 5", "Raízes e tubérculos")
r("0801.1", ZERO_HORTI, A15 + " item 6", "Cocos")

# ---------------------------------------------------------------- Anexos IV e IX – só itens inequívocos pela NCM (vindos da base inicial)
r("4014.10.00", "200030", "LC 214/2025 Anexo IV item 91", "Preservativo")
r("3101.00.00", "200038", "LC 214/2025 Anexo IX item 1", "Biofertilizantes", conflito="em conformidade com a legislação específica")


def gerar(destino: Path) -> int:
    vistos = set()
    linhas = []
    for ncm, ct, fonte, obs, conflito, regex in REGRAS:
        assert ncm.isdigit() and 2 <= len(ncm) <= 8, ncm
        chave = (ncm, regex)
        assert chave not in vistos, f"regra duplicada: {ncm} {regex}"
        vistos.add(chave)
        linhas.append({"ncm": ncm, "cclasstrib": ct, "descricao_regex": regex, "conflito": conflito, "fonte": fonte, "observacao": obs})
    linhas.sort(key=lambda d: (d["ncm"], d["descricao_regex"] != ""))
    with destino.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(linhas[0]), delimiter=";")
        w.writeheader(); w.writerows(linhas)
    return len(linhas)


if __name__ == "__main__":
    dest = Path(__file__).resolve().parents[1] / "config" / "regras_anexos_ncm.csv"
    print(f"{gerar(dest)} regras gravadas em {dest}")
