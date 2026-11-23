"""EFD-Contribuições (créditos sobre despesas por conta contábil) e modelo de DRE do cliente – base da DRE com créditos."""
import openpyxl
import pytest

from simulador import dre_modelo, efd_contribuicoes


def _c170(item, cfop, valor, pis, cofins, conta):
    """Registro C170 com os campos nas posições do leiaute (CFOP no 11º, CST do PIS no 25º, conta no 37º)."""
    c = [""] * 39
    c[1], c[2], c[3], c[7], c[11] = "C170", item, "IT" + item, valor, cfop
    c[25], c[26], c[27], c[30] = "50", valor, "1,65", pis
    c[31], c[32], c[33], c[36], c[37] = "50", valor, "7,6", cofins, conta
    return "|".join(c)


def _efd(tmp_path, nome="PISCOFINS_20250101_20250131_00000000000000_Original_20250220101010_ABC.txt"):
    lin = ["|0000|006|0|||01012025|31012025|EMPRESA|", "|0500|01012025|04|A|5|51120100001|ALUGUEL PJ||",
           # F100: aluguel (crédito, CST 50) e uma operação sem crédito (CST 70) que não entra
           "|F100|0|P1||15012025|1000,00|50|1000,00|1,65|16,50|50|1000,00|7,6|76,00|05|0|51120100001||Aluguel loja|",
           "|F100|0|P1||15012025|500,00|70|0|0|0|70|0|0|0|13|0|51110300004||VT|",
           # C500/C501/C505: energia
           "|C500|P2|06|00||1|01012025|01012025|200,00|0|0||",
           "|C501|50|200,00|04|200,00|1,65|3,30|51130100001|", "|C505|50|200,00|04|200,00|7,6|15,20|51130100001|",
           # C100/C170: revenda (fora) e uso e consumo (CFOP 1556 – entra)
           "|C100|0|1|P3|55|00|1|1|CH|01012025|01012025|300,00|",
           _c170("1", "1102", "100,00", "1,65", "7,60", "11060100001"),
           _c170("2", "1556", "200,00", "3,30", "15,20", "11060100003"),
           # F120: depreciação
           "|F120|09|1|1|1|80,00|0|50|80,00|1,65|1,32|50|80,00|7,6|6,08|51131000001||Máquinas|",
           "|9999|20|"]
    p = tmp_path / nome
    p.write_text("\n".join(lin) + "\n", encoding="latin-1")
    return p


def test_efd_creditos_por_conta(tmp_path):
    p = _efd(tmp_path)
    d, contas = efd_contribuicoes.ler_arquivo(p, "202501")
    g = efd_contribuicoes.por_conta(d)
    assert contas["51120100001"] == "ALUGUEL PJ"
    assert g.at["51120100001", "base"] == pytest.approx(1000) and g.at["51120100001", "credito"] == pytest.approx(92.5)
    assert "51110300004" not in g.index                                   # CST 70: sem crédito
    assert g.at["51130100001", "credito"] == pytest.approx(18.5)            # C501 + C505
    assert "11060100001" not in g.index                                   # C170 de revenda (1102) fica no módulo 1
    assert g.at["11060100003", "base"] == pytest.approx(200)               # C170 de uso e consumo (1556)
    assert g.at["51131000001", "credito"] == pytest.approx(7.4)
    assert efd_contribuicoes.localizar([tmp_path], 2025) == {"202501": p}


def test_modelo_dre(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Modelo DRE"
    ws.append([None])                                  # linha 1 vazia, cabeçalho na 2 (como no modelo do cliente)
    ws.append([None, "Desp", "Prov", "Ver", None, "Conta", "Descrição", 2025])
    ws.append([None, None, None, None, None, None, "Despesas de Ocupação", -150.0])
    ws.append([None, 1978, 2397, None, None, 30086, "Alugueis e Condominios", -100.0])
    ws.append([None, 1983, None, None, None, 80096, "IPTU", -50.0])
    ws.append([None, None, None, None, None, None, "Lucro Bruto (%)", "x"])
    wp = wb.create_sheet("Plano de Contas")
    wp.append(["CONTA", "DESCRIÇÃO", "CÓDIGO REDUZIDO"])
    wp.append(["51120100001", "ALUGUEL PJ", 1978]); wp.append(["51120200002", "IPTU", 1983])
    f = tmp_path / "modelo.xlsx"; wb.save(f)
    linhas, plano = dre_modelo.ler_planilha(f)
    assert list(linhas["descricao"]) == ["Despesas de Ocupação", "Alugueis e Condominios", "IPTU", "Lucro Bruto (%)"]
    r = linhas.set_index("descricao")
    assert r.at["Alugueis e Condominios", "desp"] == "1978" and r.at["Alugueis e Condominios", "prov"] == "2397" and r.at["Alugueis e Condominios", "rms"] == "30086"
    assert r.at["Lucro Bruto (%)", "pct"] == 1
    assert dict(zip(plano["reduzido"], plano["conta"]))["1983"] == "51120200002"


def test_ecd_composicao(tmp_path):
    from simulador import ecd_lancamentos as e
    assert e.chave("FF 98223-B54 (259-413) 84558324 10896-0 CENTRO DE MEDICINA HUMANA S/C") == "CENTRO DE MEDICINA HUMANA S/C"
    k = e.chave("ASSESSORIA EM SAUDE - Lançamento integração Orçamento. - REF. NF 1261 REF.SERVIÇOS MEDICOS PRESTADOS NO MÊS 05/2025",
                "ASSESSORIA EM SAUDE")
    assert k == "SERVICOS MEDICOS PRESTADOS"
    lin = ["|0000|LECD|01012025|31122025|EMPRESA|", "|I050|01012025|04|A|5|51130700014|5113|ASSESSORIA EM SAUDE|",
           "|I200|1|10012025|100,00|N|", "|I250|51130700014||100,00|D|||FF 1-B (1-2) 3 10-0 CLINICA X||",
           "|I250|21010100001||100,00|C|||FF 1-B (1-2) 3 10-0 CLINICA X||",
           "|I200|2|31122025|100,00|E|", "|I250|51130700014||100,00|C|||ENCERRAMENTO DO EXERCICIO||"]
    f = tmp_path / "ecd.txt"; f.write_text("\n".join(lin) + "\n", encoding="latin-1")
    d = e.ler_arquivo(f, {"51130700014"})
    assert len(d) == 1 and d.iloc[0]["chave"] == "CLINICA X" and d.iloc[0]["valor"] == 100.0     # sem o encerramento e sem a contrapartida
