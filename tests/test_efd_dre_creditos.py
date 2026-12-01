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


def _efd(tmp_path, nome="PISCOFINS_20250101_20250131_11222333000181_Original_20250220101010_ABC.txt"):
    lin = ["|0000|006|0|||01012025|31012025|EMPRESA|", "|0500|01012025|04|A|5|95000000010|ALUGUEL PJ||",
           # F100: aluguel (crédito, CST 50) e uma operação sem crédito (CST 70) que não entra
           "|F100|0|P1||15012025|1000,00|50|1000,00|1,65|16,50|50|1000,00|7,6|76,00|05|0|95000000010||Aluguel loja|",
           "|F100|0|P1||15012025|500,00|70|0|0|0|70|0|0|0|13|0|95000000009||VT|",
           # C500/C501/C505: energia
           "|C500|P2|06|00||1|01012025|01012025|200,00|0|0||",
           "|C501|50|200,00|04|200,00|1,65|3,30|95000000012|", "|C505|50|200,00|04|200,00|7,6|15,20|95000000012|",
           # C100/C170: revenda (fora) e uso e consumo (CFOP 1556 – entra)
           "|C100|0|1|P3|55|00|1|1|CH|01012025|01012025|300,00|",
           _c170("1", "1102", "100,00", "1,65", "7,60", "91000000001"),
           _c170("2", "1556", "200,00", "3,30", "15,20", "91000000002"),
           # F120: depreciação
           "|F120|09|1|1|1|80,00|0|50|80,00|1,65|1,32|50|80,00|7,6|6,08|95000000014||Máquinas|",
           "|M110|0|10,00|06|X1|ESTORNO DEVIDO A BAIXA DA MERCADORIA - NAT: 1 - NBC: 101|01012025|",
           "|9999|20|"]
    p = tmp_path / nome
    p.write_text("\n".join(lin) + "\n", encoding="latin-1")
    return p


def test_efd_creditos_por_conta(tmp_path):
    p = _efd(tmp_path)
    d, contas = efd_contribuicoes.ler_arquivo(p, "202501")
    g = efd_contribuicoes.por_conta(d)
    assert contas["95000000010"] == "ALUGUEL PJ"
    assert g.at["95000000010", "base"] == pytest.approx(1000) and g.at["95000000010", "credito"] == pytest.approx(92.5)
    assert "95000000009" not in g.index                                   # CST 70: sem crédito
    assert g.at["95000000012", "credito"] == pytest.approx(18.5)            # C501 + C505
    assert "91000000001" not in g.index                                   # C170 de revenda (1102) fica no módulo 1
    assert g.at["91000000002", "base"] == pytest.approx(200)               # C170 de uso e consumo (1556)
    assert g.at["95000000014", "credito"] == pytest.approx(7.4)
    assert efd_contribuicoes.localizar([tmp_path], 2025) == {"202501": p}


def test_modelo_dre(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Modelo DRE"
    ws.append([None])                                  # linha 1 vazia, cabeçalho na 2 (como no modelo do cliente)
    ws.append([None, "Desp", "Prov", "Ver", None, "Conta", "Descrição", 2025])
    ws.append([None, None, None, None, None, None, "Despesas de Ocupação", -150.0])
    ws.append([None, 1101, 2201, None, None, 30001, "Alugueis e Condominios", -100.0])
    ws.append([None, 1102, None, None, None, 30002, "IPTU", -50.0])
    ws.append([None, None, None, None, None, None, "Lucro Bruto (%)", "x"])
    wp = wb.create_sheet("Plano de Contas")
    wp.append(["CONTA", "DESCRIÇÃO", "CÓDIGO REDUZIDO"])
    wp.append(["95000000010", "ALUGUEL PJ", 1101]); wp.append(["95000000011", "IPTU", 1102])
    f = tmp_path / "modelo.xlsx"; wb.save(f)
    linhas, plano = dre_modelo.ler_planilha(f)
    assert list(linhas["descricao"]) == ["Despesas de Ocupação", "Alugueis e Condominios", "IPTU", "Lucro Bruto (%)"]
    r = linhas.set_index("descricao")
    assert r.at["Alugueis e Condominios", "desp"] == "1101" and r.at["Alugueis e Condominios", "prov"] == "2201" and r.at["Alugueis e Condominios", "rms"] == "30001"
    assert r.at["Lucro Bruto (%)", "pct"] == 1
    assert dict(zip(plano["reduzido"], plano["conta"]))["1102"] == "95000000011"



def test_efd_ajustes_e_arquivos_indicados(tmp_path):
    """Estornos do crédito (M110/M510) e importação só dos arquivos indicados, mesmo com retificadora mais nova na pasta."""
    p = _efd(tmp_path)
    d, _ = efd_contribuicoes.ler_arquivo(p, "202501")
    import pandas as pd
    aj = pd.DataFrame(d.attrs["ajustes"])
    assert list(aj["descricao"]) == ["ESTORNO DEVIDO A BAIXA DA MERCADORIA"] and aj["valor"].sum() == pytest.approx(10.0)
    _efd(tmp_path, "PISCOFINS_20250101_20250131_11222333000181_Retificadora_20250301101010_XYZ.txt")   # mais nova, não indicada
    sel = efd_contribuicoes.importar(tmp_path / "proj", [str(p)], progresso=None)
    assert sel["meses"] == ["202501"]
    lido = efd_contribuicoes.ler(tmp_path / "proj")
    assert set(lido["arquivo"]) == {p.name}
    assert efd_contribuicoes.ler_ajustes(tmp_path / "proj")["valor"].sum() == pytest.approx(10.0)


def _linha(descr, h, folha=True, pct=False, extra=False):
    return dict(descr=descr, h=h, folha=folha, pct=pct, sint=False, contas=[], extra=extra)


def test_hierarquia_valor_vazio_e_linha_zerada():
    """Valor do cliente vazio (NaN) conta como zero e não desfaz o subtotal; rubrica extra (config do projeto) depois da última filha
    entra no mesmo subtotal; linha do próprio modelo com valor zero depois da última filha continua fora."""
    from simulador.dre_creditos import _hierarquia
    L = [_linha("Despesas", -150.0, folha=False), _linha("Aluguel", -100.0), _linha("Sem valor", float("nan")), _linha("IPTU", -50.0),
         _linha("Rubrica extra", 0.0, extra=True), _linha("Outro bloco", -10.0, folha=False), _linha("Outra", -10.0),
         _linha("Do modelo, zerada", 0.0)]
    filhos, casado = _hierarquia(L)
    assert filhos[0] == [1, 2, 3, 4] and 0 in casado
    assert filhos[5] == [6]


def test_modelo_dre_layout_do_projeto(tmp_path):
    """Layout do modelo de DRE pela config do projeto (dre_modelo_layout.csv): outra aba e outras colunas; rótulos dos códigos."""
    from simulador.config import Configuracao
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "DRE"
    ws.append(["Cod", "Descrição", "2025"])
    ws.append([5001, "Aluguel", -100.0])
    ws.append([None, "Margem (%)", 0.1])
    wp = wb.create_sheet("Plano")
    wp.append(["CONTA", "DESCRIÇÃO", "REDUZIDO"]); wp.append(["95000000010", "ALUGUEL", 5001])
    f = tmp_path / "modelo.xlsx"; wb.save(f)
    (tmp_path / "proj" / "config").mkdir(parents=True)
    (tmp_path / "proj" / "config" / "dre_modelo_layout.csv").write_text(
        "parametro;valor\naba_modelo;DRE\naba_plano;Plano\nlinha_inicial;2\ncol_red1;A\ncol_red2;Z\ncol_red3;Z\ncol_red_anterior;Z\n"
        "col_descricao;B\ncol_valor;C\nrotulo_red1;Código\n", encoding="utf-8")
    cfg = Configuracao(projeto=tmp_path / "proj")
    linhas, plano = dre_modelo.ler_planilha(f, cfg)
    r = linhas.set_index("descricao")
    assert r.at["Aluguel", "desp"] == "5001" and r.at["Aluguel", "valor_cliente"] == -100.0 and r.at["Margem (%)", "pct"] == 1
    assert dict(zip(plano["reduzido"], plano["conta"]))["5001"] == "95000000010"
    assert dre_modelo.rotulos(cfg)[0] == "Código" and dre_modelo.rotulos()[0] == "Reduzido 1"


def test_textos_alias_e_complemento_do_projeto(tmp_path):
    """Textos genéricos por padrão; nomes do modelo e fatos do cliente pela config do projeto."""
    from simulador.config import Configuracao
    from simulador.textos_despesas import TEXTOS, alias, textos
    pj = tmp_path / "proj" / "config"; pj.mkdir(parents=True)
    (pj / "textos_despesas_alias.csv").write_text("grupo_modelo;texto\nGrupo Próprio de Manutenção;MANUTENCAO\n", encoding="utf-8")
    (pj / "textos_despesas_complemento.csv").write_text(
        "grupo;secao;posicao;texto\nHOLDING;titulo;;Despesas da controladora\nHOLDING;hoje;substituir;Fato A\nHOLDING;hoje;substituir;Fato B\n"
        "VIAGENS;reforma;1;Premissa do projeto\nUTILIDADES;atencao;;Último ponto\n", encoding="utf-8")
    cfg = Configuracao(projeto=tmp_path / "proj")
    assert alias(cfg) == {"GRUPO PROPRIO DE MANUTENCAO": "MANUTENCAO"} and alias()["UTILIDADES E ENERGIA"] == "UTILIDADES"
    t = textos(cfg)
    assert t["HOLDING"]["titulo"] == "Despesas da controladora" and t["HOLDING"]["hoje"] == ["Fato A", "Fato B"]
    assert t["VIAGENS"]["reforma"][0] == "Premissa do projeto" and t["UTILIDADES"]["atencao"][-1] == "Último ponto"
    assert TEXTOS["HOLDING"]["hoje"] != ["Fato A", "Fato B"]                       # o padrão não muda
    import re
    tudo = repr(TEXTOS)
    assert not re.search(r"(?i)omega|eletrobras|engie|supermercado|cliente informou|premissa do cliente", tudo)


def test_periodo_do_balancete():
    """Datas do balancete da ECD em vários formatos viram AAAA-MM (DDMMAAAA e MM/AAAA não viram vazio)."""
    import pandas as pd
    from simulador.despesas import _periodo
    s = pd.Series(["01012025", "31/03/2025", "01/2025", "2025-02", "2025-04-30 00:00:00", "20250501", "xx", None], dtype=object)
    assert _periodo(s).tolist()[:6] == ["2025-01", "2025-03", "2025-01", "2025-02", "2025-04", "2025-05"]
    assert _periodo(s).isna().tolist()[6:] == [True, True]
