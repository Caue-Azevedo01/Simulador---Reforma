"""Leitura e importação genéricas (qualquer cliente/ERP): números e códigos, períodos, CSV com título antes do cabeçalho,
encoding, ajustes de ERP atrás de parâmetros, cadastro por documento, EFD pelo registro 0000."""
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from simulador import banco  # noqa: E402
from simulador.config import Configuracao  # noqa: E402
from simulador.importacao import importar, periodo  # noqa: E402
from simulador.leitura import celula_texto, chave, numero, topo_csv  # noqa: E402


def _cfg(tmp_path, **params) -> Configuracao:
    d = tmp_path / "proj" / "config"
    d.mkdir(parents=True, exist_ok=True)
    (d / "parametros_gerais.csv").write_text("parametro;valor;descricao\n" + "".join(f"{k};{v};t\n" for k, v in params.items()),
                                             encoding="utf-8")
    return Configuracao(projeto=d.parent)


def test_numero_formatos_brasileiros():
    s = pd.Series(["1.500", "1.234.567", "R$ 10,00", "(5,00)", "1.234,56", "1234.56", "1,234.56", "12,5", "", "x", 1.234, None],
                  dtype=object)
    assert numero(s).tolist() == [1500.0, 1234567.0, 10.0, -5.0, 1234.56, 1234.56, 1234.56, 12.5, 0.0, 0.0, 1.234, 0.0]


def test_chave_sem_float_em_texto():
    assert [chave(v) for v in ["00123", 123.0, "123,0", " 123 ", "1.5", "1E3", "12345678901234567890", None, float("nan"), "abc"]] == \
        ["123", "123", "123", "123", "1.5", "1E3", "12345678901234567890", "", "", "ABC"]


def test_periodo_mes_invalido_e_ddmmaaaa():
    p = periodo(pd.Series(["2025-13", "2025-31", "31/13/2025", "13/2025", "2025-12-01", "01122025", "12/2025"]))
    assert p.tolist() == ["INVALIDO", "INVALIDO", "INVALIDO", "INVALIDO", "2025-12", "2025-12", "2025-12"]


def test_cabecalho_numerico_igual_nos_leitores():
    assert celula_texto(2025.0) == celula_texto(2025) == "2025" and celula_texto(None) == "" and celula_texto(" Loja ") == "Loja"


def _csv_entradas(arq: Path, titulo: bool = True, branco: bool = True, encoding: str = "utf-8"):
    linhas = (["Relatório de compras – emitido em 30/11/2026"] if titulo else []) + ([""] if branco else []) + [
        "Loja;Item;CFOP;CST PIS/COFINS;Quantidade;Valor Líquido;Valor PIS;Valor COFINS;Data de Entrada;Descrição",
        "1;100;1102;04;10;1.500,00;0;0;2025-03-10;AÇÚCAR CRISTAL 1KG",
        "1;101;1102;50;2;20,00;0,33;1,52;2025-03-11;CAFÉ 500G"]
    arq.write_text("\n".join(linhas) + "\n", encoding=encoding)
    return arq


def test_csv_com_titulo_e_linha_em_branco_antes_do_cabecalho(tmp_path):
    arq = _csv_entradas(tmp_path / "compras.csv")
    sep, enc, topo = topo_csv(arq, 20)
    assert sep == ";" and topo[1] == [] and topo[2][0] == "Loja"
    con = banco.conectar(tmp_path / "t.db")
    r = importar([arq], "entradas", con)[0]
    assert r["situacao"] == "OK" and r["linhas"] == 2
    e = banco.ler(con, "SELECT item, quantidade, vl_liquido, cst_cofins, descricao FROM entradas ORDER BY item")
    assert e["vl_liquido"].tolist() == [1500.0, 20.0] and e["cst_cofins"].tolist() == ["04", "50"]   # CST com 2 dígitos
    assert e["descricao"].iloc[0] == "AÇÚCAR CRISTAL 1KG"


def test_csv_ansi_cp1252(tmp_path):
    arq = _csv_entradas(tmp_path / "compras_ansi.csv", titulo=False, branco=False, encoding="cp1252")
    con = banco.conectar(tmp_path / "t.db")
    assert importar([arq], "entradas", con)[0]["linhas"] == 2
    assert "CAFÉ 500G" in set(banco.ler(con, "SELECT descricao FROM entradas")["descricao"])


def test_entradas_pis_cofins_numa_coluna_e_cst_padrao(tmp_path):
    df = pd.DataFrame({"Loja": ["1"], "Item": ["7"], "CFOP": [1102], "Quantidade": [1], "Valor Líquido": [10.0], "PIS/COFINS": [0.93]})
    arq = tmp_path / "compras.xlsx"
    df.to_excel(arq, index=False)
    con = banco.conectar(tmp_path / "t.db")
    assert importar([arq], "entradas", con)[0]["situacao"].startswith("ERRO")          # sem CST e sem padrão: falta a coluna
    r = importar([arq], "entradas", con, cfg=_cfg(tmp_path, cst_pis_cofins_padrao_entradas=50))[0]
    assert r["situacao"] == "OK"
    assert con.execute("SELECT cst_cofins, pis_cofins FROM entradas").fetchone() == ("50", 0.93)


def _saidas_loja_dac(arq: Path):
    lojas = ["19", "27", "35", "43", "60", "124"]
    df = pd.DataFrame({"Loja": lojas, "Data": ["2025-01-05"] * 6, "Item": ["1"] * 6, "NCM": ["", "10063021", None, "10063021", "10063021", "10063021"],
                       "UF": [None, "BA", "BA", "BA", "BA", "BA"], "Quantidade": [1] * 6, "Valor do Item": [10.0] * 6,
                       "Valor ICMS": [0.0] * 6, "Valor PIS": [0.0] * 6, "Valor COFINS": [0.0] * 6, "CFOP": [5102] * 6})
    df.to_excel(arq, index=False)
    return arq


def test_dac_da_loja_so_com_parametro(tmp_path):
    arq = _saidas_loja_dac(tmp_path / "vendas.xlsx")
    con = banco.conectar(tmp_path / "t.db")
    r = importar([arq], "saidas", con)[0]                                         # padrão: não mexe no código, só avisa
    assert set(banco.ler(con, "SELECT loja FROM saidas")["loja"]) == {"19", "27", "35", "43", "60", "124"}
    assert any("dígito verificador" in a for a in r["avisos"])
    s = banco.ler(con, "SELECT ncm, uf FROM saidas")
    assert "00000000" not in set(s["ncm"]) and "" in set(s["ncm"])                # NCM vazia continua vazia (vira NCM inválida)
    assert not s["uf"].isin(["NONE", "NAN", "NO"]).any()
    importar([arq], "saidas", con, cfg=_cfg(tmp_path, loja_digito_verificador=1))
    assert set(banco.ler(con, "SELECT loja FROM saidas")["loja"]) == {"1", "2", "3", "4", "6", "12"}


def test_rateio_de_quantidade_so_com_parametro(tmp_path):
    df = pd.DataFrame({"Loja": ["1", "1"], "Data": ["2025-01-05"] * 2, "Item": ["1", "1"], "NCM": ["10063021"] * 2, "Quantidade": [100, 100],
                       "Valor do Item": [990.0, 10.0], "Valor ICMS": [0.0] * 2, "Valor PIS": [0.0] * 2, "Valor COFINS": [0.0] * 2,
                       "CFOP": [5405, 5102]})
    arq = tmp_path / "vendas.xlsx"
    df.to_excel(arq, index=False)
    con = banco.conectar(tmp_path / "t.db")
    importar([arq], "saidas", con)
    assert banco.ler(con, "SELECT quantidade FROM saidas")["quantidade"].tolist() == [100.0, 100.0]
    importar([arq], "saidas", con, cfg=_cfg(tmp_path, ratear_quantidade_repetida=1))
    assert sorted(banco.ler(con, "SELECT quantidade FROM saidas")["quantidade"].round(6).tolist()) == [1.0, 99.0]


def test_id_das_saidas_pelo_sqlite(tmp_path):
    arq = _saidas_loja_dac(tmp_path / "vendas.xlsx")
    con = banco.conectar(tmp_path / "t.db")
    importar([arq], "saidas", con)
    importar([arq], "saidas", con, substituir=False)
    ids = [r[0] for r in con.execute("SELECT id FROM saidas ORDER BY id")]
    assert len(ids) == 12 and len(set(ids)) == 12


def test_cadastro_de_um_documento_nao_apaga_o_de_outro(tmp_path):
    from simulador import documentos
    pasta = tmp_path / "proj"
    pasta.mkdir()
    cad = tmp_path / "cadastro.xlsx"
    pd.DataFrame({"Código do Item": ["1", "2"], "Descrição": ["ARROZ TIPO 1 5KG", "FEIJAO CARIOCA 1KG"],
                  "NCM": ["10063021", "07133399"], "cClassTrib": ["200003", "200003"]}).to_excel(cad, index=False)
    cad2 = tmp_path / "cadastro2.xlsx"
    pd.DataFrame({"Código do Item": ["2"], "Descrição": ["FEIJAO CARIOCA 1KG"], "NCM": ["07133399"],
                  "cClassTrib": ["000001"]}).to_excel(cad2, index=False)
    d1 = documentos.registrar(pasta, cad, "cadastro", {}); documentos.importar_documento(pasta, d1)
    d2 = documentos.registrar(pasta, cad2, "cadastro", {}); documentos.importar_documento(pasta, d2)
    con = documentos.conectar(pasta)
    assert con.execute("SELECT COUNT(*) FROM cadastro WHERE doc_id = ?", (d1,)).fetchone()[0] == 2
    con.close()
    documentos.remover(pasta, d2)                                                  # o item 2 do primeiro documento continua
    con = documentos.conectar(pasta)
    assert con.execute("SELECT COUNT(*) FROM cadastro").fetchone()[0] == 2
    con.close()


def test_balancete_csv_cp1252_com_data_ddmmaaaa(tmp_path, monkeypatch):
    from simulador import despesas, documentos
    monkeypatch.setattr(despesas, "importar_resultado", lambda *a, **k: None)      # só a leitura do balancete (módulo 1)
    pasta = tmp_path / "proj"
    pasta.mkdir()
    bal = tmp_path / "balancete.csv"
    linhas = ["Balancete – Empresa Exemplo", "Período;Conta;Conta Superior;Descrição;Tipo;Débito;Crédito",
              "01122025;31;;RECEITAS;S;0;0", "01122025;3101;31;RECEITA REVENDA DE MERCADORIAS;A;0;10.000,00",
              "1122025;33;;CUSTO DAS MERCADORIAS VENDIDAS;S;0;0", "1122025;3301;33;CUSTO DAS MERCADORIAS;A;6.000,00;0"]
    bal.write_text("\n".join(linhas) + "\n", encoding="cp1252")
    r = documentos.importar_balancete(pasta, bal)
    assert r["meses"] == ["2025-12"] and r["totais"]["receita"] == 10000 and r["totais"]["cmv"] == 6000
    assert any("ICMS" in a for a in r["avisos"])                                    # grupo sem conta: avisa


def _efd(pasta: Path, nome: str, cnpj: str, valor: str, truncada: bool = False) -> Path:
    lin = [f"|0000|006|0|||01012025|31012025|EMPRESA|{cnpj}|BA|",
           f"|F100|0|P1||15012025|{valor}|50|{valor}|1,65|1,65|50|{valor}|7,6|7,60|05|0|51120100001||Aluguel|",
           "|C190|01|", "|M110|0|5,00|06|X1|ESTORNO - NAT: 1|01012025|"]
    if truncada:
        lin.append("|F100|0|P1||15012025|100,00|50")
    p = pasta / nome
    p.write_text("\n".join(lin) + "\n", encoding="latin-1")
    return p


def test_efd_dois_cnpjs_no_mesmo_mes_pelo_registro_0000(tmp_path):
    from simulador import efd_contribuicoes as efd
    fontes = tmp_path / "efd"
    fontes.mkdir()
    _efd(fontes, "loja_a.txt", "11111111000111", "100,00")
    _efd(fontes, "loja_b.txt", "22222222000122", "200,00", truncada=True)
    (tmp_path / "proj").mkdir()
    r = efd.importar(tmp_path / "proj", [str(fontes)], progresso=None)
    assert r["meses"] == ["202501"] and r["cnpjs"] == ["11111111000111", "22222222000122"]
    assert r["base"] == pytest.approx(300.0)                                         # um CNPJ não esconde o outro
    assert any("incompleta" in a for a in r["avisos"]) and any("C190" in a for a in r["avisos"])
    aj = efd.ler_ajustes(tmp_path / "proj")
    assert set(aj["cod_aj"]) == {"06"} and aj["valor"].sum() == pytest.approx(10.0)


def test_cclasstrib_da_tabela_oficial_e_aviso_de_desconhecido(tmp_path):
    from simulador import oficial
    from simulador.beneficios import grupos_completos
    if not oficial.disponivel():
        pytest.skip("sem a tabela oficial")
    g = grupos_completos(Configuracao()).set_index("cclasstrib")
    assert g.at["200032", "reducao"] == pytest.approx(0.6) and g.at["200032", "grupo"] == "Redução 60%"   # medicamentos (Anexo VI)
    assert "620001" not in g.index                                                   # monofásico (alíquota própria): fica de fora


def test_arvore_com_nomes_de_outro_erp():
    from simulador.arvore import ler_arvore
    df = pd.DataFrame({"SKU": [1, 2], "Família": ["MERCEARIA", "BEBIDAS"], "Sub Família": ["GRAOS", "REFRIGERANTES"],
                       "Descrição do Produto": ["ARROZ", "REFRI"], "Código NCM": ["10063021", "22021000"]})
    a = ler_arvore(df).set_index("item")
    assert a.at["1", "grupo"] == "MERCEARIA" and a.at["2", "subgrupo"] == "REFRIGERANTES"
    with pytest.raises(ValueError, match="Colunas do arquivo"):
        ler_arvore(pd.DataFrame({"X": [1], "Y": [2]}))
