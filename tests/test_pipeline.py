"""Testes de ponta a ponta com dados fictícios:  python -m pytest -q"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src")); sys.path.insert(0, str(RAIZ / "tests"))

from gerar_exemplo import gerar  # noqa: E402
from simulador import banco  # noqa: E402
from simulador.beneficios import processar_beneficios  # noqa: E402
from simulador.config import Configuracao  # noqa: E402
from simulador.exportacao import exportar_tudo  # noqa: E402
from simulador.importacao import importar  # noqa: E402
from simulador.simulacao import exportar_linhas, processar_resultado  # noqa: E402


@pytest.fixture(scope="module")
def ambiente(tmp_path_factory):
    pasta = tmp_path_factory.mktemp("exemplo")
    arqs = gerar(pasta)
    con = banco.conectar(pasta / "teste.db")
    for tipo in ("entradas", "saidas", "cadastro"):
        res = importar(arqs[tipo], tipo, con)
        assert all(r["situacao"] == "OK" for r in res), res
    return con, pasta


def test_importacao(ambiente):
    con, _ = ambiente
    assert con.execute("SELECT COUNT(*) FROM saidas").fetchone()[0] == 30
    assert con.execute("SELECT COUNT(*) FROM cadastro").fetchone()[0] == 10
    assert con.execute("SELECT COUNT(DISTINCT arquivo) FROM entradas").fetchone()[0] == 2


def test_beneficios(ambiente):
    con, _ = ambiente
    b = processar_beneficios(con, Configuracao(), "cadastro").set_index("item")
    assert b.loc["1008", "situacao"] == "BENEFICIO_NAO_APROVEITADO"  # banana (Anexo XV) cadastrada no padrão
    assert b.loc["1009", "situacao"] in ("BENEFICIO_SEM_LASTRO", "REDUCAO_INCOERENTE")
    assert b.loc["1005", "situacao"] == "OK_PADRAO"
    assert b.loc["1006", "categoria_is"] == "Bebidas Açucaradas" and b.loc["1010", "categoria_is"] == "Cigarros e cigarrilhas"
    assert b.loc["1006", "aliquota_is"] == pytest.approx(0.026) and b.loc["1010", "aliquota_is"] == pytest.approx(0.667)   # MP 1.399/2026
    assert b.loc["1001", "grupo"] == "Alíquota Zero"


def test_resultado_identidades(ambiente):
    con, _ = ambiente
    processar_resultado(con, Configuracao())
    tot = banco.ler(con, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano").set_index("ano")
    # 2025 = margem atual (receita líquida − CMV) e receita líquida do ano-base
    s = banco.ler(con, "SELECT SUM(s.valor_liquido) rl, SUM(c.cliq + c.pcnc + c.ipi) cmv FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id WHERE c.com_custo = 1")
    assert tot.loc[2025, "receita_liquida"] == pytest.approx(s.rl[0], abs=0.5)  # diferença só de arredondamento de centavos da planilha
    assert tot.loc[2025, "lucro_bruto"] == pytest.approx(s.rl[0] - s.cmv[0], abs=0.5)
    # linearidade: soma por grupo = total, todos os anos
    g = banco.ler(con, "SELECT ano, SUM(lucro_bruto) lb FROM resultado_agregado WHERE dimensao='grupo' GROUP BY ano").set_index("ano")
    assert np.allclose(g["lb"], tot["lucro_bruto"])
    # 2026 é neutro (teste compensável) e 2033 sem ICMS/PIS-COFINS
    assert tot.loc[2026, "lucro_bruto"] == pytest.approx(tot.loc[2025, "lucro_bruto"])
    assert tot.loc[2033, "icms_debito"] == 0 and tot.loc[2033, "pis_cofins_debito"] == 0
    assert tot.loc[2027, "imposto_seletivo"] > 0 and tot.loc[2025, "imposto_seletivo"] == 0
    # conferências da DRE = 0
    dre = banco.ler(con, "SELECT linha, valor FROM dre WHERE linha LIKE 'Conferência%'")
    assert dre["valor"].abs().max() < 0.01


def test_exportacao(ambiente):
    con, pasta = ambiente
    arqs = exportar_tudo(con, pasta / "saida") + exportar_linhas(con, Configuracao(), [2025, 2033], pasta / "saida")
    assert all(a.exists() and a.stat().st_size > 0 for a in arqs)


def test_planilha_modelo(tmp_path):
    """O modelo vazio traz exatamente as colunas do layout e é reconhecido pela importação (aba certa por tipo)."""
    import openpyxl
    from simulador.leitura import mapear_colunas
    from simulador.modelo import gerar_modelos_na_pasta
    arqs = gerar_modelos_na_pasta(tmp_path)
    assert len(arqs) == 4 and all(a.exists() for a in arqs)
    lay = Configuracao().layouts()
    wb = openpyxl.load_workbook(arqs[0], read_only=True)
    assert wb.sheetnames == ["Instruções", "Entradas", "Saídas", "Cadastro"]
    for tipo in ("entradas", "saidas", "cadastro"):
        cab = [c.value for c in next(wb[lay[tipo]["aba_modelo"]].iter_rows(max_row=1))]
        mapa, faltando = mapear_colunas(cab, lay[tipo]["campos"])
        assert not faltando and len(mapa) == len(lay[tipo]["campos"])


def test_reconhecimento(tmp_path):
    """O painel identifica o tipo de cada planilha pelas colunas; o modelo vazio não conta como documento."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador.modelo import gerar_modelos_na_pasta
    from simulador.reconhecimento import reconhecer
    arqs = gerar_ex(tmp_path / "ex")
    for tipo, lista in arqs.items():
        for a in lista:
            assert reconhecer(a)["tipos"] == [tipo], a
    vazio = gerar_modelos_na_pasta(tmp_path / "modelos")[0]
    assert reconhecer(vazio)["tipos"] == []
    assert reconhecer(RAIZ / "README.md")["tipos"] == []


def _projeto_importado(pasta, arqs, politica="cadastro"):
    """Como o painel: cada arquivo tem as colunas conferidas (reconhecimento automático), é registrado e importado no dados.db."""
    import json
    from simulador import documentos
    from simulador.reconhecimento import detalhar
    itens = []
    for t, lista in arqs.items():
        for a in lista:
            mapa = detalhar(a, t)["mapa"]
            doc = documentos.registrar(pasta, a, t, mapa)
            assert documentos.importar_documento(pasta, doc)["situacao"] == "OK"
            itens.append(dict(arquivo=Path(a).name, origem=str(a), tipos=[t], usar=True, doc_id=doc, mapeamento={t: mapa}))
    (pasta / "projeto.json").write_text(json.dumps(dict(nome="Teste", itens=itens, politica=politica)), encoding="utf-8")
    return itens


def test_tarefas_painel(tmp_path):
    """Fluxo do painel: projeto.json -> processar (banco + resumo.json) -> exportar Excel."""
    import json
    import openpyxl
    from gerar_exemplo import gerar as gerar_ex
    from simulador import tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    arqs = gerar_ex(tmp_path / "originais")
    itens = _projeto_importado(pasta, arqs)
    assert not (pasta / "arquivos").exists()          # o original não é copiado para o projeto: os dados ficam no dados.db
    assert tarefas.processar(pasta) == 0
    r = json.loads((pasta / "resumo.json").read_text(encoding="utf-8"))
    assert [a["ano"] for a in r["anos"]] == list(range(2025, 2034))
    assert r["beneficios"]["kpis"]["oportunidades"]["itens"] == 1
    destino = tmp_path / "Relatório.xlsx"
    assert tarefas.exportar(pasta, destino, pptx=True) == 0
    wb = openpyxl.load_workbook(destino, read_only=True)
    assert {"Resumo", "DRE", "Por tipo mercadológico", "Por item", "Benefícios", "Premissas", "Memória de cálculo",
            "Share e elasticidade"} <= set(wb.sheetnames)
    from pptx import Presentation
    deck = Presentation(str(destino.with_suffix(".pptx")))
    assert len(deck.slides) >= 12   # capa, premissas, resultados, próximos passos e encerramento
    for i, sl in enumerate(deck.slides, 1):   # nada passa da borda do slide
        for sh in sl.shapes:
            assert sh.left >= 0 and sh.top >= 0 and sh.left + sh.width <= deck.slide_width and sh.top + sh.height <= deck.slide_height, \
                (i, sh.name)
    # Cadastro é opcional: sem ele o sistema enquadra pela NCM das vendas
    sem_cadastro = dict(nome="Teste", itens=[i for i in itens if i["tipos"] != ["cadastro"]])
    (pasta / "projeto.json").write_text(json.dumps(sem_cadastro), encoding="utf-8")
    assert tarefas.processar(pasta) == 0
    # sem Saídas não há simulação
    sem_saidas = dict(nome="Teste", itens=[i for i in itens if i["tipos"] != ["saidas"]])
    (pasta / "projeto.json").write_text(json.dumps(sem_saidas), encoding="utf-8")
    assert tarefas.processar(pasta) == 2
    # meses selecionados: só as vendas desses meses; mês sem venda -> erro
    (pasta / "projeto.json").write_text(json.dumps(dict(nome="Teste", itens=itens)), encoding="utf-8")
    assert tarefas.processar(pasta, ["2025-12"]) == 0
    assert json.loads((pasta / "resumo.json").read_text(encoding="utf-8"))["periodos_selecionados"] == ["2025-12"]
    assert tarefas.processar(pasta, ["2019-01"]) == 3
    # remover o documento apaga as linhas dele do banco
    from simulador import documentos
    doc_saidas = next(i["doc_id"] for i in itens if i["tipos"] == ["saidas"])
    documentos.remover(pasta, doc_saidas)
    assert not documentos.resumo_meses(pasta).query("tipo == 'saidas'").shape[0]


def test_imposto_seletivo_mp_1399():
    """MP 1.399/2026: alíquota final (inicial × fator) por NCM, exceções e início em 02/02/2027 (janeiro sem IS e com IPI)."""
    from simulador.beneficios import classificar_is
    from simulador.simulacao import calcular_ano
    cfg = Configuracao()
    ncm = pd.Series(["22030000", "22042100", "22041000", "22084000", "22082000", "24022000", "24031900", "88026000", "88023000", "89033200", "22029900"])
    cat, aliq = classificar_is(ncm, pd.Series([""] * len(ncm)), cfg.imposto_seletivo())
    assert aliq.round(4).tolist() == [0.042, 0.16, 0.08, 0.2, 0.24, 0.667, 0.375, 0.0, 0.068, 0.12, 0.0]
    assert cat[7] == "" and cat[10] == ""                     # 8802.60.00 e 2202.99.00 fora do IS
    p = cfg.parametros_anos().set_index("ano")
    assert p.loc[2027, "is_mes_inicio"] == 2 and p.loc[2028, "is_mes_inicio"] == 1
    b = pd.DataFrame(dict(red=[0.0, 0.0], rb=[100.0, 100.0], di=[0.0, 0.0], dp=[0.0, 0.0], dpc=[0.0, 0.0], rl=[100.0, 100.0], cliq=[50.0, 50.0],
                          pcnc=[0.0, 0.0], ci=[0.0, 0.0], cpc=[0.0, 0.0], ipi=[5.0, 5.0], aliquota_is=[0.1, 0.1], mes_venda=[1, 2],
                          base_is=["custo", "custo"], perc_base_is=[1.0, 1.0], is_especifica=[0.0, 0.0], vintenas=[0.0, 0.0]))
    r27, r28 = calcular_ano(b, p.loc[2027]), calcular_ano(b, p.loc[2028])
    assert r27["imposto_seletivo"].tolist() == [0.0, 5.0] and r27["ipi_custo"].tolist() == [5.0, 0.0]   # janeiro: IPI; fevereiro: IS
    assert r28["imposto_seletivo"].tolist() == [5.0, 5.0] and r28["ipi_custo"].tolist() == [0.0, 0.0]
    # cigarros (regime do art. 212-B): 66,7% sobre 15% do preço de varejo + R$ 3,50 por vintena (maço)
    tis = cfg.imposto_seletivo().set_index("categoria").loc["Cigarros e cigarrilhas"]
    assert (tis["base_calculo"], tis["percentual_base"], tis["especifica_rs"]) == ("varejo", 0.15, 3.5)
    c = b.iloc[[1]].assign(rb=10.0, cliq=6.0, aliquota_is=0.667, base_is="varejo", perc_base_is=0.15, is_especifica=3.5, vintenas=2.0)
    assert calcular_ano(c, p.loc[2028])["imposto_seletivo"][0] == pytest.approx(0.667 * 0.15 * 10.0 + 3.5 * 2)
    from simulador.simulacao import macos_por_unidade
    assert macos_por_unidade(pd.Series(["CIG ROTHMANS BLUE BOX", "CIG KENT PCT 10", "CIG X C/10 MACOS", "CIG MACO 20UN", None])).tolist() == \
        [1.0, 10.0, 10.0, 1.0, 1.0]


def test_excluir_item_da_simulacao(tmp_path):
    """Item excluído some de benefícios e resultado; a atualização parcial bate com o processamento completo; dá para restaurar."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0

    def numeros():
        c = tarefas.abrir_resultado(pasta)
        agg = banco.ler(c, "SELECT dimensao, chave, ano, linhas, receita_bruta, lucro_bruto, tributo_recolher FROM resultado_agregado")
        itens = set(banco.ler(c, "SELECT item FROM beneficios")["item"])
        c.close()
        return agg.sort_values(["dimensao", "chave", "ano"]).reset_index(drop=True), itens

    base, itens = numeros()
    x = sorted(itens)[0]
    documentos.excluir_itens(pasta, [dict(item=x, descricao="teste")], "linha indevida")
    assert tarefas.revisar(pasta) == 0                       # atualização parcial
    parcial, itens_p = numeros()
    assert x not in itens_p and x not in set(parcial.query("dimensao == 'item'")["chave"])
    assert parcial.query("dimensao == 'total'")["receita_bruta"].sum() < base.query("dimensao == 'total'")["receita_bruta"].sum()
    assert documentos.itens_excluidos(pasta)["aplicado_em"].notna().all()
    assert tarefas.processar(pasta) == 0                     # completo dá o mesmo
    completo, _ = numeros()
    pd.testing.assert_frame_equal(parcial, completo, check_dtype=False, atol=1e-6)
    documentos.restaurar_itens(pasta, [x])
    assert tarefas.revisar(pasta) == 8                       # restaurar exige o processamento completo (custo do item)
    assert tarefas.processar(pasta) == 0
    volta, itens_v = numeros()
    assert x in itens_v and documentos.itens_excluidos(pasta).empty
    pd.testing.assert_frame_equal(volta, base, check_dtype=False, atol=1e-6)


def test_triagem_antes_de_processar(tmp_path):
    """Etapa 1 (triagem): só benefícios, sem tocar no resultado; a etapa 2 (processar) aplica as revisões e descarta a triagem."""
    import json
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.triagem(pasta) == 0
    assert not (pasta / "simulador.db").exists()
    t = json.loads((pasta / "triagem.json").read_text(encoding="utf-8"))
    assert t["beneficios"]["itens"] == 10 and t["pendentes"] == len([x for x in t["beneficios"]["destaques"]])
    con = banco.conectar(pasta / "triagem.db", base=False)
    x = banco.ler(con, "SELECT * FROM beneficios WHERE situacao NOT IN ('OK_PADRAO','OK_BENEFICIO','SISTEMA_BENEFICIO','SISTEMA_PADRAO')").iloc[0]
    con.close()
    documentos.gravar_revisao(pasta, x["item"], "000001", "triagem")
    assert tarefas.triagem(pasta) == 0                    # revisão já entra na avaliação
    assert json.loads((pasta / "triagem.json").read_text(encoding="utf-8"))["pendentes"] == t["pendentes"] - 1
    assert tarefas.processar(pasta) == 0
    assert not (pasta / "triagem.db").exists() and not (pasta / "triagem.json").exists()
    con = tarefas.abrir_resultado(pasta)
    assert con.execute("SELECT situacao FROM beneficios WHERE item = ?", (x["item"],)).fetchone()[0] == "REVISADO"
    con.close()
    assert tarefas.triagem(pasta, ["2019-01"]) == 3


def test_uf_da_loja(tmp_path):
    """UF da loja pelas operações internas (compra CFOP 1xxx); a UF do fornecedor de fora (2xxx) e a do cliente não contam."""
    from simulador import documentos
    from simulador.importacao import completar_uf
    con = documentos.conectar(tmp_path)
    con.executemany("INSERT INTO entradas(loja, cfop, uf) VALUES (?, ?, ?)",
                    [("1", "1102", "BA")] * 3 + [("1", "2102", "SP")] * 10 + [("2", "1403", "SE")] + [("2", "2403", "PE")] * 5)
    con.executemany("INSERT INTO saidas(loja, cfop, uf, receita_bruta) VALUES (?, ?, ?, ?)",
                    [("1", "5102", "", 10.0), ("1", "6102", "ES", 5.0), ("2", "5405", "", 7.0), ("3", "5102", "", 1.0)])
    con.commit()
    completar_uf(con, "")
    assert dict(con.execute("SELECT loja || '-' || cfop, uf FROM saidas").fetchall()) == {"1-5102": "BA", "1-6102": "BA", "2-5405": "SE", "3-5102": ""}
    con.close()
    documentos.informar_lojas_uf(tmp_path, {"3": "BA", "2": "BA"})            # informada pelo usuário prevalece
    assert documentos.lojas_uf_informadas(tmp_path) == {"2": "BA", "3": "BA"}
    documentos.informar_lojas_uf(tmp_path, {"2": ""})                         # vazia: volta à das operações internas
    assert documentos.lojas_uf(tmp_path).set_index("loja")["uf"].to_dict() == {"1": "BA", "2": "SE", "3": "BA"}


def test_revisao_itens(tmp_path):
    """Revisão de itens no painel: a atualização parcial (só os itens revisados) dá o mesmo resultado que processar tudo de novo."""
    import json
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    con = banco.conectar(pasta / "simulador.db", base=False)
    ben = banco.ler(con, "SELECT item, descricao, ncm, faturamento, cclasstrib_final, situacao FROM beneficios WHERE faturamento > 0 ORDER BY faturamento DESC")
    con.close()
    x, y = ben.iloc[0], ben.iloc[1]
    novo_x = "200003" if x["cclasstrib_final"] == "000001" else "000001"
    documentos.gravar_revisao(pasta, x["item"], novo_x, "teste", x["descricao"], x["ncm"], x["faturamento"], x["cclasstrib_final"], x["situacao"])
    documentos.gravar_revisao(pasta, y["item"], y["cclasstrib_final"], "confirmado")      # confirma o do sistema: não muda o número
    assert documentos.revisoes(pasta)["aplicado_em"].isna().all()
    assert tarefas.revisar(pasta) == 0
    assert documentos.revisoes(pasta)["aplicado_em"].notna().all()

    def numeros():
        c = tarefas.abrir_resultado(pasta)
        agg = banco.ler(c, "SELECT dimensao, chave, ano, linhas, receita_bruta, lucro_bruto, tributo_recolher, margem_bruta FROM resultado_agregado")
        b = banco.ler(c, "SELECT item, cclasstrib_final, situacao FROM beneficios").set_index("item")
        dre = banco.ler(c, "SELECT linha, ano, valor FROM dre")
        c.close()
        return agg.sort_values(["dimensao", "chave", "ano"]).reset_index(drop=True), b, dre.sort_values(["linha", "ano"]).reset_index(drop=True)

    parcial, b, dre_p = numeros()
    assert b.loc[x["item"], "cclasstrib_final"] == novo_x and b.loc[x["item"], "situacao"] == "REVISADO"
    assert b.loc[y["item"], "situacao"] == "REVISADO"
    r = json.loads((pasta / "resumo.json").read_text(encoding="utf-8"))
    assert r["beneficios"]["kpis"]["revisados"]["itens"] == 2 and "revisado_em" in r
    assert tarefas.processar(pasta) == 0                  # processar tudo de novo aplica as mesmas revisões
    completo, _, dre_c = numeros()
    pd.testing.assert_frame_equal(parcial, completo, check_dtype=False, atol=1e-6)
    pd.testing.assert_frame_equal(dre_p, dre_c, check_dtype=False, atol=1e-6)
    # desfazer a revisão volta o item ao enquadramento do sistema
    documentos.desfazer_revisao(pasta, x["item"])
    assert tarefas.revisar(pasta) == 0
    _, b, _ = numeros()
    assert b.loc[x["item"], "cclasstrib_final"] == x["cclasstrib_final"]
    assert x["item"] not in set(documentos.revisoes(pasta)["item"])


def test_cnpj_periodo_csv_utf8(tmp_path):
    """CNPJ no lugar de Loja, CSV UTF-8 com acentos no cabeçalho, períodos em formatos variados e conferência da base."""
    import pandas as pd
    from simulador.importacao import conferir_base, periodo
    assert periodo(pd.Series(["2025-12", "12/2025", "01/12/2025", "20251201", "Dezembro/2025", pd.Timestamp("2025-12-05"), "", "xx"])).tolist() ==         ["2025-12"] * 6 + ["", "INVALIDO"]
    cfg = Configuracao(); lay = cfg.layouts()
    nome = lambda t, k: lay[t]["campos"][k]["modelo"]
    ent = pd.DataFrame({nome("entradas", "cnpj"): ["12.345.678/0001-90"], nome("entradas", "periodo"): ["2025-11-10"], nome("entradas", "item"): ["1"],
                        nome("entradas", "cfop"): ["1102"], nome("entradas", "cst_cofins"): ["50"], nome("entradas", "quantidade"): ["10"],
                        nome("entradas", "vl_liquido"): ["100,00"], nome("entradas", "icms"): ["18,00"], nome("entradas", "pis"): ["1,65"], nome("entradas", "cofins"): ["7,60"]})
    sai = pd.DataFrame({nome("saidas", "cnpj"): ["12345678000190"], nome("saidas", "periodo"): ["12/2025"], nome("saidas", "uf"): ["BA"], nome("saidas", "item"): ["1"], nome("saidas", "ncm"): ["10063021"],
                        nome("saidas", "quantidade"): ["5"], nome("saidas", "vl_item"): ["100,00"], nome("saidas", "icms"): ["18,00"],
                        nome("saidas", "pis"): ["1,65"], nome("saidas", "cofins"): ["7,60"]})
    (tmp_path / "e.csv").write_text(ent.to_csv(sep=";", index=False), encoding="utf-8-sig")   # "CSV UTF-8" do Excel
    (tmp_path / "s.csv").write_text(sai.to_csv(sep=";", index=False), encoding="utf-8")
    con = banco.conectar(tmp_path / "t.db")
    assert importar([tmp_path / "e.csv"], "entradas", con)[0]["situacao"] == "OK"
    r = importar([tmp_path / "s.csv"], "saidas", con)[0]
    assert r["situacao"] == "OK" and any("CNPJ" in a for a in r["avisos"])
    assert con.execute("SELECT loja, periodo FROM saidas").fetchone() == ("12345678000190", "2025-12")
    assert con.execute("SELECT loja, periodo FROM entradas").fetchone() == ("12345678000190", "2025-11")
    av = conferir_base(con)
    assert not any("NENHUMA loja" in a for a in av)          # mesmo CNPJ com e sem máscara casa
    con.execute("UPDATE entradas SET loja = '99'"); assert any("NENHUMA loja" in a for a in conferir_base(con))


def test_processar_mantem_versao_anterior_ate_gerar(tmp_path, monkeypatch):
    """Reprocessar: verifica a versão anterior e o espaço; com espaço, a anterior só é trocada no fim (falha no meio não a perde).
    Sem espaço nem para uma versão, não apaga nada."""
    import json
    from gerar_exemplo import gerar as gerar_ex
    from simulador import tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    antes = (pasta / "resumo.json").read_text(encoding="utf-8"); tam = (pasta / "simulador.db").stat().st_size
    assert json.loads(antes)["base"]["meses"] == 1
    import shutil
    from collections import namedtuple
    uso = namedtuple("uso", "total used free")
    real = shutil.disk_usage
    monkeypatch.setattr(tarefas.shutil, "disk_usage", lambda p: uso(10**12, 10**12, 1000))     # disco sem espaço: nada é apagado
    assert tarefas.processar(pasta) == 5
    assert (pasta / "resumo.json").read_text(encoding="utf-8") == antes and (pasta / "simulador.db").stat().st_size == tam
    monkeypatch.setattr(tarefas.shutil, "disk_usage", real)
    monkeypatch.setattr(tarefas, "processar_resultado", lambda *a, **k: (_ for _ in ()).throw(RuntimeError("falha simulada")))
    assert tarefas.processar(pasta) == 4                    # falhou no meio: a versão anterior continua lá
    assert (pasta / "resumo.json").read_text(encoding="utf-8") == antes and (pasta / "simulador.db").exists()
    assert not list(pasta.glob("simulador.novo*.db"))       # o banco novo incompleto foi apagado


def test_enquadramento_pelo_sistema_sem_cadastro(tmp_path):
    """Sem planilha de Cadastro: itens tirados das Saídas e cClassTrib definido pelo sistema pela NCM (prefixo mais longo)."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador.beneficios import regra_por_ncm
    import pandas as pd
    arqs = gerar_ex(tmp_path / "ex")
    con = banco.conectar(tmp_path / "s.db")
    for t in ("entradas", "saidas"):
        importar(arqs[t], t, con)
    b = processar_beneficios(con, Configuracao()).set_index("item")      # política padrão = sistema
    assert b.loc["1008", "situacao"] == "SISTEMA_BENEFICIO" and b.loc["1008", "grupo"] == "Alíquota Zero"   # banana, Anexo XV
    assert b.loc["1001", "cclasstrib_final"] == "200003"                                                    # arroz, Anexo I
    assert b.loc["1005", "situacao"] == "SISTEMA_PADRAO" and b.loc["1005", "cclasstrib_final"] == "000001"  # cerveja
    assert b.loc["1009", "cclasstrib_final"] == "000001"     # biscoito: cadastro dizia 200034, mas a NCM não tem regra
    assert b.loc["1001", "descricao"] == "ARROZ TIPO 1 5KG"  # descrição vinda das vendas
    processar_resultado(con, Configuracao())
    # regra por prefixo: uma regra de 4 dígitos vale para todas as NCMs da posição; a de 8 dígitos tem prioridade
    regras = pd.DataFrame({"ncm": ["0201", "02013000"], "cclasstrib": ["200003", "200034"], "conflito": ["", ""]})
    ct, _ = regra_por_ncm(pd.Series(["02012010", "02013000", "03011100"]), regras)
    assert ct.tolist() == ["200003", "200034", ""]


def test_regras_anexos_lc214():
    """Tabela oficial (Anexos I, VII, VIII e XV): exceções e condições pela descrição."""
    from simulador.beneficios import regra_por_ncm
    from simulador.config import Configuracao
    casos = [("10063021", "ARROZ TIPO 1", "200003"), ("02074300", "FOIE GRAS", "000001"), ("03044100", "FILE SALMAO", "000001"),
             ("03048900", "FILE ATUM CONG", "000001"), ("03048900", "FILE MERLUZA", "200003"), ("08039000", "BANANA PRATA", "200014"),
             ("07108000", "SHIMEJI CONG", "200034"), ("07108000", "MIX LEGUMES", "200014"), ("19059090", "PAO FRANCES KG", "200003"),
             ("19059090", "BOLO CENOURA", ""), ("22029900", "BEBIDA LACTEA", "200034"), ("22029900", "BEB LAC OLA 1L", "200034"), ("04090000", "MEL", "200034"), ("22029900", "ENERGETICO", ""),
             ("08022200", "AVELA", "000001"), ("03061100", "LAGOSTA", "000001"), ("34011190", "SABONETE", "200035"), ("15079011", "OLEO SOJA", "200034")]
    d = pd.DataFrame(casos, columns=["ncm", "desc", "esperado"])
    ct, _ = regra_por_ncm(d["ncm"], Configuracao().regras_anexos(), d["desc"])
    assert list(ct) == list(d["esperado"])


def test_premissas_custo_entradas_estudo():
    """Casos reais de compras (abr/2025): ST com ICMS pela alíquota interna, ST retido no custo."""
    from simulador.custo import premissas_entradas
    e = pd.DataFrame({"loja": ["1", "1", "1", "30"], "cfop": ["1403", "1403", "1102", "1403"], "uf": ["", "", "", ""],
                      "vl_contabil": [655.2, 1526.42, 4079.52, 1000.0], "cst_icms": ["060", "060", "020", "060"],
                      "aliq_icms": [0.205, 20.5, 20.5, 0.0], "icms_st": [0.0, 74.42, 0.0, 0.0], "icms": [0.0, 0.0, 491.91, 0.0],
                      "ipi": [0.0, 0.0, 0.0, 0.0], "pis_cofins": [60.606, 106.77645, 331.850225, 0.0], "vl_liquido": [np.nan] * 4})
    r = premissas_entradas(e, {"30": "SE"}, Configuracao().aliquota_icms_uf())
    assert np.allclose(r["vl_liquido"], [460.278, 1121.98355, 3255.759775, 810.0], atol=0.01)   # SE: 19% sem alíquota no item
    assert np.allclose(r["icms"], [134.316, 297.66, 491.91, 190.0], atol=0.01)


def test_colunas_por_sugestao_e_conferencia(tmp_path):
    """Planilha com nomes de outro ERP (FISI_ITE, FISI_DCR…): sugestão pelas palavras do nome e pelo conteúdo, loja
    indicada na conferência e importação com as colunas confirmadas."""
    from simulador.importacao import importar
    from simulador.reconhecimento import detalhar, reconhecer
    descr = ["ARROZ TIPO 1 5KG", "FEIJAO CARIOCA 1KG", "OLEO SOJA PET 900ML", "LEITE UHT INTEGRAL 1L", "CAFE TORRADO 500G"] * 4
    df = pd.DataFrame({"FISC_ORG": [10] * 20, "FISC_EST": ["BA"] * 20, "FISC_DATA": ["2025-12-05"] * 20,
                       "FISI_ITE": [1001, 1002, 1003, 1004, 1005] * 4, "FISI_CFO": [1102] * 20, "FISI_DCR": descr,
                       "FISI_QTD_FAT": [1] * 20, "FISI_QTD_UNI": [12] * 20, "FISI_CTB_VAL": [120.0] * 20, "FISI_ICM_CST": [0] * 20,
                       "FISI_ICM_ALQ": [20.5] * 20, "FISI_ICM_VAL": [24.6] * 20, "FISI_IPI_VAL": [0.0] * 20, "FISI_PIS_CST": [50] * 20,
                       "FISI_PIS_VAL": [1.98] * 20, "FISI_COF_CST": [50] * 20, "FISI_COF_VAL": [9.12] * 20})
    arq = tmp_path / "relatorio erp.xlsx"
    df.to_excel(arq, index=False)
    r = reconhecer(arq)
    assert r["provavel"] == "entradas" and r["faltando"] == ["loja"] and not r["tipos"]   # CFOP 1xxx: entrada, nunca Cadastro
    d = detalhar(arq, "entradas")
    assert d["mapa"]["item"] == "FISI_ITE" and d["mapa"]["descricao"] == "FISI_DCR" and d["mapa"]["quantidade"] == "FISI_QTD_UNI"
    assert d["mapa"]["cst_cofins"] == "FISI_COF_CST" and d["mapa"]["vl_contabil"] == "FISI_CTB_VAL" and d["origem"]["item"] == "sugestão"
    con = banco.conectar(tmp_path / "t.db")
    res = importar([arq], "entradas", con, mapas={str(arq): {"loja": "FISC_ORG"}})
    assert res[0]["situacao"] == "OK" and res[0]["linhas"] == 20
    e = banco.ler(con, "SELECT loja, item, vl_contabil, icms FROM entradas")
    assert set(e["loja"]) == {"10"} and e["vl_contabil"].sum() == 2400.0


def test_descricao_pelo_conteudo_e_cclasstrib_opcional():
    from simulador.leitura import mapear_detalhado
    campos = Configuracao().layouts()["cadastro"]["campos"]
    am = {"A": ["1001", "1002", "1003"], "B": ["ARROZ TIPO 1 5KG", "FEIJAO CARIOCA 1KG", "OLEO SOJA PET 900ML"], "C": ["10063021", "07133399", "15079011"]}
    mapa, faltando, origem = mapear_detalhado(["CODIGO", "B", "C"], campos, am)
    assert mapa["descricao"] == "B" and origem["descricao"] == "conteúdo" and mapa["ncm"] == "C"
    assert "cclasstrib" not in faltando     # a ferramenta enquadra: cClassTrib não é obrigatório


def test_loja_origem_destino_da_nota():
    """Relatórios com origem/destino da nota: nas Entradas a loja é o destino (origem = fornecedor);
    nas Saídas a loja é a origem (destino = cliente)."""
    from simulador.leitura import mapear_detalhado
    lay = Configuracao().layouts()
    cab = ["FISC_ORG", "FISC_DST", "FISC_EST", "FISC_DATA", "NCM", "FISI_ITE", "FISI_DCR", "FISI_CFO"]
    assert mapear_detalhado(cab, lay["entradas"]["campos"])[0]["loja"] == "FISC_DST"
    assert mapear_detalhado(cab, lay["saidas"]["campos"])[0]["loja"] == "FISC_ORG"


def test_custo_pela_compra_mais_recente():
    """Venda de mar/2025: usa a compra de mar; sem compra em mar, volta mês a mês até a mais recente (inclusive do ano anterior)."""
    from simulador.custo import custo_por_mes
    e = pd.DataFrame({"loja": ["1", "1", "1", "2"], "item": ["A", "A", "B", "C"], "periodo": ["2025-03", "2025-01", "2024-11", "2025-02"],
                      "quantidade": [10, 10, 5, 4], "vl_liquido": [100.0, 50.0, 40.0, 20.0], "icms": [0.0] * 4, "ipi": [0.0] * 4,
                      "pis_cofins": [0.0] * 4, "pc_sem_credito": [0.0] * 4})
    s = pd.DataFrame({"id": [1, 2, 3, 4, 5], "loja": ["1", "1", "1", "3", "1"], "item": ["A", "A", "B", "C", "D"],
                      "periodo": ["2025-03", "2025-02", "2025-03", "2025-03", "2025-03"], "quantidade": [1] * 5})
    r = custo_por_mes(s, e).set_index("id")
    assert r.loc[1, "custo_unit"] == 10.0 and r.loc[1, "meses_antes"] == 0          # compra do próprio mês
    assert r.loc[2, "custo_unit"] == 5.0 and r.loc[2, "meses_antes"] == 1           # fev sem compra: usa jan, não a de mar (futura)
    assert r.loc[3, "custo_unit"] == 8.0 and r.loc[3, "meses_antes"] == 4           # volta até nov/2024
    assert r.loc[4, "status_custo"].startswith("Só item") and r.loc[4, "custo_unit"] == 5.0   # loja 3 sem compra: média da empresa
    assert 5 not in r.index                                                          # item sem nenhuma compra
    assert custo_por_mes(s, e, janela=3).set_index("id").index.tolist().count(3) == 0      # limite de 3 meses


def test_tipo_e_periodo_pelo_nome_do_arquivo(tmp_path):
    from simulador.importacao import importar
    from simulador.leitura import periodo_pelo_nome, tipo_pelo_nome
    from simulador.reconhecimento import reconhecer
    assert tipo_pelo_nome("COMPRAS DEZEMBRO.2025 (DTALANCAMENTO).xlsx") == "entradas"
    assert tipo_pelo_nome("VENDAS 04.25-NFCE.xlsx") == "saidas" and tipo_pelo_nome("Cadastro produtos.xlsx") == "cadastro"
    assert periodo_pelo_nome("VENDAS 01 a 03.25-NFCE.xlsx") == {"ini": "2025-01", "fim": "2025-03"}
    assert periodo_pelo_nome("Consolidado Aquisições Abr-Dez 2025.xlsx") == {"ini": "2025-04", "fim": "2025-12"}
    assert periodo_pelo_nome("01.2024") == {"ini": "2024-01", "fim": "2024-01"}
    assert periodo_pelo_nome("Relatorio entradas 2024.xlsx") == {"ini": "2024-01", "fim": "2024-12"}
    # compras de um mês, sem coluna de data e sem CFOP de compra no nome da coluna: tipo e mês vêm do nome
    df = pd.DataFrame({"Loja": ["1"] * 3, "Código do Item": ["A", "B", "C"], "CFOP": [1102] * 3, "CST PIS/COFINS": [50] * 3,
                       "Quantidade": [1, 2, 3], "Valor Líquido": [10.0, 20.0, 30.0], "Valor PIS": [0.0] * 3, "Valor COFINS": [0.0] * 3})
    arq = tmp_path / "Compras 04.25.xlsx"
    df.to_excel(arq, index=False)
    r = reconhecer(arq)
    assert r["tipos"] == ["entradas"] and r["periodo_nome"] == {"ini": "2025-04", "fim": "2025-04"}
    con = banco.conectar(tmp_path / "t.db")
    res = importar([arq], "entradas", con)
    assert res[0]["situacao"] == "OK" and any("Período pelo nome" in a for a in res[0]["avisos"])
    assert set(banco.ler(con, "SELECT periodo FROM entradas")["periodo"]) == {"2025-04"}
    # nome diz Vendas, mas os CFOP são de entrada: vale o CFOP e a observação aponta a divergência
    arq2 = tmp_path / "Vendas 04.25.xlsx"
    df.to_excel(arq2, index=False)
    r2 = reconhecer(arq2)
    assert r2["tipos"] == ["entradas"] and "o nome indica" in r2["obs"]


def _cfg_projeto(tmp_path, **params) -> Configuracao:
    """Configuração de um projeto de teste com os parâmetros dados (parametros_gerais.csv do projeto)."""
    d = tmp_path / "projeto_cfg" / "config"
    d.mkdir(parents=True, exist_ok=True)
    (d / "parametros_gerais.csv").write_text("parametro;valor;descricao\n" + "".join(f"{k};{v};teste\n" for k, v in params.items()),
                                             encoding="utf-8")
    return Configuracao(projeto=d.parent)


def test_relatorio_fiscal_rms_data_e_cfop(tmp_path):
    """Livro fiscal do ERP RMS: data CAAMMDD (parâmetro data_7_digitos_rms), NCM em DET_CLASS_FIS e entradas misturadas – nas Saídas
    só entram CFOP 5/6/7xxx."""
    from simulador.importacao import importar, periodo
    assert periodo(pd.Series(["1250101", "1241231", "15079011"]), data_7_digitos=True).tolist() == ["2025-01", "2024-12", "INVALIDO"]
    assert periodo(pd.Series(["1250101"])).tolist() == ["INVALIDO"]          # sem o parâmetro, a data de 7 dígitos não vale
    linhas = ['"C.FISC_ORG||RMS.DAC(C.FISC_ORG";"FISC_DTA";"DET_CLASS_FIS";"FISI_ITE";"FISI_CFO";"FISI_DCR";"FISI_QTD_UNI";'
              '"FISI_CTB_VAL";"FISI_ICM_VAL";"FISI_PIS_VAL";"FISI_COF_VAL"']
    for k, cfop in enumerate(["5102", "5405", "1102", "9999", "5102"]):
        linhas.append(f'"19";"1250201";"10063021";"{100 + k}";"{cfop}";"ARROZ TIPO 1 5KG {k}";"1,000";"10,00";"1,80";"0,00";"0,00"')
    arq = tmp_path / "Relatorio_02-2025.csv"
    arq.write_text("\n".join(linhas), encoding="latin-1")
    con = banco.conectar(tmp_path / "t.db")
    cfg = _cfg_projeto(tmp_path, data_7_digitos_rms=1, loja_digito_verificador=1)
    res = importar([arq], "saidas", con, cfg=cfg)
    assert res[0]["situacao"] == "OK" and res[0]["linhas"] == 3
    assert any("CFOP que não é de saída" in a for a in res[0]["avisos"])
    assert set(banco.ler(con, "SELECT loja FROM saidas")["loja"]) == {"1"}        # 19 = loja 1 (dígito verificador retirado)
    s = banco.ler(con, "SELECT periodo, ncm FROM saidas")
    assert set(s["periodo"]) == {"2025-02"} and set(s["ncm"]) == {"10063021"}


def test_loja_com_digito_verificador_rms():
    from simulador.importacao import dac_rms, tira_dac_loja
    assert [b + dac_rms(b) for b in ("1", "2", "6", "12", "31")] == ["19", "27", "60", "124", "310"]
    rms = pd.Series(["19", "27", "35", "43", "60", "124", "310", "19"])
    novo, tirou = tira_dac_loja(rms)
    assert tirou and novo.tolist() == ["1", "2", "3", "4", "6", "12", "31", "1"]
    simples = pd.Series(["16", "13", "3", "44", "211", "25", "7"])      # NFC-e / outro ERP: códigos sem DAC ficam como estão
    assert tira_dac_loja(simples)[1] is False


def test_trava_de_processamento(tmp_path):
    """Outro processamento do mesmo projeto rodando: processar recusa (código 6) e 'encerrar' finaliza o anterior."""
    import json as _json
    import subprocess as _sp
    from simulador import tarefas
    outro = _sp.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
    try:
        (tmp_path / "projeto.json").write_text(_json.dumps(dict(nome="T", itens=[])), encoding="utf-8")
        (tmp_path / tarefas.TRAVA).write_text(_json.dumps(dict(pid=outro.pid, inicio="agora")), encoding="utf-8")
        assert tarefas.processamento_em_andamento(tmp_path)["pid"] == outro.pid
        assert tarefas.processar(tmp_path) == 6
        assert tarefas.encerrar(tmp_path) == 0
        assert outro.wait(timeout=10) is not None and tarefas.processamento_em_andamento(tmp_path) is None
    finally:
        outro.kill()


def test_cfop_que_nao_e_venda_e_conciliacao(tmp_path):
    """Saídas que não são venda (transferência, devolução de compra…) ficam fora; a conciliação fecha com a DRE do ano-base."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    from simulador.analises import ponte_margem
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    rb_base = banco.ler(c, "SELECT receita_bruta FROM resultado_agregado WHERE dimensao='total' AND ano=2025")["receita_bruta"][0]
    c.close()
    # natureza pelos 3 últimos dígitos; fora da tabela: x1xx/x4xx = venda, o resto fica fora
    nat = documentos.natureza_cfops(["5102", "6405", "5152", "5929", "6202", "5999", "", "5949"]).set_index("cfop")
    assert list(nat.loc[["5102", "6405", "", "5152", "5929", "6202", "5999", "5949"], "simular"]) == [1, 1, 1, 0, 0, 0, 0, 0]
    # transferência entre lojas e devolução de compra entram no banco como Saídas
    d = documentos.conectar(pasta)
    d.execute("""INSERT INTO saidas(loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                                    valor_liquido, arquivo, doc_id)
                 SELECT loja, cnpj, periodo, uf, item, descricao, ncm, CASE WHEN id % 2 THEN '5152' ELSE '6202' END, quantidade,
                        receita_bruta, icms, ipi, pis_cofins, valor_liquido, arquivo, doc_id FROM saidas LIMIT 6""")
    d.commit(); d.close()
    r = documentos.resumo_vendas(pasta)
    assert set(r.loc[r["simular"] == 0, "cfop"]) == {"5152", "6202"}
    assert documentos.cfops_fora(pasta) == ["5152", "6202"]
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    tot = banco.ler(c, "SELECT * FROM resultado_agregado WHERE dimensao='total'").set_index("ano")
    assert tot.loc[2025, "receita_bruta"] == pytest.approx(rb_base)          # a receita simulada não muda
    cc = banco.ler(c, "SELECT * FROM conciliacao_base ORDER BY ordem").set_index("etapa")
    assert cc.loc["Saídas importadas (todos os CFOPs)", "linhas"] == 36
    fora = cc.loc[[e for e in cc.index if e.startswith("(−) Transfer") or e.startswith("(−) Devolu")], "receita_bruta"].sum()
    assert cc.loc["(=) Vendas realizadas do período", "receita_bruta"] == pytest.approx(cc.loc["Saídas importadas (todos os CFOPs)", "receita_bruta"] + fora)
    dif = cc.loc["Diferença (deve ser zero)", ["receita_bruta", "icms", "pis_cofins", "ipi", "receita_liquida", "cmv", "lucro_bruto"]]
    assert np.allclose(dif.astype(float), 0, atol=0.01)
    # ponte da margem: a soma dos efeitos é a variação do lucro (resíduo ~0), em todas as visões
    agg = banco.ler(c, "SELECT * FROM resultado_agregado")
    c.close()
    for dim in ("total", "grupo", "capitulo", "categoria_tratamento"):
        for a1 in (2027, 2033):
            p = ponte_margem(agg, dim, 2025, a1)
            assert np.allclose(p["ef_outros"], 0, atol=0.01), (dim, a1)
    assert agg.query("dimensao == 'categoria_tratamento'")["chave"].str.contains(r"\|Imposto Seletivo$").any()
    # o usuário pode incluir um CFOP: volta a entrar
    documentos.informar_cfops(pasta, {"5152": 1})
    assert documentos.cfops_fora(pasta) == ["6202"]
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    assert banco.ler(c, "SELECT receita_bruta FROM resultado_agregado WHERE dimensao='total' AND ano=2025")["receita_bruta"][0] > rb_base
    c.close()


def test_is_importados_fator_1_45(tmp_path):
    """Bebidas com compra de origem estrangeira (CST do ICMS 1/2/6/7): IS × (1 + parcela importada × 0,45), mês a mês."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    d = documentos.conectar(pasta)
    d.execute("UPDATE entradas SET cst_icms = '000'")
    d.execute("UPDATE entradas SET cst_icms = '200' WHERE item = '1006' AND rowid IN (SELECT rowid FROM entradas WHERE item = '1006' LIMIT 1)")
    d.commit(); d.close()
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    sh = banco.ler(c, "SELECT * FROM importados_item WHERE item = '1006'")
    assert 0 < sh.query("periodo == ''")["share"].iloc[0] < 1
    cat = banco.ler(c, "SELECT ano, imposto_seletivo, is_importado FROM resultado_agregado WHERE dimensao='categoria_is' "
                       "AND chave='Bebidas Açucaradas'").set_index("ano")
    c.close()
    assert cat.loc[2025, "is_importado"] == 0 and cat.loc[2028, "is_importado"] > 0
    s = sh.set_index("periodo")["share"]
    share = s.get("2025-12", s[""])                       # as vendas do exemplo são de dez/2025
    assert cat.loc[2028, "is_importado"] == pytest.approx((cat.loc[2028, "imposto_seletivo"] - cat.loc[2028, "is_importado"]) * 0.45 * share)
    # cigarros (fator 1,00) não têm adicional
    assert Configuracao().imposto_seletivo().set_index("categoria").loc["Cigarros e cigarrilhas", "fator_importado"] == 1


def test_projecao_mes_a_mes_igual_a_base_inteira(tmp_path):
    """A projeção roda mês a mês (memória); o agregado tem de ser igual ao da base inteira de uma vez."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    from simulador.simulacao import SOMAS, _agrega, _dimensoes, _ler_base, calcular_ano
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    d = documentos.conectar(pasta)                       # vendas também em novembro (o IS de 2027 só vale de fevereiro em diante)
    d.execute("""INSERT INTO saidas(loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                                    valor_liquido, arquivo, doc_id)
                 SELECT loja, cnpj, '2025-11', uf, item, descricao, ncm, cfop, quantidade * 2, receita_bruta * 2, icms * 2, ipi * 2,
                        pis_cofins * 2, valor_liquido * 2, arquivo, doc_id FROM saidas""")
    d.execute("UPDATE saidas SET periodo = '2025-01' WHERE periodo = '2025-11' AND id % 3 = 0")
    d.commit(); d.close()
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    agg = banco.ler(c, "SELECT * FROM resultado_agregado")
    b = _ler_base(c, Configuracao())                     # base inteira de uma vez
    c.close()
    assert b["periodo"].nunique() == 3
    inteira = pd.concat([_agrega(b, calcular_ano(b, p), int(p["ano"]), _dimensoes(b)) for _, p in Configuracao().parametros_anos().iterrows()])
    chave = ["dimensao", "chave", "ano"]
    x = agg.set_index(chave)[["linhas"] + SOMAS].sort_index()
    y = inteira.set_index(chave)[["linhas"] + SOMAS].sort_index()
    pd.testing.assert_frame_equal(x, y, check_dtype=False, rtol=1e-9, atol=1e-6)


def test_canceladas_itens_importados_e_balancete(tmp_path):
    """Notas canceladas (CODSITDOC 02) ficam fora; lista de itens importados do cliente = 100% importado no IS; balancete (ECD)
    vira a coluna contábil da base por ano (receita, deduções, CMV e margem antes do cruzamento)."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    from simulador.analises import quadro_por_ano
    from simulador.importacao import padronizar_saidas
    # leitura da situação do documento
    df = pd.DataFrame({"loja": ["1", "1"], "periodo": ["2025-12", "2025-12"], "item": ["A", "B"], "ncm": ["22030000"] * 2, "cfop": [5102, 5102],
                       "quantidade": [1, 1], "vl_item": [10.0, 20.0], "icms": [0, 0], "pis": [0, 0], "cofins": [0, 0], "situacao_doc": [0, 2]})
    out, avisos = padronizar_saidas(df)
    assert list(out["cod_sit"]) == ["00", "02"] and any("canceladas" in a for a in avisos)
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    rb_base = banco.ler(c, "SELECT receita_bruta FROM resultado_agregado WHERE dimensao='total' AND ano=2025")["receita_bruta"][0]
    c.close()
    d = documentos.conectar(pasta)
    d.execute("""INSERT INTO saidas(loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                                    valor_liquido, arquivo, doc_id, cod_sit)
                 SELECT loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins, valor_liquido,
                        arquivo, doc_id, '02' FROM saidas LIMIT 5""")
    d.execute("UPDATE entradas SET cst_icms = '000'")
    d.commit(); d.close()
    r = documentos.resumo_vendas(pasta)
    assert r.loc[r["cancelada"] == 1, "simular"].eq(0).all() and r["natureza"].eq(documentos.NATUREZA_CANCELADA).any()
    assert documentos.cfops_fora(pasta) == []                  # canceladas saem pela situação, não pelo CFOP
    # lista de itens importados do cliente (planilha com mês, código, descrição e venda)
    lista = tmp_path / "importados.xlsx"
    pd.DataFrame({"Mês": ["dez"], "Produto": [1006], "Descrição": ["1006- REFRIGERANTE IMPORTADO TESTE"], "R$ Real Venda": [100.0]}).to_excel(lista, index=False)
    res = documentos.importar_itens_importados(pasta, lista)
    assert res["itens"] == 1 and res["casados"] == 1 and res["coluna_item"] == "Produto"
    # balancete contábil (ECD) de dezembro
    bal = tmp_path / "balancete.xlsx"
    pd.DataFrame({"Período": ["01/12/2025"] * 7, "Conta": ["31", "3101", "32", "3201", "3202", "33", "3301"],
                  "Descrição Conta": ["RECEITAS", "RECEITA REVENDA DE MERCADORIAS", "DEDUCOES DA RECEITA BRUTA", "ICMS S/ VENDAS",
                                      "PIS S/ VENDAS", "CUSTOS DAS MERCADORIAS VENDIDAS (CMV)", "CUSTOS DAS MERCADORIAS VENDIDAS"],
                  "Tipo Conta": ["S", "A", "S", "A", "A", "S", "A"], "Vlr Débito": [0, 0, 0, 1000, 100, 0, 6000],
                  "Vlr Crédito": [0, 10000, 0, 0, 0, 0, 0]}).to_excel(bal, index=False)
    rb = documentos.importar_balancete(pasta, bal)
    assert rb["meses"] == ["2025-12"] and rb["totais"]["receita"] == 10000 and rb["totais"]["cmv"] == 6000
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    assert banco.ler(c, "SELECT receita_bruta FROM resultado_agregado WHERE dimensao='total' AND ano=2025")["receita_bruta"][0] == pytest.approx(rb_base)
    cc = banco.ler(c, "SELECT * FROM conciliacao_base").set_index("etapa")
    assert cc.loc["(−) Notas canceladas, denegadas ou inutilizadas", "linhas"] == -5
    sh = banco.ler(c, "SELECT * FROM importados_item WHERE item = '1006'")
    assert sh["share"].tolist() == [1.0] and sh["origem"].iloc[0].startswith("lista")
    cat = banco.ler(c, "SELECT imposto_seletivo, is_importado FROM resultado_agregado WHERE dimensao='categoria_is' "
                       "AND chave='Bebidas Açucaradas' AND ano=2028").iloc[0]
    assert cat["is_importado"] == pytest.approx((cat["imposto_seletivo"] - cat["is_importado"]) * 0.45)
    q = quadro_por_ano(banco.ler(c, "SELECT * FROM base_por_ano"))["2025"]
    c.close()
    assert q.loc["receita_bruta", "contabil"] == 10000 and q.loc["margem", "contabil"] == pytest.approx((10000 - 1100 - 6000) / 10000)
    assert q.loc["canceladas", "notas"] < 0 and np.isnan(q.loc["cmv", "notas"])
    assert q.loc["receita_bruta", "simulada"] == pytest.approx(rb_base)
    destino = tmp_path / "Rel.xlsx"
    assert tarefas.exportar(pasta, destino, pptx=True) == 0
    import openpyxl
    assert "Base por ano" not in openpyxl.load_workbook(destino, read_only=True).sheetnames      # aba retirada (Excel enxuto)


def test_arvore_mercadologica_do_cliente(tmp_path):
    """Árvore do cliente por código: vínculo em camadas (código, descrição, sem vínculo) e visões por Grupo/Subgrupo no lugar do capítulo."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    from simulador.arvore import SEM_CLASSE
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    linhas = [("18-ALIMENTOS", "65-MERCEARIA", "301-ARROZ E FEIJAO", "1-ARROZ", "1001", "ARROZ TIPO 1 5KG"),
              ("18-ALIMENTOS", "65-MERCEARIA", "301-ARROZ E FEIJAO", "2-FEIJAO", "1002", "FEIJAO CARIOCA 1KG"),
              ("18-ALIMENTOS", "66-BEBIDAS", "313-CERVEJAS", "3180-PILSEN", "1005", "CERVEJA LATA 350ML"),
              ("18-ALIMENTOS", "66-BEBIDAS", "314-REFRIGERANTES", "3200-COLA", "1006", "REFRIGERANTE COLA 2L"),
              # código de outro sistema: liga pela descrição (início igual, grupo único)
              ("19-NAO ALIMENTOS", "70-LIMPEZA", "400-SABOES", "4001-PO", "999001", "SABAO PO 1KG CAIXA"),
              ("19-NAO ALIMENTOS", "70-LIMPEZA", "400-SABOES", "4001-PO", "1004X", "OUTRO PRODUTO")]
    arq = tmp_path / "arvore.xlsx"
    pd.DataFrame(linhas, columns=["DEPARTAMENTO", "SEÇÃO", "GRUPO", "SUBGRUPO", "COD PRODUTO", "DESCRIÇÃO"]).assign(
        CATEGORIA="", STATUS="ATIVO").to_excel(arq, index=False)
    r = documentos.importar_arvore(pasta, arq)
    assert r["produtos"] == 6 and r["grupos"] == 4 and 0 < r["receita_codigo"] < 1
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    v = banco.ler(c, "SELECT * FROM arvore_itens").set_index("item")
    assert v.loc["1001", "vinculo"] == "código do produto" and v.loc["1001", "subgrupo"] == "1-ARROZ"
    assert v.loc["1004", "vinculo"] == "descrição" and v.loc["1004", "grupo"] == "400-SABOES"
    assert v.loc["1010", "grupo"] == SEM_CLASSE
    agg = banco.ler(c, "SELECT dimensao, chave, ano, receita_bruta, lucro_bruto FROM resultado_agregado")
    c.close()
    tot = agg.query("dimensao == 'total'").set_index("ano")["lucro_bruto"]
    for dim in ("arv_departamento", "arv_secao", "arv_grupo", "arv_subgrupo"):
        assert np.allclose(agg.query("dimensao == @dim").groupby("ano")["lucro_bruto"].sum(), tot), dim   # soma = total
    assert "301-ARROZ E FEIJAO|2-FEIJAO" in set(agg.query("dimensao == 'arv_subgrupo'")["chave"])
    destino = tmp_path / "Rel.xlsx"
    assert tarefas.exportar(pasta, destino, pptx=True) == 0
    import openpyxl
    assert {"Por seção", "Por subgrupo (árvore)"} <= set(openpyxl.load_workbook(destino, read_only=True).sheetnames)
    from pptx import Presentation
    textos = [sh.text_frame.text for s in Presentation(str(destino.with_suffix(".pptx"))).slides for sh in s.shapes if sh.has_text_frame]
    assert any("por grupo e subgrupo" in t for t in textos) and any("árvore mercadológica do cliente" in t.lower() for t in textos)


def test_extrair_pendencias(tmp_path):
    """Excel de pendências: itens com custo e sem classificação pelo código na árvore; itens sem custo com o motivo."""
    import openpyxl
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.pendencias(pasta, tmp_path / "x.xlsx") == 2          # antes de processar: não há custo apurado
    d = documentos.conectar(pasta)                                    # item vendido sem nenhuma compra
    d.execute("""INSERT INTO saidas(loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                                    valor_liquido, arquivo, doc_id)
                 SELECT loja, cnpj, periodo, uf, '777777', 'PRODUTO SEM COMPRA', ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                        valor_liquido, arquivo, doc_id FROM saidas LIMIT 2""")
    d.commit(); d.close()
    arq = tmp_path / "arvore.xlsx"
    pd.DataFrame([("18-ALIM", "65-MERC", "301-ARROZ E FEIJAO", "1-ARROZ", "1001", "ARROZ TIPO 1 5KG")],
                 columns=["DEPARTAMENTO", "SEÇÃO", "GRUPO", "SUBGRUPO", "COD PRODUTO", "DESCRIÇÃO"]).to_excel(arq, index=False)
    documentos.importar_arvore(pasta, arq)
    assert tarefas.processar(pasta) == 0
    destino = tmp_path / "Pendências.xlsx"
    assert tarefas.pendencias(pasta, destino) == 0
    wb = openpyxl.load_workbook(destino, read_only=True)
    assert {"Resumo", "Sem classificação (com custo)", "Sem custo"} <= set(wb.sheetnames)
    sc = [r for r in wb["Sem classificação (com custo)"].iter_rows(min_row=5, values_only=True) if r[0]]
    assert "1001" not in {str(r[0]) for r in sc} and "1005" in {str(r[0]) for r in sc}          # 1001 casou pelo código
    sem = [r for r in wb["Sem custo"].iter_rows(min_row=5, values_only=True) if r[0]]
    assert [str(r[0]) for r in sem] == ["777777"] and "Nenhuma entrada do item" in sem[0]


def test_custo_pela_transferencia_recebida(tmp_path):
    """Padrão: transferência recebida NÃO vira custo (só compra para revenda). Com os CFOPs de transferência reativados em
    config/cfop_compras.csv (tipo = transferencia), o preço da transferência vira o custo do item sem compra."""
    import shutil
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    from simulador.config import PASTA_CONFIG
    from simulador.custo import calcular_custos
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    d = documentos.conectar(pasta)
    d.execute("""INSERT INTO saidas(loja, cnpj, periodo, uf, item, descricao, ncm, cfop, quantidade, receita_bruta, icms, ipi, pis_cofins,
                                    valor_liquido, arquivo, doc_id)
                 SELECT loja, cnpj, periodo, uf, '888888', 'CHARQUE PRODUCAO PROPRIA', '02102000', cfop, 10, 300, 0, 0, 0, 300, arquivo, doc_id
                 FROM saidas LIMIT 1""")
    d.execute("""INSERT INTO entradas(loja, cnpj, periodo, item, descricao, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins,
                                      arquivo, uf, doc_id)
                 SELECT loja, cnpj, periodo, '888888', 'CHARQUE', '1152', '73', 10, 200, 0, 0, 0, arquivo, uf, doc_id FROM entradas LIMIT 1""")
    d.commit(); d.close()
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    st = banco.ler(c, "SELECT s.item, c.status_custo, c.com_custo, c.cliq FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id")
    assert st.loc[st["item"] == "888888", "com_custo"].eq(0).all()          # padrão: sem custo (transferência fora)
    antes = st.groupby("item")["cliq"].sum()
    # mecanismo: CFOPs de transferência reativados numa configuração própria
    cfg_dir = tmp_path / "config"
    shutil.copytree(PASTA_CONFIG, cfg_dir)
    with open(cfg_dir / "cfop_compras.csv", "a", encoding="utf-8") as f:
        f.write("1152;Transferência recebida de mercadoria (estadual);transferencia" + chr(10))
    calcular_custos(c, Configuracao(pasta=cfg_dir))
    st = banco.ler(c, "SELECT s.item, c.status_custo, c.com_custo, c.cliq FROM saidas s JOIN custos_saidas c ON c.saida_id = s.id")
    c.close()
    t_ = st[st["item"] == "888888"].iloc[0]
    assert t_["com_custo"] == 1 and t_["status_custo"].startswith("Transferência recebida") and t_["cliq"] == pytest.approx(200)
    depois = st.groupby("item")["cliq"].sum()
    assert depois.drop("888888").equals(antes.drop("888888"))               # quem tem compra não muda

def test_ponte_soma_com_rob_e_aliquota_aberta(tmp_path):
    """Margem sobre a ROB pós-reforma: a soma dos efeitos (PIS/COFINS, CBS, IBS, IPI, IS, ICMS, ROB, outros) é a variação da margem."""
    from gerar_exemplo import gerar as gerar_ex
    from simulador import tarefas
    from simulador.analises import EFEITOS, ponte_margem
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    c = tarefas.abrir_resultado(pasta)
    agg = banco.ler(c, "SELECT * FROM resultado_agregado")
    c.close()
    t = agg.query("dimensao == 'total'").set_index("ano")
    rob = t["receita_bruta"] - t["cbs_debito"] - t["ibs_debito"]
    assert np.allclose(t["margem_bruta"], t["lucro_bruto"] / rob)                    # margem sobre a ROB sem CBS/IBS
    for dim in ("total", "uf", "grupo", "capitulo"):
        for a0, a1 in ((2025, 2027), (2025, 2033), (2028, 2029)):
            p = ponte_margem(agg, dim, a0, a1)
            soma = p[[c + "_pp" for c, _ in EFEITOS]].sum(axis=1)
            assert np.allclose(soma, p["variacao_margem_pp"], atol=1e-9), (dim, a0, a1)
            assert np.allclose(p["ef_pis_cofins"] + p["ef_cbs"] + p["ef_ibs"], p["ef_aliquota"])


def test_modulo2_multiplicadores():
    """Módulo 2: multiplicador por tratamento e ano (fornecedor mantém o preço líquido; preço ao cliente mantido nas receitas)."""
    from simulador.despesas import multiplicadores
    m = multiplicadores(anos=[2025, 2026, 2027, 2029, 2033]).set_index(["tratamento", "ano"])["multiplicador"]
    assert np.allclose(m.xs(2025, level="ano").dropna(), 1) and np.allclose(m.xs(2026, level="ano").dropna(), 1)   # ano-base e teste compensável
    # sem PIS/COFINS e ICMS embutidos, crédito integral; PIS/COFINS sem o ICMS na base (Tema 69 / Lei 14.592/2023)
    assert m["energia", 2033] == pytest.approx((1 - 0.0925 * 0.8 - 0.2) / (1 - 0.0925 * 0.8))
    assert m["aluguel_imovel_pj", 2033] == pytest.approx((1 - 0.0365) / (1 - 0.0925))         # perde o crédito de 9,25% sobre o bruto
    assert m["servico_pj", 2027] == pytest.approx((1 - 0.0925 - 0.05) / (1 - 0.05))           # ISS ainda embutido em 2027 (fornecedor não cumulativo: 9,25%)
    assert m["beneficio_sem_credito", 2033] == pytest.approx((1 - 0.0925 - 0.05) * 1.29)      # IBS/CBS sem crédito vira custo
    assert m["icms_nao_recuperavel", 2029] == pytest.approx(0.9) and m["icms_nao_recuperavel", 2033] == 0
    assert m["receita_aluguel", 2033] == pytest.approx(1 + 1 / (1 + 0.29 * 0.3) - (1 - 0.0925))
    assert m["pessoal", 2033] == 1


def test_modulo2_resultado_completo(tmp_path):
    """Módulo 2: contas de resultado da ECD (dois planos de contas no ano), vínculo com confiança, revisão manual e DRE até o lucro
    líquido, com o lucro líquido do ano-base igual ao resultado contábil."""
    import openpyxl
    from gerar_exemplo import gerar as gerar_ex
    from simulador import despesas, documentos, tarefas
    from simulador.resultado_completo import COL_TRAT_REV, importar_revisao
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    # plano antigo (códigos curtos, jan) e plano novo (códigos de 11 dígitos, dez) – a compensação "5"/"51" não pode capturar as despesas
    lin = [("01/01/2025", "3", "RESULTADO", "S", 1, 0, 0), ("01/01/2025", "31", "RECEITAS OPERACIONAIS", "S", 2, 0, 0),
           ("01/01/2025", "318101", "RECEITA DE VENDAS", "S", 4, 0, 0), ("01/01/2025", "31810100001", "RECEITA REVENDA DE MERCADORIAS", "A", 5, 0, 5000),
           ("01/01/2025", "348789", "ENERGIA", "S", 4, 0, 0), ("01/01/2025", "34878900002", "ENERGIA ELETRICA", "A", 5, 100, 0),
           ("01/12/2025", "5", "CONTAS DE COMPENSACAO ATIVA", "S", 1, 0, 0), ("01/12/2025", "51", "CONTAS DE COMPENSACAO ATIVA", "S", 2, 0, 0),
           ("01/12/2025", "510101", "CONTAS DE COMPENSACAO ATIVA", "S", 4, 0, 0),
           ("01/12/2025", "51010100002", "TRANSFERENCIA DE MERCADORIAS - ENTRADA", "A", 5, 0, 999),
           ("01/12/2025", "50000000000", "DESPESAS OPERACIONAIS", "S", 1, 0, 0), ("01/12/2025", "51000000000", "DESPESAS OPERACIONAIS", "S", 2, 0, 0),
           ("01/12/2025", "51110000000", "DESPESA COM PESSOAL", "S", 3, 0, 0), ("01/12/2025", "51110100000", "SALARIOS E ORDENADOS", "S", 4, 0, 0),
           ("01/12/2025", "51110100002", "ORDENADOS E SALARIOS", "A", 5, 300, 0),
           ("01/12/2025", "51130000000", "DESPESAS GERAIS E ADMINISTRATIVAS", "S", 3, 0, 0),
           ("01/12/2025", "51130100000", "UTILIDADES E SERVICOS", "S", 4, 0, 0), ("01/12/2025", "51130100001", "ENERGIA ELETRICA", "A", 5, 200, 0),
           ("01/12/2025", "51130600000", "DESPESAS GERAIS", "S", 4, 0, 0), ("01/12/2025", "51130600099", "GASTOS DIVERSOS XYZ", "A", 5, 50, 0),
           ("01/12/2025", "51120100000", "LOCACOES COMERCIAIS", "S", 4, 0, 0), ("01/12/2025", "51120100001", "ALUGUEL PJ", "A", 5, 120, 0),
           ("01/12/2025", "51120100999", "(-) ALUGUEL IFRS 16", "A", 5, 0, 120),
           ("01/12/2025", "41101000000", "CUSTOS DAS MERCADORIAS E SERVICOS PRESTADOS", "S", 4, 0, 0),
           ("01/12/2025", "41101000001", "CUSTOS DAS MERCADORIAS VENDIDAS", "A", 5, 3000, 0)]
    bal = tmp_path / "ecd.xlsx"
    pd.DataFrame(lin, columns=["Período", "Conta", "Descrição Conta Societária", "Tipo Conta", "Nível Conta", "Vlr Débito", "Vlr Crédito"]) \
        .assign(**{"Natureza Conta": "04 - Contas de Resultado"}).to_excel(bal, index=False)
    documentos.importar_balancete(pasta, bal)
    cl = despesas.vinculo(pasta).set_index("conta")
    assert cl.loc["51110100002", "superiores"].endswith("DESPESA COM PESSOAL > SALARIOS E ORDENADOS")
    assert cl.loc["51110100002", "tratamento"] == "pessoal" and cl.loc["51010100002", "tipo"] == "fora"
    assert cl.loc["34878900002", "tratamento"] == cl.loc["51130100001", "tratamento"] == "energia"
    assert cl.loc["51120100999", "tratamento"] == "ajuste_ifrs16" and cl.loc["31810100001", "tipo"] == "operacao"
    assert cl.loc["51130600099", "revisar"] and not cl.loc["51130100001", "revisar"]
    # DRE: lucro líquido do ano-base = resultado contábil (sem a compensação); efeito da energia em 2033 = crédito integral
    destino = tmp_path / "Resultado completo.xlsx"
    assert tarefas.resultado_completo(pasta, destino) == 0
    calc = despesas.calcular(cl.reset_index(), anos=[2025, 2033]).set_index(["conta", "ano"])
    assert calc.loc[("51130100001", 2033), "efeito"] == pytest.approx(200 * (1 - (1 - 0.0925 * 0.8 - 0.2) / (1 - 0.0925 * 0.8)))
    wbv = openpyxl.load_workbook(destino, data_only=True)
    assert "DRE – RL estática" not in wbv.sheetnames             # só a receita bruta estática
    for aba in ("DRE – RB estática",):
        linhas = {str(r[0]).strip(): r[1:] for r in wbv[aba].iter_rows(min_row=5, values_only=True) if r[0]}
        assert linhas["(=) Resultado operacional (EBIT)"][0] == pytest.approx(5000 - 100 - 300 - 200 - 50 - 120 + 120 - 3000)
        assert "(=) Lucro líquido" not in linhas and "(−) IR e CSLL" not in linhas
    # cálculo por conta: crédito integral da energia em 2033 (cenário A = antigo cálculo)
    from simulador.resultado_completo import montar
    R = montar(pasta)
    c = R["calc"].groupby(["conta", "ano"]).sum(numeric_only=True)      # aluguel PJ: uma linha por classe de locador
    assert c.loc[("51130100001", 2033), "efeito_A"] == pytest.approx(calc.loc[("51130100001", 2033), "efeito"])
    assert "B" not in R and "deb_B" not in R["calc"].columns
    # revisão manual pela planilha: a conta sem regra passa a material de consumo, com confiança 100%
    wb = openpyxl.load_workbook(destino)
    wv = wb["Vínculo de contas"]
    cab = [c.value for c in wv[4]]
    for row in wv.iter_rows(min_row=5):
        if str(row[0].value) == "51130600099":
            row[cab.index(COL_TRAT_REV)].value = "material_consumo"
    wb.save(destino)
    assert importar_revisao(pasta, destino)["revisadas"] == 1
    r = despesas.vinculo(pasta).set_index("conta").loc["51130600099"]
    assert r["tratamento"] == "material_consumo" and r["confianca"] == 1 and not r["revisar"] and r["origem"] == "revisão manual"


def test_apresentacao_resumida_e_completa(tmp_path):
    """Modelos da apresentação: resumido (padrão) e completo (os dois com balões por ano na trajetória da margem; o completo com todas as subcategorias e preço
    por subcategoria); "ambos" gera os dois arquivos."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from gerar_exemplo import gerar as gerar_ex
    from simulador import tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    destino = tmp_path / "Rel.xlsx"
    assert tarefas.exportar(pasta, destino, pptx=True, modelo="ambos") == 0
    res, comp = Presentation(str(tmp_path / "Rel.pptx")), Presentation(str(tmp_path / "Rel (completa).pptx"))
    baloes = lambda p: [sh for s in p.slides for sh in s.shapes
                        if sh.shape_type == 1 and sh.auto_shape_type in (MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, MSO_SHAPE.BALLOON)]
    assert len(baloes(res)) == 9                       # balões por ano na trajetória também no resumido
    b = baloes(comp)
    assert len(b) == 9 and b[0].text_frame.text.startswith("2025") and "p.p." in b[2].text_frame.text   # um balão por ano, 2025 a 2033
    textos = [sh.text_frame.text for s in comp.slides for sh in s.shapes if sh.has_text_frame]
    assert any("todos os grupos e subgrupos" in t_ or "Subcategorias" in t_ for t_ in textos)
    for i, sl in enumerate(comp.slides, 1):                   # nada passa da borda do slide
        for sh in sl.shapes:
            assert sh.left + sh.width <= comp.slide_width + 10 and sh.top + sh.height <= comp.slide_height + 10, (i, sh.name)


def test_codigo_reaproveitado_enquadra_por_ncm_da_venda(tmp_path):
    """O mesmo código vendido como dois produtos (NCMs diferentes, ex.: jan–mar sem dígito verificador): cada NCM tem o seu
    enquadramento (tabela beneficios_ncm) e a revisão vale só para a NCM revisada."""
    import sqlite3
    from gerar_exemplo import gerar as gerar_ex
    from simulador import documentos, tarefas
    pasta = tmp_path / "proj"
    pasta.mkdir()
    _projeto_importado(pasta, gerar_ex(tmp_path / "originais"))
    assert tarefas.processar(pasta) == 0
    con = sqlite3.connect(pasta / "simulador.db")
    item, ncm = con.execute("SELECT item, ncm FROM beneficios WHERE cclasstrib_final = '000001' AND linhas > 2 "
                            "ORDER BY faturamento DESC LIMIT 1").fetchone()
    con.close()
    d = sqlite3.connect(pasta / "dados.db")
    ids = [r[0] for r in d.execute("SELECT rowid FROM saidas WHERE item = ? ORDER BY rowid", (item,)).fetchall()]
    outra = ids[: max(1, len(ids) // 3)]                                   # a menor parte das vendas vira "brócolis"
    d.executemany("UPDATE saidas SET ncm = '07041000', descricao = 'BROCOLIS UN' WHERE rowid = ?", [(i,) for i in outra])
    d.commit(); d.close()
    documentos.gravar_revisao(pasta, item, "200014", "hortícola", "BROCOLIS UN", "07041000")
    assert tarefas.processar(pasta) == 0
    con = sqlite3.connect(pasta / "simulador.db")
    pares = {n: (cc, sit) for n, cc, sit in con.execute(
        "SELECT ncm_venda, cclasstrib_final, situacao FROM beneficios_ncm WHERE item = ?", (item,))}
    assert pares["07041000"] == ("200014", "REVISADO")                     # revisão vale para a NCM revisada
    assert pares[ncm][0] == "000001"                                        # o produto principal segue o sistema
    msg, cc_item = con.execute("SELECT mensagem, cclasstrib_final FROM beneficios WHERE item = ?", (item,)).fetchone()
    assert cc_item == "000001" and "só às vendas com NCM 07041000" in msg
    con.close()
