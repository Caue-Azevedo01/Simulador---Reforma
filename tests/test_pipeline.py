"""Testes de ponta a ponta com dados fictícios:  python -m pytest -q"""
import sys
from pathlib import Path

import numpy as np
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
    assert b.loc["1006", "categoria_is"] == "Bebidas Açucaradas" and b.loc["1010", "categoria_is"] == "Cigarros/Fumo"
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
