"""Tabela oficial de enquadramento da Receita (config/oficial) – crítica NCM × cClassTrib igual à da calculadora (REG-011)."""
import pandas as pd
import pytest

from simulador import oficial
from simulador.config import Configuracao

pytestmark = pytest.mark.skipif(not oficial.disponivel(), reason="config/oficial ausente (rode scripts/atualizar_tabela_oficial.py)")


@pytest.mark.parametrize("ncm, cc, esperado", [
    ("34011190", "200035", True),     # sabonete de toucador – Anexo VIII item 1 (60%)
    ("34011190", "200003", False),    # sabonete não é cesta básica
    ("38089419", "200035", True),     # água sanitária – Anexo VIII item 5 (NCM 3808.94.19)
    ("28289011", "200035", False),    # 2828.90.11 não está no Anexo VIII
    ("22083020", "200014", False),    # uísque não é hortícola
    ("10063021", "200003", True),     # arroz – Anexo I (prefixo 100630)
    ("04061010", "200003", True),     # mozarela – Anexo I item 21
    ("99999999", "000001", True),     # tributação integral admite qualquer NCM
])
def test_ncm_admite(ncm, cc, esperado):
    ok, msg = oficial.ncm_admite(ncm, cc)
    assert ok is esperado
    assert (msg == "") is esperado


def test_mensagem_indica_o_que_a_lei_preve():
    _, msg = oficial.ncm_admite("34011190", "200003")
    assert "200035 (60%)" in msg


def test_item_sem_ncm_pede_confirmacao():
    ok, msg = oficial.ncm_admite("00000000", "200034")
    assert ok is False and msg.startswith("Item sem NCM")


def test_criticar_dataframe():
    df = pd.DataFrame({"ncm": ["34011190", "34011190", "22083020"], "cclasstrib_final": ["200035", "200003", "000001"]})
    c = oficial.criticar(df)
    assert list(c != "") == [False, True, False]


def test_regras_do_simulador_tem_lastro_oficial():
    """Nenhuma regra de redução do config/regras_anexos_ncm.csv pode ficar sem vínculo na tabela oficial."""
    r = oficial.conferir_regras(Configuracao().regras_anexos())
    assert (r["situacao"] == "sem vínculo oficial").sum() == 0
    assert (r["situacao"] == "mais ampla que a oficial").sum() == 0
    assert oficial.versao().startswith("Calculadora RTC")


def test_alerta_ncm_suspeita():
    from simulador.beneficios import alertas_ncm
    d = pd.Series(["AGUA SANIT CLORITO 1L", "AGUA SANITARIA X", "OVOS BRANCOS 30UN", "OVOS BRANCOS 30UN", "OVO PASCOA CHOC", "SABONETE LIQ"])
    n = pd.Series(["28289011", "38089419", "04071100", "04072100", "18069000", "34013000"])
    a = alertas_ncm(d, n, Configuracao())
    assert list(a != "") == [True, False, True, False, False, False]
    assert "3808.94.19" in a[0] and "0407.21.00" in a[2]
