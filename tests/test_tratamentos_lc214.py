"""Tratamentos das despesas pela LC 214/2025 (com a LC 227/2026) – docs/tratamentos_despesas_LC214.xlsx: alíquota específica,
monofásico ad rem, imunidade, vedação de crédito, brinde, doação, estorno nas perdas, crédito condicionado, fração do Simples,
Tema 69 e regressão com as chaves desligadas."""
import shutil
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

from simulador.config import PASTA_CONFIG, Configuracao
from simulador.dre_consolidada import calculo_contas, operacao

ANOS = [2025, 2026, 2027, 2029, 2033]
CHAVES = ["servicos_financeiros_aliquota", "combustivel_ad_rem", "tema69_pis_cofins_sem_icms", "imunidade_midia",
          "reducao_restaurante_hotelaria", "reducao_profissional", "tarifa_bancaria_separada", "frete_venda_credito_hoje", "brinde_debito",
          "estorno_credito_doacoes", "verbas_por_natureza", "estorno_credito_perdas", "guerrilha_sem_credito", "holding_rateio_sem_credito"]


# premissas antigas do módulo 2 (o padrão passou a 0: sem estorno nas perdas e doações, depreciação sem renovação) – os
# testes da mecânica fixam os valores antigos
ANTIGAS = {"estorno_credito_perdas": 1, "estorno_credito_doacoes": 1, "renovacao_imobilizado_ano": "0,1"}


FIXTURE_PROJETO = Path(__file__).parent / "fixtures" / "projeto_exemplo"


def _cfg(tmp_path, gerais: dict | None = None, trat: dict | None = None, projeto: bool = False) -> Configuracao:
    """Cópia de config/ com parâmetros gerais e colunas de tratamentos alteradas. projeto=True: com a config do projeto de exemplo
    (tests/fixtures/projeto_exemplo – classes de locador anonimizadas); os parâmetros gerais vão para o parametros_gerais.csv do projeto,
    que prevalece sobre o global."""
    d = tmp_path / f"cfg{len(list(tmp_path.iterdir()))}"
    shutil.copytree(PASTA_CONFIG, d)
    if projeto:
        pj = tmp_path / f"proj{len(list(tmp_path.iterdir()))}"
        shutil.copytree(FIXTURE_PROJETO, pj)
        if gerais:
            p = pj / "config" / "parametros_gerais.csv"
            t = pd.read_csv(p, sep=";", dtype=str, keep_default_na=False, encoding="utf-8")
            for k, v in gerais.items():
                if (t["parametro"] == k).any():
                    t.loc[t["parametro"] == k, "valor"] = str(v)
                else:
                    t = pd.concat([t, pd.DataFrame([dict(parametro=k, valor=str(v), descricao="teste")])], ignore_index=True)
            t.to_csv(p, sep=";", index=False, encoding="utf-8")
        return Configuracao(pasta=d, projeto=pj)
    if gerais:
        p = d / "parametros_gerais.csv"
        L = p.read_text(encoding="utf-8").split("\n")
        for i, l in enumerate(L):
            k = l.split(";")[0]
            if k in gerais:
                c = l.split(";"); c[1] = str(gerais[k]); L[i] = ";".join(c)
        p.write_text("\n".join(L), encoding="utf-8")
    if trat:
        p = d / "despesas_tratamentos.csv"
        t = pd.read_csv(p, sep=";", dtype=str, keep_default_na=False, encoding="utf-8").set_index("tratamento")
        for (k, c), v in trat.items():
            t.at[k, c] = v
        t.reset_index().to_csv(p, sep=";", index=False, encoding="utf-8")
    return Configuracao(pasta=d)


def _m1():
    """Módulo 1 sintético: mix de crédito de IBS/CBS = 5% (2027), 6% (2029), 12% (2033); ICMS do ano-base = 8% do CMV."""
    return pd.DataFrame({"cmv": 1000.0, "cbs_credito": [0, 0, 49, 40, 100], "ibs_credito": [0, 0, 1, 20, 20],
                         "icms_credito": [80, 80, 80, 72, 0]}, index=ANOS)


def _cl(trats, valor=-100.0):
    from simulador.despesas import tratamentos
    t = tratamentos()
    return pd.DataFrame({"conta": [str(i) for i in range(len(trats))], "descricao": trats, "grupo_dre": "Outras despesas",
                         "tratamento": trats, "tipo": [t.at[k, "tipo"] for k in trats],
                         "valor": [valor if t.at[k, "tipo"] != "receita" else -valor for k in trats]})


def _calc(cfg, trats, m1=None):
    from simulador.despesas import tratamentos
    cl = _cl(trats)
    cl["tipo"] = cl["tratamento"].map(tratamentos(cfg)["tipo"])
    return calculo_contas(cl, cfg, ANOS, m1).set_index(["tratamento", "ano"])


def test_aliquota_especifica_servicos_financeiros(tmp_path):
    x = _calc(Configuracao(), ["cartao_financeiro", "seguro"])
    assert x.loc[("cartao_financeiro", 2027), "k"] == pytest.approx(0.1085)
    assert x.loc[("seguro", 2033), "k"] == pytest.approx(0.125)
    assert x.loc[("cartao_financeiro", 2026), "k"] == 0                       # ano de teste compensável
    off = _calc(_cfg(tmp_path, {"servicos_financeiros_aliquota": 0}), ["cartao_financeiro"])
    assert off.loc[("cartao_financeiro", 2033), "k"] == pytest.approx(0.29)
    # despesa creditável: a alíquota muda só a apuração (crédito), não o resultado
    assert x.loc[("cartao_financeiro", 2033), "valor_A"] == pytest.approx(off.loc[("cartao_financeiro", 2033), "valor_A"])
    assert x.loc[("cartao_financeiro", 2033), "cred_ibs_cbs"] < off.loc[("cartao_financeiro", 2033), "cred_ibs_cbs"]


def test_combustivel_ad_rem():
    x = _calc(Configuracao(), ["combustivel", "gas"])
    assert x.loc[("combustivel", 2027), "k"] == pytest.approx(0.3515 / 6.20 + 0.001)
    assert x.loc[("combustivel", 2033), "k"] == pytest.approx(0.3515 / 6.20 + 0.177)
    assert x.loc[("gas", 2029), "k"] == pytest.approx(0.1677 / 8.00 + 0.0177)
    assert x.loc[("combustivel", 2033), "cred_ibs_cbs"] == pytest.approx(x.loc[("combustivel", 2033), "ibs_cbs_cobrado"])   # crédito no uso


def test_midia_imune_e_vedacao_restaurante():
    x = _calc(Configuracao(), ["midia_imune", "refeicao_restaurante", "hospedagem", "brinde"])
    m = x.loc[("midia_imune", 2033)]
    assert m["k"] == 0 and m["ibs_cbs_cobrado"] == 0 and m["valor_A"] == pytest.approx(-100 * (1 - 0.0365))
    r = x.loc[("refeicao_restaurante", 2033)]
    pago = 100 * (1 - 0.0925 - 0.04)                                       # restaurante: fornecedor não cumulativo (9,25%)
    assert r["k"] == pytest.approx(0.29 * 0.6) and r["cred_ibs_cbs"] == 0
    assert r["valor_A"] == pytest.approx(-pago * (1 + 0.29 * 0.6))            # IBS/CBS sem crédito vira custo
    b = x.loc[("brinde", 2033)]                                               # débito na saída = crédito da compra → custo sem crédito
    assert b["cred_ibs_cbs"] == 0 and b["valor_A"] == pytest.approx(-(b["pago_ano"] + b["ibs_cbs_cobrado"]))


def test_doacao_estorno_do_credito(tmp_path):
    x = _calc(_cfg(tmp_path, ANTIGAS), ["doacao"], _m1())
    assert x.loc[("doacao", 2025), "valor_A"] == -100                          # ano-base sem mudança
    assert x.loc[("doacao", 2033), "k"] == 0
    assert x.loc[("doacao", 2033), "valor_A"] == pytest.approx(-100 * (1 + 0.12))
    assert x.loc[("doacao", 2027), "estorno_ibs_cbs"] == pytest.approx(5.0)


def test_estorno_nas_perdas_de_estoque(tmp_path):
    cfg = _cfg(tmp_path, ANTIGAS)
    cl = pd.DataFrame({"conta": ["1", "2", "3"], "descricao": ["RECEITA REVENDA DE MERCADORIAS", "CUSTOS DAS MERCADORIAS VENDIDAS",
                                                                "PERDAS E AVARIAS IDENTIFICADAS"],
                       "superiores": ["RECEITAS", "CUSTOS", "CUSTOS"], "tipo": "operacao", "valor": [5000.0, -3000.0, -200.0]})
    m1 = _m1().assign(receita_bruta=5000.0, icms_debito=900.0, pis_cofins_debito=0.0, ipi_debito=0.0, cbs_debito=0.0, ibs_debito=0.0,
                      receita_liquida=5000.0, pis_cofins_credito=0.0)
    op = operacao(cl, m1, cfg)
    A = op["A"]
    f = cfg.parametros_anos().set_index("ano")["fator_icms"]
    assert op["base"]["perdas"] == -200.0
    assert A.at[2025, "estorno_perdas"] == 0
    assert A.at[2033, "estorno_perdas"] == pytest.approx(-200 * (0.12 - 0.08 * (1 - f[2033])))
    assert A.at[2029, "estorno_perdas"] == pytest.approx(-200 * (0.06 - 0.08 * (1 - f[2029])))
    assert A.at[2033, "lucro_bruto"] == pytest.approx(A.at[2033, "receita_liquida"] + A.at[2033, "cmv"] + A.at[2033, "estorno_perdas"])


def test_saude_condicionada_e_fracao_simples(tmp_path):
    base = _calc(_cfg(tmp_path, {"convencao_saude": 1}), ["beneficio_saude", "servico_pj"]).loc[("beneficio_saude", 2033)]
    sem = _calc(_cfg(tmp_path, {"convencao_saude": 0}), ["beneficio_saude"]).loc[("beneficio_saude", 2033)]
    meia = _calc(_cfg(tmp_path, {"convencao_saude": 1, "parcela_empresa_saude": 0.5}), ["beneficio_saude"]).loc[("beneficio_saude", 2033)]
    assert base["cred_ibs_cbs"] == pytest.approx(base["ibs_cbs_cobrado"])
    assert sem["cred_ibs_cbs"] == 0 and sem["valor_A"] == pytest.approx(base["valor_A"] - base["ibs_cbs_cobrado"])
    assert meia["cred_ibs_cbs"] == pytest.approx(0.5 * base["ibs_cbs_cobrado"])
    simples = _calc(_cfg(tmp_path, trat={("servico_pj", "fracao_simples"): "0,4"}), ["servico_pj"]).loc[("servico_pj", 2033)]
    assert simples["cred_ibs_cbs"] == pytest.approx(0.4 * simples["ibs_cbs_cobrado"])


def test_tema69_pis_cofins_sem_icms(tmp_path):
    x = _calc(Configuracao(), ["energia"]).loc[("energia", 2025)]
    off = _calc(_cfg(tmp_path, {"tema69_pis_cofins_sem_icms": 0}), ["energia"]).loc[("energia", 2025)]
    assert x["pc_embutido"] == pytest.approx(0.0925 * 0.8) and off["pc_embutido"] == pytest.approx(0.0925)
    assert x["cred_pc_hoje"] == pytest.approx(x["pago_hoje"] * 0.0925 * 0.8)
    assert x["valor_A"] == off["valor_A"] == -100                              # o ano-base não muda


def test_verba_desconto_reduz_credito():
    x = _calc(Configuracao(), ["verba_desconto"], _m1()).loc[("verba_desconto", 2033)]
    assert x["deb_A"] == 0
    assert x["valor_A"] == pytest.approx(100 * (1 + 0.0925 - 0.12))


def test_regressao_chaves_desligadas(tmp_path):
    """Com as chaves desligadas, cada tratamento novo calcula igual ao alternativo e nada muda no ano-base."""
    from simulador.despesas import tratamentos
    cfg = _cfg(tmp_path, {k: 0 for k in CHAVES})
    t = tratamentos(cfg, efetivo=False)
    novos = [k for k in t.index if t.at[k, "liga"] and t.at[k, "alternativo"]]
    assert {"midia_imune", "tarifa_bancaria", "refeicao_restaurante", "hospedagem", "brinde", "doacao", "verba_desconto"} <= set(novos)
    x = _calc(cfg, novos + sorted({t.at[k, "alternativo"] for k in novos}), _m1())
    for k in novos:
        a = t.at[k, "alternativo"]
        for ano in ANOS:
            assert x.loc[(k, ano), "valor_A"] == pytest.approx(x.loc[(a, ano), "valor_A"]), (k, ano)
    # chaves ligadas: o ano-base fica idêntico ao valor contábil
    on = _calc(Configuracao(), list(tratamentos().index[tratamentos()["tipo"].isin(["despesa", "receita"])]), _m1())
    assert np.allclose(on.xs(2025, level="ano")["valor_A"], on.xs(2025, level="ano")["valor"])
