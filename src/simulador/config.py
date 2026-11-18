"""Leitura das tabelas de configuração (pasta config/). Todas são CSV com ';' e vírgula decimal, editáveis no Excel."""
from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parents[2]
PASTA_CONFIG = RAIZ / "config"
PASTA_DADOS = RAIZ / "data"
BANCO_PADRAO = PASTA_DADOS / "simulador.db"


def _csv(nome: str, pasta: Path = PASTA_CONFIG) -> pd.DataFrame:
    return pd.read_csv(pasta / nome, sep=";", decimal=",", dtype=str, keep_default_na=False, encoding="utf-8")


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.astype(str).str.replace(",", ".", regex=False), errors="coerce").fillna(0.0)


@dataclass
class Configuracao:
    pasta: Path = PASTA_CONFIG

    def parametros_anos(self) -> pd.DataFrame:
        df = _csv("parametros_anos.csv", self.pasta)
        for c in ["cbs", "ibs", "fator_icms", "pis_cofins_vigente", "ipi_vigente", "teste_compensavel", "is_vigente"]:
            df[c] = _num(df[c])
        # mês do ano em que o IS começa (2027: fevereiro, MP 1.399/2026); antes dele, sem IS e com IPI nos produtos do IS
        df["is_mes_inicio"] = _num(df["is_mes_inicio"]).clip(lower=1).astype(int) if "is_mes_inicio" in df else 1
        df["ano"] = df["ano"].astype(int)
        return df.sort_values("ano").reset_index(drop=True)

    def grupos(self) -> pd.DataFrame:
        df = _csv("grupos_cclasstrib.csv", self.pasta)
        df["reducao"] = _num(df["reducao"])
        df["cclasstrib"] = df["cclasstrib"].str.zfill(6)
        return df

    def regras_anexos(self) -> pd.DataFrame:
        df = _csv("regras_anexos_ncm.csv", self.pasta)
        df["ncm"] = df["ncm"].str.replace(r"\D", "", regex=True)
        df["cclasstrib"] = df["cclasstrib"].str.zfill(6)
        return df

    def monofasico_ncm(self) -> pd.DataFrame:
        """Alíquota concentrada de PIS/COFINS monofásico por prefixo de NCM (embutida no preço da indústria)."""
        if not (self.pasta / "monofasico_ncm.csv").exists():
            return pd.DataFrame(columns=["prefixo", "aliquota", "descricao"])
        df = _csv("monofasico_ncm.csv", self.pasta)
        df["aliquota"] = _num(df["aliquota"])
        return df

    def ncm_suspeitas(self) -> pd.DataFrame:
        """Descrição × NCM que sugerem NCM incorreta no cadastro do cliente (alerta, sem mudar o cálculo)."""
        if not (self.pasta / "ncm_suspeitas.csv").exists():
            return pd.DataFrame(columns=["descricao_regex", "ncm_atual", "ncm_esperada", "motivo"])
        return _csv("ncm_suspeitas.csv", self.pasta)

    def imposto_seletivo(self) -> pd.DataFrame:
        df = _csv("imposto_seletivo.csv", self.pasta)
        df["aliquota"] = _num(df["aliquota"])
        # base do IS: "custo" (custo de compra) ou "varejo" (percentual_base × preço de venda no varejo, ex.: cigarros 15%);
        # especifica_rs: parcela em R$ por vintena (cigarros), além da ad valorem
        df["base_calculo"] = df["base_calculo"].str.strip().str.lower().replace("", "custo") if "base_calculo" in df else "custo"
        df["percentual_base"] = _num(df["percentual_base"]).replace(0, 1.0) if "percentual_base" in df else 1.0
        df["especifica_rs"] = _num(df["especifica_rs"]) if "especifica_rs" in df else 0.0
        # fator de ajuste da importação (MP 1.399/2026, art. 8º): 1,45 bebidas, 1,17 veículos/embarcações/aeronaves, 1,00 demais.
        # Aplicado na parcela das compras do item de origem estrangeira (1º dígito do CST do ICMS = 1, 2, 6 ou 7)
        df["fator_importado"] = _num(df["fator_importado"]).replace(0, 1.0) if "fator_importado" in df else 1.0
        return df

    def ordem_apresentacao(self) -> list[str]:
        """Chaves dos slides na ordem da apresentação; incluir = 0 tira o slide (config/apresentacao_ordem.csv). Sem arquivo: ordem de criação."""
        arq = self.pasta / "apresentacao_ordem.csv"
        if not arq.exists():
            return []
        df = _csv("apresentacao_ordem.csv", self.pasta)
        return [k.strip() for k, i in zip(df["chave"], _num(df["incluir"])) if i and k.strip()]

    def cfop_vendas(self) -> pd.DataFrame:
        """Natureza das Saídas pelos 3 últimos dígitos do CFOP (5/6/7xxx): o que é venda entra na simulação (simular = 1)."""
        arq = self.pasta / "cfop_vendas.csv"
        if not arq.exists():
            return pd.DataFrame(columns=["cfop_final", "natureza", "simular", "descricao"])
        df = _csv("cfop_vendas.csv", self.pasta)
        df["cfop_final"] = df["cfop_final"].str.strip().str.zfill(3)
        df["simular"] = _num(df["simular"]).astype(int)
        return df

    def _cfops_entrada(self) -> pd.DataFrame:
        df = _csv("cfop_compras.csv", self.pasta)
        if "tipo" not in df:
            df["tipo"] = "compra"
        df["tipo"] = df["tipo"].str.strip().str.lower().replace("", "compra")
        return df

    def cfop_compras(self) -> pd.DataFrame:
        """CFOPs de compra para revenda (fonte principal do custo)."""
        df = self._cfops_entrada()
        return df[df["tipo"] == "compra"].reset_index(drop=True)

    def cfop_transferencias(self) -> pd.DataFrame:
        """CFOPs de transferência recebida: custo só para o que ficou sem compra (preço de transferência como custo)."""
        df = self._cfops_entrada()
        return df[df["tipo"].str.startswith("transf")].reset_index(drop=True)

    def producao_interna(self) -> pd.DataFrame:
        """Famílias de produção interna (carne desossada/fracionada na loja): regex da peça comprada e do corte vendido."""
        arq = self.pasta / "producao_interna.csv"
        if not arq.exists():
            return pd.DataFrame(columns=["familia", "insumo", "venda", "descricao"])
        return _csv("producao_interna.csv", self.pasta)

    def aliquota_icms_uf(self) -> dict[str, float]:
        """Alíquota interna (modal) de ICMS por UF, em fração (0,205)."""
        df = _csv("aliquota_icms_uf.csv", self.pasta)
        return dict(zip(df["uf"].str.strip().str.upper(), _num(df["aliquota_interna"]) / 100))

    def cst_pis_cofins(self) -> pd.DataFrame:
        df = _csv("cst_pis_cofins.csv", self.pasta)
        df["gera_credito"] = _num(df["gera_credito"]).astype(int)
        return df

    def tipi(self) -> dict[str, str]:
        df = _csv("tipi_capitulos.csv", self.pasta)
        return dict(zip(df["capitulo"].str.zfill(2), df["descricao"]))

    def gerais(self) -> dict[str, str]:
        df = _csv("parametros_gerais.csv", self.pasta)
        return dict(zip(df["parametro"], df["valor"]))

    def gerais_num(self, chave: str, padrao: float) -> float:
        v = self.gerais().get(chave, "")
        try:
            return float(str(v).replace(",", "."))
        except ValueError:
            return padrao

    def separador_csv(self) -> str:
        return {"PONTO_E_VIRGULA": ";", "VIRGULA": ",", "TAB": "\t"}.get(self.gerais().get("sep_csv", "PONTO_E_VIRGULA"), ";")

    def layouts(self) -> dict:
        return json.loads((self.pasta / "layouts.json").read_text(encoding="utf-8"))

    def salvar_csv(self, nome: str, df: pd.DataFrame) -> None:
        """Grava uma tabela de configuração editada na interface (mantém o padrão ; e vírgula decimal)."""
        df.to_csv(self.pasta / nome, sep=";", decimal=",", index=False, encoding="utf-8")
