"""Exportação dos resultados em CSV (padrão: ';' e vírgula decimal, abre direto no Excel)."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from . import banco
from .config import PASTA_DADOS, Configuracao

CONSULTAS = {
    "beneficios": "SELECT * FROM beneficios ORDER BY situacao, faturamento DESC",
    "resumo_custo": "SELECT * FROM resumo_custo ORDER BY receita_bruta DESC",
    "resultado_total": "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano",
    "resultado_grupo": "SELECT * FROM resultado_agregado WHERE dimensao='grupo' ORDER BY chave, ano",
    "resultado_tipo_mercadologico": "SELECT * FROM resultado_agregado WHERE dimensao='capitulo' ORDER BY chave, ano",
    "resultado_uf": "SELECT * FROM resultado_agregado WHERE dimensao='uf' ORDER BY chave, ano",
    "resultado_imposto_seletivo": "SELECT * FROM resultado_agregado WHERE dimensao='categoria_is' ORDER BY chave, ano",
    "resultado_item": "SELECT * FROM resultado_agregado WHERE dimensao='item' ORDER BY chave, ano",
    "dre": "SELECT linha, ano, valor, ordem FROM dre ORDER BY ordem, ano",
}


def tabela(con, nome: str) -> pd.DataFrame:
    df = banco.ler(con, CONSULTAS[nome])
    if nome == "dre" and not df.empty:
        df = df.pivot(index=["ordem", "linha"], columns="ano", values="valor").sort_index().reset_index().drop(columns="ordem")
        df.columns = [str(c) for c in df.columns]
    return df


def para_csv(df: pd.DataFrame, cfg: Configuracao | None = None) -> bytes:
    cfg = cfg or Configuracao()
    df = df.round(6)
    return df.to_csv(sep=cfg.separador_csv(), decimal=cfg.gerais().get("decimal_csv", ","), index=False).encode("utf-8-sig")


def arquivo_em_uso(destino: str | Path) -> PermissionError:
    """PermissionError com mensagem clara para arquivo de saída aberto em outro programa (Excel, PowerPoint)."""
    return PermissionError(13, f"o arquivo “{Path(destino).name}” está aberto em outro programa (Excel/PowerPoint) – feche-o e gere de novo",
                           str(destino))


def fechar_xlsx(wb, destino: str | Path) -> None:
    """Fecha o Workbook do xlsxwriter; arquivo aberto no Excel (FileCreateError, que não herda de PermissionError) vira PermissionError."""
    from xlsxwriter.exceptions import FileCreateError
    try:
        wb.close()
    except (FileCreateError, PermissionError) as ex:
        raise arquivo_em_uso(destino) from ex


def exportar_tudo(con, pasta: Path | None = None, cfg: Configuracao | None = None) -> list[Path]:
    pasta = Path(pasta or PASTA_DADOS / "saida"); pasta.mkdir(parents=True, exist_ok=True)
    out = []
    for nome in CONSULTAS:
        try:
            df = tabela(con, nome)
        except Exception:
            continue
        arq = pasta / f"{nome}.csv"
        try:
            arq.write_bytes(para_csv(df, cfg))
        except PermissionError as ex:
            raise arquivo_em_uso(arq) from ex
        out.append(arq)
    return out
