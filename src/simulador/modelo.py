"""Planilha MODELO (vazia) para o cliente preencher: abas Entradas, Saídas e Cadastro com os nomes de coluna exatos
que o sistema reconhece, mais uma aba de Instruções. Gerada a partir de config/layouts.json (fonte única do layout)."""
from __future__ import annotations

import io
from pathlib import Path

import xlsxwriter

from .config import Configuracao

NAVY, GOLD, CINZA = "#002366", "#E59A19", "#7F7F7F"
TIPOS_MODELO = ["entradas", "saidas", "cadastro"]


def _escrever(wb: xlsxwriter.Workbook, layouts: dict, tipos: list[str]) -> None:
    tit = wb.add_format({"bold": True, "font_size": 14, "font_color": NAVY})
    sub = wb.add_format({"italic": True, "font_color": "#595959", "text_wrap": True, "valign": "top"})
    sec = wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY})
    hd = wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1, "text_wrap": True, "valign": "vcenter", "align": "center"})
    hd_opc = wb.add_format({"bold": True, "font_color": "white", "bg_color": CINZA, "border": 1, "text_wrap": True, "valign": "vcenter", "align": "center"})
    cel = wb.add_format({"border": 1, "text_wrap": True, "valign": "top"})
    obr = wb.add_format({"border": 1, "bold": True, "font_color": GOLD, "align": "center", "valign": "top"})
    txt = wb.add_format({"num_format": "@"})
    num = wb.add_format({"num_format": "#,##0.00"})
    # ---- Instruções
    ws = wb.add_worksheet("Instruções")
    ws.set_column("A:A", 24); ws.set_column("B:B", 12); ws.set_column("C:C", 16); ws.set_column("D:D", 22); ws.set_column("E:E", 80)
    ws.write("A1", "Planilha modelo – Simulador da Reforma Tributária (IBS/CBS e Imposto Seletivo)", tit)
    regras = ["• Preencha uma aba por tipo de informação. Não altere os nomes das colunas da linha 1 de cada aba (são eles que o sistema reconhece).",
              "• Colunas com cabeçalho AZUL são obrigatórias; CINZA são opcionais. Os códigos de Loja e de Item devem ser os mesmos nas três abas.",
              "• Loja: informe o código da loja OU o CNPJ do estabelecimento (coluna CNPJ da Loja) – mas use o MESMO identificador em Entradas e Saídas.",
              "• Período: nas Saídas, o mês da venda (AAAA-MM ou data). Nas Entradas, a Data de Entrada é recomendada para conferir a cobertura das compras.",
              "• Valores em reais (R$), com até 2 casas decimais. Quantidades na mesma unidade em compras e vendas (unidade, kg, litro…).",
              "• Período: as Entradas devem cobrir as compras que formaram o estoque vendido (recomendado: 6 a 12 meses antes e durante o período das Saídas).",
              "• Arquivos grandes podem ser enviados em vários arquivos com o mesmo layout (ex.: um por mês), em .xlsx ou .csv com separador ';'."]
    for i, r in enumerate(regras):
        ws.merge_range(2 + i, 0, 2 + i, 4, r, sub)
    lin = 11
    for t in tipos:
        lay = layouts[t]
        ws.merge_range(lin, 0, lin, 4, f"Aba \"{lay['aba_modelo']}\" – {lay['descricao']}", sec); lin += 1
        for j, h in enumerate(["Coluna", "Obrigatória", "Tipo", "Exemplo", "O que informar"]):
            ws.write(lin, j, h, hd)
        lin += 1
        for spec in lay["campos"].values():
            alt = lay["campos"].get(spec.get("alternativa", ""), {}).get("modelo")
            txt_obr = (f"Sim (ou {alt})" if alt else "Sim") if spec["obrigatorio"] else "Não"
            ws.write(lin, 0, spec["modelo"], cel); ws.write(lin, 1, txt_obr, obr if spec["obrigatorio"] else cel)
            ws.write(lin, 2, spec.get("tipo", ""), cel); ws.write_string(lin, 3, str(spec.get("exemplo", "")), cel); ws.write(lin, 4, spec.get("descricao", ""), cel)
            lin += 1
        lin += 1
    # ---- abas de preenchimento (vazias, só cabeçalho)
    for t in tipos:
        lay = layouts[t]
        ws = wb.add_worksheet(lay["aba_modelo"])
        for j, spec in enumerate(lay["campos"].values()):
            ws.write(0, j, spec["modelo"], hd if spec["obrigatorio"] else hd_opc)
            ws.write_comment(0, j, f"{'OBRIGATÓRIA' if spec['obrigatorio'] else 'Opcional'} – {spec.get('tipo', '')}\n{spec.get('descricao', '')}\nEx.: {spec.get('exemplo', '')}",
                             {"x_scale": 2.2, "y_scale": 1.6})
            ws.set_column(j, j, max(14, len(spec["modelo"]) + 4), num if spec.get("tipo") == "R$" else txt)
        ws.set_row(0, 32); ws.freeze_panes(1, 0)


def gerar_modelo(destino: str | Path | io.BytesIO, tipos: list[str] | None = None, cfg: Configuracao | None = None):
    """Gera a planilha modelo (todas as abas ou só as de `tipos`). `destino` pode ser um caminho ou um BytesIO."""
    cfg = cfg or Configuracao(); tipos = tipos or TIPOS_MODELO
    wb = xlsxwriter.Workbook(destino if not isinstance(destino, Path) else str(destino), {"in_memory": isinstance(destino, io.BytesIO)})
    _escrever(wb, cfg.layouts(), tipos)
    wb.close()
    return destino


def modelo_bytes(tipos: list[str] | None = None, cfg: Configuracao | None = None) -> bytes:
    buf = io.BytesIO(); gerar_modelo(buf, tipos, cfg); return buf.getvalue()


def gerar_modelos_na_pasta(pasta: str | Path, cfg: Configuracao | None = None) -> list[Path]:
    """Grava a planilha completa e uma planilha por tipo."""
    pasta = Path(pasta); pasta.mkdir(parents=True, exist_ok=True)
    cfg = cfg or Configuracao(); lay = cfg.layouts()
    saida = [pasta / "Modelo - Planilhas de Análise (Entradas, Saídas e Cadastro).xlsx"]
    gerar_modelo(saida[0], None, cfg)
    for t in TIPOS_MODELO:
        p = pasta / f"Modelo - {lay[t]['aba_modelo']}.xlsx"; gerar_modelo(p, [t], cfg); saida.append(p)
    return saida
