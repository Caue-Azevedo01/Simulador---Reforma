"""Simulador da Reforma Tributária – painel em Qt (PySide6), identidade visual BMS.

Fluxo:
  1. Documentos: adicionar arquivos/pasta -> conferir o tipo e as colunas (primeiros valores) -> importar UMA vez para o banco do
     projeto (dados.db, só as colunas escolhidas). Cada documento mostra a situação da importação.
  2. Processar: escolher os meses de VENDAS (lista instantânea, do banco) -> o motor lê do banco e projeta 2025–2033.
     As compras servem só para levantar o custo das mercadorias vendidas (compra do mês ou a mais recente antes).
  3. Benefícios e Resultado: enquadramento, projeção, DRE e cobertura de custo.
  4. Exportar: Excel e apresentação em PowerPoint.
O motor é o mesmo do painel anterior (src/simulador); as tarefas pesadas rodam em processo separado (simulador.tarefas).
"""
from __future__ import annotations

import json
import os
import shutil
import re
import sys
from collections import deque

PASTA = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(PASTA, "src")
if SRC not in sys.path:
    sys.path.insert(0, SRC)

from PySide6.QtCore import QProcess, QProcessEnvironment, QSize, Qt, QTimer  # noqa: E402
from PySide6.QtGui import QAction, QBrush, QColor, QFont, QIcon, QPainter, QPen, QPixmap  # noqa: E402
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QFrame,  # noqa: E402
                               QGridLayout, QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QListWidget,
                               QListWidgetItem, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar, QPushButton,
                               QScrollArea, QSizePolicy, QSplitter, QStackedWidget, QButtonGroup, QTabBar, QTableWidget, QTableWidgetItem, QTabWidget, QTextBrowser,
                               QVBoxLayout, QWidget)

# funções de projeto, formatação e textos do manual: painel_comum.py (sem tkinter – o painel Qt não depende do Tk)
from painel_comum import (CABECALHOS_CLIENTE, CHECKLIST, EXTENSOES, MANUAL_DICAS, MANUAL_DOCS, MANUAL_POLITICAS,  # noqa: E402
                          MANUAL_PROJETOS, MARCA_EXCLUIR, OBRIGATORIOS, PARAMETROS, PASTA_CONFIG, POLITICA_LEGADA, POLITICAS,
                          PROJETOS, TIPOS_DOC, assinatura_parametros, classifica, cria_projeto, cria_tabela_cliente, data_iso_br,
                          dentro_do_projeto, fmt_int, fmt_num, fmt_pct, fmt_rs, grava_projeto, _agora, itens_do_projeto,
                          lista_projetos, nome_relatorio, pasta_projeto, python_console)

# ------------------------------------------------------------------ identidade visual BMS
NAVY, NAVY_2, GOLD = "#002366", "#0B3A8C", "#E59A19"
TEXTO, TEXTO2, BORDA = "#1F2937", "#5F6B7D", "#D6DFEB"
# visual moderno: fundo azul-acinzentado, cartões e tabelas em azul bem claro (sem branco puro)
FUNDO, CARTAO, CARTAO_2, AZUL_CLARO, AZUL_LINHA = "#E9EEF5", "#F5F8FC", "#EEF3FA", "#E3ECF8", "#E8EEF7"
VERDE, VERMELHO, AMBAR = "#2E7D5B", "#BF4F4D", "#B7791F"
# logo atualizado (2026) só no painel; os relatórios (apresentacao.py) continuam com logo_bms_branco/colorido.png
LOGO_BRANCO = os.path.join(PASTA, "assets", "logo_bms_2026_branco.png")
ICONE = os.path.join(PASTA, "icone_simulador_bms_2026.ico")
CHECK_IMG = os.path.join(PASTA, "assets", "check_branco.png").replace("\\", "/")   # visto da caixa de seleção marcada
SETA_IMG = os.path.join(PASTA, "assets", "seta_baixo.png").replace("\\", "/")      # seta das listas suspensas
# O Windows guarda o ícone em cache pelo caminho do arquivo e pelo APP_ID: ao trocar o ícone, use um nome de arquivo
# novo e mude o sufixo do APP_ID, senão a barra de tarefas e o atalho continuam mostrando o antigo.
APP_ID = "BMS.SimuladorReformaTributaria.qt2"
CONFIG_QT = os.path.join(PASTA, "painel_qt.json")
ROTULO_ORIGEM = {"nome": "✔ nome", "sugestão": "≈ sugestão", "conteúdo": "≈ conteúdo", "usuário": "✎ escolhida"}
MESES = ("jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez")

PASSOS_M2 = ("Operação (módulo 1)", "Balancete (ECD)", "Vínculo revisado", "Exportar")
G_OK, G_PASTA = "", ""
VISTAS_RC = ("Contas vinculadas", "A revisar", "A identificar / fora", "Resultado")
TODOS_TRAT = "Todos os tratamentos"
CAB_TODAS = ("☐ Selecionar tudo", "☑ Selecionar tudo")

# Textos do Manual próprios deste painel (os de painel_reforma.py descrevem o painel antigo em Tk: cópia das planilhas,
# duplo clique para renomear, tecla Delete, "Limpar todos" e modo escuro não existem aqui).
MANUAL_PROJETOS_QT = [
    "Cada cliente é um projeto (lista à esquerda). Ao abrir, o painel volta no último projeto usado.",
    "Os dois módulos usam a mesma lista de projetos: o módulo 2 (Resultado completo) parte do processamento do módulo 1.",
    "Banco do projeto: só as colunas escolhidas na conferência vão para o banco, na pasta 'Projetos do painel', ao lado do painel. "
    "O arquivo original não é copiado nem alterado; depois de importado, o projeto não depende mais dele.",
    "Renomear: botão 'Renomear', abaixo da lista de projetos.",
    "Tirar documentos: selecione as linhas na tabela da aba Documentos e use 'Remover'.",
    "Excluir: o botão 'Excluir', abaixo da lista, apaga o projeto e o banco com os dados importados. Os arquivos originais e os "
    "relatórios já exportados não são apagados.",
]
MANUAL_DICAS_QT = [
    MANUAL_DICAS[0],
    MANUAL_DICAS[1],
    "Documento 'não reconhecido': dê dois cliques nele na aba Documentos para indicar o tipo e as colunas na conferência.",
    MANUAL_DICAS[3],
    MANUAL_DICAS[4],
]

QSS = f"""
QMainWindow, QDialog {{ background: {FUNDO}; }}
QWidget {{ font-family: 'Segoe UI', 'Segoe UI Symbol'; font-size: 10pt; color: {TEXTO}; }}
QScrollArea {{ background: {FUNDO}; border: none; }}
QScrollArea > QWidget > QWidget {{ background: {FUNDO}; }}
QTabWidget > QStackedWidget > QWidget {{ background: {FUNDO}; }}
#lateral {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 {NAVY}, stop:1 #031A4A); }}
#lateral QLabel {{ color: white; }}
#lateral QListWidget {{ background: transparent; border: none; color: white; font-size: 10pt; }}
#lateral QListWidget::item {{ padding: 8px 10px; border-radius: 6px; }}
#lateral QListWidget::item:selected {{ background: {NAVY_2}; color: white; border-left: 3px solid {GOLD}; }}
#lateral QListWidget::item:hover {{ background: rgba(255, 255, 255, 0.08); }}
#lateral QPushButton {{ background: rgba(255, 255, 255, 0.06); color: white; border: 1px solid #3B5BA0; padding: 6px; border-radius: 6px; }}
#lateral QPushButton:hover {{ background: {NAVY_2}; }}
#lateral QPushButton#modulo {{ text-align: left; padding: 0; border: none; border-left: 3px solid transparent; background: transparent;
                              border-radius: 6px; margin-bottom: 2px; min-height: 52px; }}
#lateral QPushButton#modulo:hover {{ background: rgba(255, 255, 255, 0.08); }}
#lateral QPushButton#modulo:checked {{ background: {NAVY_2}; border-left: 3px solid {GOLD}; }}
#lateral QLabel#mod_tit {{ font-weight: 700; font-size: 10pt; background: transparent; }}
#lateral QLabel#mod_desc {{ color: rgba(255, 255, 255, 0.62); font-size: 8.5pt; background: transparent; }}
#lateral QLabel#lat_secao {{ color: #E8B866; font-size: 8pt; font-weight: 700; letter-spacing: 1.5px; padding-left: 2px; }}
#lateral QPushButton#lat_novo {{ background: {GOLD}; color: {NAVY}; border: none; font-weight: 700; }}
#lateral QPushButton#lat_novo:hover {{ background: #F2B655; }}
#lateral QPushButton#lat_perigo {{ color: #F3B7B5; border-color: #7A4A63; }}
#lateral QPushButton#lat_perigo:hover {{ background: rgba(191, 79, 77, 0.35); color: white; border-color: {VERMELHO}; }}
#rotulo_log {{ font-size: 8pt; font-weight: 700; color: {TEXTO2}; letter-spacing: 1px; background: transparent; padding-top: 4px; }}
#cabecalho {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {CARTAO}, stop:1 {AZUL_CLARO}); border-bottom: 3px solid {GOLD}; }}
#titulo {{ font-size: 17pt; font-weight: 700; color: {NAVY}; }}
#subtitulo {{ color: {TEXTO2}; background: transparent; }}
QTabWidget::pane {{ border: none; background: {FUNDO}; }}
QTabBar {{ background: transparent; }}
QTabBar::tab {{ background: transparent; padding: 8px 18px; margin: 6px 2px 4px 2px; color: {TEXTO2}; font-weight: 600;
               border-radius: 14px; }}
QTabBar::tab:hover {{ background: {AZUL_CLARO}; color: {NAVY}; }}
QTabBar::tab:selected {{ background: {NAVY}; color: white; }}
QPushButton {{ background: {CARTAO_2}; border: 1px solid {BORDA}; border-radius: 6px; padding: 6px 14px; min-height: 18px; }}
QPushButton:hover {{ background: {AZUL_CLARO}; border-color: {NAVY_2}; }}
QPushButton:pressed {{ background: #D5E2F4; }}
QPushButton:disabled {{ color: #A0A7B4; background: {AZUL_LINHA}; }}
QPushButton#primario {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 {NAVY_2}, stop:1 {NAVY}); color: white; border: none;
                        font-weight: 700; padding: 6px 20px; border-radius: 6px; }}
QPushButton#primario:pressed {{ background: {NAVY}; padding-top: 7px; padding-bottom: 5px; }}QPushButton#primario:hover {{ background: {NAVY_2}; }}
QPushButton#primario:disabled {{ background: #9AA6BD; }}
#segmento {{ background: {CARTAO}; border: 1px solid {BORDA}; border-radius: 6px; }}
#seg_div {{ background: {BORDA}; border: none; margin: 6px 0; }}
QPushButton#seg, QPushButton#seg_perigo {{ background: transparent; border: none; border-radius: 0; padding: 6px 12px; color: {TEXTO}; }}
QPushButton#seg:hover {{ background: {AZUL_CLARO}; color: {NAVY}; }}
QPushButton#seg_perigo {{ color: {VERMELHO}; }}
QPushButton#seg_perigo:hover {{ background: #F6E3E3; }}
QPushButton#seg:pressed, QPushButton#seg_perigo:pressed {{ background: #D5E2F4; }}
QPushButton#na_celula {{ padding: 2px 10px; min-height: 0; }}
QPushButton#perigo {{ background: #F8ECEC; color: {VERMELHO}; border: 1px solid #E3C4C3; font-weight: 600; }}
QPushButton#perigo:hover {{ background: #F1DADA; border-color: {VERMELHO}; }}
QTableWidget {{ background: {CARTAO}; border: 1px solid {BORDA}; border-radius: 8px; gridline-color: {AZUL_LINHA};
               selection-background-color: #CFDDF3; selection-color: {TEXTO}; alternate-background-color: {CARTAO_2}; }}
QHeaderView::section {{ background: {NAVY}; color: white; padding: 6px; border: none; font-weight: 600; }}
QTableCornerButton::section {{ background: {NAVY}; border: none; }}
QProgressBar {{ border: 1px solid {BORDA}; border-radius: 7px; background: {AZUL_LINHA}; text-align: center; height: 14px; }}
QProgressBar::chunk {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {GOLD}, stop:1 #F2B655); border-radius: 6px; }}
QPlainTextEdit {{ background: {CARTAO_2}; border: 1px solid {BORDA}; border-radius: 8px; font-family: Consolas; font-size: 9pt; }}
QTextBrowser {{ background: {CARTAO}; border: 1px solid {BORDA}; border-radius: 8px; }}
QTextBrowser#manual {{ background: {FUNDO}; border: none; }}
QLineEdit {{ background: #FAFCFF; border: 1px solid {BORDA}; border-radius: 6px; padding: 6px 8px; min-height: 18px; }}
QLineEdit:focus {{ border-color: {NAVY_2}; }}
QListWidget {{ background: {CARTAO}; border: 1px solid {BORDA}; border-radius: 8px; }}
#cartao {{ background: {CARTAO}; border: 1px solid {BORDA}; border-radius: 10px; }}
#faixa {{ background: {CARTAO_2}; border: 1px solid {BORDA}; border-radius: 8px; }}
#faixa QLabel {{ background: transparent; }}
#rotulo_faixa {{ font-weight: 700; color: {NAVY}; }}
#secao {{ font-size: 12pt; font-weight: 700; color: {NAVY}; background: transparent; }}
#kpi {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 {CARTAO}, stop:1 {AZUL_CLARO}); border: 1px solid {BORDA};
        border-left: 4px solid {NAVY}; border-radius: 10px; }}
#kpi_alerta {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #FBF6F6, stop:1 #F6E9E9); border: 1px solid #E6CFCF;
               border-left: 4px solid {VERMELHO}; border-radius: 10px; }}
#kpi QLabel, #kpi_alerta QLabel, #cartao QLabel {{ background: transparent; }}
#kpi_valor {{ font-size: 16pt; font-weight: 700; color: {NAVY}; }}
#kpi_rotulo {{ font-size: 8pt; font-weight: 700; color: {TEXTO2}; letter-spacing: 1px; }}
#aviso {{ background: #FBF1DD; border: 1px solid #E9C98B; border-radius: 8px; color: #8A5A00; padding: 10px; }}
#info {{ background: {AZUL_CLARO}; border: 1px solid #BFD1EC; border-left: 4px solid {NAVY}; border-radius: 8px; color: {NAVY}; padding: 10px; }}
QComboBox {{ background: #FAFCFF; border: 1px solid {BORDA}; border-radius: 6px; padding: 4px 8px; min-height: 18px; }}
QComboBox:hover, QComboBox:focus {{ border-color: {NAVY_2}; }}
QComboBox::drop-down {{ subcontrol-origin: padding; subcontrol-position: center right; width: 22px; border: none; background: transparent; }}
QComboBox::down-arrow {{ image: url("{SETA_IMG}"); width: 12px; height: 8px; }}
QComboBox::down-arrow:disabled {{ image: none; }}
QComboBox QAbstractItemView {{ background: {CARTAO}; selection-background-color: {AZUL_CLARO}; selection-color: {TEXTO}; }}
QCheckBox {{ background: transparent; }}
QTableWidget::indicator, QCheckBox::indicator {{ width: 15px; height: 15px; border: 1px solid #8A94A6; border-radius: 4px; background: #FAFCFF; }}
QTableWidget::indicator:checked, QCheckBox::indicator:checked {{ background: {NAVY}; border-color: {NAVY}; image: url("{CHECK_IMG}"); }}
QTableWidget::indicator:hover, QCheckBox::indicator:hover {{ border-color: {NAVY_2}; }}
QCheckBox::indicator:disabled {{ background: {AZUL_LINHA}; border-color: {BORDA}; }}
QCheckBox:disabled {{ color: #A0A7B4; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #C3CFE0; border-radius: 4px; min-height: 30px; }}
QScrollBar::handle:vertical:hover {{ background: #9FB2CE; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: #C3CFE0; border-radius: 4px; min-width: 30px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QToolTip {{ background: {NAVY}; color: white; border: none; padding: 6px; border-radius: 4px; }}
"""


def identidade_windows(hwnd: int) -> None:
    """Grava na janela o AppUserModelID, o comando para reabrir e o ícone. O Python da Microsoft Store é um app empacotado:
    sem isso a barra de tarefas mostra o ícone do Python em vez do ícone do simulador (mesma técnica do painel anterior)."""
    if os.name != "nt":
        return
    try:
        import ctypes
        import uuid
        from ctypes import POINTER, Structure, byref, c_ubyte, c_ulong, c_ushort, c_void_p, c_wchar_p, cast, memmove

        class GUID(Structure):
            _fields_ = [("a", c_ulong), ("b", c_ushort), ("c", c_ushort), ("d", c_ubyte * 8)]

        class PROPERTYKEY(Structure):
            _fields_ = [("fmtid", GUID), ("pid", c_ulong)]

        class PROPVARIANT(Structure):
            _fields_ = [("vt", c_ushort), ("r1", c_ushort), ("r2", c_ushort), ("r3", c_ushort), ("p", c_wchar_p), ("pad", c_void_p)]

        def guid(t):
            g = GUID()
            memmove(byref(g), uuid.UUID(t).bytes_le, 16)
            return g

        ps = c_void_p()
        iid = guid("886d8eeb-8cf2-4446-8d02-cdba1dbdcf99")   # IPropertyStore
        if ctypes.windll.shell32.SHGetPropertyStoreForWindow(c_void_p(hwnd), byref(iid), byref(ps)) != 0:
            return
        vtbl = cast(cast(ps, POINTER(c_void_p))[0], POINTER(c_void_p))
        set_value = ctypes.WINFUNCTYPE(ctypes.c_long, c_void_p, POINTER(PROPERTYKEY), POINTER(PROPVARIANT))(vtbl[6])
        commit = ctypes.WINFUNCTYPE(ctypes.c_long, c_void_p)(vtbl[7])
        release = ctypes.WINFUNCTYPE(c_ulong, c_void_p)(vtbl[2])
        fmt = "9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"   # PKEY_AppUserModel_*
        pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        valores = {2: f'"{pyw}" "{os.path.abspath(__file__)}"',   # RelaunchCommand
                   3: f"{ICONE},0",                                # RelaunchIconResource
                   4: "Simulador Reforma Tributária – BMS",        # RelaunchDisplayNameResource
                   5: APP_ID}                                      # ID (gravado por último)
        for pid, val in valores.items():
            set_value(ps, byref(PROPERTYKEY(guid(fmt), pid)), byref(PROPVARIANT(31, 0, 0, 0, val, None)))
        commit(ps)
        release(ps)
    except Exception:  # noqa: BLE001 – só visual: sem isso o painel funciona igual
        pass


def mes_txt(p: str) -> str:
    return f"{MESES[int(p[5:7]) - 1]}/{p[:4]}" if p and len(p) == 7 and p[4] == "-" else (p or "sem data")


def item_tab(texto, alinhar=Qt.AlignLeft, cor=None, negrito=False, dado=None) -> QTableWidgetItem:
    it = QTableWidgetItem(str(texto))
    it.setTextAlignment(int(alinhar | Qt.AlignVCenter))
    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
    if cor:
        it.setForeground(QBrush(QColor(cor)))
    if negrito:
        f = it.font(); f.setBold(True); it.setFont(f)
    if dado is not None:
        it.setData(Qt.UserRole, dado)
    return it


def tabela(colunas: list[tuple[str, int]], linhas: list[list], direita: set[int] = frozenset(), cores: list | None = None,
           negrito: list[bool] | None = None, altura_max: int | None = None) -> QTableWidget:
    """Tabela só de leitura. colunas = [(título, largura)]; direita = índices alinhados à direita (números)."""
    t = QTableWidget(len(linhas), len(colunas))
    t.setHorizontalHeaderLabels([c for c, _ in colunas])
    t.verticalHeader().setVisible(False)
    t.setAlternatingRowColors(True)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    for j, (_, w) in enumerate(colunas):
        t.setColumnWidth(j, w)
    t.horizontalHeader().setStretchLastSection(True)
    for i, lin in enumerate(linhas):
        cor = None
        if cores is not None and cores[i] is not None:
            cor = VERDE if cores[i] > 0 else (VERMELHO if cores[i] < 0 else None)
        for j, v in enumerate(lin):
            t.setItem(i, j, item_tab(v, Qt.AlignRight if j in direita else Qt.AlignLeft, cor if j == len(lin) - 1 else None,
                                     bool(negrito and negrito[i])))
    t.resizeRowsToContents()
    alt = t.horizontalHeader().height() + sum(t.rowHeight(i) for i in range(t.rowCount())) + 6
    t.setMinimumHeight(min(alt, altura_max or 10_000))
    t.setMaximumHeight(min(alt, altura_max or 10_000) if altura_max is None or alt < altura_max else altura_max)
    return t


class GraficoAnos(QWidget):
    """Barras do lucro bruto por ano e linha da margem bruta (QPainter, sem dependências)."""

    def __init__(self, dados: list[tuple[int, float, float]]):
        super().__init__()
        self.dados = dados
        self.setMinimumHeight(260)

    def paintEvent(self, _):
        if not self.dados:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        w, h = self.width(), self.height()
        esq, dir_, topo, base_ = 60, 20, 30, 40
        lucros = [d[1] or 0 for d in self.dados]
        mx, mn = max(lucros + [0]), min(lucros + [0])
        faixa = (mx - mn) or 1
        y0 = topo + (h - topo - base_) * mx / faixa
        n = len(self.dados)
        largura = (w - esq - dir_) / n
        # grade horizontal suave (quartos da escala positiva) e legenda no canto superior direito
        grade = QPen(QColor("#DCE4EF")); grade.setStyle(Qt.DashLine); p.setPen(grade)
        for k in (1, 2, 3, 4):
            yg = y0 - (y0 - topo) * k / 4
            if yg >= topo - 1:
                p.drawLine(esq, int(yg), w - dir_, int(yg))
        p.setPen(QPen(QColor(BORDA)))
        p.drawLine(esq, int(y0), w - dir_, int(y0))
        lx = w - dir_ - 250
        p.fillRect(lx, 4, 12, 12, QColor(NAVY))
        p.setPen(QPen(QColor(TEXTO2))); p.drawText(lx + 18, 2, 100, 16, Qt.AlignLeft | Qt.AlignVCenter, "Lucro bruto")
        p.setPen(QPen(QColor(GOLD), 3)); p.drawLine(lx + 120, 10, lx + 140, 10)
        p.setBrush(QColor(GOLD)); p.drawEllipse(lx + 127, 7, 6, 6); p.setBrush(Qt.NoBrush)
        p.setPen(QPen(QColor(TEXTO2))); p.drawText(lx + 148, 2, 110, 16, Qt.AlignLeft | Qt.AlignVCenter, "Margem bruta")
        margens = [d[2] or 0 for d in self.dados]
        mmax = max(abs(m) for m in margens) or 1
        pontos = []
        for i, (ano, lb, mg) in enumerate(self.dados):
            x = esq + i * largura + largura * 0.2
            alt = (h - topo - base_) * (lb or 0) / faixa
            cor = QColor(NAVY) if (lb or 0) >= 0 else QColor(VERMELHO)
            p.fillRect(int(x), int(y0 - max(alt, 0)), int(largura * 0.6), int(abs(alt)), cor)
            p.setPen(QPen(QColor(TEXTO)))
            p.drawText(int(esq + i * largura), h - base_ + 4, int(largura), 18, Qt.AlignCenter, str(ano))
            p.setPen(QPen(QColor(TEXTO2)))
            p.drawText(int(esq + i * largura), h - base_ + 20, int(largura), 18, Qt.AlignCenter, fmt_pct(mg))
            pontos.append((x + largura * 0.3, topo + 10 + (h - topo - base_ - 20) * (1 - ((mg or 0) + mmax) / (2 * mmax))))
        p.setPen(QPen(QColor(GOLD), 3))
        for a, b in zip(pontos, pontos[1:]):
            p.drawLine(int(a[0]), int(a[1]), int(b[0]), int(b[1]))
        p.setBrush(QColor(GOLD))
        for x, y in pontos:
            p.drawEllipse(int(x) - 4, int(y) - 4, 8, 8)
        p.setPen(QPen(QColor(TEXTO2)))
        p.drawText(4, int(topo), esq - 8, 16, Qt.AlignRight, fmt_num(mx / 1e6, 1) + " mi")
        p.drawText(4, int(y0) - 8, esq - 8, 16, Qt.AlignRight, "0")
        p.end()


def kpi(rotulo: str, valor: str, sub: str = "", alerta: bool = False) -> QFrame:
    f = QFrame(); f.setObjectName("kpi_alerta" if alerta else "kpi")
    lay = QVBoxLayout(f); lay.setContentsMargins(14, 10, 14, 10); lay.setSpacing(2)
    a = QLabel(rotulo.upper()); a.setObjectName("kpi_rotulo")
    b = QLabel(valor); b.setObjectName("kpi_valor"); a.setWordWrap(True)
    if alerta:
        b.setStyleSheet(f"color: {VERMELHO};")
    lay.addWidget(a); lay.addWidget(b)
    if sub:
        c = QLabel(sub); c.setObjectName("subtitulo"); c.setWordWrap(True); lay.addWidget(c)
    return f


ESTILO_PASSO = {
    "feito": f"padding: 3px 12px; border-radius: 13px; background: #E6F2EC; color: {VERDE}; font-weight: 600; border: 1px solid #C5E1D2;",
    "atual": f"padding: 3px 12px; border-radius: 13px; background: {NAVY}; color: white; font-weight: 700; border: 2px solid {GOLD};",
    "futuro": f"padding: 3px 12px; border-radius: 13px; background: transparent; color: {TEXTO2}; border: 1px dashed #B8C4D6;",
}


def divisor() -> QFrame:
    """Traço vertical fino que separa grupos de botões numa barra."""
    d = QFrame(); d.setFixedSize(1, 22); d.setStyleSheet(f"background: {BORDA}; border: none;")
    return d


_FONTE_ICONES = None


def icone(glifo: str, cor: str = NAVY, tam: int = 16) -> QIcon:
    """Ícone monocromático a partir da fonte de ícones do Windows (Segoe Fluent Icons; no Windows 10, Segoe MDL2 Assets).
    Sem a fonte, devolve um ícone vazio e o botão fica só com o texto."""
    global _FONTE_ICONES
    if _FONTE_ICONES is None:
        from PySide6.QtGui import QFontDatabase
        fam = set(QFontDatabase.families())
        _FONTE_ICONES = next((f for f in ("Segoe Fluent Icons", "Segoe MDL2 Assets") if f in fam), "")
    if not glifo or not _FONTE_ICONES:
        return QIcon()
    px = QPixmap(tam * 2, tam * 2); px.setDevicePixelRatio(2); px.fill(Qt.transparent)
    p = QPainter(px); p.setRenderHint(QPainter.Antialiasing); p.setRenderHint(QPainter.TextAntialiasing)
    f = QFont(_FONTE_ICONES); f.setPixelSize(int(tam * 0.85)); p.setFont(f); p.setPen(QColor(cor))
    p.drawText(0, 0, tam, tam, Qt.AlignCenter, glifo); p.end()
    return QIcon(px)


def segmento(botoes) -> QFrame:
    """Grupo segmentado: botões colados num só bloco, separados por traços finos.
    botoes = [(texto, glifo do ícone ou "", função, dica, perigo)]."""
    f = QFrame(); f.setObjectName("segmento"); f.botoes = []     # f.botoes: os QPushButton, na ordem (para quem precisa da referência)
    h = QHBoxLayout(f); h.setContentsMargins(0, 0, 0, 0); h.setSpacing(0)
    for i, (txt, glifo, fn, dica, perigo) in enumerate(botoes):
        if i:
            d = QFrame(); d.setObjectName("seg_div"); d.setFixedWidth(1); h.addWidget(d)
        b = QPushButton(f" {txt}" if glifo else txt)       # espaço = respiro entre o ícone e o texto
        b.setObjectName("seg_perigo" if perigo else "seg"); b.setCursor(Qt.PointingHandCursor)
        b.setIcon(icone(glifo, VERMELHO if perigo else NAVY)); b.setToolTip(dica); b.clicked.connect(fn)
        h.addWidget(b); f.botoes.append(b)
    return f


def monta_etapas(nomes) -> tuple[QWidget, list[QLabel]]:
    """Indicador de progresso compacto: etapas em pílulas ligadas por um traço fino (centralizado no cabeçalho)."""
    w = QWidget(); w.setStyleSheet("background: transparent;")
    h = QHBoxLayout(w); h.setContentsMargins(0, 0, 0, 0); h.setSpacing(0)
    rotulos = []
    for i, n in enumerate(nomes):
        if i:
            ln = QFrame(); ln.setFixedSize(18, 2); ln.setStyleSheet("background: #B8C4D6; border: none;"); h.addWidget(ln, 0, Qt.AlignVCenter)
        lb = QLabel(f"{i + 1}  {n}"); lb.setFixedHeight(28); lb.setStyleSheet(ESTILO_PASSO["futuro"])
        h.addWidget(lb, 0, Qt.AlignVCenter); rotulos.append(lb)
    return w, rotulos


def pinta_passo(lb: QLabel, i: int, nome: str, estado: str) -> None:
    lb.setText(f"✔  {nome}" if estado == "feito" else f"{i + 1}  {nome}")
    lb.setStyleSheet(ESTILO_PASSO[estado])


def secao(titulo: str, sub: str = "") -> tuple[QFrame, QVBoxLayout]:
    f = QFrame(); f.setObjectName("cartao")
    lay = QVBoxLayout(f); lay.setContentsMargins(18, 14, 18, 14)
    t = QLabel(titulo); t.setObjectName("secao"); t.setWordWrap(True); lay.addWidget(t)
    if sub:
        s = QLabel(sub); s.setObjectName("subtitulo"); s.setWordWrap(True); lay.addWidget(s)
    return f, lay


class ComboTabela(QComboBox):
    """Caixa de seleção dentro de tabela: a roda do mouse rola a tabela e NÃO troca o valor (evita revisões acidentais)."""

    def __init__(self, *a):
        super().__init__(*a)
        self.setFocusPolicy(Qt.StrongFocus)

    def wheelEvent(self, e):
        e.ignore()


# ====================================================================================================================
class ConferenciaColunas(QDialog):
    """Antes de importar: tipo de cada documento e coluna da planilha para cada campo (com os primeiros valores).
    Só as colunas escolhidas vão para o banco do projeto."""

    NAO_USAR = "(não usar)"

    def __init__(self, pai, itens: list[dict], foco: dict | None = None):
        super().__init__(pai)
        self.setWindowTitle("Conferir colunas antes de importar")
        self.resize(1320, 720)
        from simulador.config import Configuracao
        self.layouts = Configuracao().layouts()
        self.itens = itens
        self.det, self.trab = {}, {}
        for i, it in enumerate(itens):
            tipo = (it.get("tipos") or [it.get("provavel") or ""])[0]
            self.trab[i] = dict(tipo=tipo, usar=bool(it.get("usar")) or it is foco or bool(tipo), modelo=len(it.get("tipos") or []) > 1,
                                mapa=dict((it.get("mapeamento") or {}).get(tipo, {})), origem={})
        lay = QVBoxLayout(self)
        t = QLabel("Confira o tipo de cada documento e as colunas que serão importadas – só elas vão para o banco do projeto")
        t.setObjectName("secao"); lay.addWidget(t)
        leg = QLabel("✔ nome = coluna com o nome do modelo   ·   ≈ sugestão/conteúdo = identificada pelo sistema, confira   ·   "
                     "✎ escolhida por você   ·   * obrigatória"); leg.setObjectName("subtitulo"); lay.addWidget(leg)
        corpo = QSplitter()
        self.lista = QTableWidget(len(itens), 3)
        self.lista.setHorizontalHeaderLabels(["Arquivo", "Tipo", "Situação"])
        self.lista.verticalHeader().setVisible(False)
        self.lista.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.lista.setSelectionMode(QAbstractItemView.SingleSelection)
        self.lista.setColumnWidth(0, 230); self.lista.setColumnWidth(1, 80); self.lista.horizontalHeader().setStretchLastSection(True)
        self.lista.itemSelectionChanged.connect(self._seleciona)
        corpo.addWidget(self.lista)
        dir_ = QWidget(); dl = QVBoxLayout(dir_); dl.setContentsMargins(10, 0, 0, 0)
        cab = QHBoxLayout()
        cab.addWidget(QLabel("<b>Tipo do documento:</b>"))
        self.cb_tipo = QComboBox(); self.cb_tipo.addItems([TIPOS_DOC[t] for t in TIPOS_DOC] + ["Não usar"])
        self.cb_tipo.activated.connect(self._troca_tipo)
        cab.addWidget(self.cb_tipo)
        cab.addWidget(segmento([("Sugerir de novo", "", self._sugere_de_novo,
                                 "Refaz a sugestão automática das colunas para este documento", False)]))
        self.lbl_aba = QLabel(""); self.lbl_aba.setObjectName("subtitulo"); cab.addWidget(self.lbl_aba, 1)
        dl.addLayout(cab)
        self.grade = QTableWidget(0, 4)
        self.grade.setHorizontalHeaderLabels(["Campo", "Coluna da planilha", "Identificada por", "Primeiros valores"])
        self.grade.verticalHeader().setVisible(False)
        self.grade.setColumnWidth(0, 250); self.grade.setColumnWidth(1, 250); self.grade.setColumnWidth(2, 120)
        self.grade.horizontalHeader().setStretchLastSection(True)
        dl.addWidget(self.grade)
        corpo.addWidget(dir_)
        corpo.setSizes([480, 840])
        lay.addWidget(corpo, 1)
        rod = QHBoxLayout()
        self.lbl_resumo = QLabel(""); rod.addWidget(self.lbl_resumo, 1)
        self.btn_ok = QPushButton(" Confirmar e importar"); self.btn_ok.setObjectName("primario"); self.btn_ok.clicked.connect(self.accept)
        self.btn_ok.setIcon(icone("", "#FFFFFF"))
        rod.setSpacing(8); rod.addWidget(self.btn_ok); rod.addWidget(segmento([("Cancelar", "", self.reject, "Fechar sem importar", False)]))
        lay.addLayout(rod)
        self.atual = None
        # modal para o aplicativo inteiro ANTES de mostrar: o processEvents abaixo (e o do reconhecimento) não pode deixar o usuário
        # trocar de projeto ou abrir outra conferência na janela principal enquanto os arquivos são lidos
        self.setWindowModality(Qt.ApplicationModal)
        self.show()
        QApplication.processEvents()
        self._carrega_todos()
        alvo = next((i for i, it in enumerate(itens) if it is foco), 0)
        if itens:
            self.lista.selectRow(alvo)

    # ---------------- dados
    def _detalhe(self, i):
        t = self.trab[i]
        if not t["tipo"] or t["modelo"]:
            return None
        k = (i, t["tipo"])
        if k not in self.det:
            from simulador.reconhecimento import detalhar
            try:
                self.det[k] = detalhar(self.itens[i]["path"], t["tipo"], mapa_fixo={c: v for c, v in t["mapa"].items() if v} or None)
            except Exception as e:  # noqa: BLE001
                self.det[k] = dict(aba="", abas=0, cabecalho=[], amostra={}, mapa={}, origem={}, faltando=[], erro=str(e))
            d = self.det[k]
            if not any(t["mapa"].values()):
                t["mapa"], t["origem"] = dict(d["mapa"]), dict(d["origem"])
            else:
                t["origem"] = {c: ("usuário" if t["mapa"].get(c) else o) for c, o in d["origem"].items()}
                for c, v in d["mapa"].items():          # campo que não existia quando as colunas foram conferidas (ex.: situação do documento)
                    if c not in t["mapa"] and v:
                        t["mapa"][c] = v
                        t["origem"][c] = d["origem"].get(c, "sugestão")
        return self.det[k]

    def _faltando(self, i):
        t = self.trab[i]
        if not t["usar"] or t["modelo"] or t["tipo"] not in self.layouts:
            return []
        campos = self.layouts[t["tipo"]]["campos"]
        m = {c: v for c, v in t["mapa"].items() if v}
        nome = (self.det.get((i, t["tipo"])) or {}).get("periodo_nome")
        return [c for c, s in campos.items() if s.get("obrigatorio") and c not in m and s.get("alternativa") not in m
                and not (c == "periodo" and nome)]

    def _situacao(self, i):
        t = self.trab[i]
        if not t["usar"] or not t["tipo"]:
            return "— não usar", TEXTO2
        if t["modelo"]:
            return "✔ planilha modelo", VERDE
        d = self.det.get((i, t["tipo"])) or {}
        if d.get("erro"):
            return "✖ não abriu: " + d["erro"][:40], VERMELHO
        falta = self._faltando(i)
        if falta:
            return "✖ falta: " + ", ".join(self.layouts[t["tipo"]]["campos"][c]["modelo"] for c in falta), VERMELHO
        sug = sum(1 for c, o in t.get("origem", {}).items() if o in ("sugestão", "conteúdo") and t["mapa"].get(c))
        return (f"≈ {sug} sugestão(ões) – confira", AMBAR) if sug else ("✔ ok", VERDE)

    def _carrega_todos(self):
        from simulador.reconhecimento import reconhecer
        for i, it in enumerate(self.itens):
            self.lista.setItem(i, 0, item_tab(os.path.basename(it["path"])))
            self.lista.setItem(i, 2, item_tab("lendo…", cor=TEXTO2))
            QApplication.processEvents()
            t = self.trab[i]
            if not it.get("mapeamento") and not t["modelo"]:
                try:
                    r = reconhecer(it["path"])
                    novo = (r["tipos"] or [r.get("provavel") or ""])[0]
                    if novo and novo != t["tipo"]:
                        t.update(tipo=novo, mapa={}, origem={}, usar=True)
                    t["modelo"] = len(r["tipos"]) > 1
                except Exception:  # noqa: BLE001
                    pass
            self._detalhe(i)
            self._linha(i)
        self._resumo()

    def _linha(self, i):
        t = self.trab[i]
        tipo = "Modelo" if t["modelo"] else (TIPOS_DOC.get(t["tipo"], "?") if t["usar"] and t["tipo"] else "—")
        sit, cor = self._situacao(i)
        self.lista.setItem(i, 1, item_tab(tipo))
        self.lista.setItem(i, 2, item_tab(sit, cor=cor))

    def _resumo(self):
        usados = [i for i, t in self.trab.items() if t["usar"] and t["tipo"]]
        pend = [i for i in usados if self._faltando(i) or (self.det.get((i, self.trab[i]["tipo"])) or {}).get("erro")]
        txt = f"{len(usados)} documento(s) a importar" + (f"   ·   {len(pend)} com coluna obrigatória faltando" if pend else "")
        self.lbl_resumo.setText(txt)
        self.lbl_resumo.setStyleSheet(f"color: {VERMELHO if pend else TEXTO2};")
        self.btn_ok.setEnabled(not pend)

    # ---------------- painel de colunas
    def _seleciona(self):
        r = self.lista.currentRow()
        if r < 0:
            return
        self.atual = r
        t = self.trab[r]
        self.cb_tipo.setCurrentText("Não usar" if not t["usar"] or not t["tipo"] else TIPOS_DOC.get(t["tipo"], ""))
        self.cb_tipo.setEnabled(not t["modelo"])
        self._desenha()

    def _troca_tipo(self):
        i = self.atual
        if i is None:
            return
        t = self.trab[i]
        novo = next((k for k, n in TIPOS_DOC.items() if n == self.cb_tipo.currentText()), "")
        if not novo:
            t["usar"] = False
        else:
            if novo != t["tipo"]:
                t.update(tipo=novo, mapa=dict((self.itens[i].get("mapeamento") or {}).get(novo, {})), origem={})
            t["usar"] = True
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                self._detalhe(i)
            finally:
                QApplication.restoreOverrideCursor()
        self._linha(i); self._resumo(); self._desenha()

    def _sugere_de_novo(self):
        i = self.atual
        if i is None or self.trab[i]["modelo"] or not self.trab[i]["tipo"]:
            return
        t = self.trab[i]
        t["mapa"], t["origem"] = {}, {}
        self.det.pop((i, t["tipo"]), None)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self._detalhe(i)
        finally:
            QApplication.restoreOverrideCursor()
        self._linha(i); self._resumo(); self._desenha()

    def _desenha(self):
        i = self.atual
        t = self.trab[i]
        self.grade.setRowCount(0)
        if t["modelo"] or not t["usar"] or not t["tipo"]:
            self.lbl_aba.setText("Planilha no padrão do modelo: colunas lidas pelos nomes do modelo." if t["modelo"]
                                 else "Documento fora da importação. Escolha o tipo para usar.")
            return
        d = self._detalhe(i)
        if d.get("erro"):
            self.lbl_aba.setText("Não consegui abrir o arquivo: " + d["erro"])
            return
        pn = d.get("periodo_arquivo")
        txt = f"aba: {d['aba']}" + (f"  (de {d['abas']} abas; as demais com o mesmo cabeçalho também entram)" if d["abas"] > 1 else "")
        if pn:
            txt += f"   ·   período pelo nome: {mes_txt(pn['ini'])}" + (f" a {mes_txt(pn['fim'])}" if pn["fim"] != pn["ini"] else "")
        self.lbl_aba.setText(txt)
        campos = self.layouts[t["tipo"]]["campos"]
        falta = set(self._faltando(i))
        opcoes = [self.NAO_USAR] + d["cabecalho"]
        self.grade.setRowCount(len(campos))
        for r, (campo, spec) in enumerate(campos.items()):
            nome = spec["modelo"] + (" *" if spec.get("obrigatorio") else "")
            if spec.get("alternativa"):
                nome += f"  (ou {campos[spec['alternativa']]['modelo']})"
            self.grade.setItem(r, 0, item_tab(nome, cor=VERMELHO if campo in falta else None))
            cb = QComboBox(); cb.addItems(opcoes)
            cb.setCurrentText(t["mapa"].get(campo) or self.NAO_USAR)
            cb.activated.connect(lambda _=None, c=campo, w=cb: self._escolhe(c, w.currentText()))
            self.grade.setCellWidget(r, 1, cb)
            col = t["mapa"].get(campo)
            orig = t.get("origem", {}).get(campo, "") if col else ""
            self.grade.setItem(r, 2, item_tab(ROTULO_ORIGEM.get(orig, ""), cor=AMBAR if orig in ("sugestão", "conteúdo") else TEXTO2))
            vals = [v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v).strip()
                    for v in d["amostra"].get(col, []) if v not in (None, "") and str(v) != "nan"][:3] if col else []
            self.grade.setItem(r, 3, item_tab("  |  ".join(vals)[:80], cor=TEXTO2))

    def _escolhe(self, campo, valor):
        t = self.trab[self.atual]
        col = "" if valor == self.NAO_USAR else valor
        if col:
            for k in [k for k, v in t["mapa"].items() if v == col and k != campo]:   # uma coluna serve a um campo só
                t["mapa"][k] = ""
                t["origem"].pop(k, None)
        t["mapa"][campo] = col
        t["origem"][campo] = "usuário"
        self._linha(self.atual); self._resumo(); self._desenha()

    def aplicar(self):
        """Grava o tipo e as colunas confirmadas nos itens (chamado depois do aceite)."""
        for i, t in self.trab.items():
            it = self.itens[i]
            if t["modelo"]:
                it["usar"] = True
                continue
            if t["usar"] and t["tipo"]:
                it["tipos"] = [t["tipo"]]
                it["usar"] = True
                campos = self.layouts[t["tipo"]]["campos"]
                it.setdefault("mapeamento", {})[t["tipo"]] = {c: t["mapa"].get(c, "") or "" for c in campos}
                it.pop("provavel", None)
            else:
                it["usar"] = False


# ====================================================================================================================
class SelecaoMeses(QDialog):
    """Antes de processar: resumo das vendas importadas (mês, CFOP, faturamento) e escolha dos meses e dos CFOPs a simular.

    Os meses e CFOPs vêm do banco (instantâneo). As compras só servem de base de custo. CFOP que não é venda (transferência,
    devolução de compra, remessa, cupom já registrado no ECF…) sai da simulação pela regra de config/cfop_vendas.csv; o usuário
    pode marcar/desmarcar cada CFOP (fica gravado no projeto).
    """

    def __init__(self, pai, pasta: str, doc_ids: list[int]):
        super().__init__(pai)
        self.setWindowTitle("Resumo das vendas e meses a processar")
        self.resize(1180, 680)
        from simulador import documentos
        self.pasta, self.doc_ids = pasta, doc_ids
        r = documentos.resumo_meses(pasta, doc_ids, tipos=("entradas",))     # as Saídas vêm do resumo por mês e CFOP
        self.vendas = documentos.resumo_vendas(pasta, doc_ids)
        ent = r[r["tipo"] == "entradas"].set_index("periodo")
        meses_e = sorted(p for p in ent.index if len(p) == 7)
        lay = QVBoxLayout(self)
        t = QLabel("Resumo das vendas importadas e meses a simular"); t.setObjectName("secao"); lay.addWidget(t)
        cobre = (f"Compras no banco: {mes_txt(meses_e[0])} a {mes_txt(meses_e[-1])} ({fmt_int(ent['linhas'].sum())} linhas)"
                 if meses_e else "Nenhuma compra no banco")
        s = QLabel(cobre + " – servem só para levantar o custo das mercadorias vendidas: o custo de cada venda vem da compra do mesmo "
                           "mês ou da mais recente antes dela. Nas Saídas, só os CFOPs de venda entram na simulação (aba “Por CFOP”).")
        s.setObjectName("subtitulo"); s.setWordWrap(True); lay.addWidget(s)
        self.lbl_tot = QLabel(""); self.lbl_tot.setWordWrap(True); self.lbl_tot.setStyleSheet(f"font-weight: 700; color: {NAVY};")
        lay.addWidget(self.lbl_tot)
        self.abas = QTabWidget(); lay.addWidget(self.abas, 1)
        self._desenhando = True
        # ---- aba 1: meses
        self.meses = sorted(self.vendas["periodo"].unique(), key=lambda x: (x == "", x))
        self.tab = QTableWidget(len(self.meses), 8)
        self.tab.setHorizontalHeaderLabels(["Processar", "Mês", "Vendas (linhas)", "Receita importada (todos os CFOPs)", "Fora: não é venda",
                                            "Receita de vendas (a simular)", "Compras no mês (linhas)", "Custo a partir de"])
        self.tab.verticalHeader().setVisible(False)
        for k, w in enumerate((75, 85, 115, 190, 150, 190, 150)):
            self.tab.setColumnWidth(k, w)
        self.tab.horizontalHeader().setStretchLastSection(True)
        for i, p in enumerate(self.meses):
            ck = QTableWidgetItem(); ck.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled); ck.setCheckState(Qt.Checked)
            self.tab.setItem(i, 0, ck)
            antes = [m for m in meses_e if m <= p] if p else []
            origem = ("compras do próprio mês" if p in ent.index else
                      (f"compra mais recente (até {mes_txt(antes[-1])})" if antes else "⚠ sem compra até este mês")) if p else "linhas sem data"
            self.tab.setItem(i, 1, item_tab(mes_txt(p), negrito=True))
            self.tab.setItem(i, 6, item_tab(fmt_int(ent.loc[p, "linhas"]) if p in ent.index else "", Qt.AlignRight))
            self.tab.setItem(i, 7, item_tab(origem, cor=VERMELHO if origem.startswith("⚠") else None))
        self.tab.itemChanged.connect(lambda *_: self._resumo())
        self.abas.addTab(self.tab, "Por mês")
        # ---- aba 2: CFOP (marcar o que entra)
        # notas canceladas (situação do documento 02 a 05) numa linha própria por CFOP, sempre fora
        self.vendas["chave"] = self.vendas["cfop"] + self.vendas["cancelada"].map({1: " · cancelada"}).fillna("")
        cf = (self.vendas.groupby(["chave", "cfop", "cancelada", "natureza", "descricao", "simular", "origem"], dropna=False)
              [["linhas", "receita_bruta", "icms", "pis_cofins", "ipi"]].sum().reset_index().sort_values("receita_bruta", ascending=False))
        self.cf = cf.reset_index(drop=True)
        self.regra = {r_.cfop: int(r_.simular) for r_ in documentos.natureza_cfops(self.cf["cfop"]).itertuples()}
        w2 = QWidget(); l2 = QVBoxLayout(w2); l2.setContentsMargins(0, 6, 0, 0)
        dica = QLabel("Marque os CFOPs que são venda e devem entrar na simulação. A sugestão vem da natureza do CFOP "
                      "(config/cfop_vendas.csv); o que você mudar fica gravado no projeto (origem “usuário”).")
        dica.setWordWrap(True); dica.setObjectName("subtitulo"); l2.addWidget(dica)
        self.tab_cf = QTableWidget(len(self.cf), 10)
        self.tab_cf.setHorizontalHeaderLabels(["Simular", "CFOP", "Natureza", "Linhas", "Receita bruta", "% da receita", "ICMS", "PIS/COFINS", "IPI",
                                               "Descrição / origem"])
        self.tab_cf.verticalHeader().setVisible(False)
        for k, w in enumerate((65, 60, 250, 95, 150, 85, 130, 120, 100)):
            self.tab_cf.setColumnWidth(k, w)
        self.tab_cf.horizontalHeader().setStretchLastSection(True)
        tot_rb = float(self.cf["receita_bruta"].sum() or 0)
        for i, r_ in self.cf.iterrows():
            ck = QTableWidgetItem()
            ck.setFlags(Qt.ItemIsEnabled if int(r_["cancelada"]) else (Qt.ItemIsUserCheckable | Qt.ItemIsEnabled))
            ck.setCheckState(Qt.Checked if int(r_["simular"]) else Qt.Unchecked)
            if int(r_["cancelada"]):
                ck.setToolTip("Nota cancelada/denegada/inutilizada: sempre fora da simulação")
            self.tab_cf.setItem(i, 0, ck)
            cor = None if int(r_["simular"]) else VERMELHO
            self.tab_cf.setItem(i, 1, item_tab(r_["cfop"] or "—", negrito=True))
            self.tab_cf.setItem(i, 2, item_tab(r_["natureza"], cor=cor))
            self.tab_cf.setItem(i, 3, item_tab(fmt_int(r_["linhas"]), Qt.AlignRight))
            self.tab_cf.setItem(i, 4, item_tab(fmt_rs(float(r_["receita_bruta"] or 0)), Qt.AlignRight))
            self.tab_cf.setItem(i, 5, item_tab(fmt_pct(float(r_["receita_bruta"] or 0) / tot_rb if tot_rb else 0), Qt.AlignRight))
            for k, c in ((6, "icms"), (7, "pis_cofins"), (8, "ipi")):
                self.tab_cf.setItem(i, k, item_tab(fmt_rs(float(r_[c] or 0)), Qt.AlignRight))
            self.tab_cf.setItem(i, 9, item_tab(f"{r_['descricao']}" + ("   ·   escolhido no painel" if r_["origem"] == "usuário" else ""), cor=TEXTO2))
        self.tab_cf.itemChanged.connect(lambda *_: self._resumo())
        l2.addWidget(self.tab_cf, 1)
        self.abas.addTab(w2, "Por CFOP")
        # ---- aba 3: mês × CFOP (receita bruta)
        piv = self.vendas.pivot_table(index="chave", columns="periodo", values="receita_bruta", aggfunc="sum", fill_value=0.0)
        piv = piv.reindex(self.cf["chave"]).reindex(columns=self.meses).fillna(0.0)
        self.tab_pv = QTableWidget(len(piv) + 1, len(self.meses) + 3)
        self.tab_pv.setHorizontalHeaderLabels(["CFOP", "Natureza"] + [mes_txt(m) for m in self.meses] + ["Total"])
        self.tab_pv.verticalHeader().setVisible(False)
        self.tab_pv.setColumnWidth(0, 60); self.tab_pv.setColumnWidth(1, 210)
        nat = dict(zip(self.cf["chave"], self.cf["natureza"]))
        sim = dict(zip(self.cf["chave"], self.cf["simular"]))
        for i, (c, row) in enumerate(piv.iterrows()):
            cor = None if int(sim.get(c, 1)) else VERMELHO
            self.tab_pv.setItem(i, 0, item_tab(c or "—", negrito=True))
            self.tab_pv.setItem(i, 1, item_tab(nat.get(c, ""), cor=cor))
            for k, m in enumerate(self.meses):
                v = float(row[m])
                self.tab_pv.setItem(i, 2 + k, item_tab(fmt_num(v / 1e3, 0) if v else "", Qt.AlignRight, cor=cor))
            self.tab_pv.setItem(i, 2 + len(self.meses), item_tab(fmt_num(float(row.sum()) / 1e3, 0), Qt.AlignRight, cor=cor, negrito=True))
        n = len(piv)
        self.tab_pv.setItem(n, 0, item_tab("Total", negrito=True)); self.tab_pv.setItem(n, 1, item_tab("todos os CFOPs (R$ mil)", negrito=True))
        for k, m in enumerate(self.meses):
            self.tab_pv.setItem(n, 2 + k, item_tab(fmt_num(float(piv[m].sum()) / 1e3, 0), Qt.AlignRight, negrito=True))
        self.tab_pv.setItem(n, 2 + len(self.meses), item_tab(fmt_num(float(piv.values.sum()) / 1e3, 0), Qt.AlignRight, negrito=True))
        for k in range(len(self.meses) + 1):
            self.tab_pv.setColumnWidth(2 + k, 90)
        self.abas.addTab(self.tab_pv, "Mês × CFOP (R$ mil)")
        self._desenhando = False
        for tb in (self.tab, self.tab_cf, self.tab_pv):          # valores em uma linha só (sem quebrar o "R$")
            tb.setWordWrap(False)
        # ---- rodapé
        rod = QHBoxLayout()
        rod.setSpacing(8)
        rod.addWidget(segmento([("Marcar todos os meses", "", lambda: self._todos(True), "Marcar todos os meses da lista", False),
                                ("Desmarcar todos", "", lambda: self._todos(False), "Desmarcar todos os meses", False)]))
        rod.addWidget(segmento([("Exportar resumo (Excel)", "", self._exportar, "Gravar em Excel o resumo de vendas por mês e CFOP", False)]))
        self.lbl = QLabel("")
        self.btn = QPushButton(" Processar meses marcados"); self.btn.setObjectName("primario"); self.btn.clicked.connect(self._aceitar)
        self.btn.setIcon(icone("", "#FFFFFF"))
        rod.addWidget(self.lbl, 1); rod.addWidget(self.btn); rod.addWidget(segmento([("Cancelar", "", self.reject, "Fechar sem processar", False)]))
        lay.addLayout(rod)
        self._resumo()

    def _todos(self, v):
        for i in range(self.tab.rowCount()):
            self.tab.item(i, 0).setCheckState(Qt.Checked if v else Qt.Unchecked)

    def marcados(self) -> list[str]:
        return [p for i, p in enumerate(self.meses) if self.tab.item(i, 0).checkState() == Qt.Checked]

    def cfops_marcados(self) -> dict[str, int]:
        """CFOP -> simular (1/0), só das notas válidas (as canceladas ficam sempre fora)."""
        return {self.cf.loc[i, "cfop"]: int(self.tab_cf.item(i, 0).checkState() == Qt.Checked) for i in range(self.tab_cf.rowCount())
                if not int(self.cf.loc[i, "cancelada"])}

    def _entra(self, sim: dict):
        return self.vendas["cfop"].map(sim).fillna(1).astype(int) * (1 - self.vendas["cancelada"].astype(int))

    def _resumo(self):
        if self._desenhando:
            return
        self._desenhando = True
        sim = self.cfops_marcados()
        v = self.vendas.assign(entra=self._entra(sim))
        por = v.groupby("periodo").agg(linhas=("linhas", "sum"), rb=("receita_bruta", "sum"))
        ven = v[v["entra"] == 1].groupby("periodo")["receita_bruta"].sum()
        for i, p in enumerate(self.meses):
            tot, vv = float(por.loc[p, "rb"] or 0), float(ven.get(p, 0.0) or 0)
            self.tab.setItem(i, 2, item_tab(fmt_int(por.loc[p, "linhas"]), Qt.AlignRight))
            self.tab.setItem(i, 3, item_tab(fmt_rs(tot), Qt.AlignRight))
            self.tab.setItem(i, 4, item_tab(fmt_rs(tot - vv) if tot - vv > 0.005 else "", Qt.AlignRight, cor=VERMELHO))
            self.tab.setItem(i, 5, item_tab(fmt_rs(vv), Qt.AlignRight, negrito=True))
        for i in range(self.tab_cf.rowCount()):
            entra = self.tab_cf.item(i, 0).checkState() == Qt.Checked
            self.tab_cf.item(i, 2).setForeground(QBrush(QColor(TEXTO if entra else VERMELHO)))
        mes = set(self.marcados())
        sel = v[v["periodo"].isin(mes)]
        rb_tot, rb_ven = float(sel["receita_bruta"].sum() or 0), float(sel.loc[sel["entra"] == 1, "receita_bruta"].sum() or 0)
        n_fora = sum(1 for x in sim.values() if not x)
        rb_canc = float(sel.loc[sel["cancelada"] == 1, "receita_bruta"].sum() or 0)
        self.lbl_tot.setText(f"Meses marcados: receita importada {fmt_rs(rb_tot)}   ·   fora: não é venda ({n_fora} CFOP) "
                             f"{fmt_rs(rb_tot - rb_ven - rb_canc)}" + (f" e notas canceladas {fmt_rs(rb_canc)}" if rb_canc else "")
                             + f"   ·   vendas a simular {fmt_rs(rb_ven)}")
        n = len(mes)
        self.lbl.setText(f"{n} de {len(self.meses)} mês(es) marcados")
        self.btn.setEnabled(n > 0 and rb_ven > 0)
        for tb in (self.tab, self.tab_cf):
            for k in range(tb.columnCount() - 1):
                tb.resizeColumnToContents(k)
        self._desenhando = False

    def periodos(self) -> list[str] | None:
        """None = todos os meses (sem filtro)."""
        m = self.marcados()
        return None if len(m) == len(self.meses) else [p for p in m if p]

    def _aceitar(self):
        """Grava as escolhas de CFOP que diferem da regra (as iguais à regra apagam a escolha anterior)."""
        from simulador import documentos
        esc = {c: (None if s == self.regra.get(c, 1) else s) for c, s in self.cfops_marcados().items()}
        try:
            documentos.informar_cfops(self.pasta, esc)
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "CFOPs", f"Não foi possível gravar a escolha dos CFOPs:\n{e}")
            return
        self.accept()

    def _exportar(self):
        arq, _ = QFileDialog.getSaveFileName(self, "Exportar resumo das vendas", os.path.join(self.pasta, "Resumo das vendas por CFOP.xlsx"),
                                             "Excel (*.xlsx)")
        if not arq:
            return
        import pandas as pd
        sim = self.cfops_marcados()
        v = self.vendas.assign(simular=self._entra(sim))
        cols = {"periodo": "Mês", "cfop": "CFOP", "natureza": "Natureza", "simular": "Entra na simulação (1/0)", "linhas": "Linhas",
                "receita_bruta": "Receita bruta", "icms": "ICMS", "pis_cofins": "PIS/COFINS", "ipi": "IPI", "descricao": "Descrição do CFOP"}
        try:
            with pd.ExcelWriter(arq) as xw:
                v[list(cols)].rename(columns=cols).to_excel(xw, sheet_name="Mês x CFOP", index=False)
                (v.groupby(["cfop", "natureza", "simular"])[["linhas", "receita_bruta", "icms", "pis_cofins", "ipi"]].sum().reset_index()
                 .sort_values("receita_bruta", ascending=False).rename(columns=cols).to_excel(xw, sheet_name="Por CFOP", index=False))
                v.pivot_table(index=["cfop", "natureza", "simular"], columns="periodo", values="receita_bruta", aggfunc="sum",
                              fill_value=0, margins=True, margins_name="Total").to_excel(xw, sheet_name="Receita mês x CFOP")
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Exportar", f"Não foi possível gravar o arquivo:\n{e}")
            return
        QMessageBox.information(self, "Exportar", f"Resumo gravado em:\n{arq}")


def apagar_projeto(pasta: str) -> list[str]:
    """Apaga a pasta do projeto, com o banco (dados.db e simulador.db). Encerra antes o processamento que estiver rodando.

    O projeto.json sai primeiro: mesmo que algum arquivo esteja preso, o projeto já não aparece e a sobra é apagada na próxima
    abertura do painel (limpar_projetos_orfaos). Devolve os arquivos que não puderam ser apagados agora.
    """
    import shutil
    import time
    from pathlib import Path
    p = Path(pasta)
    if not p.is_dir():
        return []
    try:
        from simulador.tarefas import TRAVA, encerrar
        if (p / TRAVA).exists():              # só com trava: a busca por processos (PowerShell) leva segundos
            encerrar(p)
    except Exception:  # noqa: BLE001
        pass
    try:
        (p / MARCA_EXCLUIR).touch()               # marca: só pastas com esta marca são apagadas pela limpeza da abertura
        (p / "projeto.json").unlink(missing_ok=True)
    except OSError:
        pass
    for _ in range(5):
        shutil.rmtree(p, ignore_errors=True)
        if not p.exists():
            return []
        time.sleep(0.5)
    return [f.name for f in p.rglob("*") if f.is_file()]


def limpar_projetos_orfaos() -> list[str]:
    """Pastas de projetos excluídos com arquivo preso (marcadas com MARCA_EXCLUIR e sem projeto.json): apaga. Pastas sem a marca
    (ex.: um projeto com o projeto.json corrompido ou copiado à mão) nunca são apagadas sem o usuário mandar."""
    import shutil
    apagadas = []
    if not os.path.isdir(PROJETOS):
        return apagadas
    for d in os.listdir(PROJETOS):
        p = os.path.join(PROJETOS, d)
        if (os.path.isdir(p) and os.path.exists(os.path.join(p, MARCA_EXCLUIR))
                and not os.path.exists(os.path.join(p, "projeto.json"))):
            shutil.rmtree(p, ignore_errors=True)
            if not os.path.exists(p):
                apagadas.append(d)
    return apagadas


def pasta_saida_padrao(nome: str) -> str:
    """Pasta de saída sugerida: Documentos / Simulador Reforma / <nome do projeto> (criada ao exportar)."""
    from PySide6.QtCore import QStandardPaths
    docs = QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation) or os.path.join(os.path.expanduser("~"), "Documents")
    limpo = "".join(c for c in (nome or "") if c not in '\\/:*?"<>|').strip() or "Cliente"
    return os.path.normpath(os.path.join(docs if os.path.isdir(docs) else os.path.expanduser("~"), "Simulador Reforma", limpo))


UFS = ("", "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN", "RO",
       "RR", "RS", "SC", "SE", "SP", "TO")


class UFLojas(QDialog):
    """UF de cada loja que vendeu. Calculada pelas operações internas (compras CFOP 1xxx, vendas CFOP 5xxx); o usuário completa ou corrige."""

    def __init__(self, pai, pasta: str):
        super().__init__(pai)
        self.setWindowTitle("UF das lojas")
        self.resize(820, 620)
        from simulador import documentos
        self.d = documentos.lojas_uf(pasta).fillna("")
        lay = QVBoxLayout(self)
        t = QLabel("UF de cada loja (estabelecimento que vendeu)"); t.setObjectName("secao"); lay.addWidget(t)
        s = QLabel("A UF das planilhas é a do participante (fornecedor nas compras, cliente nas vendas). A da loja sai das operações "
                   "internas: compras com CFOP 1xxx e vendas com CFOP 5xxx. Complete as lojas sem UF ou corrija; a UF vale para todas as "
                   "vendas da loja (aba 'Por UF') e para a alíquota interna do ICMS-ST no custo. Depois, processe de novo.")
        s.setObjectName("subtitulo"); s.setWordWrap(True); lay.addWidget(s)
        self.tab = QTableWidget(len(self.d), 5)
        self.tab.setHorizontalHeaderLabels(["Loja", "Vendas (linhas)", "Receita bruta", "UF", "Origem"])
        self.tab.verticalHeader().setVisible(False)
        for j, w in enumerate((80, 130, 170, 90)):
            self.tab.setColumnWidth(j, w)
        self.tab.horizontalHeader().setStretchLastSection(True)
        self.combos = []
        for i, r in enumerate(self.d.itertuples()):
            self.tab.setItem(i, 0, item_tab(r.loja, negrito=True))
            self.tab.setItem(i, 1, item_tab(fmt_int(r.linhas), Qt.AlignRight))
            self.tab.setItem(i, 2, item_tab(fmt_rs(float(r.receita or 0)), Qt.AlignRight))
            cb = QComboBox(); cb.addItems(UFS); cb.setCurrentText(r.uf or "")
            self.tab.setCellWidget(i, 3, cb); self.combos.append(cb)
            origem = {"informada": "informada pelo usuário", "operações internas": "operações internas (CFOP 1xxx/5xxx)"}.get(r.origem, "⚠ sem UF")
            self.tab.setItem(i, 4, item_tab(origem, cor=VERMELHO if origem.startswith("⚠") else (NAVY if r.origem == "informada" else TEXTO2)))
        lay.addWidget(self.tab, 1)
        rod = QHBoxLayout()
        self.cb_todas = QComboBox(); self.cb_todas.addItems(UFS); self.cb_todas.setCurrentText(self._uf_sugerida(pasta))
        b_sem = segmento([("Aplicar às lojas sem UF", "", self._preenche_sem, "Usa a UF escolhida ao lado em todas as lojas ainda sem UF", False)])
        sem = int((self.d["uf"] == "").sum())
        self.lbl = QLabel(f"{sem} loja(s) sem UF · {fmt_rs(float(self.d.loc[self.d['uf'] == '', 'receita'].sum() or 0))}" if sem else "Todas as lojas com UF")
        self.lbl.setStyleSheet(f"color: {VERMELHO if sem else VERDE}; font-weight: 700;")
        bs = QPushButton(" Salvar"); bs.setObjectName("primario"); bs.setIcon(icone("", "#FFFFFF")); bs.clicked.connect(self.accept)
        bc = segmento([("Cancelar", "", self.reject, "Fechar sem salvar", False)])
        rod.setSpacing(8)
        rod.addWidget(self.lbl); rod.addStretch(1); rod.addWidget(self.cb_todas); rod.addWidget(b_sem)
        rod.addSpacing(4); rod.addWidget(divisor()); rod.addSpacing(4); rod.addWidget(bs); rod.addWidget(bc)
        lay.addLayout(rod)

    def _uf_sugerida(self, pasta: str) -> str:
        """UF sugerida para as lojas sem UF: uf_padrao do projeto (parametros_gerais); sem ele, a UF de maior receita entre as lojas
        com UF; sem nenhuma, vazio (o usuário escolhe)."""
        try:
            from pathlib import Path
            from simulador.config import Configuracao
            uf = str(Configuracao(projeto=Path(pasta)).gerais().get("uf_padrao", "") or "").strip().upper()
            if uf and uf in UFS:
                return uf
        except Exception:  # noqa: BLE001
            pass
        try:
            com = self.d[self.d["uf"] != ""]
            if len(com):
                rec = com.assign(_r=com["receita"].astype(float)).groupby("uf")["_r"].sum()
                return str(rec.idxmax())
        except Exception:  # noqa: BLE001
            pass
        return ""

    def _preenche_sem(self):
        if not self.cb_todas.currentText():
            QMessageBox.information(self, "UF das lojas", "Escolha a UF ao lado antes de aplicar.")
            return
        for i, cb in enumerate(self.combos):
            if not cb.currentText():
                cb.setCurrentText(self.cb_todas.currentText())

    def alteracoes(self) -> dict[str, str]:
        """{loja: UF} só das lojas cuja UF mudou (UF vazia numa informada = volta à das operações internas)."""
        alt = {}
        for i, r in enumerate(self.d.itertuples()):
            nova = self.combos[i].currentText()
            if nova != (r.uf or ""):
                alt[str(r.loja)] = nova
        return alt


def grupos_cclasstrib(pasta_proj: str | None = None) -> dict[str, dict]:
    """cClassTrib -> {grupo, descricao, anexo} (grupos_cclasstrib.csv efetivo: o do projeto, se personalizado; senão o global)."""
    from simulador.config import Configuracao
    g = Configuracao(projeto=pasta_proj).grupos().fillna("")
    return {r["cclasstrib"]: dict(grupo=r["grupo"], descricao=r["descricao"], anexo=r["anexo"]) for _, r in g.iterrows()}


def rotulo_cclasstrib(ct: str, grupos: dict) -> str:
    if not ct:
        return "—"
    g = grupos.get(ct)
    if not g:
        return f"{ct} (desconhecido)"
    anexo = f", {g['anexo']}" if g["anexo"] and g["anexo"] != "—" else ""
    return f"{ct} – {g['grupo']}{anexo}"


class RevisaoItem(QDialog):
    """Revisão do enquadramento de um item: o cClassTrib escolhido prevalece na atualização das análises e nos próximos processamentos."""

    def __init__(self, pai, linha: dict, revisao: dict | None, grupos: dict):
        super().__init__(pai)
        self.setWindowTitle("Revisar item")
        self.resize(760, 470)
        self.acao = None
        self.linha, self.grupos = linha, grupos
        lay = QVBoxLayout(self); lay.setSpacing(10)
        t = QLabel(f"{linha['item']} – {linha.get('descricao') or ''}"); t.setObjectName("secao"); t.setWordWrap(True); lay.addWidget(t)
        s = QLabel(f"NCM {linha.get('ncm') or '—'}   ·   faturamento {fmt_rs(float(linha.get('faturamento') or 0))}   ·   "
                   f"{linha.get('descricao_situacao') or ''}")
        s.setObjectName("subtitulo"); s.setWordWrap(True); lay.addWidget(s)
        msg = linha.get("mensagem") or ""
        if msg and linha.get("situacao") != "REVISADO":
            a = QLabel("O que revisar: " + msg); a.setObjectName("aviso"); a.setWordWrap(True); lay.addWidget(a)
        sistema = linha.get("cclasstrib_sistema") or linha.get("cclasstrib_regra") or "000001"
        self.sistema = sistema if sistema in grupos else "000001"
        info = QGridLayout(); info.setHorizontalSpacing(16)
        for i, (rot, ct) in enumerate((("Previsto para a NCM (sistema)", self.sistema), ("Informado no cadastro", linha.get("cclasstrib_informado") or ""),
                                       ("Usado na simulação atual", linha.get("cclasstrib_final") or ""))):
            r = QLabel(rot); r.setObjectName("subtitulo")
            info.addWidget(r, i, 0); info.addWidget(QLabel(rotulo_cclasstrib(ct, grupos)), i, 1)
        info.setColumnStretch(1, 1)
        lay.addLayout(info)
        lay.addWidget(QLabel("cClassTrib a usar para este item"))
        self.cb = QComboBox()
        for ct, g in grupos.items():
            self.cb.addItem(f"{rotulo_cclasstrib(ct, grupos)} – {g['descricao']}", ct)
        atual = (revisao or {}).get("cclasstrib") or linha.get("cclasstrib_final") or self.sistema
        self.cb.setCurrentIndex(max(0, self.cb.findData(atual)))
        lay.addWidget(self.cb)
        # crítica oficial (tabela da Receita – como o erro REG-011 da calculadora): avisa, não bloqueia
        self.lbl_lei = QLabel(""); self.lbl_lei.setWordWrap(True); lay.addWidget(self.lbl_lei)
        self.cb.currentIndexChanged.connect(lambda *_: self._critica())
        self._critica()
        rap = QHBoxLayout()
        rap.addWidget(segmento([("Confirmar o do sistema", "", lambda: self.cb.setCurrentIndex(self.cb.findData(self.sistema)),
                                 "Seleciona na lista o cClassTrib que o sistema usou", False),
                                ("Alíquota padrão (000001)", "", lambda: self.cb.setCurrentIndex(self.cb.findData("000001")),
                                 "Seleciona na lista o cClassTrib 000001 (tributação integral)", False)]))
        rap.addStretch(1)
        lay.addLayout(rap)
        lay.addWidget(QLabel("Fundamento da revisão (vai para o Excel, coluna 'Revisão do usuário')"))
        self.obs = QLineEdit((revisao or {}).get("observacao") or "")
        self.obs.setPlaceholderText("ex.: conferido – fruta congelada sem adição de açúcar")
        lay.addWidget(self.obs)
        lay.addStretch(1)
        rod = QHBoxLayout()
        if revisao and revisao.get("cclasstrib"):
            rod.addWidget(segmento([("Desfazer revisão", "", lambda: self._fecha("desfazer"),
                                     "Apaga a revisão deste item (volta ao cClassTrib do sistema)", True)]))
        rod.addStretch(1); rod.setSpacing(8)
        bs = QPushButton(" Salvar revisão"); bs.setObjectName("primario"); bs.setIcon(icone("", "#FFFFFF"))
        bs.clicked.connect(lambda: self._fecha("salvar"))
        rod.addWidget(bs); rod.addWidget(segmento([("Cancelar", "", self.reject, "Fechar sem salvar", False)]))
        lay.addLayout(rod)

    def _critica(self) -> bool | None:
        from simulador import oficial
        ok, msg = oficial.ncm_admite(self.linha.get("ncm") or "", self.cb.currentData() or "000001")
        if ok is None:
            self.lbl_lei.setText("")
        elif ok:
            op = oficial.opcoes(self.linha.get("ncm") or "")
            prev = ", ".join(sorted({f"{r.cclasstrib} ({r.reducao:.0%}, Anexo {r.anexo})" for r in op.itertuples()}))
            self.lbl_lei.setText(f"<span style='color:{VERDE}'>✔ Compatível com a tabela oficial da Receita.</span>"
                                 + (f" <span style='color:{TEXTO2}'>Para esta NCM a lei prevê: {prev}.</span>" if prev else ""))
        else:
            self.lbl_lei.setText(f"<b style='color:{VERMELHO}'>⚠ {msg}.</b>")
        return ok

    def _fecha(self, acao):
        if acao == "salvar" and self._critica() is False:
            if QMessageBox.question(self, "Revisar item", "O cClassTrib escolhido não tem previsão na tabela oficial da Receita para esta NCM.\n\n"
                                    "Salvar mesmo assim?") != QMessageBox.Yes:
                return
        self.acao = acao
        self.accept()

    def cclasstrib(self) -> str:
        return self.cb.currentData()

    def observacao(self) -> str:
        return self.obs.text().strip()


# ====================================================================================================================
class Painel(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Simulador da Reforma Tributária – BMS")
        if os.path.exists(ICONE):
            self.setWindowIcon(QIcon(ICONE))
        self.resize(1440, 900)
        self.cfg = self._le_cfg()
        self.proj, self.itens, self.resumo, self.triagem = None, [], None, None
        self._fonte_ben = "resultado"
        self.fila_imp: deque = deque()
        self.doc_importando = None
        self.proc: QProcess | None = None
        self.job, self.buffer = None, []
        self._monta()
        orfaos = limpar_projetos_orfaos()         # sobras de projetos excluídos (banco preso na hora da exclusão)
        self._recarrega_projetos()
        ultimo = self.cfg.get("ultimo_projeto")
        alvo = next((p for p in self.projetos if p["id"] == ultimo), self.projetos[0] if self.projetos else None)
        if alvo:
            self.abre_projeto(alvo)
        else:
            self._atualiza()
        if orfaos:
            self._log(f"Limpeza: apagado(s) o(s) banco(s) de {len(orfaos)} projeto(s) já excluído(s).")

    # ---------------- montagem
    def _monta(self):
        raiz = QWidget(); self.setCentralWidget(raiz)
        h = QHBoxLayout(raiz); h.setContentsMargins(0, 0, 0, 0); h.setSpacing(0)
        lat = QFrame(); lat.setObjectName("lateral"); lat.setFixedWidth(250)
        ll = QVBoxLayout(lat); ll.setContentsMargins(14, 16, 14, 14)
        if os.path.exists(LOGO_BRANCO):
            dpr = QApplication.primaryScreen().devicePixelRatio() if QApplication.primaryScreen() else 1.0
            pm = QPixmap(LOGO_BRANCO).scaledToWidth(int(196 * dpr), Qt.SmoothTransformation); pm.setDevicePixelRatio(dpr)
            lg = QLabel(); lg.setPixmap(pm); lg.setContentsMargins(2, 4, 0, 6); ll.addWidget(lg)
        t = QLabel("Simulador da Reforma\nTributária"); t.setStyleSheet(f"color: {GOLD}; font-weight: 700; font-size: 11pt;"); ll.addWidget(t)
        ll.addSpacing(18)
        s = QLabel("MÓDULOS"); s.setObjectName("lat_secao"); ll.addWidget(s)
        self.grp_mod = QButtonGroup(self); self.grp_mod.setExclusive(True)
        for i, (nome, desc) in enumerate((("1 · Operação", "vendas, compras e margem"), ("2 · Resultado completo", "despesas da ECD até o lucro"))):
            b = QPushButton(); b.setObjectName("modulo"); b.setCheckable(True); b.setMinimumHeight(54); b.setCursor(Qt.PointingHandCursor)
            bl = QVBoxLayout(b); bl.setContentsMargins(12, 7, 10, 7); bl.setSpacing(1)
            for txt, nm in ((nome, "mod_tit"), (desc, "mod_desc")):
                lb = QLabel(txt); lb.setObjectName(nm); lb.setAttribute(Qt.WA_TransparentForMouseEvents); bl.addWidget(lb)
            self.grp_mod.addButton(b, i); ll.addWidget(b)
        self.grp_mod.idClicked.connect(self._troca_modulo)
        ll.addSpacing(16)
        s = QLabel("PROJETOS"); s.setObjectName("lat_secao"); ll.addWidget(s)
        self.lst_proj = QListWidget(); self.lst_proj.itemClicked.connect(self._clique_projeto); self.lst_proj.setWordWrap(True)
        self.lst_proj.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff); ll.addWidget(self.lst_proj, 1)
        b = QPushButton("+  Novo projeto"); b.setObjectName("lat_novo"); b.clicked.connect(self.novo_projeto); ll.addWidget(b)
        par = QHBoxLayout(); par.setSpacing(8)
        b = QPushButton("Renomear"); b.clicked.connect(self.renomear_projeto); par.addWidget(b)
        b = QPushButton("Excluir"); b.setObjectName("lat_perigo"); b.setToolTip("Excluir o projeto selecionado"); b.clicked.connect(self.excluir_projeto)
        par.addWidget(b)
        ll.addLayout(par)
        h.addWidget(lat)

        dir_ = QWidget(); dl = QVBoxLayout(dir_); dl.setContentsMargins(0, 0, 0, 0); dl.setSpacing(0)
        cab = QFrame(); cab.setObjectName("cabecalho"); cl = QHBoxLayout(cab); cl.setContentsMargins(22, 14, 22, 12)
        tit = QVBoxLayout()
        self.lbl_cliente = QLabel("Nenhum projeto aberto"); self.lbl_cliente.setObjectName("titulo")
        self.lbl_sub = QLabel("Crie um projeto ou adicione as planilhas do cliente."); self.lbl_sub.setObjectName("subtitulo")
        self.lbl_sub.setWordWrap(True); self.lbl_cliente.setMinimumWidth(10)
        tit.addWidget(self.lbl_cliente); tit.addWidget(self.lbl_sub)
        cl.addLayout(tit, 1)
        cl.addSpacing(16)
        etapas, self.passos = monta_etapas(("Documentos", "Processar", "Resultado", "Exportar"))
        cl.addWidget(etapas, 0, Qt.AlignVCenter)
        dl.addWidget(cab)

        self.abas = QTabWidget()
        self.abas.addTab(self._aba_documentos(), "1 · Documentos")
        self.aba_ben = QScrollArea(); self.aba_ben.setWidgetResizable(True); self.abas.addTab(self.aba_ben, "2 · Benefícios")
        res = QWidget(); rl = QVBoxLayout(res); rl.setContentsMargins(0, 0, 0, 0)
        self.aba_res = QScrollArea(); self.aba_res.setWidgetResizable(True); rl.addWidget(self.aba_res, 1)
        rl.addWidget(self._barra_exportar())
        self.abas.addTab(res, "3 · Resultado")
        self.abas.addTab(self._aba_parametros(), "Parâmetros")
        self.abas.addTab(self._aba_manual(), "Manual")
        dl.addWidget(self.abas, 1)
        self.pilha = QStackedWidget()               # cada módulo com o seu ambiente; o projeto (e o banco) é o mesmo
        self.pilha.addWidget(dir_)
        self.pilha.addWidget(self._modulo2())
        h.addWidget(self.pilha, 1)
        m = 1 if self.cfg.get("modulo") == 2 else 0
        self.grp_mod.button(m).setChecked(True); self.pilha.setCurrentIndex(m)

    def _aba_documentos(self):
        w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14)
        # primeira linha, em grupos segmentados: adicionar (principal + pasta) | gerenciar os documentos | planilhas modelo (à direita)
        bar = QHBoxLayout(); bar.setSpacing(8)
        b = QPushButton(" Adicionar arquivos"); b.setObjectName("primario"); b.setIcon(icone("", "#FFFFFF"))
        b.setToolTip("Adicionar planilhas do cliente ao projeto"); b.clicked.connect(self.add_arquivos); bar.addWidget(b)
        bar.addWidget(segmento([("Pasta", "", self.add_pasta, "Adicionar uma pasta inteira (todas as planilhas dela)", False)]))
        bar.addSpacing(4); bar.addWidget(divisor()); bar.addSpacing(4)
        bar.addWidget(segmento([("Conferir colunas", "", self.conferir, "Conferir o tipo e as colunas dos documentos selecionados", False),
                                ("Importar pendentes", "", self.importar_pendentes, "Importar para o banco os documentos ainda não importados", False),
                                ("Remover", "", self.remover, "Remover do projeto os documentos selecionados", True)]))
        bar.addStretch(1)
        bar.addWidget(segmento([("Planilhas modelo", "", self.gerar_modelos, "Gerar as planilhas modelo para o cliente preencher", False)]))
        lay.addLayout(bar)
        lay.addSpacing(4)
        # segunda linha: complementos do projeto num único grupo; a situação de cada um fica na linha de baixo
        bar = QHBoxLayout(); bar.setSpacing(8)
        rot = QLabel("Complementos"); rot.setObjectName("rotulo_faixa")
        bar.addWidget(rot)
        bar.addWidget(segmento([("UF das lojas", "", self.uf_lojas, "UF de cada loja (estabelecimento que vendeu)", False),
                                ("Árvore de produtos", "", self.arvore_produtos, "Árvore de grupos e subgrupos de produtos do cliente", False),
                                ("Itens importados (IS)", "", self.itens_importados, "Itens importados sujeitos ao Imposto Seletivo", False),
                                ("Balancete (ECD)", "", self.balancete, "Balancete contábil (ECD) do ano-base", False),
                                ("DRE gerencial", "", self.dre_gerencial, "Grupo e detalhamento da DRE gerencial do cliente por conta contábil "
                                 "(módulo 2: a DRE passa a seguir essa estrutura)", False),
                                ("Modelo de DRE", "", self.modelo_dre, "Modelo de DRE do cliente com os reduzidos de cada rubrica e o plano de contas "
                                 "(base da DRE com créditos)", False),
                                ("EFD-Contribuições", "", self.efd_contribuicoes, "Arquivos da EFD-Contribuições do ano-base: créditos de PIS/COFINS "
                                 "sobre despesas por conta contábil (base do crédito de hoje na DRE com créditos)", False)]))
        self.lbl_compl = QLabel(""); self.lbl_compl.setObjectName("subtitulo")
        self.lbl_compl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)     # não alarga a janela; texto completo na dica
        bar.addStretch(1)
        lay.addLayout(bar)
        lay.addWidget(self.lbl_compl)              # situação de cada complemento, na linha de baixo (texto inteiro)
        chk = QFrame(); chk.setObjectName("cartao"); cl = QGridLayout(chk); cl.setContentsMargins(16, 10, 16, 10)
        self.check = {}
        for r, (tipo, rot, nec) in enumerate(CHECKLIST):
            ic = QLabel("○"); ic.setStyleSheet("font-size: 14pt; font-weight: 700;")
            cl.addWidget(ic, r, 0); cl.addWidget(QLabel(f"<b>{rot}</b>"), r, 1)
            n = QLabel(nec); n.setStyleSheet(f"color: {VERMELHO if nec == 'OBRIGATÓRIO' else TEXTO2}; font-size: 8pt; font-weight: 700;")
            cl.addWidget(n, r, 2)
            d = QLabel(""); d.setObjectName("subtitulo"); cl.addWidget(d, r, 3)
            self.check[tipo] = (ic, d)
        cl.setColumnStretch(3, 1)
        lay.addWidget(chk)
        self.tab_docs = QTableWidget(0, 7)
        self.tab_docs.setHorizontalHeaderLabels(["Usar", "Tipo", "Arquivo", "Situação no banco do projeto", "Valor importado", "Período", "Origem"])
        self.tab_docs.verticalHeader().setVisible(False)
        self.tab_docs.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tab_docs.setAlternatingRowColors(True)
        for j, wd in enumerate((50, 90, 280, 260, 170, 170)):
            self.tab_docs.setColumnWidth(j, wd)
        self.tab_docs.horizontalHeader().setStretchLastSection(True)
        self.tab_docs.itemChanged.connect(self._usar_mudou)
        self.tab_docs.cellDoubleClicked.connect(self._duplo_clique)
        lay.addWidget(self.tab_docs, 5)
        acoes = QHBoxLayout(); acoes.setSpacing(8)
        self.btn_processar = QPushButton(" Processar"); self.btn_processar.setObjectName("primario"); self.btn_processar.clicked.connect(self.processar)
        self.btn_processar.setIcon(icone("", "#FFFFFF")); self.btn_processar.setToolTip("Escolher os meses de vendas e processar a simulação")
        acoes.addWidget(self.btn_processar)
        acoes.addSpacing(8)
        acoes.addWidget(QLabel("Política do cClassTrib:"))
        self.cb_pol = QComboBox(); self.cb_pol.addItems(list(POLITICAS.values())); self.cb_pol.activated.connect(lambda *_: (self._salva(), self._atualiza()))
        acoes.addWidget(self.cb_pol)
        acoes.addStretch(1)
        self.status = QLabel(""); self.status.setObjectName("subtitulo"); self.status.setMaximumWidth(420); acoes.addWidget(self.status)
        self.barra = QProgressBar(); self.barra.setFixedWidth(220); self.barra.setRange(0, 100); acoes.addWidget(self.barra)
        # a barra só aparece com uma tarefa em andamento (vazia ou cheia, some; o status ao lado diz o resultado)
        self.barra.setVisible(False); self.barra.valueChanged.connect(lambda v: self.barra.setVisible(0 < v < 100))
        lay.addLayout(acoes)
        rg = QLabel("REGISTRO"); rg.setObjectName("rotulo_log"); lay.addWidget(rg)
        self.log = QPlainTextEdit(); self.log.setReadOnly(True); self.log.setMaximumBlockCount(5000)
        self.log.setMinimumHeight(80); lay.addWidget(self.log, 1)
        return w

    def _barra_exportar(self):
        f = QFrame(); f.setObjectName("cartao"); lay = QGridLayout(f); lay.setContentsMargins(18, 10, 18, 10)
        lay.addWidget(QLabel("<b>Exportar para:</b>"), 0, 0)
        self.ed_pasta = QLineEdit(pasta_saida_padrao("Cliente")); lay.addWidget(self.ed_pasta, 0, 1)
        lay.addWidget(segmento([("Escolher", "", self.escolhe_pasta, "Escolher a pasta onde os arquivos serão gravados", False),
                                ("Abrir pasta", "", lambda: self._abrir(self.ed_pasta.text()), "Abrir a pasta de destino no Explorer", False)]),
                      0, 2, Qt.AlignLeft)
        lay.addWidget(QLabel("<b>Arquivo:</b>"), 1, 0)
        self.ed_nome = QLineEdit(nome_relatorio("Cliente")); lay.addWidget(self.ed_nome, 1, 1)
        sg = segmento([("Abrir relatório", "", lambda: self._abrir((self.proj or {}).get("ultimo_relatorio")),
                        "Abrir o último relatório exportado deste projeto", False)])
        self.btn_abrir = sg.botoes[0]
        lay.addWidget(sg, 1, 2, Qt.AlignLeft)
        # linha de ação: exportar (principal) + o que gerar junto | à direita, status e pendências
        acoes = QHBoxLayout(); acoes.setSpacing(8)
        self.btn_exportar = QPushButton(" Exportar Excel"); self.btn_exportar.setObjectName("primario"); self.btn_exportar.clicked.connect(self.exportar)
        self.btn_exportar.setIcon(icone("", "#FFFFFF"))
        acoes.addWidget(self.btn_exportar)
        acoes.addSpacing(6); acoes.addWidget(divisor()); acoes.addSpacing(6)
        jt = QLabel("Gerar também:"); jt.setObjectName("subtitulo"); acoes.addWidget(jt)
        self.ck_pptx = QCheckBox("Apresentação (PowerPoint)"); self.ck_pptx.setChecked(True); acoes.addWidget(self.ck_pptx)
        self.cb_modelo = QComboBox(); self.cb_modelo.addItems(["Resumida", "Completa", "Resumida e completa"])
        self.cb_modelo.setToolTip("Completa: balões por ano no gráfico da margem, todos os grupos e subgrupos nas subcategorias e o preço "
                                  "para manter a margem até o subgrupo (arquivo “… (completa).pptx”)")
        self.ck_pptx.toggled.connect(self.cb_modelo.setEnabled); acoes.addWidget(self.cb_modelo)
        acoes.addSpacing(8)
        self.ck_csv = QCheckBox("CSVs"); self.ck_csv.setToolTip("Também gerar os CSVs da simulação"); acoes.addWidget(self.ck_csv)
        acoes.addStretch(1)
        self.status_exp = QLabel(""); self.status_exp.setObjectName("subtitulo"); self.status_exp.setMaximumWidth(420); acoes.addWidget(self.status_exp)
        acoes.addWidget(segmento([("Extrair pendências (Excel)", "", self.extrair_pendencias,
                                   "Itens com custo e sem classificação na árvore do cliente, e itens sem custo localizado (com o motivo)", False)]))
        lay.addLayout(acoes, 2, 0, 1, 3)
        lay.setColumnStretch(1, 1); lay.setVerticalSpacing(8); lay.setHorizontalSpacing(8)
        return f

    def _aba_parametros(self):
        w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14); lay.setSpacing(12)
        f, l = secao("Parâmetros da simulação",
                     "Cada tabela tem uma versão global (pasta config/, vale para todos os clientes) e pode ter uma versão "
                     "própria do cliente (pasta do projeto, config/), que substitui a global só neste projeto. "
                     "Abra no Excel, altere e salve (separador ;).")
        aviso = QLabel("ⓘ  Premissas e dados do cliente (locadores, contas contábeis, rubricas, produção interna, premissas de "
                       "crédito) ficam na config do projeto – nunca na global, que vai para o GitHub. No parametros_gerais.csv "
                       "do projeto basta listar as chaves que mudam. Depois de alterar, processe de novo: o painel avisa "
                       "quando o resultado ficou desatualizado.")
        aviso.setObjectName("info"); aviso.setWordWrap(True); l.addWidget(aviso)
        self.tab_par = tab = QTableWidget(len(PARAMETROS), 5)
        tab.setHorizontalHeaderLabels(["Parâmetro", "O que define", "Arquivo", "Em uso", ""])
        tab.verticalHeader().setVisible(False); tab.verticalHeader().setDefaultSectionSize(44)
        tab.setAlternatingRowColors(True); tab.setSelectionMode(QAbstractItemView.NoSelection); tab.setShowGrid(False)
        hd = tab.horizontalHeader(); hd.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        hd.setSectionResizeMode(0, QHeaderView.Interactive); tab.setColumnWidth(0, 230)
        hd.setSectionResizeMode(1, QHeaderView.Stretch)
        hd.setSectionResizeMode(2, QHeaderView.Interactive); tab.setColumnWidth(2, 220)
        hd.setSectionResizeMode(3, QHeaderView.Interactive); tab.setColumnWidth(3, 130)
        hd.setSectionResizeMode(4, QHeaderView.Fixed); tab.setColumnWidth(4, 330)
        l.addSpacing(4)
        l.addWidget(tab, 1)
        lay.addWidget(f, 1)
        self._preenche_parametros()
        return w

    def _cfg_projeto(self):
        """Pasta config/ do projeto aberto (None sem projeto)."""
        return os.path.join(pasta_projeto(self.proj), "config") if getattr(self, "proj", None) else None

    def _preenche_parametros(self):
        tab = getattr(self, "tab_par", None)
        if tab is None:
            return
        cfg_p = self._cfg_projeto()
        for i, (arq, nome, desc) in enumerate(PARAMETROS):
            tab.setItem(i, 0, item_tab(nome, negrito=True, cor=NAVY)); tab.setItem(i, 1, item_tab(desc))
            tab.setItem(i, 2, item_tab(arq, cor=TEXTO2))
            proprio = bool(cfg_p) and os.path.exists(os.path.join(cfg_p, arq))
            glob = os.path.join(PASTA_CONFIG, arq)
            tem_global = os.path.exists(glob)
            em_uso = "Deste cliente" if proprio else ("Global" if tem_global else "Não existe (opcional)")
            tab.setItem(i, 3, item_tab(em_uso, negrito=proprio, cor=NAVY if proprio else TEXTO2))
            efetivo = os.path.join(cfg_p, arq) if proprio else glob
            if proprio or tem_global:
                botoes = [("Abrir no Excel", "", lambda _=None, a=efetivo: self._abrir(a), f"Abrir {efetivo}", False)]
            else:                                 # tabela só do cliente que este projeto não tem: nada para abrir
                botoes = [("Não existe", "", lambda _=None: None, "Esta tabela não existe na config global (é só do cliente)", False)]
            if cfg_p and not proprio:
                if tem_global:
                    botoes.append(("Personalizar p/ cliente", "", lambda _=None, a=arq: self._personaliza_parametro(a),
                                   "Copia a tabela global para a config deste projeto e abre a cópia", False))
                elif arq in CABECALHOS_CLIENTE:
                    botoes.append(("Criar para este cliente", "", lambda _=None, a=arq: self._personaliza_parametro(a),
                                   "Cria a tabela na config deste projeto só com o cabeçalho e abre no Excel", False))
            sg = segmento(botoes)
            if not (proprio or tem_global):
                sg.botoes[0].setEnabled(False)
            cx = QWidget(); cxl = QHBoxLayout(cx); cxl.setContentsMargins(8, 5, 12, 5); cxl.addWidget(sg, 0, Qt.AlignRight)
            tab.setCellWidget(i, 4, cx)

    def _personaliza_parametro(self, arq):
        cfg_p = self._cfg_projeto()
        if not cfg_p:
            return
        try:   # cópia da global; parametros_gerais.csv e tabelas só do cliente (sem global): só o cabeçalho
            destino = cria_tabela_cliente(pasta_projeto(self.proj), arq)
        except OSError as ex:
            QMessageBox.warning(self, "Parâmetros", f"Não foi possível criar a tabela do cliente:\n{ex}")
            return
        self._log(f"Tabela {arq} personalizada para {self.proj['nome']} ({destino})")
        self._preenche_parametros(); self._atualiza()
        self._abrir(destino)

    def _aba_manual(self):
        """Manual em cartões (rich text do Qt: tabelas fazem o papel de cartão, passos numerados e etiquetas)."""
        tb = QTextBrowser(); tb.setOpenExternalLinks(True); tb.setObjectName("manual")
        tb.document().setDocumentMargin(22)

        def cartao(titulo, corpo, sub=""):
            s = f"<div style='color:{TEXTO2}; margin-top:2px;'>{sub}</div>" if sub else ""
            return (f"<table width='100%' cellspacing='0' cellpadding='16' border='1' style='border-color:{BORDA}; border-style:solid; "
                    f"background-color:{CARTAO}; margin-bottom:14px;'><tr><td>"
                    f"<div style='font-size:12.5pt; font-weight:700; color:{NAVY};'>{titulo}</div>{s}"
                    f"<div style='margin-top:10px;'>{corpo}</div></td></tr></table>")

        def lista(itens):
            linhas = []
            for x in itens:
                nome, _, resto = x.partition(":")      # "Nome: explicação" -> nome em negrito
                txt = f"<b style='color:{NAVY}'>{nome}:</b>{resto}" if resto and len(nome) < 60 else x
                linhas.append(f"<tr><td width='18' valign='top' style='color:{GOLD}; font-weight:700;'>•</td>"
                              f"<td style='padding-bottom:6px;'>{txt}</td></tr>")
            return "<table cellspacing='0' cellpadding='2'>" + "".join(linhas) + "</table>"

        passos = (("Adicionar arquivos ou pasta", "o painel reconhece o tipo (nome do arquivo, colunas e CFOP) e abre a conferência das "
                   "colunas, com os primeiros valores. Confirme ou troque; <b>só as colunas escolhidas vão para o banco do projeto</b>, uma "
                   "vez. O arquivo original não é copiado nem apagado."),
                  ("Processar", "escolha os meses de <b>vendas</b> a simular. As compras servem só para o custo das mercadorias vendidas "
                   "(compra do mês ou a mais recente antes dela)."),
                  ("Benefícios e Resultado", "enquadramento, projeção 2025–2033, DRE e cobertura de custo."),
                  ("Exportar", "Excel e apresentação em PowerPoint."))
        corpo = "<table width='100%' cellspacing='0' cellpadding='6'>"
        for i, (nome, txt) in enumerate(passos, 1):
            corpo += (f"<tr><td width='34' valign='top' align='center'><table cellspacing='0' cellpadding='4'><tr>"
                      f"<td width='26' align='center' style='background-color:{NAVY}; color:white; font-weight:700;'>{i}</td></tr></table></td>"
                      f"<td valign='top'><b style='color:{NAVY}'>{nome}</b> — {txt}</td></tr>")
        corpo += "</table>"
        h = [f"<div style='font-size:17pt; font-weight:700; color:{NAVY};'>Manual do simulador</div>"
             f"<div style='color:{TEXTO2}; margin-bottom:14px;'>Módulo 1 · Operação — do arquivo do cliente ao relatório em Excel e "
             "PowerPoint.</div>",
             cartao("Como usar", corpo, "Quatro etapas, as mesmas do indicador no topo da tela.")]
        docs = "<table width='100%' cellspacing='0' cellpadding='8'>"
        for k, d in enumerate(MANUAL_DOCS):
            obrig = d[1].upper().startswith("OBRIG")
            selo = (f"<span style='background-color:{'#F8ECEC' if obrig else AZUL_LINHA}; color:{VERMELHO if obrig else TEXTO2}; "
                    f"font-size:8pt; font-weight:700;'>&nbsp;{d[1]}&nbsp;</span>")
            borda = f"border-top:1px solid {AZUL_LINHA};" if k else ""
            docs += (f"<tr><td style='{borda}'><b style='color:{NAVY}'>{d[0]}</b>&nbsp;&nbsp;{selo}"
                     f"<div style='color:{TEXTO2}; font-size:9pt;'>{d[2]}</div><div style='margin-top:3px;'>{d[3]}</div></td></tr>")
        docs += "</table>"
        h.append(cartao("Documentos", docs, "O que o cliente precisa enviar."))
        h.append(cartao("Política do cClassTrib", lista(MANUAL_POLITICAS), "Escolhida na aba Documentos, ao lado do botão Processar."))
        h.append("<table width='100%' cellspacing='0' cellpadding='0'><tr>"
                 f"<td width='50%' valign='top' style='padding-right:7px;'>{cartao('Projetos', lista(MANUAL_PROJETOS_QT))}</td>"
                 f"<td width='50%' valign='top' style='padding-left:7px;'>{cartao('Dicas', lista(MANUAL_DICAS_QT))}</td>"
                 "</tr></table>")
        tb.setHtml(f"<div style='font-size:10pt; color:{TEXTO};'>{''.join(h)}</div>")
        w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 8, 18, 14); lay.addWidget(tb)
        return w

    # ---------------- configuração local
    @staticmethod
    def _le_cfg():
        try:
            with open(CONFIG_QT, encoding="utf-8") as f:
                return json.load(f)
        except Exception:  # noqa: BLE001
            return {}

    def _grava_cfg(self):
        tmp = CONFIG_QT + ".tmp"                  # grava num temporário e troca: queda no meio não corrompe as preferências
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f, ensure_ascii=False, indent=1)
            os.replace(tmp, CONFIG_QT)
        except OSError:
            pass

    # ---------------- projetos
    def _recarrega_projetos(self):
        self.projetos = lista_projetos()
        self.lst_proj.clear()
        for p in self.projetos:
            it = QListWidgetItem(p.get("nome", p["id"])); it.setData(Qt.UserRole, p["id"])
            self.lst_proj.addItem(it)
            if self.proj and p["id"] == self.proj["id"]:
                self.lst_proj.setCurrentItem(it)

    def _trava_projetos(self, on: bool):
        """Durante leituras com processEvents: lista de projetos e ações de projeto ficam travadas."""
        self._travado = on
        self.lst_proj.setEnabled(not on)

    def _clique_projeto(self, item):
        if getattr(self, "_travado", False):
            return
        if self._ocupado() or self.fila_imp:
            if self.proj and item.data(Qt.UserRole) != self.proj["id"]:
                QMessageBox.information(self, "Projetos", "Aguarde a importação (e a fila) deste projeto terminar para trocar de projeto.")
            return
        pid = item.data(Qt.UserRole)
        p = next((x for x in self.projetos if x["id"] == pid), None)
        if p and (not self.proj or p["id"] != self.proj["id"]):
            self.abre_projeto(p)

    def abre_projeto(self, proj):
        self._carregando = True
        self.proj = proj
        self.itens, sumiram = itens_do_projeto(proj)
        pol = POLITICA_LEGADA.get(proj.get("politica"), proj.get("politica"))
        self.cb_pol.setCurrentText(POLITICAS.get(pol, POLITICAS["sistema"]))
        self.ed_pasta.setText(proj.get("pasta_saida") or pasta_saida_padrao(proj["nome"]))
        self.ed_nome.setText(proj.get("nome_arquivo") or nome_relatorio(proj["nome"]))
        self._rc_proj = None                       # módulo 2: recarrega o vínculo do novo projeto
        # estado de tela do projeto anterior não pode vazar para este
        self._mostrado = None
        self._rev_marcados = set()
        self._filtro_rev = ("", "")
        self._cache_grupos = None                  # grupos de cClassTrib: a config do projeto pode personalizar a tabela
        if self.pilha.currentIndex() == 1:
            QTimer.singleShot(0, self._rc_carrega)
        self._le_resumo()
        self._le_triagem()
        self._le_ufs_informadas()
        self._preenche_parametros()
        self._ajusta_ck_creditos()
        try:
            from simulador import documentos
            n = documentos.completar_totais(pasta_projeto(proj))   # documentos importados antes desta versão (uma vez)
        except Exception:  # noqa: BLE001
            n = 0
        self._carregando = False
        self.cfg["ultimo_projeto"] = proj["id"]; self._grava_cfg()
        self.log.clear()
        self._log(f"Projeto aberto: {proj['nome']} ({len(self.itens)} documento(s))")
        for s in sumiram:
            self._log(f"  ! documento não encontrado, retirado: {s}")
        self._recarrega_projetos()
        self._atualiza()

    def novo_projeto(self):
        if self._ocupado() or self.fila_imp or getattr(self, "_travado", False):
            return
        nome, ok = QInputDialog.getText(self, "Novo projeto", "Nome do cliente:")
        if ok:
            self.abre_projeto(cria_projeto(nome.strip() or "Novo projeto"))

    def renomear_projeto(self):
        if not self.proj or getattr(self, "_travado", False):
            return
        nome, ok = QInputDialog.getText(self, "Renomear projeto", "Nome do cliente:", text=self.proj["nome"])
        if ok and nome.strip():
            if self.ed_nome.text() == nome_relatorio(self.proj["nome"]):
                self.ed_nome.setText(nome_relatorio(nome.strip()))
            self.proj["nome"] = nome.strip()
            self._salva(); self._recarrega_projetos(); self._atualiza()

    def excluir_projeto(self):
        if not self.proj or self._ocupado() or getattr(self, "_travado", False):
            return
        if QMessageBox.question(self, "Excluir projeto", f"Excluir o projeto \"{self.proj['nome']}\" e o banco com os dados importados?\n\n"
                                "Os arquivos originais e os relatórios exportados NÃO são apagados.") != QMessageBox.Yes:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)       # encerra antes o processamento que estiver rodando (pode levar segundos)
        try:
            restou = apagar_projeto(pasta_projeto(self.proj))
        finally:
            QApplication.restoreOverrideCursor()
        if restou:
            self._log(f"Projeto excluído; {len(restou)} arquivo(s) em uso serão apagados na próxima abertura do painel: " + ", ".join(restou[:5]))
        self.proj, self.itens, self.resumo = None, [], None
        self._recarrega_projetos()
        if self.projetos:
            self.abre_projeto(self.projetos[0])
        else:
            self._atualiza()

    def _salva(self):
        if getattr(self, "_carregando", False) or not self.proj:
            return
        p = self.proj
        p["itens"] = [{k: v for k, v in dict(it, arquivo=os.path.basename(it["path"])).items() if k != "path"} for it in self.itens]
        p["politica"] = self._politica()
        p["pasta_saida"] = self.ed_pasta.text()
        p["nome_arquivo"] = self.ed_nome.text()
        grava_projeto(p)

    def _politica(self):
        return next((k for k, v in POLITICAS.items() if v == self.cb_pol.currentText()), "sistema")

    # ---------------- documentos
    def add_arquivos(self):
        ps, _ = QFileDialog.getOpenFileNames(self, "Planilhas do cliente", self.cfg.get("pasta_entrada", PASTA),
                                            "Planilhas (*.xlsx *.xlsm *.xls *.csv *.txt);;Todos os arquivos (*.*)")
        if ps:
            self.cfg["pasta_entrada"] = os.path.dirname(ps[0]); self._grava_cfg()
            self._carrega(ps)

    def add_pasta(self):
        p = QFileDialog.getExistingDirectory(self, "Pasta com as planilhas do cliente", self.cfg.get("pasta_entrada", PASTA))
        if not p:
            return
        self.cfg["pasta_entrada"] = p; self._grava_cfg()
        ps = [os.path.join(r, f) for r, _, fs in os.walk(p) for f in fs if os.path.splitext(f)[1].lower() in EXTENSOES and not f.startswith("~$")]
        if ps:
            self._carrega(ps)
        else:
            QMessageBox.information(self, "Pasta vazia", "Nenhuma planilha (.xlsx, .xls, .csv) nessa pasta.")

    def _carrega(self, paths):
        """Pode ser chamado durante uma importação: os arquivos conferidos entram na fila e são importados um após o outro."""
        if not self.proj:
            nome, ok = QInputDialog.getText(self, "Novo projeto", "Nome do cliente:")
            if not ok:
                return
            self.abre_projeto(cria_projeto(nome.strip() or "Novo projeto"))
        if getattr(self, "_travado", False):
            return
        ja = {os.path.normcase(it.get("origem", "")) for it in self.itens}
        novos = [p for p in paths if os.path.normcase(p) not in ja]
        itens = []
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self._trava_projetos(True)               # o processEvents do laço não pode deixar trocar de projeto no meio do reconhecimento
        try:
            for i, p in enumerate(novos, 1):
                self.status.setText(f"Reconhecendo {i}/{len(novos)}: {os.path.basename(p)[:50]}")
                QApplication.processEvents()
                it = classifica(p)
                it["origem"] = p
                it["usar"] = bool(it["tipos"]) or bool(it.get("provavel"))
                itens.append(it)
                self._log(f"  {os.path.basename(p)}: {self._rotulo_tipo(it)}  ·  {it['obs']}")
        finally:
            self._trava_projetos(False)
            QApplication.restoreOverrideCursor()
            self.status.setText("")
        if len(paths) > len(novos):
            self._log(f"{len(paths) - len(novos)} arquivo(s) já estavam no projeto.")
        if itens:
            self._confere_e_importa(itens, novos=True)

    def _confere_e_importa(self, itens, novos=False):
        dlg = ConferenciaColunas(self, itens, foco=itens[0])
        if dlg.exec() != QDialog.Accepted:
            return
        dlg.aplicar()
        if novos:
            self.itens.extend(itens)
        self._importa_itens(itens)

    def conferir(self):
        sel = self._selecionados() or list(self.itens)
        if sel:
            self._confere_e_importa(sel)

    def _duplo_clique(self, r, c):
        if c == 0:
            return
        self._confere_e_importa([self.itens[self._linha_item[r]]])

    def importar_pendentes(self):
        situacao = self._situacao_docs()
        pend = [it for it in self.itens if it.get("tipos") and it.get("usar")
                and (not it.get("doc_ids") or any(situacao.get(d, ("",))[0] != "importado" for d in it["doc_ids"].values()))]
        if not pend:
            QMessageBox.information(self, "Importar", "Não há documentos pendentes de importação.")
            return
        self._importa_itens(pend)

    def _importa_itens(self, itens, forcar=False):
        """Põe na fila de importação cada documento conferido (só o que mudou). A fila anda sozinha, um documento por vez,
        e aceita novos arquivos enquanto importa. O cadastro no dados.db é feito na hora de importar (sem disputar o banco)."""
        situacao = self._situacao_docs()
        novos = 0
        for it in itens:
            if not it.get("usar") or not it.get("tipos"):
                continue
            for tipo in it["tipos"]:
                mapa = (it.get("mapeamento") or {}).get(tipo, {})
                ja = (it.get("doc_ids") or {}).get(tipo)
                if (ja is not None and not forcar and (it.get("importado_com") or {}).get(tipo) == mapa
                        and situacao.get(ja, ("",))[0] == "importado" and ja != self.doc_importando):
                    continue                                  # já importado com estas colunas (com erro: importa de novo)
                fila = [e for e in self.fila_imp if not (e["it"] is it and e["tipo"] == tipo)]   # conferido de novo: vale o último
                self.fila_imp.clear(); self.fila_imp.extend(fila)
                self.fila_imp.append(dict(it=it, tipo=tipo, mapa=mapa))
                novos += 1
        if novos and self._ocupado():
            self._log(f"{novos} documento(s) na fila de importação ({len(self.fila_imp)} aguardando).")
        self._salva(); self._atualiza()
        self._importa_proximo()

    def _na_fila(self, it, tipo=None) -> bool:
        return any(e["it"] is it and (tipo is None or e["tipo"] == tipo) for e in self.fila_imp)

    def _importa_proximo(self):
        from simulador import documentos
        while not self._ocupado() and self.fila_imp and self.proj:
            e = self.fila_imp.popleft()
            it, tipo, mapa = e["it"], e["tipo"], e["mapa"]
            if not any(x is it for x in self.itens):          # removido do projeto enquanto esperava
                continue
            if not os.path.exists(it["path"]):
                self._log(f"  ! arquivo não encontrado: {it['path']}")
                continue
            pasta = pasta_projeto(self.proj)
            ja = (it.get("doc_ids") or {}).get(tipo)
            try:
                if ja is not None:
                    documentos.remover(pasta, ja)
                doc = documentos.registrar(pasta, it["path"], tipo, mapa)
            except Exception as ex:  # noqa: BLE001 – banco em uso, disco cheio…: segue com o próximo da fila
                self._log(f"  ! não foi possível registrar {os.path.basename(it['path'])} no banco do projeto: {ex}")
                QMessageBox.warning(self, "Importar", f"Não foi possível registrar {os.path.basename(it['path'])} no banco do projeto:\n{ex}")
                continue
            it.setdefault("doc_ids", {})[tipo] = doc
            it.setdefault("importado_com", {})[tipo] = mapa
            self._salva()
            self.doc_importando = doc
            resto = f" – {len(self.fila_imp)} na fila" if self.fila_imp else ""
            self._log(f"Importando {os.path.basename(it['path'])} ({TIPOS_DOC.get(tipo, tipo)}) para o banco do projeto{resto}…")
            self._inicia("importar", ["-m", "simulador.tarefas", "importar", pasta, str(doc)])

    def remover(self):
        if self._ocupado():
            return
        alvo = self._selecionados()
        if not alvo:
            QMessageBox.information(self, "Remover", "Selecione na lista o(s) documento(s) a remover.")
            return
        nomes = "\n".join(f"• {os.path.basename(it['path'])}" for it in alvo[:8])
        if QMessageBox.question(self, "Remover documentos", f"Remover {len(alvo)} documento(s) do projeto e os dados deles do banco?\n\n{nomes}\n\n"
                                "Os arquivos originais não são apagados.") != QMessageBox.Yes:
            return
        from simulador import documentos
        for it in alvo:
            try:
                for d in (it.get("doc_ids") or {}).values():
                    documentos.remover(pasta_projeto(self.proj), d)
            except Exception as e:  # noqa: BLE001
                QMessageBox.warning(self, "Remover documentos", f"Não foi possível apagar os dados de {os.path.basename(it['path'])} do banco "
                                    f"(o banco pode estar em uso):\n{e}\n\nO documento continua no projeto.")
                alvo = [x for x in alvo if x is not it]
                continue
            if dentro_do_projeto(self.proj, it["path"]):    # cópia de projetos antigos
                try:
                    os.remove(it["path"])
                except OSError:
                    pass
        ids = {id(x) for x in alvo}
        self.itens = [it for it in self.itens if id(it) not in ids]
        self._salva(); self._atualiza()

    def gerar_modelos(self):
        p = QFileDialog.getExistingDirectory(self, "Onde salvar as planilhas modelo (vazias)", self.cfg.get("pasta_modelos", PASTA))
        if not p:
            return
        self.cfg["pasta_modelos"] = p; self._grava_cfg()
        from simulador.modelo import gerar_modelos_na_pasta
        arqs = gerar_modelos_na_pasta(p)
        self._log("Planilhas modelo gravadas:\n" + "\n".join(f"  {a}" for a in arqs))
        self._abrir(p)

    def _selecionados(self):
        return [self.itens[self._linha_item[r.row()]] for r in self.tab_docs.selectionModel().selectedRows()] if self.itens else []

    def _usar_mudou(self, item):
        if getattr(self, "_desenhando", False) or item.column() != 0:
            return
        it = self.itens[self._linha_item[item.row()]]
        it["usar"] = item.checkState() == Qt.Checked
        self._salva(); self._atualiza()

    @staticmethod
    def _rotulo_tipo(it):
        return " + ".join(TIPOS_DOC[t] for t in it["tipos"]) if it.get("tipos") else "Não reconhecido"

    def _situacao_docs(self):
        try:
            from simulador import documentos
            d = documentos.listar(pasta_projeto(self.proj))
            txt = lambda v: v if isinstance(v, str) else ""
            num = lambda v: None if v is None or v != v else float(v)         # NaN (documento sem total ainda) -> None
            self._totais = {int(r.doc_id): (num(r.valor), txt(r.periodo_ini), txt(r.periodo_fim)) for r in d.itertuples()}
            return {int(r.doc_id): (r.situacao, int(r.linhas or 0)) for r in d.itertuples()}
        except Exception:  # noqa: BLE001
            return {}

    def _totais_item(self, it):
        """(valor, período) do documento, somando os tipos do arquivo (planilha modelo pode ter Entradas e Saídas)."""
        tot = getattr(self, "_totais", {})
        vals = [tot.get(d) for d in (it.get("doc_ids") or {}).values() if tot.get(d)]
        if not vals:
            return "", ""
        valor = sum(float(v[0] or 0) for v in vals if v[0] is not None)
        inis = [v[1] for v in vals if v[1]]
        fins = [v[2] for v in vals if v[2]]
        per = ""
        if inis:
            a, b = min(inis), max(fins)
            per = mes_txt(a) + ("" if a == b else f" a {mes_txt(b)}")
        return (fmt_rs(valor) if any(v[0] is not None for v in vals) else ""), per

    def _obs_item(self, it, sit):
        if not it.get("tipos"):
            return (it.get("obs") or "Não reconhecido") + " – duplo clique para indicar o tipo e as colunas", VERMELHO
        ids = list((it.get("doc_ids") or {}).items())
        if not ids:
            if self._na_fila(it):
                return "na fila de importação", AMBAR
            return "não importado – duplo clique para conferir as colunas e importar", AMBAR
        partes, cor = [], VERDE
        for tipo, d in ids:
            st, n = sit.get(d, ("?", 0))
            if d == self.doc_importando:
                partes.append("importando…"); cor = AMBAR
            elif self._na_fila(it, tipo):
                partes.append("na fila de importação"); cor = AMBAR
            elif st == "importado":
                partes.append(f"✔ importado – {fmt_int(n)} linhas")
            else:
                partes.append(st); cor = VERMELHO
        return "  ·  ".join(partes), cor

    # ---------------- estado
    def _assinatura(self):
        docs = sorted([os.path.basename(it["path"]), bool(it.get("usar")), list(it.get("tipos") or [])]
                      + [json.dumps(it.get("doc_ids") or {}, sort_keys=True), json.dumps(it.get("mapeamento") or {}, sort_keys=True)]
                      for it in self.itens)
        a = dict(docs=docs, politica=self._politica(), parametros=assinatura_parametros(pasta_projeto(self.proj) if self.proj else None), periodos=(self.proj or {}).get("periodos", []))
        a["regra_uf"] = "loja-operacoes-internas"            # UF da loja (não a do cliente/fornecedor): resultados anteriores ficam desatualizados
        if getattr(self, "_ufs_inf", None):                  # UF das lojas informada pelo usuário muda o resultado
            a["lojas_uf"] = sorted(self._ufs_inf.items())
        a["regra_cfop"] = "so-vendas"                        # Saídas que não são venda (CFOP) ficam fora: resultados anteriores ficam desatualizados
        if getattr(self, "_cfops_inf", None):               # CFOPs marcados/desmarcados no painel
            a["cfops"] = sorted(self._cfops_inf.items())
        a["regra_situacao_doc"] = "sem-canceladas"
        if getattr(self, "_compl_inf", None):               # itens importados do cliente e balancete contábil
            a["complementos"] = self._compl_inf
        return json.loads(json.dumps(a))                    # mesma forma da gravada no projeto.json (tuplas viram listas)

    def _le_ufs_informadas(self):
        try:
            from simulador import documentos
            self._ufs_inf = documentos.lojas_uf_informadas(pasta_projeto(self.proj)) if self.proj else {}
        except Exception:  # noqa: BLE001
            self._ufs_inf = {}
        try:
            from simulador import documentos
            self._cfops_inf = documentos.cfops_informados(pasta_projeto(self.proj)) if self.proj else {}
        except Exception:  # noqa: BLE001
            self._cfops_inf = {}
        try:
            from simulador import documentos
            self._compl_inf = documentos.complementos_assinatura(pasta_projeto(self.proj)) if self.proj else {}
        except Exception:  # noqa: BLE001
            self._compl_inf = {}
        if hasattr(self, "lbl_compl"):
            partes = []
            if self._ufs_inf:
                partes.append(f"UF informada em {len(self._ufs_inf)} loja(s)")
            arv = (self._compl_inf or {}).get("arvore")
            partes.append(f"✔ árvore: {fmt_int(arv[1])} grupos" if arv else "árvore: não informada")
            imp = (self._compl_inf or {}).get("itens_importados")
            partes.append(f"✔ {fmt_int(imp[0])} itens importados" if imp else "itens importados: não informado")
            try:
                from simulador import documentos
                meses = sorted(documentos.contabil_mensal(pasta_projeto(self.proj))["periodo"].unique()) if self.proj else []
            except Exception:  # noqa: BLE001
                meses = []
            partes.append(f"✔ balancete {mes_txt(meses[0])} a {mes_txt(meses[-1])}" if meses else "balancete: não informado")
            self._meses_bal = meses
            self.lbl_compl.setText("   ·   ".join(partes) if self.proj else "")
            self.lbl_compl.setToolTip(" · ".join(partes) if self.proj else "")

    def uf_lojas(self):
        if not self.proj:
            return
        if self._ocupado():
            QMessageBox.information(self, "UF das lojas", "Aguarde o processamento ou a importação em andamento terminar.")
            return
        try:
            dlg = UFLojas(self, pasta_projeto(self.proj))
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "UF das lojas", f"Não foi possível ler as lojas do banco do projeto:\n{e}")
            return
        if dlg.exec() != QDialog.Accepted:
            return
        alt = dlg.alteracoes()
        if not alt:
            return
        from simulador import documentos
        try:
            documentos.informar_lojas_uf(pasta_projeto(self.proj), alt)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "UF das lojas", f"Não foi possível gravar a UF das lojas (o banco pode estar em uso):\n{e}")
            return
        self._le_ufs_informadas()
        self._log("UF das lojas: " + ", ".join(f"{l}={u or 'automática'}" for l, u in alt.items()) + " – processe de novo para refletir.")
        self._mostrado = None
        self._atualiza()

    def _ajusta_ck_creditos(self):
        """'DRE com créditos' marcada por padrão só se o projeto tiver o Modelo de DRE e a EFD-Contribuições importados."""
        if not hasattr(self, "ck_rc_creditos"):
            return
        ok = False
        if self.proj:
            try:
                from simulador import dre_creditos
                ok = bool(dre_creditos.disponivel(pasta_projeto(self.proj)))
            except Exception:  # noqa: BLE001
                ok = False
        self.ck_rc_creditos.setChecked(ok)

    def _marca_complemento(self, chave: str):
        """Marca de tempo da importação de um complemento (EFD, modelo de DRE, balancete…): o módulo 2 compara com a exportação."""
        if not self.proj:
            return
        self.proj.setdefault("complementos_em", {})[chave] = _agora()
        if chave in ("efd", "modelo_dre"):
            self._ajusta_ck_creditos()
        try:
            self._salva()
        except OSError as e:
            self._log(f"  ! não foi possível gravar o projeto: {e}")

    def _complemento(self, titulo: str, filtro: str, funcao, msg_ok, chave: str = ""):
        if not self.proj or self._ocupado():
            return
        pasta_ini = os.path.dirname(self.itens[0].get("origem") or "") if self.itens else ""
        arq, _ = QFileDialog.getOpenFileName(self, titulo, pasta_ini, filtro)
        if not arq:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = funcao(pasta_projeto(self.proj), arq)
        except Exception as e:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, titulo, f"Não foi possível importar:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        if chave:
            self._marca_complemento(chave)
        texto = msg_ok(res)
        self._log(f"{titulo.rstrip('…')}: {texto}")
        QMessageBox.information(self, titulo, texto + "\n\nClique em Processar para refletir na análise.")
        self._le_ufs_informadas(); self._mostrado = None; self._atualiza()

    def dre_gerencial(self):
        """DRE gerencial do cliente (planilha com a conta contábil, o grupo e o detalhamento da DRE de cada conta)."""
        from simulador import dre_gerencial
        self._complemento("DRE gerencial do cliente…", "Planilhas (*.xlsx *.xls)", dre_gerencial.importar,
                          lambda r: f"{fmt_int(r['contas'])} contas" + (f" ({r['bandeira']})" if r.get('bandeira') else "")
                                    + f": {r['grupos']} grupos e {r['pacotes']} detalhamentos. "
                                    f"{r['divididas']} conta(s) abertas pelo cliente em mais de um detalhamento ficam no mais frequente. "
                                    "O resultado completo (módulo 2) passa a montar a DRE por essa estrutura.",
                          chave="dre_gerencial")
        self._rc_proj = None
        if self.pilha.currentIndex() == 1:
            self._rc_carrega()

    def modelo_dre(self):
        """Modelo de DRE do cliente (aba Modelo DRE com os reduzidos de cada rubrica e aba Plano de Contas)."""
        from simulador import dre_modelo
        self._complemento("Modelo de DRE do cliente…", "Planilhas (*.xlsx *.xlsm)", dre_modelo.importar,
                          lambda r: f"{fmt_int(r['linhas'])} linhas, {fmt_int(r['rubricas'])} rubricas com reduzido e {fmt_int(r['contas_plano'])} contas "
                                    "no plano. A exportação do resultado completo passa a gerar a DRE com créditos nessa estrutura.",
                          chave="modelo_dre")

    def efd_contribuicoes(self):
        """EFD-Contribuições do ano-base (um ou mais .txt; de cada mês vale a última retificadora): créditos sobre despesas por conta."""
        if not self.proj or self._ocupado():
            return
        pasta_ini = os.path.dirname(self.itens[0].get("origem") or "") if self.itens else ""
        arqs, _ = QFileDialog.getOpenFileNames(self, "EFD-Contribuições (créditos sobre despesas)", pasta_ini, "EFD-Contribuições (*.txt)")
        if not arqs:
            return
        self._log(f"EFD-Contribuições: {len(arqs)} arquivo(s) selecionado(s) – lendo os créditos sobre despesas…")
        self._inicia("efd", ["-m", "simulador.tarefas", "efd", pasta_projeto(self.proj)] + arqs)

    def itens_importados(self):
        """Lista do cliente com os itens que ele mesmo importa: no Imposto Seletivo, 100% importados (fator de ajuste do art. 8º)."""
        from simulador import documentos
        self._complemento("Itens importados (IS)…", "Planilhas (*.xlsx *.xls *.csv)", documentos.importar_itens_importados,
                          lambda r: f"{fmt_int(r['itens'])} itens lidos (coluna “{r['coluna_item']}”), {fmt_int(r['casados'])} com venda no "
                                    "projeto. No Imposto Seletivo, esses itens passam a ser 100% importados.")

    def arvore_produtos(self):
        """Árvore mercadológica do cliente (departamento > seção > grupo > subgrupo > categoria por código): vira a categoria das análises."""
        from simulador import documentos
        self._complemento("Árvore de produtos…", "Planilhas (*.xlsx *.xls *.csv)", documentos.importar_arvore,
                          lambda r: f"{fmt_int(r['produtos'])} produtos, {fmt_int(r['grupos'])} grupos e {fmt_int(r['subgrupos'])} subgrupos. "
                                    f"{fmt_pct(r['receita_codigo'])} da receita das vendas casa pelo código do produto; o restante é ligado no "
                                    "processamento pela descrição e pela NCM. As análises por categoria passam a usar Grupo › Subgrupo.")

    def balancete(self):
        """Balancete contábil (ECD) do cliente: receita, deduções e CMV por mês, para conferir a base recebida e a margem."""
        from simulador import documentos

        def msg(r):
            if not r["meses"]:
                return "Nenhuma conta de receita de vendas ou CMV reconhecida no balancete."
            t_ = r["totais"]
            return (f"{len(r['meses'])} mês(es) ({mes_txt(r['meses'][0])} a {mes_txt(r['meses'][-1])}), {r['contas']} contas: receita de "
                    f"vendas {fmt_rs(t_.get('receita', 0))}, CMV {fmt_rs(t_.get('cmv', 0))}.")
        self._complemento("Balancete contábil (ECD)…", "Planilhas (*.xlsx *.xls *.csv)", documentos.importar_balancete, msg,
                          chave="balancete")
        self._rc_proj = None                       # módulo 2: o vínculo das contas parte do balancete
        if self.pilha.currentIndex() == 1:
            self._rc_carrega()

    def _processado_atual(self):
        pr = (self.proj or {}).get("processado")
        return bool(pr and self.resumo and pr.get("assinatura") == self._assinatura())

    def _le_resumo(self):
        self._ver_dados = getattr(self, "_ver_dados", 0) + 1     # resumo relido: Benefícios e Resultado são redesenhados
        self.resumo = None
        if self.proj:
            try:
                with open(os.path.join(pasta_projeto(self.proj), "resumo.json"), encoding="utf-8") as f:
                    self.resumo = json.load(f)
            except Exception:  # noqa: BLE001
                self.resumo = None

    def _atualiza(self):
        self._desenhando = True
        sit = self._situacao_docs() if self.proj else {}
        ordem = {t: i for i, t in enumerate(TIPOS_DOC)}
        idx = sorted(range(len(self.itens)), key=lambda i: (ordem.get((self.itens[i].get("tipos") or ["z"])[0], 9), self.itens[i]["path"]))
        self._linha_item = idx
        self.tab_docs.setRowCount(len(idx))
        for r, i in enumerate(idx):
            it = self.itens[i]
            ck = QTableWidgetItem(); ck.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            ck.setCheckState(Qt.Checked if it.get("usar") else Qt.Unchecked)
            self.tab_docs.setItem(r, 0, ck)
            self.tab_docs.setItem(r, 1, item_tab(self._rotulo_tipo(it), negrito=True))
            self.tab_docs.setItem(r, 2, item_tab(os.path.basename(it["path"])))
            txt, cor = self._obs_item(it, sit)
            self.tab_docs.setItem(r, 3, item_tab(txt, cor=cor))
            valor, per = self._totais_item(it)
            self.tab_docs.setItem(r, 4, item_tab(valor, Qt.AlignRight))
            self.tab_docs.setItem(r, 5, item_tab(per))
            self.tab_docs.setItem(r, 6, item_tab(it.get("origem") or it["path"], cor=TEXTO2))
            self.tab_docs.item(r, 4).setToolTip("Saídas: receita bruta das linhas de venda importadas. Entradas: valor contábil das compras.")
        self._desenhando = False
        if self.proj:
            self.lbl_cliente.setText(self.proj["nome"])
            pr = self.proj.get("processado")
            sub = f"{len(self.itens)} documento(s), {sum(1 for it in self.itens if it.get('usar'))} em uso  ·  política: {POLITICAS[self._politica()].lower()}"
            if pr:
                per = self.proj.get("periodos") or []
                sub += f"  ·  processado em {data_iso_br(pr['em'])}" + (f" ({len(per)} mês(es))" if per else " (todos os meses)")
            self.lbl_sub.setText(sub)
        else:
            self.lbl_cliente.setText("Nenhum projeto aberto")
            self.lbl_sub.setText("Crie um projeto ou adicione as planilhas do cliente.")
        for tipo, (ic, det) in self.check.items():
            lst = [it for it in self.itens if tipo in (it.get("tipos") or []) and it.get("usar")]
            imp = [it for it in lst if (it.get("doc_ids") or {}).get(tipo) is not None]
            if lst:
                ic.setText("✔" if len(imp) == len(lst) else "…"); ic.setStyleSheet(f"font-size: 14pt; font-weight: 700; color: {VERDE if len(imp) == len(lst) else AMBAR};")
                det.setText(f"{len(lst)} arquivo(s), {len(imp)} importado(s) para o banco")
            elif tipo in OBRIGATORIOS:
                ic.setText("✖"); ic.setStyleSheet(f"font-size: 14pt; font-weight: 700; color: {VERMELHO};")
                det.setText("Falta — sem ele não há simulação.")
            else:
                ic.setText("–"); ic.setStyleSheet(f"font-size: 14pt; color: {TEXTO2};")
                det.setText("Opcional — sem ele, o sistema enquadra cada item pela NCM das vendas.")
        self._atualiza_passos()
        self._atualiza_m2()

    def _atualiza_passos(self):
        docs = all(any(t in (it.get("tipos") or []) and it.get("usar") and (it.get("doc_ids") or {}).get(t) is not None
                       for it in self.itens) for t in OBRIGATORIOS)
        proc = self._processado_atual()
        exp = proc and bool((self.proj or {}).get("exportado_em")) and self.proj["exportado_em"] >= self.proj["processado"]["em"]
        feitos = [docs, proc, proc, exp]
        atual = feitos.index(False) if False in feitos else None
        for i, lb in enumerate(self.passos):
            nome = ("Documentos", "Processar", "Resultado", "Exportar")[i]
            pinta_passo(lb, i, nome, "feito" if feitos[i] else ("atual" if i == atual else "futuro"))
        # versão (contador) em vez de id(): o CPython reaproveita o id de um objeto liberado e a tela ficava com dados antigos
        estado = (getattr(self, "_ver_dados", 0), proc, self._triagem_atual())
        if estado != getattr(self, "_mostrado", None):
            self._mostrado = estado
            self._mostra_beneficios()
            self._mostra_resultado()

    # ---------------- processar e exportar
    def processar(self):
        if not self.proj or self._ocupado():
            return
        sit = self._situacao_docs()          # doc em uso que não está "importado" (erro, importando, interrompido) também bloqueia
        pend = [os.path.basename(it["path"]) for it in self.itens if it.get("usar") and it.get("tipos")
                and (not it.get("doc_ids") or any(sit.get(d, ("",))[0] != "importado" for d in it["doc_ids"].values()))]
        if self.fila_imp or pend:
            QMessageBox.information(self, "Processar", "Há documentos ainda não importados para o banco do projeto"
                                    + (":\n\n" + "\n".join("• " + n for n in pend[:8]) if pend else " (importação em andamento).")
                                    + "\n\nConclua a importação ('Importar pendentes') antes de processar.")
            return
        ids = [d for it in self.itens if it.get("usar") for d in (it.get("doc_ids") or {}).values()]
        if not ids:
            QMessageBox.information(self, "Processar", "Adicione e importe as planilhas de Entradas e Saídas.")
            return
        if self._triagem_atual():
            per = self.proj.get("periodos") or []
            caixa = QMessageBox(self)
            caixa.setWindowTitle("Processar")
            caixa.setText(f"Os benefícios já foram avaliados ({len(per)} mês(es)) e as revisões feitas serão aplicadas." if per else
                          "Os benefícios já foram avaliados (todos os meses) e as revisões feitas serão aplicadas.")
            caixa.setInformativeText("Processar agora o projeto todo (custo e projeção 2025–2033)?")
            b_tudo = caixa.addButton("▶  Processar tudo", QMessageBox.AcceptRole)
            b_meses = caixa.addButton("Escolher outros meses…", QMessageBox.ActionRole)
            caixa.addButton("Cancelar", QMessageBox.RejectRole)
            caixa.exec()
            if caixa.clickedButton() is b_tudo:
                self._roda_processamento(per or None)
                return
            if caixa.clickedButton() is not b_meses:
                return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self.status.setText("Lendo o resumo das vendas importadas (mês e CFOP)…"); QApplication.processEvents()
        try:
            dlg = SelecaoMeses(self, pasta_projeto(self.proj), ids)
        finally:
            QApplication.restoreOverrideCursor()
            self.status.setText("")
        if dlg.exec() != QDialog.Accepted:
            return
        periodos = dlg.periodos()
        self._le_ufs_informadas()                    # relê UF e CFOPs escolhidos (entram na assinatura do processamento)
        self.proj["periodos"] = periodos or []
        self._salva()
        self._roda_processamento(periodos, etapa="triagem")

    def _triagem_atual(self) -> bool:
        """Benefícios já avaliados (etapa 1) com os mesmos documentos, meses, política e parâmetros."""
        t = (self.proj or {}).get("triagem")
        return bool(t and self.triagem and t.get("assinatura") == self._assinatura())

    def _le_triagem(self):
        self._ver_dados = getattr(self, "_ver_dados", 0) + 1
        self.triagem = None
        if self.proj:
            try:
                with open(os.path.join(pasta_projeto(self.proj), "triagem.json"), encoding="utf-8") as f:
                    self.triagem = json.load(f)
            except Exception:  # noqa: BLE001
                self.triagem = None

    def _roda_processamento(self, periodos, etapa="processar"):
        """etapa 'triagem': só benefícios (para revisar); 'processar': o projeto todo."""
        from pathlib import Path
        from simulador.tarefas import encerrar
        outro = self._processamento_anterior(Path(pasta_projeto(self.proj)))
        if outro:
            if QMessageBox.question(self, "Processamento anterior ainda rodando",
                                    f"Há um processamento deste projeto ainda rodando (processo {outro['pid']}, iniciado em "
                                    f"{outro.get('inicio', '?')}).\n\nSe ele terminar depois, grava resultados antigos.\n\n"
                                    "Encerrar o processamento anterior e processar de novo?") != QMessageBox.Yes:
                return
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                encerrar(Path(pasta_projeto(self.proj)))
            except Exception as e:  # noqa: BLE001
                self._log(f"  ! não foi possível encerrar o processamento anterior: {e}")
            finally:
                QApplication.restoreOverrideCursor()
            self._log(f"Processamento anterior encerrado (processo {outro['pid']}).")
        self.proj["periodos"] = periodos or []
        self._salva()
        self._assin_proc = self._assinatura()
        self.log.clear()
        meses = f" – meses: {', '.join(mes_txt(p) for p in periodos)}" if periodos else " – todos os meses"
        if etapa == "triagem":
            self._log(f"Etapa 1 de 2 – avaliando os benefícios de {self.proj['nome']}{meses}…")
        else:
            self._log(f"Etapa 2 de 2 – processando {self.proj['nome']}{meses}…")
        args = ["-m", "simulador.tarefas", etapa, pasta_projeto(self.proj)]
        if periodos:
            args += ["--periodos", ",".join(periodos)]
        self._inicia(etapa, args)

    def _processamento_anterior(self, pasta):
        """Processamento anterior do projeto ainda vivo. Primeiro a trava (processando.json + pid: instantâneo). A busca pela linha de
        comando (PowerShell, até 20 s) só roda quando há trava velha – sinal de que o processo pode ter deixado filhos – e com cursor
        de espera; sem trava, o processamento anterior terminou normalmente ou foi encerrado pelo painel."""
        from simulador import tarefas
        trava = pasta / tarefas.TRAVA
        if not trava.exists():
            return None
        try:
            t = json.loads(trava.read_text(encoding="utf-8-sig"))
            if tarefas.processo_vivo(int(t.get("pid") or 0)):
                return t
        except (OSError, ValueError):
            pass
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self.status.setText("Verificando se ficou algum processamento anterior rodando…"); QApplication.processEvents()
        try:
            return tarefas.processamento_em_andamento(pasta)
        except Exception:  # noqa: BLE001
            return None
        finally:
            QApplication.restoreOverrideCursor(); self.status.setText("")

    def exportar(self):
        if not self.proj or self._ocupado():
            return
        if not self._processado_atual():
            QMessageBox.information(self, "Exportar", "Processe o projeto antes de exportar (o resultado está desatualizado ou não existe).")
            return
        pasta, nome = self.ed_pasta.text().strip(), self.ed_nome.text().strip()
        if pasta and not os.path.isdir(pasta):
            try:                                  # pasta padrão (Documentos\Simulador Reforma\<projeto>) é criada na primeira exportação
                os.makedirs(pasta, exist_ok=True)
            except OSError:
                pass
        if not pasta or not os.path.isdir(pasta):
            QMessageBox.warning(self, "Exportar", "Escolha uma pasta de saída que exista.")
            return
        if not nome.lower().endswith(".xlsx"):
            nome += ".xlsx"; self.ed_nome.setText(nome)
        self._destino = os.path.join(pasta, nome)
        self.cfg["pasta_saida"] = pasta; self._grava_cfg(); self._salva()
        args = ["-m", "simulador.tarefas", "exportar", pasta_projeto(self.proj), self._destino]
        if self.ck_csv.isChecked():
            args.append("--csv")
        if self.ck_pptx.isChecked():
            args += ["--pptx", "--modelo", {"Resumida": "resumido", "Completa": "completo"}.get(self.cb_modelo.currentText(), "ambos")]
        self._log(f"Exportando {self._destino}…")
        self._inicia("exportar", args)

    def extrair_pendencias(self):
        if not self.proj or self._ocupado():
            return
        if not os.path.exists(os.path.join(pasta_projeto(self.proj), "simulador.db")):
            QMessageBox.information(self, "Pendências", "Processe o projeto antes: o custo e a ligação com a árvore são feitos no processamento.")
            return
        pasta = self.ed_pasta.text().strip() or PASTA
        sug = os.path.join(pasta if os.path.isdir(pasta) else PASTA, f"Pendências de classificação e custo – {self.proj['nome']}.xlsx")
        arq, _ = QFileDialog.getSaveFileName(self, "Extrair pendências", sug, "Excel (*.xlsx)")
        if not arq:
            return
        self._destino_pend = arq
        self._log(f"Extraindo pendências para {arq}…")
        self._inicia("pendencias", ["-m", "simulador.tarefas", "pendencias", pasta_projeto(self.proj), arq])

    def escolhe_pasta(self):
        p = QFileDialog.getExistingDirectory(self, "Onde salvar o relatório", self.ed_pasta.text() or PASTA)
        if p:
            self.ed_pasta.setText(p); self._salva()

    # ---------------- processo separado (QProcess)
    def _ocupado(self):
        return self.proc is not None and self.proc.state() != QProcess.NotRunning

    def _inicia(self, job, args):
        self.job, self.buffer = job, []
        self.btn_processar.setEnabled(False); self.btn_exportar.setEnabled(False)
        self._liga_btn_atu(False)
        self.barra.setValue(0)
        (self.status_exp if job in ("exportar", "pendencias") else self.status).setText({"processar": "Processando…", "exportar": "Exportando…",
                                                                         "pendencias": "Extraindo pendências…",
                                                                         "importar": "Importando…", "revisar": "Atualizando as análises…",
                                                                         "triagem": "Avaliando os benefícios…",
                                                                         "efd": "Lendo a EFD-Contribuições…",
                                                                         "resultado": "Gerando o resultado completo…"}.get(job, "Processando…"))
        self._saida_pend = b""                   # bytes de uma linha ainda incompleta (o stdout chega em blocos)
        self._fim_tratado = False
        self.proc = QProcess(self)
        env = QProcessEnvironment.systemEnvironment()
        env.insert("PYTHONIOENCODING", "utf-8")
        env.insert("PYTHONPATH", SRC + os.pathsep + env.value("PYTHONPATH", ""))
        self.proc.setProcessEnvironment(env)
        self.proc.setWorkingDirectory(PASTA)
        self.proc.setProcessChannelMode(QProcess.MergedChannels)
        self.proc.readyReadStandardOutput.connect(self._le_saida)
        self.proc.finished.connect(self._fim)
        self.proc.errorOccurred.connect(self._erro_proc)
        self.proc.start(python_console(), args)
        self._atualiza()

    def _liga_btn_atu(self, on: bool):
        b = getattr(self, "btn_atu", None)
        if b is not None:
            try:
                b.setEnabled(bool(on))
            except RuntimeError:                     # a aba Benefícios foi redesenhada e o botão antigo já não existe
                self.btn_atu = None

    def _erro_proc(self, erro):
        """O processo não iniciou (python não encontrado, sem permissão…): sem isso o finished nunca chega e os botões ficam travados."""
        if erro == QProcess.FailedToStart:
            self._log(f"  ! não foi possível iniciar a tarefa ({python_console()}): {self.proc.errorString() if self.proc else ''}")
            self._fim(-1)

    def _le_saida(self, final=False):
        """Lê o stdout em blocos e só trata linhas completas (até o fim de linha); o resto fica para o próximo bloco."""
        if self.proc is not None:
            self._saida_pend = getattr(self, "_saida_pend", b"") + bytes(self.proc.readAllStandardOutput())
        bruto = getattr(self, "_saida_pend", b"")
        if final:
            completas, self._saida_pend = bruto, b""
        else:
            corte = bruto.rfind(b"\n")
            if corte < 0:
                return
            completas, self._saida_pend = bruto[:corte + 1], bruto[corte + 1:]
        dados = completas.decode("utf-8", errors="replace")
        for linha in dados.splitlines():
            if linha.startswith("## "):
                _, pct, texto = (linha.rstrip() + "  ").split(" ", 2)
                try:
                    self.barra.setValue(int(float(pct)))
                except ValueError:
                    pass
                (self.status_exp if self.job in ("exportar", "pendencias") else self.status).setText(texto.strip())
                self._log(texto.strip())
            elif linha.strip():
                self.buffer.append(linha)
                self._log(linha)

    def _fim(self, rc, _status=None):
        if getattr(self, "_fim_tratado", False):     # FailedToStart + finished: trata uma vez só
            return
        self._fim_tratado = True
        self._le_saida(final=True)
        job = self.job
        if self.proc is not None:
            try:
                self.proc.readyReadStandardOutput.disconnect(); self.proc.finished.disconnect(); self.proc.errorOccurred.disconnect()
            except (RuntimeError, TypeError):
                pass
            self.proc.deleteLater()                  # o QProcess é filho da janela: sem isso, um objeto a mais por tarefa
        self.proc = None
        self.btn_processar.setEnabled(True); self.btn_exportar.setEnabled(True)
        self._liga_btn_atu(getattr(self, "_atu_pend", False) and self._processado_atual())
        try:
            self._fim_job(job, rc)
        finally:
            if job != "importar" and self.fila_imp and not self._ocupado():
                self._importa_proximo()              # importações que chegaram durante a tarefa (mesmo se o tratamento acima falhar)

    def _fim_job(self, job, rc):
        if job == "resultado":
            self._rc_fim_gerar(rc)
        elif job == "importar":
            self.doc_importando = None
            self.status.setText("Importado." if rc == 0 else "A importação falhou — veja o log.")
            self.barra.setValue(0 if rc else 100)
            self._atualiza()
            if self.fila_imp:
                if rc != 0:
                    self._log("  ! a importação acima falhou; seguindo com a fila ('Importar pendentes' tenta de novo).")
                self._importa_proximo()
            elif rc != 0:
                QMessageBox.critical(self, "Importar", "\n".join(self.buffer[-3:]) or "A importação falhou.")
        elif job == "efd":
            self.status.setText("EFD-Contribuições importada." if rc == 0 else "A leitura da EFD falhou — veja o log.")
            self.barra.setValue(100 if rc == 0 else 0)
            (QMessageBox.information if rc == 0 else QMessageBox.critical)(self, "EFD-Contribuições", "\n".join(self.buffer[-3:])
                                                                            or ("Importada." if rc == 0 else "A leitura falhou."))
            self._rc_proj = None
            if rc == 0:
                self._marca_complemento("efd")
            self._le_ufs_informadas(); self._atualiza_m2()
        elif job == "processar":
            if rc == 0:
                self.proj["processado"] = dict(em=_agora(), assinatura=self._assin_proc)
                self.proj.pop("triagem", None); self.triagem = None      # a avaliação prévia foi absorvida pelo resultado
                self._salva(); self._le_resumo()
                self.status.setText("Processado.")
                self._atualiza()
                self.abas.setCurrentIndex(2)
            else:
                self.status.setText("O processamento parou — veja o log.")
                self._le_resumo(); self._mostrado = None; self._atualiza()     # a versão anterior pode ter sido apagada antes de gerar a nova
                QMessageBox.critical(self, "Processar", "O processamento não terminou. Veja o motivo no log.\n\n" + "\n".join(self.buffer[-3:]))
        elif job == "triagem":
            if rc == 0:
                self.proj["triagem"] = dict(em=_agora(), assinatura=self._assin_proc)
                self._salva(); self._le_triagem()
                pend = int((self.triagem or {}).get("pendentes", 0))
                self._mostrado = None
                if pend == 0:
                    self._log("Nenhum item para revisar – seguindo direto para o processamento completo.")
                    self._atualiza()
                    self._roda_processamento(self.proj.get("periodos") or None)
                    return
                self.status.setText(f"{fmt_int(pend)} item(ns) para revisar — revise e clique em Processar de novo.")
                self._log(f"{fmt_int(pend)} item(ns) com enquadramento a revisar ({fmt_rs((self.triagem or {}).get('faturamento_pendente', 0))}). "
                          "Revise na aba Benefícios e clique em Processar de novo para rodar o projeto todo.")
                self._atualiza()
                self.abas.setCurrentIndex(1)
            else:
                self.status.setText("A avaliação parou — veja o log.")
                QMessageBox.critical(self, "Processar", "A avaliação dos benefícios não terminou. Veja o motivo no log.\n\n" + "\n".join(self.buffer[-3:]))
        elif job == "revisar":
            if rc == 0:
                self.proj["processado"]["em"] = _agora()        # resultado mudou: o relatório exportado antes fica desatualizado
                self._salva(); self._le_resumo()
                self.status.setText("Análises atualizadas com as revisões.")
                self.barra.setValue(100)
                self._mostrado = None
                self._atualiza()
            else:
                self.status.setText("A atualização parou — veja o log.")
                self._mostrado = None
                self._atualiza()
                QMessageBox.critical(self, "Atualizar análises", "\n".join(self.buffer[-3:]) or "A atualização falhou.")
        elif job == "pendencias":
            arq = getattr(self, "_destino_pend", "")
            if rc == 0 and os.path.exists(arq):
                self.status_exp.setText(f"Pendências: {os.path.basename(arq)}")
                if QMessageBox.question(self, "Pendências", f"Pendências gravadas em:\n{arq}\n\nAbrir agora?") == QMessageBox.Yes:
                    self._abrir(arq)
            else:
                self.status_exp.setText("A extração falhou — veja o log.")
                QMessageBox.critical(self, "Pendências", "\n".join(self.buffer[-3:]) or "A extração falhou.")
        elif job == "exportar":
            if rc == 0 and os.path.exists(self._destino):
                self.proj["ultimo_relatorio"] = self._destino
                self.proj["exportado_em"] = _agora()
                self._salva(); self._atualiza()
                base_ = os.path.splitext(self._destino)[0]
                aprs = [x for x in (base_ + ".pptx", base_ + " (completa).pptx") if os.path.exists(x)] if self.ck_pptx.isChecked() else []
                extra = ("\n\nApresentação:\n" + "\n".join(aprs)) if aprs else ""
                self.status_exp.setText(f"Exportado: {os.path.basename(self._destino)}")
                if QMessageBox.question(self, "Exportar", f"Relatório gravado:\n{self._destino}{extra}\n\nAbrir agora?") == QMessageBox.Yes:
                    self._abrir(self._destino)
                    for a in aprs:                    # cada apresentação gerada (resumida e/ou completa)
                        self._abrir(a)
            else:
                self.status_exp.setText("A exportação falhou — veja o log.")
                QMessageBox.critical(self, "Exportar", "\n".join(self.buffer[-3:]) or "A exportação falhou.")

    # ---------------- abas de resultado
    def _faixa_estado(self, lay) -> bool:
        if not self.proj or not self.resumo:
            a = QLabel("Ainda não há resultado: importe os documentos e clique em Processar."); a.setObjectName("aviso")
            lay.addWidget(a)
            return False
        if not self._processado_atual():
            a = QLabel("⚠ O resultado abaixo é de um processamento anterior: documentos, colunas, meses, política ou parâmetros mudaram. "
                       "Processe de novo."); a.setObjectName("aviso"); a.setWordWrap(True)
            lay.addWidget(a)
        return True

    def _area(self, scroll: QScrollArea) -> QVBoxLayout:
        w = QWidget(); w.setMinimumWidth(10); lay = QVBoxLayout(w); lay.setContentsMargins(20, 16, 20, 16); lay.setSpacing(14)
        scroll.setWidget(w)
        return lay

    def _fonte_beneficios(self) -> str:
        """'triagem' (etapa 1, avaliação para revisar) quando é mais nova que o resultado completo; senão 'resultado'."""
        if self._triagem_atual():
            pr = (self.proj or {}).get("processado") or {}
            if not self._processado_atual() or self.proj["triagem"]["em"] >= pr.get("em", ""):
                return "triagem"
        return "resultado"

    def _db_beneficios(self) -> str:
        return os.path.join(pasta_projeto(self.proj), "triagem.db" if self._fonte_ben == "triagem" else "simulador.db")

    def _mostra_beneficios(self):
        lay = self._area(self.aba_ben)
        self.tab_rev = None                         # a tabela anterior é destruída junto com a área
        self._fonte_ben =self._fonte_beneficios() if self.proj else "resultado"
        if self._fonte_ben == "triagem":
            T = self.triagem
            per = T.get("periodos_selecionados") or []
            a = QLabel(f"Etapa 1 de 2 – benefícios avaliados em {data_iso_br(T['gerado_em'])} "
                       f"({', '.join(mes_txt(p) for p in per) if per else 'todos os meses'}). Revise os itens abaixo e clique em "
                       "Processar para rodar o projeto todo: as revisões são aplicadas no processamento.")
            a.setObjectName("info"); a.setWordWrap(True); lay.addWidget(a)
            B = T["beneficios"]; politica = T.get("politica", "")
        else:
            if not self._faixa_estado(lay):
                lay.addStretch(1); return
            B = self.resumo["beneficios"]; politica = self.resumo.get("politica", "")
        k = B["kpis"]
        linha = QHBoxLayout()
        linha.addWidget(kpi("Itens analisados", fmt_int(B["itens"]), f"faturamento {fmt_rs(B['faturamento'])}"))
        for chave, rot, alerta in (("oportunidades", "Oportunidades", False), ("riscos", "Riscos", True),
                                   ("inconsistencias", "Inconsistências", True), ("pendencias", "Pendências", True)):
            linha.addWidget(kpi(rot, fmt_int(k[chave]["itens"]), f"{fmt_rs(k[chave]['faturamento'])} de faturamento",
                                alerta=alerta and k[chave]["itens"] > 0))
        lay.addLayout(linha)
        f, l = secao("Situação dos itens", "Enquadramento do cClassTrib nos Anexos da LC 214/2025. Política usada: "
                     + POLITICAS.get(politica, ""))
        l.addWidget(tabela([("Situação", 460), ("Itens", 100), ("Faturamento", 180), ("% do faturamento", 140)],
                           [[s["descricao_situacao"], fmt_int(s["itens"]), fmt_rs(s["faturamento"]), fmt_pct(s["pct"])] for s in B["situacoes"]],
                           direita={1, 2, 3}))
        lay.addWidget(f)
        rev = self._revisoes()
        self._pend = {r["item"]: r for r in rev if not r.get("aplicado_em")}
        pend = self._pend
        self._rev_todos = self._itens_a_revisar()
        if self._rev_todos is None:                       # resultado sem a tabela de benefícios: usa os destaques do resumo
            vazio = dict(situacao="", descricao_situacao="", mensagem="", cclasstrib_final="", cclasstrib_sistema="", cclasstrib_regra="")
            self._rev_todos = [{**vazio, **x} for x in B["destaques"]]
        self._excl = self._excluidos()
        excl_ativos = {e["item"] for e in self._excl if int(e.get("ativo") or 0) == 1}
        self._excl_pend = [e for e in self._excl if not e.get("aplicado_em")]
        self._rev_todos = [x for x in self._rev_todos if x["item"] not in excl_ativos]
        self._rev_por_item = {x["item"]: x for x in self._rev_todos}
        self._rev_marcados = {i for i in getattr(self, "_rev_marcados", set()) if i in self._rev_por_item}
        f, l = secao("Itens para revisar", f"{fmt_int(len(self._rev_todos))} itens fora de 'OK', do maior faturamento para o menor. Marque um ou "
                     "mais itens (ou selecione as linhas com Shift/Ctrl) e aprove aqui mesmo. Dois cliques abrem o detalhe do item.")
        # filtros
        fl = QHBoxLayout()
        sit_ant, busca_ant = getattr(self, "_filtro_rev", ("", ""))
        self.cb_sit_rev = QComboBox()
        self.cb_sit_rev.addItem(f"Todas as situações ({fmt_int(len(self._rev_todos))})", "")
        cont = {}
        for x in self._rev_todos:
            cont.setdefault(x["situacao"], [x["descricao_situacao"], 0])[1] += 1
        for s_, (rot, n) in sorted(cont.items(), key=lambda kv: -kv[1][1]):
            self.cb_sit_rev.addItem(f"{rot} ({fmt_int(n)})", s_)
        self.cb_sit_rev.setCurrentIndex(max(0, self.cb_sit_rev.findData(sit_ant)))
        self.ed_busca_rev = QLineEdit(busca_ant); self.ed_busca_rev.setPlaceholderText("Buscar por código, descrição, NCM ou condição…")
        self.ck_so_pend = QCheckBox("Esconder os já revisados"); self.ck_so_pend.setChecked(getattr(self, "_esconde_rev", True))
        marcar = segmento([("Marcar visíveis", "", lambda: self._marca_visiveis(True), "Marcar todos os itens visíveis na lista", False),
                           ("Desmarcar", "", lambda: self._marca_visiveis(False), "Desmarcar todos os itens visíveis", False)])
        fl.setSpacing(8)
        fl.addWidget(self.cb_sit_rev, 2); fl.addWidget(self.ed_busca_rev, 3); fl.addWidget(self.ck_so_pend); fl.addSpacing(4); fl.addWidget(marcar)
        l.addLayout(fl)
        # ações em lote
        al = QHBoxLayout()
        self.lbl_marc = QLabel("")
        self.lbl_marc.setStyleSheet(f"color: {NAVY}; font-weight: 700;")
        self.ed_fund = QLineEdit(); self.ed_fund.setPlaceholderText("Fundamento (opcional, vale para os marcados)"); self.ed_fund.setMinimumWidth(260)
        b_ok = QPushButton(" Aprovar como está"); b_ok.setObjectName("primario"); b_ok.setIcon(icone("", "#FFFFFF"))
        b_ok.clicked.connect(lambda: self._aprovar("atual"))
        b_ok.setToolTip("Confirma o cClassTrib usado hoje na simulação: o item sai da lista de pendências")
        alternativas = segmento([("Usar o previsto p/ NCM", "", lambda: self._aprovar("sistema"),
                                  "Usa o cClassTrib previsto para a NCM nos Anexos", False),
                                 ("Alíquota padrão", "", lambda: self._aprovar("padrao"),
                                  "cClassTrib 000001 – tributação integral (ex.: a condição do Anexo não é atendida)", False)])
        self.cb_outro = QComboBox()
        g = self._grupos()
        for ct in g:
            self.cb_outro.addItem(rotulo_cclasstrib(ct, g), ct)
        b_outro = segmento([("Aplicar", "", lambda: self._aprovar("outro"), "Aplica aos marcados o cClassTrib escolhido na lista", False)])
        b_exc = segmento([("Excluir da simulação", "", self._excluir_marcados,
                           "Tira os itens marcados da simulação (linhas indevidas, ex.: 'ISENTO'). Não apaga o banco: dá para restaurar.", True)])
        # faixa de ações em lote, em duas linhas (nada fica cortado em telas menores):
        #   1) quais itens estão marcados + fundamento   2) como aprovar (e excluir, separado à direita)
        lote = QFrame(); lote.setObjectName("faixa"); fl2 = QVBoxLayout(lote); fl2.setContentsMargins(12, 10, 12, 10); fl2.setSpacing(8)
        self.lbl_marc.setMinimumWidth(170)
        al.setSpacing(8)
        al.addWidget(self.lbl_marc); al.addWidget(self.ed_fund, 1)
        al.addSpacing(8); al.addWidget(b_exc)            # ação destrutiva separada das aprovações
        fl2.addLayout(al)
        al2 = QHBoxLayout(); al2.setSpacing(8)
        rot = QLabel("Aprovar:"); rot.setObjectName("rotulo_faixa"); al2.addWidget(rot)
        al2.addWidget(b_ok); al2.addWidget(alternativas)
        al2.addSpacing(4); al2.addWidget(divisor()); al2.addSpacing(4)
        ou = QLabel("ou outro cClassTrib:"); ou.setObjectName("subtitulo"); al2.addWidget(ou)
        self.cb_outro.setMinimumWidth(180); al2.addWidget(self.cb_outro, 1)
        al2.addWidget(b_outro)
        fl2.addLayout(al2)
        l.addWidget(lote)
        # pendentes / atualizar
        barra = QHBoxLayout()
        self.ck_auto = QCheckBox("Atualizar as análises logo depois de aprovar"); self.ck_auto.setChecked(getattr(self, "_auto_rev", True))
        self.ck_auto.toggled.connect(lambda v: setattr(self, "_auto_rev", v))
        n_pend = len(pend) + len(self._excl_pend)
        partes = ([f"{len(pend)} revisão(ões)"] if pend else []) + ([f"{len(self._excl_pend)} exclusão(ões)"] if self._excl_pend else [])
        self.lbl_pend = QLabel(" e ".join(partes) + " ainda não aplicada(s)" if n_pend else "Nenhuma revisão pendente")
        self.lbl_pend.setStyleSheet(f"color: {AMBAR if n_pend else TEXTO2}; font-weight: {700 if n_pend else 400};")
        b_cod = segmento([("Revisar outro item (código)", "", lambda: self.revisar_item(pedir_codigo=True),
                           "Abre a revisão de um item pelo código, mesmo que ele não esteja na lista", False)])
        b_atu = QPushButton(" Atualizar análises"); b_atu.setObjectName("primario"); b_atu.setIcon(icone("", "#FFFFFF"))
        b_atu.setToolTip("Reprocessa as análises com as revisões e exclusões ainda não aplicadas")
        b_atu.clicked.connect(self.atualizar_revisoes)
        b_atu.setEnabled(bool(n_pend) and self._processado_atual() and not self._ocupado())
        self.btn_atu, self._atu_pend = b_atu, bool(n_pend)     # _inicia/_fim desligam e religam enquanto há tarefa rodando
        if self._fonte_ben == "triagem":            # etapa 1: as revisões entram no Processar (não há resultado a atualizar)
            self.ck_auto.setVisible(False); b_atu.setVisible(False)
            if n_pend:
                self.lbl_pend.setText(" e ".join(partes) + " – aplicadas ao clicar em Processar")
        barra.setSpacing(8)
        barra.addWidget(self.ck_auto); barra.addSpacing(4); barra.addWidget(b_cod); barra.addStretch(1); barra.addWidget(self.lbl_pend); barra.addWidget(b_atu)
        l.addLayout(barra)
        # tabela
        self.tab_rev = QTableWidget(0, 10)
        self.tab_rev.setHorizontalHeaderLabels(["", "Item", "Descrição", "NCM", "Faturamento", "Situação", "Simulado hoje", "Previsto p/ NCM",
                                                "Revisão", "O que revisar"])
        self.tab_rev.verticalHeader().setVisible(False)
        self.tab_rev.setAlternatingRowColors(True)
        self.tab_rev.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tab_rev.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tab_rev.setEditTriggers(QAbstractItemView.NoEditTriggers)
        for j, wd in enumerate((34, 80, 240, 85, 120, 230, 170, 170, 120)):
            self.tab_rev.setColumnWidth(j, wd)
        self.tab_rev.horizontalHeader().setStretchLastSection(True)
        self.tab_rev.setMinimumHeight(460)
        self.tab_rev.itemChanged.connect(self._marcou_rev)
        self.tab_rev.itemSelectionChanged.connect(self._conta_marcados)
        self.tab_rev.cellDoubleClicked.connect(lambda r, c: c > 0 and self.revisar_item(self.tab_rev.item(r, 1).text()))
        l.addWidget(self.tab_rev)
        self.cb_sit_rev.currentIndexChanged.connect(self._preenche_rev)
        self.ed_busca_rev.textChanged.connect(self._preenche_rev)
        self.ck_so_pend.toggled.connect(self._preenche_rev)
        self._preenche_rev()
        lay.addWidget(f)
        if rev:
            g = self._grupos()
            f, l = secao("Itens revisados", "Revisões salvas neste projeto. Valem também nos próximos processamentos. "
                         "Dois cliques para alterar ou desfazer.")
            linhas, cores = [], []
            for r in rev:
                if not r.get("cclasstrib"):
                    est = "desfeita – clique em Atualizar"
                elif r.get("aplicado_em"):
                    est = f"aplicada em {data_iso_br(r['aplicado_em'])}"
                else:
                    est = "pendente – clique em Atualizar"
                linhas.append([r["item"], r.get("descricao") or "", r.get("ncm") or "", fmt_rs(float(r.get("faturamento") or 0)),
                               rotulo_cclasstrib(r.get("cclasstrib_anterior") or "", g), rotulo_cclasstrib(r.get("cclasstrib") or "", g),
                               r.get("observacao") or "", est])
            t = tabela([("Item", 80), ("Descrição", 230), ("NCM", 90), ("Faturamento", 120), ("Antes", 190), ("Revisado", 190),
                        ("Fundamento", 220), ("Situação", 200)], linhas, direita={3}, altura_max=360)
            for i, r in enumerate(rev):
                if not r.get("aplicado_em"):
                    t.item(i, 7).setForeground(QBrush(QColor(AMBAR)))
            t.cellDoubleClicked.connect(lambda i, _c: self.revisar_item(rev[i]["item"]))
            l.addWidget(t)
            lay.addWidget(f)
        if self._excl:
            f, l = secao("Itens excluídos da simulação", "As vendas destes itens não entram em benefícios, custo, projeção nem relatórios. "
                         "Os dados continuam no banco: dê dois cliques para restaurar.")
            ex = self._excl
            linhas = []
            for e in ex:
                if int(e.get("ativo") or 0) != 1:
                    est = "restaurado – clique em Processar"
                elif e.get("aplicado_em"):
                    est = f"excluído em {data_iso_br(e['aplicado_em'])}"
                else:
                    est = "pendente – " + ("clique em Processar" if self._fonte_ben == "triagem" else "clique em Atualizar")
                linhas.append([e["item"], e.get("descricao") or "", e.get("ncm") or "", fmt_rs(float(e.get("faturamento") or 0)),
                               e.get("motivo") or "", est])
            t = tabela([("Item", 110), ("Descrição", 260), ("NCM", 90), ("Faturamento", 120), ("Motivo", 260), ("Situação", 220)],
                       linhas, direita={3}, altura_max=300)
            for i, e in enumerate(ex):
                if not e.get("aplicado_em"):
                    t.item(i, 5).setForeground(QBrush(QColor(AMBAR)))
            t.cellDoubleClicked.connect(lambda i, _c: self._restaurar(ex[i]))
            l.addWidget(t)
            lay.addWidget(f)
        lay.addStretch(1)

    def _excluidos(self) -> list[dict]:
        if not self.proj:
            return []
        try:
            from simulador import documentos
            return documentos.itens_excluidos(pasta_projeto(self.proj)).fillna("").to_dict("records")
        except Exception:  # noqa: BLE001
            return []

    def _excluir_marcados(self):
        if not self.proj:
            return
        alvo = self._alvo_rev()
        if not alvo:
            QMessageBox.information(self, "Excluir da simulação", "Marque um ou mais itens (caixa à esquerda) ou selecione as linhas na lista.")
            return
        xs = [self._rev_por_item[i] for i in alvo if i in self._rev_por_item]
        fat = sum(float(x["faturamento"] or 0) for x in xs)
        nomes = "\n".join(f"• {x['item']} – {x['descricao']}" for x in xs[:8]) + (f"\n… e mais {len(xs) - 8}" if len(xs) > 8 else "")
        if QMessageBox.question(self, "Excluir da simulação",
                                f"Tirar {len(xs)} item(ns) da simulação ({fmt_rs(fat)} de faturamento)?\n\n{nomes}\n\n"
                                "As vendas deles deixam de entrar em benefícios, custo, projeção e relatórios. Os dados continuam no banco "
                                "e podem ser restaurados.") != QMessageBox.Yes:
            return
        from simulador import documentos
        try:
            documentos.excluir_itens(pasta_projeto(self.proj), xs, self.ed_fund.text().strip())
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "Excluir da simulação", f"Não foi possível gravar (o banco pode estar em uso por um processamento):\n{e}")
            return
        self._log(f"{len(xs)} item(ns) excluído(s) da simulação: " + ", ".join(x["item"] for x in xs[:10]) + (" …" if len(xs) > 10 else ""))
        self._rev_marcados = set()
        if self.ck_auto.isChecked() and self._fonte_ben != "triagem" and self._processado_atual() and not self._ocupado():
            self.atualizar_revisoes()
        self._mostra_beneficios()

    def _restaurar(self, e: dict):
        if int(e.get("ativo") or 0) != 1:
            return
        if self._ocupado():
            QMessageBox.information(self, "Restaurar item", "Aguarde a tarefa em andamento terminar.")
            return
        if QMessageBox.question(self, "Restaurar item", f"Voltar o item {e['item']} – {e.get('descricao') or ''} para a simulação?") != QMessageBox.Yes:
            return
        from simulador import documentos
        try:
            documentos.restaurar_itens(pasta_projeto(self.proj), [e["item"]])
        except Exception as ex:  # noqa: BLE001
            QMessageBox.warning(self, "Restaurar item", f"Não foi possível gravar (o banco pode estar em uso por um processamento):\n{ex}")
            return
        self._log(f"Item {e['item']} restaurado" + (" (aplicado no próximo Processar)." if e.get("aplicado_em") else "."))
        self._mostra_beneficios()

    # ---------------- revisão de itens (aba Benefícios)
    def _grupos(self):
        if getattr(self, "_cache_grupos", None) is None:
            self._cache_grupos = grupos_cclasstrib(pasta_projeto(self.proj) if self.proj else None)
        return self._cache_grupos

    def _revisoes(self) -> list[dict]:
        if not self.proj:
            return []
        try:
            from simulador import documentos
            return documentos.revisoes(pasta_projeto(self.proj)).fillna("").to_dict("records")
        except Exception:  # noqa: BLE001
            return []

    def _beneficio_item(self, item: str) -> dict | None:
        """Linha do item na tabela de benefícios do último processamento (simulador.db, só leitura)."""
        import sqlite3
        from pathlib import Path
        db = Path(self._db_beneficios())
        if not db.exists():
            return None
        con = sqlite3.connect(f"{db.as_uri()}?mode=ro", uri=True)
        try:
            con.row_factory = sqlite3.Row
            r = con.execute("SELECT * FROM beneficios WHERE item = ?", (str(item),)).fetchone()
            return {k: ("" if r[k] is None else r[k]) for k in r.keys()} if r else None
        finally:
            con.close()

    def _itens_a_revisar(self) -> list[dict] | None:
        """Todos os itens fora de 'OK' do último processamento (simulador.db, só leitura), do maior faturamento para o menor."""
        import sqlite3
        from pathlib import Path
        from simulador.beneficios import SITUACOES_OK
        db = Path(self._db_beneficios())
        if not db.exists():
            return None
        try:
            con = sqlite3.connect(f"{db.as_uri()}?mode=ro", uri=True)
        except sqlite3.Error:
            return None
        try:
            con.row_factory = sqlite3.Row
            ok = [s for s in SITUACOES_OK if s != "REVISADO"]   # revisados continuam na lista (para rever ou desfazer)
            rows = con.execute(f"""SELECT item, descricao, ncm, faturamento, situacao, descricao_situacao, mensagem, cclasstrib_final,
                                          cclasstrib_sistema, cclasstrib_regra, cclasstrib_informado FROM beneficios
                                   WHERE situacao NOT IN ({','.join('?' * len(ok))}) ORDER BY faturamento DESC""", ok).fetchall()
            return [{k: ("" if r[k] is None else r[k]) for k in r.keys()} for r in rows]
        except sqlite3.Error:
            return None
        finally:
            con.close()

    LIMITE_LISTA = 3000

    def _preenche_rev(self, *_):
        sit = self.cb_sit_rev.currentData() or ""
        q = self.ed_busca_rev.text().strip().lower()
        esconde = self.ck_so_pend.isChecked()
        self._filtro_rev = (sit, self.ed_busca_rev.text()); self._esconde_rev = esconde
        vis = [x for x in self._rev_todos
               if (not sit or x["situacao"] == sit)
               and (not esconde or (x["situacao"] != "REVISADO" and x["item"] not in self._pend))
               and (not q or q in f"{x['item']} {x['descricao']} {x['ncm']} {x['mensagem']}".lower())]
        self._rev_vis_total = len(vis)
        vis = vis[:self.LIMITE_LISTA]
        g = self._grupos()
        t = self.tab_rev
        t.blockSignals(True)
        t.setUpdatesEnabled(False)
        t.clearContents(); t.setRowCount(len(vis))
        for i, x in enumerate(vis):
            ck = QTableWidgetItem(); ck.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            ck.setCheckState(Qt.Checked if x["item"] in self._rev_marcados else Qt.Unchecked)
            ck.setData(Qt.UserRole, x["item"])
            t.setItem(i, 0, ck)
            p = self._pend.get(x["item"])
            if p:
                rv, cor = f"pendente: {p['cclasstrib'] or 'desfeita'}", AMBAR
            elif x["situacao"] == "REVISADO":
                rv, cor = "aplicada", VERDE
            else:
                rv, cor = "", None
            sistema = x.get("cclasstrib_sistema") or x.get("cclasstrib_regra") or "000001"
            valores = [x["item"], x["descricao"], x["ncm"], fmt_rs(float(x["faturamento"] or 0)), x["descricao_situacao"],
                       rotulo_cclasstrib(x["cclasstrib_final"], g), rotulo_cclasstrib(sistema, g), rv, x["mensagem"]]
            for j, v in enumerate(valores, start=1):
                t.setItem(i, j, item_tab(v, Qt.AlignRight if j == 4 else Qt.AlignLeft, cor=cor if j == 8 else None))
        t.setUpdatesEnabled(True)
        t.blockSignals(False)
        self._conta_marcados()

    def _marcou_rev(self, it: QTableWidgetItem):
        if it.column() != 0:
            return
        item = it.data(Qt.UserRole)
        if it.checkState() == Qt.Checked:
            self._rev_marcados.add(item)
        else:
            self._rev_marcados.discard(item)
        self._conta_marcados()

    def _marca_visiveis(self, v: bool):
        t = self.tab_rev
        t.blockSignals(True)
        for i in range(t.rowCount()):
            it = t.item(i, 0)
            it.setCheckState(Qt.Checked if v else Qt.Unchecked)
            (self._rev_marcados.add if v else self._rev_marcados.discard)(it.data(Qt.UserRole))
        t.blockSignals(False)
        self._conta_marcados()

    def _alvo_rev(self) -> list[str]:
        """Itens marcados; sem marcação, as linhas selecionadas."""
        if self._rev_marcados:
            return [x["item"] for x in self._rev_todos if x["item"] in self._rev_marcados]
        return [self.tab_rev.item(ix.row(), 1).text() for ix in self.tab_rev.selectionModel().selectedRows()]

    def _conta_marcados(self):
        if not hasattr(self, "lbl_marc"):
            return
        alvo = self._alvo_rev()
        fat = sum(float(self._rev_por_item[i]["faturamento"] or 0) for i in alvo if i in self._rev_por_item)
        origem = "marcado(s)" if self._rev_marcados else "selecionado(s)"
        extra = (f"  ·  mostrando {fmt_int(self.LIMITE_LISTA)} de {fmt_int(self._rev_vis_total)} (use o filtro)"
                 if getattr(self, "_rev_vis_total", 0) > self.LIMITE_LISTA else "")
        self.lbl_marc.setText(f"{len(alvo)} {origem} · {fmt_rs(fat)}{extra}" if alvo else f"Nenhum item marcado{extra}")

    def _aprovar(self, modo: str):
        if not self.proj:
            return
        alvo = self._alvo_rev()
        if not alvo:
            QMessageBox.information(self, "Aprovar", "Marque um ou mais itens (caixa à esquerda) ou selecione as linhas na lista.")
            return
        fund = self.ed_fund.text().strip()
        revs = []
        for i in alvo:
            x = self._rev_por_item[i]
            sistema = x.get("cclasstrib_sistema") or x.get("cclasstrib_regra") or "000001"
            ct = {"atual": x["cclasstrib_final"], "sistema": sistema, "padrao": "000001", "outro": self.cb_outro.currentData()}[modo] or "000001"
            ant = (self._pend.get(i) or {}).get("cclasstrib_anterior") or x["cclasstrib_final"]
            revs.append(dict(item=i, cclasstrib=ct, observacao=fund or {"atual": "aprovado como está", "sistema": "previsto para a NCM",
                                                                      "padrao": "alíquota padrão", "outro": f"cClassTrib {ct}"}[modo],
                             descricao=x["descricao"], ncm=x["ncm"], faturamento=x["faturamento"], cclasstrib_anterior=ant,
                             situacao_anterior=x["descricao_situacao"]))
        if len(revs) > 1:
            acao = {"atual": "Aprovar como está", "sistema": "Usar o cClassTrib previsto para a NCM", "padrao": "Usar a alíquota padrão (000001)",
                    "outro": f"Usar o cClassTrib {rotulo_cclasstrib(self.cb_outro.currentData(), self._grupos())}"}[modo]
            fat = sum(float(r["faturamento"] or 0) for r in revs)
            if QMessageBox.question(self, "Aprovar", f"{acao} em {len(revs)} itens ({fmt_rs(fat)} de faturamento)?") != QMessageBox.Yes:
                return
        from simulador import documentos, oficial
        sem_lastro = [(r, oficial.ncm_admite(r["ncm"], r["cclasstrib"])[1]) for r in revs if oficial.ncm_admite(r["ncm"], r["cclasstrib"])[0] is False]
        if sem_lastro:
            lista = "\n".join(f"• {r['item']} {str(r['descricao'])[:30]} – {m.split(' (LC')[0]}" for r, m in sem_lastro[:8])
            mb = QMessageBox(QMessageBox.Warning, "Aprovar",
                             f"{len(sem_lastro)} de {len(revs)} item(ns) ficariam com cClassTrib sem previsão na tabela oficial da Receita "
                             f"para a NCM:\n\n{lista}" + ("\n…" if len(sem_lastro) > 8 else "") + "\n\nO que fazer?", parent=self)
            b_ok = mb.addButton("Gravar só os com lastro", QMessageBox.AcceptRole)
            b_todos = mb.addButton("Gravar todos", QMessageBox.DestructiveRole)
            mb.addButton("Cancelar", QMessageBox.RejectRole)
            mb.exec()
            if mb.clickedButton() is b_ok:
                fora = {r["item"] for r, _ in sem_lastro}
                revs = [r for r in revs if r["item"] not in fora]
                if not revs:
                    return
            elif mb.clickedButton() is not b_todos:
                return
        try:
            documentos.gravar_revisoes(pasta_projeto(self.proj), revs)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "Aprovar", f"Não foi possível gravar (o banco pode estar em uso por um processamento):\n{e}")
            return
        self._log(f"{len(revs)} item(ns) aprovado(s): " + ", ".join(f"{r['item']}→{r['cclasstrib']}" for r in revs[:10]) + (" …" if len(revs) > 10 else ""))
        self._rev_marcados = set()
        if self.ck_auto.isChecked() and self._fonte_ben != "triagem" and self._processado_atual() and not self._ocupado():
            self.atualizar_revisoes()
        self._mostra_beneficios()

    def revisar_item(self, item: str | None = None, pedir_codigo: bool = False):
        if not self.proj or not (self.resumo or self.triagem):
            return
        if item is None and not pedir_codigo:
            sel = self.tab_rev.selectionModel().selectedRows() if getattr(self, "tab_rev", None) else []
            if not sel:
                QMessageBox.information(self, "Revisar item", "Selecione um item na lista (ou dê dois cliques nele).")
                return
            item = self.tab_rev.item(sel[0].row(), 1).text()
        if item is None:
            item, ok = QInputDialog.getText(self, "Revisar item", "Código do item:")
            item = (item or "").strip()
            if not ok or not item:
                return
        try:
            linha = self._beneficio_item(item)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "Revisar item", f"Não foi possível ler o resultado do projeto:\n{e}")
            return
        if not linha:
            QMessageBox.information(self, "Revisar item", f"O item {item} não está no resultado processado deste projeto.")
            return
        atual = next((r for r in self._revisoes() if r["item"] == str(item)), None)
        dlg = RevisaoItem(self, linha, atual, self._grupos())
        if dlg.exec() != QDialog.Accepted:
            return
        from simulador import documentos
        try:
            if dlg.acao == "desfazer":
                documentos.desfazer_revisao(pasta_projeto(self.proj), item)
                self._log(f"Revisão do item {item} desfeita (aplique com 'Atualizar análises').")
            else:
                anterior = (atual or {}).get("cclasstrib_anterior") or linha.get("cclasstrib_final") or ""
                sit_ant = (atual or {}).get("situacao_anterior") or linha.get("descricao_situacao") or ""
                documentos.gravar_revisao(pasta_projeto(self.proj), item, dlg.cclasstrib(), dlg.observacao(), linha.get("descricao") or "",
                                          linha.get("ncm") or "", float(linha.get("faturamento") or 0), anterior, sit_ant)
                self._log(f"Item {item}: revisado para cClassTrib {dlg.cclasstrib()} (aplique com 'Atualizar análises').")
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, "Revisar item", f"Não foi possível gravar a revisão (o banco pode estar em uso por um processamento):\n{e}")
            return
        self._mostra_beneficios()

    def atualizar_revisoes(self):
        if not self.proj or self._ocupado():
            return
        if not self._processado_atual():
            QMessageBox.information(self, "Atualizar análises", "O resultado está desatualizado (documentos, meses, política ou parâmetros mudaram). "
                                    "Clique em Processar: as revisões salvas são aplicadas no processamento.")
            return
        self._log("Aplicando as revisões de itens…")
        self._inicia("revisar", ["-m", "simulador.tarefas", "revisar", pasta_projeto(self.proj)])

    def _mostra_resultado(self):
        lay = self._area(self.aba_res)
        if not self._faixa_estado(lay):
            lay.addStretch(1); return
        R = self.resumo
        anos = {a["ano"]: a for a in R["anos"]}
        a0, a1 = R["ano_base"], R["ano_final"]
        base_, fim = anos[a0], anos[a1]
        per = R.get("periodos_selecionados") or []
        info = QLabel(f"Meses de vendas simulados: {', '.join(mes_txt(p) for p in per) if per else 'todos os meses importados'}   ·   "
                      f"processado em {data_iso_br(R['gerado_em'])} ({fmt_num(R['segundos'], 1)} s)")
        info.setObjectName("subtitulo"); info.setWordWrap(True); lay.addWidget(info)
        linha = QHBoxLayout()
        var = fim["variacao_lucro_vs_base"]
        linha.addWidget(kpi(f"Lucro bruto {a1} x {a0}", fmt_rs(var),
                            f"{fmt_pct(var / base_['lucro_bruto'], sinal=True) if base_['lucro_bruto'] else '–'} sobre {a0}", alerta=var < 0))
        for ano in sorted({a0, 2027, a1} & set(anos)):
            linha.addWidget(kpi(f"Margem bruta {ano}", fmt_pct(anos[ano]["margem_bruta"]), f"carga c/ IS {fmt_pct(anos[ano]['carga_com_is'])}",
                                alerta=(anos[ano]["margem_bruta"] or 0) < 0))
        linha.addWidget(kpi(f"Preço p/ manter lucro {a1}", fmt_pct(fim["variacao_teorica_preco"], sinal=True), f"variação teórica vs {a0}"))
        lay.addLayout(linha)
        f, l = secao("Lucro bruto e margem por ano", "Barras: lucro bruto (preço ao consumidor constante). Linha dourada: margem bruta.")
        l.addWidget(GraficoAnos([(a["ano"], a["lucro_bruto"], a["margem_bruta"]) for a in R["anos"]]))
        lay.addWidget(f)
        f, l = secao("Projeção ano a ano")
        l.addWidget(tabela([("Ano", 60), ("Receita bruta", 150), ("Lucro bruto", 150), ("Margem", 90), ("Tributo a recolher", 150),
                            ("Imposto Seletivo", 140), ("Carga c/ IS", 100), (f"Lucro vs {a0}", 150), ("Preço p/ manter lucro", 150)],
                           [[a["ano"], fmt_rs(a["receita_bruta"]), fmt_rs(a["lucro_bruto"]), fmt_pct(a["margem_bruta"]), fmt_rs(a["tributo_recolher"]),
                             fmt_rs(a["imposto_seletivo"]), fmt_pct(a["carga_com_is"]), fmt_rs(a["variacao_lucro_vs_base"]),
                             fmt_pct(a["variacao_teorica_preco"], sinal=True)] for a in R["anos"]],
                           direita=set(range(1, 9))))
        lay.addWidget(f)
        for dim, titulo, rot in (("grupo", "Por grupo de cClassTrib", "Grupo"), ("uf", "Por UF", "UF"), ("categoria_is", "Imposto Seletivo", "Categoria")):
            linhas = R["dimensoes"].get(dim) or []
            if not linhas:
                continue
            f, l = secao(titulo, f"{a0} x {a1}. Tipo mercadológico e item a item no Excel.")
            l.addWidget(tabela([(rot, 260), (f"Receita bruta {a0}", 150), (f"Margem {a0}", 100), (f"Margem {a1}", 100), (f"Carga {a0}", 100),
                                (f"Carga {a1}", 100), (f"Lucro {a1} x {a0}", 150)],
                               [[x["chave"], fmt_rs(x["receita_bruta"]), fmt_pct(x["margem_base"]), fmt_pct(x["margem_final"]), fmt_pct(x["carga_base"]),
                                 fmt_pct(x["carga_final"]), fmt_rs(x["variacao"])] for x in linhas],
                               direita=set(range(1, 7)), cores=[x["variacao"] or 0 for x in linhas]))
            lay.addWidget(f)
        tot = sum(c["receita_bruta"] for c in R["custo"]) or 1
        f, l = secao("Cobertura de custo", "De onde veio o custo de cada venda: compra do mês ou a mais recente antes dela. Sem compra: fora da margem.")
        l.addWidget(tabela([("Origem do custo", 380), ("Linhas de venda", 140), ("Receita bruta", 160), ("% da receita", 110)],
                           [[c["status_custo"], fmt_int(c["linhas"]), fmt_rs(c["receita_bruta"]), fmt_pct(c["receita_bruta"] / tot)] for c in R["custo"]],
                           direita={1, 2, 3}))
        lay.addWidget(f)
        dre = R["dre"]
        f, l = secao("DRE, composição do CMV e apuração fiscal", "As linhas de conferência devem dar zero.")
        linhas, negrito = [], []
        for x in dre["linhas"]:
            pct = "%" in x["linha"]
            linhas.append([x["linha"]] + ["" if v is None else (fmt_pct(v) if pct else fmt_num(v)) for v in x["valores"]])
            negrito.append(all(v is None for v in x["valores"]) or x["linha"].startswith("(="))
        l.addWidget(tabela([("Linha", 340)] + [(str(a), 120) for a in dre["anos"]], linhas, direita=set(range(1, len(dre["anos"]) + 1)), negrito=negrito))
        lay.addWidget(f); lay.addStretch(1)

    # ---------------- módulos
    def _troca_modulo(self, i):
        self.pilha.setCurrentIndex(i)
        self.grp_mod.button(i).setChecked(True)
        self.cfg["modulo"] = i + 1; self._grava_cfg()
        if i == 1:
            self._atualiza_m2()
            if self.proj and self._rc_proj != self.proj["id"]:
                self._rc_carrega()

    def _modulo2(self):
        """Ambiente do módulo 2: cabeçalho e etapas próprios; usa o projeto e o processamento do módulo 1."""
        w = QWidget(); dl = QVBoxLayout(w); dl.setContentsMargins(0, 0, 0, 0); dl.setSpacing(0)
        cab = QFrame(); cab.setObjectName("cabecalho"); cl = QHBoxLayout(cab); cl.setContentsMargins(22, 14, 22, 12)
        tit = QVBoxLayout()
        self.lbl_cliente2 = QLabel("Nenhum projeto aberto"); self.lbl_cliente2.setObjectName("titulo"); self.lbl_cliente2.setMinimumWidth(10)
        self.lbl_sub2 = QLabel("Módulo 2 · Resultado completo – despesas e outras receitas da ECD até o lucro líquido")
        self.lbl_sub2.setObjectName("subtitulo"); self.lbl_sub2.setWordWrap(True)
        tit.addWidget(self.lbl_cliente2); tit.addWidget(self.lbl_sub2)
        cl.addLayout(tit, 1)
        cl.addSpacing(16)
        etapas, self.passos2 = monta_etapas(PASSOS_M2)
        destinos = ((lambda: self._troca_modulo(0)), self.balancete, (lambda: self.vista_rc.setCurrentIndex(1)),
                    (lambda: self.vista_rc.setCurrentIndex(3)))
        dicas = ("Ir ao módulo 1", "Importar ou trocar o balancete (ECD)", "Ir para as contas a revisar", "Ir para o Resultado e exportar")
        for lb, fn, dc in zip(self.passos2, destinos, dicas):
            lb.setCursor(Qt.PointingHandCursor); lb.setToolTip(dc)
            lb.mousePressEvent = lambda _e, f=fn: f()
        cl.addWidget(etapas, 0, Qt.AlignVCenter)
        dl.addWidget(cab)
        bt = QWidget(); bl = QHBoxLayout(bt); bl.setContentsMargins(14, 2, 14, 0)
        self.vista_rc = QTabBar(); self.vista_rc.setDrawBase(False); self.vista_rc.setExpanding(False)
        for i, n in enumerate(VISTAS_RC):
            self.vista_rc.addTab(f"{i + 1} · {n}")
        self.vista_rc.setTabToolTip(0, "Contas que o sistema (ou a sua revisão) já vinculou a um tratamento de IBS/CBS")
        self.vista_rc.setTabToolTip(1, "Contas com confiança abaixo da mínima: escolha o tratamento")
        self.vista_rc.setTabToolTip(2, "Contas marcadas como “a_identificar” (o cliente indica do que se trata) e de compensação. "
                                       "Saem na aba “Contas a identificar” do Excel do resultado completo")
        self.vista_rc.setTabToolTip(3, "DRE completa ano a ano: operação (módulo 1, sem alteração) + despesas e outras receitas da ECD")
        self.vista_rc.currentChanged.connect(self._rc_vista)
        bl.addWidget(self.vista_rc); bl.addStretch(1)
        dl.addWidget(bt)
        self.pilha_rc = QStackedWidget()
        self.aba_rc = self._aba_resultado_completo()
        self.pilha_rc.addWidget(self.aba_rc)
        pg = QWidget(); pl = QVBoxLayout(pg); pl.setContentsMargins(0, 0, 0, 0); pl.setSpacing(0)
        self.aba_rc_res = QScrollArea(); self.aba_rc_res.setWidgetResizable(True); pl.addWidget(self.aba_rc_res, 1)
        pl.addWidget(self._rc_barra_exportar())
        self.pilha_rc.addWidget(pg)
        dl.addWidget(self.pilha_rc, 1)
        self._rc_res_chave = None
        return w

    def _rc_barra_exportar(self):
        """Exportação do módulo 2 (na aba Resultado): Excel do resultado completo + apresentação consolidada resumida/completa."""
        f = QFrame(); f.setObjectName("cartao"); lay = QVBoxLayout(f); lay.setContentsMargins(18, 10, 18, 10)
        self.lbl_rc_exp = QLabel(""); self.lbl_rc_exp.setObjectName("subtitulo"); self.lbl_rc_exp.setWordWrap(True)
        self.lbl_rc_exp.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred); lay.addWidget(self.lbl_rc_exp)
        h = QHBoxLayout(); h.setSpacing(10)
        h.addWidget(QLabel("<b>Exportar</b>"))
        self.ck_rc_pptx = QCheckBox("Apresentação (PowerPoint)"); self.ck_rc_pptx.setChecked(True); h.addWidget(self.ck_rc_pptx)
        self.cb_rc_modelo = QComboBox(); self.cb_rc_modelo.addItems(["Resumida", "Completa", "Resumida e completa"])
        self.cb_rc_modelo.setToolTip("Resumida: anos-chave (ano-base, 2027 e regime pleno). Completa: acrescenta a DRE e o efeito por grupo em "
                                     "todos os anos, todos os tratamentos e a lista inteira de contas a identificar (arquivo “… (completa).pptx”)")
        self.ck_rc_pptx.toggled.connect(self.cb_rc_modelo.setEnabled); h.addWidget(self.cb_rc_modelo)
        self.ck_rc_creditos = QCheckBox("DRE com créditos (EFD) e comentários por grupo"); self.ck_rc_creditos.setChecked(False)
        self.ck_rc_creditos.setToolTip("Gera também a DRE no modelo do cliente com o crédito de PIS/COFINS da EFD (× saldo da ECD) e o de CBS/IBS "
                                       "de 2027 a 2033, e a apresentação com um slide por grupo de contas (precisa do Modelo de DRE e da "
                                       "EFD-Contribuições em Complementos)")
        h.addWidget(self.ck_rc_creditos)
        h.addStretch(1)
        h.addWidget(segmento([("Abrir pasta", G_PASTA, lambda: self._abrir(self.ed_pasta.text()), "Abrir a pasta de exportação", False)]))
        b = QPushButton(" Exportar (Excel + PowerPoint)"); b.setObjectName("primario"); b.setIcon(icone(G_OK, "#FFFFFF"))
        b.setToolTip("Gera o Excel do resultado completo e, se marcado, a apresentação consolidada"); b.clicked.connect(self.rc_gerar)
        self.ck_rc_pptx.toggled.connect(lambda on: b.setText(" Exportar (Excel + PowerPoint)" if on else " Exportar (Excel)"))
        h.addWidget(b)
        lay.addLayout(h)
        return f

    def _rc_vista(self, i):
        if i == 3:
            self.pilha_rc.setCurrentIndex(1); self._rc_resultado()
        else:
            self.pilha_rc.setCurrentIndex(0); self._rc_tabela()

    def _rc_resultado(self, forcar=False):
        """Aba Resultado do módulo 2: DRE consolidada (ECD do ano-base + evolução com a reforma) no cenário escolhido, com o que gera
        cada impacto, a apuração do IBS/CBS (crédito sobre despesas, débito sobre outras receitas) e os indicadores."""
        if not self.proj or self._rc_cl is None or self._rc_cl.empty:
            w = QWidget(); l_ = QVBoxLayout(w); l_.setContentsMargins(18, 14, 18, 14)
            l_.addWidget(QLabel("Importe o balancete (ECD) e vincule as contas para ver o resultado consolidado.")); l_.addStretch(1)
            self.aba_rc_res.setWidget(w); self._rc_res_chave = None
            return
        chave = (self.proj["id"], id(self._rc_cl), (self.proj.get("processado") or {}).get("em"))
        if chave != self._rc_res_chave or forcar or getattr(self, "_rc_R", None) is None:
            from simulador.resultado_completo import montar
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                self._rc_R, erro = montar(pasta_projeto(self.proj), self._cfg_proj(), cl=self._rc_cl), None
            except Exception as e:  # noqa: BLE001
                self._rc_R, erro = None, str(e)
            QApplication.restoreOverrideCursor()
            if erro:
                w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14)
                f, l_ = secao("Resultado consolidado", f"Não foi possível montar o resultado: {erro}")
                lay.addWidget(f); lay.addStretch(1); self.aba_rc_res.setWidget(w); self._rc_res_chave = None
                return
            self._rc_res_chave = chave
        self._rc_desenha_resultado()

    def _rc_desenha_resultado(self):
        """Desenha o resultado; se faltar alguma linha/indicador esperado (motor de outra versão), mostra a mensagem em vez de quebrar."""
        try:
            self._rc_desenha_resultado_()
        except (KeyError, IndexError, ValueError, TypeError) as e:
            w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14)
            f, _l = secao("Resultado consolidado", f"Não foi possível mostrar o resultado (dado esperado ausente: {e}). "
                                                   "Gere de novo ou exporte o Excel para conferir.")
            lay.addWidget(f); lay.addStretch(1); self.aba_rc_res.setWidget(w)
            self._log(f"  ! resultado do módulo 2 não exibido: {type(e).__name__}: {e}")

    def _rc_desenha_resultado_(self):
        from simulador.dre_consolidada import CENARIOS
        R = self._rc_R
        cen = next((c for c in CENARIOS if c in R), "A")      # único cenário do motor (receita bruta estática)
        anos = R["anos"]; a0, a1 = anos[0], anos[-1]
        a_cmp = [a for a in dict.fromkeys((a0, 2027, a1)) if a in anos]
        dre, ind, ap = R[cen]["dre"], R[cen]["indicadores"].set_index("indicador"), R[cen]["apuracao"]
        w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14); lay.setSpacing(12)
        f, l_ = secao("DRE consolidada do cliente com a reforma tributária",
                      f"ECD de {a0} (cenário atual) e evolução ano a ano: operação (módulo 1) + outras despesas e receitas (módulo 2), "
                      "com a receita bruta estática (mesma métrica do módulo 1).")
        expl = (f"Cenário: {CENARIOS.get(cen, cen)}. A receita líquida varia com a troca de ICMS e PIS/COFINS por CBS e IBS: "
                "mostra o efeito da reforma se a empresa não repassar nada ao preço.")
        e = QLabel(expl); e.setObjectName("subtitulo"); e.setWordWrap(True); l_.addWidget(e)
        # cartões: lucro líquido e crédito adicional
        cards = QHBoxLayout()
        for a in a_cmp:
            vll, vml = ind.at["Resultado operacional (EBIT)", a], ind.at["Margem operacional – EBIT (% da receita líquida)", a]
            dv = vll - ind.at["Resultado operacional (EBIT)", a0]
            c = QLabel(f"<span style='color:{TEXTO2}'>Resultado operacional (EBIT) {a}</span><br><b style='font-size:14pt; color:{NAVY}'>{fmt_rs(vll)}</b>"
                       f"<br><span style='color:{TEXTO2}'>margem EBIT {fmt_pct(vml)}" + (f" · {fmt_rs(dv)} x {a0}" if a != a0 else "") + "</span>")
            c.setObjectName("cartao"); c.setStyleSheet("padding: 10px 14px;"); c.setWordWrap(True)
            c.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred); cards.addWidget(c, 1)
        c = QLabel(f"<span style='color:{TEXTO2}'>Crédito adicional sobre despesas {a1}</span><br><b style='font-size:14pt; color:{VERDE}'>"
                   f"{fmt_rs(ap.at[a1, 'credito_adicional'])}</b><br><span style='color:{TEXTO2}'>IBS/CBS {fmt_rs(ap.at[a1, 'cred_ibs_cbs_despesas'])} − "
                   f"PIS/COFINS de hoje {fmt_rs(ap.at[a1, 'cred_pc_despesas_hoje'])}</span>")
        c.setObjectName("cartao"); c.setStyleSheet("padding: 10px 14px;"); c.setWordWrap(True)
        c.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred); cards.addWidget(c, 1)
        l_.addLayout(cards)
        lay.addWidget(f)
        # DRE
        f, l_ = secao(f"DRE – {CENARIOS[cen]} (R$)", "Passe o mouse na linha para ver o que gera o impacto (também na última coluna).")
        linhas, negrito = [], []
        for x in dre.itertuples():
            linhas.append([("    " if x.nivel == 2 else "") + x.linha] + [fmt_num(float(dre.at[x.Index, a]), 0) for a in anos] + [x.explicacao or ""])
            negrito.append(x.tipo == "subtotal")
        tb = tabela([("Linha", 330)] + [(str(a), 115) for a in anos] + [("O que gera o impacto", 600)], linhas,
                    direita=set(range(1, len(anos) + 1)), negrito=negrito)
        for i, x in enumerate(dre.itertuples()):
            if x.explicacao:
                tb.item(i, 0).setToolTip(f"<p style='white-space: normal; width: 420px;'>{x.explicacao}</p>")
        l_.addWidget(tb); lay.addWidget(f)
        # apuração
        f, l_ = secao("Apuração dos tributos sobre o consumo (R$)",
                      "Crédito de IBS/CBS sobre outras despesas e débito sobre outras receitas, somados à operação. Positivo = a recolher.")
        rot = [("Débitos de CBS + IBS sobre vendas", "deb_ibs_cbs_vendas", 1), ("(+) Débitos de CBS + IBS sobre outras receitas", "deb_ibs_cbs_outras", 1),
               ("(−) Créditos de CBS + IBS nas compras", "cred_ibs_cbs_compras", -1), ("(−) Créditos de CBS + IBS sobre outras despesas", "cred_ibs_cbs_despesas", -1),
               ("(=) CBS + IBS a recolher", "ibs_cbs_recolher", 1), ("(=) ICMS + PIS/COFINS a recolher", "atual_recolher", 1),
               ("(=) Total a recolher", "total_recolher", 1), ("Crédito adicional líquido sobre despesas – caixa (IBS/CBS − PIS/COFINS de hoje)", "credito_adicional", 1)]
        l_.addWidget(tabela([("Linha", 420)] + [(str(a), 115) for a in anos],
                            [[r_] + [fmt_num(s * float(ap.at[a, k]), 0) for a in anos] for r_, k, s in rot],
                            direita=set(range(1, len(anos) + 1)), negrito=[r_.startswith("(=)") for r_, _, _ in rot]))
        lay.addWidget(f)
        # indicadores
        f, l_ = secao("Indicadores do impacto", "Margens sobre a receita líquida de vendas; carga sobre a receita bruta.")
        ind_l = []
        for nome, x in ind.iterrows():
            ind_l.append([nome] + [(fmt_pct(x[a]) if x["formato"] == "pct" else fmt_num(x[a], 0)) for a in anos])
        l_.addWidget(tabela([("Indicador", 420)] + [(str(a), 115) for a in anos], ind_l, direita=set(range(1, len(anos) + 1))))
        lay.addWidget(f); lay.addStretch(1)
        self.aba_rc_res.setWidget(w)

    def _atualiza_m2(self):
        if not hasattr(self, "passos2"):
            return
        p = self.proj
        self.lbl_cliente2.setText(p["nome"] if p else "Nenhum projeto aberto")
        pr = (p or {}).get("processado")
        proc = bool(p) and self._processado_atual()
        meses = getattr(self, "_meses_bal", []) if p else []
        if not p:
            lig = "Abra ou crie um projeto na lista ao lado."
        elif proc:
            lig = (f"<b style='color:{VERDE}'>✔ Operação (módulo 1)</b> processada em {data_iso_br(pr['em'])}: receita, CMV e tributos sobre "
                   "vendas e compras vêm desse processamento.")
        elif pr:
            lig = (f"<b style='color:{AMBAR}'>! Operação (módulo 1)</b> desatualizada (documentos ou parâmetros mudaram depois de "
                   f"{data_iso_br(pr['em'])}) – processe de novo no módulo 1.")
        else:
            lig = f"<b style='color:{VERMELHO}'>✖ Operação (módulo 1)</b> ainda não processada – o resultado completo parte dela."
        if p:
            lig += ("<br>" + (f"<b style='color:{VERDE}'>✔ Balancete (ECD)</b> {mes_txt(meses[0])} a {mes_txt(meses[-1])}." if meses else
                              f"<b style='color:{VERMELHO}'>✖ Balancete (ECD)</b> não importado – use o botão ao lado."))
        self.lbl_lig.setText(lig)
        rc = self._rc_cl if (p and self._rc_proj == p["id"]) else None
        vinc = rc is not None and not rc.empty
        if vinc:
            from simulador import despesas
            vinc = despesas.resumo_vinculo(rc)["a_revisar"] == 0
        # exportado e nada mudou depois: nem o processamento, nem a revisão, nem os complementos (EFD, modelo de DRE, balancete…)
        compl = max(((p or {}).get("complementos_em") or {}).values(), default="")
        ger = bool(p and pr and p.get("rc_gerado_em") and p["rc_gerado_em"] >= max(pr["em"], p.get("rc_revisado_em") or "", compl))
        if hasattr(self, "lbl_rc_exp"):
            pend = [] if proc else ["processar a operação no módulo 1"]
            if not meses:
                pend.append("importar o balancete (ECD)")
            if not vinc:
                pend.append("revisar as contas da aba A revisar")
            if ger:
                self.lbl_rc_exp.setText(f"<b style='color:{VERDE}'>✔ Exportado em {data_iso_br(p['rc_gerado_em'])}</b> – nada mudou desde então.")
            elif pend:
                self.lbl_rc_exp.setText(f"<b style='color:{AMBAR}'>Antes de exportar:</b> " + "; ".join(pend) +
                                        ". Dá para exportar assim mesmo (as contas ainda não revisadas usam a sugestão do sistema).")
            else:
                self.lbl_rc_exp.setText(f"<b style='color:{VERDE}'>Tudo pronto para exportar.</b>")
        feitos = [proc, bool(meses), vinc, ger]
        atual = feitos.index(False) if False in feitos else None
        for i, lb in enumerate(self.passos2):
            pinta_passo(lb, i, PASSOS_M2[i], "feito" if feitos[i] else ("atual" if i == atual else "futuro"))

    def _log_rc(self, txt):
        self.log_rc.appendPlainText(txt.rstrip("\n"))
        self._log(txt)

    # ---------------- módulo 2: resultado completo (despesas e outras receitas da ECD)
    def _aba_resultado_completo(self):
        w = QWidget(); lay = QVBoxLayout(w); lay.setContentsMargins(18, 14, 18, 14)
        explica = ("Cada conta de resultado do balancete (ECD) do ano-base é vinculada a um tratamento de IBS/CBS (gera crédito, gera débito, "
                   "ICMS que acaba ou sem efeito), com o % de confiança do vínculo. As contas abaixo da confiança mínima ficam marcadas para "
                   "revisão: escolha o tratamento na coluna e a revisão é gravada no projeto. O resultado soma a operação (módulo 1) às despesas "
                   "e outras receitas ajustadas ano a ano, até o lucro líquido. Premissas de preço: preço ao cliente mantido; preço dos fornecedores conforme o parâmetro "
                   "dre_preco_bruto_mantido (Parâmetros gerais, global ou do cliente).")
        f, l = secao("Vínculo das contas da ECD e resultado completo",
                     "Vincule cada conta de resultado a um tratamento de IBS/CBS, revise as de baixa confiança e gere o resultado até o "
                     "lucro líquido.  ⓘ Passe o mouse aqui para ver como funciona.")
        f.setToolTip(f"<p style='white-space: normal; width: 460px;'>{explica}</p>")
        lay.addWidget(f)
        lg = QFrame(); lg.setObjectName("cartao"); gl = QHBoxLayout(lg); gl.setContentsMargins(16, 10, 16, 10)
        self.lbl_lig = QLabel(""); self.lbl_lig.setWordWrap(True); gl.addWidget(self.lbl_lig, 1)
        gl.addWidget(segmento([("Balancete (ECD)", "", self.balancete, "Importar ou trocar o balancete contábil (ECD) do ano-base", False),
                               ("Ir ao módulo 1", "", lambda: self._troca_modulo(0), "Voltar ao módulo 1 (Operação)", False)]), 0, Qt.AlignVCenter)
        lay.addWidget(lg)
        bar = QHBoxLayout(); bar.setSpacing(8)
        bar.addWidget(segmento([("Vincular contas da ECD", "", lambda: self._rc_carrega(True),
                                 "Refaz o vínculo de cada conta de resultado com um tratamento de IBS/CBS", False)]))
        bar.addSpacing(4)
        self.ed_rc_digito = QLineEdit(); self.ed_rc_digito.setPlaceholderText("Conta começa com…"); self.ed_rc_digito.setFixedWidth(160)
        self.ed_rc_digito.setToolTip("Filtra pelos primeiros dígitos da conta (ex.: 3 = todas as contas 3…, 311 = só as 311…). "
                                     "Pontos e espaços são ignorados.")
        self.ed_rc_digito.textChanged.connect(lambda *_: self._rc_tabela()); bar.addWidget(self.ed_rc_digito)
        self.cb_rc_trat = QComboBox(); self.cb_rc_trat.addItem(TODOS_TRAT); self.cb_rc_trat.setMinimumWidth(200)
        self.cb_rc_trat.setToolTip("Mostra só as contas com este tratamento")
        self.cb_rc_trat.activated.connect(lambda *_: self._rc_tabela()); bar.addWidget(self.cb_rc_trat)
        self.ed_rc_busca = QLineEdit(); self.ed_rc_busca.setPlaceholderText("Buscar conta, descrição ou tratamento…")
        self.ed_rc_busca.textChanged.connect(lambda *_: self._rc_tabela()); bar.addWidget(self.ed_rc_busca, 1)
        self.seg_rc_aprovar = segmento([("Aprovar selecionadas", G_OK, self.rc_aprovar_sel,
                                         "Grava o tratamento mostrado nas contas marcadas na coluna Aprovar", False)])
        self.btn_rc_aprovar = self.seg_rc_aprovar.botoes[0]
        bar.addWidget(self.seg_rc_aprovar)
        bar.addWidget(segmento([("Importar revisão (Excel)", "", self.rc_importar,
                                 "Importar uma planilha com o tratamento revisado das contas", False)]))
        lay.addLayout(bar)
        bar2 = QHBoxLayout(); bar2.setSpacing(8)
        dica = QLabel("Marque as contas na coluna Aprovar (ou “Selecionar tudo” no cabeçalho) e clique em Aprovar selecionadas. "
                      "Com a revisão concluída, vá para 4 · Resultado para conferir e exportar.")
        dica.setObjectName("subtitulo"); dica.setWordWrap(True); dica.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        bar2.addWidget(dica, 1)
        bir = QPushButton(" Ir para o Resultado"); bir.clicked.connect(lambda: self.vista_rc.setCurrentIndex(3)); bar2.addWidget(bir)
        lay.addLayout(bar2)
        self.lbl_rc = QLabel("Abra um projeto com o balancete contábil (ECD) importado."); self.lbl_rc.setObjectName("subtitulo"); self.lbl_rc.setWordWrap(True)
        lay.addWidget(self.lbl_rc)
        self.tab_rc = QTableWidget(0, 10)
        self.tab_rc.setHorizontalHeaderLabels([CAB_TODAS[0], "Conta", "Descrição", "Contas superiores", "Valor ano-base (R$)", "Tratamento",
                                               "Grupo da DRE", "Confiança", "Origem", "Regra / observação"])
        self.tab_rc.horizontalHeaderItem(0).setToolTip("Marque para aprovar o tratamento da linha (sugerido pelo sistema ou trocado por você): "
                                                       "a conta vai para Contas vinculadas ou, se “a_identificar”, para A identificar / fora")
        for j, wd in enumerate((135, 110, 230, 210, 160, 180, 180, 95, 110, 360)):
            self.tab_rc.setColumnWidth(j, wd)
        self.tab_rc.itemChanged.connect(self._rc_marcou)
        self.tab_rc.horizontalHeader().sectionClicked.connect(self._rc_cabecalho)
        self._rc_desenhando = False
        self.tab_rc.verticalHeader().setVisible(False); self.tab_rc.setAlternatingRowColors(True)
        self.tab_rc.setEditTriggers(QAbstractItemView.NoEditTriggers); self.tab_rc.horizontalHeader().setStretchLastSection(True)
        self.tab_rc.setWordWrap(False); self.tab_rc.verticalHeader().setDefaultSectionSize(30)
        lay.addWidget(self.tab_rc, 5)
        rg = QLabel("REGISTRO"); rg.setObjectName("rotulo_log"); lay.addWidget(rg)
        self.log_rc = QPlainTextEdit(); self.log_rc.setReadOnly(True); self.log_rc.setMaximumBlockCount(2000)
        self.log_rc.setMinimumHeight(70); lay.addWidget(self.log_rc, 1)
        self._rc_cl, self._rc_proj, self._rc_trat = None, None, None
        return w

    def _rc_carrega(self, avisar=False):
        if not self.proj:
            return
        from simulador import despesas
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            cfg = self._cfg_proj()
            self._rc_trat = despesas.tratamentos(cfg)
            self._rc_cl = despesas.vinculo(pasta_projeto(self.proj), cfg)
        except Exception as e:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Resultado completo", f"Não foi possível vincular as contas:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        self._rc_proj = self.proj["id"]
        if self._rc_cl is None or self._rc_cl.empty:
            self.lbl_rc.setText("Este projeto ainda não tem o balancete contábil (ECD). Importe-o no botão “Balancete contábil (ECD)…” acima.")
            self.tab_rc.setRowCount(0)
            self._rc_contagens(); self._atualiza_m2()
            if self.vista_rc.currentIndex() == 3:
                self._rc_resultado()
            if avisar:
                QMessageBox.information(self, "Resultado completo", "Importe antes o balancete contábil (ECD) do ano-base.")
            return
        self._rc_resumo(); self._rc_tabela(); self._atualiza_m2()
        if self.vista_rc.currentIndex() == 3:
            self._rc_resultado()

    def _rc_contagens(self):
        cl = self._rc_cl
        if not hasattr(self, "vista_rc"):
            return
        if cl is None or cl.empty:
            n = [None] * 3
        else:
            from simulador.despesas import A_IDENTIFICAR
            ai = (cl["tratamento"] == A_IDENTIFICAR) | (cl["tipo"] == "fora")
            n = [int((~ai & ~cl["revisar"]).sum()), int((~ai & cl["revisar"]).sum()), int(ai.sum())]
        for i in range(3):
            self.vista_rc.setTabText(i, f"{i + 1} · {VISTAS_RC[i]}" + (f" ({fmt_int(n[i])})" if n[i] is not None else ""))

    def _rc_resumo(self):
        from simulador import despesas
        self._rc_contagens()
        r = despesas.resumo_vinculo(self._rc_cl)
        ano = int(self._rc_cl["ano"].iloc[0])
        self.lbl_rc.setText(f"ECD {ano}: {fmt_int(r['contas'])} contas de resultado · confiança média {fmt_pct(r['confianca_media'])} (ponderada pelo valor) · "
                            f"<b>{fmt_int(r['a_revisar'])} a revisar</b> ({fmt_pct(r['pct_a_revisar'])} do valor, {fmt_rs(r['valor_a_revisar'])}) · "
                            f"{fmt_int(r['revisadas'])} revisadas manualmente.")

    def _rc_tabela(self):
        cl = self._rc_cl
        if cl is None or cl.empty:
            return
        from simulador.despesas import A_IDENTIFICAR
        ai = (cl["tratamento"] == A_IDENTIFICAR) | (cl["tipo"] == "fora")
        vista = self.vista_rc.currentIndex() if hasattr(self, "vista_rc") else 1
        v = cl[~ai & ~cl["revisar"]] if vista == 0 else (cl[~ai & cl["revisar"]] if vista == 1 else cl[ai])
        dig = re.sub(r"\D", "", self.ed_rc_digito.text())
        if dig:
            v = v[v["conta"].astype(str).str.startswith(dig)]
        q = self.ed_rc_busca.text().strip().upper()
        if q:
            v = v[(v["conta"] + " " + v["descricao"].str.upper() + " " + v["tratamento"].str.upper() + " " + v["grupo_dre"].str.upper()).str.contains(q, regex=False)]
        trats = list(self._rc_trat.index)
        # filtro por tratamento: as opções acompanham a aba (só os tratamentos que aparecem nela, com a quantidade)
        sel = self.cb_rc_trat.currentData() or ""
        cont = v["tratamento"].value_counts()
        self.cb_rc_trat.blockSignals(True); self.cb_rc_trat.clear(); self.cb_rc_trat.addItem(TODOS_TRAT, "")
        for k in [x for x in trats if x in cont.index]:
            self.cb_rc_trat.addItem(f"{k} ({fmt_int(int(cont[k]))})", k)
        i_sel = self.cb_rc_trat.findData(sel)
        self.cb_rc_trat.setCurrentIndex(i_sel if i_sel >= 0 else 0); self.cb_rc_trat.blockSignals(False)
        if sel and i_sel >= 0:
            v = v[v["tratamento"] == sel]
        v = v.reindex(v["valor"].abs().sort_values(ascending=False).index)
        self._rc_vis = list(v["conta"])
        rolagem = self.tab_rc.verticalScrollBar().value()
        self._rc_desenhando = True
        self.tab_rc.setRowCount(0); self.tab_rc.setRowCount(len(v))
        self.tab_rc.setColumnHidden(0, vista != 1)
        self.seg_rc_aprovar.setVisible(vista == 1)
        for i, r in enumerate(v.itertuples()):
            cor = VERMELHO if r.revisar else (VERDE if r.origem == "revisão manual" else None)
            ck = QTableWidgetItem(); ck.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            ck.setCheckState(Qt.Unchecked); ck.setData(Qt.UserRole, r.conta)
            self.tab_rc.setItem(i, 0, ck)
            for j, x in enumerate((r.conta, r.descricao, r.superiores, fmt_rs(r.valor), None, r.grupo_dre, fmt_pct(r.confianca), r.origem,
                                   f"{r.regra} – {r.observacao}" if r.observacao else r.regra), 1):
                if j == 5:
                    continue
                self.tab_rc.setItem(i, j, item_tab(x, Qt.AlignRight if j in (4, 7) else Qt.AlignLeft, cor if j == 7 else None))
            cb = ComboTabela(); cb.addItems(trats); cb.setCurrentText(r.tratamento)
            cb.setToolTip(str(self._rc_trat.loc[r.tratamento, "descricao"]))
            cb.activated.connect(lambda _i, c=r.conta, w=cb: self._rc_trocou(c, w))
            self.tab_rc.setCellWidget(i, 5, cb)
        self._rc_desenhando = False
        self.tab_rc.verticalScrollBar().setValue(rolagem)
        self._rc_marcadas()

    def _rc_combo(self, conta):
        for i in range(self.tab_rc.rowCount()):
            it = self.tab_rc.item(i, 0)
            if it is not None and it.data(Qt.UserRole) == conta:
                return self.tab_rc.cellWidget(i, 5)
        return None

    def _rc_trocou(self, conta, cb):
        """Na aba A revisar a troca fica pendente até marcar Aprovar; nas demais abas grava na hora."""
        cb.setToolTip(str(self._rc_trat.loc[cb.currentText(), "descricao"]))
        if self.vista_rc.currentIndex() == 1:
            cb.setStyleSheet(f"QComboBox {{ background: #FFF8E1; border: 1px solid {GOLD}; }}")
            return
        self._rc_revisa({conta: cb.currentText()})

    def _rc_marcou(self, it):
        if not self._rc_desenhando and it.column() == 0:
            self._rc_marcadas()

    def _rc_selecionadas(self) -> list[str]:
        return [self.tab_rc.item(i, 0).data(Qt.UserRole) for i in range(self.tab_rc.rowCount())
                if self.tab_rc.item(i, 0) is not None and self.tab_rc.item(i, 0).checkState() == Qt.Checked]

    def _rc_marcadas(self):
        n, tot = len(self._rc_selecionadas()), self.tab_rc.rowCount()
        self.btn_rc_aprovar.setText(f" Aprovar selecionadas ({fmt_int(n)})" if n else " Aprovar selecionadas")
        self.btn_rc_aprovar.setEnabled(bool(n))
        self.tab_rc.horizontalHeaderItem(0).setText(CAB_TODAS[1] if tot and n == tot else CAB_TODAS[0])

    def _rc_cabecalho(self, j):
        """Clique no cabeçalho “Selecionar tudo”: marca (ou desmarca) todas as contas listadas."""
        if j != 0 or self.vista_rc.currentIndex() != 1 or not self.tab_rc.rowCount():
            return
        todas = len(self._rc_selecionadas()) == self.tab_rc.rowCount()
        self._rc_desenhando = True
        for i in range(self.tab_rc.rowCount()):
            self.tab_rc.item(i, 0).setCheckState(Qt.Unchecked if todas else Qt.Checked)
        self._rc_desenhando = False
        self._rc_marcadas()

    def rc_aprovar_sel(self):
        itens = {}
        for c in self._rc_selecionadas():
            cb = self._rc_combo(c)
            if cb is not None:
                itens[c] = cb.currentText()
        if itens:
            self._rc_revisa(itens)

    def _cfg_proj(self):
        """Configuracao com a config do projeto aberto (<projeto>/config/ substitui a global)."""
        from pathlib import Path
        from simulador.config import Configuracao
        return Configuracao(projeto=Path(pasta_projeto(self.proj))) if self.proj else Configuracao()

    def _rc_revisa(self, itens: dict):
        if not self.proj:
            return
        if self._ocupado():
            QMessageBox.information(self, "Resultado completo", "Aguarde a tarefa em andamento terminar para gravar a revisão.")
            self._rc_tabela()
            return
        from simulador import despesas
        try:
            despesas.salvar_revisao(pasta_projeto(self.proj), {c: (t_, "") for c, t_ in itens.items()})
            self.proj["rc_revisado_em"] = _agora(); self._salva()
        except Exception as e:  # noqa: BLE001 – banco preso por outro processo, disco cheio…
            QMessageBox.critical(self, "Resultado completo", f"Não foi possível gravar a revisão no banco do projeto:\n{e}")
            return
        if len(itens) == 1:
            c, t_ = next(iter(itens.items()))
            self._log_rc(f"Resultado completo: conta {c} aprovada como “{t_}”.")
        else:
            self._log_rc(f"Resultado completo: {fmt_int(len(itens))} contas aprovadas.")
        try:
            self._rc_cl = despesas.vinculo(pasta_projeto(self.proj), self._cfg_proj())
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Resultado completo", f"Revisão gravada, mas não foi possível recalcular o vínculo:\n{e}")
            return
        self._rc_resumo(); self._rc_tabela(); self._atualiza_m2()

    def rc_importar(self):
        if not self.proj:
            return
        if self._ocupado():
            QMessageBox.information(self, "Importar revisão", "Aguarde a tarefa em andamento terminar.")
            return
        arq, _ = QFileDialog.getOpenFileName(self, "Importar revisão do vínculo", self.ed_pasta.text() or PASTA, "Excel (*.xlsx)")
        if not arq:
            return
        from simulador.resultado_completo import importar_revisao
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            r = importar_revisao(pasta_projeto(self.proj), arq)
        except Exception as e:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Importar revisão", f"Não foi possível importar:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        self.proj["rc_revisado_em"] = _agora(); self._salva()
        txt = f"{fmt_int(r['revisadas'])} contas revisadas."
        if r["invalidos"]:
            txt += "\n\nTratamentos não reconhecidos (ignorados):\n" + "\n".join(r["invalidos"][:15])
        self._log_rc("Resultado completo: revisão importada – " + txt.split("\n")[0])
        QMessageBox.information(self, "Importar revisão", txt)
        self._rc_carrega()

    def rc_gerar(self):
        if not self.proj:
            return
        if self._ocupado():
            QMessageBox.information(self, "Resultado completo", "Aguarde a tarefa em andamento (processamento, importação ou exportação) terminar.")
            return
        pasta = pasta_projeto(self.proj)
        if not os.path.exists(os.path.join(pasta, "simulador.db")):
            QMessageBox.information(self, "Resultado completo", "Processe o projeto no módulo 1 antes: o resultado completo parte das vendas e compras.")
            return
        if not self._processado_atual():
            if QMessageBox.question(self, "Resultado completo",
                                    "O processamento do módulo 1 está desatualizado (documentos, meses, política ou parâmetros mudaram).\n\n"
                                    "Gerar assim mesmo com o resultado anterior?") != QMessageBox.Yes:
                return
        dest = self.ed_pasta.text().strip() or pasta_saida_padrao(self.proj["nome"])
        try:
            os.makedirs(dest, exist_ok=True)
        except OSError:
            dest = os.path.expanduser("~")
        sug = os.path.join(dest, f"Resultado completo (ECD) – {self.proj['nome']}.xlsx")
        arq, _ = QFileDialog.getSaveFileName(self, "Gerar resultado completo", sug, "Excel (*.xlsx)")
        if not arq:
            return
        self._rc_destino = arq
        self._log_rc(f"Gerando o resultado completo em {arq}…")
        self._inicia("resultado", ["-m", "simulador.tarefas", "resultado", pasta, arq])

    def _rc_fim_gerar(self, rc):
        """Fim do subprocesso do resultado completo: gera a apresentação e a DRE com créditos (no painel) e avisa."""
        arq = getattr(self, "_rc_destino", "")
        for linha in self.buffer[-4:]:
            self._log_rc(linha.strip())
        if rc != 0 or not os.path.exists(arq):
            self.status.setText("O resultado completo falhou — veja o registro.")
            QMessageBox.critical(self, "Resultado completo", "\n".join(self.buffer[-3:]) or "Não foi possível gerar o resultado completo.")
            return
        pasta = pasta_projeto(self.proj)
        cfg = self._cfg_proj()
        self.status.setText("Resultado completo gerado.")
        self._log_rc(f"Resultado completo gerado: {arq}")
        ppt = None
        if self.ck_rc_pptx.isChecked():
            from simulador.apresentacao_completa import gerar_pptx_completo
            raiz = os.path.splitext(arq)[0]
            esc = self.cb_rc_modelo.currentIndex()            # 0 resumida, 1 completa, 2 as duas
            alvos = ([("resumido", raiz + ".pptx")] if esc in (0, 2) else []) + ([("completo", raiz + " (completa).pptx")] if esc in (1, 2) else [])
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                for mod, arq_p in alvos:
                    gerar_pptx_completo(pasta, arq_p, cfg, cliente=self.proj["nome"], modelo=mod)
                    self._log_rc(f"Apresentação consolidada ({'completa' if mod == 'completo' else 'resumida'}) gerada: {arq_p}")
                ppt = "\n".join(a_ for _, a_ in alvos)
            except PermissionError:
                ppt = None
                QMessageBox.warning(self, "Resultado completo", "A apresentação está aberta no PowerPoint – feche-a e gere de novo.")
            except Exception as e:  # noqa: BLE001
                ppt = None
                QMessageBox.critical(self, "Resultado completo", f"Excel gerado, mas não foi possível gerar a apresentação:\n{e}")
            finally:
                QApplication.restoreOverrideCursor()
        if self.ck_rc_creditos.isChecked():
            from simulador import dre_creditos
            try:
                ok_dc = dre_creditos.disponivel(pasta)
            except Exception:  # noqa: BLE001
                ok_dc = False
            if not ok_dc:
                QMessageBox.information(self, "DRE com créditos", "Para gerar a DRE com créditos, importe em Complementos o Modelo de DRE do cliente "
                                                                  "e a EFD-Contribuições do ano-base.")
            else:
                raiz = os.path.splitext(arq)[0]
                arq_x, arq_p = raiz + " – DRE com créditos.xlsx", raiz + " – créditos sobre despesas (comentários por grupo).pptx"
                QApplication.setOverrideCursor(Qt.WaitCursor)
                try:
                    rr = dre_creditos.gerar(pasta, arq_x, arq_p, cfg, cliente=self.proj["nome"])
                    ppt = ((ppt + "\n") if ppt else "") + arq_x + "\n" + arq_p
                    # resumo dos créditos (só o que o motor devolver; os anos-chave dependem da versão do motor)
                    partes = [f"{k.replace('credito_', 'crédito ')} {fmt_rs(v)}" for k, v in sorted(rr.items())
                              if str(k).startswith("credito_") and isinstance(v, (int, float))]
                    self._log_rc(f"DRE com créditos gerada: {arq_x}" + (f" ({'; '.join(partes)})" if partes else ""))
                except PermissionError:
                    QMessageBox.warning(self, "DRE com créditos", "A DRE com créditos ou a apresentação está aberta – feche e gere de novo.")
                except Exception as e:  # noqa: BLE001
                    QMessageBox.critical(self, "DRE com créditos", f"Não foi possível gerar a DRE com créditos:\n{e}")
                finally:
                    QApplication.restoreOverrideCursor()
        self.proj["rc_gerado_em"] = _agora(); self._salva()
        self._rc_carrega()
        resumo = next((x.strip() for x in self.buffer if "contas de resultado" in x), "")
        if QMessageBox.question(self, "Resultado completo", f"Gerado em:\n{arq}" + (f"\n{ppt}" if ppt else "")
                                + (f"\n\n{resumo}" if resumo else "") + "\n\nAbrir agora?") == QMessageBox.Yes:
            self._abrir(arq)

    # ---------------- utilidades
    def _log(self, txt):
        self.log.appendPlainText(txt.rstrip("\n"))

    @staticmethod
    def _abrir(p):
        if p and os.path.exists(p):
            os.startfile(p)  # noqa: S606 – abre no programa padrão do Windows

    def closeEvent(self, ev):
        if self._ocupado():
            if QMessageBox.question(self, "Sair", "Há uma tarefa em andamento. Encerrar mesmo assim?") != QMessageBox.Yes:
                ev.ignore(); return
            proc = self.proc
            for sinal in (proc.readyReadStandardOutput, proc.finished, proc.errorOccurred):
                try:
                    sinal.disconnect()
                except (RuntimeError, TypeError):
                    pass
            pid = proc.processId()
            if pid and os.name == "nt":          # como tarefas.encerrar: /T leva junto os processos filhos (leitura em paralelo)
                import subprocess
                subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                proc.kill()
            proc.waitForFinished(5000)
            self.proc = None
        try:
            self._salva()
        except OSError:
            pass
        ev.accept()


def main():
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)   # antes de qualquer janela
        except Exception:  # noqa: BLE001
            pass
    app = QApplication(sys.argv)
    app.setApplicationName("Simulador Reforma Tributária")
    app.setOrganizationName("BMS Consultoria Tributária")
    app.setStyleSheet(QSS)
    if os.path.exists(ICONE):
        app.setWindowIcon(QIcon(ICONE))
    w = Painel()
    w.show()
    identidade_windows(int(w.winId()))
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
