# -*- coding: utf-8 -*-
"""
painel_reforma.py — janela local para rodar o Simulador da Reforma Tributária sem linha de comando.

Fluxo: adicionar as planilhas do cliente (ou a pasta inteira) -> o painel reconhece cada uma (Entradas, Saídas, Cadastro ou a
planilha modelo com as três abas) -> Processar (importa, valida os benefícios e projeta 2025–2033) -> conferir Benefícios e
Resultado -> Exportar o relatório em Excel.

Projetos: um por cliente, em "Projetos do painel/<id>/" (projeto.json + cópia das planilhas + banco simulador.db + resumo.json).
O painel reabre no último projeto usado; nada é apagado sem o usuário mandar (remover documento, limpar, excluir projeto).
O cálculo roda em processo separado (python -m simulador.tarefas), então a janela não trava e o log aparece na hora.

Abrir: atalho "Simulador Reforma Tributária" na Área de Trabalho (ou: pythonw painel_reforma.py).
Requer: Python 3.10+ e os pacotes do requirements.txt.
"""
import ctypes
import hashlib
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

PASTA = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(PASTA, "src")
sys.path.insert(0, SRC)
CONFIG = os.path.join(PASTA, "painel_reforma.json")
PASTA_CONFIG = os.path.join(PASTA, "config")
# O Windows guarda o ícone em cache pelo caminho do arquivo e pelo APP_ID: ao trocar o ícone, use um nome de
# arquivo novo e mude o sufixo do APP_ID, senão a barra de tarefas e o atalho continuam mostrando o antigo.
ICONE = os.path.join(PASTA, "icone_painel_reforma.ico")
ICONE_PNG = os.path.join(PASTA, "icone_painel_reforma.png")
PROJETOS = os.path.join(PASTA, "Projetos do painel")
APP_ID = "BMS.PainelReformaTributaria.barras"

TIPOS_DOC = {"entradas": "Entradas", "saidas": "Saídas", "cadastro": "Cadastro"}
CHECKLIST = [("entradas", "Entradas (notas de compra)", "OBRIGATÓRIO"), ("saidas", "Saídas (vendas)", "OBRIGATÓRIO"),
             ("cadastro", "Cadastro (cClassTrib informado pelo cliente)", "OPCIONAL")]
OBRIGATORIOS = ("entradas", "saidas")
EXTENSOES = (".xlsx", ".xlsm", ".xls", ".csv", ".txt")
POLITICAS = {"sistema": "Enquadramento do sistema (regras por NCM)", "informado": "cClassTrib informado pelo cliente",
             "informado_validado": "Informado, retirando benefícios sem lastro"}
POLITICA_LEGADA = {"regra": "sistema", "cadastro": "informado", "cadastro_validado": "informado_validado"}
PARAMETROS = [("parametros_anos.csv", "Cronograma por ano", "CBS, IBS, fator do ICMS e vigência de PIS/COFINS, IPI e IS de 2025 a 2033"),
              ("grupos_cclasstrib.csv", "Grupos de cClassTrib", "Redução de cada cClassTrib, anexo e artigo da LC 214/2025"),
              ("regras_anexos_ncm.csv", "Regras NCM → cClassTrib", "Enquadramento previsto por NCM nos Anexos (validação dos benefícios)"),
              ("imposto_seletivo.csv", "Imposto Seletivo", "Categorias, NCMs e alíquotas hipotéticas do IS"),
              ("cfop_compras.csv", "CFOPs de compra", "CFOPs das entradas que formam o custo médio"),
              ("cst_pis_cofins.csv", "CST de PIS/COFINS", "CSTs que geram ou não crédito (sem crédito, o valor fica no custo)"),
              ("parametros_gerais.csv", "Parâmetros gerais", "Alíquotas de referência, política padrão, anualização e formato dos CSV")]

MANUAL_DOCS = [
    ("Entradas — notas de compra", "OBRIGATÓRIO", ".xlsx, .xls ou .csv (pode ser um arquivo por mês)",
     "Uma linha por nota x item, com Loja (ou CNPJ da Loja), Data de Entrada (recomendada), Código do Item, CFOP, CST PIS/COFINS, "
     "Quantidade, Valor Líquido, ICMS, PIS e COFINS.",
     "Forma o custo médio de compra de cada item (por loja e, se faltar, a média da empresa).",
     "Sem custo não há margem: as vendas sem compra localizada ficam fora da análise (aba Cobertura de custo)."),
    ("Saídas — vendas", "OBRIGATÓRIO", ".xlsx, .xls ou .csv",
     "Vendas do período por loja x item (ex.: itens do SPED consolidados), com Loja (ou CNPJ da Loja), Período (mês), UF, Quantidade, "
     "Valor do Item, ICMS, PIS e COFINS. Use o mesmo identificador de loja das Entradas.",
     "É a receita que vai ser projetada ano a ano, com o preço ao consumidor constante.",
     "Sem vendas não há simulação."),
    ("Cadastro — cClassTrib informado pelo cliente", "OPCIONAL", ".xlsx, .xls ou .csv",
     "Um item por linha, com NCM, CST e cClassTrib do IBS/CBS que a empresa pretende praticar.",
     "Sem ele, o próprio sistema monta o cadastro a partir das Saídas (descrição e NCM) e enquadra cada item pela tabela de regras "
     "da NCM. Com ele, o cClassTrib informado é comparado com o do sistema (oportunidades, riscos e divergências).",
     "Item sem regra para a NCM fica na alíquota padrão — revise a tabela de regras na aba Parâmetros."),
]
MANUAL_PROJETOS = [
    "Cada cliente é um projeto (lista à esquerda). Ao abrir, o painel volta no último projeto usado.",
    "As planilhas importadas são COPIADAS para a pasta 'Projetos do painel', ao lado do painel: o projeto continua completo "
    "mesmo que o arquivo original seja apagado ou movido.",
    "Renomear: botão 'Renomear' ou duplo clique no projeto.",
    "Tirar documentos: selecione e use 'Remover selecionados' (ou a tecla Delete); 'Limpar todos os documentos' esvazia o projeto.",
    "'Excluir projeto' apaga o projeto, as cópias e o banco. Os arquivos originais e os relatórios já exportados não são apagados.",
    "Modo escuro: chave no pé da lista de projetos. O relatório em Excel não muda de cor.",
]
MANUAL_PASSOS = [
    "Clique em '＋ Novo projeto' e informe o nome do cliente (ou só adicione os arquivos: sem projeto aberto, um novo é criado).",
    "Se o cliente ainda não mandou os dados, use 'Planilhas modelo…' para gerar as planilhas vazias com as colunas certas e as instruções.",
    "Na aba 1 · Documentos, clique em 'Adicionar pasta…' (ou 'Adicionar arquivos…'). O painel reconhece o tipo de cada planilha pelas "
    "colunas; a planilha modelo com as três abas vale pelos três tipos.",
    "Confira o checklist: Entradas e Saídas precisam estar com ✔ (o Cadastro é opcional). Duplo clique numa linha troca entre usar e ignorar.",
    "Colunas com outros nomes (ex.: FISI_ITE, FISI_DCR): o sistema sugere a coluna pelas palavras do nome e pelo conteúdo das 100 "
    "primeiras linhas. Arquivo 'não reconhecido': duplo clique para indicar o tipo e as colunas que faltam.",
    "Ao clicar em 'Processar', abre a conferência: o tipo de cada documento e a coluna usada em cada campo, com os primeiros valores. "
    "Confirme ou troque as colunas; a escolha fica gravada no projeto.",
    "Escolha a política do cClassTrib e clique em 'Processar'. O painel importa, valida os benefícios e projeta 2025 a 2033.",
    "Aba 2 · Benefícios: oportunidades (benefício previsto para a NCM e não usado), riscos (benefício sem lastro ou diferente do "
    "previsto), inconsistências e itens sem cadastro, com o faturamento envolvido.",
    "Aba 3 · Resultado: margem, carga e lucro bruto ano a ano, visões por grupo, UF e Imposto Seletivo, cobertura de custo e DRE.",
    "No rodapé do Resultado, escolha a pasta e o nome e clique em 'Exportar Excel'. A apresentação em PowerPoint (padrão BMS) "
    "sai junto, com o mesmo nome; desmarque a opção se não quiser. Marque 'Também gerar os CSVs' para levar as tabelas completas em CSV.",
]
MANUAL_POLITICAS = [
    "Enquadramento do sistema (padrão): o cClassTrib de cada item sai da tabela de regras pela NCM das vendas; NCM sem regra fica na alíquota padrão.",
    "cClassTrib informado pelo cliente: simula com o que a empresa informou (Cadastro); item sem informação usa o enquadramento do sistema.",
    "Informado, retirando benefícios sem lastro: como o anterior, mas benefício sem NCM correspondente na tabela volta para a alíquota padrão.",
]
MANUAL_DICAS = [
    "Os parâmetros (cronograma, alíquotas, regras) ficam na aba Parâmetros. Mudou um parâmetro, processe de novo: o painel avisa "
    "quando o resultado ficou desatualizado.",
    "As colunas são reconhecidas pelo nome, ignorando acentos e maiúsculas. Nomes alternativos aceitos estão em config/layouts.json.",
    "Arquivo 'não reconhecido': falta alguma coluna obrigatória. A observação diz qual.",
    "Feche o relatório no Excel antes de exportar de novo com o mesmo nome; arquivo aberto não pode ser substituído.",
    "Arquivos grandes: prefira .xlsx ou .csv; vários arquivos do mesmo tipo são lidos em paralelo.",
]

# Paletas iguais às do painel de IRPJ/CSLL (claro: cinzas e azul-marinho; escuro: grafite). As cores são globais do módulo e
# são trocadas por aplica_paleta() ANTES de montar a janela — trocar o modo redesenha o painel.
PALETAS = {
    "claro": dict(
        AZUL="#14213D", AZUL_2="#22345A", AZUL_TXT="#14213D", AZUL_GRAF="#4A6A9B", DOURADO="#B8975A", DOURADO_CLARO="#E2C88F",
        VERDE="#2F7D4F", AMBAR="#B7791F", VERMELHO="#B42318", CINZA="#98A2B3",
        FUNDO="#F2F4F7", SUP="#FFFFFF", SUP_2="#F2F4F7", SUP_3="#FAFBFC", BORDA="#E4E7EC", BORDA_FORTE="#D0D5DD",
        TEXTO="#1D2939", TEXTO2="#667085", TEXTO_3="#344054", TEXTO_FRACO="#B4BAC4", LATERAL="#0F1A2E",
        NEUTRO="#E4E7EC", HOVER="#ECEFF3", SELECAO="#DCE4F0",
        AVISO_BG="#FBF1DD", AVISO_FG="#8A5A00", AVISO_BORDA="#E9C98B",
        OK_BG="#E3EFE7", OK_FG="#2F6B45", ERRO_BG="#FBE7E5", ERRO_FG="#9B2C22", INFO_BG="#E6ECF5", INFO_FG="#22345A",
        LOG_BG="#FAFBFC"),
    "escuro": dict(
        AZUL="#2B4C7E", AZUL_2="#355D99", AZUL_TXT="#8FB4E8", AZUL_GRAF="#6F95CF", DOURADO="#C9A86A", DOURADO_CLARO="#E8CF98",
        VERDE="#5CB878", AMBAR="#E0A43A", VERMELHO="#F07167", CINZA="#6B7685",
        FUNDO="#12171F", SUP="#1B222C", SUP_2="#232B37", SUP_3="#1F2731", BORDA="#2E3846", BORDA_FORTE="#3B4656",
        TEXTO="#E6EAF0", TEXTO2="#9AA4B2", TEXTO_3="#C9D1DC", TEXTO_FRACO="#59636F", LATERAL="#0B0F15",
        NEUTRO="#2B3442", HOVER="#2A3340", SELECAO="#2F4A70",
        AVISO_BG="#3A3020", AVISO_FG="#F0C36D", AVISO_BORDA="#6B5524",
        OK_BG="#1E3A2A", OK_FG="#7FD39A", ERRO_BG="#3D2224", ERRO_FG="#F49A92", INFO_BG="#22324A", INFO_FG="#9EC0EE",
        LOG_BG="#161C25"),
}
MODO = "claro"


def aplica_paleta(modo):
    """Troca as cores globais do painel (chamar antes de criar a janela)."""
    global MODO, COR_NECESSIDADE
    MODO = modo if modo in PALETAS else "claro"
    globals().update(PALETAS[MODO])
    COR_NECESSIDADE = {"OBRIGATÓRIO": VERMELHO, "RECOMENDADO": AMBAR, "OPCIONAL": VERDE}


aplica_paleta("claro")
PASSOS = ("Documentos", "Processar", "Resultado", "Exportar")


def aplica_tema(raiz):
    """Visual do painel conforme a paleta ativa (aplica_paleta): claro = cinzas e azul-marinho; escuro = grafite."""
    raiz.configure(bg=FUNDO)
    for w in ("Label", "Checkbutton", "Frame", "Radiobutton"):
        raiz.option_add(f"*{w}.background", FUNDO)
    raiz.option_add("*foreground", TEXTO)
    raiz.option_add("*insertBackground", TEXTO)
    raiz.option_add("*Checkbutton.selectColor", SUP)
    raiz.option_add("*Checkbutton.activeForeground", TEXTO)
    raiz.option_add("*TCombobox*Listbox.background", SUP)
    raiz.option_add("*TCombobox*Listbox.foreground", TEXTO)
    raiz.option_add("*TCombobox*Listbox.selectBackground", SELECAO)
    raiz.option_add("*TCombobox*Listbox.selectForeground", TEXTO)
    st = ttk.Style(raiz)
    st.theme_use("clam")
    st.configure(".", background=FUNDO, foreground=TEXTO, font=("Segoe UI", 9), bordercolor=BORDA, lightcolor=FUNDO,
                 darkcolor=BORDA, troughcolor=FUNDO, focuscolor=AZUL_2)
    st.configure("TFrame", background=FUNDO)
    st.configure("TLabel", background=FUNDO, foreground=TEXTO)
    st.configure("TLabelframe", background=FUNDO, bordercolor=BORDA, relief="solid")
    st.configure("TLabelframe.Label", background=FUNDO, foreground=AZUL_TXT, font=("Segoe UI", 9, "bold"))
    st.configure("TNotebook", background=FUNDO, borderwidth=0, tabmargins=(0, 4, 0, 0))
    st.configure("TNotebook.Tab", background=NEUTRO, foreground=TEXTO2, padding=(16, 7), borderwidth=0,
                 font=("Segoe UI", 9, "bold"))
    st.map("TNotebook.Tab", background=[("selected", SUP), ("active", HOVER)],
           foreground=[("selected", AZUL_TXT), ("active", TEXTO)])
    st.configure("TButton", background=SUP, foreground=TEXTO, bordercolor=BORDA_FORTE, padding=(10, 4), relief="flat")
    st.map("TButton", background=[("active", SUP_2), ("disabled", SUP_3)], foreground=[("disabled", BORDA_FORTE)])
    st.configure("Treeview", background=SUP, fieldbackground=SUP, foreground=TEXTO, rowheight=24, borderwidth=0,
                 bordercolor=BORDA)
    st.configure("Treeview.Heading", background=SUP_2, foreground=TEXTO2, font=("Segoe UI", 8, "bold"),
                 relief="flat", padding=(6, 5), bordercolor=BORDA)
    st.map("Treeview", background=[("selected", SELECAO)], foreground=[("selected", TEXTO)])
    st.map("Treeview.Heading", background=[("active", NEUTRO)])
    st.configure("TEntry", fieldbackground=SUP, foreground=TEXTO, insertcolor=TEXTO, bordercolor=BORDA_FORTE, padding=4)
    st.configure("TCombobox", fieldbackground=SUP, foreground=TEXTO, background=SUP_2, bordercolor=BORDA_FORTE,
                 arrowcolor=TEXTO2, selectbackground=SUP, selectforeground=TEXTO)
    st.map("TCombobox", fieldbackground=[("readonly", SUP)], foreground=[("readonly", TEXTO)],
           selectbackground=[("readonly", SUP)], selectforeground=[("readonly", TEXTO)])
    st.configure("TCheckbutton", background=FUNDO, foreground=TEXTO, indicatorbackground=SUP, indicatorforeground=TEXTO)
    st.map("TCheckbutton", background=[("active", FUNDO)], indicatorbackground=[("selected", SUP), ("active", SUP_2)])
    st.configure("Vertical.TScrollbar", background=BORDA_FORTE, troughcolor=FUNDO, bordercolor=FUNDO, arrowcolor=TEXTO2,
                 gripcount=0)
    st.configure("TSeparator", background=BORDA)
    st.configure("Horizontal.TProgressbar", background=AZUL_GRAF, troughcolor=NEUTRO, bordercolor=NEUTRO,
                 lightcolor=AZUL_GRAF, darkcolor=AZUL_GRAF)


def fmt_num(v, casas=2):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_rs(v):
    if v is None:
        return "–"
    return ("−R$ " if v < -0.005 else "R$ ") + fmt_num(abs(v))


def fmt_pct(v, sinal=False):
    if v is None:
        return "–"
    return (("+" if v > 0 else "−" if v < 0 else "") if sinal else ("−" if v < 0 else "")) + fmt_num(abs(100 * v), 1) + "%"


def fmt_int(v):
    return fmt_num(v or 0, 0)


def data_iso_br(t):
    """'2026-10-27T11:30:05' -> '27/10/2026 às 11:30'."""
    d, _, h = (t or "").partition("T")
    a, m, dd = (d.split("-") + ["", "", ""])[:3]
    return f"{dd}/{m}/{a} às {h[:5]}" if h else f"{dd}/{m}/{a}"


def python_console():
    """python.exe ao lado do executável atual. Quando o painel roda com pythonw.exe (atalho), as tarefas rodam com python.exe e
    CREATE_NO_WINDOW: o stdout do subprocesso fica garantido para o log e o ProcessPoolExecutor da leitura não depende do pythonw."""
    exe = sys.executable
    if os.path.basename(exe).lower() == "pythonw.exe":
        alt = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.exists(alt):
            return alt
    return exe


def assinatura_parametros():
    """Muda quando qualquer arquivo da pasta config/ muda (o resultado processado fica desatualizado). Os despesas_*.csv são do
    módulo 2 (resultado completo) e não mudam o processamento de vendas e compras: ficam fora."""
    h = hashlib.sha1()
    for nome in sorted(os.listdir(PASTA_CONFIG)):
        if nome.startswith("despesas_"):
            continue
        try:
            with open(os.path.join(PASTA_CONFIG, nome), "rb") as f:
                h.update(nome.encode() + f.read())
        except OSError:
            continue
    return h.hexdigest()[:16]


# ---------------------------------------------------------------------------------------------------------
# projetos (um por cliente): pasta "Projetos do painel/<id>/" com projeto.json, as cópias das planilhas e o banco
# ---------------------------------------------------------------------------------------------------------
def _agora():
    return datetime.now().isoformat(timespec="seconds")


def lista_projetos():
    out = []
    if not os.path.isdir(PROJETOS):
        return out
    for d in os.listdir(PROJETOS):
        try:
            with open(os.path.join(PROJETOS, d, "projeto.json"), encoding="utf-8") as f:
                out.append(json.load(f))
        except Exception:
            continue
    return sorted(out, key=lambda p: p.get("nome", "").lower())


def pasta_projeto(proj):
    return os.path.join(PROJETOS, proj["id"])


def pasta_arquivos(proj):
    return os.path.join(pasta_projeto(proj), "arquivos")


def cria_projeto(nome="Novo projeto"):
    base = datetime.now().strftime("%Y%m%d-%H%M%S")
    pid, n = base, 2
    while os.path.exists(os.path.join(PROJETOS, pid)):
        pid, n = f"{base}-{n}", n + 1
    proj = dict(id=pid, nome=nome, criado=_agora(), atualizado=_agora(), itens=[], politica="sistema",
                pasta_saida="", nome_arquivo="", ultimo_relatorio="")
    os.makedirs(pasta_projeto(proj), exist_ok=True)   # os arquivos não são copiados: os dados vão para o dados.db do projeto
    grava_projeto(proj)
    return proj


def grava_projeto(proj):
    proj["atualizado"] = _agora()
    os.makedirs(pasta_projeto(proj), exist_ok=True)
    destino = os.path.join(pasta_projeto(proj), "projeto.json")
    tmp = destino + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(proj, f, ensure_ascii=False, indent=1)
    os.replace(tmp, destino)


def itens_do_projeto(proj):
    """Itens com o caminho do arquivo (o original; projetos antigos: a cópia na pasta do projeto).

    Documento já importado continua no projeto mesmo que o arquivo tenha mudado de lugar (os dados estão no dados.db).
    Devolve (itens, nomes que sumiram)."""
    itens, sumiram = [], []
    for it in proj.get("itens", []):
        copia = os.path.join(pasta_arquivos(proj), it.get("arquivo", "")) if it.get("arquivo") else ""
        p = copia if copia and os.path.exists(copia) else it.get("origem", "")
        if p and (os.path.exists(p) or it.get("doc_ids")):
            itens.append(dict(it, path=p))
        else:
            sumiram.append(it.get("arquivo") or p)
    return itens, sumiram


def dentro_do_projeto(proj, caminho):
    """O arquivo é uma cópia na pasta do projeto (projetos antigos)? Só essas podem ser apagadas ao remover o documento."""
    try:
        return os.path.commonpath([os.path.abspath(caminho), os.path.abspath(pasta_arquivos(proj))]) == os.path.abspath(pasta_arquivos(proj))
    except ValueError:
        return False


def classifica(path):
    from simulador.reconhecimento import reconhecer
    r = reconhecer(path)
    return dict(path=path, tipos=r["tipos"], obs=r["obs"], usar=bool(r["tipos"]), provavel=r.get("provavel", ""))


def nome_relatorio(nome):
    limpo = "".join(c for c in nome if c not in '\\/:*?"<>|').strip() or "Cliente"
    return f"Simulação Reforma Tributária - {limpo}.xlsx"


def define_identidade_janela(janela):
    """Grava na janela o AppUserModelID, o comando para reabrir e o ícone. O Python da Microsoft Store é um app
    empacotado: sem isso a barra de tarefas mostra o ícone do Python em vez do ícone do painel."""
    try:
        import uuid
        from ctypes import POINTER, Structure, byref, c_ubyte, c_ulong, c_ushort, c_void_p, c_wchar_p, cast, memmove

        class GUID(Structure):
            _fields_ = [("a", c_ulong), ("b", c_ushort), ("c", c_ushort), ("d", c_ubyte * 8)]

        class PROPERTYKEY(Structure):
            _fields_ = [("fmtid", GUID), ("pid", c_ulong)]

        class PROPVARIANT(Structure):
            _fields_ = [("vt", c_ushort), ("r1", c_ushort), ("r2", c_ushort), ("r3", c_ushort), ("p", c_wchar_p), ("pad", c_void_p)]

        def guid(s):
            g = GUID()
            memmove(byref(g), uuid.UUID(s).bytes_le, 16)
            return g

        hwnd = int(janela.wm_frame(), 16)
        ps = c_void_p()
        iid = guid("886d8eeb-8cf2-4446-8d02-cdba1dbdcf99")  # IPropertyStore
        if ctypes.windll.shell32.SHGetPropertyStoreForWindow(hwnd, byref(iid), byref(ps)) != 0:
            return
        vtbl = cast(cast(ps, POINTER(c_void_p))[0], POINTER(c_void_p))
        set_value = ctypes.WINFUNCTYPE(ctypes.c_long, c_void_p, POINTER(PROPERTYKEY), POINTER(PROPVARIANT))(vtbl[6])
        commit = ctypes.WINFUNCTYPE(ctypes.c_long, c_void_p)(vtbl[7])
        release = ctypes.WINFUNCTYPE(c_ulong, c_void_p)(vtbl[2])
        fmt = "9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"   # PKEY_AppUserModel_*
        pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        valores = {2: f'"{pyw}" "{os.path.abspath(__file__)}"',   # RelaunchCommand
                   3: f"{ICONE},0",                                # RelaunchIconResource
                   4: "Simulador Reforma Tributária",              # RelaunchDisplayNameResource
                   5: APP_ID}                                      # ID (gravado por último)
        for pid, val in valores.items():
            set_value(ps, byref(PROPERTYKEY(guid(fmt), pid)), byref(PROPVARIANT(31, 0, 0, 0, val, None)))
        commit(ps)
        release(ps)
    except Exception:
        pass


# ---------------------------------------------------------------------------------------------------------
# janela
# ---------------------------------------------------------------------------------------------------------
class Conferencia(tk.Toplevel):
    """Conferência dos documentos antes de importar: tipo de cada arquivo e coluna usada para cada campo do layout.

    As colunas vêm do reconhecimento automático (nome, sugestão pelas palavras do nome ou conteúdo das 100 primeiras linhas);
    o usuário confirma ou troca. A escolha fica no projeto (item["mapeamento"][tipo]) e vale na importação.
    """

    NAO_USAR = "(não usar)"
    ROTULO_ORIGEM = {"nome": "✔ nome", "sugestão": "≈ sugestão", "conteúdo": "≈ conteúdo", "usuário": "✎ escolhida"}

    def __init__(self, painel, itens, foco=None, ao_confirmar=None):
        super().__init__(painel)
        self.painel, self.itens, self.ao_confirmar = painel, itens, ao_confirmar
        self.title("Conferência das colunas antes de importar")
        self.configure(bg=FUNDO)
        self.geometry("1320x680")
        self.transient(painel)
        from simulador.config import Configuracao
        self.layouts = Configuracao().layouts()
        self.det = {}        # (índice, tipo) -> detalhar()
        self.trab = {}       # índice -> {"tipo", "usar", "mapa"}
        for i, it in enumerate(itens):
            tipo = (it.get("tipos") or [it.get("provavel") or ""])[0]
            self.trab[i] = dict(tipo=tipo, usar=bool(it.get("usar")) or (it is foco), modelo=len(it.get("tipos") or []) > 1,
                                mapa=dict((it.get("mapeamento") or {}).get(tipo, {})))
        self._monta()
        self.atual = None
        alvo = next((i for i, it in enumerate(itens) if it is foco), 0) if itens else None
        self._carrega_todos()
        if alvo is not None:
            self.lista.selection_set(str(alvo))
            self.lista.see(str(alvo))
        self.grab_set()

    # ---------------- montagem
    def _monta(self):
        topo = ttk.Frame(self, padding=(12, 10, 12, 4))
        topo.pack(fill="x")
        ttk.Label(topo, text="Confira o tipo de cada documento e as colunas que serão importadas – só elas vão para o banco do projeto",
                  font=("Segoe UI", 12, "bold")).pack(anchor="w")
        ttk.Label(topo, text="✔ nome = coluna com o nome do modelo   ·   ≈ sugestão / conteúdo = identificada pelo sistema, confira   ·   "
                             "✎ escolhida por você   ·   * obrigatória", foreground=TEXTO2).pack(anchor="w", pady=(2, 0))
        corpo = ttk.Frame(self, padding=(12, 6))
        corpo.pack(fill="both", expand=True)
        esq = ttk.Frame(corpo)
        esq.pack(side="left", fill="y")
        self.lista = ttk.Treeview(esq, columns=("arquivo", "tipo", "situacao"), show="headings", selectmode="browse", height=18)
        for c, t, w in (("arquivo", "Arquivo", 210), ("tipo", "Tipo", 70), ("situacao", "Situação", 180)):
            self.lista.heading(c, text=t)
            self.lista.column(c, width=w, anchor="w")
        self.lista.tag_configure("falta", foreground=VERMELHO)
        self.lista.tag_configure("off", foreground=TEXTO_FRACO)
        self.lista.pack(fill="y", expand=True)
        self.lista.bind("<<TreeviewSelect>>", lambda e: self._seleciona())
        for i, it in enumerate(self.itens):
            self.lista.insert("", "end", iid=str(i), values=(os.path.basename(it["path"]), "", "lendo…"))

        caderno = ttk.Notebook(corpo)
        caderno.pack(side="left", fill="both", expand=True, padx=(14, 0))
        dir_ = ttk.Frame(caderno, padding=(8, 8, 0, 0))
        caderno.add(dir_, text="  Colunas do documento  ")
        self.caderno = caderno
        cab = ttk.Frame(dir_)
        cab.pack(fill="x")
        ttk.Label(cab, text="Tipo do documento:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.var_tipo = tk.StringVar()
        self.cb_tipo = ttk.Combobox(cab, textvariable=self.var_tipo, state="readonly", width=18,
                                    values=[TIPOS_DOC[t] for t in TIPOS_DOC] + ["Não usar"])
        self.cb_tipo.pack(side="left", padx=8)
        self.cb_tipo.bind("<<ComboboxSelected>>", lambda e: self._troca_tipo())
        ttk.Button(cab, text="Sugerir de novo", command=self._sugere_de_novo).pack(side="left")
        self.lbl_aba = ttk.Label(cab, text="", foreground=TEXTO2)
        self.lbl_aba.pack(side="left", padx=10)
        moldura = ttk.Frame(dir_)
        moldura.pack(fill="both", expand=True, pady=(8, 0))
        self.cv = tk.Canvas(moldura, highlightthickness=0, background=FUNDO)
        sb = ttk.Scrollbar(moldura, orient="vertical", command=self.cv.yview)
        self.grade = ttk.Frame(self.cv)
        self.grade.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
        self.cv.create_window((0, 0), window=self.grade, anchor="nw")
        self.cv.configure(yscrollcommand=sb.set)
        self.cv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.bind("<MouseWheel>", lambda e: self.cv.yview_scroll(int(-e.delta / 120), "units"))   # só nesta janela

        rod = ttk.Frame(self, padding=(12, 6, 12, 12))
        rod.pack(fill="x")
        self.lbl_resumo = ttk.Label(rod, text="", foreground=TEXTO2)
        self.lbl_resumo.pack(side="left")
        ttk.Button(rod, text="Cancelar", command=self._fecha).pack(side="right")
        texto = "✔  Confirmar e importar" if self.ao_confirmar else "✔  Confirmar"
        self.btn_ok = tk.Button(rod, text=texto, command=self._confirma, bg=AZUL, fg="white", activebackground=AZUL_2,
                                activeforeground="white", disabledforeground="#8A9BB8", bd=0, relief="flat",
                                font=("Segoe UI", 10, "bold"), padx=16, pady=4, cursor="hand2")
        self.btn_ok.pack(side="right", padx=8)
        self.protocol("WM_DELETE_WINDOW", self._fecha)

    # ---------------- dados
    def _detalhe(self, i):
        t = self.trab[i]
        if not t["tipo"] or t["modelo"]:
            return None
        k = (i, t["tipo"])
        if k not in self.det:
            from simulador.reconhecimento import detalhar
            try:
                self.det[k] = detalhar(self.itens[i]["path"], t["tipo"], mapa_fixo=t["mapa"] or None)
            except Exception as e:  # noqa: BLE001
                self.det[k] = dict(aba="", abas=0, cabecalho=[], amostra={}, mapa={}, origem={}, faltando=[], erro=str(e))
            d = self.det[k]
            if not t["mapa"]:                                   # ponto de partida: o reconhecimento automático
                t["mapa"] = dict(d["mapa"])
                t["origem"] = dict(d["origem"])
            else:
                t["origem"] = {c: ("usuário" if c in t["mapa"] else o) for c, o in d["origem"].items()}
                t["origem"].update({c: "usuário" for c, v in t["mapa"].items() if v})
        return self.det[k]

    def _faltando(self, i):
        t = self.trab[i]
        if not t["usar"] or t["modelo"]:
            return []
        campos = self.layouts[t["tipo"]]["campos"] if t["tipo"] in self.layouts else {}
        m = {c: v for c, v in t["mapa"].items() if v}
        nome = (self.det.get((i, t["tipo"])) or {}).get("periodo_nome")   # mês pelo nome supre a coluna de período
        return [c for c, s in campos.items() if s.get("obrigatorio") and c not in m and s.get("alternativa") not in m
                and not (c == "periodo" and nome)]

    def _situacao(self, i):
        t = self.trab[i]
        if not t["usar"] or not t["tipo"]:
            return "— não usar", "off"
        if t["modelo"]:
            return "✔ planilha modelo", ""
        d = self.det.get((i, t["tipo"])) or {}
        if d.get("erro"):
            return "✖ não abriu: " + d["erro"][:40], "falta"
        falta = self._faltando(i)
        if falta:
            nomes = ", ".join(self.layouts[t["tipo"]]["campos"][c]["modelo"] for c in falta)
            return "✖ falta: " + nomes, "falta"
        if i in getattr(self, "copias", {}):
            return "⚠ igual a " + os.path.basename(self.itens[self.copias[i]]["path"])[:28], "falta"
        sug = sum(1 for c, o in t.get("origem", {}).items() if o in ("sugestão", "conteúdo") and t["mapa"].get(c))
        return (f"≈ {sug} sugestão(ões) – confira" if sug else "✔ ok"), ""

    def _carrega_todos(self):
        from simulador.reconhecimento import reconhecer
        for i in self.trab:
            self.lista.set(str(i), "situacao", "lendo…")
            self.update_idletasks()
            it, t = self.itens[i], self.trab[i]
            if not it.get("mapeamento") and not t["modelo"]:   # ainda não conferido: reconhece de novo com as regras atuais
                try:
                    r = reconhecer(it["path"])
                    novo = (r["tipos"] or [r.get("provavel") or ""])[0]
                    if novo and novo != t["tipo"]:
                        t.update(tipo=novo, mapa={}, origem={})
                    t["modelo"] = len(r["tipos"]) > 1
                except Exception:  # noqa: BLE001
                    pass
            self._detalhe(i)
            self._atualiza_linha(i)
        self._marca_copias()
        self._atualiza_resumo()

    def _marca_copias(self):
        """Documentos do mesmo tipo com as mesmas primeiras linhas: possível arquivo repetido (importação em dobro)."""
        self.copias = {}
        vistos = {}
        for i, t in self.trab.items():
            d = self.det.get((i, t["tipo"])) or {}
            if not t["usar"] or not d.get("amostra"):
                continue
            assin = (t["tipo"], d.get("dados"), tuple(tuple(map(str, d["amostra"].get(c, []))) for c in sorted(d["mapa"].values())))
            if assin in vistos:
                self.copias[i] = vistos[assin]
                self._atualiza_linha(i)
            else:
                vistos[assin] = i

    def _atualiza_linha(self, i):
        t = self.trab[i]
        tipo = "Modelo" if t["modelo"] else (TIPOS_DOC.get(t["tipo"], "?") if t["usar"] and t["tipo"] else "—")
        sit, tag = self._situacao(i)
        self.lista.item(str(i), values=(os.path.basename(self.itens[i]["path"]), tipo, sit), tags=(tag,) if tag else ())

    def _atualiza_resumo(self):
        usados = [i for i, t in self.trab.items() if t["usar"] and t["tipo"]]
        pend = [i for i in usados if self._faltando(i) or (self.det.get((i, self.trab[i]["tipo"])) or {}).get("erro")]
        tipos = {self.trab[i]["tipo"] for i in usados} | {x for i in usados if self.trab[i]["modelo"] for x in self.itens[i]["tipos"]}
        faltam = [TIPOS_DOC[t] for t in OBRIGATORIOS if t not in tipos]
        txt = f"{len(usados)} documento(s) em uso"
        if pend:
            txt += f"   ·   {len(pend)} com coluna obrigatória faltando"
        if faltam:
            txt += "   ·   falta documento de " + ", ".join(faltam)
        copias = [i for i in getattr(self, "copias", {}) if self.trab[i]["usar"]]
        if copias:
            txt += f"   ·   {len(copias)} possível(is) arquivo(s) repetido(s): marque 'Não usar' se for cópia"
        self.lbl_resumo.config(text=txt, foreground=VERMELHO if (pend or faltam) else TEXTO2)
        ok = not pend
        self.btn_ok.config(state="normal" if ok else "disabled", bg=AZUL if ok else CINZA, cursor="hand2" if ok else "arrow")

    # ---------------- painel de colunas
    def _seleciona(self):
        sel = self.lista.selection()
        if not sel:
            return
        self.atual = int(sel[0])
        t = self.trab[self.atual]
        self.var_tipo.set("Não usar" if not t["usar"] or not t["tipo"] else TIPOS_DOC.get(t["tipo"], ""))
        self.cb_tipo.config(state="disabled" if t["modelo"] else "readonly")
        self._desenha_campos()

    def _troca_tipo(self):
        i = self.atual
        if i is None:
            return
        t = self.trab[i]
        v = self.var_tipo.get()
        novo = next((k for k, n in TIPOS_DOC.items() if n == v), "")
        if not novo:
            t["usar"] = False
        else:
            if novo != t["tipo"]:
                t["tipo"], t["mapa"], t["origem"] = novo, dict((self.itens[i].get("mapeamento") or {}).get(novo, {})), {}
            t["usar"] = True
            self.config(cursor="watch"); self.update_idletasks()
            self._detalhe(i)
            self.config(cursor="")
        self._atualiza_linha(i)
        self._marca_copias()
        for k in self.trab:
            self._atualiza_linha(k)
        self._atualiza_resumo()
        self._desenha_campos()

    def _sugere_de_novo(self):
        """Descarta as colunas escolhidas/gravadas do documento e refaz a identificação automática."""
        i = self.atual
        if i is None or self.trab[i]["modelo"] or not self.trab[i]["tipo"]:
            return
        t = self.trab[i]
        t["mapa"], t["origem"] = {}, {}
        self.itens[i].get("mapeamento", {}).pop(t["tipo"], None)
        self.det.pop((i, t["tipo"]), None)
        self.config(cursor="watch"); self.update_idletasks()
        self._detalhe(i)
        self.config(cursor="")
        self._atualiza_linha(i)
        self._atualiza_resumo()
        self._desenha_campos()

    def _desenha_campos(self):
        for w in self.grade.winfo_children():
            w.destroy()
        i = self.atual
        t = self.trab[i]
        if t["modelo"]:
            self.lbl_aba.config(text="")
            ttk.Label(self.grade, text="Planilha no padrão do modelo: as colunas são lidas pelos nomes do modelo, sem conferência.",
                      foreground=TEXTO2).grid(row=0, column=0, sticky="w")
            return
        if not t["usar"] or not t["tipo"]:
            self.lbl_aba.config(text="")
            ttk.Label(self.grade, text="Documento fora da importação. Escolha o tipo acima para usar.", foreground=TEXTO2).grid(row=0, column=0, sticky="w")
            return
        d = self._detalhe(i)
        if d.get("erro"):
            ttk.Label(self.grade, text=f"Não consegui abrir o arquivo: {d['erro']}", foreground=VERMELHO).grid(row=0, column=0, sticky="w")
            return
        pn = d.get("periodo_arquivo")
        txt_nome = (f"   ·   período pelo nome: {self._mes_txt(pn['ini'])}" + (f" a {self._mes_txt(pn['fim'])}" if pn["fim"] != pn["ini"] else "")
                    if pn else "")
        if d.get("periodo_nome") and not t["mapa"].get("periodo"):
            txt_nome += "  (sem coluna de data: usa este mês)"
        self.lbl_aba.config(text=f"aba: {d['aba']}" + (f"  (de {d['abas']} abas; as demais com o mesmo cabeçalho também entram)" if d["abas"] > 1 else "")
                            + txt_nome)
        for j, (txt, w) in enumerate((("Campo", 28), ("Coluna da planilha", 26), ("Identificada por", 13), ("Primeiros valores", 40))):
            ttk.Label(self.grade, text=txt, font=("Segoe UI", 9, "bold"), width=w).grid(row=0, column=j, sticky="w", padx=4, pady=(0, 4))
        opcoes = [self.NAO_USAR] + d["cabecalho"]
        campos = self.layouts[t["tipo"]]["campos"]
        falta = set(self._faltando(i))
        for r, (campo, spec) in enumerate(campos.items(), start=1):
            nome = spec["modelo"] + (" *" if spec.get("obrigatorio") else "")
            if spec.get("alternativa"):
                nome += f"  (ou {campos[spec['alternativa']]['modelo']})"
            ttk.Label(self.grade, text=nome, foreground=VERMELHO if campo in falta else TEXTO).grid(row=r, column=0, sticky="w", padx=4)
            var = tk.StringVar(value=t["mapa"].get(campo) or self.NAO_USAR)
            cb = ttk.Combobox(self.grade, textvariable=var, values=opcoes, state="readonly", width=24)
            cb.grid(row=r, column=1, sticky="w", padx=4, pady=1)
            orig = t.get("origem", {}).get(campo, "") if t["mapa"].get(campo) else ""
            lb_o = ttk.Label(self.grade, text=self.ROTULO_ORIGEM.get(orig, ""), foreground=AMBAR if orig in ("sugestão", "conteúdo") else TEXTO2)
            lb_o.grid(row=r, column=2, sticky="w", padx=4)
            lb_a = ttk.Label(self.grade, text=self._amostra(d, t["mapa"].get(campo)), foreground=TEXTO2)
            lb_a.grid(row=r, column=3, sticky="w", padx=4)
            cb.bind("<<ComboboxSelected>>", lambda e, c=campo, v=var: self._escolhe(c, v.get()))

    @staticmethod
    def _amostra(d, col):
        if not col:
            return ""
        def fmt(v):
            if hasattr(v, "strftime"):
                return v.strftime("%d/%m/%Y")
            return str(v).strip()
        vals = [fmt(v) for v in d["amostra"].get(col, []) if v not in (None, "") and str(v) != "nan"][:3]
        txt = "  |  ".join(vals)
        return txt[:60] + ("…" if len(txt) > 60 else "")

    def _escolhe(self, campo, valor):
        t = self.trab[self.atual]
        col = "" if valor == self.NAO_USAR else valor
        if col:
            for k in [k for k, v in t["mapa"].items() if v == col and k != campo]:   # uma coluna serve a um campo só
                t["mapa"][k] = ""
                t.setdefault("origem", {}).pop(k, None)
        t["mapa"][campo] = col
        t.setdefault("origem", {})[campo] = "usuário"
        self._atualiza_linha(self.atual)
        self._atualiza_resumo()
        self._desenha_campos()

    @staticmethod
    def _mes_txt(p):
        meses = ("jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez")
        return f"{meses[int(p[5:7]) - 1]}/{p[:4]}" if len(p) == 7 and p[4] == "-" else (p or "sem data")

    # ---------------- saída
    def _confirma(self):
        for i, t in self.trab.items():
            it = self.itens[i]
            if t["modelo"]:
                continue
            if t["usar"] and t["tipo"]:
                it["tipos"] = [t["tipo"]]
                it["usar"] = True
                campos = self.layouts[t["tipo"]]["campos"]
                it.setdefault("mapeamento", {})[t["tipo"]] = {c: t["mapa"].get(c, "") or "" for c in campos}
                it["obs"] = f"colunas conferidas ({sum(1 for v in it['mapeamento'][t['tipo']].values() if v)} campos)"
                it.pop("provavel", None)
            else:
                it["usar"] = False
        self.painel._salva()
        self.painel._atualiza()
        self._fecha()
        if self.ao_confirmar:
            self.ao_confirmar()

    def _fecha(self):
        self.grab_release()
        self.destroy()


class SelecaoPeriodos(tk.Toplevel):
    """Meses das Saídas a simular (do banco do projeto, consulta instantânea). As compras só servem de base de custo:
    todas as que estão no banco, até o mês de cada venda, entram no custo, qualquer que seja o mês escolhido."""

    def __init__(self, painel, doc_ids, ao_confirmar):
        super().__init__(painel)
        self.painel, self.ao_confirmar = painel, ao_confirmar
        self.title("Meses a processar")
        self.configure(bg=FUNDO)
        self.geometry("900x560")
        self.transient(painel)
        from simulador import documentos
        r = documentos.resumo_meses(pasta_projeto(painel.proj), doc_ids)
        sai = r[r["tipo"] == "saidas"].set_index("periodo")
        ent = r[r["tipo"] == "entradas"].set_index("periodo")
        meses_e = sorted(p for p in ent.index if len(p) == 7)
        topo = ttk.Frame(self, padding=(12, 10, 12, 4))
        topo.pack(fill="x")
        ttk.Label(topo, text="Escolha os meses de VENDAS a simular", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        cobre = (f"Compras no banco: {Conferencia._mes_txt(meses_e[0])} a {Conferencia._mes_txt(meses_e[-1])}"
                 f" ({int(ent['linhas'].sum()):,} linhas)".replace(",", ".")) if meses_e else "Nenhuma compra no banco"
        ttk.Label(topo, text=cobre + " – todas servem só para levantar o custo das mercadorias vendidas: o custo de cada venda vem da "
                         "compra do mesmo mês ou da mais recente antes dela.", foreground=TEXTO2, wraplength=860, justify="left").pack(anchor="w", pady=(4, 0))
        quadro = ttk.Frame(self, padding=(12, 6))
        quadro.pack(fill="both", expand=True)
        cols = (("marca", "", 40), ("mes", "Mês", 90), ("linhas", "Vendas (linhas)", 130), ("receita", "Receita bruta", 160),
                ("compras", "Compras no mês (linhas)", 170), ("custo", "Custo a partir de", 230))
        self.tv = ttk.Treeview(quadro, columns=[c for c, _, _ in cols], show="headings", height=16)
        for c, t, w in cols:
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor="center" if c == "marca" else ("w" if c in ("mes", "custo") else "e"))
        sb = ttk.Scrollbar(quadro, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.marcados = {}
        for p in sorted(sai.index, key=lambda x: (x == "", x)):
            antes = [m for m in meses_e if m <= p] if p else []
            origem_custo = ("compras do próprio mês" if p in ent.index else
                            (f"compra mais recente (até {Conferencia._mes_txt(antes[-1])})" if antes else "⚠ sem compra até este mês"))
            self.marcados[p] = True
            self.tv.insert("", "end", iid=p or "_sem_data", values=(
                "☑", Conferencia._mes_txt(p), f"{int(sai.loc[p, 'linhas']):,}".replace(",", "."), fmt_rs(float(sai.loc[p, "valor"] or 0)),
                f"{int(ent.loc[p, 'linhas']):,}".replace(",", ".") if p in ent.index else "", origem_custo if p else "linhas sem data"))
        self.tv.bind("<Button-1>", self._clique)
        rod = ttk.Frame(self, padding=(12, 6, 12, 12))
        rod.pack(fill="x")
        ttk.Button(rod, text="Marcar todos", command=lambda: self._todos(True)).pack(side="left")
        ttk.Button(rod, text="Desmarcar todos", command=lambda: self._todos(False)).pack(side="left", padx=6)
        self.lbl = ttk.Label(rod, text="", foreground=TEXTO2)
        self.lbl.pack(side="left", padx=12)
        ttk.Button(rod, text="Cancelar", command=self.destroy).pack(side="right")
        self.btn = tk.Button(rod, text="▶  Processar meses marcados", command=self._ok, bg=AZUL, fg="white", activebackground=AZUL_2,
                             activeforeground="white", bd=0, relief="flat", font=("Segoe UI", 10, "bold"), padx=16, pady=4, cursor="hand2")
        self.btn.pack(side="right", padx=8)
        self._resumo()
        self.grab_set()

    def _clique(self, ev):
        iid = self.tv.identify_row(ev.y)
        if not iid:
            return
        p = "" if iid == "_sem_data" else iid
        self.marcados[p] = not self.marcados[p]
        self.tv.set(iid, "marca", "☑" if self.marcados[p] else "☐")
        self._resumo()

    def _todos(self, v):
        for p in self.marcados:
            self.marcados[p] = v
            self.tv.set(p or "_sem_data", "marca", "☑" if v else "☐")
        self._resumo()

    def _resumo(self):
        n = sum(self.marcados.values())
        self.lbl.config(text=f"{n} de {len(self.marcados)} mês(es) marcados")
        self.btn.config(state="normal" if n else "disabled", bg=AZUL if n else CINZA)

    def _ok(self):
        escolhidos = [p for p, v in self.marcados.items() if v]
        todos = len(escolhidos) == len(self.marcados)
        self.destroy()
        self.ao_confirmar(None if todos else [p for p in escolhidos if p])


class Painel(tk.Tk):
    def __init__(self):
        aplica_paleta(self._le_cfg().get("tema", "claro"))      # claro/escuro: antes de criar qualquer widget
        from collections import deque
        self._fila_imp = deque()            # documentos a importar para o dados.db, um por vez
        self._doc_importando = None
        super().__init__()
        aplica_tema(self)
        self.title("BMS — Simulador da Reforma Tributária")
        try:
            self.iconbitmap(default=ICONE)
            self._icone = tk.PhotoImage(file=ICONE_PNG)
            self.iconphoto(True, self._icone)
        except Exception:
            pass
        self.geometry(self._le_cfg().get("janela") or "1380x900")
        self.minsize(1200, 760)
        self.itens = []
        self.proj = None
        self.projetos = []
        self.resumo = None
        self._carregando = False
        self.fila = queue.Queue()
        self.processo = None
        self.cfg = self._le_cfg()
        self._monta_interface()
        self._recarrega_lista()
        ultimo = next((p for p in self.projetos if p["id"] == self.cfg.get("ultimo_projeto")), None)
        if ultimo or self.projetos:
            self.abre_projeto(ultimo or self.projetos[0])
        else:
            self._atualiza()
        self.update_idletasks()
        define_identidade_janela(self)
        self.after(150, self._le_fila)

    def _monta_interface(self):
        """Todo o conteúdo da janela, com as cores da paleta ativa. Trocar claro/escuro apaga e refaz só isto."""
        self._mostrado = None
        topo = ttk.Frame(self, padding=(12, 10, 12, 4))
        topo.pack(fill="x")
        ttk.Label(topo, text="Simulador da Reforma Tributária", font=("Segoe UI", 13, "bold")).pack(side="left")
        ttk.Label(topo, text="IBS/CBS por cClassTrib e Imposto Seletivo · 2025–2033", foreground=TEXTO2).pack(side="left", padx=10)
        passos = ttk.Frame(topo)
        passos.pack(side="right")
        self.lbl_passos = []
        for i, nome in enumerate(PASSOS):
            if i:
                ttk.Label(passos, text="  ›  ", foreground=TEXTO2).pack(side="left")
            lb = tk.Label(passos, text=f"{i + 1}  {nome}", font=("Segoe UI", 9, "bold"), padx=10, pady=3)
            lb.pack(side="left")
            self.lbl_passos.append(lb)

        self._monta_lateral()

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        aba = ttk.Frame(nb)
        aba_ben = ttk.Frame(nb)
        aba_res = ttk.Frame(nb)
        aba_par = ttk.Frame(nb)
        manual = ttk.Frame(nb)
        nb.add(aba, text="  1 · Documentos  ")
        nb.add(aba_ben, text="  2 · Benefícios  ")
        nb.add(aba_res, text="  3 · Resultado  ")
        nb.add(aba_par, text="  Parâmetros  ")
        nb.add(manual, text="  Manual  ")
        self.nb, self.aba_docs, self.aba_ben, self.aba_res, self.aba_par = nb, aba, aba_ben, aba_res, aba_par
        nb.bind("<<NotebookTabChanged>>", lambda e: self._atualiza_passos())   # parâmetros podem ter mudado no Excel

        # ---- cartão do cliente
        card = tk.Frame(aba, bg=AZUL, padx=18, pady=12)
        card.pack(fill="x", padx=12, pady=(12, 6))
        info = tk.Frame(card, bg=AZUL)
        info.pack(side="left", fill="x", expand=True)
        self.lbl_projeto = tk.Label(info, text="CLIENTE", bg=AZUL, fg="#9FB7E8", font=("Segoe UI", 8, "bold"))
        self.lbl_projeto.pack(anchor="w")
        self.lbl_cliente = tk.Label(info, text="Nenhum projeto aberto", bg=AZUL, fg="white", font=("Segoe UI", 17, "bold"),
                                    anchor="w", justify="left")
        self.lbl_cliente.pack(anchor="w", fill="x")
        self.lbl_cliente_sub = tk.Label(info, text="Crie um projeto ou adicione as planilhas do cliente.", bg=AZUL, fg="#D6E2FA",
                                        font=("Segoe UI", 10), anchor="w")
        self.lbl_cliente_sub.pack(anchor="w")
        botoes = tk.Frame(card, bg=AZUL)
        botoes.pack(side="right")
        for txt, cmd in (("📁  Adicionar pasta…", self.add_pasta), ("📄  Adicionar arquivos…", self.add_arquivos),
                         ("📋  Planilhas modelo…", self.gerar_modelos)):
            tk.Button(botoes, text=txt, command=cmd, bg=SUP, fg=AZUL_TXT, activebackground=HOVER, relief="flat",
                      font=("Segoe UI", 10, "bold"), padx=12, pady=5, cursor="hand2").pack(side="left", padx=(8, 0))

        # ---- checklist dos documentos
        check = ttk.LabelFrame(aba, text="Documentos do cliente", padding=(12, 6))
        check.pack(fill="x", padx=12, pady=6)
        self.linhas_check = {}
        for r, (tipo, rotulo, nec) in enumerate(CHECKLIST):
            ic = tk.Label(check, text="○", font=("Segoe UI Symbol", 15, "bold"), fg=CINZA, width=2)
            ic.grid(row=r, column=0, sticky="w")
            ttk.Label(check, text=rotulo, font=("Segoe UI", 10, "bold"), width=28).grid(row=r, column=1, sticky="w", padx=(2, 8))
            ttk.Label(check, text=nec, font=("Segoe UI", 8, "bold"), foreground=COR_NECESSIDADE[nec]).grid(row=r, column=2, sticky="w", padx=(0, 12))
            det = ttk.Label(check, text="", foreground=TEXTO2)
            det.grid(row=r, column=3, sticky="w", padx=(10, 0))
            self.linhas_check[tipo] = (ic, det)
        check.columnconfigure(3, weight=1)

        bar = ttk.Frame(aba, padding=(12, 4, 12, 0))
        bar.pack(fill="x")
        ttk.Label(bar, text="Arquivos importados", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Button(bar, text="Limpar todos os documentos", command=self.limpar).pack(side="right")
        ttk.Button(bar, text="Remover selecionados", command=self.remover).pack(side="right", padx=6)
        ttk.Button(bar, text="Conferir colunas…", command=self.conferir).pack(side="right", padx=(0, 6))
        ttk.Button(bar, text="Importar pendentes", command=self.importar_pendentes).pack(side="right", padx=(0, 6))
        ttk.Label(bar, text="duplo clique: usar / ignorar (não reconhecido: indicar colunas)   ·   Delete: remover",
                  foreground=TEXTO2).pack(side="right", padx=10)

        quadro = ttk.Frame(aba, padding=(12, 4))
        quadro.pack(fill="both", expand=True)
        cols = ("usar", "tipo", "arquivo", "obs")
        self.tree = ttk.Treeview(quadro, columns=cols, show="headings", selectmode="extended", height=6)
        for c, t, w in (("usar", "Usar", 50), ("tipo", "Tipo", 190), ("arquivo", "Arquivo", 430), ("obs", "Observação", 420)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="center" if c == "usar" else "w", stretch=c in ("arquivo", "obs"))
        self.tree.tag_configure("off", foreground=TEXTO_FRACO)
        sb = ttk.Scrollbar(quadro, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self.alterna)
        self.tree.bind("<Delete>", lambda e: self.remover())

        acoes = ttk.Frame(aba, padding=(12, 8, 12, 0))
        acoes.pack(fill="x")
        self.btn_processar = tk.Button(acoes, text="▶  Processar", command=self.processar, bg=AZUL, fg="white",
                                       activebackground=AZUL_2, activeforeground="white", disabledforeground="#8A9BB8", bd=0,
                                       relief="flat", font=("Segoe UI", 11, "bold"), padx=18, pady=4, cursor="hand2")
        self.btn_processar.pack(side="left")
        ttk.Label(acoes, text="Política do cClassTrib:").pack(side="left", padx=(16, 6))
        self.var_pol = tk.StringVar(value=POLITICAS["sistema"])
        cb = ttk.Combobox(acoes, textvariable=self.var_pol, values=list(POLITICAS.values()), state="readonly", width=42)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: (self._salva(), self._atualiza()))
        self.status = ttk.Label(acoes, text="", foreground=TEXTO2)
        self.status.pack(side="right")
        self.barra = ttk.Progressbar(acoes, length=180, mode="determinate", maximum=100)
        self.barra.pack(side="right", padx=10)

        log = ttk.Frame(aba, padding=(12, 6, 12, 12))
        log.pack(fill="both", expand=True)
        self.log = tk.Text(log, height=7, wrap="word", font=("Consolas", 9), background=LOG_BG, relief="flat",
                           highlightthickness=1, highlightbackground=BORDA)
        sl = ttk.Scrollbar(log, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=sl.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        sl.pack(side="right", fill="y")

        self.ben_conteudo = self._area_rolavel(aba_ben)
        self._monta_rodape_exportar(aba_res)
        self.res_conteudo = self._area_rolavel(aba_res)
        self._monta_parametros(aba_par)
        self._monta_manual(manual)

    def _area_rolavel(self, frame):
        corpo = ttk.Frame(frame)
        corpo.pack(fill="both", expand=True)
        cv = tk.Canvas(corpo, highlightthickness=0, background=FUNDO)
        sb = ttk.Scrollbar(corpo, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        cv.pack(side="left", fill="both", expand=True)
        conteudo = tk.Frame(cv, bg=FUNDO)
        jan = cv.create_window((0, 0), window=conteudo, anchor="nw")
        conteudo.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfigure(jan, width=e.width))
        rolar = lambda e: cv.yview_scroll(int(-e.delta / 120), "units")
        cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", rolar))
        cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))
        conteudo.canvas = cv
        return conteudo

    # ---------------- projetos
    def _monta_lateral(self):
        side = tk.Frame(self, bg=LATERAL, width=250)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        tk.Label(side, text="PROJETOS", bg=LATERAL, fg="#8A9BB8", font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=16, pady=(16, 8))
        tk.Button(side, text="＋  Novo projeto", command=self.novo_projeto, bg=AZUL_2, fg="white", activebackground="#2D4470",
                  activeforeground="white", relief="flat", font=("Segoe UI", 10, "bold"), pady=6, cursor="hand2",
                  bd=0).pack(fill="x", padx=14)
        self.lst_proj = tk.Listbox(side, font=("Segoe UI", 10), activestyle="none", borderwidth=0, highlightthickness=0,
                                   bg=LATERAL, fg="#C9D3E3", selectbackground="#22345A", selectforeground="white",
                                   exportselection=False)
        self.lst_proj.pack(fill="both", expand=True, padx=8, pady=12)
        self.lst_proj.bind("<<ListboxSelect>>", self._clique_projeto)
        self.lst_proj.bind("<Double-1>", lambda e: self.renomear_projeto())
        linha = tk.Frame(side, bg=LATERAL)
        linha.pack(fill="x", padx=14)
        for txt, cmd, cor in (("Renomear", self.renomear_projeto, "#C9D3E3"), ("Excluir projeto", self.excluir_projeto, "#F1998F")):
            tk.Button(linha, text=txt, command=cmd, bg=LATERAL, fg=cor, activebackground="#1A2740", activeforeground=cor,
                      relief="flat", bd=0, font=("Segoe UI", 9, "bold"), cursor="hand2", padx=6, pady=4).pack(side="left")
        tk.Label(side, text="Projetos e documentos ficam salvos\nao fechar o painel.", bg=LATERAL, fg="#6B7A93",
                 font=("Segoe UI", 8), justify="left").pack(anchor="w", padx=16, pady=(10, 8))
        chave = tk.Frame(side, bg=LATERAL, cursor="hand2")
        chave.pack(fill="x", padx=16, pady=(0, 16))
        rot = tk.Label(chave, text="☾  Modo escuro", bg=LATERAL, fg="#C9D3E3", font=("Segoe UI", 9, "bold"), cursor="hand2")
        rot.pack(side="left")
        cv = tk.Canvas(chave, width=38, height=20, bg=LATERAL, highlightthickness=0, cursor="hand2")
        cv.pack(side="right")
        ligado = MODO == "escuro"
        fundo, x = ("#4A6A9B", 28) if ligado else ("#3A465A", 10)
        cv.create_oval(1, 1, 19, 19, fill=fundo, outline=fundo)
        cv.create_oval(19, 1, 37, 19, fill=fundo, outline=fundo)
        cv.create_rectangle(10, 1, 28, 19, fill=fundo, outline=fundo)
        cv.create_oval(x - 7, 3, x + 7, 17, fill="white", outline="white")
        for w in (chave, rot, cv):
            w.bind("<Button-1>", lambda e: self.alterna_tema())

    def alterna_tema(self):
        """Troca claro/escuro sem fechar o painel: refaz o conteúdo da janela no mesmo projeto, aba e log."""
        if self._ocupado():
            return
        aba = self.nb.index(self.nb.select())
        log = self.log.get("1.0", "end-1c")
        if self.proj:
            self._salva()
        aplica_paleta("claro" if MODO == "escuro" else "escuro")
        self.cfg["tema"] = MODO
        self._grava_cfg()
        self.unbind_all("<MouseWheel>")
        for w in self.winfo_children():
            w.destroy()
        aplica_tema(self)
        self._monta_interface()
        self._recarrega_lista()
        proj = next((p for p in self.projetos if self.proj and p["id"] == self.proj["id"]), None)
        if proj:
            self.abre_projeto(proj)
            self._log_limpa()
            self._log(log + "\n" if log else "")
        else:
            self.proj, self.itens = None, []
            self._atualiza()
        self.nb.select(aba)

    def _recarrega_lista(self):
        self.projetos = lista_projetos()
        self.lst_proj.delete(0, "end")
        for p in self.projetos:
            self.lst_proj.insert("end", f"  {p['nome']}   ({len(p.get('itens', []))})")
        if self.proj:
            for i, p in enumerate(self.projetos):
                if p["id"] == self.proj["id"]:
                    self.lst_proj.selection_clear(0, "end")
                    self.lst_proj.selection_set(i)
                    self.lst_proj.see(i)

    def _ocupado(self):
        if self.processo:
            messagebox.showinfo("Aguarde", "Há um processamento ou exportação em andamento. Espere terminar.")
            return True
        return False

    def _clique_projeto(self, ev=None):
        sel = self.lst_proj.curselection()
        if not sel:
            return
        proj = self.projetos[sel[0]]
        if self.proj and proj["id"] == self.proj["id"]:
            return
        if self._ocupado():
            self._recarrega_lista()
            return
        self.abre_projeto(proj)

    def abre_projeto(self, proj):
        self._carregando = True
        try:
            self.proj = proj
            self.itens, sumiram = itens_do_projeto(proj)
            pol = POLITICA_LEGADA.get(proj.get("politica"), proj.get("politica"))
            self.var_pol.set(POLITICAS.get(pol, POLITICAS["sistema"]))
            self.var_pasta.set(proj.get("pasta_saida") or self.cfg.get("pasta_saida", PASTA))
            self.var_nome.set(proj.get("nome_arquivo") or nome_relatorio(proj["nome"]))
            ult = proj.get("ultimo_relatorio")
            self.btn_abrir.config(state="normal" if ult and os.path.exists(ult) else "disabled")
            self.status_exp.config(text=f"Último relatório: {os.path.basename(ult)}" if ult else "")
            self.status.config(text="")
            self.barra.config(value=0)
            self._le_resumo()
        finally:
            self._carregando = False
        self.cfg["ultimo_projeto"] = proj["id"]
        self._grava_cfg()
        self._salva()
        self._log_limpa()
        self._log(f"Projeto aberto: {proj['nome']}  ({len(self.itens)} documento(s))\n")
        for s in sumiram:
            self._log(f"  ! documento não encontrado na pasta do projeto, retirado: {s}\n")
        if proj.get("processado"):
            self._log(f"Processado em {data_iso_br(proj['processado']['em'])}.\n")
        self._mostrado = None
        self._atualiza()
        self._recarrega_lista()

    def novo_projeto(self):
        if self._ocupado():
            return
        nome = simpledialog.askstring("Novo projeto", "Nome do cliente:", parent=self)
        if nome is None:
            return
        self.abre_projeto(cria_projeto(nome.strip() or "Novo projeto"))

    def renomear_projeto(self):
        if not self.proj:
            return
        novo = simpledialog.askstring("Renomear projeto", "Nome do cliente:", initialvalue=self.proj["nome"], parent=self)
        if novo and novo.strip():
            if self.var_nome.get() == nome_relatorio(self.proj["nome"]):   # nome do relatório automático acompanha o projeto
                self.var_nome.set(nome_relatorio(novo.strip()))
            self.proj["nome"] = novo.strip()
            self._salva()
            self._atualiza()
            self._recarrega_lista()

    def excluir_projeto(self):
        if not self.proj or self._ocupado():
            return
        if not messagebox.askyesno("Excluir projeto",
                                   f"Excluir o projeto \"{self.proj['nome']}\", as cópias dos {len(self.itens)} documento(s) e o "
                                   "banco processado?\n\nOs arquivos originais e os relatórios já exportados NÃO são apagados.",
                                   icon="warning"):
            return
        shutil.rmtree(pasta_projeto(self.proj), ignore_errors=True)
        self.proj, self.itens, self.resumo = None, [], None
        self._recarrega_lista()
        if self.projetos:
            self.abre_projeto(self.projetos[0])
        else:
            self.cfg.pop("ultimo_projeto", None)
            self._grava_cfg()
            self.btn_abrir.config(state="disabled")
            self.status_exp.config(text="")
            self._log_limpa()
            self._atualiza()

    def _salva(self):
        if self._carregando or not self.proj:
            return
        p = self.proj
        p["itens"] = [{k: v for k, v in dict(it, arquivo=os.path.basename(it["path"])).items() if k != "path"} for it in self.itens]
        p["politica"] = self._politica()
        p["pasta_saida"] = self.var_pasta.get()
        p["nome_arquivo"] = self.var_nome.get()
        try:
            grava_projeto(p)
        except Exception as e:
            self.status.config(text=f"Não consegui salvar o projeto: {e}")

    def _politica(self):
        return next((k for k, v in POLITICAS.items() if v == self.var_pol.get()), "sistema")

    # ---------------- documentos
    def add_arquivos(self):
        ps = filedialog.askopenfilenames(title="Planilhas do cliente (Entradas, Saídas, Cadastro)",
                                         initialdir=self.cfg.get("pasta_entrada", PASTA),
                                         filetypes=[("Planilhas", "*.xlsx *.xlsm *.xls *.csv *.txt"), ("Todos os arquivos", "*.*")])
        if ps:
            self.cfg["pasta_entrada"] = os.path.dirname(ps[0])
            self._carrega(ps)

    def add_pasta(self):
        p = filedialog.askdirectory(title="Pasta com as planilhas do cliente", initialdir=self.cfg.get("pasta_entrada", PASTA))
        if not p:
            return
        self.cfg["pasta_entrada"] = p
        ps = [os.path.join(r, f) for r, _, fs in os.walk(p) if not os.path.normcase(r).startswith(os.path.normcase(PROJETOS))
              for f in fs if os.path.splitext(f)[1].lower() in EXTENSOES and not f.startswith("~$")]
        if not ps:
            messagebox.showinfo("Pasta vazia", "Nenhuma planilha (.xlsx, .xls, .csv) nessa pasta (veja a aba Manual).")
            return
        self._carrega(ps)

    def _carrega(self, paths):
        """Novos arquivos: reconhece o tipo, abre a conferência das colunas e, confirmado, importa para o banco do projeto."""
        if self._ocupado():
            return
        if not self.proj:
            nome = simpledialog.askstring("Novo projeto", "Nome do cliente:", parent=self)
            if nome is None:
                return
            self.abre_projeto(cria_projeto(nome.strip() or "Novo projeto"))
        ja_origem = {os.path.normcase(it.get("origem", "")) for it in self.itens}
        novos = [p for p in paths if os.path.normcase(p) not in ja_origem]
        repetidos = len(paths) - len(novos)
        novos_itens = []
        self.config(cursor="watch")
        try:
            for i, p in enumerate(novos, 1):
                self.status.config(text=f"Reconhecendo {i}/{len(novos)}: {os.path.basename(p)[:50]}")
                self.update()
                it = classifica(p)
                it["origem"] = p
                it["usar"] = bool(it["tipos"]) or bool(it.get("provavel"))
                self.itens.append(it)
                novos_itens.append(it)
                self._log(f"  {os.path.basename(p)}: {self._rotulo_tipo(it)}{'  ·  ' + it['obs'] if it['obs'] else ''}\n")
        finally:
            self.config(cursor="")
            self.status.config(text="")
        if repetidos:
            self._log(f"{repetidos} arquivo(s) já estavam no projeto.\n")
        self._atualiza()
        self._salva()
        self._recarrega_lista()
        if novos_itens:
            Conferencia(self, novos_itens, foco=novos_itens[0], ao_confirmar=lambda: self._importa_itens(novos_itens))

    # ---------------- importação para o banco do projeto (dados.db), um documento por vez
    def _importa_itens(self, itens, forcar=False):
        """Registra no dados.db e põe na fila de importação cada documento conferido (só o que mudou, salvo forcar=True)."""
        from simulador import documentos
        pasta = pasta_projeto(self.proj)
        situacao = self._situacao_docs()
        for it in itens:
            if not it.get("usar") or not it.get("tipos"):
                continue
            for tipo in it["tipos"]:
                mapa = (it.get("mapeamento") or {}).get(tipo, {})
                ja = (it.get("doc_ids") or {}).get(tipo)
                if (ja is not None and not forcar and (it.get("importado_com") or {}).get(tipo) == mapa
                        and situacao.get(ja, ("",))[0] == "importado"):
                    continue                                  # já importado com estas colunas (com erro: importa de novo)
                if ja is not None:
                    documentos.remover(pasta, ja)
                if not os.path.exists(it["path"]):
                    self._log(f"  ! arquivo não encontrado: {it['path']}\n")
                    continue
                doc = documentos.registrar(pasta, it["path"], tipo, mapa)
                it.setdefault("doc_ids", {})[tipo] = doc
                it.setdefault("importado_com", {})[tipo] = mapa
                self._fila_imp.append((doc, os.path.basename(it["path"]), tipo))
        self._salva()
        self._atualiza()
        self._importa_proximo()

    def importar_pendentes(self):
        """Documentos com tipo e colunas definidos, mas ainda não importados (ex.: projetos de versões anteriores)."""
        situacao = self._situacao_docs()
        pend = [it for it in self.itens if it.get("tipos") and it.get("usar")
                and (not it.get("doc_ids") or any(situacao.get(d, ("",))[0] != "importado" for d in it["doc_ids"].values()))]
        if not pend:
            messagebox.showinfo("Importar", "Não há documentos pendentes de importação.")
            return
        self._importa_itens(pend)

    def _importa_proximo(self):
        if self._ocupado() or not self._fila_imp:
            return
        doc, nome, tipo = self._fila_imp.popleft()
        self._doc_importando = doc
        self._log(f"Importando {nome} ({TIPOS_DOC.get(tipo, tipo)}) para o banco do projeto…\n")
        self._inicia("importar", [python_console(), "-m", "simulador.tarefas", "importar", pasta_projeto(self.proj), str(doc)])

    def _fim_importar(self, rc):
        self._doc_importando = None
        self.barra.config(value=0)
        self.status.config(text="Importado." if rc == 0 else "A importação falhou — veja o log.")
        self._atualiza()
        if self._fila_imp:
            self._importa_proximo()
        elif rc != 0:
            messagebox.showerror("Importar", "".join(self._buffer[-3:]).strip() or "A importação falhou.")

    def _situacao_docs(self):
        """{doc_id: (situacao, linhas)} do dados.db (consulta rápida)."""
        try:
            from simulador import documentos
            d = documentos.listar(pasta_projeto(self.proj))
            return {int(r.doc_id): (r.situacao, int(r.linhas or 0)) for r in d.itertuples()}
        except Exception:  # noqa: BLE001
            return {}

    def _obs_item(self, it, sit):
        if not it.get("tipos"):
            return it.get("obs") or "Não reconhecido – duplo clique para indicar o tipo e as colunas"
        ids = list((it.get("doc_ids") or {}).values())
        if not ids:
            return "não importado – duplo clique para conferir as colunas e importar"
        partes = []
        for d in ids:
            st, n = sit.get(d, ("?", 0))
            if d == getattr(self, "_doc_importando", None):
                partes.append("importando…")
            elif any(x[0] == d for x in self._fila_imp):
                partes.append("na fila de importação")
            elif st == "importado":
                partes.append(f"importado – {n:,} linhas".replace(",", "."))
            else:
                partes.append(st)
        return "  ·  ".join(partes)

    @staticmethod
    def _rotulo_tipo(it):
        return " + ".join(TIPOS_DOC[t] for t in it["tipos"]) if it["tipos"] else "Não reconhecido"

    def _apaga_itens(self, alvo):
        """Tira os documentos do projeto e as linhas deles do banco. O arquivo original NUNCA é apagado
        (só a cópia que projetos antigos guardavam na pasta do projeto)."""
        from simulador import documentos
        for it in alvo:
            for d in (it.get("doc_ids") or {}).values():
                try:
                    documentos.remover(pasta_projeto(self.proj), d)
                except Exception as e:  # noqa: BLE001
                    self._log(f"  ! não consegui tirar o documento {d} do banco: {e}\n")
            if dentro_do_projeto(self.proj, it["path"]):
                try:
                    os.remove(it["path"])
                except OSError:
                    pass
        ids = {id(x) for x in alvo}
        self.itens = [it for it in self.itens if id(it) not in ids]
        self._atualiza()
        self._salva()
        self._recarrega_lista()

    def remover(self):
        if self._ocupado():
            return
        alvo = [self.itens[int(i)] for i in self.tree.selection()]
        if not alvo:
            messagebox.showinfo("Remover", "Selecione na lista o(s) documento(s) a remover.")
            return
        nomes = "\n".join(f"• {os.path.basename(it['path'])}" for it in alvo[:8]) + ("\n…" if len(alvo) > 8 else "")
        if messagebox.askyesno("Remover documentos", f"Remover {len(alvo)} documento(s) do projeto?\n\n{nomes}"):
            self._apaga_itens(alvo)

    def limpar(self):
        if not self.itens or self._ocupado():
            return
        if messagebox.askyesno("Limpar documentos", f"Remover TODOS os {len(self.itens)} documentos do projeto "
                                                    f"\"{self.proj['nome']}\"?\n\nO projeto continua na lista, vazio.", icon="warning"):
            self._apaga_itens(list(self.itens))

    def alterna(self, ev):
        iid = self.tree.identify_row(ev.y)
        if not iid or self._ocupado():
            return
        it = self.itens[int(iid)]
        if not it["tipos"] or not it.get("doc_ids"):   # não reconhecido ou não importado: conferir as colunas e importar
            Conferencia(self, [it], foco=it, ao_confirmar=lambda: self._importa_itens([it]))
            return
        it["usar"] = not it["usar"]
        self._atualiza()
        self._salva()

    def conferir(self):
        """Abre a conferência (tipo e colunas) para os documentos selecionados ou, sem seleção, todos."""
        if not self.itens or self._ocupado():
            return
        sel = [self.itens[int(i)] for i in self.tree.selection()] or list(self.itens)
        Conferencia(self, sel, foco=sel[0], ao_confirmar=lambda: self._importa_itens(sel))

    def gerar_modelos(self):
        p = filedialog.askdirectory(title="Onde salvar as planilhas modelo (vazias) para o cliente",
                                    initialdir=self.cfg.get("pasta_modelos", PASTA))
        if not p:
            return
        self.cfg["pasta_modelos"] = p
        self._grava_cfg()
        try:
            from simulador.modelo import gerar_modelos_na_pasta
            arqs = gerar_modelos_na_pasta(p)
        except Exception as e:
            messagebox.showerror("Planilhas modelo", f"Não consegui gravar as planilhas:\n{e}")
            return
        self._log("Planilhas modelo gravadas:\n" + "".join(f"  {a}\n" for a in arqs))
        self._abrir(p)

    def _atualiza(self):
        self.tree.delete(*self.tree.get_children())
        sit = self._situacao_docs() if self.proj else {}
        ordem = {t: i for i, t in enumerate(TIPOS_DOC)}
        idx = sorted(range(len(self.itens)), key=lambda i: (ordem.get((self.itens[i]["tipos"] or ["z"])[0], 9), self.itens[i]["path"]))
        for i in idx:
            it = self.itens[i]
            self.tree.insert("", "end", iid=str(i), tags=() if it["usar"] else ("off",),
                             values=("✔" if it["usar"] else "—", self._rotulo_tipo(it), os.path.basename(it["path"]), self._obs_item(it, sit)))
        if self.proj:
            self.lbl_projeto.config(text="PROJETO")
            self.lbl_cliente.config(text=self.proj["nome"])
            n = sum(1 for it in self.itens if it["usar"])
            pr = self.proj.get("processado")
            sub = f"{len(self.itens)} documento(s), {n} em uso   ·   política: {POLITICAS[self._politica()].lower()}"
            if pr:
                sub += f"   ·   processado em {data_iso_br(pr['em'])}"
            self.lbl_cliente_sub.config(text=sub)
        else:
            self.lbl_projeto.config(text="SEM PROJETO — crie um ou adicione arquivos")
            self.lbl_cliente.config(text="Nenhum projeto aberto")
            self.lbl_cliente_sub.config(text="Crie um projeto ou adicione as planilhas do cliente.")
        self._atualiza_checklist()
        self._atualiza_passos()
        self.status.config(text=f"{len(self.itens)} arquivo(s), {sum(1 for it in self.itens if it['usar'])} em uso" if self.proj else "")

    def _atualiza_checklist(self):
        for tipo, (ic, det) in self.linhas_check.items():
            lst = [it for it in self.itens if tipo in it["tipos"] and it["usar"]]
            if lst:
                nomes = ", ".join(os.path.basename(it["path"]) for it in lst[:3]) + ("…" if len(lst) > 3 else "")
                simbolo, cor, texto = "✔", VERDE, f"{len(lst)} arquivo(s): {nomes}"
            else:
                if tipo not in OBRIGATORIOS:
                    ic.config(text="–", fg=TEXTO2)
                    det.config(text="Opcional — sem ele, o sistema enquadra cada item pela NCM das vendas.", foreground=TEXTO2)
                    continue
                simbolo, cor, texto = "✖", VERMELHO, "Falta — sem ele não há simulação."
            ic.config(text=simbolo, fg=cor)
            det.config(text=texto, foreground=VERMELHO if not lst else TEXTO2)

    # ---------------- estado dos passos
    def _assinatura(self):
        def marca(p):   # tamanho + data de modificação: a planilha editada no lugar também desatualiza o resultado
            try:
                st = os.stat(p)
                return [st.st_size, int(st.st_mtime)]
            except OSError:
                return [0, 0]
        docs = sorted([os.path.basename(it["path"]), bool(it["usar"]), list(it["tipos"])]
                      + [json.dumps(it.get("doc_ids") or {}, sort_keys=True), json.dumps(it.get("mapeamento") or {}, sort_keys=True)]
                      for it in self.itens)
        return dict(docs=docs, politica=self._politica(), parametros=assinatura_parametros(), periodos=(self.proj or {}).get("periodos", []))

    def _processado_atual(self):
        pr = (self.proj or {}).get("processado")
        return bool(pr and self.resumo and pr.get("assinatura") == self._assinatura())

    def _le_resumo(self):
        self.resumo = None
        if self.proj:
            try:
                with open(os.path.join(pasta_projeto(self.proj), "resumo.json"), encoding="utf-8") as f:
                    self.resumo = json.load(f)
            except Exception:
                self.resumo = None

    def _atualiza_passos(self):
        if not hasattr(self, "lbl_passos"):
            return
        docs = all(any(t in it["tipos"] and it["usar"] for it in self.itens) for t in OBRIGATORIOS)
        proc = self._processado_atual()
        exp = proc and bool(self.proj.get("exportado_em")) and self.proj["exportado_em"] >= self.proj["processado"]["em"]
        feitos = [docs, proc, proc, exp]
        atual = feitos.index(False) if False in feitos else None
        for i, lb in enumerate(self.lbl_passos):
            if feitos[i]:
                lb.config(bg=OK_BG, fg=OK_FG, text=f"✔  {PASSOS[i]}")
            elif i == atual:
                lb.config(bg=AZUL, fg="white", text=f"{i + 1}  {PASSOS[i]}")
            else:
                lb.config(bg=NEUTRO, fg=TEXTO2, text=f"{i + 1}  {PASSOS[i]}")
        estado = (id(self.resumo), proc)
        if estado != getattr(self, "_mostrado", None):   # redesenha as abas de resultado só quando muda
            self._mostrado = estado
            self._mostra_beneficios()
            self._mostra_resultado()

    # ---------------- processamento e exportação (processo separado)
    def processar(self):
        if not self.proj or self._ocupado():
            return
        if not self.itens:
            messagebox.showinfo("Processar", "Adicione as planilhas do cliente (Entradas e Saídas).")
            return
        pend = [os.path.basename(it["path"]) for it in self.itens if it.get("usar") and it.get("tipos") and not it.get("doc_ids")]
        if self._fila_imp or pend:
            messagebox.showinfo("Processar", "Há documentos ainda não importados para o banco do projeto"
                                + (":\n\n" + "\n".join("• " + n for n in pend[:8]) if pend else " (importação em andamento).")
                                + "\n\nConclua a importação (botão 'Importar pendentes') antes de processar.")
            return
        ids = [d for it in self.itens if it.get("usar") for d in (it.get("doc_ids") or {}).values()]
        SelecaoPeriodos(self, ids, ao_confirmar=self._processar_confirmado)

    def _processar_confirmado(self, periodos=None):
        """Meses escolhidos: processa a partir do banco (antes, confere se há processamento anterior rodando)."""
        try:
            from pathlib import Path as _P
            from simulador.tarefas import encerrar, processamento_em_andamento
            outro = processamento_em_andamento(_P(pasta_projeto(self.proj)))
        except Exception:  # noqa: BLE001
            outro = None
        if outro:
            if not messagebox.askyesno(
                    "Processamento anterior ainda rodando",
                    f"Há um processamento deste projeto ainda rodando (processo {outro['pid']}, iniciado em {outro.get('inicio', '?')}), "
                    "provavelmente de uma janela do painel que foi fechada.\n\nSe ele terminar depois, grava resultados antigos.\n\n"
                    "Encerrar o processamento anterior e processar de novo?", icon="warning"):
                return
            self.config(cursor="watch"); self.update_idletasks()
            try:
                encerrar(_P(pasta_projeto(self.proj)))
            finally:
                self.config(cursor="")
            self._log(f"Processamento anterior encerrado (processo {outro['pid']}).\n")
        faltam = [TIPOS_DOC[t] for t in OBRIGATORIOS if not any(t in it["tipos"] and it["usar"] for it in self.itens)]
        if faltam:
            messagebox.showwarning("Faltam documentos", "Faltam: " + ", ".join(faltam))
            return
        self._salva()
        self._assin_proc = self._assinatura()
        self._log_limpa()
        self.proj["periodos"] = periodos or []
        self._assin_proc = self._assinatura()
        self._log(f"Processando {self.proj['nome']}" + (f" – meses: {', '.join(periodos)}" if periodos else " – todos os meses") + "…\n")
        cmd = [python_console(), "-m", "simulador.tarefas", "processar", pasta_projeto(self.proj)]
        if periodos:
            cmd += ["--periodos", ",".join(periodos)]
        self._inicia("processar", cmd)

    def _fim_processar(self, rc):
        if rc == 0:
            self.proj["processado"] = dict(em=_agora(), assinatura=self._assin_proc)
            self._salva()
            self._le_resumo()
            self.status.config(text="Processado.")
            self._atualiza()
            self.nb.select(self.aba_res)
        elif rc == 6:   # outro processamento do projeto começou entre a conferência e o início deste
            self.status.config(text="Há outro processamento deste projeto rodando.")
            self.barra.config(value=0)
            messagebox.showwarning("Processar", "Há outro processamento deste projeto rodando. Clique em Processar de novo para encerrá-lo.")
        else:
            self.status.config(text="O processamento parou — veja o log.")
            self.barra.config(value=0)
            messagebox.showerror("Processar", "O processamento não terminou. Veja o motivo no log da aba Documentos.")

    def exportar(self):
        if not self.proj or self._ocupado():
            return
        if not self._processado_atual():
            messagebox.showinfo("Exportar", "Processe o projeto antes de exportar (o resultado está desatualizado ou ainda não existe).")
            return
        pasta, nome = self.var_pasta.get().strip(), self.var_nome.get().strip()
        if not pasta or not os.path.isdir(pasta):
            messagebox.showwarning("Exportar", "Escolha uma pasta de saída que exista.")
            return
        if not nome.lower().endswith(".xlsx"):
            nome += ".xlsx"
            self.var_nome.set(nome)
        self._destino = os.path.join(pasta, nome)
        self.cfg["pasta_saida"] = pasta
        self._grava_cfg()
        cmd = [python_console(), "-m", "simulador.tarefas", "exportar", pasta_projeto(self.proj), self._destino]
        if self.var_csv.get():
            cmd.append("--csv")
        if self.var_pptx.get():
            cmd.append("--pptx")
        self._log(f"\nExportando {self._destino}…\n")
        self._inicia("exportar", cmd)

    def _fim_exportar(self, rc):
        if rc == 0 and os.path.exists(self._destino):
            self.proj["ultimo_relatorio"] = self._destino
            self.proj["exportado_em"] = _agora()
            self._salva()
            self.btn_abrir.config(state="normal")
            self.status_exp.config(text=f"Exportado: {os.path.basename(self._destino)}")
            self._atualiza_passos()
            apr = os.path.splitext(self._destino)[0] + ".pptx"
            extra = f"\n\nApresentação:\n{apr}" if self.var_pptx.get() and os.path.exists(apr) else ""
            if messagebox.askyesno("Exportar", f"Relatório gravado:\n{self._destino}{extra}\n\nAbrir agora?"):
                self._abrir(self._destino)
                if extra:
                    self._abrir(apr)
        else:
            self.status_exp.config(text="A exportação falhou — veja o log na aba Documentos.")
            messagebox.showerror("Exportar", "".join(self._buffer[-3:]).strip() or "A exportação falhou.")

    def _inicia(self, job, cmd):
        self._job, self._buffer = job, []
        self.processo = "iniciando"   # ocupado desde já (o Popen só existe dentro da thread)
        for b in (self.btn_processar, self.btn_exportar):
            b.config(state="disabled")
        self.barra.config(value=0)
        (self.status_exp if job == "exportar" else self.status).config(
            text={"processar": "Processando…", "exportar": "Exportando…", "importar": "Importando…"}[job])
        threading.Thread(target=self._roda, args=(cmd,), daemon=True).start()

    def _roda(self, cmd):
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONPATH=SRC + os.pathsep + os.environ.get("PYTHONPATH", ""))
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            self.processo = subprocess.Popen(cmd, cwd=PASTA, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                             env=env, creationflags=flags)
            for linha in self.processo.stdout:
                self.fila.put(("log", linha.decode("utf-8", errors="replace")))
            rc = self.processo.wait()
        except Exception as e:
            self.fila.put(("log", f"Falha ao iniciar: {e}\n"))
            rc = -1
        self.fila.put(("fim", rc))

    def _le_fila(self):
        try:
            while True:
                tipo, v = self.fila.get_nowait()
                if tipo == "log":
                    if v.startswith("## "):   # progresso: "## <0-100> <texto>"
                        _, pct, texto = (v.rstrip() + "  ").split(" ", 2)
                        self.barra.config(value=float(pct))
                        (self.status_exp if self._job == "exportar" else self.status).config(text=texto.strip())
                        self._log(f"{texto.strip()}\n")
                    else:
                        self._buffer.append(v)
                        self._log(v)
                else:
                    self.processo = None
                    for b in (self.btn_processar, self.btn_exportar):
                        b.config(state="normal")
                    {"processar": self._fim_processar, "exportar": self._fim_exportar, "importar": self._fim_importar}[self._job](v)
        except queue.Empty:
            pass
        self.after(150, self._le_fila)

    # ---------------- aba 2 · benefícios
    def _faixa_estado(self, pai):
        """Aviso no topo das abas de resultado: sem processamento ou processamento desatualizado. Devolve True se pode mostrar."""
        if not self.proj or not self.resumo:
            box = tk.Frame(pai, bg=INFO_BG, padx=18, pady=14)
            box.pack(fill="x", padx=20, pady=(16, 6))
            tk.Label(box, text="Ainda não processado", bg=INFO_BG, fg=INFO_FG, font=("Segoe UI", 11, "bold")).pack(anchor="w")
            tk.Label(box, text="Adicione as planilhas na aba 1 · Documentos e clique em 'Processar'.", bg=INFO_BG, fg=INFO_FG,
                     font=("Segoe UI", 9)).pack(anchor="w")
            return False
        if not self._processado_atual():
            box = tk.Frame(pai, bg=AVISO_BG, padx=18, pady=10, highlightbackground=AVISO_BORDA, highlightthickness=1)
            box.pack(fill="x", padx=20, pady=(16, 0))
            tk.Label(box, text="⚠  Documentos, política ou parâmetros mudaram depois do processamento. Os números abaixo são do "
                               "processamento anterior: processe de novo.", bg=AVISO_BG, fg=AVISO_FG,
                     font=("Segoe UI", 9, "bold"), wraplength=1000, justify="left").pack(anchor="w")
        return True

    def _mostra_beneficios(self):
        pai = self.ben_conteudo
        for w in pai.winfo_children():
            w.destroy()
        pai.canvas.yview_moveto(0)
        if not self._faixa_estado(pai):
            return
        B = self.resumo["beneficios"]
        k = B["kpis"]
        lin = tk.Frame(pai, bg=FUNDO)
        lin.pack(fill="x", padx=20, pady=(16, 6))
        self._kpi(lin, "ITENS ANALISADOS", fmt_int(B["itens"]), destaque=True, sub=f"faturamento {fmt_rs(B['faturamento'])}")
        for chave, rot, alerta in (("oportunidades", "OPORTUNIDADES", False), ("riscos", "RISCOS", True),
                                   ("inconsistencias", "INCONSISTÊNCIAS", True), ("pendencias", "SEM CADASTRO", True)):
            self._kpi(lin, rot, fmt_int(k[chave]["itens"]), alerta=alerta and k[chave]["itens"] > 0,
                      sub=f"{fmt_rs(k[chave]['faturamento'])} de faturamento")
        for c in range(5):
            lin.columnconfigure(c, weight=1, uniform="kpi")

        box = self._secao(pai, "Situação dos itens", "Validação do cClassTrib do cadastro contra o previsto para a NCM nos Anexos "
                                                       f"da LC 214/2025. Política usada na simulação: {POLITICAS.get(self.resumo['politica'], '')}.")
        self._tabela(box, [("sit", "Situação", 420), ("itens", "Itens", 90), ("fat", "Faturamento", 160), ("pct", "% do faturamento", 130)],
                     [(s["descricao_situacao"], fmt_int(s["itens"]), fmt_rs(s["faturamento"]), fmt_pct(s["pct"])) for s in B["situacoes"]])
        d = B["destaques"]
        box = self._secao(pai, "Itens para revisar", f"Os {len(d)} itens fora de 'OK' com maior faturamento. A lista completa vai no "
                                                     "relatório em Excel (aba Benefícios).")
        if d:
            self._tabela(box, [("item", "Item", 70), ("descricao", "Descrição", 200), ("ncm", "NCM", 80), ("fat", "Faturamento", 110),
                               ("sit", "Situação", 240), ("detalhe", "O que revisar", 300)],
                         [(x["item"], x["descricao"], x["ncm"], fmt_rs(x["faturamento"]), x["descricao_situacao"], x["mensagem"]) for x in d])
        else:
            tk.Label(box, text="Nenhum item fora de 'OK'.", bg=SUP, fg=VERDE, font=("Segoe UI", 10, "bold")).pack(anchor="w")

    # ---------------- aba 3 · resultado
    def _monta_rodape_exportar(self, frame):
        rod = ttk.Frame(frame, padding=(12, 6, 12, 10))
        rod.pack(fill="x", side="bottom")
        ttk.Separator(frame).pack(fill="x", side="bottom")
        saida = ttk.Frame(rod)
        saida.pack(fill="x")
        ttk.Label(saida, text="Exportar o relatório para:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.var_pasta = tk.StringVar(value=self.cfg.get("pasta_saida", PASTA))
        ttk.Entry(saida, textvariable=self.var_pasta).grid(row=0, column=1, sticky="ew")
        ttk.Button(saida, text="Escolher…", command=self.escolhe_pasta).grid(row=0, column=2, padx=6)
        ttk.Label(saida, text="Arquivo:").grid(row=1, column=0, sticky="e", padx=(0, 8), pady=(6, 0))
        self.var_nome = tk.StringVar(value=nome_relatorio("Cliente"))
        ttk.Entry(saida, textvariable=self.var_nome).grid(row=1, column=1, sticky="ew", pady=(6, 0))
        saida.columnconfigure(1, weight=1)
        self.var_pasta.trace_add("write", lambda *a: self._salva())
        self.var_nome.trace_add("write", lambda *a: self._salva())
        acoes = ttk.Frame(rod, padding=(0, 8, 0, 0))
        acoes.pack(fill="x")
        self.btn_exportar = tk.Button(acoes, text="⤓  Exportar Excel", command=self.exportar, bg=AZUL, fg="white",
                                      activebackground=AZUL_2, activeforeground="white", disabledforeground="#8A9BB8", bd=0,
                                      relief="flat", font=("Segoe UI", 11, "bold"), padx=18, pady=4, cursor="hand2")
        self.btn_exportar.pack(side="left")
        self.var_csv = tk.BooleanVar(value=False)
        ttk.Checkbutton(acoes, text="Também gerar os CSVs", variable=self.var_csv).pack(side="left", padx=10)
        self.var_pptx = tk.BooleanVar(value=True)
        ttk.Checkbutton(acoes, text="Também gerar a apresentação (PowerPoint)", variable=self.var_pptx).pack(side="left", padx=(0, 10))
        self.btn_abrir = ttk.Button(acoes, text="Abrir relatório", command=lambda: self._abrir((self.proj or {}).get("ultimo_relatorio")),
                                    state="disabled")
        self.btn_abrir.pack(side="left", padx=6)
        ttk.Button(acoes, text="Abrir pasta", command=lambda: self._abrir(self.var_pasta.get())).pack(side="left")
        self.status_exp = ttk.Label(acoes, text="", foreground=TEXTO2)
        self.status_exp.pack(side="right")

    def escolhe_pasta(self):
        p = filedialog.askdirectory(title="Onde salvar o relatório", initialdir=self.var_pasta.get() or PASTA)
        if p:
            self.var_pasta.set(p)

    def _mostra_resultado(self):
        pai = self.res_conteudo
        for w in pai.winfo_children():
            w.destroy()
        pai.canvas.yview_moveto(0)
        if not self._faixa_estado(pai):
            return
        R = self.resumo
        anos = {a["ano"]: a for a in R["anos"]}
        a0, a1 = R["ano_base"], R["ano_final"]
        base, fim = anos[a0], anos[a1]
        lin = tk.Frame(pai, bg=FUNDO)
        lin.pack(fill="x", padx=20, pady=(16, 6))
        var = fim["variacao_lucro_vs_base"]
        self._kpi(lin, f"LUCRO BRUTO {a1} x {a0}", fmt_rs(var), destaque=True,
                  sub=f"{fmt_pct(var / base['lucro_bruto'], sinal=True) if base['lucro_bruto'] else '–'} sobre o lucro de {a0}")
        for ano in sorted({a0, 2027, a1} & set(anos)):
            self._kpi(lin, f"MARGEM BRUTA {ano}", fmt_pct(anos[ano]["margem_bruta"]), alerta=(anos[ano]["margem_bruta"] or 0) < 0,
                      sub=f"carga c/ IS {fmt_pct(anos[ano]['carga_com_is'])}")
        self._kpi(lin, f"REAJUSTE DE PREÇO {a1}", fmt_pct(fim["variacao_teorica_preco"], sinal=True),
                  sub=f"para manter o lucro de {a0}")
        for c in range(len(lin.grid_slaves())):
            lin.columnconfigure(c, weight=1, uniform="kpi")

        box = self._secao(pai, "Lucro bruto por ano", f"Preço ao consumidor constante. Rótulo: lucro bruto e margem bruta. "
                                                      f"Processado em {data_iso_br(R['gerado_em'])} ({fmt_num(R['segundos'], 1)} s).")
        self._grafico_anos(box, [(a["ano"], a["lucro_bruto"], a["margem_bruta"]) for a in R["anos"]])

        box = self._secao(pai, "Projeção ano a ano", "")
        cores = [a["variacao_lucro_vs_base"] for a in R["anos"]]
        self._tabela(box, [("ano", "Ano", 60), ("rb", "Receita bruta", 130), ("lb", "Lucro bruto", 130), ("mg", "Margem", 80),
                           ("trib", "Tributo a recolher", 130), ("is", "Imposto Seletivo", 120), ("carga", "Carga c/ IS", 90),
                           ("var", f"Lucro vs {a0}", 130), ("preco", "Preço p/ manter lucro", 140)],
                     [(a["ano"], fmt_rs(a["receita_bruta"]), fmt_rs(a["lucro_bruto"]), fmt_pct(a["margem_bruta"]), fmt_rs(a["tributo_recolher"]),
                       fmt_rs(a["imposto_seletivo"]), fmt_pct(a["carga_com_is"]), fmt_rs(a["variacao_lucro_vs_base"]),
                       fmt_pct(a["variacao_teorica_preco"], sinal=True)) for a in R["anos"]], cores=cores)

        for dim, titulo, rot in (("grupo", "Por grupo de cClassTrib", "Grupo"), ("uf", "Por UF", "UF"),
                                 ("categoria_is", "Imposto Seletivo", "Categoria")):
            linhas = R["dimensoes"].get(dim) or []
            if not linhas:
                continue
            box = self._secao(pai, titulo, f"{a0} x {a1}. Capítulo da NCM e item a item no relatório em Excel.")
            self._tabela(box, [("chave", rot, 260), ("rb", f"Receita bruta {a0}", 140), ("m0", f"Margem {a0}", 100), ("m1", f"Margem {a1}", 100),
                               ("c0", f"Carga {a0}", 100), ("c1", f"Carga {a1}", 100), ("var", f"Lucro {a1} x {a0}", 140)],
                         [(x["chave"], fmt_rs(x["receita_bruta"]), fmt_pct(x["margem_base"]), fmt_pct(x["margem_final"]),
                           fmt_pct(x["carga_base"]), fmt_pct(x["carga_final"]), fmt_rs(x["variacao"])) for x in linhas],
                         cores=[x["variacao"] or 0 for x in linhas])

        tot_rb = sum(c["receita_bruta"] for c in R["custo"]) or 1
        box = self._secao(pai, "Cobertura de custo", "Vendas sem compra localizada ficam fora da margem. Quanto maior a cobertura, "
                                                     "mais representativo o resultado.")
        self._tabela(box, [("orig", "Origem do custo", 320), ("linhas", "Linhas de venda", 130), ("rb", "Receita bruta", 150), ("pct", "% da receita", 110)],
                     [(c["status_custo"], fmt_int(c["linhas"]), fmt_rs(c["receita_bruta"]), fmt_pct(c["receita_bruta"] / tot_rb)) for c in R["custo"]])

        dre = R["dre"]
        box = self._secao(pai, "DRE, composição do CMV e apuração fiscal", "As linhas de conferência devem dar zero.")
        cols = [("detalhe", "Linha", 330)] + [(f"a{a}", str(a), 105) for a in dre["anos"]]
        linhas, negrito = [], []
        for x in dre["linhas"]:
            pct = "%" in x["linha"]
            linhas.append([x["linha"]] + ["" if v is None else (fmt_pct(v) if pct else fmt_num(v)) for v in x["valores"]])
            negrito.append(all(v is None for v in x["valores"]) or x["linha"].startswith("(="))
        tv = self._tabela(box, cols, linhas)
        for i, iid in enumerate(tv.get_children()):
            if negrito[i]:
                tv.item(iid, tags=("total",))

    # ---------------- componentes visuais das abas de resultado
    def _secao(self, pai, titulo, sub):
        box = tk.Frame(pai, bg=SUP, padx=18, pady=14, highlightbackground=BORDA, highlightthickness=1)
        box.pack(fill="x", padx=20, pady=6)
        tk.Label(box, text=titulo, bg=SUP, fg=AZUL_TXT, font=("Segoe UI", 11, "bold")).pack(anchor="w")
        if sub:
            tk.Label(box, text=sub, bg=SUP, fg=TEXTO2, font=("Segoe UI", 9), wraplength=1000, justify="left").pack(anchor="w", pady=(2, 10))
        else:
            tk.Frame(box, bg=SUP, height=8).pack()
        return box

    def _kpi(self, pai, rotulo, valor, destaque=False, alerta=False, sub=""):
        c = len(pai.grid_slaves())
        bg = AZUL if destaque else SUP
        box = tk.Frame(pai, bg=bg, padx=16, pady=12, highlightbackground=AZUL if destaque else BORDA, highlightthickness=1)
        box.grid(row=0, column=c, sticky="nsew", padx=(0 if c == 0 else 8, 0))
        tk.Label(box, text=rotulo, bg=bg, fg="#8A9BB8" if destaque else TEXTO2, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(box, text=valor, bg=bg, fg=DOURADO_CLARO if destaque else (VERMELHO if alerta else AZUL_TXT),
                 font=("Segoe UI", 18 if destaque else 15, "bold")).pack(anchor="w")
        if sub:
            tk.Label(box, text=sub, bg=bg, fg="#8A9BB8" if destaque else TEXTO2, font=("Segoe UI", 8), justify="left",
                     anchor="w", wraplength=180).pack(anchor="w")

    def _tabela(self, pai, cols, linhas, cores=None):
        tv = ttk.Treeview(pai, columns=[c for c, _, _ in cols], show="headings", height=max(1, len(linhas)), selectmode="browse")
        for i, (c, t, w) in enumerate(cols):
            tv.heading(c, text=t)
            texto = i == 0 or c in ("detalhe", "descricao", "sit", "orig", "chave", "item", "ncm")
            tv.column(c, width=w, anchor="w" if texto else "e", stretch=c in ("detalhe", "descricao") or i == 0)
        tv.tag_configure("total", font=("Segoe UI", 9, "bold"), background=SUP_2)
        tv.tag_configure("neg", foreground=VERMELHO)
        tv.tag_configure("pos", foreground=VERDE)
        for i, ln in enumerate(linhas):
            tags = ()
            if cores is not None and i < len(cores):
                tags = ("neg",) if cores[i] < -0.005 else (("pos",) if cores[i] > 0.005 else ())
            tv.insert("", "end", values=ln, tags=tags)
        tv.pack(fill="x")
        return tv

    def _grafico_anos(self, pai, valores):
        """Barras do lucro bruto por ano (negativo em vermelho), com o valor e a margem ao lado."""
        n = len(valores)
        h_barra, gap = 22, 8
        cv = tk.Canvas(pai, height=n * (h_barra + gap) + 10, bg=SUP, highlightthickness=0)
        cv.pack(fill="x", pady=(0, 6))

        def desenha(e=None):
            cv.delete("all")
            w = cv.winfo_width()
            if w < 50 or not valores:
                return
            maior = max((abs(v) for _, v, _ in valores), default=0) or 1
            x0, larg = 60, w - 60 - 260
            neg = any(v < 0 for _, v, _ in valores)
            pos = any(v > 0 for _, v, _ in valores)
            zero = x0 + (larg * (0.5 if pos else 1.0) if neg else 0)
            esc = (larg / 2 if neg and pos else larg) / maior
            for i, (ano, v, m) in enumerate(valores):
                y = 5 + i * (h_barra + gap)
                cv.create_text(x0 - 12, y + h_barra / 2, text=str(ano), anchor="e", font=("Segoe UI", 9, "bold"), fill=TEXTO)
                x1 = zero + v * esc
                cv.create_rectangle(min(zero, x1), y, max(zero, x1), y + h_barra, fill=AZUL_GRAF if v >= 0 else VERMELHO, width=0)
                cv.create_text(max(zero, x1) + 8 if v >= 0 or not pos else zero + 8, y + h_barra / 2,
                               text=f"{fmt_rs(v)}   ·   margem {fmt_pct(m)}", anchor="w", font=("Segoe UI", 9), fill=TEXTO)
            cv.create_line(zero, 0, zero, n * (h_barra + gap), fill=CINZA)
        cv.bind("<Configure>", desenha)

    # ---------------- parâmetros
    def _monta_parametros(self, frame):
        pai = self._area_rolavel(frame)
        box = self._secao(pai, "Parâmetros da simulação",
                          "As tabelas ficam na pasta config/ como CSV (separador ';' e vírgula decimal) e abrem no Excel. Valem para todos os "
                          "projetos. Depois de salvar uma alteração, clique em 'Recarregar' e processe de novo os projetos afetados.")
        bts = tk.Frame(box, bg=SUP)
        bts.pack(anchor="w", pady=(0, 8))
        ttk.Button(bts, text="Abrir pasta config", command=lambda: self._abrir(PASTA_CONFIG)).pack(side="left")
        ttk.Button(bts, text="Recarregar", command=self._recarrega_parametros).pack(side="left", padx=6)
        g = tk.Frame(box, bg=SUP)
        g.pack(fill="x")
        for r, (arq, nome, desc) in enumerate(PARAMETROS):
            tk.Label(g, text=nome, bg=SUP, fg=TEXTO, font=("Segoe UI", 10, "bold"), anchor="w").grid(row=r, column=0, sticky="w", pady=3)
            tk.Label(g, text=desc, bg=SUP, fg=TEXTO2, font=("Segoe UI", 9), anchor="w").grid(row=r, column=1, sticky="w", padx=12)
            ttk.Button(g, text="Abrir no Excel", command=lambda a=arq: self._abrir(os.path.join(PASTA_CONFIG, a))).grid(row=r, column=2, sticky="e")
        g.columnconfigure(1, weight=1)
        self.par_box = self._secao(pai, "Cronograma da transição (parametros_anos.csv)",
                                   "CBS e IBS em fração da base; fator do ICMS e vigências: 1 = vigente, 0 = extinto. Teste compensável: 1 = "
                                   "CBS/IBS de 2026 compensados com PIS/COFINS.")
        self._recarrega_parametros(atualizar=False)

    def _recarrega_parametros(self, atualizar=True):
        for w in self.par_box.winfo_children()[2:]:
            w.destroy()
        try:
            from simulador.config import Configuracao
            cfg = Configuracao()
            df = cfg.parametros_anos()
            pol = POLITICAS.get(cfg.gerais().get("politica_cclasstrib", ""), "")
        except Exception as e:
            tk.Label(self.par_box, text=f"Não consegui ler os parâmetros: {e}", bg=SUP, fg=VERMELHO).pack(anchor="w")
            return
        self._tabela(self.par_box, [("ano", "Ano", 60), ("cbs", "CBS", 80), ("ibs", "IBS", 80), ("icms", "Fator ICMS", 90), ("pc", "PIS/COFINS", 90),
                                    ("ipi", "IPI", 70), ("teste", "Teste 2026", 90), ("is", "IS", 60), ("detalhe", "Observação", 420)],
                     [(int(r.ano), fmt_pct(r.cbs), fmt_pct(r.ibs), fmt_num(r.fator_icms, 1), fmt_num(r.pis_cofins_vigente, 0),
                       fmt_num(r.ipi_vigente, 0), fmt_num(r.teste_compensavel, 0), fmt_num(r.is_vigente, 0), r.observacao)
                      for r in df.itertuples()])
        if pol:
            tk.Label(self.par_box, text=f"Política padrão do cClassTrib para projetos novos: {pol}", bg=SUP, fg=TEXTO2,
                     font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 0))
        if atualizar:
            self._atualiza_passos()

    # ---------------- manual
    def _monta_manual(self, frame):
        txt = tk.Text(frame, wrap="word", font=("Segoe UI", 10), background=SUP, relief="flat",
                      padx=24, pady=16, spacing1=2, spacing3=2, cursor="arrow")
        sb = ttk.Scrollbar(frame, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        txt.tag_configure("h1", font=("Segoe UI", 15, "bold"), foreground=AZUL_TXT, spacing3=6)
        txt.tag_configure("h2", font=("Segoe UI", 12, "bold"), foreground=AZUL_TXT, spacing1=14, spacing3=4)
        txt.tag_configure("doc", font=("Segoe UI", 11, "bold"), spacing1=12)
        txt.tag_configure("rot", font=("Segoe UI", 10, "bold"), foreground=TEXTO_3, lmargin1=18, lmargin2=18)
        txt.tag_configure("val", lmargin1=18, lmargin2=150)
        txt.tag_configure("item", lmargin1=18, lmargin2=36)
        txt.tag_configure("cinza", foreground=TEXTO2)
        for nec, cor in COR_NECESSIDADE.items():
            txt.tag_configure(nec, font=("Segoe UI", 9, "bold"), foreground=cor)

        txt.insert("end", "Manual — Simulador da Reforma Tributária\n", "h1")
        txt.insert("end", "O painel lê as planilhas do cliente, valida o enquadramento de cada item nos Anexos da LC 214/2025 e projeta "
                          "margem, carga e lucro bruto de 2025 (modelo atual) a 2033 (IBS/CBS pleno), com o Imposto Seletivo. "
                          "Detalhes das fórmulas em docs/03_premissas_e_formulas.md.\n", "cinza")
        txt.insert("end", "Passo a passo\n", "h2")
        for i, t in enumerate(MANUAL_PASSOS, 1):
            txt.insert("end", f"{i}.  {t}\n", "item")
        txt.insert("end", "Documentos\n", "h2")
        for nome, nec, ext, conteudo, porque, sem in MANUAL_DOCS:
            txt.insert("end", nome + "   ", "doc")
            txt.insert("end", nec + "\n", nec)
            for rot, val in (("Extensão", ext), ("Conteúdo", conteudo), ("Para que serve", porque), ("Se faltar", sem)):
                txt.insert("end", f"{rot}:\t", "rot")
                txt.insert("end", val + "\n", "val")
        txt.configure(tabs=(150,))
        txt.insert("end", "As colunas exatas, com exemplo e descrição, estão na aba Instruções da planilha modelo "
                          "(botão 'Planilhas modelo…') e em docs/02_layouts_entrada.md.\n", ("item", "cinza"))
        txt.insert("end", "Política do cClassTrib\n", "h2")
        for t in MANUAL_POLITICAS:
            txt.insert("end", f"•  {t}\n", "item")
        txt.insert("end", "Projetos\n", "h2")
        for t in MANUAL_PROJETOS:
            txt.insert("end", f"•  {t}\n", "item")
        txt.insert("end", "Dicas e problemas comuns\n", "h2")
        for t in MANUAL_DICAS:
            txt.insert("end", f"•  {t}\n", "item")
        txt.configure(state="disabled")

    # ---------------- utilidades
    def _log(self, txt):
        self.log.config(state="normal")
        self.log.insert("end", txt)
        self.log.see("end")
        self.log.config(state="disabled")

    def _log_limpa(self):
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")

    @staticmethod
    def _abrir(p):
        if p and os.path.exists(p):
            os.startfile(p)

    @staticmethod
    def _le_cfg():
        try:
            with open(CONFIG, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _grava_cfg(self):
        try:
            with open(CONFIG, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f, ensure_ascii=False, indent=1)
        except Exception:
            pass


if __name__ == "__main__":
    try:  # a janela também recebe o ID (define_identidade_janela): necessário com o Python da Microsoft Store
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except Exception:
        pass
    app = Painel()

    def _fechar():
        if app.processo and not messagebox.askyesno("Fechar", "Há um processamento em andamento. Fechar mesmo assim?"):
            return
        app.cfg["janela"] = app.geometry()      # reabre na mesma posição e tamanho
        app._grava_cfg()
        app.destroy()
    app.protocol("WM_DELETE_WINDOW", _fechar)
    app.mainloop()
