# -*- coding: utf-8 -*-
"""painel_comum.py — constantes e funções compartilhadas pelos painéis (painel_qt.py e painel_reforma.py), SEM tkinter.

Projetos (um por cliente) em "Projetos do painel/<id>/": projeto.json, banco do projeto e a config própria do cliente
(<projeto>/config/<tabela>.csv substitui a tabela global de config/ só neste projeto).
"""
import hashlib
import json
import os
import sys
from datetime import datetime

PASTA = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(PASTA, "src")
if SRC not in sys.path:
    sys.path.insert(0, SRC)
PASTA_CONFIG = os.path.join(PASTA, "config")
PROJETOS = os.path.join(PASTA, "Projetos do painel")
MARCA_EXCLUIR = ".excluir"      # deixado na pasta de um projeto excluído com arquivo preso: a limpeza só apaga pastas marcadas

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
              ("parametros_gerais.csv", "Parâmetros gerais", "Alíquotas de referência, política padrão, anualização e formato dos CSV"),
              ("cfop_vendas.csv", "CFOPs de venda", "Natureza de cada CFOP das saídas e se entra na simulação"),
              ("monofasico_ncm.csv", "PIS/COFINS monofásico", "NCMs com PIS/COFINS monofásico (sem débito na revenda)"),
              ("aliquota_icms_uf.csv", "ICMS interno por UF", "Alíquota interna do ICMS de cada UF (ICMS-ST no custo)"),
              ("producao_interna.csv", "Produção interna", "Famílias produzidas na loja (insumo → item vendido) para o custo – só do cliente"),
              # módulo 2 – resultado completo e DRE com créditos
              ("despesas_regras.csv", "Despesas: regras de vínculo", "Módulo 2: palavras da conta contábil → tratamento"),
              ("despesas_tratamentos.csv", "Despesas: tratamentos", "Módulo 2: crédito de PIS/COFINS hoje e de CBS/IBS por tratamento (LC 214/2025)"),
              ("textos_simples_tratamentos.csv", "Textos dos tratamentos", "Módulo 2: explicação simples de cada tratamento nos relatórios"),
              ("observacoes_rubricas.csv", "Observações por rubrica", "Módulo 2: observações da DRE com créditos por rubrica – só do cliente"),
              ("locacao_classes.csv", "Locação: classes de locador", "Módulo 2: aluguel de imóvel PJ por classe de locador – só do cliente"),
              ("locacao_partes_relacionadas.csv", "Locação: partes relacionadas", "Módulo 2: locadores do grupo econômico – só do cliente"),
              ("dre_contas_extras.csv", "DRE: contas fora do modelo", "Módulo 2: contas da ECD sem rubrica no modelo de DRE → rubrica – só do cliente"),
              ("dre_linhas_extras.csv", "DRE: linhas extras", "Módulo 2: rubricas que o modelo de DRE não tem – só do cliente"),
              ("dre_sem_credito.csv", "DRE: rubricas sem crédito", "Módulo 2: rubricas sem crédito de CBS/IBS por premissa – só do cliente"),
              ("apresentacao_ordem.csv", "Ordem dos slides", "Ordem e seleção dos slides da apresentação")]

# Tabelas que podem não existir no config/ global (são só do cliente): ao criar para o projeto, sai só o cabeçalho que o motor
# (src/simulador) espera. Separador ';', UTF-8.
CABECALHOS_CLIENTE = {
    "producao_interna.csv": "familia;insumo;venda;descricao",
    "observacoes_rubricas.csv": "chave;observacao",
    "locacao_classes.csv": "classe;proporcao;credito_pc_atual;pc_embutido;creditavel;fracao_credito;reducao;locadores;descricao;base_legal",
    "locacao_partes_relacionadas.csv": "locador;cnpj;bloco;proporcao_12m;observacao",
    "dre_contas_extras.csv": "conta;rubrica;observacao",
    "dre_linhas_extras.csv": "rubrica;depois_de;contas;pc_sobre_contabil",
    "dre_sem_credito.csv": "rubrica;motivo",
}


def cria_tabela_cliente(pasta_proj, arq):
    """Cria <projeto>/config/<arq>: cópia da global ou, sem global (tabela só do cliente) e para parametros_gerais.csv, só o
    cabeçalho (o projeto lista apenas as chaves que mudam). Devolve o caminho criado. Não sobrescreve arquivo existente."""
    cfg_p = os.path.join(pasta_proj, "config")
    destino = os.path.join(cfg_p, arq)
    if os.path.exists(destino):
        return destino
    os.makedirs(cfg_p, exist_ok=True)
    glob = os.path.join(PASTA_CONFIG, arq)
    if arq == "parametros_gerais.csv" or not os.path.exists(glob):
        if os.path.exists(glob):
            with open(glob, encoding="utf-8") as f:
                cab = f.readline().rstrip("\r\n")
        else:
            cab = CABECALHOS_CLIENTE.get(arq, "")
        if not cab:
            raise OSError(f"cabeçalho de {arq} desconhecido")
        with open(destino, "w", encoding="utf-8", newline="\n") as f:
            f.write(cab + "\n")
    else:
        import shutil
        shutil.copyfile(glob, destino)
    return destino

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


SO_MODULO_2 = ("despesas_", "dre_", "locacao_", "observacoes_rubricas", "textos_simples_tratamentos", "apresentacao_ordem")


def assinatura_parametros(pasta_proj=None):
    """Muda quando qualquer tabela de config/ (com subpastas, ex.: config/oficial/) ou da config do projeto
    (<projeto>/config/) muda, ou quando a versão do motor muda: o resultado processado fica desatualizado.
    As tabelas só do módulo 2 (resultado completo) e da apresentação não mudam o processamento de vendas e compras: ficam fora."""
    from simulador import __version__ as versao_motor
    h = hashlib.sha1(versao_motor.encode())
    raizes = [("", PASTA_CONFIG)]
    if pasta_proj:
        raizes.append(("projeto/", os.path.join(pasta_proj, "config")))
    for pref, raiz in raizes:
        for base, _, arqs in sorted(os.walk(raiz)):
            for nome in sorted(arqs):
                if nome.startswith(SO_MODULO_2):
                    continue
                cam = os.path.join(base, nome)
                try:
                    with open(cam, "rb") as f:
                        h.update((pref + os.path.relpath(cam, raiz)).encode() + f.read())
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
