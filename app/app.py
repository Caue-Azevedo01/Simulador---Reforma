"""Interface passo a passo (Streamlit).  Executar:  streamlit run app/app.py   (ou o atalho executar_app.bat)."""
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src"))

import pandas as pd
import streamlit as st

from simulador import banco
from simulador.beneficios import ROTULOS, processar_beneficios, resumo_beneficios
from simulador.config import PASTA_DADOS, Configuracao
from simulador.exportacao import CONSULTAS, para_csv, tabela
from simulador.importacao import TIPOS, importar
from simulador.modelo import modelo_bytes
from simulador.simulacao import exportar_linhas, processar_resultado

st.set_page_config(page_title="Simulador Reforma Tributária", page_icon="📊", layout="wide")
NAVY, GOLD = "#002366", "#E59A19"
st.markdown(f"<style>h1,h2,h3{{color:{NAVY}}} .stButton>button{{background:{NAVY};color:white;border:0}} .stDownloadButton>button{{border-color:{GOLD}}}</style>", unsafe_allow_html=True)


@st.cache_resource
def con():
    return banco.conectar()


cfg = Configuracao()
c = con()
etapas = banco.situacao_etapas(c)


def badge(chave):
    s = etapas.get(chave)
    return f"✅ {s[1]} ({s[2]})" if s else "⏳ pendente"


st.sidebar.title("Simulador Reforma Tributária")
st.sidebar.caption("IBS/CBS por cClassTrib + Imposto Seletivo – BMS Consultoria Tributária")
passo = st.sidebar.radio("Passos", ["1. Importar documentos", "2. Processar benefícios", "3. Processar resultado", "4. Exportar CSV", "Parâmetros"])
st.sidebar.markdown("---")
st.sidebar.write("**Situação**")
st.sidebar.write("1 – " + badge("1_importacao")); st.sidebar.write("2 – " + badge("2_beneficios")); st.sidebar.write("3 – " + badge("3_resultado"))
st.sidebar.caption(f"Banco de dados: {banco.BANCO_PADRAO}")


def brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ------------------------------------------------------------------ PASSO 1
if passo.startswith("1"):
    st.header("Passo 1 – Importar documentos")
    with st.container(border=True):
        st.markdown("**Planilhas modelo (vazias)** – envie ao cliente para preenchimento. Já vêm com os nomes de coluna que o sistema reconhece, "
                    "cabeçalho azul nas obrigatórias e uma aba de **Instruções** com o que informar em cada coluna.")
        m1, m2, m3, m4 = st.columns(4)
        XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        m1.download_button("📄 Modelo completo", modelo_bytes(), "Modelo - Planilhas de Análise.xlsx", XLSX)
        m2.download_button("📄 Só Entradas", modelo_bytes(["entradas"]), "Modelo - Entradas.xlsx", XLSX)
        m3.download_button("📄 Só Saídas", modelo_bytes(["saidas"]), "Modelo - Saídas.xlsx", XLSX)
        m4.download_button("📄 Só Cadastro", modelo_bytes(["cadastro"]), "Modelo - Cadastro.xlsx", XLSX)
    st.write("Envie as planilhas preenchidas no layout do modelo (xlsx, xls ou csv). O sistema localiza o cabeçalho e identifica as colunas pelo nome "
             "(ver *docs/02_layouts_entrada.md*). Se o arquivo tiver as abas do modelo (Entradas, Saídas, Cadastro), só a aba do tipo escolhido é lida. "
             "Arquivos grandes: prefira informar o caminho no disco (evita o upload e é mais rápido).")
    tipo = st.selectbox("Tipo de documento", list(TIPOS), format_func=lambda t: f"{t} – {TIPOS[t]}")
    col1, col2 = st.columns(2)
    with col1:
        ups = st.file_uploader("Enviar arquivos", accept_multiple_files=True, type=["xlsx", "xls", "xlsm", "csv", "txt"])
    with col2:
        caminhos_txt = st.text_area("…ou caminhos no disco (um por linha; aceita curingas como C:/pasta/*.xlsx)")
    substituir = st.checkbox("Substituir a importação anterior deste tipo", value=True)
    if st.button("📥 Importar", type="primary"):
        import glob
        arqs = []
        destino = PASTA_DADOS / "entrada" / tipo; destino.mkdir(parents=True, exist_ok=True)
        for u in ups or []:
            p = destino / u.name; p.write_bytes(u.getbuffer()); arqs.append(str(p))
        for linha in caminhos_txt.splitlines():
            if linha.strip(): arqs += glob.glob(linha.strip().strip('"')) or [linha.strip().strip('"')]
        if not arqs:
            st.warning("Nenhum arquivo informado.")
        else:
            with st.spinner(f"Lendo {len(arqs)} arquivo(s) em paralelo…"):
                res = importar(arqs, tipo, c, substituir=substituir)
            for r in res:
                (st.success if r["situacao"] == "OK" else st.error)(f"{r['arquivo']} [{r['aba']}] – {r['situacao']} – {r['linhas']:,} linhas".replace(",", "."))
                with st.expander("Colunas identificadas e avisos"):
                    st.table(pd.DataFrame(list(r["mapeamento"].items()), columns=["campo do sistema", "coluna na planilha"]))
                    for a in r["avisos"]: st.warning(a)
            st.rerun()
    st.subheader("Importações realizadas")
    st.dataframe(banco.ler(c, "SELECT tipo, arquivo, origem AS aba, linhas, data_hora FROM importacoes ORDER BY id DESC"), use_container_width=True, hide_index=True)
    st.caption("Para simular são necessários **Entradas** e **Saídas**. O **Cadastro** é opcional: sem ele, o sistema monta o cadastro a partir das Saídas "
               "(descrição e NCM) e enquadra cada item pela NCM.")
    from simulador.importacao import conferir_base
    if all(c.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0] for t in ("entradas", "saidas", "cadastro")):
        st.subheader("Conferência da base")
        avisos = conferir_base(c)
        for a in avisos:
            st.warning(a)
        if not avisos:
            st.success("Lojas, períodos e arquivos consistentes entre Entradas e Saídas.")

# ------------------------------------------------------------------ PASSO 2
elif passo.startswith("2"):
    st.header("Passo 2 – Processar benefícios (enquadramento nos Anexos da LC 214/2025)")
    st.write("Valida o cClassTrib de cada item contra a tabela de regras por NCM (*config/regras_anexos_ncm.csv*) e define o cClassTrib usado na simulação. "
             "Também classifica os itens sujeitos ao Imposto Seletivo.")
    opcoes = ["sistema", "informado", "informado_validado"]
    padrao = {"regra": "sistema", "cadastro": "informado", "cadastro_validado": "informado_validado"}.get(
        cfg.gerais().get("politica_cclasstrib", "sistema"), cfg.gerais().get("politica_cclasstrib", "sistema"))
    politica = st.radio("Política para o cClassTrib final", opcoes, horizontal=True,
                        format_func={"sistema": "Enquadramento do sistema (regras por NCM)", "informado": "cClassTrib informado pelo cliente",
                                     "informado_validado": "Informado, retirando benefícios sem lastro"}.get,
                        index=opcoes.index(padrao) if padrao in opcoes else 0)
    if st.button("⚙️ Processar benefícios", type="primary"):
        with st.spinner("Validando enquadramentos…"):
            processar_beneficios(c, cfg, politica)
        st.rerun()
    if banco.existe(c, "beneficios"):
        df = banco.ler(c, "SELECT * FROM beneficios")
        r = resumo_beneficios(df)
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Itens analisados", f"{len(df):,}".replace(",", "."))
        k2.metric("Oportunidades", f"{(df.situacao == 'BENEFICIO_NAO_APROVEITADO').sum():,}".replace(",", "."))
        k3.metric("Riscos", f"{df.situacao.isin(['BENEFICIO_SEM_LASTRO', 'DIVERGENCIA_CCLASSTRIB']).sum():,}".replace(",", "."))
        k4.metric("Inconsistências", f"{df.situacao.isin(['REDUCAO_INCOERENTE', 'CCLASSTRIB_DESCONHECIDO', 'NCM_INVALIDA']).sum():,}".replace(",", "."))
        st.dataframe(r.style.format({"faturamento": brl, "% faturamento": "{:.1%}"}), use_container_width=True, hide_index=True)
        filtro = st.multiselect("Filtrar situação", list(ROTULOS), default=[s for s in ROTULOS if not s.startswith("OK")], format_func=ROTULOS.get)
        st.dataframe(df[df.situacao.isin(filtro)], use_container_width=True, hide_index=True, height=420)
        st.download_button("⬇️ Baixar validação de benefícios (CSV)", para_csv(df, cfg), "beneficios.csv", "text/csv")
        st.dataframe(df.groupby(["grupo"]).agg(itens=("item", "count"), faturamento=("faturamento", "sum")).reset_index().style.format({"faturamento": brl}), hide_index=True)

# ------------------------------------------------------------------ PASSO 3
elif passo.startswith("3"):
    st.header("Passo 3 – Processar resultado (custo, margem atual e projeção 2025–2033)")
    st.write("Calcula o custo médio de compra, cruza com as vendas, apura a margem e a carga atuais e projeta cada linha de venda ano a ano (motor vetorizado). "
             "Ajuste o cronograma e as alíquotas na tela **Parâmetros** antes de processar.")
    if st.button("▶️ Processar resultado", type="primary"):
        barra = st.progress(0.0, "Iniciando…")
        try:
            info = processar_resultado(c, cfg, progresso=lambda p, m: barra.progress(min(p, 1.0), m))
            st.success(f"{info['linhas']:,} linhas × {info['anos']} anos em {info['segundos']:.1f} s".replace(",", "."))
        except RuntimeError as e:
            st.error(str(e))
    if banco.existe(c, "resultado_agregado"):
        tot = banco.ler(c, "SELECT * FROM resultado_agregado WHERE dimensao='total' ORDER BY ano")
        a0, a1 = tot.ano.min(), tot.ano.max()
        cols = st.columns(4)
        for col, ano in zip(cols, [a0, 2027, 2029, a1]):
            x = tot[tot.ano == ano]
            if len(x): col.metric(f"Margem bruta {ano}", f"{x.margem_bruta.iloc[0]:.1%}", f"{x.variacao_lucro_vs_base.iloc[0] / 1e6:,.1f} mi vs {a0}".replace(",", "X").replace(".", ",").replace("X", "."))
        st.subheader("Trajetória")
        graf = tot.assign(ano=tot["ano"].astype(str)).set_index("ano")[["lucro_bruto", "tributo_recolher", "imposto_seletivo"]]
        st.line_chart(graf.rename(columns={"lucro_bruto": "Lucro bruto", "tributo_recolher": "Tributo a recolher", "imposto_seletivo": "Imposto Seletivo"}))
        st.subheader("DRE e reconciliação do CMV")
        dre = tabela(c, "dre")
        st.dataframe(dre, use_container_width=True, hide_index=True, height=600)
        st.subheader("Cobertura de custo")
        st.dataframe(banco.ler(c, "SELECT * FROM resumo_custo ORDER BY receita_bruta DESC").style.format({"receita_bruta": brl}), hide_index=True)
        dim = st.selectbox("Abrir por", ["grupo", "capitulo", "uf", "categoria_is", "item"])
        ano = st.selectbox("Ano", sorted(tot.ano.unique()), index=len(tot) - 1)
        d = banco.ler(c, "SELECT chave, descricao, linhas, receita_bruta, lucro_bruto, margem_bruta, tributo_recolher, imposto_seletivo, carga_com_is, variacao_lucro_vs_base, variacao_teorica_preco FROM resultado_agregado WHERE dimensao=? AND ano=? ORDER BY receita_bruta DESC", (dim, int(ano)))
        st.dataframe(d, use_container_width=True, hide_index=True)

# ------------------------------------------------------------------ PASSO 4
elif passo.startswith("4"):
    st.header("Passo 4 – Exportar resultados (CSV)")
    st.write("Arquivos em CSV com ';' e vírgula decimal (abrem direto no Excel).")
    for nome in CONSULTAS:
        try:
            df = tabela(c, nome)
        except Exception:
            continue
        st.download_button(f"⬇️ {nome}.csv ({len(df):,} linhas)".replace(",", "."), para_csv(df, cfg), f"{nome}.csv", "text/csv", key=nome)
    st.subheader("Resultado linha a linha (tabelão)")
    anos = st.multiselect("Anos", cfg.parametros_anos().ano.tolist(), default=[2025, 2027, 2033])
    if st.button("Gerar CSV linha a linha"):
        with st.spinner("Gerando…"):
            arqs = exportar_linhas(c, cfg, anos)
        for a in arqs:
            st.write(f"Gravado: `{a}`")
            if a.stat().st_size < 150 * 1024 * 1024:
                st.download_button(f"⬇️ {a.name}", a.read_bytes(), a.name, "text/csv", key=str(a))

# ------------------------------------------------------------------ PARÂMETROS
else:
    st.header("Parâmetros da simulação")
    st.caption("As tabelas ficam na pasta config/ (CSV). Alterações aqui são gravadas nos arquivos.")
    for nome, arq in [("Cronograma por ano", "parametros_anos.csv"), ("Grupos de cClassTrib", "grupos_cclasstrib.csv"), ("Imposto Seletivo (hipóteses)", "imposto_seletivo.csv"),
                      ("CFOPs de compra", "cfop_compras.csv"), ("CST de PIS/COFINS", "cst_pis_cofins.csv"), ("Parâmetros gerais", "parametros_gerais.csv")]:
        with st.expander(nome, expanded=arq == "parametros_anos.csv"):
            df = pd.read_csv(cfg.pasta / arq, sep=";", dtype=str, keep_default_na=False)
            ed = st.data_editor(df, num_rows="dynamic", use_container_width=True, key=arq)
            if st.button(f"Salvar {arq}", key="s" + arq):
                ed.to_csv(cfg.pasta / arq, sep=";", index=False, encoding="utf-8"); st.success("Salvo.")
    with st.expander("Tabela de regras NCM → cClassTrib (Anexos)"):
        st.write("Edite em config/regras_anexos_ncm.csv (Excel). Linhas atuais:", len(cfg.regras_anexos()))
        st.dataframe(cfg.regras_anexos(), use_container_width=True, hide_index=True)
