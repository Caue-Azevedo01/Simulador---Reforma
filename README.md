# Simulador da Reforma Tributária do Consumo

Simulação dos efeitos do **IBS/CBS por cClassTrib** e do **Imposto Seletivo** sobre a margem e a carga tributária de um varejista ou atacarejo no Lucro Real, de 2025 (modelo atual) a 2033 (IBS/CBS pleno).

A metodologia foi construída e validada no projeto Cliente (out/2026) e agora está transformada em ferramenta. A referência completa do estudo original está em `docs/99_referencia_estudo_Cliente.md`.

> BMS Consultoria Tributária – uso interno.

---

## Como funciona: 3 passos e uma exportação

| Passo | Botão | O que faz | Onde fica o resultado |
|---|---|---|---|
| **1. Importar documentos** | 📄 Planilhas modelo · 📥 Importar | Gera as **planilhas modelo vazias** para o cliente preencher (Entradas, Saídas e Cadastro, com instruções). Depois lê as planilhas preenchidas, identifica as colunas pelo nome e grava no banco | tabelas `entradas`, `saidas`, `cadastro` |
| **2. Processar benefícios** | ⚙️ Processar benefícios | Valida o enquadramento de cada item nos **Anexos da LC 214/2025** (alíquota zero e reduções), aponta oportunidades, riscos e inconsistências e define o cClassTrib usado na simulação. Classifica o Imposto Seletivo | tabela `beneficios` |
| **3. Processar resultado** | ▶️ Processar resultado | Custo médio de compra → margem e carga atuais → projeção ano a ano (2025–2033) de cada linha de venda → agregações (grupo, capítulo NCM, UF, categoria do IS, SKU) → DRE com reconciliação do CMV | tabelas `custos_saidas`, `resultado_agregado`, `dre` |
| **4. Exportar** | ⬇️ (download) | CSV de cada tabela (`;` e vírgula decimal) e o tabelão linha a linha por ano | `data/saida/` ou download |

A tela **Parâmetros** permite editar o cronograma (CBS, IBS, fator do ICMS, vigência de PIS/COFINS, IPI e IS), os grupos de cClassTrib, as alíquotas hipotéticas do IS, os CFOPs de compra, os CSTs de PIS/COFINS e os parâmetros gerais.

## Instalação e execução (Windows / VS Code)

1. Instale o **Python 3.10 ou superior**.
2. Abra a pasta no **VS Code** (`Arquivo → Abrir pasta…`) e aceite as extensões recomendadas.
3. Instale as dependências com `instalar_dependencias.bat` ou, no terminal:
   ```bash
   python -m pip install --user -r requirements.txt
   ```
4. Abra a interface com `executar_app.bat`, ou pelo VS Code em `Executar e Depurar → "Interface (Streamlit)"`, ou no terminal:
   ```bash
   python -m streamlit run app/app.py
   ```
   O navegador abre em http://localhost:8501.
5. Para testar sem dados de cliente:
   ```bash
   python tests/gerar_exemplo.py
   ```
   Isso gera planilhas fictícias em `data/exemplo/`. Para os testes automáticos: `python -m pytest -q`.

**Linha de comando** (alternativa à interface; rode a partir da pasta do projeto com `PYTHONPATH=src`):

```bash
python -m simulador modelo --pasta modelos          # planilhas modelo vazias
python -m simulador importar --tipo entradas "C:/dados/Entradas*.xlsx"
python -m simulador importar --tipo saidas "C:/dados/Saídas*.xlsx"
python -m simulador importar --tipo cadastro "C:/dados/Cadastro.xlsx"
python -m simulador beneficios --politica cadastro
python -m simulador resultado
python -m simulador exportar --linhas 2025 2027 2033
```

## Banco de dados

O sistema usa o banco de dados padrão do Python, **SQLite**: um arquivo único em `data/simulador.db`, sem servidor e sem instalação.
- Para consultar, use a extensão *SQLite Viewer* do VS Code ou o *DB Browser for SQLite*.
- Para recomeçar do zero, basta apagar o arquivo.
- O modelo de dados está em `docs/04_modelo_dados.md`.

## Desempenho

O que o sistema faz para processar grandes volumes (detalhes em `docs/06_desempenho.md`):
- leitura de Excel com o motor **calamine** (Rust, cerca de 10 vezes mais rápido que o openpyxl);
- vários arquivos lidos **em paralelo**, um processo por arquivo;
- gravação em lote no SQLite, com WAL, `synchronous=OFF`, blocos de 50 mil linhas e índices criados depois da carga;
- cálculo **vetorizado** (NumPy): cada ano é calculado para todas as linhas de uma vez, sem laço linha a linha;
- tabelão linha a linha exportado em blocos.

## Estrutura

```
config/                 tabelas de parâmetros e regras (CSV editáveis no Excel) + layouts.json (layout padrão das planilhas)
modelos/                planilhas modelo vazias (Entradas, Saídas, Cadastro) para enviar ao cliente
src/simulador/          motor: leitura, importacao, modelo, beneficios, custo, simulacao, exportacao, banco, config
app/app.py              interface passo a passo (Streamlit)
tests/                  dados de exemplo e testes automáticos
docs/                   especificação: passos, layouts, premissas e fórmulas, modelo de dados, benefícios, desempenho, GitHub
legado_Cliente/       scripts originais recuperados do estudo Cliente (referência; fora do Git)
data/                   banco SQLite, arquivos importados e saídas (fora do Git)
```

## Documentação

| Documento | Conteúdo |
|---|---|
| `docs/01_passo_a_passo.md` | Fluxo das telas e regras de cada passo |
| `docs/02_layouts_entrada.md` | **Layout padrão** das planilhas (Entradas, Saídas, Cadastro), planilha modelo e regras de reconhecimento |
| `docs/03_premissas_e_formulas.md` | **Todas as premissas e fórmulas** (custo, margem atual, projeção, IS, DRE, variação teórica de preço) |
| `docs/04_modelo_dados.md` | Tabelas do SQLite |
| `docs/05_modulo_beneficios.md` | Validação do enquadramento nos Anexos da LC 214/2025 |
| `docs/06_desempenho.md` | Otimizações e números de referência |
| `docs/07_github.md` | Como publicar e versionar no GitHub |
| `docs/99_referencia_estudo_Cliente.md` | Especificação original do estudo e valores de referência |

## Avisos

- As alíquotas do Imposto Seletivo e a alíquota de referência do IBS/CBS são **hipóteses**, editáveis na tela Parâmetros.
- A tabela `config/regras_anexos_ncm.csv` foi montada a partir da revisão de SKUs do projeto Cliente. Ela é uma **base inicial** e deve ser conferida e ampliada com o texto dos Anexos da LC 214/2025 antes de ser usada como regra geral.
- Dados de clientes (planilhas, banco e saídas) **não** vão para o GitHub: estão no `.gitignore`.
