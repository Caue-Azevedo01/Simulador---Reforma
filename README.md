# Simulador da Reforma Tributária do Consumo

Simulação dos efeitos do **IBS/CBS por cClassTrib** e do **Imposto Seletivo** sobre a margem e a carga tributária de um varejista ou atacarejo no Lucro Real, de 2025 (modelo atual) a 2033 (IBS/CBS pleno).

A metodologia foi construída e validada no projeto Cliente (out/2026) e agora está transformada em ferramenta. A referência completa do estudo original está em `docs/99_referencia_estudo_Cliente.md`.

> BMS Consultoria Tributária – uso interno.

---

## Painel local (como o painel de IRPJ e CSLL)

O jeito principal de usar o simulador é o **painel**: um programa de janela no Windows, sem navegador e sem servidor. Ele abre pelo atalho **"Simulador Reforma Tributaria"** na Área de Trabalho, ou com um duplo clique em `Abrir painel Reforma.bat`.

- **Projetos:** cada cliente é um projeto, listado à esquerda. As planilhas são copiadas para `Projetos do painel/<id>/`, junto com o banco (`simulador.db`) e o resumo. O painel reabre no último projeto usado.
- **Modo claro e escuro:** a chave fica no pé da lista de projetos.
- **Processamento em segundo plano:** o cálculo roda em outro processo (`python -m simulador.tarefas`), então a janela não trava e o log aparece na hora.

| Aba / passo | O que faz |
|---|---|
| **1 · Documentos** | O botão *Planilhas modelo…* gera as planilhas vazias para o cliente. *Adicionar pasta…* e *Adicionar arquivos…* importam as planilhas preenchidas, e o painel **reconhece sozinho** se cada uma é Entradas, Saídas ou Cadastro, pelas colunas. O checklist mostra o que falta. Depois, escolha a política do cClassTrib e clique em **▶ Processar**: o painel importa, valida os benefícios e projeta 2025–2033 |
| **2 · Benefícios** | Validação do enquadramento nos **Anexos da LC 214/2025**: oportunidades, riscos, inconsistências e itens sem cadastro, com o faturamento envolvido em cada caso |
| **3 · Resultado** | Indicadores, gráfico do lucro bruto por ano, projeção ano a ano, visões por grupo, UF e Imposto Seletivo, cobertura de custo e DRE. No rodapé fica o botão **⤓ Exportar Excel**, com a opção de gerar também os CSVs |
| **Parâmetros** | Abre no Excel as tabelas de `config/` (cronograma, grupos de cClassTrib, regras por NCM, IS, CFOPs, CSTs) e mostra o cronograma em uso |
| **Manual** | Documentos aceitos, passo a passo, políticas e dicas |

Se os documentos, a política ou os parâmetros mudarem depois do processamento, o painel avisa que o resultado ficou desatualizado.

O **relatório em Excel** tem as abas Resumo (indicadores por ano e gráfico), DRE, Por grupo, Por tipo mercadológico (capítulo da NCM, 2 dígitos), Por UF, Imposto Seletivo, Por item, Benefícios, Cobertura de custo e Premissas. Junto sai a **apresentação em PowerPoint** (padrão BMS, mesmo nome do Excel).

## Instalação (Windows)

1. Instale o **Python 3.10 ou superior** (o mesmo do painel de IRPJ serve).
2. Dê um duplo clique em `instalar_dependencias.bat`.
3. Dê um duplo clique em `criar_atalho.bat`, que cria o atalho com o ícone na Área de Trabalho.
4. Abra o painel pelo atalho.

Para testar sem dados de cliente, rode `python tests/gerar_exemplo.py`: ele grava planilhas fictícias em `data/exemplo/`, que podem ser adicionadas a um projeto de teste. Para os testes automáticos: `python -m pytest -q`.

**Alternativas ao painel** (mesmo motor de cálculo; rode a partir da pasta do projeto com `PYTHONPATH=src`):

- **Interface web (Streamlit):** `executar_app.bat` ou `python -m streamlit run app/app.py`. Usa o banco único `data/simulador.db`, não os projetos do painel.
- **Linha de comando:**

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

O sistema usa o banco de dados padrão do Python, **SQLite**, sem servidor e sem instalação. No painel, cada projeto tem o seu (`Projetos do painel/<id>/simulador.db`), recriado a cada processamento. A interface web e a linha de comando usam `data/simulador.db`.
- Para consultar, use a extensão *SQLite Viewer* do VS Code ou o *DB Browser for SQLite*.
- Para recomeçar do zero, basta apagar o arquivo (no painel, basta processar de novo).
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
painel_reforma.py       painel local (Tkinter): projetos, documentos, benefícios, resultado, exportação
src/simulador/          motor: leitura, importacao, modelo, beneficios, custo, simulacao, exportacao, banco, config,
                        reconhecimento (tipo de cada planilha), tarefas (processar/exportar do painel), relatorio (Excel)
app/app.py              interface web alternativa (Streamlit)
Projetos do painel/     um projeto por cliente: planilhas copiadas, banco e resumo (fora do Git)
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

- As alíquotas do Imposto Seletivo e a alíquota de referência do IBS/CBS são **hipóteses**, editáveis na aba Parâmetros (pasta `config/`).
- A tabela `config/regras_anexos_ncm.csv` foi montada a partir da revisão de SKUs do projeto Cliente. Ela é uma **base inicial** e deve ser conferida e ampliada com o texto dos Anexos da LC 214/2025 antes de ser usada como regra geral.
- Dados de clientes (planilhas, banco e saídas) **não** vão para o GitHub: estão no `.gitignore`.
