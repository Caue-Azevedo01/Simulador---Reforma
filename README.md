# Simulador da Reforma Tributária do Consumo

Simulação dos efeitos do **IBS/CBS por cClassTrib** e do **Imposto Seletivo** sobre a margem, a carga tributária e o resultado de um varejista ou atacarejo no Lucro Real, de 2025 (modelo atual) a 2033 (IBS/CBS pleno).

A metodologia foi construída e validada num estudo real de varejo (out/2026) e transformada em ferramenta. Os dados e valores daquele estudo ficam só na pasta local, fora do Git.

> BMS Consultoria Tributária.

---

## Painel local

O jeito principal de usar o simulador é o **painel** em Qt/PySide6 (`painel_qt.py`): um programa de janela no Windows, sem navegador e sem servidor. Ele abre pelo atalho **"Simulador Reforma Tributaria"** na Área de Trabalho (criado por `criar_atalho.bat`) ou com um duplo clique em `Abrir painel Reforma.bat`.

O painel anterior, em Tkinter (`painel_reforma.py`), continua disponível por `Abrir painel Reforma (versão anterior).bat`. O código que os dois painéis compartilham (sem dependência de interface) fica em `painel_comum.py`.

- **Projetos:** cada cliente é um projeto, listado à esquerda. Tudo do projeto fica em `Projetos do painel/<id>/`: banco, resumo e a configuração própria do cliente (ver abaixo). O painel reabre no último projeto usado.
- **Dois módulos** sobre a mesma lista de projetos (ver abaixo).
- **Processamento em segundo plano:** o cálculo roda em outro processo (`python -m simulador.tarefas`), então a janela não trava e o log aparece na hora.
- Se os documentos ou os parâmetros mudarem depois do processamento, o painel avisa que o resultado ficou desatualizado.

### Módulo 1 – operação (margem e lucro bruto)

| Aba | O que faz |
|---|---|
| **1 · Documentos** | *Planilhas modelo* gera as planilhas vazias para o cliente. *Adicionar arquivos* e *Pasta* importam as planilhas preenchidas; o painel **reconhece sozinho** se cada uma é Entradas, Saídas ou Cadastro, pelas colunas. Entradas e Saídas são obrigatórias; o **Cadastro é opcional** (sem ele, o enquadramento sai pela NCM e pela descrição). Em *Complementos* entram UF das lojas, árvore de produtos, itens importados (IS) e os documentos do módulo 2. Depois, **Processar**: importa, valida os benefícios e projeta 2025–2033 |
| **2 · Benefícios** | Validação do enquadramento nos **Anexos da LC 214/2025** (conferido com a tabela oficial em `config/oficial/`): oportunidades, riscos, inconsistências, NCM a confirmar e itens sem cadastro, com o faturamento envolvido. Revisão manual item a item |
| **3 · Resultado** | Indicadores, gráfico do lucro bruto por ano, projeção ano a ano, visões por grupo, UF e Imposto Seletivo, cobertura de custo e DRE. No rodapé, **Exportar** gera o Excel (e, se pedido, os CSVs) e a apresentação em PowerPoint |
| **Parâmetros** | Tabelas de `config/` e a versão em uso em cada projeto (ver "Configuração por cliente") |
| **Manual** | Documentos aceitos, passo a passo, políticas e dicas |

### Módulo 2 – resultado completo e DRE com créditos

Parte do processamento do módulo 1 e leva a simulação até o lucro líquido, com as despesas e outras receitas da contabilidade:

- **Balancete (ECD)** do ano-base: cada conta de despesa e receita é vinculada a um tratamento de IBS/CBS (regras em `config/despesas_regras.csv` e `config/despesas_tratamentos.csv`), com revisão manual das contas de baixa confiança;
- **Modelo de DRE** do cliente (rubricas com os reduzidos e o plano de contas) e, opcionalmente, a **DRE gerencial**: a DRE do resultado segue a estrutura do cliente;
- **EFD-Contribuições** do ano-base: crédito de PIS/COFINS de hoje sobre despesas, por conta contábil, base da **DRE com créditos** (crédito de hoje × crédito de CBS/IBS na reforma).

O resultado sai em Excel com fórmulas vivas e em apresentação.

## Configuração por cliente

As tabelas de parâmetros têm duas camadas:

- **Global:** `config/<arquivo>.csv`, versionada, vale para todos os clientes e é **genérica** (regras da lei, cronograma, alíquotas de referência, tratamentos-padrão).
- **Do cliente:** `Projetos do painel/<id>/config/<arquivo>.csv`. Quando existe, **substitui** o arquivo global de mesmo nome só naquele projeto. No `parametros_gerais.csv` do projeto basta listar as chaves que mudam.

Na aba **Parâmetros**, a coluna **Em uso** mostra *Global* ou *Deste cliente*. **Personalizar p/ cliente** copia a tabela global para o projeto e abre a cópia. As tabelas que só existem por cliente (sem versão em `config/`, ex.: `dre_linhas_extras`, `dre_contas_extras`, `dre_sem_credito`, `locacao_classes`, `locacao_partes_relacionadas`, `producao_interna`) aparecem como *Não existe (opcional)* e são criadas com **Criar para este cliente**, só com o cabeçalho que o motor espera. Premissas, contas contábeis, locadores e rubricas de um cliente ficam sempre na config do projeto, nunca em `config/`.

## Instalação (Windows)

1. Instale o **Python 3.10 ou superior**.
2. Dê um duplo clique em `instalar_dependencias.bat`.
3. Dê um duplo clique em `criar_atalho.bat`, que cria o atalho com o ícone na Área de Trabalho.
4. Abra o painel pelo atalho.

Para testar sem dados de cliente, rode `python tests/gerar_exemplo.py`: ele grava planilhas fictícias em `data/exemplo/`, que podem ser adicionadas a um projeto de teste. Para os testes automáticos: `python -m pytest -q`.

**Linha de comando** (mesmo motor de cálculo; rode a partir da pasta do projeto com `PYTHONPATH=src`; usa o banco único `data/simulador.db`, não os projetos do painel):

```bash
python -m simulador modelo --pasta modelos          # planilhas modelo vazias
python -m simulador importar --tipo entradas "C:/dados/Entradas*.xlsx"
python -m simulador importar --tipo saidas "C:/dados/Saídas*.xlsx"
python -m simulador importar --tipo cadastro "C:/dados/Cadastro.xlsx"   # opcional
python -m simulador beneficios --politica cadastro
python -m simulador resultado
python -m simulador exportar --linhas 2025 2027 2033
```

## Banco de dados

O sistema usa o **SQLite**, sem servidor e sem instalação. No painel, cada projeto tem o seu banco em `Projetos do painel/<id>/`, recriado a cada processamento. A linha de comando usa `data/simulador.db`.
- Para consultar, use a extensão *SQLite Viewer* do VS Code ou o *DB Browser for SQLite*.
- O modelo de dados está em `docs/04_modelo_dados.md`.

## Desempenho

O que o sistema faz para processar grandes volumes (detalhes em `docs/06_desempenho.md`):
- leitura de Excel com o motor **calamine** (Rust, cerca de 10 vezes mais rápido que o openpyxl);
- vários arquivos lidos **em paralelo**, um processo por arquivo;
- gravação em lote no SQLite, com WAL, `synchronous=OFF`, blocos de 50 mil linhas e índices criados depois da carga;
- cálculo **vetorizado** (NumPy): cada ano é calculado para todas as linhas de uma vez;
- tabelão linha a linha exportado em blocos.

## Estrutura

```
painel_qt.py            painel principal (Qt/PySide6): projetos, módulo 1, módulo 2, parâmetros, manual
painel_reforma.py       painel anterior (Tkinter), aberto por "Abrir painel Reforma (versão anterior).bat"
painel_comum.py         código compartilhado pelos dois painéis (sem tkinter nem Qt)
config/                 tabelas globais de parâmetros e regras (CSV editáveis no Excel) + layouts.json
config/oficial/         tabela oficial de enquadramento (gerada por scripts/atualizar_tabela_oficial.py)
modelos/                planilhas modelo vazias (Entradas, Saídas, Cadastro) para enviar ao cliente
src/simulador/          motor: leitura, importação, benefícios, custo, simulação, despesas, DRE, EFD, relatórios
scripts/                utilitários (tabela oficial, casos de teste da Receita, ícone)
tests/                  dados fictícios e testes automáticos
docs/                   especificação: passos, layouts, premissas e fórmulas, modelo de dados, benefícios, desempenho, GitHub
Projetos do painel/     um projeto por cliente: banco, resumo, config/ do cliente e notas (fora do Git)
data/                   banco e arquivos da linha de comando (fora do Git)
```

## Documentação

| Documento | Conteúdo |
|---|---|
| `docs/01_passo_a_passo.md` | Fluxo das telas e regras de cada passo |
| `docs/02_layouts_entrada.md` | **Layout padrão** das planilhas (Entradas, Saídas, Cadastro), planilha modelo e regras de reconhecimento |
| `docs/03_premissas_e_formulas.md` | **Todas as premissas e fórmulas** (custo, margem, projeção, IS, DRE, despesas, variação de preço) |
| `docs/04_modelo_dados.md` | Tabelas do SQLite |
| `docs/05_modulo_beneficios.md` | Validação do enquadramento nos Anexos da LC 214/2025 |
| `docs/06_desempenho.md` | Otimizações e números de referência |
| `docs/07_github.md` | Versionamento, regra de dados de cliente e configuração por projeto |
| `docs/calculadora_receita_etapa1..4.md` | Estudo da calculadora oficial da Receita (CBS/IBS) e o plano de aproveitamento no simulador |
| `docs/prompt_ajuste_tratamentos_despesas.md` | Especificação dos tratamentos de despesas do módulo 2 segundo a LC 214/2025 |

## Avisos

- As alíquotas do Imposto Seletivo e a alíquota de referência do IBS/CBS são **hipóteses**, editáveis na aba Parâmetros (pasta `config/`).
- A tabela `config/regras_anexos_ncm.csv` nasceu da revisão de SKUs de um varejista e é conferida contra a tabela oficial (`config/oficial/`). Para outros setores, revise e amplie com o texto dos Anexos da LC 214/2025.
- **Dados de cliente nunca vão para o Git.** `Projetos do painel/` (com a config de cada cliente), `data/`, bancos, planilhas, CSVs fora de `config/` e `tests/fixtures/`, apresentações e PDFs estão no `.gitignore`. Detalhes em `docs/07_github.md`.
