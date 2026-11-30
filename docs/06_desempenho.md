# 06 – Desempenho

## Otimizações implementadas

| Ponto | Técnica | Onde |
|---|---|---|
| Leitura de Excel | Motor **calamine** (Rust) no lugar do openpyxl, cerca de 10 vezes mais rápido | `leitura.py` |
| Vários arquivos | **Paralelismo**: um processo por arquivo (`ProcessPoolExecutor`, núcleos − 1) | `leitura.ler_varios` |
| Gravação no banco | Transação única, blocos de 50 mil linhas, `journal_mode=WAL`, `synchronous=OFF`, cache de 200 MB, índices criados depois da carga | `banco.py` |
| Custo médio | `groupby` e `merge` vetorizados para todas as linhas de uma vez, por nível da hierarquia | `custo.py` |
| Projeção | NumPy: cada ano calcula todas as linhas de uma vez, sem laço linha a linha | `simulacao.calcular_ano` |
| Agregações | `groupby` sobre os vetores do ano; só os agregados vão para o banco | `simulacao._agrega` |
| Tabelão | Gerado sob demanda e gravado em CSV em blocos de 100 mil linhas (não ocupa o banco) | `simulacao.exportar_linhas` |
| Reprocessamento | Cada passo é independente: mudar um parâmetro exige só o Passo 3 | interface e tabela `etapas` |

## Medição de referência

Base real de um varejista (ordem de grandeza de 1 milhão de linhas de entradas, 500 mil linhas de saídas e 20 mil SKUs), medida em out/2026 num notebook de escritório:

| Etapa | Volume | Tempo |
|---|---|---|
| Importar entradas | arquivos mensais, ~1 milhão de linhas (em paralelo) | ~40 s |
| Importar saídas | ~500 mil linhas (em paralelo) | ~40 s |
| Importar cadastro | ~20 mil SKUs | ~1 s |
| Processar benefícios | ~20 mil itens | ~3 s |
| Processar resultado | custo + ~500 mil linhas × 9 anos + agregações + DRE | ~20–25 s |
| **Total** | | **cerca de 2 min** |

## Conferência com o estudo original

O processamento automático, sem os ajustes manuais de custo feitos no estudo de referência, reproduziu os números da ferramenta manual (CMV e Imposto Seletivo iguais; margem bruta com diferença abaixo de 1 p.p.). A diferença vem da cobertura da base: o estudo incluiu custos digitados manualmente, que o sistema não tem. Os valores do estudo ficam só na pasta local do projeto, fora do Git.

## Se precisar de mais escala

- Para dezenas de milhões de linhas, trocar o SQLite por **DuckDB** (`pip install duckdb`). É colunar e lê Parquet e CSV diretamente; a interface do pandas é a mesma.
- Converter as planilhas em Parquet na importação, o que exige `pyarrow`.
- Fazer cache por hash do arquivo, para não reler o que não mudou.
