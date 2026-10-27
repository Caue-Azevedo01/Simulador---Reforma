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

Base real do projeto Cliente, medida em 27/10/2026 neste computador. A medição foi feita antes da padronização: na época o projeto também lia as bases complementares CONSINCO/RMS (73 s), que foram retiradas do sistema por serem específicas daquele cliente.

| Etapa | Volume | Tempo |
|---|---|---|
| Importar entradas | 9 arquivos mensais, 892.020 linhas (em paralelo) | 40 s |
| Importar saídas | 3 arquivos, 522.934 linhas (em paralelo) | 40 s |
| Importar cadastro | 20.307 SKUs | 1 s |
| Processar benefícios | 20.307 itens | 3 s |
| Processar resultado | custo + 474.143 linhas × 9 anos + agregações + DRE | 23 s |
| **Total** | | **cerca de 2 min** |

## Conferência com o estudo original

Com as bases complementares, o processamento automático, sem os ajustes manuais de custo feitos no estudo, reproduziu os números da ferramenta manual. No layout padrão, sem CONSINCO/RMS, a cobertura de custo cai um pouco (cerca de 10 mil linhas a menos).

| R$ mi/mês | Estudo manual | Sistema |
|---|---|---|
| Linhas com custo | 474.289 | 474.143 |
| CMV 2025 | 429,0 | 429,0 |
| Imposto Seletivo (2027+) | 23,9 | 23,9 |
| Margem bruta 2025 / 2027 / 2033 | 9,2% / 4,8% / 15,2% | 9,8% / 5,5% / 15,8% |

A diferença de cerca de 0,6 p.p. na margem vem principalmente da cobertura da base. O estudo incluiu custos digitados manualmente na Parte 1, que o sistema não tem. Por isso o sistema simulou R$ 620,7 mi de receita bruta, contra R$ 615,9 mi no estudo.

## Se precisar de mais escala

- Para dezenas de milhões de linhas, trocar o SQLite por **DuckDB** (`pip install duckdb`). É colunar e lê Parquet e CSV diretamente; a interface do pandas é a mesma.
- Converter as planilhas em Parquet na importação, o que exige `pyarrow`.
- Fazer cache por hash do arquivo, para não reler o que não mudou.
