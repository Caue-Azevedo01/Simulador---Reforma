# 04 – Modelo de dados (SQLite – `data/simulador.db`)

O banco de dados padrão do sistema é o **SQLite**:
- é embutido no Python, sem servidor e sem instalação;
- guarda tudo em um arquivo único, que pode ser apagado para recomeçar do zero;
- pode ser aberto no VS Code (extensão *SQLite Viewer*) ou no *DB Browser for SQLite*.

Para usar outro banco (PostgreSQL, SQL Server), basta trocar `banco.conectar()`. O restante do código usa `pandas.read_sql` e `to_sql`, que funcionam com SQLAlchemy.

| Tabela | Criada no | Chave | Conteúdo |
|---|---|---|---|
| `importacoes` | Passo 1 | id | Log de cada arquivo e aba importados: tipo, linhas, mapeamento de colunas (JSON), avisos (JSON) |
| `etapas` | todos | etapa | Situação de cada passo: `1_importacao`, `2_beneficios`, `3_resultado` |
| `entradas` | Passo 1 | — (índices loja+item, item) | loja (código ou CNPJ), cnpj, periodo (AAAA-MM), item, descricao, cfop, cst_cofins, quantidade, vl_liquido, icms, ipi, pis_cofins (PIS + COFINS), arquivo |
| `saidas` | Passo 1 | id | loja (código ou CNPJ), cnpj, periodo (AAAA-MM), uf, item, descricao, ncm, cfop, quantidade, receita_bruta (Valor do Item), icms, ipi, pis_cofins (PIS + COFINS), valor_liquido, arquivo |
| `cadastro` | Passo 1 | item | descricao, ncm, cst, cclasstrib, reducao_informada, base_legal, ean |
| `beneficios` | Passo 2 | item | ncm, capitulo, linhas, faturamento, cclasstrib_informado/regra/final, grupo, reducao_final, anexo, artigo_lc214, situacao, descricao_situacao, mensagem, categoria_is, aliquota_is |
| `custos_saidas` | Passo 3 | saida_id | status_custo, com_custo, cliq, ci, ipi, pcnc, cpc (valores da linha no período-base) |
| `resumo_custo` | Passo 3 | status_custo | Linhas e receita por situação de custo (cobertura) |
| `resultado_agregado` | Passo 3 | dimensao, chave, ano | Somas por dimensão (total, grupo, capitulo, uf, periodo, categoria_is, item): receita_bruta, débitos e créditos de ICMS/PIS-COFINS/CBS/IBS, receita_liquida, custo_compra, ipi_custo, imposto_seletivo, cmv, tributo_recolher, lucro_bruto, receita_req_preco, cbs_ibs_teste, margem_bruta, carga_liquida, carga_com_is, variacao_teorica_preco, variacao_lucro_vs_base, descricao |
| `dre` | Passo 3 | ordem, ano | Linhas da DRE, da composição do CMV e da apuração fiscal |
| `base_info` | Passo 3 | — | Meses da base, período inicial e final, fator aplicado na DRE |

O tabelão linha a linha **não** é gravado no banco, para não inflar o arquivo (seriam cerca de 4,3 milhões de linhas para 474 mil vendas × 9 anos). Ele é gerado sob demanda em CSV no Passo 4.

## Banco do projeto no painel: `dados.db` + `simulador.db`

| Arquivo | Conteúdo |
|---|---|
| `dados.db` | Dados importados, um documento por `doc_id` (tabela `documentos`: tipo, arquivo de origem, colunas escolhidas, situação, linhas). As tabelas `entradas`, `saidas` e `cadastro` guardam só as colunas usadas, com a coluna `doc_id`. Remover um documento apaga as linhas dele. A tabela `revisoes` guarda o cClassTrib que o usuário escolheu para cada item revisado no painel. |
| `simulador.db` | Resultados do último processamento (benefícios, custos, projeção, DRE) e a tabela `selecao` (documentos e meses usados). |

No processamento e na exportação, o `simulador.db` liga o `dados.db` (`ATTACH`) e cria views temporárias `entradas`, `saidas` e
`cadastro`, filtradas pelos documentos em uso e, nas Saídas, pelos meses escolhidos (`banco.anexar_dados`). As Entradas não são
filtradas por mês: qualquer compra até o mês da venda serve de base de custo.
