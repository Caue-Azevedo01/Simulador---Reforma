# 02 – Layout padrão das planilhas de análise

O sistema trabalha com **três planilhas padrão**: Entradas, Saídas e Cadastro. O layout é definido em um único lugar, `config/layouts.json`, e a partir dele são gerados:
- a **planilha modelo vazia**, para enviar ao cliente, pelo botão no Passo 1 ou pelo comando `python -m simulador modelo`;
- o reconhecimento das colunas na importação.

As planilhas modelo prontas estão na pasta `modelos/`:

| Arquivo | Conteúdo |
|---|---|
| `Modelo - Planilhas de Análise (Entradas, Saídas e Cadastro).xlsx` | Abas Instruções, Entradas, Saídas e Cadastro |
| `Modelo - Entradas.xlsx`, `Modelo - Saídas.xlsx`, `Modelo - Cadastro.xlsx` | Uma aba de preenchimento por arquivo, com Instruções |

**Na planilha modelo:**
- a linha 1 de cada aba traz o nome exato da coluna;
- cabeçalho **azul** indica coluna obrigatória, e **cinza**, opcional;
- cada cabeçalho tem um comentário com o tipo, a descrição e um exemplo;
- a aba **Instruções** explica o preenchimento.

## Regras de reconhecimento na importação

- O nome do modelo é sempre aceito. Também são aceitos **nomes alternativos** (`aliases` no `layouts.json`), como os de relatórios de ERP ou do SPED. A comparação ignora acentos, maiúsculas e minúsculas, espaços e pontuação.
- O cabeçalho pode estar em qualquer uma das 40 primeiras linhas; títulos e linhas em branco antes dele são ignorados (também no CSV:
  o separador – `;`, `,`, tabulação ou `|` – é o que aparece de forma constante nas ~50 primeiras linhas).
- **CSV/TXT:** UTF-8 (com ou sem BOM) ou ANSI do Windows (cp1252), conferidos no início e no fim do arquivo; um byte fora do padrão
  vira `�` na descrição sem interromper a importação. Linhas que o leitor descarta (aspas abertas, colunas a mais) são contadas no aviso.
- **Mesma coluna em dois campos:** na conferência, o usuário pode indicar a mesma coluna para dois campos (ex.: CNPJ como Loja e como
  CNPJ). Se a mesma coluna for indicada para PIS e para COFINS, ela é usada uma vez, como PIS + COFINS (total).
- Se o arquivo tiver as abas do modelo (Entradas, Saídas, Cadastro), **só a aba do tipo importado é lida**. Assim, o cliente pode devolver tudo num arquivo só.
- **Sugestão pelo nome** (`palavras` no `layouts.json`): sem nome exato, o sistema procura as partes do nome da coluna. Exemplos: `FISI_ITE` → item,
  `FISI_DCR` → descrição, `FISI_ICM_VAL` → ICMS, `FISI_CTB_VAL` → valor contábil, `FISI_QTD_UNI` → quantidade. A ordem dos grupos de palavras define a
  prioridade, e `excluir` descarta colunas parecidas (ex.: a base e a alíquota do ICMS não viram "Valor ICMS").
- **Loja em relatórios com origem e destino da nota** (ex.: `FISC_ORG` / `FISC_DST`): nas **Entradas** a loja é o **destino**, porque a origem é o
  fornecedor; nas **Saídas** a loja é a **origem**, porque o destino é o cliente.
- **Conferência pelo conteúdo** das 100 primeiras linhas: a sugestão só vale se o conteúdo bater (`conteudo`: texto, ncm, cfop, uf, cnpj, data, numero).
  Sem nome nenhum, a **descrição** é a coluna de texto variado mais longo, e a **NCM** é a coluna de 8 dígitos (`descobrir`).
- **Nome do arquivo (e da aba):**
  - *Tipo*: Compras / Entradas / Aquisições → Entradas; Vendas / Saídas / Faturamento / NFC-e → Saídas; Cadastro → Cadastro. Havendo CFOP, o CFOP
    decide, e a divergência com o nome aparece na observação.
  - *Período*: `DEZEMBRO.2025`, `Abril 2025`, `04.25`, `01.2024` (aba), `01 a 03.25`, `DE 04 A 12.2025`, `Abr-Dez 2025` ou só o ano (`2024`).
    Arquivo ou aba de **um mês só, sem coluna de data**, usa esse mês. Na conferência, as datas de dentro do arquivo são comparadas com o
    período do nome (ex.: "VENDAS 01 a 03.25" com dados de abril a dezembro é apontado).
- **Datas aceitas:** `2025-12-01`, `01/12/2025`, `12/2025`, `202512`, `20251201`, `01122025` (DDMMAAAA, como na ECD), `DEZEMBRO/2025` e
  número de série do Excel. Mês fora de 1 a 12 (`2025-13`) é data inválida. O formato de 7 dígitos do ERP RMS `1250101` (século + AAMMDD
  = 01/01/2025) só vale com o parâmetro `data_7_digitos_rms` = 1 na config do projeto. Linha com data não reconhecida em arquivo de um
  mês só recebe o mês do nome do arquivo.
- **Relatório fiscal misto** (livro fiscal do ERP com entradas, saídas e códigos 8xxx/9xxx): importado como Saídas, só entram as linhas de CFOP
  5/6/7xxx; o aviso da importação diz quantas linhas e quanto valor ficaram de fora. Na conferência, "Sugerir de novo" refaz a identificação das colunas.
- **Loja com dígito verificador** (ex.: ERP RMS – módulo 11, pesos 2, 3, 4… da direita para a esquerda; 19 = loja 1, 27 = loja 2,
  124 = loja 12): com o parâmetro `loja_digito_verificador` = 1 na config do projeto, o dígito é retirado na importação, para casar com
  os outros arquivos. Exige pelo menos 5 códigos e 95% batendo, ou o cabeçalho citar o DAC. Desligado (padrão), o código fica como veio e
  a importação só avisa quando parece ter o dígito.
- **Correções de quantidade nas Saídas** (extrações agregadas de alguns ERPs), só com parâmetro na config do projeto:
  `ratear_quantidade_repetida` = 1 (quantidade total da loja repetida em cada CFOP, rateada pela receita) e
  `corrigir_unidade_quantidade` = 1 (preço unitário 5x fora do típico do item no mês: quantidade refeita pelo preço típico; vazio = segue
  o rateio). O aviso da importação diz quantas linhas mudaram; a quantidade original fica em `quantidade_original`.
- **Arquivos grandes:** só as colunas usadas ficam em memória; as abas são lidas uma por vez e os arquivos grandes um de cada vez, gravados
  no banco antes do próximo. Se uma aba não cabe com folga na memória livre (cerca de 60 bytes por célula), ela é lida linha a linha: usa
  pouca memória, mas é bem mais lento (1 milhão de linhas × 89 colunas ≈ 16 min). CSV é lido em blocos. Aba com o número máximo de linhas
  do Excel (1.048.576) gera aviso de possível arquivo cortado.
- **Tipo do documento:** planilha com quantidade e valor é de movimento, nunca Cadastro. Entre Entradas e Saídas, decide o CFOP (1/2/3xxx = entrada,
  5/6/7xxx = saída).
- **Conferência antes de importar (painel):** ao clicar em Processar, abre a janela com o tipo de cada documento e a coluna usada em cada campo
  (✔ nome, ≈ sugestão/conteúdo, ✎ escolhida), com os primeiros valores. A escolha fica gravada no projeto e vale na importação.
  Arquivo "não reconhecido": duplo clique para indicar o tipo e as colunas que faltam.
- **Períodos (mês a mês)**, na mesma janela: o período do trabalho é sempre o das **Saídas**; a aba lista cada mês com as linhas e a receita de
  vendas e as linhas e o valor das compras, e mostra de onde vem o custo (compras do mês ou a compra mais recente). Alerta mês sem vendas
  dentro do período, mês com receita abaixo de 30% da mediana (arquivo incompleto?) e venda sem compra até aquele mês.
- Falta de coluna obrigatória: a aba é rejeitada e a tela mostra qual coluna faltou.
- **Números** aceitam o formato brasileiro (`1.234,56`, `1.500` = mil e quinhentos), o americano (`1234.56`, `1,234.56`), `R$`, espaços e
  negativo entre parênteses (`(5,00)` = −5).
- **Códigos** (loja, item, CFOP) são normalizados: `00123` e `123,0` viram `123`; texto que não é número inteiro (`1.5`, `1E3`, código de
  20 dígitos) fica como veio. O **CST de PIS/COFINS** fica com 2 dígitos (`4` e `04` viram `04`).
- **NCM** vazia continua vazia (o item aparece como NCM inválida no enquadramento); NCM de 7 dígitos ganha o zero à esquerda.
- **Entradas:** PIS e COFINS podem vir numa coluna só (`PIS + COFINS (total)`, usada quando não há as colunas separadas). Sem a coluna de
  CST PIS/COFINS, o parâmetro `cst_pis_cofins_padrao_entradas` (config do projeto) aplica um CST único a todas as linhas.

## Aba "Entradas" – notas de compra

Notas fiscais de compra para revenda, uma linha por nota × item. Devem cobrir as compras que formaram o estoque vendido; o recomendado é de 6 a 12 meses.

| Coluna (modelo) | Obrig. | Tipo | O que informar | Uso no cálculo |
|---|---|---|---|---|
| Loja | ✔ (ou CNPJ) | texto | Código da loja/filial (o mesmo das Saídas) | Chave do custo (loja + item) |
| CNPJ da Loja | alternativa | 14 dígitos | CNPJ do estabelecimento, no lugar da Loja | Vira a chave da loja quando não há coluna Loja |
| Data de Entrada | recomendada | data ou AAAA-MM | Data de entrada da nota | Cobertura das compras × vendas e janela de meses do custo |
| Código do Item | ✔ | texto | Código interno do produto | Chave |
| Descrição do Item | | texto | Descrição | Relatórios |
| CFOP | ✔ | número | CFOP da entrada | Só os CFOPs de `config/cfop_compras.csv` entram no custo |
| CST PIS/COFINS | ✔ | número | CST do PIS/COFINS na entrada | CST 50 gera crédito; 70, 72, 73 e 75 ficam no custo (`config/cst_pis_cofins.csv`) |
| Quantidade | ✔ | número | Mesma unidade da venda | Base do custo médio ponderado |
| Valor Líquido | ✔ | R$ | Valor sem ICMS, IPI, PIS e COFINS | Custo de compra líquido |
| Valor ICMS | ✔ | R$ | ICMS destacado | Crédito de ICMS |
| Valor IPI | | R$ | IPI da nota | Custo (não recuperável) |
| Valor PIS | ✔ | R$ | PIS da entrada | Crédito ou custo, conforme o CST |
| Valor COFINS | ✔ | R$ | COFINS da entrada | Crédito ou custo, conforme o CST |

## Aba "Saídas" – vendas

Vendas do período analisado, por exemplo o registro de itens do SPED consolidado por loja × item × CFOP.

| Coluna (modelo) | Obrig. | Tipo | O que informar | Uso no cálculo |
|---|---|---|---|---|
| Loja | ✔ (ou CNPJ) | texto | Código da loja (o mesmo das Entradas) | Chave do custo |
| CNPJ da Loja | alternativa | 14 dígitos | CNPJ do estabelecimento, no lugar da Loja | Vira a chave da loja quando não há coluna Loja |
| Período | ✔ | AAAA-MM ou data | Mês da venda (competência) | Meses da base, anualização da DRE, visão por mês, conferência de cobertura e de duplicidade |
| UF | ✔ | texto | Estado da loja | Visão por estado |
| Código do Item | ✔ | texto | Código interno | Chave com o Cadastro e as Entradas |
| Descrição do Item | | texto | Descrição | Relatórios |
| NCM | ✔ | 8 dígitos | NCM do produto | **Base do enquadramento automático** (cClassTrib) e do Imposto Seletivo |
| CFOP | | número | CFOP da venda | Informativo |
| Quantidade | ✔ | número | Quantidade vendida | Custo = custo unitário × quantidade |
| Valor do Item | ✔ | R$ | Valor da venda, com tributos | Receita bruta (preço ao consumidor) |
| Valor Líquido | | R$ | Receita sem ICMS, IPI, PIS e COFINS | Se vazio, é calculado: Valor do Item − tributos |
| Valor ICMS | ✔ | R$ | ICMS da venda | Débito de ICMS |
| Valor IPI | | R$ | IPI da venda | Débito de IPI |
| Valor PIS | ✔ | R$ | PIS da venda | Débito de PIS/COFINS |
| Valor COFINS | ✔ | R$ | COFINS da venda | Débito de PIS/COFINS |

**Validação:** o sistema avisa quando o Valor do Item difere do Valor Líquido mais os tributos em mais de R$ 0,05.

## Aba "Cadastro" – cClassTrib informado pelo cliente (OPCIONAL)

Sem esta aba, o sistema monta o cadastro a partir das Saídas e enquadra cada item pela NCM. Use-a quando o cliente já tiver o cClassTrib que pretende
praticar: o sistema compara o informado com o seu enquadramento.

Um item por linha.

| Coluna (modelo) | Obrig. | Tipo | O que informar |
|---|---|---|---|
| Código do Item | ✔ | texto | Código interno (o mesmo das Entradas e Saídas) |
| Descrição do Item | ✔ | texto | Descrição |
| EAN | | texto | Código de barras |
| NCM | ✔ | 8 dígitos | NCM revisada (usada no enquadramento, no capítulo e no IS) |
| CST IBS/CBS | | 3 dígitos | 000 = integral; 200 = reduzida ou zero |
| cClassTrib |  | 6 dígitos | Classificação do IBS/CBS (ver `config/grupos_cclasstrib.csv`) |
| Percentual de Redução | | 0 a 1 | 0 = sem redução; 0,6 = 60%; 1 = alíquota zero (conferido no Passo 2) |
| Base Legal | | texto | Fundamento do enquadramento |

## Loja ou CNPJ

A loja pode ser identificada pelo **código** (coluna Loja) ou pelo **CNPJ do estabelecimento** (coluna CNPJ da Loja). Se as duas colunas vierem, a Loja é a chave e o CNPJ fica como informação. O CNPJ é comparado só pelos dígitos, então `12.345.678/0001-90` e `12345678000190` casam.

**Use o mesmo identificador em Entradas e Saídas.** Se nenhuma loja das Saídas aparecer nas Entradas, a conferência da base avisa, e o custo cai para a média do item na empresa.

## Período e conferência da base

O Período (Saídas) e a Data de Entrada (Entradas) aceitam data do Excel, `2025-12`, `12/2025`, `01/12/2025`, `20251201` ou `Dezembro/2025`. Tudo é convertido para `AAAA-MM`.

Depois de importar os três tipos, o sistema confere a base (`importacao.conferir_base`):
- se as lojas das Saídas aparecem nas Entradas;
- se há meses sem vendas no meio do período;
- se as compras cobrem o período das vendas, isto é, se começam antes dele;
- se há linhas de venda repetidas em arquivos diferentes (importação em dobro).

## Como alterar o layout

1. Edite `config/layouts.json`: nome no `modelo`, `obrigatorio`, `tipo`, `exemplo`, `descricao` e `aliases`.
2. Gere a planilha modelo de novo, pelo botão no Passo 1 ou por `python -m simulador modelo`.
3. Se for um campo **novo** usado no cálculo, ajuste também `src/simulador/importacao.py`, que padroniza os dados.
