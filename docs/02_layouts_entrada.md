# 02 – Layouts de entrada: colunas que o sistema identifica

## Como as colunas são reconhecidas

- A definição fica em `config/layouts.json`. Para aceitar um nome novo de coluna, basta acrescentar o nome em `aliases`.
- A comparação ignora acentos, maiúsculas e minúsculas, espaços e pontuação. Assim, `Estado ` (com espaço no fim) é igual a `ESTADO`.
- O **cabeçalho** é a linha, entre as 40 primeiras, que tem mais nomes conhecidos. Por isso títulos e linhas de tabela dinâmica antes do cabeçalho são ignorados.
- Abas com menos de 2 colunas reconhecidas são ignoradas. Abas sem uma coluna **obrigatória** são rejeitadas, e a tela mostra qual coluna faltou.
- **Números** aceitam tanto o formato brasileiro (`1.234,56`) quanto o americano (`1234.56`).
- **Códigos** (loja, item, CFOP, CST) são normalizados: `00123`, `123.0` e ` 123 ` viram `123`.

## Saídas (`saidas`)

Vendas do período, normalmente o registro de itens do SPED consolidado por loja × item × CFOP.

| Campo do sistema | Obrig. | Nomes aceitos (exemplos) | Uso |
|---|---|---|---|
| `loja` | ✔ | NFCC_LOJ, LOJA, NROEMPRESA, FILIAL | Chave do custo (loja + item) |
| `uf` | | Estado, UF | Visão por estado |
| `item` | ✔ | cod_item, CODPRODUTO, SEQPRODUTO | Chave com o cadastro e as entradas |
| `descricao` | | descr_item | Busca no RMS; relatórios |
| `ncm` | | cod_ncm, NCM | Usada quando o item não tem NCM no cadastro |
| `cfop` | | cfop | Informativo |
| `quantidade` | ✔ | qtd_c, QUANTIDADE | Custo = custo unitário × quantidade |
| `vl_item` | | vl_item | Receita bruta (preço ao consumidor) |
| `valor_liquido` | | Valor Líquido | Receita sem ICMS, IPI e PIS/COFINS |
| `icms` | | Total ICMS, vl_icms | Débito de ICMS |
| `ipi` | | Total IPI, vl_ipi | Débito de IPI |
| `pis_cofins` | | Total PIS e COFINS (ou `vl_pis` + `vl_cofins`) | Débito de PIS/COFINS |

**Alternativas de cálculo:**
- Sem `valor_liquido`: `valor_liquido = vl_item − ICMS − IPI − PIS/COFINS`.
- Sem `vl_item`: `receita_bruta = valor_liquido + ICMS + IPI + PIS/COFINS`.

**Validação:** o sistema avisa quando `vl_item` difere da soma do líquido com os tributos em mais de R$ 0,05.

## Entradas (`entradas`, `consinco`, `rms`)

Notas de compra, uma linha por nota × item. É o layout dos arquivos mensais do ERP.

| Campo | Obrig. | Nomes aceitos (exemplos) | Uso |
|---|---|---|---|
| `loja` | ✔ | NROEMPRESA, LOJA | Chave loja + item |
| `item` | ✔ | CODPRODUTO, SEQPRODUTO | Chave |
| `descricao` | | DESC PRODUTO | Chave do RMS |
| `cfop` | ✔ | CFOP | Filtro de compras (`config/cfop_compras.csv`) |
| `cst_cofins` | | CST COFINS | Define se o PIS/COFINS gera crédito ou fica no custo (`config/cst_pis_cofins.csv`) |
| `quantidade` | | QUANTIDADE | Base do custo médio ponderado |
| `vl_liquido` | | V.Liq de ICMS, IPI, PIS E COFINS, Preço liquido | Custo de compra sem tributos |
| `vl_contabil` | | Soma de VLRCONTABIL | Alternativa para o líquido |
| `icms`, `ipi`, `pis`, `cofins` | | Soma de VLRICMS, Soma de VLRIPI, Soma de VLRPISCALC, Soma de VLRCOFINSCALC | Créditos e custo |
| `custo_unit`, `icms_unit`, `ipi_unit`, `pc_unit` | | Custo Unitário, Custo ICMS Unit., … | Alternativas quando só há valores unitários |
| `origem` | | Origem valores | Na base CONSINCO, separa as linhas nativas das linhas trazidas do RMS |

**Alternativas de cálculo:**
- Sem `vl_liquido`: `vl_liquido = vl_contabil − ICMS − IPI − PIS − COFINS`.
- Sem `quantidade`: `quantidade = vl_liquido ÷ custo_unit`. Recomenda-se trazer a quantidade da nota.
- Tributos só por unidade: `tributo = tributo_unit × quantidade`.

**Bases complementares:**
- **CONSINCO:** mesmo layout. Linhas marcadas como RMS na coluna `origem` são tratadas como RMS.
- **RMS:** mesmo layout. O casamento é feito pela **descrição**, porque os códigos do RMS são diferentes. A quantidade costuma vir por embalagem, e por isso há a faixa de plausibilidade descrita em `03_premissas_e_formulas.md`.

## Cadastro (`cadastro`)

Revisão de SKUs com NCM revisada, CST e cClassTrib do IBS/CBS. No projeto Cliente, o cabeçalho estava na linha 10.

| Campo | Obrig. | Nomes aceitos (exemplos) | Uso |
|---|---|---|---|
| `item` | ✔ | SEQPRODUTO, COD_ITEM | Chave com as saídas |
| `ncm` | ✔ | NCM BMS, NCM | NCM usada no enquadramento, no capítulo e no IS |
| `cclasstrib` | ✔ | cClassTrib | Grupo de alíquota |
| `ncm_original`, `cst`, `reducao`, `base_legal`, `descricao`, `ean` | | NCM Original, CST, Redução de Alíquota, Base Legal, DESCCOMPLETA, CODACESSO | Validação e relatórios |
