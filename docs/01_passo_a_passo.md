# 01 – Passo a passo do sistema

```
 [Passo 1] Importar documentos ──► [Passo 2] Processar benefícios ──► [Passo 3] Processar resultado ──► [Passo 4] Exportar CSV
   modelo vazio → entradas,           validação dos Anexos LC 214         custo → margem → 2025–2033          CSVs + tabelão
   saídas e cadastro                   cClassTrib final + IS               agregações + DRE
```

A barra lateral mostra a situação de cada passo, que fica gravada na tabela `etapas`. Cada passo pode ser refeito: por exemplo, mudar um parâmetro e reprocessar o Passo 3 sem importar de novo.

## Passo 1 – Importar documentos

1. **Planilhas modelo:** quatro botões geram o modelo completo ou um modelo por tipo (Entradas, Saídas, Cadastro), vazio, com os nomes exatos das colunas e uma aba de instruções. Envie ao cliente para preenchimento (detalhes em `02_layouts_entrada.md`). Os modelos prontos também estão na pasta `modelos/`.
2. **Importar:** escolha o tipo, envie os arquivos preenchidos ou informe os caminhos no disco (recomendado para arquivos grandes; aceita curingas como `C:\pasta\*.xlsx`) e clique em **📥 Importar**.

| Tipo | Conteúdo |
|---|---|
| `entradas` | Notas de compra, uma linha por nota × item. Pode ser um arquivo por mês |
| `saidas` | Vendas do período |
| `cadastro` | Itens com NCM, CST e cClassTrib do IBS/CBS |

Os três tipos são obrigatórios para simular. Para cada arquivo e aba, a tela mostra as linhas importadas, as colunas reconhecidas, as obrigatórias que faltaram e os avisos.

**Substituir** (marcado por padrão) apaga a importação anterior do mesmo tipo. Desmarcado, os arquivos são acrescentados (útil para importar mês a mês).

## Passo 2 – Processar benefícios

1. Junta os itens vendidos (com faturamento) com o cadastro.
2. Compara o cClassTrib do cadastro com o previsto para a NCM (`config/regras_anexos_ncm.csv`) e com a tabela de grupos (`config/grupos_cclasstrib.csv`).
3. Classifica cada item em uma **situação**, com o faturamento envolvido em R$ (ver `05_modulo_beneficios.md`).
4. Define o **cClassTrib final** conforme a política escolhida: cadastro, regra ou cadastro validado.
5. Classifica o **Imposto Seletivo** pela NCM (`config/imposto_seletivo.csv`).

**Saída:** resumo por situação, lista filtrável de itens e o CSV `beneficios.csv`.

## Passo 3 – Processar resultado

1. **Custo médio de compra** por chave (loja + item; se não houver compra na loja, a média do item na empresa), cruzado com cada linha de venda.
2. **Margem e carga atuais (2025)**: PIS/COFINS dos CSTs sem crédito fica no custo, e o IPI da compra é custo.
3. **Projeção 2025–2033** de cada linha, com as fórmulas de `03_premissas_e_formulas.md`.
4. **Agregações:** total, grupo de cClassTrib, capítulo da NCM (com descrição da TIPI), UF, categoria do IS e SKU.
5. **DRE** contábil, composição do CMV (reconciliação) e apuração fiscal, com conferências que devem dar zero.

**Saída:** indicadores, gráfico da trajetória, DRE, cobertura de custo e tabelas por dimensão.

## Passo 4 – Exportar

- **CSVs:** `beneficios`, `resumo_custo`, `resultado_total`, `resultado_grupo`, `resultado_capitulo`, `resultado_uf`, `resultado_imposto_seletivo`, `resultado_item` e `dre`.
- **Tabelão linha a linha** (`resultado_linhas_AAAA.csv`) para os anos escolhidos. Fica gravado em `data/saida/` e também pode ser baixado.
