# 01 – Passo a passo do sistema

```
 [Passo 1] Importar documentos ──► [Passo 2] Processar benefícios ──► [Passo 3] Processar resultado ──► [Passo 4] Exportar CSV
   saídas, entradas, cadastro         validação dos Anexos LC 214         custo → margem → 2025–2033          CSVs + tabelão
   (+ CONSINCO / RMS opcionais)        cClassTrib final + IS               agregações + DRE
```

A barra lateral mostra a situação de cada passo, que fica gravada na tabela `etapas`. Cada passo pode ser refeito: por exemplo, mudar um parâmetro e reprocessar o Passo 3 sem importar de novo.

## Passo 1 – Importar documentos

| Tipo | Obrigatório | Conteúdo |
|---|---|---|
| `saidas` | sim | Vendas do período (registro de itens do SPED, consolidado por loja × item × CFOP) |
| `entradas` | sim | Notas de compra, uma linha por nota × item (um arquivo por mês, por exemplo) |
| `cadastro` | sim | Revisão de SKUs com NCM revisada, CST e cClassTrib do IBS/CBS |
| `consinco` | não | Base complementar de compras (mesmo layout das entradas) para itens sem compra |
| `rms` | não | Base complementar de compras, casada por **descrição** |

**Como importar:**
- Envie os arquivos pela tela ou informe os caminhos no disco. O caminho é recomendado para arquivos grandes, porque evita o upload; aceita curingas como `C:\pasta\*.xlsx`.
- Todas as abas são lidas. As abas sem as colunas esperadas são ignoradas.
- A tela mostra, por arquivo e aba: linhas importadas, mapeamento das colunas (campo do sistema → coluna da planilha), colunas obrigatórias faltando e avisos.
- Avisos possíveis: quantidade derivada, valor líquido calculado, linhas em que `vl_item` difere da soma do líquido com os tributos, itens duplicados no cadastro.
- **Substituir** (marcado por padrão) apaga a importação anterior do mesmo tipo. Desmarcado, os arquivos são acrescentados (útil para importar mês a mês).

## Passo 2 – Processar benefícios

1. Junta os itens vendidos (com faturamento) com o cadastro.
2. Compara o cClassTrib do cadastro com o previsto para a NCM (`config/regras_anexos_ncm.csv`) e com a tabela de grupos (`config/grupos_cclasstrib.csv`).
3. Classifica cada item em uma **situação**, com o faturamento envolvido em R$ (ver `05_modulo_beneficios.md`).
4. Define o **cClassTrib final** conforme a política escolhida: cadastro, regra ou cadastro validado.
5. Classifica o **Imposto Seletivo** pela NCM (`config/imposto_seletivo.csv`).

**Saída:** resumo por situação, lista filtrável de itens e o CSV `beneficios.csv`.

## Passo 3 – Processar resultado

1. **Custo médio de compra** por chave, seguindo a hierarquia ERP loja+item → ERP item → CONSINCO → RMS, com faixa de plausibilidade no RMS. O resultado é cruzado com cada linha de venda.
2. **Margem e carga atuais (2025)**: PIS/COFINS dos CSTs sem crédito fica no custo, e o IPI da compra é custo.
3. **Projeção 2025–2033** de cada linha, com as fórmulas de `03_premissas_e_formulas.md`.
4. **Agregações:** total, grupo de cClassTrib, capítulo da NCM (com descrição da TIPI), UF, categoria do IS e SKU.
5. **DRE** contábil, composição do CMV (reconciliação) e apuração fiscal, com conferências que devem dar zero.

**Saída:** indicadores, gráfico da trajetória, DRE, cobertura de custo e tabelas por dimensão.

## Passo 4 – Exportar

- **CSVs:** `beneficios`, `resumo_custo`, `resultado_total`, `resultado_grupo`, `resultado_capitulo`, `resultado_uf`, `resultado_imposto_seletivo`, `resultado_item` e `dre`.
- **Tabelão linha a linha** (`resultado_linhas_AAAA.csv`) para os anos escolhidos. Fica gravado em `data/saida/` e também pode ser baixado.
