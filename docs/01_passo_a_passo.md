# 01 – Passo a passo do sistema

> **Painel local** (`painel_qt.py`, em Qt/PySide6, atalho na Área de Trabalho e `Abrir painel Reforma.bat`; a versão anterior em Tk continua em `painel_reforma.py`): faz os mesmos passos abaixo em uma janela, no
> modelo do painel de IRPJ e CSLL. O tipo de cada planilha é reconhecido sozinho, os passos 1 a 3 rodam com um clique em
> **Processar** e o passo 4 gera um relatório em Excel. Cada cliente é um projeto, com banco próprio. Este documento
> descreve as regras de cada passo, que valem para o painel e para a linha de comando. Cada projeto pode ter tabelas de parâmetros próprias em `Projetos do painel/<id>/config/`, que substituem as de `config/` (ver `07_github.md`).

```
 [Passo 1] Importar documentos ──► [Passo 2] Processar benefícios ──► [Passo 3] Processar resultado ──► [Passo 4] Exportar CSV
   modelo vazio → entradas,           validação dos Anexos LC 214         custo → margem → 2025–2033          CSVs + tabelão
   saídas e cadastro                   cClassTrib final + IS               agregações + DRE
```

## Fluxo do painel (importação na entrada)

1. **Adicionar arquivos ou pasta:** o painel reconhece o tipo de cada arquivo (nome, colunas e CFOP) e abre a **conferência das
   colunas**: para cada campo, a coluna da planilha e os primeiros valores. Confirme ou troque.
2. **Importar (uma vez por arquivo):** confirmado, o arquivo entra na fila e é lido **uma única vez**. Só as colunas escolhidas, já
   tratadas, vão para o banco do projeto (`dados.db`): CFOP de saída nas Saídas, loja sem dígito verificador e período (data ou
   nome do arquivo). As demais colunas não são guardadas. O arquivo original **não é copiado** e nunca é apagado pelo painel.
   Para usar outra coluna, remova o documento e adicione de novo (ou "Conferir colunas…": o documento é reimportado).
3. **Processar:** antes de processar, o painel mostra o **resumo das vendas importadas** por mês, por CFOP e mês × CFOP (linhas,
   receita, ICMS, PIS/COFINS, IPI), separando o que não é venda (transferência, devolução de compra, remessa, cupom já registrado
   no ECF – ver `config/cfop_vendas.csv`). Marque os CFOPs e os **meses de vendas** a simular; o resumo pode ser exportado em Excel. As compras servem só para o custo
   das mercadorias vendidas: todas as que estão no banco, até o mês de cada venda, valem (compra do mês ou a mais recente antes).
   O processamento lê direto do banco, sem abrir os arquivos de novo; reprocessar (outros parâmetros, política ou meses) não
   reimporta nada.
4. **Exportar:** Excel e apresentação em PowerPoint.

Projetos de versões anteriores (arquivos copiados, ainda não importados): botão **Importar pendentes**, com as colunas já conferidas.

A barra lateral mostra a situação de cada passo, que fica gravada na tabela `etapas`. Cada passo pode ser refeito: por exemplo, mudar um parâmetro e reprocessar o Passo 3 sem importar de novo.

## Passo 1 – Importar documentos

1. **Planilhas modelo:** quatro botões geram o modelo completo ou um modelo por tipo (Entradas, Saídas, Cadastro), vazio, com os nomes exatos das colunas e uma aba de instruções. Envie ao cliente para preenchimento (detalhes em `02_layouts_entrada.md`). Os modelos prontos também estão na pasta `modelos/`.
2. **Importar:** escolha o tipo, envie os arquivos preenchidos ou informe os caminhos no disco (recomendado para arquivos grandes; aceita curingas como `C:\pasta\*.xlsx`) e clique em **📥 Importar**.

| Tipo | Conteúdo |
|---|---|
| `entradas` | Notas de compra, uma linha por nota × item. Pode ser um arquivo por mês |
| `saidas` | Vendas do período |
| `cadastro` | Itens com NCM, CST e cClassTrib do IBS/CBS |

**Entradas** e **Saídas** são obrigatórias. O **Cadastro** é opcional: sem ele, o sistema monta o cadastro a partir das Saídas (descrição e NCM de cada item) e enquadra cada item pela NCM. Para cada arquivo e aba, a tela mostra as linhas importadas, as colunas reconhecidas, as obrigatórias que faltaram e os avisos.

**Substituir** (marcado por padrão) apaga a importação anterior do mesmo tipo. Desmarcado, os arquivos são acrescentados (útil para importar mês a mês).

## Passo 2 – Processar benefícios

1. Monta a lista de itens a partir das Saídas (descrição e NCM de maior faturamento de cada item) e junta o Cadastro, se houver.
2. **Enquadra cada item pela NCM** com a tabela de regras (`config/regras_anexos_ncm.csv`, prefixo mais longo) e, havendo cClassTrib informado pelo cliente, compara os dois.
3. Classifica cada item em uma **situação**, com o faturamento envolvido em R$ (ver `05_modulo_beneficios.md`).
4. Define o **cClassTrib final** conforme a política: sistema (padrão), informado ou informado validado.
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

- **CSVs:** `beneficios`, `resumo_custo`, `resultado_total`, `resultado_grupo`, `resultado_tipo_mercadologico` (capítulo da NCM), `resultado_uf`, `resultado_imposto_seletivo`, `resultado_item` e `dre`.
- **Tabelão linha a linha** (`resultado_linhas_AAAA.csv`) para os anos escolhidos. Fica gravado em `data/saida/` e também pode ser baixado.
