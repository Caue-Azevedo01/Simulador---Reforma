# 03 – Premissas e fórmulas

Todos os parâmetros ficam em `config/`. Estas fórmulas são as implementadas em `src/simulador/custo.py` e `src/simulador/simulacao.py`, e reproduzem o estudo Cliente (`99_referencia_estudo_Cliente.md`).

## 1. Premissas gerais

1. **Preço ao consumidor constante.** A receita bruta do período-base vale para todos os anos, e a variação de carga recai sobre a margem. O resultado mede o tamanho do efeito; não é previsão de preço.
2. **Volume, mix e custo de compra líquido constantes.** O fornecedor mantém o preço líquido de tributos.
3. **IBS/CBS "por fora".** O débito incide sobre o preço de venda líquido. O crédito incide sobre o custo de compra mais o IS.
4. **Crédito de entrada aproximado** pelo custo das mercadorias vendidas no período. Não há créditos sobre despesas.
5. **Lucro Real, não cumulativo.** No modelo atual, o PIS/COFINS gera crédito só nos CSTs marcados em `cst_pis_cofins.csv` (padrão: CST 50). Nos CSTs 70, 72, 73 e 75 o valor **já está no preço de compra e permanece no custo em todos os anos**.
6. **IPI da compra é custo** e deixa de existir a partir de 2027 (parâmetro `ipi_vigente`).
7. **ICMS antecipado** não é deduzido do custo nem creditado. **ICMS-ST retido** fica no custo (parâmetro `icms_st_retido_credita` = 0).
8. **Compra com ST** (CST ICMS final 60, estadual ou sem ICMS destacado): o ICMS próprio é calculado e vira crédito, para casar com o débito
   de ICMS que a saída registra (ver item 5.1).

## 2. Cronograma (`config/parametros_anos.csv`)

| Ano | CBS | IBS | Fator ICMS | PIS/COFINS | IPI | Teste | IS |
|---|---|---|---|---|---|---|---|
| 2025 | 0 | 0 | 1,0 | 1 | 1 | 0 | 0 |
| 2026 | 0,9% | 0,1% | 1,0 | 1 | 1 | 1 | 0 |
| 2027–2028 | 11,2% | 0,1% | 1,0 | 0 | 0 | 0 | 1 |
| 2029 | 11,3% | 1,77% | 0,9 | 0 | 0 | 0 | 1 |
| 2030 | 11,3% | 3,54% | 0,8 | 0 | 0 | 0 | 1 |
| 2031 | 11,3% | 5,31% | 0,7 | 0 | 0 | 0 | 1 |
| 2032 | 11,3% | 7,08% | 0,6 | 0 | 0 | 0 | 1 |
| 2033 | 11,3% | 17,7% | 0 | 0 | 0 | 0 | 1 |

A alíquota de referência plena é 29,0% (CBS 11,3%, alíquota divulgada pelo TCU, + IBS 17,7%). É uma hipótese editável. A fonte é a EC 132/2023 (art. 128 do ADCT) e a LC 214/2025.

## 3. Grupos de cClassTrib (`config/grupos_cclasstrib.csv`)

| cClassTrib | Grupo | Redução | Anexo / artigo da LC 214/2025 |
|---|---|---|---|
| 000001 | Padrão | 0% | — |
| 200003 | Alíquota zero | 100% | Anexo I, art. 125 (Cesta Básica Nacional) |
| 200014 | Alíquota zero | 100% | Anexo XV, art. 148 (hortícolas, frutas e ovos) |
| 200030 | Redução 60% | 60% | Anexo IV, art. 131 (dispositivos médicos) |
| 200034 | Redução 60% | 60% | Anexo VII, art. 135 (alimentos) |
| 200035 | Redução 60% | 60% | Anexo VIII, art. 136 (higiene pessoal e limpeza) |
| 200038 | Redução 60% | 60% | Anexo IX, art. 138 (insumos agropecuários) |

Para incluir novos cClassTrib, acrescente uma linha. O código não precisa mudar.

## 4. Imposto Seletivo (`config/imposto_seletivo.csv`)

Alíquotas da **Medida Provisória nº 1.399, de 04/11/2026** (DOU de 04/11/2026, edição extra B), para 2027, com efeitos a partir de
**02/02/2027** (art. 19). A alíquota simulada é a final: alíquota inicial × fator de conversão (Anexos IV e V). A ordem das linhas importa:
vale a primeira regra que casar (as NCM específicas vêm antes das genéricas).

| Categoria | NCM | Inicial × fator | Alíquota |
|---|---|---|---|
| Bebidas açucaradas | **só 2202.10.00** (inclui versões zero/diet); a 2202.99.00 fica fora | 2,6% × 1,00 | 2,6% |
| Cervejas de malte | 22.03 | 3,9% × 1,07 | 4,2% |
| Vinhos do Porto, Madeira e Xerez | 2204.21.00, 2204.22.11, 2204.22.19, 2204.29.10 | 13% × 1,23 | 16% |
| Bebidas acima de 14% e refrescantes | 2206.00.90, 2208.90.00 | 13% × 1,23 | 16% |
| Vinhos e outras fermentadas | 22.04, 22.06 (demais) | 6,5% × 1,23 | 8% |
| Vermutes | 22.05 | 9,75% × 1,23 | 12% |
| Rum e aguardentes de cana | 2208.40.00 | 16,25% × 1,23 | 20% |
| Demais destiladas | 22.08 (demais) | 19,5% × 1,23 | 24% |
| Cigarros e cigarrilhas | 2402.20.00 | 66,7% × 1,00 sobre 15% do preço de varejo (art. 212-B do RIPI) + R$ 3,50 por vintena (maço) | 66,7% |
| Demais fumígenos | 24.01 a 24.04 (demais) | 30% × 1,25 | 37,5% |
| Veículos de passeio | 87.03 | 6,3% × 1,21 (sem os ajustes do Anexo II) | 7,62% |
| Veículos comerciais leves | 8704.21, 8704.31, 8704.41.00, 8704.51.00, 8704.60.00, 8704.90.00 | 3,9% × 1,21 (sem os ajustes do Anexo III) | 4,72% |
| Aeronaves | 88.02, exceto 8802.60.00 | 6,5% × 1,04 | 6,8% |
| Barcos a motor | 8903.3 | 10% × 1,20 | 12% |
| Demais embarcações de recreio ou esporte a motor | 89.03 | 6,5% × 1,20 | 7,8% |
| Bens minerais | 2601, 2709.00.10, 2711.11.00, 2711.21.00 | zero até 31/12/2027 (art. 6) | 0% |

Limitações conhecidas: o rum de melaço (24%) e as cigarrilhas Ex 01 da 2402.10.00 (66,7%) não se distinguem pela NCM; os ajustes de veículos por eficiência/fonte de energia não são simulados. De 2028 em diante, as alíquotas de 2027
são mantidas por hipótese, até a lei que o Executivo deve enviar até 31/05/2027.

**Como o IS é calculado:**
```
IS (a) = custo de compra líquido × alíquota IS × is_vigente(a)      (só nos meses a partir de is_mes_inicio)
```
- **2027:** `is_mes_inicio` = 2 em `parametros_anos.csv`. Nas vendas de janeiro não há IS e o IPI dos produtos do IS continua (o IPI só
  é zerado quando o IS começa).
- A coluna `excluir_ncm` traz exceções por prefixo (ex.: 8802.60.00).
- **Cigarros:** `base_calculo` = varejo e `percentual_base` = 0,15: IS = 66,7% × 15% × receita da venda + `especifica_rs` (R$ 3,50) × maços. Maços = quantidade vendida × maços por unidade, lido da descrição (`PCT 10`, `C/10`…; sem indicação, 1).
- É monofásico e sem crédito: entra no custo.
- Entra também na base do crédito de IBS/CBS, porque integra a base do fornecedor.
- A coluna `excluir_descricao_regex` permite excluir itens pela descrição. Exemplo: `\b(ZERO|DIET)\b` exclui as versões zero.
- **Importados (art. 8º da MP):** na importação, a alíquota ad valorem é multiplicada pelo fator de ajuste da coluna `fator_importado`
  (1,45 bebidas alcoólicas e açucaradas; 1,17 veículos, embarcações e aeronaves; 1,00 demais). O simulador aplica o fator na
  **parcela importada das compras de cada item, mês a mês** (sazonalidade das vendas):
  ```
  parcela importada (item, mês) = compras de origem estrangeira ÷ compras do item no mês     (valor contábil, CFOPs de compra)
  origem estrangeira            = 1º dígito do CST do ICMS da entrada = 1, 2, 6 ou 7
  IS = base × alíquota × (1 + parcela importada × (fator_importado − 1)) + parcela específica
  ```
  Só contam os arquivos de compras que informam a origem no CST (algum 1º dígito diferente de 0). No mês sem compra, ou cujo
  arquivo não traz a origem, vale a parcela do item em todas as compras com origem; item sem nenhuma compra com origem
  informada (ex.: código de item de outro sistema), a parcela média da categoria do IS. A parcela fica na tabela `importados_item`;
  o adicional, na coluna `is_importado` do resultado.

## 4.1 Só vendas: natureza das Saídas pelo CFOP (`config/cfop_vendas.csv`)

Relatórios fiscais de saída trazem também operações que não são venda. Elas não têm margem e inflariam a receita:
transferência entre lojas (5152, 5409, 6152…), devolução de compra (5202, 5411, 6202…), remessas e retornos, vasilhame
(5920/5921), bonificação, ajustes de estoque e o **5929** (documento fiscal de operação já registrada no ECF: a venda já está no
cupom, então somar o 5929 duplica a receita).

- A natureza vem dos 3 últimos dígitos do CFOP (5/6/7xxx) na tabela; `simular` = 1 entra, 0 fica fora.
- CFOP fora da tabela: x1xx e x4xx contam como venda; o resto fica fora. Sem CFOP: entra.
- Antes de processar, o painel mostra as vendas importadas por mês e por CFOP (receita, ICMS, PIS/COFINS, IPI) e deixa marcar ou
  desmarcar cada CFOP. A escolha fica no projeto (tabela `cfops_projeto` do `dados.db`) e vale sobre a tabela.
- **Conciliação com o realizado** (tabela `conciliacao_base`, aba “Conciliação realizado” e slide da apresentação):
  ```
  Saídas importadas (todos os CFOPs)
  (−) não são venda, por natureza do CFOP
  (−) itens excluídos no painel
  (=) vendas realizadas do período
  (−) vendas sem custo de compra apurado
  (=) base simulada  =  DRE do ano-base do simulador   (diferença zero em receita, ICMS, PIS/COFINS, IPI, receita líquida, CMV e lucro)
  ```

## 5. Filtro de compras

- Só entram os CFOPs de compra para revenda listados em `config/cfop_compras.csv`.
- **Janela de meses** (`custo_janela_meses` em `parametros_gerais.csv`; 0 = todas as compras): quando a janela é usada, só entram as compras com Data de Entrada entre N meses antes do primeiro mês de vendas e o último mês de vendas. Notas sem data continuam valendo.
- Exige-se valor líquido maior que 0 e quantidade maior que 0.

## 5.1 Custo líquido e crédito de ICMS de cada compra (arquivo bruto do ERP)

Quando as Entradas trazem o **Valor Contábil**, o sistema calcula o custo pelas premissas do estudo Cliente (planilhas
`Aquisições\<mês>.xlsx`, validadas linha a linha: abr–nov/2025 batem centavo a centavo):

```
ICMS próprio  = ICMS destacado                                   (compra normal)
              = alíquota do item × (Valor Contábil − ST retido − IPI)   (ST com alíquota no item)
              = alíquota interna da UF × (Valor Contábil − ST retido)   (ST sem alíquota no item)
Crédito ICMS  = ICMS próprio  (+ ST retido, só se icms_st_retido_credita = 1)
Custo líquido = Valor Contábil − Crédito ICMS − IPI − PIS − COFINS
```

- ST = CST do ICMS terminado em 60, em compra estadual (CFOP 1xxx) ou sem ICMS destacado.
- UF da loja: coluna "UF da Loja" das Entradas; se não vier, a UF da loja nas Saídas. Alíquota interna em `config/aliquota_icms_uf.csv`.
- Sem Valor Contábil, vale o "Valor Líquido" informado na planilha (o cliente já entregou o custo tratado).
- Nas Saídas, o PIS/COFINS da venda sai da coluna de total ("Total PIS e COFINS"), se houver; senão, soma PIS + COFINS.

Divergências do próprio estudo, que o sistema **não** reproduz (aplica a regra uniforme): em um mês o ICMS da ST não foi calculado
e em outro o ST retido foi creditado.

## 6. Custo médio ponderado

Para cada chave:
```
custo_unit  = Σ valor líquido     ÷ Σ quantidade
icms_unit   = Σ ICMS              ÷ Σ quantidade
ipi_unit    = Σ IPI               ÷ Σ quantidade
pc_unit     = Σ (PIS + COFINS)    ÷ Σ quantidade
pcnc_unit   = Σ (PIS + COFINS) dos CSTs sem crédito ÷ Σ quantidade
```

**Período das vendas e período das compras.** As **Saídas definem o período do trabalho** (o combinado com o cliente, ex.: jan–dez/2025).
As **Entradas** trazem também meses **anteriores** a esse período, porque a mercadoria vendida num mês pode ter sido comprada antes.

**Custo de cada venda (mês M):**
1. Compras do **próprio mês M**.
2. Sem compra do item no mês M, **volta mês a mês** (M-1, M-2, …) até a **entrada mais recente** do item. Compras posteriores à venda não
   entram. O parâmetro `custo_janela_meses` limita quantos meses voltar (0 = sem limite).
3. Em cada mês, a média da **loja + item**; sem compra da loja, a **média do item na empresa** naquele mês (lojas abastecidas por CD).
   Entre os dois níveis vence o **mês mais recente**; no mesmo mês, loja + item.

| Status gravado | Quando se aplica |
|---|---|
| `Loja + Item – mês da venda` / `– 1 a 3 meses antes` / `– 4 a 12 meses antes` / `– mais de 12 meses antes` | Compra da própria loja |
| `Só item (média da empresa) – …` (mesmas faixas) | Lojas abastecidas por transferência de CD |
| `… – sem data (média de todas as compras)` | Venda ou compras sem data: média de todas as compras importadas |
| `Sem custo – fora da análise` | Nenhuma compra localizada. A linha sai da simulação e aparece na cobertura de custo |

A tabela `custos_saidas` guarda também `meses_antes` (meses entre a compra usada e a venda).

**UF da loja:** se as Saídas não trazem a UF do estabelecimento (a coluna de UF do cliente não serve), o sistema usa a UF da loja nas
Entradas e, sem ela, o parâmetro `uf_padrao`.

## 7. Valores por linha no período-base

| Símbolo | Fórmula |
|---|---|
| `rb` | receita bruta |
| `rl` | valor líquido da venda |
| `di`, `dp`, `dpc` | débitos de ICMS, IPI e PIS/COFINS da venda |
| `cliq` | custo_unit × quantidade (base do IS) |
| `pcnc` | pcnc_unit × quantidade (PIS/COFINS sem crédito, no custo) |
| `ipi` | ipi_unit × quantidade |
| `ci` | icms_unit × quantidade (crédito de ICMS) |
| `cpc` | (pc_unit − pcnc_unit) × quantidade (crédito de PIS/COFINS) |
| `custo` | cliq + pcnc |
| `CMV 2025` | cliq + pcnc + ipi |
| `LB 2025` | rl − CMV |

## 8. Projeção por linha e ano

`red` é a redução do cClassTrib final; os parâmetros vêm do cronograma (item 2).

```
aCBS  = CBS(a) · (1 − red) · (1 − teste(a))           aIBS = IBS(a) · (1 − red) · (1 − teste(a))
ICMSd = di · fator_icms(a)        PCd = dpc · pc(a)        IPIs = dp · ipi(a)
Vliq  = (rb − ICMSd − PCd − IPIs) ÷ (1 + aCBS + aIBS)
IS    = cliq · aliquota_IS · is(a)     IPIc = ipi · ipi(a)     CMV = custo + IPIc + IS
ICMSc = ci · fator_icms(a)        PCc = cpc · pc(a)
CBSd  = Vliq · aCBS     IBSd = Vliq · aIBS     CBSc = (custo + IS) · aCBS     IBSc = (custo + IS) · aIBS
Tributo a recolher = (ICMSd − ICMSc) + (PCd − PCc) + (CBSd − CBSc) + (IBSd − IBSc) + IPIs
Lucro bruto = Vliq − CMV        Margem = LB ÷ rb        Carga = recolher ÷ rb        Carga c/ IS = (recolher + IS) ÷ rb
CBS/IBS-teste destacado (2026, compensado) = (CBS + IBS) · (1 − red) · teste · Vliq
```

**Identidades verificadas nos testes automáticos:**
- em 2025, `Vliq = rl` e o lucro bruto é igual à margem atual;
- 2026 é neutro;
- a soma das linhas é igual ao total de qualquer agregação.

## 9. Variação teórica de preço para preservar o lucro bruto

Não é recomendação de reajuste.
```
t(a)        = di ÷ (rb − dpc) · fator_icms(a)                 (ICMS "por dentro", proporcional ao preço)
RB_req(a)   = (CMV(a) + LB_2025) · (1 ÷ (1 − t(a)) + aCBS + aIBS) + dpc · pc(a)
Variação    = Σ RB_req ÷ Σ rb − 1                              (por grupo, capítulo, UF, SKU…)
```

## 9.1 Ponte da margem por efeito (ano-base × ano de comparação)

O ano de comparação da apresentação é `ano_comparacao` em `parametros_gerais.csv` (2027). Com o preço mantido, a receita bruta é a
mesma e a variação do lucro bruto se decompõe exatamente:
```
ΔLucro = −ΔPIS/COFINS débito − (CBS + IBS débito)     troca de alíquota sobre a venda (negativo = aumento de carga; positivo = redução)
         − ΔIPI (venda + custo)                         fim do IPI (em 2027, janeiro ainda com IPI nos produtos do IS)
         − ΔImposto Seletivo                            IS sem crédito
         − ΔICMS débito                                 transição do ICMS (zero em 2027)
         + outros                                       resíduo (≈ 0)
efeito em p.p. = efeito em R$ ÷ receita bruta
```
Calculada por empresa, grupo de cClassTrib, categoria (capítulo da NCM) e **subcategoria = categoria × tratamento** (alíquota zero,
redução de 60%, alíquota padrão ou Imposto Seletivo; dimensão `categoria_tratamento`). Aba “Margem por categoria” do Excel e
slides de ponte e de categoria/subcategoria da apresentação (`src/simulador/analises.py`).

**Premissa de risco – IPI em janeiro/2027:** o IS começa em 02/02/2027 e, por hipótese, o IPI dos produtos do IS continua em
janeiro. A apresentação quantifica o efeito no lucro de 2027 se o IPI zerar em 1º/01 sem IS até 02/02, se o IS valer desde 1º/01,
se o decreto levar os fatores de conversão a 1,00 e sem o adicional dos importados.

## 10. DRE e reconciliação (tabela `dre`)

1. **DRE contábil:**
   ```
   receita bruta − ICMS − PIS/COFINS − IPI − CBS − IBS = receita líquida
   receita líquida − CMV = lucro bruto
   ```
2. **Composição do CMV:**
   ```
   custo líquido + tributos recuperáveis + IPI + IS = valor bruto das compras
   valor bruto das compras − créditos = CMV
   ```
   A conferência deve dar 0.
3. **Apuração fiscal (memória):**
   ```
   débitos − créditos = tributo a recolher
   ```
   A conferência deve dar 0.

O fator de anualização (`fator_anualizacao` em `parametros_gerais.csv`) multiplica os valores em R$ da DRE:
- `1` mostra o total do período importado;
- `ANUAL` multiplica por 12 ÷ meses da base (meses distintos do Período das vendas);
- `MENSAL` mostra a média por mês;
- um número aplica o fator diretamente.

Os meses da base ficam na tabela `base_info`. O resultado também é aberto **por mês** (dimensão `periodo`), o que mostra a sazonalidade.

## 11. Limitações conhecidas (a evoluir)

- O crédito de IBS/CBS é tratado como pleno para toda compra. Ainda não há tratamento de fornecedores do Simples Nacional, de produtor rural nem do monofásico.
- O mês-base é único; o recomendado é rodar o ano-calendário completo.
- As alíquotas do IS de 2027 são as da MP 1.399/2026 (sujeita a conversão em lei); de 2028 em diante, e a alíquota de referência, são hipóteses.
- A tabela de regras dos anexos é uma base inicial (ver `05_modulo_beneficios.md`).

## 12. Notas canceladas, itens importados do cliente e base contábil

- **Notas canceladas:** campo opcional "Situação do documento" nas Saídas (CODSITDOC / COD_SIT do SPED). Situação 02 (cancelada),
  03 (cancelada extemporânea), 04 (denegada) e 05 (inutilizada) fica fora da análise, qualquer que seja o CFOP; aparece no resumo
  antes de processar e na conciliação ("(−) Notas canceladas, denegadas ou inutilizadas").
- **Itens importados pelo cliente** (painel: "Itens importados (IS)…"): planilha com o código do item (a coluna que mais casa com as
  Saídas). No Imposto Seletivo, esses itens são 100% importados em todos os meses – o fator de ajuste do art. 8º (bebidas 1,45)
  incide sobre toda a compra; os demais seguem a parcela pela origem do CST do ICMS.
- **Balancete contábil (ECD)** (painel: "Balancete contábil (ECD)…"): período, conta, descrição, tipo (sintética/analítica), débito e
  crédito. Por mês: receita de venda/revenda de mercadorias, deduções (ICMS, PIS/COFINS, cancelamentos e devoluções, outras) e CMV,
  pela descrição da conta e das sintéticas acima dela (no mesmo mês – o plano de contas pode mudar no ano).
- **Base por ano** (tabela `base_por_ano`, aba "Base por ano" com fórmulas e slide de premissa): contábil (margem bruta ANTES do
  cruzamento com as entradas) × vendas recebidas pelas notas (sem canceladas e sem o que não é venda; sem CMV) × base simulada
  (vendas com custo), com a diferença notas × contábil e a cobertura da base simulada, por ano e mês a mês.

## 13. Árvore mercadológica do cliente (categoria = Grupo, subcategoria = Grupo › Subgrupo)

Painel: "Árvore de produtos…" (planilha com DEPARTAMENTO, SEÇÃO, GRUPO, SUBGRUPO, CATEGORIA e COD PRODUTO; código repetido: fica o
ATIVO). No processamento, cada item vendido é ligado à árvore em camadas (tabela `arvore_itens`, coluna `vinculo`):
1. código do produto; 2. descrição (a descrição da venda é o início de uma descrição da árvore e aponta um único grupo – cupons com
descrição cortada); 3. descrição semelhante com a mesma NCM (palavras em comum, aceita abreviação; empate: grupo de maior receita);
4. NCM (grupo de maior receita da NCM – aproximação); 5. "Sem classificação na árvore".

Com a árvore, as visões por categoria da apresentação e do Excel usam o Grupo do cliente no lugar do capítulo da NCM, e a subcategoria
é Grupo › Subgrupo. Novas dimensões: `arv_departamento`, `arv_secao`, `arv_grupo`, `arv_subgrupo` (chave grupo|subgrupo) e
`arv_grupo_tratamento`; abas "Por departamento", "Por seção", "Por grupo (árvore)", "Por subgrupo (árvore)"; na aba "Por item", a
árvore e o vínculo de cada item. Sem árvore, vale o capítulo da NCM (tipo mercadológico) como antes.

## 14. Custo pela transferência recebida (item sem compra) – DESLIGADO por padrão

Desligado a pedido (a base de custo subia de 88% para 91% com preços de transferência, que não são custo de compra). Para reativar,
acrescentar em `config/cfop_compras.csv` as linhas dos CFOPs de transferência com `tipo` = `transferencia`. Regra quando ativa:

`config/cfop_compras.csv` tem a coluna `tipo`: `compra` (1102, 2102, 3102, 1403, 2403, 1121, 2121) é a fonte principal do custo;
`transferencia` (1151/2151, 1152/2152, 1408/2408, 1409/2409) só vale para a venda que ficou **sem custo de compra** (nem do mês, nem a mais
recente, nem a média de todas as compras): o preço da transferência recebida vira o custo, com as mesmas premissas de crédito
(ICMS, ST, PIS/COFINS) e a mesma hierarquia (mês → mais recente → sem data; loja + item → item). A origem do custo começa com
"Transferência recebida – …" (faixa própria na cobertura de custo). Devoluções de venda (1202/1411) não entram: vêm a preço de venda.

## 15. Margem sobre a ROB pós-reforma e ponte com a alíquota aberta por motivo

Margem bruta = lucro bruto ÷ ROB pós-reforma, ROB = receita bruta − CBS − IBS (cobrados por fora do preço; até 2026, ROB = receita
bruta). A DRE traz a linha "ROB pós-reforma" e a margem sobre ela. A ponte entre dois anos abre a alíquota por motivo – fim do PIS/COFINS,
CBS, IBS – além de IPI, IS, ICMS e o ajuste da ROB (LB₁ ÷ ROB₁ − LB₁ ÷ ROB₀); a soma dos efeitos é a variação da margem. O preço para
manter a margem preserva a margem sobre a ROB: P = (CMV·D + c0·(1 + m0·k)) ÷ (1 + m0·k − m0·D), k = aCBS + aIBS.
Apresentação: evolução ano a ano (efeitos contra o ano anterior e o que muda no cronograma), ponte por UF e slide de fatores por
empresa, UF e grupo de cClassTrib; nos rankings por categoria, "Sem classificação na árvore" fica nos totais e fora do ranking.

## 16. Módulo 2 – resultado completo (despesas e outras receitas da ECD)

O módulo 1 simula a operação (vendas e compras). O módulo 2 leva o efeito da reforma até o lucro líquido, a partir do balancete
da ECD do ano-base (o mesmo arquivo de "Balancete contábil (ECD)…"; as contas de natureza 04 – resultado ficam na tabela
`contabil_resultado` do dados.db).

1. **Contas e hierarquia.** Cada conta analítica de resultado, somada no ano, com a cadeia de contas sintéticas acima dela no mesmo
   mês (o plano de contas pode mudar no ano: códigos de 11 dígitos com zeros à direita e códigos curtos convivem; a compensação
   "5/51" não captura as despesas "51xxxxxxxxx").
2. **Vínculo (fase intermediária).** `config/despesas_regras.csv`: a primeira regra que casa vale (palavras na descrição – `A+B`
   = todas, `|` = alternativas, termos de até 4 letras só como palavra inteira; contexto nas contas superiores; exceto). Cada regra
   dá o tratamento, o grupo da DRE e a **confiança**. Abaixo de `confianca_minima_despesas` (70%) a conta é marcada para
   **revisão manual** – no painel (aba "4 · Resultado completo", coluna Tratamento) ou no Excel (aba "Vínculo de contas", colunas
   "Tratamento revisado"/"Grupo DRE revisado", depois "Importar revisão"). A revisão fica em `despesas_revisao` (confiança 100%).
3. **Tratamentos** (`config/despesas_tratamentos.csv`): tipo (despesa, receita, icms_custo, sem_efeito, operacao, fora), se gera
   crédito de CBS/IBS, se gera crédito de PIS/COFINS hoje, PIS/COFINS e ISS/ICMS embutidos no preço do fornecedor, redução de alíquota.
4. **Multiplicador por ano** (valor do ano = valor contábil × multiplicador):
   - despesa – o fornecedor mantém o preço líquido de tributos: G0 = 1/(1 − 9,25%·créd. atual); B = G0·(1 − PC embutido − ISS/ICMS
     embutido); V = B/(1 − PC·vigente − ISS/ICMS·fator ICMS); CBS/IBS = k·V·(1 − ISS/ICMS·fator), k = (CBS+IBS)·(1 − redução), zero no
     teste compensável; despesa = V + CBS/IBS·(1 − creditável) − 9,25%·créd. atual·PC vigente·V;
   - outra receita – preço ao cliente mantido: V = 1/(1 + k·(1 − ISS·fator)); multiplicador = 1 + V·(1 − PC·vigente − ISS·fator) − (1 − PC − ISS);
   - ICMS não recuperável (crédito de ICMS do imobilizado, DIFAL): × fator do ICMS; sem efeito: × 1.
5. **DRE completa.** Lucro bruto = contábil do ano-base (vendas − deduções − CMV, com bonificações e perdas) + variação do lucro
   bruto do módulo 1 + extrapolação proporcional às vendas sem custo (`extrapolar_cobertura_resultado`, fator = receita contábil ÷
   receita simulada − 1); demais grupos = valor contábil ajustado; IR/CSLL = contábil − `aliquota_ir_csll` (34%) × variação do
   resultado antes do IR/CSLL. No ano-base, o lucro líquido é igual ao resultado da ECD (conferência).
6. **Limites (piloto).** Depreciação em estado estacionário (o efeito real é gradual, conforme a reposição dos bens); benefícios a
   empregados (alimentação, saúde, educação) com crédito condicionado a acordo/convenção coletiva; serviços financeiros e seguros
   com crédito a confirmar; verbas de fornecedor tratadas como receita de serviço; perdas de estoque no lucro bruto contábil (o
   estorno do crédito na reforma não é modelado); estrutura de despesas e volume do ano-base constantes.
