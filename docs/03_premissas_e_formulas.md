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

Quando as Entradas trazem o **Valor Contábil**, o sistema calcula o custo pelas premissas padrão (planilhas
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
t(a)        = di ÷ (rb − dpc) · fator_icms(a)                 (ICMS "por dentro", proporcional ao preço CHEIO – com CBS/IBS na base)
a = (1 − t) ÷ (1 + k)     c = (t·dpc − PCd − IPIs) ÷ (1 + k)     k = aCBS + aIBS     (Vliq = a·P + c)
RB_req(a)   = (CMV(a) + LB_2025 − c) ÷ a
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
manter a margem preserva a margem sobre a ROB: P = (CMV − c·(1 + m0·k)) ÷ (a·(1 + m0·k) − m0), com a e c acima. Premissa (25/11/2026):
a CBS/IBS fica DENTRO da base do ICMS, tanto no preço mantido quanto no preço novo (questão não pacificada; os estados defendem a inclusão).
Apresentação: evolução ano a ano (efeitos contra o ano anterior e o que muda no cronograma), ponte por UF e slide de fatores por
empresa, UF e grupo de cClassTrib; nos rankings por categoria, "Sem classificação na árvore" fica nos totais e fora do ranking.

## 16. Módulo 2 – resultado completo (despesas e outras receitas da ECD)

O módulo 1 simula a operação (vendas e compras). O módulo 2 leva o efeito da reforma até o **resultado operacional (EBIT)**, a
partir do balancete da ECD do ano-base (contas de natureza 04 – resultado, tabela `contabil_resultado` do dados.db). A DRE para no
EBIT (foco nos tributos indiretos): resultado financeiro, IR/CSLL e receitas não recorrentes ficam pelo valor contábil, sem efeito.
Só o cenário de **receita bruta estática** (preço ao cliente mantido). Código: `dre_consolidada.py`; Excel com fórmulas vivas:
`resultado_completo.py` (a conferência Python × Excel tem de dar diferença zero).

1. **Contas e hierarquia.** Cada conta analítica de resultado, somada no ano, com a cadeia de contas sintéticas acima dela no mesmo
   mês (o plano de contas pode mudar no ano).
2. **Vínculo.** `config/despesas_regras.csv`: a primeira regra que casa vale (`A+B` = todas, `|` = alternativas, termos de até 4
   letras só como palavra inteira; contexto nas contas superiores; exceto). Abaixo de `confianca_minima_despesas` a conta vai para
   revisão manual (painel ou aba "Vínculo de contas" do Excel), gravada em `despesas_revisao`. **A revisão manual prevalece sobre a
   regra**: um tratamento novo só chega às contas revisadas se a revisão for refeita.
3. **Tratamentos** (`config/despesas_tratamentos.csv`): tipo, creditável, crédito de PIS/COFINS hoje, PIS/COFINS e ISS/ICMS
   embutidos, redução e as colunas da revisão LC 214:
   - `icms_na_base_pc` (Tema 69): PIS/COFINS embutido efetivo = PC × (1 − ICMS) e crédito de PIS/COFINS de hoje = 9,25% × (1 − ICMS)
     × pago (Lei 14.592/2023), só onde o embutido é ICMS (energia, telecom, materiais, uniformes, gás, frete, brinde);
   - `fracao_simples`: fração do crédito quando o fornecedor é do Simples (art. 47, §9º, II; padrão 1);
   - `condicao_credito`: produto de parâmetros gerais que multiplica o crédito (saúde: `convencao_saude × parcela_empresa_saude`;
     bolsas: `convencao_educacao`);
   - `estorno_mix` / `estorno_icms_hoje`: estorno do crédito das compras (doação de mercadorias, verba-desconto);
   - `liga` / `alternativo`: chave em `config/parametros_gerais.csv`; desligada, o tratamento calcula como o alternativo (regressão).
   Creditável efetivo = creditável × fração do Simples × condição.
4. **Alíquota efetiva k** = alíquota específica do tratamento e ano, se houver; senão (CBS + IBS) × (1 − redução); zero no ano de
   teste compensável. Alíquotas específicas: `config/aliquotas_especificas.csv` (cada linha com a sua chave) – serviços financeiros e
   seguros pela alíquota conjunta do art. 233 (10,85% em 2027–2028, 11,00%, 11,15%, 11,30%, 11,50% e 12,50% em 2033), mídia imune,
   doação e verba-desconto com k = 0 – e combustíveis ad rem (`config/combustiveis_ad_rem.csv`): k = CBS em R$ por unidade (Portaria
   MF 3.074/2026) ÷ preço médio por unidade + IBS do ano × `ibs_combustivel_fator`.
5. **Despesa** (D = valor da despesa; o fornecedor mantém o preço líquido de tributos): G0 = 1/(1 − 9,25% · créd. hoje · base);
   pago hoje = D · G0; preço líquido = pago hoje · (1 − PC − ISS/ICMS); pago no ano = preço líquido ÷ (1 − PC · vigente − ISS/ICMS ·
   fator do ICMS); IBS/CBS cobrado = k · pago no ano · (1 − ISS/ICMS · fator); crédito = creditável efetivo × cobrado; custo no ano =
   D + (pago no ano + cobrado − crédito − crédito de PIS/COFINS do ano − D) × fração renovada (depreciação: 10% ao ano a partir de
   2027) + estorno. Estorno = D × estorno × (mix do ano − estorno ICMS hoje × mix de ICMS do ano-base × (1 − fator do ICMS)).
   Com a despesa creditável, a alíquota não muda o resultado – só a apuração (crédito e tributo a recolher).
6. **Outra receita** (preço ao cliente mantido): base = R ÷ (1 + k · (1 − ISS · fator)); débito = k · base · (1 − ISS · fator);
   líquido no ano = base · (1 − PC · vigente − ISS · fator); valor no ano = R + líquido no ano − líquido no ano-base − R × estorno ×
   mix do ano (verba-desconto: reduz o crédito das compras).
7. **Mix de crédito das compras** (módulo 1): CBS + IBS ÷ CMV do ano (zero no ano de teste) e ICMS ÷ CMV do ano-base.
8. **Estorno sobre as perdas de estoque** (art. 47, §§6º e 7º; chave `estorno_credito_perdas`): linha própria na DRE, depois do CMV =
   perdas do CMV (contas PERDA, sem as provisões) × (mix do ano − `estorno_icms_perdas_hoje` × mix de ICMS do ano-base × (1 − fator
   do ICMS)). Na apuração, a parte de IBS/CBS soma ao CBS + IBS a recolher e a de ICMS reduz o ICMS a recolher.
9. **Apuração.** CBS + IBS a recolher = débitos (vendas + outras receitas) − créditos (compras + despesas) + estornos; ICMS + PIS/COFINS
   a recolher = débitos − créditos das compras − crédito de PIS/COFINS das despesas − estorno de ICMS que cai com o ICMS.
10. **Regressão.** Com as chaves desligadas, cada tratamento novo calcula igual ao alternativo e o EBIT do projeto de referência é
    igual ao do código anterior em todos os anos (com as revisões manuais antigas). O ano-base nunca muda: a única diferença em 2025 é a
    apuração estimada (crédito de PIS/COFINS de hoje sem o ICMS na base – Tema 69).
11. **Limites.** Preço médio dos combustíveis e do GLP é premissa (preencher com o do cliente); IBS ad rem de 2029 em diante ainda não
    definido; crédito dos vales pelo regime de serviços financeiros ainda a regulamentar (redução usada como proxy); imunidade da mídia
    sobre o espaço publicitário, hotelaria, convenção coletiva da saúde e das bolsas, natureza das doações e das verbas de fornecedor a
    confirmar (aba "Premissas a confirmar" do Excel); estrutura de despesas e volume do ano-base constantes.
12. **Config global × config do projeto.** `config/` tem só a lei e padrões neutros; o que é do cliente fica em
    `<pasta do projeto>/config/` (fora do Git) – um arquivo com o mesmo nome substitui o global inteiro, e o `parametros_gerais.csv` do
    projeto só sobrescreve as chaves que trouxer. Regras de vínculo, tratamentos e textos globais são genéricos; regras e premissas
    decididas com um cliente ficam na cópia do projeto dele.

### 16.0 DRE gerencial do cliente (estrutura da DRE)

Quando o projeto tem o mapa da DRE gerencial (painel › Complementos › DRE gerencial; planilha do cliente com, por conta contábil, o
sistema, o código reduzido, a empresa, o detalhamento, o grupo e o bloco da DRE), a DRE do módulo 2 deixa de usar os grupos do vínculo
da ECD e passa a seguir a estrutura do cliente (`src/simulador/dre_gerencial.py`):
- **layout** (`dre_gerencial_layout.csv` da config do projeto – parametro;valor): aba, letras das colunas (padrão: A sistema, B conta,
  C reduzido, D descrição, I empresa, N detalhamento, T grupo, U bloco), `sistema_anterior` (o sistema que perde no empate quando houve
  troca de ERP no ano; vazio = sem preferência) e o nome dos três blocos (`bloco_lucro_bruto`, `bloco_despesas`, `bloco_lucro_liquido`
  – comparados sem acento nem caixa; bloco com outro nome gera aviso e fica fora da DRE);
- **grupos** (`dre_gerencial_grupos.csv` – bloco;grupo;fora_da_dre): ordem dos grupos em cada bloco e os grupos fora da DRE
  operacional (`fora_da_dre = 1`). Sem o arquivo: resultado financeiro e IRPJ/CSLL fora, ordem genérica;
- linhas = detalhamento, agrupadas pelo grupo; o mesmo detalhamento em dois grupos vira duas linhas;
- bloco do lucro bruto: receita e tributos sobre vendas, o CMV aberto pelas linhas do cliente (conta do CMV × variação do custo do
  módulo 1), as demais contas do bloco (bonificações, quebras, deduções) e o estorno de crédito nas perdas;
- bloco das despesas → EBITDA; bloco abaixo do EBITDA (depreciação, holding, não operacionais) → EBIT;
- os grupos fora da DRE ficam pelo valor contábil (a DRE para no EBIT);
- conta que o cliente abre em mais de um detalhamento (a ECD só tem o total) fica no mais frequente, com preferência pelo sistema atual;
- o cálculo do IBS/CBS por conta (tratamento) não muda; só o agrupamento. Sem o mapa, vale a DRE pelos grupos do vínculo da ECD.

### 16.1 Tratamentos de despesa e de outra receita (alíquota, crédito e base legal)

Fonte: `docs/tratamentos_despesas_LC214.xlsx` (LC 214/2025 com a LC 227/2026). "Hoje" = tributos embutidos no preço do fornecedor
e se a despesa gera crédito de PIS/COFINS no sistema atual.

| Tratamento | Tipo | Alíquota (k) | Crédito de IBS/CBS | Hoje (PIS/COFINS · ISS/ICMS embutidos; crédito PIS/COFINS) | Chave | Base legal |
|---|---|---|---|---|---|---|
| `beneficio_bens` | despesa | padrão | integral | 9,25% (sem ICMS na base) · 20,5%; não | — | LC 214/2025, art. 57 (exceções ao uso e consumo pessoal) |
| `beneficio_alimentacao` | despesa | padrão com redução de 40% | integral | 3,65% · 4%; não | — | LC 214/2025, art. 57, §3º, IV, 'h' (redação da LC 227/2026) – valor do crédito a regulamentar (Decreto 12.955/2026) |
| `beneficio_alimentacao_va` | despesa | padrão com redução de 60% | integral | 3,65% · 4%; não | — | LC 214/2025, art. 57, §3º, IV, 'h' (LC 227/2026) – a regulamentar |
| `beneficio_refeicao_coletiva` | despesa | padrão | integral | 3,65% · 4%; não | — | LC 214/2025, arts. 273 a 276 – a confirmar |
| `beneficio_saude` | despesa | padrão com redução de 60% | integral × convencao_saude × parcela_empresa_saude | 3,65% · 2%; não | — | LC 214/2025, arts. 238 e 57, §3º, IV, 'f' – a confirmar |
| `beneficio_educacao` | despesa | padrão | integral | 3,65% · 5%; não | — | LC 214/2025, art. 129 e Anexo II; art. 57, §3º |
| `beneficio_bolsa` | despesa | padrão com redução de 60% | integral × convencao_educacao | 3,65% · 5%; não | — | LC 214/2025, art. 57, §3º, IV, 'g' e art. 129 |
| `beneficio_sem_credito` | despesa | padrão | vedado/sem crédito | 3,65% · 5%; não | — | LC 214/2025, art. 57 (uso e consumo pessoal) |
| `refeicao_restaurante` | despesa | padrão com redução de 40% | vedado/sem crédito | 3,65% · 4%; não | reducao_restaurante_hotelaria | LC 214/2025, arts. 275 e 276 |
| `hospedagem` | despesa | padrão com redução de 40% | vedado/sem crédito | 3,65% · 5%; não | reducao_restaurante_hotelaria | LC 214/2025, arts. 277 e seguintes – a confirmar |
| `brinde` | despesa | padrão | vedado/sem crédito | 9,25% (sem ICMS na base) · 20,5%; não | brinde_debito | LC 214/2025, art. 5º, II e §§1º e 9º |
| `aluguel_imovel_pj` | despesa | padrão com redução de 70% | integral | 3,65% · 0%; sim | — | Lei 10.833/2003, art. 3º, IV e LC 214/2025, art. 261 (locação de imóveis) |
| `energia` | despesa | padrão | integral | 9,25% (sem ICMS na base) · 20%; sim | — | Lei 10.833/2003, art. 3º, III e LC 214/2025, art. 47 |
| `agua` | despesa | padrão | integral | 9,25% · 0%; não | — | LC 214/2025, art. 47 |
| `gas` | despesa | ad rem: CBS R$/unidade ÷ preço médio + IBS do ano | integral | 9,25% (sem ICMS na base) · 18%; não | — | LC 214/2025, art. 172, V e art. 180; Portaria MF 3.074/2026 |
| `combustivel` | despesa | ad rem: CBS R$/unidade ÷ preço médio + IBS do ano | integral | 6% · 18%; não | — | LC 214/2025, arts. 172 a 180; Portaria MF 3.074/2026 |
| `combustivel_gasolina` | despesa | ad rem: CBS R$/unidade ÷ preço médio + IBS do ano | integral | 6% · 18%; não | — | LC 214/2025, arts. 172 a 180; Portaria MF 3.074/2026 |
| `combustivel_etanol` | despesa | ad rem: CBS R$/unidade ÷ preço médio + IBS do ano | integral | 3% · 18%; não | — | LC 214/2025, arts. 172 a 180; Portaria MF 3.074/2026 |
| `telecom` | despesa | padrão | integral | 3,65% (sem ICMS na base) · 20,5%; não | — | LC 214/2025, art. 47 |
| `servico_pj` | despesa | padrão | integral | 3,65% · 5%; não | — | LC 214/2025, art. 47 (crédito amplo) |
| `servico_profissional` | despesa | padrão com redução de 30% | integral | 3,65% · 5%; não | reducao_profissional | LC 214/2025, art. 127 – a confirmar requisitos |
| `servico_ti` | despesa | padrão | integral | 3,65% · 2,9%; não | — | LC 214/2025, art. 47 |
| `midia_imune` | despesa | 0 (imune/não incidência) | vedado/sem crédito | 3,65% · 0%; não | imunidade_midia | LC 214/2025, art. 9º – alcance da imunidade sobre o espaço publicitário a confirmar |
| `fornecedor_nao_contribuinte` | despesa | 0 (fornecedor informal ou pessoa física) | sem crédito | 0% · 0%; não | guerrilha_sem_credito | Marketing de guerrilha (carro de som, carreatas, encartes e distribuição) e influenciadores pessoa física; LC 214/2025, art. 47 (crédito só do tributo cobrado) |
| `rateio_nota_debito` | sem efeito | — (nota de débito não é documento fiscal) | sem crédito | —; não | holding_rateio_sem_credito | Despesas da holding cobradas por nota de débito conforme contrato de rateio (compartilhamento de custos); LC 214/2025, arts. 4º, 12, §2º, IV e 47 |
| `direitos_autorais` | despesa | padrão com redução de 60% | integral | 0% · 0%; não | — | LC 214/2025, art. 139 e Anexo X – enquadramento a confirmar (sem regra de vínculo: só pela revisão manual) |
| `locacao_bens_moveis` | despesa | padrão | integral | 3,65% · 0%; sim | — | Lei 10.833/2003, art. 3º, IV e LC 214/2025, art. 47 |
| `material_consumo` | despesa | padrão | integral | 9,25% (sem ICMS na base) · 20,5%; não | — | LC 214/2025, art. 47 (fim da restrição ao uso e consumo) |
| `frete` | despesa | padrão | integral | 3,65% (sem ICMS na base) · 12%; não | — | LC 214/2025, art. 47 |
| `frete_venda` | despesa | padrão | integral | 3,65% (sem ICMS na base) · 12%; sim | frete_venda_credito_hoje | Lei 10.833/2003, art. 3º, IX e LC 214/2025, art. 47 |
| `cartao_financeiro` | despesa | 10,85% (2027) → 12,5% (2033) | integral | 4,65% · 2%; não | — | LC 214/2025, arts. 182, IX, 214 a 219 e 233 |
| `tarifa_bancaria` | despesa | padrão | integral | 4,65% · 5%; não | tarifa_bancaria_separada | LC 214/2025, art. 184 |
| `seguro` | despesa | 10,85% (2027) → 12,5% (2033) | integral | 4,65% · 0%; não | — | LC 214/2025, arts. 182, XI, 223 e 233 |
| `deprec_bens` | despesa | padrão | integral | 9,25% · 0%; não | — | LC 214/2025, art. 47 (crédito imediato do ativo imobilizado) – efeito gradual |
| `deprec_benfeitorias` | despesa | padrão | integral | 3,65% · 10%; sim | — | Lei 10.833/2003, art. 3º, VII e LC 214/2025, art. 47 – efeito gradual |
| `deprec_software` | despesa | padrão | integral | 3,65% · 2,9%; não | — | LC 214/2025, art. 47 – efeito gradual |
| `doacao` | despesa | 0 (imune/não incidência) | vedado/sem crédito · estorno do crédito (× mix) | 0% · 0%; não | estorno_credito_doacoes | LC 214/2025, art. 6º, VIII e §2º – natureza da doação a confirmar |
| `receita_servico` | receita | padrão | — (débito por fora) | 9,25% · 5%; não | — | LC 214/2025, art. 4º |
| `receita_aluguel` | receita | padrão com redução de 70% | — (débito por fora) | 9,25% · 0%; não | — | LC 214/2025, art. 261 |
| `receita_sucata` | receita | padrão | — (débito por fora) | 0% · 0%; não | — | Lei 11.196/2005, art. 48 e LC 214/2025 |
| `receita_verbas` | receita | padrão | — (débito por fora) | 9,25% · 0%; não | — | LC 214/2025, art. 4º |
| `verba_desconto` | receita | 0 (imune/não incidência) | — (débito por fora) · reduz o crédito das compras (× mix) | 9,25% · 0%; não | verbas_por_natureza | LC 214/2025, arts. 5º, §1º e 12 – mecânica do ajuste posterior a confirmar |
| `verba_ressarcimento` | receita | padrão | — (débito por fora) | 0% · 0%; não | verbas_por_natureza | LC 214/2025, art. 4º – natureza a confirmar pelo contrato |
| `receita_venda_imobilizado` | receita | padrão | — (débito por fora) | 0% · 0%; não | — | LC 214/2025, art. 4º |

### 16.2 Aluguel de imóvel PJ por classe de locador (`locacao_classes.csv` da config do projeto)

Com `usar_classes_locacao = 1` (padrão global 0; o projeto liga) e o arquivo `locacao_classes.csv` na config do projeto, cada conta
com o tratamento `aluguel_imovel_pj` vira uma linha por classe de locador no cálculo (`dre_consolidada.dividir_aluguel`):
**D_c = D × proporção_c**, tratamento = classe. As fórmulas são as mesmas das demais despesas (g0, pago hoje, crédito de PIS/COFINS
hoje, preço líquido, k do ano, IBS/CBS cobrado, crédito, custo no ano e efeito). Com 0 ou sem o arquivo, vale o tratamento único; os
números ficam idênticos aos do tratamento único (regressão testada com o projeto de exemplo de `tests/fixtures`).

| Classe | Proporção | Crédito PIS/COFINS hoje | PIS/COFINS embutido | Creditável | Redução | Base legal |
|---|---|---|---|---|---|---|
| `loc_pr_integrou` – parte relacionada, imóvel que já foi da locatária | `share_pr_integrou` | `credito_pc_hoje_pr_integrou` (1 = como a EFD; 0 = vedado) | 3,65% | 1 | 70% | Lei 10.865/2004, art. 31, §3º e LC 214/2025, arts. 47 e 261 |
| `loc_pr` – parte relacionada, demais imóveis | 1 − demais classes − share | 1 | 3,65% | 1 | 70% | Lei 10.833/2003, art. 3º, IV e LC 214, art. 261 |
| `loc_terceiro_regular` – terceiro no presumido | da planilha | 1 | 3,65% | 1 | 70% | idem |
| `loc_imune` – entidade imune | da planilha | 1 | 0 | 0 | 100% (sem tributo) | LC 214, art. 9º |
| `loc_isenta` – "isenta do IRPJ" (a confirmar) | da planilha | 1 | 0 | 0 | 100% | padrão conservador = imune |
| `loc_simples` – Simples Nacional | da planilha | 1 | 0 | 0 | 100% | LC 214, art. 47, §9º (padrão 0) |
| `loc_art487` – locador no art. 487 | da planilha | 1 | 3,65% | `credito_locatario_art487` | 70% | LC 214, art. 487 |

Fonte das proporções: planilha de aluguéis do cliente (contratos × 12). A fração dos imóveis que já integraram o patrimônio da
locatária (`share_pr_integrou`) é premissa do projeto.

**Crédito de hoje nos imóveis que já foram da locatária:** se a EFD-Contribuições mostra o crédito tomado sobre a base cheia do aluguel,
o cálculo oficial segue a EFD (`credito_pc_hoje_pr_integrou = 1`): nessa parte a reforma é perda como nos demais aluguéis. Com 0 (cenário
legal – a vedação da Lei 10.865, art. 31, §3º), a reforma vira ganho nessa parte. O crédito já tomado sobre ela é contingência (até 5
anos).

Saídas: aba **"Aluguel por tipo de locador"** no Excel do módulo 2 (proporção editável – alimenta o valor das linhas de aluguel na aba
Cálculo – despesas; créditos e efeito por classe; pendências; nota da visão do grupo); texto do grupo Ocupação; slide "Locação de imóveis
por tipo de locador" na apresentação da DRE com créditos.

### 16.3 Depreciação e amortização – crédito de hoje pela EFD e crédito presumido da CBS

- **Regra:** bens já no ativo em 2026 continuam com o crédito de PIS/COFINS que vinha sendo apropriado (depreciação, amortização ou
  quota mensal de 1/48), como **crédito presumido da CBS** (LC 214/2025, art. 380; Decreto 12.955/2026, art. 604). Bens comprados a
  partir de 2027: crédito integral de CBS e IBS na compra (art. 47); a depreciação não gera crédito.
- **Calibração (`credito_pc_deprec_pela_efd = 1`):** o crédito de PIS/COFINS de hoje de cada conta de depreciação (deprec_bens,
  deprec_benfeitorias, deprec_software) = base do F120 da conta na EFD ÷ despesa da conta, limitado a 100%
  (`dre_consolidada.credito_pc_deprec_efd`), no lugar da coluna credito_pc_atual do tratamento. Na parte com crédito hoje, a reforma só
  troca o crédito (sem efeito no resultado); na parte sem crédito, o bem novo entra sem o PIS/COFINS embutido (ganho de ~9,25% × fração
  renovada).
- **Renovação:** `renovacao_imobilizado_ano` (fração do imobilizado renovada por ano a partir de 2027; 10% = vida útil média de 10 anos).
- **DRE com créditos:** com `dre_deprec_mantida = 1`, a depreciação fica sem efeito – os bens comprados até 2026 seguem a apropriação de
  hoje (frac = 0: valor do ano = contábil, sem CBS/IBS nem crédito, também no custo do módulo 2 quando `dre_regra_credito_efd = 0`) e os
  slides de regra e de cenários da depreciação não são gerados. Com 0: crédito de 2027 em diante = CBS/IBS dos bens novos + crédito
  presumido da CBS dos bens antigos: F120 × (1 − fração renovada) e F130 parcelado (1/48) até acabarem as quotas (média do ano: 2027
  87,5%, 2028 62,5%, 2029 37,5%, 2030 12,5%). F130 com base ≈ valor de aquisição é crédito integral no mês da compra e não continua.
  Na divisão CBS × IBS, o presumido é só CBS.
- **Slide dos dois cenários** (após o da regra, só com `dre_deprec_mantida = 0`): cenário 1 – bens já no ativo, crédito pela depreciação
  (F120) que continua como crédito presumido da CBS; cenário 2 – bens adquiridos no ano-base (F130) pela regra nova: CBS + IBS de 2033
  sobre o preço sem o PIS/COFINS, frente ao PIS/COFINS de hoje.

### 16.4 PIS/COFINS embutido no preço do fornecedor e custo do módulo 2

- **PIS/COFINS embutido no preço do fornecedor** (coluna `pc_embutido` de `config/despesas_tratamentos.csv`):
  - 9,25% como regra (fornecedor no não cumulativo);
  - 3,65% nos serviços do regime cumulativo da Lei 10.833/2003, art. 10: telecomunicações, radiodifusão (mídia), software/TI, saúde
    (planos), educação, construção civil (benfeitorias), hotelaria; e nos aluguéis de imóveis de locadores no lucro presumido;
  - 4,65% nos serviços financeiros (cartão, tarifas, seguros).
- **Custo do módulo 2 (`valor_A`):** a ECD das contas com crédito de PIS/COFINS hoje vem líquida do crédito (a contabilidade lança o
  crédito em PIS/COFINS a recuperar) e o módulo 2 reconstitui o preço pago (÷ (1 − 9,25%)); sai o PIS/COFINS embutido pelo fornecedor e
  o ISS/ICMS conforme o cronograma; CBS/IBS por fora, com crédito.
- **ISS padrão de 5%** nos serviços (`servico_pj`, `servico_ti`, `deprec_software`, `cartao_financeiro`, `beneficio_saude`);
  **vale-transporte** com tratamento próprio (`vale_transporte`: sem IBS/CBS na reforma). Contas fora do cálculo do módulo 2 (perdas do
  CMV, linhas só de crédito da EFD): despesa − crédito de hoje + crédito do ano.

### 16.5 DRE com créditos (`dre_creditos.py`) – regra pelos parâmetros e config do projeto

- **Estrutura:** modelo de DRE do cliente (`dre_modelo.py`; layout em `dre_modelo_layout.csv` da config do projeto: abas, linha inicial,
  colunas dos até três códigos reduzidos do sistema atual, do reduzido do sistema anterior, da descrição e do valor do ano-base, rótulos
  das colunas no Excel). Valor do ano-base vazio conta como zero; linha de percentual só com "(%)" na descrição. Subtotal = folhas
  seguintes cuja soma bate com o valor do cliente, mais as folhas zeradas logo depois da última filha (até a próxima não-folha).
- **Regra da DRE (padrão dos parâmetros):** `dre_regra_credito_efd = 1` e `dre_preco_bruto_mantido = 1` – contratos a preço bruto: o
  valor contábil do ano-base com os tributos dentro (saldo da ECD + crédito de PIS/COFINS da EFD) é mantido; o crédito de PIS/COFINS de
  hoje acaba em 2027; base do CBS/IBS = valor bruto − ICMS/ISS embutido (cronograma) − PIS/COFINS embutido; CBS/IBS dentro do valor bruto
  (sem gross-up); crédito pelo tratamento; sem estorno de crédito nas despesas. Energia, água e gás: mesma regra, com o ICMS de energia e
  gás saindo da tarifa pelo cronograma; ressarcimentos cobrados de terceiros perdem só o PIS/COFINS embutido. Receitas com PIS/COFINS de
  hoje (EFD): o contábil fica igual e o PIS/COFINS que acaba é ganho avulso. Perdas de estoque: estorno só com `dre_estorno_perdas = 1`.
- **IR/CSLL:** com `recalcular_ir_csll = 1`, IR/CSLL de 2025 + `aliquota_ir_csll_marginal` × variação do lucro antes dos impostos, nas
  rubricas de IRPJ/CSLL do modelo (nomes aceitos sem acento nem caixa: Imposto de Renda, Contribuição Social, IRPJ, CSLL). Sem a linha
  do lucro antes dos impostos ou sem essas rubricas, o IR/CSLL fica no valor de 2025, com aviso – e os textos não dizem que recalculou.
- **Créditos da EFD fora das rubricas:** só o de aluguel lançado em conta de receita de aluguéis ganha linha própria; os de contas de
  ativo, estoque, CMV e receita de vendas ficam fora da DRE com créditos (aba "EFD x ECD por conta"; `credito_efd_fora_dre` no resumo).
- **Textos:** os da apresentação e do Excel são montados pelos parâmetros efetivos (depreciação, perdas, rubricas sem crédito, IR/CSLL)
  e pelo nome do cliente informado na geração. Config do projeto usada pela DRE com créditos: `dre_contas_extras.csv` (conta;rubrica),
  `dre_linhas_extras.csv` (rubrica;depois_de;contas;pc_sobre_contabil), `dre_sem_credito.csv` (rubrica;motivo),
  `observacoes_rubricas.csv` (chave;observacao – a global só tem observações genéricas de base legal), `textos_despesas_alias.csv`
  (nome do subtotal do modelo → grupo de texto), `textos_despesas_complemento.csv` (fatos e premissas do cliente nos textos dos grupos),
  `dre_creditos_rotulos.csv` (rótulos do topo da DRE, grupo das bonificações e a nota das bonificações).
- **Bonificações** (recomposição da margem): mantidas no valor de 2025.
