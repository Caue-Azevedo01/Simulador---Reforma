# 03 – Premissas e fórmulas

Todos os parâmetros ficam em `config/`. Estas fórmulas são as implementadas em `src/simulador/custo.py` e `src/simulador/simulacao.py`, e reproduzem o estudo Cliente (`99_referencia_estudo_Cliente.md`).

## 1. Premissas gerais

1. **Preço ao consumidor constante.** A receita bruta do período-base vale para todos os anos, e a variação de carga recai sobre a margem. O resultado mede o tamanho do efeito; não é previsão de preço.
2. **Volume, mix e custo de compra líquido constantes.** O fornecedor mantém o preço líquido de tributos.
3. **IBS/CBS "por fora".** O débito incide sobre o preço de venda líquido. O crédito incide sobre o custo de compra mais o IS.
4. **Crédito de entrada aproximado** pelo custo das mercadorias vendidas no período. Não há créditos sobre despesas.
5. **Lucro Real, não cumulativo.** No modelo atual, o PIS/COFINS gera crédito só nos CSTs marcados em `cst_pis_cofins.csv` (padrão: CST 50). Nos CSTs 70, 72, 73 e 75 o valor **já está no preço de compra e permanece no custo em todos os anos**.
6. **IPI da compra é custo** e deixa de existir a partir de 2027 (parâmetro `ipi_vigente`).
7. O **ICMS antecipado ou ST** não é deduzido do custo (premissa do estudo).

## 2. Cronograma (`config/parametros_anos.csv`)

| Ano | CBS | IBS | Fator ICMS | PIS/COFINS | IPI | Teste | IS |
|---|---|---|---|---|---|---|---|
| 2025 | 0 | 0 | 1,0 | 1 | 1 | 0 | 0 |
| 2026 | 0,9% | 0,1% | 1,0 | 1 | 1 | 1 | 0 |
| 2027–2028 | 8,7% | 0,1% | 1,0 | 0 | 0 | 0 | 1 |
| 2029 | 8,8% | 1,77% | 0,9 | 0 | 0 | 0 | 1 |
| 2030 | 8,8% | 3,54% | 0,8 | 0 | 0 | 0 | 1 |
| 2031 | 8,8% | 5,31% | 0,7 | 0 | 0 | 0 | 1 |
| 2032 | 8,8% | 7,08% | 0,6 | 0 | 0 | 0 | 1 |
| 2033 | 8,8% | 17,7% | 0 | 0 | 0 | 0 | 1 |

A alíquota de referência plena é 26,5% (CBS 8,8% + IBS 17,7%). É uma hipótese editável. A fonte é a EC 132/2023 (art. 128 do ADCT) e a LC 214/2025.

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

| Categoria | Regra NCM | Alíquota (hipótese) |
|---|---|---|
| Cigarros/fumo | prefixo 2402, 2403 | 250% |
| Bebidas alcoólicas | prefixo 2203, 2204, 2205, 2206, 2208 | 50% |
| Bebidas açucaradas | NCM 22021000, 22029900 (**inclui zero/diet**) | 32% |
| Veículos a combustão | capítulo 87 | 10% |
| Extração mineral/petróleo | capítulos 25, 26, 27 | 0,25% |

**Como o IS é calculado:**
```
IS (a) = custo de compra líquido × alíquota IS × is_vigente(a)
```
- É monofásico e sem crédito: entra no custo.
- Entra também na base do crédito de IBS/CBS, porque integra a base do fornecedor.
- A coluna `excluir_descricao_regex` permite excluir itens pela descrição. Exemplo: `\b(ZERO|DIET)\b` exclui as versões zero.

## 5. Filtro de compras

- Só entram os CFOPs de `config/cfop_compras.csv`, respeitando a coluna `origem_aceita`. Os CFOPs 1101 e 2101 valem só para CONSINCO e RMS.
- Exige-se valor líquido maior que 0 e quantidade maior que 0.

## 6. Custo médio ponderado

Para cada chave:
```
custo_unit  = Σ valor líquido     ÷ Σ quantidade
icms_unit   = Σ ICMS              ÷ Σ quantidade
ipi_unit    = Σ IPI               ÷ Σ quantidade
pc_unit     = Σ PIS/COFINS        ÷ Σ quantidade
pcnc_unit   = Σ PIS/COFINS dos CSTs sem crédito ÷ Σ quantidade
```

**Hierarquia de busca por linha de venda:**

| Ordem | Base | Chave | Status gravado |
|---|---|---|---|
| 1 | ERP | loja + item | `Loja + Item` |
| 2 | ERP | item (média da empresa) | `Só código (média da empresa)` |
| 3 | CONSINCO | loja + item | |
| 4 | CONSINCO | item | |
| 5 | RMS | descrição | só se `rms_faixa_min ≤ custo_unit ÷ (valor líquido ÷ quantidade) ≤ rms_faixa_max` (padrão 70% a 100%); fora da faixa: `RMS – fora da faixa (não aplicado)` |
| — | nenhuma | — | `Sem custo – fora da análise` (a linha sai da simulação e aparece na cobertura de custo) |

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

O fator de anualização (`parametros_gerais.csv`) multiplica os valores em R$ da DRE. Use 1 para o mês-base ou 12 para uma estimativa anual.

## 11. Limitações conhecidas (a evoluir)

- O crédito de IBS/CBS é tratado como pleno para toda compra. Ainda não há tratamento de fornecedores do Simples Nacional, de produtor rural nem do monofásico.
- O mês-base é único; o recomendado é rodar o ano-calendário completo.
- As alíquotas do IS e a alíquota de referência são hipóteses.
- A tabela de regras dos anexos é uma base inicial (ver `05_modulo_beneficios.md`).
