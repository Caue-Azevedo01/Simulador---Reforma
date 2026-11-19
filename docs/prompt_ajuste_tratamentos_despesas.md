# Prompt – ajustar os tratamentos de despesas do módulo 2 à LC 214/2025

Você vai ajustar o módulo 2 (despesas e outras receitas da ECD) do Simulador da Reforma Tributária da BMS para refletir o tratamento de IBS/CBS de cada tema de despesa segundo a LC 214/2025, com as alterações da LC 227/2026.

> **Status (19/11/2026): implementado.** Itens A a F aplicados, com uma chave para ligar e desligar cada ajuste em `config\parametros_gerais.csv` e testes em `tests\test_tratamentos_lc214.py`. O resumo está em "Implementação" no fim deste arquivo. Use este prompt como referência para revisar ou estender o trabalho.

## Onde está
- Sistema: `C:\Users\BMSSP-0155\Desktop\Simulador Reforma Tributaria` (git local).
- Projeto de referência: Cliente, `Projetos do painel\20261029-152116`.
- **Fonte da verdade:** `docs\tratamentos_despesas_LC214.xlsx`. Leia as abas na ordem abaixo:
  1. **Temas:** 118 temas, cada um com regime, chave de alíquota, alíquota efetiva 2027/2033, crédito, fração creditável, base legal, tratamento atual, ajuste sugerido e status da norma.
  2. **Parâmetros:** cronograma CBS/IBS e chaves de alíquota.
  3. **Combustíveis:** CBS ad rem 2027 pela Portaria MF 3.074/2026.
  4. **Serviços financeiros:** alíquotas do art. 233.
  5. **Ajustes no simulador:** 21 ajustes por tratamento.
  6. **Pendências:** o que ainda falta confirmar.
- Arquivos a mexer:
  - configuração: `config\despesas_tratamentos.csv`, `config\despesas_regras.csv`, `config\parametros_gerais.csv`, a tabela nova `config\aliquotas_especificas.csv` e a tabela nova `config\combustiveis_ad_rem.csv`;
  - motor: `src\simulador\despesas.py` (`tratamentos`) e `src\simulador\dre_consolidada.py` (`calculo_contas`, `operacao`, `apuracao`, `_txt_grupo`);
  - Excel de saída: `src\simulador\resultado_completo.py`, que precisa seguir as mesmas fórmulas;
  - apresentação: `src\simulador\apresentacao_completa.py` (textos dos slides de crédito, débito e "Ponto de atenção");
  - painel: `painel_qt.py` (lista de tratamentos da revisão manual);
  - documentação: `docs\03_premissas_e_formulas.md`.

## Regras
1. Antes de alterar, leia a aba **Ajustes no simulador** inteira e o código atual (`calculo_contas`). Não confie no estado descrito aqui: confira o CSV atual. Hoje a DRE do módulo 2 para no **resultado operacional (EBIT)**, só com o cenário de receita bruta estática; as receitas `nao_recorrente` ficam pelo valor contábil, sem efeito; a depreciação já tem crédito gradual (`renovacao_imobilizado_ano`).
2. Toda mudança fica parametrizada em `config\` (sem número fixo no código) e documentada em `docs\03_premissas_e_formulas.md`, com a base legal.
3. Os itens com status **"A confirmar"** na aba Temas entram com a premissa da planilha e um parâmetro que permita desligá-los. Registre-os na aba de premissas a confirmar do Excel de saída.
4. **Teste de regressão obrigatório:**
   - com os novos parâmetros desligados, o **EBIT** do módulo 2 do Cliente não pode mudar;
   - com eles ligados, 2025 tem que ficar idêntico no resultado e só mudam 2027–2033. A exceção é a apuração estimada de 2025: o crédito de PIS/COFINS de hoje sem o ICMS na base (Tema 69) muda o tributo recolhido do ano-base;
   - rode `PYTHONPATH=src python -X utf8 -W ignore -m pytest -q tests` e acrescente testes para cada mecânica nova.
5. **Revisões manuais:** as contas em `despesas_revisao` (106 no Cliente) prevalecem sobre as regras. Um tratamento novo (`midia_imune`, `refeicao_restaurante`, `hospedagem`, `brinde`, `doacao`, `tarifa_bancaria`…) não chega a uma conta revisada. Liste as revisões que conflitam com os tratamentos novos e atualize-as com `despesas.salvar_revisao`, guardando uma cópia antes. Contas em par (561… e 562…, lançamento e estorno) têm de ter o mesmo tratamento.
6. Não reprocesse o módulo 1 (estas mudanças são só do módulo 2). Para conferir, use `resultado_completo.montar(...)` em memória.
7. O Excel do módulo 2 (`resultado_completo.py`) usa fórmulas vivas. Toda mecânica nova precisa de fórmula equivalente lá, e a conferência Python × Excel tem que continuar dando zero de diferença.

## O que implementar (por prioridade)

### A. Alíquota específica por tratamento e ano (alta)
- Crie `config\aliquotas_especificas.csv` com as colunas `tratamento;ano;aliquota;liga;fonte` (cada linha com a sua chave).
- No cálculo, use `k = aliquota_especifica` quando existir; senão, `(CBS+IBS) × (1 − redução)` como hoje.
- Preencha `cartao_financeiro` e `seguro` com a alíquota conjunta do regime financeiro: 10,85% (2027–2028), 11,00% (2029), 11,15% (2030), 11,30% (2031), 11,50% (2032) e 12,50% (2033). Base: LC 214, arts. 182, 214–219, 223 e 233.
- Crie `tarifa_bancaria`: alíquota padrão, creditável, PIS/COFINS embutido de 4,65%, ISS de 0,05. Base: art. 184. Crie também a regra para TARIFA e DESPESAS BANCARIAS, separando essas contas do MDR.

### B. Combustíveis e gás no regime monofásico ad rem (alta)
- Tabela `config\combustiveis_ad_rem.csv` (tratamento, CBS em R$ por unidade, preço médio por unidade):
  - diesel 0,3515, gasolina 0,7925, etanol 0,1922 por litro;
  - GLP 0,1677 por kg.
- CBS equivalente = R$ por unidade ÷ preço médio. IBS = 0,1% ad valorem em 2027–2028; de 2029 em diante, ad rem como fração da referência (parâmetro, padrão proporcional ao cronograma do IBS).
- O crédito é permitido para uso na atividade (art. 180, §1º). Hoje (PIS/COFINS e ICMS monofásicos) o comércio não tem crédito. O ICMS ad rem embutido cai pelo fator do ICMS.
- Passe `gas` (GLP) para o mesmo mecanismo. Gás natural fica na alíquota padrão até sair a alíquota.

### C. Imunidades e vedações de crédito (alta e média)
- `midia_imune` (novo): TV aberta, rádio, jornais e revistas. Creditável 0, k = 0, PIS/COFINS embutido de 3,65%, ISS 0.
  - Regras: TELEVISAO, RADIO, JORNAIS e REVISTAS. TV por assinatura e mídia digital continuam em `servico_pj`.
  - Base: art. 9º.
  - **A confirmar, com chave:** a imunidade cobre a radiodifusão e o jornal; o alcance sobre o espaço publicitário comprado pelo anunciante não está fechado (aba Pendências).
- `refeicao_restaurante` (novo): creditável 0, redução 0,4. Regras: REFEICOES e lanches em restaurante. Base: arts. 275–276.
- `hospedagem` (novo): creditável 0 (a confirmar), redução 0,4. Regra: HOSPEDAGEM.
- `brinde` (novo): crédito na compra e débito igual na saída, o que equivale a custo sem crédito. Tire BRINDES da regra 109. Base: art. 5º, II e §9º.
- `doacao` (novo): estorno = valor × alíquota média de crédito das compras do ano (mix), calculado pelo módulo 1 (créditos CBS+IBS ÷ CMV). Base: art. 6º, VIII e §2º. A natureza da doação (mercadoria ou dinheiro) fica a confirmar.
- Perdas de estoque:
  - no módulo 2, crie a linha de estorno logo depois do CMV = perdas contábeis × mix do ano, menos o estorno de ICMS de hoje × (1 − fator do ICMS). Base: art. 47, §§6º e 7º;
  - use só as contas de perda do CMV (perecimento, avaria, furto, ajuste de inventário), sem as provisões;
  - não há dupla contagem: o CMV contábil (com as perdas) é projetado pelo fator do módulo 1, que não tem estorno.

### D. Benefícios a empregados (alta e média)
- `beneficio_saude`: parâmetros `convencao_saude` (0/1) e `parcela_empresa_saude` (0–1). Crédito = cobrado × convenção × parcela; sem convenção, o IBS/CBS vira custo. Base: arts. 238 e 57, §3º, IV, "f".
- `beneficio_alimentacao`:
  - Separe vale-refeição, vale-alimentação, refeitório próprio e refeição coletiva sob contrato, quando as contas permitirem.
  - Proxy de redução de 0,4 no VR e de 0,6 no VA. O valor real do crédito depende do regime financeiro e do regulamento.
  - Troque a justificativa: a redução de 40% é proxy, não regra do vale. Base: art. 57, §3º, IV, "h", na redação da LC 227/2026, sem exigência de convenção.
- `beneficio_educacao`: treinamento corporativo com redução 0. Bolsas com redução de 0,6 e crédito multiplicado por `convencao_educacao` (0/1). Base: art. 129, Anexo II e art. 57, §3º, IV, "g".
- Fretado de empregados (regra 76,5): passar para `beneficio_sem_credito` (premissa conservadora). Diárias e reembolso de km (regra 111): passar para pessoal/sem efeito.

### E. Ajustes de parâmetro e de regras (média e baixa)
- `servico_profissional` (novo): redução de 0,3 para assessoria jurídica, contábil e fiscal, consultoria, auditoria e honorários (art. 127; requisitos do §1º a confirmar).
- Aferição: só a do IPEM/INMETRO é taxa. Crie a regra AFERICAO+IPEM|AFERICAO+INMETRO|IPEM|INMETRO → `tributo`; a aferição por empresa privada (ex.: "AFERICAO MAQUINAS E EQUIPAMENTOS") continua `servico_pj`.
- PIS/COFINS embutido nos tratamentos com ICMS (`energia`, `telecom`, `material_consumo`, `beneficio_bens`, `gas`, `frete`):
  - PIS/COFINS embutido efetivo = pce × (1 − ICMS), pelo Tema 69;
  - crédito de PIS/COFINS de hoje = 9,25% × (1 − ICMS) × pago, pela Lei 14.592/2023.
  - Crie a coluna `icms_na_base_pc` (0/1) para não aplicar isso ao ISS.
- `frete_venda`: quando a conta for frete na venda/entrega, crédito de PIS/COFINS de hoje = 1 (Lei 10.833, art. 3º, IX).
- `receita_verbas`: três naturezas.
  - Desconto incondicional e ajuste posterior (`verba_desconto`): reduzem o crédito das compras (× mix).
  - Serviço ao fornecedor (`receita_verbas`): débito na alíquota padrão.
  - Ressarcimento de marketing (`verba_ressarcimento`): tratar como serviço, com PIS/COFINS embutido 0 se hoje não houver recolhimento.
- Coluna `fracao_simples` por tratamento (0–1, padrão 1): multiplica o crédito quando o fornecedor for do Simples (art. 47, §9º, II).

### F. Textos e indicadores
- `_txt_grupo` e o Excel de saída devem citar a base legal nova de cada tratamento e separar o efeito no **resultado** do efeito só na **apuração**. Com preço líquido mantido e despesa creditável, a alíquota não muda o resultado.
- Na aba de parâmetros do Excel de saída, mostre a tabela de alíquotas específicas e as premissas dos combustíveis (R$ por unidade e preço médio).

## Critérios de aceite
- Todos os testes passam, mais um teste por mecânica nova (alíquota específica, ad rem, imune, vedação, brinde, doação, estorno de perdas, saúde condicionada, `fracao_simples`).
- Regressão: com os parâmetros novos desligados, o **EBIT** do módulo 2 do Cliente é idêntico ao atual em todos os anos.
- O Excel do módulo 2 continua batendo com o Python (diferença zero).
- `docs\03_premissas_e_formulas.md` atualizado, com uma tabela por tratamento: alíquota, crédito e base legal.
- Relatório final com o efeito de cada ajuste no **EBIT** e no tributo a recolher em 2027 e 2033, separando resultado de apuração.

## Implementação (19/11/2026)

- **Chaves** (`config\parametros_gerais.csv`, 1 = ligado): `servicos_financeiros_aliquota`, `combustivel_ad_rem`, `ibs_combustivel_fator`, `tema69_pis_cofins_sem_icms`, `imunidade_midia`, `reducao_restaurante_hotelaria`, `reducao_profissional`, `tarifa_bancaria_separada`, `frete_venda_credito_hoje`, `brinde_debito`, `estorno_credito_doacoes`, `verbas_por_natureza`, `estorno_credito_perdas`, `estorno_icms_perdas_hoje`, `convencao_saude`, `parcela_empresa_saude`, `convencao_educacao` e `fracao_simples_ativa`.
- **Tratamentos** (`config\despesas_tratamentos.csv`): colunas `icms_na_base_pc`, `fracao_simples`, `condicao_credito`, `estorno_mix`, `estorno_icms_hoje`, `liga` e `alternativo`. Tratamentos novos: `beneficio_alimentacao_va`, `beneficio_refeicao_coletiva`, `beneficio_bolsa`, `refeicao_restaurante`, `hospedagem`, `brinde`, `combustivel_gasolina`, `combustivel_etanol`, `servico_profissional`, `midia_imune`, `frete_venda`, `tarifa_bancaria`, `doacao`, `verba_desconto` e `verba_ressarcimento`.
- **Excel:** aba "Parâmetros" com o creditável efetivo e o PIS/COFINS efetivo em fórmula, o mix de crédito por ano, os combustíveis e as alíquotas específicas. Aba nova "Premissas a confirmar". Colunas de estorno nas abas de cálculo, linhas de estorno na "Operação" e na "Apuração IBS-CBS". Conferência: 84.880 fórmulas, nenhuma diferença.
- **Cliente:** 18 revisões manuais atualizadas (backup em `Projetos do painel\20261029-152116\despesas_revisao_backup_19_11.csv`). Efeito de cada ajuste no EBIT e no tributo a recolher (R$ milhões):

  | Ajuste | EBIT 2027 | Recolher 2027 | EBIT 2033 | Recolher 2033 |
  |---|---|---|---|---|
  | Reclassificação das revisões | −0,25 | +0,14 | −0,65 | +0,37 |
  | Serviços financeiros (art. 233) | 0 | +0,27 | 0 | +10,06 |
  | Combustíveis ad rem | 0 | +0,55 | 0 | +0,56 |
  | Tema 69 | −1,02 | −0,09 | −0,82 | −0,24 |
  | Mídia imune (a confirmar) | −0,02 | +1,08 | −0,53 | +2,78 |
  | Restaurante e hotelaria | +0,11 | 0 | +0,26 | 0 |
  | Profissões intelectuais | 0 | +0,10 | 0 | +0,25 |
  | Estorno nas doações | −0,02 | +0,02 | −0,07 | +0,07 |
  | Estorno nas perdas de estoque | −2,54 | +2,54 | −2,00 | +2,00 |
  | **Total** | **−3,75** | **+4,62** | **−3,80** | **+15,84** |

  A soma das linhas difere do total em até 0,02 por interação entre os ajustes. EBIT passa de 228,83 para 225,08 em 2027 e de 831,38 para 827,57 em 2033; 2025 fica igual (260,34). As verbas de fornecedor continuam "a identificar", sem efeito, até o cliente informar a natureza.
