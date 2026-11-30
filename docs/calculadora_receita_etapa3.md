# Calculadora da Receita x Simulador BMS – Etapa 3: análise comparativa

**Data:** 18/11/2026 · **Referência:** calculadora RTC v1.6.1 (banco oficial regenerado, ver Etapa 2) · **Nosso projeto:** Simulador da Reforma
Tributária (branch `premissas-estudo-anexos-lc214`, commit `785ee36`) · **Caso real:** base de um cliente varejista (ano-base 2025; detalhes item a item só na pasta local do projeto, fora do Git).
Scripts de conferência (só leitura) na pasta temporária: `comparar_enquadramento.py`; resultados item a item em `enquadramento_itens.csv`
e regra a regra em `enquadramento_regras.csv`.

Legenda: **[comprovado]** = medido nos dados · **[oportunidade]** = melhoria possível, a decidir na Etapa 4.

---

## 1. Natureza dos dois projetos

| | Calculadora da Receita | Simulador BMS |
|---|---|---|
| Pergunta que responde | "Quanto de CBS/IBS/IS destacar **neste documento fiscal**?" | "Qual o **impacto da reforma** na margem e no resultado do cliente, ano a ano?" |
| Unidade | um item de um documento, com cClassTrib **informado** | milhões de linhas de venda e compra de um ano; cClassTrib **inferido** pela NCM e pela descrição |
| Horizonte | data do fato gerador | 2025 a 2033 (transição ICMS→IBS, fim do PIS/COFINS, IS) |
| Alíquotas pós-2026 | **não tem** (apagadas na V0053; o usuário informa) | cronograma próprio (`parametros_anos.csv`) |
| Saída | grupos XML do DF-e + memória de cálculo | margem, DRE (módulo 1), DRE consolidada com despesas da ECD (módulo 2), Excel com fórmulas, PowerPoint |

**Conclusão:** os projetos são **complementares, não concorrentes**. A calculadora é a autoridade em **enquadramento e regra de cálculo
por item**; o simulador é o modelo econômico. Nada do núcleo do simulador (custo, projeção, DRE) existe na calculadora.

## 2. Regras de negócio – comparação medida

### 2.1 Nossas 193 regras de enquadramento (`config/regras_anexos_ncm.csv`) x vínculos oficiais (`NCM_APLICAVEL`) [comprovado]
| Resultado | Regras |
|---|---|
| Igual ao oficial (mesma NCM e mesmo cClassTrib) | 152 |
| Exclusão nossa igual a uma exceção oficial (`EXCECAO_NCM_APLICAVEL`) | 22 |
| Exclusão nossa coberta por exceção oficial (peixes 0304, por descrição) | 10 |
| Mais restrita que a oficial (NCM de 8 dígitos dentro de um prefixo oficial) | 8 |
| **Exclusão sem exceção oficial** | **1** – `0802` (frutas de casca rija, Anexo VII item 14) |
| Regra nossa sem vínculo oficial | **0** |

O nosso arquivo **cobre corretamente** tudo o que é relevante para o varejo de alimentos (Anexos I, VII e VIII). Os vínculos oficiais que
não temos são de outros setores (dispositivos médicos, nutrição enteral, insumos agropecuários do Anexo IX, compras governamentais,
segurança da informação). Para um varejista, a ausência é coerente; para outros clientes, seria lacuna. [oportunidade: importar a tabela
oficial inteira e deixar de manter o CSV à mão]

### 2.2 Caso real item a item [comprovado]
O script de conferência classifica cada item da tabela de benefícios do projeto numa destas situações:
| Situação | Leitura |
|---|---|
| Redução igual à oficial | ✅ |
| Padrão nos dois | ✅ |
| Padrão, mas a NCM tem redução oficial **condicionada** | ✅ na prática – ver 2.3 |
| **Reduzimos sem previsão oficial para a NCM** | ❌ – ver 2.4 |
| Sem NCM | ⚠️ não dá para conferir |

No caso real, quase toda a receita ficou nas duas primeiras linhas; a redução condicionada respondeu por uma parcela pequena, e os
itens "sem previsão oficial" foram poucos e de valor irrelevante no total.

### 2.3 Itens "com redução possível" – conferência do texto oficial [comprovado]
A redução existe para a NCM, mas o texto do anexo restringe o produto ou a destinação. Nos maiores grupos, o padrão está **correto**:
| NCM | Exemplo | Texto oficial | Conclusão |
|---|---|---|---|
| 1905.90.90 | salgadinhos | Anexo I 16: só "pão francês" | padrão correto (o nosso regex já separa o pão francês) |
| 2202.99.00 | energético | VI 47-48 fórmulas; VII 2 bebidas lácteas | padrão correto (bebida láctea já separada por regex) |
| 1509 / 1517 | azeite, óleo composto | IX 21: gorduras e óleos **para ração** | padrão correto |
| 3808.91 / 3808.94 | inseticida doméstico | IX 6: defensivos **agropecuários** | padrão correto |
| 2309.90.10 | ração para gatos | IX 18: ração **exceto animais domésticos** | padrão correto |
| 2004 / 2005 | batata palha, milho em conserva | VII 16: hortícolas **apenas cozidos, sem sal** | padrão correto (conservas e chips têm sal) |
| 2106.90.90 | creme culinário | I 4 fórmulas infantis; VI dietas | padrão correto |
| 0407.11.00 | ovos | IX 16: ovos **fertilizados** | ⚠️ ovo de consumo deveria usar 0407.21.00 (Anexo I) – NCM do cliente |

**Comportamento diferente:** a calculadora só confere NCM × cClassTrib; a condição do texto (pão francês, sem sal, uso agropecuário) fica
com o contribuinte. O simulador aplica regex de descrição – **somos mais completos nesse ponto**, porque precisamos inferir.

### 2.4 Itens reduzidos sem previsão oficial – revisões manuais ("aprovado como está") [comprovado]
Todos vinham de revisões manuais. Padrões encontrados: embutidos (mortadela, apresuntado) e destilados revisados como cesta básica;
cosméticos (protetor solar, esmalte) com redução; sabonete com o cClassTrib errado (o oficial é 200035, 60%); frango com outro código
de mesma redução (sem efeito no cálculo).

Impacto pequeno no resultado, mas **são erros de revisão que o sistema deixou passar**.
A calculadora rejeitaria todos com o erro REG-011 ("NCM não vinculada à classificação"). [oportunidade: validar a revisão manual contra a
tabela oficial e avisar]

### 2.5 Imposto Seletivo – lista de produtos [comprovado]
A nossa `config/imposto_seletivo.csv` cobre **todas** as NCMs oficiais do IS (bebidas açucaradas 2202.10.00, cervejas, vinhos, vermutes,
fermentadas, destilados, fumo, minerais, veículos, aeronaves, embarcações). Diferenças:
- **Veículos comerciais leves (8704)**: estão na nossa tabela e **não** na lista oficial → possível IS indevido (sem efeito no caso real).
- **2204.21.00** (vinhos em recipiente até 2 l, na categoria "Porto, Madeira e Xerez") não aparece nos vínculos oficiais → conferir.
- As **alíquotas** do IS não podem ser conferidas: no banco oficial estão vazias. As nossas vêm da MP 1.399/2026.

### 2.6 Fórmulas de cálculo [comprovado]
| Regra | Calculadora | Simulador | Diferença |
|---|---|---|---|
| Alíquota efetiva | `aliquota × (1 − redução)` | `CBS(a)·(1−red)·(1−teste)` (`simulacao.py:198`) | igual; o "teste" de 2026 nós zeramos, ela calcula 0,9% + 0,1% (compensáveis) |
| Base do IBS/CBS | base informada − IS informado + IS calculado (IS **na base**) | `Vliq = (RB − ICMS − PIS/COFINS − IPI) ÷ (1 + aCBS + aIBS)`; o IS fica no custo | ⚠️ **na venda, não incluímos o IS na base do IBS/CBS**. Para um varejista, o IS é cobrado do fabricante e já está no custo; a base da revenda é o preço. Coerente, mas vale anotar |
| Base por fora | a base informada já é sem IBS/CBS | `÷ (1 + aCBS + aIBS)` | equivalente |
| Transição 2029–2032 | não modela ICMS/ISS | ICMS × fator do ano; base sem ICMS | só nós |
| Arredondamento | 8 casas internas, HALF_EVEN; saída 2 casas | float64, sem arredondamento por linha | irrelevante no agregado; relevante se conferirmos nota a nota |
| Crédito do adquirente | indicador por cClassTrib (apropria ou não) | crédito integral sobre o custo × alíquota do item vendido | ⚠️ nós não usamos o indicador de apropriação |
| Estorno e crédito presumido | não implementados | não modelados | igual (lacuna nos dois) |

## 3. Matriz comparativa

| Critério | Projeto de referência | Nosso projeto | Oportunidade |
|---|---|---|---|
| **Funcionalidades** | Cálculo por documento (NF-e, NFC-e, NFS-e, CT-e, BP-e, NF3e); base unificada; XML; dados abertos; observabilidade | Importação de vendas/compras, custo mês a mês, enquadramento automático, projeção 2025–2033, DRE, módulo 2 (ECD), painel, Excel com fórmulas, PowerPoint | Importar a tabela oficial NCM×cClassTrib; validar revisões manuais; (opcional) exportar o enquadramento por item no formato do DF-e |
| **Regras de negócio** | Fórmulas em tabela com vigência; reduções por cClassTrib/tributo/data; exceções de NCM; indicadores de crédito | Regras em CSV (NCM + regex de descrição); reduções por grupo; cronograma por ano; premissas de custo e despesas | Usar `NCM_APLICAVEL` + `EXCECAO` + `PERCENTUAL_REDUCAO` como base; manter o regex para as condições de texto; aplicar o indicador de apropriação de crédito |
| **Arquitetura** | Camadas Spring; regra como dado (JEXL); banco versionado (Flyway + `VERSAO_BASE_DADO`) | Pacotes Python por etapa (importação, custo, simulação, despesas, DRE); configuração em CSV; SQLite por projeto | Registrar a **versão da tabela oficial** usada em cada processamento (rastreabilidade); vigência nas tabelas de regra |
| **Processamento** | Item a item, paralelo por tributo, cache | Vetorizado (NumPy) sobre milhões de linhas × 9 anos (minutos) | Nada a copiar no motor; o nosso é adequado ao volume |
| **Testes** | 157 classes; integração com o banco real; 96 casos oficiais em JSON | 38 testes pytest com dados sintéticos | Transformar os 96 casos oficiais em testes do nosso cálculo por item; teste de enquadramento contra a tabela oficial |
| **Desempenho** | Otimizado para baixa latência por documento | Otimizado para lote anual | — |
| **Manutenção** | Mudança de lei = migração SQL; regras pontuais ainda no código (monofasia, 510001) | Mudança de lei = editar CSV à mão (`regras_anexos_ncm.csv` mantido manualmente) | Atualizar o enquadramento a partir do repositório oficial (`git pull` + regenerar o banco) em vez de manter à mão |
| **Validação e erros** | Erros tipados por item (REG-011 etc.); observabilidade sem parar a operação | Pendências exportadas; revisão manual sem crítica contra a lei | Crítica automática da revisão manual (ex.: destilado revisado com redução de 100%) |
| **Experiência** | API técnica (Swagger) | Painel desktop guiado por etapas, relatórios ao cliente | — (somos mais completos para o consultor) |

## 4. Respostas às perguntas do prompt (prévia)
- **O que a referência faz melhor:** fonte oficial e versionada do enquadramento; validação NCM × cClassTrib; testes com gabarito oficial.
- **O que fazemos melhor:** inferir o enquadramento por descrição, projetar a transição, medir margem e resultado, comunicar ao cliente.
- **Regras a revisar:** as revisões manuais sem previsão (2.4); exclusão `0802` (2.1); veículos 8704 no IS (2.5); indicador de apropriação de crédito (2.6);
  e a água sanitária citada numa revisão anterior, que **não deve** ganhar redução com a NCM 2828.90.11 (Etapa 2).
- **O que não vale a pena:** reproduzir a API, o XML dos documentos, a monofasia de combustíveis, compras governamentais e o cálculo
  nota a nota – fora do objetivo do simulador.
