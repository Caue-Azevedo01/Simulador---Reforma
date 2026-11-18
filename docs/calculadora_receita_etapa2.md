# Calculadora da Receita – Etapa 2: investigação técnica, arquitetura e regras de negócio

**Data:** 18/11/2026 · **Base:** `C:\Users\BMSSP-0155\Desktop\calculadora-rtc-regime-regular` (v1.6.1, commit `150cccb`)
**Método:** leitura do código-fonte e dos testes; **reconstrução do banco oficial** a partir dos 61 scripts SQL (beforeMigrate, B0001,
V0002–V0059, afterMigrate) com Python/SQLite, sem instalar Java nem executar código da Receita. Banco gerado em
`C:\Users\BMSSP-~1\AppData\Local\Temp\claude\8b05288435618a38\4da832f0-ff38-405a-bda7-9726ee5d1c48\scratchpad\rfb\calculadora-pro.db`
(58 migrações, 0 violações de chave estrangeira). A aplicação Java **não foi executada**.

Legenda: **[comprovado]** = visto no código ou nos dados · **[provável]** = forte indício, confirmar com teste · **[oportunidade]** = ideia para nós.

---

## 1. Arquitetura e organização (3.1)

| Aspecto | O que encontrei | Onde |
|---|---|---|
| Camadas | Controller (REST) → Service (regra) → Repository (JPA) → entidades; entrada/saída em DTOs separados | `api/controller`, `domain/service`, `domain/repository`, `api/model/input|output` |
| Separação de responsabilidades | Boa. Orquestração (`CalculoTributoService`), cálculo por tributo (`CalculoCbsIbsService`, `CalculoImpostoSeletivoService`), avaliação de fórmula (`AvaliadorExpressaoAritmetica`), memória de cálculo (`MemoriaCalculoService`), validação de NCM (`NcmAplicavelService`) | `domain/service/calculotributo/*` |
| Regras como dados | Fórmulas em texto na tabela `TRATAMENTO_TRIBUTARIO` (43 tratamentos), avaliadas por JEXL com sandbox vazia e modo estrito | `AvaliadorExpressaoAritmetica.java:30-40`, ADR001 |
| Vigência | Quase toda tabela tem início e fim; as consultas filtram `:data BETWEEN inicio AND COALESCE(fim, :data)` | `NcmAplicavelRepository.java:25-35` |
| Paralelismo | CBS, IBS-UF e IBS-Mun calculados em paralelo (`CompletableFuture`) | `CalculoTributoService.java:110-150` |
| Cache | Caffeine/Spring `@Cacheable` em consultas de tabela | `NcmAplicavelRepository`, ADR008 |
| Banco | SQLite somente leitura, versionado por Flyway; a tabela `VERSAO_BASE_DADO` registra cada migração | `flyway/`, ADR004, ADR009 |
| Dependências | Maven, Spring Boot 3.5, JEXL, JAXB, Springdoc, Caffeine | `pom.xml` |

**Avaliação:** arquitetura limpa e convencional para uma API. O ponto forte para manutenção é a **regra no dado com vigência**: uma
mudança de lei vira uma migração SQL, sem mexer no código.

## 2. Regras de negócio e processamento (3.2)

### 2.1 Fluxo do cálculo de um item [comprovado – `CalculoTributoService.calcular`, linhas 72–165]
1. Identifica o tratamento do cClassTrib (normal ou de desoneração).
2. **Imposto Seletivo primeiro** (`CalculoImpostoSeletivoService`), porque o IS compõe a base do IBS/CBS.
3. CBS, IBS-UF e IBS-Mun em paralelo (`CalculoCbsIbsService.calcularCbsIbs`), cada um com:
   1. percentual de redução da tabela `PERCENTUAL_REDUCAO` (por cClassTrib, tributo e data);
   2. alíquota conforme o **tipo** do cClassTrib (linhas 208–280): padrão (UF/município), uniforme nacional (referência),
      uniforme setorial, fixa, sem alíquota; a **alíquota nominal informada pelo usuário tem precedência**;
   3. avaliação das expressões, em sequência: alíquota → alíquota efetiva → base → tributo calculado → tributo devido → diferimento;
   4. base negativa vira zero, em silêncio (linhas 350–354).
4. Monta os grupos do documento fiscal (redução, diferimento, monofasia, compra governamental, tributação regular).

### 2.2 Fórmulas (tabela `TRATAMENTO_TRIBUTARIO`) [comprovado]
- Regime geral: `aliquotaEfetiva = aliquota`; `baseCalculo = baseCalculoInformada − impostoSeletivoInformado + impostoSeletivoCalculado`;
  `tributo = baseCalculo × aliquota`.
- Regime diferenciado (reduções): `aliquotaEfetiva = aliquota × (1 − percentualReducao)`.
- Compra governamental: `× (1 − pRedutorCompraGov/100)`.
- Imposto Seletivo: `baseCalculo × aliquotaAdValorem + quantidade × aliquotaAdRem`.
- Monofasia (combustíveis): alíquotas ad rem fixas no código – gasolina A 0,7925 e EAC 0,1922 (`CalculoCbsIbsService.java:82-86`).

### 2.3 Arredondamento [comprovado – `core/util/ArredondamentoUtils.java`]
Precisão interna de **8 casas, HALF_EVEN** (arredondamento bancário) em todo resultado de expressão; divisões em `DECIMAL128`; saída em
2 casas (moeda) e até 4 (alíquota, quantidade). [oportunidade] O nosso motor usa float64 do NumPy. Para projeções agregadas a diferença
é desprezível, mas a regra de arredondamento oficial importa se um dia conferirmos nota a nota.

### 2.4 Dados oficiais – conteúdo final do banco [comprovado]
| Tabela | Linhas | Observação |
|---|---|---|
| `CLASSIFICACAO_TRIBUTARIA` | 193 | cClassTrib de CBS/IBS e de IS (os códigos se repetem por tributo) |
| `NCM_APLICAVEL` | 1.372 | NCM (por prefixo) × cClassTrib × item do anexo; com `EXCECAO_NCM_APLICAVEL` (76) |
| `PERCENTUAL_REDUCAO` | 492 | redução por cClassTrib e tributo: 100%, 80%, 70%, 60%, 50%, 40%, 30% |
| `ANEXO` | 821 | texto dos itens dos Anexos I a XV da LC 214 |
| `ALIQUOTA_REFERENCIA` | **3** | **só 2026**: CBS 0,9%, IBS-UF 0,1%, IBS-Mun 0% |
| `ALIQUOTA_AD_VALOREM_PRODUTO` | 331 | NCMs sujeitas ao IS por ano (2027–2033) – **com valor nulo** |

**Achado 2.4.1 – a Receita não fornece alíquotas a partir de 2027 [comprovado].** A migração `V0053__ajustes_aliquotas.sql` (28/08/2026)
**apagou todas as alíquotas de CBS/IBS com início depois de 31/12/2026** (21 registros de referência), e o `afterMigrate.sql` zera os
valores do IS. Para 2027 em diante, o usuário precisa informar `aliquotasNominais`, e o resultado sai marcado como "cálculo simulado".
**Consequência para nós:** a calculadora **não é fonte** das alíquotas de 2027–2033. Continuamos com o nosso `parametros_anos.csv`
(TCU 11,3% etc.). Ela é fonte do **enquadramento** (quem tem redução, de quanto, por qual NCM) e da **lista de produtos do IS**.

**Achado 2.4.2 – água sanitária [comprovado].** O Anexo VIII oficial (tabela `ANEXO`, item 5) diz: "Água sanitária classificada no código
**3808.94.19** da NCM/SH", e `NCM_APLICAVEL` vincula só a NCM 38089419 ao cClassTrib 200035. A NCM **2828.90.11** (usada pelo Cliente e
sugerida na revisão de métricas, item 2.2) **não tem redução**. A correção sugerida pelo revisor estaria errada: o certo é manter a
alíquota padrão e alertar o cliente sobre a NCM (se o produto for de fato água sanitária, a NCM correta é 3808.94.19).
O Anexo VIII tem só 7 itens: sabonete 3401.11.90, dentifrício 3306.10.00, escova de dente 9603.21.00, papel higiênico 4818.10.00, água
sanitária 3808.94.19, sabão em barra 3401.19.00, fraldas 9619.00.00. **Detergentes (3402) não estão** – confirma a alíquota padrão.

**Achado 2.4.3 – queijos [comprovado].** 0406.10.10 (mozarela) está no Anexo I, item 21 (200003, redução de 100%).

### 2.5 Validações e erros [comprovado]
- **NCM × cClassTrib** (`NcmAplicavelService`, tabela-verdade nas linhas 60–90): se o cClassTrib tem anexo, exige NCM de 8 dígitos e
  confere o prefixo contra `NCM_APLICAVEL`, respeitando as exceções e a vigência. Erro REG-011 "NCM não vinculada".
- Erros tipados (`api/exceptionhandler`, `domain/service/exception`): alíquota não encontrada, tipo de alíquota desconhecido, falta de
  implementação (DF-e ABI e DERE desabilitados; tratamentos com "ajuste" lançam `ErroFaltaImplementacaoException`).
- Observabilidade: o endpoint `/observabilidade/regime-geral` calcula item a item e devolve o erro de cada um, sem interromper a
  operação (estados `CALCULADO`, `CALCULO_SIMULADO`, `INCONSISTENCIA_ENTRADA`).

### 2.6 Regras implícitas e lacunas [comprovado no código]
| # | Achado | Onde | Tipo |
|---|---|---|---|
| a | Base de cálculo negativa vira zero sem aviso ("aqui deveria ser lançada uma exceção") | `CalculoCbsIbsService.java:350-354` | lacuna |
| b | **Diferimento possivelmente subtraído duas vezes do tributo devido**: a linha 445 já desconta o diferimento do calculado e a 446 desconta de novo | `CalculoCbsIbsService.java:445-446` | **[provável defeito]** – confirmar com um teste de diferimento |
| c | Estorno de crédito, crédito presumido da operação e crédito presumido do IBS na ZFM **não implementados** (métodos `TODO` que retornam `null`) | `CalculoTributoService.java:530-547` | lacuna |
| d | Tipo "Alíquotas combinadas (ad valorem e ad rem)" sem cálculo ("para fazer") | `CalculoCbsIbsService.java:274-276` | lacuna |
| e | Monofasia de combustíveis com alíquotas fixas no código, não no banco ("resolver com nova modelagem, código ANP") | `CalculoCbsIbsService.java:231-240` | dívida técnica |
| f | Caso especial do cClassTrib 510001 tratado no código | `CalculoCbsIbsService.java:196-202` | dívida técnica |
| g | Cache que às vezes persiste após reinício (TODO) | `NcmAplicavelService.java` | dívida técnica |

## 3. Comportamento real (3.3)
A aplicação **não foi executada**. O fluxo foi reconstruído pelo código e o conteúdo das tabelas pelo banco regenerado. Os 96 casos
de teste em JSON (`src/test/.../testesintegracao/calculoscorretos`: `cbsibs`, `comprasgovernamentais`, `regressao`, `totais`) são
entrada e resposta oficiais. Dá para usá-los como gabarito sem rodar o Java: aplicamos as mesmas fórmulas em Python e comparamos.
Executar o Java (Java 21 + Maven) só seria necessário para confirmar o item 2.6.b ou casos não cobertos pelos testes.

## 4. Qualidade técnica (3.4)
| Critério | Avaliação |
|---|---|
| Legibilidade | Boa nas fórmulas (estão no banco, legíveis). `calcularCbsIbs` tem 400 linhas, com o mesmo mapa de ~18 variáveis repetido 6 vezes – duplicação alta |
| Reutilização | Boa entre tributos (o mesmo método calcula CBS, IBS-UF e IBS-Mun) |
| Complexidade | Concentrada em `CalculoCbsIbsService.calcularCbsIbs` (switch de tipo de alíquota + 6 avaliações) |
| Desempenho | Cache de consultas e de expressões JEXL; paralelismo por tributo; adequado para documento a documento |
| Segurança | Sandbox JEXL vazia e estrita (bom); banco somente leitura |
| Testes | 157 classes; integração com o banco real; snapshots JSON; cobertura medida por JaCoCo (não rodado) |
| Consistência de dados | Restrições `CHECK` de vigência, chaves estrangeiras e versão do banco registrada a cada migração |
| Evolução | Ótima para mudanças de alíquota e enquadramento (migração SQL); fraca nos pontos com regra fixa no código (2.6.e, f) |

## 5. O que isso significa para o nosso simulador (prévia da Etapa 3)
1. **Enquadramento:** `NCM_APLICAVEL` + `ANEXO` + `PERCENTUAL_REDUCAO` são a fonte oficial para conferir o nosso `regras_anexos_ncm.csv`
   NCM a NCM, com a lógica de prefixo e exceções. Já apareceu um caso concreto (água sanitária).
2. **Alíquotas 2027–2033:** a calculadora não ajuda; o nosso cronograma continua sendo a referência.
3. **Imposto Seletivo:** a lista oficial de NCMs por ano (bebidas açucaradas 2202, cervejas 2203, vinhos 2204, destilados 2208, fumo
   2401–2404, minerais 2601/2709/2711, veículos 8703, aeronaves 8802, embarcações 8903) serve para conferir o nosso `imposto_seletivo.csv`;
   as alíquotas não.
4. **Regra no dado com vigência** e **observabilidade por item** são ideias de arquitetura aproveitáveis (a confirmar na Etapa 4).
5. **Gabarito de testes:** os 96 JSON oficiais podem virar testes automáticos do nosso cálculo por item.
