# Calculadora da Receita – Etapa 1: reconhecimento e compreensão do projeto

**Data:** 18/11/2026 · **Repositório:** https://github.com/ReceitaFederal/calculadora-rtc-regime-regular
**Cópia local:** `C:\Users\BMSSP-0155\Desktop\calculadora-rtc-regime-regular` · versão 1.6.1, último commit de 22/10/2026 (`150cccb`)
**Método:** leitura do README inteiro, do CHANGELOG, do ROADMAP, das ADRs, dos exemplos, da estrutura de pastas, das tabelas do banco
(scripts Flyway) e de uma primeira olhada nas classes de cálculo. Nada foi executado, compilado nem alterado.

Legenda: **[confirmado]** = visto no código, nos dados ou na documentação · **[a confirmar]** = inferência a validar na Etapa 2.

---

## 1. O que é o projeto

É a **API oficial de cálculo da CBS, do IBS e do Imposto Seletivo no regime regular** (LC 214/2025), desenvolvida pelo Serpro para a
Receita Federal. É distribuída como componente de código aberto (licença MIT) para rodar na máquina do contribuinte e ser integrada a
ERPs e emissores de nota. É o mesmo motor do simulador online da Receita. [confirmado: README, ROADMAP]

**Problema que resolve:** dar a empresas, desenvolvedores e contribuintes uma referência única e "determinística" de como calcular os
novos tributos **item a item de um documento fiscal**, já no formato dos grupos de tributação da NF-e, NFC-e, NFS-e, CT-e, BP-e e
NF3e. Também oferece as tabelas oficiais (CST, cClassTrib, NCM/NBS aplicáveis, alíquotas, fundamentação legal) para consulta e
validação. [confirmado]

**Público-alvo** (README): empresas de tecnologia, desenvolvedores e contribuintes em geral.

## 2. Funcionalidades (README + código)

| Funcionalidade | Endpoint | Controller |
|---|---|---|
| Cálculo de CBS/IBS/IS de uma operação (falha no primeiro erro) | `POST /calculadora/regime-geral` | `CalculadoraTributoController` |
| Cálculo com observabilidade (erro por item, sem parar os demais) | `POST /calculadora/observabilidade/regime-geral` | `ObservabilidadeController` |
| Descrição de códigos de erro (ex.: REG-011) | `GET /observabilidade/erros` | `ObservabilidadeController` |
| Base de cálculo unificada NF-e/NFC-e (bases RG, IS e Simples Nacional) | `POST /base-calculo/base-calculo-unificada` | `BaseCalculoController` |
| Base de cálculo unificada NFS-e | `POST /base-calculo/base-calculo-unificada-nfse` | `BaseCalculoController` / `NfseController` |
| Geração e validação do XML dos grupos de tributação (contra XSD) | `POST /xml/generate`, `/xml/validate` | `XMLController` |
| Dados abertos: CST, cClassTrib, fundamentação legal, NCM, NBS, alíquotas da União, UF e município | `GET /dados-abertos/...` | `DadosAbertosController` |
| Pedágio, versão offline, download | — | `PedagioController`, `VersaoOfflineController`, `DownloadController` |

Recursos de cálculo listados no ROADMAP: alíquota própria, de referência ou uniforme; reduções de alíquota; regime e fundamentação
legal; compatibilidade NCM/NBS × anexos da LC 214; arredondamento; compras governamentais (redutor); diferimento; desoneração;
monofasia (combustíveis); split payment simplificado; e indicadores de crédito: **manutenção ou anulação do crédito da operação
antecedente, apropriação de crédito pelo adquirente e crédito presumido**. [confirmado: ROADMAP e colunas de `CLASSIFICACAO_TRIBUTARIA`]

Desde a versão 1.5.0, o usuário pode informar **alíquotas nominais** (`aliquotasNominais`) que têm precedência sobre as do banco –
o resultado sai marcado como `calculoSimulado`. [confirmado: CHANGELOG]

## 3. Tecnologias

| Item | Tecnologia |
|---|---|
| Linguagem | Java 21 (478 classes em `src/main`, 157 em `src/test`) |
| Framework | Spring Boot 3.5.16 (web, JPA/Hibernate, validação) |
| Banco | SQLite **somente leitura** (`calculadora/db/calculadora-pro.db`, perfil `offline`), dialeto Hibernate Community |
| Versionamento do banco | Flyway (`flyway/sql/criacao` + 58 migrações em `flyway/sql/manutencao`) |
| Avaliação de fórmulas | Apache Commons **JEXL3** com sandbox (ADR001) |
| Precisão numérica | `BigDecimal` (ADR003) |
| Cache | Caffeine (ADR008) |
| Documentação da API | Springdoc/OpenAPI 2.8.9 (Swagger) |
| XML | JAXB, 129 XSD (NF-e, NFC-e, NFS-e, CT-e, BP-e, NF3e) |
| Testes | JUnit, a maioria integração com o banco gerado; JaCoCo para cobertura; snapshots em JSON (96 arquivos) |
| Build | Maven Wrapper (`mvnw`), baixa dependências da internet na 1ª execução |

## 4. Arquitetura e organização

Pacote base `br.gov.serpro.rtc`, em camadas clássicas Spring [confirmado: estrutura de pastas]:

```
api/            controllers REST, modelos de entrada (input) e saída (output), XML, tratamento de exceções (exceptionhandler), OpenAPI
config/         cache, banco, segurança, retry, serialização, XML
core/util       utilitários
domain/
  model/        entidades JPA (≈40 tabelas), DTOs, enums, conversores
  repository/   acesso ao banco
  service/
    calculotributo/   ← NÚCLEO DO CÁLCULO
       CalculoTributoService.java          (586 linhas) orquestra a operação e os itens
       CalculoCbsIbsService.java           (686 linhas) CBS e IBS (alíquota, redução, diferimento, desoneração, monofasia, compra gov.)
       CalculoImpostoSeletivoService.java  (218 linhas) IS ad valorem e ad rem
       AvaliadorExpressaoAritmetica.java   (155 linhas) avalia as fórmulas JEXL guardadas no banco
    basecalculo/   base de cálculo unificada (NF-e e NFS-e)
    dadosabertos/, xml/, nfse/, pedagio/, collector/ (observabilidade), offline/
```

**Ponto de entrada:** `CalculadoraTributoApplication.java` (Spring Boot). Configuração em `src/main/resources/application-offline.yml`.

### A principal decisão de projeto: regras nos DADOS, não no código (ADR001)
As fórmulas ficam na tabela `TRATAMENTO_TRIBUTARIO`, como expressões de texto avaliadas em tempo de execução. Exemplos reais:

| Tratamento | Alíquota efetiva | Base de cálculo | Tributo |
|---|---|---|---|
| 3 · Regime Geral | `aliquota` | `baseCalculoInformada − impostoSeletivoInformado + impostoSeletivoCalculado` | `baseCalculo*aliquota` |
| 4 · Regime Diferenciado | `aliquota*(1−percentualReducao)` | idem | `baseCalculo*aliquotaEfetiva` |
| 1 · Imposto Seletivo | — | `baseCalculoInformada` | `baseCalculo*aliquotaAdValorem + quantidade*aliquotaAdRem` |
| 43 · Alíquota fixa fictícia (V0056) | `aliquota*(1−percentualReducao)*(1−pRedutorCompraGov/100)` | idem | … |

Cada **cClassTrib** (`CLASSIFICACAO_TRIBUTARIA`) aponta para um tratamento, um tipo de alíquota (padrão, uniforme setorial,
uniforme nacional, fixa, sem alíquota, ad valorem + ad rem) e indicadores de crédito. Tudo tem **vigência** (início e fim).

### Modelo de dados (tabelas principais, `B0001__sistema_tributario_completo.sql` – 2,3 MB)
- `CLASSIFICACAO_TRIBUTARIA` (cClassTrib) → `SITUACAO_TRIBUTARIA` (CST), `TRATAMENTO_CLASSIFICACAO` → `TRATAMENTO_TRIBUTARIO`
- `NCM_APLICAVEL` / `NBS_APLICAVEL` (+ exceções) → quais NCM/NBS podem usar cada cClassTrib, ligadas ao `ANEXO` da LC 214
- `PERCENTUAL_REDUCAO`, `AJUSTE`, `REDUTOR`, `REDUTOR_COMPRA_GOVERNAMENTAL`, `TRANSFERENCIA_CBS`
- `ALIQUOTA_REFERENCIA` (por tributo e ano), `ALIQUOTA_PADRAO` (UF/município: substituição, acréscimo, decréscimo)
- `ALIQUOTA_AD_VALOREM/AD_REM` (+ produto, serviço, exceções) – Imposto Seletivo
- `FUNDAMENTACAO_LEGAL`, `APROPRIACAO_CREDITO_ADQUIRENTE`, `INDICADOR_OPERACAO` (cIndOp NFS-e), `MUNICIPIO`, `UF`, `NCM`, `NBS`

## 5. Como acredito que funciona (fluxo)

1. Recebe uma **operação** (JSON): data do fato gerador, UF, município e **itens**. Cada item traz NCM ou NBS, **CST e cClassTrib
   informados pelo contribuinte**, base de cálculo, quantidade e unidade, e opcionalmente o grupo do IS e alíquotas nominais.
2. Valida a entrada: NCM vinculada ao cClassTrib (erro REG-011 no exemplo), vigências, campos obrigatórios por tipo de documento.
3. Para cada item e tributo (CBS, IBS-UF, IBS-Mun, IS): busca o tratamento do cClassTrib, a alíquota vigente na data (referência,
   uniforme, fixa ou nominal), a redução, o redutor e o ajuste; monta o mapa de variáveis; avalia as expressões (alíquota efetiva →
   base → tributo calculado → tributo devido → diferimento).
4. Devolve os grupos no leiaute do DF-e (`vBC`, `pCBS`, `gRed/pRedAliq`, `pAliqEfet`, `vCBS`, `vIBS`…), com a **memória de cálculo**
   em texto e, na observabilidade, o estado de cada item (calculado, simulado, inconsistência).

[a confirmar na Etapa 2: ordem exata, regras de arredondamento, tratamento do IS na base do IBS/CBS, monofasia e diferimento]

## 6. Regras de negócio visíveis na documentação e nos dados
- Base do IBS/CBS = base informada − IS informado + IS calculado (o IS compõe a base) [confirmado: tratamentos 3 e 4]
- Redução: alíquota efetiva = alíquota × (1 − redução); reduções de 30%, 40%, 60% e 100% por cClassTrib [confirmado: tratamento 4, exemplo]
- Alíquota padrão de UF e município pode substituir, acrescer ou decrescer a referência [confirmado: `ALIQUOTA_PADRAO`]
- Vigência por data em quase todas as tabelas [confirmado]
- Compras governamentais com redutor [confirmado: V0023 e tratamento 43]
- Crédito: manutenção ou anulação na operação antecedente, apropriação pelo adquirente, crédito presumido [confirmado: colunas]
- NFS-e: ISSQN até 2032, PIS/COFINS até 2026 na base unificada [confirmado: CHANGELOG 1.4.0]
- **Alíquotas de referência no banco:** 2026 CBS 0,9% e IBS 0,1%; 2027–2028 **CBS 8,40%**, IBS 0,05% + 0,05% [confirmado no B0001].
  O exemplo do README usa 8,8%. Migrações recentes falam em "alíquotas fictícias" e "não definidas em lei" (V0015, V0056). [a confirmar:
  valor vigente depois de todas as migrações; parece ser placeholder até a resolução do Senado – no nosso simulador usamos 11,2%]

## 7. Diferença conceitual importante em relação ao nosso simulador
A calculadora **não escolhe o cClassTrib**: ela recebe o cClassTrib informado e **valida** se a NCM pode usá-lo (`NCM_APLICAVEL`).
O nosso simulador faz o caminho inverso: **infere** o cClassTrib e a redução a partir da NCM e da descrição (`regras_anexos_ncm.csv`).
A tabela oficial `NCM_APLICAVEL` (ligada ao anexo da LC 214) é, portanto, a referência natural para validar e corrigir o nosso
enquadramento (ex.: água sanitária, detergentes, itens divididos por descrição). [inferência a validar na Etapa 3]

A calculadora também calcula **uma operação de cada vez** (documento fiscal), sem projeção anual, margem, custo, DRE ou transição
ICMS→IBS ano a ano – é um motor de apuração por documento, não um simulador de impacto.

## 8. Pontos para investigar a fundo na Etapa 2
1. `CalculoCbsIbsService.calcularCbsIbs` e `CalculoTributoService`: fluxo real, ordem das etapas, arredondamento (`BigDecimal`, escala).
2. Conteúdo final das tabelas depois das 58 migrações: alíquotas de referência por ano, reduções por cClassTrib, `NCM_APLICAVEL`.
   Isso exige gerar o banco (Flyway) ou aplicar os SQL num SQLite local – **dá para fazer em Python sem Java**, lendo os scripts.
3. Monofasia (combustíveis), diferimento, desoneração, redutor de compras governamentais, crédito presumido.
4. Imposto Seletivo: ad valorem + ad rem, base, exceções por produto (comparar com nosso `imposto_seletivo.csv`).
5. Validações e erros (`exceptionhandler`, códigos REG-xxx) e a observabilidade.
6. Testes: os 96 snapshots JSON em `calculoscorretos` são casos de cálculo oficiais – podem virar casos de teste do nosso motor.
7. Base de cálculo unificada (o que entra e o que sai da base: descontos, frete, IS, tributos por dentro na transição).

## 9. O que ainda não dá para confirmar só pela documentação
- Os valores vigentes das alíquotas de referência (8,40% x 8,8% x 11,3% do TCU) e se são placeholders.
- Se a redução de cada cClassTrib bate com a que usamos (60%, zero, 30% etc.) e quais NCM estão em cada um.
- Como a calculadora trata os anos de transição 2029–2032 (proporção IBS e se há algo de ICMS – provavelmente não, por ser só CBS/IBS/IS).
- O comportamento real em erros e casos limite (só executando ou lendo os testes).
- A cobertura real dos testes (o relatório JaCoCo só existe após rodar os testes, o que exige Java 21).

## 10. Como pretendo conduzir a Etapa 2 (para aprovação)
- Leitura do código das classes de cálculo e dos testes de `calculoscorretos`, com referências a arquivo e método.
- Carregar os scripts SQL num SQLite local **com Python** (sem instalar Java) para ver as tabelas finais. Isso não executa código
  da Receita, só lê os dados.
- Executar a aplicação Java (Java 21 + Maven) só se você autorizar e se for necessário para confirmar algum comportamento.
