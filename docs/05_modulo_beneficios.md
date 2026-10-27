# 05 – Módulo de validação de benefícios (Anexos da LC 214/2025)

**Objetivo:** antes de simular, conferir se o enquadramento de cada item está sustentado e medir, em R$ de faturamento, o que está em jogo. São três perguntas:
- Há alíquota zero (isenção) ou redução de 60% mal aplicada?
- Há benefício que deixou de ser aproveitado?
- Há inconsistência no cadastro?

## Tabelas usadas

| Arquivo | Conteúdo |
|---|---|
| `config/grupos_cclasstrib.csv` | cClassTrib → grupo, % de redução, anexo e artigo |
| `config/regras_anexos_ncm.csv` | NCM (8 dígitos) → cClassTrib previsto, com colunas `conflito`, `fonte` e `observacao` |

A **base inicial** da tabela de regras tem 248 NCMs, extraídos da revisão de SKUs e da análise de NCM do projeto Cliente. Antes de usar como regra geral para outros clientes, ela deve ser **conferida e completada com o texto dos Anexos** I, IV, VII, VIII, IX e XV da LC 214/2025. Para acrescentar ou corrigir, edite o CSV no Excel, mantendo o separador `;`.

## Situações

| Situação | Regra | Leitura |
|---|---|---|
| `OK_PADRAO` | Item no padrão e NCM fora da tabela de regras | — |
| `OK_BENEFICIO` | cClassTrib de benefício igual ao previsto para a NCM | Benefício confirmado |
| `BENEFICIO_NAO_APROVEITADO` | Item no padrão (000001), mas a NCM tem previsão de benefício | **Oportunidade**: revisar o cadastro |
| `BENEFICIO_SEM_LASTRO` | Item com benefício, mas a NCM não está na tabela | **Risco**: confirmar no texto do anexo |
| `DIVERGENCIA_CCLASSTRIB` | Benefício diferente do previsto (ex.: 60% × zero) | **Risco**: revisar |
| `REDUCAO_INCOERENTE` | % de redução do cadastro ≠ % do cClassTrib (ex.: 200034 com "Não aplicável") | Inconsistência cadastral |
| `CCLASSTRIB_DESCONHECIDO` | cClassTrib fora da tabela de grupos | Inconsistência |
| `NCM_INVALIDA` | NCM vazia ou sem 8 dígitos | Inconsistência |
| `NCM_COM_CONFLITO` | A própria tabela de regras tem mais de um enquadramento para a NCM | Analisar pela descrição (o anexo pode trazer condições ou "ex") |
| `SEM_CADASTRO` | Item vendido que não está no cadastro | Pendência: simulado no padrão |

## Política do cClassTrib final (usado no Passo 3)

| Política | Regra |
|---|---|
| `cadastro` (padrão) | Usa o cClassTrib do cadastro do cliente. Reproduz o estudo Cliente |
| `regra` | Usa o da tabela de regras quando houver; senão, o do cadastro |
| `cadastro_validado` | Usa o do cadastro, mas leva para o padrão os itens `BENEFICIO_SEM_LASTRO`, `CCLASSTRIB_DESCONHECIDO` e `SEM_CADASTRO` (visão conservadora) |

Para medir o efeito das divergências na margem, rode o Passo 3 com políticas diferentes e compare.

## Próximas evoluções sugeridas

- Regras por **prefixo de NCM** e por **descrição** (condições e "ex" dos anexos). Exemplo: "exceto temperados".
- Importar a tabela oficial de cClassTrib (CST/cClassTrib do IBS/CBS) da RFB/CGIBS.
- Trilha de auditoria da decisão por item (quem alterou, quando, base legal).
