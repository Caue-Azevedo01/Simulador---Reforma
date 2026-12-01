# 05 – Módulo de validação de benefícios (Anexos da LC 214/2025)

> **Enquadramento feito pelo sistema.** O cadastro dos produtos sai da própria planilha de **Saídas**: para cada item, a descrição e a NCM mais
> vendidas. O sistema define o cClassTrib pela tabela de regras por NCM (`config/regras_anexos_ncm.csv`), buscando pelo prefixo mais longo
> (regras de 2 a 8 dígitos, então uma regra de posição como `0201` vale para todas as NCMs dela; uma regra de 8 dígitos tem prioridade).
> NCM sem regra fica na alíquota padrão (000001). A planilha de **Cadastro é opcional**: se o cliente informar o cClassTrib, o sistema
> compara o informado com o seu enquadramento e aponta oportunidades, riscos e divergências.

**Objetivo:** antes de simular, conferir se o enquadramento de cada item está sustentado e medir, em R$ de faturamento, o que está em jogo. São três perguntas:
- Há alíquota zero (isenção) ou redução de 60% mal aplicada?
- Há benefício que deixou de ser aproveitado?
- Há inconsistência no cadastro?

## Tabelas usadas

| Arquivo | Conteúdo |
|---|---|
| `config/grupos_cclasstrib.csv` | cClassTrib → grupo, % de redução, anexo e artigo |
| `config/regras_anexos_ncm.csv` | NCM ou prefixo de NCM (2 a 8 dígitos) → cClassTrib, com `descricao_regex`, `conflito`, `fonte` e `observacao` |
| `scripts/gerar_regras_anexos.py` | **Fonte da tabela**: transcrição item a item dos Anexos I, VII, VIII e XV da LC 214/2025 (gera o CSV) |

**Origem das regras (out/2026):** texto oficial dos Anexos da LC 214/2025, 193 regras:

| Anexo | cClassTrib | Cobertura |
|---|---|---|
| I – Cesta básica (zero) | 200003 | Itens 1 a 26, com as exceções de carnes (foie gras) e peixes (salmonídeos, atuns, bacalhau, hadoque, saithe, subprodutos) |
| VII – Alimentos (60%) | 200034 | Itens 1 a 17; caps. 07, 08, 10 e posições 12.01–12.08 como regra geral, ressalvados os Anexos I e XV |
| VIII – Higiene e limpeza (60%) | 200035 | Itens 1 a 7 |
| XV – Hortícolas, frutas e ovos (zero) | 200014 | Itens 1 a 6 (cogumelos e trufas vão para o Anexo VII) |
| IV e IX | 200030 / 200038 | Só 2 itens inequívocos (preservativo; biofertilizante). Os demais dependem de destinação/uso: informar no Cadastro |

Como a regra é lida:
- **Prefixo mais longo vence.** Assim, `07` (Anexo VII) cede para `0701` (Anexo XV), e `1101.00` (60%) cede para `1101.00.10` (farinha de trigo, zero).
- **cClassTrib `000001` numa regra = exceção expressa do anexo** ("exceto..."), por exemplo 0207.43.00 (foie gras) e 08.02 (frutas de casca rija não regionais).
- **`descricao_regex`**: condição que a NCM sozinha não resolve; a regra só vale se a descrição casar. Exemplos: pão francês em 1905.90.90, bebida láctea em 2202.99.00, fórmula infantil em 2106.90.90, polpa em 20.08, atum ou salmão em filés da 03.04. Sem casar, vale a regra seguinte ou a alíquota padrão.
- **`conflito`**: condição a conferir (ex.: "sem adição de açúcar"). O sistema aplica o benefício e marca `SISTEMA_CONDICIONAL`.

Para corrigir ou acrescentar regras, edite `scripts/gerar_regras_anexos.py` e rode `python scripts/gerar_regras_anexos.py`, ou edite o CSV direto (separador `;`).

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
| `NCM_COM_CONFLITO` | A regra da NCM tem condição a conferir (coluna `conflito`) | Analisar pela descrição |
| `SEM_CADASTRO` | Item vendido que não está no cadastro | Pendência: simulado no padrão |

## Política do cClassTrib final (usado no Passo 3)

| Política | Regra |
|---|---|
| `sistema` (padrão) | Enquadramento do sistema: cClassTrib da tabela de regras pela NCM; sem regra, alíquota padrão |
| `informado` | cClassTrib informado pelo cliente (Cadastro); item sem informação usa o enquadramento do sistema |
| `informado_validado` | Como `informado`, mas benefício sem lastro na tabela ou cClassTrib desconhecido volta à alíquota padrão |

Os nomes antigos continuam aceitos: `regra` = `sistema`, `cadastro` = `informado`, `cadastro_validado` = `informado_validado`.

Situações próprias do enquadramento automático:

| Situação | Leitura |
|---|---|
| `SISTEMA_BENEFICIO` | Sem cClassTrib informado; o sistema achou benefício para a NCM (anexo indicado na planilha) |
| `SISTEMA_PADRAO` | Sem cClassTrib informado; NCM sem regra de benefício: alíquota padrão |
| `SISTEMA_CONDICIONAL` | Sem cClassTrib informado; benefício aplicado por regra com condição a conferir (ex.: suco sem açúcar) |
| `NCM_DIVERGENTE_VENDAS` | O mesmo item foi vendido com mais de uma NCM: o sistema usa a de maior faturamento; revisar |
| `REVISADO` | O usuário revisou o item no painel: o cClassTrib escolhido prevalece sobre a política (coluna "Revisão do usuário" no Excel) |

## Revisão de itens no painel (aba Benefícios)

1. Em "Itens para revisar", dê dois cliques no item (ou use "Revisar outro item (código)…").
2. Escolha o cClassTrib (atalhos: "Confirmar o do sistema" e "Alíquota padrão") e escreva o fundamento.
3. Clique em **Atualizar análises**. Só os itens revisados são recalculados (`tarefas revisar`): o agregado é somável, então o
   motor tira a contribuição das vendas desses itens com o enquadramento anterior e soma a do novo. O custo e os demais itens não
   são refeitos. Numa base real de alguns milhões de linhas de venda, isso leva cerca de 15 s.
4. As revisões ficam na tabela `revisoes` do `dados.db`. Valem também em todo novo **Processar**, e podem ser desfeitas no mesmo
   diálogo. O teste `test_revisao_itens` confere que a atualização parcial dá o mesmo resultado que processar tudo de novo.

## Próximas evoluções sugeridas

- Regras dos Anexos IV, V, VI e IX por destinação (hoje via Cadastro).
- Importar a tabela oficial de cClassTrib (CST/cClassTrib do IBS/CBS) da RFB/CGIBS.
- Trilha de auditoria completa (quem alterou); hoje a revisão guarda data, cClassTrib anterior e fundamento.
