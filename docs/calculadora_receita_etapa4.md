# Calculadora da Receita x Simulador BMS – Etapa 4: plano de evolução

**Data:** 18/11/2026 · Base: Etapas 1 a 3 (`docs/calculadora_receita_etapa1.md` … `etapa3.md`) · **Nada foi implementado ainda.**
Diretriz respeitada: o simulador continua em Python (PySide6 + pandas/NumPy + SQLite). Nenhuma dependência nova é necessária; o Java
da Receita é só fonte de dados e de regras.

Categorias: **Aproveitar** (trazer da referência) · **Melhorar** (já temos, aprimorar) · **Acrescentar** (não temos).
Prioridade: **Alta** (corrige resultado ou evita erro) · **Média** (confiabilidade e rastreabilidade) · **Baixa** (refinamento).

---

## Resumo

| # | Melhoria | Categoria | Prioridade | Esforço | Efeito no Cliente |
|---|---|---|---|---|---|
| 1 | Corrigir as 12 revisões manuais sem previsão legal | Melhorar | **Alta** | baixo | R$ 1,7 mi de receita deixa de ter redução indevida (uísque, mortadela, protetor solar…) |
| 2 | Crítica da revisão manual contra a tabela oficial (REG-011) | Aproveitar | **Alta** | baixo | evita novos casos como o do uísque |
| 3 | Tabela oficial de enquadramento importada do repositório da Receita | Aproveitar | **Alta** | médio | base oficial e atualizável; hoje 192 de 193 regras já coincidem |
| 4 | Alerta de NCM provavelmente incorreta (água sanitária 2828.90.11, ovos 0407.11) | Acrescentar | Média | baixo | itens a confirmar com o cliente, sem mudar o cálculo |
| 5 | Aba "Enquadramento x LC 214" no Excel do módulo 1 | Acrescentar | Média | médio | o cliente valida o enquadramento item a item com o texto da lei |
| 6 | Versão da tabela oficial registrada em cada processamento | Aproveitar | Média | baixo | rastreabilidade do resultado |
| 7 | Casos oficiais de teste como gabarito | Aproveitar | Média | médio | garante que alíquota efetiva e reduções seguem a regra oficial |
| 8 | Ajustes pontuais: IS em veículos comerciais (8704), vinhos 2204.21, exclusão 0802 | Melhorar | Baixa | baixo | nenhum no Cliente |
| 9 | Documentar a premissa de manutenção do crédito (cesta básica) | Melhorar | Baixa | baixo | confirma a premissa atual do módulo 2 |

**Não recomendo implementar:** API REST, geração/validação de XML de DF-e, cálculo nota a nota com `BigDecimal`, monofasia de combustíveis,
compras governamentais, fórmulas em JEXL. Estão fora do objetivo do simulador (impacto econômico) ou já têm equivalente adequado.

---

## 1. Corrigir as 12 revisões manuais sem previsão legal — Melhorar · Alta
- **Oportunidade:** a calculadora rejeita cClassTrib incompatível com a NCM; 12 itens do Cliente foram aprovados manualmente em 29/10 com
  redução que a lei não prevê (Etapa 3, item 2.4).
- **Original:** `NcmAplicavelService.validarNcmAplicavel` → erro REG-011.
- **Atual:** `beneficios.processar_beneficios` aplica a revisão (`ler_revisoes`) sem crítica; a revisão vale nos próximos processamentos.
- **Adaptação:** trocar a revisão dos 12 itens no projeto do Cliente para o cClassTrib oficial (ou padrão): uísque, mortadela, apresuntado,
  sequilho, protetor solar, fermento, shoyu, kit cebola/alho → padrão; sabonete Nivea → 200035 (60%); esmalte e bobina → padrão;
  frango 200014 → 200003 (mesma redução; só o código).
- **Benefício:** resultado correto; o lucro bruto de 2027 em diante cai um pouco (redução indevida em R$ 1,7 mi de receita).
- **Impacto:** só dados do projeto (`dados.db`, tabela de revisões); exige reprocessar o módulo 1.
- **Validação:** depois de reprocessar, o script da Etapa 3 deve mostrar 0 itens em "reduzimos sem previsão oficial".
- **Decisão sua:** as revisões foram feitas por você; só altero com a sua aprovação.

## 2. Crítica da revisão manual — Aproveitar · Alta
- **Original:** tabela-verdade de `NcmAplicavelService` (vínculo genérico por prefixo + exceções + vigência).
- **Atual:** a janela `RevisaoItem` (`painel_qt.py`) oferece todos os cClassTrib, sem conferir a NCM.
- **Adaptação:** função Python `ncm_admite(ncm, cclasstrib, data)` sobre a tabela oficial (item 3), com prefixo e exceções. Na revisão,
  o painel mostra **"⚠ A NCM 2208.30.20 não consta do Anexo deste cClassTrib (LC 214)"** e pede confirmação (sem bloquear, porque a NCM
  do cliente pode estar errada). No processamento, as revisões incompatíveis vão para as pendências e para o Excel.
- **Benefício:** evita erro humano na revisão em massa.
- **Impacto:** `beneficios.py`, `painel_qt.py` (RevisaoItem e lista de benefícios), `pendencias.py`.
- **Validação:** teste pytest com o uísque (2208.30.20 + 200014 → alerta) e o sabonete (3401.11.90 + 200035 → ok; + 200003 → alerta).

## 3. Tabela oficial de enquadramento importada do repositório — Aproveitar · Alta
- **Original:** `NCM_APLICAVEL`, `EXCECAO_NCM_APLICAVEL`, `PERCENTUAL_REDUCAO`, `ANEXO`, `CLASSIFICACAO_TRIBUTARIA`, versionadas por Flyway.
- **Atual:** `config/regras_anexos_ncm.csv` (193 regras) mantido à mão, com regex de descrição; reduções em `config/grupos_cclasstrib.csv`.
- **Adaptação (sem Java):**
  1. `scripts/atualizar_tabela_oficial.py`: lê os SQL do clone local da Receita (já feito na Etapa 2 com sucesso) e grava
     `config/oficial/enquadramento_oficial.csv` (NCM-prefixo, cClassTrib, redução CBS/IBS, anexo, item, texto, vigência), `excecoes_oficiais.csv`
     e `versao_oficial.txt` (ex.: "V0059 · commit 150cccb · 22/10/2026").
  2. O nosso CSV continua sendo o que decide (porque precisamos do regex de descrição para "pão francês", "sem sal" etc.), mas passa a ser
     **conferido** contra o oficial em cada processamento: regra sem vínculo oficial ou redução diferente → aviso.
  3. Atualizar = `git pull` no clone + rodar o script; o diff mostra o que a Receita mudou.
- **Benefício:** fonte oficial e rastreável; avisa quando a Receita mudar o anexo.
- **Impacto:** script novo, `config.py` (leitura opcional da tabela oficial), `beneficios.py` (conferência). Não muda nenhum resultado por si só.
- **Validação:** o relatório de conferência deve repetir a Etapa 3 (152 iguais, 22+10 exclusões, 8 mais restritas, 1 divergência).

## 4. Alerta de NCM provavelmente incorreta — Acrescentar · Média
- **Oportunidade:** a Etapa 2 mostrou que a água sanitária com redução é a NCM 3808.94.19; o Cliente usa 2828.90.11 (R$ 30,8 mi). Ovos de
  consumo vêm como 0407.11.00 (ovos fertilizados). O cálculo segue a NCM informada, mas o cliente pode estar com a NCM errada **e** perdendo
  uma redução legítima.
- **Adaptação:** tabela pequena `config/ncm_suspeitas.csv` (descrição regex → NCM esperada → motivo), mostrada como pendência e no Excel.
- **Benefício:** ponto de valor para o cliente (revisão do cadastro fiscal), sem alterar a premissa do cálculo.
- **Validação:** água sanitária e ovos aparecem na lista de pendências do Cliente.

## 5. Aba "Enquadramento x LC 214" no Excel do módulo 1 — Acrescentar · Média
- **Adaptação:** por item: NCM, descrição, receita, nosso cClassTrib e redução, cClassTribs oficiais possíveis para a NCM, texto do item do
  anexo, situação (igual / condicionado à descrição / sem previsão / sem NCM). Reaproveita o script da Etapa 3.
- **Benefício:** transparência para o cliente validar; responde à pergunta "por que este item tem (ou não) redução?".
- **Impacto:** `relatorio.py` (nova aba). Sem efeito nos números.

## 6. Versão da tabela oficial em cada processamento — Aproveitar · Média
- **Original:** `VERSAO_BASE_DADO` registra cada migração.
- **Adaptação:** gravar `versao_oficial` e a data em `base_info` do `simulador.db` e no rodapé das premissas do Excel e do PowerPoint.

## 7. Casos oficiais de teste como gabarito — Aproveitar · Média
- **Original:** 96 JSON em `src/test/.../calculoscorretos` (entrada + resposta).
- **Adaptação:** `tests/test_gabarito_receita.py` lê os casos de CBS/IBS de mercadorias (NCM), aplica a nossa regra de alíquota efetiva
  (`aliquota × (1 − redução do nosso grupos_cclasstrib.csv)`) e compara com `pAliqEfet` e `vCBS/vIBS` oficiais (tolerância de R$ 0,01).
  Casos de serviços, compras governamentais e monofasia ficam fora.
- **Benefício:** detecta divergência de redução por cClassTrib quando a Receita mudar a tabela.

## 8. Ajustes pontuais — Melhorar · Baixa
- Imposto Seletivo: `Veículos comerciais leves` (8704) não está na lista oficial → remover ou marcar como hipótese; conferir 2204.21.00.
- Exclusão `0802` (frutas de casca rija) no nosso CSV sem exceção oficial → conferir o Anexo VII item 14.

## 9. Premissa de manutenção do crédito — Melhorar · Baixa
- **Achado:** o banco oficial marca 200003 (cesta básica, redução de 100%) e 200014 (hortícolas) com crédito da operação antecedente
  **"Manutenção"**. Isso confirma a premissa do módulo 2 de manter o crédito integral das despesas mesmo com metade das vendas a alíquota zero.
- **Adaptação:** citar na premissa do módulo 2 (texto do Excel e da apresentação) com a referência ao indicador oficial.

---

## Ordem sugerida
1. **Fase 1 (alta):** itens 1, 2 e 3 – corrigir o que está errado e impedir que volte a acontecer.
2. **Fase 2 (média):** itens 4, 5 e 6 – transparência para o cliente e rastreabilidade.
3. **Fase 3:** itens 7, 8 e 9.

Em paralelo continua pendente a sua decisão sobre os blocos da revisão de métricas (ICMS-ST e monofásico no custo, escala da apuração,
recuperação fiscal, depreciação). A água sanitária **sai** daquela lista: a NCM 2828.90.11 não tem redução.

---

## Execução (18/11/2026)
| # | Situação | Commit |
|---|---|---|
| 1 | Resolvido de forma estrutural: as 12 "revisões erradas" eram revisões certas de outro produto com o mesmo código (jan–mar sem dígito verificador). Enquadramento passou a ser por código + NCM da venda (`beneficios_ncm`); revisão vale para a NCM revisada | `1bab1a2`, `491fbea` |
| 2 | Crítica REG-011 na revisão, na aprovação em lote, no processamento e nas pendências | `fecb2fe` |
| 3 | `scripts/atualizar_tabela_oficial.py` → `config/oficial` (V0059) | `fecb2fe` |
| 4 | `config/ncm_suspeitas.csv` + aba "NCM a confirmar": 113 itens, R$ 40,6 mi no Cliente (água sanitária R$ 30,1 mi) | `1c92537` |
| 5 | Aba "Enquadramento x LC 214" no Excel do módulo 1 | `1c92537` |
| 6 | Versão da tabela oficial no `base_info`, nas premissas do Excel e da apresentação | `1c92537` |
| 7 | 17 casos oficiais em `tests/dados_receita` + `oficial.calcular_item`; reduções do simulador = oficiais | `1c92537` |
| 8 | Sem alteração: 0802 já segue o texto do Anexo VII ("ressalvadas as frutas de casca rija não regionais"); IS de 8704 e 2204.21.00 vêm da MP 1.399/2026, posterior à base da calculadora | — |
| 9 | Premissa de manutenção do crédito citada no Excel e na apresentação do módulo 2 | `1c92537` |
