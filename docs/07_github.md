# 07 – GitHub

O repositório Git local fica nesta pasta. Para publicá-lo no GitHub é preciso o login da sua conta.

## Opção A – pelo VS Code (mais simples)
1. Abra a pasta no VS Code.
2. Vá em **Controle do Código-Fonte** (Ctrl+Shift+G).
3. Clique em **Publish Branch** (ou **Publicar no GitHub**).
4. Faça login no GitHub quando o navegador abrir.
5. Escolha a visibilidade do repositório (ver "Repositório público" abaixo).

## Opção B – pelo terminal
1. Crie o repositório **vazio** em https://github.com/new, por exemplo `simulador-reforma-tributaria`, sem README.
2. No terminal da pasta do projeto, rode:
   ```bash
   git remote add origin https://github.com/<usuario-ou-org>/simulador-reforma-tributaria.git
   ```
   ```bash
   git push -u origin main
   ```

## Regra de ouro: dados de cliente nunca vão para o Git

O repositório guarda **só código, tabelas de parâmetros genéricas, documentação e dados fictícios de teste**. Nada que identifique um
cliente – nome, CNPJ, lojas, contas contábeis, locadores, valores do estudo, planilhas, bancos ou apresentações – pode ser versionado.

O `.gitignore` já deixa de fora:

| O que | Onde / padrão |
|---|---|
| Projetos do painel (planilhas importadas, bancos, resumo, **config do cliente** e notas do estudo) | `Projetos do painel/` |
| Entradas e saídas da linha de comando e da interface web | `data/entrada/`, `data/saida/`, `data/exemplo/` |
| Bancos SQLite | `data/*.db`, `data/*.db-*` (os bancos dos projetos ficam dentro de `Projetos do painel/`) |
| Planilhas e CSV | `*.xlsx`, `*.xls`, `*.xlsm`, `*.csv` – exceto `config/**/*.csv`, `tests/fixtures/**/*.csv` e `modelos/*.xlsx` |
| Entregáveis do cliente (apresentações e PDFs) | `*.pptx`, `*.pdf`, pastas `Simula*Reforma Tribut*ria*/` |
| Preferências locais das janelas | `painel_qt.json`, `painel_reforma.json` |
| Scripts e referências do estudo original | pasta `legado_<cliente>/` e `docs/99_referencia_estudo_<cliente>.md` (nomes exatos no `.gitignore`) |

Antes de cada commit:
- confira com `git status` que não entrou nenhuma planilha, banco, apresentação ou nota de cliente;
- procure nomes e números do cliente no que vai entrar, por exemplo `git diff --cached | grep -i "<nome do cliente>"` e um CNPJ
  (`[0-9]{2}\.[0-9]{3}\.[0-9]{3}/[0-9]{4}-[0-9]{2}`);
- notas de trabalho de um estudo (prompts de ajuste, revisões com valores, conferências) vão para
  `Projetos do painel/<id>/notas/`, não para `docs/`. Em `docs/` só fica metodologia genérica.

## Configuração por projeto (cliente)

As tabelas de parâmetros têm duas camadas:

- **Global** – `config/<arquivo>.csv`, versionada. Vale para todos os clientes e deve ficar **genérica**: regras da lei, cronograma,
  alíquotas de referência, tratamentos-padrão. Nada de contas contábeis, locadores, rubricas, percentuais ou premissas de um cliente.
- **Do projeto** – `Projetos do painel/<id>/config/<arquivo>.csv`. Quando existe, **substitui** o arquivo global com o mesmo nome, só
  naquele projeto (`Configuracao.arquivo()` em `src/simulador/config.py`). Como está dentro de `Projetos do painel/`, **nunca é versionada**.
  No `parametros_gerais.csv` do projeto basta listar as chaves que mudam.

Na aba **Parâmetros** do painel, a coluna "Em uso" mostra *Global* ou *Deste cliente*. O botão **Personalizar p/ cliente** copia a
tabela global para a config do projeto; tabelas que só existem por cliente (por exemplo `dre_linhas_extras`, `dre_contas_extras`,
`dre_sem_credito`, `locacao_classes`, `locacao_partes_relacionadas`, `observacoes_rubricas`, `producao_interna`) são criadas com
**Criar para este cliente**, só com o cabeçalho. Essas tabelas não devem existir em `config/`.

## Repositório público

Antes de tornar o repositório público (ou de dar acesso a terceiros):
1. Confira que nenhum arquivo versionado tem dado de cliente (`git ls-files` e a busca acima).
2. **Confira o histórico**: arquivo apagado ou movido continua nos commits antigos. Se algum dado de cliente já foi commitado
   (planilha, apresentação, CSV de config com dados reais, nota de estudo), é preciso reescrever o histórico antes de publicar
   (por exemplo com `git filter-repo --path <arquivo> --invert-paths`) ou publicar a partir de um repositório novo, só com o estado atual.
3. A metodologia fica exposta; decida isso com a BMS antes de publicar.

## Fluxo sugerido
- `main`: versão estável.
- Uma *branch* por melhoria, por exemplo `feature/regras-por-descricao`, com *pull request* para revisão.
- Rode `python -m pytest -q` antes de cada commit.
