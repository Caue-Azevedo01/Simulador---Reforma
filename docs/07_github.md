# 07 – GitHub

O repositório **Git local já está criado** nesta pasta, com o primeiro commit. Falta publicá-lo no GitHub, o que exige o login da sua conta.

## Opção A – pelo VS Code (mais simples)
1. Abra a pasta no VS Code.
2. Vá em **Controle do Código-Fonte** (Ctrl+Shift+G).
3. Clique em **Publish Branch** (ou **Publicar no GitHub**).
4. Faça login no GitHub quando o navegador abrir.
5. Escolha **Private repository**.

## Opção B – pelo terminal
1. Crie o repositório **vazio e privado** em https://github.com/new, por exemplo `simulador-reforma-tributaria`, sem README.
2. No terminal da pasta do projeto, rode:
   ```bash
   git remote add origin https://github.com/<usuario-ou-org>/simulador-reforma-tributaria.git
   ```
   ```bash
   git push -u origin main
   ```

## Cuidados
- **O repositório deve ser privado.** Ele contém a metodologia da BMS.
- Dados de clientes **nunca** vão para o Git. O `.gitignore` já exclui:
  - as pastas `data/entrada`, `data/saida` e `data/exemplo`;
  - os bancos `*.db`;
  - planilhas e CSV, exceto as tabelas de `config/`;
  - a pasta `legado_Cliente/`.
- Antes de cada commit, confira com `git status` que não entrou nenhuma planilha de cliente.

## Fluxo sugerido
- `main`: versão estável.
- Uma *branch* por melhoria, por exemplo `feature/regras-por-descricao`, com *pull request* para revisão.
- Rode `python -m pytest -q` antes de cada commit.
