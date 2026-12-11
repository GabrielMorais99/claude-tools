# claude-tools

[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

Ferramentas que uso com o Claude Code no Windows.

## cli-anything-excel

CLI que controla o Microsoft Excel de verdade (COM, pywin32), feito no padrão do [CLI-Anything](https://github.com/HKUDS/CLI-Anything). Cria pastas de trabalho, lê e escreve células e fórmulas calculadas pelo próprio Excel, formata, monta tabelas e gráficos e exporta PDF, CSV e XLS. Toda saída sai em JSON com `--json`, cada gravação guarda a versão anterior (`history undo`) e `--dry-run` testa a mudança sem gravar.

Requer Windows, Excel desktop e Python 3.10+.

```powershell
cd cli-anything-excel
pip install .
cli-anything-excel --json backend status
```

A skill para o Claude Code está em `cli_anything/excel/skills/SKILL.md`. Para usar, copie para `~/.claude/skills/cli-anything-excel/SKILL.md`. O plano e o resultado dos testes (108 casos, 28 deles com o Excel real) estão em `cli_anything/excel/tests/TEST.md`.

## hooks

Dois hooks em Node, sem dependências.

- `guard-shell.js` (PreToolUse, Bash e PowerShell): nega commit e PR com autoria do Claude, inclusive em `--author` e em arquivo de mensagem. Pede confirmação antes de comando de banco que pode escrever: INSERT, UPDATE, DELETE, DDL, EXEC, `SELECT INTO`, `COPY FROM`, `bcp in`, escrita no Mongo, `mongoimport`, `dotnet ef database update` e script `.sql` ou `.js` que ele não consegue ler.
- `style-guard.js` (PostToolUse, Edit e Write): no repositório indicado em `STYLE_GUARD_REPO`, avisa quando a edição acrescenta `style=` inline, estilo aplicado por script ou `!important`. Layout de e-mail, ilhas React Flow e projetos de teste ficam de fora. Sem a variável, não faz nada.

Os dois deixam passar se der qualquer erro interno, para não travar a sessão.

Instalação: copie os dois arquivos para `~/.claude/hooks/` e junte o conteúdo de `hooks/settings.example.json` ao seu `~/.claude/settings.json` (ajuste o caminho e o `STYLE_GUARD_REPO`).

Testes:

```powershell
node hooks/tests/hooktests.js
```

## mcp/mongodb

Lançador do [MongoDB MCP](https://github.com/mongodb-js/mongodb-mcp-server) 3.4.0 em modo só leitura. As conexões ficam no cofre de credenciais do Windows ("Credenciais da Web", recurso `mongodb-mcp`) e chegam só ao processo do servidor. A URI não vai para arquivo, para a linha de comando nem para o chat. O lançador também mascara qualquer `mongodb://` que apareça no stderr.

O servidor roda com `--readOnly`, `--disableServerSideJs` e telemetria desligada. Atlas, Atlas Local, o assistente, `export` e `connect` ficam desligados. Sem conexão válida no cofre, o lançador não sobe.

```powershell
npm install --prefix "$HOME\.claude\mcp\mongodb-mcp-server" mongodb-mcp-server@3.4.0
copy mcp\* "$HOME\.claude\mcp\"
claude mcp add --scope user mongodb -- node "C:/Users/<usuario>/.claude/mcp/mongodb-mcp.js"
& "$HOME\.claude\mcp\mongodb-mcp-conexao.ps1" -Nome dev
```

O script pede a URI sem mostrar na tela. Também tem `-Listar`, que mostra só os nomes, e `-Remover <nome>`.

Trava do lançador: só a conexão e o banco de `MONGODB_MCP_LIVRE` (padrão `dev/MDbUnifierDev`) ficam livres. No resto valem `list-*`, `db-stats`, `collection-schema` (nomes e tipos), `explain` com `queryPlanner`, `count` com filtro simples e `aggregate` no formato `[$match]` + `$group`/`$count` + `[$sort/$limit/$skip/$match]`. Filtros, `_id` do `$group`, `$sum` e `$avg` só podem usar campos listados em `MONGODB_MCP_CAMPOS` (vazio por padrão, então só a contagem total passa). `$in` aceita até 50 valores. Só valem `{$sum: 1}`, `{$count: {}}`, `$sum` e `$avg`. O texto de erro dessas chamadas é trocado por uma mensagem genérica, porque erro do Mongo pode citar valores.

A lista de campos pode ficar em `mcp/mongodb-mcp-campos.txt` (um por linha), copiado para a pasta do lançador. A lista deste repositório tem 348 campos sem PII: 283 do schema do DEV e 65 que só existem em HML ou PRD, conferidos em 06/12/2026.

Nessas agregações, o lançador confere cada linha da resposta contra o formato que o `$group` pedido produz: só o `_id` e as saídas pedidas, `_id` com valor simples ou só com as chaves agrupadas, e contagem, soma e média só como número. Linha fora disso recusa a resposta inteira, e o texto devolvido é refeito a partir das linhas conferidas.

Testes, em `mcp/testes`:

```powershell
node mcp\testes\trava-unit.js
node mcp\testes\id-linha-grande.js
node mcp\testes\barreira\teste-barreira.js
node mcp\testes\ponta-a-ponta.js
node mcp\testes\uso-real.js
```

Os três primeiros não usam banco nem credencial. O da barreira copia o lançador para uma pasta temporária, troca a leitura do cofre por URIs falsas e põe um servidor falso no lugar do MongoDB MCP. Os dois últimos usam o lançador instalado em `~/.claude/mcp` e as conexões reais do cofre, só com coleção inexistente ou contagem agrupada, e não mostram senha nem documento. `MONGODB_MCP_LAUNCHER` aponta qualquer um deles para outro arquivo do lançador.
