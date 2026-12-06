# claude-tools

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
