---
name: >-
  cli-anything-excel
description: >-
  Drive the real Microsoft Excel (Windows, COM) from the command line: create
  workbooks, read and write cells and formulas calculated by Excel, manage
  sheets, format, build tables and charts, and export PDF/CSV/XLS. Use when a
  task needs to read or change an .xlsx/.xlsm/.xlsb/.xls file with Excel's own
  engine.
---

# cli-anything-excel

Stateful CLI over Microsoft Excel. Every command runs inside a private, hidden
Excel instance (it never attaches to an Excel window the user has open). The
workbook file is the state: one-shot commands save it automatically at the end.

## Installation

```bash
pip install cli-anything-excel
```

**Prerequisites:** Windows, Microsoft Excel desktop (Microsoft 365 / Office), Python 3.10+.
Check with `cli-anything-excel --json backend status`.

## Rules for agents

- Always pass `--json` and `-w <workbook>`; parse stdout as JSON.
- Exactly one JSON document is printed per call. Errors print `{"error": "...", "type": "..."}`
  and exit 1 (2 for usage errors). Types: `invalid_argument`, `file_not_found`, `file_exists`,
  `workbook_locked`, `history_error`, `dry_run_unsupported`, `excel_error`, `save_failed`,
  `usage_error`, `permission_denied`, `runtime_error`, `internal_error`.
- Inspect before changing: `workbook info`, `sheet list`, `range used`, `range get`.
- Mutations save automatically; the result is printed only after the save succeeded.
- `--dry-run` applies a mutation to a read-only copy in memory and prints the result; the file and
  history are untouched. Commands that write files by themselves (`workbook new`, `workbook save`,
  `export ...`, `history undo`) refuse `--dry-run` with `dry_run_unsupported`.
- Each save keeps the previous on-disk version (last 20). `history undo` restores it; it refuses if
  the file is open elsewhere (`workbook_locked`) or was changed outside this CLI (`history_error`,
  override with `--force`).
- `range write`/`append` store strings starting with `=` as text unless you pass `--formulas`.
- `range find` matches `* ? ~` literally unless you pass `--wildcards`.
- If the file is open in the user's Excel, writes fail with a "locked" error: ask the user to close it.
- Formulas in `range set` use English names and `,` separators (`=SUM(A1:A3)`, `=ROUND(A1,2)`).
  For localized formulas use `--type formula-local` (e.g. `=SOMA(A1;A3)` on pt-BR Excel).
- Number formats use English codes (`#,##0.00`, `0%`, `dd/mm/yyyy`) regardless of Windows locale.
- Strings that look like numbers are kept as text when written from JSON (`"007"` stays `007`);
  send real JSON numbers for numeric cells.
- Each one-shot call starts Excel (~5 s). For many steps, prefer fewer, larger calls
  (`range write` with a whole block) or the REPL.
- Macros never run: files are opened with macros disabled and external links not refreshed.

## Command groups

| Group | Commands |
|-------|----------|
| `workbook` | `new PATH [--sheet N]... [--overwrite]`, `info`, `status`, `open PATH` (REPL), `save [--as PATH]`, `close [--discard]` |
| `sheet` | `list`, `add NAME [--after S|--before S]`, `rename OLD NEW`, `delete NAME`, `activate NAME` |
| `range` | `get REF [--formulas] [--max-cells N]`, `used`, `set REF VALUE [--type auto|text|number|formula|formula-local|bool]`, `write ANCHOR --data JSON|--file F.csv/.json [--formulas]`, `append --data|--file [--formulas]`, `clear REF [--what all|contents|formats]`, `find TEXT [--in REF] [--whole] [--wildcards]` |
| `format` | `apply REF [--bold] [--italic] [--size] [--font-color] [--fill] [--number-format] [--align] [--wrap] [--border]`, `autofit [REF]`, `column-width COLS WIDTH`, `freeze [CELL]` |
| `table` | `create REF [--name N] [--no-headers] [--style S]`, `list` |
| `chart` | `add SOURCE [--type column|bar|line|pie|scatter|area|...] [--title] [--at CELL]`, `list` |
| `calc` | `recalc [--rebuild]` |
| `export` | `pdf OUT [--sheet S]`, `csv OUT [--sheet S] [--mode values|excel] [--delimiter ,] [--escape-formulas]`, `copy OUT.xlsx|.xls|.xlsb|.xlsm` |
| `history` | `list`, `undo [--force]` |
| `backend` | `status` |

REF is A1 notation, optionally sheet-qualified: `A1`, `B2:D10`, `Dados!A1:C3`, `'My Sheet'!A1`, `A:A`, or a defined name.

## Examples

```bash
cli-anything-excel --json workbook new report.xlsx --sheet Dados --sheet Resumo
cli-anything-excel --json -w report.xlsx range write Dados!A1 --file sales.csv
cli-anything-excel --json -w report.xlsx range set Dados!D2:D13 "=B2-C2"
cli-anything-excel --json -w report.xlsx range set Resumo!B1 "=SUM(Dados!D2:D13)"
cli-anything-excel --json -w report.xlsx range get Resumo!B1
cli-anything-excel --json -w report.xlsx table create Dados!A1:D13 --name Vendas
cli-anything-excel --json -w report.xlsx chart add Dados!A1:B13 --type line --title "Receita"
cli-anything-excel --json -w report.xlsx format apply Dados!B2:D13 --number-format "#,##0.00"
cli-anything-excel --json -w report.xlsx export pdf report.pdf
cli-anything-excel --json --dry-run -w report.xlsx range clear Dados!A1:D13
cli-anything-excel --json -w report.xlsx history undo
```

`range get` returns:

```json
{"sheet": "Dados", "address": "A1:B2", "rows": 2, "cols": 2,
 "values": [["Mes", "Receita"], ["Jan", 1000]],
 "formulas": [[null, null], [null, null]]}
```

Cell errors come back as strings (`"#DIV/0!"`, `"#N/A"`), dates as ISO strings.

## REPL

Run `cli-anything-excel` with no arguments. Use `workbook open PATH`, then commands
without `-w`; changes are kept in memory until `workbook save`. `history undo` drops
unsaved changes. `quit` refuses to exit with unsaved changes.

## Preview

Not implemented. Use `export pdf` to see the rendered result.
