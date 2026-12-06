# cli-anything-excel

A CLI-Anything harness for **Microsoft Excel**. It drives the real Excel through
COM automation (pywin32), so formulas, formats, tables, charts and PDF rendering
all come from Excel itself.

## Requirements

- Windows with Microsoft Excel desktop (Microsoft 365 / Office 2016+).
- Python 3.10+.

## Install

```bash
pip install .
cli-anything-excel --json backend status
```

## Usage

```bash
cli-anything-excel --help
cli-anything-excel workbook new report.xlsx --sheet Dados --sheet Resumo
cli-anything-excel -w report.xlsx range write Dados!A1 --file sales.csv
cli-anything-excel -w report.xlsx range set Dados!D2:D4 "=B2-C2"
cli-anything-excel --json -w report.xlsx range get Dados!A1:D4 --formulas
cli-anything-excel -w report.xlsx export pdf report.pdf
cli-anything-excel            # interactive REPL
```

### How state works

- The workbook file is the project. Each one-shot command opens it in a private,
  hidden Excel instance, applies the change and saves it; the result is printed only
  after the save succeeded.
- `--dry-run` applies the change to a read-only copy in memory: the file, history and any
  output files are untouched. Commands that write files themselves refuse `--dry-run`.
- Right before each save the version on disk is copied to
  `%LOCALAPPDATA%\cli-anything-excel\history\` (last 20 kept, atomic index, per-file lock).
  `history undo` restores it with an atomic swap, refusing if the file is open elsewhere or
  was changed outside the CLI (`--force` overrides). Override the folder with
  `CLI_ANYTHING_EXCEL_HOME`.
- Reads open the file read-only. Writes fail with `workbook_locked` if another
  program (e.g. your own Excel) has the file open. AutoSave (OneDrive) is switched off
  in the private instance.
- Exports are written to a temporary file beside the target and moved into place only
  when complete; exporting over the workbook itself is refused.

### Safety

- Never attaches to an Excel the user has open (`DispatchEx`, separate process).
- Macros are disabled when opening files (`AutomationSecurity = ForceDisable`);
  external links are not refreshed; alerts are suppressed.
- Imported data (`range write/append`) is literal: `=...` strings become text unless
  `--formulas` is given. `export csv --escape-formulas` protects CSV consumers.
- On exit the instance is closed without saving anything else; if it does not exit
  in a few seconds, it is terminated through the process handle opened when it started.
- Not covered: Excel 4.0 (XLM) macro prompts, data connections/DDE policies, and paths
  outside a sandbox. Treat untrusted workbooks with your Office security policies.

### Locale notes

- `range set "=..."` uses English formula syntax. Use `--type formula-local` for
  localized formulas (`=SOMA(A1;A2)`).
- Number formats are always English codes (`#,##0.00`), applied with LCID 1033.
- `export csv --mode values` (default) writes calculated values with `.` decimals;
  `--mode excel` uses Excel's CSV writer and the Windows regional separators.

## Tests

```bash
pip install pytest openpyxl
python -m pytest cli_anything/excel/tests/test_core.py -v          # no Excel needed
CLI_ANYTHING_FORCE_INSTALLED=1 python -m pytest cli_anything/excel/tests/ -v -s
```

E2E tests require Excel and fail (not skip) without it. See `tests/TEST.md`.
