# cli-anything-excel: Test Plan and Results

## Test Inventory Plan

| File | Kind | Planned |
|------|------|---------|
| `test_core.py` | Unit tests, synthetic data, no Excel | ~45 |
| `test_full_e2e.py` | E2E against the real Excel (COM) + installed CLI via subprocess | ~25 |

## Unit Test Plan (`test_core.py`)

- **values.py**: `split_ref` (plain, sheet-qualified, quoted sheet with spaces and `''`, invalid
  addresses, empty), `is_valid_address` (cells, ranges, whole columns/rows, defined names,
  rejects cell-like names), `column_letter`, `coerce_value` for every type (auto numbers,
  leading zeros kept as text, booleans, formulas, formula-local, invalid number/bool),
  `convert_cell` (Excel error codes, integral floats, datetimes), `normalize_2d`,
  `rectangularize`, `records_to_rows`, `parse_json_data`, `parse_csv_data` (`,` and `;`
  detection, BOM, empty cells), `load_data_file`, `parse_color`/`bgr_to_hex` round trip.
- **history.py**: snapshot creation, listing, pruning to `keep`, `restore_latest`, error when
  nothing to undo, locked JSON index writes (isolated with `CLI_ANYTHING_EXCEL_HOME`).
- **sheets.py**: `validate_sheet_name` rules (length, forbidden characters, apostrophes,
  reserved `History`).
- **excel_backend.py**: `file_format_for`, `com_error_message`.
- **cells.py**: `_prepare_cell` protection of numeric strings and formulas.
- **session.py** (no Excel started): missing file, unsupported extension, `require_path`,
  refusing to switch/close with unsaved changes.
- **excel_cli.py**: `--help` of every group, JSON error for a missing workbook, `--data` and
  `--file` mutual exclusion.

## E2E Test Plan (`test_full_e2e.py`)

All E2E tests drive the real Microsoft Excel. They fail (not skip) if Excel is missing.
Outputs are verified independently: openpyxl reads the files Excel saved (cached values,
styles, tables), PDFs are checked for `%PDF-`, OOXML for ZIP structure, `.xls` for the OLE
signature `D0 CF 11 E0`, CSV by parsing its rows.

- Workbook creation with named sheets; info/introspection.
- Data block writes, formulas calculated by Excel (cached values read back by openpyxl).
- Leading-zero strings stay text; Excel error values map to `#DIV/0!`.
- Localized formulas (`FormulaLocal`) round trip.
- Sheet add/rename/delete and protection of the last visible sheet.
- Formatting (bold, fill, number format) visible to openpyxl.
- Table creation visible to openpyxl; chart creation produces `xl/charts/chart1.xml`.
- Exports: workbook PDF, single-sheet PDF, CSV (values and Excel modes), copy to `.xls` and `.xlsb`.
- Session: snapshot before first mutation, undo restores the file, dry-run leaves the file
  untouched, a file held by another Excel instance is reported as locked.
- `ExcelApp.quit()` leaves no process behind.

## Realistic Workflow Scenarios

1. **Monthly sales report**
   - Simulates: an analyst building a report from a CSV export.
   - Operations: `workbook new` → `range write --file sales.csv` → `range set` profit formulas →
     summary sheet with `SUM` → `table create` → `chart add` → `format apply` → `export pdf`.
   - Verified: calculated totals (JSON output and openpyxl), table and chart present, PDF valid.
2. **Safe edit with rollback**
   - Simulates: an agent changing a shared workbook and undoing a mistake.
   - Operations: `range set` with `--dry-run` (file unchanged) → real `range set` → `history undo`.
   - Verified: file bytes/values before and after each step.
3. **Data hand-off**
   - Simulates: sending data to another system.
   - Operations: `export csv --mode values` and `export copy legacy.xls`.
   - Verified: CSV rows equal the sheet values; `.xls` has the OLE signature.

## Test Results

Run: `CLI_ANYTHING_FORCE_INSTALLED=1 python -m pytest --pyargs cli_anything.excel.tests -v -s` on Windows 11, Excel 16.0 build 20527 (pt-BR), Python 3.13.17, against the installed `cli-anything-excel` command.

```
test_core.py::TestSplitRef::test_plain PASSED
test_core.py::TestSplitRef::test_sheet PASSED
test_core.py::TestSplitRef::test_quoted_sheet_with_space_and_apostrophe PASSED
test_core.py::TestSplitRef::test_whole_column_and_row PASSED
test_core.py::TestSplitRef::test_absolute PASSED
test_core.py::TestSplitRef::test_invalid[] PASSED
test_core.py::TestSplitRef::test_invalid[   ] PASSED
test_core.py::TestSplitRef::test_invalid[A1:] PASSED
test_core.py::TestSplitRef::test_invalid[!A1] PASSED
test_core.py::TestSplitRef::test_invalid[A1 B2] PASSED
test_core.py::TestAddress::test_defined_name PASSED
test_core.py::TestAddress::test_cell_like_name_rejected PASSED
test_core.py::TestAddress::test_column_letter PASSED
test_core.py::TestCoerce::test_auto_int_float PASSED
test_core.py::TestCoerce::test_auto_leading_zero_is_text PASSED
test_core.py::TestCoerce::test_auto_bool_formula_text PASSED
test_core.py::TestCoerce::test_explicit_kinds PASSED
test_core.py::TestCoerce::test_invalid PASSED
test_core.py::TestConvert::test_error_codes PASSED
test_core.py::TestConvert::test_decimal_currency PASSED
test_core.py::TestConvert::test_numbers PASSED
test_core.py::TestConvert::test_dates PASSED
test_core.py::TestConvert::test_normalize PASSED
test_core.py::TestData::test_rectangularize PASSED
test_core.py::TestData::test_records PASSED
test_core.py::TestData::test_json_variants PASSED
test_core.py::TestData::test_csv_comma_and_semicolon PASSED
test_core.py::TestData::test_csv_keeps_formula_text_and_empty PASSED
test_core.py::TestData::test_load_files PASSED
test_core.py::TestColors::test_roundtrip PASSED
test_core.py::TestColors::test_names_and_invalid PASSED
test_core.py::TestHistory::test_snapshot_list_restore PASSED
test_core.py::TestHistory::test_prune PASSED
test_core.py::TestHistory::test_nothing_to_undo PASSED
test_core.py::TestHistory::test_case_insensitive_key PASSED
test_core.py::TestHistory::test_atomic_write_overwrites_shorter PASSED
test_core.py::TestHistory::test_corrupt_index_is_an_error PASSED
test_core.py::TestHistory::test_invalid_snapshot_name_rejected PASSED
test_core.py::TestHistory::test_head_mismatch_needs_force PASSED
test_core.py::TestHistory::test_missing_head_needs_force PASSED
test_core.py::TestHistory::test_retention_only_on_commit PASSED
test_core.py::TestHistory::test_invalid_utf8_index PASSED
test_core.py::TestHistory::test_publish_without_overwrite_never_replaces PASSED
test_core.py::TestHistory::test_drop_latest PASSED
test_core.py::TestSheetNames::test_valid PASSED
test_core.py::TestSheetNames::test_invalid[] PASSED
test_core.py::TestSheetNames::test_invalid[aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa] PASSED
test_core.py::TestSheetNames::test_invalid[x/y] PASSED
test_core.py::TestSheetNames::test_invalid[a[1]] PASSED
test_core.py::TestSheetNames::test_invalid['quoted'] PASSED
test_core.py::TestSheetNames::test_invalid[History] PASSED
test_core.py::TestSheetNames::test_invalid[a:b] PASSED
test_core.py::TestBackendHelpers::test_file_format PASSED
test_core.py::TestBackendHelpers::test_com_error_message PASSED
test_core.py::TestFormatValidation::test_rejects_before_touching_excel[kwargs0] PASSED
test_core.py::TestFormatValidation::test_rejects_before_touching_excel[kwargs1] PASSED
test_core.py::TestFormatValidation::test_rejects_before_touching_excel[kwargs2] PASSED
test_core.py::TestFormatValidation::test_rejects_before_touching_excel[kwargs3] PASSED
test_core.py::TestFormatValidation::test_rejects_before_touching_excel[kwargs4] PASSED
test_core.py::TestPrepareCell::test_protects_numeric_strings PASSED
test_core.py::TestPrepareCell::test_formula_toggle PASSED
test_core.py::TestSessionWithoutExcel::test_missing_and_bad_extension PASSED
test_core.py::TestSessionWithoutExcel::test_require_path PASSED
test_core.py::TestSessionWithoutExcel::test_guards_unsaved_changes PASSED
test_core.py::TestCliWithoutExcel::test_help[] PASSED
test_core.py::TestCliWithoutExcel::test_help[workbook] PASSED
test_core.py::TestCliWithoutExcel::test_help[sheet] PASSED
test_core.py::TestCliWithoutExcel::test_help[range] PASSED
test_core.py::TestCliWithoutExcel::test_help[format] PASSED
test_core.py::TestCliWithoutExcel::test_help[table] PASSED
test_core.py::TestCliWithoutExcel::test_help[chart] PASSED
test_core.py::TestCliWithoutExcel::test_help[calc] PASSED
test_core.py::TestCliWithoutExcel::test_help[export] PASSED
test_core.py::TestCliWithoutExcel::test_help[history] PASSED
test_core.py::TestCliWithoutExcel::test_help[backend] PASSED
test_core.py::TestCliWithoutExcel::test_missing_workbook_json_error PASSED
test_core.py::TestCliWithoutExcel::test_dry_run_rejects_undo_and_save_as PASSED
test_core.py::TestCliWithoutExcel::test_format_validated_before_opening PASSED
test_core.py::TestCliWithoutExcel::test_dry_run_rejects_file_writers PASSED
test_core.py::TestCliWithoutExcel::test_write_needs_exactly_one_source PASSED
test_full_e2e.py::TestWorkbookAndCells::test_new_workbook_sheets PASSED
test_full_e2e.py::TestWorkbookAndCells::test_formulas_calculated_by_excel PASSED
test_full_e2e.py::TestWorkbookAndCells::test_text_and_errors PASSED
test_full_e2e.py::TestWorkbookAndCells::test_formula_local_roundtrip PASSED
test_full_e2e.py::TestWorkbookAndCells::test_import_is_literal_by_default PASSED
test_full_e2e.py::TestWorkbookAndCells::test_find_literal_and_whole PASSED
test_full_e2e.py::TestWorkbookAndCells::test_find_and_append PASSED
test_full_e2e.py::TestSheetsFormattingObjects::test_sheet_lifecycle PASSED
test_full_e2e.py::TestSheetsFormattingObjects::test_format_table_chart PASSED
test_full_e2e.py::TestExports::test_pdf_workbook_and_sheet PASSED
test_full_e2e.py::TestExports::test_csv_modes PASSED
test_full_e2e.py::TestExports::test_failed_export_keeps_existing_target PASSED
test_full_e2e.py::TestExports::test_csv_escape_formulas PASSED
test_full_e2e.py::TestExports::test_copy_conversions PASSED
test_full_e2e.py::TestSessionSafety::test_undo_restores_previous_version PASSED
test_full_e2e.py::TestSessionSafety::test_locked_file_detected PASSED
test_full_e2e.py::TestSessionSafety::test_quit_leaves_no_process PASSED
test_full_e2e.py::TestSessionSafety::test_users_excel_is_untouched PASSED
test_full_e2e.py::TestSessionSafety::test_dry_run_mutation_never_opens_for_write PASSED
test_full_e2e.py::TestCLISubprocess::test_help PASSED
test_full_e2e.py::TestCLISubprocess::test_backend_status PASSED
test_full_e2e.py::TestCLISubprocess::test_sales_report_workflow PASSED
test_full_e2e.py::TestCLISubprocess::test_dry_run_and_undo PASSED
test_full_e2e.py::TestCLISubprocess::test_failed_command_saves_nothing PASSED
test_full_e2e.py::TestCLISubprocess::test_undo_guards PASSED
test_full_e2e.py::TestCLISubprocess::test_usage_error_is_json PASSED
test_full_e2e.py::TestCLISubprocess::test_dry_run_rejects_exports PASSED
test_full_e2e.py::TestCLISubprocess::test_errors_are_json PASSED
======================= 108 passed in 301.69s (0:05:01) =======================
```

## Summary

- Total: 108 (80 unit, 28 E2E), 100% pass, ~5 min (each one-shot CLI call starts Excel, ~5 s).
- Two read-only reviews by Codex; every blocker and should-fix item was fixed and is covered by a test.

## Coverage Notes

- Not covered: VBA/XLM macro fixtures (macros are force-disabled, Excel 4.0 prompts not tested), external links/DDE fixtures, en-US Windows locale, blocked COM calls (no external watchdog), concurrent CLI processes on the same workbook beyond the history lock, chart sheets, pivot tables, conditional formatting.
- The REPL is exercised through the same commands; its prompt loop has no automated test.
