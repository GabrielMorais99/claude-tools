"""cli-anything-excel: a stateful CLI that drives the real Microsoft Excel.

Usage:
    cli-anything-excel workbook new report.xlsx --sheet Data --sheet Summary
    cli-anything-excel -w report.xlsx range write Data!A1 --file data.csv
    cli-anything-excel -w report.xlsx range set Data!D2 "=SUM(B2:C2)"
    cli-anything-excel --json -w report.xlsx range get Data!A1:D10
    cli-anything-excel -w report.xlsx export pdf report.pdf
    cli-anything-excel                       (interactive REPL)
"""

import functools
import json
import os
import shlex
import sys

import click

from cli_anything.excel import __version__
from cli_anything.excel.core import cells as cells_mod
from cli_anything.excel.core import export as export_mod
from cli_anything.excel.core import formatting as fmt_mod
from cli_anything.excel.core import history as history_mod
from cli_anything.excel.core import objects as obj_mod
from cli_anything.excel.core import sheets as sheets_mod
from cli_anything.excel.core import workbook as wb_mod
from cli_anything.excel.core.session import DryRunUnsupported, Session
from cli_anything.excel.core.values import VALUE_KINDS, load_data_file, parse_json_data, split_ref
from cli_anything.excel.utils import excel_backend

_session = None
_json_output = False
_repl_mode = False
_repl_json = False
_pending = []


def get_session() -> Session:
    """Process-wide session (one per CLI call, shared across REPL lines)."""
    global _session
    if _session is None:
        _session = Session()
    return _session


def output(data, message: str = ""):
    """Print a command result.

    One-shot commands buffer it until the auto-save has committed, so a
    caller never sees success followed by a save error.
    """
    if not _repl_mode:
        _pending.append((data, message))
        return
    _print_result(data, message)


def _flush_pending():
    while _pending:
        data, message = _pending.pop(0)
        _print_result(data, message)


def _print_result(data, message: str = ""):
    if _json_output:
        click.echo(json.dumps(data, indent=2, ensure_ascii=False, default=str))
        return
    if message:
        click.echo(message)
    if isinstance(data, dict) and "values" in data and isinstance(data["values"], list):
        _print_grid(data)
    elif isinstance(data, dict):
        _print_dict(data)
    elif isinstance(data, list):
        _print_list(data)
    else:
        click.echo(str(data))


def _print_dict(d: dict, indent: int = 0):
    prefix = "  " * indent
    for k, v in d.items():
        if isinstance(v, dict):
            click.echo(f"{prefix}{k}:")
            _print_dict(v, indent + 1)
        elif isinstance(v, list) and v and isinstance(v[0], (dict, list)):
            click.echo(f"{prefix}{k}:")
            _print_list(v, indent + 1)
        else:
            click.echo(f"{prefix}{k}: {v}")


def _print_list(items: list, indent: int = 0):
    prefix = "  " * indent
    if not items:
        click.echo(f"{prefix}(none)")
    for i, item in enumerate(items):
        if isinstance(item, dict):
            click.echo(f"{prefix}[{i}]")
            _print_dict(item, indent + 1)
        else:
            click.echo(f"{prefix}- {item}")


def _print_grid(data: dict):
    meta = {k: v for k, v in data.items() if k not in ("values", "formulas")}
    _print_dict(meta)
    rows = data["values"]
    shown = [["" if v is None else str(v) for v in row] for row in rows]
    if data.get("formulas"):
        for r, frow in enumerate(data["formulas"]):
            for c, f in enumerate(frow):
                if f:
                    shown[r][c] = f"{shown[r][c]}  [{f}]"
    widths = [max(len(row[c]) for row in shown) for c in range(len(shown[0]))] if shown else []
    for row in shown:
        click.echo("  " + " | ".join(cell.ljust(widths[i]) for i, cell in enumerate(row)))


def _emit_error(message: str, kind: str, code: int = 1):
    _pending.clear()
    if _json_output:
        click.echo(json.dumps({"error": message, "type": kind}, ensure_ascii=False))
    else:
        click.echo(f"Error: {message}", err=True)
    if not _repl_mode:
        sys.exit(code)


def _error_kind(e) -> str:
    """Stable error type names for agents."""
    from cli_anything.excel.core.history import HistoryError
    from cli_anything.excel.utils.excel_backend import WorkbookLocked

    if isinstance(e, WorkbookLocked):
        return "workbook_locked"
    if isinstance(e, HistoryError):
        return "history_error"
    if isinstance(e, DryRunUnsupported):
        return "dry_run_unsupported"
    if isinstance(e, FileNotFoundError):
        return "file_not_found"
    if isinstance(e, FileExistsError):
        return "file_exists"
    if isinstance(e, PermissionError):
        return "permission_denied"
    if isinstance(e, ValueError):
        return "invalid_argument"
    return "runtime_error"


def _no_dry_run(command: str):
    """Reject commands that write files on their own when --dry-run is set."""
    if get_session().dry_run:
        raise DryRunUnsupported(f"--dry-run cannot be used with '{command}' (it writes files directly)")


def handle_error(func):
    """Turn expected failures (including Excel COM errors) into clean messages."""

    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except (OSError, ValueError, IndexError, RuntimeError) as e:
            _emit_error(str(e), _error_kind(e))
        except Exception as e:
            if type(e).__name__ == "com_error":
                _emit_error("Excel: " + excel_backend.com_error_message(e), "excel_error")
            else:
                raise

    return wrapper


def _resolve(ref: str, sheet_opt: str = None, mutate: str = None):
    """Return (worksheet, address) from 'Sheet!A1' or (--sheet, 'A1').

    With mutate, the workbook is first reopened for writing (read-only copy in
    --dry-run), so the worksheet returned belongs to the workbook being changed.
    """
    if mutate:
        _mutating(mutate)
    sheet, address = split_ref(ref)
    if sheet and sheet_opt and sheet.lower() != sheet_opt.lower():
        raise ValueError(f"Reference names sheet '{sheet}' but --sheet is '{sheet_opt}'")
    return get_session().worksheet(sheet or sheet_opt), address


def _sheet(sheet_opt: str = None, mutate: str = None):
    """Return a worksheet, reopening for writing first when mutate is given."""
    if mutate:
        _mutating(mutate)
    return get_session().worksheet(sheet_opt)


def _mutating(reason: str):
    """Open the workbook for a change and mark the session modified (snapshots happen on save)."""
    return get_session().begin_mutation(reason=reason)


@click.group(invoke_without_command=True)
@click.option("--json", "use_json", is_flag=True, help="Output as JSON (for agents).")
@click.option("-w", "--workbook", "workbook_path", type=str, default=None,
              help="Workbook file (.xlsx, .xlsm, .xlsb, .xls) to operate on.")
@click.option("--dry-run", "dry_run", is_flag=True, default=False,
              help="Apply the command in Excel but do not save the file.")
@click.option("--visible", is_flag=True, default=False, help="Show the Excel window (debugging).")
@click.version_option(__version__, prog_name="cli-anything-excel")
@click.pass_context
def cli(ctx, use_json, workbook_path, dry_run, visible):
    """Excel CLI: drive the real Microsoft Excel from the command line.

    One-shot commands save the workbook automatically (unless --dry-run).
    Run without a subcommand to start the interactive REPL.
    """
    global _json_output
    _json_output = use_json or _repl_json
    sess = get_session()
    if visible:
        sess.visible = True
    if _repl_mode:
        if dry_run:
            _emit_error("--dry-run is not used in the REPL: changes are only written by 'workbook save'",
                        "invalid_argument")
            ctx.exit(1)
        if ctx.invoked_subcommand in (None, "repl"):
            _emit_error("Already in the REPL; type a command (or 'help')", "invalid_argument")
            ctx.exit(1)
    else:
        sess.dry_run = dry_run
        ctx.call_on_close(sess.shutdown)
    if workbook_path:
        try:
            sess.set_workbook(workbook_path)
        except (OSError, ValueError, RuntimeError) as e:
            _emit_error(str(e), _error_kind(e))
            ctx.exit(1)
    if ctx.invoked_subcommand is None:
        ctx.invoke(repl)


@cli.result_callback()
def _auto_save(result, use_json, workbook_path, dry_run, visible, **kwargs):
    """Persist one-shot mutations unless --dry-run (the REPL saves explicitly)."""
    if _repl_mode:
        return
    sess = get_session()
    if not dry_run and sess.has_workbook() and sess.is_modified():
        try:
            sess.save()
        except Exception as e:
            msg = excel_backend.com_error_message(e) if type(e).__name__ == "com_error" else str(e)
            kind = _error_kind(e) if not type(e).__name__ == "com_error" else "save_failed"
            _emit_error(f"Auto-save failed: {msg}", "save_failed" if kind == "runtime_error" else kind)
    _flush_pending()


@cli.group()
def workbook():
    """Create, open, inspect, save and close workbooks."""


@workbook.command("new")
@click.argument("path")
@click.option("--sheet", "sheets", multiple=True, help="Sheet name (repeatable, in order).")
@click.option("--overwrite", is_flag=True, help="Replace an existing file.")
@handle_error
def workbook_new(path, sheets, overwrite):
    """Create a new workbook file."""
    _no_dry_run("workbook new")
    sess = get_session()
    info = wb_mod.new_workbook(sess.excel(), path, sheets=list(sheets), overwrite=overwrite)
    if _repl_mode and not sess.is_modified():
        sess.set_workbook(info["path"])
    output(info, f"Created {info['path']}")


@workbook.command("open")
@click.argument("path")
@handle_error
def workbook_open(path):
    """Select a workbook for the following commands (REPL) and show its info."""
    sess = get_session()
    sess.set_workbook(path)
    output(wb_mod.workbook_info(sess.workbook()))


@workbook.command("info")
@handle_error
def workbook_info():
    """Sheets, used ranges, tables, charts and defined names."""
    output(wb_mod.workbook_info(get_session().workbook()))


@workbook.command("status")
@handle_error
def workbook_status():
    """Session state: selected file, open mode, unsaved changes, snapshots."""
    output(get_session().status())


@workbook.command("save")
@click.option("--as", "save_as", type=str, default=None, help="Save to a new path instead.")
@click.option("--overwrite", is_flag=True, help="Allow --as to replace an existing file.")
@handle_error
def workbook_save(save_as, overwrite):
    """Save changes (REPL), or save under a new name."""
    _no_dry_run("workbook save")
    sess = get_session()
    if save_as:
        output(sess.save_as(save_as, overwrite=overwrite))
    else:
        output(sess.save())


@workbook.command("close")
@click.option("--discard", is_flag=True, help="Drop unsaved changes.")
@handle_error
def workbook_close(discard):
    """Close the current workbook."""
    output(get_session().close(discard=discard))


@cli.group()
def sheet():
    """List, add, rename, delete and activate worksheets."""


@sheet.command("list")
@handle_error
def sheet_list():
    """List worksheets with their used ranges."""
    output(sheets_mod.list_sheets(get_session().workbook()))


@sheet.command("add")
@click.argument("name")
@click.option("--after", default=None, help="Insert after this sheet.")
@click.option("--before", default=None, help="Insert before this sheet.")
@handle_error
def sheet_add(name, after, before):
    """Add a worksheet (at the end by default)."""
    wb = _mutating(f"sheet add {name}")
    output(sheets_mod.add_sheet(wb, name, after=after, before=before))


@sheet.command("rename")
@click.argument("old")
@click.argument("new")
@handle_error
def sheet_rename(old, new):
    """Rename a worksheet."""
    wb = _mutating(f"sheet rename {old}")
    output(sheets_mod.rename_sheet(wb, old, new))


@sheet.command("delete")
@click.argument("name")
@handle_error
def sheet_delete(name):
    """Delete a worksheet."""
    wb = _mutating(f"sheet delete {name}")
    output(sheets_mod.delete_sheet(wb, name))


@sheet.command("activate")
@click.argument("name")
@handle_error
def sheet_activate(name):
    """Make a worksheet the active one."""
    wb = _mutating(f"sheet activate {name}")
    output(sheets_mod.activate_sheet(wb, name))


@cli.group("range")
def range_group():
    """Read and write cells. REF is A1 notation, optionally 'Sheet!A1:C10'."""


@range_group.command("get")
@click.argument("ref")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--formulas", is_flag=True, help="Also return formulas.")
@click.option("--max-cells", type=int, default=cells_mod.DEFAULT_MAX_CELLS, show_default=True)
@handle_error
def range_get(ref, sheet, formulas, max_cells):
    """Read calculated values of a range."""
    ws, address = _resolve(ref, sheet)
    output(cells_mod.get_range(ws, address, formulas=formulas, max_cells=max_cells))


@range_group.command("used")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@handle_error
def range_used(sheet):
    """Show the used range of a sheet."""
    output(cells_mod.used_range(get_session().worksheet(sheet)))


@range_group.command("set")
@click.argument("ref")
@click.argument("value")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--type", "kind", type=click.Choice(VALUE_KINDS), default="auto", show_default=True,
              help="auto: '=...' formula (English names, ',' separator), numbers, true/false, text. "
                   "formula-local: localized formula, e.g. =SOMA(A1;A2).")
@handle_error
def range_set(ref, value, sheet, kind):
    """Set every cell in REF to VALUE (a value or a formula)."""
    ws, address = _resolve(ref, sheet, mutate=f"range set {ref}")
    output(cells_mod.set_value(ws, address, value, kind=kind))


@range_group.command("write")
@click.argument("anchor")
@click.option("--data", default=None, help="JSON: [[..],[..]] rows, or [{..}] records (header row added).")
@click.option("--file", "data_file", default=None, help=".csv/.tsv/.json file to write.")
@click.option("--delimiter", default=None, help="CSV delimiter (default: auto-detect , ; tab).")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--formulas", "allow_formulas", is_flag=True,
              help="Treat strings starting with '=' as formulas (default: store them as text).")
@handle_error
def range_write(anchor, data, data_file, delimiter, sheet, allow_formulas):
    """Write a block of data with its top-left cell at ANCHOR."""
    if bool(data) == bool(data_file):
        raise ValueError("Give exactly one of --data or --file")
    rows = parse_json_data(data) if data else load_data_file(data_file, delimiter=delimiter)
    ws, address = _resolve(anchor, sheet, mutate=f"range write {anchor}")
    output(cells_mod.write_block(ws, address, rows, formulas=allow_formulas))


@range_group.command("append")
@click.option("--data", default=None, help="JSON rows to append.")
@click.option("--file", "data_file", default=None, help=".csv/.tsv/.json file to append.")
@click.option("--delimiter", default=None, help="CSV delimiter (default: auto-detect).")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--formulas", "allow_formulas", is_flag=True,
              help="Treat strings starting with '=' as formulas (default: store them as text).")
@handle_error
def range_append(data, data_file, delimiter, sheet, allow_formulas):
    """Append rows below the last used row."""
    if bool(data) == bool(data_file):
        raise ValueError("Give exactly one of --data or --file")
    rows = parse_json_data(data) if data else load_data_file(data_file, delimiter=delimiter)
    ws = _sheet(sheet, mutate="range append")
    output(cells_mod.append_rows(ws, rows, formulas=allow_formulas))


@range_group.command("clear")
@click.argument("ref")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--what", type=click.Choice(["all", "contents", "formats"]), default="all", show_default=True)
@handle_error
def range_clear(ref, sheet, what):
    """Clear a range."""
    ws, address = _resolve(ref, sheet, mutate=f"range clear {ref}")
    output(cells_mod.clear_range(ws, address, what=what))


@range_group.command("find")
@click.argument("text")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--in", "within", default=None, help="Limit the search to this range.")
@click.option("--whole", is_flag=True, help="Match the whole cell value.")
@click.option("--wildcards", is_flag=True, help="Let * ? ~ act as Excel wildcards (default: literal).")
@click.option("--limit", type=int, default=100, show_default=True)
@handle_error
def range_find(text, sheet, within, whole, wildcards, limit):
    """Find cells whose value contains TEXT."""
    ws = get_session().worksheet(sheet)
    output(cells_mod.find_values(ws, text, address=within, whole=whole, limit=limit, literal=not wildcards))


@cli.group("format")
def format_group():
    """Formatting: fonts, fills, number formats, borders, widths, freeze panes."""


@format_group.command("apply")
@click.argument("ref")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--bold/--no-bold", default=None)
@click.option("--italic/--no-italic", default=None)
@click.option("--size", "font_size", type=float, default=None, help="Font size in points.")
@click.option("--font-color", default=None, help="#RRGGBB or a name (red, blue...).")
@click.option("--fill", default=None, help="#RRGGBB, a name, or 'none'.")
@click.option("--number-format", default=None, help="Excel number format, e.g. '#,##0.00' or 'dd/mm/yyyy'.")
@click.option("--align", default=None, help="left, center, right, general.")
@click.option("--wrap/--no-wrap", default=None)
@click.option("--border", default=None, help="none, thin, medium, thick.")
@handle_error
def format_apply(ref, sheet, bold, italic, font_size, font_color, fill, number_format, align, wrap, border):
    """Apply formatting to a range."""
    fmt_mod.validate_format(bold, italic, font_size, font_color, fill, number_format, align, wrap, border)
    ws, address = _resolve(ref, sheet, mutate=f"format apply {ref}")
    output(fmt_mod.apply_format(ws, address, bold=bold, italic=italic, font_size=font_size,
                                font_color=font_color, fill=fill, number_format=number_format,
                                align=align, wrap=wrap, border=border))


@format_group.command("autofit")
@click.argument("ref", required=False)
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@handle_error
def format_autofit(ref, sheet):
    """Autofit column widths (default: used range)."""
    if ref:
        ws, address = _resolve(ref, sheet, mutate="format autofit")
    else:
        ws, address = _sheet(sheet, mutate="format autofit"), None
    output(fmt_mod.autofit(ws, address))


@format_group.command("column-width")
@click.argument("columns")
@click.argument("width", type=float)
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@handle_error
def format_column_width(columns, width, sheet):
    """Set column width, e.g. 'B' 20 or 'B:D' 15."""
    ws = _sheet(sheet, mutate="format column-width")
    output(fmt_mod.column_width(ws, columns, width))


@format_group.command("freeze")
@click.argument("cell", required=False)
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@handle_error
def format_freeze(cell, sheet):
    """Freeze panes above/left of CELL (e.g. A2 freezes the header row); no CELL unfreezes."""
    ws = _sheet(sheet, mutate="format freeze")
    output(fmt_mod.freeze_panes(ws, cell))


@cli.group()
def table():
    """Excel tables (ListObjects)."""


@table.command("create")
@click.argument("ref")
@click.option("--name", default=None, help="Table name (no spaces).")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--no-headers", is_flag=True, help="First row is data, not headers.")
@click.option("--style", default=None, help="Table style, e.g. TableStyleMedium2.")
@handle_error
def table_create(ref, name, sheet, no_headers, style):
    """Turn a range into a table."""
    ws, address = _resolve(ref, sheet, mutate=f"table create {ref}")
    output(obj_mod.create_table(ws, address, name=name, headers=not no_headers, style=style))


@table.command("list")
@handle_error
def table_list():
    """List all tables."""
    output(obj_mod.list_tables(get_session().workbook()))


@cli.group()
def chart():
    """Embedded charts."""


@chart.command("add")
@click.argument("source")
@click.option("--type", "chart_type", type=click.Choice(list(obj_mod.CHART_TYPES)), default="column",
              show_default=True)
@click.option("--title", default=None)
@click.option("--at", "anchor", default=None, help="Top-left cell for the chart (default: right of data).")
@click.option("--width", type=float, default=480, show_default=True, help="Points.")
@click.option("--height", type=float, default=288, show_default=True, help="Points.")
@click.option("--name", default=None, help="Chart object name.")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@handle_error
def chart_add(source, chart_type, title, anchor, width, height, name, sheet):
    """Add a chart fed by SOURCE (headers in first row/column)."""
    ws, address = _resolve(source, sheet, mutate=f"chart add {source}")
    output(obj_mod.add_chart(ws, address, chart_type=chart_type, title=title, anchor=anchor,
                             width=width, height=height, name=name))


@chart.command("list")
@handle_error
def chart_list():
    """List all embedded charts."""
    output(obj_mod.list_charts(get_session().workbook()))


@cli.group()
def calc():
    """Calculation."""


@calc.command("recalc")
@click.option("--rebuild", is_flag=True, help="Rebuild the dependency tree too (slower).")
@handle_error
def calc_recalc(rebuild):
    """Recalculate all formulas with Excel and save the results."""
    wb = _mutating("calc recalc")
    output(export_mod.recalculate(wb, full=rebuild))


@cli.group()
def export():
    """Export through Excel: PDF, CSV, or a copy in another workbook format."""


@export.command("pdf")
@click.argument("output_path")
@click.option("--sheet", default=None, help="Only this sheet (default: whole workbook).")
@click.option("--overwrite", is_flag=True)
@handle_error
def export_pdf(output_path, sheet, overwrite):
    """Render to PDF with Excel's print engine."""
    _no_dry_run("export pdf")
    sess = get_session()
    wb = sess.workbook()
    ws = sess.worksheet(sheet) if sheet else None
    output(export_mod.export_pdf(wb, output_path, sheet=ws, overwrite=overwrite))


@export.command("csv")
@click.argument("output_path")
@click.option("--sheet", default=None, help="Sheet (default: active sheet).")
@click.option("--mode", type=click.Choice(["values", "excel"]), default="values", show_default=True,
              help="values: calculated values, '.' decimals (for machines). "
                   "excel: Excel's own CSV, regional separators and cell formats.")
@click.option("--delimiter", default=",", show_default=True, help="Delimiter for --mode values.")
@click.option("--escape-formulas", is_flag=True,
              help="Prefix text starting with = + - @ with ' so other spreadsheets do not evaluate it.")
@click.option("--overwrite", is_flag=True)
@handle_error
def export_csv(output_path, sheet, mode, delimiter, escape_formulas, overwrite):
    """Save one sheet as UTF-8 CSV."""
    _no_dry_run("export csv")
    sess = get_session()
    output(export_mod.export_csv(sess.workbook(), sess.worksheet(sheet), output_path,
                                 overwrite=overwrite, mode=mode, delimiter=delimiter,
                                 escape_formulas=escape_formulas))


@export.command("copy")
@click.argument("output_path")
@click.option("--overwrite", is_flag=True)
@handle_error
def export_copy(output_path, overwrite):
    """Write a copy (.xlsx/.xlsm/.xlsb/.xls) including unsaved changes."""
    _no_dry_run("export copy")
    output(export_mod.export_copy(get_session().workbook(), output_path, overwrite=overwrite))


@cli.group()
def history():
    """Undo support: snapshots taken before changes."""


@history.command("list")
@handle_error
def history_list():
    """List snapshots of the current workbook (oldest first)."""
    output(history_mod.list_snapshots(get_session().require_path()))


@history.command("undo")
@click.option("--force", is_flag=True, help="Restore even if the file changed outside this CLI.")
@handle_error
def history_undo(force):
    """Undo unsaved changes, or restore the file to the previous saved version."""
    _no_dry_run("history undo")
    output(get_session().undo(force=force))


@cli.group()
def backend():
    """The Excel installation used by this CLI."""


@backend.command("status")
@handle_error
def backend_status():
    """Check that Excel and pywin32 are available and report the version."""
    output(excel_backend.backend_status())


@cli.command()
@handle_error
def repl():
    """Start the interactive REPL (the default with no subcommand)."""
    from cli_anything.excel.utils.repl_skin import ReplSkin

    global _repl_mode, _repl_json
    _repl_mode = True
    _repl_json = _json_output
    sess = get_session()
    skin = ReplSkin("excel", version=__version__)
    skin.print_banner()
    pt_session = skin.create_prompt_session()
    try:
        while True:
            try:
                line = skin.get_input(pt_session, project_name=sess.name, modified=sess.is_modified()).strip()
            except KeyboardInterrupt:
                skin.warning("Use 'quit' to leave (Ctrl+C does not exit).")
                continue
            except EOFError:
                if sess.is_modified():
                    skin.warning(f"Input closed: unsaved changes in {sess.name} were discarded.")
                break
            if not line:
                continue
            if line.lower() in ("quit", "exit", "q"):
                if sess.is_modified():
                    skin.warning("Unsaved changes. 'workbook save' or 'workbook close --discard' first.")
                    continue
                break
            if line.lower() == "help":
                skin.help({name: (cmd.help or "").splitlines()[0] for name, cmd in cli.commands.items()})
                continue
            try:
                args = shlex.split(line, posix=False)
                args = [a[1:-1] if len(a) >= 2 and a[0] == a[-1] and a[0] in "\"'" else a for a in args]
            except ValueError:
                args = line.split()
            try:
                cli.main(args, standalone_mode=False, prog_name="cli-anything-excel")
            except SystemExit:
                pass
            except click.exceptions.UsageError as e:
                skin.error(f"Usage error: {e}")
            except click.exceptions.ClickException as e:
                skin.error(e.format_message())
            except Exception as e:
                skin.error(str(e))
    finally:
        skin.print_goodbye()
        sess.shutdown()
        _repl_mode = False


def main():
    """Console-script entry point: every failure is reported in the chosen format."""
    global _json_output
    if "--json" in sys.argv[1:]:
        _json_output = True
    try:
        code = cli.main(prog_name="cli-anything-excel", standalone_mode=False)
    except click.exceptions.Abort:
        _emit_error("Aborted", "aborted", code=1)
    except click.exceptions.ClickException as e:
        _emit_error(e.format_message(), "usage_error", code=e.exit_code)
    except SystemExit:
        raise
    except Exception as e:
        _emit_error(f"Unexpected error: {type(e).__name__}: {e}", "internal_error", code=1)
    sys.exit(code if isinstance(code, int) else 0)


if __name__ == "__main__":
    main()
