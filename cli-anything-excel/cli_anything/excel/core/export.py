"""Export through Excel: PDF, CSV and workbook copies/conversions.

Every export is produced in a temporary file next to the destination,
validated, and only then published with os.replace. An existing destination
is never removed before the new file exists, and the workbook being exported
can never be the destination.
"""

import csv
import os
import uuid

from cli_anything.excel.core.history import assert_not_locked
from cli_anything.excel.core.session import same_file
from cli_anything.excel.core.values import normalize_2d
from cli_anything.excel.utils.excel_backend import WORKBOOK_EXTENSIONS, disable_autosave, file_format_for

XL_TYPE_PDF = 0
XL_CSV_UTF8 = 62
_FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")


def _workbook_path(wb) -> str:
    return os.path.join(wb.Path, wb.Name) if wb.Path else ""


def _target(wb, path: str, overwrite: bool, extensions) -> str:
    """Validate the destination before anything is written."""
    full = os.path.abspath(path)
    ext = os.path.splitext(full)[1].lower()
    if ext not in extensions:
        raise ValueError(f"Output must end with {', '.join(extensions)}")
    source = _workbook_path(wb)
    if source and same_file(full, source):
        raise ValueError("Output is the workbook being exported; choose another path")
    folder = os.path.dirname(full)
    if folder and not os.path.isdir(folder):
        raise FileNotFoundError(f"Folder does not exist: {folder}")
    if os.path.exists(full):
        if not overwrite:
            raise FileExistsError(f"File exists: {full} (use --overwrite)")
        assert_not_locked(full)
    return full


def _temp_beside(full: str) -> str:
    folder, name = os.path.split(full)
    stem, ext = os.path.splitext(name)
    return os.path.join(folder, f".~{stem}-{uuid.uuid4().hex[:8]}{ext}")


def _publish(tmp: str, full: str, overwrite: bool, allow_empty: bool = False) -> None:
    """Validate the temp output and atomically move it into place."""
    if not os.path.exists(tmp) or (os.path.getsize(tmp) == 0 and not allow_empty):
        _discard(tmp)
        raise RuntimeError(f"Excel did not produce {full}")
    publish_file(tmp, full, overwrite)


def publish_file(tmp: str, full: str, overwrite: bool) -> None:
    """Move tmp to full atomically; without overwrite it fails if full appeared meanwhile.

    On Windows os.rename refuses an existing destination, os.replace replaces it.
    """
    try:
        if overwrite:
            os.replace(tmp, full)
        else:
            os.rename(tmp, full)
    except FileExistsError:
        _discard(tmp)
        raise FileExistsError(f"File exists: {full} (use --overwrite)")


def _discard(path: str) -> None:
    try:
        os.remove(path)
    except OSError:
        pass


def _result(path: str, fmt: str, method: str, **extra) -> dict:
    data = {"output": path, "format": fmt, "file_size": os.path.getsize(path), "method": method}
    data.update(extra)
    return data


def export_pdf(wb, path: str, sheet=None, overwrite: bool = False) -> dict:
    """Render the whole workbook (or one worksheet) to PDF with Excel's engine."""
    full = _target(wb, path, overwrite, (".pdf",))
    tmp = _temp_beside(full)
    try:
        source = sheet if sheet is not None else wb
        source.ExportAsFixedFormat(XL_TYPE_PDF, tmp)
        with open(tmp, "rb") as f:
            if f.read(5) != b"%PDF-":
                raise RuntimeError("Excel produced a file that is not a PDF")
        _publish(tmp, full, overwrite)
    finally:
        _discard(tmp)
    return _result(full, "pdf", "excel-com", scope=(sheet.Name if sheet is not None else "workbook"))


def _escape_formula_text(value):
    """Prefix text that a spreadsheet would read as a formula with an apostrophe."""
    if isinstance(value, str) and value.startswith(_FORMULA_TRIGGERS):
        return "'" + value
    return value


def export_csv(wb, ws, path: str, overwrite: bool = False, mode: str = "values",
               delimiter: str = ",", escape_formulas: bool = False) -> dict:
    """Save one worksheet as UTF-8 CSV.

    mode 'values' writes the values Excel calculated (from A1 to the last used
    cell) with '.' decimals and the chosen delimiter: stable for machines.
    mode 'excel' uses Excel's own CSV writer with the Windows regional
    settings (e.g. ';' and ',' decimals on pt-BR) and cell formats.
    escape_formulas prefixes text starting with = + - @ so other spreadsheets
    do not evaluate it (values mode only).
    """
    if mode not in ("values", "excel"):
        raise ValueError("--mode must be 'values' or 'excel'")
    if mode == "values" and len(delimiter) != 1:
        raise ValueError("--delimiter must be a single character")
    if mode == "excel" and escape_formulas:
        raise ValueError("--escape-formulas only applies to --mode values")
    full = _target(wb, path, overwrite, (".csv",))
    tmp = _temp_beside(full)
    try:
        if mode == "excel":
            app = wb.Application
            ws.Copy()
            copy = app.ActiveWorkbook
            try:
                disable_autosave(copy)
                copy.SaveAs(Filename=tmp, FileFormat=XL_CSV_UTF8, Local=True)
            finally:
                copy.Close(False)
                copy = None
            _publish(tmp, full, overwrite, allow_empty=True)
            return _result(full, "csv", "excel-saveas", sheet=ws.Name, mode=mode)
        used = ws.UsedRange
        empty = int(ws.Application.WorksheetFunction.CountA(used)) == 0
        rows = []
        if not empty:
            last_row = int(used.Row) + int(used.Rows.Count) - 1
            last_col = int(used.Column) + int(used.Columns.Count) - 1
            rows = normalize_2d(ws.Range(ws.Cells(1, 1), ws.Cells(last_row, last_col)).Value)
        with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=delimiter)
            for row in rows:
                cells = ["" if v is None else v for v in row]
                if escape_formulas:
                    cells = [_escape_formula_text(v) for v in cells]
                writer.writerow(cells)
        _publish(tmp, full, overwrite, allow_empty=True)
    finally:
        _discard(tmp)
    return _result(full, "csv", "excel-values+python-csv", sheet=ws.Name, mode=mode, rows=len(rows))


def export_copy(wb, path: str, overwrite: bool = False) -> dict:
    """Write a copy of the current in-memory workbook, converting format by extension."""
    full = _target(wb, path, overwrite, WORKBOOK_EXTENSIONS)
    src_ext = os.path.splitext(wb.Name)[1].lower() or ".xlsx"
    if src_ext not in WORKBOOK_EXTENSIONS:
        src_ext = ".xlsx"
    dst_ext = os.path.splitext(full)[1].lower()
    tmp_src = os.path.splitext(_temp_beside(full))[0] + "-src" + src_ext
    tmp_dst = _temp_beside(full)
    other = None
    try:
        wb.SaveCopyAs(tmp_src)
        if src_ext == dst_ext:
            os.replace(tmp_src, tmp_dst)
        else:
            app = wb.Application
            other = app.Workbooks.Open(Filename=tmp_src, UpdateLinks=0, ReadOnly=True, AddToMru=False)
            disable_autosave(other)
            other.SaveAs(Filename=tmp_dst, FileFormat=file_format_for(full))
            other.Close(False)
            other = None
        _publish(tmp_dst, full, overwrite)
    finally:
        if other is not None:
            try:
                other.Close(False)
            except Exception:
                pass
            other = None
        _discard(tmp_src)
        _discard(tmp_dst)
    extra = {} if src_ext == dst_ext else {"converted_from": src_ext.lstrip(".")}
    return _result(full, dst_ext.lstrip("."), "excel-com", **extra)


def recalculate(wb, full: bool = False) -> dict:
    """Recalculate formulas with Excel's calculation engine."""
    app = wb.Application
    if full:
        app.CalculateFullRebuild()
    else:
        app.CalculateFull()
    return {"recalculated": True, "mode": "full-rebuild" if full else "full"}
