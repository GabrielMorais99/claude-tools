"""Workbook-level operations: create and inspect."""

import os
import uuid

from cli_anything.excel.utils.excel_backend import WORKBOOK_EXTENSIONS, file_format_for


def new_workbook(xl, path: str, sheets=None, overwrite: bool = False) -> dict:
    """Create a workbook file with the given sheet names using real Excel."""
    full = os.path.abspath(path)
    ext = os.path.splitext(full)[1].lower()
    if ext not in WORKBOOK_EXTENSIONS:
        raise ValueError(f"Use a workbook extension: {', '.join(WORKBOOK_EXTENSIONS)}")
    if os.path.exists(full) and not overwrite:
        raise FileExistsError(f"File exists: {full} (use --overwrite)")
    folder = os.path.dirname(full)
    if folder and not os.path.isdir(folder):
        raise FileNotFoundError(f"Folder does not exist: {folder}")
    names = [s for s in (sheets or []) if s]
    if len({n.lower() for n in names}) != len(names):
        raise ValueError("Sheet names must be unique (case-insensitive)")
    from cli_anything.excel.core.sheets import validate_sheet_name

    names = [validate_sheet_name(n) for n in names]
    fmt = file_format_for(full)
    tmp = os.path.join(folder or ".", f".~new-{uuid.uuid4().hex[:8]}{ext}")
    from cli_anything.excel.core import history
    from cli_anything.excel.core.export import publish_file

    entry = None
    try:
        result = _build_new(xl, tmp, fmt, names)
        if overwrite and os.path.exists(full):
            history.assert_not_locked(full)
            entry = history.snapshot(full, reason="overwritten by workbook new")
        try:
            publish_file(tmp, full, overwrite)
        except Exception:
            if entry:
                history.drop_latest(full, entry["file"])
            raise
        history.commit(full)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    result["path"] = full
    result["name"] = os.path.basename(full)
    return result


def _build_new(xl, tmp: str, fmt: int, names: list) -> dict:
    """Create the workbook in Excel and save it to tmp; always closes it."""
    wb = xl.add_workbook()
    try:
        while wb.Worksheets.Count > max(1, len(names)):
            wb.Worksheets(wb.Worksheets.Count).Delete()
        while wb.Worksheets.Count < len(names):
            wb.Worksheets.Add(wb.Worksheets(1))
        for i, name in enumerate(names, start=1):
            wb.Worksheets(i).Name = name
        wb.Worksheets(1).Activate()
        wb.SaveAs(Filename=tmp, FileFormat=fmt)
        if int(wb.FileFormat) != fmt:
            raise RuntimeError(f"Excel saved format {wb.FileFormat}, expected {fmt}")
        return workbook_info(wb)
    finally:
        try:
            wb.Close(False)
        except Exception:
            pass
        wb = None


def sheet_summary(ws) -> dict:
    """Name, position, visibility and used range of one worksheet."""
    used = ws.UsedRange
    address = used.Address.replace("$", "")
    rows = int(used.Rows.Count)
    cols = int(used.Columns.Count)
    empty = int(ws.Application.WorksheetFunction.CountA(used)) == 0
    return {
        "name": ws.Name,
        "index": int(ws.Index),
        "visible": int(ws.Visible) == -1,
        "used_range": None if empty else address,
        "rows": 0 if empty else rows,
        "cols": 0 if empty else cols,
        "tables": int(ws.ListObjects.Count),
        "charts": int(ws.ChartObjects().Count),
    }


def workbook_info(wb) -> dict:
    """Full introspection of a workbook: sheets, names, active sheet, state."""
    sheets = [sheet_summary(ws) for ws in wb.Worksheets]
    names = []
    for n in wb.Names:
        try:
            names.append({"name": n.Name, "refers_to": n.RefersTo, "visible": bool(n.Visible)})
        except Exception:
            continue
    try:
        active = wb.ActiveSheet.Name
    except Exception:
        active = None
    path = os.path.join(wb.Path, wb.Name) if wb.Path else wb.Name
    return {
        "path": path,
        "name": wb.Name,
        "format": os.path.splitext(wb.Name)[1].lower().lstrip("."),
        "read_only": bool(wb.ReadOnly),
        "active_sheet": active,
        "sheet_count": len(sheets),
        "sheets": sheets,
        "names": names,
        "has_macros": bool(wb.HasVBProject) if hasattr(wb, "HasVBProject") else None,
    }
