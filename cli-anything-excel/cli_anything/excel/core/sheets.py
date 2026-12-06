"""Worksheet management: list, add, rename, delete, activate."""

import re

from cli_anything.excel.core.workbook import sheet_summary

_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


def validate_sheet_name(name: str) -> str:
    """Apply Excel's sheet-name rules and return the cleaned name."""
    if name is None or not str(name).strip():
        raise ValueError("Sheet name cannot be empty")
    name = str(name).strip()
    if len(name) > 31:
        raise ValueError(f"Sheet name '{name}' is longer than 31 characters")
    if _INVALID_SHEET_CHARS.search(name):
        raise ValueError(f"Sheet name '{name}' contains one of: [ ] : * ? / \\")
    if name.startswith("'") or name.endswith("'"):
        raise ValueError("Sheet name cannot start or end with an apostrophe")
    if name.lower() == "history":
        raise ValueError("'History' is reserved by Excel")
    return name


def _find(wb, name: str):
    for ws in wb.Worksheets:
        if ws.Name.lower() == str(name).lower():
            return ws
    names = ", ".join(ws.Name for ws in wb.Worksheets)
    raise ValueError(f"Sheet '{name}' not found. Sheets: {names}")


def _exists(wb, name: str) -> bool:
    return any(ws.Name.lower() == name.lower() for ws in wb.Worksheets)


def list_sheets(wb) -> list:
    """Summaries of every worksheet in order."""
    return [sheet_summary(ws) for ws in wb.Worksheets]


def add_sheet(wb, name: str, after: str = None, before: str = None) -> dict:
    """Add a worksheet (at the end by default)."""
    name = validate_sheet_name(name)
    if _exists(wb, name):
        raise ValueError(f"Sheet '{name}' already exists")
    if after and before:
        raise ValueError("Use either --after or --before, not both")
    if before:
        ws = wb.Worksheets.Add(_find(wb, before))
    else:
        target = _find(wb, after) if after else wb.Worksheets(wb.Worksheets.Count)
        ws = insert_after(wb, target)
    ws.Name = name
    return sheet_summary(ws)


def insert_after(wb, target):
    """Add a worksheet right after target.

    Worksheets.Add ignores its After argument under win32com dynamic dispatch,
    so only the positional Before argument is used: insert before the next
    sheet, or, when target is last, insert before it and move target ahead.
    """
    index = int(target.Index)
    if index < int(wb.Sheets.Count):
        return wb.Worksheets.Add(wb.Sheets(index + 1))
    ws = wb.Worksheets.Add(target)
    target.Move(ws)
    return ws


def rename_sheet(wb, old: str, new: str) -> dict:
    """Rename a worksheet."""
    new = validate_sheet_name(new)
    ws = _find(wb, old)
    if new.lower() != ws.Name.lower() and _exists(wb, new):
        raise ValueError(f"Sheet '{new}' already exists")
    previous = ws.Name
    ws.Name = new
    return {"renamed": previous, "to": ws.Name}


def delete_sheet(wb, name: str) -> dict:
    """Delete a worksheet; refuses to delete the last visible one."""
    ws = _find(wb, name)
    visible = [s for s in wb.Worksheets if int(s.Visible) == -1]
    if int(ws.Visible) == -1 and len(visible) <= 1:
        raise ValueError("Cannot delete the only visible sheet")
    deleted = ws.Name
    ws.Application.DisplayAlerts = False
    ws.Delete()
    return {"deleted": deleted, "remaining": [s.Name for s in wb.Worksheets]}


def activate_sheet(wb, name: str) -> dict:
    """Make a worksheet the active one (saved with the file)."""
    ws = _find(wb, name)
    ws.Activate()
    return {"active_sheet": ws.Name}
