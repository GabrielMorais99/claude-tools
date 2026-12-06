"""Reading and writing cell ranges through Excel's own object model."""

from cli_anything.excel.core.values import (
    _parse_number,
    coerce_value,
    normalize_2d,
    rectangularize,
)

DEFAULT_MAX_CELLS = 10000
_CLEAR_MODES = ("all", "contents", "formats")


def _address(rng) -> str:
    return rng.Address.replace("$", "")


def block_range(ws, anchor: str, height: int, width: int):
    """Range of height x width cells whose top-left is the first cell of anchor.

    Built from Cells(row, col) because parameterized properties such as Resize
    and Offset are not callable through win32com dynamic dispatch.
    """
    first = ws.Range(anchor)
    row, col = int(first.Row), int(first.Column)
    if row + height - 1 > int(ws.Rows.Count) or col + width - 1 > int(ws.Columns.Count):
        raise ValueError(f"Block of {height}x{width} at {anchor} goes past the sheet limits")
    return ws.Range(ws.Cells(row, col), ws.Cells(row + height - 1, col + width - 1))


def get_range(ws, address: str, formulas: bool = False, max_cells: int = DEFAULT_MAX_CELLS) -> dict:
    """Read values (as Excel calculated them) and optionally formulas."""
    rng = ws.Range(address)
    rows, cols = int(rng.Rows.Count), int(rng.Columns.Count)
    if rows * cols > max_cells:
        raise ValueError(
            f"Range {_address(rng)} has {rows * cols} cells (limit {max_cells}). "
            "Narrow the range or raise --max-cells."
        )
    result = {
        "sheet": ws.Name,
        "address": _address(rng),
        "rows": rows,
        "cols": cols,
        "values": normalize_2d(rng.Value),
    }
    if formulas:
        mask = _formula_mask(ws, rng, rows, cols)
        raw = normalize_2d(rng.Formula)
        result["formulas"] = [
            [raw[r][c] if mask[r][c] else None for c in range(cols)] for r in range(rows)
        ]
    return result


def _formula_mask(ws, rng, rows: int, cols: int):
    """Which cells really hold formulas (text such as '=abc' does not count)."""
    mask = [[False] * cols for _ in range(rows)]
    has = rng.HasFormula
    if has is False:
        return mask
    if has is True:
        return [[True] * cols for _ in range(rows)]
    xl_cell_type_formulas = -4123
    try:
        areas = rng.SpecialCells(xl_cell_type_formulas).Areas
    except Exception:
        return mask
    top, left = int(rng.Row), int(rng.Column)
    for i in range(1, int(areas.Count) + 1):
        area = areas.Item(i)
        r0, c0 = int(area.Row) - top, int(area.Column) - left
        for r in range(int(area.Rows.Count)):
            for c in range(int(area.Columns.Count)):
                if 0 <= r0 + r < rows and 0 <= c0 + c < cols:
                    mask[r0 + r][c0 + c] = True
        area = None
    return mask


def used_range(ws) -> dict:
    """Address and size of the used range of a worksheet."""
    used = ws.UsedRange
    empty = int(ws.Application.WorksheetFunction.CountA(used)) == 0
    return {
        "sheet": ws.Name,
        "address": None if empty else _address(used),
        "rows": 0 if empty else int(used.Rows.Count),
        "cols": 0 if empty else int(used.Columns.Count),
    }


def set_value(ws, address: str, raw, kind: str = "auto") -> dict:
    """Set every cell of a range to one value, typed by coerce_value()."""
    rng = ws.Range(address)
    value, mode = coerce_value(raw, kind)
    if mode == "formula":
        rng.Formula = value
    elif mode == "formula-local":
        rng.FormulaLocal = value
    elif mode == "text":
        rng.NumberFormat = "@"
        rng.Value = value
    else:
        rng.Value = value
    rng.Calculate()
    return {
        "sheet": ws.Name,
        "address": _address(rng),
        "mode": mode,
        "input": raw,
        "values": normalize_2d(rng.Value),
    }


def _prepare_cell(value, formulas: bool):
    """Protect strings Excel would silently convert (numbers, leading zeros)."""
    if isinstance(value, str):
        if value.startswith("="):
            return value if formulas else "'" + value
        if _parse_number(value) is not None:
            return "'" + value
    return value


def write_block(ws, anchor: str, data, formulas: bool = False) -> dict:
    """Write a 2D block whose top-left cell is anchor; returns the written range."""
    rows = rectangularize(data)
    height, width = len(rows), len(rows[0])
    target = block_range(ws, anchor, height, width)
    target.Value = tuple(tuple(_prepare_cell(v, formulas) for v in row) for row in rows)
    target.Calculate()
    return {
        "sheet": ws.Name,
        "address": _address(target),
        "rows": height,
        "cols": width,
    }


def append_rows(ws, data, formulas: bool = False) -> dict:
    """Append rows below the last used row of the worksheet (column A anchored)."""
    info = used_range(ws)
    if info["address"] is None:
        next_row = 1
    else:
        used = ws.UsedRange
        next_row = int(used.Row) + int(used.Rows.Count)
    return write_block(ws, f"A{next_row}", data, formulas=formulas)


def clear_range(ws, address: str, what: str = "all") -> dict:
    """Clear contents, formats or both."""
    if what not in _CLEAR_MODES:
        raise ValueError(f"--what must be one of: {', '.join(_CLEAR_MODES)}")
    rng = ws.Range(address)
    if what == "all":
        rng.Clear()
    elif what == "contents":
        rng.ClearContents()
    else:
        rng.ClearFormats()
    return {"sheet": ws.Name, "address": _address(rng), "cleared": what}


def find_values(ws, text: str, address: str = None, whole: bool = False, limit: int = 100,
                literal: bool = True) -> dict:
    """Find cells whose value contains (or equals) text, row by row.

    With literal (default) the wildcards * ? ~ are matched as plain characters.
    """
    scope = ws.Range(address) if address else ws.UsedRange
    xl_values, xl_part, xl_whole, xl_by_rows, xl_next = -4163, 2, 1, 1, 1
    what = text
    if literal:
        what = text.replace("~", "~~").replace("*", "~*").replace("?", "~?")
    last = scope.Cells(int(scope.Rows.Count), int(scope.Columns.Count))
    first = scope.Find(What=what, After=last, LookIn=xl_values, LookAt=(xl_whole if whole else xl_part),
                       SearchOrder=xl_by_rows, SearchDirection=xl_next, MatchCase=False,
                       MatchByte=False, SearchFormat=False)
    hits = []
    if first is not None:
        first_addr = first.Address
        cell = first
        while cell is not None and len(hits) < limit:
            hits.append({"address": _address(cell), "value": normalize_2d(cell.Value)[0][0]})
            cell = scope.FindNext(cell)
            if cell is None or cell.Address == first_addr:
                break
    return {"sheet": ws.Name, "query": text, "count": len(hits), "matches": hits}
