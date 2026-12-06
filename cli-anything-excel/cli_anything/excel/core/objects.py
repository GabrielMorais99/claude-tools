"""Excel tables (ListObjects) and charts (ChartObjects)."""

import re

CHART_TYPES = {
    "column": 51,
    "stacked-column": 52,
    "bar": 57,
    "line": 4,
    "line-markers": 65,
    "pie": 5,
    "doughnut": -4120,
    "area": 1,
    "scatter": -4169,
}
_TABLE_NAME_RE = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.]{0,254}$")


def create_table(ws, address: str, name: str = None, headers: bool = True, style: str = None) -> dict:
    """Convert a range into an Excel table."""
    if name is not None and (not _TABLE_NAME_RE.match(name) or re.match(r"^[A-Za-z]{1,3}[0-9]+$", name)):
        raise ValueError(f"Invalid table name '{name}' (letters, digits, '_' and '.', no spaces)")
    import pythoncom

    xl_src_range, xl_yes, xl_no = 1, 1, 2
    lo = ws.ListObjects.Add(xl_src_range, ws.Range(address), pythoncom.Missing, xl_yes if headers else xl_no)
    if name:
        lo.Name = name
    if style:
        lo.TableStyle = style
    return table_info(lo, ws)


def table_info(lo, ws) -> dict:
    """Describe one table."""
    headers = []
    try:
        headers = [c.Name for c in lo.ListColumns]
    except Exception:
        pass
    try:
        style = lo.TableStyle.Name
    except Exception:
        style = None
    return {
        "name": lo.Name,
        "sheet": ws.Name,
        "address": lo.Range.Address.replace("$", ""),
        "columns": headers,
        "data_rows": int(lo.ListRows.Count),
        "style": style,
    }


def list_tables(wb) -> list:
    """Every table in the workbook."""
    return [table_info(lo, ws) for ws in wb.Worksheets for lo in ws.ListObjects]


def add_chart(
    ws,
    source: str,
    chart_type: str = "column",
    title: str = None,
    anchor: str = None,
    width: float = 480,
    height: float = 288,
    name: str = None,
) -> dict:
    """Add an embedded chart fed by source, placed at anchor (default: right of data)."""
    key = chart_type.lower()
    if key not in CHART_TYPES:
        raise ValueError(f"Unknown chart type '{chart_type}'. Use: {', '.join(CHART_TYPES)}")
    src = ws.Range(source)
    if anchor:
        pos = ws.Range(anchor)
    else:
        used = ws.UsedRange
        right = max(
            int(src.Column) + int(src.Columns.Count) - 1,
            int(used.Column) + int(used.Columns.Count) - 1,
        )
        pos = ws.Cells(int(src.Row), right + 2)
    co = ws.ChartObjects().Add(float(pos.Left), float(pos.Top), float(width), float(height))
    chart = co.Chart
    chart.SetSourceData(src)
    chart.ChartType = CHART_TYPES[key]
    if title:
        chart.HasTitle = True
        chart.ChartTitle.Text = title
    if name:
        co.Name = name
    return chart_info(co, ws)


def chart_info(co, ws) -> dict:
    """Describe one embedded chart."""
    chart = co.Chart
    title = None
    try:
        if chart.HasTitle:
            title = chart.ChartTitle.Text
    except Exception:
        pass
    type_name = next((k for k, v in CHART_TYPES.items() if v == int(chart.ChartType)), str(chart.ChartType))
    return {
        "name": co.Name,
        "sheet": ws.Name,
        "type": type_name,
        "title": title,
        "series": int(chart.SeriesCollection().Count),
        "top_left": co.TopLeftCell.Address.replace("$", ""),
    }


def list_charts(wb) -> list:
    """Every embedded chart in the workbook."""
    return [chart_info(co, ws) for ws in wb.Worksheets for co in ws.ChartObjects()]
