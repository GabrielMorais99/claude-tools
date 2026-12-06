"""Cell formatting, column sizing and freeze panes."""

from cli_anything.excel.core.values import bgr_to_hex, parse_color
from cli_anything.excel.utils.excel_backend import get_property, put_property

H_ALIGN = {"left": -4131, "center": -4108, "right": -4152, "general": 1}
BORDER_WEIGHTS = {"thin": 2, "medium": -4138, "thick": 4}


def validate_format(bold=None, italic=None, font_size=None, font_color=None, fill=None,
                    number_format=None, align=None, wrap=None, border=None) -> None:
    """Validate every formatting option without touching Excel."""
    if all(v is None for v in (bold, italic, font_size, font_color, fill, number_format, align, wrap, border)):
        raise ValueError("No formatting option given (see --help)")
    if font_size is not None and not 1 <= float(font_size) <= 409:
        raise ValueError("Font size must be between 1 and 409")
    if font_color is not None:
        parse_color(font_color)
    if fill is not None and str(fill).lower() != "none":
        parse_color(fill)
    if align is not None and str(align).lower() not in H_ALIGN:
        raise ValueError(f"--align must be one of: {', '.join(H_ALIGN)}")
    if border is not None and str(border).lower() not in ("none", *BORDER_WEIGHTS):
        raise ValueError("--border must be none, thin, medium or thick")
    if number_format is not None and not str(number_format).strip():
        raise ValueError("--number-format cannot be empty")


def apply_format(
    ws,
    address: str,
    bold=None,
    italic=None,
    font_size=None,
    font_color=None,
    fill=None,
    number_format=None,
    align=None,
    wrap=None,
    border=None,
) -> dict:
    """Apply any combination of formatting options to a range.

    The number format goes first: it is the only option Excel itself may reject,
    so a rejection happens before anything else has changed.
    """
    validate_format(bold, italic, font_size, font_color, fill, number_format, align, wrap, border)
    font_rgb = parse_color(font_color) if font_color is not None else None
    fill_none = fill is not None and str(fill).lower() == "none"
    fill_rgb = parse_color(fill) if fill is not None and not fill_none else None
    rng = ws.Range(address)
    applied = {}
    if number_format is not None:
        put_property(rng, "NumberFormat", number_format)
        applied["number_format"] = get_property(rng, "NumberFormat")
    if bold is not None:
        rng.Font.Bold = bool(bold)
        applied["bold"] = bool(bold)
    if italic is not None:
        rng.Font.Italic = bool(italic)
        applied["italic"] = bool(italic)
    if font_size is not None:
        rng.Font.Size = float(font_size)
        applied["font_size"] = float(font_size)
    if font_color is not None:
        rng.Font.Color = font_rgb
        applied["font_color"] = bgr_to_hex(rng.Font.Color)
    if fill is not None:
        if fill_none:
            rng.Interior.Pattern = -4142
            applied["fill"] = None
        else:
            rng.Interior.Color = fill_rgb
            applied["fill"] = bgr_to_hex(rng.Interior.Color)
    if align is not None:
        key = str(align).lower()
        rng.HorizontalAlignment = H_ALIGN[key]
        applied["align"] = key
    if wrap is not None:
        rng.WrapText = bool(wrap)
        applied["wrap"] = bool(wrap)
    if border is not None:
        key = str(border).lower()
        if key == "none":
            rng.Borders.LineStyle = -4142
        elif key in BORDER_WEIGHTS:
            rng.Borders.LineStyle = 1
            rng.Borders.Weight = BORDER_WEIGHTS[key]
        applied["border"] = key
    return {"sheet": ws.Name, "address": rng.Address.replace("$", ""), "applied": applied}


def autofit(ws, address: str = None) -> dict:
    """Autofit the columns of a range (or of the used range)."""
    rng = ws.Range(address) if address else ws.UsedRange
    rng.Columns.AutoFit()
    return {"sheet": ws.Name, "autofit": rng.Address.replace("$", "")}


def column_width(ws, columns: str, width: float) -> dict:
    """Set the width of columns, e.g. 'A' or 'B:D'."""
    if not 0 <= float(width) <= 255:
        raise ValueError("Column width must be between 0 and 255")
    spec = columns if ":" in columns else f"{columns}:{columns}"
    ws.Range(spec).ColumnWidth = float(width)
    return {"sheet": ws.Name, "columns": spec, "width": float(width)}


def freeze_panes(ws, cell: str = None) -> dict:
    """Freeze rows above and columns left of cell; no cell unfreezes."""
    ws.Activate()
    window = ws.Application.ActiveWindow
    if window is None:
        raise RuntimeError("Excel has no window for this workbook; cannot freeze panes")
    window.FreezePanes = False
    if cell:
        window.ScrollRow = 1
        window.ScrollColumn = 1
        ws.Range(cell).Select()
        window.FreezePanes = True
    return {"sheet": ws.Name, "frozen_at": cell}
