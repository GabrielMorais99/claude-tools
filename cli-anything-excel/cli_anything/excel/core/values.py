"""Pure helpers for references, value coercion and COM value normalization.

Nothing in this module touches Excel, so it is fully unit-testable.
"""

import csv
import datetime as _dt
import decimal
import io
import json
import os
import re

from cli_anything.excel.utils.excel_backend import CELL_ERROR_CODES

_CELL = r"\$?[A-Za-z]{1,3}\$?[0-9]{1,7}"
_COL = r"\$?[A-Za-z]{1,3}"
_ROW = r"\$?[0-9]{1,7}"
_A1_RE = re.compile(
    rf"^(?:{_CELL}(?::{_CELL})?|{_COL}:{_COL}|{_ROW}:{_ROW})$"
)
_NAME_RE = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.\\]*$")
_INT_RE = re.compile(r"^[+-]?[0-9]+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:[0-9]+\.[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$|^[+-]?[0-9]+[eE][+-]?[0-9]+$")

VALUE_KINDS = ("auto", "text", "number", "formula", "formula-local", "bool")


def split_ref(ref: str):
    """Split 'Sheet!A1:B2' or "'My Sheet'!A1" into (sheet or None, address).

    Raises ValueError for empty or malformed references.
    """
    if ref is None or not str(ref).strip():
        raise ValueError("Empty range reference")
    ref = str(ref).strip()
    sheet = None
    if "!" in ref:
        sheet, addr = ref.rsplit("!", 1)
        if sheet.startswith("'") and sheet.endswith("'") and len(sheet) >= 2:
            sheet = sheet[1:-1].replace("''", "'")
        if not sheet:
            raise ValueError(f"Missing sheet name in reference '{ref}'")
    else:
        addr = ref
    if not is_valid_address(addr):
        raise ValueError(
            f"Invalid range address '{addr}'. Use A1 notation (A1, A1:C10, A:A, 1:3) "
            "or a defined name."
        )
    return sheet, addr


def is_valid_address(addr: str) -> bool:
    """True for A1-style addresses or plausible defined names."""
    if not addr:
        return False
    if _A1_RE.match(addr):
        return True
    return bool(_NAME_RE.match(addr)) and not _looks_like_cell(addr)


def _looks_like_cell(text: str) -> bool:
    """True when text resembles a cell address (e.g. 'AB12'), which is not a valid name."""
    return bool(re.match(r"^[A-Za-z]{1,3}[0-9]+$", text))


def column_letter(index: int) -> str:
    """1 -> 'A', 27 -> 'AA'."""
    if index < 1:
        raise ValueError("Column index must be >= 1")
    letters = ""
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def coerce_value(raw, kind: str = "auto"):
    """Convert CLI text into (value, mode) where mode is value|text|formula|formula-local.

    auto: '=...' is a formula, integers without leading zeros and decimals become
    numbers, 'true'/'false' become booleans, everything else stays text.
    """
    if kind not in VALUE_KINDS:
        raise ValueError(f"Unknown value type '{kind}'. Use one of: {', '.join(VALUE_KINDS)}")
    if raw is None:
        return None, "value"
    if not isinstance(raw, str):
        return raw, "value"
    text = raw
    if kind == "text":
        return text, "text"
    if kind == "formula":
        if not text.startswith("="):
            text = "=" + text
        return text, "formula"
    if kind == "formula-local":
        if not text.startswith("="):
            text = "=" + text
        return text, "formula-local"
    if kind == "bool":
        low = text.strip().lower()
        if low in ("true", "1", "yes", "sim", "verdadeiro"):
            return True, "value"
        if low in ("false", "0", "no", "nao", "não", "falso"):
            return False, "value"
        raise ValueError(f"'{raw}' is not a boolean")
    if kind == "number":
        number = _parse_number(text)
        if number is None:
            raise ValueError(f"'{raw}' is not a number (use '.' as decimal separator)")
        return number, "value"
    if text.startswith("="):
        return text, "formula"
    stripped = text.strip()
    if stripped.lower() in ("true", "false"):
        return stripped.lower() == "true", "value"
    number = _parse_number(stripped)
    if number is not None and not _has_significant_leading_zero(stripped):
        return number, "value"
    return text, "text" if number is not None else "value"


def _parse_number(text: str):
    """Parse an int/float literal using '.' as decimal separator; None if not numeric."""
    text = text.strip()
    if _INT_RE.match(text):
        return int(text)
    if _FLOAT_RE.match(text):
        return float(text)
    return None


def _has_significant_leading_zero(text: str) -> bool:
    """'007' or '-012' keep their zeros (codes, ZIPs); '0', '0.5' do not."""
    body = text.lstrip("+-")
    return len(body) > 1 and body[0] == "0" and body[1].isdigit()


def convert_cell(value):
    """Convert one COM cell value into a JSON-friendly Python value."""
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        if value in CELL_ERROR_CODES:
            return CELL_ERROR_CODES[value]
        return value
    if isinstance(value, decimal.Decimal):
        value = float(value)
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 2 ** 53:
            return int(value)
        return value
    if isinstance(value, _dt.datetime):
        naive = value.replace(tzinfo=None)
        if naive.time() == _dt.time(0, 0):
            return naive.date().isoformat()
        return naive.isoformat()
    return value


def normalize_2d(value):
    """Turn a COM Range.Value (scalar or tuple of tuples) into a list of lists."""
    if isinstance(value, (tuple, list)):
        rows = []
        for row in value:
            if isinstance(row, (tuple, list)):
                rows.append([convert_cell(v) for v in row])
            else:
                rows.append([convert_cell(row)])
        return rows
    return [[convert_cell(value)]]


def rectangularize(rows):
    """Pad ragged rows with None so every row has the same width.

    Raises ValueError if the data is not a non-empty list of rows.
    """
    if not isinstance(rows, list) or not rows:
        raise ValueError("Data must be a non-empty list of rows")
    norm = []
    for row in rows:
        if isinstance(row, list):
            norm.append(list(row))
        elif isinstance(row, dict):
            raise ValueError("Rows must be lists, not objects (use load_data for records)")
        else:
            norm.append([row])
    width = max(len(r) for r in norm)
    if width == 0:
        raise ValueError("Data rows are empty")
    for r in norm:
        r.extend([None] * (width - len(r)))
    return norm


def records_to_rows(records):
    """Convert a list of JSON objects into [header, *rows] preserving key order."""
    headers = []
    for rec in records:
        if not isinstance(rec, dict):
            raise ValueError("Mixed records: every item must be an object")
        for k in rec:
            if k not in headers:
                headers.append(k)
    return [headers] + [[rec.get(h) for h in headers] for rec in records]


def parse_json_data(text: str):
    """Parse JSON text into a rectangular 2D list (accepts rows or records)."""
    try:
        data = json.loads(text)
    except json.JSONDecodeError as e:
        raise ValueError(f"Invalid JSON data: {e}")
    if isinstance(data, list) and data and all(isinstance(r, dict) for r in data):
        data = records_to_rows(data)
    if isinstance(data, list) and data and not isinstance(data[0], list) and not isinstance(data[0], dict):
        data = [data]
    return rectangularize(data)


def parse_csv_data(text: str, delimiter: str = None, coerce: bool = True):
    """Parse CSV text into a rectangular 2D list, auto-detecting ',' or ';'."""
    if text.startswith("﻿"):
        text = text[1:]
    if delimiter is None:
        sample = text[:4096]
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
        except csv.Error:
            delimiter = ","
    rows = [row for row in csv.reader(io.StringIO(text), delimiter=delimiter)]
    if coerce:
        rows = [[_coerce_csv_cell(c) for c in row] for row in rows]
    return rectangularize(rows)


def _coerce_csv_cell(cell: str):
    """CSV cells: empty -> None, numbers -> numbers, everything else stays text."""
    if cell == "":
        return None
    value, mode = coerce_value(cell, "auto")
    if mode == "formula":
        return cell
    return value


def load_data_file(path: str, delimiter: str = None):
    """Load a .json or .csv file into a rectangular 2D list."""
    if not os.path.exists(path):
        raise FileNotFoundError(f"Data file not found: {path}")
    ext = os.path.splitext(path)[1].lower()
    with open(path, "r", encoding="utf-8-sig") as f:
        text = f.read()
    if ext == ".json":
        return parse_json_data(text)
    if ext in (".csv", ".txt", ".tsv"):
        return parse_csv_data(text, delimiter=("\t" if ext == ".tsv" and delimiter is None else delimiter))
    raise ValueError(f"Unsupported data file '{ext}'. Use .json or .csv")


def parse_color(text: str) -> int:
    """Parse '#RRGGBB', 'RRGGBB' or a basic color name into Excel's BGR integer."""
    named = {
        "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "00B050",
        "blue": "0070C0", "yellow": "FFFF00", "orange": "FFC000", "gray": "808080",
        "grey": "808080", "lightgray": "D9D9D9", "lightgrey": "D9D9D9",
        "lightblue": "DDEBF7", "lightgreen": "E2EFDA", "lightyellow": "FFF2CC",
    }
    if text is None:
        raise ValueError("Empty color")
    key = text.strip().lower()
    hexstr = named.get(key, key.lstrip("#"))
    if not re.match(r"^[0-9a-fA-F]{6}$", hexstr):
        raise ValueError(f"Invalid color '{text}'. Use #RRGGBB or a name like red, lightgray")
    r, g, b = int(hexstr[0:2], 16), int(hexstr[2:4], 16), int(hexstr[4:6], 16)
    return r + (g << 8) + (b << 16)


def bgr_to_hex(value) -> str:
    """Convert Excel's BGR integer back into '#RRGGBB'."""
    value = int(value)
    r, g, b = value & 0xFF, (value >> 8) & 0xFF, (value >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"
