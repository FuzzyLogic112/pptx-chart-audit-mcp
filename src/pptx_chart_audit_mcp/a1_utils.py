"""Excel A1 cell/range parsing and numeric comparison helpers."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation

from openpyxl.utils.cell import column_index_from_string, get_column_letter

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_EXTERNAL_REF_RE = re.compile(r"\[[^\]]+\]")


@dataclass(frozen=True)
class ParsedCellRef:
    """Normalized single-cell reference."""

    sheet: str | None
    cell: str  # Canonical without '$', uppercase column, e.g. 'B7'
    col: int
    row: int

    def format_location(self, fallback_sheet: str | None = None) -> str:
        sheet_name = self.sheet if self.sheet is not None else fallback_sheet
        if sheet_name:
            return f"{format_sheet_prefix(sheet_name)}!{self.cell}"
        return self.cell


@dataclass(frozen=True)
class ParsedRangeRef:
    """Normalized 1D Excel range reference (single cell, column slice, or row slice)."""

    sheet: str
    cells: tuple[str, ...]  # Ordered canonical cell coordinates like ('B2', 'B3', ...)


def format_sheet_prefix(sheet_name: str) -> str:
    """Quote a worksheet name if it contains spaces or special characters."""
    if re.match(r"^[A-Za-z0-9_.\u4e00-\u9fff]+$", sheet_name):
        return sheet_name
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def split_sheet_and_ref(raw_ref: str) -> tuple[str | None, str]:
    """Split an Excel reference like `'Sales 2026'!$B$2:$B$7` into `(sheet, ref)`."""
    text = raw_ref.strip()
    if not text:
        raise ValueError("Empty Excel reference.")
    if text.startswith("="):
        text = text[1:].strip()

    if text.startswith("'"):
        idx = 1
        chars: list[str] = []
        closed = False
        while idx < len(text):
            ch = text[idx]
            if ch == "'":
                if idx + 1 < len(text) and text[idx + 1] == "'":
                    chars.append("'")
                    idx += 2
                    continue
                closed = True
                idx += 1
                break
            chars.append(ch)
            idx += 1
        if not closed or idx >= len(text) or text[idx] != "!":
            raise ValueError(f"Malformed quoted sheet reference: {raw_ref!r}")
        return "".join(chars), text[idx + 1 :].strip()

    if "!" in text:
        sheet_part, ref_part = text.split("!", 1)
        return sheet_part.strip(), ref_part.strip()

    return None, text


def parse_single_cell_ref(raw_ref: str, default_sheet: str | None = None) -> ParsedCellRef:
    """Parse a single A1 cell reference such as `B7`, `$B$7`, or `Sales!B7`."""
    if _EXTERNAL_REF_RE.search(raw_ref):
        raise ValueError(f"External workbook links are not supported: {raw_ref!r}")
    sheet, cell_part = split_sheet_and_ref(raw_ref)
    if ":" in cell_part or "," in cell_part:
        raise ValueError(f"Expected a single cell reference, got range/multi-area: {raw_ref!r}")
    match = _CELL_RE.match(cell_part)
    if not match:
        raise ValueError(f"Invalid Excel A1 cell coordinate: {raw_ref!r}")
    col_letters = match.group(1).upper()
    row_num = int(match.group(2))
    col_num = column_index_from_string(col_letters)
    effective_sheet = sheet if sheet is not None else default_sheet
    return ParsedCellRef(
        sheet=effective_sheet,
        cell=f"{col_letters}{row_num}",
        col=col_num,
        row=row_num,
    )


def parse_chart_1d_range(formula: str) -> ParsedRangeRef:
    """Parse a chart series formula (e.g., `Sheet1!$B$2:$B$7`) into ordered cell coordinates.

    Supports single cells, vertical 1D column ranges, and horizontal 1D row ranges.
    Rejects external workbook links, multi-area unions, and 2D rectangular areas.
    """
    text = formula.strip()
    if not text:
        raise ValueError("Chart formula is empty.")
    if _EXTERNAL_REF_RE.search(text):
        raise ValueError(f"Chart formula references an external workbook: {formula!r}")
    sheet, ref_part = split_sheet_and_ref(text)
    # Commas in a quoted sheet name are legal; only the reference component
    # can contain a multi-area union.
    unquoted_sheet_union = sheet and "," in sheet and not text.lstrip("=").lstrip().startswith("'")
    if "," in ref_part or text.startswith("(") or unquoted_sheet_union:
        raise ValueError(f"Non-contiguous multi-area chart formula is unsupported: {formula!r}")
    if not sheet:
        raise ValueError(f"Chart formula is missing worksheet name: {formula!r}")

    if ":" not in ref_part:
        cell = parse_single_cell_ref(ref_part)
        return ParsedRangeRef(sheet=sheet, cells=(cell.cell,))

    start_raw, end_raw = ref_part.split(":", 1)
    start = parse_single_cell_ref(start_raw)
    end = parse_single_cell_ref(end_raw)

    if start.col == end.col:
        step = 1 if end.row >= start.row else -1
        col_str = get_column_letter(start.col)
        cells = tuple(f"{col_str}{r}" for r in range(start.row, end.row + step, step))
        return ParsedRangeRef(sheet=sheet, cells=cells)

    if start.row == end.row:
        step = 1 if end.col >= start.col else -1
        cells = tuple(
            f"{get_column_letter(c)}{start.row}"
            for c in range(start.col, end.col + step, step)
        )
        return ParsedRangeRef(sheet=sheet, cells=cells)

    raise ValueError(f"2D rectangular range is unsupported for 1D chart series: {formula!r}")


def parse_numeric_value(raw: object) -> float | int | None:
    """Convert raw numeric value or numeric string into int/float; reject bool/NaN/inf."""
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, int):
        return raw
    if isinstance(raw, float):
        if not math.isfinite(raw):
            return None
        return int(raw) if raw.is_integer() else raw
    if isinstance(raw, Decimal):
        if not raw.is_finite():
            return None
        f_val = float(raw)
        return int(f_val) if f_val.is_integer() else f_val
    if isinstance(raw, str):
        stripped = raw.strip()
        if not stripped:
            return None
        try:
            dec = Decimal(stripped)
        except InvalidOperation:
            return None
        if not dec.is_finite():
            return None
        f_val = float(dec)
        return int(f_val) if f_val.is_integer() else f_val
    return None


def normalize_numeric_for_write(value: float | int) -> float | int:
    """Normalize a user-provided numeric value for Excel and chart XML writes."""
    if isinstance(value, bool):
        raise ValueError("Boolean values are not valid numeric chart values.")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError(f"Non-finite number is not allowed: {value!r}")
        return int(value) if value.is_integer() else value
    raise ValueError(f"Expected int or float, got {type(value).__name__}")


def format_numeric_for_xml(value: float | int) -> str:
    """Serialize a numeric value cleanly for OOXML `<c:v>`."""
    normalized = normalize_numeric_for_write(value)
    if isinstance(normalized, int):
        return str(normalized)
    # Use repr-like short float representation without scientific noise for standard decimals
    return format(Decimal(str(normalized)).normalize(), "f") if abs(normalized) >= 1e-6 and abs(normalized) < 1e15 else str(normalized)


def numbers_equal(a: float | int, b: float | int, tolerance: float = 1e-9) -> bool:
    """Compare two finite numeric values within tolerance."""
    return math.isclose(float(a), float(b), rel_tol=tolerance, abs_tol=tolerance)
