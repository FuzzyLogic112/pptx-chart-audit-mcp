"""Formula-aware Excel (.xlsx) inspection and style-preserving constant cell updates."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .a1_utils import (
    ParsedCellRef,
    format_sheet_prefix,
    normalize_numeric_for_write,
    parse_numeric_value,
    parse_single_cell_ref,
)
from .models import CellValueInfo

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class WorkbookAccessError(RuntimeError):
    """Raised when an Excel workbook cannot be opened or is encrypted/unsupported."""


def _check_ooxml_zip_bytes(data: bytes, label: str) -> None:
    if data.startswith(OLE2_MAGIC):
        raise WorkbookAccessError(
            f"{label} appears to be encrypted or legacy OLE2 format (unsupported in v0.1; only unencrypted OOXML is supported)."
        )
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise WorkbookAccessError(f"{label} is not a valid unencrypted OOXML (.xlsx/.pptx) zip package.")


def check_ooxml_file(path: Path, label: str) -> None:
    """Validate that a file exists and is an unencrypted OOXML zip archive."""
    if not path.exists():
        raise WorkbookAccessError(f"{label} does not exist: {path}")
    if not path.is_file():
        raise WorkbookAccessError(f"{label} is not a file: {path}")
    with path.open("rb") as fh:
        header = fh.read(8)
    if header.startswith(OLE2_MAGIC):
        raise WorkbookAccessError(
            f"{label} appears to be encrypted or legacy OLE2 format (unsupported in v0.1; only unencrypted OOXML is supported): {path}"
        )
    if not zipfile.is_zipfile(path):
        raise WorkbookAccessError(f"{label} is not a valid unencrypted OOXML archive: {path}")


class DualWorkbookReader:
    """Loads an .xlsx workbook in both formula mode and saved-value mode."""

    def __init__(self, source: Path | bytes, label: str = "Excel workbook") -> None:
        self.label = label
        if isinstance(source, Path):
            check_ooxml_file(source, label)
            raw_bytes = source.read_bytes()
        else:
            _check_ooxml_zip_bytes(source, label)
            raw_bytes = source

        self._raw_bytes = raw_bytes
        try:
            self._wb_formulas = load_workbook(io.BytesIO(raw_bytes), data_only=False)
            self._wb_values = load_workbook(io.BytesIO(raw_bytes), data_only=True)
        except Exception as exc:  # pragma: no cover - defensive guard
            raise WorkbookAccessError(f"Failed to read {label}: {exc}") from exc

    @property
    def sheetnames(self) -> list[str]:
        return list(self._wb_formulas.sheetnames)

    def resolve_cell_ref(
        self,
        raw_cell: str,
        explicit_sheet: str | None = None,
    ) -> tuple[ParsedCellRef | None, str | None, str | None]:
        """Resolve an external cell reference against available worksheets.

        Returns `(parsed_ref, error_code, error_message)`.
        """
        try:
            parsed = parse_single_cell_ref(raw_cell, default_sheet=explicit_sheet)
        except ValueError as exc:
            return None, "invalid_excel_cell_reference", str(exc)

        sheet = parsed.sheet
        if sheet is None:
            if len(self.sheetnames) == 1:
                sheet = self.sheetnames[0]
            else:
                return (
                    None,
                    "ambiguous_excel_sheet",
                    (
                        f"Worksheet name is required for cell {parsed.cell} because {self.label} "
                        f"contains multiple sheets: {self.sheetnames}."
                    ),
                )

        if sheet not in self.sheetnames:
            return (
                None,
                "excel_sheet_not_found",
                f"Worksheet {sheet!r} not found in {self.label}. Available sheets: {self.sheetnames}.",
            )

        resolved = ParsedCellRef(sheet=sheet, cell=parsed.cell, col=parsed.col, row=parsed.row)
        return resolved, None, None

    def read_cell(self, sheet: str, cell: str) -> CellValueInfo:
        """Read one cell, distinguishing constants from formulas and saved formula results."""
        if sheet not in self.sheetnames:
            return CellValueInfo(sheet=sheet, cell=cell, value=None, is_formula=False, value_source="missing")

        raw_formula_val: Any = self._wb_formulas[sheet][cell].value
        raw_cached_val: Any = self._wb_values[sheet][cell].value

        # openpyxl represents array formulas via ArrayFormula object or string starting with '='
        is_formula = False
        formula_str: str | None = None
        if isinstance(raw_formula_val, str) and raw_formula_val.startswith("="):
            is_formula = True
            formula_str = raw_formula_val
        elif hasattr(raw_formula_val, "text") and isinstance(getattr(raw_formula_val, "text"), str):
            text_val = getattr(raw_formula_val, "text")
            if text_val.startswith("="):
                is_formula = True
                formula_str = text_val

        if is_formula:
            if raw_cached_val is None:
                return CellValueInfo(
                    sheet=sheet,
                    cell=cell,
                    value=None,
                    is_formula=True,
                    formula=formula_str,
                    value_source="formula_without_saved_result",
                )
            numeric = parse_numeric_value(raw_cached_val)
            return CellValueInfo(
                sheet=sheet,
                cell=cell,
                value=numeric if numeric is not None else str(raw_cached_val),
                is_formula=True,
                formula=formula_str,
                value_source="saved_formula_result",
            )

        if raw_formula_val is None:
            return CellValueInfo(
                sheet=sheet,
                cell=cell,
                value=None,
                is_formula=False,
                formula=None,
                value_source="empty",
            )

        numeric = parse_numeric_value(raw_formula_val)
        return CellValueInfo(
            sheet=sheet,
            cell=cell,
            value=numeric if numeric is not None else str(raw_formula_val),
            is_formula=False,
            formula=None,
            value_source="constant",
        )

    def read_label(self, sheet: str, cell: str) -> str | None:
        """Read a display/category label from saved workbook values."""
        if sheet not in self.sheetnames:
            return None
        val = self._wb_values[sheet][cell].value
        if val is None:
            val = self._wb_formulas[sheet][cell].value
        if val is None:
            return None
        return str(val)

    def close(self) -> None:
        self._wb_formulas.close()
        self._wb_values.close()

    def __enter__(self) -> DualWorkbookReader:
        return self

    def __exit__(self, *args: object) -> None:
        self.close()


def update_xlsx_constant_cells_bytes(
    raw_bytes: bytes,
    updates: list[tuple[str, str, float | int]],
    label: str = "Excel workbook",
) -> bytes:
    """Update only specified constant numeric cells in an `.xlsx` byte buffer.

    Preserves worksheet formatting, styles, formulas in untouched cells, and all other sheets.
    Raises WorkbookAccessError if any target cell is a formula cell.
    """
    _check_ooxml_zip_bytes(raw_bytes, label)
    wb = load_workbook(io.BytesIO(raw_bytes), data_only=False)
    try:
        for sheet, cell, new_val in updates:
            if sheet not in wb.sheetnames:
                raise WorkbookAccessError(f"Worksheet {sheet!r} not found in {label}.")
            ws = wb[sheet]
            existing = ws[cell].value
            if isinstance(existing, str) and existing.startswith("="):
                loc = f"{format_sheet_prefix(sheet)}!{cell}"
                raise WorkbookAccessError(
                    f"Refusing to overwrite formula cell {loc} ({existing}) in {label}."
                )
            if hasattr(existing, "text") and isinstance(getattr(existing, "text"), str) and getattr(existing, "text").startswith("="):
                loc = f"{format_sheet_prefix(sheet)}!{cell}"
                raise WorkbookAccessError(
                    f"Refusing to overwrite array formula cell {loc} in {label}."
                )
            ws[cell].value = normalize_numeric_for_write(new_val)

        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()
    finally:
        wb.close()


def write_updated_xlsx_file(
    source_path: Path,
    dest_path: Path,
    updates: list[tuple[str, str, float | int]],
) -> None:
    """Read source `.xlsx`, apply constant-cell updates, and write to `dest_path`."""
    check_ooxml_file(source_path, f"External Excel file ({source_path.name})")
    updated_bytes = update_xlsx_constant_cells_bytes(
        source_path.read_bytes(),
        updates=updates,
        label=f"External Excel file ({source_path.name})",
    )
    dest_path.write_bytes(updated_bytes)
