"""Formula-aware Excel (.xlsx) inspection and style-preserving constant cell updates."""

from __future__ import annotations

import io
import posixpath
import zipfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from lxml import etree
from openpyxl.utils.cell import get_column_letter, range_boundaries

from .a1_utils import (
    ParsedCellRef,
    format_sheet_prefix,
    format_numeric_for_xml,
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
            formula_cell = self._wb_formulas[sheet][cell]
            if formula_cell.data_type == "f":
                return None
            val = formula_cell.value
        if val is None:
            return None
        return str(val)

    def inspect_external_category_alignment(
        self,
        sheet: str,
        col: int,
        row: int,
        expected_category: str,
        series_categories: set[str],
    ) -> tuple[str | None, str | None, str | None, str | None]:
        """Verify that an external Excel value cell aligns with `expected_category` without duplicates or conflicts.

        Returns `(ext_category_label, ext_category_location, error_code, error_message)`.
        """
        if sheet not in self.sheetnames:
            return None, None, "excel_sheet_not_found", f"Worksheet {sheet!r} not found in {self.label}."

        ws = self._wb_values[sheet]
        max_row = min(max(ws.max_row or 1, row), 5000)
        max_col = min(max(ws.max_column or 1, col), 500)
        sheet_prefix = format_sheet_prefix(sheet)
        target_loc = f"{sheet_prefix}!{get_column_letter(col)}{row}"
        known_cats = {c for c in series_categories if c} | {expected_category}

        # 1. Search candidate category columns to the left of `col` (standard vertical table layout)
        best_col: int | None = None
        best_col_overlap = 0
        best_col_entries: list[tuple[int, str]] = []
        for c_hdr in range(1, col):
            col_let = get_column_letter(c_hdr)
            entries: list[tuple[int, str]] = []
            overlap = 0
            for r_idx in range(1, max_row + 1):
                raw_lbl = self.read_label(sheet, f"{col_let}{r_idx}")
                if raw_lbl is not None and raw_lbl.strip():
                    clean_lbl = raw_lbl.strip()
                    entries.append((r_idx, clean_lbl))
                    if clean_lbl in known_cats:
                        overlap += 1
            if overlap > best_col_overlap:
                best_col_overlap = overlap
                best_col = c_hdr
                best_col_entries = entries

        if best_col is not None:
            col_let = get_column_letter(best_col)
            cat_loc = f"{sheet_prefix}!{col_let}{row}"
            raw_at_row = self.read_label(sheet, f"{col_let}{row}")
            actual_lbl = raw_at_row.strip() if raw_at_row is not None and raw_at_row.strip() else None
            matching_rows = [r_idx for r_idx, lbl in best_col_entries if lbl == expected_category]
            if len(matching_rows) > 1:
                dup_locs = [f"{sheet_prefix}!{col_let}{r_idx}" for r_idx in matching_rows]
                return (
                    actual_lbl,
                    cat_loc,
                    "external_excel_duplicate_category",
                    f"外部 Excel 分类列存在重复标签 {expected_category!r}（位置：{dup_locs}），停止写入以防错行。",
                )
            if actual_lbl != expected_category:
                hint = f"（外部表中 {expected_category!r} 位于 {sheet_prefix}!{col_let}{matching_rows[0]}）" if matching_rows else ""
                return (
                    actual_lbl,
                    cat_loc,
                    "external_excel_category_conflict",
                    f"外部 Excel 映射标签冲突：目标单元格 {target_loc} 所在行分类单元格 {cat_loc} 为 {actual_lbl!r}，与图表分类 {expected_category!r} 不一致{hint}。",
                )
            return actual_lbl, cat_loc, None, None

        # 2. Search candidate category header rows above `row` (horizontal table layout)
        best_row: int | None = None
        best_row_overlap = 0
        best_row_entries: list[tuple[int, str]] = []
        for r_hdr in range(1, row):
            entries_r: list[tuple[int, str]] = []
            overlap = 0
            for c_idx in range(1, max_col + 1):
                raw_lbl = self.read_label(sheet, f"{get_column_letter(c_idx)}{r_hdr}")
                if raw_lbl is not None and raw_lbl.strip():
                    clean_lbl = raw_lbl.strip()
                    entries_r.append((c_idx, clean_lbl))
                    if clean_lbl in known_cats:
                        overlap += 1
            if overlap > best_row_overlap:
                best_row_overlap = overlap
                best_row = r_hdr
                best_row_entries = entries_r

        if best_row is not None:
            cat_loc = f"{sheet_prefix}!{get_column_letter(col)}{best_row}"
            raw_at_col = self.read_label(sheet, f"{get_column_letter(col)}{best_row}")
            actual_lbl = raw_at_col.strip() if raw_at_col is not None and raw_at_col.strip() else None
            matching_cols = [c_idx for c_idx, lbl in best_row_entries if lbl == expected_category]
            if len(matching_cols) > 1:
                dup_locs = [f"{sheet_prefix}!{get_column_letter(c_idx)}{best_row}" for c_idx in matching_cols]
                return (
                    actual_lbl,
                    cat_loc,
                    "external_excel_duplicate_category",
                    f"外部 Excel 分类行存在重复标签 {expected_category!r}（位置：{dup_locs}），停止写入以防错列。",
                )
            if actual_lbl != expected_category:
                hint = (
                    f"（外部表中 {expected_category!r} 位于 {sheet_prefix}!{get_column_letter(matching_cols[0])}{best_row}）"
                    if matching_cols
                    else ""
                )
                return (
                    actual_lbl,
                    cat_loc,
                    "external_excel_category_conflict",
                    f"外部 Excel 映射标签冲突：目标单元格 {target_loc} 所在列分类单元格 {cat_loc} 为 {actual_lbl!r}，与图表分类 {expected_category!r} 不一致{hint}。",
                )
            return actual_lbl, cat_loc, None, None

        # 3. Check if column A on this row carries a conflicting label when no category matched anywhere
        if col > 1:
            raw_a = self.read_label(sheet, f"A{row}")
            if raw_a is not None and raw_a.strip():
                cat_loc = f"{sheet_prefix}!A{row}"
                return (
                    raw_a.strip(),
                    cat_loc,
                    "external_excel_category_conflict",
                    f"外部 Excel 映射标签冲突：目标单元格 {target_loc} 所在行分类单元格 {cat_loc} 为 {raw_a.strip()!r}，与图表分类 {expected_category!r} 不一致。",
                )

        return (
            None,
            None,
            "external_excel_category_unverified",
            f"外部 Excel 单元格 {target_loc} 未找到与图表分类 {expected_category!r} 对应的行列分类标签，映射引用不明。",
        )

    def close(self) -> None:
        self._wb_formulas.close()
        self._wb_values.close()

    def __enter__(self) -> DualWorkbookReader:
        return self

    def __exit__(self, *args: object) -> None:
        self.close()


_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _xml(data: bytes) -> etree._Element:
    return etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))


def _xml_bytes(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _relationships_part(part: str) -> str:
    directory, name = posixpath.split(part)
    return posixpath.join(directory, "_rels", name + ".rels")


def _internal_relationships(
    archive: zipfile.ZipFile, parent: str
) -> dict[str, tuple[str, str]]:
    rels_part = _relationships_part(parent) if parent else "_rels/.rels"
    result: dict[str, tuple[str, str]] = {}
    for rel in _xml(archive.read(rels_part)):
        if rel.get("TargetMode") == "External":
            continue
        target = rel.get("Target")
        if not target:
            continue
        path = posixpath.normpath(
            target.lstrip("/") if target.startswith("/")
            else posixpath.join(posixpath.dirname(parent), target)
        )
        result[rel.get("Id")] = (rel.get("Type"), path)
    return result


def _patch_sheet_constants(
    root: etree._Element, updates: list[tuple[str, float | int]], label: str
) -> None:
    ns = {"s": _S}
    cells = {c.get("r"): c for c in root.xpath("./s:sheetData/s:row/s:c", namespaces=ns)}
    # Protect entire array/data-table formula ranges, not just the anchor cell.
    formula_ranges = [
        range_boundaries(f.get("ref"))
        for f in root.xpath("./s:sheetData/s:row/s:c/s:f[@ref]", namespaces=ns)
        if f.get("t") in ("array", "dataTable")
    ]
    for cell, new_val in updates:
        coord = parse_single_cell_ref(cell)
        target = cells.get(coord.cell)
        if target is None:
            raise WorkbookAccessError(f"Cannot locate existing numeric cell {label}!{cell}.")
        if target.find(f"{{{_S}}}f") is not None or any(
            min_col <= coord.col <= max_col and min_row <= coord.row <= max_row
            for min_col, min_row, max_col, max_row in formula_ranges
        ):
            raise WorkbookAccessError(f"Refusing to overwrite formula cell or range {label}!{cell}.")
        # Preserve cell/style metadata and all non-target cells. Remove only the
        # target's old inline string (e.g. a number stored as text), if present.
        target.set("t", "n")
        inline_string = target.find(f"{{{_S}}}is")
        if inline_string is not None:
            target.remove(inline_string)
        value = target.find(f"{{{_S}}}v")
        if value is None:
            value = etree.Element(f"{{{_S}}}v")
            target.insert(0, value)
        value.text = format_numeric_for_xml(normalize_numeric_for_write(new_val))


def update_xlsx_constant_cells_bytes(
    raw_bytes: bytes,
    updates: list[tuple[str, str, float | int]],
    label: str = "Excel workbook",
) -> bytes:
    """Patch only target cell value elements; preserve untargeted member payloads.

    Saved formula results are kept as historical values. Dependencies are not
    evaluated here; request full recalculation when opening the modified workbook.
    """
    _check_ooxml_zip_bytes(raw_bytes, label)
    if not updates:
        return raw_bytes
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zin:
        # Follow OPC relationships rather than guessing worksheet file names from
        # workbook order.
        rels = _internal_relationships(zin, "")
        workbook_parts = [
            target for kind, target in rels.values()
            if kind.endswith("/officeDocument")
        ]
        if len(workbook_parts) != 1:
            raise WorkbookAccessError(f"Cannot locate a unique workbook part in {label}.")
        workbook_part = workbook_parts[0]
        workbook = _xml(zin.read(workbook_part))
        if workbook.tag != f"{{{_S}}}workbook":
            raise WorkbookAccessError(f"Unsupported workbook XML namespace in {label}.")
        sheet_rels = _internal_relationships(zin, workbook_part)
        sheets: dict[str, str] = {}
        for sheet in workbook.findall(f"{{{_S}}}sheets/{{{_S}}}sheet"):
            relationship = sheet_rels.get(sheet.get(f"{{{_R}}}id"))
            if relationship and relationship[0].endswith("/worksheet"):
                sheets[sheet.get("name")] = relationship[1]

        grouped: dict[str, list[tuple[str, float | int]]] = {}
        for sheet, cell, value in updates:
            if sheet not in sheets:
                raise WorkbookAccessError(f"Worksheet {sheet!r} not found in {label}.")
            grouped.setdefault(sheet, []).append((cell, value))
        replacements: dict[str, bytes] = {}
        for sheet, cells in grouped.items():
            part = sheets[sheet]
            root = _xml(zin.read(part))
            _patch_sheet_constants(root, cells, f"{label}:{format_sheet_prefix(sheet)}")
            replacements[part] = _xml_bytes(root)

        # A constant edit may affect any formula, including another sheet. Keep
        # saved results but never misrepresent them as recalculated. Do not
        # override a user's manual calculation mode.
        calc = workbook.find(f"{{{_S}}}calcPr")
        if calc is None:
            calc = etree.Element(f"{{{_S}}}calcPr")
            after_calc = {
                "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
            }
            for idx, child in enumerate(workbook):
                if isinstance(child.tag, str) and etree.QName(child).localname in after_calc:
                    workbook.insert(idx, calc)
                    break
            else:
                workbook.append(calc)
        calc.set("fullCalcOnLoad", "1")
        calc.set("forceFullCalc", "1")
        replacements[workbook_part] = _xml_bytes(workbook)

        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as zout:
            zout.comment = zin.comment
            for info in zin.infolist():
                payload = replacements[info.filename] if info.filename in replacements else zin.read(info)
                zout.writestr(info, payload)
        return out.getvalue()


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
