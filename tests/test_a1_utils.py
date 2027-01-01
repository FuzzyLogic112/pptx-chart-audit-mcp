"""Unit tests for Excel A1 reference parsing and numeric helpers."""

from __future__ import annotations

import pytest

from pptx_chart_audit_mcp.a1_utils import (
    format_numeric_for_xml,
    numbers_equal,
    parse_chart_1d_range,
    parse_numeric_value,
    parse_single_cell_ref,
)


def test_parse_single_cell_variants() -> None:
    r1 = parse_single_cell_ref("$b$7", default_sheet="Sales")
    assert r1.sheet == "Sales"
    assert r1.cell == "B7"
    assert r1.col == 2 and r1.row == 7

    r2 = parse_single_cell_ref("'Q2 Sales'!$C$12")
    assert r2.sheet == "Q2 Sales"
    assert r2.cell == "C12"

    r3 = parse_single_cell_ref("'O''Brien'!D4")
    assert r3.sheet == "O'Brien"
    assert r3.cell == "D4"


def test_parse_1d_chart_ranges_vertical_horizontal_and_single() -> None:
    vert = parse_chart_1d_range("Sheet1!$B$2:$B$5")
    assert vert.sheet == "Sheet1"
    assert vert.cells == ("B2", "B3", "B4", "B5")

    horiz = parse_chart_1d_range("'Monthly Data'!$B$2:$E$2")
    assert horiz.sheet == "Monthly Data"
    assert horiz.cells == ("B2", "C2", "D2", "E2")

    single = parse_chart_1d_range("Sheet1!$C$9")
    assert single.cells == ("C9",)


def test_reject_external_2d_and_multiarea_refs() -> None:
    with pytest.raises(ValueError, match="external"):
        parse_chart_1d_range("[1]Sheet1!$B$2:$B$5")
    with pytest.raises(ValueError, match="2D"):
        parse_chart_1d_range("Sheet1!$B$2:$C$5")
    with pytest.raises(ValueError, match="multi-area"):
        parse_chart_1d_range("(Sheet1!$B$2,Sheet1!$B$4)")


def test_numeric_helpers() -> None:
    assert parse_numeric_value("120.0") == 120
    assert parse_numeric_value("120.5") == 120.5
    assert parse_numeric_value(True) is None
    assert parse_numeric_value("NaN") is None
    assert format_numeric_for_xml(130.0) == "130"
    assert format_numeric_for_xml(130.25) == "130.25"
    assert numbers_equal(120, 120.0)
    assert not numbers_equal(100, 120)
