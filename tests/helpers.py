"""Synthetic PPTX & XLSX fixture builders for automated tests and public examples."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = {"c": C_NS}


def create_styled_excel(
    path: Path,
    sheets: dict[str, list[list[Any]]],
    formula_saved_values: dict[tuple[str, str], float | int] | None = None,
) -> Path:
    """Create a styled `.xlsx` workbook, optionally injecting saved cached values for formulas."""
    wb = Workbook()
    first = True
    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=11)

    for sheet_name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name
        first = False
        for r_idx, row in enumerate(rows, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if r_idx == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                else:
                    cell.font = data_font
                    if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=")):
                        cell.number_format = "#,##0"

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()

    if formula_saved_values:
        inject_xlsx_formula_cached_values(path, formula_saved_values)

    return path


def inject_xlsx_formula_cached_values(
    xlsx_path: Path,
    cached_values: dict[tuple[str, str], float | int],
) -> None:
    """Inject `<v>` cached results into formula cells inside an `.xlsx` zip (simulating Excel save)."""
    wb = load_workbook(xlsx_path, data_only=False)
    sheet_to_idx = {name: i + 1 for i, name in enumerate(wb.sheetnames)}
    wb.close()

    by_sheet_part: dict[str, dict[str, float | int]] = {}
    for (sheet_name, coord), val in cached_values.items():
        part = f"xl/worksheets/sheet{sheet_to_idx[sheet_name]}.xml"
        by_sheet_part.setdefault(part, {})[coord.upper()] = val

    raw = xlsx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in by_sheet_part:
                root = etree.fromstring(data)
                ns_uri = root.nsmap.get(None, "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
                cell_targets = by_sheet_part[info.filename]
                for c_el in root.findall(f".//{{{ns_uri}}}c"):
                    ref = (c_el.get("r") or "").upper()
                    if ref in cell_targets:
                        v_el = c_el.find(f"{{{ns_uri}}}v")
                        if v_el is None:
                            v_el = etree.SubElement(c_el, f"{{{ns_uri}}}v")
                        v_el.text = str(cell_targets[ref])
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    xlsx_path.write_bytes(out_buf.getvalue())


def patch_pptx_chart_cache_value(
    pptx_path: Path,
    chart_part: str,
    series_index: int,
    point_index: int,
    new_text: str,
) -> None:
    """Deliberately alter ONLY a chart XML `<c:numCache>` value to simulate stale cache drift."""
    raw = pptx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == chart_part:
                root = etree.fromstring(data)
                sers = root.findall(".//c:plotArea/*/c:ser", namespaces=NS)
                ser = sers[series_index]
                pt = ser.find(f"c:val/c:numRef/c:numCache/c:pt[@idx='{point_index}']", namespaces=NS)
                assert pt is not None
                v_el = pt.find("c:v", namespaces=NS)
                assert v_el is not None
                v_el.text = new_text
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    pptx_path.write_bytes(out_buf.getvalue())


def strip_pptx_chart_cache(
    pptx_path: Path,
    chart_part: str,
    series_index: int = 0,
) -> None:
    """Remove `<c:numCache>` from a chart series to simulate missing chart cache."""
    raw = pptx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == chart_part:
                root = etree.fromstring(data)
                sers = root.findall(".//c:plotArea/*/c:ser", namespaces=NS)
                num_ref = sers[series_index].find("c:val/c:numRef", namespaces=NS)
                assert num_ref is not None
                cache = num_ref.find("c:numCache", namespaces=NS)
                if cache is not None:
                    num_ref.remove(cache)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    pptx_path.write_bytes(out_buf.getvalue())


def patch_pptx_embedded_cell_to_formula(
    pptx_path: Path,
    embedded_part: str,
    sheet_name: str,
    cell_coord: str,
    formula: str,
    cached_value: float | int,
) -> None:
    """Replace an embedded workbook cell inside a PPTX with a formula + saved cached result."""
    raw = pptx_path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
        emb_bytes = zin.read(embedded_part)

    tmp_buf = io.BytesIO(emb_bytes)
    wb = load_workbook(tmp_buf, data_only=False)
    wb[sheet_name][cell_coord].value = formula
    sheet_idx = wb.sheetnames.index(sheet_name) + 1
    saved_buf = io.BytesIO()
    wb.save(saved_buf)
    wb.close()

    # Inject cached value into the embedded workbook XML
    emb_out = io.BytesIO()
    target_sheet_xml = f"xl/worksheets/sheet{sheet_idx}.xml"
    with zipfile.ZipFile(io.BytesIO(saved_buf.getvalue()), "r") as ezin, zipfile.ZipFile(emb_out, "w") as ezout:
        for info in ezin.infolist():
            edata = ezin.read(info.filename)
            if info.filename == target_sheet_xml:
                root = etree.fromstring(edata)
                ns_uri = root.nsmap.get(None, "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
                for c_el in root.findall(f".//{{{ns_uri}}}c"):
                    if (c_el.get("r") or "").upper() == cell_coord.upper():
                        v_el = c_el.find(f"{{{ns_uri}}}v")
                        if v_el is None:
                            v_el = etree.SubElement(c_el, f"{{{ns_uri}}}v")
                        v_el.text = str(cached_value)
                edata = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            ezout.writestr(info, edata)

    out_pptx = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_pptx, "w") as zout:
        for info in zin.infolist():
            data = emb_out.getvalue() if info.filename == embedded_part else zin.read(info.filename)
            zout.writestr(info, data)
    pptx_path.write_bytes(out_pptx.getvalue())


def create_synthetic_sales_pair(
    out_dir: Path,
    *,
    pptx_name: str = "q2_sales_report.pptx",
    xlsx_name: str = "q2_sales_source.xlsx",
    drift_slide1_jun_cache: str | None = "100",
    slide2_external_q2_value: int = 210,
) -> tuple[Path, Path]:
    """Create a rich, styled synthetic PPTX + XLSX pair covering bar/column and line charts.

    Slide 1 (Column chart):
      - Categories: ["4月", "5月", "6月"]
      - Series 0 "华东区": embedded = [80, 95, 120], external Sales!B2:B4 = [80, 95, 120]
        If drift_slide1_jun_cache="100", chart XML cache for 6月 is drifted to 100!
      - Series 1 "华北区": embedded = [60, 72, 88], external Sales!C2:C4 = [60, 72, 88]

    Slide 2 (Line chart):
      - Categories: ["Q1", "Q2", "Q3"]
      - Series 0 "毛利额": embedded = [190, 240, 265], chart cache = [190, 240, 265]
        External Margins!B2:B4 = [190, slide2_external_q2_value, 265] (default Q2=210 -> stale external)
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_path = out_dir / pptx_name
    xlsx_path = out_dir / xlsx_name

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_only_layout = prs.slide_layouts[5]

    # Slide 1: Clustered Column Chart
    slide1 = prs.slides.add_slide(title_only_layout)
    slide1.shapes.title.text = "2026 Q2 区域销量复盘"
    cd1 = CategoryChartData()
    cd1.categories = ["4月", "5月", "6月"]
    cd1.add_series("华东区", (80, 95, 120))
    cd1.add_series("华北区", (60, 72, 88))
    chart1_shape = slide1.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.8),
        Inches(1.5),
        Inches(11.6),
        Inches(5.2),
        cd1,
    )
    chart1 = chart1_shape.chart
    chart1.has_title = True
    chart1.chart_title.text_frame.text = "月度区域销量（柱状图）"
    chart1.has_legend = True
    # Apply explicit series fill colors so tests can assert chart style preservation
    chart1.series[0].format.fill.solid()
    chart1.series[0].format.fill.fore_color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
    chart1.series[1].format.fill.solid()
    chart1.series[1].format.fill.fore_color.rgb = RGBColor(0x0D, 0x94, 0x88)

    # Slide 2: Line Chart
    slide2 = prs.slides.add_slide(title_only_layout)
    slide2.shapes.title.text = "2026 季度毛利趋势"
    cd2 = CategoryChartData()
    cd2.categories = ["Q1", "Q2", "Q3"]
    cd2.add_series("毛利额", (190, 240, 265))
    chart2_shape = slide2.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        Inches(0.8),
        Inches(1.5),
        Inches(11.6),
        Inches(5.2),
        cd2,
    )
    chart2 = chart2_shape.chart
    chart2.has_title = True
    chart2.chart_title.text_frame.text = "季度毛利额趋势（折线图）"
    chart2.has_legend = True

    prs.save(str(pptx_path))

    if drift_slide1_jun_cache is not None:
        patch_pptx_chart_cache_value(
            pptx_path,
            chart_part="ppt/charts/chart1.xml",
            series_index=0,
            point_index=2,
            new_text=drift_slide1_jun_cache,
        )

    create_styled_excel(
        xlsx_path,
        sheets={
            "Sales": [
                ["月份", "华东区", "华北区", "合计"],
                ["4月", 80, 60, "=B2+C2"],
                ["5月", 95, 72, "=B3+C3"],
                ["6月", 120, 88, "=B4+C4"],
            ],
            "Margins": [
                ["季度", "毛利额"],
                ["Q1", 190],
                ["Q2", slide2_external_q2_value],
                ["Q3", 265],
            ],
        },
        formula_saved_values={
            ("Sales", "D2"): 140,
            ("Sales", "D3"): 167,
            ("Sales", "D4"): 208,
        },
    )
    return pptx_path, xlsx_path


def create_edge_case_deck(out_dir: Path) -> tuple[Path, Path]:
    """Create a synthetic deck with duplicate series names, pie chart, missing cache, and picture chart."""
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_path = out_dir / "edge_cases.pptx"
    xlsx_path = out_dir / "edge_cases_source.xlsx"

    prs = Presentation()
    layout = prs.slide_layouts[5]

    # Slide 1: Duplicate series names ("销量" twice)
    s1 = prs.slides.add_slide(layout)
    s1.shapes.title.text = "同名系列测试"
    cd1 = CategoryChartData()
    cd1.categories = ["1月", "2月"]
    cd1.add_series("销量", (50, 60))
    cd1.add_series("销量", (70, 80))
    s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(8), Inches(4.5), cd1)

    # Slide 2: Chart whose numCache will be stripped
    s2 = prs.slides.add_slide(layout)
    s2.shapes.title.text = "缺失缓存测试"
    cd2 = CategoryChartData()
    cd2.categories = ["A", "B"]
    cd2.add_series("指标", (10, 20))
    s2.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(1), Inches(1.5), Inches(8), Inches(4.5), cd2)

    # Slide 3: Unsupported native pie chart + static PNG picture (simulating image chart)
    s3 = prs.slides.add_slide(layout)
    s3.shapes.title.text = "不支持类型与图片图表测试"
    cd3 = CategoryChartData()
    cd3.categories = ["X", "Y"]
    cd3.add_series("占比", (40, 60))
    s3.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(0.5), Inches(1.5), Inches(5.5), Inches(4.0), cd3)

    img_buf = io.BytesIO()
    Image.new("RGB", (200, 120), color=(30, 80, 140)).save(img_buf, format="PNG")
    img_buf.seek(0)
    s3.shapes.add_picture(img_buf, Inches(6.5), Inches(1.8), width=Inches(3.0))

    prs.save(str(pptx_path))
    strip_pptx_chart_cache(pptx_path, chart_part="ppt/charts/chart2.xml", series_index=0)

    create_styled_excel(
        xlsx_path,
        sheets={
            "Data": [
                ["项", "系列0", "系列1", "无缓存公式", "有缓存公式"],
                ["1月", 50, 70, "=B2+C2", "=B2+C2"],
                ["2月", 60, 80, "=B3+C3", "=B3+C3"],
            ],
            "Other": [
                ["项", "值"],
                ["A", 10],
            ],
        },
        formula_saved_values={
            ("Data", "E2"): 120,
            ("Data", "E3"): 140,
        },
    )
    return pptx_path, xlsx_path
