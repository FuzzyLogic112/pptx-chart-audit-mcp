"""Native PPTX chart inspection and surgical OOXML cache/workbook updating."""

from __future__ import annotations

import io
import posixpath
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .a1_utils import format_numeric_for_xml, format_sheet_prefix, parse_chart_1d_range, parse_numeric_value
from .excel_io import (
    DualWorkbookReader,
    WorkbookAccessError,
    check_ooxml_file,
    update_xlsx_constant_cells_bytes,
)
from .models import ChartSummary, ListChartsResult, NonNativeImageSummary, SeriesSummary

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

NS = {"c": C_NS, "a": A_NS, "r": R_NS}

SUPPORTED_PLOT_TAGS = frozenset({"barChart", "bar3DChart", "lineChart", "line3DChart"})
ALL_PLOT_TAGS = frozenset(
    {
        "barChart",
        "bar3DChart",
        "lineChart",
        "line3DChart",
        "pieChart",
        "pie3DChart",
        "doughnutChart",
        "areaChart",
        "area3DChart",
        "scatterChart",
        "bubbleChart",
        "radarChart",
        "surfaceChart",
        "surface3DChart",
        "stockChart",
        "ofPieChart",
    }
)


def _safe_xml_parser() -> etree.XMLParser:
    return etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)


def _localname(elem: etree._Element) -> str:
    tag = elem.tag
    if isinstance(tag, str) and "}" in tag:
        return tag.rsplit("}", 1)[1]
    return str(tag)


@dataclass
class ParsedSeries:
    """Detailed internal representation of one `<c:ser>` inside a chart."""

    series_index: int
    name: str
    duplicate_name: bool = False
    series_name_conflict: tuple[str, str, str] | None = None
    val_formula: str | None = None
    cat_formula: str | None = None
    has_cat_element: bool = False
    categories: dict[int, str] = field(default_factory=dict)
    cache_categories: dict[int, str] = field(default_factory=dict)
    embedded_categories: dict[int, str] = field(default_factory=dict)
    embedded_cat_cells: dict[int, str] = field(default_factory=dict)
    embedded_cat_error: str | None = None
    category_cache_missing: bool = False
    has_val_cache: bool = False
    val_cache_points: dict[int, float | int | None] = field(default_factory=dict)
    val_cache_raw: dict[int, str] = field(default_factory=dict)
    point_count: int = 0


@dataclass
class ParsedChart:
    """Detailed internal representation of one native PowerPoint chart."""

    chart_id: str
    slide_number: int
    slide_title: str | None
    shape_id: int
    shape_name: str
    chart_title: str | None
    chart_part: str
    chart_type: str
    supported: bool
    unsupported_reason: str | None
    has_embedded_workbook: bool
    embedded_workbook_part: str | None
    embedded_workbook_bytes: bytes | None
    external_link_target: str | None
    categories: list[str]
    duplicate_categories: list[str]
    series: list[ParsedSeries]
    warnings: list[str] = field(default_factory=list)


@dataclass
class ParsedPresentation:
    """Parsed chart and picture inventory of a PPTX file."""

    pptx_path: Path
    slide_count: int
    charts: list[ParsedChart]
    non_native_images: list[NonNativeImageSummary]
    warnings: list[str] = field(default_factory=list)


def _iter_shapes_recursive(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes_recursive(shape.shapes)
        else:
            yield shape


def _extract_chart_title(root: etree._Element) -> str | None:
    title_el = root.find(".//c:chart/c:title", namespaces=NS)
    if title_el is None:
        return None
    texts = [t.text for t in title_el.findall(".//a:t", namespaces=NS) if t.text]
    if texts:
        joined = "".join(texts).strip()
        if joined:
            return joined
    cached = [v.text for v in title_el.findall(".//c:strCache/c:pt/c:v", namespaces=NS) if v.text]
    if cached:
        joined = " ".join(cached).strip()
        if joined:
            return joined
    return None


def _describe_plot_type(plot_el: etree._Element) -> str:
    tag = _localname(plot_el)
    grouping_el = plot_el.find("c:grouping", namespaces=NS)
    grouping = grouping_el.get("val") if grouping_el is not None else None
    if tag in {"barChart", "bar3DChart"}:
        bar_dir_el = plot_el.find("c:barDir", namespaces=NS)
        bar_dir = bar_dir_el.get("val") if bar_dir_el is not None else "col"
        prefix = "column" if bar_dir == "col" else "bar"
        suffix = f"_{grouping}" if grouping else ""
        return f"{prefix}{suffix}" + ("_3d" if tag == "bar3DChart" else "")
    if tag in {"lineChart", "line3DChart"}:
        suffix = f"_{grouping}" if grouping else ""
        return f"line{suffix}" + ("_3d" if tag == "line3DChart" else "")
    return tag


def _read_series_name(
    ser_el: etree._Element,
    series_index: int,
    emb_reader: DualWorkbookReader | None,
) -> tuple[str, tuple[str, str, str] | None]:
    tx_el = ser_el.find("c:tx", namespaces=NS)
    if tx_el is not None:
        str_ref = tx_el.find("c:strRef", namespaces=NS)
        if str_ref is not None:
            pt_v = str_ref.find("c:strCache/c:pt/c:v", namespaces=NS)
            cache_name = pt_v.text.strip() if (pt_v is not None and pt_v.text is not None and pt_v.text.strip()) else None
            emb_name: str | None = None
            emb_loc: str | None = None
            f_el = str_ref.find("c:f", namespaces=NS)
            if f_el is not None and f_el.text and emb_reader is not None:
                try:
                    rng = parse_chart_1d_range(f_el.text)
                    emb_loc = f"{format_sheet_prefix(rng.sheet)}!{rng.cells[0]}"
                    label = emb_reader.read_label(rng.sheet, rng.cells[0])
                    if label is not None and label.strip():
                        emb_name = label.strip()
                except ValueError:
                    pass
            conflict: tuple[str, str, str] | None = None
            if cache_name and emb_name and emb_loc and cache_name != emb_name:
                conflict = (cache_name, emb_loc, emb_name)
            if cache_name:
                return cache_name, conflict
            if emb_name:
                return emb_name, None
        v_el = tx_el.find("c:v", namespaces=NS)
        if v_el is not None and v_el.text is not None and v_el.text.strip():
            return v_el.text.strip(), None
    return f"Series {series_index + 1}", None


def _read_categories(
    ser_el: etree._Element,
    emb_reader: DualWorkbookReader | None,
) -> tuple[
    bool,
    str | None,
    dict[int, str],
    dict[int, str],
    dict[int, str],
    str | None,
    bool,
]:
    """Read category formula, chart cache `{idx: label}`, and embedded workbook `{idx: label}` separately."""
    cat_el = ser_el.find("c:cat", namespaces=NS)
    if cat_el is None:
        return False, None, {}, {}, {}, None, True

    cat_formula: str | None = None
    cache_labels: dict[int, str] = {}
    emb_labels: dict[int, str] = {}
    emb_cells: dict[int, str] = {}
    emb_error: str | None = None
    cache_missing = False

    str_ref = cat_el.find("c:strRef", namespaces=NS)
    num_ref = cat_el.find("c:numRef", namespaces=NS)
    multi_ref = cat_el.find("c:multiLvlStrRef", namespaces=NS)
    str_lit = cat_el.find("c:strLit", namespaces=NS)
    num_lit = cat_el.find("c:numLit", namespaces=NS)

    if str_ref is not None:
        f_el = str_ref.find("c:f", namespaces=NS)
        cat_formula = f_el.text.strip() if f_el is not None and f_el.text else None
        cache = str_ref.find("c:strCache", namespaces=NS)
        if cache is None:
            cache_missing = True
        else:
            for pt in cache.findall("c:pt", namespaces=NS):
                idx_attr = pt.get("idx")
                v_el = pt.find("c:v", namespaces=NS)
                if idx_attr is not None and v_el is not None and v_el.text is not None:
                    cache_labels[int(idx_attr)] = v_el.text
    elif num_ref is not None:
        f_el = num_ref.find("c:f", namespaces=NS)
        cat_formula = f_el.text.strip() if f_el is not None and f_el.text else None
        cache = num_ref.find("c:numCache", namespaces=NS)
        if cache is None:
            cache_missing = True
        else:
            for pt in cache.findall("c:pt", namespaces=NS):
                idx_attr = pt.get("idx")
                v_el = pt.find("c:v", namespaces=NS)
                if idx_attr is not None and v_el is not None and v_el.text is not None:
                    cache_labels[int(idx_attr)] = v_el.text
    elif multi_ref is not None:
        f_el = multi_ref.find("c:f", namespaces=NS)
        cat_formula = f_el.text.strip() if f_el is not None and f_el.text else None
        cache = multi_ref.find("c:multiLvlStrCache", namespaces=NS)
        if cache is None:
            cache_missing = True
        else:
            lvls = cache.findall("c:lvl", namespaces=NS)
            per_idx: dict[int, list[str]] = {}
            for lvl in reversed(lvls):
                for pt in lvl.findall("c:pt", namespaces=NS):
                    idx_attr = pt.get("idx")
                    v_el = pt.find("c:v", namespaces=NS)
                    if idx_attr is not None and v_el is not None and v_el.text is not None:
                        per_idx.setdefault(int(idx_attr), []).append(v_el.text)
            for idx, parts in per_idx.items():
                cache_labels[idx] = " / ".join(parts)
    elif str_lit is not None:
        for pt in str_lit.findall("c:pt", namespaces=NS):
            idx_attr = pt.get("idx")
            v_el = pt.find("c:v", namespaces=NS)
            if idx_attr is not None and v_el is not None and v_el.text is not None:
                cache_labels[int(idx_attr)] = v_el.text
    elif num_lit is not None:
        for pt in num_lit.findall("c:pt", namespaces=NS):
            idx_attr = pt.get("idx")
            v_el = pt.find("c:v", namespaces=NS)
            if idx_attr is not None and v_el is not None and v_el.text is not None:
                cache_labels[int(idx_attr)] = v_el.text
    else:
        cache_missing = True

    if not cat_formula:
        emb_error = "chart_category_formula_missing"
    else:
        try:
            rng = parse_chart_1d_range(cat_formula)
        except ValueError:
            emb_error = "chart_category_formula_unparseable"
        else:
            if emb_reader is not None:
                if rng.sheet not in emb_reader.sheetnames:
                    emb_error = "embedded_category_sheet_not_found"
                else:
                    for idx, cell_coord in enumerate(rng.cells):
                        emb_cells[idx] = f"{format_sheet_prefix(rng.sheet)}!{cell_coord}"
                        lbl = emb_reader.read_label(rng.sheet, cell_coord)
                        if lbl is not None:
                            emb_labels[idx] = lbl

    return True, cat_formula, cache_labels, emb_labels, emb_cells, emb_error, cache_missing


def _read_values_cache(
    ser_el: etree._Element,
) -> tuple[str | None, bool, dict[int, float | int | None], dict[int, str], int]:
    """Read `<c:val>` formula and cached numeric values keyed by `pt/@idx`."""
    val_el = ser_el.find("c:val", namespaces=NS)
    if val_el is None:
        return None, False, {}, {}, 0

    val_formula: str | None = None
    has_cache = False
    points: dict[int, float | int | None] = {}
    raw_map: dict[int, str] = {}
    pt_count = 0

    num_ref = val_el.find("c:numRef", namespaces=NS)
    num_lit = val_el.find("c:numLit", namespaces=NS)

    cache_container: etree._Element | None = None
    if num_ref is not None:
        f_el = num_ref.find("c:f", namespaces=NS)
        val_formula = f_el.text.strip() if f_el is not None and f_el.text else None
        cache_container = num_ref.find("c:numCache", namespaces=NS)
    elif num_lit is not None:
        cache_container = num_lit

    if cache_container is not None:
        has_cache = True
        pt_count_el = cache_container.find("c:ptCount", namespaces=NS)
        if pt_count_el is not None and pt_count_el.get("val") is not None:
            try:
                pt_count = int(pt_count_el.get("val", "0"))
            except ValueError:
                pt_count = 0
        for pt in cache_container.findall("c:pt", namespaces=NS):
            idx_attr = pt.get("idx")
            if idx_attr is None:
                continue
            idx = int(idx_attr)
            v_el = pt.find("c:v", namespaces=NS)
            raw_text = v_el.text if v_el is not None and v_el.text is not None else ""
            raw_map[idx] = raw_text
            points[idx] = parse_numeric_value(raw_text)
        if points:
            pt_count = max(pt_count, max(points.keys()) + 1)

    if pt_count == 0 and val_formula:
        try:
            rng = parse_chart_1d_range(val_formula)
            pt_count = len(rng.cells)
        except ValueError:
            pass

    return val_formula, has_cache, points, raw_map, pt_count


def _resolve_embedded_workbook(
    chart,
    chart_root: etree._Element,
) -> tuple[bool, str | None, bytes | None, str | None, list[str]]:
    """Discover the embedded `.xlsx` part or external link attached to a chart."""
    warnings: list[str] = []
    chart_part = chart.part

    ext_data = chart_root.find("c:externalData", namespaces=NS)
    if ext_data is not None:
        rel_id = ext_data.get(f"{{{R_NS}}}id")
        if rel_id and rel_id in chart_part.rels:
            rel = chart_part.rels[rel_id]
            if rel.is_external:
                warnings.append(f"Chart links to an external workbook ({rel.target_ref}) rather than an embedded workbook.")
                return False, None, None, rel.target_ref, warnings
            target_part = rel.target_part
            part_path = str(target_part.partname).lstrip("/")
            return True, part_path, target_part.blob, None, warnings

    # Fallback to python-pptx's chart_workbook helper
    try:
        xlsx_part = chart_part.chart_workbook.xlsx_part
        if xlsx_part is not None:
            part_path = str(xlsx_part.partname).lstrip("/")
            return True, part_path, xlsx_part.blob, None, warnings
    except Exception:
        pass

    warnings.append("Chart has no embedded Excel workbook part.")
    return False, None, None, None, warnings


def parse_presentation(pptx_path: Path | str) -> ParsedPresentation:
    """Inspect all slides, native charts, and picture shapes in a PPTX presentation."""
    path = Path(pptx_path)
    check_ooxml_file(path, f"PPTX file ({path.name})")

    try:
        prs = Presentation(str(path))
    except Exception as exc:
        raise WorkbookAccessError(f"Failed to open PPTX presentation {path}: {exc}") from exc

    charts: list[ParsedChart] = []
    images: list[NonNativeImageSummary] = []
    top_warnings: list[str] = []
    parser = _safe_xml_parser()

    for slide_number, slide in enumerate(prs.slides, start=1):
        slide_title: str | None = None
        if slide.shapes.title is not None:
            raw_title = (slide.shapes.title.text or "").strip()
            slide_title = raw_title or None

        for shape in _iter_shapes_recursive(slide.shapes):
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                images.append(
                    NonNativeImageSummary(
                        image_id=f"s{slide_number}:pic{shape.shape_id}",
                        slide_number=slide_number,
                        shape_id=shape.shape_id,
                        shape_name=shape.name,
                    )
                )
                continue

            if not shape.has_chart:
                continue

            chart = shape.chart
            chart_part = chart.part
            chart_part_path = str(chart_part.partname).lstrip("/")
            chart_stem = posixpath.splitext(posixpath.basename(chart_part_path))[0]
            chart_id = f"s{slide_number}:shape{shape.shape_id}:{chart_stem}"

            root = etree.fromstring(chart_part.blob, parser=parser)
            chart_title = _extract_chart_title(root)

            has_emb, emb_part, emb_bytes, ext_link, chart_warnings = _resolve_embedded_workbook(chart, root)

            emb_reader: DualWorkbookReader | None = None
            if has_emb and emb_bytes is not None:
                try:
                    emb_reader = DualWorkbookReader(emb_bytes, label=f"Embedded workbook ({emb_part})")
                except WorkbookAccessError as exc:
                    chart_warnings.append(str(exc))

            plot_area = root.find("c:chart/c:plotArea", namespaces=NS)
            plot_elements: list[etree._Element] = []
            if plot_area is not None:
                for child in plot_area:
                    if _localname(child) in ALL_PLOT_TAGS:
                        plot_elements.append(child)

            plot_tags = [_localname(el) for el in plot_elements]
            plot_types = [_describe_plot_type(el) for el in plot_elements]
            if not plot_elements:
                chart_type_str = "unknown"
                supported = False
                unsupported_reason = "No standard OOXML chart plot found (possible chartEx or unsupported graphic)."
            elif all(t in SUPPORTED_PLOT_TAGS for t in plot_tags):
                chart_type_str = " + ".join(plot_types)
                supported = True
                unsupported_reason = None
            else:
                chart_type_str = " + ".join(plot_types)
                supported = False
                unsupported_reason = (
                    f"Chart type '{chart_type_str}' is outside v0.1 scope "
                    "(only native bar/column and line charts are supported)."
                )

            parsed_series: list[ParsedSeries] = []
            ser_idx = 0
            for plot_el in plot_elements:
                for ser_el in plot_el.findall("c:ser", namespaces=NS):
                    ser_name, ser_name_conflict = _read_series_name(ser_el, ser_idx, emb_reader)
                    (
                        has_cat_el,
                        cat_formula,
                        cache_cat_map,
                        emb_cat_map,
                        emb_cat_cells,
                        emb_cat_error,
                        cat_cache_missing,
                    ) = _read_categories(ser_el, emb_reader)
                    cat_map = dict(cache_cat_map) if cache_cat_map else dict(emb_cat_map)
                    val_formula, has_val_cache, val_points, val_raw, pt_count = _read_values_cache(ser_el)
                    if cat_map:
                        pt_count = max(pt_count, max(cat_map.keys()) + 1)
                    if emb_cat_map:
                        pt_count = max(pt_count, max(emb_cat_map.keys()) + 1)
                    if not has_val_cache:
                        chart_warnings.append(f"Series '{ser_name}' (index {ser_idx}) is missing numeric value cache (<c:numCache>).")
                    if cache_cat_map and emb_cat_map and cache_cat_map != emb_cat_map:
                        chart_warnings.append(
                            f"Series '{ser_name}' (index {ser_idx}) has category label conflict between chart cache and embedded workbook."
                        )
                    parsed_series.append(
                        ParsedSeries(
                            series_index=ser_idx,
                            name=ser_name,
                            series_name_conflict=ser_name_conflict,
                            val_formula=val_formula,
                            cat_formula=cat_formula,
                            has_cat_element=has_cat_el,
                            categories=cat_map,
                            cache_categories=cache_cat_map,
                            embedded_categories=emb_cat_map,
                            embedded_cat_cells=emb_cat_cells,
                            embedded_cat_error=emb_cat_error,
                            category_cache_missing=cat_cache_missing,
                            has_val_cache=has_val_cache,
                            val_cache_points=val_points,
                            val_cache_raw=val_raw,
                            point_count=pt_count,
                        )
                    )
                    ser_idx += 1

            if emb_reader is not None:
                emb_reader.close()

            # Flag duplicate series names
            name_counts: dict[str, int] = {}
            for ser in parsed_series:
                name_counts[ser.name] = name_counts.get(ser.name, 0) + 1
            for ser in parsed_series:
                if name_counts[ser.name] > 1:
                    ser.duplicate_name = True
            dup_names = [name for name, cnt in name_counts.items() if cnt > 1]
            if dup_names:
                chart_warnings.append(
                    f"Duplicate series name(s) detected: {dup_names}. Provide explicit series_index in mappings."
                )

            # Build chart-level ordered categories from first series that has categories
            ordered_categories: list[str] = []
            for ser in parsed_series:
                if ser.categories:
                    max_idx = max(ser.categories.keys())
                    ordered_categories = [ser.categories.get(i, "") for i in range(max_idx + 1)]
                    break
            cat_counts: dict[str, int] = {}
            for lbl in ordered_categories:
                if lbl != "":
                    cat_counts[lbl] = cat_counts.get(lbl, 0) + 1
            dup_categories = [lbl for lbl, cnt in cat_counts.items() if cnt > 1]
            if dup_categories:
                chart_warnings.append(
                    f"Duplicate category label(s) detected: {dup_categories}. Provide explicit category_index in mappings."
                )

            charts.append(
                ParsedChart(
                    chart_id=chart_id,
                    slide_number=slide_number,
                    slide_title=slide_title,
                    shape_id=shape.shape_id,
                    shape_name=shape.name,
                    chart_title=chart_title,
                    chart_part=chart_part_path,
                    chart_type=chart_type_str,
                    supported=supported,
                    unsupported_reason=unsupported_reason,
                    has_embedded_workbook=has_emb,
                    embedded_workbook_part=emb_part,
                    embedded_workbook_bytes=emb_bytes,
                    external_link_target=ext_link,
                    categories=ordered_categories,
                    duplicate_categories=dup_categories,
                    series=parsed_series,
                    warnings=chart_warnings,
                )
            )

    return ParsedPresentation(
        pptx_path=path,
        slide_count=len(prs.slides),
        charts=charts,
        non_native_images=images,
        warnings=top_warnings,
    )


def list_charts(pptx_path: Path | str) -> ListChartsResult:
    """List native PowerPoint charts with stable IDs, types, series, and categories."""
    parsed = parse_presentation(pptx_path)
    summaries: list[ChartSummary] = []
    for ch in parsed.charts:
        summaries.append(
            ChartSummary(
                chart_id=ch.chart_id,
                slide_number=ch.slide_number,
                slide_title=ch.slide_title,
                shape_id=ch.shape_id,
                shape_name=ch.shape_name,
                chart_title=ch.chart_title,
                chart_part=ch.chart_part,
                chart_type=ch.chart_type,
                supported=ch.supported,
                unsupported_reason=ch.unsupported_reason,
                has_embedded_workbook=ch.has_embedded_workbook,
                embedded_workbook_part=ch.embedded_workbook_part,
                external_link_target=ch.external_link_target,
                categories=ch.categories,
                duplicate_categories=ch.duplicate_categories,
                series=[
                    SeriesSummary(
                        series_index=s.series_index,
                        name=s.name,
                        duplicate_name=s.duplicate_name,
                        val_formula=s.val_formula,
                        cat_formula=s.cat_formula,
                        point_count=s.point_count,
                        has_value_cache=s.has_val_cache,
                        cached_points_count=len(s.val_cache_points),
                    )
                    for s in ch.series
                ],
                warnings=ch.warnings,
            )
        )

    return ListChartsResult(
        pptx_path=str(parsed.pptx_path),
        slide_count=parsed.slide_count,
        native_chart_count=len(summaries),
        charts=summaries,
        non_native_images=parsed.non_native_images,
        warnings=parsed.warnings,
    )


def _patch_chart_xml_cache(
    chart_xml_bytes: bytes,
    cache_updates: list[tuple[int, int, float | int]],
) -> bytes:
    """Surgically update only target `<c:pt idx="..."><c:v>` text values inside chart XML."""
    parser = _safe_xml_parser()
    root = etree.fromstring(chart_xml_bytes, parser=parser)
    plot_area = root.find("c:chart/c:plotArea", namespaces=NS)
    if plot_area is None:
        raise WorkbookAccessError("Chart XML is missing <c:plotArea>.")

    series_elements: list[etree._Element] = []
    for child in plot_area:
        if _localname(child) in ALL_PLOT_TAGS:
            series_elements.extend(child.findall("c:ser", namespaces=NS))

    for series_index, point_idx, new_val in cache_updates:
        if series_index < 0 or series_index >= len(series_elements):
            raise WorkbookAccessError(f"Series index {series_index} out of bounds in chart XML.")
        ser_el = series_elements[series_index]
        val_el = ser_el.find("c:val", namespaces=NS)
        if val_el is None:
            raise WorkbookAccessError(f"Series {series_index} has no <c:val> element.")
        cache_el = val_el.find("c:numRef/c:numCache", namespaces=NS)
        if cache_el is None:
            cache_el = val_el.find("c:numLit", namespaces=NS)
        if cache_el is None:
            raise WorkbookAccessError(
                f"Series {series_index} has no numeric cache (<c:numCache>/<c:numLit>); refusing to fabricate cache."
            )

        target_pt: etree._Element | None = None
        for pt in cache_el.findall("c:pt", namespaces=NS):
            if pt.get("idx") == str(point_idx):
                target_pt = pt
                break
        if target_pt is None:
            raise WorkbookAccessError(
                f"Series {series_index} numeric cache is missing point idx={point_idx}; refusing to fabricate point."
            )

        v_el = target_pt.find("c:v", namespaces=NS)
        if v_el is None:
            v_el = etree.SubElement(target_pt, f"{{{C_NS}}}v")
        v_el.text = format_numeric_for_xml(new_val)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def write_updated_pptx_file(
    source_path: Path,
    dest_path: Path,
    chart_part: str,
    cache_updates: list[tuple[int, int, float | int]],
    embedded_part: str | None = None,
    embedded_updates: list[tuple[str, str, float | int]] | None = None,
) -> None:
    """Create an updated PPTX preserving all untouched ZIP entries byte-for-byte."""
    check_ooxml_file(source_path, f"PPTX file ({source_path.name})")
    embedded_updates = embedded_updates or []

    with zipfile.ZipFile(source_path, "r") as zin:
        names = set(zin.namelist())
        if cache_updates and chart_part not in names:
            raise WorkbookAccessError(f"Chart part '{chart_part}' not found in {source_path.name}.")
        if embedded_updates:
            if not embedded_part or embedded_part not in names:
                raise WorkbookAccessError(
                    f"Embedded workbook part '{embedded_part}' not found in {source_path.name}."
                )

        new_chart_bytes: bytes | None = None
        if cache_updates:
            new_chart_bytes = _patch_chart_xml_cache(zin.read(chart_part), cache_updates)

        new_embedded_bytes: bytes | None = None
        if embedded_updates and embedded_part:
            new_embedded_bytes = update_xlsx_constant_cells_bytes(
                zin.read(embedded_part),
                updates=embedded_updates,
                label=f"Embedded workbook ({embedded_part})",
            )

        with zipfile.ZipFile(dest_path, "w") as zout:
            for info in zin.infolist():
                if new_chart_bytes is not None and info.filename == chart_part:
                    payload = new_chart_bytes
                elif new_embedded_bytes is not None and info.filename == embedded_part:
                    payload = new_embedded_bytes
                else:
                    payload = zin.read(info.filename)

                out_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                out_info.compress_type = info.compress_type
                out_info.external_attr = info.external_attr
                out_info.comment = info.comment
                out_info.extra = info.extra
                out_info.create_system = info.create_system
                zout.writestr(out_info, payload)

    # Verify zip structural integrity
    with zipfile.ZipFile(dest_path, "r") as zcheck:
        bad = zcheck.testzip()
        if bad is not None:
            raise WorkbookAccessError(f"Generated PPTX failed ZIP CRC integrity check on part: {bad}")
