"""Three-way audit engine: PPT chart cache vs PPT embedded workbook vs external Excel."""

from __future__ import annotations

from pathlib import Path

from .a1_utils import format_sheet_prefix, numbers_equal, parse_chart_1d_range
from .excel_io import DualWorkbookReader, WorkbookAccessError
from .models import (
    AuditChartResult,
    AuditPointResult,
    AuditSummary,
    CellValueInfo,
    PointMapping,
)
from .pptx_charts import ParsedChart, ParsedSeries, parse_presentation


def _build_summary(points: list[AuditPointResult]) -> AuditSummary:
    matched = sum(1 for p in points if p.status == "match")
    diff = sum(1 for p in points if p.status == "diff")
    unverifiable = sum(1 for p in points if p.status == "unverifiable")
    if diff > 0 and unverifiable > 0:
        overall = "diff_and_unverifiable"
    elif unverifiable > 0 or not points:
        overall = "unverifiable"
    elif diff > 0:
        overall = "diff"
    else:
        overall = "match"
    return AuditSummary(
        total_points=len(points),
        matched_count=matched,
        diff_count=diff,
        unverifiable_count=unverifiable,
        overall_status=overall,
    )


def _resolve_series(
    chart: ParsedChart,
    mapping: PointMapping,
) -> tuple[ParsedSeries | None, str | None, str | None]:
    if mapping.series_index is not None:
        if mapping.series_index < 0 or mapping.series_index >= len(chart.series):
            return (
                None,
                "series_index_out_of_range",
                f"series_index={mapping.series_index} 超出范围（可用 0..{max(len(chart.series) - 1, 0)}）。",
            )
        ser = chart.series[mapping.series_index]
        if mapping.series is not None and ser.name != mapping.series:
            return (
                None,
                "series_name_index_mismatch",
                f"series_index={mapping.series_index} 对应的系列名是 '{ser.name}'，与提供的 '{mapping.series}' 不一致。",
            )
        return ser, None, None

    assert mapping.series is not None
    matches = [s for s in chart.series if s.name == mapping.series]
    if not matches:
        available = [f"{s.series_index}:{s.name}" for s in chart.series]
        return (
            None,
            "series_not_found",
            f"未找到系列 '{mapping.series}'。图表内可选系列：{available}。",
        )
    if len(matches) > 1:
        indices = [s.series_index for s in matches]
        return (
            None,
            "ambiguous_series_name",
            f"图表内存在多个同名系列 '{mapping.series}'（series_index={indices}），请补充 series_index 以明确映射。",
        )
    return matches[0], None, None


def _resolve_category(
    chart: ParsedChart,
    ser: ParsedSeries,
    mapping: PointMapping,
) -> tuple[int | None, str | None, str | None, str | None]:
    """Return `(category_index, category_label, error_code, suggestion)`."""
    cat_map = ser.categories

    if mapping.category_index is not None:
        idx = mapping.category_index
        max_len = max(ser.point_count, (max(cat_map.keys()) + 1) if cat_map else 0)
        if idx < 0 or (max_len > 0 and idx >= max_len):
            return (
                None,
                None,
                "category_index_out_of_range",
                f"category_index={idx} 超出范围（可用 0..{max(max_len - 1, 0)}）。",
            )
        label = cat_map.get(idx)
        if mapping.category is not None and (label is None or label == ""):
            return (None, None, "category_label_unverified",
                    f"category_index={idx} 没有可核实的分类标签；请仅使用 index，或恢复分类标签后再试。")
        if mapping.category is not None and label != mapping.category:
            return (
                None,
                None,
                "category_label_index_mismatch",
                f"category_index={idx} 对应的分类标签是 '{label}'，与提供的 '{mapping.category}' 不一致。",
            )
        return idx, label if label else None, None, None

    assert mapping.category is not None
    matches = [idx for idx, lbl in sorted(cat_map.items()) if lbl == mapping.category]
    if not matches:
        available = [f"{idx}:{lbl}" for idx, lbl in sorted(cat_map.items())]
        return (
            None,
            None,
            "category_not_found",
            f"系列 '{ser.name}' 中未找到分类 '{mapping.category}'。可选分类：{available}。",
        )
    if len(matches) > 1:
        return (
            None,
            None,
            "ambiguous_category_label",
            f"存在多个同名分类标签 '{mapping.category}'（category_index={matches}），请补充 category_index 以明确映射。",
        )
    idx = matches[0]
    return idx, cat_map[idx], None, None


def audit_chart_values(
    pptx_path: Path | str,
    xlsx_path: Path | str,
    chart_id: str,
    mappings: list[PointMapping],
    tolerance: float = 1e-9,
) -> AuditChartResult:
    """Audit mapped points across PPT chart cache, PPT embedded workbook, and external Excel."""
    if not mappings:
        raise ValueError("mappings must contain at least one explicit point mapping.")
    pptx_file = Path(pptx_path)
    xlsx_file = Path(xlsx_path)

    parsed = parse_presentation(pptx_file)
    chart_by_id = {ch.chart_id: ch for ch in parsed.charts}
    image_by_id = {img.image_id: img for img in parsed.non_native_images}

    # Handle picture / image chart target cleanly
    if chart_id in image_by_id:
        img = image_by_id[chart_id]
        pts = [
            AuditPointResult(
                mapping_index=i,
                status="unverifiable",
                series=m.series,
                series_index=m.series_index,
                category=m.category,
                category_index=m.category_index,
                external_location=f"{m.excel_sheet}!{m.excel_cell}" if m.excel_sheet else m.excel_cell,
                unverifiable_reasons=["image_chart_not_native"],
                suggestion=(
                    f"对象 {chart_id}（第 {img.slide_number} 页 '{img.shape_name}'）是静态图片而非原生可编辑图表，"
                    "无法验证或同步图表数据；请确认是否为图片图表或改选原生 chart_id。"
                ),
            )
            for i, m in enumerate(mappings)
        ]
        return AuditChartResult(
            pptx_path=str(pptx_file),
            xlsx_path=str(xlsx_file),
            chart_id=chart_id,
            slide_number=img.slide_number,
            chart_type="image_non_native",
            summary=_build_summary(pts),
            points=pts,
            warnings=["Target ID refers to a non-native image/picture shape."],
        )

    if chart_id not in chart_by_id:
        available_ids = [ch.chart_id for ch in parsed.charts]
        pts = [
            AuditPointResult(
                mapping_index=i,
                status="unverifiable",
                series=m.series,
                series_index=m.series_index,
                category=m.category,
                category_index=m.category_index,
                external_location=f"{m.excel_sheet}!{m.excel_cell}" if m.excel_sheet else m.excel_cell,
                unverifiable_reasons=["chart_id_not_found"],
                suggestion=f"未找到 chart_id='{chart_id}'。请先调用 list_charts 获取稳定 ID，可选列表：{available_ids}。",
            )
            for i, m in enumerate(mappings)
        ]
        return AuditChartResult(
            pptx_path=str(pptx_file),
            xlsx_path=str(xlsx_file),
            chart_id=chart_id,
            summary=_build_summary(pts),
            points=pts,
            warnings=[f"Chart ID '{chart_id}' was not found in presentation."],
        )

    chart = chart_by_id[chart_id]
    if not chart.supported:
        pts = [
            AuditPointResult(
                mapping_index=i,
                status="unverifiable",
                series=m.series,
                series_index=m.series_index,
                category=m.category,
                category_index=m.category_index,
                external_location=f"{m.excel_sheet}!{m.excel_cell}" if m.excel_sheet else m.excel_cell,
                unverifiable_reasons=["unsupported_chart_type"],
                suggestion=chart.unsupported_reason,
            )
            for i, m in enumerate(mappings)
        ]
        return AuditChartResult(
            pptx_path=str(pptx_file),
            xlsx_path=str(xlsx_file),
            chart_id=chart_id,
            slide_number=chart.slide_number,
            chart_type=chart.chart_type,
            summary=_build_summary(pts),
            points=pts,
            warnings=list(chart.warnings),
        )

    emb_reader: DualWorkbookReader | None = None
    emb_open_error: str | None = None
    if chart.has_embedded_workbook and chart.embedded_workbook_bytes is not None:
        try:
            emb_reader = DualWorkbookReader(
                chart.embedded_workbook_bytes,
                label=f"Embedded workbook ({chart.embedded_workbook_part})",
            )
        except WorkbookAccessError as exc:
            emb_open_error = str(exc)

    results: list[AuditPointResult] = []
    try:
        with DualWorkbookReader(xlsx_file, label=f"External Excel ({xlsx_file.name})") as ext_reader:
            for idx, mapping in enumerate(mappings):
                unverifiable_reasons: list[str] = []
                diff_reasons: list[str] = []
                notes: list[str] = []
                suggestions: list[str] = []

                # 1. Read external Excel cell first (always useful context even if chart mapping is ambiguous)
                ext_cell_info: CellValueInfo | None = None
                ext_location: str | None = None
                ext_num: float | int | None = None

                parsed_ext, ext_err_code, ext_err_msg = ext_reader.resolve_cell_ref(
                    mapping.excel_cell,
                    explicit_sheet=mapping.excel_sheet,
                )
                if ext_err_code is not None or parsed_ext is None:
                    unverifiable_reasons.append(ext_err_code or "invalid_excel_cell_reference")
                    if ext_err_msg:
                        suggestions.append(ext_err_msg)
                    ext_location = f"{mapping.excel_sheet}!{mapping.excel_cell}" if mapping.excel_sheet else mapping.excel_cell
                else:
                    assert parsed_ext.sheet is not None
                    ext_location = parsed_ext.format_location()
                    ext_cell_info = ext_reader.read_cell(parsed_ext.sheet, parsed_ext.cell)
                    if ext_cell_info.is_formula:
                        if ext_cell_info.value_source == "saved_formula_result":
                            notes.append(
                                f"外部 Excel 单元格 {ext_location} 为公式（{ext_cell_info.formula}），"
                                "当前读取的是文件已保存的计算结果（未重新计算公式）。"
                            )
                        else:
                            unverifiable_reasons.append("external_excel_formula_no_saved_result")
                            suggestions.append(
                                f"外部 Excel 公式单元格 {ext_location}（{ext_cell_info.formula}）未保存缓存计算结果，请先在 Excel 中保存结果后再验证。"
                            )
                    if isinstance(ext_cell_info.value, (int, float)) and not isinstance(ext_cell_info.value, bool):
                        ext_num = ext_cell_info.value
                    elif ext_cell_info.value_source != "formula_without_saved_result":
                        unverifiable_reasons.append("external_excel_value_not_numeric")
                        suggestions.append(
                            f"外部 Excel 单元格 {ext_location} 的保存值不是有效数字（当前值：{ext_cell_info.value!r}）。"
                        )

                # 2. Resolve series
                ser, ser_err_code, ser_err_msg = _resolve_series(chart, mapping)
                if ser_err_code is not None or ser is None:
                    unverifiable_reasons.append(ser_err_code or "series_not_found")
                    if ser_err_msg:
                        suggestions.append(ser_err_msg)
                    results.append(
                        AuditPointResult(
                            mapping_index=idx,
                            status="unverifiable",
                            series=mapping.series,
                            series_index=mapping.series_index,
                            category=mapping.category,
                            category_index=mapping.category_index,
                            external_excel_value=ext_cell_info.value if ext_cell_info else None,
                            external_location=ext_location,
                            external_cell_info=ext_cell_info,
                            unverifiable_reasons=unverifiable_reasons,
                            notes=notes,
                            suggestion=" ".join(suggestions) if suggestions else None,
                        )
                    )
                    continue

                # 3. Resolve category
                cat_idx, cat_label, cat_err_code, cat_err_msg = _resolve_category(chart, ser, mapping)
                if cat_err_code is not None or cat_idx is None:
                    unverifiable_reasons.append(cat_err_code or "category_not_found")
                    if cat_err_msg:
                        suggestions.append(cat_err_msg)
                    results.append(
                        AuditPointResult(
                            mapping_index=idx,
                            status="unverifiable",
                            series=ser.name,
                            series_index=ser.series_index,
                            category=mapping.category,
                            category_index=mapping.category_index,
                            external_excel_value=ext_cell_info.value if ext_cell_info else None,
                            external_location=ext_location,
                            external_cell_info=ext_cell_info,
                            unverifiable_reasons=unverifiable_reasons,
                            notes=notes,
                            suggestion=" ".join(suggestions) if suggestions else None,
                        )
                    )
                    continue

                if cat_label is None:
                    notes.append(f"只按点位索引 {cat_idx} 核对数值，分类标签未知，未核验标签。")

                # 4. Read chart cache value
                cache_num: float | int | None = None
                if not ser.has_val_cache:
                    unverifiable_reasons.append("chart_cache_missing")
                    suggestions.append(
                        f"图表 {chart_id} 系列 '{ser.name}'（index={ser.series_index}）缺少 <c:numCache> 数值缓存。"
                    )
                elif cat_idx not in ser.val_cache_points or ser.val_cache_points[cat_idx] is None:
                    unverifiable_reasons.append("chart_cache_point_missing")
                    suggestions.append(
                        f"图表 {chart_id} 系列 '{ser.name}' 分类 '{cat_label}'（idx={cat_idx}）缺少数值缓存点。"
                    )
                else:
                    cache_num = ser.val_cache_points[cat_idx]

                # 5. Read embedded workbook cell value via chart value formula
                emb_cell_info: CellValueInfo | None = None
                emb_location: str | None = None
                emb_num: float | int | None = None

                if chart.external_link_target:
                    unverifiable_reasons.append("chart_uses_external_link")
                    suggestions.append(
                        f"图表引用外部链接 ({chart.external_link_target}) 而非内嵌工作簿，无法验证内嵌数据。"
                    )
                elif emb_open_error is not None:
                    unverifiable_reasons.append("embedded_workbook_unreadable")
                    suggestions.append(emb_open_error)
                elif not chart.has_embedded_workbook or emb_reader is None:
                    unverifiable_reasons.append("embedded_workbook_missing")
                    suggestions.append(f"图表 {chart_id} 未包含内嵌 Excel 工作簿。")
                elif not ser.val_formula:
                    unverifiable_reasons.append("chart_value_formula_missing")
                    suggestions.append(
                        f"图表 {chart_id} 系列 '{ser.name}' 缺少单元格引用公式 (<c:val>/<c:numRef>/<c:f>)，无法定位内嵌工作簿单元格。"
                    )
                else:
                    try:
                        val_range = parse_chart_1d_range(ser.val_formula)
                    except ValueError as exc:
                        unverifiable_reasons.append("chart_value_formula_unparseable")
                        suggestions.append(f"无法解析系列引用公式 {ser.val_formula!r}: {exc}")
                    else:
                        if cat_idx >= len(val_range.cells):
                            unverifiable_reasons.append("embedded_cell_out_of_formula_range")
                            suggestions.append(
                                f"点索引 {cat_idx} 超出系列引用范围 {ser.val_formula}（共 {len(val_range.cells)} 个单元格）。"
                            )
                        else:
                            emb_cell_coord = val_range.cells[cat_idx]
                            emb_location = f"{format_sheet_prefix(val_range.sheet)}!{emb_cell_coord}"
                            emb_cell_info = emb_reader.read_cell(val_range.sheet, emb_cell_coord)
                            if emb_cell_info.value_source == "missing":
                                unverifiable_reasons.append("embedded_sheet_not_found")
                                suggestions.append(
                                    f"PPT 内嵌工作簿中未找到工作表 '{val_range.sheet}'（引用公式：{ser.val_formula}）。"
                                )
                            else:
                                if emb_cell_info.is_formula:
                                    if emb_cell_info.value_source == "saved_formula_result":
                                        notes.append(
                                            f"PPT 内嵌工作簿单元格 {emb_location} 为公式（{emb_cell_info.formula}），"
                                            "当前读取的是文件已保存的计算结果（未重新计算公式）。"
                                        )
                                    else:
                                        unverifiable_reasons.append("embedded_workbook_formula_no_saved_result")
                                        suggestions.append(
                                            f"PPT 内嵌工作簿公式单元格 {emb_location}（{emb_cell_info.formula}）未保存缓存结果。"
                                        )
                                if isinstance(emb_cell_info.value, (int, float)) and not isinstance(emb_cell_info.value, bool):
                                    emb_num = emb_cell_info.value
                                elif emb_cell_info.value_source != "formula_without_saved_result":
                                    unverifiable_reasons.append("embedded_workbook_value_not_numeric")
                                    suggestions.append(
                                        f"PPT 内嵌工作簿单元格 {emb_location} 的保存值不是有效数字（当前值：{emb_cell_info.value!r}）。"
                                    )

                # 6. Compare values & classify status
                ppt_internal_conflict = False
                if cache_num is not None and emb_num is not None and not numbers_equal(cache_num, emb_num, tolerance):
                    ppt_internal_conflict = True

                if unverifiable_reasons:
                    status = "unverifiable"
                else:
                    assert cache_num is not None and emb_num is not None and ext_num is not None
                    cache_eq_emb = numbers_equal(cache_num, emb_num, tolerance)
                    emb_eq_ext = numbers_equal(emb_num, ext_num, tolerance)
                    cache_eq_ext = numbers_equal(cache_num, ext_num, tolerance)
                    if cache_eq_emb and emb_eq_ext:
                        status = "match"
                    else:
                        status = "diff"
                        if not cache_eq_emb and emb_eq_ext:
                            diff_reasons.append("ppt_cache_differs_from_embedded_and_external")
                            suggestions.append(
                                f"图表缓存（{cache_num}）与内嵌工作簿/外部 Excel（{ext_num}）不一致，可按 excel_to_ppt 同步更新图表缓存。"
                            )
                        elif cache_eq_emb and not emb_eq_ext:
                            diff_reasons.append("external_excel_differs_from_ppt")
                            suggestions.append(
                                f"PPT 图表与内嵌工作簿均为 {emb_num}，外部 Excel（{ext_location}）为 {ext_num}；可指定 ppt_to_excel 或 excel_to_ppt 同步。"
                            )
                        elif not cache_eq_emb and cache_eq_ext:
                            diff_reasons.append("ppt_internal_conflict")
                            diff_reasons.append("embedded_workbook_differs_from_chart_cache_and_external")
                            suggestions.append(
                                f"PPT 内部冲突：图表缓存为 {cache_num}、内嵌工作簿（{emb_location}）为 {emb_num}、外部 Excel 为 {ext_num}。"
                            )
                        else:
                            diff_reasons.append("ppt_internal_conflict")
                            diff_reasons.append("all_three_sources_differ")
                            suggestions.append(
                                f"三处数值均不一致：图表缓存={cache_num}，内嵌工作簿({emb_location})={emb_num}，外部 Excel({ext_location})={ext_num}。"
                            )

                results.append(
                    AuditPointResult(
                        mapping_index=idx,
                        status=status,
                        series=ser.name,
                        series_index=ser.series_index,
                        category=cat_label,
                        category_index=cat_idx,
                        chart_cache_value=cache_num,
                        embedded_workbook_value=emb_cell_info.value if emb_cell_info else None,
                        external_excel_value=ext_cell_info.value if ext_cell_info else None,
                        embedded_location=emb_location,
                        external_location=ext_location,
                        embedded_cell_info=emb_cell_info,
                        external_cell_info=ext_cell_info,
                        ppt_internal_conflict=ppt_internal_conflict,
                        diff_reasons=diff_reasons,
                        unverifiable_reasons=unverifiable_reasons,
                        notes=notes,
                        suggestion=" ".join(suggestions) if suggestions else None,
                    )
                )
    finally:
        if emb_reader is not None:
            emb_reader.close()

    return AuditChartResult(
        pptx_path=str(pptx_file),
        xlsx_path=str(xlsx_file),
        chart_id=chart_id,
        slide_number=chart.slide_number,
        chart_type=chart.chart_type,
        summary=_build_summary(results),
        points=results,
        warnings=list(chart.warnings),
    )
