"""Three-way audit engine: PPT chart cache vs PPT embedded workbook vs external Excel."""

from __future__ import annotations

from pathlib import Path

from .a1_utils import format_sheet_prefix, numbers_equal, parse_chart_1d_range, parse_single_cell_ref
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


def _check_category_value_range_alignment(
    ser: ParsedSeries,
) -> tuple[str | None, str | None]:
    """Ensure <c:cat> range and <c:val> range have matching length and aligned row/col indices."""
    if not ser.cat_formula or not ser.val_formula or ser.embedded_cat_error:
        return None, None
    try:
        cat_rng = parse_chart_1d_range(ser.cat_formula)
        val_rng = parse_chart_1d_range(ser.val_formula)
    except ValueError:
        return None, None

    if len(cat_rng.cells) != len(val_rng.cells):
        return (
            "category_value_range_mismatch",
            (
                f"系列 '{ser.name}' 的分类范围 {ser.cat_formula}（{len(cat_rng.cells)} 格）"
                f"与数值范围 {ser.val_formula}（{len(val_rng.cells)} 格）长度不一致，引用不明。"
            ),
        )
    if cat_rng.sheet == val_rng.sheet and len(cat_rng.cells) > 1:
        c_refs = [parse_single_cell_ref(c) for c in cat_rng.cells]
        v_refs = [parse_single_cell_ref(v) for v in val_rng.cells]
        cat_vertical = c_refs[0].col == c_refs[-1].col
        val_vertical = v_refs[0].col == v_refs[-1].col
        if cat_vertical != val_vertical:
            return (
                "category_value_range_misaligned",
                f"系列 '{ser.name}' 的分类范围 {ser.cat_formula} 与数值范围 {ser.val_formula} 方向不一致，引用不明。",
            )
        if cat_vertical and [c.row for c in c_refs] != [v.row for v in v_refs]:
            return (
                "category_value_range_misaligned",
                f"系列 '{ser.name}' 的分类范围 {ser.cat_formula} 与数值范围 {ser.val_formula} 行号未对齐，引用不明。",
            )
        if (not cat_vertical) and [c.col for c in c_refs] != [v.col for v in v_refs]:
            return (
                "category_value_range_misaligned",
                f"系列 '{ser.name}' 的分类范围 {ser.cat_formula} 与数值范围 {ser.val_formula} 列号未对齐，引用不明。",
            )
    return None, None


def _resolve_and_verify_category(
    chart: ParsedChart,
    ser: ParsedSeries,
    mapping: PointMapping,
    emb_available: bool,
) -> tuple[
    int | None,
    str | None,
    str | None,
    str | None,
    str | None,
    list[str],
    list[str],
]:
    """Verify chart category cache and embedded workbook category range, returning:
    `(cat_idx, canonical_category, cache_category, emb_category, emb_cat_location, errors, suggestions)`.
    """
    errors: list[str] = []
    suggestions: list[str] = []
    part_loc = f"{chart.chart_part}::series[{ser.series_index}]({ser.name})"

    if not ser.has_cat_element:
        if mapping.category is not None:
            errors.append("category_label_unverified")
            suggestions.append(
                f"{part_loc} 缺少分类定义 (<c:cat>)，无法核实提供的分类标签 {mapping.category!r}。"
            )
        else:
            errors.append("chart_category_missing")
            suggestions.append(
                f"{part_loc}::pt[{mapping.category_index}] 缺少分类定义 (<c:cat>) 及内嵌工作簿分类范围，引用不明，已拒绝盲写。"
            )
        return mapping.category_index, None, None, None, None, errors, suggestions

    if ser.category_cache_missing or not ser.cache_categories:
        errors.append("chart_category_cache_missing")
        suggestions.append(f"{part_loc} 缺少图表分类缓存 (<c:strCache>/<c:numCache>)，引用不明。")

    if emb_available:
        if not ser.cat_formula:
            errors.append("chart_category_formula_missing")
            suggestions.append(f"{part_loc} 缺少内嵌工作簿分类引用公式 (<c:cat>//<c:f>)，分类范围引用不明。")
        elif ser.embedded_cat_error:
            errors.append(ser.embedded_cat_error)
            suggestions.append(f"{part_loc} 内嵌工作簿分类引用公式 {ser.cat_formula!r} 无效或工作表缺失。")

    rng_err, rng_msg = _check_category_value_range_alignment(ser)
    if rng_err:
        errors.append(rng_err)
        if rng_msg:
            suggestions.append(rng_msg)

    cache_by_label: dict[str, list[int]] = {}
    for i, lbl in sorted(ser.cache_categories.items()):
        if lbl != "":
            cache_by_label.setdefault(lbl, []).append(i)
    emb_by_label: dict[str, list[int]] = {}
    for i, lbl in sorted(ser.embedded_categories.items()):
        if lbl != "":
            emb_by_label.setdefault(lbl, []).append(i)

    max_len = max(
        ser.point_count,
        (max(ser.cache_categories.keys()) + 1) if ser.cache_categories else 0,
        (max(ser.embedded_categories.keys()) + 1) if ser.embedded_categories else 0,
    )

    if mapping.category_index is not None:
        idx = mapping.category_index
        if idx < 0 or (max_len > 0 and idx >= max_len):
            errors.append("category_index_out_of_range")
            suggestions.append(f"category_index={idx} 超出范围（可用 0..{max(max_len - 1, 0)}）。")
            return None, None, None, None, None, errors, suggestions

        cache_lbl = ser.cache_categories.get(idx)
        emb_lbl = ser.embedded_categories.get(idx)
        emb_cat_loc = ser.embedded_cat_cells.get(idx)

        if not ser.category_cache_missing and (cache_lbl is None or cache_lbl == ""):
            errors.append("chart_category_point_missing")
            suggestions.append(f"{part_loc}::pt[{idx}] 缺少图表分类缓存标签。")
        if emb_available and ser.cat_formula and not ser.embedded_cat_error and (emb_lbl is None or emb_lbl == ""):
            errors.append("embedded_category_point_missing")
            suggestions.append(f"内嵌工作簿分类单元格 {emb_cat_loc or idx} 缺少分类标签。")

        if cache_lbl and emb_lbl and cache_lbl != emb_lbl:
            errors.append("category_label_conflict")
            suggestions.append(
                f"分类标签冲突（显式 category_index={idx} 不可跳过）：图表缓存 {part_loc}::pt[{idx}] 为 {cache_lbl!r}，"
                f"但内嵌工作簿 {emb_cat_loc} 为 {emb_lbl!r}。"
            )

        if mapping.category is not None:
            if (cache_lbl and cache_lbl != mapping.category) or (emb_lbl and emb_lbl != mapping.category):
                if "category_label_conflict" not in errors:
                    errors.append("category_label_index_mismatch")
                suggestions.append(
                    f"category_index={idx} 对应图表缓存={cache_lbl!r}、内嵌工作簿({emb_cat_loc})={emb_lbl!r}，"
                    f"与提供的 category={mapping.category!r} 不一致。"
                )

        for check_lbl in {x for x in (cache_lbl, emb_lbl, mapping.category) if x}:
            c_dups = cache_by_label.get(check_lbl, [])
            e_dups = emb_by_label.get(check_lbl, [])
            if len(c_dups) > 1 or len(e_dups) > 1:
                errors.append("duplicate_category_label")
                e_locs = [ser.embedded_cat_cells.get(i, str(i)) for i in e_dups]
                suggestions.append(
                    f"检测到重复分类标签 {check_lbl!r}（图表缓存 idx={c_dups}，内嵌工作簿 {e_locs}），显式索引不可跳过重复标签冲突。"
                )
                break

        canonical = cache_lbl if (cache_lbl and emb_lbl and cache_lbl == emb_lbl) else (cache_lbl or emb_lbl)
        return idx, canonical, cache_lbl, emb_lbl, emb_cat_loc, errors, suggestions

    assert mapping.category is not None
    target_cat = mapping.category
    c_idxs = cache_by_label.get(target_cat, [])
    e_idxs = emb_by_label.get(target_cat, [])

    if len(c_idxs) > 1 or len(e_idxs) > 1:
        errors.append("duplicate_category_label")
        errors.append("ambiguous_category_label")
        e_locs = [ser.embedded_cat_cells.get(i, str(i)) for i in e_idxs]
        suggestions.append(
            f"存在重复分类标签 {target_cat!r}（图表缓存 idx={c_idxs}，内嵌工作簿 {e_locs}），已停止写入以防错行。"
        )
        return None, None, None, None, None, errors, suggestions

    if not ser.category_cache_missing and emb_available and ser.cat_formula and not ser.embedded_cat_error:
        if not c_idxs and not e_idxs:
            available = [f"{i}:{lbl}" for i, lbl in sorted(ser.cache_categories.items())]
            errors.append("category_not_found")
            suggestions.append(f"系列 '{ser.name}' 中未找到分类 {target_cat!r}。可选分类：{available}。")
            return None, None, None, None, None, errors, suggestions
        if c_idxs != e_idxs:
            errors.append("category_label_conflict")
            c_desc = [
                f"{part_loc}::pt[{i}]={ser.cache_categories.get(i)!r} (内嵌 {ser.embedded_cat_cells.get(i)}={ser.embedded_categories.get(i)!r})"
                for i in c_idxs
            ]
            e_desc = [
                f"{ser.embedded_cat_cells.get(i)}={ser.embedded_categories.get(i)!r} (图表缓存 pt[{i}]={ser.cache_categories.get(i)!r})"
                for i in e_idxs
            ]
            suggestions.append(
                f"PPT 图表分类缓存与内嵌工作簿标签冲突：分类 {target_cat!r} 在图表缓存位于 {c_desc or '未找到'}，"
                f"而在内嵌工作簿位于 {e_desc or '未找到'}。已停止写入以防写错行。"
            )
            return None, None, None, None, None, errors, suggestions

        idx = c_idxs[0]
        return (
            idx,
            target_cat,
            ser.cache_categories.get(idx),
            ser.embedded_categories.get(idx),
            ser.embedded_cat_cells.get(idx),
            errors,
            suggestions,
        )

    # Fallback when embedded workbook or category cache is already unavailable (errors already populated above)
    cand = c_idxs or e_idxs
    if not cand:
        errors.append("category_not_found")
        suggestions.append(f"系列 '{ser.name}' 中未找到分类 {target_cat!r}。")
        return None, None, None, None, None, errors, suggestions
    idx = cand[0]
    return (
        idx,
        target_cat,
        ser.cache_categories.get(idx),
        ser.embedded_categories.get(idx),
        ser.embedded_cat_cells.get(idx),
        errors,
        suggestions,
    )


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

                if ser.series_name_conflict is not None:
                    c_sname, emb_sloc, e_sname = ser.series_name_conflict
                    unverifiable_reasons.append("series_label_conflict")
                    suggestions.append(
                        f"系列名称冲突：图表缓存系列名为 {c_sname!r}，但内嵌工作簿 {emb_sloc} 为 {e_sname!r}。"
                    )

                # 3. Verify chart category cache + embedded workbook category range + external Excel mapping
                emb_available = (
                    not chart.external_link_target
                    and emb_open_error is None
                    and chart.has_embedded_workbook
                    and emb_reader is not None
                )
                (
                    cat_idx,
                    cat_label,
                    cache_cat_label,
                    emb_cat_label,
                    emb_cat_location,
                    cat_errors,
                    cat_msgs,
                ) = _resolve_and_verify_category(chart, ser, mapping, emb_available=emb_available)
                for code in cat_errors:
                    if code not in unverifiable_reasons:
                        unverifiable_reasons.append(code)
                suggestions.extend(cat_msgs)

                ext_cat_label: str | None = None
                ext_cat_location: str | None = None
                if parsed_ext is not None and parsed_ext.sheet is not None and cat_label:
                    series_cat_set = set(ser.cache_categories.values()) | set(ser.embedded_categories.values())
                    ext_cat_label, ext_cat_location, ext_cat_err, ext_cat_msg = (
                        ext_reader.inspect_external_category_alignment(
                            sheet=parsed_ext.sheet,
                            col=parsed_ext.col,
                            row=parsed_ext.row,
                            expected_category=cat_label,
                            series_categories=series_cat_set,
                        )
                    )
                    if ext_cat_err is not None:
                        if ext_cat_err not in unverifiable_reasons:
                            unverifiable_reasons.append(ext_cat_err)
                        if ext_cat_msg:
                            suggestions.append(ext_cat_msg)

                if cat_idx is None:
                    results.append(
                        AuditPointResult(
                            mapping_index=idx,
                            status="unverifiable",
                            series=ser.name,
                            series_index=ser.series_index,
                            category=mapping.category,
                            category_index=mapping.category_index,
                            chart_cache_category=cache_cat_label,
                            embedded_workbook_category=emb_cat_label,
                            external_excel_category=ext_cat_label,
                            embedded_category_location=emb_cat_location,
                            external_category_location=ext_cat_location,
                            external_excel_value=ext_cell_info.value if ext_cell_info else None,
                            external_location=ext_location,
                            external_cell_info=ext_cell_info,
                            unverifiable_reasons=unverifiable_reasons,
                            notes=notes,
                            suggestion=" ".join(suggestions) if suggestions else None,
                        )
                    )
                    continue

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
                        chart_cache_category=cache_cat_label,
                        embedded_workbook_category=emb_cat_label,
                        external_excel_category=ext_cat_label,
                        embedded_category_location=emb_cat_location,
                        external_category_location=ext_cat_location,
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
