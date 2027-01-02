"""Transactional 3-way chart sync engine with preview, readback verification, and rollback."""

from __future__ import annotations

import hashlib
import os
import shutil
import tempfile
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .a1_utils import normalize_numeric_for_write, numbers_equal
from .audit_engine import audit_chart_values
from .excel_io import write_updated_xlsx_file
from .models import (
    BlockedItem,
    ConflictResolution,
    PlannedChange,
    PointMapping,
    RollbackReport,
    SyncChartResult,
    SyncMode,
    VerificationReport,
)
from .pptx_charts import parse_presentation, write_updated_pptx_file


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _default_synced_path(source_path: Path) -> Path:
    candidate = source_path.with_name(f"{source_path.stem}.synced{source_path.suffix}")
    if not os.path.lexists(candidate):
        return candidate
    idx = 1
    while True:
        alt = source_path.with_name(f"{source_path.stem}.synced_{idx}{source_path.suffix}")
        if not os.path.lexists(alt):
            return alt
        idx += 1


def _make_backup_path(source_path: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = source_path.with_name(f"{source_path.stem}.bak.{stamp}{source_path.suffix}")
    if not os.path.lexists(candidate):
        return candidate
    idx = 1
    while True:
        alt = source_path.with_name(f"{source_path.stem}.bak.{stamp}_{idx}{source_path.suffix}")
        if not os.path.lexists(alt):
            return alt
        idx += 1


def _safe_unlink(path: Path | None) -> None:
    if path is None:
        return
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


def _paths_alias(a: Path, b: Path) -> bool:
    if os.path.normcase(str(a.resolve())) == os.path.normcase(str(b.resolve())):
        return True
    try:
        return a.samefile(b)
    except FileNotFoundError:
        return False


def _validate_outputs(
    src_pptx: Path, src_xlsx: Path, dest_pptx: Path, dest_xlsx: Path,
    write_pptx: bool, write_xlsx: bool, overwrite: bool,
) -> list[BlockedItem]:
    issues: list[BlockedItem] = []

    def block(code: str, msg: str, path: Path) -> None:
        issues.append(BlockedItem(mapping_index=-1, code=code, message=msg, location=str(path)))

    for kind, source, other_source, target, needs_write in (
        ("pptx", src_pptx, src_xlsx, dest_pptx, write_pptx),
        ("xlsx", src_xlsx, src_pptx, dest_xlsx, write_xlsx),
    ):
        if not needs_write:
            continue
        if _paths_alias(target, other_source):
            block("conflicting_output_path", "输出路径与另一份源文件是同一文件。", target)
        if not overwrite and _paths_alias(target, source):
            block("overwrite_required", "输出路径与源文件相同；请指定新路径或启用备份覆盖模式。", target)
        if target.suffix.lower() != "." + kind:
            block("invalid_output_suffix", f"输出文件必须使用 .{kind} 后缀。", target)
        if not overwrite and os.path.lexists(target):
            block("output_exists", "非覆盖模式不允许替换已有输出文件，请指定新路径。", target)
        if overwrite and target.is_symlink():
            block("conflicting_output_path", "覆盖模式不允许通过文件符号链接写入。", target)
        if overwrite and target.stat().st_nlink > 1:
            block("conflicting_output_path", "覆盖模式不允许覆盖有多个硬链接的源文件。", target)
    if write_pptx and write_xlsx and _paths_alias(dest_pptx, dest_xlsx):
        block("conflicting_output_path", "PPTX 与 XLSX 输出不能指向同一文件。", dest_pptx)
    return issues


@dataclass(frozen=True)
class _ExpectedPointReadback:
    value: float | int
    series: str
    series_index: int
    category: str
    category_index: int
    embedded_location: str
    embedded_category_location: str
    external_location: str
    external_category_location: str


def _verify_published_values(
    pptx_path: Path,
    xlsx_path: Path,
    chart_id: str,
    mappings: list[PointMapping],
    expected_by_index: dict[int, _ExpectedPointReadback],
    tolerance: float,
) -> VerificationReport:
    audit_after = audit_chart_values(pptx_path, xlsx_path, chart_id, mappings, tolerance)
    mismatches: list[dict[str, object]] = []
    for idx, pt in enumerate(audit_after.points):
        exp = expected_by_index[idx]
        categories_ok = (
            bool(exp.category)
            and pt.category == exp.category
            and pt.chart_cache_category == exp.category
            and pt.embedded_workbook_category == exp.category
            and pt.external_excel_category == exp.category
            and pt.category_index == exp.category_index
            and pt.series == exp.series
            and pt.series_index == exp.series_index
        )
        cells_ok = (
            bool(exp.embedded_location)
            and bool(exp.embedded_category_location)
            and bool(exp.external_location)
            and bool(exp.external_category_location)
            and pt.embedded_location == exp.embedded_location
            and pt.embedded_category_location == exp.embedded_category_location
            and pt.external_location == exp.external_location
            and pt.external_category_location == exp.external_category_location
        )
        values_ok = (
            pt.status == "match"
            and pt.chart_cache_value is not None
            and isinstance(pt.embedded_workbook_value, (int, float))
            and isinstance(pt.external_excel_value, (int, float))
            and numbers_equal(pt.chart_cache_value, exp.value, tolerance)
            and numbers_equal(pt.embedded_workbook_value, exp.value, tolerance)
            and numbers_equal(pt.external_excel_value, exp.value, tolerance)
        )
        if not (categories_ok and cells_ok and values_ok):
            mismatches.append({
                "mapping_index": idx,
                "expected_value": exp.value,
                "expected_category": exp.category,
                "expected_embedded_location": exp.embedded_location,
                "expected_external_location": exp.external_location,
                "status": pt.status,
                "actual_category": pt.category,
                "chart_cache_category": pt.chart_cache_category,
                "embedded_workbook_category": pt.embedded_workbook_category,
                "external_excel_category": pt.external_excel_category,
                "embedded_location": pt.embedded_location,
                "external_location": pt.external_location,
                "chart_cache_value": pt.chart_cache_value,
                "embedded_workbook_value": pt.embedded_workbook_value,
                "external_excel_value": pt.external_excel_value,
                "diff_reasons": pt.diff_reasons,
                "unverifiable_reasons": pt.unverifiable_reasons,
            })
    verified = (
        audit_after.summary.overall_status == "match"
        and len(audit_after.points) == len(mappings)
        and not mismatches
    )
    return VerificationReport(
        verified=verified, audit_overall_status=audit_after.summary.overall_status,
        matched_count=audit_after.summary.matched_count, diff_count=audit_after.summary.diff_count,
        unverifiable_count=audit_after.summary.unverifiable_count,
        mismatched_expected_points=mismatches,
        conclusion=(
            f"回读验证通过：{audit_after.summary.matched_count}/{audit_after.summary.total_points} 个点位三处分类、单元格与数值均与预期一致。"
            if verified else "回读验证失败：分类、单元格或数值未达到预期。"
        ),
    )



def sync_chart_values(
    pptx_path: Path | str,
    xlsx_path: Path | str,
    chart_id: str,
    mappings: list[PointMapping],
    mode: SyncMode,
    dry_run: bool = True,
    overwrite: bool = False,
    output_pptx_path: Path | str | None = None,
    output_xlsx_path: Path | str | None = None,
    conflict_resolution: ConflictResolution = "report",
    tolerance: float = 1e-9,
    _before_replace_hook: Callable[[str, Path], None] | None = None,
) -> SyncChartResult:
    """Preview or execute a verified 3-way synchronization across PPTX and XLSX.

    Transaction guarantees:
    1. All formula write targets, PPT internal conflicts (unless explicitly resolved),
       and unverifiable/ambiguous mappings pause execution without touching any files.
    2. Modifications are staged into temporary files first.
    3. `audit_chart_values` reads back the staged files to verify all three values match
       expected values before publishing.
    4. In `overwrite=True` mode, backups of every modified file are written before
       replacement; if any replacement fails mid-flight, all already-replaced files are
       restored from backup and verified by SHA-256.
    """
    src_pptx = Path(pptx_path)
    src_xlsx = Path(xlsx_path)

    if not mappings:
        return SyncChartResult(
            status="paused",
            mode=mode,
            dry_run=dry_run,
            overwrite=overwrite,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            blocked_items=[
                BlockedItem(
                    mapping_index=-1,
                    code="empty_mappings",
                    message="至少需要提供一条明确的点位映射（mappings 不能为空）。",
                )
            ],
        )

    original_hashes = {p: _sha256_file(p) for p in (src_pptx, src_xlsx)}
    audit_before = audit_chart_values(
        pptx_path=src_pptx,
        xlsx_path=src_xlsx,
        chart_id=chart_id,
        mappings=mappings,
        tolerance=tolerance,
    )

    parsed_pres = parse_presentation(src_pptx)
    chart_obj = next((c for c in parsed_pres.charts if c.chart_id == chart_id), None)

    planned_changes: list[PlannedChange] = []
    blocked_items: list[BlockedItem] = []
    notes: list[str] = []

    expected_by_index: dict[int, _ExpectedPointReadback] = {}
    cache_updates: dict[tuple[int, int], float | int] = {}
    embedded_updates: dict[tuple[str, str], float | int] = {}
    external_updates: dict[tuple[str, str], float | int] = {}

    for idx, (mapping, pt) in enumerate(zip(mappings, audit_before.points)):
        for n in pt.notes:
            notes.append(f"[mapping #{idx}] {n}")

        # 1. Check fundamental audit/unverifiable issues
        if pt.status == "unverifiable":
            blocked_items.append(
                BlockedItem(
                    mapping_index=idx,
                    code=pt.unverifiable_reasons[0] if pt.unverifiable_reasons else "unverifiable",
                    message=pt.suggestion or f"映射 #{idx} 无法验证：{pt.unverifiable_reasons}",
                    location=pt.embedded_location or pt.external_location or chart_id,
                    details={
                        "unverifiable_reasons": pt.unverifiable_reasons,
                        "series": pt.series,
                        "series_index": pt.series_index,
                        "category": pt.category,
                        "category_index": pt.category_index,
                    },
                    suggestion=pt.suggestion,
                )
            )
            continue

        assert chart_obj is not None
        assert pt.series is not None and pt.series_index is not None
        assert pt.category is not None and pt.category_index is not None
        assert pt.embedded_cell_info is not None and pt.embedded_cell_info.sheet and pt.embedded_cell_info.cell
        assert pt.external_cell_info is not None and pt.external_cell_info.sheet and pt.external_cell_info.cell
        assert pt.embedded_location is not None and pt.external_location is not None
        assert pt.embedded_category_location is not None and pt.external_category_location is not None

        emb_sheet, emb_cell = pt.embedded_cell_info.sheet, pt.embedded_cell_info.cell
        ext_sheet, ext_cell = pt.external_cell_info.sheet, pt.external_cell_info.cell
        cache_loc = f"{chart_obj.chart_part}::series[{pt.series_index}]({pt.series})::pt[{pt.category_index}]({pt.category})"
        emb_full_loc = f"{chart_obj.embedded_workbook_part}::{pt.embedded_location}"
        ext_full_loc = f"{src_xlsx.name}::{pt.external_location}"

        # 2. Mode-specific target value & guards
        update_cache = False
        update_embedded = False
        update_external = False
        target_value: float | int

        if mode == "excel_to_ppt":
            assert isinstance(pt.external_excel_value, (int, float))
            target_value = normalize_numeric_for_write(pt.external_excel_value)
            update_cache = True
            update_embedded = True

        elif mode == "ppt_to_excel":
            if pt.ppt_internal_conflict:
                if conflict_resolution == "report":
                    blocked_items.append(
                        BlockedItem(
                            mapping_index=idx,
                            code="ppt_internal_conflict",
                            message=(
                                f"PPT 内部数据冲突：第 {chart_obj.slide_number} 页图表 {chart_id} 的 "
                                f"'{pt.series}' / '{pt.category}' 图表缓存值为 {pt.chart_cache_value}，"
                                f"但内嵌工作簿（{emb_full_loc}）为 {pt.embedded_workbook_value}（外部 Excel {ext_full_loc} 为 {pt.external_excel_value}）。"
                                "已暂停该项同步，请明确指定采用哪一边或改用 set_value 指定新值。"
                            ),
                            location=f"slide {chart_obj.slide_number} / {chart_id} / {emb_full_loc}",
                            details={
                                "chart_cache_value": pt.chart_cache_value,
                                "embedded_workbook_value": pt.embedded_workbook_value,
                                "external_excel_value": pt.external_excel_value,
                                "embedded_location": emb_full_loc,
                                "external_location": ext_full_loc,
                            },
                            suggestion=(
                                "请明确传入 conflict_resolution='use_embedded' 或 'use_chart_cache'，"
                                "或改用 mode='set_value' 并提供 new_value 同步两边。"
                            ),
                        )
                    )
                    continue
                if conflict_resolution == "use_embedded":
                    assert isinstance(pt.embedded_workbook_value, (int, float))
                    target_value = normalize_numeric_for_write(pt.embedded_workbook_value)
                    update_external = True
                    update_cache = True
                    notes.append(
                        f"[mapping #{idx}] 按用户指定的 conflict_resolution='use_embedded' 取内嵌工作簿值 {target_value}，同时修复图表缓存并回写外部 Excel。"
                    )
                else:  # use_chart_cache
                    assert isinstance(pt.chart_cache_value, (int, float))
                    target_value = normalize_numeric_for_write(pt.chart_cache_value)
                    update_external = True
                    update_embedded = True
                    notes.append(
                        f"[mapping #{idx}] 按用户指定的 conflict_resolution='use_chart_cache' 取图表缓存值 {target_value}，同时更新内嵌工作簿并回写外部 Excel。"
                    )
            else:
                assert isinstance(pt.embedded_workbook_value, (int, float))
                target_value = normalize_numeric_for_write(pt.embedded_workbook_value)
                update_external = True

        elif mode == "set_value":
            if mapping.new_value is None:
                blocked_items.append(
                    BlockedItem(
                        mapping_index=idx,
                        code="missing_new_value",
                        message=f"mode='set_value' 要求为映射 #{idx}（{pt.series} / {pt.category}）提供明确的数值 new_value。",
                        location=ext_full_loc,
                    )
                )
                continue
            target_value = normalize_numeric_for_write(mapping.new_value)
            update_cache = True
            update_embedded = True
            update_external = True
        else:  # pragma: no cover - pydantic guards literal
            raise ValueError(f"Unsupported sync mode: {mode}")

        # 3. Formula write-target guards (pause and report exact location!)
        formula_blocked = False
        if update_embedded and pt.embedded_cell_info.is_formula:
            # Pause if writing to a formula cell (even if current saved result happens to match)
            blocked_items.append(
                BlockedItem(
                    mapping_index=idx,
                    code="formula_write_target_embedded",
                    message=(
                        f"PPT 内嵌工作簿目标单元格 {emb_full_loc} 包含公式（{pt.embedded_cell_info.formula}），"
                        "禁止覆盖公式单元格，已暂停该项。"
                    ),
                    location=emb_full_loc,
                    details={
                        "target": "ppt_embedded_workbook",
                        "file": str(src_pptx),
                        "embedded_part": chart_obj.embedded_workbook_part,
                        "sheet": emb_sheet,
                        "cell": emb_cell,
                        "formula": pt.embedded_cell_info.formula,
                        "saved_value": pt.embedded_workbook_value,
                    },
                    suggestion="请改为修改公式引用的上游常量单元格，或在确认解除公式后再同步。",
                )
            )
            formula_blocked = True

        if update_external and pt.external_cell_info.is_formula:
            blocked_items.append(
                BlockedItem(
                    mapping_index=idx,
                    code="formula_write_target_external",
                    message=(
                        f"外部 Excel 目标单元格 {ext_full_loc} 包含公式（{pt.external_cell_info.formula}），"
                        "禁止覆盖公式单元格，已暂停该项。"
                    ),
                    location=ext_full_loc,
                    details={
                        "target": "external_excel",
                        "file": str(src_xlsx),
                        "sheet": ext_sheet,
                        "cell": ext_cell,
                        "formula": pt.external_cell_info.formula,
                        "saved_value": pt.external_excel_value,
                    },
                    suggestion="请改为修改外部 Excel 中公式引用的源常量单元格，或在确认后手动调整工作表公式。",
                )
            )
            formula_blocked = True

        if formula_blocked:
            continue

        # 4. Duplicate target collision guard within the same sync call
        dup_conflict = False
        if update_cache:
            key = (pt.series_index, pt.category_index)
            if key in cache_updates and not numbers_equal(cache_updates[key], target_value, tolerance):
                blocked_items.append(
                    BlockedItem(
                        mapping_index=idx,
                        code="conflicting_duplicate_mapping",
                        message=f"同一图表数据点 {cache_loc} 被指定了不同的目标值：{cache_updates[key]} vs {target_value}。",
                        location=cache_loc,
                    )
                )
                dup_conflict = True
        if update_embedded:
            key = (emb_sheet, emb_cell)
            if key in embedded_updates and not numbers_equal(embedded_updates[key], target_value, tolerance):
                blocked_items.append(
                    BlockedItem(
                        mapping_index=idx,
                        code="conflicting_duplicate_mapping",
                        message=f"同一内嵌工作簿单元格 {emb_full_loc} 被指定了不同的目标值：{embedded_updates[key]} vs {target_value}。",
                        location=emb_full_loc,
                    )
                )
                dup_conflict = True
        if update_external:
            key = (ext_sheet, ext_cell)
            if key in external_updates and not numbers_equal(external_updates[key], target_value, tolerance):
                blocked_items.append(
                    BlockedItem(
                        mapping_index=idx,
                        code="conflicting_duplicate_mapping",
                        message=f"同一外部 Excel 单元格 {ext_full_loc} 被指定了不同的目标值：{external_updates[key]} vs {target_value}。",
                        location=ext_full_loc,
                    )
                )
                dup_conflict = True
        if dup_conflict:
            continue

        expected_by_index[idx] = _ExpectedPointReadback(
            value=target_value,
            series=pt.series,
            series_index=pt.series_index,
            category=pt.category,
            category_index=pt.category_index,
            embedded_location=pt.embedded_location,
            embedded_category_location=pt.embedded_category_location,
            external_location=pt.external_location,
            external_category_location=pt.external_category_location,
        )

        # 5. Record planned changes
        if update_cache:
            changed = not (
                pt.chart_cache_value is not None
                and numbers_equal(pt.chart_cache_value, target_value, tolerance)
            )
            planned_changes.append(
                PlannedChange(
                    mapping_index=idx,
                    target="ppt_chart_cache",
                    file_path=str(src_pptx),
                    location=cache_loc,
                    series=pt.series,
                    series_index=pt.series_index,
                    category=pt.category,
                    category_index=pt.category_index,
                    old_value=pt.chart_cache_value,
                    new_value=target_value,
                    changed=changed,
                )
            )
            if changed:
                cache_updates[(pt.series_index, pt.category_index)] = target_value

        if update_embedded:
            changed = not (
                isinstance(pt.embedded_workbook_value, (int, float))
                and numbers_equal(pt.embedded_workbook_value, target_value, tolerance)
            )
            planned_changes.append(
                PlannedChange(
                    mapping_index=idx,
                    target="ppt_embedded_workbook",
                    file_path=str(src_pptx),
                    location=emb_full_loc,
                    series=pt.series,
                    series_index=pt.series_index,
                    category=pt.category,
                    category_index=pt.category_index,
                    old_value=pt.embedded_workbook_value,
                    new_value=target_value,
                    changed=changed,
                )
            )
            if changed:
                embedded_updates[(emb_sheet, emb_cell)] = target_value

        if update_external:
            changed = not (
                isinstance(pt.external_excel_value, (int, float))
                and numbers_equal(pt.external_excel_value, target_value, tolerance)
            )
            planned_changes.append(
                PlannedChange(
                    mapping_index=idx,
                    target="external_excel",
                    file_path=str(src_xlsx),
                    location=ext_full_loc,
                    series=pt.series,
                    series_index=pt.series_index,
                    category=pt.category,
                    category_index=pt.category_index,
                    old_value=pt.external_excel_value,
                    new_value=target_value,
                    changed=changed,
                )
            )
            if changed:
                external_updates[(ext_sheet, ext_cell)] = target_value

    # Fail closed if any item is blocked
    if blocked_items:
        return SyncChartResult(
            status="paused",
            mode=mode,
            dry_run=dry_run,
            overwrite=overwrite,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            planned_changes=planned_changes,
            blocked_items=blocked_items,
            notes=notes,
        )

    assert chart_obj is not None
    needs_pptx_write = bool(cache_updates or embedded_updates)
    needs_xlsx_write = bool(external_updates)

    # Only validate destinations that will actually be written. If no values
    # need changing the original file path remains the result.
    dest_pptx = src_pptx if overwrite or not needs_pptx_write else (
        Path(output_pptx_path) if output_pptx_path else _default_synced_path(src_pptx)
    )
    dest_xlsx = src_xlsx if overwrite or not needs_xlsx_write else (
        Path(output_xlsx_path) if output_xlsx_path else _default_synced_path(src_xlsx)
    )
    try:
        path_issues = _validate_outputs(
            src_pptx, src_xlsx, dest_pptx, dest_xlsx,
            needs_pptx_write, needs_xlsx_write, overwrite,
        )
    except (OSError, RuntimeError) as exc:
        path_issues = [BlockedItem(mapping_index=-1, code="invalid_output_path", message=str(exc))]

    if embedded_updates or external_updates:
        notes.append(
            "工作簿保留所有未直接修改的公式及已保存结果；相关公式结果可能已过期，"
            "请在 Excel 中重新计算。回读仅验证显式映射点位的保存数值，不代表公式已经重算。"
        )
        # Formula dependencies cannot be evaluated by this offline service.
        # Avoid certifying cached formula results from a workbook that this same
        # request modifies (even when a mapped formula is only a read source).
        for idx, point in enumerate(audit_before.points):
            if ((embedded_updates and point.embedded_cell_info and point.embedded_cell_info.is_formula)
                or (external_updates and point.external_cell_info and point.external_cell_info.is_formula)):
                path_issues.append(BlockedItem(
                    mapping_index=idx, code="formula_recalculation_required",
                    message="映射依赖同批次修改的工作簿中的公式结果，无法确认缓存仍有效；请分步修改并重算。",
                ))
    if path_issues:
        return SyncChartResult(
            status="paused", mode=mode, dry_run=dry_run, overwrite=overwrite,
            chart_id=chart_id, source_pptx_path=str(src_pptx), source_xlsx_path=str(src_xlsx),
            planned_changes=planned_changes, blocked_items=path_issues, notes=notes,
        )

    if dry_run:
        return SyncChartResult(
            status="preview",
            mode=mode,
            dry_run=True,
            overwrite=overwrite,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            output_pptx_path=str(dest_pptx) if needs_pptx_write else str(src_pptx),
            output_xlsx_path=str(dest_xlsx) if needs_xlsx_write else str(src_xlsx),
            planned_changes=planned_changes,
            notes=notes,
        )

    if not needs_pptx_write and not needs_xlsx_write:
        verification = VerificationReport(
            verified=audit_before.summary.overall_status == "match",
            audit_overall_status=audit_before.summary.overall_status,
            matched_count=audit_before.summary.matched_count,
            diff_count=audit_before.summary.diff_count,
            unverifiable_count=audit_before.summary.unverifiable_count,
            conclusion="三处数值均已符合预期，无需写入任何修改。",
        )
        return SyncChartResult(
            status="no_changes_needed",
            mode=mode,
            dry_run=False,
            overwrite=overwrite,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            output_pptx_path=str(src_pptx),
            output_xlsx_path=str(src_xlsx),
            planned_changes=planned_changes,
            applied_changes=[],
            notes=notes,
            verification=verification,
        )

    # Stage modified files into temporary files in their destination parent directories
    tmp_pptx: Path | None = None
    tmp_xlsx: Path | None = None
    try:
        if needs_pptx_write:
            dest_pptx.parent.mkdir(parents=True, exist_ok=True)
            fd, tmp_name = tempfile.mkstemp(
                prefix=".tmp_pptx_audit_",
                suffix=".pptx",
                dir=str(dest_pptx.parent),
            )
            os.close(fd)
            tmp_pptx = Path(tmp_name)
            write_updated_pptx_file(
                source_path=src_pptx,
                dest_path=tmp_pptx,
                chart_part=chart_obj.chart_part,
                cache_updates=[(s_idx, c_idx, val) for (s_idx, c_idx), val in cache_updates.items()],
                embedded_part=chart_obj.embedded_workbook_part,
                embedded_updates=[(sh, cell, val) for (sh, cell), val in embedded_updates.items()],
            )

        if needs_xlsx_write:
            dest_xlsx.parent.mkdir(parents=True, exist_ok=True)
            fd, tmp_name = tempfile.mkstemp(
                prefix=".tmp_xlsx_audit_",
                suffix=".xlsx",
                dir=str(dest_xlsx.parent),
            )
            os.close(fd)
            tmp_xlsx = Path(tmp_name)
            write_updated_xlsx_file(
                source_path=src_xlsx,
                dest_path=tmp_xlsx,
                updates=[(sh, cell, val) for (sh, cell), val in external_updates.items()],
            )

        # Readback verification on staged temp files BEFORE publishing!
        verify_pptx = tmp_pptx if tmp_pptx is not None else src_pptx
        verify_xlsx = tmp_xlsx if tmp_xlsx is not None else src_xlsx
        verification_report = _verify_published_values(
            verify_pptx, verify_xlsx, chart_id, mappings, expected_by_index, tolerance,
        )
        if not verification_report.verified:
            _safe_unlink(tmp_pptx)
            _safe_unlink(tmp_xlsx)
            return SyncChartResult(
                status="verification_failed",
                mode=mode,
                dry_run=False,
                overwrite=overwrite,
                chart_id=chart_id,
                source_pptx_path=str(src_pptx),
                source_xlsx_path=str(src_xlsx),
                planned_changes=planned_changes,
                notes=notes,
                verification=verification_report,
                error="Readback verification failed before publishing outputs.",
            )

        # Publish phase with backup & rollback guarantees
        publish_ops: list[tuple[str, Path, Path]] = []
        if tmp_pptx is not None:
            publish_ops.append(("pptx", tmp_pptx, dest_pptx))
        if tmp_xlsx is not None:
            publish_ops.append(("xlsx", tmp_xlsx, dest_xlsx))

        if any(_sha256_file(p) != digest for p, digest in original_hashes.items()):
            raise OSError("A source file changed while staging; retry from a fresh audit.")
        staged_hashes = {target: _sha256_file(staged) for _, staged, target in publish_ops}

        if overwrite:
            backups: dict[Path, tuple[Path, str]] = {}
            backup_paths: list[str] = []
            try:
                for _, _, target in publish_ops:
                    orig_hash = _sha256_file(target)
                    bak_path = _make_backup_path(target)
                    with bak_path.open("xb") as backup_file, target.open("rb") as original_file:
                        shutil.copyfileobj(original_file, backup_file)
                    shutil.copystat(target, bak_path)
                    if _sha256_file(bak_path) != orig_hash:
                        raise OSError(f"Backup hash verification failed for {target}")
                    backups[target] = (bak_path, orig_hash)
                    backup_paths.append(str(bak_path))
            except Exception as exc:
                _safe_unlink(tmp_pptx)
                _safe_unlink(tmp_xlsx)
                return SyncChartResult(
                    status="failed",
                    mode=mode,
                    dry_run=False,
                    overwrite=True,
                    chart_id=chart_id,
                    source_pptx_path=str(src_pptx),
                    source_xlsx_path=str(src_xlsx),
                    backup_files=backup_paths,
                    planned_changes=planned_changes,
                    notes=notes,
                    verification=verification_report.model_copy(update={
                        "verified": False, "conclusion": "发布未完成。",
                    }),
                    error=f"Failed while creating backup before overwrite: {exc}",
                )

            replaced: list[Path] = []
            try:
                for kind, staged, target in publish_ops:
                    if _before_replace_hook is not None:
                        _before_replace_hook(kind, target)
                    os.replace(staged, target)
                    replaced.append(target)
                verification_report = _verify_published_values(
                    dest_pptx, dest_xlsx, chart_id, mappings, expected_by_index, tolerance,
                )
                if not verification_report.verified or any(
                    _sha256_file(path) != digest for path, digest in staged_hashes.items()
                ):
                    raise OSError("Final-path readback verification failed.")
            except Exception as exc:
                verification_report = verification_report.model_copy(update={
                    "verified": False, "conclusion": "最终发布路径未通过回读验证。",
                })
                restored_files: list[str] = []
                rollback_errors: list[str] = []
                all_hashes_ok = True
                for target in reversed(replaced):
                    bak_path, orig_hash = backups[target]
                    try:
                        shutil.copy2(bak_path, target)
                        if _sha256_file(target) != orig_hash:
                            all_hashes_ok = False
                            rollback_errors.append(f"Hash mismatch after restoring {target}")
                        else:
                            restored_files.append(str(target))
                    except Exception as rb_exc:
                        all_hashes_ok = False
                        rollback_errors.append(f"Failed restoring {target}: {rb_exc}")

                # Also verify unreplaced targets still match their pre-write hash
                for _, _, target in publish_ops:
                    if target not in replaced:
                        _, orig_hash = backups[target]
                        if not target.exists() or _sha256_file(target) != orig_hash:
                            all_hashes_ok = False

                _safe_unlink(tmp_pptx)
                _safe_unlink(tmp_xlsx)

                return SyncChartResult(
                    status="failed_rolled_back",
                    mode=mode,
                    dry_run=False,
                    overwrite=True,
                    chart_id=chart_id,
                    source_pptx_path=str(src_pptx),
                    source_xlsx_path=str(src_xlsx),
                    backup_files=backup_paths,
                    planned_changes=planned_changes,
                    notes=notes,
                    verification=verification_report,
                    rollback=RollbackReport(
                        triggered=True,
                        succeeded=(not rollback_errors and all_hashes_ok),
                        restored_files=restored_files,
                        backup_files=backup_paths,
                        original_hashes_verified=all_hashes_ok,
                        error="; ".join(rollback_errors) if rollback_errors else None,
                    ),
                    error=f"Overwrite publish failed mid-flight and rolled back: {exc}",
                )

            applied = [c for c in planned_changes if c.changed]
            return SyncChartResult(
                status="synced",
                mode=mode,
                dry_run=False,
                overwrite=True,
                chart_id=chart_id,
                source_pptx_path=str(src_pptx),
                source_xlsx_path=str(src_xlsx),
                output_pptx_path=str(dest_pptx),
                output_xlsx_path=str(dest_xlsx),
                backup_files=backup_paths,
                planned_changes=planned_changes,
                applied_changes=applied,
                notes=notes,
                verification=verification_report,
            )

        # Same-directory hard-link publication is atomic and cannot overwrite an
        # existing file, including one created after preview/preflight. On a
        # filesystem without hard-link support fail closed; never fall back to
        # os.replace. Keep staged names until final readback to identify outputs
        # owned by this transaction during rollback.
        created_outputs: list[tuple[Path, Path]] = []
        try:
            for kind, staged, target in publish_ops:
                if _before_replace_hook is not None:
                    _before_replace_hook(kind, target)
                os.link(staged, target)
                created_outputs.append((staged, target))
            verification_report = _verify_published_values(
                dest_pptx, dest_xlsx, chart_id, mappings, expected_by_index, tolerance,
            )
            if not verification_report.verified or any(
                _sha256_file(path) != digest for path, digest in staged_hashes.items()
            ):
                raise OSError("Final-path readback verification failed.")
            if any(_sha256_file(p) != digest for p, digest in original_hashes.items()):
                raise OSError("A source file changed during publication.")
        except Exception as exc:
            rollback_errors: list[str] = []
            for staged, target in reversed(created_outputs):
                try:
                    if (
                        not target.is_symlink() and target.samefile(staged)
                        and _sha256_file(target) == staged_hashes[target]
                    ):
                        target.unlink()
                    else:
                        rollback_errors.append(f"Output changed independently; not removed: {target}")
                except FileNotFoundError:
                    pass
                except OSError as rb_exc:
                    rollback_errors.append(f"Could not clean output {target}: {rb_exc}")
            _safe_unlink(tmp_pptx)
            _safe_unlink(tmp_xlsx)
            try:
                hashes_ok = all(_sha256_file(p) == digest for p, digest in original_hashes.items())
            except OSError:
                hashes_ok = False
            return SyncChartResult(
                status="failed", mode=mode, dry_run=False, overwrite=False,
                chart_id=chart_id, source_pptx_path=str(src_pptx), source_xlsx_path=str(src_xlsx),
                planned_changes=planned_changes, notes=notes,
                verification=verification_report.model_copy(update={
                    "verified": False, "conclusion": "最终发布路径未通过回读验证。",
                }),
                rollback=RollbackReport(
                    triggered=True, succeeded=not rollback_errors and hashes_ok,
                    original_hashes_verified=hashes_ok,
                    error="; ".join(rollback_errors) if rollback_errors else None,
                ),
                error=f"Publish to new output file failed: {exc}",
            )

        _safe_unlink(tmp_pptx)
        _safe_unlink(tmp_xlsx)
        applied = [c for c in planned_changes if c.changed]
        return SyncChartResult(
            status="synced",
            mode=mode,
            dry_run=False,
            overwrite=False,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            output_pptx_path=str(dest_pptx),
            output_xlsx_path=str(dest_xlsx),
            planned_changes=planned_changes,
            applied_changes=applied,
            notes=notes,
            verification=verification_report,
        )
    except Exception as exc:
        _safe_unlink(tmp_pptx)
        _safe_unlink(tmp_xlsx)
        return SyncChartResult(
            status="failed",
            mode=mode,
            dry_run=False,
            overwrite=overwrite,
            chart_id=chart_id,
            source_pptx_path=str(src_pptx),
            source_xlsx_path=str(src_xlsx),
            planned_changes=planned_changes,
            notes=notes,
            error=f"Sync failed during staging (original files untouched): {exc}",
        )
