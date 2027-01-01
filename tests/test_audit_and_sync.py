"""Comprehensive acceptance tests covering all 6 required scenarios and edge cases."""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import load_workbook

from pptx_chart_audit_mcp.audit_engine import audit_chart_values
from pptx_chart_audit_mcp.excel_io import OLE2_MAGIC, WorkbookAccessError
from pptx_chart_audit_mcp.models import PointMapping
from pptx_chart_audit_mcp.pptx_charts import NS, list_charts
from pptx_chart_audit_mcp.sync_engine import sync_chart_values

from .helpers import (
    create_edge_case_deck,
    create_synthetic_sales_pair,
    patch_pptx_chart_cache_value,
    patch_pptx_embedded_cell_to_formula,
)


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_case1_three_way_consistent_column_and_line(tmp_path: Path) -> None:
    """Acceptance Case 1: All three sources agree on both column and line charts."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(
        tmp_path,
        drift_slide1_jun_cache=None,
        slide2_external_q2_value=240,
    )
    listed = list_charts(pptx_path)
    assert listed.native_chart_count == 2
    col_chart = listed.charts[0]
    line_chart = listed.charts[1]
    assert col_chart.supported is True
    assert line_chart.supported is True
    assert col_chart.slide_number == 1
    assert line_chart.slide_number == 2

    audit_col = audit_chart_values(
        pptx_path,
        xlsx_path,
        col_chart.chart_id,
        [
            PointMapping(series="华东区", category="4月", excel_sheet="Sales", excel_cell="B2"),
            PointMapping(series="华东区", category="5月", excel_sheet="Sales", excel_cell="B3"),
            PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4"),
            PointMapping(series="华北区", category="6月", excel_sheet="Sales", excel_cell="C4"),
        ],
    )
    assert audit_col.summary.overall_status == "match"
    assert audit_col.summary.matched_count == 4
    assert all(pt.status == "match" for pt in audit_col.points)

    audit_line = audit_chart_values(
        pptx_path,
        xlsx_path,
        line_chart.chart_id,
        [
            PointMapping(series="毛利额", category="Q1", excel_sheet="Margins", excel_cell="B2"),
            PointMapping(series="毛利额", category="Q2", excel_sheet="Margins", excel_cell="B3"),
            PointMapping(series="毛利额", category="Q3", excel_sheet="Margins", excel_cell="B4"),
        ],
    )
    assert audit_line.summary.overall_status == "match"
    assert audit_line.summary.matched_count == 3


def test_case2_stale_chart_cache_detected_and_synced_from_excel(tmp_path: Path) -> None:
    """Acceptance Case 2: Chart cache=100 vs embedded=120 & external=120 -> sync excel_to_ppt -> all 120."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path, drift_slide1_jun_cache="100")
    orig_pptx_hash = _sha256(pptx_path)
    orig_xlsx_hash = _sha256(xlsx_path)

    listed = list_charts(pptx_path)
    chart_id = listed.charts[0].chart_id
    mappings = [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4")]

    # 1. Audit discovers stale chart cache
    audit_before = audit_chart_values(pptx_path, xlsx_path, chart_id, mappings)
    assert audit_before.summary.overall_status == "diff"
    pt = audit_before.points[0]
    assert pt.status == "diff"
    assert pt.chart_cache_value == 100
    assert pt.embedded_workbook_value == 120
    assert pt.external_excel_value == 120
    assert pt.ppt_internal_conflict is True
    assert "ppt_cache_differs_from_embedded_and_external" in pt.diff_reasons

    # 2. Preview does not modify files
    preview = sync_chart_values(pptx_path, xlsx_path, chart_id, mappings, mode="excel_to_ppt", dry_run=True)
    assert preview.status == "preview"
    assert any(c.target == "ppt_chart_cache" and c.old_value == 100 and c.new_value == 120 and c.changed for c in preview.planned_changes)
    assert _sha256(pptx_path) == orig_pptx_hash

    # 3. Direct execute creates new synced PPTX, verified via readback
    synced = sync_chart_values(pptx_path, xlsx_path, chart_id, mappings, mode="excel_to_ppt", dry_run=False)
    assert synced.status == "synced"
    assert synced.verification is not None and synced.verification.verified is True
    assert synced.output_pptx_path is not None and Path(synced.output_pptx_path) != pptx_path
    assert _sha256(pptx_path) == orig_pptx_hash
    assert _sha256(xlsx_path) == orig_xlsx_hash

    # 4. Independent readback confirms all 3 values are 120
    audit_after = audit_chart_values(Path(synced.output_pptx_path), xlsx_path, chart_id, mappings)
    assert audit_after.summary.overall_status == "match"
    assert audit_after.points[0].chart_cache_value == 120
    assert audit_after.points[0].embedded_workbook_value == 120
    assert audit_after.points[0].external_excel_value == 120


def test_case3_ppt_to_excel_writeback_preserves_formatting(tmp_path: Path) -> None:
    """Acceptance Case 3: PPT chart & embedded = 240, external Excel = 210 -> ppt_to_excel updates B3 cleanly."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path, slide2_external_q2_value=210)
    orig_xlsx_hash = _sha256(xlsx_path)

    listed = list_charts(pptx_path)
    line_chart_id = listed.charts[1].chart_id
    mappings = [PointMapping(series="毛利额", category="Q2", excel_sheet="Margins", excel_cell="B3")]

    audit_before = audit_chart_values(pptx_path, xlsx_path, line_chart_id, mappings)
    assert audit_before.summary.overall_status == "diff"
    assert audit_before.points[0].chart_cache_value == 240
    assert audit_before.points[0].embedded_workbook_value == 240
    assert audit_before.points[0].external_excel_value == 210
    assert "external_excel_differs_from_ppt" in audit_before.points[0].diff_reasons

    synced = sync_chart_values(pptx_path, xlsx_path, line_chart_id, mappings, mode="ppt_to_excel", dry_run=False)
    assert synced.status == "synced"
    assert synced.verification is not None and synced.verification.verified is True
    assert synced.output_xlsx_path is not None and Path(synced.output_xlsx_path) != xlsx_path
    assert _sha256(xlsx_path) == orig_xlsx_hash  # Original preserved by default

    # Verify updated Excel value + untouched cells + preserved cell styles/formulas
    wb = load_workbook(synced.output_xlsx_path, data_only=False)
    try:
        assert wb["Margins"]["B2"].value == 190
        assert wb["Margins"]["B3"].value == 240
        assert wb["Margins"]["B4"].value == 265
        assert wb["Margins"]["B3"].number_format == "#,##0"
        assert wb["Margins"]["A1"].font.bold is True
        assert wb["Sales"]["D4"].value == "=B4+C4"  # Other sheet formula preserved
    finally:
        wb.close()

    audit_after = audit_chart_values(pptx_path, Path(synced.output_xlsx_path), line_chart_id, mappings)
    assert audit_after.summary.overall_status == "match"


def test_case4_set_value_130_syncs_all_three_preserving_neighbors_and_styles(tmp_path: Path) -> None:
    """Acceptance Case 4: Set explicit value 130 across all three; adjacent months & chart styles preserved."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path, drift_slide1_jun_cache="100")
    listed = list_charts(pptx_path)
    chart_id = listed.charts[0].chart_id

    # Capture original chart style XML snippets & untouched zip entries before sync
    with zipfile.ZipFile(pptx_path, "r") as zin:
        orig_slide1 = zin.read("ppt/slides/slide1.xml")
        orig_chart2 = zin.read("ppt/charts/chart2.xml")
        orig_chart1_root = etree.fromstring(zin.read("ppt/charts/chart1.xml"))
        orig_srgb = [el.get("val") for el in orig_chart1_root.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")]

    mappings = [
        PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=130),
    ]
    synced = sync_chart_values(pptx_path, xlsx_path, chart_id, mappings, mode="set_value", dry_run=False)
    assert synced.status == "synced"
    assert synced.verification is not None and synced.verification.verified is True
    assert len(synced.applied_changes) == 3

    out_pptx = Path(synced.output_pptx_path or "")
    out_xlsx = Path(synced.output_xlsx_path or "")

    # Verify all 3 target locations == 130 AND adjacent months / other series remain untouched!
    full_audit = audit_chart_values(
        out_pptx,
        out_xlsx,
        chart_id,
        [
            PointMapping(series="华东区", category="4月", excel_sheet="Sales", excel_cell="B2"),
            PointMapping(series="华东区", category="5月", excel_sheet="Sales", excel_cell="B3"),
            PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4"),
            PointMapping(series="华北区", category="6月", excel_sheet="Sales", excel_cell="C4"),
        ],
    )
    assert full_audit.summary.overall_status == "match"
    assert [p.chart_cache_value for p in full_audit.points] == [80, 95, 130, 88]
    assert [p.embedded_workbook_value for p in full_audit.points] == [80, 95, 130, 88]
    assert [p.external_excel_value for p in full_audit.points] == [80, 95, 130, 88]

    # Verify chart style XML, series order, and untouched ZIP parts are completely preserved
    with zipfile.ZipFile(out_pptx, "r") as zout:
        assert zout.read("ppt/slides/slide1.xml") == orig_slide1
        assert zout.read("ppt/charts/chart2.xml") == orig_chart2
        new_chart1_root = etree.fromstring(zout.read("ppt/charts/chart1.xml"))
        new_srgb = [el.get("val") for el in new_chart1_root.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")]
        assert new_srgb == orig_srgb
        sers = new_chart1_root.findall(".//c:plotArea/*/c:ser", namespaces=NS)
        assert len(sers) == 2

    relisted = list_charts(out_pptx)
    assert [s.name for s in relisted.charts[0].series] == ["华东区", "华北区"]
    assert relisted.charts[0].chart_title == "月度区域销量（柱状图）"


def test_case5_conflicts_formula_guards_ambiguity_missing_cache_and_image_chart(tmp_path: Path) -> None:
    """Acceptance Case 5: Report exact locations on PPT internal conflict, formula targets, ambiguity, missing cache, and image charts."""
    # 5a. PPT internal conflict during ppt_to_excel -> pauses with exact location, then resolves on explicit choice
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path / "sales", drift_slide1_jun_cache="100")
    listed = list_charts(pptx_path)
    chart_id = listed.charts[0].chart_id
    mappings = [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4")]

    paused_conflict = sync_chart_values(pptx_path, xlsx_path, chart_id, mappings, mode="ppt_to_excel", dry_run=False)
    assert paused_conflict.status == "paused"
    assert paused_conflict.blocked_items[0].code == "ppt_internal_conflict"
    assert "slide 1" in (paused_conflict.blocked_items[0].location or "")
    assert paused_conflict.blocked_items[0].details["chart_cache_value"] == 100
    assert paused_conflict.blocked_items[0].details["embedded_workbook_value"] == 120

    # Explicit conflict_resolution='use_embedded' resolves cleanly
    resolved = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        mappings,
        mode="ppt_to_excel",
        dry_run=False,
        conflict_resolution="use_embedded",
    )
    assert resolved.status == "synced"
    assert resolved.verification is not None and resolved.verification.verified is True

    # 5b. External Excel formula cell as write target -> paused with exact location; as read source -> explicit note
    formula_mapping = [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="D4")]
    audit_formula_read = audit_chart_values(pptx_path, xlsx_path, chart_id, formula_mapping)
    assert audit_formula_read.points[0].external_excel_value == 208
    assert any("已保存的计算结果" in n for n in audit_formula_read.points[0].notes)

    paused_ext_formula = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="D4", new_value=250)],
        mode="set_value",
        dry_run=False,
    )
    assert paused_ext_formula.status == "paused"
    assert paused_ext_formula.blocked_items[0].code == "formula_write_target_external"
    assert "Sales!D4" in (paused_ext_formula.blocked_items[0].location or "")
    assert paused_ext_formula.blocked_items[0].details["formula"] == "=B4+C4"

    # 5c. Embedded workbook formula cell as write target -> paused with exact embedded location
    emb_formula_pptx, emb_formula_xlsx = create_synthetic_sales_pair(tmp_path / "emb_formula", drift_slide1_jun_cache=None)
    emb_part = list_charts(emb_formula_pptx).charts[0].embedded_workbook_part
    assert emb_part is not None
    patch_pptx_embedded_cell_to_formula(
        emb_formula_pptx,
        embedded_part=emb_part,
        sheet_name="Sheet1",
        cell_coord="B4",
        formula="=B2+40",
        cached_value=120,
    )
    paused_emb_formula = sync_chart_values(
        emb_formula_pptx,
        emb_formula_xlsx,
        list_charts(emb_formula_pptx).charts[0].chart_id,
        [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=150)],
        mode="set_value",
        dry_run=False,
    )
    assert paused_emb_formula.status == "paused"
    assert paused_emb_formula.blocked_items[0].code == "formula_write_target_embedded"
    assert "Sheet1!B4" in (paused_emb_formula.blocked_items[0].location or "")
    assert paused_emb_formula.blocked_items[0].details["formula"] == "=B2+40"

    # 5d. Duplicate series name ambiguity, multi-sheet ambiguity, uncached formula, missing cache, pie chart, image chart
    edge_pptx, edge_xlsx = create_edge_case_deck(tmp_path / "edges")
    edge_list = list_charts(edge_pptx)
    assert edge_list.native_chart_count == 3
    assert len(edge_list.non_native_images) == 1

    dup_chart = edge_list.charts[0]
    missing_cache_chart = edge_list.charts[1]
    pie_chart = edge_list.charts[2]
    assert pie_chart.supported is False

    # Ambiguous duplicate series name + missing sheet on multi-sheet workbook
    amb = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        dup_chart.chart_id,
        [PointMapping(series="销量", category="1月", excel_cell="B2")],
    )
    assert amb.points[0].status == "unverifiable"
    assert "ambiguous_series_name" in amb.points[0].unverifiable_reasons
    assert "ambiguous_excel_sheet" in amb.points[0].unverifiable_reasons

    # Disambiguated with series_index=1 and excel_sheet="Data" -> match!
    disamb = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        dup_chart.chart_id,
        [PointMapping(series="销量", series_index=1, category="1月", excel_sheet="Data", excel_cell="C2")],
    )
    assert disamb.points[0].status == "match"

    # Formula without saved result -> unverifiable
    uncached_formula = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        dup_chart.chart_id,
        [PointMapping(series="销量", series_index=0, category="1月", excel_sheet="Data", excel_cell="D2")],
    )
    assert uncached_formula.points[0].status == "unverifiable"
    assert "external_excel_formula_no_saved_result" in uncached_formula.points[0].unverifiable_reasons

    # Missing chart cache -> unverifiable
    no_cache = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        missing_cache_chart.chart_id,
        [PointMapping(series="指标", category="A", excel_sheet="Other", excel_cell="B2")],
    )
    assert no_cache.points[0].status == "unverifiable"
    assert "chart_cache_missing" in no_cache.points[0].unverifiable_reasons

    # Unsupported pie chart -> unverifiable
    pie_res = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        pie_chart.chart_id,
        [PointMapping(series="占比", category="X", excel_sheet="Other", excel_cell="B2")],
    )
    assert pie_res.points[0].status == "unverifiable"
    assert "unsupported_chart_type" in pie_res.points[0].unverifiable_reasons

    # Non-native picture / image chart -> unverifiable
    img_id = edge_list.non_native_images[0].image_id
    img_res = audit_chart_values(
        edge_pptx,
        edge_xlsx,
        img_id,
        [PointMapping(series="指标", category="A", excel_sheet="Other", excel_cell="B2")],
    )
    assert img_res.points[0].status == "unverifiable"
    assert "image_chart_not_native" in img_res.points[0].unverifiable_reasons

    # Encrypted OLE2 file raises clear WorkbookAccessError
    enc_pptx = tmp_path / "encrypted.pptx"
    enc_pptx.write_bytes(OLE2_MAGIC + b"\x00" * 64)
    try:
        list_charts(enc_pptx)
        assert False, "Expected WorkbookAccessError for encrypted file"
    except WorkbookAccessError as exc:
        assert "encrypted" in str(exc).lower()


def test_case6_mid_write_failure_restores_backup_and_preserves_originals(tmp_path: Path) -> None:
    """Acceptance Case 6: Simulated mid-publish failure rolls back replaced files and preserves originals."""
    # 6a. Overwrite mode fails on 2nd file (xlsx) AFTER 1st file (pptx) was already replaced -> rollback restores pptx!
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path / "overwrite_rb", drift_slide1_jun_cache="100")
    orig_pptx_hash = _sha256(pptx_path)
    orig_xlsx_hash = _sha256(xlsx_path)

    chart_id = list_charts(pptx_path).charts[0].chart_id
    mappings = [
        PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=130),
    ]

    seen_kinds: list[str] = []

    def fail_on_second_file(kind: str, _target: Path) -> None:
        seen_kinds.append(kind)
        if kind == "xlsx":
            raise PermissionError("Simulated mid-write failure on external Excel replacement")

    res = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        mappings,
        mode="set_value",
        dry_run=False,
        overwrite=True,
        _before_replace_hook=fail_on_second_file,
    )
    assert seen_kinds == ["pptx", "xlsx"]
    assert res.status == "failed_rolled_back"
    assert res.rollback is not None
    assert res.rollback.triggered is True
    assert res.rollback.succeeded is True
    assert res.rollback.original_hashes_verified is True
    assert str(pptx_path) in res.rollback.restored_files
    assert len(res.backup_files) == 2

    # Both originals match exact pre-sync SHA-256 hashes!
    assert _sha256(pptx_path) == orig_pptx_hash
    assert _sha256(xlsx_path) == orig_xlsx_hash

    # Verify original data values remain intact (cache=100, embedded=120, external=120)
    after_rb = audit_chart_values(pptx_path, xlsx_path, chart_id, mappings)
    assert after_rb.points[0].chart_cache_value == 100
    assert after_rb.points[0].embedded_workbook_value == 120
    assert after_rb.points[0].external_excel_value == 120

    # No stray temp files left behind
    leftovers = list((tmp_path / "overwrite_rb").glob(".tmp_*"))
    assert leftovers == []

    # 6b. Non-overwrite mode fails on 2nd file -> cleans partial 1st output and keeps originals untouched
    pptx2, xlsx2 = create_synthetic_sales_pair(tmp_path / "newfile_fail", drift_slide1_jun_cache="100")
    h2_pptx = _sha256(pptx2)
    h2_xlsx = _sha256(xlsx2)
    out_pptx2 = tmp_path / "newfile_fail" / "out.pptx"
    out_xlsx2 = tmp_path / "newfile_fail" / "out.xlsx"
    res2 = sync_chart_values(
        pptx2,
        xlsx2,
        list_charts(pptx2).charts[0].chart_id,
        mappings,
        mode="set_value",
        dry_run=False,
        overwrite=False,
        output_pptx_path=out_pptx2,
        output_xlsx_path=out_xlsx2,
        _before_replace_hook=fail_on_second_file,
    )
    assert res2.status == "failed"
    assert not out_pptx2.exists()
    assert not out_xlsx2.exists()
    assert _sha256(pptx2) == h2_pptx
    assert _sha256(xlsx2) == h2_xlsx

    # 6c. Overwrite mode succeeds cleanly with backup retention
    pptx3, xlsx3 = create_synthetic_sales_pair(tmp_path / "overwrite_ok", drift_slide1_jun_cache="100")
    orig_pptx3_hash = _sha256(pptx3)
    res3 = sync_chart_values(
        pptx3,
        xlsx3,
        list_charts(pptx3).charts[0].chart_id,
        mappings,
        mode="set_value",
        dry_run=False,
        overwrite=True,
    )
    assert res3.status == "synced"
    assert len(res3.backup_files) == 2
    assert _sha256(Path(res3.backup_files[0])) == orig_pptx3_hash
    recheck3 = audit_chart_values(pptx3, xlsx3, list_charts(pptx3).charts[0].chart_id, mappings)
    assert recheck3.summary.overall_status == "match"
    assert recheck3.points[0].chart_cache_value == 130


def test_additional_guards_formula_read_source_use_chart_cache_and_overwrite_guard(tmp_path: Path) -> None:
    """Verify formula read-source note in excel_to_ppt, use_chart_cache conflict resolution, and overwrite guard."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path / "extra", drift_slide1_jun_cache="100")
    chart_id = list_charts(pptx_path).charts[0].chart_id

    # 1. Reading from external Excel formula cell (Sales!D4 = '=B4+C4', saved result = 208) into constant PPT point
    formula_read_map = [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="D4")]
    synced_from_formula = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        formula_read_map,
        mode="excel_to_ppt",
        dry_run=False,
        output_pptx_path=tmp_path / "extra" / "from_formula.pptx",
    )
    assert synced_from_formula.status == "synced"
    assert synced_from_formula.verification is not None and synced_from_formula.verification.verified is True
    assert any("已保存的计算结果" in n for n in synced_from_formula.notes)

    # 2. Conflict resolution='use_chart_cache' aligns embedded workbook and external Excel to chart cache (100)
    conflict_map = [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4")]
    resolved_cache = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        conflict_map,
        mode="ppt_to_excel",
        dry_run=False,
        conflict_resolution="use_chart_cache",
        output_pptx_path=tmp_path / "extra" / "use_cache.pptx",
        output_xlsx_path=tmp_path / "extra" / "use_cache.xlsx",
    )
    assert resolved_cache.status == "synced"
    assert resolved_cache.verification is not None and resolved_cache.verification.verified is True
    recheck = audit_chart_values(
        tmp_path / "extra" / "use_cache.pptx",
        tmp_path / "extra" / "use_cache.xlsx",
        chart_id,
        conflict_map,
    )
    assert recheck.summary.overall_status == "match"
    assert recheck.points[0].chart_cache_value == 100
    assert recheck.points[0].embedded_workbook_value == 100
    assert recheck.points[0].external_excel_value == 100

    # 3. Guard against passing source path as output_pptx_path while overwrite=False
    blocked_overwrite = sync_chart_values(
        pptx_path,
        xlsx_path,
        chart_id,
        conflict_map,
        mode="excel_to_ppt",
        dry_run=False,
        overwrite=False,
        output_pptx_path=pptx_path,
    )
    assert blocked_overwrite.status == "paused"
    assert blocked_overwrite.blocked_items[0].code == "overwrite_required"

