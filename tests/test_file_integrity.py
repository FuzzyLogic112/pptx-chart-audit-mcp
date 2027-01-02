"""File integrity regressions, with only disposable synthetic Office packages."""

from __future__ import annotations

import hashlib
import io
import os
import shutil
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import load_workbook
import pytest

from pptx_chart_audit_mcp.a1_utils import parse_chart_1d_range
from pptx_chart_audit_mcp.audit_engine import audit_chart_values
from pptx_chart_audit_mcp.models import PointMapping
from pptx_chart_audit_mcp.pptx_charts import list_charts
from pptx_chart_audit_mcp.sync_engine import sync_chart_values
from .helpers import create_synthetic_sales_pair, patch_pptx_embedded_cell_to_formula

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def pair(folder):
    p, x = create_synthetic_sales_pair(folder)
    cid = list_charts(p).charts[0].chart_id
    mapping = PointMapping(
        series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=123,
    )
    return p, x, cid, [mapping]


@pytest.mark.parametrize("case", ["existing", "same", "cross", "wrong_suffix", "hardlink", "symlink"])
def test_reject_output_collisions_and_preserve_inputs(tmp_path, case):
    p, x, cid, mappings = pair(tmp_path)
    out_pptx, out_xlsx = tmp_path / "delivery.pptx", tmp_path / "delivery.xlsx"
    if case == "existing":
        shutil.copy2(p, out_pptx)
    elif case == "same":
        out_xlsx = out_pptx
    elif case == "cross":
        out_pptx = x
    elif case == "wrong_suffix":
        out_xlsx = tmp_path / "delivery.xls"
    elif case == "hardlink":
        try:
            os.link(p, out_pptx)
        except OSError:
            pytest.skip("Hard links not supported")
    elif case == "symlink":
        try:
            out_pptx.symlink_to(p)
        except OSError:
            pytest.skip("Symbolic links not supported")
    before = {f: digest(f) for f in (p, x, out_pptx, out_xlsx) if f.is_file()}
    for dry_run in (True, False):
        result = sync_chart_values(
            p, x, cid, mappings, mode="set_value", dry_run=dry_run,
            output_pptx_path=out_pptx, output_xlsx_path=out_xlsx,
        )
        assert result.status == "paused"
        assert {f: digest(f) for f in before} == before
        for f in (out_pptx, out_xlsx):
            assert f.exists() == (f in before)
        assert not list(tmp_path.glob(".tmp_*"))


def test_destination_created_after_preview(tmp_path):
    p, x, cid, mappings = pair(tmp_path)
    before = digest(p), digest(x)
    out_pptx, out_xlsx = tmp_path / "delivery.pptx", tmp_path / "delivery.xlsx"
    def ordinary_concurrent_save(kind, target):
        if kind == "xlsx":
            shutil.copy2(x, target)
    res = sync_chart_values(
        p, x, cid, mappings, mode="set_value", dry_run=False,
        output_pptx_path=out_pptx, output_xlsx_path=out_xlsx,
        _before_replace_hook=ordinary_concurrent_save,
    )
    assert res.status == "failed" and res.verification.verified is False
    assert not out_pptx.exists()
    assert digest(out_xlsx) == before[1]
    assert (digest(p), digest(x)) == before
    assert not list(tmp_path.glob(".tmp_*"))


@pytest.mark.parametrize("overwrite", [False, True])
def test_final_path_readback_required(tmp_path, monkeypatch, overwrite):
    from pptx_chart_audit_mcp import sync_engine
    p, x, cid, mappings = pair(tmp_path)
    before = digest(p), digest(x)
    final_paths = (p, x) if overwrite else (tmp_path / "delivery.pptx", tmp_path / "delivery.xlsx")
    original_verify = sync_engine._verify_published_values
    calls = []
    def fail_final(pptx_path, xlsx_path, *args, **kwargs):
        calls.append((pptx_path, xlsx_path))
        if (pptx_path, xlsx_path) == final_paths:
            raise OSError("Simulated readback failure at final path")
        return original_verify(pptx_path, xlsx_path, *args, **kwargs)
    monkeypatch.setattr(sync_engine, "_verify_published_values", fail_final)
    result = sync_chart_values(
        p, x, cid, mappings, mode="set_value", dry_run=False, overwrite=overwrite,
        output_pptx_path=final_paths[0], output_xlsx_path=final_paths[1],
    )
    assert calls[-1] == final_paths and len(calls) == 2
    assert result.status in ("failed", "failed_rolled_back")
    assert result.verification.verified is False
    assert result.rollback.succeeded
    assert (digest(p), digest(x)) == before
    if not overwrite:
        assert all(not output.exists() for output in final_paths)


def test_preserve_formula_results_in_external_and_embedded_workbooks(tmp_path):
    p, x, cid, mappings = pair(tmp_path)
    from pptx_chart_audit_mcp.pptx_charts import parse_presentation
    chart = parse_presentation(p).charts[0]
    embedded = chart.embedded_workbook_part
    patch_pptx_embedded_cell_to_formula(p, embedded, "Sheet1", "D8", "=SUM(100,200)", 300)
    before = digest(p), digest(x)
    result = sync_chart_values(p, x, cid, mappings, mode="set_value", dry_run=False)
    assert result.status == "synced" and result.verification.verified
    assert (digest(p), digest(x)) == before
    assert any("重新计算" in note for note in result.notes)
    with zipfile.ZipFile(x) as a, zipfile.ZipFile(result.output_xlsx_path) as b:
        # Only the target worksheet and workbook calc settings may differ.
        assert set(a.namelist()) == set(b.namelist())
        assert all(a.read(name) == b.read(name) for name in a.namelist()
                   if name not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml"))
    wb = load_workbook(result.output_xlsx_path, data_only=True)
    assert [wb["Sales"][cell].value for cell in ("B4", "D2", "D3", "D4")] == [123, 140, 167, 208]
    assert wb.calculation.fullCalcOnLoad and wb.calculation.forceFullCalc
    wb.close()
    with zipfile.ZipFile(result.output_pptx_path) as z:
        wb = load_workbook(io.BytesIO(z.read(embedded)), data_only=True)
        assert wb["Sheet1"]["D8"].value == 300
        wb.close()
    wb = load_workbook(result.output_xlsx_path)
    assert wb["Sales"]["D2"].value == "=B2+C2"
    wb.close()


def rewrite_chart_categories(pptx, out):
    """A chart with omitted, optional category declarations."""
    with zipfile.ZipFile(pptx) as a, zipfile.ZipFile(out, "w") as b:
        for info in a.infolist():
            data = a.read(info)
            if info.filename == "ppt/charts/chart1.xml":
                tree = etree.fromstring(data)
                for cat in tree.xpath("//c:ser/c:cat", namespaces={"c": C}):
                    cat.getparent().remove(cat)
                data = etree.tostring(tree, encoding="UTF-8", xml_declaration=True)
            b.writestr(info, data)


def test_unverified_labels_and_index_only_support(tmp_path):
    p, x, cid, mappings = pair(tmp_path)
    unlabelled = tmp_path / "unlabelled.pptx"
    rewrite_chart_categories(p, unlabelled)
    m = mappings[0].model_copy(update={"category_index": 2, "category": "different label"})
    result = audit_chart_values(unlabelled, x, cid, [m])
    assert result.points[0].status == "unverifiable"
    assert "category_label_unverified" in result.points[0].unverifiable_reasons
    sync = sync_chart_values(unlabelled, x, cid, [m], mode="set_value", dry_run=False)
    assert sync.status == "paused"
    index_only = m.model_copy(update={"category": None})
    audit_idx = audit_chart_values(unlabelled, x, cid, [index_only])
    assert audit_idx.points[0].status == "unverifiable"
    assert "chart_category_missing" in audit_idx.points[0].unverifiable_reasons
    for dry_run in (True, False):
        sync = sync_chart_values(unlabelled, x, cid, [index_only], mode="set_value", dry_run=dry_run)
        assert sync.status == "paused"
        assert sync.blocked_items[0].code == "chart_category_missing"


def test_valid_sheet_name_with_comma_and_quote():
    result = parse_chart_1d_range("'Sales, O''Brien'!$B$2:$B$4")
    assert result.sheet == "Sales, O'Brien"
    assert result.cells == ("B2", "B3", "B4")
    with pytest.raises(ValueError):
        parse_chart_1d_range("'Sales, O''Brien'!B2,B4")


def test_empty_mapping_core(tmp_path):
    p, x, cid, _ = pair(tmp_path)
    with pytest.raises(ValueError, match="mappings"):
        audit_chart_values(p, x, cid, [])
    assert sync_chart_values(p, x, cid, [], mode="set_value").status == "paused"


def test_comma_sheet_in_native_chart(tmp_path):
    p, x, cid, mappings = pair(tmp_path)
    rewritten = tmp_path / "comma.pptx"
    with zipfile.ZipFile(p) as a, zipfile.ZipFile(rewritten, "w") as b:
        for info in a.infolist():
            data = a.read(info)
            if info.filename.startswith("ppt/embeddings/") and info.filename.endswith(".xlsx"):
                wb = load_workbook(io.BytesIO(data))
                wb.active.title = "Sales, East"
                buf = io.BytesIO()
                wb.save(buf)
                wb.close()
                data = buf.getvalue()
            if info.filename.startswith("ppt/charts/chart") and info.filename.endswith(".xml"):
                root = etree.fromstring(data)
                for f in root.xpath("//c:f", namespaces={"c": C}):
                    if f.text and "!" in f.text:
                        f.text = "'Sales, East'!" + f.text.split("!", 1)[1]
                data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
            b.writestr(info, data)
    audit = audit_chart_values(rewritten, x, cid, mappings)
    assert audit.points[0].status == "diff"
    assert audit.points[0].embedded_workbook_value == 120
    sync = sync_chart_values(rewritten, x, cid, mappings, mode="set_value", dry_run=False)
    assert sync.status == "synced"
    assert sync.verification.verified
