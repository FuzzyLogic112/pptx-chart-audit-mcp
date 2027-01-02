"""Regression tests for 3-way category cache / embedded range / external Excel alignment and readback."""

from __future__ import annotations

import asyncio
import hashlib
import io
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from openpyxl import load_workbook

from pptx_chart_audit_mcp.audit_engine import audit_chart_values
from pptx_chart_audit_mcp.models import PointMapping
from pptx_chart_audit_mcp.pptx_charts import NS, list_charts
from pptx_chart_audit_mcp.sync_engine import sync_chart_values

from .helpers import create_synthetic_sales_pair


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _swap_pptx_chart_category_cache_labels(
    pptx_path: Path,
    chart_part: str,
    idx_a: int,
    idx_b: int,
    series_index: int = 0,
) -> None:
    """Swap two category labels ONLY in chart XML <c:cat>/<c:strRef>/<c:strCache>, leaving embedded workbook untouched."""
    raw = pptx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == chart_part:
                root = etree.fromstring(data)
                sers = root.findall(".//c:plotArea/*/c:ser", namespaces=NS)
                ser = sers[series_index]
                pt_a = ser.find(f"c:cat/c:strRef/c:strCache/c:pt[@idx='{idx_a}']/c:v", namespaces=NS)
                pt_b = ser.find(f"c:cat/c:strRef/c:strCache/c:pt[@idx='{idx_b}']/c:v", namespaces=NS)
                assert pt_a is not None and pt_b is not None
                pt_a.text, pt_b.text = pt_b.text, pt_a.text
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    pptx_path.write_bytes(out_buf.getvalue())


def _mutate_chart_cat_xml(pptx_path: Path, mutator) -> None:
    raw = pptx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/charts/chart1.xml":
                root = etree.fromstring(data)
                mutator(root)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    pptx_path.write_bytes(out_buf.getvalue())


def test_swapped_may_june_chart_cache_blocks_preview_execute_and_explicit_index(tmp_path: Path) -> None:
    """Reproduce & guard: swapping 5月/6月 in PPT chart cache must block set_value=130 (never overwrite 5月!)."""
    pptx_path, xlsx_path = create_synthetic_sales_pair(tmp_path, drift_slide1_jun_cache=None)
    _swap_pptx_chart_category_cache_labels(pptx_path, "ppt/charts/chart1.xml", idx_a=1, idx_b=2, series_index=0)

    orig_pptx_hash = _sha256(pptx_path)
    orig_xlsx_hash = _sha256(xlsx_path)
    chart_id = list_charts(pptx_path).charts[0].chart_id

    # 1. Audit by category='6月' must detect category_label_conflict and pinpoint exact locations
    mapping_by_name = [
        PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=130)
    ]
    audit_res = audit_chart_values(pptx_path, xlsx_path, chart_id, mapping_by_name)
    assert audit_res.summary.overall_status == "unverifiable"
    pt = audit_res.points[0]
    assert pt.status == "unverifiable"
    assert "category_label_conflict" in pt.unverifiable_reasons

    # 2. Both preview (dry_run=True) and execute (dry_run=False) must pause and refuse to write
    for dry in (True, False):
        res = sync_chart_values(
            pptx_path,
            xlsx_path,
            chart_id,
            mapping_by_name,
            mode="set_value",
            dry_run=dry,
            output_pptx_path=tmp_path / f"out_{dry}.pptx",
            output_xlsx_path=tmp_path / f"out_{dry}.xlsx",
        )
        assert res.status == "paused"
        assert res.blocked_items
        assert "category_label_conflict" in res.blocked_items[0].code
        assert not (tmp_path / f"out_{dry}.pptx").exists()
        assert not (tmp_path / f"out_{dry}.xlsx").exists()

    # 3. Explicit category_index (with or without category label!) MUST NOT bypass the conflict
    for explicit_mapping in (
        PointMapping(series="华东区", category_index=2, excel_sheet="Sales", excel_cell="B4", new_value=130),
        PointMapping(series="华东区", category_index=1, excel_sheet="Sales", excel_cell="B3", new_value=130),
        PointMapping(series="华东区", category="6月", category_index=2, excel_sheet="Sales", excel_cell="B4", new_value=130),
        PointMapping(series="华东区", category="6月", category_index=1, excel_sheet="Sales", excel_cell="B4", new_value=130),
    ):
        for dry in (True, False):
            res_idx = sync_chart_values(
                pptx_path,
                xlsx_path,
                chart_id,
                [explicit_mapping],
                mode="set_value",
                dry_run=dry,
            )
            assert res_idx.status == "paused", explicit_mapping
            assert any("conflict" in b.code or "mismatch" in b.code for b in res_idx.blocked_items), res_idx.blocked_items

    assert _sha256(pptx_path) == orig_pptx_hash
    assert _sha256(xlsx_path) == orig_xlsx_hash


def test_duplicate_labels_external_mismatch_and_ambiguous_refs_stop_writes(tmp_path: Path) -> None:
    """Duplicate category labels, external Excel row mismatch, and missing/broken category refs must stop writes."""
    # A. External Excel row mismatch: mapping chart '6月' (idx=2) to Sales!B3 (which is '5月' row in Excel!)
    p1, x1 = create_synthetic_sales_pair(tmp_path / "ext_mismatch", drift_slide1_jun_cache=None)
    cid1 = list_charts(p1).charts[0].chart_id
    for m_bad_ext in (
        PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B3", new_value=130),
        PointMapping(series="华东区", category_index=2, excel_sheet="Sales", excel_cell="B3", new_value=130),
    ):
        for dry in (True, False):
            r_ext = sync_chart_values(p1, x1, cid1, [m_bad_ext], mode="set_value", dry_run=dry)
            assert r_ext.status == "paused"
            assert "external_excel_category_conflict" in r_ext.blocked_items[0].code
            assert "Sales!A3" in (r_ext.blocked_items[0].message or "")

    # B. Duplicate category label in chart & embedded workbook ('6月' twice) — explicit category_index still blocked!
    p2, x2 = create_synthetic_sales_pair(tmp_path / "dup_cat", drift_slide1_jun_cache=None)
    # Set both pt[1]/Sheet1!A3 and pt[2]/Sheet1!A4 to '6月'
    _mutate_chart_cat_xml(
        p2,
        lambda root: setattr(
            root.findall(".//c:plotArea/*/c:ser", namespaces=NS)[0].find(
                "c:cat/c:strRef/c:strCache/c:pt[@idx='1']/c:v", namespaces=NS
            ),
            "text",
            "6月",
        ),
    )
    emb_part = list_charts(p2).charts[0].embedded_workbook_part
    assert emb_part is not None
    raw_p2 = p2.read_bytes()
    with zipfile.ZipFile(io.BytesIO(raw_p2), "r") as zin:
        wb_emb = load_workbook(io.BytesIO(zin.read(emb_part)))
    wb_emb["Sheet1"]["A3"].value = "6月"
    emb_buf = io.BytesIO()
    wb_emb.save(emb_buf)
    wb_emb.close()
    out_p2 = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw_p2), "r") as zin, zipfile.ZipFile(out_p2, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, emb_buf.getvalue() if info.filename == emb_part else zin.read(info.filename))
    p2.write_bytes(out_p2.getvalue())

    cid2 = list_charts(p2).charts[0].chart_id
    r_dup_explicit = sync_chart_values(
        p2,
        x2,
        cid2,
        [PointMapping(series="华东区", category="6月", category_index=2, excel_sheet="Sales", excel_cell="B4", new_value=130)],
        mode="set_value",
        dry_run=False,
    )
    assert r_dup_explicit.status == "paused"
    assert "duplicate_category_label" in r_dup_explicit.blocked_items[0].code

    # C. Duplicate category label in external Excel ('6月' on both Sales!A3 and Sales!A4)
    p3, x3 = create_synthetic_sales_pair(tmp_path / "ext_dup", drift_slide1_jun_cache=None)
    wb_ext = load_workbook(x3)
    wb_ext["Sales"]["A3"].value = "6月"
    wb_ext.save(x3)
    wb_ext.close()
    cid3 = list_charts(p3).charts[0].chart_id
    r_ext_dup = sync_chart_values(
        p3,
        x3,
        cid3,
        [PointMapping(series="华东区", category="6月", excel_sheet="Sales", excel_cell="B4", new_value=130)],
        mode="set_value",
        dry_run=False,
    )
    assert r_ext_dup.status == "paused"
    assert "external_excel_duplicate_category" in r_ext_dup.blocked_items[0].code

    # D. Ambiguous/missing category formula (<c:cat>/<c:strRef>/<c:f> broken or range length mismatch)
    p4, x4 = create_synthetic_sales_pair(tmp_path / "bad_cat_ref", drift_slide1_jun_cache=None)

    def _shrink_cat_formula(root) -> None:
        ser0 = root.findall(".//c:plotArea/*/c:ser", namespaces=NS)[0]
        f_el = ser0.find("c:cat/c:strRef/c:f", namespaces=NS)
        assert f_el is not None
        f_el.text = "Sheet1!$A$2:$A$3"  # 2 category cells vs 3 value cells!

    _mutate_chart_cat_xml(p4, _shrink_cat_formula)
    cid4 = list_charts(p4).charts[0].chart_id
    r_bad_ref = sync_chart_values(
        p4,
        x4,
        cid4,
        [PointMapping(series="华东区", category_index=0, excel_sheet="Sales", excel_cell="B2", new_value=85)],
        mode="set_value",
        dry_run=False,
    )
    assert r_bad_ref.status == "paused"
    assert "range" in r_bad_ref.blocked_items[0].code


def test_readback_verifies_category_cell_and_value(tmp_path: Path, monkeypatch) -> None:
    """Readback must reject output if category label or cell location drifts, even when numeric value matches."""
    from pptx_chart_audit_mcp import sync_engine

    p, x = create_synthetic_sales_pair(tmp_path, drift_slide1_jun_cache="100")
    cid = list_charts(p).charts[0].chart_id
    # Use explicit category_index=2 so old index-only readback would ignore swapped category labels while value==130!
    mappings = [PointMapping(series="华东区", category_index=2, excel_sheet="Sales", excel_cell="B4", new_value=130)]

    real_write_pptx = sync_engine.write_updated_pptx_file

    def _tamper_staged_category(*args, **kwargs) -> None:
        real_write_pptx(*args, **kwargs)
        dest = kwargs["dest_path"]
        _swap_pptx_chart_category_cache_labels(dest, "ppt/charts/chart1.xml", idx_a=1, idx_b=2, series_index=0)

    monkeypatch.setattr(sync_engine, "write_updated_pptx_file", _tamper_staged_category)
    res = sync_chart_values(p, x, cid, mappings, mode="set_value", dry_run=False)
    assert res.status == "verification_failed"
    assert res.verification is not None and res.verification.verified is False


def _extract_mcp_payload(call_result: Any) -> dict[str, Any]:
    if getattr(call_result, "structuredContent", None) is not None and isinstance(call_result.structuredContent, dict):
        return call_result.structuredContent
    for item in call_result.content:
        text = getattr(item, "text", None)
        if text:
            return json.loads(text)
    raise AssertionError(f"Unexpected MCP response: {call_result!r}")


def test_real_stdio_mcp_client_rejects_swapped_labels_and_syncs_june_130_only(tmp_path: Path) -> None:
    """Real stdio MCP client E2E: swapped 5月/6月 rejected; clean sync updates ONLY 6月 to 130 preserving 5月 & styles."""

    async def _flow() -> None:
        swapped_pptx, swapped_xlsx = create_synthetic_sales_pair(tmp_path / "swapped", drift_slide1_jun_cache=None)
        _swap_pptx_chart_category_cache_labels(swapped_pptx, "ppt/charts/chart1.xml", idx_a=1, idx_b=2, series_index=0)
        swapped_hashes = (_sha256(swapped_pptx), _sha256(swapped_xlsx))

        clean_pptx, clean_xlsx = create_synthetic_sales_pair(tmp_path / "clean", drift_slide1_jun_cache="100")
        with zipfile.ZipFile(clean_pptx, "r") as zin:
            orig_colors = [
                el.get("val")
                for el in etree.fromstring(zin.read("ppt/charts/chart1.xml")).findall(
                    ".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr"
                )
            ]

        params = StdioServerParameters(command=sys.executable, args=["-m", "pptx_chart_audit_mcp"])
        async with stdio_client(params) as (read_stream, write_stream):
            async with ClientSession(read_stream, write_stream) as session:
                await session.initialize()

                # 1. Swapped deck -> list, audit, preview, and execute all refuse write
                listed_swapped = _extract_mcp_payload(
                    await session.call_tool("list_charts", {"pptx_path": str(swapped_pptx)})
                )
                swapped_cid = listed_swapped["charts"][0]["chart_id"]
                jun_map = [{"series": "华东区", "category": "6月", "excel_sheet": "Sales", "excel_cell": "B4", "new_value": 130}]

                aud_swapped = _extract_mcp_payload(
                    await session.call_tool(
                        "audit_chart_values",
                        {
                            "pptx_path": str(swapped_pptx),
                            "xlsx_path": str(swapped_xlsx),
                            "chart_id": swapped_cid,
                            "mappings": jun_map,
                        },
                    )
                )
                assert aud_swapped["summary"]["overall_status"] == "unverifiable"
                assert "category_label_conflict" in aud_swapped["points"][0]["unverifiable_reasons"]

                sync_swapped = _extract_mcp_payload(
                    await session.call_tool(
                        "sync_chart_values",
                        {
                            "pptx_path": str(swapped_pptx),
                            "xlsx_path": str(swapped_xlsx),
                            "chart_id": swapped_cid,
                            "mappings": jun_map,
                            "mode": "set_value",
                            "dry_run": False,
                        },
                    )
                )
                assert sync_swapped["status"] == "paused"
                assert (_sha256(swapped_pptx), _sha256(swapped_xlsx)) == swapped_hashes

                # 2. Clean deck -> preview, execute set_value=130 on 6月, and readback audit all months
                listed_clean = _extract_mcp_payload(
                    await session.call_tool("list_charts", {"pptx_path": str(clean_pptx)})
                )
                clean_cid = listed_clean["charts"][0]["chart_id"]

                prev_clean = _extract_mcp_payload(
                    await session.call_tool(
                        "sync_chart_values",
                        {
                            "pptx_path": str(clean_pptx),
                            "xlsx_path": str(clean_xlsx),
                            "chart_id": clean_cid,
                            "mappings": jun_map,
                            "mode": "set_value",
                            "dry_run": True,
                        },
                    )
                )
                assert prev_clean["status"] == "preview"

                exec_clean = _extract_mcp_payload(
                    await session.call_tool(
                        "sync_chart_values",
                        {
                            "pptx_path": str(clean_pptx),
                            "xlsx_path": str(clean_xlsx),
                            "chart_id": clean_cid,
                            "mappings": jun_map,
                            "mode": "set_value",
                            "dry_run": False,
                        },
                    )
                )
                assert exec_clean["status"] == "synced"
                assert exec_clean["verification"]["verified"] is True
                out_pptx = Path(exec_clean["output_pptx_path"])
                out_xlsx = Path(exec_clean["output_xlsx_path"])

                verify_all = _extract_mcp_payload(
                    await session.call_tool(
                        "audit_chart_values",
                        {
                            "pptx_path": str(out_pptx),
                            "xlsx_path": str(out_xlsx),
                            "chart_id": clean_cid,
                            "mappings": [
                                {"series": "华东区", "category": "4月", "excel_sheet": "Sales", "excel_cell": "B2"},
                                {"series": "华东区", "category": "5月", "excel_sheet": "Sales", "excel_cell": "B3"},
                                {"series": "华东区", "category": "6月", "excel_sheet": "Sales", "excel_cell": "B4"},
                                {"series": "华北区", "category": "6月", "excel_sheet": "Sales", "excel_cell": "C4"},
                            ],
                        },
                    )
                )
                assert verify_all["summary"]["overall_status"] == "match"
                assert [p["chart_cache_value"] for p in verify_all["points"]] == [80, 95, 130, 88]
                assert [p["embedded_workbook_value"] for p in verify_all["points"]] == [80, 95, 130, 88]
                assert [p["external_excel_value"] for p in verify_all["points"]] == [80, 95, 130, 88]
                assert [p["category"] for p in verify_all["points"]] == ["4月", "5月", "6月", "6月"]

                with zipfile.ZipFile(out_pptx, "r") as zout:
                    new_colors = [
                        el.get("val")
                        for el in etree.fromstring(zout.read("ppt/charts/chart1.xml")).findall(
                            ".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr"
                        )
                    ]
                assert new_colors == orig_colors

    asyncio.run(_flow())
