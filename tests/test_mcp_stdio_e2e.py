"""End-to-end test using a real MCP stdio client (`mcp.ClientSession` + `stdio_client`)."""

from __future__ import annotations

import asyncio
import json
import sys
from pathlib import Path
from typing import Any

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

from .helpers import create_synthetic_sales_pair


def _extract_tool_payload(call_result: Any) -> dict[str, Any]:
    if getattr(call_result, "structuredContent", None) is not None:
        sc = call_result.structuredContent
        if isinstance(sc, dict):
            return sc
    for item in call_result.content:
        text = getattr(item, "text", None)
        if text:
            return json.loads(text)
    raise AssertionError(f"Could not extract JSON payload from MCP tool result: {call_result!r}")


async def _run_mcp_stdio_flow(work_dir: Path) -> None:
    pptx_path, xlsx_path = create_synthetic_sales_pair(work_dir, drift_slide1_jun_cache="100")

    server_params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "pptx_chart_audit_mcp"],
    )

    async with stdio_client(server_params) as (read_stream, write_stream):
        async with ClientSession(read_stream, write_stream) as session:
            await session.initialize()

            # 1. tools/list
            tools_resp = await session.list_tools()
            tool_names = [t.name for t in tools_resp.tools]
            assert tool_names == ["list_charts", "audit_chart_values", "sync_chart_values"]

            # 2. list_charts
            listed_raw = await session.call_tool("list_charts", {"pptx_path": str(pptx_path)})
            listed = _extract_tool_payload(listed_raw)
            assert listed["native_chart_count"] == 2
            chart_id = listed["charts"][0]["chart_id"]
            assert listed["charts"][0]["categories"] == ["4月", "5月", "6月"]

            mappings = [
                {
                    "series": "华东区",
                    "category": "4月",
                    "excel_sheet": "Sales",
                    "excel_cell": "B2",
                },
                {
                    "series": "华东区",
                    "category": "6月",
                    "excel_sheet": "Sales",
                    "excel_cell": "B4",
                },
            ]

            # 3. audit_chart_values -> discover diff on 6月 (100 vs 120 vs 120)
            audit1_raw = await session.call_tool(
                "audit_chart_values",
                {
                    "pptx_path": str(pptx_path),
                    "xlsx_path": str(xlsx_path),
                    "chart_id": chart_id,
                    "mappings": mappings,
                },
            )
            audit1 = _extract_tool_payload(audit1_raw)
            assert audit1["summary"]["overall_status"] == "diff"
            assert audit1["points"][0]["status"] == "match"
            assert audit1["points"][1]["status"] == "diff"
            assert audit1["points"][1]["chart_cache_value"] == 100
            assert audit1["points"][1]["embedded_workbook_value"] == 120
            assert audit1["points"][1]["external_excel_value"] == 120

            # 4. sync_chart_values preview (dry_run=True)
            preview_raw = await session.call_tool(
                "sync_chart_values",
                {
                    "pptx_path": str(pptx_path),
                    "xlsx_path": str(xlsx_path),
                    "chart_id": chart_id,
                    "mappings": [mappings[1]],
                    "mode": "excel_to_ppt",
                    "dry_run": True,
                },
            )
            preview = _extract_tool_payload(preview_raw)
            assert preview["status"] == "preview"
            assert preview["dry_run"] is True

            # 5. sync_chart_values direct execute (dry_run=False)
            out_pptx = work_dir / "q2_sales_report.synced.pptx"
            synced_raw = await session.call_tool(
                "sync_chart_values",
                {
                    "pptx_path": str(pptx_path),
                    "xlsx_path": str(xlsx_path),
                    "chart_id": chart_id,
                    "mappings": [mappings[1]],
                    "mode": "excel_to_ppt",
                    "dry_run": False,
                    "output_pptx_path": str(out_pptx),
                },
            )
            synced = _extract_tool_payload(synced_raw)
            assert synced["status"] == "synced"
            assert synced["verification"]["verified"] is True
            assert Path(synced["output_pptx_path"]).exists()

            # 6. Independent readback audit via MCP tool confirms all 3 values == 120
            audit2_raw = await session.call_tool(
                "audit_chart_values",
                {
                    "pptx_path": str(out_pptx),
                    "xlsx_path": str(xlsx_path),
                    "chart_id": chart_id,
                    "mappings": mappings,
                },
            )
            audit2 = _extract_tool_payload(audit2_raw)
            assert audit2["summary"]["overall_status"] == "match"
            assert audit2["points"][1]["chart_cache_value"] == 120
            assert audit2["points"][1]["embedded_workbook_value"] == 120
            assert audit2["points"][1]["external_excel_value"] == 120

            # 7. Graceful error handling without crashing server
            err_raw = await session.call_tool(
                "list_charts",
                {"pptx_path": str(work_dir / "nonexistent.pptx")},
            )
            err = _extract_tool_payload(err_raw)
            assert "error" in err


def test_real_mcp_stdio_client_end_to_end(tmp_path: Path) -> None:
    """Spawn the actual MCP stdio server subprocess and exercise all 3 tools."""
    asyncio.run(_run_mcp_stdio_flow(tmp_path))
