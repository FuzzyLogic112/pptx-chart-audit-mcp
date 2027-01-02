"""Run a live end-to-end MCP stdio client workflow against the bundled synthetic samples.

Demonstrates:
  1. `tools/list`
  2. `list_charts`
  3. `audit_chart_values` (detects stale chart cache: 100 vs 120 vs 120)
  4. `sync_chart_values` (`dry_run=True` preview, then `dry_run=False` execute)
  5. `audit_chart_values` (readback confirms all 3 sources == 120)
"""

from __future__ import annotations

import asyncio
import json
import sys
import tempfile
from pathlib import Path
from typing import Any

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = Path(__file__).resolve().parents[1]


def _extract_payload(result: Any) -> dict[str, Any]:
    if getattr(result, "structuredContent", None) is not None and isinstance(result.structuredContent, dict):
        return result.structuredContent
    for item in result.content:
        text = getattr(item, "text", None)
        if text:
            return json.loads(text)
    raise RuntimeError(f"Unexpected MCP response: {result!r}")


async def run_demo() -> dict[str, Any]:
    pptx_rel = Path("samples/q2_sales_report.pptx")
    xlsx_rel = Path("samples/q2_sales_source.xlsx")

    server_params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "pptx_chart_audit_mcp"],
        cwd=str(ROOT),
    )

    with tempfile.TemporaryDirectory(prefix="pptx_chart_audit_demo_") as tmp_dir:
        out_pptx = Path(tmp_dir) / "q2_sales_report.synced.pptx"

        async with stdio_client(server_params) as (read_stream, write_stream):
            async with ClientSession(read_stream, write_stream) as session:
                await session.initialize()

                tools_resp = await session.list_tools()
                tools = [t.name for t in tools_resp.tools]

                listed = _extract_payload(
                    await session.call_tool("list_charts", {"pptx_path": str(pptx_rel)})
                )
                chart_id = listed["charts"][0]["chart_id"]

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

                audit_before = _extract_payload(
                    await session.call_tool(
                        "audit_chart_values",
                        {
                            "pptx_path": str(pptx_rel),
                            "xlsx_path": str(xlsx_rel),
                            "chart_id": chart_id,
                            "mappings": mappings,
                        },
                    )
                )

                sync_preview = _extract_payload(
                    await session.call_tool(
                        "sync_chart_values",
                        {
                            "pptx_path": str(pptx_rel),
                            "xlsx_path": str(xlsx_rel),
                            "chart_id": chart_id,
                            "mappings": [mappings[1]],
                            "mode": "excel_to_ppt",
                            "dry_run": True,
                        },
                    )
                )

                sync_exec = _extract_payload(
                    await session.call_tool(
                        "sync_chart_values",
                        {
                            "pptx_path": str(pptx_rel),
                            "xlsx_path": str(xlsx_rel),
                            "chart_id": chart_id,
                            "mappings": [mappings[1]],
                            "mode": "excel_to_ppt",
                            "dry_run": False,
                            "output_pptx_path": str(out_pptx),
                        },
                    )
                )

                audit_after = _extract_payload(
                    await session.call_tool(
                        "audit_chart_values",
                        {
                            "pptx_path": str(out_pptx),
                            "xlsx_path": str(xlsx_rel),
                            "chart_id": chart_id,
                            "mappings": mappings,
                        },
                    )
                )

                # Replace temporary output dir path with portable display label
                out_display = "samples/q2_sales_report.synced.pptx"
                if sync_exec.get("output_pptx_path") == str(out_pptx):
                    sync_exec["output_pptx_path"] = out_display
                if audit_after.get("pptx_path") == str(out_pptx):
                    audit_after["pptx_path"] = out_display

                return {
                    "tools_list": tools,
                    "list_charts_first_chart": {
                        "chart_id": listed["charts"][0]["chart_id"],
                        "slide_number": listed["charts"][0]["slide_number"],
                        "chart_type": listed["charts"][0]["chart_type"],
                        "categories": listed["charts"][0]["categories"],
                        "series": [s["name"] for s in listed["charts"][0]["series"]],
                    },
                    "step1_audit_before": audit_before,
                    "step2_sync_preview": sync_preview,
                    "step3_sync_execute": sync_exec,
                    "step4_audit_after": audit_after,
                }


def main() -> None:
    report = asyncio.run(run_demo())
    rendered = json.dumps(report, ensure_ascii=False, indent=2)
    try:
        rendered.encode(sys.stdout.encoding or "utf-8")
    except UnicodeEncodeError:
        # Redirected Windows stdout may use a legacy code page.
        rendered = json.dumps(report, ensure_ascii=True, indent=2)
    print(rendered)


if __name__ == "__main__":
    main()
