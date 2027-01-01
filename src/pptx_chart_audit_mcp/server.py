"""Local stdio MCP Server for 3-way PowerPoint chart and Excel auditing & sync."""

from __future__ import annotations

import argparse
import logging
import sys
from typing import Annotated, Any

from mcp.types import ToolAnnotations
from pydantic import Field

try:
    from mcp.server.mcpserver import MCPServer
except ImportError:  # pragma: no cover - compatibility with mcp 1.x
    from mcp.server.fastmcp import FastMCP as MCPServer  # type: ignore[no-redef]

from . import __version__
from .audit_engine import audit_chart_values as _audit_chart_values
from .excel_io import WorkbookAccessError
from .models import (
    ConflictResolution,
    PointMapping,
    SyncMode,
)
from .pptx_charts import list_charts as _list_charts
from .sync_engine import sync_chart_values as _sync_chart_values

# Never write logs to stdout on a stdio MCP server; route all logging to stderr.
logging.basicConfig(
    level=logging.WARNING,
    stream=sys.stderr,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("pptx_chart_audit_mcp")


def _make_annotations(
    *,
    title: str,
    read_only: bool,
    destructive: bool,
    idempotent: bool,
    open_world: bool = False,
) -> ToolAnnotations:
    return ToolAnnotations(
        title=title,
        readOnlyHint=read_only,
        destructiveHint=destructive,
        idempotentHint=idempotent,
        openWorldHint=open_world,
    )


def create_server() -> MCPServer:
    """Construct and configure the pptx-chart-audit-mcp server instance."""
    server = MCPServer(
        name="pptx_chart_audit_mcp",
        instructions=(
            "Audit and synchronize numeric values across three sources: "
            "(1) PPTX chart XML cache, (2) PPTX embedded Excel workbook, and (3) external Excel source workbook. "
            "Always call list_charts first to get stable chart_id, series, and category labels; "
            "then call audit_chart_values with explicit mappings; "
            "finally call sync_chart_values (dry_run=True for preview, dry_run=False for verified write)."
        ),
    )

    @server.tool(
        name="list_charts",
        title="List Native PPTX Charts",
        annotations=_make_annotations(
            title="List Native PPTX Charts",
            read_only=True,
            destructive=False,
            idempotent=True,
            open_world=False,
        ),
    )
    def list_charts(
        pptx_path: Annotated[
            str,
            Field(description="Absolute or relative path to an unencrypted .pptx file."),
        ],
    ) -> dict[str, Any]:
        """List native charts in a PPTX presentation with slide number, stable chart_id, chart type, series, and category labels.

        Also reports picture shapes (`non_native_images`) so image-based charts can be identified as non-native.
        """
        try:
            result = _list_charts(pptx_path)
            return result.model_dump(mode="json")
        except (WorkbookAccessError, ValueError, OSError) as exc:
            return {
                "error": str(exc),
                "pptx_path": pptx_path,
                "hint": "Ensure the path points to an existing, unencrypted .pptx file.",
            }

    @server.tool(
        name="audit_chart_values",
        title="Audit PPTX Chart vs Embedded Workbook vs External Excel",
        annotations=_make_annotations(
            title="Audit PPTX Chart Values (3-Way)",
            read_only=True,
            destructive=False,
            idempotent=True,
            open_world=False,
        ),
    )
    def audit_chart_values(
        pptx_path: Annotated[
            str,
            Field(description="Path to the unencrypted .pptx presentation."),
        ],
        xlsx_path: Annotated[
            str,
            Field(description="Path to the unencrypted external source .xlsx workbook."),
        ],
        chart_id: Annotated[
            str,
            Field(description="Stable chart_id returned by list_charts (e.g., 's1:shape2:chart1')."),
        ],
        mappings: Annotated[
            list[PointMapping],
            Field(
                min_length=1,
                description=(
                    "Explicit list of point mappings binding each PPT chart series+category "
                    "(with optional series_index/category_index for disambiguation) to an external Excel sheet/cell."
                ),
            ),
        ],
        tolerance: Annotated[
            float,
            Field(
                default=1e-9,
                ge=0.0,
                description="Numeric comparison tolerance (default 1e-9).",
            ),
        ] = 1e-9,
    ) -> dict[str, Any]:
        """Compare saved values across PPT chart cache, PPT embedded workbook, and external Excel.

        Classifies every mapped point as 'match', 'diff', or 'unverifiable' with exact cell locations,
        discrepancy reasons, formula read notes, and disambiguation hints for duplicate series/categories.
        """
        try:
            result = _audit_chart_values(
                pptx_path=pptx_path,
                xlsx_path=xlsx_path,
                chart_id=chart_id,
                mappings=mappings,
                tolerance=tolerance,
            )
            return result.model_dump(mode="json")
        except (WorkbookAccessError, ValueError, OSError) as exc:
            return {
                "error": str(exc),
                "pptx_path": pptx_path,
                "xlsx_path": xlsx_path,
                "chart_id": chart_id,
                "hint": "Check file paths and ensure both PPTX and XLSX are unencrypted OOXML files.",
            }

    @server.tool(
        name="sync_chart_values",
        title="Sync PPTX Chart and External Excel with Readback Verification",
        annotations=_make_annotations(
            title="Sync PPTX Chart and External Excel",
            read_only=False,
            destructive=True,
            idempotent=False,
            open_world=False,
        ),
    )
    def sync_chart_values(
        pptx_path: Annotated[
            str,
            Field(description="Path to the source unencrypted .pptx presentation."),
        ],
        xlsx_path: Annotated[
            str,
            Field(description="Path to the source unencrypted external .xlsx workbook."),
        ],
        chart_id: Annotated[
            str,
            Field(description="Stable chart_id returned by list_charts."),
        ],
        mappings: Annotated[
            list[PointMapping],
            Field(
                min_length=1,
                description=(
                    "Explicit point mappings. For mode='set_value', each mapping must include numeric 'new_value'."
                ),
            ),
        ],
        mode: Annotated[
            SyncMode,
            Field(
                description=(
                    "Sync direction: 'excel_to_ppt' (external Excel -> PPT embedded workbook + chart cache), "
                    "'ppt_to_excel' (PPT embedded workbook -> external Excel; pauses on PPT internal conflict unless resolved), "
                    "or 'set_value' (write explicit new_value to all three locations)."
                )
            ),
        ],
        dry_run: Annotated[
            bool,
            Field(
                default=True,
                description="True = preview planned locations/old/new values without writing; False = execute, verify via readback, and publish.",
            ),
        ] = True,
        overwrite: Annotated[
            bool,
            Field(
                default=False,
                description="False (default) = write new output files; True = create timestamped .bak backups first, overwrite, and rollback on failure.",
            ),
        ] = False,
        output_pptx_path: Annotated[
            str | None,
            Field(
                default=None,
                description="Optional destination path for updated .pptx when overwrite=False.",
            ),
        ] = None,
        output_xlsx_path: Annotated[
            str | None,
            Field(
                default=None,
                description="Optional destination path for updated .xlsx when overwrite=False.",
            ),
        ] = None,
        conflict_resolution: Annotated[
            ConflictResolution,
            Field(
                default="report",
                description=(
                    "How to handle PPT internal conflict (chart cache != embedded workbook) in mode='ppt_to_excel': "
                    "'report' (default: pause and ask user), 'use_embedded', or 'use_chart_cache'."
                ),
            ),
        ] = "report",
        tolerance: Annotated[
            float,
            Field(
                default=1e-9,
                ge=0.0,
                description="Numeric comparison tolerance (default 1e-9).",
            ),
        ] = 1e-9,
    ) -> dict[str, Any]:
        """Preview or execute verified synchronization across PPT chart cache, embedded workbook, and external Excel.

        Guards formula write targets, pauses on unresolved PPT internal conflicts or ambiguous mappings,
        stages writes to temp files, verifies three saved values before and after publishing,
        atomically refuses existing outputs in non-overwrite mode, and preserves backups
        with automatic rollback in overwrite mode. Does not recalculate workbook formulas.
        """
        try:
            result = _sync_chart_values(
                pptx_path=pptx_path,
                xlsx_path=xlsx_path,
                chart_id=chart_id,
                mappings=mappings,
                mode=mode,
                dry_run=dry_run,
                overwrite=overwrite,
                output_pptx_path=output_pptx_path,
                output_xlsx_path=output_xlsx_path,
                conflict_resolution=conflict_resolution,
                tolerance=tolerance,
            )
            return result.model_dump(mode="json")
        except (WorkbookAccessError, ValueError, OSError) as exc:
            return {
                "status": "failed",
                "mode": mode,
                "dry_run": dry_run,
                "overwrite": overwrite,
                "chart_id": chart_id,
                "source_pptx_path": pptx_path,
                "source_xlsx_path": xlsx_path,
                "error": str(exc),
            }

    return server


mcp = create_server()


def main(argv: list[str] | None = None) -> None:
    """CLI entrypoint for launching the local stdio MCP server."""
    parser = argparse.ArgumentParser(
        prog="pptx-chart-audit-mcp",
        description="Local stdio MCP server for 3-way PowerPoint chart and Excel auditing & sync.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    parser.parse_args(argv)
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
