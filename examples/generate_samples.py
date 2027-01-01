"""Generate deterministic synthetic PPTX & XLSX sample files for demos and quickstart."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from tests.helpers import create_edge_case_deck, create_synthetic_sales_pair  # noqa: E402


def main() -> None:
    samples_dir = ROOT / "samples"
    pptx_path, xlsx_path = create_synthetic_sales_pair(
        samples_dir,
        pptx_name="q2_sales_report.pptx",
        xlsx_name="q2_sales_source.xlsx",
        drift_slide1_jun_cache="100",
        slide2_external_q2_value=210,
    )
    edge_pptx, edge_xlsx = create_edge_case_deck(samples_dir / "edge_cases")
    print(f"Generated synthetic samples:\n- {pptx_path}\n- {xlsx_path}\n- {edge_pptx}\n- {edge_xlsx}")


if __name__ == "__main__":
    main()
