"""Pydantic v2 data models for pptx-chart-audit-mcp."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator


class PointMapping(BaseModel):
    """Explicit mapping between one PPT chart data point and one external Excel cell."""

    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    series: str | None = Field(
        default=None,
        description="Target series name in the PPT chart (e.g., 'Revenue' or '华东销量'). Required unless series_index is given.",
    )
    series_index: int | None = Field(
        default=None,
        ge=0,
        description="Optional 0-based series index in the chart to disambiguate duplicate series names.",
    )
    category: str | None = Field(
        default=None,
        description="Target category label in the PPT chart (e.g., 'Jun' or '6月'). Required unless category_index is given.",
    )
    category_index: int | None = Field(
        default=None,
        ge=0,
        description="Optional 0-based category/point index to disambiguate duplicate category labels.",
    )
    excel_sheet: str | None = Field(
        default=None,
        description="External Excel worksheet name. Optional when excel_cell includes 'Sheet!Cell' or when the workbook has only one sheet.",
    )
    excel_cell: str = Field(
        ...,
        min_length=2,
        description="External Excel cell coordinate, e.g. 'B7' or 'Sales!B7' or \"'Sales 2026'!B7\".",
    )
    new_value: float | int | None = Field(
        default=None,
        description="Explicit numeric constant to write to all three locations when sync mode is 'set_value'.",
    )

    @model_validator(mode="after")
    def _validate_identifiers(self) -> PointMapping:
        if self.series is None and self.series_index is None:
            raise ValueError("Either 'series' or 'series_index' must be provided.")
        if self.category is None and self.category_index is None:
            raise ValueError("Either 'category' or 'category_index' must be provided.")
        if isinstance(self.new_value, bool):
            raise ValueError("'new_value' must be a numeric constant, not a boolean.")
        return self


class SeriesSummary(BaseModel):
    """Summary of a single series inside a native PowerPoint chart."""

    series_index: int
    name: str
    duplicate_name: bool = False
    val_formula: str | None = None
    cat_formula: str | None = None
    point_count: int = 0
    has_value_cache: bool = False
    cached_points_count: int = 0


class ChartSummary(BaseModel):
    """Summary of a native PowerPoint chart returned by list_charts."""

    chart_id: str
    slide_number: int
    slide_title: str | None = None
    shape_id: int
    shape_name: str
    chart_title: str | None = None
    chart_part: str
    chart_type: str
    supported: bool
    unsupported_reason: str | None = None
    has_embedded_workbook: bool
    embedded_workbook_part: str | None = None
    external_link_target: str | None = None
    categories: list[str] = Field(default_factory=list)
    duplicate_categories: list[str] = Field(default_factory=list)
    series: list[SeriesSummary] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class NonNativeImageSummary(BaseModel):
    """Picture shape on a slide that could be a static image chart (non-native)."""

    image_id: str
    slide_number: int
    shape_id: int
    shape_name: str
    note: str = "Picture shape (not a native editable chart; auditing this ID returns unverifiable)."


class ListChartsResult(BaseModel):
    """Output schema for list_charts."""

    pptx_path: str
    slide_count: int
    native_chart_count: int
    charts: list[ChartSummary] = Field(default_factory=list)
    non_native_images: list[NonNativeImageSummary] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


AuditPointStatus = Literal["match", "diff", "unverifiable"]


class CellValueInfo(BaseModel):
    """Saved cell inspection details for an Excel or embedded workbook cell."""

    sheet: str | None = None
    cell: str | None = None
    value: float | int | str | None = None
    is_formula: bool = False
    formula: str | None = None
    value_source: Literal[
        "constant",
        "saved_formula_result",
        "formula_without_saved_result",
        "empty",
        "missing",
    ] = "missing"


class AuditPointResult(BaseModel):
    """Three-way audit result for a single mapped data point."""

    mapping_index: int
    status: AuditPointStatus
    series: str | None = None
    series_index: int | None = None
    category: str | None = None
    category_index: int | None = None
    chart_cache_category: str | None = None
    embedded_workbook_category: str | None = None
    external_excel_category: str | None = None
    embedded_category_location: str | None = None
    external_category_location: str | None = None
    chart_cache_value: float | int | None = None
    embedded_workbook_value: float | int | str | None = None
    external_excel_value: float | int | str | None = None
    embedded_location: str | None = None
    external_location: str | None = None
    embedded_cell_info: CellValueInfo | None = None
    external_cell_info: CellValueInfo | None = None
    ppt_internal_conflict: bool = False
    diff_reasons: list[str] = Field(default_factory=list)
    unverifiable_reasons: list[str] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)
    suggestion: str | None = None


class AuditSummary(BaseModel):
    """Aggregate counts and status for an audit run."""

    total_points: int
    matched_count: int
    diff_count: int
    unverifiable_count: int
    overall_status: Literal["match", "diff", "unverifiable", "diff_and_unverifiable"]


class AuditChartResult(BaseModel):
    """Output schema for audit_chart_values."""

    pptx_path: str
    xlsx_path: str
    chart_id: str
    slide_number: int | None = None
    chart_type: str | None = None
    verification_basis: str = "saved_file_data"
    summary: AuditSummary
    points: list[AuditPointResult] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


SyncMode = Literal["excel_to_ppt", "ppt_to_excel", "set_value"]
ConflictResolution = Literal["report", "use_embedded", "use_chart_cache"]


class PlannedChange(BaseModel):
    """One field-level change planned or applied during sync."""

    mapping_index: int
    target: Literal["ppt_chart_cache", "ppt_embedded_workbook", "external_excel"]
    file_path: str
    location: str
    series: str
    series_index: int
    category: str | None
    category_index: int
    old_value: float | int | str | None = None
    new_value: float | int
    changed: bool = True
    note: str | None = None


class BlockedItem(BaseModel):
    """A mapping item paused due to conflict, formula target, ambiguity, or unverifiable state."""

    mapping_index: int
    code: str
    message: str
    location: str | None = None
    details: dict[str, Any] = Field(default_factory=dict)
    suggestion: str | None = None


class VerificationReport(BaseModel):
    """Readback of mapped saved values; verified again at published paths when writing."""

    verified: bool
    basis: str = "saved_file_data_readback"
    audit_overall_status: str
    matched_count: int
    diff_count: int
    unverifiable_count: int
    mismatched_expected_points: list[dict[str, Any]] = Field(default_factory=list)
    conclusion: str


class RollbackReport(BaseModel):
    """Rollback outcome when overwrite-mode publication fails mid-flight."""

    triggered: bool = False
    succeeded: bool = False
    restored_files: list[str] = Field(default_factory=list)
    backup_files: list[str] = Field(default_factory=list)
    original_hashes_verified: bool = False
    error: str | None = None


class SyncChartResult(BaseModel):
    """Output schema for sync_chart_values."""

    status: Literal[
        "preview",
        "no_changes_needed",
        "synced",
        "paused",
        "verification_failed",
        "failed_rolled_back",
        "failed",
    ]
    mode: SyncMode
    dry_run: bool
    overwrite: bool
    chart_id: str
    source_pptx_path: str
    source_xlsx_path: str
    output_pptx_path: str | None = None
    output_xlsx_path: str | None = None
    backup_files: list[str] = Field(default_factory=list)
    planned_changes: list[PlannedChange] = Field(default_factory=list)
    applied_changes: list[PlannedChange] = Field(default_factory=list)
    blocked_items: list[BlockedItem] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)
    verification: VerificationReport | None = None
    rollback: RollbackReport | None = None
    error: str | None = None
