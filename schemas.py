from __future__ import annotations

from typing import Any, Literal, Optional

from pydantic import BaseModel, Field


class ColumnProfile(BaseModel):
    """Metadata describing a single column in a worksheet."""

    letter: str
    index: int
    name: str
    original_name: Optional[str] = None
    dtype: str
    non_null_count: int
    null_count: int
    has_formulas: bool = False
    number_format: Optional[str] = None
    sample_values: list[str] = Field(default_factory=list)


class SheetProfile(BaseModel):
    """Metadata and sample preview for a single worksheet."""

    name: str
    is_empty: bool
    header_row: Optional[int] = None
    first_data_row: Optional[int] = None
    last_data_row: Optional[int] = None
    row_count: int = 0
    column_count: int = 0
    columns: list[ColumnProfile] = Field(default_factory=list)
    sample_rows: list[dict[str, Any]] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class WorkbookProfile(BaseModel):
    """Workbook-level profile across all worksheets."""

    file_path: str
    sheet_names: list[str]
    sheets: dict[str, SheetProfile]

    def to_prompt_context(self) -> str:
        """Render a compact, LLM-friendly summary of sheets, columns, and samples."""
        lines: list[str] = [f"Workbook: {self.file_path}"]
        for sheet_name in self.sheet_names:
            sheet = self.sheets[sheet_name]
            if sheet.is_empty:
                lines.append(f"- Sheet '{sheet_name}': EMPTY")
                continue

            lines.append(
                f"- Sheet '{sheet_name}': {sheet.row_count} data rows "
                f"(header row {sheet.header_row}, data rows {sheet.first_data_row}..{sheet.last_data_row})"
            )
            for col in sheet.columns:
                samples = ", ".join(col.sample_values[:3]) if col.sample_values else "(none)"
                formula_note = ", formulas" if col.has_formulas else ""
                fmt_note = f", format={col.number_format}" if col.number_format else ""
                lines.append(
                    f"  * {col.letter}: '{col.name}' [{col.dtype}{formula_note}{fmt_note}] "
                    f"(non-null={col.non_null_count}, null={col.null_count}) samples: {samples}"
                )
            if sheet.notes:
                lines.append(f"  * Sheet notes/cells above header: {' | '.join(sheet.notes)}")
            if sheet.warnings:
                lines.append(f"  * Warnings: {'; '.join(sheet.warnings)}")
        return "\n".join(lines)


class FilterCondition(BaseModel):
    """A single row-level filter predicate."""

    column: str
    operator: Literal[
        "=",
        "!=",
        ">",
        ">=",
        "<",
        "<=",
        "contains",
        "not_contains",
        "in",
        "between",
        "is_null",
        "not_null",
    ]
    value: Optional[str | float] = None
    value_end: Optional[str | float] = None
    values: Optional[list[str]] = None


class AggregationSpec(BaseModel):
    """An aggregation operation to compute over rows or groups."""

    op: Literal["COUNT", "SUM", "AVG", "MIN", "MAX", "MEDIAN", "DISTINCT_COUNT"]
    column: Optional[str] = None
    alias: Optional[str] = None


class SortSpec(BaseModel):
    """Sort ordering on a column or aggregation alias."""

    column: str
    descending: bool = False


class FormulaColumnSpec(BaseModel):
    """Specification for adding a formula-driven calculated column."""

    target_column_name: str
    expression_template: str
    number_format: Optional[str] = None


class SummaryFormulaSpec(BaseModel):
    """Specification for a summary Excel formula cell (e.g., total or KPI)."""

    label: str
    formula_template: str
    number_format: Optional[str] = None


class ChartSpec(BaseModel):
    """Specification for a simple Excel chart (column, bar, line, or pie)."""

    chart_type: Literal["column", "bar", "line", "pie"] = "column"
    title: Optional[str] = None
    category_column: Optional[str] = None
    value_columns: list[str] = Field(default_factory=list)
    anchor_cell: Optional[str] = None


class PivotSpec(BaseModel):
    """Specification for creating a pivot summary table from a worksheet."""

    index: list[str] = Field(default_factory=list)
    columns: list[str] = Field(default_factory=list)
    values: list[str] = Field(default_factory=list)
    aggfunc: Literal["SUM", "COUNT", "AVG", "MIN", "MAX"] = "SUM"
    filters: list[FilterCondition] = Field(default_factory=list)
    filter_logic: Literal["AND", "OR"] = "AND"
    include_totals: bool = True
    use_excel_formulas: bool = True
    target_sheet_name: Optional[str] = None


class CleaningSpec(BaseModel):
    """Deterministic data-cleaning operations to apply to one worksheet."""

    operations: list[
        Literal[
            "REMOVE_EMPTY_ROWS",
            "REMOVE_EMPTY_COLUMNS",
            "REMOVE_DUPLICATES",
            "TRIM_WHITESPACE",
            "COLLAPSE_WHITESPACE",
            "NORMALIZE_CASE",
        ]
    ] = Field(default_factory=list)
    columns: list[str] = Field(default_factory=list)
    deduplicate_by: list[str] = Field(default_factory=list)
    case_mode: Optional[Literal["lower", "upper", "title"]] = None


class AgentPlan(BaseModel):
    """Structured plan emitted by Gemini for a natural-language user request."""

    intent: Literal["QUERY", "FORMULA", "PIVOT", "CHART", "CLEAN", "EXPORT", "CLARIFY", "UNSUPPORTED"]
    sheet_name: Optional[str] = None
    filters: list[FilterCondition] = Field(default_factory=list)
    filter_logic: Literal["AND", "OR"] = "AND"
    group_by: list[str] = Field(default_factory=list)
    aggregations: list[AggregationSpec] = Field(default_factory=list)
    select_columns: list[str] = Field(default_factory=list)
    sort_by: list[SortSpec] = Field(default_factory=list)
    limit: Optional[int] = None
    formula_columns: list[FormulaColumnSpec] = Field(default_factory=list)
    summary_formulas: list[SummaryFormulaSpec] = Field(default_factory=list)
    pivot: Optional[PivotSpec] = None
    cleaning: Optional[CleaningSpec] = None
    chart: Optional[ChartSpec] = None
    export_sheet_name: Optional[str] = None
    export_path: Optional[str] = None
    include_totals_row: bool = False
    clarification_or_reason: Optional[str] = None


class QueryResult(BaseModel):
    """Result of executing a deterministic pandas query."""

    sheet_name: str
    columns: list[str]
    rows: list[dict[str, Any]]
    row_count: int
    summary_text: str
    applied_filters: list[str] = Field(default_factory=list)
    totals: Optional[dict[str, float]] = None


class ResolvedFormulaColumn(BaseModel):
    """A formula column resolved to concrete per-row Excel formulas."""

    column_name: str
    column_letter: str
    row_formulas: dict[int, str]
    number_format: Optional[str] = None


class ResolvedSummaryFormula(BaseModel):
    """A summary KPI formula resolved to concrete Excel coordinates."""

    label: str
    formula: str
    number_format: Optional[str] = None


class FormulaPlanResult(BaseModel):
    """Result of resolving and validating Excel formulas for a sheet."""

    sheet_name: str
    columns: list[ResolvedFormulaColumn] = Field(default_factory=list)
    summaries: list[ResolvedSummaryFormula] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class PivotResult(BaseModel):
    """Computed pivot summary table plus optional live Excel formula templates."""

    source_sheet: str
    target_sheet_name: str
    index_columns: list[str]
    columns: list[str]
    rows: list[dict[str, Any]]
    row_count: int
    formula_rows: list[dict[str, str]] = Field(default_factory=list)
    numeric_columns: list[str] = Field(default_factory=list)
    include_totals: bool = True
    applied_filters: list[str] = Field(default_factory=list)
    summary_text: str
    warnings: list[str] = Field(default_factory=list)


class ExportResult(BaseModel):
    """Outcome of writing and verifying an exported .xlsx workbook."""

    output_path: str
    sheets_written: list[str]
    formula_cells_count: int
    verified: bool
    chart_added: bool = False
    chart_title: Optional[str] = None
    warnings: list[str] = Field(default_factory=list)


class CleaningResult(BaseModel):
    """Outcome of cleaning a worksheet and saving a new workbook copy."""

    output_path: str
    sheet_name: str
    operations_applied: list[str] = Field(default_factory=list)
    rows_removed: int = 0
    columns_removed: int = 0
    duplicates_removed: int = 0
    cells_trimmed: int = 0
    cells_normalized: int = 0
