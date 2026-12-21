from __future__ import annotations

import os
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

from google import genai
from google.genai import errors, types

from exporter import (
    default_export_path,
    export_formula_result,
    export_pivot_result,
    export_query_result,
)
from cleaning_engine import clean_workbook
from formula_engine import resolve_formula_plan
from ingestion import WorkbookData, load_workbook_data
from pivot_engine import build_pivot_table
from query_engine import execute_query, resolve_column_name, resolve_sheet_name
from schemas import (
    AgentPlan,
    ChartSpec,
    CleaningResult,
    ExportResult,
    FormulaPlanResult,
    PivotResult,
    PivotSpec,
    QueryResult,
    CleaningSpec,
    SheetProfile,
    WorkbookProfile,
)


DEFAULT_MODEL = "gemini-3.1-flash-lite"

SYSTEM_INSTRUCTIONS = """
You translate natural-language Excel questions and spreadsheet tasks into the JSON AgentPlan schema.
Use ONLY sheet names and column headers provided in the Workbook Context. Never compute answers yourself.

Intent rules:
1. QUERY: Use for counting, summing, averaging, min/max/median, distinct counts, filtering rows,
   grouping/breakdowns, sorting, and top-N queries.
   - "total transactions" or "how many" -> COUNT aggregation.
   - "total amount" / "sum" -> SUM aggregation on the numeric column.
   - Grouping ("by Product", "per Branch") with no specific metric -> include COUNT and SUM on the main numeric column.
   - Row-level requests ("show rows where...", "top 5 products") -> set filters, select_columns, sort_by, limit.
   - Use filter operators: =, !=, >, >=, <, <=, contains, not_contains, in, between, is_null, not_null.
   - "exceeded" / "above" -> ">", "at least" -> ">=", "at most" -> "<=". Strip currency symbols from numbers (e.g. "NPR 5,000" -> 5000).
2. FORMULA: Use when the user asks to add a calculated column, fill blank/empty columns, complete a table,
   perform a cross-sheet lookup (XLOOKUP / INDEX-MATCH / VLOOKUP), or add summary KPI formulas.
   - For formula_columns.expression_template:
     * Wrap same-sheet column names in curly braces, e.g. "={Units}*{Unit_Price}" or
       "=IF({Amount}>100, \"High\", \"Standard\")".
     * For fixed rate/parameter cells noted above the header (e.g. I1=0.13), use explicit absolute cell
       references like "$I$1" (e.g. "={Gross_Amount}*$I$1") or the explicit rate (e.g. "*0.13").
     * For cross-sheet lookups, wrap target sheet ranges as "{OtherSheet.ColumnName_range}" and use
       universal Excel functions INDEX/MATCH or VLOOKUP (avoid XLOOKUP, IFS, and CONCAT so formulas
       work in all Excel versions without _xlfn./@ issues), e.g.:
       "=INDEX({Product_Master.Unit_Price_NPR_range}, MATCH({Product}, {Product_Master.Product_range}, 0))".
   - If the user says "complete the table" or "fill the blank columns" (even with minor typos), inspect the
     [empty] columns in the active sheet and generate formulas for each blank column in dependency order
     using the sheet's existing columns and metadata notes.
   - For summary_formulas.formula_template, use "{ColumnName_range}" (or "{Sheet.ColumnName_range}" for cross-sheet),
     e.g. "=SUM({Amount_range})" or "=SUMIF({Product_range}, \"Pen\", {Amount_range})".
3. PIVOT: Use when the user asks to create a pivot table, cross-tabulation, or summary matrix by row/column dimensions.
   - Populate `pivot` with `index` (row grouping columns), optional `columns` (cross-tab column dimensions),
     `values` (numeric metric columns), `aggfunc` (SUM, COUNT, AVG, MIN, MAX), `filters`, and optional `target_sheet_name`.
   - If the user also asks for a chart alongside the pivot, populate `chart` as well.
4. CHART: Use when the user asks to create/plot a chart or graph (bar, column, line, or pie chart).
   - Populate `chart` with `chart_type` ("column", "bar", "line", or "pie"), `title`, `category_column`, and `value_columns`.
   - If the user wants a chart of the previous query/pivot, omit `category_column`/`value_columns` or match the previous result.
5. CLEAN: Use when the user asks to clean or standardize worksheet data.
   - Populate `cleaning.operations` with any requested operations:
     REMOVE_EMPTY_ROWS, REMOVE_EMPTY_COLUMNS, REMOVE_DUPLICATES, TRIM_WHITESPACE,
     COLLAPSE_WHITESPACE (repeated/internal spaces), NORMALIZE_CASE.
   - For NORMALIZE_CASE, set `case_mode` to lower, upper, or title.
   - Use `columns` to restrict text transformations or empty-column removal when specified.
   - For duplicate removal, leave `deduplicate_by` empty unless the user names the columns that define a duplicate.
   - Target the active sheet unless another sheet is explicitly named. Cleaning is performed on a copy and returns a downloadable workbook.
6. EXPORT: Use when the user asks to export, save, or write the previous query/pivot/formula results to an .xlsx file.
   - If the user combines a query AND asks to export or chart it in the same prompt,
     set intent="QUERY", populate filters/aggregations/etc., AND set export_path / export_sheet_name / chart.
7. CLARIFY: Use when the target sheet/column does not exist (e.g., user asks to look up a column from a sheet
   that doesn't contain it) or the request is genuinely ambiguous; explain which columns are available in clarification_or_reason.
8. UNSUPPORTED: Use for requests outside spreadsheet analysis/formulas/pivots/charts/cleaning/exporting; explain briefly in clarification_or_reason.
"""


@dataclass
class AgentTurnOutput:
    """Structured response returned by ExcelAgentSession for CLI or GUI rendering."""

    plan: AgentPlan
    query_result: Optional[QueryResult] = None
    formula_result: Optional[FormulaPlanResult] = None
    pivot_result: Optional[PivotResult] = None
    cleaning_result: Optional[CleaningResult] = None
    export_result: Optional[ExportResult] = None
    message: Optional[str] = None


def create_genai_client(api_key: Optional[str] = None, timeout_ms: int = 30_000) -> genai.Client:
    """Create a Google GenAI client using explicit api_key or GEMINI_API_KEY env var."""
    resolved_key = (api_key or os.environ.get("GEMINI_API_KEY") or "").strip()
    if not resolved_key:
        raise ValueError("A Gemini API key is required (pass api_key or set GEMINI_API_KEY).")
    return genai.Client(api_key=resolved_key, http_options={"timeout": timeout_ms})


class ExcelAgentSession:
    """Stateful, UI-agnostic Excel AI agent session usable by CLI or Tkinter GUI."""

    def __init__(
        self,
        workbook_path: str | Path,
        *,
        client: Optional[genai.Client] = None,
        model: str = DEFAULT_MODEL,
        active_sheet: Optional[str] = None,
        header_row_overrides: Optional[dict[str, int]] = None,
    ) -> None:
        self.workbook_path = Path(workbook_path)
        self.client = client
        self.model = model
        self.workbook_data: WorkbookData = load_workbook_data(
            self.workbook_path, header_row_overrides=header_row_overrides
        )
        self.active_sheet: Optional[str] = self._pick_initial_sheet(active_sheet)
        self.working_workbook_path: Optional[Path] = None
        self.last_query_result: Optional[QueryResult] = None
        self.last_formula_result: Optional[FormulaPlanResult] = None
        self.last_pivot_result: Optional[PivotResult] = None
        self.last_chart_spec: Optional[ChartSpec] = None
        self.last_result_kind: Optional[str] = None

    def _pick_initial_sheet(self, requested: Optional[str]) -> Optional[str]:
        if requested:
            return resolve_sheet_name(self.workbook_data, requested)
        for name in self.workbook_data.profile.sheet_names:
            if not self.workbook_data.profile.sheets[name].is_empty:
                return name
        return self.workbook_data.profile.sheet_names[0] if self.workbook_data.profile.sheet_names else None

    @property
    def profile(self) -> WorkbookProfile:
        return self.workbook_data.profile

    def set_active_sheet(self, sheet_name: str) -> SheetProfile:
        resolved = resolve_sheet_name(self.workbook_data, sheet_name)
        self.active_sheet = resolved
        return self.workbook_data.profile.sheets[resolved]

    def reload(
        self,
        file_path: Optional[str | Path] = None,
        header_row_overrides: Optional[dict[str, int]] = None,
    ) -> WorkbookProfile:
        if file_path is not None:
            self.workbook_path = Path(file_path)
        self.workbook_data = load_workbook_data(
            self.workbook_path, header_row_overrides=header_row_overrides
        )
        self.active_sheet = self._pick_initial_sheet(self.active_sheet if file_path is None else None)
        self.working_workbook_path = None
        self.last_query_result = None
        self.last_formula_result = None
        self.last_pivot_result = None
        self.last_chart_spec = None
        self.last_result_kind = None
        return self.workbook_data.profile

    def plan_question(self, question: str) -> AgentPlan:
        """Send workbook profile + user question to Gemini and parse a validated AgentPlan."""
        if self.client is None:
            raise RuntimeError("Gemini client is not configured.")

        context = self.workbook_data.profile.to_prompt_context()
        prompt = (
            f"Workbook Context:\n{context}\n\n"
            f"Active Sheet: {self.active_sheet or '(none)'}\n"
            f"User Request: {question.strip()}"
        )

        response = self.client.models.generate_content(
            model=self.model,
            contents=prompt,
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_INSTRUCTIONS,
                response_mime_type="application/json",
                response_json_schema=AgentPlan.model_json_schema(),
            ),
        )
        raw_text = (response.text or "").strip()
        if not raw_text:
            raise ValueError("Gemini returned an empty response.")
        return AgentPlan.model_validate_json(raw_text)

    def handle_question(self, question: str) -> AgentTurnOutput:
        """Plan and execute a natural-language request."""
        plan = self.plan_question(question)
        return self.execute_plan(plan)

    def _resolve_export_paths(self, requested_path: Optional[str | Path]) -> tuple[Path, Path, bool]:
        source_for_export = self.working_workbook_path or self.workbook_path
        target_path = Path(requested_path) if requested_path else default_export_path(self.workbook_path)
        if target_path.suffix.lower() != ".xlsx":
            target_path = target_path.with_suffix(".xlsx")
        allow_overwrite = (
            self.working_workbook_path is not None
            and target_path.resolve() == self.working_workbook_path.resolve()
            and target_path.resolve() != self.workbook_path.resolve()
        )
        return source_for_export, target_path, allow_overwrite

    def execute_plan(self, plan: AgentPlan) -> AgentTurnOutput:
        """Execute a pre-built or Gemini-generated AgentPlan."""
        if plan.intent in ("CLARIFY", "UNSUPPORTED"):
            return AgentTurnOutput(
                plan=plan,
                message=plan.clarification_or_reason or "Please clarify or rephrase your request.",
            )

        if plan.intent == "CLEAN":
            if plan.cleaning is None:
                raise ValueError("Cleaning request is missing its cleaning operations.")
            source_path = self.working_workbook_path or self.workbook_path
            output_path = source_path.with_name(
                f"{source_path.stem}_cleaned_{uuid.uuid4().hex[:8]}.xlsx"
            )
            clean_result = clean_workbook(
                self.workbook_data,
                plan.cleaning,
                source_path,
                output_path,
                default_sheet=self.active_sheet,
                requested_sheet=plan.sheet_name,
            )
            self.reload(file_path=output_path)
            self.active_sheet = clean_result.sheet_name
            return AgentTurnOutput(
                plan=plan,
                cleaning_result=clean_result,
                message=(
                    f"Cleaned worksheet '{clean_result.sheet_name}'. "
                    f"Removed {clean_result.rows_removed} empty row(s), "
                    f"{clean_result.columns_removed} empty column(s), and "
                    f"{clean_result.duplicates_removed} duplicate row(s); "
                    f"trimmed {clean_result.cells_trimmed} text cell(s) and "
                    f"normalized {clean_result.cells_normalized} cell(s)."
                ),
            )

        if plan.intent == "QUERY":
            q_res = execute_query(self.workbook_data, plan, default_sheet=self.active_sheet)
            self.last_query_result = q_res
            self.last_chart_spec = plan.chart
            self.last_result_kind = "query"
            exp_res: Optional[ExportResult] = None
            if plan.export_path or plan.export_sheet_name or plan.chart is not None:
                source_for_export, target_path, allow_overwrite = self._resolve_export_paths(plan.export_path)
                exp_res = export_query_result(
                    q_res,
                    target_path,
                    sheet_name=plan.export_sheet_name,
                    include_totals_row=plan.include_totals_row or True,
                    source_path=source_for_export,
                    preserve_source_sheets=plan.chart is not None or self.working_workbook_path is not None,
                    allow_overwrite_source=allow_overwrite,
                    chart=plan.chart,
                )
                self.working_workbook_path = Path(exp_res.output_path)
            return AgentTurnOutput(plan=plan, query_result=q_res, export_result=exp_res, message=q_res.summary_text)

        if plan.intent == "FORMULA":
            f_res = resolve_formula_plan(self.workbook_data, plan, default_sheet=self.active_sheet)
            self.last_formula_result = f_res
            self.last_result_kind = "formula"
            source_for_export, target_path, allow_overwrite = self._resolve_export_paths(plan.export_path)
            exp_res = export_formula_result(
                source_for_export,
                f_res,
                target_path,
                self.workbook_data,
                allow_overwrite_source=allow_overwrite,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            self._register_formula_columns(f_res)
            return AgentTurnOutput(
                plan=plan,
                formula_result=f_res,
                export_result=exp_res,
                message=f"Applied {len(f_res.columns)} formula column(s) and {len(f_res.summaries)} summary formula(s) to '{exp_res.output_path}'.",
            )

        if plan.intent == "PIVOT":
            pivot_spec = plan.pivot
            if pivot_spec is None:
                if not plan.group_by:
                    raise ValueError("Pivot request requires at least one grouping column.")
                pivot_spec = PivotSpec(
                    index=plan.group_by,
                    values=[a.column for a in plan.aggregations if a.column],
                    filters=plan.filters,
                    filter_logic=plan.filter_logic,
                    target_sheet_name=plan.export_sheet_name,
                )
            p_res = build_pivot_table(
                self.workbook_data,
                pivot_spec,
                source_sheet=plan.sheet_name,
                default_sheet=self.active_sheet,
            )
            self.last_pivot_result = p_res
            self.last_chart_spec = plan.chart
            self.last_result_kind = "pivot"
            source_for_export, target_path, allow_overwrite = self._resolve_export_paths(plan.export_path)
            exp_res = export_pivot_result(
                p_res,
                target_path,
                chart=plan.chart,
                source_path=source_for_export,
                preserve_source_sheets=True,
                allow_overwrite_source=allow_overwrite,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            return AgentTurnOutput(
                plan=plan,
                pivot_result=p_res,
                export_result=exp_res,
                message=p_res.summary_text,
            )

        if plan.intent == "CHART":
            chart_spec = plan.chart or ChartSpec()
            source_for_export, target_path, allow_overwrite = self._resolve_export_paths(plan.export_path)

            # Reuse previous pivot/query if user refers to it without specifying sheet columns
            if not chart_spec.category_column and not chart_spec.value_columns and self.last_result_kind in ("pivot", "query"):
                if self.last_result_kind == "pivot" and self.last_pivot_result is not None:
                    self.last_chart_spec = chart_spec
                    exp_res = export_pivot_result(
                        self.last_pivot_result,
                        target_path,
                        chart=chart_spec,
                        source_path=source_for_export,
                        preserve_source_sheets=True,
                        allow_overwrite_source=allow_overwrite,
                    )
                    self.working_workbook_path = Path(exp_res.output_path)
                    return AgentTurnOutput(
                        plan=plan,
                        pivot_result=self.last_pivot_result,
                        export_result=exp_res,
                        message=f"Added {chart_spec.chart_type} chart to '{exp_res.output_path}'.",
                    )
                if self.last_result_kind == "query" and self.last_query_result is not None:
                    self.last_chart_spec = chart_spec
                    exp_res = export_query_result(
                        self.last_query_result,
                        target_path,
                        sheet_name=plan.export_sheet_name,
                        include_totals_row=True,
                        source_path=source_for_export,
                        preserve_source_sheets=True,
                        allow_overwrite_source=allow_overwrite,
                        chart=chart_spec,
                    )
                    self.working_workbook_path = Path(exp_res.output_path)
                    return AgentTurnOutput(
                        plan=plan,
                        query_result=self.last_query_result,
                        export_result=exp_res,
                        message=f"Added {chart_spec.chart_type} chart to '{exp_res.output_path}'.",
                    )

            sheet_name = resolve_sheet_name(self.workbook_data, plan.sheet_name, self.active_sheet)
            df = self.workbook_data.get_df(sheet_name)
            if df.empty:
                raise ValueError(f"Worksheet '{sheet_name}' has no data to chart.")

            cat_col = (
                resolve_column_name(self.workbook_data, sheet_name, chart_spec.category_column)
                if chart_spec.category_column
                else df.columns[0]
            )
            val_cols = [
                resolve_column_name(self.workbook_data, sheet_name, c)
                for c in chart_spec.value_columns
            ]
            if not val_cols:
                import pandas as pd

                val_cols = [
                    c for c in df.columns if c != cat_col and pd.api.types.is_numeric_dtype(df[c])
                ][:2]
            if not val_cols:
                raise ValueError(f"No numeric column found in '{sheet_name}' to plot.")

            chart_sheet = plan.export_sheet_name or f"Chart_{sheet_name}"
            normalized_chart = ChartSpec(
                chart_type=chart_spec.chart_type,
                title=chart_spec.title or f"{', '.join(val_cols)} by {cat_col}",
                category_column=cat_col,
                value_columns=[f"Sum ({v})" for v in val_cols] if df[cat_col].duplicated().any() else val_cols,
                anchor_cell=chart_spec.anchor_cell,
            )

            # Aggregate automatically when category values repeat across rows (e.g. Region or Product)
            if df[cat_col].duplicated().any():
                p_spec = PivotSpec(
                    index=[cat_col],
                    values=val_cols,
                    aggfunc="SUM",
                    filters=plan.filters,
                    filter_logic=plan.filter_logic,
                    target_sheet_name=chart_sheet,
                )
                p_res = build_pivot_table(
                    self.workbook_data,
                    p_spec,
                    source_sheet=sheet_name,
                    default_sheet=self.active_sheet,
                )
                normalized_chart.value_columns = [c for c in p_res.numeric_columns]
                self.last_pivot_result = p_res
                self.last_chart_spec = normalized_chart
                self.last_result_kind = "pivot"
                exp_res = export_pivot_result(
                    p_res,
                    target_path,
                    chart=normalized_chart,
                    source_path=source_for_export,
                    preserve_source_sheets=True,
                    allow_overwrite_source=allow_overwrite,
                )
                self.working_workbook_path = Path(exp_res.output_path)
                return AgentTurnOutput(
                    plan=plan,
                    pivot_result=p_res,
                    export_result=exp_res,
                    message=f"Created summary and {normalized_chart.chart_type} chart in '{exp_res.output_path}'.",
                )

            q_plan = AgentPlan(
                intent="QUERY",
                sheet_name=sheet_name,
                filters=plan.filters,
                filter_logic=plan.filter_logic,
                select_columns=[cat_col] + val_cols,
                sort_by=plan.sort_by,
                limit=plan.limit,
            )
            q_res = execute_query(self.workbook_data, q_plan, default_sheet=self.active_sheet)
            self.last_query_result = q_res
            self.last_chart_spec = normalized_chart
            self.last_result_kind = "query"
            exp_res = export_query_result(
                q_res,
                target_path,
                sheet_name=chart_sheet,
                include_totals_row=True,
                source_path=source_for_export,
                preserve_source_sheets=True,
                allow_overwrite_source=allow_overwrite,
                chart=normalized_chart,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            return AgentTurnOutput(
                plan=plan,
                query_result=q_res,
                export_result=exp_res,
                message=f"Created {normalized_chart.chart_type} chart in '{exp_res.output_path}'.",
            )

        if plan.intent == "EXPORT":
            exp_res = self.export_latest(
                plan.export_path,
                sheet_name=plan.export_sheet_name,
                chart=plan.chart,
            )
            return AgentTurnOutput(
                plan=plan,
                export_result=exp_res,
                message=f"Exported to '{exp_res.output_path}'.",
            )

        return AgentTurnOutput(plan=plan, message="Unsupported agent intent.")

    def _register_formula_columns(self, f_res: FormulaPlanResult) -> None:
        """Keep in-memory column metadata synced after formula columns are exported."""
        from openpyxl.utils.cell import column_index_from_string
        from schemas import ColumnProfile

        sheet_prof = self.workbook_data.profile.sheets.get(f_res.sheet_name)
        if sheet_prof is None:
            return
        letters_map = self.workbook_data.column_letters.setdefault(f_res.sheet_name, {})
        for col in f_res.columns:
            letters_map[col.column_name] = col.column_letter
            existing = next((c for c in sheet_prof.columns if c.name.casefold() == col.column_name.casefold()), None)
            if existing is not None:
                existing.has_formulas = True
                if existing.dtype == "empty":
                    existing.dtype = "number"
            else:
                sheet_prof.columns.append(
                    ColumnProfile(
                        letter=col.column_letter,
                        index=column_index_from_string(col.column_letter),
                        name=col.column_name,
                        original_name=col.column_name,
                        dtype="number",
                        non_null_count=len(col.row_formulas),
                        null_count=0,
                        has_formulas=True,
                        number_format=col.number_format,
                    )
                )
                sheet_prof.column_count = max(sheet_prof.column_count, column_index_from_string(col.column_letter))

    def export_latest(
        self,
        output_path: Optional[str | Path] = None,
        *,
        sheet_name: Optional[str] = None,
        chart: Optional[ChartSpec] = None,
    ) -> ExportResult:
        """Export the most recent query, pivot, or formula result to .xlsx."""
        source_for_export, target_path, allow_overwrite = self._resolve_export_paths(output_path)
        effective_chart = chart or self.last_chart_spec

        if self.last_result_kind == "pivot" and self.last_pivot_result is not None:
            exp_res = export_pivot_result(
                self.last_pivot_result,
                target_path,
                chart=effective_chart,
                source_path=source_for_export,
                preserve_source_sheets=True,
                allow_overwrite_source=allow_overwrite,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            return exp_res

        if self.last_result_kind == "formula" and self.last_formula_result is not None:
            exp_res = export_formula_result(
                source_for_export,
                self.last_formula_result,
                target_path,
                self.workbook_data,
                allow_overwrite_source=allow_overwrite,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            return exp_res

        if self.last_query_result is not None:
            exp_res = export_query_result(
                self.last_query_result,
                target_path,
                sheet_name=sheet_name,
                include_totals_row=True,
                source_path=source_for_export,
                preserve_source_sheets=effective_chart is not None or self.working_workbook_path is not None,
                allow_overwrite_source=allow_overwrite,
                chart=effective_chart,
            )
            self.working_workbook_path = Path(exp_res.output_path)
            return exp_res

        raise ValueError("No query, pivot, or formula result available to export.")


def is_api_error(exc: Exception) -> Optional[errors.APIError]:
    return exc if isinstance(exc, errors.APIError) else None
