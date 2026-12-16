from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.cell import column_index_from_string, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from ingestion import WorkbookData
from schemas import ChartSpec, ExportResult, FormulaPlanResult, PivotResult, QueryResult


HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
BODY_FONT = Font(name="Calibri", size=11)

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
TOTAL_BORDER = Border(
    top=Side(style="thin", color="808080"),
    bottom=Side(style="double", color="808080"),
)

INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]")


def default_export_path(source_path: str | Path, suffix: str = "_output") -> Path:
    """Return a non-destructive default .xlsx output path alongside the source workbook."""
    src = Path(source_path)
    stem = src.stem
    if stem.endswith(suffix):
        return src.with_name(f"{stem}.xlsx")
    return src.with_name(f"{stem}{suffix}.xlsx")


def sanitize_sheet_title(title: str, fallback: str = "Results") -> str:
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", title).strip()
    if not cleaned:
        cleaned = fallback
    return cleaned[:31]


def _ensure_safe_output_path(output_path: str | Path, source_path: Optional[str | Path] = None) -> Path:
    out = Path(output_path)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    if source_path is not None and out.resolve() == Path(source_path).resolve():
        raise ValueError(
            "Output path matches the source workbook. Choose a different filename to avoid overwriting original data."
        )
    out.parent.mkdir(parents=True, exist_ok=True)
    return out


def _infer_col_format(values: list[Any]) -> Optional[str]:
    non_null = [v for v in values if v is not None]
    if not non_null:
        return None
    if all(isinstance(v, bool) for v in non_null):
        return None
    if all(isinstance(v, int) and not isinstance(v, bool) for v in non_null):
        return "#,##0"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in non_null):
        return "#,##0.00"
    if all(isinstance(v, (datetime, date)) for v in non_null):
        return "yyyy-mm-dd"
    return None


def auto_fit_columns(ws: Worksheet, col_indices: Optional[list[int]] = None, min_width: int = 10, max_width: int = 42) -> None:
    """Adjust worksheet column widths based on cell values, avoiding ### truncation."""
    target_cols = col_indices or list(range(1, ws.max_column + 1))
    for col_idx in target_cols:
        max_len = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
            val = row[0]
            if val is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                text_len = 14
            elif isinstance(val, float):
                text_len = len(f"{val:,.2f}")
            elif isinstance(val, int) and not isinstance(val, bool):
                text_len = len(f"{val:,}")
            else:
                text_len = max((len(line) for line in str(val).splitlines()), default=0)
            if text_len > max_len:
                max_len = text_len
        width = min(max(max_len + 4, min_width), max_width)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def verify_exported_workbook(output_path: Path, expected_sheets: list[str]) -> tuple[bool, int, list[str]]:
    """Re-open an exported .xlsx file to confirm sheets exist and formulas are intact."""
    warnings: list[str] = []
    formula_count = 0
    wb = load_workbook(output_path, read_only=True, data_only=False)
    try:
        present = set(wb.sheetnames)
        missing = [s for s in expected_sheets if s not in present]
        if missing:
            warnings.append(f"Missing expected sheets in exported workbook: {', '.join(missing)}")
            return False, 0, warnings

        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows(values_only=True):
                for val in row:
                    if isinstance(val, str) and val.startswith("="):
                        formula_count += 1
        return True, formula_count, warnings
    finally:
        wb.close()


def add_chart_to_worksheet(
    ws: Worksheet,
    chart_spec: ChartSpec,
    columns: list[str],
    rows: list[dict[str, Any]],
    *,
    header_row: int = 1,
    first_data_row: int = 2,
    last_data_row: Optional[int] = None,
    exclude_columns: Optional[set[str]] = None,
) -> Optional[str]:
    """Attach a formatted Bar/Column, Line, or Pie chart to a worksheet table."""
    if not rows or not columns:
        return None

    end_row = last_data_row or (first_data_row + len(rows) - 1)
    if end_row < first_data_row:
        return None

    col_lookup = {c.casefold(): idx for idx, c in enumerate(columns, start=1)}
    excluded = {c.casefold() for c in (exclude_columns or set())}

    if chart_spec.category_column and chart_spec.category_column.strip().casefold() in col_lookup:
        cat_idx = col_lookup[chart_spec.category_column.strip().casefold()]
    else:
        cat_idx = 1

    val_indices: list[int] = []
    if chart_spec.value_columns:
        for req_col in chart_spec.value_columns:
            idx = col_lookup.get(req_col.strip().casefold())
            if idx is not None and idx != cat_idx and idx not in val_indices:
                val_indices.append(idx)

    if not val_indices:
        for idx, col_name in enumerate(columns, start=1):
            if idx == cat_idx or col_name.casefold() in excluded or col_name.casefold() == "total":
                continue
            sample_vals = [r.get(col_name) for r in rows if r.get(col_name) is not None]
            if sample_vals and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in sample_vals):
                val_indices.append(idx)

    if not val_indices:
        return None

    if chart_spec.chart_type == "pie":
        val_indices = val_indices[:1]
    else:
        val_indices = val_indices[:4]

    if chart_spec.chart_type in ("column", "bar"):
        chart = BarChart()
        chart.type = "col" if chart_spec.chart_type == "column" else "bar"
        chart.grouping = "clustered"
        chart.x_axis.title = columns[cat_idx - 1]
        chart.y_axis.title = columns[val_indices[0] - 1] if len(val_indices) == 1 else "Value"
    elif chart_spec.chart_type == "line":
        chart = LineChart()
        chart.x_axis.title = columns[cat_idx - 1]
        chart.y_axis.title = columns[val_indices[0] - 1] if len(val_indices) == 1 else "Value"
    else:
        chart = PieChart()

    default_title = f"{', '.join(columns[i - 1] for i in val_indices)} by {columns[cat_idx - 1]}"
    title = chart_spec.title or default_title
    chart.title = title
    chart.style = 10
    chart.width = 16
    chart.height = 10

    cats_ref = Reference(ws, min_col=cat_idx, min_row=first_data_row, max_row=end_row)
    for v_idx in val_indices:
        data_ref = Reference(ws, min_col=v_idx, min_row=header_row, max_row=end_row)
        chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    anchor = chart_spec.anchor_cell or f"{get_column_letter(len(columns) + 2)}{header_row}"
    ws.add_chart(chart, anchor)
    return title


def export_query_result(
    query_result: QueryResult,
    output_path: str | Path,
    *,
    sheet_name: Optional[str] = None,
    include_totals_row: bool = True,
    source_path: Optional[str | Path] = None,
    preserve_source_sheets: bool = False,
    allow_overwrite_source: bool = False,
    chart: Optional[ChartSpec] = None,
) -> ExportResult:
    """Export a QueryResult into a cleanly formatted .xlsx file with Excel formulas and optional chart."""
    out_path = _ensure_safe_output_path(
        output_path,
        source_path=None if allow_overwrite_source else source_path,
    )
    target_sheet = sanitize_sheet_title(sheet_name or f"{query_result.sheet_name}_Results")

    if preserve_source_sheets and source_path is not None:
        wb = load_workbook(source_path, data_only=False)
        if target_sheet in wb.sheetnames:
            del wb[target_sheet]
        ws = wb.create_sheet(title=target_sheet)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = target_sheet

    columns = query_result.columns or ["Result"]
    for col_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24

    col_values: dict[int, list[Any]] = {idx: [] for idx in range(1, len(columns) + 1)}
    for r_offset, row_data in enumerate(query_result.rows, start=2):
        for col_idx, col_name in enumerate(columns, start=1):
            val = row_data.get(col_name)
            col_values[col_idx].append(val)
            cell = ws.cell(row=r_offset, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            if isinstance(val, str) and len(val) > 35:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    last_data_row = 1 + len(query_result.rows)

    for col_idx in range(1, len(columns) + 1):
        fmt = _infer_col_format(col_values[col_idx])
        if fmt:
            for r_idx in range(2, last_data_row + 1):
                ws.cell(row=r_idx, column=col_idx).number_format = fmt

    if include_totals_row and len(query_result.rows) > 1:
        total_row = last_data_row + 1
        ws.cell(row=total_row, column=1, value="Total").font = TOTAL_FONT
        ws.cell(row=total_row, column=1).fill = TOTAL_FILL
        ws.cell(row=total_row, column=1).border = TOTAL_BORDER

        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=total_row, column=col_idx)
            cell.fill = TOTAL_FILL
            cell.border = TOTAL_BORDER
            cell.font = TOTAL_FONT
            if query_result.totals and col_name in query_result.totals:
                col_letter = get_column_letter(col_idx)
                cell.value = f"=SUM({col_letter}2:{col_letter}{last_data_row})"
                fmt = _infer_col_format(col_values[col_idx])
                cell.number_format = fmt or "#,##0.00"

    if query_result.applied_filters:
        note_row = last_data_row + (3 if (include_totals_row and len(query_result.rows) > 1) else 2)
        ws.cell(row=note_row, column=1, value="Applied Filters:").font = TOTAL_FONT
        ws.cell(row=note_row, column=2, value="; ".join(query_result.applied_filters)).font = BODY_FONT

    ws.freeze_panes = "A2"
    if query_result.rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_data_row}"
    auto_fit_columns(ws)

    chart_title: Optional[str] = None
    if chart is not None and query_result.rows:
        chart_title = add_chart_to_worksheet(
            ws,
            chart,
            columns,
            query_result.rows,
            header_row=1,
            first_data_row=2,
            last_data_row=last_data_row,
        )

    wb.save(out_path)
    wb.close()

    verified, formula_count, warnings = verify_exported_workbook(out_path, [target_sheet])
    return ExportResult(
        output_path=str(out_path),
        sheets_written=[target_sheet],
        formula_cells_count=formula_count,
        verified=verified,
        chart_added=chart_title is not None,
        chart_title=chart_title,
        warnings=warnings,
    )


def export_formula_result(
    source_path: str | Path,
    formula_result: FormulaPlanResult,
    output_path: str | Path,
    workbook_data: WorkbookData,
    *,
    allow_overwrite_source: bool = False,
) -> ExportResult:
    """Apply resolved Excel formula columns and summary KPIs to a copy of the source workbook."""
    out_path = _ensure_safe_output_path(
        output_path,
        source_path=None if allow_overwrite_source else source_path,
    )
    wb = load_workbook(source_path, data_only=False)
    sheet_name = formula_result.sheet_name
    if sheet_name not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Worksheet '{sheet_name}' was not found in '{source_path}'.")

    ws = wb[sheet_name]
    sheet_prof = workbook_data.profile.sheets[sheet_name]
    header_row = sheet_prof.header_row or 1
    last_data_row = sheet_prof.last_data_row or header_row

    modified_cols: list[int] = []
    for col_plan in formula_result.columns:
        col_idx = column_index_from_string(col_plan.column_letter)
        modified_cols.append(col_idx)

        hdr_cell = ws.cell(row=header_row, column=col_idx)
        is_new_header = hdr_cell.value is None or str(hdr_cell.value).strip() == ""
        hdr_cell.value = col_plan.column_name
        if is_new_header and hdr_cell.fill.fill_type is None:
            hdr_cell.font = HEADER_FONT
            hdr_cell.fill = HEADER_FILL
            hdr_cell.border = THIN_BORDER
            hdr_cell.alignment = Alignment(horizontal="center", vertical="center")

        for row_num, formula in col_plan.row_formulas.items():
            cell = ws.cell(row=row_num, column=col_idx)
            cell.value = formula
            if cell.fill.fill_type is None:
                cell.font = BODY_FONT
                cell.border = THIN_BORDER
            if col_plan.number_format:
                cell.number_format = col_plan.number_format
            elif not cell.number_format or cell.number_format == "General":
                cell.number_format = "#,##0.00"

    if formula_result.summaries:
        start_row = last_data_row + 2
        for offset, summary in enumerate(formula_result.summaries):
            r = start_row + offset
            lbl_cell = ws.cell(row=r, column=1, value=summary.label)
            lbl_cell.font = TOTAL_FONT
            lbl_cell.fill = TOTAL_FILL
            lbl_cell.border = TOTAL_BORDER

            val_cell = ws.cell(row=r, column=2, value=summary.formula)
            val_cell.font = TOTAL_FONT
            val_cell.fill = TOTAL_FILL
            val_cell.border = TOTAL_BORDER
            if summary.number_format:
                val_cell.number_format = summary.number_format
        modified_cols.extend([1, 2])

    if ws.freeze_panes is None and header_row >= 1:
        ws.freeze_panes = f"A{header_row + 1}"
    auto_fit_columns(ws, col_indices=sorted(set(modified_cols)))

    wb.save(out_path)
    wb.close()

    verified, formula_count, warnings = verify_exported_workbook(out_path, [sheet_name])
    return ExportResult(
        output_path=str(out_path),
        sheets_written=[sheet_name],
        formula_cells_count=formula_count,
        verified=verified,
        warnings=warnings + formula_result.warnings,
    )


def export_pivot_result(
    pivot_result: PivotResult,
    output_path: str | Path,
    *,
    chart: Optional[ChartSpec] = None,
    source_path: Optional[str | Path] = None,
    preserve_source_sheets: bool = True,
    allow_overwrite_source: bool = False,
) -> ExportResult:
    """Export a PivotResult sheet (with live Excel IFS formulas and optional chart) to .xlsx."""
    out_path = _ensure_safe_output_path(
        output_path,
        source_path=None if allow_overwrite_source else source_path,
    )
    target_sheet = sanitize_sheet_title(pivot_result.target_sheet_name, fallback="Pivot_Summary")

    if preserve_source_sheets and source_path is not None and Path(source_path).exists():
        wb = load_workbook(source_path, data_only=False)
        if target_sheet in wb.sheetnames:
            del wb[target_sheet]
        ws = wb.create_sheet(title=target_sheet)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = target_sheet

    columns = pivot_result.columns or ["Result"]
    for col_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24

    col_values: dict[int, list[Any]] = {idx: [] for idx in range(1, len(columns) + 1)}
    has_formulas = len(pivot_result.formula_rows) == len(pivot_result.rows) and len(pivot_result.rows) > 0

    for row_offset, row_data in enumerate(pivot_result.rows):
        excel_row = row_offset + 2
        f_map = pivot_result.formula_rows[row_offset] if has_formulas else {}
        for col_idx, col_name in enumerate(columns, start=1):
            raw_val = row_data.get(col_name)
            col_values[col_idx].append(raw_val)
            cell_val = f_map.get(col_name, raw_val)
            cell = ws.cell(row=excel_row, column=col_idx, value=cell_val)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            if col_name == "Total":
                cell.font = TOTAL_FONT

    last_data_row = 1 + len(pivot_result.rows)
    for col_idx, col_name in enumerate(columns, start=1):
        if col_name in pivot_result.index_columns:
            continue
        fmt = _infer_col_format(col_values[col_idx]) or "#,##0.00"
        for r_idx in range(2, last_data_row + 1):
            ws.cell(row=r_idx, column=col_idx).number_format = fmt

    if pivot_result.include_totals and len(pivot_result.rows) > 1:
        total_row = last_data_row + 1
        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=total_row, column=col_idx)
            cell.fill = TOTAL_FILL
            cell.border = TOTAL_BORDER
            cell.font = TOTAL_FONT
            if col_idx == 1:
                cell.value = "Grand Total"
            elif col_name in pivot_result.numeric_columns:
                col_letter = get_column_letter(col_idx)
                cell.value = f"=SUM({col_letter}2:{col_letter}{last_data_row})"
                cell.number_format = _infer_col_format(col_values[col_idx]) or "#,##0.00"

    if pivot_result.applied_filters:
        note_row = last_data_row + (3 if (pivot_result.include_totals and len(pivot_result.rows) > 1) else 2)
        ws.cell(row=note_row, column=1, value="Applied Filters:").font = TOTAL_FONT
        ws.cell(row=note_row, column=2, value="; ".join(pivot_result.applied_filters)).font = BODY_FONT

    ws.freeze_panes = "A2"
    if pivot_result.rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_data_row}"
    auto_fit_columns(ws)

    chart_title: Optional[str] = None
    if chart is not None and pivot_result.rows:
        chart_title = add_chart_to_worksheet(
            ws,
            chart,
            columns,
            pivot_result.rows,
            header_row=1,
            first_data_row=2,
            last_data_row=last_data_row,
            exclude_columns=set(pivot_result.index_columns),
        )

    wb.save(out_path)
    wb.close()

    verified, formula_count, warnings = verify_exported_workbook(out_path, [target_sheet])
    return ExportResult(
        output_path=str(out_path),
        sheets_written=[target_sheet],
        formula_cells_count=formula_count,
        verified=verified,
        chart_added=chart_title is not None,
        chart_title=chart_title,
        warnings=warnings + pivot_result.warnings,
    )
