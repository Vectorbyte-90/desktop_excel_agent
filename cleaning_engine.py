from __future__ import annotations

import re
import shutil
from pathlib import Path

from openpyxl import load_workbook

from ingestion import WorkbookData
from query_engine import resolve_column_name, resolve_sheet_name
from schemas import CleaningResult, CleaningSpec


def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def clean_workbook(
    workbook_data: WorkbookData,
    spec: CleaningSpec,
    source_path: str | Path,
    output_path: str | Path,
    *,
    default_sheet: str | None = None,
    requested_sheet: str | None = None,
) -> CleaningResult:
    """Apply validated, deterministic cleaning operations to a copy of the workbook."""
    if not spec.operations:
        raise ValueError("Choose at least one data-cleaning operation.")
    if "NORMALIZE_CASE" in spec.operations and spec.case_mode is None:
        raise ValueError("Case normalization requires a lower, upper, or title mode.")

    sheet_name = resolve_sheet_name(workbook_data, requested_sheet, default_sheet)
    sheet_profile = workbook_data.profile.sheets[sheet_name]
    header_row = sheet_profile.header_row
    last_data_row = sheet_profile.last_data_row
    max_column = sheet_profile.column_count
    if header_row is None or last_data_row is None or max_column == 0:
        raise ValueError(f"Worksheet '{sheet_name}' has no table to clean.")

    df = workbook_data.get_df(sheet_name)
    column_indices = {
        column: int(df.columns.get_loc(resolve_column_name(workbook_data, sheet_name, column))) + 1
        for column in spec.columns
    }
    deduplicate_indices = [
        int(df.columns.get_loc(resolve_column_name(workbook_data, sheet_name, column))) + 1
        for column in spec.deduplicate_by
    ]

    source = Path(source_path)
    output = Path(output_path)
    if output.resolve() == source.resolve():
        raise ValueError("Cleaned workbook output must not overwrite the source workbook.")
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)

    rows_removed = 0
    columns_removed = 0
    duplicates_removed = 0
    trimmed_cells: set[tuple[int, int]] = set()
    normalized_cells: set[tuple[int, int]] = set()

    try:
        workbook = load_workbook(output)
        try:
            worksheet = workbook[sheet_name]
            transform_columns = set(column_indices.values()) if spec.columns else set(range(1, max_column + 1))

            if "TRIM_WHITESPACE" in spec.operations or "COLLAPSE_WHITESPACE" in spec.operations:
                for row_index in range(header_row + 1, last_data_row + 1):
                    for column_index in transform_columns:
                        cell = worksheet.cell(row=row_index, column=column_index)
                        if not isinstance(cell.value, str) or cell.value.startswith("="):
                            continue
                        original = cell.value
                        cleaned = original
                        if "TRIM_WHITESPACE" in spec.operations:
                            cleaned = cleaned.strip()
                        if "COLLAPSE_WHITESPACE" in spec.operations:
                            cleaned = re.sub(r"\s+", " ", cleaned).strip()
                        if cleaned != original:
                            cell.value = cleaned
                            trimmed_cells.add((row_index, column_index))

            if "NORMALIZE_CASE" in spec.operations:
                case_mode = spec.case_mode
                if case_mode is None:
                    raise ValueError("Case normalization requires a lower, upper, or title mode.")
                for row_index in range(header_row + 1, last_data_row + 1):
                    for column_index in transform_columns:
                        cell = worksheet.cell(row=row_index, column=column_index)
                        if isinstance(cell.value, str) and not cell.value.startswith("="):
                            normalized = getattr(cell.value, case_mode)()
                            if normalized != cell.value:
                                cell.value = normalized
                                normalized_cells.add((row_index, column_index))

            if "REMOVE_EMPTY_ROWS" in spec.operations:
                empty_rows = [
                    row_index
                    for row_index in range(header_row + 1, last_data_row + 1)
                    if all(
                        _is_blank(worksheet.cell(row=row_index, column=column_index).value)
                        for column_index in range(1, max_column + 1)
                    )
                ]
                for row_index in reversed(empty_rows):
                    worksheet.delete_rows(row_index)
                rows_removed += len(empty_rows)

            if "REMOVE_DUPLICATES" in spec.operations:
                key_columns = deduplicate_indices or list(range(1, max_column + 1))
                seen: set[tuple[object, ...]] = set()
                duplicate_rows: list[int] = []
                for row_index in range(header_row + 1, last_data_row + 1 - rows_removed):
                    values = tuple(
                        worksheet.cell(row=row_index, column=column_index).value
                        for column_index in key_columns
                    )
                    if all(_is_blank(value) for value in values):
                        continue
                    if values in seen:
                        duplicate_rows.append(row_index)
                    else:
                        seen.add(values)
                for row_index in reversed(duplicate_rows):
                    worksheet.delete_rows(row_index)
                duplicates_removed = len(duplicate_rows)

            if "REMOVE_EMPTY_COLUMNS" in spec.operations:
                target_columns = sorted(column_indices.values()) if spec.columns else list(range(1, max_column + 1))
                empty_columns = [
                    column_index
                    for column_index in target_columns
                    if all(
                        _is_blank(worksheet.cell(row=row_index, column=column_index).value)
                        for row_index in range(header_row, last_data_row + 1 - rows_removed - duplicates_removed)
                    )
                ]
                for column_index in reversed(empty_columns):
                    worksheet.delete_cols(column_index)
                columns_removed = len(empty_columns)

            workbook.save(output)
        finally:
            workbook.close()
    except Exception:
        output.unlink(missing_ok=True)
        raise

    return CleaningResult(
        output_path=str(output),
        sheet_name=sheet_name,
        operations_applied=spec.operations,
        rows_removed=rows_removed,
        columns_removed=columns_removed,
        duplicates_removed=duplicates_removed,
        cells_trimmed=len(trimmed_cells),
        cells_normalized=len(normalized_cells),
    )
