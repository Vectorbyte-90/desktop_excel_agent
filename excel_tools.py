from math import isfinite
from operator import eq, ge, gt, le, lt, ne

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter

def count_records(file_path, sheet_name, first_data_row=2, record_column="A"):
    column = record_column.strip().strip('"').upper()
    column_number = column_index_from_string(column)
    workbook = load_workbook(file_path, read_only=True, data_only=True)

    try:
        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(
            min_row=first_data_row,
            min_col=column_number,
            max_col=column_number,
            values_only=True,
        )

        count = 0
        for (value,) in rows:
            if value is None or (isinstance(value, str) and not value.strip()):
                continue
            count += 1

        return count
    finally:
        workbook.close()

def total_amount(file_path, sheet_name, amount_column="B", first_data_row=2):
    column = amount_column.strip().strip('"').upper()
    column_number = column_index_from_string(column)
    workbook = load_workbook(file_path, read_only=True, data_only=True)

    try:
        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(
            min_row=first_data_row,
            min_col=column_number,
            max_col=column_number,
            values_only=True,
        )

        total = 0
        for row_number, (amount,) in enumerate(rows, start=first_data_row):
            if amount is None:
                continue

            if type(amount) not in (int, float):
                cell = f"{sheet_name}!{column}{row_number}"
                raise ValueError(f"{cell} must contain a number.")

            total += amount

        return total
    finally:
        workbook.close()


COMPARISONS = {"=": eq, "!=": ne, ">": gt, ">=": ge, "<": lt, "<=": le}


def find_group_column(sheet, first_data_row, group_by):
    if group_by.casefold().startswith("column "):
        letter = group_by[7:].strip().upper()
        column = column_index_from_string(letter)
        if sheet.max_column is not None and column > sheet.max_column:
            raise ValueError(f"Column {letter} is outside the worksheet.")
        return column

    if first_data_row == 1:
        raise ValueError("Use a column letter, such as 'group by column C'.")

    headers = next(
        sheet.iter_rows(
            min_row=first_data_row - 1,
            max_row=first_data_row - 1,
            values_only=True,
        ),
        (),
    )
    matches = [
        column
        for column, header in enumerate(headers, start=1)
        if isinstance(header, str) and header.strip().casefold() == group_by.casefold()
    ]
    if len(matches) == 1:
        return matches[0]
    if matches:
        raise ValueError(f"More than one column is named '{group_by}'. Use a column letter.")

    available = ", ".join(
        f"{get_column_letter(column)}: {header.strip()}"
        for column, header in enumerate(headers, start=1)
        if isinstance(header, str) and header.strip()
    )
    raise ValueError(
        f"Header '{group_by}' was not found. Use the exact header or say "
        f"'group by column C'. Headers: {available or '(none found)'}"
    )


def summarize_records(
    file_path,
    sheet_name,
    first_data_row,
    record_column,
    amount_column,
    *,
    group_by=None,
    comparison=None,
    threshold=None,
):
    """Count and sum valid records, optionally filtering and grouping."""
    if comparison is not None and (
        comparison not in COMPARISONS
        or type(threshold) not in (int, float)
        or not isfinite(threshold)
    ):
        raise ValueError("Give a valid amount comparison, such as 'above 5000'.")

    record_index = column_index_from_string(record_column.strip().strip('"').upper())
    amount_letter = amount_column.strip().strip('"').upper()
    amount_index = column_index_from_string(amount_letter)
    workbook = load_workbook(file_path, read_only=True, data_only=True)

    try:
        sheet = workbook[sheet_name]
        group_index = find_group_column(sheet, first_data_row, group_by) if group_by else None
        last_column = max(record_index, amount_index, group_index or 1)
        if sheet.max_column is not None and last_column > sheet.max_column:
            raise ValueError("A selected column is outside the worksheet.")

        results = {} if group_index is not None else {None: (0, 0)}
        rows = sheet.iter_rows(
            min_row=first_data_row, max_col=last_column, values_only=True
        )
        for row_number, row in enumerate(rows, start=first_data_row):
            record = row[record_index - 1]
            if record is None or (isinstance(record, str) and not record.strip()):
                continue

            amount = row[amount_index - 1]
            if amount is not None and type(amount) not in (int, float):
                raise ValueError(f"{sheet_name}!{amount_letter}{row_number} must contain a number.")

            if comparison is not None and (
                amount is None or not COMPARISONS[comparison](amount, threshold)
            ):
                continue

            group = None
            if group_index is not None:
                value = row[group_index - 1]
                group = str(value).strip() if value is not None else ""
                group = group or "(blank)"

            count, total = results.get(group, (0, 0))
            results[group] = count + 1, total + (amount if amount is not None else 0)

        return results
    finally:
        workbook.close()


if __name__ == "__main__":
    print("Number of records:", count_records("practice.xlsx", "Sales"))
    print("Total amount:", total_amount("practice.xlsx", "Sales"))