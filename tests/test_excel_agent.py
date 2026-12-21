from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pandas as pd
import pytest

from google.genai import types
from openpyxl.chart import BarChart, LineChart, PieChart

from agent_core import ExcelAgentSession
from exporter import default_export_path, export_formula_result, export_pivot_result, export_query_result
from formula_engine import resolve_formula_plan, validate_excel_formula
from ingestion import load_workbook_data
from pivot_engine import build_pivot_table
from query_engine import execute_query
from schemas import (
    AgentPlan,
    AggregationSpec,
    ChartSpec,
    CleaningSpec,
    FilterCondition,
    FormulaColumnSpec,
    PivotSpec,
    SortSpec,
    SummaryFormulaSpec,
)


PROJECT_DIR = Path(__file__).resolve().parent.parent
PRACTICE_XLSX = PROJECT_DIR / "practice.xlsx"


def _create_multi_sheet_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transactions"
    # Title banner on row 1, blank row 2, real header on row 3
    ws["A1"] = "Monthly Branch Transactions"
    ws.append([])
    ws.append(["Branch", "Category", "Amount", "Taxed"])
    ws.append(["Kathmandu", "Refund", "NPR 5,000", "=C4*0.13"])
    ws.append(["Pokhara", "Sales", "NPR 1,200", "=C5*0.13"])
    ws.append(["Kathmandu", "Sales", "NPR 8,000", "=C6*0.13"])
    ws.append(["Lalitpur", "Refund", "NPR 500", "=C7*0.13"])

    ws_empty = wb.create_sheet("Notes")
    ws_empty["A1"] = "Single Note"

    wb.save(path)
    wb.close()
    return path


def test_ingestion_practice_workbook() -> None:
    wb_data = load_workbook_data(PRACTICE_XLSX)
    assert wb_data.profile.sheet_names == ["Sales", "Expenses"]

    sales_prof = wb_data.profile.sheets["Sales"]
    assert not sales_prof.is_empty
    assert sales_prof.header_row == 1
    assert sales_prof.row_count == 3
    assert wb_data.row_maps["Sales"] == [2, 3, 5]
    assert [c.name for c in sales_prof.columns] == ["Product", "Amount"]
    assert sales_prof.columns[1].dtype == "integer"

    expenses_prof = wb_data.profile.sheets["Expenses"]
    assert expenses_prof.is_empty


def test_ingestion_header_detection_and_currency_parsing(tmp_path: Path) -> None:
    wb_path = _create_multi_sheet_workbook(tmp_path / "branch_data.xlsx")
    wb_data = load_workbook_data(wb_path)

    tx_prof = wb_data.profile.sheets["Transactions"]
    assert tx_prof.header_row == 3
    assert tx_prof.row_count == 4
    df = wb_data.get_df("Transactions")
    assert list(df["Amount"]) == [5000, 1200, 8000, 500]
    assert wb_data.column_letters["Transactions"]["Amount"] == "C"


def test_query_engine_filters_grouping_sorting_and_aggs(tmp_path: Path) -> None:
    wb_path = _create_multi_sheet_workbook(tmp_path / "branch_data.xlsx")
    wb_data = load_workbook_data(wb_path)

    # Group by Branch with Count + Sum + Avg, filtered by Amount >= 1000
    plan = AgentPlan(
        intent="QUERY",
        sheet_name="Transactions",
        filters=[FilterCondition(column="Amount", operator=">=", value=1000)],
        group_by=["Branch"],
        aggregations=[
            AggregationSpec(op="COUNT", alias="TxCount"),
            AggregationSpec(op="SUM", column="Amount", alias="TotalAmount"),
            AggregationSpec(op="AVG", column="Amount", alias="AvgAmount"),
        ],
        sort_by=[SortSpec(column="TotalAmount", descending=True)],
    )
    res = execute_query(wb_data, plan)
    assert res.row_count == 2
    assert res.rows[0] == {"Branch": "Kathmandu", "TxCount": 2, "TotalAmount": 13000, "AvgAmount": 6500.0}
    assert res.rows[1] == {"Branch": "Pokhara", "TxCount": 1, "TotalAmount": 1200, "AvgAmount": 1200.0}
    assert res.totals == {"TxCount": 3.0, "TotalAmount": 14200.0, "AvgAmount": 7700.0}


def test_query_engine_or_contains_and_letter_resolution() -> None:
    wb_data = load_workbook_data(PRACTICE_XLSX)
    plan = AgentPlan(
        intent="QUERY",
        sheet_name="Sales",
        filter_logic="OR",
        filters=[
            FilterCondition(column="Product", operator="contains", value="pen"),
            FilterCondition(column="column B", operator=">", value=200),
        ],
        sort_by=[SortSpec(column="B", descending=True)],
        limit=2,
    )
    res = execute_query(wb_data, plan)
    assert res.row_count == 2
    assert [r["Product"] for r in res.rows] == ["Notebook", "Pen"]


def test_query_engine_rejects_numeric_agg_on_text() -> None:
    wb_data = load_workbook_data(PRACTICE_XLSX)
    plan = AgentPlan(
        intent="QUERY",
        sheet_name="Sales",
        aggregations=[AggregationSpec(op="SUM", column="Product")],
    )
    with pytest.raises(ValueError, match="not numeric"):
        execute_query(wb_data, plan)


def test_formula_engine_resolution_chaining_and_validation() -> None:
    wb_data = load_workbook_data(PRACTICE_XLSX)
    plan = AgentPlan(
        intent="FORMULA",
        sheet_name="Sales",
        formula_columns=[
            FormulaColumnSpec(
                target_column_name="Tax",
                expression_template="={Amount}*0.13",
                number_format="#,##0.00",
            ),
            FormulaColumnSpec(
                target_column_name="GrandTotal",
                expression_template="={Amount}+{Tax}",
                number_format="#,##0.00",
            ),
        ],
        summary_formulas=[
            SummaryFormulaSpec(
                label="Total Sales",
                formula_template="=SUM({Amount_range})",
                number_format="#,##0.00",
            ),
            SummaryFormulaSpec(
                label="Pen Sales",
                formula_template='=SUMIF({Product_range}, "Pen", {Amount_range})',
                number_format="#,##0.00",
            ),
        ],
    )

    f_res = resolve_formula_plan(wb_data, plan)
    assert len(f_res.columns) == 2
    tax_col, total_col = f_res.columns
    assert tax_col.column_letter == "C"
    assert tax_col.row_formulas == {2: "=B2*0.13", 3: "=B3*0.13", 5: "=B5*0.13"}
    assert total_col.column_letter == "D"
    assert total_col.row_formulas == {2: "=B2+C2", 3: "=B3+C3", 5: "=B5+C5"}

    assert f_res.summaries[0].formula == "=SUM(B2:B5)"
    assert f_res.summaries[1].formula == '=SUMIF(A2:A5, "Pen", B2:B5)'


def test_formula_validator_rejects_bad_formulas() -> None:
    with pytest.raises(ValueError, match="start with '='"):
        validate_excel_formula("SUM(A1:A5)")
    with pytest.raises(ValueError, match="Unclosed parenthesis"):
        validate_excel_formula("=SUM(A1:A5")
    with pytest.raises(ValueError, match="disallowed Excel function"):
        validate_excel_formula('=WEBSERVICE("http://example.com")')
    with pytest.raises(ValueError, match="unknown worksheet"):
        validate_excel_formula("=SUM(MissingSheet!A1:A5)", valid_sheets={"Sales"})


def test_export_query_and_formula_workbooks(tmp_path: Path) -> None:
    wb_data = load_workbook_data(PRACTICE_XLSX)
    q_plan = AgentPlan(
        intent="QUERY",
        sheet_name="Sales",
        group_by=["Product"],
        aggregations=[AggregationSpec(op="SUM", column="Amount", alias="Total")],
    )
    q_res = execute_query(wb_data, q_plan)
    out_query = tmp_path / "query_export.xlsx"
    exp_q = export_query_result(q_res, out_query, source_path=PRACTICE_XLSX)
    assert exp_q.verified
    assert exp_q.formula_cells_count == 1  # =SUM(B2:B4)

    wb_check = openpyxl.load_workbook(out_query, data_only=False)
    ws = wb_check["Sales_Results"]
    assert ws.freeze_panes == "A2"
    assert ws["B5"].value == "=SUM(B2:B4)"
    wb_check.close()

    # Export formula augmentation on a copy of practice.xlsx
    f_plan = AgentPlan(
        intent="FORMULA",
        sheet_name="Sales",
        formula_columns=[
            FormulaColumnSpec(target_column_name="Tax", expression_template="={Amount}*0.13", number_format="#,##0.00")
        ],
        summary_formulas=[
            SummaryFormulaSpec(label="Total Amount", formula_template="=SUM({Amount_range})", number_format="#,##0.00")
        ],
    )
    f_res = resolve_formula_plan(wb_data, f_plan)
    out_formula = tmp_path / "practice_with_formulas.xlsx"
    exp_f = export_formula_result(PRACTICE_XLSX, f_res, out_formula, wb_data)
    assert exp_f.verified
    assert exp_f.formula_cells_count == 4  # 3 row formulas + 1 summary formula

    wb_f = openpyxl.load_workbook(out_formula, data_only=False)
    assert "Expenses" in wb_f.sheetnames
    ws_sales = wb_f["Sales"]
    assert ws_sales["C1"].value == "Tax"
    assert ws_sales["C2"].value == "=B2*0.13"
    assert ws_sales["C4"].value is None  # blank row 4 untouched
    assert ws_sales["C5"].value == "=B5*0.13"
    assert ws_sales["B7"].value == "=SUM(B2:B5)"
    wb_f.close()

    # Source workbook overwrite guard
    with pytest.raises(ValueError, match="matches the source workbook"):
        export_query_result(q_res, PRACTICE_XLSX, source_path=PRACTICE_XLSX)


def test_agent_session_end_to_end_with_mocked_gemini(tmp_path: Path) -> None:
    src = tmp_path / "practice_copy.xlsx"
    src.write_bytes(PRACTICE_XLSX.read_bytes())

    mock_plan = AgentPlan(
        intent="QUERY",
        sheet_name="Sales",
        filters=[FilterCondition(column="Amount", operator=">=", value=100)],
        aggregations=[
            AggregationSpec(op="COUNT", alias="Count"),
            AggregationSpec(op="SUM", column="Amount", alias="Total"),
        ],
    )

    class _FakeModels:
        def generate_content(self, **kwargs):
            return SimpleNamespace(text=mock_plan.model_dump_json())

    fake_client = SimpleNamespace(models=_FakeModels())
    session = ExcelAgentSession(src, client=fake_client)
    output = session.handle_question("How many sales >= 100 and total amount?")

    assert output.query_result is not None
    assert output.query_result.rows == [{"Count": 2, "Total": 350}]

    exp_res = session.export_latest()
    assert Path(exp_res.output_path) == default_export_path(src)
    assert exp_res.verified
    # Verify pandas reads the exported sheet cleanly
    exported_df = pd.read_excel(exp_res.output_path, engine="openpyxl")
    assert list(exported_df.columns) == ["Count", "Total"]
    assert exported_df.iloc[0].to_dict() == {"Count": 2, "Total": 350}


def test_agent_session_cleans_and_preserves_original_workbook(tmp_path: Path) -> None:
    source_path = tmp_path / "staff.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Staff"
    ws["A1"] = "Staff register"
    ws.append([])
    ws.append(["Name", None, "Department"])
    ws.append(["  Alice  ", None, "Sales"])
    ws.append([])
    ws.append(["Alice", None, "Sales"])
    ws.append(["Bob   Smith", None, "HR"])
    wb.save(source_path)
    wb.close()

    session = ExcelAgentSession(source_path)
    output = session.execute_plan(
        AgentPlan(
            intent="CLEAN",
            sheet_name="Staff",
            cleaning=CleaningSpec(
                operations=[
                    "TRIM_WHITESPACE",
                    "COLLAPSE_WHITESPACE",
                    "REMOVE_EMPTY_ROWS",
                    "REMOVE_DUPLICATES",
                    "REMOVE_EMPTY_COLUMNS",
                ]
            ),
        )
    )

    result = output.cleaning_result
    assert result is not None
    assert result.rows_removed == 1
    assert result.columns_removed == 1
    assert result.duplicates_removed == 1
    assert result.cells_trimmed == 2

    cleaned = openpyxl.load_workbook(result.output_path, data_only=False)
    cleaned_ws = cleaned["Staff"]
    assert [cleaned_ws.cell(row=3, column=col).value for col in (1, 2)] == ["Name", "Department"]
    assert [cleaned_ws.cell(row=4, column=col).value for col in (1, 2)] == ["Alice", "Sales"]
    assert [cleaned_ws.cell(row=5, column=1).value, cleaned_ws.cell(row=5, column=2).value] == [
        "Bob Smith",
        "HR",
    ]
    cleaned.close()

    original = openpyxl.load_workbook(source_path, data_only=False)
    assert original["Staff"]["A4"].value == "  Alice  "
    original.close()


def _create_sales_order_register(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales_Data"
    ws["A1"] = "Excel Full Course Practice Workbook — Sales & Order Register"
    ws["H1"] = "VAT Rate:"
    ws["I1"] = 0.13
    ws["A2"] = "Use this raw sheet to practice Chapters 3-17 live on camera."
    ws["H2"] = "Bulk Discount (>15 units):"
    ws["I2"] = 0.05
    ws.append([])
    headers = [
        "Order_ID",
        "Order_Date",
        "Delivery_Date",
        "Customer_Name",
        "Region",
        "Product",
        "Units",
        "Unit_Price",
        "Gross_Amount",
        "VAT_Amount",
        "Net_Total",
    ]
    ws.append(headers)
    header_fill = openpyxl.styles.PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    for col_idx in range(1, len(headers) + 1):
        ws.cell(row=4, column=col_idx).fill = header_fill

    ws.append(["NP-EAST-101", "2026-01-05", "2026-01-07", "  rAm   bAhAdUr ", "East", "Notebook", 10, 120.0, None, None, None])
    ws.append(["NP-WEST-102", "2026-01-06", "2026-01-10", "sita   sharma", "West", "Pen", 25, 25.0, None, None, None])

    pm = wb.create_sheet("Product_Master")
    pm["A1"] = "Product Master Price List"
    pm["A2"] = "Note: Product_Code is in Col A and Product is in Col B to demonstrate INDEX/MATCH & XLOOKUP."
    pm.append([])
    pm.append(["Product_Code", "Product", "Category", "Unit_Price_NPR", "Reorder_Level", "Valid_Regions"])
    pm.append(["PRD-01", "Notebook", "Paper Goods", 120.0, 15, "East"])
    pm.append(["PRD-02", "Pen", "Writing Tools", 25.0, 30, "West"])

    wb.save(path)
    wb.close()
    return path


def test_sales_register_header_detection_cross_sheet_and_chained_formulas(tmp_path: Path) -> None:
    wb_path = _create_sales_order_register(tmp_path / "course_workbook.xlsx")
    wb_data = load_workbook_data(wb_path)

    sales_prof = wb_data.profile.sheets["Sales_Data"]
    assert sales_prof.header_row == 4
    assert sales_prof.first_data_row == 5
    assert sales_prof.last_data_row == 6
    assert any("I1=0.13" in note for note in sales_prof.notes)
    assert wb_data.column_letters["Sales_Data"]["Units"] == "G"
    assert wb_data.column_letters["Sales_Data"]["Gross_Amount"] == "I"

    pm_prof = wb_data.profile.sheets["Product_Master"]
    assert pm_prof.header_row == 4
    assert wb_data.column_letters["Product_Master"]["Unit_Price_NPR"] == "D"

    session = ExcelAgentSession(wb_path)

    # Turn 1: Populate existing blank columns I, J, K using $I$1 and chained formulas
    plan_1 = AgentPlan(
        intent="FORMULA",
        sheet_name="Sales_Data",
        formula_columns=[
            FormulaColumnSpec(target_column_name="Gross_Amount", expression_template="={Units}*{Unit_Price}", number_format="#,##0.00"),
            FormulaColumnSpec(target_column_name="VAT_Amount", expression_template="={Gross_Amount}*{$I$1}", number_format="#,##0.00"),
            FormulaColumnSpec(target_column_name="Net_Total", expression_template="={Gross_Amount}+{VAT_Amount}", number_format="#,##0.00"),
        ],
    )
    out_1 = session.execute_plan(plan_1)
    assert out_1.export_result is not None
    assert out_1.export_result.verified

    # Turn 2: Cross-sheet lookup using both '.' and '!' styles in formula templates
    plan_2 = AgentPlan(
        intent="FORMULA",
        sheet_name="Sales_Data",
        formula_columns=[
            FormulaColumnSpec(
                target_column_name="Lookup_Price",
                expression_template="=INDEX({Product_Master.Unit_Price_NPR_range}, MATCH({Product}, {Product_Master!Product_range}, 0))",
                number_format="#,##0.00",
            ),
            FormulaColumnSpec(
                target_column_name="Lookup_VLOOKUP",
                expression_template="=VLOOKUP({Product}, {Product_Master!Column_B:Column_D}, 3, FALSE)",
                number_format="#,##0.00",
            ),
        ],
    )
    out_2 = session.execute_plan(plan_2)
    assert out_2.export_result is not None
    assert out_2.export_result.verified

    # Verify both Turn 1 and Turn 2 formulas exist together in the output file, and original I4 fill was preserved
    wb_out = openpyxl.load_workbook(out_2.export_result.output_path, data_only=False)
    ws = wb_out["Sales_Data"]
    assert ws["I4"].fill.start_color.rgb.endswith("1E3A5F")
    assert ws["I5"].value == "=G5*H5"
    assert ws["J5"].value == "=I5*$I$1"
    assert ws["K5"].value == "=I5+J5"
    assert ws["L5"].value == "=INDEX(Product_Master!$D$5:$D$6, MATCH(F5, Product_Master!$B$5:$B$6, 0))"
    assert ws["M5"].value == "=VLOOKUP(F5, Product_Master!$B$5:$D$6, 3, FALSE)"
    wb_out.close()

    # Verify XLOOKUP, leading '@', and extra whitespace normalize cleanly to INDEX/MATCH
    assert (
        validate_excel_formula(
            "=@XLOOKUP(  F5 ,  Product_Master!$B$5:$B$9 ,   Product_Master!$D$5:$D$9  )",
            valid_sheets={"Sales_Data", "Product_Master"},
        )
        == "=INDEX(Product_Master!$D$5:$D$9, MATCH(F5, Product_Master!$B$5:$B$9, 0))"
    )
    assert (
        validate_excel_formula(
            "=XLOOKUP(F5, Product_Master!$B$5:$B$9, Product_Master!$D$5:$D$9, 0)",
            valid_sheets={"Sales_Data", "Product_Master"},
        )
        == "=IFERROR(INDEX(Product_Master!$D$5:$D$9, MATCH(F5, Product_Master!$B$5:$B$9, 0)), 0)"
    )
    assert validate_excel_formula("=IFS(A1>10, \"High\", TRUE, \"Low\")") == '=_xlfn.IFS(A1>10, "High", TRUE, "Low")'

    # Original file remains unmodified
    wb_orig = openpyxl.load_workbook(wb_path, data_only=False)
    assert wb_orig["Sales_Data"]["I5"].value is None
    wb_orig.close()


def test_pivot_creation_2d_and_charts(tmp_path: Path) -> None:
    wb_path = _create_sales_order_register(tmp_path / "pivot_test.xlsx")
    # Add two more rows so Region repeats and 2D matrix has multiple cells
    wb_edit = openpyxl.load_workbook(wb_path)
    ws_s = wb_edit["Sales_Data"]
    ws_s.append(["NP-EAST-103", "2026-01-07", "2026-01-09", "Hari", "East", "Pen", 5, 25.0, None, None, None])
    ws_s.append(["NP-WEST-104", "2026-01-08", "2026-01-10", "Gita", "West", "Notebook", 4, 120.0, None, None, None])
    wb_edit.save(wb_path)
    wb_edit.close()

    # Ensure updated AgentPlan schema stays compatible with google-genai config
    cfg = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_json_schema=AgentPlan.model_json_schema(),
    )
    assert cfg.response_json_schema is not None

    wb_data = load_workbook_data(wb_path)

    # 1. 2D Pivot (Region x Product summing Units) with BarChart
    pivot_spec = PivotSpec(
        index=["Region"],
        columns=["Product"],
        values=["Units"],
        aggfunc="SUM",
        target_sheet_name="Pivot_Region_Product",
    )
    p_res = build_pivot_table(wb_data, pivot_spec, default_sheet="Sales_Data")
    assert p_res.columns == ["Region", "Notebook", "Pen", "Total"]
    assert p_res.row_count == 2
    assert p_res.rows[0] == {"Region": "East", "Notebook": 10, "Pen": 5, "Total": 15}
    assert p_res.rows[1] == {"Region": "West", "Notebook": 4, "Pen": 25, "Total": 29}
    assert p_res.formula_rows[0]["Notebook"] == "=SUMIFS(Sales_Data!$G$5:$G$8, Sales_Data!$E$5:$E$8, A2, Sales_Data!$F$5:$F$8, B$1)"
    assert p_res.formula_rows[0]["Total"] == "=SUM(B2:C2)"

    out_pivot = tmp_path / "pivot_with_chart.xlsx"
    exp_piv = export_pivot_result(
        p_res,
        out_pivot,
        chart=ChartSpec(chart_type="column", title="Units by Region and Product"),
        source_path=wb_path,
        preserve_source_sheets=True,
    )
    assert exp_piv.verified
    assert exp_piv.chart_added
    assert exp_piv.chart_title == "Units by Region and Product"

    wb_check = openpyxl.load_workbook(out_pivot, data_only=False)
    assert "Sales_Data" in wb_check.sheetnames
    ws_piv = wb_check["Pivot_Region_Product"]
    assert ws_piv["B2"].value == "=SUMIFS(Sales_Data!$G$5:$G$8, Sales_Data!$E$5:$E$8, A2, Sales_Data!$F$5:$F$8, B$1)"
    assert ws_piv["D2"].value == "=SUM(B2:C2)"
    assert ws_piv["D4"].value == "=SUM(D2:D3)"
    assert len(ws_piv._charts) == 1
    assert isinstance(ws_piv._charts[0], BarChart)
    assert ws_piv._charts[0].type == "col"
    wb_check.close()

    # 2. Standalone CHART intent on repeated category -> auto-summarizes + attaches PieChart
    session = ExcelAgentSession(wb_path)
    out_chart = session.execute_plan(
        AgentPlan(
            intent="CHART",
            sheet_name="Sales_Data",
            chart=ChartSpec(chart_type="pie", category_column="Region", value_columns=["Units"]),
        )
    )
    assert out_chart.export_result is not None
    assert out_chart.export_result.verified
    assert out_chart.export_result.chart_added

    wb_c = openpyxl.load_workbook(out_chart.export_result.output_path, data_only=False)
    ws_c = wb_c["Chart_Sales_Data"]
    assert len(ws_c._charts) == 1
    assert isinstance(ws_c._charts[0], PieChart)
    wb_c.close()

    # 3. Follow-up QUERY + LineChart in the same session
    out_line = session.execute_plan(
        AgentPlan(
            intent="QUERY",
            sheet_name="Sales_Data",
            group_by=["Product"],
            aggregations=[AggregationSpec(op="SUM", column="Units", alias="Total_Units")],
            export_sheet_name="Product_Trend",
            chart=ChartSpec(chart_type="line", title="Units Trend"),
        )
    )
    assert out_line.export_result is not None
    assert out_line.export_result.chart_added
    wb_l = openpyxl.load_workbook(out_line.export_result.output_path, data_only=False)
    ws_l = wb_l["Product_Trend"]
    assert len(ws_l._charts) == 1
    assert isinstance(ws_l._charts[0], LineChart)
    wb_l.close()
