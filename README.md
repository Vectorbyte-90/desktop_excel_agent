[README.md](https://github.com/user-attachments/files/36449360/README.md)
# Desktop Excel Agent

A stateful, natural-language Excel assistant powered by Google Gemini (`google-genai`) and deterministic `pandas` / `openpyxl` execution. It translates plain-English requests into structured `AgentPlan` JSON, runs queries, generates Excel formulas, builds pivot tables and charts, and exports verified `.xlsx` workbooks.

## Features

- **Natural-Language Queries**: Filter, group, aggregate (`COUNT`, `SUM`, `AVG`, `MIN`, `MAX`, `MEDIAN`, `DISTINCT_COUNT`), sort, and limit rows.
- **Excel Formula Generation**: Add calculated columns, fill blank columns, create cross-sheet lookups (`INDEX`/`MATCH`, `VLOOKUP`), and add summary KPI formulas.
- **Prompt-Driven Data Cleaning**: Remove empty rows and columns or duplicates, trim/collapse whitespace, and normalize text case; cleaned workbooks are saved as downloadable copies.
- **Pivot Tables & Charts**: Build cross-tabulations and column, bar, line, or pie charts exported directly into `.xlsx` sheets.
- **Streamlit Testing & Review UI (`app.py`)**:
  - Upload any `.xlsx` workbook (or test with the included `practice.xlsx`).
  - Request cleaning operations in natural language from the chat interface.
  - Switch active worksheets, override header rows, and inspect detected schemas.
  - View the generated `AgentPlan` JSON and execution timing on every turn.
  - Built-in **Tester Review & Feedback** form (👍/👎 + notes) saved to `review_logs.jsonl` with a **Review Logs** dashboard and JSONL/CSV export.
- **Interactive CLI (`excel_agent.py`)**: Terminal-based session for quick local usage.

## Project Structure

- `agent_core.py` — `ExcelAgentSession` orchestrating Gemini planning and deterministic execution
- `app.py` — Streamlit web UI for testing, plan inspection, and collecting tester reviews
- `excel_agent.py` — Interactive CLI entrypoint
- `ingestion.py` — Workbook loading, header detection, and schema profiling
- `cleaning_engine.py` — Safe, deterministic worksheet cleaning on a workbook copy
- `query_engine.py` — Deterministic `pandas` query execution
- `formula_engine.py` — Excel formula resolution and validation
- `pivot_engine.py` — Pivot table builder
- `exporter.py` — `.xlsx` export with formulas, totals, and charts
- `schemas.py` — Pydantic models (`AgentPlan`, `QueryResult`, `PivotResult`, `FormulaPlanResult`, `ExportResult`)
- `review_store.py` — Tester review logging (`review_logs.jsonl`) and CSV export
- `tests/` — Pytest suite (`test_excel_agent.py`, `test_review_store.py`)

## Setup

1. **Create and activate a virtual environment** (if not already set up):
   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

2. **Install dependencies**:
   ```powershell
   pip install -r requirements.txt
   ```

3. **Configure the Gemini API key** (required for the Streamlit app; users do not enter their own key in the UI):
   ```powershell
   $env:GEMINI_API_KEY = "your-gemini-api-key"
   ```
   For Streamlit Community Cloud, add `GEMINI_API_KEY` under **App settings → Secrets**.

## Usage

### 1. Streamlit Web UI (Testing & Sharing)

Run locally:
```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py
```

- **Local testing**: Open the `Local URL` (e.g. `http://localhost:8501`).
- **Share on your local network**: Share the `Network URL` printed by Streamlit.
- **Share publicly (Streamlit Community Cloud)**:
  1. Push this repository to GitHub.
  2. Deploy on [share.streamlit.io](https://share.streamlit.io) with `app.py` as the main file.
  3. Add `GEMINI_API_KEY = "your-key"` under **App settings → Secrets**; testers use this configured key.

### 2. Interactive CLI

```powershell
.\.venv\Scripts\python.exe excel_agent.py
```

CLI commands: `inspect`, `sheet <name>`, `header <row>`, `export [path]`, `help`, `exit`.

## Running Tests

```powershell
.\.venv\Scripts\python.exe -m pytest
```
