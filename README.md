# Excel Chat App

Chat with multi-tab, multi-table Excel files using Databricks Foundation Model API.

## Features

- **Multi-table detection**: Automatically detects separate table regions within each Excel sheet (separated by blank rows)
- **Multi-sheet support**: Parses all sheets in an Excel workbook
- **Chat interface**: Streamlit-based conversational UI to ask questions about your data
- **Databricks FMAPI**: Uses Databricks Model Serving for LLM inference
- **Upload or sample**: Upload your own Excel file or use the included sample data generator

## Sample Data

The sample data generator creates an Excel file with 4 sheets, 12 tables:

| Sheet | Tables |
|---|---|
| Sales | Monthly Revenue by Region, Top Products, Sales Rep Performance |
| HR | Department Headcount, Recent Hires, Training Budget |
| Inventory | Warehouse Stock Levels, Reorder Alerts, Shipment Log |
| Finance | P&L Summary, Expense Breakdown, Cash Flow Statement |

## Setup

```bash
pip install -r requirements.txt
```

## Generate Sample Data

```bash
python create_sample_data.py
```

## Run

```bash
# Set env vars (or enter in sidebar)
export DATABRICKS_HOST="https://your-workspace.databricks.net"
export DATABRICKS_TOKEN="your-token"

streamlit run app.py
```

## Configuration

| Setting | Description |
|---|---|
| Databricks Host | Your Databricks workspace URL |
| Databricks Token | PAT or OAuth token |
| Model Endpoint | Foundation Model API endpoint (default: `databricks-gpt-5-5`) |

## How It Works

1. **Parser** reads each Excel sheet and detects table regions by finding blank-row gaps
2. All table data is serialized into text and injected into the LLM system prompt
3. The LLM answers questions with full data context via Databricks FMAPI
4. Sidebar shows interactive data preview with expandable tables per sheet
