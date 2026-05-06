"""Excel Chat App — Chat with multi-tab, multi-table Excel files using Databricks FMAPI."""
import os
import json
import streamlit as st
import pandas as pd
import openpyxl
from databricks.sdk import WorkspaceClient
from databricks.sdk.service.serving import ChatMessage, ChatMessageRole


# ── Excel Parser ────────────────────────────────────────────────────

def detect_tables_in_sheet(ws) -> list[dict]:
    """Detect separate table regions in a worksheet separated by blank rows.

    Returns a list of dicts: {title, headers, dataframe}
    """
    all_rows = []
    for row in ws.iter_rows(values_only=True):
        all_rows.append(row)

    if not all_rows:
        return []

    max_cols = max(len(r) for r in all_rows)
    # Pad rows to same length
    all_rows = [tuple(list(r) + [None] * (max_cols - len(r))) for r in all_rows]

    # Find blank rows (all cells None or empty string)
    def is_blank(row):
        return all(c is None or (isinstance(c, str) and c.strip() == "") for c in row)

    # Split into chunks by blank rows
    chunks = []
    current_chunk = []
    current_start = 0
    for i, row in enumerate(all_rows):
        if is_blank(row):
            if current_chunk:
                chunks.append((current_start, current_chunk))
                current_chunk = []
        else:
            if not current_chunk:
                current_start = i
            current_chunk.append(row)
    if current_chunk:
        chunks.append((current_start, current_chunk))

    tables = []
    for start_idx, chunk in chunks:
        if len(chunk) < 2:
            # Could be a title-only row; skip standalone rows
            continue

        # Heuristic: if first row has only 1 non-None value, it's a title
        title = None
        data_rows = chunk
        first_non_none = [c for c in chunk[0] if c is not None and str(c).strip()]
        if len(first_non_none) == 1 and len(chunk) >= 3:
            title = str(first_non_none[0])
            data_rows = chunk[1:]

        # First row of data_rows is headers
        headers = [str(h) if h is not None else f"Col_{i}" for i, h in enumerate(data_rows[0])]
        # Trim trailing None columns
        last_real = max(i for i, h in enumerate(headers) if not h.startswith("Col_")) if any(
            not h.startswith("Col_") for h in headers) else len(headers) - 1
        headers = headers[: last_real + 1]

        rows = []
        for r in data_rows[1:]:
            rows.append(list(r[: last_real + 1]))

        df = pd.DataFrame(rows, columns=headers)
        tables.append({"title": title or f"Table", "headers": headers, "df": df})

    return tables


def parse_excel(file_path: str) -> dict[str, list[dict]]:
    """Parse an Excel file, returning {sheet_name: [table_info, ...]}."""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    result = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        tables = detect_tables_in_sheet(ws)
        result[sheet_name] = tables
    return result


def build_data_summary(parsed: dict[str, list[dict]]) -> str:
    """Build a text summary of all parsed tables for the LLM context."""
    lines = []
    for sheet, tables in parsed.items():
        lines.append(f"\n{'='*60}")
        lines.append(f"SHEET: {sheet}")
        lines.append(f"{'='*60}")
        for i, t in enumerate(tables, 1):
            lines.append(f"\n--- Table {i}: {t['title']} ---")
            lines.append(f"Columns: {', '.join(t['headers'])}")
            lines.append(f"Rows: {len(t['df'])}")
            lines.append(t["df"].to_string(index=False))
    return "\n".join(lines)


# ── Databricks FMAPI Chat ──────────────────────────────────────────

def get_llm_response(client: WorkspaceClient, model: str, system_prompt: str,
                     messages: list[dict]) -> str:
    """Call Databricks Foundation Model API."""
    chat_messages = [ChatMessage(role=ChatMessageRole.SYSTEM, content=system_prompt)]
    for m in messages:
        role = ChatMessageRole.USER if m["role"] == "user" else ChatMessageRole.ASSISTANT
        chat_messages.append(ChatMessage(role=role, content=m["content"]))

    response = client.serving_endpoints.query(
        name=model,
        messages=chat_messages,
        max_tokens=2048,
    )
    return response.choices[0].message.content


# ── Streamlit App ───────────────────────────────────────────────────

st.set_page_config(page_title="Excel Chat", page_icon="📊", layout="wide")
st.title("📊 Chat with your Excel Data")

# Sidebar — config & file upload
with st.sidebar:
    st.header("Configuration")
    databricks_host = st.text_input("Databricks Host", value=os.getenv("DATABRICKS_HOST", ""),
                                    help="e.g. https://adb-xxx.azuredatabricks.net")
    databricks_token = st.text_input("Databricks Token", type="password",
                                     value=os.getenv("DATABRICKS_TOKEN", ""))
    model_name = st.text_input("Model Endpoint", value="databricks-gpt-5-5")

    st.divider()
    st.header("Upload Excel")
    uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx", "xls"])
    use_sample = st.checkbox("Use sample data", value=True)

# Parse data
if "parsed_data" not in st.session_state:
    st.session_state.parsed_data = None
    st.session_state.data_summary = None

if uploaded_file is not None:
    # Save uploaded file temporarily
    tmp_path = "/tmp/uploaded_excel.xlsx"
    with open(tmp_path, "wb") as f:
        f.write(uploaded_file.getvalue())
    parsed = parse_excel(tmp_path)
    st.session_state.parsed_data = parsed
    st.session_state.data_summary = build_data_summary(parsed)
elif use_sample:
    sample_path = os.path.join(os.path.dirname(__file__), "sample_data.xlsx")
    if os.path.exists(sample_path):
        parsed = parse_excel(sample_path)
        st.session_state.parsed_data = parsed
        st.session_state.data_summary = build_data_summary(parsed)

# Show data preview
if st.session_state.parsed_data:
    with st.sidebar:
        st.divider()
        st.header("Data Preview")
        for sheet, tables in st.session_state.parsed_data.items():
            with st.expander(f"📄 {sheet} ({len(tables)} tables)"):
                for t in tables:
                    st.caption(t["title"])
                    st.dataframe(t["df"], use_container_width=True, height=150)

# Chat interface
if "messages" not in st.session_state:
    st.session_state.messages = []

# Display chat history
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# System prompt
SYSTEM_PROMPT = """You are a data analyst assistant. You help users understand and analyze data from Excel spreadsheets.

You have access to the following Excel data:

{data}

Instructions:
- Answer questions about the data accurately using the actual values provided.
- When doing calculations, show your work briefly.
- If asked to compare, summarize, or find trends, reference specific numbers.
- Format responses with markdown tables when showing data comparisons.
- If the question cannot be answered from the available data, say so clearly.
- Be concise and direct."""

# Chat input
if prompt := st.chat_input("Ask a question about your Excel data..."):
    if not st.session_state.data_summary:
        st.error("Please upload an Excel file or enable sample data first.")
    elif not databricks_host or not databricks_token:
        st.error("Please configure Databricks Host and Token in the sidebar.")
    else:
        # Add user message
        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)

        # Get LLM response
        with st.chat_message("assistant"):
            with st.spinner("Analyzing..."):
                try:
                    client = WorkspaceClient(
                        host=databricks_host,
                        token=databricks_token,
                    )
                    system = SYSTEM_PROMPT.format(data=st.session_state.data_summary)
                    response = get_llm_response(
                        client, model_name, system, st.session_state.messages
                    )
                    st.markdown(response)
                    st.session_state.messages.append({"role": "assistant", "content": response})
                except Exception as e:
                    st.error(f"Error calling Databricks FMAPI: {e}")

# Footer
if not st.session_state.parsed_data:
    st.info("Upload an Excel file or check 'Use sample data' to get started.")
