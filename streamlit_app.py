import io
import os

import altair as alt
import pandas as pd
import streamlit as st

import XuLy_v4 as tool


st.set_page_config(page_title="XuLy v4", layout="wide")


def process_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()

    for col in ["ID", "FIP References", "System Req"]:
        if col in result.columns:
            result[col] = result[col].apply(tool.clean_id)

    statuses = []
    reasons = []
    sources = []

    progress = st.progress(0)
    status_text = st.empty()

    total = len(result)
    for idx, row in result.iterrows():
        status, reason, source = tool.analyze_row(row)
        statuses.append(status)
        reasons.append(reason)
        sources.append(source)

        pct = int(((idx + 1) / max(total, 1)) * 100)
        progress.progress(pct)
        status_text.text(f"Processing {idx + 1}/{total}: {status} [{source}]")

    result["AI_Status"] = statuses
    result["AI_Reason"] = reasons
    result["Decision_Source"] = sources
    result["status"] = result["AI_Status"].apply(lambda x: "keep" if x == "MATCH" else "remove")
    return result


def build_excel_bytes(processed: pd.DataFrame) -> bytes:
    keep_df = processed[processed["AI_Status"] == "MATCH"].copy()
    remove_df = processed[processed["AI_Status"] != "MATCH"].copy()

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        processed.to_excel(writer, sheet_name="Processed", index=False)
        keep_df.to_excel(writer, sheet_name="Keep", index=False)
        remove_df.to_excel(writer, sheet_name="Remove", index=False)

    buffer.seek(0)
    return buffer.getvalue()


def load_excel(uploaded_file) -> pd.DataFrame:
    return pd.read_excel(uploaded_file)


def summarize_reason(reason: str) -> str:
    text = str(reason).strip()
    if not text:
        return "Unknown"
    text = text.replace("RULE:", "").replace("AI:", "").strip()
    text = text.split(".")[0].strip()
    words = text.split()
    return " ".join(words[:6]) if words else "Unknown"


def make_pie_chart(data: pd.DataFrame, label_col: str, value_col: str, title: str) -> alt.Chart:
    return (
        alt.Chart(data)
        .transform_joinaggregate(total=f"sum({value_col})")
        .transform_calculate(
            percent=f"datum.{value_col} / datum.total"
        )
        .mark_arc(innerRadius=55)
        .encode(
            theta=alt.Theta(f"{value_col}:Q", stack=True),
            color=alt.Color(f"{label_col}:N", legend=alt.Legend(title="")),
            tooltip=[
                alt.Tooltip(f"{label_col}:N", title="Category"),
                alt.Tooltip(f"{value_col}:Q", title="Rows"),
            ],
        )
        .properties(title=title, height=320)
    )


def render_dashboard(processed_df: pd.DataFrame) -> None:
    st.subheader("Dashboard")

    total = len(processed_df)
    keep_count = int((processed_df["AI_Status"] == "MATCH").sum())
    remove_count = int((processed_df["AI_Status"] != "MATCH").sum())
    rule_count = int((processed_df["Decision_Source"] == "RULE").sum())
    ai_count = int((processed_df["Decision_Source"] == "AI").sum())
    error_count = int((processed_df["Decision_Source"] == "ERROR").sum())

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total rows", total)
    c2.metric("Keep", keep_count)
    c3.metric("Remove", remove_count)
    c4.metric("AI rows", ai_count)

    chart_col1, chart_col2 = st.columns(2)

    with chart_col1:
        status_df = pd.DataFrame(
            {
                "Status": ["Keep", "Remove"],
                "Rows": [keep_count, remove_count],
            }
        )
        st.altair_chart(
            make_pie_chart(status_df, "Status", "Rows", "Keep vs Remove"),
            use_container_width=True,
        )

    with chart_col2:
        source_df = pd.DataFrame(
            {
                "Source": ["RULE", "AI", "ERROR"],
                "Rows": [rule_count, ai_count, error_count],
            }
        )
        source_df = source_df[source_df["Rows"] > 0]
        st.altair_chart(
            make_pie_chart(source_df, "Source", "Rows", "Decision Source"),
            use_container_width=True,
        )


st.title("XuLy v4 - Excel Processor")
st.caption("Upload an Excel file, run the consistency check, and download the processed result.")

with st.sidebar:
    st.header("Settings")
    api_key = st.text_input(
        "Gemini API Key",
        value=os.getenv("GEMINI_API_KEY") or "",
        type="password",
    )
    model_name = st.text_input("Model", value=tool.MODEL_NAME)
    st.write("The tool will use the same rule engine and fallback AI logic from `XuLy_v4.py`.")

uploaded = st.file_uploader("Upload .xlsx file", type=["xlsx"])

if uploaded is not None:
    df_preview = load_excel(uploaded)
    st.subheader("Preview")
    st.write(f"Rows: {len(df_preview)} | Columns: {len(df_preview.columns)}")
    st.dataframe(df_preview.head(10), use_container_width=True)

    if st.button("Process file", type="primary"):
        tool.GEMINI_API_KEY = api_key
        tool.MODEL_NAME = model_name

        with st.spinner("Processing rows..."):
            processed_df = process_dataframe(df_preview)

        keep_count = int((processed_df["AI_Status"] == "MATCH").sum())
        remove_count = int((processed_df["AI_Status"] != "MATCH").sum())

        c1, c2, c3 = st.columns(3)
        c1.metric("Total rows", len(processed_df))
        c2.metric("Keep", keep_count)
        c3.metric("Remove", remove_count)

        render_dashboard(processed_df)

        st.subheader("Processed preview")
        st.dataframe(processed_df.head(20), use_container_width=True)

        excel_bytes = build_excel_bytes(processed_df)
        st.download_button(
            label="Download processed Excel",
            data=excel_bytes,
            file_name="processed_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        st.success("Done.")
else:
    st.info("Upload an Excel file to start processing.")

