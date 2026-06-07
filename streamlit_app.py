"""
PDF -> Excel converter (Web app version)
========================================

Same extraction logic as the desktop `pdf_to_excel.py`, but runs in the
browser via Streamlit. Users upload a PDF and download an .xlsx — no local
Python install needed.

Two converters:
  * V1 — line items only (one sheet), original/raw style.
  * V2 — line items (cleaned brand/type, integer Qty) PLUS a document
         summary sheet. Two sheets in one .xlsx, matching SampleV2.xlsx.

----------------------------------------------------------------------
Run locally:
    pip install -r requirements.txt
    streamlit run streamlit_app.py
----------------------------------------------------------------------
"""

import io

import pandas as pd
import streamlit as st

# Reuse the exact same extraction logic from the desktop app,
# so both versions always stay in sync.
from pdf_to_excel import extract_data, extract_data_v2, get_pdf_text


st.set_page_config(page_title="PDF → Excel Converter", page_icon="📄")

st.title("📄 PDF → Excel Converter")
st.caption("Upload a customs PDF and download Your Excel File.")

uploaded = st.file_uploader("Choose a PDF file", type=["pdf"])

if uploaded is None:
    st.info("⬆️ Upload a PDF to get started.")
    st.stop()

# Keep the uploaded bytes so we can read the PDF more than once.
pdf_bytes = uploaded.read()
base_name = uploaded.name.rsplit(".", 1)[0]

# --- Optional raw-text preview (helps verify / design extraction) --------
with st.expander("Show raw PDF text preview"):
    try:
        st.text(get_pdf_text(io.BytesIO(pdf_bytes)))
    except Exception as e:  # noqa: BLE001
        st.warning(f"Could not read text preview: {e}")


def to_excel_single(df):
    """One sheet -> xlsx bytes."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    buf.seek(0)
    return buf


def to_excel_two_sheets(items_df, summary_df):
    """Sheet1 = line items (with header), Sheet2 = summary (no header)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        items_df.to_excel(writer, sheet_name="Sheet1", index=False)
        summary_df.to_excel(writer, sheet_name="Sheet2", index=False, header=False)
    buf.seek(0)
    return buf


# --- Two converter buttons ----------------------------------------------
st.write("### Choose a converter")
col1, col2 = st.columns(2)
run_v1 = col1.button("Convert — V1\n(line items)", use_container_width=True)
run_v2 = col2.button("Convert — V2\n(items + summary)", use_container_width=True)

# ---- V1 -----------------------------------------------------------------
if run_v1:
    try:
        records = extract_data(io.BytesIO(pdf_bytes))
    except Exception as e:  # noqa: BLE001
        st.error(f"V1 extraction failed: {e}")
        st.stop()

    if not records:
        st.warning("No line items found. Is this a text-based PIB PDF?")
        st.stop()

    df = pd.DataFrame(records)
    st.success(f"V1 — extracted {len(df)} row(s).")
    st.dataframe(df, use_container_width=True)
    st.download_button(
        "⬇️ Download Excel (V1)",
        data=to_excel_single(df),
        file_name=f"{base_name}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ---- V2 -----------------------------------------------------------------
if run_v2:
    try:
        data = extract_data_v2(io.BytesIO(pdf_bytes))
    except Exception as e:  # noqa: BLE001
        st.error(f"V2 extraction failed: {e}")
        st.stop()

    items = data["items"]
    summary = data["summary"]

    if not items:
        st.warning("No line items found. Is this a text-based PIB PDF?")
        st.stop()

    items_df = pd.DataFrame(items)
    summary_df = pd.DataFrame(summary)  # two columns: label, value

    st.success(f"V2 — extracted {len(items_df)} line item(s) + summary.")
    st.write("**Sheet1 — Line items**")
    st.dataframe(items_df, use_container_width=True)
    st.write("**Sheet2 — Document summary**")
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.download_button(
        "⬇️ Download Excel (V2, two sheets)",
        data=to_excel_two_sheets(items_df, summary_df),
        file_name=f"{base_name}_V2.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
