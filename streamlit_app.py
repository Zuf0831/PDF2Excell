"""
PDF -> Excel converter (Web app version)
========================================

Same extraction logic as the desktop `pdf_to_excel.py`, but runs in the
browser via Streamlit. Users upload a PDF and download an .xlsx — no local
Python install needed.

----------------------------------------------------------------------
Run locally:
    pip install -r requirements.txt
    streamlit run streamlit_app.py

Deploy free (no server to manage):
    1. Push this folder to a GitHub repo.
    2. Go to https://share.streamlit.io -> "New app".
    3. Pick the repo and set the main file to: streamlit_app.py
    4. Click Deploy. Streamlit reads requirements.txt automatically.
----------------------------------------------------------------------
"""

import io

import pandas as pd
import streamlit as st

# Reuse the exact same extraction + preview logic from the desktop app,
# so both versions always stay in sync.
from pdf_to_excel import extract_data, get_pdf_text


st.set_page_config(page_title="PDF → Excel Converter", page_icon="📄")

st.title("📄 PDF → Excel Converter")
st.caption(
    "Upload a customs PIB (BC 2.0) PDF and download the goods line items "
    "as an Excel file. Nothing is stored — files live only in memory."
)

uploaded = st.file_uploader("Choose a PDF file", type=["pdf"])

if uploaded is None:
    st.info("⬆️ Upload a PDF to get started.")
    st.stop()

# Keep the uploaded bytes so we can read the PDF more than once.
pdf_bytes = uploaded.read()

# --- Optional raw-text preview (helps verify / design extraction) --------
with st.expander("Show raw PDF text preview"):
    try:
        st.text(get_pdf_text(io.BytesIO(pdf_bytes)))
    except Exception as e:  # noqa: BLE001
        st.warning(f"Could not read text preview: {e}")

# --- Extract -------------------------------------------------------------
try:
    records = extract_data(io.BytesIO(pdf_bytes))
except Exception as e:  # noqa: BLE001
    st.error(f"Extraction failed: {e}")
    st.stop()

if not records:
    st.warning(
        "No line items were found in this PDF. Make sure it is a "
        "text-based PIB document (not a scanned image)."
    )
    st.stop()

df = pd.DataFrame(records)
st.success(f"Extracted {len(df)} row(s).")
st.dataframe(df, use_container_width=True)

# --- Build the .xlsx in memory and offer it for download -----------------
buffer = io.BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    df.to_excel(writer, index=False)
buffer.seek(0)

out_name = uploaded.name.rsplit(".", 1)[0] + ".xlsx"
st.download_button(
    label="⬇️ Download Excel",
    data=buffer,
    file_name=out_name,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
