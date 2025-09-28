import streamlit as st, sys, os, hashlib

st.set_page_config(page_title="Shipbroking Excel Assistant", layout="wide")
CODE = open(__file__, "rb").read()
st.success("Deployed OK | path=" + os.path.abspath(__file__) +
           " | sha1=" + hashlib.sha1(CODE).hexdigest()[:12])

st.header("Upload Excel to begin")
uploaded = st.file_uploader("Excel (.xlsx)", type=["xlsx"])
if not uploaded:
    st.info("Please upload an Excel file.")
    st.stop()

import io, pandas as pd
try:
    xl = pd.ExcelFile(io.BytesIO(uploaded.read()), engine="openpyxl")
    st.write("Sheets:", xl.sheet_names)
    df = xl.parse(xl.sheet_names[0])
    st.dataframe(df.head(8), use_container_width=True)
except Exception as e:
    st.error("Failed to open Excel:")
    st.exception(e)
