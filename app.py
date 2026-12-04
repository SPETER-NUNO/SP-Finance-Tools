"""Web interface:  pip install streamlit openpyxl  then  streamlit run app.py"""
import os
import streamlit as st
import consolidate as C

st.set_page_config(page_title="Branch Consolidator", page_icon="📒")
st.title("Mpesa Statement consolidator")

with st.sidebar:
    st.header("Settings")
    id_cell = st.text_input("Short-code cell", C.ID_CELL).strip().upper()
    value_cell = st.text_input("Summary value cell", C.VALUE_CELL).strip().upper()
    csv_up = st.file_uploader("branches.csv (optional - default is the one in the app folder)", type="csv")

upload = st.file_uploader("Upload the .zip (or a single .xlsx)", type=["zip", "xlsx", "xlsm"])

if upload and st.button("Consolidate", type="primary"):
    branches = C.load_branches(csv_up.getvalue() if csv_up else C.DEFAULT_CSV)
    with st.spinner("Consolidating..."):
        xlsx, new_csv, rep = C.consolidate(upload.name, upload.getvalue(), branches, id_cell, value_cell)
    stem = os.path.splitext(upload.name)[0]
    attention = rep["new_branches"] or rep["unidentified"] or rep["duplicates"]
    (st.warning if attention else st.success)(
        f"Done: {rep['total_sheets']} sheets + SUMMARY." + (" Please review the notices below." if attention else ""))
    st.download_button("⬇ Download consolidated workbook", xlsx, f"Consolidated_{stem}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if rep["new_branches"]:
        st.download_button("⬇ Download branches_updated.csv (new codes appended)", new_csv, "branches_updated.csv", "text/csv")
    st.text(C.format_report(rep, id_cell, value_cell))
