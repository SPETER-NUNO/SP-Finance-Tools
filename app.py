"""Web interface:  pip install streamlit openpyxl xlrd  then  streamlit run app.py"""
import os
import streamlit as st
import consolidate as C

st.set_page_config(page_title="Branch Consolidator", page_icon="📒")
st.title("Mpesa Statement consolidator")

with st.sidebar:
    st.header("Settings")
    id_cell = st.text_input("Short-code cell", C.ID_CELL).strip().upper()
    value_label = st.text_input("Summary value label (found automatically)", C.VALUE_LABEL).strip()
    value_cell = st.text_input("Fallback value cell (used if the label is blank or not found)", C.VALUE_CELL).strip().upper()
    csv_up = st.file_uploader("branches.csv (optional - default is the one in the app folder)", type="csv")

upload = st.file_uploader("Upload the .zip (or a single .xlsx / .xls / .csv)", type=["zip", "xlsx", "xlsm", "xls", "csv"])

if upload and st.button("Consolidate", type="primary"):
    branches = C.load_branches(csv_up.getvalue() if csv_up else C.DEFAULT_CSV)
    with st.spinner("Consolidating..."):
        xlsx, new_csv, rep = C.consolidate(upload.name, upload.getvalue(), branches, id_cell, value_cell, value_label)
    stem = os.path.splitext(upload.name)[0]

    st.subheader("Statement period")
    (st.warning if rep["period_mismatch"] or rep["period_unknown"] else st.info)(rep["period_text"])
    for line in rep["period_mismatch"]:
        st.error("Different period: " + line)

    attention = (rep["new_branches"] or rep["unidentified"] or rep["duplicates"] or rep["unreadable"]
                 or rep["label_missing"] or rep["period_mismatch"] or rep["period_unknown"]
                 or rep["matched_by_holder"] or rep["inactive_with_statement"])
    (st.warning if attention else st.success)(
        f"Done: {rep['total_sheets']} sheets + SUMMARY." + (" Please review the notices below." if attention else ""))
    st.download_button("⬇ Download consolidated workbook", xlsx, f"Consolidated_{stem}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if rep["new_branches"] or rep["matched_by_holder"]:
        st.download_button("⬇ Download branches_updated.csv (new IDs / till numbers filled in)", new_csv,
                           "branches_updated.csv", "text/csv")
    st.text(C.format_report(rep, id_cell, value_cell))
