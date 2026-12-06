"""SP-Finance-Tools: Unified Streamlit app for M-Pesa consolidation and daily branch sales reports."""
import os
from datetime import datetime
import streamlit as st
import consolidate as C
import branch_sales as BS

st.set_page_config(page_title="SP Finance Tools", page_icon="📒", layout="wide")


@st.cache_data
def cached_branches(csv_bytes: bytes):
    return C.load_branches(csv_bytes)


@st.cache_data
def cached_store_map(store_bytes: bytes):
    return BS.load_store_map(store_bytes)


@st.cache_data
def read_disk_bytes(path_str: str) -> bytes:
    with open(path_str, "rb") as f:
        return f.read()


st.title("SP Finance Tools")
st.caption("Consolidate M-Pesa statements and generate daily branch sales reports from a single workspace.")

tab_mpesa, tab_sales = st.tabs(["📒 M-Pesa Statement Consolidator", "📊 Branch Sales Report Builder"])

# =====================================================================
# TAB 1: M-PESA STATEMENT CONSOLIDATOR
# =====================================================================
with tab_mpesa:
    st.header("M-Pesa Statement Consolidator")

    with st.expander("⚙️ M-Pesa Settings", expanded=False):
        c1, c2, c3 = st.columns(3)
        id_cell = c1.text_input("Short-code cell", C.ID_CELL, key="mpesa_id_cell").strip().upper()
        value_label = c2.text_input("Summary value label", C.VALUE_LABEL, key="mpesa_val_label").strip()
        value_cell = c3.text_input("Fallback value cell", C.VALUE_CELL, key="mpesa_val_cell").strip().upper()
        csv_up = st.file_uploader("branches.csv (optional — default is in the app folder)", type="csv", key="mpesa_csv_up")

    mpesa_upload = st.file_uploader(
        "Upload M-Pesa .zip (or a single .xlsx / .xlsm / .xls / .csv)",
        type=["zip", "xlsx", "xlsm", "xls", "csv"],
        key="mpesa_file_up",
    )

    if mpesa_upload and st.button("Consolidate M-Pesa", type="primary", key="btn_consolidate_mpesa"):
        csv_bytes = csv_up.getvalue() if csv_up else read_disk_bytes(C.DEFAULT_CSV)
        branches = cached_branches(csv_bytes)
        with st.spinner("Consolidating M-Pesa statements..."):
            xlsx, new_csv, rep = C.consolidate(
                mpesa_upload.name,
                mpesa_upload.getvalue(),
                branches,
                id_cell,
                value_cell,
                value_label,
            )
        stem = os.path.splitext(mpesa_upload.name)[0]

        st.subheader("Statement period")
        (st.warning if rep["period_mismatch"] or rep["period_unknown"] else st.info)(rep["period_text"])
        for line in rep["period_mismatch"]:
            st.error("Different period: " + line)

        attention = (
            rep["new_branches"]
            or rep["unidentified"]
            or rep["duplicates"]
            or rep["unreadable"]
            or rep["label_missing"]
            or rep["period_mismatch"]
            or rep["period_unknown"]
            or rep["matched_by_holder"]
            or rep["inactive_with_statement"]
        )
        (st.warning if attention else st.success)(
            f"Done: {rep['total_sheets']} sheets + SUMMARY."
            + (" Please review the notices below." if attention else "")
        )

        st.download_button(
            "⬇️ Download consolidated workbook",
            xlsx,
            f"Consolidated_{stem}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_mpesa_workbook",
        )
        if rep["new_branches"] or rep["matched_by_holder"]:
            st.download_button(
                "⬇️ Download branches_updated.csv",
                new_csv,
                "branches_updated.csv",
                "text/csv",
                key="dl_mpesa_branches_csv",
            )
        st.text(C.format_report(rep, id_cell, value_cell))

# =====================================================================
# TAB 2: BRANCH SALES REPORT BUILDER
# =====================================================================
with tab_sales:
    st.header("Branch Sales Report Builder")

    with st.expander("⚙️ Report Builder Settings (Optional)", expanded=False):
        include_tpl = st.checkbox("Keep template sheet in downloaded report", value=False, key="sales_include_tpl")
        s1, s2 = st.columns(2)
        store_up = s1.file_uploader("Override Store List (.xlsx)", type=["xlsx"], key="sales_store_override")
        tpl_up = s2.file_uploader("Override Report Template (.xlsx)", type=["xlsx"], key="sales_tpl_override")

    sales_upload = st.file_uploader(
        "Upload Raw Detailed Report (.zip or .xlsx)",
        type=["zip", "xlsx", "xlsm"],
        key="sales_raw_upload",
    )

    if sales_upload and st.button("Generate Branch Sales Report", type="primary", key="btn_generate_sales"):
        try:
            store_bytes = store_up.getvalue() if store_up else read_disk_bytes(str(BS.DEFAULT_STORE_LIST))
            tpl_bytes = tpl_up.getvalue() if tpl_up else read_disk_bytes(str(BS.DEFAULT_TEMPLATE))
            store_map = cached_store_map(store_bytes)

            with st.spinner("Generating branch sales report..."):
                sales_xlsx, srep = BS.generate_branch_sales(
                    sales_upload.name,
                    sales_upload.getvalue(),
                    store_map,
                    tpl_bytes,
                    include_template_tab=include_tpl,
                )

            st.success(f"Done: {len(srep['dates'])} date sheet(s) generated ({', '.join(srep['dates'])}).")
            if srep["unmapped_codes"]:
                st.warning(
                    "Unmapped POS codes with non-zero totals (not included): "
                    + ", ".join(sorted(srep["unmapped_codes"]))
                )
            for err in srep["unreadable"]:
                st.error(err)

            out_filename = f"BRANCH_SALES_REPORT_{datetime.now().strftime('%Y%m%d')}.xlsx"
            st.download_button(
                "⬇️ Download Branch Sales Report",
                sales_xlsx,
                out_filename,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_sales_workbook",
            )
        except Exception as e:
            st.error(f"Error generating report: {e}")
