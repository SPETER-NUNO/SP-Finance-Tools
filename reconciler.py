import re
import io
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st

# --- 1. VENDOR MASTER LOOKUP ---
@st.cache_data
def load_vendor_master(csv_path="Vendors.csv"):
    try:
        df = pd.read_csv(csv_path)
        df.columns = [c.strip() for c in df.columns]
        return dict(zip(df["No."].astype(str).str.strip(), df["Name"].astype(str).str.strip()))
    except Exception:
        return {}


def detect_vendor_from_filename(filename, vendor_map):
    match = re.search(r"(V\d{4})", filename.upper())
    if match:
        code = match.group(1)
        return code, vendor_map.get(code, "Unknown Vendor")
    return None, "Unknown Vendor"


# --- 2. UNIVERSAL FILE PARSER (EXCEL, CSV, PDF) ---
def parse_uploaded_file(uploaded_file):
    name = uploaded_file.name.lower()
    raw_rows = []

    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file, header=None)
        raw_rows = df.values.tolist()

    elif name.endswith((".xlsx", ".xls")):
        xls = pd.ExcelFile(uploaded_file)
        best_sheet = max(xls.sheet_names, key=lambda s: len(xls.parse(s, header=None)))
        df = xls.parse(best_sheet, header=None)
        raw_rows = df.values.tolist()

    elif name.endswith(".pdf"):
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                if tables:
                    for table in tables:
                        raw_rows.extend(table)
                else:
                    words_table = page.extract_tables(
                        table_settings={"vertical_strategy": "text", "horizontal_strategy": "text"}
                    )
                    for table in words_table:
                        raw_rows.extend(table)

    return clean_and_structure_table(raw_rows)


def clean_and_structure_table(raw_rows):
    """Finds the true header row and normalizes columns into Date, Ref, Desc, Debit, Credit."""
    header_idx = None
    header_keywords = {
        "date",
        "posting",
        "doc",
        "ref",
        "invoice",
        "external",
        "debit",
        "credit",
        "amount",
        "balance",
        "particulars",
        "details",
        "description",
        "type",
    }

    for idx, row in enumerate(raw_rows[:35]):
        row_str = " ".join([str(c).lower() for c in row if pd.notna(c)])
        matches = sum(1 for kw in header_keywords if kw in row_str)
        if matches >= 3:
            header_idx = idx
            break

    if header_idx is None:
        return pd.DataFrame()

    raw_headers = [
        str(c).strip() if pd.notna(c) and str(c).strip() != "" else f"Col_{i}"
        for i, c in enumerate(raw_rows[header_idx])
    ]
    seen = {}
    headers = []
    for h in raw_headers:
        if h in seen:
            seen[h] += 1
            headers.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            headers.append(h)

    data = raw_rows[header_idx + 1 :]
    df = pd.DataFrame(data, columns=headers)
    df = df.dropna(how="all")

    col_map = {}
    for col in df.columns:
        cl = col.lower()
        if ("posting date" in cl or ("date" in cl and "due" not in cl)) and "date" not in col_map:
            col_map["date"] = col
        elif any(k in cl for k in ["external doc", "ext. doc"]) and "ext_ref" not in col_map:
            col_map["ext_ref"] = col
        elif any(k in cl for k in ["doc", "ref", "voucher", "invoice", "no."]) and "ref" not in col_map:
            col_map["ref"] = col
        elif any(k in cl for k in ["desc", "detail", "particular", "narration", "category", "type"]) and "desc" not in col_map:
            col_map["desc"] = col
        elif "debit" in cl and "debit" not in col_map:
            col_map["debit"] = col
        elif "credit" in cl and "credit" not in col_map:
            col_map["credit"] = col
        elif any(k in cl for k in ["original amount", "signed amount", "amount"]) and "amount" not in col_map:
            col_map["amount"] = col

    norm = pd.DataFrame()
    norm["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce") if "date" in col_map else pd.NaT

    if "ext_ref" in col_map and "ref" in col_map:
        ext_vals = df[col_map["ext_ref"]].fillna("").astype(str).str.strip()
        doc_vals = df[col_map["ref"]].fillna("").astype(str).str.strip()
        norm["Reference"] = ext_vals.where(ext_vals != "", doc_vals)
    elif "ref" in col_map:
        norm["Reference"] = df[col_map["ref"]].fillna("").astype(str).str.strip()
    else:
        norm["Reference"] = ""

    norm["Description"] = df[col_map["desc"]].fillna("").astype(str).str.strip() if "desc" in col_map else ""

    def clean_num(series):
        if isinstance(series, pd.DataFrame):
            series = series.iloc[:, 0]
        cleaned = (
            series.fillna("")
            .astype(str)
            .str.replace(r"[^\d\.\-\(\)]", "", regex=True)
            .str.replace(r"\((.*)\)", r"-\1", regex=True)
            .replace(["", "-", ".", "nan", "None"], "0")
        )
        return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)

    if "debit" in col_map and "credit" in col_map:
        norm["Debit"] = clean_num(df[col_map["debit"]]).abs()
        norm["Credit"] = clean_num(df[col_map["credit"]]).abs()
    elif "amount" in col_map:
        amt = clean_num(df[col_map["amount"]])
        norm["Debit"] = amt.apply(lambda x: x if x > 0 else 0.0)
        norm["Credit"] = amt.apply(lambda x: abs(x) if x < 0 else 0.0)
    else:
        return pd.DataFrame()

    norm = norm[~norm["Reference"].str.contains("TOTAL|CLOSING|BALANCE|AGING|CURRENT|PAGE", case=False, na=False)]
    norm = norm[~norm["Description"].str.contains("TOTAL|CLOSING|AGING REPORT", case=False, na=False)]
    norm = norm[
        (norm["Debit"] != 0)
        | (norm["Credit"] != 0)
        | (norm["Description"].str.contains("OPENING|B/F|B/D", case=False, na=False))
    ]

    norm["Category"] = norm.apply(classify_transaction, axis=1)
    norm["Clean_Ref"] = norm["Reference"].apply(normalize_ref)
    return norm.reset_index(drop=True)


def classify_transaction(row):
    text = f"{row['Reference']} {row['Description']}".upper()
    if any(k in text for k in ["OPENING", "B/F", "B/D", "BROUGHT FORWARD", "INITIAL"]):
        return "BAL B/D"
    if any(k in text for k in ["WHT", "WHVAT", "WITHHOLDING", "KRA", "VAT WITHHELD"]):
        return "Withholding vat"
    if any(k in text for k in ["CN", "CRN", "CREDIT", "RETURN", "RTN", "REBATE", "PROMO", "DISCOUNT", "RINV"]):
        return "Credit notes"
    if any(
        k in text
        for k in ["PAY", "PYMT", "CHQ", "CHEQUE", "RECEIPT", "RC", "RTGS", "EFT", "BANK", "DZ", "DEPOSIT", "BREC"]
    ):
        return "Amount paid"
    if row["Debit"] > 0:
        return "Amount invoiced"
    if row["Credit"] > 0:
        return "Credit notes"
    return "Other"


def normalize_ref(ref_str):
    digits = re.findall(r"\d+", str(ref_str))
    if not digits:
        return str(ref_str).strip().upper()
    longest = max(digits, key=len)
    return longest.lstrip("0") or "0"


# --- 3. RECONCILIATION ENGINE ---
def run_reconciliation(bc_df, vendor_df, mode="Full Year (FY)", fy_start=None, fy_end=None, amt_tolerance=1.0):
    bc = bc_df.copy()
    vnd = vendor_df.copy()

    bc_inv_debits = bc[bc["Category"] == "Amount invoiced"]["Debit"].sum()
    bc_inv_credits = bc[bc["Category"] == "Amount invoiced"]["Credit"].sum()
    if bc_inv_credits > bc_inv_debits:
        bc["Debit"], bc["Credit"] = bc["Credit"].copy(), bc["Debit"].copy()

    if mode == "Full Year (FY)" and fy_start and fy_end:
        fy_start = pd.to_datetime(fy_start)
        fy_end = pd.to_datetime(fy_end)

        bc_prior = bc[bc["Date"] < fy_start]
        vnd_prior = vnd[vnd["Date"] < fy_start]

        bc_open = bc_prior["Debit"].sum() - bc_prior["Credit"].sum()
        vnd_open = vnd_prior["Debit"].sum() - vnd_prior["Credit"].sum()

        bc = bc[(bc["Date"] >= fy_start) & (bc["Date"] <= fy_end)].copy()
        vnd = vnd[(vnd["Date"] >= fy_start) & (vnd["Date"] <= fy_end)].copy()
    else:
        bc_open = bc[bc["Category"] == "BAL B/D"]["Debit"].sum() - bc[bc["Category"] == "BAL B/D"]["Credit"].sum()
        vnd_open = vnd[vnd["Category"] == "BAL B/D"]["Debit"].sum() - vnd[vnd["Category"] == "BAL B/D"]["Credit"].sum()
        bc = bc[bc["Category"] != "BAL B/D"].copy()
        vnd = vnd[vnd["Category"] != "BAL B/D"].copy()

    bc["Matched"] = False
    vnd["Status"] = "NOT BOOKED IN BC"
    vnd["Matched_BC_Ref"] = ""

    for v_idx, v_row in vnd.iterrows():
        v_amt = v_row["Debit"] if v_row["Debit"] > 0 else v_row["Credit"]
        v_is_debit = v_row["Debit"] > 0

        candidates = bc[~bc["Matched"]]
        if v_is_debit:
            candidates = candidates[(candidates["Debit"] - v_amt).abs() <= amt_tolerance]
        else:
            candidates = candidates[(candidates["Credit"] - v_amt).abs() <= amt_tolerance]

        best_match_idx = None
        for b_idx, b_row in candidates.iterrows():
            if v_row["Clean_Ref"] and v_row["Clean_Ref"] == b_row["Clean_Ref"]:
                best_match_idx = b_idx
                break

        if best_match_idx is None and not candidates.empty and pd.notna(v_row["Date"]):
            candidates = candidates.copy()
            candidates["DayDiff"] = (candidates["Date"] - v_row["Date"]).abs().dt.days
            close_date = candidates[candidates["DayDiff"] <= 14].sort_values("DayDiff")
            if not close_date.empty:
                best_match_idx = close_date.index[0]

        if best_match_idx is not None:
            bc.at[best_match_idx, "Matched"] = True
            vnd.at[v_idx, "Status"] = "Matched"
            vnd.at[v_idx, "Matched_BC_Ref"] = bc.at[best_match_idx, "Reference"]

    omitted_in_bc = vnd[vnd["Status"] == "NOT BOOKED IN BC"].copy()
    unmatched_in_bc = bc[~bc["Matched"]].copy()

    categories = ["Amount invoiced", "Amount paid", "Credit notes", "Withholding vat"]

    def get_cat_sum(df, cat):
        sub = df[df["Category"] == cat]
        if cat == "Amount invoiced":
            return sub["Debit"].sum()
        return -sub["Credit"].sum()

    summary_rows = [
        {
            "SUMMARY": "BAL B/D",
            "JAZA": bc_open,
            "VENDOR": vnd_open,
            "VARIANCE": bc_open - vnd_open,
            "NOT BOOKED IN BC": 0.0,
        }
    ]

    for cat in categories:
        jaza_val = get_cat_sum(bc, cat)
        vnd_val = get_cat_sum(vnd, cat)
        not_booked_val = get_cat_sum(omitted_in_bc, cat)
        summary_rows.append(
            {
                "SUMMARY": cat,
                "JAZA": jaza_val,
                "VENDOR": vnd_val,
                "VARIANCE": jaza_val - vnd_val,
                "NOT BOOKED IN BC": not_booked_val,
            }
        )

    summary_df = pd.DataFrame(summary_rows)
    closing_row = pd.DataFrame(
        [
            {
                "SUMMARY": "Closing Balance",
                "JAZA": summary_df["JAZA"].sum(),
                "VENDOR": summary_df["VENDOR"].sum(),
                "VARIANCE": summary_df["VARIANCE"].sum(),
                "NOT BOOKED IN BC": summary_df["NOT BOOKED IN BC"].sum(),
            }
        ]
    )
    summary_df = pd.concat([summary_df, closing_row], ignore_index=True)

    return summary_df, omitted_in_bc, unmatched_in_bc, vnd


# --- 4. AUDIT-READY EXCEL GENERATOR ---
def generate_audit_excel(vendor_code, vendor_name, mode, summary_df, omitted_df, unmatched_bc_df, full_recon_df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book

        header_fmt = workbook.add_format(
            {"bold": True, "bg_color": "#1B263B", "font_color": "white", "border": 1, "align": "center"}
        )
        num_fmt = workbook.add_format({"num_format": "#,##0.00", "border": 1})
        total_fmt = workbook.add_format(
            {"bold": True, "num_format": "#,##0.00", "top": 1, "bottom": 6, "bg_color": "#F0F4F8"}
        )
        title_fmt = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#1B263B"})

        ws1 = workbook.add_worksheet("Reconciliation Summary")
        ws1.write("A1", f"SUPPLIER RECONCILIATION STATEMENT: {vendor_code} - {vendor_name}", title_fmt)
        ws1.write("A2", f"Reconciliation Mode: {mode} | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")

        for col_num, col_name in enumerate(summary_df.columns):
            ws1.write(4, col_num, col_name, header_fmt)

        for row_num, row_data in summary_df.iterrows():
            is_last = row_num == len(summary_df) - 1
            for col_num, val in enumerate(row_data):
                if col_num == 0:
                    ws1.write(
                        row_num + 5,
                        col_num,
                        val,
                        total_fmt if is_last else workbook.add_format({"bold": True, "border": 1}),
                    )
                else:
                    ws1.write(row_num + 5, col_num, val, total_fmt if is_last else num_fmt)

        ws1.set_column("A:A", 22)
        ws1.set_column("B:E", 18)

        omitted_df.to_excel(writer, sheet_name="Not Booked in BC", index=False)
        unmatched_bc_df.to_excel(writer, sheet_name="In BC Only (Timing)", index=False)
        full_recon_df.to_excel(writer, sheet_name="Full Line-by-Line Trail", index=False)

    return output.getvalue()


# --- 5. STREAMLIT UI RENDERER ---
def render_reconciler_ui():
    st.markdown("## Supplier Statement Reconciler (MD365 BC)")
    st.caption(
        "Upload any supplier Statement of Account (Excel/CSV/PDF) saved with Vendor Code (e.g., V0028) and your Business Central Vendor Ledger (Excel/CSV/PDF)."
    )

    vendor_map = load_vendor_master()

    col1, col2 = st.columns(2)
    with col1:
        vendor_file = st.file_uploader(
            "1. Upload Supplier Statement (Excel, CSV, or PDF)", type=["xlsx", "xls", "csv", "pdf"]
        )
    with col2:
        bc_file = st.file_uploader(
            "2. Upload MD365 BC Vendor Ledger (Excel, CSV, or PDF)", type=["xlsx", "xls", "csv", "pdf"]
        )

    mode = st.radio("Reconciliation Mode", ["Any-Time Reconciler", "Full Year (FY)"], horizontal=True)

    fy_start, fy_end = None, None
    if mode == "Full Year (FY)":
        c1, c2, c3 = st.columns(3)
        with c1:
            fy_start = st.date_input("FY Start Date", value=datetime(2025, 7, 1))
        with c2:
            fy_end = st.date_input("FY End Date", value=datetime(2026, 6, 30))
        with c3:
            amt_tol = st.number_input("Rounding Tolerance (KES)", value=1.00, step=0.50)
    else:
        amt_tol = st.number_input("Rounding Tolerance (KES)", value=1.00, step=0.50)

    if vendor_file and bc_file:
        v_code, v_name = detect_vendor_from_filename(vendor_file.name, vendor_map)
        st.info(f"**Detected Supplier:** `{v_code or 'Not in filename'}` — **{v_name}**")

        if st.button("Run Audit Reconciliation", type="primary"):
            with st.spinner("Parsing statements and matching ledger entries..."):
                vnd_df = parse_uploaded_file(vendor_file)
                bc_df = parse_uploaded_file(bc_file)

                if vnd_df.empty or bc_df.empty:
                    st.error(
                        "Could not automatically detect transaction tables. Ensure the files contain clear Date, Reference, and Debit/Credit columns."
                    )
                    return

                summary_df, omitted_df, unmatched_bc_df, full_trail = run_reconciliation(
                    bc_df, vnd_df, mode=mode, fy_start=fy_start, fy_end=fy_end, amt_tolerance=amt_tol
                )

                st.subheader("Executive Reconciliation Summary")
                st.dataframe(
                    summary_df.style.format(
                        {"JAZA": "{:,.2f}", "VENDOR": "{:,.2f}", "VARIANCE": "{:,.2f}", "NOT BOOKED IN BC": "{:,.2f}"}
                    ),
                    use_container_width=True,
                )

                st.subheader(f"Items on Supplier SOA — NOT BOOKED IN BC ({len(omitted_df)} items)")
                st.dataframe(
                    omitted_df[["Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                    use_container_width=True,
                )

                with st.expander(f"Items in Jaza BC Ledger Only / Timing Differences ({len(unmatched_bc_df)} items)"):
                    st.dataframe(
                        unmatched_bc_df[["Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                        use_container_width=True,
                    )

                excel_bytes = generate_audit_excel(
                    v_code or "VENDOR", v_name, mode, summary_df, omitted_df, unmatched_bc_df, full_trail
                )
                st.download_button(
                    label="Download Audit-Ready Reconciliation Pack (.xlsx)",
                    data=excel_bytes,
                    file_name=f"Recon_{v_code or 'Supplier'}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
