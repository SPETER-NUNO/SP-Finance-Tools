import re
import io
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st
from rapidfuzz import fuzz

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
        # Pick the sheet with the most rows
        best_sheet = max(xls.sheet_names, key=lambda s: len(xls.parse(s, header=None)))
        df = xls.parse(best_sheet, header=None)
        raw_rows = df.values.tolist()

    elif name.endswith(".pdf"):
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    raw_rows.extend(table)

    return clean_and_structure_table(raw_rows)

def clean_and_structure_table(raw_rows):
    """Finds the true header row and normalizes columns into Date, Ref, Desc, Debit, Credit."""
    header_idx = None
    header_keywords = {"date", "doc", "ref", "invoice", "debit", "credit", "amount", "balance", "particulars", "details", "type"}

    for idx, row in enumerate(raw_rows[:30]):
        row_str = " ".join([str(c).lower() for c in row if pd.notna(c)])
        matches = sum(1 for kw in header_keywords if kw in row_str)
        if matches >= 3:
            header_idx = idx
            break

    if header_idx is None:
        return pd.DataFrame()

    headers = [str(c).strip() if pd.notna(c) else f"Col_{i}" for i, c in enumerate(raw_rows[header_idx])]
    data = raw_rows[header_idx + 1 :]
    df = pd.DataFrame(data, columns=headers)
    df = df.dropna(how="all")

    # Map dynamic columns to standard schema
    col_map = {}
    for col in df.columns:
        cl = col.lower()
        if "date" in cl and "due" not in cl and "date" not in col_map:
            col_map["date"] = col
        elif any(k in cl for k in ["doc", "ref", "voucher", "invoice", "no."]) and "ref" not in col_map:
            col_map["ref"] = col
        elif any(k in cl for k in ["desc", "detail", "particular", "narration", "category", "type"]) and "desc" not in col_map:
            col_map["desc"] = col
        elif "debit" in cl:
            col_map["debit"] = col
        elif "credit" in cl:
            col_map["credit"] = col
        elif any(k in cl for k in ["original amount", "signed amount", "amount"]) and "amount" not in col_map:
            col_map["amount"] = col

    norm = pd.DataFrame()
    norm["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce") if "date" in col_map else pd.NaT
    norm["Reference"] = df[col_map["ref"]].astype(str).str.strip() if "ref" in col_map else ""
    norm["Description"] = df[col_map["desc"]].astype(str).str.strip() if "desc" in col_map else ""

    def clean_num(series):
        return (
            series.astype(str)
            .str.replace(r"[^\d\.\-\(\)]", "", regex=True)
            .str.replace(r"\((.*)\)", r"-\1", regex=True)
            .replace("", "0")
            .astype(float)
        )

    if "debit" in col_map and "credit" in col_map:
        norm["Debit"] = clean_num(df[col_map["debit"]]).abs()
        norm["Credit"] = clean_num(df[col_map["credit"]]).abs()
    elif "amount" in col_map:
        amt = clean_num(df[col_map["amount"]])
        norm["Debit"] = amt.apply(lambda x: x if x > 0 else 0.0)
        norm["Credit"] = amt.apply(lambda x: abs(x) if x < 0 else 0.0)
    else:
        return pd.DataFrame()

    # Filter out summary/total footer rows
    norm = norm[~norm["Reference"].str.contains("TOTAL|CLOSING|BALANCE|AGING|CURRENT", case=False, na=False)]
    norm = norm[~norm["Description"].str.contains("TOTAL|CLOSING|AGING REPORT", case=False, na=False)]
    norm = norm[(norm["Debit"] != 0) | (norm["Credit"] != 0) | (norm["Description"].str.contains("OPENING|B/F|B/D", case=False, na=False))]

    # Classify each transaction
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
    if any(k in text for k in ["PAY", "PYMT", "CHQ", "CHEQUE", "RECEIPT", "RC", "RTGS", "EFT", "BANK", "DZ", "DEPOSIT", "BREC"]):
        return "Amount paid"
    if row["Debit"] > 0:
        return "Amount invoiced"
    if row["Credit"] > 0:
        return "Credit notes"
    return "Other"

def normalize_ref(ref_str):
    # Extract core alphanumeric digits (e.g., 'INV-45836' -> '45836', '9010025162' -> '25162')
    digits = re.findall(r"\d+", str(ref_str))
    if not digits:
        return str(ref_str).strip().upper()
    longest = max(digits, key=len)
    return longest.lstrip("0") or "0"

# --- 3. RECONCILIATION ENGINE ---
def run_reconciliation(bc_df, vendor_df, mode="Full Year", fy_start=None, fy_end=None, amt_tolerance=1.0):
    bc = bc_df.copy()
    vnd = vendor_df.copy()

    # Apply Date Filtering if Full Year Mode
    if mode == "Full Year (FY)" and fy_start and fy_end:
        fy_start = pd.to_datetime(fy_start)
        fy_end = pd.to_datetime(fy_end)

        # Compute Opening Balance prior to FY Start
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

    # Item-by-Item Matching: Find what is on Vendor SOA but NOT in BC
    bc["Matched"] = False
    vnd["Status"] = "NOT BOOKED IN BC"
    vnd["Matched_BC_Ref"] = ""

    for v_idx, v_row in vnd.iterrows():
        v_amt = v_row["Debit"] if v_row["Debit"] > 0 else v_row["Credit"]
        v_is_debit = v_row["Debit"] > 0

        # 1. Match by Cleaned Reference & Amount
        candidates = bc[~bc["Matched"]]
        if v_is_debit:
            candidates = candidates[(candidates["Debit"] - v_amt).abs() <= amt_tolerance]
        else:
            candidates = candidates[(candidates["Credit"] - v_amt).abs() <= amt_tolerance]

        # Check Ref similarity first
        best_match_idx = None
        for b_idx, b_row in candidates.iterrows():
            if v_row["Clean_Ref"] and v_row["Clean_Ref"] == b_row["Clean_Ref"]:
                best_match_idx = b_idx
                break

        # Fallback: Match by Exact Amount & Date Proximity (within 14 days)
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

    # Build the Exact Summary Table from User Screenshot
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
