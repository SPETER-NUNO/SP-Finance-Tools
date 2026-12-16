import re
import io
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st

@st.cache_data
def load_vendor_master(csv_path="Vendors.csv"):
    try:
        df = pd.read_csv(csv_path)
        df.columns = [c.strip() for c in df.columns]
        return dict(zip(df["No."].astype(str).str.strip(), df["Name"].astype(str).str.strip()))
    except Exception:
        return {}


def extract_vendor_code(text):
    match = re.search(r"(V\d{4})", str(text).upper())
    return match.group(1) if match else None


def extract_pdf_vendor_sections(uploaded_file):
    """Extract page tables into vendor sections using account headers in the PDF.

    Headers that appear after transaction rows are treated as the next section's
    header, so a statement ending and another beginning on the same page do not
    merge under the wrong vendor code. Source rows are retained for review.
    """
    sections = {}
    active_code = extract_vendor_code(getattr(uploaded_file, "name", ""))
    if hasattr(uploaded_file, "getvalue"):
        pdf_bytes = uploaded_file.getvalue()
    else:
        uploaded_file.seek(0)
        pdf_bytes = uploaded_file.read()

    # PyMuPDF quickly identifies statement pages so table extraction is not
    # attempted on every cover, notes or unrelated page in a large export.
    candidate_pages = None
    try:
        import pymupdf as fitz

        with fitz.open(stream=pdf_bytes, filetype="pdf") as text_pdf:
            candidate_pages = []
            for page_no, text_page in enumerate(text_pdf):
                page_text = text_page.get_text("text") or ""
                upper = page_text.upper()
                has_amounts = "DEBIT" in upper or "CREDIT" in upper or "AMOUNT" in upper
                has_reference = "DOC" in upper or "REFERENCE" in upper or "VOUCHER" in upper
                has_date = "DATE" in upper or re.search(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", upper)
                if "VENDOR STATEMENT" in upper or (has_amounts and has_reference and has_date):
                    candidate_pages.append(page_no)
            if not candidate_pages:
                candidate_pages = None
    except Exception:
        candidate_pages = None

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        page_numbers = candidate_pages if candidate_pages is not None else range(len(pdf.pages))
        for page_no in page_numbers:
            page = pdf.pages[page_no]
            page_text = page.extract_text() or ""
            account_match = re.search(r"ACCOUNT\s*NUMBER\s*:?\s*(V\d{4})", page_text, re.I)
            if account_match:
                active_code = account_match.group(1).upper()
            # Avoid expensive table detection on cover pages and unrelated
            # pages in multi-vendor PDF exports. Continue pages are accepted
            # when they carry the statement's transaction headings.
            page_upper = page_text.upper()
            looks_like_statement = (
                "VENDOR STATEMENT" in page_upper
                or ("INV.DATE" in page_upper and "DEBIT" in page_upper and "CREDIT" in page_upper)
                or ("DOCUMENT DATE" in page_upper and "BALANCE" in page_upper and active_code is not None)
            )
            if not looks_like_statement:
                continue
            tables = page.extract_tables()
            if not tables:
                tables = page.extract_tables(
                    table_settings={"vertical_strategy": "text", "horizontal_strategy": "text"}
                )
            if not tables:
                continue
            for table in tables:
                pending_header_rows = []
                for row in table:
                    row_text = " ".join(str(cell) for cell in row if cell is not None)
                    if "VENDOR STATEMENT" in row_text.upper():
                        pending_header_rows = [row]
                        continue
                    account = re.search(r"ACCOUNT\s*NUMBER\s*:?\s*(V\d{4})", row_text, re.I)
                    if account:
                        active_code = account.group(1).upper()
                        sections.setdefault(active_code, []).extend(pending_header_rows)
                        pending_header_rows = []
                        sections.setdefault(active_code, []).append(row)
                        continue
                    if pending_header_rows:
                        pending_header_rows.append(row)
                        continue
                    code = active_code or "VENDOR"
                    sections.setdefault(code, []).append(row)
                if pending_header_rows:
                    sections.setdefault(active_code or "VENDOR", []).extend(pending_header_rows)
    return sections


def parse_vendor_workbook(uploaded_file, vendor_map):
    name = uploaded_file.name.lower()
    results = {}

    if name.endswith((".xlsx", ".xls", ".xlsm", ".ods")):
        xls = pd.ExcelFile(uploaded_file)
        code_sheets = [s for s in xls.sheet_names if extract_vendor_code(s) is not None]

        if code_sheets:
            for sheet in code_sheets:
                v_code = extract_vendor_code(sheet)
                raw_rows = xls.parse(sheet, header=None).values.tolist()
                parsed_df = clean_and_structure_table(raw_rows, is_bc=False)
                if not parsed_df.empty:
                    results[v_code] = {
                        "name": vendor_map.get(v_code, sheet),
                        "df": parsed_df,
                        "source": f"Sheet: {sheet}",
                    }
            return results

        v_code = extract_vendor_code(uploaded_file.name) or "VENDOR"
        best_sheet = max(xls.sheet_names, key=lambda s: len(xls.parse(s, header=None)))
        raw_rows = xls.parse(best_sheet, header=None).values.tolist()
        parsed_df = clean_and_structure_table(raw_rows, is_bc=False)
        if not parsed_df.empty:
            results[v_code] = {
                "name": vendor_map.get(v_code, "Unknown Vendor"),
                "df": parsed_df,
                "source": f"File: {uploaded_file.name}",
            }
        return results

    elif name.endswith(".csv"):
        v_code = extract_vendor_code(uploaded_file.name) or "VENDOR"
        raw_rows = pd.read_csv(uploaded_file, header=None).values.tolist()
        parsed_df = clean_and_structure_table(raw_rows, is_bc=False)
        if not parsed_df.empty:
            results[v_code] = {
                "name": vendor_map.get(v_code, "Unknown Vendor"),
                "df": parsed_df,
                "source": f"File: {uploaded_file.name}",
            }
        return results

    elif name.endswith(".pdf"):
        for v_code, raw_rows in extract_pdf_vendor_sections(uploaded_file).items():
            parsed_df = clean_and_structure_table(raw_rows, is_bc=False)
            if not parsed_df.empty:
                results[v_code] = {
                    "name": vendor_map.get(v_code, "Unknown Vendor"),
                    "df": parsed_df,
                    "source": f"PDF section: {v_code}",
                }
        return results

    return results


def parse_bc_ledger_file(uploaded_file):
    name = uploaded_file.name.lower()
    frames = []

    if name.endswith(".csv"):
        raw_rows = pd.read_csv(uploaded_file, header=None).values.tolist()
        parsed = clean_and_structure_table(raw_rows, is_bc=True)
        if not parsed.empty:
            parsed["Vendor_Code"] = extract_vendor_code(uploaded_file.name) or ""
            frames.append(parsed)
    elif name.endswith((".xlsx", ".xls", ".xlsm", ".ods")):
        xls = pd.ExcelFile(uploaded_file)
        code_sheets = [s for s in xls.sheet_names if extract_vendor_code(s)]
        sheets = code_sheets or [max(xls.sheet_names, key=lambda s: len(xls.parse(s, header=None)))]
        for sheet in sheets:
            raw_rows = xls.parse(sheet, header=None).values.tolist()
            parsed = clean_and_structure_table(raw_rows, is_bc=True)
            if not parsed.empty:
                parsed["Vendor_Code"] = extract_vendor_code(sheet) or ""
                frames.append(parsed)
    elif name.endswith(".pdf"):
        for v_code, raw_rows in extract_pdf_vendor_sections(uploaded_file).items():
            parsed = clean_and_structure_table(raw_rows, is_bc=True)
            if not parsed.empty:
                parsed["Vendor_Code"] = v_code if v_code != "VENDOR" else ""
                frames.append(parsed)

    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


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


def clean_and_structure_table(raw_rows, is_bc=False):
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
        "trans",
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
        re.sub(r"\s+", " ", str(c)).strip() if pd.notna(c) and str(c).strip() != "" else f"Col_{i}"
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

    for idx_c, col in enumerate(df.columns):
        if str(col).upper() == "SUMMARY" and idx_c >= 6:
            df = df.iloc[:, :idx_c]
            break

    col_map = {}
    for col in df.columns:
        cl = re.sub(r"\s+", " ", col.lower()).strip()
        if cl in ("vendor no.", "vendor no", "vendor code", "creditor no.", "creditor no") and "vendor_code" not in col_map:
            col_map["vendor_code"] = col
        elif cl in ("posting date", "posting date (lcy)", "inv.date", "inv date", "invoice date") and "post_date" not in col_map:
            col_map["post_date"] = col
        elif cl in ("document date", "document date (lcy)", "doc. date", "doc date") and "doc_date" not in col_map:
            col_map["doc_date"] = col
        elif "date" in cl and "due" not in cl and "vat" not in cl and "disc" not in cl and "clear" not in cl and "issue" not in cl and "date" not in col_map:
            col_map["date"] = col
        elif cl in ("external document no.", "external doc. no.", "external document no") or ("payment ref" in cl or "reference/assignment" in cl):
            if "ext_ref" not in col_map:
                col_map["ext_ref"] = col
        elif cl in ("document type", "trans type", "doc type", "doc. type", "type", "key", "code") and "doc_type" not in col_map:
            col_map["doc_type"] = col
        elif any(k in cl for k in ["narrative", "assignment", "description", "details", "particular", "notes"]) and "desc" not in col_map:
            col_map["desc"] = col
        elif any(k in cl for k in ["doc", "ref", "voucher", "invoice", "no."]) and "vat" not in cl and "wht" not in cl and "vendor" not in cl and "entry" not in cl and "ref" not in col_map:
            col_map["ref"] = col
        elif any(k in cl for k in ["desc", "detail", "particular", "narration", "category", "assignment", "notes"]) and "desc" not in col_map:
            col_map["desc"] = col
        elif "debit" in cl and not any(k in cl for k in ["balance", "vat", "wht", "budget"]) and "debit" not in col_map:
            col_map["debit"] = col
        elif "credit" in cl and not any(k in cl for k in ["balance", "vat", "wht", "budget"]) and "credit" not in col_map:
            col_map["credit"] = col
        elif (cl == "amount" or any(k in cl for k in ["signed amount", "net amount", "net movement", "signed movement", "original amount"])) and "amount" not in col_map:
            col_map["amount"] = col
        elif any(k in cl for k in ["outstanding", "open amount", "balance", "closing bal", "running bal", "statement running bal"]):
            if "balance" not in col_map or any(k in cl for k in ["closing", "running", "statement balance"]):
                col_map["balance"] = col

    norm = pd.DataFrame()

    if "vendor_code" in col_map:
        norm["Vendor_Code"] = df[col_map["vendor_code"]].fillna("").astype(str).str.strip().str.upper()
    else:
        norm["Vendor_Code"] = ""

    if is_bc and "doc_date" in col_map and "post_date" in col_map:
        d_doc = pd.to_datetime(df[col_map["doc_date"]], errors="coerce", dayfirst=True)
        d_post = pd.to_datetime(df[col_map["post_date"]], errors="coerce", dayfirst=True)
        norm["Date"] = d_doc.fillna(d_post)
        norm["Posting_Date"] = d_post
    elif not is_bc and "date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce", dayfirst=True)
        norm["Posting_Date"] = norm["Date"]
    elif "doc_date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["doc_date"]], errors="coerce", dayfirst=True)
        norm["Posting_Date"] = norm["Date"]
    elif "post_date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["post_date"]], errors="coerce", dayfirst=True)
        norm["Posting_Date"] = norm["Date"]
    elif "date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce", dayfirst=True)
        norm["Posting_Date"] = norm["Date"]
    else:
        norm["Date"] = pd.NaT
        norm["Posting_Date"] = pd.NaT

    if "ext_ref" in col_map and "ref" in col_map:
        ext_vals = df[col_map["ext_ref"]].fillna("").astype(str).str.strip()
        doc_vals = df[col_map["ref"]].fillna("").astype(str).str.strip()
        norm["Reference"] = ext_vals.where(ext_vals != "", doc_vals)
        norm["BC_Doc_No"] = doc_vals
    elif "ref" in col_map:
        norm["Reference"] = df[col_map["ref"]].fillna("").astype(str).str.strip()
        norm["BC_Doc_No"] = norm["Reference"]
    else:
        norm["Reference"] = ""
        norm["BC_Doc_No"] = ""

    doc_type_s = df[col_map["doc_type"]].fillna("").astype(str).str.strip() if "doc_type" in col_map else pd.Series([""] * len(df), index=df.index)
    desc_s = df[col_map["desc"]].fillna("").astype(str).str.strip() if "desc" in col_map else pd.Series([""] * len(df), index=df.index)
    norm["Doc_Type"] = doc_type_s
    norm["Description"] = (doc_type_s + " - " + desc_s).str.strip(" -")
    if "date" in col_map:
        raw_date_text = df[col_map["date"]].fillna("").astype(str)
        opening_label = raw_date_text.str.contains("OPENING|INITIAL BALANCE|BALANCE B/F|BALANCE B/D|BROUGHT FORWARD", case=False, regex=True, na=False)
        norm.loc[opening_label, "Description"] = (norm.loc[opening_label, "Description"] + " - " + raw_date_text[opening_label]).str.strip(" -")

    if "debit" in col_map and "credit" in col_map:
        d_raw = clean_num(df[col_map["debit"]])
        c_raw = clean_num(df[col_map["credit"]])
        if is_bc:
            norm["Debit"] = c_raw.abs()
            norm["Credit"] = d_raw.abs()
        else:
            norm["Debit"] = d_raw.abs()
            norm["Credit"] = c_raw.abs()
    elif "amount" in col_map:
        amt = clean_num(df[col_map["amount"]])
        if is_bc:
            norm["Debit"] = amt.apply(lambda x: abs(x) if x < 0 else 0.0)
            norm["Credit"] = amt.apply(lambda x: x if x > 0 else 0.0)
        else:
            norm["Debit"] = amt.apply(lambda x: x if x > 0 else 0.0)
            norm["Credit"] = amt.apply(lambda x: abs(x) if x < 0 else 0.0)
    else:
        return pd.DataFrame()

    norm["Stmt_Balance"] = clean_num(df[col_map["balance"]]) if "balance" in col_map else 0.0
    if "balance" in col_map:
        balance_header = re.sub(r"\s+", " ", col_map["balance"].lower()).strip()
        if "outstanding" in balance_header or "open item" in balance_header or "open amount" in balance_header:
            norm["Balance_Basis"] = "Open-item balance"
        else:
            norm["Balance_Basis"] = "Running balance"
    else:
        norm["Balance_Basis"] = "Not provided"

    norm = norm[~norm["Reference"].str.contains("TOTAL|CLOSING|AGING|CURRENT|PAGE", case=False, na=False)]
    norm = norm[~norm["Description"].str.contains("TOTAL|CLOSING|AGING REPORT", case=False, na=False)]

    # PDF statement footers sometimes put the final balance in a debit/credit
    # cell with no transaction date, type or document number. It is a control
    # total, not a posting; treating it as an invoice materially overstates AP.
    has_identity = (
        norm["Reference"].fillna("").astype(str).str.strip().ne("")
        | norm["Date"].notna()
        | norm["Doc_Type"].fillna("").astype(str).str.strip().ne("")
        | norm["Description"].fillna("").astype(str).str.strip().ne("")
    )
    footer_balances = norm.loc[~has_identity, "Stmt_Balance"]
    footer_balances = footer_balances[footer_balances.abs() > 0.005]
    source_alternate_close = float(abs(footer_balances.iloc[-1])) if not footer_balances.empty else None
    norm = norm[has_identity].copy()
    if "balance" in col_map:
        if "outstanding" in balance_header or "open item" in balance_header or "open amount" in balance_header:
            source_closing = float(norm["Stmt_Balance"].sum())
        else:
            meaningful_balance = norm["Stmt_Balance"]
            source_closing = float(abs(meaningful_balance.iloc[-1])) if not meaningful_balance.empty else None
    else:
        source_closing = None
    if source_closing is not None and source_alternate_close is not None and abs(source_closing - source_alternate_close) <= 0.01:
        source_alternate_close = None
    norm["Source_Closing"] = source_closing
    norm["Source_Alternate_Closing"] = source_alternate_close

    is_open = (norm["Reference"] + " " + norm["Description"] + " " + norm["Doc_Type"]).str.contains("OPENING|B/F|B/D|BBF|BROUGHT FORWARD|INITIAL", case=False, na=False)
    norm = norm[(norm["Debit"] != 0) | (norm["Credit"] != 0) | is_open].copy()

    is_open = (norm["Reference"] + " " + norm["Description"] + " " + norm["Doc_Type"]).str.contains("OPENING|B/F|B/D|BBF|BROUGHT FORWARD|INITIAL", case=False, na=False)
    for idx, r in norm[is_open].iterrows():
        if r["Debit"] == 0 and r["Credit"] == 0 and r["Stmt_Balance"] != 0:
            if is_bc:
                if r["Stmt_Balance"] > 0:
                    norm.at[idx, "Credit"] = abs(r["Stmt_Balance"])
                else:
                    norm.at[idx, "Debit"] = abs(r["Stmt_Balance"])
            else:
                if r["Stmt_Balance"] > 0:
                    norm.at[idx, "Debit"] = abs(r["Stmt_Balance"])
                else:
                    norm.at[idx, "Credit"] = abs(r["Stmt_Balance"])

    norm["Category"] = norm.apply(classify_transaction, axis=1)
    norm["Clean_Ref"] = norm["Reference"].apply(normalize_ref)
    return norm.reset_index(drop=True)


def classify_transaction(row):
    text = f"{row['Doc_Type']} {row['Reference']} {row['Description']}".upper()
    if any(k in text for k in ["OPENING", "B/F", "B/D", "BBF", "BROUGHT FORWARD", "INITIAL"]):
        return "BAL B/D"
    if any(k in text for k in ["WHT", "WHVAT", "WITHHOLDING", "KRA VAT", "VAT WITHHELD"]):
        return "Withholding vat"
    if any(k in text for k in ["CREDIT MEMO", "CREDIT NOTE", "CN", "CRN", "RETURN", "RTN", "REBATE", "PROMO", "DISCOUNT", "RINV"]):
        return "Credit notes"
    if any(
        k in text
        for k in ["PAYMENT", "PAY", "PYMT", "CHQ", "CHEQUE", "RECEIPT", "RC", "RTGS", "EFT", "BANK", "DZ", "DEPOSIT", "BREC", "PJ-A"]
    ):
        return "Amount paid"
    if row["Debit"] > 0:
        return "Amount invoiced"
    if row["Credit"] > 0:
        return "Credit notes"
    return "Other"


def normalize_ref(ref_str):
    s = str(ref_str).strip().upper()
    if not s:
        return ""
    # Keep prefixes as part of the key; reducing references to digits creates
    # false matches between unrelated invoice, payment and credit-note series.
    return re.sub(r"[^A-Z0-9]", "", s)


def run_reconciliation(bc_df, vendor_df, mode="Full Year (FY)", fy_start=None, fy_end=None, amt_tolerance=1.0):
    bc = bc_df.copy()
    vnd = vendor_df.copy()

    bc_source_close = bc["Source_Closing"].dropna().iloc[0] if "Source_Closing" in bc and bc["Source_Closing"].notna().any() else None
    vnd_source_close = vnd["Source_Closing"].dropna().iloc[0] if "Source_Closing" in vnd and vnd["Source_Closing"].notna().any() else None
    bc_alternate_close = bc["Source_Alternate_Closing"].dropna().iloc[0] if "Source_Alternate_Closing" in bc and bc["Source_Alternate_Closing"].notna().any() else None
    vnd_alternate_close = vnd["Source_Alternate_Closing"].dropna().iloc[0] if "Source_Alternate_Closing" in vnd and vnd["Source_Alternate_Closing"].notna().any() else None

    bc_open_rows = bc[bc["Category"] == "BAL B/D"]
    vnd_open_rows = vnd[vnd["Category"] == "BAL B/D"]

    bc_open = bc_open_rows["Debit"].sum() - bc_open_rows["Credit"].sum()
    vnd_open = vnd_open_rows["Debit"].sum() - vnd_open_rows["Credit"].sum()

    bc = bc[bc["Category"] != "BAL B/D"].copy()
    vnd = vnd[vnd["Category"] != "BAL B/D"].copy()

    if mode == "Full Year (FY)" and fy_start and fy_end:
        fy_start = pd.to_datetime(fy_start)
        fy_end = pd.to_datetime(fy_end)

        bc_prior = bc[bc["Posting_Date"] < fy_start]
        vnd_prior = vnd[vnd["Date"] < fy_start]

        bc_open += bc_prior["Debit"].sum() - bc_prior["Credit"].sum()
        vnd_open += vnd_prior["Debit"].sum() - vnd_prior["Credit"].sum()

        bc = bc[(bc["Posting_Date"] >= fy_start) & (bc["Posting_Date"] <= fy_end)].copy()
        vnd = vnd[(vnd["Date"] >= fy_start) & (vnd["Date"] <= fy_end)].copy()

    bc_reported_open = bc_open
    vnd_reported_open = vnd_open
    bc_inferred_open = 0.0
    vnd_inferred_open = 0.0

    def infer_opening_from_running_balance(frame, current_open, source_close, date_col):
        if source_close is None or frame.empty or "Balance_Basis" not in frame:
            return 0.0
        if not frame["Balance_Basis"].eq("Running balance").all():
            return 0.0
        dates = pd.to_datetime(frame[date_col], errors="coerce")
        # An inferred opening is safe only when every row in this report period
        # has a usable date and the source ends inside the selected period.
        if dates.isna().any() or (mode == "Full Year (FY)" and fy_end and dates.max() > pd.to_datetime(fy_end)):
            return 0.0
        if abs(current_open) > amt_tolerance:
            return 0.0
        movement = float(frame["Debit"].sum() - frame["Credit"].sum())
        return float(source_close - current_open - movement)

    if mode == "Full Year (FY)" and fy_start and fy_end:
        bc_inferred_open = infer_opening_from_running_balance(bc, bc_open, bc_source_close, "Posting_Date")
        vnd_inferred_open = infer_opening_from_running_balance(vnd, vnd_open, vnd_source_close, "Date")
        bc_open += bc_inferred_open
        vnd_open += vnd_inferred_open

    bc["Matched"] = False
    vnd["Status"] = "UNMATCHED - NO CANDIDATE"
    vnd["Matched_BC_Ref"] = ""
    vnd["Match_Basis"] = ""

    # First use unique exact document references plus amount/category.
    for v_idx, v_row in vnd.iterrows():
        v_is_debit = v_row["Debit"] > 0
        v_amt = v_row["Debit"] if v_is_debit else v_row["Credit"]
        category = v_row["Category"]
        candidates = bc[
            (~bc["Matched"])
            & (bc["Category"] == category)
            & (((bc["Debit"] - v_amt).abs() <= amt_tolerance) if v_is_debit else ((bc["Credit"] - v_amt).abs() <= amt_tolerance))
        ].copy()
        if candidates.empty:
            continue

        exact = candidates[(v_row["Clean_Ref"] != "") & (candidates["Clean_Ref"] == v_row["Clean_Ref"])]
        if len(exact) == 1:
            best_idx = exact.index[0]
            bc.at[best_idx, "Matched"] = True
            vnd.at[v_idx, "Status"] = "MATCHED"
            vnd.at[v_idx, "Match_Basis"] = "Exact reference and amount"
            vnd.at[v_idx, "Matched_BC_Ref"] = f"{bc.at[best_idx, 'BC_Doc_No']} ({bc.at[best_idx, 'Reference']})"

    # Then accept only mutually unique nearest-date candidates. This prevents
    # an early row from taking the correct match away from a later exact-date row.
    while True:
        remaining_v = vnd[vnd["Status"] == "UNMATCHED - NO CANDIDATE"]
        remaining_b = bc[~bc["Matched"]]
        proposals = []
        candidate_gaps = {}
        for v_idx, v_row in remaining_v.iterrows():
            if pd.isna(v_row["Date"]):
                continue
            debit_side = v_row["Debit"] > 0
            amount = v_row["Debit"] if debit_side else v_row["Credit"]
            cand = remaining_b[
                (remaining_b["Category"] == v_row["Category"])
                & (((remaining_b["Debit"] - amount).abs() <= amt_tolerance) if debit_side else ((remaining_b["Credit"] - amount).abs() <= amt_tolerance))
                & remaining_b["Date"].notna()
            ].copy()
            if cand.empty:
                continue
            cand["DayDiff"] = (cand["Date"] - v_row["Date"]).abs().dt.days
            cand = cand[cand["DayDiff"] <= 45]
            if cand.empty:
                continue
            for b_idx, b_row in cand.iterrows():
                candidate_gaps.setdefault(b_idx, []).append((v_idx, int(b_row["DayDiff"])))
            min_gap = cand["DayDiff"].min()
            nearest = cand[cand["DayDiff"] == min_gap]
            if len(nearest) == 1:
                proposals.append((v_idx, nearest.index[0], int(min_gap)))

        accepted = []
        for v_idx, b_idx, day_gap in proposals:
            competitors = candidate_gaps.get(b_idx, [])
            best_gap = min((gap for _, gap in competitors), default=None)
            closest_suppliers = [idx for idx, gap in competitors if gap == best_gap]
            if closest_suppliers == [v_idx]:
                accepted.append((v_idx, b_idx, day_gap))
        if not accepted:
            break
        for v_idx, b_idx, day_gap in accepted:
            if vnd.at[v_idx, "Status"] != "UNMATCHED - NO CANDIDATE" or bc.at[b_idx, "Matched"]:
                continue
            bc.at[b_idx, "Matched"] = True
            vnd.at[v_idx, "Status"] = "MATCHED"
            vnd.at[v_idx, "Match_Basis"] = f"Unique same-category/amount match; date gap {day_gap} day(s)"
            vnd.at[v_idx, "Matched_BC_Ref"] = f"{bc.at[b_idx, 'BC_Doc_No']} ({bc.at[b_idx, 'Reference']})"

    for v_idx, v_row in vnd[vnd["Status"] == "UNMATCHED - NO CANDIDATE"].iterrows():
        if pd.isna(v_row["Date"]):
            continue
        debit_side = v_row["Debit"] > 0
        amount = v_row["Debit"] if debit_side else v_row["Credit"]
        candidates = bc[
            (~bc["Matched"])
            & (bc["Category"] == v_row["Category"])
            & (((bc["Debit"] - amount).abs() <= amt_tolerance) if debit_side else ((bc["Credit"] - amount).abs() <= amt_tolerance))
            & bc["Date"].notna()
        ].copy()
        if not candidates.empty:
            candidates["DayDiff"] = (candidates["Date"] - v_row["Date"]).abs().dt.days
            beyond_window = candidates[candidates["DayDiff"] > 45]
            if not beyond_window.empty:
                vnd.at[v_idx, "Status"] = "REVIEW - DATE OUTSIDE MATCH WINDOW"
                vnd.at[v_idx, "Match_Basis"] = f"Same amount/category candidate(s); nearest is {int(beyond_window['DayDiff'].min())} days away"
            elif len(candidates) > 1:
                vnd.at[v_idx, "Status"] = "REVIEW - AMBIGUOUS MATCH"
                vnd.at[v_idx, "Match_Basis"] = f"{len(candidates)} same-amount candidates; manual selection required"

    omitted_in_bc = vnd[vnd["Status"] != "MATCHED"].copy()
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
            "JAZA": bc_reported_open,
            "VENDOR": vnd_reported_open,
            "VARIANCE": bc_reported_open - vnd_reported_open,
            "Supplier Unmatched Net": 0.0,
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
                "Supplier Unmatched Net": not_booked_val,
            }
        )

    summary_rows.append({
        "SUMMARY": "Opening balance inferred from source running balance",
        "JAZA": bc_inferred_open,
        "VENDOR": vnd_inferred_open,
        "VARIANCE": bc_inferred_open - vnd_inferred_open,
        "Supplier Unmatched Net": 0.0,
    })

    # Keep the movement roll-forward visible, and separately reconcile it to
    # the source's stated close/open-item total when that amount was supplied.
    movement_bc_close = bc_open + bc["Debit"].sum() - bc["Credit"].sum()
    movement_vnd_close = vnd_open + vnd["Debit"].sum() - vnd["Credit"].sum()
    source_control_bc = (bc_source_close - movement_bc_close) if bc_source_close is not None else 0.0
    source_control_vnd = (vnd_source_close - movement_vnd_close) if vnd_source_close is not None else 0.0
    if abs(source_control_bc) <= amt_tolerance:
        source_control_bc = 0.0
    if abs(source_control_vnd) <= amt_tolerance:
        source_control_vnd = 0.0
    summary_rows.append({
        "SUMMARY": "Source balance vs transaction roll-forward",
        "JAZA": source_control_bc,
        "VENDOR": source_control_vnd,
        "VARIANCE": source_control_bc - source_control_vnd,
        "Supplier Unmatched Net": 0.0,
    })

    summary_df = pd.DataFrame(summary_rows)
    closing_row = pd.DataFrame(
        [
            {
                "SUMMARY": "Closing Balance",
                "JAZA": bc_source_close if bc_source_close is not None else summary_df["JAZA"].sum(),
                "VENDOR": vnd_source_close if vnd_source_close is not None else summary_df["VENDOR"].sum(),
                "VARIANCE": (bc_source_close if bc_source_close is not None else summary_df["JAZA"].sum()) - (vnd_source_close if vnd_source_close is not None else summary_df["VENDOR"].sum()),
                "Supplier Unmatched Net": summary_df["Supplier Unmatched Net"].sum(),
            }
        ]
    )
    summary_df = pd.concat([summary_df, closing_row], ignore_index=True)
    summary_df.attrs["source_alternates"] = {
        "Business Central": bc_alternate_close,
        "Supplier Statement": vnd_alternate_close,
        "selected_source_closes": {"Business Central": bc_source_close, "Supplier Statement": vnd_source_close},
        "availability": {"Business Central": bc_source_close is not None, "Supplier Statement": vnd_source_close is not None},
    }

    return summary_df, omitted_in_bc, unmatched_in_bc, vnd


def generate_audit_excel(vendor_code, vendor_name, mode, summary_df, omitted_df, unmatched_bc_df, full_recon_df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        header_fmt = workbook.add_format({"bold": True, "bg_color": "#1B263B", "font_color": "white", "border": 1, "align": "center"})
        num_fmt = workbook.add_format({"num_format": "#,##0.00", "border": 1})
        bold_fmt = workbook.add_format({"bold": True, "border": 1})
        total_fmt = workbook.add_format({"bold": True, "num_format": "#,##0.00", "top": 1, "bottom": 6, "bg_color": "#F0F4F8"})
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
                    ws1.write(row_num + 5, col_num, val, total_fmt if is_last else workbook.add_format({"bold": True, "border": 1}))
                else:
                    ws1.write(row_num + 5, col_num, val, total_fmt if is_last else num_fmt)

        ws1.set_column("A:A", 42)
        ws1.set_column("B:E", 19)

        omitted_df.to_excel(writer, sheet_name="Supplier Only - Review", index=False)
        unmatched_bc_df.to_excel(writer, sheet_name="BC Only - Review", index=False)
        full_recon_df.to_excel(writer, sheet_name="Full Line-by-Line Trail", index=False)

        # A formula-backed control schedule lets a reviewer trace the source
        # closes to the movement roll-forward and see any inconsistency in the
        # supplier's own source data instead of mistaking it for a recon item.
        check = workbook.add_worksheet("Source Balance Check")
        check.write("A1", "SOURCE BALANCE AND MOVEMENT CHECK", title_fmt)
        check.write("A2", "This schedule separates each source statement's reported balance from its transaction roll-forward.")
        columns = ["Line Item", "Business Central", "Supplier Statement", "Difference (BC - Supplier)", "Explanation"]
        for col, label in enumerate(columns):
            check.write(3, col, label, header_fmt)
        label_to_row = {str(r["SUMMARY"]): i for i, r in summary_df.iterrows()}
        source_lines = [
            ("Opening balance", "BAL B/D", "Opening balance in each source"),
            ("Invoices", "Amount invoiced", "Debits added to supplier payable"),
            ("Payments", "Amount paid", "Payments reduce supplier payable"),
            ("Credit notes", "Credit notes", "Credits reduce supplier payable"),
        ("Withholding tax", "Withholding vat", "Withholding classified separately where detected"),
        ("Inferred opening balance", "Opening balance inferred from source running balance", "Derived as source closing balance less listed movements when dates cover the report period and no opening amount was provided"),
        ]
        for row_idx, (label, key, note) in enumerate(source_lines, start=4):
            src = summary_df.iloc[label_to_row[key]]
            check.write(row_idx, 0, label)
            check.write_number(row_idx, 1, float(src["JAZA"]))
            check.write_number(row_idx, 2, float(src["VENDOR"]))
            check.write_formula(row_idx, 3, f"=B{row_idx+1}-C{row_idx+1}", num_fmt)
            check.write(row_idx, 4, note)

        movement_row = 10
        check.write(movement_row, 0, "Closing balance from transaction roll-forward", bold_fmt)
        check.write_formula(movement_row, 1, "=SUM(B5:B10)", total_fmt)
        check.write_formula(movement_row, 2, "=SUM(C5:C10)", total_fmt)
        check.write_formula(movement_row, 3, "=B11-C11", total_fmt)
        check.write(movement_row, 4, "Opening balance plus invoices, less payments, credit notes and withholding")

        close = summary_df[summary_df["SUMMARY"] == "Closing Balance"].iloc[0]
        reported_row = 11
        check.write(reported_row, 0, "Closing balance per source", bold_fmt)
        availability = summary_df.attrs.get("source_alternates", {}).get("availability", {})
        if availability.get("Business Central", False):
            check.write_number(reported_row, 1, float(close["JAZA"]))
        else:
            check.write(reported_row, 1, "Not provided")
        if availability.get("Supplier Statement", False):
            check.write_number(reported_row, 2, float(close["VENDOR"]))
        else:
            check.write(reported_row, 2, "Not provided")
        check.write_formula(reported_row, 3, f"=IF(AND(ISNUMBER(B{reported_row+1}),ISNUMBER(C{reported_row+1})),B{reported_row+1}-C{reported_row+1},\"\")", num_fmt)
        check.write(reported_row, 4, "BC running balance; supplier open-item balances summed when supplied. Blank means the source did not provide a closing balance.")

        difference = summary_df[summary_df["SUMMARY"] == "Source balance vs transaction roll-forward"].iloc[0]
        control_row = 12
        check.write(control_row, 0, "Source close less movement-calculated close", bold_fmt)
        if availability.get("Business Central", False):
            check.write_number(control_row, 1, float(difference["JAZA"]))
        else:
            check.write(control_row, 1, "Not provided")
        if availability.get("Supplier Statement", False):
            check.write_number(control_row, 2, float(difference["VENDOR"]))
        else:
            check.write(control_row, 2, "Not provided")
        check.write_formula(control_row, 3, f"=IF(AND(ISNUMBER(B{control_row+1}),ISNUMBER(C{control_row+1})),B{control_row+1}-C{control_row+1},\"\")", total_fmt)
        check.write(control_row, 4, "Non-zero supplier amount means its stated/open-item balance does not roll from listed transactions")
        alternates = summary_df.attrs.get("source_alternates", {})
        alternate_row = 13
        check.write(alternate_row, 0, "Additional source footer/formula balance", bold_fmt)
        alt_bc = alternates.get("Business Central")
        alt_vnd = alternates.get("Supplier Statement")
        if alt_bc is not None:
            check.write_number(alternate_row, 1, float(alt_bc))
        if alt_vnd is not None:
            check.write_number(alternate_row, 2, float(alt_vnd))
        check.write_formula(alternate_row, 3, f"=B{alternate_row+1}-C{alternate_row+1}", num_fmt)
        check.write(alternate_row, 4, "A second balance amount found outside identified transaction rows; compare with the selected source close above")
        check.set_column("A:A", 42)
        check.set_column("B:D", 24)
        check.set_column("E:E", 76)
        check.freeze_panes(4, 1)

        bridge = workbook.add_worksheet("Reconciliation Bridge")
        bridge.write("A1", "ITEMIZED RECONCILIATION BRIDGE", title_fmt)
        bridge.write("A2", "Unmatched items are provisional reconciling items. Confirm each item and source balance difference before final approval.")
        for col, label in enumerate(["Bridge item", "Source document references", "Adjustment (KES)", "How calculated"]):
            bridge.write(3, col, label, header_fmt)

        def refs_for(df, category, amount_col):
            if df.empty or "Category" not in df:
                return "None"
            rows = df[df["Category"] == category]
            refs = [str(x).replace("\n", "").strip() for x in rows["Reference"] if str(x).strip()]
            return ", ".join(refs) if refs else "None"

        from xlsxwriter.utility import xl_col_to_name
        sup_cols = list(omitted_df.columns)
        bc_cols = list(unmatched_bc_df.columns)
        sup_debit = xl_col_to_name(sup_cols.index("Debit"))
        sup_credit = xl_col_to_name(sup_cols.index("Credit"))
        sup_cat = xl_col_to_name(sup_cols.index("Category"))
        bc_debit = xl_col_to_name(bc_cols.index("Debit"))
        bc_credit = xl_col_to_name(bc_cols.index("Credit"))
        bc_cat = xl_col_to_name(bc_cols.index("Category"))

        bc_close_available = availability.get("Business Central", False)
        supplier_close_available = availability.get("Supplier Statement", False)
        base_formula = "='Source Balance Check'!B12" if bc_close_available else "='Source Balance Check'!B11"
        base_label = "BC closing balance per source" if bc_close_available else "BC closing balance calculated from listed movements"
        bridge_rows = [
            (base_label, "Source Balance Check", base_formula, "Opening balance plus ledger postings; uses source close when provided"),
            ("Less: unmatched BC invoices", refs_for(unmatched_bc_df, "Amount invoiced", "Debit"), f"=-SUMIFS('BC Only - Review'!${bc_debit}:${bc_debit},'BC Only - Review'!${bc_cat}:${bc_cat},\"Amount invoiced\")", "Remove invoices appearing in BC but not matched to the supplier statement"),
            ("Add: unmatched BC payments", refs_for(unmatched_bc_df, "Amount paid", "Credit"), f"=SUMIFS('BC Only - Review'!${bc_credit}:${bc_credit},'BC Only - Review'!${bc_cat}:${bc_cat},\"Amount paid\")", "Add back payments appearing in BC but not matched to the supplier statement"),
            ("Add: unmatched supplier invoices", refs_for(omitted_df, "Amount invoiced", "Debit"), f"=SUMIFS('Supplier Only - Review'!${sup_debit}:${sup_debit},'Supplier Only - Review'!${sup_cat}:${sup_cat},\"Amount invoiced\")", "Add invoices appearing on the supplier statement but not matched to BC"),
            ("Less: unmatched supplier payments", refs_for(omitted_df, "Amount paid", "Credit"), f"=-SUMIFS('Supplier Only - Review'!${sup_credit}:${sup_credit},'Supplier Only - Review'!${sup_cat}:${sup_cat},\"Amount paid\")", "Deduct supplier payments not matched to BC"),
            ("Less: unmatched supplier credit notes", refs_for(omitted_df, "Credit notes", "Credit"), f"=-SUMIFS('Supplier Only - Review'!${sup_credit}:${sup_credit},'Supplier Only - Review'!${sup_cat}:${sup_cat},\"Credit notes\")", "Deduct supplier credit notes not matched to BC"),
            ("Opening balance difference", "See Source Balance Check", "='Source Balance Check'!C5+'Source Balance Check'!C10-'Source Balance Check'!B5-'Source Balance Check'!B10", "Replace the BC opening balance with the supplier opening balance, including any inferred amounts"),
            ("Source statement control difference", "See Source Balance Check", "=IF(ISNUMBER('Source Balance Check'!C13),'Source Balance Check'!C13,0)-IF(ISNUMBER('Source Balance Check'!B13),'Source Balance Check'!B13,0)", "Adjust for the supplier source close not rolling from its listed transactions"),
        ]
        for row_idx, (label, refs, formula, explanation) in enumerate(bridge_rows, start=4):
            bridge.write(row_idx, 0, label, bold_fmt if row_idx == 4 else None)
            bridge.write(row_idx, 1, refs)
            bridge.write_formula(row_idx, 2, formula, num_fmt if row_idx != 4 else total_fmt)
            bridge.write(row_idx, 3, explanation)
        bridge.write(12, 0, "Computed supplier closing balance", total_fmt)
        bridge.write(12, 1, "Calculated from the BC close and the itemized adjustments above")
        bridge.write_formula(12, 2, "=SUM(C5:C12)", total_fmt)
        bridge.write(12, 3, "Compare to the supplier closing balance in Source Balance Check")
        bridge.write(13, 0, "Closing balance variance (BC less supplier)", total_fmt)
        bridge.write(13, 2, "=C5-C13", total_fmt)
        bridge.write(13, 3, "Should equal the closing balance variance on Reconciliation Summary")
        bridge.set_column("A:A", 40)
        bridge.set_column("B:B", 72)
        bridge.set_column("C:C", 22)
        bridge.set_column("D:D", 76)
        bridge.freeze_panes(4, 0)

    return output.getvalue()


def generate_batch_audit_excel(batch_results, mode):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        header_fmt = workbook.add_format({"bold": True, "bg_color": "#1B263B", "font_color": "white", "border": 1, "align": "center"})
        num_fmt = workbook.add_format({"num_format": "#,##0.00", "border": 1})
        bold_fmt = workbook.add_format({"bold": True, "border": 1})
        total_fmt = workbook.add_format({"bold": True, "num_format": "#,##0.00", "top": 1, "bottom": 6, "bg_color": "#F0F4F8"})
        title_fmt = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#1B263B"})
        sub_fmt = workbook.add_format({"bold": True, "font_size": 11, "font_color": "#0E7C66"})

        master_rows = []
        for v_code, res in batch_results.items():
            s_df = res["summary_df"]
            closing = s_df[s_df["SUMMARY"] == "Closing Balance"].iloc[0]
            source_control = s_df[s_df["SUMMARY"] == "Source balance vs transaction roll-forward"].iloc[0]
            source_alternates = s_df.attrs.get("source_alternates", {})
            availability = source_alternates.get("availability", {})
            master_rows.append(
                {
                    "Vendor Code": v_code,
                    "Vendor Name": res["name"],
                    "Jaza BC Closing": closing["JAZA"],
                    "Vendor SOA Closing": closing["VENDOR"],
                    "Total Variance": closing["VARIANCE"],
                    "Supplier Unmatched Net": closing["Supplier Unmatched Net"],
                    "Omitted Items Count": len(res["omitted_df"]),
                    "Source Check Difference": source_control["VARIANCE"],
                    "Supplier Alternate Source Balance": source_alternates.get("Supplier Statement"),
                    "Source Closes Provided": f"BC: {'Yes' if availability.get('Business Central') else 'No'}; Supplier: {'Yes' if availability.get('Supplier Statement') else 'No'}",
                }
            )
        master_df = pd.DataFrame(master_rows)

        ws_master = workbook.add_worksheet("MASTER SUMMARY")
        ws_master.write("A1", "MASTER SUPPLIER RECONCILIATION SUMMARY", title_fmt)
        ws_master.write("A2", f"Mode: {mode} | Vendors Reconciled: {len(batch_results)} | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")

        for col_num, col_name in enumerate(master_df.columns):
            ws_master.write(4, col_num, col_name, header_fmt)
        for row_num, row_data in master_df.iterrows():
            for col_num, val in enumerate(row_data):
                if pd.isna(val):
                    ws_master.write_blank(row_num + 5, col_num, None, num_fmt)
                elif col_num in (0, 1):
                    ws_master.write(row_num + 5, col_num, val, bold_fmt)
                elif col_num == 6:
                    ws_master.write(row_num + 5, col_num, val, workbook.add_format({"border": 1, "align": "center"}))
                else:
                    ws_master.write(row_num + 5, col_num, val, num_fmt)

        ws_master.set_column("A:A", 14)
        ws_master.set_column("B:B", 34)
        ws_master.set_column("C:H", 22)
        ws_master.set_column("I:I", 30)

        all_omitted = []
        for v_code, res in batch_results.items():
            if not res["omitted_df"].empty:
                temp_o = res["omitted_df"].copy()
                temp_o["Vendor_Code"] = v_code
                temp_o["Vendor_Name"] = res["name"]
                leading = ["Vendor_Code", "Vendor_Name"]
                temp_o = temp_o[leading + [c for c in temp_o.columns if c not in leading]]
                all_omitted.append(temp_o)
        if all_omitted:
            pd.concat(all_omitted, ignore_index=True).to_excel(writer, sheet_name="ALL SUPPLIER REVIEW", index=False)

        for v_code, res in batch_results.items():
            tab_name = f"{v_code}"[:31]
            ws = workbook.add_worksheet(tab_name)
            ws.write("A1", f"{v_code} — {res['name']}", title_fmt)
            ws.write("A2", f"Mode: {mode}")

            s_df = res["summary_df"]
            for c_idx, c_name in enumerate(s_df.columns):
                ws.write(3, c_idx, c_name, header_fmt)
            for r_idx, r_data in s_df.iterrows():
                is_last = r_idx == len(s_df) - 1
                for c_idx, val in enumerate(r_data):
                    if c_idx == 0:
                        ws.write(r_idx + 4, c_idx, val, total_fmt if is_last else bold_fmt)
                    else:
                        ws.write(r_idx + 4, c_idx, val, total_fmt if is_last else num_fmt)

            alt_supplier = s_df.attrs.get("source_alternates", {}).get("Supplier Statement")
            if alt_supplier is not None:
                selected_supplier = closing["VENDOR"]
                ws.write(11, 0, "Additional source footer/formula balance", bold_fmt)
                ws.write_number(11, 1, float(alt_supplier), num_fmt)
                ws.write(11, 2, f"Selected source close above: {float(selected_supplier):,.2f}; investigate this difference")

            start_row = 12
            ws.write(start_row, 0, "ITEMIZED BRIDGE TO SUPPLIER BALANCE", sub_fmt)
            bridge_cols = ["Bridge item", "References", "Adjustment (KES)", "Calculation basis"]
            for c_idx, c_name in enumerate(bridge_cols):
                ws.write(start_row + 1, c_idx, c_name, header_fmt)
            control = s_df[s_df["SUMMARY"] == "Source balance vs transaction roll-forward"].iloc[0]
            open_row = s_df[s_df["SUMMARY"] == "BAL B/D"].iloc[0]
            inferred_row = s_df[s_df["SUMMARY"] == "Opening balance inferred from source running balance"].iloc[0]
            bc_only = res["unmatched_bc_df"]
            supplier_only = res["omitted_df"]
            items = [
                ("BC closing balance per source", "Source statement", float(closing["JAZA"]), "Starting point"),
                ("Less: unmatched BC invoices", ", ".join(bc_only.loc[bc_only.Category == "Amount invoiced", "Reference"].astype(str).str.replace("\\n", "", regex=True)), -float(bc_only.loc[bc_only.Category == "Amount invoiced", "Debit"].sum()), "BC invoice debits not matched"),
                ("Add: unmatched BC payments", ", ".join(bc_only.loc[bc_only.Category == "Amount paid", "Reference"].astype(str).str.replace("\\n", "", regex=True)), float(bc_only.loc[bc_only.Category == "Amount paid", "Credit"].sum()), "BC payments not matched"),
                ("Add: unmatched supplier invoices", ", ".join(supplier_only.loc[supplier_only.Category == "Amount invoiced", "Reference"].astype(str)), float(supplier_only.loc[supplier_only.Category == "Amount invoiced", "Debit"].sum()), "Supplier invoices not matched; review ambiguous statuses"),
                ("Less: unmatched supplier payments", ", ".join(supplier_only.loc[supplier_only.Category == "Amount paid", "Reference"].astype(str)), -float(supplier_only.loc[supplier_only.Category == "Amount paid", "Credit"].sum()), "Supplier payments not matched"),
                ("Less: unmatched supplier credit notes", ", ".join(supplier_only.loc[supplier_only.Category == "Credit notes", "Reference"].astype(str)), -float(supplier_only.loc[supplier_only.Category == "Credit notes", "Credit"].sum()), "Supplier credit notes not matched"),
                ("Reported opening balance difference", "See summary", float(open_row["VENDOR"] - open_row["JAZA"]), "Supplier reported opening balance less BC reported opening balance"),
                ("Inferred opening balance difference", "See summary", float(inferred_row["VENDOR"] - inferred_row["JAZA"]), "Running-balance opening amount inferred separately where supported"),
                ("Source statement control difference", "See summary", float(control["VENDOR"] - control["JAZA"]), "Source close less transaction roll-forward"),
            ]
            for idx, item in enumerate(items, start=start_row + 2):
                ws.write(idx, 0, item[0], bold_fmt if idx == start_row + 2 else None)
                ws.write(idx, 1, item[1])
                if idx == start_row + 2:
                    ws.write_number(idx, 2, item[2], total_fmt)
                else:
                    ws.write_number(idx, 2, item[2], num_fmt)
                ws.write(idx, 3, item[3])
            bridge_total_row = start_row + 11
            ws.write(bridge_total_row, 0, "Computed supplier closing balance", total_fmt)
            ws.write_formula(bridge_total_row, 2, f"=SUM(C{start_row+3}:C{bridge_total_row})", total_fmt)
            ws.write(bridge_total_row, 3, "Compare with the source closing balance in the summary above")

            detail_row = bridge_total_row + 2
            ws.write(detail_row, 0, f"SUPPLIER ITEMS UNMATCHED / REVIEW ({len(res['omitted_df'])} items)", sub_fmt)
            o_cols = ["Date", "Reference", "Description", "Category", "Debit", "Credit", "Status", "Matched_BC_Ref", "Match_Basis"]
            for c_idx, c_name in enumerate(o_cols):
                ws.write(detail_row + 1, c_idx, c_name, header_fmt)

            for r_idx, (_, r_data) in enumerate(res["omitted_df"].iterrows()):
                for c_idx, c_name in enumerate(o_cols):
                    val = r_data[c_name]
                    if c_name == "Date":
                        val = val.strftime("%Y-%m-%d") if pd.notna(val) else ""
                    if c_name in ("Debit", "Credit"):
                        ws.write(detail_row + 2 + r_idx, c_idx, val, num_fmt)
                    else:
                        ws.write(detail_row + 2 + r_idx, c_idx, val, workbook.add_format({"border": 1}))

            bc_row = detail_row + len(res["omitted_df"]) + 4
            ws.write(bc_row, 0, f"BC LEDGER ITEMS UNMATCHED ({len(bc_only)} items)", sub_fmt)
            bc_cols = ["Date", "Posting_Date", "Reference", "Description", "Category", "Debit", "Credit"]
            for c_idx, c_name in enumerate(bc_cols):
                ws.write(bc_row + 1, c_idx, c_name, header_fmt)
            for r_idx, (_, r_data) in enumerate(bc_only.iterrows()):
                for c_idx, c_name in enumerate(bc_cols):
                    val = r_data[c_name]
                    if c_name in ("Date", "Posting_Date"):
                        val = val.strftime("%Y-%m-%d") if pd.notna(val) else ""
                    if c_name in ("Debit", "Credit"):
                        ws.write(bc_row + 2 + r_idx, c_idx, val, num_fmt)
                    else:
                        ws.write(bc_row + 2 + r_idx, c_idx, val, workbook.add_format({"border": 1}))

            trail_name = f"{v_code}_Trail"[:31]
            res["full_trail"].to_excel(writer, sheet_name=trail_name, index=False)

            ws.set_column("A:A", 20)
            ws.set_column("B:B", 22)
            ws.set_column("C:C", 34)
            ws.set_column("D:I", 24)

    return output.getvalue()


def render_reconciler_ui():
    st.markdown("## Supplier Statement Reconciler (MD365 BC)")
    st.caption(
        "Supports single supplier files (e.g. V0188.xlsx / .pdf) OR a multi-sheet Master Workbook where each sheet tab is named by Vendor Code (e.g. V0188, V0028)."
    )

    vendor_map = load_vendor_master()

    col1, col2 = st.columns(2)
    with col1:
        vendor_file = st.file_uploader(
            "1. Upload Supplier Statement(s) (Single File or Multi-Sheet Excel)", type=["xlsx", "xls", "xlsm", "ods", "csv", "pdf"]
        )
    with col2:
        bc_file = st.file_uploader(
            "2. Upload MD365 BC Vendor Ledger (Single or Filtered Multi-Vendor Export)", type=["xlsx", "xls", "xlsm", "ods", "csv", "pdf"]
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
        vendor_dict = parse_vendor_workbook(vendor_file, vendor_map)
        if not vendor_dict:
            if vendor_file.name.lower().endswith(".pdf"):
                st.error("No transaction table could be read from this PDF. If it is scanned, OCR is required; if it has selectable text, this layout may need a parser adjustment. Try an Excel/CSV export if available.")
            else:
                st.error("Could not detect a valid transaction table or vendor-code worksheet. Check that the file includes document/date and debit/credit or amount columns.")
            return

        detected_list = [f"`{k}` ({v['name']})" for k, v in vendor_dict.items()]
        st.info(f"**Detected {len(vendor_dict)} Supplier Statement(s):** " + ", ".join(detected_list))
        with st.expander("Review detected statement transactions before matching"):
            for code, info in vendor_dict.items():
                st.markdown(f"**{code} — {info['name']}** · {info['source']} · {len(info['df'])} parsed rows")
                st.dataframe(info["df"].head(12), use_container_width=True, hide_index=True)

        if st.button("Run Audit Reconciliation", type="primary"):
            with st.spinner("Parsing statements and matching MD365 BC ledger entries..."):
                bc_full_df = parse_bc_ledger_file(bc_file)
                if bc_full_df.empty:
                    if bc_file.name.lower().endswith(".pdf"):
                        st.error("No transaction table could be read from this ledger PDF. Scanned PDFs need OCR; an Excel/CSV export is preferred when available.")
                    else:
                        st.error("Could not detect transaction rows. Check that the ledger export includes date, document/reference, and debit/credit or amount columns.")
                    return

                has_bc_vendor_col = "Vendor_Code" in bc_full_df.columns and (bc_full_df["Vendor_Code"] != "").any()
                batch_results = {}

                for v_code, v_info in vendor_dict.items():
                    if has_bc_vendor_col and v_code != "VENDOR":
                        bc_sub = bc_full_df[bc_full_df["Vendor_Code"] == v_code].copy()
                    else:
                        bc_sub = bc_full_df.copy()

                    summary_df, omitted_df, unmatched_bc_df, full_trail = run_reconciliation(
                        bc_sub, v_info["df"], mode=mode, fy_start=fy_start, fy_end=fy_end, amt_tolerance=amt_tol
                    )
                    batch_results[v_code] = {
                        "name": v_info["name"],
                        "summary_df": summary_df,
                        "omitted_df": omitted_df,
                        "unmatched_bc_df": unmatched_bc_df,
                        "full_trail": full_trail,
                    }

                if len(batch_results) == 1:
                    v_code = next(iter(batch_results))
                    res = batch_results[v_code]
                    st.subheader(f"Executive Reconciliation Summary — {v_code} ({res['name']})")
                    st.dataframe(
                        res["summary_df"].style.format(
                            {"JAZA": "{:,.2f}", "VENDOR": "{:,.2f}", "VARIANCE": "{:,.2f}", "Supplier Unmatched Net": "{:,.2f}"}
                        ),
                        use_container_width=True,
                    )
                    source_check = res["summary_df"][res["summary_df"]["SUMMARY"] == "Source balance vs transaction roll-forward"].iloc[0]
                    if abs(source_check["JAZA"]) > amt_tol or abs(source_check["VENDOR"]) > amt_tol:
                        st.warning("Source balance check failed: a stated closing balance does not agree to the listed opening balance and transactions. Review the Source Balance Check tab before relying on this reconciliation.")
                    availability = res["summary_df"].attrs.get("source_alternates", {}).get("availability", {})
                    if not availability.get("Business Central", False) or not availability.get("Supplier Statement", False):
                        st.warning("At least one file does not provide a closing balance. The report calculates that side from the opening balance and listed movements; confirm the source balance before sign-off.")
                    alternate = res["summary_df"].attrs.get("source_alternates", {}).get("Supplier Statement")
                    selected = res["summary_df"].loc[res["summary_df"]["SUMMARY"] == "Closing Balance", "VENDOR"].iloc[0]
                    if alternate is not None and abs(alternate - selected) > amt_tol:
                        st.warning(f"The supplier source contains another footer/formula balance ({alternate:,.2f}) that differs from the selected source closing balance ({selected:,.2f}). Review the Source Balance Check tab.")
                    st.subheader(f"Supplier items not matched / requiring review ({len(res['omitted_df'])} items)")
                    st.dataframe(
                        res["omitted_df"][["Date", "Reference", "Description", "Category", "Debit", "Credit", "Status", "Matched_BC_Ref", "Match_Basis"]],
                        use_container_width=True,
                    )
                    with st.expander(f"BC ledger items not matched ({len(res['unmatched_bc_df'])} items)"):
                        st.dataframe(
                            res["unmatched_bc_df"][["Date", "Posting_Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                            use_container_width=True,
                        )
                    excel_bytes = generate_audit_excel(
                        v_code, res["name"], mode, res["summary_df"], res["omitted_df"], res["unmatched_bc_df"], res["full_trail"]
                    )
                    st.download_button(
                        label="Download Reconciliation Pack (.xlsx)",
                        data=excel_bytes,
                        file_name=f"Recon_{v_code}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.subheader(f"Master Summary ({len(batch_results)} Suppliers Reconciled)")
                    master_preview = []
                    for v_code, res in batch_results.items():
                        closing = res["summary_df"][res["summary_df"]["SUMMARY"] == "Closing Balance"].iloc[0]
                        master_preview.append(
                            {
                                "Vendor Code": v_code,
                                "Vendor Name": res["name"],
                                "Jaza BC Closing": closing["JAZA"],
                                "Vendor SOA Closing": closing["VENDOR"],
                                "Variance": closing["VARIANCE"],
                                "Supplier Unmatched Net": closing["Supplier Unmatched Net"],
                                "Omitted Items": len(res["omitted_df"]),
                                "Source Check Difference": res["summary_df"].loc[res["summary_df"]["SUMMARY"] == "Source balance vs transaction roll-forward", "VARIANCE"].iloc[0],
                            }
                        )
                    st.dataframe(
                        pd.DataFrame(master_preview).style.format(
                            {
                                "Jaza BC Closing": "{:,.2f}",
                                "Vendor SOA Closing": "{:,.2f}",
                                "Variance": "{:,.2f}",
                                "Supplier Unmatched Net": "{:,.2f}",
                                "Source Check Difference": "{:,.2f}",
                            }
                        ),
                        use_container_width=True,
                    )

                    for v_code, res in batch_results.items():
                        with st.expander(f"{v_code} — {res['name']} ({len(res['omitted_df'])} omitted items)"):
                            st.dataframe(
                                res["summary_df"].style.format(
                                    {"JAZA": "{:,.2f}", "VENDOR": "{:,.2f}", "VARIANCE": "{:,.2f}", "Supplier Unmatched Net": "{:,.2f}"}
                                ),
                                use_container_width=True,
                            )
                            source_check = res["summary_df"][res["summary_df"]["SUMMARY"] == "Source balance vs transaction roll-forward"].iloc[0]
                            if abs(source_check["JAZA"]) > amt_tol or abs(source_check["VENDOR"]) > amt_tol:
                                st.warning("Source closing balance does not roll from the listed transactions. Resolve this source difference before relying on the reconciliation.")
                            availability = res["summary_df"].attrs.get("source_alternates", {}).get("availability", {})
                            if not availability.get("Business Central", False) or not availability.get("Supplier Statement", False):
                                st.warning("A source closing balance is missing; confirm the calculated movement balance against the original statement.")
                            alternate = res["summary_df"].attrs.get("source_alternates", {}).get("Supplier Statement")
                            selected = res["summary_df"].loc[res["summary_df"]["SUMMARY"] == "Closing Balance", "VENDOR"].iloc[0]
                            if alternate is not None and abs(alternate - selected) > amt_tol:
                                st.warning(f"An alternate supplier source balance ({alternate:,.2f}) differs from the selected balance ({selected:,.2f}). Review before sign-off.")
                            if not res["omitted_df"].empty:
                                st.markdown("**Supplier items not matched / requiring review:**")
                                st.dataframe(
                                    res["omitted_df"][["Date", "Reference", "Description", "Category", "Debit", "Credit", "Status", "Matched_BC_Ref", "Match_Basis"]],
                                    use_container_width=True,
                                )

                    batch_bytes = generate_batch_audit_excel(batch_results, mode)
                    st.download_button(
                        label="Download Master Multi-Vendor Reconciliation Pack (.xlsx)",
                        data=batch_bytes,
                        file_name=f"Master_Supplier_Recon_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
