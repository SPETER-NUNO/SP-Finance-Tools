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
    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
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

    for idx_c, col in enumerate(df.columns):
        if str(col).upper() == "SUMMARY" and idx_c >= 6:
            df = df.iloc[:, :idx_c]
            break

    col_map = {}
    for col in df.columns:
        cl = col.lower().strip()
        if cl in ("vendor no.", "vendor no", "vendor code", "creditor no.", "creditor no") and "vendor_code" not in col_map:
            col_map["vendor_code"] = col
        elif cl == "posting date" and "post_date" not in col_map:
            col_map["post_date"] = col
        elif cl == "document date" and "doc_date" not in col_map:
            col_map["doc_date"] = col
        elif "date" in cl and "due" not in cl and "vat" not in cl and "disc" not in cl and "clear" not in cl and "issue" not in cl and "date" not in col_map:
            col_map["date"] = col
        elif cl in ("external document no.", "external doc. no.", "external document no") and "ext_ref" not in col_map:
            col_map["ext_ref"] = col
        elif cl in ("document type", "trans type", "doc type", "doc. type", "type") and "doc_type" not in col_map:
            col_map["doc_type"] = col
        elif any(k in cl for k in ["doc", "ref", "voucher", "invoice", "no."]) and "vat" not in cl and "wht" not in cl and "vendor" not in cl and "entry" not in cl and "ref" not in col_map:
            col_map["ref"] = col
        elif any(k in cl for k in ["desc", "detail", "particular", "narration", "category"]) and "desc" not in col_map:
            col_map["desc"] = col
        elif cl in ("debit amount", "debit amount (lcy)", "debits (invoices)", "debit", "debit (kes)", "debit (ksh)", "debit (+) (kes)") and "debit" not in col_map:
            col_map["debit"] = col
        elif cl in ("credit amount", "credit amount (lcy)", "credits (receipts / cn)", "credit", "credit (kes)", "credit (ksh)", "credit (-) (kes)") and "credit" not in col_map:
            col_map["credit"] = col
        elif cl in ("original amount", "signed amount", "amount", "amount (lcy)") and "amount" not in col_map:
            col_map["amount"] = col
        elif any(k in cl for k in ["outstanding", "balance", "closing bal"]) and "balance" not in col_map:
            col_map["balance"] = col

    norm = pd.DataFrame()

    if "vendor_code" in col_map:
        norm["Vendor_Code"] = df[col_map["vendor_code"]].fillna("").astype(str).str.strip().str.upper()
    else:
        norm["Vendor_Code"] = ""

    if is_bc and "doc_date" in col_map and "post_date" in col_map:
        d_doc = pd.to_datetime(df[col_map["doc_date"]], errors="coerce")
        d_post = pd.to_datetime(df[col_map["post_date"]], errors="coerce")
        norm["Date"] = d_doc.fillna(d_post)
        norm["Posting_Date"] = d_post
    elif "post_date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["post_date"]], errors="coerce")
        norm["Posting_Date"] = norm["Date"]
    elif "date" in col_map:
        norm["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce")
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

    norm = norm[~norm["Reference"].str.contains("TOTAL|CLOSING|AGING|CURRENT|PAGE", case=False, na=False)]
    norm = norm[~norm["Description"].str.contains("TOTAL|CLOSING|AGING REPORT", case=False, na=False)]

    is_open = (norm["Reference"] + " " + norm["Description"]).str.contains("OPENING|B/F|B/D|BROUGHT FORWARD|INITIAL", case=False, na=False)
    norm = norm[(norm["Debit"] != 0) | (norm["Credit"] != 0) | is_open].copy()

    for idx, r in norm[is_open].iterrows():
        if r["Debit"] == 0 and r["Credit"] == 0 and r["Stmt_Balance"] != 0:
            if r["Stmt_Balance"] > 0:
                norm.at[idx, "Debit"] = abs(r["Stmt_Balance"])
            else:
                norm.at[idx, "Credit"] = abs(r["Stmt_Balance"])

    norm["Category"] = norm.apply(classify_transaction, axis=1)
    norm["Clean_Ref"] = norm["Reference"].apply(normalize_ref)
    return norm.reset_index(drop=True)


def classify_transaction(row):
    text = f"{row['Doc_Type']} {row['Reference']} {row['Description']}".upper()
    if any(k in text for k in ["OPENING", "B/F", "B/D", "BROUGHT FORWARD", "INITIAL"]):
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
    if "/" in s:
        left_part = s.split("/")[0]
        digits = re.findall(r"\d+", left_part)
        if digits:
            return digits[0].lstrip("0") or "0"
    digits = re.findall(r"\d+", s)
    if not digits:
        return s
    longest = max(digits, key=len)
    return longest.lstrip("0") or "0"


def run_reconciliation(bc_df, vendor_df, mode="Full Year (FY)", fy_start=None, fy_end=None, amt_tolerance=1.0):
    bc = bc_df.copy()
    vnd = vendor_df.copy()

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

        if best_match_idx is not None:
            bc.at[best_match_idx, "Matched"] = True
            vnd.at[v_idx, "Status"] = "Matched"
            vnd.at[v_idx, "Matched_BC_Ref"] = f"{bc.at[best_match_idx, 'BC_Doc_No']} ({bc.at[best_match_idx, 'Reference']})"

    for v_idx, v_row in vnd[vnd["Status"] == "NOT BOOKED IN BC"].iterrows():
        v_amt = v_row["Debit"] if v_row["Debit"] > 0 else v_row["Credit"]
        v_is_debit = v_row["Debit"] > 0

        candidates = bc[~bc["Matched"]]
        if v_is_debit:
            candidates = candidates[(candidates["Debit"] - v_amt).abs() <= amt_tolerance]
        else:
            candidates = candidates[(candidates["Credit"] - v_amt).abs() <= amt_tolerance]

        if not candidates.empty and pd.notna(v_row["Date"]):
            candidates = candidates.copy()
            candidates["DayDiff"] = (candidates["Date"] - v_row["Date"]).abs().dt.days
            close_date = candidates[candidates["DayDiff"] <= 45].sort_values("DayDiff")
            if not close_date.empty:
                best_match_idx = close_date.index[0]
                bc.at[best_match_idx, "Matched"] = True
                vnd.at[v_idx, "Status"] = "Matched"
                vnd.at[v_idx, "Matched_BC_Ref"] = f"{bc.at[best_match_idx, 'BC_Doc_No']} ({bc.at[best_match_idx, 'Reference']})"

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


def generate_audit_excel(vendor_code, vendor_name, mode, summary_df, omitted_df, unmatched_bc_df, full_recon_df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        header_fmt = workbook.add_format({"bold": True, "bg_color": "#1B263B", "font_color": "white", "border": 1, "align": "center"})
        num_fmt = workbook.add_format({"num_format": "#,##0.00", "border": 1})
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

        ws1.set_column("A:A", 22)
        ws1.set_column("B:E", 18)

        omitted_df.to_excel(writer, sheet_name="Not Booked in BC", index=False)
        unmatched_bc_df.to_excel(writer, sheet_name="In BC Only (Timing)", index=False)
        full_recon_df.to_excel(writer, sheet_name="Full Line-by-Line Trail", index=False)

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
            master_rows.append(
                {
                    "Vendor Code": v_code,
                    "Vendor Name": res["name"],
                    "Jaza BC Closing": closing["JAZA"],
                    "Vendor SOA Closing": closing["VENDOR"],
                    "Total Variance": closing["VARIANCE"],
                    "Not Booked in BC": closing["NOT BOOKED IN BC"],
                    "Omitted Items Count": len(res["omitted_df"]),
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
                if col_num in (0, 1):
                    ws_master.write(row_num + 5, col_num, val, bold_fmt)
                elif col_num == 6:
                    ws_master.write(row_num + 5, col_num, val, workbook.add_format({"border": 1, "align": "center"}))
                else:
                    ws_master.write(row_num + 5, col_num, val, num_fmt)

        ws_master.set_column("A:A", 14)
        ws_master.set_column("B:B", 34)
        ws_master.set_column("C:G", 20)

        all_omitted = []
        for v_code, res in batch_results.items():
            if not res["omitted_df"].empty:
                temp_o = res["omitted_df"].copy()
                temp_o.insert(0, "Vendor_Name", res["name"])
                temp_o.insert(0, "Vendor_Code", v_code)
                all_omitted.append(temp_o)
        if all_omitted:
            pd.concat(all_omitted, ignore_index=True).to_excel(writer, sheet_name="ALL NOT BOOKED IN BC", index=False)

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

            start_row = 12
            ws.write(start_row, 0, f"ITEMS ON SUPPLIER SOA — NOT BOOKED IN BC ({len(res['omitted_df'])} items)", sub_fmt)
            o_cols = ["Date", "Reference", "Description", "Category", "Debit", "Credit"]
            for c_idx, c_name in enumerate(o_cols):
                ws.write(start_row + 1, c_idx, c_name, header_fmt)

            for r_idx, (_, r_data) in enumerate(res["omitted_df"].iterrows()):
                for c_idx, c_name in enumerate(o_cols):
                    val = r_data[c_name]
                    if c_name == "Date":
                        val = val.strftime("%Y-%m-%d") if pd.notna(val) else ""
                    if c_name in ("Debit", "Credit"):
                        ws.write(start_row + 2 + r_idx, c_idx, val, num_fmt)
                    else:
                        ws.write(start_row + 2 + r_idx, c_idx, val, workbook.add_format({"border": 1}))

            ws.set_column("A:A", 20)
            ws.set_column("B:B", 22)
            ws.set_column("C:C", 34)
            ws.set_column("D:F", 18)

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
                            {"JAZA": "{:,.2f}", "VENDOR": "{:,.2f}", "VARIANCE": "{:,.2f}", "NOT BOOKED IN BC": "{:,.2f}"}
                        ),
                        use_container_width=True,
                    )
                    st.subheader(f"Items on Supplier SOA — NOT BOOKED IN BC ({len(res['omitted_df'])} items)")
                    st.dataframe(
                        res["omitted_df"][["Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                        use_container_width=True,
                    )
                    with st.expander(f"Items in Jaza BC Ledger Only / Timing Differences ({len(res['unmatched_bc_df'])} items)"):
                        st.dataframe(
                            res["unmatched_bc_df"][["Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                            use_container_width=True,
                        )
                    excel_bytes = generate_audit_excel(
                        v_code, res["name"], mode, res["summary_df"], res["omitted_df"], res["unmatched_bc_df"], res["full_trail"]
                    )
                    st.download_button(
                        label="Download Audit-Ready Reconciliation Pack (.xlsx)",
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
                                "Not Booked in BC": closing["NOT BOOKED IN BC"],
                                "Omitted Items": len(res["omitted_df"]),
                            }
                        )
                    st.dataframe(
                        pd.DataFrame(master_preview).style.format(
                            {
                                "Jaza BC Closing": "{:,.2f}",
                                "Vendor SOA Closing": "{:,.2f}",
                                "Variance": "{:,.2f}",
                                "Not Booked in BC": "{:,.2f}",
                            }
                        ),
                        use_container_width=True,
                    )

                    for v_code, res in batch_results.items():
                        with st.expander(f"{v_code} — {res['name']} ({len(res['omitted_df'])} omitted items)"):
                            st.dataframe(
                                res["summary_df"].style.format(
                                    {"JAZA": "{:,.2f}", "VENDOR": "{:,.2f}", "VARIANCE": "{:,.2f}", "NOT BOOKED IN BC": "{:,.2f}"}
                                ),
                                use_container_width=True,
                            )
                            if not res["omitted_df"].empty:
                                st.markdown("**Not Booked in BC:**")
                                st.dataframe(
                                    res["omitted_df"][["Date", "Reference", "Description", "Category", "Debit", "Credit"]],
                                    use_container_width=True,
                                )

                    batch_bytes = generate_batch_audit_excel(batch_results, mode)
                    st.download_button(
                        label="Download Master Multi-Vendor Audit Pack (.xlsx)",
                        data=batch_bytes,
                        file_name=f"Master_Supplier_Recon_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
