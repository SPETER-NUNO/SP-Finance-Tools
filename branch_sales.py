import io
import zipfile
from copy import copy
from datetime import datetime
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(page_title="Branch Sales Report Generator", page_icon="📊", layout="wide")

BASE_DIR = Path(__file__).resolve().parent


def _resolve_repo_file(preferred_names: tuple[str, ...], keywords: tuple[str, ...]) -> Path:
    search_dirs = [BASE_DIR, BASE_DIR / "data"]
    for folder in search_dirs:
        if not folder.exists():
            continue
        for name in preferred_names:
            candidate = folder / name
            if candidate.exists():
                return candidate
        for file_path in sorted(folder.glob("*.xlsx")):
            lower_name = file_path.name.lower()
            if any(k in lower_name for k in keywords):
                return file_path
    return BASE_DIR / preferred_names[0]


DEFAULT_STORE_LIST_PATH = _resolve_repo_file(
    ("Store List (3).xlsx", "Store List.xlsx"),
    ("store",),
)
DEFAULT_TEMPLATE_PATH = _resolve_repo_file(
    ("DECEMBER 2026 BRANCH SALES.xlsx", "BRANCH SALES.xlsx"),
    ("branch", "sales", "tempelate", "template"),
)

DEFAULT_CODE_MAPPING = {
    12: "Mpesa",              # MPESA
    23: "Mpesa",              # MPESA C2B
    26: "Mpesa",              # MPESA Offline
    17: "Network",            # Network
    27: "Network",            # Offline Network EFT
    25: "Network",            # Network-MPESA
    13: "KCB EFT",            # KCB EFT
    22: "KCB EFT",            # Offline KCB EFT
    15: "Equity EFT",         # EQUITY EFT
    28: "Equity EFT",         # Offline Equity EFT
    1:  "Cash",               # Cash
    29: "Gift Voucher",       # Gift Voucher
    7:  "Gift Voucher",       # Voucher
    8:  "Gift Voucher",       # Gift Card
    21: "Citizen Duka",       # Citizen Duka
    16: "Glovo",              # Glovo
    14: "E-Commerce",         # E-Commerce
    9:  "Tender Remove/Float", # Tender Remove/Float
}

TEMPLATE_ROWS = [
    "Mpesa",
    "Network",
    "KCB EFT",
    "Equity EFT",
    "Till to Till",
    "Cash",
    "Gift Voucher",
    "Citizen Duka",
    "Glovo",
    "E-Commerce",
]


def format_tab_name(raw_date) -> str:
    if isinstance(raw_date, (datetime, pd.Timestamp)):
        return raw_date.strftime("%d.%m.%Y")
    date_str = str(raw_date).strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(date_str, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return date_str.replace("/", ".")


def parse_date_sort_key(tab_name: str):
    try:
        return datetime.strptime(tab_name, "%d.%m.%Y")
    except ValueError:
        return datetime.max


def copy_sheet_style_and_layout(src_ws, dst_ws):
    for col_letter, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width = dim.width

    for r in range(1, src_ws.max_row + 1):
        if src_ws.row_dimensions[r].height:
            dst_ws.row_dimensions[r].height = src_ws.row_dimensions[r].height
        for c in range(1, src_ws.max_column + 1):
            src_cell = src_ws.cell(r, c)
            dst_cell = dst_ws.cell(r, c, value=src_cell.value)
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.border = copy(src_cell.border)
                dst_cell.alignment = copy(src_cell.alignment)
                dst_cell.number_format = src_cell.number_format


def load_store_mapping(store_source) -> dict:
    df_stores = pd.read_excel(store_source)
    df_stores["No."] = df_stores["No."].astype(str).str.strip()
    df_stores["Name"] = df_stores["Name"].astype(str).str.strip()
    return dict(zip(df_stores["No."], df_stores["Name"]))


def _parse_single_raw_df(df: pd.DataFrame, store_map: dict, code_map: dict, daily_data: dict, source_name: str):
    if "Date Filter" not in df.columns or "Code" not in df.columns:
        raise ValueError(f"Unexpected format in {source_name}: missing 'Date Filter' or 'Code' column.")

    store_cols = [c for c in df.columns if str(c).strip() in store_map]

    for date_val, group in df.groupby("Date Filter"):
        tab_name = format_tab_name(date_val)
        daily_data.setdefault(tab_name, {})

        for _, row in group.iterrows():
            try:
                code = int(row["Code"])
            except (ValueError, TypeError):
                continue

            target_row = code_map.get(code)
            if not target_row:
                continue

            for sc in store_cols:
                branch_name = store_map[str(sc).strip()]
                val = pd.to_numeric(row[sc], errors="coerce")
                val = 0.0 if pd.isna(val) else float(val)

                branch_dict = daily_data[tab_name].setdefault(branch_name, {})
                branch_dict[target_row] = branch_dict.get(target_row, 0.0) + val


def extract_raw_data(uploaded_raw_file, store_map: dict, code_map: dict) -> dict:
    daily_data = {}
    filename = uploaded_raw_file.name.lower()

    if filename.endswith(".zip"):
        with zipfile.ZipFile(uploaded_raw_file, "r") as z:
            excel_files = [
                f for f in z.namelist()
                if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("__MACOSX")
            ]
            if not excel_files:
                raise ValueError("No Excel (.xlsx) files found inside the uploaded ZIP.")

            for fname in excel_files:
                with z.open(fname) as f:
                    df = pd.read_excel(f)
                _parse_single_raw_df(df, store_map, code_map, daily_data, fname)
    elif filename.endswith((".xlsx", ".xls")):
        df = pd.read_excel(uploaded_raw_file)
        _parse_single_raw_df(df, store_map, code_map, daily_data, uploaded_raw_file.name)
    else:
        raise ValueError("Please upload a .zip file (or .xlsx raw export).")

    return daily_data


def build_report_workbook(template_source, daily_data: dict, include_template_tab: bool = False) -> bytes:
    wb = openpyxl.load_workbook(template_source)
    if "TEMPELATE" not in wb.sheetnames:
        raise ValueError("Template workbook must contain a sheet named 'TEMPELATE'.")

    tpl_ws = wb["TEMPELATE"]

    branch_to_col = {}
    totals_col = None
    for c in range(2, tpl_ws.max_column + 1):
        header_val = tpl_ws.cell(1, c).value
        if header_val:
            cleaned = str(header_val).strip()
            if cleaned.upper() == "TOTALS":
                totals_col = c
            else:
                branch_to_col[cleaned.lower()] = c

    if totals_col is None:
        totals_col = (max(branch_to_col.values()) + 1) if branch_to_col else tpl_ws.max_column

    label_to_row = {}
    total_sales_row = None
    for r in range(2, tpl_ws.max_row + 1):
        row_val = tpl_ws.cell(r, 1).value
        if row_val:
            cleaned_row = str(row_val).strip()
            upper_row = cleaned_row.upper()
            if upper_row in ("TOTAL SALES", "TOTALS", "CREDIT"):
                total_sales_row = r
            else:
                label_to_row[cleaned_row.lower()] = r

    if total_sales_row is None:
        total_sales_row = max(label_to_row.values(), default=29) + 1

    payment_rows = sorted(r for r in label_to_row.values() if r < total_sales_row)
    first_pay_row = min(payment_rows, default=2)
    last_pay_row = max(payment_rows, default=total_sales_row - 1)
    last_branch_col = max(branch_to_col.values(), default=totals_col - 1)
    last_branch_letter = get_column_letter(last_branch_col)

    sorted_tabs = sorted(daily_data.keys(), key=parse_date_sort_key)

    for tab_name in sorted_tabs:
        if tab_name in wb.sheetnames:
            del wb[tab_name]
        ws = wb.create_sheet(title=tab_name)
        copy_sheet_style_and_layout(tpl_ws, ws)

        if ws.max_row > total_sales_row:
            ws.delete_rows(total_sales_row + 1, ws.max_row - total_sales_row)

        for r in payment_rows:
            for c in branch_to_col.values():
                cell = ws.cell(r, c)
                cell.value = 0
                cell.number_format = "#,##0"

        branch_records = daily_data[tab_name]
        for branch_name, payments in branch_records.items():
            col_idx = branch_to_col.get(branch_name.strip().lower())
            if not col_idx:
                continue
            for pay_label, amount in payments.items():
                row_idx = label_to_row.get(pay_label.strip().lower())
                if row_idx and row_idx in payment_rows:
                    ws.cell(row_idx, col_idx).value = round(amount, 2)

        for r in payment_rows:
            t_cell = ws.cell(r, totals_col)
            t_cell.value = f"=SUM(B{r}:{last_branch_letter}{r})"
            t_cell.number_format = "#,##0"

        if ws.cell(total_sales_row, 1).value is None:
            ws.cell(total_sales_row, 1).value = "Total Sales"

        for c in range(2, totals_col + 1):
            col_let = get_column_letter(c)
            s_cell = ws.cell(total_sales_row, c)
            s_cell.value = f"=SUM({col_let}{first_pay_row}:{col_let}{last_pay_row})"
            s_cell.number_format = "#,##0"

    for sname in list(wb.sheetnames):
        if sname != "TEMPELATE" and sname not in sorted_tabs:
            ws_check = wb[sname]
            if ws_check.max_row <= 1 and ws_check.max_column <= 1:
                del wb[sname]

    if not include_template_tab and "TEMPELATE" in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb["TEMPELATE"]

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# ---------------- STREAMLIT UI ----------------
st.title("📊 Branch Sales Report Generator")
st.markdown("Upload your zipped raw detailed report to generate the formatted multi-day branch sales workbook.")

with st.sidebar:
    st.header("Settings")
    include_tpl = st.checkbox("Keep 'TEMPELATE' tab in output", value=False)
    with st.expander("Override Saved Files (Optional)"):
        store_override = st.file_uploader("Custom Store List (.xlsx)", type=["xlsx"])
        template_override = st.file_uploader("Custom Report Template (.xlsx)", type=["xlsx"])

store_source = store_override if store_override is not None else DEFAULT_STORE_LIST_PATH
template_source = template_override if template_override is not None else DEFAULT_TEMPLATE_PATH

if not Path(store_source).exists() and store_override is None:
    st.error(f"Missing saved Store List at `{DEFAULT_STORE_LIST_PATH}`.")
    st.stop()

if not Path(template_source).exists() and template_override is None:
    st.error(f"Missing saved Report Template at `{DEFAULT_TEMPLATE_PATH}`.")
    st.stop()

with st.expander("⚙️ Payment Code Mapping", expanded=False):
    st.caption("Adjust POS Payment Code mappings if needed:")
    mapping_rows = [{"Code": k, "Report Row": v} for k, v in sorted(DEFAULT_CODE_MAPPING.items())]
    edited_df = st.data_editor(
        pd.DataFrame(mapping_rows),
        num_rows="dynamic",
        width="stretch",
        column_config={
            "Code": st.column_config.NumberColumn("POS Code", step=1, required=True),
            "Report Row": st.column_config.SelectboxColumn("Template Row", options=TEMPLATE_ROWS, required=True),
        },
    )
    active_code_map = {
        int(r["Code"]): r["Report Row"]
        for _, r in edited_df.dropna().iterrows()
    }

raw_upload = st.file_uploader("Upload Raw Detailed Report (.zip)", type=["zip", "xlsx"])

if raw_upload is not None:
    try:
        store_map = load_store_mapping(store_source)
        daily_data = extract_raw_data(raw_upload, store_map, active_code_map)

        sorted_dates = sorted(daily_data.keys(), key=parse_date_sort_key)
        st.success(f"Generated **{len(sorted_dates)}** date sheet(s): {', '.join(sorted_dates)}")

        selected_date = st.selectbox("Preview Date Sheet", sorted_dates)
        preview_df = pd.DataFrame(daily_data[selected_date]).reindex(TEMPLATE_ROWS).fillna(0)
        preview_df["TOTALS"] = preview_df.sum(axis=1)
        preview_df.loc["Total Sales"] = preview_df.sum(axis=0)
        st.dataframe(preview_df.style.format("{:,.0f}"), width="stretch")

        report_bytes = build_report_workbook(template_source, daily_data, include_template_tab=include_tpl)
        out_filename = f"BRANCH_SALES_REPORT_{datetime.now().strftime('%Y%m%d')}.xlsx"

        st.download_button(
            label="⬇️ Download Formatted Excel Report",
            data=report_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    except Exception as e:
        st.error(f"Error generating report: {e}")
else:
    st.info("Upload your raw `.zip` file above to generate and download the report.")
