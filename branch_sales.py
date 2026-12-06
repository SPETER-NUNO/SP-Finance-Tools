import io
import zipfile
from copy import copy
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent

DEFAULT_CODE_MAPPING = {
    12: "Mpesa",               # MPESA
    23: "Mpesa",               # MPESA C2B
    26: "Mpesa",               # MPESA Offline
    17: "Network",             # Network
    27: "Network",             # Offline Network EFT
    25: "Network",             # Network-MPESA
    13: "KCB EFT",             # KCB EFT
    22: "KCB EFT",             # Offline KCB EFT
    15: "Equity EFT",          # EQUITY EFT
    28: "Equity EFT",          # Offline Equity EFT
    1:  "Cash",                # Cash
    29: "Gift Voucher",        # Gift Voucher
    7:  "Gift Voucher",        # Voucher
    8:  "Gift Voucher",        # Gift Card
    21: "Citizen Duka",        # Citizen Duka
    16: "Glovo",               # Glovo
    14: "E-Commerce",          # E-Commerce
    9:  "Tender Remove/Float", # Tender Remove/Float
    20: "Customer Account",    # Customer Account
    4:  "Customer Account",    # Customer Account
    18: "Credit",              # Credit
}


def resolve_repo_file(preferred_names: tuple[str, ...], keywords: tuple[str, ...]) -> Path:
    for folder in (BASE_DIR, BASE_DIR / "data"):
        if not folder.exists():
            continue
        for name in preferred_names:
            candidate = folder / name
            if candidate.exists():
                return candidate
        for file_path in sorted(folder.glob("*.xlsx")):
            if any(k in file_path.name.lower() for k in keywords):
                return file_path
    return BASE_DIR / preferred_names[0]


DEFAULT_STORE_LIST = resolve_repo_file(
    ("Store List (3).xlsx", "Store List.xlsx"),
    ("store",),
)
DEFAULT_TEMPLATE = resolve_repo_file(
    ("DECEMBER 2026 BRANCH SALES.xlsx", "BRANCH SALES.xlsx"),
    ("branch", "sales", "tempelate", "template"),
)


def load_store_map(store_bytes: bytes) -> dict[str, str]:
    wb = load_workbook(io.BytesIO(store_bytes), read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = [str(c or "").strip().lower() for c in next(rows, ())]
    code_idx = header.index("no.") if "no." in header else 0
    name_idx = header.index("name") if "name" in header else 1
    store_map = {}
    for r in rows:
        if len(r) > max(code_idx, name_idx) and r[code_idx] is not None and r[name_idx] is not None:
            store_map[str(r[code_idx]).strip().upper()] = str(r[name_idx]).strip()
    wb.close()
    return store_map


def _fmt_tab_date(val) -> str:
    if isinstance(val, datetime):
        return val.strftime("%d.%m.%Y")
    s = str(val or "").strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return s.replace("/", ".")


def _sort_tab_key(tab_name: str):
    try:
        return datetime.strptime(tab_name, "%d.%m.%Y")
    except ValueError:
        return datetime.max


def _copy_template_fast(src, dst, style_cache: dict):
    for col_letter, dim in src.column_dimensions.items():
        dst.column_dimensions[col_letter].width = dim.width
    for r in range(1, src.max_row + 1):
        if src.row_dimensions[r].height is not None:
            dst.row_dimensions[r].height = src.row_dimensions[r].height
        for c in range(1, src.max_column + 1):
            sc = src.cell(r, c)
            dc = dst.cell(r, c, value=sc.value)
            if sc.has_style:
                key = tuple(sc._style)
                if key in style_cache:
                    dc._style = copy(style_cache[key])
                else:
                    dc.font, dc.fill, dc.border = copy(sc.font), copy(sc.fill), copy(sc.border)
                    dc.alignment, dc.number_format = copy(sc.alignment), sc.number_format
                    style_cache[key] = copy(dc._style)


def _normalize_payments(payments: dict[str, float]) -> dict[str, float]:
    return {k: round(float(v), 2) for k, v in sorted(payments.items()) if round(float(v), 2) != 0.0}


def generate_branch_sales(
    upload_name: str,
    upload_bytes: bytes,
    store_map: dict[str, str],
    template_bytes: bytes,
    code_map: dict[int, str] | None = None,
    include_template_tab: bool = False,
):
    code_map = code_map or DEFAULT_CODE_MAPPING
    rep = dict(
        dates=[],
        files_read=0,
        unmapped_codes=set(),
        unknown_stores=set(),
        unreadable=[],
        duplicate_stores=[],
    )

    raw_files = []
    if upload_name.lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(upload_bytes)) as z:
            for info in z.infolist():
                base = Path(info.filename).name
                if info.is_dir() or "__MACOSX" in info.filename or base.startswith("~$"):
                    continue
                if base.lower().endswith((".xlsx", ".xlsm")):
                    raw_files.append((base, z.read(info)))
    else:
        raw_files.append((upload_name, upload_bytes))

    # seen_store_entries[(tab, branch_name)] = (source_label, normalized_payments_dict)
    seen_store_entries: dict[tuple[str, str], tuple[str, dict[str, float]]] = {}
    daily_data: dict[str, dict[str, dict[str, float]]] = {}

    for fname, fbytes in raw_files:
        try:
            wb_raw = load_workbook(io.BytesIO(fbytes), read_only=True, data_only=True)
            for ws_raw in wb_raw.worksheets:
                src_label = f"{fname} > {ws_raw.title}" if len(wb_raw.worksheets) > 1 else fname
                rows_iter = ws_raw.iter_rows(values_only=True)
                headers = [str(h or "").strip() for h in next(rows_iter, ())]
                if "Date Filter" not in headers or "Code" not in headers:
                    continue

                date_idx = headers.index("Date Filter")
                code_idx = headers.index("Code")
                desc_idx = headers.index("Description") if "Description" in headers else None
                meta_cols = {
                    "Date Filter", "Rounding Factor", "Analysis Option",
                    "View by", "View as", "Code", "Description",
                }

                store_col_indices = []
                for idx, col_name in enumerate(headers):
                    up = col_name.upper()
                    if up in store_map:
                        store_col_indices.append((idx, store_map[up]))
                    elif col_name and col_name not in meta_cols:
                        rep["unknown_stores"].add(col_name)

                # Collect per-(tab, branch) values inside this sheet first
                sheet_branch_data: dict[tuple[str, str], dict[str, float]] = {}

                for row in rows_iter:
                    if len(row) <= max(date_idx, code_idx) or row[date_idx] is None or row[code_idx] is None:
                        continue
                    try:
                        code = int(float(row[code_idx]))
                    except (ValueError, TypeError):
                        continue

                    row_total = sum(
                        float(row[idx]) for idx, _ in store_col_indices
                        if idx < len(row) and isinstance(row[idx], (int, float))
                    )
                    target_label = code_map.get(code)
                    if not target_label:
                        if row_total != 0:
                            desc = str(row[desc_idx]).strip() if desc_idx is not None and desc_idx < len(row) else ""
                            rep["unmapped_codes"].add(f"Code {code} ({desc}) = {row_total:,.0f}")
                        continue

                    tab = _fmt_tab_date(row[date_idx])
                    for idx, branch_name in store_col_indices:
                        val = row[idx] if idx < len(row) else 0
                        if isinstance(val, (int, float)) and val != 0:
                            b_bucket = sheet_branch_data.setdefault((tab, branch_name), {})
                            b_bucket[target_label] = b_bucket.get(target_label, 0.0) + float(val)

                # Deduplicate per (tab, branch_name) across files/sheets: take only one sheet's values
                for (tab, branch_name), payments in sheet_branch_data.items():
                    norm_payments = _normalize_payments(payments)
                    key = (tab, branch_name)
                    if key in seen_store_entries:
                        first_src, first_payments = seen_store_entries[key]
                        is_same = first_payments == norm_payments
                        status = "identical — kept first only" if is_same else "DIFFERENT — kept first only"
                        rep["duplicate_stores"].append(
                            f"{tab} | {branch_name}: duplicate in {src_label} vs {first_src} ({status})"
                        )
                        continue

                    seen_store_entries[key] = (src_label, norm_payments)
                    daily_data.setdefault(tab, {})[branch_name] = norm_payments

            wb_raw.close()
            rep["files_read"] += 1
        except Exception as e:
            rep["unreadable"].append(f"{fname}: {e}")

    if not daily_data:
        raise ValueError("No valid sales records found in the uploaded file.")

    wb_out = load_workbook(io.BytesIO(template_bytes))
    tpl_name = next((s for s in wb_out.sheetnames if s.strip().upper() in ("TEMPELATE", "TEMPLATE")), None)
    if not tpl_name:
        raise ValueError("Template workbook must contain a sheet named 'TEMPELATE' or 'TEMPLATE'.")
    tpl_ws = wb_out[tpl_name]

    branch_to_col, totals_col = {}, None
    for c in range(2, tpl_ws.max_column + 1):
        val = str(tpl_ws.cell(1, c).value or "").strip()
        if val.upper() == "TOTALS":
            totals_col = c
        elif val:
            branch_to_col[val.lower()] = c
    if totals_col is None:
        totals_col = max(branch_to_col.values(), default=1) + 1

    label_to_row, total_sales_row = {}, None
    for r in range(2, tpl_ws.max_row + 1):
        val = str(tpl_ws.cell(r, 1).value or "").strip()
        if val.upper() in ("TOTAL SALES", "TOTALS", "CREDIT"):
            total_sales_row = r
        elif val:
            label_to_row[val.lower()] = r
    if total_sales_row is None:
        total_sales_row = max(label_to_row.values(), default=29) + 1

    pay_rows = sorted(r for r in label_to_row.values() if r < total_sales_row)
    first_pay, last_pay = min(pay_rows, default=2), max(pay_rows, default=total_sales_row - 1)
    last_branch_letter = get_column_letter(max(branch_to_col.values(), default=totals_col - 1))

    sorted_tabs = sorted(daily_data.keys(), key=_sort_tab_key)
    rep["dates"] = sorted_tabs
    style_cache = {}

    for tab in sorted_tabs:
        if tab in wb_out.sheetnames:
            del wb_out[tab]
        ws = wb_out.create_sheet(title=tab)
        _copy_template_fast(tpl_ws, ws, style_cache)
        if ws.max_row > total_sales_row:
            ws.delete_rows(total_sales_row + 1, ws.max_row - total_sales_row)

        for r in pay_rows:
            for c in branch_to_col.values():
                cell = ws.cell(r, c, value=0)
                cell.number_format = "#,##0"

        for branch_name, payments in daily_data[tab].items():
            c_idx = branch_to_col.get(branch_name.lower())
            if not c_idx:
                continue
            for pay_label, amt in payments.items():
                r_idx = label_to_row.get(pay_label.lower())
                if r_idx and r_idx in pay_rows:
                    ws.cell(r_idx, c_idx).value = round(amt, 2)

        for r in pay_rows:
            tc = ws.cell(r, totals_col, value=f"=SUM(B{r}:{last_branch_letter}{r})")
            tc.number_format = "#,##0"

        if ws.cell(total_sales_row, 1).value is None:
            ws.cell(total_sales_row, 1).value = "Total Sales"
        for c in range(2, totals_col + 1):
            col_let = get_column_letter(c)
            sc = ws.cell(total_sales_row, c, value=f"=SUM({col_let}{first_pay}:{col_let}{last_pay})")
            sc.number_format = "#,##0"

    for sname in list(wb_out.sheetnames):
        if sname != tpl_name and sname not in sorted_tabs:
            ws_chk = wb_out[sname]
            if ws_chk.max_row <= 1 and ws_chk.max_column <= 1:
                del wb_out[sname]

    if not include_template_tab and tpl_name in wb_out.sheetnames and len(wb_out.sheetnames) > 1:
        del wb_out[tpl_name]

    wb_out.calculation.fullCalcOnLoad = True
    out = io.BytesIO()
    wb_out.save(out)
    return out.getvalue(), rep
