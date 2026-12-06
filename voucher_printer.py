"""
Payment Voucher Printer
-----------------------
Generates a multi-page PDF of 2-up payment vouchers from a supplier schedule (.xlsx/.xls/.csv)
and a PDF voucher template (default: template.pdf beside this file).
"""
import datetime
import io
import os
import fitz  # PyMuPDF
import pandas as pd

DEFAULT_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.pdf")
DEFAULT_PROCESSED_BY = "Simon Peter"
BOTTOM_OFFSET = 432.5


def format_money(val) -> str:
    if pd.isna(val) or str(val).strip() == "":
        return "0.00"
    if isinstance(val, str):
        val = val.replace(",", "").replace("KES", "").replace("KSH", "").strip()
    return f"{float(val):,.2f}"


def _read_schedule(schedule_name: str, schedule_bytes: bytes) -> pd.DataFrame:
    if schedule_name.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(schedule_bytes))
    else:
        df = pd.read_excel(io.BytesIO(schedule_bytes))
    df.columns = [str(c).strip() for c in df.columns]
    if "Supplier" not in df.columns:
        raise ValueError(f'Missing required column "Supplier". Found columns: {", ".join(df.columns)}')
    df = df.dropna(subset=["Supplier"]).copy()
    df = df[df["Supplier"].astype(str).str.strip() != ""]
    return df.reset_index(drop=True)


def _fill_voucher(page, row: pd.Series, y_offset: float, voucher_date_str: str, processed_by: str) -> None:
    supplier = str(row.get("Supplier", "")).strip()
    description = "" if pd.isna(row.get("Description")) else str(row.get("Description", "")).strip()
    amount_payable = format_money(row.get("Amount Payable", 0))
    w_vat_2pct = format_money(row.get("2% w/tax", 0))
    cn_amt = format_money(row.get("Cn Amt", 0))

    # 1. DATE
    page.insert_text(
        (182, 87.5 + y_offset), voucher_date_str, fontsize=9.5, fontname="helv", color=(0, 0, 0)
    )

    # 2. VENDOR / SUPPLIER
    page.insert_text(
        (182, 108.5 + y_offset), supplier, fontsize=9.5, fontname="hebo", color=(0, 0, 0)
    )

    # 3. DESCRIPTION
    desc_rect = fitz.Rect(182, 141 + y_offset, 545, 166 + y_offset)
    page.insert_textbox(
        desc_rect, description, fontsize=9, fontname="helv", color=(0, 0, 0)
    )

    # 4. AMOUNT
    page.insert_text(
        (182, 184.5 + y_offset),
        f"KES {amount_payable}",
        fontsize=10,
        fontname="hebo",
        color=(0, 0, 0),
    )

    # 5. W/VAT AMOUNT
    page.insert_text(
        (182, 227.5 + y_offset),
        f"KES {w_vat_2pct}",
        fontsize=9.5,
        fontname="helv",
        color=(0, 0, 0),
    )

    # 6. CN AMOUNT
    page.insert_text(
        (410, 227.5 + y_offset),
        f"KES {cn_amt}",
        fontsize=9.5,
        fontname="helv",
        color=(0, 0, 0),
    )

    # 7. PROCESSED BY
    page.insert_text(
        (182, 249.5 + y_offset),
        processed_by,
        fontsize=9.5,
        fontname="helv",
        color=(0, 0, 0),
    )


def generate_vouchers(
    schedule_name: str,
    schedule_bytes: bytes,
    template_bytes: bytes,
    voucher_date: datetime.date | None = None,
    processed_by: str = DEFAULT_PROCESSED_BY,
    bottom_offset: float = BOTTOM_OFFSET,
) -> tuple[bytes, dict]:
    """
    Returns (pdf_bytes, report_dict).
    """
    df = _read_schedule(schedule_name, schedule_bytes)
    if df.empty:
        raise ValueError("No supplier rows found in the uploaded schedule.")

    v_date = voucher_date or datetime.date.today()
    voucher_date_str = v_date.strftime("%d/%m/%Y")
    proc_name = (processed_by or DEFAULT_PROCESSED_BY).strip()

    template_doc = fitz.open(stream=template_bytes, filetype="pdf")
    output_doc = fitz.open()

    total_payable = 0.0
    total_wtax = 0.0
    total_cn = 0.0

    for _, row in df.iterrows():
        total_payable += float(format_money(row.get("Amount Payable", 0)).replace(",", ""))
        total_wtax += float(format_money(row.get("2% w/tax", 0)).replace(",", ""))
        total_cn += float(format_money(row.get("Cn Amt", 0)).replace(",", ""))

    for i in range(0, len(df), 2):
        output_doc.insert_pdf(template_doc, from_page=0, to_page=0)
        page = output_doc[-1]

        _fill_voucher(page, df.iloc[i], y_offset=0, voucher_date_str=voucher_date_str, processed_by=proc_name)
        if i + 1 < len(df):
            _fill_voucher(
                page,
                df.iloc[i + 1],
                y_offset=bottom_offset,
                voucher_date_str=voucher_date_str,
                processed_by=proc_name,
            )

    pdf_bytes = output_doc.tobytes()
    output_doc.close()
    template_doc.close()

    report = {
        "voucher_count": len(df),
        "page_count": (len(df) + 1) // 2,
        "voucher_date": voucher_date_str,
        "processed_by": proc_name,
        "total_payable": round(total_payable, 2),
        "total_wtax": round(total_wtax, 2),
        "total_cn": round(total_cn, 2),
        "suppliers": df["Supplier"].astype(str).str.strip().tolist(),
    }
    return pdf_bytes, report
