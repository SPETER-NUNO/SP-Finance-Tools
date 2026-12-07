"""
Cheque Printer
--------------
Generates print-ready PDF overlays for plucked Kenyan bank cheque leaves
(KCB, Equity, NCBA, Prime Bank, Co-operative Bank) from an Excel/CSV schedule.
"""
import io
import json
import os
import fitz  # PyMuPDF
import pandas as pd
from num2words import num2words

MM_TO_PT = 2.834645669
DEFAULT_LAYOUTS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cheque_layouts.json")


def load_layouts() -> dict:
    with open(DEFAULT_LAYOUTS_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def clean_amount(val) -> float:
    if pd.isna(val) or str(val).strip() == "":
        return 0.0
    if isinstance(val, str):
        val = val.replace(",", "").replace("KES", "").replace("KSH", "").strip()
    return float(val)


def amount_to_kenyan_words(amount: float) -> str:
    shillings = int(amount)
    cents = round((amount - shillings) * 100)
    words = num2words(shillings, lang="en").title() + " Shillings"
    if cents > 0:
        words += " and " + num2words(cents, lang="en").title() + " Cents"
    return f"** {words} Only **"


def parse_date_digits(val) -> str:
    dt = pd.to_datetime(val, dayfirst=True)
    return dt.strftime("%d%m%Y")


def _read_schedule(schedule_name: str, schedule_bytes: bytes) -> pd.DataFrame:
    if schedule_name.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(schedule_bytes))
    else:
        df = pd.read_excel(io.BytesIO(schedule_bytes))

    df.columns = [str(c).strip() for c in df.columns]
    required = {"Payee", "Amount Payable", "CHEQUE DATE"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f'Missing required column(s): {", ".join(sorted(missing))}. Found: {", ".join(df.columns)}')

    df = df.dropna(subset=["Payee", "Amount Payable"]).copy()
    df = df[df["Payee"].astype(str).str.strip() != ""]
    return df.reset_index(drop=True)


def generate_calibration_grid(cfg: dict) -> bytes:
    """Creates a 5mm ruler grid PDF matching the exact cheque leaf size."""
    doc = fitz.open()
    w_pt = cfg["width_mm"] * MM_TO_PT
    h_pt = cfg["height_mm"] * MM_TO_PT
    page = doc.new_page(width=w_pt, height=h_pt)

    # Vertical grid lines every 5mm
    for x_mm in range(0, int(cfg["width_mm"]) + 1, 5):
        is_major = x_mm % 10 == 0
        color = (0.1, 0.4, 0.7) if is_major else (0.8, 0.8, 0.8)
        width = 0.6 if is_major else 0.25
        page.draw_line((x_mm * MM_TO_PT, 0), (x_mm * MM_TO_PT, h_pt), color=color, width=width)
        if is_major and x_mm > 0:
            page.insert_text((x_mm * MM_TO_PT + 1.5, 8), str(x_mm), fontsize=6, color=(0.1, 0.4, 0.7))

    # Horizontal grid lines every 5mm
    for y_mm in range(0, int(cfg["height_mm"]) + 1, 5):
        is_major = y_mm % 10 == 0
        color = (0.1, 0.4, 0.7) if is_major else (0.8, 0.8, 0.8)
        width = 0.6 if is_major else 0.25
        page.draw_line((0, y_mm * MM_TO_PT), (w_pt, y_mm * MM_TO_PT), color=color, width=width)
        if is_major and y_mm > 0:
            page.insert_text((2, y_mm * MM_TO_PT - 1.5), str(y_mm), fontsize=6, color=(0.1, 0.4, 0.7))

    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def generate_cheques(
    schedule_name: str,
    schedule_bytes: bytes,
    bank_code: str,
    cfg: dict,
    ac_payee_only: bool = True,
    x_offset_mm: float = 0.0,
    y_offset_mm: float = 0.0,
) -> tuple[bytes, dict]:
    """Generates print-ready cheque overlay PDF and summary report."""
    df = _read_schedule(schedule_name, schedule_bytes)
    if df.empty:
        raise ValueError("No valid cheque rows found in the uploaded file.")

    doc = fitz.open()
    w_pt = cfg["width_mm"] * MM_TO_PT
    h_pt = cfg["height_mm"] * MM_TO_PT
    total_amount = 0.0

    for _, row in df.iterrows():
        page = doc.new_page(width=w_pt, height=h_pt)

        payee = f"** {str(row['Payee']).strip().upper()} **"
        amount = clean_amount(row["Amount Payable"])
        total_amount += amount
        date_digits = parse_date_digits(row["CHEQUE DATE"])
        words_text = amount_to_kenyan_words(amount)

        # 1. A/C PAYEE ONLY Crossing
        if ac_payee_only:
            ac_x = (cfg["ac_payee_x"] + x_offset_mm) * MM_TO_PT
            ac_y = (cfg["ac_payee_y"] + y_offset_mm) * MM_TO_PT
            page.insert_text((ac_x, ac_y), "// A/C PAYEE ONLY //", fontsize=8, fontname="hebo", color=(0, 0, 0))

        # 2. Cheque Date (8 individual digits placed into D D M M Y Y Y Y boxes)
        for idx, digit in enumerate(date_digits[:8]):
            dx = (cfg["date_x"] + x_offset_mm + (idx * cfg["date_box_spacing"])) * MM_TO_PT
            dy = (cfg["date_y"] + y_offset_mm) * MM_TO_PT
            page.insert_text((dx, dy), digit, fontsize=10, fontname="hebo", color=(0, 0, 0))

        # 3. Payee Name
        px = (cfg["payee_x"] + x_offset_mm) * MM_TO_PT
        py = (cfg["payee_y"] + y_offset_mm) * MM_TO_PT
        page.insert_text((px, py), payee, fontsize=10, fontname="hebo", color=(0, 0, 0))

        # 4. Amount in Words (auto-wraps cleanly across 2 cheque lines)
        wx = (cfg["words_x"] + x_offset_mm) * MM_TO_PT
        wy = (cfg["words_y"] + y_offset_mm - 3.5) * MM_TO_PT
        words_rect = fitz.Rect(
            wx,
            wy,
            wx + (cfg["words_max_width_mm"] * MM_TO_PT),
            wy + (cfg["words_line_height_mm"] * 2.4 * MM_TO_PT),
        )
        page.insert_textbox(words_rect, words_text, fontsize=9, fontname="helv", color=(0, 0, 0))

        # 5. Amount in Figures
        ax = (cfg["amount_x"] + x_offset_mm) * MM_TO_PT
        ay = (cfg["amount_y"] + y_offset_mm) * MM_TO_PT
        page.insert_text((ax, ay), f"** {amount:,.2f} **", fontsize=10.5, fontname="hebo", color=(0, 0, 0))

    pdf_bytes = doc.tobytes()
    doc.close()

    report = {
        "bank": bank_code,
        "cheque_count": len(df),
        "total_amount": round(total_amount, 2),
        "payees": df["Payee"].astype(str).str.strip().tolist(),
    }
    return pdf_bytes, report
