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
def render_cheque_printer(st_module, dt_module):
    st_module.markdown(
        '<div class="ssp-tool-banner"><div class="ssp-tool-banner-title">✍️ Cheque Printer</div>'
        '<div class="ssp-tool-banner-sub">Print payee details, dates, and amounts directly onto plucked KCB, Equity, NCBA, Prime, and Co-op cheque leaves.</div></div>',
        unsafe_allow_html=True,
    )

    layouts = load_layouts()

    c_top1, c_top2 = st_module.columns([2, 1], vertical_alignment="bottom")
    with c_top1:
        selected_bank = st_module.selectbox(
            "Select Bank Cheque Book",
            options=list(layouts.keys()),
            key="cheque_bank_select",
        )
    with c_top2:
        ac_payee_only = st_module.checkbox(
            "Cross Cheque (// A/C PAYEE ONLY //)",
            value=True,
            key="cheque_ac_payee",
        )

    with st_module.expander("Printer Alignment & Calibration Tools (Optional)", expanded=False):
        st_module.caption("Measure coordinates in millimeters from the top-left corner of the plucked cheque leaf.")
        cfg = layouts[selected_bank].copy()

        cal1, cal2, cal3 = st_module.columns(3)
        x_offset = cal1.number_input("Printer X-Offset (mm)", value=0.0, step=0.5, key="cheque_x_off")
        y_offset = cal2.number_input("Printer Y-Offset (mm)", value=0.0, step=0.5, key="cheque_y_off")
        with cal3:
            st_module.write("")
            st_module.download_button(
                label=f"Download {selected_bank} Grid (PDF)",
                data=generate_calibration_grid(cfg),
                file_name=f"{selected_bank}_Calibration_Grid.pdf",
                mime="application/pdf",
                key="dl_cheque_grid",
                use_container_width=True,
            )

        st_module.divider()
        st_module.markdown(f"**Fine-Tune {selected_bank} Field Coordinates (mm)**")
        f1, f2, f3, f4 = st_module.columns(4)
        cfg["date_x"] = f1.number_input("Date X", value=float(cfg["date_x"]), step=0.5, key=f"{selected_bank}_dx")
        cfg["date_y"] = f1.number_input("Date Y", value=float(cfg["date_y"]), step=0.5, key=f"{selected_bank}_dy")
        cfg["date_box_spacing"] = f1.number_input("Date Digit Spacing", value=float(cfg["date_box_spacing"]), step=0.1, key=f"{selected_bank}_ds")

        cfg["payee_x"] = f2.number_input("Payee X", value=float(cfg["payee_x"]), step=0.5, key=f"{selected_bank}_px")
        cfg["payee_y"] = f2.number_input("Payee Y", value=float(cfg["payee_y"]), step=0.5, key=f"{selected_bank}_py")

        cfg["words_x"] = f3.number_input("Words X", value=float(cfg["words_x"]), step=0.5, key=f"{selected_bank}_wx")
        cfg["words_y"] = f3.number_input("Words Y", value=float(cfg["words_y"]), step=0.5, key=f"{selected_bank}_wy")
        cfg["words_line_height_mm"] = f3.number_input("Words Line Gap", value=float(cfg["words_line_height_mm"]), step=0.5, key=f"{selected_bank}_wl")

        cfg["amount_x"] = f4.number_input("Amount X", value=float(cfg["amount_x"]), step=0.5, key=f"{selected_bank}_ax")
        cfg["amount_y"] = f4.number_input("Amount Y", value=float(cfg["amount_y"]), step=0.5, key=f"{selected_bank}_ay")

    cheque_upload = st_module.file_uploader(
        "Upload Cheque Payment Schedule (.xlsx, .xls, or .csv)",
        type=["xlsx", "xls", "csv"],
        key="cheque_schedule_upload",
    )

    ch_act1, ch_act2, _ = st_module.columns([1.8, 2.2, 2.0])
    with ch_act1:
        run_cheques = st_module.button(
            "Generate Cheques PDF",
            type="primary",
            key="btn_generate_cheques",
            disabled=cheque_upload is None,
            use_container_width=True,
        )

    if run_cheques and cheque_upload:
        try:
            with st_module.spinner(f"Generating {selected_bank} cheques PDF..."):
                pdf_bytes, crep = generate_cheques(
                    cheque_upload.name,
                    cheque_upload.getvalue(),
                    selected_bank,
                    cfg,
                    ac_payee_only=ac_payee_only,
                    x_offset_mm=x_offset,
                    y_offset_mm=y_offset,
                )

            st_module.session_state.cheque_result = {
                "pdf": pdf_bytes,
                "crep": crep,
                "filename": f"SSP_{selected_bank}_Cheques_{dt_module.now().strftime('%Y-%m-%d')}.pdf",
            }
        except Exception as e:
            st_module.session_state.cheque_result = None
            st_module.error(f"Error generating cheques: {e}")

    cres = st_module.session_state.get("cheque_result")
    with ch_act2:
        if cres is not None:
            st_module.download_button(
                "Download Cheques PDF",
                cres["pdf"],
                cres["filename"],
                "application/pdf",
                key="dl_cheques_pdf",
                use_container_width=True,
            )

    if cres is not None:
        crep = cres["crep"]
        st_module.success(
            f"Done: Created {cres['filename']} with {crep['cheque_count']} {crep['bank']} cheque(s)."
        )
        cm1, cm2, cm3 = st_module.columns(3)
        cm1.metric("Bank", crep["bank"])
        cm2.metric("Cheques", crep["cheque_count"])
        cm3.metric("Total Amount", f"KES {crep['total_amount']:,.2f}")
