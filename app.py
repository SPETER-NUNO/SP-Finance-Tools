import os
import urllib.parse
from datetime import datetime
from pathlib import Path
import streamlit as st
import consolidate as C
import branch_sales as BS

st.set_page_config(
    page_title="SSP Finance Tools",
    page_icon="💼",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ---------------- CONTACT DETAILS (UPDATE BEFORE DEPLOYING) ----------------
CONTACT_PHONE = "+254700000000"
CONTACT_WHATSAPP = "254700000000"  # digits only, with country code
CONTACT_EMAIL = "finance@example.com"
CONTACT_LINKEDIN = "https://www.linkedin.com/in/your-profile"
CONTACT_STREAMLIT = "https://share.streamlit.io/user/speter-nuno"

# ---------------- PALETTE (3 COLORS MAX: NAVY, EMERALD, AMBER) ----------------
NAVY = "#0F2942"
EMERALD = "#0E7C66"
AMBER = "#D9822B"

APP_DIR = Path(__file__).resolve().parent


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


def get_default_file(attr_name: str, fallback_names: tuple[str, ...]) -> Path:
    val = getattr(BS, attr_name, None)
    if val is not None:
        return Path(val)
    for folder in (APP_DIR, APP_DIR / "data"):
        for name in fallback_names:
            p = folder / name
            if p.exists():
                return p
    return APP_DIR / fallback_names[0]


if "active_tool" not in st.session_state:
    st.session_state.active_tool = None  # Hidden on front page until a tool is clicked

st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: #F8FAFC;
            color: {NAVY};
        }}
        .block-container {{
            padding-top: 0.75rem;
            padding-bottom: 2rem;
            max-width: 1220px;
        }}
        /* Top bar */
        .ssp-topbar {{
            background: linear-gradient(90deg, {NAVY} 0%, #153A5C 70%, {EMERALD} 100%);
            color: #FFFFFF;
            padding: 10px 18px;
            border-radius: 8px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-weight: 600;
            font-size: 0.95rem;
            margin-bottom: 14px;
        }}
        .ssp-topbar-sub {{
            font-weight: 400;
            font-size: 0.82rem;
            opacity: 0.92;
        }}
        /* Hero header row */
        .ssp-brand-box {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 6px solid {NAVY};
            border-radius: 10px;
            padding: 16px 20px;
            display: flex;
            align-items: center;
            gap: 14px;
            box-shadow: 0 2px 8px rgba(15, 41, 66, 0.05);
        }}
        .ssp-brand-icon {{
            width: 48px;
            height: 48px;
            border-radius: 12px;
            background: linear-gradient(135deg, {NAVY}, {EMERALD});
            color: #FFFFFF;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.45rem;
            flex-shrink: 0;
        }}
        .ssp-brand-title {{
            color: {NAVY};
            font-size: 1.5rem;
            font-weight: 800;
            letter-spacing: 0.4px;
            margin: 0;
            line-height: 1.15;
        }}
        .ssp-brand-tag {{
            color: {EMERALD};
            font-size: 0.85rem;
            font-weight: 600;
            margin-top: 3px;
        }}
        /* Benefits + theme curves card */
        .ssp-benefits-card {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 16px 18px;
            margin-top: 12px;
            box-shadow: 0 2px 8px rgba(15, 41, 66, 0.04);
        }}
        .ssp-benefits-title {{
            color: {NAVY};
            font-size: 1rem;
            font-weight: 700;
            margin-bottom: 8px;
        }}
        .ssp-benefit-list {{
            margin: 0;
            padding-left: 18px;
            color: #1E293B;
            font-size: 0.9rem;
            line-height: 1.55;
        }}
        /* Tool card header with circular icon */
        .ssp-tool-header {{
            display: flex;
            align-items: center;
            gap: 10px;
            margin-bottom: 8px;
        }}
        .ssp-tool-circle {{
            width: 34px;
            height: 34px;
            border-radius: 50%;
            background: {AMBER};
            color: #FFFFFF;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            font-weight: 700;
            font-size: 0.95rem;
            flex-shrink: 0;
        }}
        .ssp-tool-label {{
            font-weight: 700;
            color: {NAVY};
            font-size: 1rem;
        }}
        /* Primary action buttons */
        div.stButton > button[kind="primary"] {{
            background: linear-gradient(135deg, {EMERALD} 0%, {NAVY} 100%);
            color: #FFFFFF;
            border: none;
            font-weight: 600;
        }}
        /* Bottom contact tiles */
        .ssp-contact-card {{
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-top: 4px solid {NAVY};
            border-radius: 8px;
            padding: 12px 10px;
            text-align: center;
            transition: transform 0.15s ease, border-color 0.15s ease;
        }}
        .ssp-contact-card:hover {{
            border-top-color: {AMBER};
            transform: translateY(-2px);
        }}
        .ssp-contact-card a {{
            text-decoration: none;
            color: {NAVY};
            font-weight: 700;
            font-size: 0.88rem;
            display: block;
        }}
        .ssp-contact-sub {{
            color: {EMERALD};
            font-size: 0.76rem;
            font-weight: 600;
            margin-top: 3px;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

# 1. TOP BAR
st.markdown(
    """
    <div class="ssp-topbar">
        <div>Welcome to SSP Finance Tools</div>
        <div class="ssp-topbar-sub">Automated Reconciliation &amp; Daily Branch Reporting</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 2. BRAND BLOCK (LEFT) + CURVED THEME GRAPHIC (RIGHT)
hero_left, hero_right = st.columns([1.25, 1], vertical_alignment="center")

with hero_left:
    st.markdown(
        """
        <div class="ssp-brand-box">
            <div class="ssp-brand-icon">🏦</div>
            <div>
                <div class="ssp-brand-title">SSP FINANCE TOOLS</div>
                <div class="ssp-brand-tag">Accurate · Fast · Audit-Ready Financial Reporting</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with hero_right:
    st.markdown(
        f"""
        <div style="display:flex; justify-content:flex-end; align-items:center;">
            <svg width="360" height="86" viewBox="0 0 360 86" xmlns="http://www.w3.org/2000/svg">
                <defs>
                    <linearGradient id="sspGrad" x1="0%" y1="0%" x2="100%" y2="100%">
                        <stop offset="0%" stop-color="{NAVY}"/>
                        <stop offset="100%" stop-color="{EMERALD}"/>
                    </linearGradient>
                </defs>
                <path d="M18,68 C95,12 215,12 342,46" fill="none" stroke="url(#sspGrad)" stroke-width="5" stroke-linecap="round"/>
                <path d="M48,78 C135,34 235,36 346,64" fill="none" stroke="{AMBER}" stroke-width="3.5" stroke-linecap="round"/>
                <circle cx="305" cy="24" r="18" fill="url(#sspGrad)" opacity="0.92"/>
                <text x="305" y="29" text-anchor="middle" fill="#FFFFFF" font-size="13" font-weight="bold">SSP</text>
            </svg>
        </div>
        """,
        unsafe_allow_html=True,
    )

# 3. BENEFITS ON THE LEFT + TOOL SELECTOR CARDS (CIRCULAR ICON + CLICKABLE TOOL NAME)
left_col, right_col = st.columns([1.15, 1.35], gap="large")

with left_col:
    st.markdown(
        f"""
        <div class="ssp-benefits-card">
            <div class="ssp-benefits-title">Why Use SSP Finance Tools?</div>
            <ul class="ssp-benefit-list">
                <li><strong>Efficiency:</strong> Consolidates multi-branch statements and daily POS exports in seconds.</li>
                <li><strong>Time Saving:</strong> Eliminates manual copy-pasting, sheet renaming, and formula re-entry.</li>
                <li><strong>Data Accuracy:</strong> Deduplicates repeated store entries and flags unmapped POS codes automatically.</li>
                <li><strong>Audit Clarity:</strong> Produces consistent summary sheets, totals, and exception logs every run.</li>
            </ul>
            <svg width="100%" height="36" viewBox="0 0 340 36" preserveAspectRatio="none" style="margin-top:8px;">
                <path d="M0,28 Q110,4 220,24 T340,12" fill="none" stroke="{EMERALD}" stroke-width="3"/>
                <path d="M0,34 Q130,14 250,30 T340,22" fill="none" stroke="{AMBER}" stroke-width="2.5"/>
            </svg>
        </div>
        """,
        unsafe_allow_html=True,
    )

with right_col:
    st.markdown("#### Select a Tool")
    t_col1, t_col2 = st.columns(2)

    with t_col1:
        st.markdown(
            """
            <div class="ssp-tool-header">
                <span class="ssp-tool-circle">📒</span>
                <span class="ssp-tool-label">M-Pesa Statement Consolidator</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button(
            "Open M-Pesa Consolidator",
            key="select_tool_mpesa",
            type="primary" if st.session_state.active_tool == "mpesa" else "secondary",
            use_container_width=True,
        ):
            st.session_state.active_tool = "mpesa"
            st.rerun()

    with t_col2:
        st.markdown(
            """
            <div class="ssp-tool-header">
                <span class="ssp-tool-circle">📊</span>
                <span class="ssp-tool-label">Branch Sales Report Builder</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button(
            "Open Branch Sales Builder",
            key="select_tool_sales",
            type="primary" if st.session_state.active_tool == "sales" else "secondary",
            use_container_width=True,
        ):
            st.session_state.active_tool = "sales"
            st.rerun()

# 4. ACTIVE TOOL WORKSPACE (ONLY SHOWN AFTER CLICKING A TOOL)
if st.session_state.active_tool is not None:
    st.divider()
    if st.button("← Back to Tools", key="btn_back_to_tools"):
        st.session_state.active_tool = None
        st.rerun()

    if st.session_state.active_tool == "mpesa":
        st.subheader("📒 M-Pesa Statement Consolidator")

        with st.expander("M-Pesa Settings", expanded=False):
            c1, c2, c3 = st.columns(3)
            id_cell = c1.text_input("Short-code cell", C.ID_CELL, key="mpesa_id_cell").strip().upper()
            value_label = c2.text_input("Summary value label", C.VALUE_LABEL, key="mpesa_val_label").strip()
            value_cell = c3.text_input("Fallback value cell", C.VALUE_CELL, key="mpesa_val_cell").strip().upper()
            csv_up = st.file_uploader("branches.csv (optional)", type="csv", key="mpesa_csv_up")

        mpesa_upload = st.file_uploader(
            "Upload M-Pesa .zip (or single .xlsx / .xlsm / .xls / .csv)",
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
                "Download consolidated workbook",
                xlsx,
                f"Consolidated_{stem}.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_mpesa_workbook",
            )
            if rep["new_branches"] or rep["matched_by_holder"]:
                st.download_button(
                    "Download branches_updated.csv",
                    new_csv,
                    "branches_updated.csv",
                    "text/csv",
                    key="dl_mpesa_branches_csv",
                )
            st.text(C.format_report(rep, id_cell, value_cell))

    elif st.session_state.active_tool == "sales":
        st.subheader("📊 Branch Sales Report Builder")

        with st.expander("Report Builder Settings (Optional)", expanded=False):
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
                default_store = get_default_file("DEFAULT_STORE_LIST", ("Store List (3).xlsx", "Store List.xlsx"))
                default_tpl = get_default_file(
                    "DEFAULT_TEMPLATE",
                    ("DECEMBER 2026 BRANCH SALES.xlsx", "BRANCH SALES.xlsx"),
                )
                store_bytes = store_up.getvalue() if store_up else read_disk_bytes(str(default_store))
                tpl_bytes = tpl_up.getvalue() if tpl_up else read_disk_bytes(str(default_tpl))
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
                if srep.get("duplicate_stores"):
                    has_diff = any("DIFFERENT" in item for item in srep["duplicate_stores"])
                    box = st.warning if has_diff else st.info
                    box(
                        "Duplicate store entries detected (only one sheet's values were used):\n- "
                        + "\n- ".join(srep["duplicate_stores"])
                    )
                if srep["unmapped_codes"]:
                    st.warning(
                        "Unmapped POS codes with non-zero totals (not included): "
                        + ", ".join(sorted(srep["unmapped_codes"]))
                    )
                for err in srep["unreadable"]:
                    st.error(err)

                out_filename = f"BRANCH_SALES_REPORT_{datetime.now().strftime('%Y%m%d')}.xlsx"
                st.download_button(
                    "Download Branch Sales Report",
                    sales_xlsx,
                    out_filename,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_sales_workbook",
                )
            except Exception as e:
                st.error(f"Error generating report: {e}")

# 5. BOTTOM CONTACT BAR
st.divider()
st.markdown("**Contact & Profiles**")

wa_msg = urllib.parse.quote("Hello, I would like assistance regarding SSP Finance Tools.")
mail_subj = urllib.parse.quote("SSP Finance Tools Inquiry")

c_phone, c_mail, c_li, c_wa, c_st = st.columns(5)

with c_phone:
    st.markdown(
        f"""
        <div class="ssp-contact-card">
            <a href="tel:{CONTACT_PHONE}">📞 Phone Call</a>
            <div class="ssp-contact-sub">{CONTACT_PHONE}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with c_mail:
    st.markdown(
        f"""
        <div class="ssp-contact-card">
            <a href="mailto:{CONTACT_EMAIL}?subject={mail_subj}">✉️ Email</a>
            <div class="ssp-contact-sub">Send Mail</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with c_li:
    st.markdown(
        f"""
        <div class="ssp-contact-card">
            <a href="{CONTACT_LINKEDIN}" target="_blank" rel="noopener noreferrer">💼 LinkedIn</a>
            <div class="ssp-contact-sub">View Profile</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with c_wa:
    st.markdown(
        f"""
        <div class="ssp-contact-card">
            <a href="https://wa.me/{CONTACT_WHATSAPP}?text={wa_msg}" target="_blank" rel="noopener noreferrer">💬 WhatsApp</a>
            <div class="ssp-contact-sub">Send Message</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with c_st:
    st.markdown(
        f"""
        <div class="ssp-contact-card">
            <a href="{CONTACT_STREAMLIT}" target="_blank" rel="noopener noreferrer">🚀 Streamlit</a>
            <div class="ssp-contact-sub">View Handle</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
