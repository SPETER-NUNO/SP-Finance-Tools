import base64
import os
import urllib.parse
from datetime import date, datetime
from pathlib import Path
import streamlit as st
import streamlit_authenticator as stauth
import consolidate as C
import branch_sales as BS
import voucher_printer as VP
import cheque_printer as CP
import reconciler as RC

st.set_page_config(
    page_title="SSP Finance Tools",
    page_icon="💼",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ---------------- IMAGE & AUTHENTICATION CONFIG ----------------
LOGO_FILENAME = "SSP.jpg"  # Matches your uploaded SSP JPEG file

CREDENTIALS = {
    "usernames": {
        "SIMON PETER": {
            "email": "simonpirato@gmail.com",
            "name": "Simon Peter",
            "password": "simonpeter@jaza.ke",  # <-- CHANGE THIS PASSWORD
        },
        "ANDREW KORIR": {
            "email": "andrew@jaza.ke",
            "name": "Andrew Korir",
            "password": "andrew@jaza.ke",  # <-- CHANGE THIS PASSWORD
        },
    }
}

# ---------------- CONTACT DETAILS (UPDATE BEFORE DEPLOYING) ----------------
CONTACT_PHONE = "+254742279984"
CONTACT_WHATSAPP = "254742279984"
CONTACT_EMAIL = "simonpirato@gmail.com"
CONTACT_LINKEDIN = "https://www.linkedin.com/in/simon-peter-519800324/"
CONTACT_STREAMLIT = "https://share.streamlit.io/user/speter-nuno"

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


@st.cache_data
def get_logo_base64(filename: str) -> str | None:
    for candidate in (filename, filename.lower(), filename.upper(), "SSP.jpeg", "ssp.jpeg"):
        img_path = APP_DIR / candidate
        if img_path.exists():
            ext = img_path.suffix.lower().lstrip(".")
            mime = "jpeg" if ext in ("jpg", "jpeg") else ext
            b64 = base64.b64encode(img_path.read_bytes()).decode("utf-8")
            return f"data:image/{mime};base64,{b64}"
    return None


@st.cache_resource
def get_hashed_credentials(raw_creds: dict) -> dict:
    hashed = {"usernames": {}}
    for uname, info in raw_creds["usernames"].items():
        hashed["usernames"][uname] = {
            "email": info["email"],
            "name": info["name"],
            "password": stauth.Hasher.hash(info["password"]),
        }
    return hashed


def load_css() -> None:
    css_path = APP_DIR / "style.css"
    if css_path.exists():
        st.markdown(f"<style>{css_path.read_text(encoding='utf-8')}</style>", unsafe_allow_html=True)
    # Fix Login & Logout button contrast and label visibility
    st.markdown(
        """
        <style>
        div[data-testid="stForm"] button,
        button[kind="secondary"] {
            background-color: #0F2942 !important;
            color: #FFFFFF !important;
            border: 1px solid #0E7C66 !important;
            font-weight: 600 !important;
        }
        div[data-testid="stForm"] button p,
        button[kind="secondary"] p {
            color: #FFFFFF !important;
        }
        div[data-testid="stForm"] label p {
            color: #0F2942 !important;
            font-weight: 600 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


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


load_css()
logo_uri = get_logo_base64(LOGO_FILENAME)

# =====================================================================
# AUTHENTICATION GATE (MUST LOG IN BEFORE ACCESSING ANY TOOLS)
# =====================================================================
authenticator = stauth.Authenticate(
    get_hashed_credentials(CREDENTIALS),
    "ssp_finance_auth_cookie",
    "ssp_finance_secret_key_2026",
    cookie_expiry_days=7,
)

if not st.session_state.get("authentication_status"):
    _, login_col, _ = st.columns([1.2, 1.4, 1.2])
    with login_col:
        if logo_uri:
            st.markdown(
                f'<div style="text-align:center; margin-bottom:10px;"><img src="{logo_uri}" '
                'style="width:110px; height:110px; object-fit:cover; border-radius:50%; '
                'border:3px solid #0E7C66; box-shadow:0 4px 10px rgba(0,0,0,0.12);"></div>',
                unsafe_allow_html=True,
            )
        st.markdown(
            '<h3 style="text-align:center; color:#0F2942; margin-bottom:4px;">SSP Finance Tools</h3>'
            '<p style="text-align:center; color:#555; font-size:0.9rem; margin-bottom:16px;">'
            'Authorized Finance Portal Login</p>',
            unsafe_allow_html=True,
        )
        authenticator.login(location="main")

        if st.session_state.get("authentication_status") is False:
            st.error("Username or password is incorrect.")
        elif st.session_state.get("authentication_status") is None:
            st.info("Please enter your username and password to continue.")
    st.stop()

# =====================================================================
# SESSION STATE INITIALIZATION (LOGGED-IN USERS ONLY)
# =====================================================================
if "active_tool" not in st.session_state:
    st.session_state.active_tool = None
if "mpesa_result" not in st.session_state:
    st.session_state.mpesa_result = None
if "sales_result" not in st.session_state:
    st.session_state.sales_result = None
if "voucher_result" not in st.session_state:
    st.session_state.voucher_result = None
if "cheque_result" not in st.session_state:
    st.session_state.cheque_result = None

# Top User Bar (Avatar, Name & Logout)
user_bar_left, user_bar_mid, user_bar_right = st.columns([4.2, 1.3, 0.8], vertical_alignment="center")
with user_bar_mid:
    avatar_html = (
        f'<img src="{logo_uri}" style="width:30px; height:30px; border-radius:50%; '
        'object-fit:cover; vertical-align:middle; margin-right:8px; border:1.5px solid #0E7C66;">'
        if logo_uri
        else "👤 "
    )
    st.markdown(
        f'<div style="text-align:right; font-size:0.9rem; color:#0F2942;">'
        f'{avatar_html}<strong>{st.session_state.get("name")}</strong></div>',
        unsafe_allow_html=True,
    )
with user_bar_right:
    authenticator.logout("Logout", "main")

HERO_CURVES_SVG = """
<div style="display:flex; justify-content:flex-end; align-items:center;">
  <svg width="360" height="86" viewBox="0 0 360 86" xmlns="http://www.w3.org/2000/svg">
    <defs>
      <linearGradient id="sspGrad" x1="0%" y1="0%" x2="100%" y2="100%">
        <stop offset="0%" stop-color="#0F2942"/>
        <stop offset="100%" stop-color="#0E7C66"/>
      </linearGradient>
    </defs>
    <path d="M18,68 C95,12 215,12 342,46" fill="none" stroke="url(#sspGrad)" stroke-width="5" stroke-linecap="round"/>
    <path d="M48,78 C135,34 235,36 346,64" fill="none" stroke="#D9822B" stroke-width="3.5" stroke-linecap="round"/>
    <circle cx="305" cy="24" r="18" fill="url(#sspGrad)" opacity="0.92"/>
    <text x="305" y="29" text-anchor="middle" fill="#FFFFFF" font-size="13" font-weight="bold">SSP</text>
  </svg>
</div>
"""

BENEFITS_CURVES_SVG = """
<svg width="100%" height="36" viewBox="0 0 340 36" preserveAspectRatio="none" style="margin-top:8px;">
  <path d="M0,28 Q110,4 220,24 T340,12" fill="none" stroke="#0E7C66" stroke-width="3"/>
  <path d="M0,34 Q130,14 250,30 T340,22" fill="none" stroke="#D9822B" stroke-width="2.5"/>
</svg>
"""

# =====================================================================
# FRONT PAGE (COMPLETELY REMOVED ONCE A TOOL IS CLICKED)
# =====================================================================
if st.session_state.active_tool is None:
    st.markdown(
        '<div class="ssp-topbar"><div>Welcome to SSP Finance Tools</div>'
        '<div class="ssp-topbar-sub">Automated Reconciliation &amp; Daily Branch Reporting</div></div>',
        unsafe_allow_html=True,
    )

    hero_left, hero_right = st.columns([1.25, 1], vertical_alignment="center")
    with hero_left:
        brand_icon_html = (
            f'<img src="{logo_uri}" style="width:54px; height:54px; border-radius:10px; object-fit:cover;">'
            if logo_uri
            else "🏦"
        )
        st.markdown(
            f'<div class="ssp-brand-box"><div class="ssp-brand-icon">{brand_icon_html}</div><div>'
            '<div class="ssp-brand-title">SSP FINANCE TOOLS</div>'
            '<div class="ssp-brand-tag">Accurate · Fast · Audit-Ready Financial Reporting</div>'
            "</div></div>",
            unsafe_allow_html=True,
        )
    with hero_right:
        st.markdown(HERO_CURVES_SVG, unsafe_allow_html=True)

    left_col, right_col = st.columns([1.1, 1.4], gap="large")
    with left_col:
        st.markdown(
            '<div class="ssp-benefits-card"><div class="ssp-benefits-title">Why Use SSP Finance Tools?</div>'
            '<ul class="ssp-benefit-list">'
            "<li><strong>Efficiency:</strong> Consolidates multi-branch statements, supplier ledgers, daily POS exports, vouchers, and cheques in seconds.</li>"
            "<li><strong>Time Saving:</strong> Eliminates manual copy-pasting, sheet renaming, voucher typing, and handwritten cheques.</li>"
            "<li><strong>Data Accuracy:</strong> Deduplicates repeated store entries and flags omitted supplier transactions automatically.</li>"
            "<li><strong>Audit Clarity:</strong> Produces consistent summary sheets, totals, and print-ready documents every run.</li>"
            "</ul>" + BENEFITS_CURVES_SVG + "</div>",
            unsafe_allow_html=True,
        )

    with right_col:
        st.markdown("#### Select a Tool")
        h_col1, h_col2, h_col3, h_col4, h_col5 = st.columns(5, vertical_alignment="center")
        with h_col1:
            st.markdown(
                '<div class="ssp-tool-header"><span class="ssp-tool-circle">📒</span>'
                '<span class="ssp-tool-label">M-Pesa Statement Consolidator</span></div>',
                unsafe_allow_html=True,
            )
        with h_col2:
            st.markdown(
                '<div class="ssp-tool-header"><span class="ssp-tool-circle">📊</span>'
                '<span class="ssp-tool-label">Branch Sales Report Builder</span></div>',
                unsafe_allow_html=True,
            )
        with h_col3:
            st.markdown(
                '<div class="ssp-tool-header"><span class="ssp-tool-circle">🧾</span>'
                '<span class="ssp-tool-label">Payment Voucher Printer</span></div>',
                unsafe_allow_html=True,
            )
        with h_col4:
            st.markdown(
                '<div class="ssp-tool-header"><span class="ssp-tool-circle">✍️</span>'
                '<span class="ssp-tool-label">Cheque Printer</span></div>',
                unsafe_allow_html=True,
            )
        with h_col5:
            st.markdown(
                '<div class="ssp-tool-header"><span class="ssp-tool-circle">⚖️</span>'
                '<span class="ssp-tool-label">Supplier Statement Reconciler</span></div>',
                unsafe_allow_html=True,
            )

        b_col1, b_col2, b_col3, b_col4, b_col5 = st.columns(5)
        with b_col1:
            if st.button("Open M-Pesa Consolidator", key="select_tool_mpesa", type="primary", use_container_width=True):
                st.session_state.active_tool = "mpesa"
                st.rerun()
        with b_col2:
            if st.button("Open Branch Sales Builder", key="select_tool_sales", type="primary", use_container_width=True):
                st.session_state.active_tool = "sales"
                st.rerun()
        with b_col3:
            if st.button("Open Voucher Printer", key="select_tool_vouchers", type="primary", use_container_width=True):
                st.session_state.active_tool = "vouchers"
                st.rerun()
        with b_col4:
            if st.button("Open Cheque Printer", key="select_tool_cheques", type="primary", use_container_width=True):
                st.session_state.active_tool = "cheques"
                st.rerun()
        with b_col5:
            if st.button("Open Supplier Reconciler", key="select_tool_reconciler", type="primary", use_container_width=True):
                st.session_state.active_tool = "reconciler"
                st.rerun()

    st.divider()
    st.markdown("**Contact & Profiles**")
    wa_msg = urllib.parse.quote("Hello, I would like assistance regarding SSP Finance Tools.")
    mail_subj = urllib.parse.quote("SSP Finance Tools Inquiry")
    c_phone, c_mail, c_li, c_wa, c_st = st.columns(5)

    with c_phone:
        st.markdown(
            f'<div class="ssp-contact-card"><a href="tel:{CONTACT_PHONE}">📞 Phone Call</a>'
            f'<div class="ssp-contact-sub">{CONTACT_PHONE}</div></div>',
            unsafe_allow_html=True,
        )
    with c_mail:
        st.markdown(
            f'<div class="ssp-contact-card"><a href="mailto:{CONTACT_EMAIL}?subject={mail_subj}">✉️ Email</a>'
            f'<div class="ssp-contact-sub">Send Mail</div></div>',
            unsafe_allow_html=True,
        )
    with c_li:
        st.markdown(
            f'<div class="ssp-contact-card"><a href="{CONTACT_LINKEDIN}" target="_blank" rel="noopener noreferrer">💼 LinkedIn</a>'
            f'<div class="ssp-contact-sub">View Profile</div></div>',
            unsafe_allow_html=True,
        )
    with c_wa:
        st.markdown(
            f'<div class="ssp-contact-card"><a href="https://wa.me/{CONTACT_WHATSAPP}?text={wa_msg}" target="_blank" rel="noopener noreferrer">💬 WhatsApp</a>'
            f'<div class="ssp-contact-sub">Send Message</div></div>',
            unsafe_allow_html=True,
        )
    with c_st:
        st.markdown(
            f'<div class="ssp-contact-card"><a href="{CONTACT_STREAMLIT}" target="_blank" rel="noopener noreferrer">🚀 Streamlit</a>'
            f'<div class="ssp-contact-sub">View Handle</div></div>',
            unsafe_allow_html=True,
        )

# =====================================================================
# ACTIVE TOOL WORKSPACE (ONLY THIS VIEW RENDERS WHEN A TOOL IS ACTIVE)
# =====================================================================
else:
    st.markdown(
        '<div class="ssp-topbar"><div>SSP Finance Tools</div>'
        '<div class="ssp-topbar-sub">Treasury Ledger Workspace</div></div>',
        unsafe_allow_html=True,
    )

    nav_col, _ = st.columns([1.4, 4.6])
    with nav_col:
        if st.button("← Back to Tools", key="btn_back_to_tools", use_container_width=True):
            st.session_state.active_tool = None
            st.rerun()

    if st.session_state.active_tool == "mpesa":
        st.markdown(
            '<div class="ssp-tool-banner"><div class="ssp-tool-banner-title">📒 M-Pesa Statement Consolidator</div>'
            '<div class="ssp-tool-banner-sub">Consolidate branch M-Pesa statements, validate periods, and generate SUMMARY workbooks.</div></div>',
            unsafe_allow_html=True,
        )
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

        act1, act2, _ = st.columns([1.5, 2.2, 2.3])
        with act1:
            run_mpesa = st.button(
                "Consolidate M-Pesa",
                type="primary",
                key="btn_consolidate_mpesa",
                disabled=mpesa_upload is None,
                use_container_width=True,
            )

        if run_mpesa and mpesa_upload:
            csv_bytes = csv_up.getvalue() if csv_up else read_disk_bytes(C.DEFAULT_CSV)
            branches = cached_branches(csv_bytes)
            with st.spinner("Consolidating M-Pesa statements..."):
                xlsx, new_csv, rep = C.consolidate(
                    mpesa_upload.name, mpesa_upload.getvalue(), branches, id_cell, value_cell, value_label
                )
            st.session_state.mpesa_result = {
                "stem": os.path.splitext(mpesa_upload.name)[0],
                "xlsx": xlsx,
                "new_csv": new_csv,
                "rep": rep,
            }

        mres = st.session_state.mpesa_result
        with act2:
            if mres is not None:
                st.download_button(
                    "Download consolidated workbook",
                    mres["xlsx"],
                    f"Consolidated_{mres['stem']}.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_mpesa_workbook",
                    use_container_width=True,
                )

        if mres is not None:
            rep = mres["rep"]
            new_csv = mres["new_csv"]
            st.subheader("Statement period")
            (st.warning if rep["period_mismatch"] or rep["period_unknown"] else st.info)(rep["period_text"])
            for line in rep["period_mismatch"]:
                st.error("Different period: " + line)

            attention = (
                rep["new_branches"] or rep["unidentified"] or rep["duplicates"] or rep["unreadable"]
                or rep["label_missing"] or rep["period_mismatch"] or rep["period_unknown"]
                or rep["matched_by_holder"] or rep["inactive_with_statement"]
            )
            (st.warning if attention else st.success)(
                f"Done: {rep['total_sheets']} sheets + SUMMARY."
                + (" Please review the notices below." if attention else "")
            )
            if rep["new_branches"] or rep["matched_by_holder"]:
                st.download_button(
                    "Download branches_updated.csv", new_csv, "branches_updated.csv",
                    "text/csv", key="dl_mpesa_branches_csv",
                )
            st.text(C.format_report(rep, id_cell, value_cell))

    elif st.session_state.active_tool == "sales":
        st.markdown(
            '<div class="ssp-tool-banner"><div class="ssp-tool-banner-title">📊 Branch Sales Report Builder</div>'
            '<div class="ssp-tool-banner-sub">Build daily store sales sheets from raw POS exports with automatic duplicate store protection.</div></div>',
            unsafe_allow_html=True,
        )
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

        s_act1, s_act2, _ = st.columns([1.8, 2.2, 2.0])
        with s_act1:
            run_sales = st.button(
                "Generate Branch Sales Report",
                type="primary",
                key="btn_generate_sales",
                disabled=sales_upload is None,
                use_container_width=True,
            )

        if run_sales and sales_upload:
            try:
                default_store = get_default_file("DEFAULT_STORE_LIST", ("Store List (3).xlsx", "Store List.xlsx"))
                default_tpl = get_default_file("DEFAULT_TEMPLATE", ("DECEMBER 2026 BRANCH SALES.xlsx", "BRANCH SALES.xlsx"))
                store_bytes = store_up.getvalue() if store_up else read_disk_bytes(str(default_store))
                tpl_bytes = tpl_up.getvalue() if tpl_up else read_disk_bytes(str(default_tpl))
                store_map = cached_store_map(store_bytes)

                with st.spinner("Generating branch sales report..."):
                    sales_xlsx, srep = BS.generate_branch_sales(
                        sales_upload.name, sales_upload.getvalue(), store_map, tpl_bytes, include_template_tab=include_tpl
                    )

                st.session_state.sales_result = {
                    "xlsx": sales_xlsx,
                    "srep": srep,
                    "filename": f"BRANCH_SALES_REPORT_{datetime.now().strftime('%Y%m%d')}.xlsx",
                }
            except Exception as e:
                st.session_state.sales_result = None
                st.error(f"Error generating report: {e}")

        sres = st.session_state.sales_result
        with s_act2:
            if sres is not None:
                st.download_button(
                    "Download Branch Sales Report",
                    sres["xlsx"],
                    sres["filename"],
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_sales_workbook",
                    use_container_width=True,
                )

        if sres is not None:
            srep = sres["srep"]
            st.success(f"Done: {len(srep['dates'])} date sheet(s) generated ({', '.join(srep['dates'])}).")
            if srep.get("duplicate_stores"):
                has_diff = any("DIFFERENT" in item for item in srep["duplicate_stores"])
                box = st.warning if has_diff else st.info
                sep = chr(10) + "- "
                bullet_list = sep.join(srep["duplicate_stores"])
                box(
                    "Duplicate store entries detected (only one sheet's values were used):"
                    + sep
                    + bullet_list
                )
            if srep["unmapped_codes"]:
                st.warning(
                    "Unmapped POS codes with non-zero totals (not included): "
                    + ", ".join(sorted(srep["unmapped_codes"]))
                )
            for err in srep["unreadable"]:
                st.error(err)

    elif st.session_state.active_tool == "vouchers":
        st.markdown(
            '<div class="ssp-tool-banner"><div class="ssp-tool-banner-title">🧾 Payment Voucher Printer</div>'
            '<div class="ssp-tool-banner-sub">Populate 2-up Jaza payment vouchers directly from your supplier payment schedule.</div></div>',
            unsafe_allow_html=True,
        )

        with st.expander("Voucher Settings (Optional)", expanded=False):
            v1, v2, v3 = st.columns(3)
            voucher_date = v1.date_input("Voucher Date", value=date.today(), key="voucher_date_input")
            processed_by = v2.text_input("Processed By", value=VP.DEFAULT_PROCESSED_BY, key="voucher_processed_by")
            bottom_offset = v3.number_input(
                "Bottom Voucher Y-Offset",
                value=float(VP.BOTTOM_OFFSET),
                step=0.5,
                key="voucher_bottom_offset",
            )
            tpl_pdf_up = st.file_uploader(
                "Override Voucher Template (.pdf)",
                type=["pdf"],
                key="voucher_tpl_override",
            )

        suppliers_upload = st.file_uploader(
            "Upload Supplier Schedule (.xlsx, .xls, or .csv)",
            type=["xlsx", "xls", "csv"],
            key="voucher_schedule_upload",
        )

        v_act1, v_act2, _ = st.columns([1.8, 2.2, 2.0])
        with v_act1:
            run_vouchers = st.button(
                "Generate Payment Vouchers",
                type="primary",
                key="btn_generate_vouchers",
                disabled=suppliers_upload is None,
                use_container_width=True,
            )

        if run_vouchers and suppliers_upload:
            try:
                if tpl_pdf_up is not None:
                    tpl_bytes = tpl_pdf_up.getvalue()
                elif os.path.exists(VP.DEFAULT_TEMPLATE):
                    tpl_bytes = read_disk_bytes(VP.DEFAULT_TEMPLATE)
                else:
                    raise FileNotFoundError(
                        "template.pdf was not found in the app directory. Please upload it under Voucher Settings."
                    )

                with st.spinner("Generating payment vouchers PDF..."):
                    pdf_bytes, vrep = VP.generate_vouchers(
                        suppliers_upload.name,
                        suppliers_upload.getvalue(),
                        tpl_bytes,
                        voucher_date=voucher_date,
                        processed_by=processed_by,
                        bottom_offset=bottom_offset,
                    )

                st.session_state.voucher_result = {
                    "pdf": pdf_bytes,
                    "vrep": vrep,
                    "filename": f"Jaza_Vouchers_{voucher_date.strftime('%Y-%m-%d')}.pdf",
                }
            except Exception as e:
                st.session_state.voucher_result = None
                st.error(f"Error generating vouchers: {e}")

        vres = st.session_state.voucher_result
        with v_act2:
            if vres is not None:
                st.download_button(
                    "Download Vouchers PDF",
                    vres["pdf"],
                    vres["filename"],
                    "application/pdf",
                    key="dl_vouchers_pdf",
                    use_container_width=True,
                )

        if vres is not None:
            vrep = vres["vrep"]
            st.success(
                f"Done: Created {vres['filename']} with {vrep['voucher_count']} voucher(s) "
                f"across {vrep['page_count']} page(s)."
            )
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Vouchers", vrep["voucher_count"])
            m2.metric("Pages (2-up)", vrep["page_count"])
            m3.metric("Total Payable", f"KES {vrep['total_payable']:,.2f}")
            m4.metric("Total 2% W/Tax", f"KES {vrep['total_wtax']:,.2f}")

    elif st.session_state.active_tool == "cheques":
        CP.render_cheque_printer(st, datetime)

    elif st.session_state.active_tool == "reconciler":
        st.markdown(
            '<div class="ssp-tool-banner"><div class="ssp-tool-banner-title">⚖️ Supplier Statement Reconciler</div>'
            '<div class="ssp-tool-banner-sub">Reconcile any supplier SOA (Excel/CSV/PDF) against MD365 Business Central Vendor Ledger entries.</div></div>',
            unsafe_allow_html=True,
        )
        RC.render_reconciler_ui()
