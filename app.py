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
CONTACT_PHONE = "+254742279984"
CONTACT_WHATSAPP = "254742279984"
CONTACT_EMAIL = "simonpirato@gmail.com"
CONTACT_LINKEDIN = "https://www.linkedin.com/in/simon pirato"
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


def load_css() -> None:
    css_path = APP_DIR / "style.css"
    if css_path.exists():
        st.markdown(f"<style>{css_path.read_text(encoding='utf-8')}</style>", unsafe_allow_html=True)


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
    st.session_state.active_tool = None
if "mpesa_result" not in st.session_state:
    st.session_state.mpesa_result = None
if "sales_result" not in st.session_state:
    st.session_state.sales_result = None

load_css()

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
        st.markdown(
            '<div class="ssp-brand-box"><div class="ssp-brand-icon">🏦</div><div>'
            '<div class="ssp-brand-title">SSP FINANCE TOOLS</div>'
            '<div class="ssp-brand-tag">Accurate · Fast · Audit-Ready Financial Reporting</div>'
            "</div></div>",
            unsafe_allow_html=True,
        )
    with hero_right:
        st.markdown(HERO_CURVES_SVG, unsafe_allow_html=True)

    left_col, right_col = st.columns([1.15, 1.35], gap="large")
    with left_col:
        st.markdown(
            '<div class="ssp-benefits-card"><div class="ssp-benefits-title">Why Use SSP Finance Tools?</div>'
            '<ul class="ssp-benefit-list">'
            "<li><strong>Efficiency:</strong> Consolidates multi-branch statements and daily POS exports in seconds.</li>"
            "<li><strong>Time Saving:</strong> Eliminates manual copy-pasting, sheet renaming, and formula re-entry.</li>"
            "<li><strong>Data Accuracy:</strong> Deduplicates repeated store entries and flags unmapped POS codes automatically.</li>"
            "<li><strong>Audit Clarity:</strong> Produces consistent summary sheets, totals, and exception logs every run.</li>"
            "</ul>" + BENEFITS_CURVES_SVG + "</div>",
            unsafe_allow_html=True,
        )

    with right_col:
        st.markdown("#### Select a Tool")
        h_col1, h_col2 = st.columns(2, vertical_alignment="center")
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

        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("Open M-Pesa Consolidator", key="select_tool_mpesa", type="primary", use_container_width=True):
                st.session_state.active_tool = "mpesa"
                st.rerun()
        with b_col2:
            if st.button("Open Branch Sales Builder", key="select_tool_sales", type="primary", use_container_width=True):
                st.session_state.active_tool = "sales"
                st.rerun()

    st.divider()
    st.markdown("**Contact & Profiles**")
    wa_msg =
