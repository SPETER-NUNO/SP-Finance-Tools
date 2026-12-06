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
    st.session_state.active_tool = None

st.markdown(
    f"""
    <style>
        .stApp, [data-testid="stAppViewContainer"] {{
            background-color: #F8FAFC;
            color: {NAVY};
        }}
        .block-container {{
            padding-top: 2.5rem;
            padding-bottom: 2.2rem;
            max-width: 1220px;
        }}
        /* Top bar */
        .ssp-topbar {{
            background: linear-gradient(90deg, {NAVY} 0%, #153A5C 70%, {EMERALD} 100%);
            color: #FFFFFF;
            padding: 11px 18px;
            border-radius: 8px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-weight: 600;
            font-size: 0.95rem;
            margin-bottom: 14px;
            box-shadow: 0 2px 8px rgba(15, 41, 66, 0.08);
        }}
        .ssp-topbar-sub {{
            font-weight: 400;
            font-size: 0.82rem;
            opacity: 0.92;
        }}
        /* Tool view banner */
        .ssp-tool-banner {{
            background: linear-gradient(120deg, {NAVY} 0%, #153A5C 65%, {EMERALD} 100%);
            color: #FFFFFF;
            border-radius: 10px;
            padding: 16px 20px;
            margin-bottom: 16px;
            border-left: 6px solid {AMBER};
            box-shadow: 0 3px 10px rgba(15, 41, 66, 0.08);
        }}
        .ssp-tool-banner-title {{
            font-size: 1.35rem;
            font-weight: 800;
            margin: 0;
            line-height: 1.2;
        }}
        .ssp-tool-banner-sub {{
            font-size: 0.86rem;
            opacity: 0.92;
            margin-top: 4px;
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
            flex-shrink: 0;
        }}
        .ssp-tool-label {{
            font-weight: 700;
            color: {NAVY};
            font-size: 1rem;
        }}
        /* File uploader & expander polish */
        [data-testid="stFileUploader"] section {{
            background-
