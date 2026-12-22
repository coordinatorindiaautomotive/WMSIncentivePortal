"""
India Automotives Warehouse Incentive Tracker
Production Streamlit App backed by Supabase (PostgreSQL)

Run with:
    streamlit run app.py
"""

from __future__ import annotations

import html
import time
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import db
from engine import (
    DEFAULT_CONFIG,
    DEFAULT_FLOOR_CONFIG,
    DEFAULT_FLOOR_MASTER,
    analyze_unmapped_items,
    build_stock_index,
    clean_num,
    clean_str,
    compute_all,
    compute_floor_lookup,
    find_matching_col,
    fmt_inr,
    js_round,
    parse_config,
    parse_raw,
)
from export_excel import (
    BINNER_SPLIT_COLS,
    DAY_FLOOR_COLS,
    FLOOR_POOL_COLS,
    NEAR_MISS_COLS,
    ROLE_MONTHLY_COLS,
    build_full_workbook,
    build_single_sheet_excel,
)

# ---------------------------------------------------------------------------
# Page Config & Brand Palette
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="India Automotives — Warehouse Incentive Tracker",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

NAVY = "#002b5c"
DARK_NAVY = "#001a38"
BLUE = "#1e40af"
TEAL = "#0f766e"
PURPLE = "#7c3aed"
RED = "#ed1c24"
SLATE_BG = "#f1f5f9"

ROLE_COLORS = {
    "Picker": BLUE,
    "Checker": TEAL,
    "Helper": PURPLE,
    "Binner": RED,
}

NAV_ITEMS = [
    ("Overview", "📊", None),
    ("Executive Summary", "🗂️", None),
    ("Pickers", "📦", "Picker"),
    ("Checkers", "✅", "Checker"),
    ("Helpers", "🤝", "Helper"),
    ("Binners", "🏗️", "Binner"),
    ("Floor-Wise Payout", "🏢", None),
    ("Uploader Center", "☁️", None),
    ("Admin Console", "⚙️", None),
]

# ---------------------------------------------------------------------------
# Global Corporate CSS (HDFC Executive Theme)
# ---------------------------------------------------------------------------

CORPORATE_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

/* ---- Base Typography (never override Streamlit Material Icons!) ---- */
html, body, .stApp, p, span, div, h1, h2, h3, h4, h5, label, input, select, textarea, button, table {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
[data-testid="stIconMaterial"],
.material-symbols-rounded,
.material-symbols-outlined {
    font-family: 'Material Symbols Rounded', 'Material Symbols Outlined', sans-serif !important;
}

.stApp {
    background-color: #f1f5f9;
    color: #0f172a;
    overflow-x: hidden;
}

/* ---- Main Content Canvas (Balanced widescreen margins & zero overflow) ---- */
[data-testid="stMainBlockContainer"],
.block-container {
    padding: 0.5rem 1.45rem 2.25rem 1.45rem !important;
    max-width: 100% !important;
    overflow-x: hidden;
}
[data-testid="stMain"] [data-testid="column"] {
    min-width: 0 !important;
}

/* ---- Top Streamlit Chrome (keeps sidebar expand/collapse button visible!) ---- */
footer { visibility: hidden; }
header[data-testid="stHeader"] {
    background: transparent !important;
    height: 2.2rem !important;
    min-height: 2.2rem !important;
    z-index: 99 !important;
}
[data-testid="stExpandSidebarButton"] {
    background: #002b5c !important;
    color: #ffffff !important;
    border-radius: 0 8px 8px 0 !important;
}

/* ---- Headings & Captions Readability ---- */
h1, h2, h3, h4 {
    color: #002b5c !important;
    letter-spacing: -0.015em;
}
[data-testid="stCaptionContainer"],
[data-testid="stCaptionContainer"] p {
    color: #475569 !important;
    font-size: 0.82rem !important;
    line-height: 1.45 !important;
}

/* ---- Top Red / Blue Corporate Ribbon ---- */
.ia-ribbon {
    height: 4px;
    width: 100%;
    border-radius: 4px;
    background: linear-gradient(90deg, #ed1c24 0%, #ed1c24 20%, #1e40af 20%, #002b5c 100%);
    margin-bottom: 0.65rem;
}

/* ---- Slim Executive Header Banner ---- */
.ia-header {
    background: linear-gradient(135deg, #001a38 0%, #002b5c 62%, #1e40af 100%);
    color: #ffffff;
    border-radius: 10px;
    padding: 0.68rem 1.15rem;
    min-height: 3.45rem;
    box-shadow: 0 3px 12px rgba(0, 43, 92, 0.16);
    border-bottom: 3px solid #ed1c24;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 0.55rem 0.9rem;
}
.ia-header-left {
    display: flex;
    align-items: center;
    gap: 0.72rem;
    min-width: 0;
    flex: 1 1 auto;
}
.ia-header-badge {
    background: linear-gradient(135deg, #ed1c24 0%, #b91c1c 100%);
    color: #ffffff;
    font-weight: 800;
    font-size: 0.88rem;
    letter-spacing: 0.05em;
    padding: 0.36rem 0.58rem;
    border-radius: 8px;
    box-shadow: 0 2px 6px rgba(237, 28, 36, 0.4);
    flex-shrink: 0;
}
.ia-header-title {
    font-size: 1.1rem;
    font-weight: 800;
    color: #ffffff;
    letter-spacing: -0.015em;
    line-height: 1.2;
}
.ia-header-sub {
    font-size: 0.76rem;
    color: #dbeafe;
    margin-top: 2px;
}
.ia-header-meta {
    display: flex;
    gap: 0.5rem;
    align-items: center;
    flex-shrink: 0;
}
.ia-header-pill {
    display: inline-block;
    background: rgba(255, 255, 255, 0.15);
    border: 1px solid rgba(255, 255, 255, 0.28);
    border-radius: 999px;
    padding: 0.22rem 0.7rem;
    font-size: 0.74rem;
    font-weight: 600;
    color: #ffffff;
    white-space: nowrap;
}
.ia-speed-pill {
    display: inline-block;
    background: rgba(16, 185, 129, 0.24);
    border: 1px solid rgba(110, 231, 183, 0.5);
    border-radius: 999px;
    padding: 0.22rem 0.6rem;
    font-size: 0.72rem;
    font-weight: 700;
    color: #ecfdf5;
    white-space: nowrap;
}

/* ---- Light-Area Buttons (matches reference index.html color system) ---- */
section[data-testid="stMain"] div.stButton > button,
section[data-testid="stMain"] div.stDownloadButton > button {
    border-radius: 10px !important;
    font-weight: 600 !important;
    font-size: 0.82rem !important;
    min-height: 2.5rem !important;
    height: 2.5rem !important;
    margin: 0 !important;
    transition: all 0.14s ease !important;
}
section[data-testid="stMain"] div.stButton > button[kind="secondary"],
section[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-secondary"],
section[data-testid="stMain"] div.stDownloadButton > button[kind="secondary"],
section[data-testid="stMain"] div.stDownloadButton > button[data-testid="stBaseButton-secondary"] {
    background: #ffffff !important;
    color: #0f172a !important;
    border: 1px solid #cbd5e1 !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
}
section[data-testid="stMain"] div.stButton > button[kind="secondary"]:hover,
section[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-secondary"]:hover,
section[data-testid="stMain"] div.stDownloadButton > button[kind="secondary"]:hover,
section[data-testid="stMain"] div.stDownloadButton > button[data-testid="stBaseButton-secondary"]:hover {
    border-color: #1e40af !important;
    color: #002b5c !important;
    background: #eff6ff !important;
}
/* Primary action buttons (Save / Save Rules / Map & Save) = Blue -> Navy */
section[data-testid="stMain"] div.stButton > button[kind="primary"],
section[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-primary"] {
    background: linear-gradient(135deg, #1e40af 0%, #002b5c 100%) !important;
    color: #ffffff !important;
    border: 1px solid #002b5c !important;
    box-shadow: 0 2px 6px rgba(0, 43, 92, 0.22);
}
section[data-testid="stMain"] div.stButton > button[kind="primary"]:hover,
section[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-primary"]:hover {
    filter: brightness(1.09);
}
/* Primary Excel Export buttons = Emerald Green (matches index.html .btn.x) */
section[data-testid="stMain"] div.stDownloadButton > button[kind="primary"],
section[data-testid="stMain"] div.stDownloadButton > button[data-testid="stBaseButton-primary"] {
    background: linear-gradient(135deg, #059669 0%, #047857 100%) !important;
    color: #ffffff !important;
    border: 1px solid #047857 !important;
    box-shadow: 0 2px 6px rgba(5, 150, 105, 0.25);
}
section[data-testid="stMain"] div.stDownloadButton > button[kind="primary"]:hover,
section[data-testid="stMain"] div.stDownloadButton > button[data-testid="stBaseButton-primary"]:hover {
    filter: brightness(1.08);
}

/* ---- Kill negative markdown margin inside horizontal rows (pixel-flush banner + button!) ---- */
section[data-testid="stMain"] [data-testid="stHorizontalBlock"] [data-testid="stMarkdown"],
section[data-testid="stMain"] [data-testid="stHorizontalBlock"] [data-testid="stMarkdownContainer"],
section[data-testid="stMain"] [data-testid="stHorizontalBlock"] [data-testid="stMarkdownContainer"] p {
    margin: 0 !important;
    padding: 0 !important;
}
/* Keep tiny clearance above dataframes so hover toolbar never touches buttons */
section[data-testid="stMain"] [data-testid="stDataFrame"] {
    margin-top: 0.32rem !important;
}

/* ---- Crisp Form / Filter Inputs ---- */
[data-testid="stDateInput"] label,
[data-testid="stSelectbox"] label,
[data-testid="stTextInput"] label,
[data-testid="stNumberInput"] label {
    font-size: 0.74rem !important;
    font-weight: 700 !important;
    color: #334155 !important;
    margin-bottom: 0.2rem !important;
}
[data-testid="stMain"] input,
[data-testid="stMain"] select {
    color: #0f172a !important;
}

/* ---- White Card Containers (st.container border=True) ---- */
[data-testid="stMain"] [data-testid="stVerticalBlock"] > [data-testid="stContainer"],
[data-testid="stMain"] div[style*="border: 1px solid"] {
    border-radius: 12px !important;
}

/* ---- Tab Styling (Admin Console) ---- */
button[data-baseweb="tab"] {
    font-weight: 600 !important;
    font-size: 0.88rem !important;
    color: #475569 !important;
    padding: 0.55rem 1.05rem !important;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: #002b5c !important;
    font-weight: 800 !important;
    border-bottom: 3px solid #ed1c24 !important;
}

/* ---- Dark Navy Executive Sidebar (exact index.html proportions, zero clipping/overlap) ---- */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #002b5c 0%, #001a38 100%) !important;
    border-right: 1px solid rgba(255, 255, 255, 0.10);
    min-width: 274px !important;
    max-width: 274px !important;
    width: 274px !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarHeader"] {
    padding: 0.35rem 0.6rem 0 0.6rem !important;
    min-height: 1.6rem !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] button {
    color: #cbd5e1 !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
    padding: 0.25rem 0.85rem 1.1rem 0.85rem !important;
}
/* Clean vertical spacing & kill Streamlit's negative markdown margin */
section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.28rem !important;
}
section[data-testid="stSidebar"] [data-testid="stMarkdown"],
section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] {
    margin: 0 !important;
    padding: 0 !important;
}

/* Brand Header Card (34px logo, 13.5px title, red bottom accent line — matches index.html .sbB) */
.ia-side-brand {
    display: flex;
    align-items: center;
    gap: 11px;
    padding: 13px 12px 13px 12px;
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(255, 255, 255, 0.10);
    border-radius: 11px;
    margin-bottom: 6px;
    position: relative;
    overflow: hidden;
}
.ia-side-brand::after {
    content: "";
    position: absolute;
    left: 0; right: 0; bottom: 0;
    height: 2px;
    background: linear-gradient(90deg, #ed1c24 0%, #ed1c24 42%, transparent 100%);
}
.ia-logo-box {
    width: 34px;
    height: 34px;
    min-width: 34px;
    border-radius: 9px;
    background: linear-gradient(135deg, #ed1c24 0%, #b91c1c 100%);
    color: #ffffff;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 800;
    font-size: 13.5px;
    letter-spacing: 0.02em;
    box-shadow: 0 3px 10px rgba(237, 28, 36, 0.42);
}
.ia-side-brand-txt {
    min-width: 0;
    flex: 1 1 auto;
    overflow: hidden;
}
.ia-side-title {
    font-size: 13.5px;
    font-weight: 800;
    color: #ffffff;
    line-height: 1.25;
    white-space: nowrap;
}
.ia-side-sub {
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.07em;
    color: #94b8de;
    margin-top: 2px;
    display: flex;
    align-items: center;
    gap: 6px;
    white-space: nowrap;
}
.ia-live-dot {
    width: 7px;
    height: 7px;
    border-radius: 50%;
    background: #22c55e;
    box-shadow: 0 0 0 3px rgba(34, 197, 94, 0.25);
    display: inline-block;
    flex-shrink: 0;
}

/* Section Labels (explicit clearance below via line-height & padding — ZERO overlap!) */
.ia-nav-section {
    display: block;
    font-size: 10px;
    font-weight: 700;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    color: #7ea4cb;
    padding: 12px 10px 6px 10px;
    margin: 0;
    line-height: 1.3;
    text-align: left;
}

/* Sidebar Nav Buttons */
section[data-testid="stSidebar"] div.stButton {
    margin: 0 !important;
}
section[data-testid="stSidebar"] div.stButton > button {
    width: 100% !important;
    display: flex !important;
    align-items: center !important;
    justify-content: flex-start !important;
    text-align: left !important;
    background: transparent !important;
    border: 1px solid transparent !important;
    border-left: 3px solid transparent !important;
    color: #e2e8f0 !important;
    border-radius: 8px !important;
    padding: 0.42rem 0.72rem !important;
    min-height: 2.3rem !important;
    height: 2.3rem !important;
    font-size: 0.85rem !important;
    font-weight: 500 !important;
    transition: background 0.14s ease, color 0.14s ease !important;
}
section[data-testid="stSidebar"] div.stButton > button > div,
section[data-testid="stSidebar"] div.stButton > button [data-testid="stMarkdownContainer"] {
    width: 100% !important;
    display: flex !important;
    justify-content: flex-start !important;
    align-items: center !important;
    text-align: left !important;
}
section[data-testid="stSidebar"] div.stButton > button p {
    width: 100% !important;
    text-align: left !important;
    font-size: 0.85rem !important;
    color: inherit !important;
    margin: 0 !important;
    white-space: nowrap !important;
    overflow: hidden !important;
    text-overflow: ellipsis !important;
}
section[data-testid="stSidebar"] div.stButton > button:hover {
    background: rgba(255, 255, 255, 0.11) !important;
    color: #ffffff !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] div.stButton > button[data-testid="stBaseButton-primary"] {
    background: linear-gradient(90deg, rgba(37, 99, 235, 0.48) 0%, rgba(30, 64, 175, 0.22) 100%) !important;
    color: #ffffff !important;
    font-weight: 700 !important;
    border-color: rgba(147, 197, 253, 0.34) !important;
    border-left: 3px solid #ed1c24 !important;
    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.24);
}

/* Sidebar Footer Utility Buttons (Policy | Refresh) */
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] {
    gap: 0.5rem !important;
}
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] div.stButton > button {
    justify-content: center !important;
    text-align: center !important;
    background: rgba(255, 255, 255, 0.09) !important;
    border: 1px solid rgba(148, 163, 184, 0.3) !important;
    border-left: 1px solid rgba(148, 163, 184, 0.3) !important;
    padding: 0.32rem 0.4rem !important;
    min-height: 2.15rem !important;
    height: 2.15rem !important;
    color: #f8fafc !important;
}
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] div.stButton > button > div,
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] div.stButton > button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] div.stButton > button p {
    justify-content: center !important;
    text-align: center !important;
    font-size: 0.8rem !important;
    font-weight: 600 !important;
}
section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] div.stButton > button:hover {
    background: rgba(255, 255, 255, 0.18) !important;
    border-color: rgba(147, 197, 253, 0.55) !important;
}

/* Sidebar Divider & Status Card */
.ia-side-divider {
    border: none;
    border-top: 1px solid rgba(148, 163, 184, 0.24);
    margin: 0.5rem 0 0.3rem 0;
}
.ia-side-status {
    background: rgba(15, 23, 42, 0.52);
    border: 1px solid rgba(148, 163, 184, 0.22);
    border-radius: 10px;
    padding: 0.65rem 0.78rem;
    margin-top: 0.35rem;
    font-size: 0.76rem;
    line-height: 1.75;
}
.ia-status-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    color: #cbd5e1;
}
.ia-status-val {
    color: #ffffff;
    font-weight: 700;
}
.ia-gate-on {
    background: rgba(16, 185, 129, 0.25);
    color: #a7f3d0;
    border: 1px solid rgba(110, 231, 183, 0.45);
    border-radius: 999px;
    padding: 1px 8px;
    font-size: 0.68rem;
    font-weight: 700;
    line-height: 1.4;
}
.ia-gate-off {
    background: rgba(148, 163, 184, 0.22);
    color: #e2e8f0;
    border: 1px solid rgba(148, 163, 184, 0.35);
    border-radius: 999px;
    padding: 1px 8px;
    font-size: 0.68rem;
    font-weight: 700;
    line-height: 1.4;
}
.ia-side-copy {
    font-size: 0.7rem;
    color: #94a3b8;
    text-align: center;
    margin-top: 0.55rem;
    letter-spacing: 0.02em;
}

/* ---- KPI Cards (Crisp contrast & spacing) ---- */
.ia-kpi-grid {
    display: grid;
    grid-template-columns: 1.3fr repeat(4, 1fr);
    gap: 0.85rem;
    margin: 0.25rem 0 0.75rem 0;
}
.ia-kpi-card {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 1rem 1.1rem;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.06);
    position: relative;
    overflow: hidden;
    transition: transform 0.15s ease, box-shadow 0.15s ease;
}
.ia-kpi-card:hover {
    transform: translateY(-2px);
    box-shadow: 0 6px 16px rgba(15, 23, 42, 0.10);
}
.ia-kpi-card::before {
    content: "";
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 4px;
    background: var(--accent, #1e40af);
}
.ia-kpi-hero {
    background: linear-gradient(135deg, #001a38 0%, #002b5c 70%, #1e40af 100%);
    color: #ffffff;
    border: none;
    box-shadow: 0 6px 18px rgba(0, 43, 92, 0.22);
}
.ia-kpi-hero::before {
    background: #ed1c24;
    height: 4px;
}
.ia-kpi-label {
    font-size: 0.74rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    color: #475569;
    margin-bottom: 0.35rem;
}
.ia-kpi-hero .ia-kpi-label {
    color: #dbeafe;
}
.ia-kpi-val {
    font-size: 1.6rem;
    font-weight: 800;
    color: #002b5c;
    letter-spacing: -0.02em;
    line-height: 1.15;
    font-variant-numeric: tabular-nums;
}
.ia-kpi-hero .ia-kpi-val {
    font-size: 1.85rem;
    color: #ffffff;
}
.ia-kpi-sub {
    font-size: 0.78rem;
    font-weight: 500;
    color: #475569;
    margin-top: 0.38rem;
}
.ia-kpi-hero .ia-kpi-sub {
    color: #dbeafe;
}

/* ---- Mini KPI Strip ---- */
.ia-mini-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 0.85rem;
    margin-bottom: 0.75rem;
}
.ia-mini-card {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-left: 4px solid #002b5c;
    border-radius: 10px;
    padding: 0.72rem 1.05rem;
    display: flex;
    justify-content: space-between;
    align-items: center;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
}
.ia-mini-label {
    font-size: 0.76rem;
    font-weight: 700;
    color: #334155;
    text-transform: uppercase;
    letter-spacing: 0.04em;
}
.ia-mini-val {
    font-size: 1.2rem;
    font-weight: 800;
    color: #002b5c;
    font-variant-numeric: tabular-nums;
}

/* ---- Card Titles ---- */
.ia-card-title {
    font-size: 0.94rem;
    font-weight: 700;
    color: #002b5c;
    margin-bottom: 0.5rem;
    padding-bottom: 0.4rem;
    border-bottom: 2px solid #e2e8f0;
    display: flex;
    align-items: center;
    justify-content: space-between;
}
.ia-card-title-accent {
    border-left: 4px solid #ed1c24;
    padding-left: 0.55rem;
}

/* ---- Executive Summary 2x2 Role Cards ---- */
.ia-role-hdr {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 0.7rem 1rem;
    border-radius: 10px 10px 0 0;
    color: #ffffff;
    font-weight: 700;
    font-size: 0.9rem;
}
.ia-role-hdr-amt {
    font-size: 1.18rem;
    font-weight: 800;
    font-variant-numeric: tabular-nums;
}
.ia-exec-tbl-wrap {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-top: none;
    border-radius: 0 0 10px 10px;
    max-height: 330px;
    overflow-y: auto;
    margin-bottom: 0.85rem;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
}
table.ia-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.83rem;
}
table.ia-table th {
    background: #eff6ff;
    color: #002b5c;
    font-weight: 700;
    font-size: 0.72rem;
    text-transform: uppercase;
    letter-spacing: 0.04em;
    padding: 0.55rem 0.7rem;
    text-align: left;
    border-bottom: 2px solid #bfdbfe;
    position: sticky;
    top: 0;
    z-index: 1;
}
table.ia-table th.num, table.ia-table td.num {
    text-align: right;
    font-variant-numeric: tabular-nums;
}
table.ia-table td {
    padding: 0.48rem 0.7rem;
    border-bottom: 1px solid #f1f5f9;
    color: #0f172a;
}
table.ia-table tr:nth-child(even) td {
    background: #fafcff;
}
table.ia-table tfoot td {
    background: #e8effa;
    color: #002b5c;
    font-weight: 800;
    border-top: 2px solid #002b5c;
    padding: 0.55rem 0.7rem;
    position: sticky;
    bottom: 0;
}

/* ---- Status Pills ---- */
.ia-pill {
    display: inline-block;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 700;
    white-space: nowrap;
}
.ia-pill-green { background: #dcfce7; color: #166534; }
.ia-pill-red   { background: #fee2e2; color: #991b1b; }
.ia-pill-amber { background: #fef3c7; color: #92400e; }
.ia-pill-gray  { background: #f1f5f9; color: #334155; }

/* ---- Uploader Card ---- */
.ia-upload-hdr {
    display: flex;
    justify-content: space-between;
    align-items: center;
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-left: 4px solid #1e40af;
    border-radius: 8px;
    padding: 0.68rem 0.95rem;
    margin-bottom: 0.4rem;
}
.ia-upload-title {
    font-weight: 700;
    color: #002b5c;
    font-size: 0.94rem;
}
.ia-upload-tbl {
    font-size: 0.76rem;
    color: #475569;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
}
.ia-upload-count {
    background: #002b5c;
    color: #ffffff;
    font-weight: 700;
    font-size: 0.78rem;
    padding: 3px 11px;
    border-radius: 999px;
    font-variant-numeric: tabular-nums;
}

/* ---- Data Quality / Diagnostics Bar ---- */
.ia-dq-bar {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-left: 4px solid #002b5c;
    border-radius: 8px;
    padding: 0.55rem 0.95rem;
    font-size: 0.8rem;
    color: #334155;
    display: flex;
    flex-wrap: wrap;
    gap: 0.5rem 1.15rem;
    margin-bottom: 0.7rem;
}
.ia-dq-item b { color: #002b5c; }

/* ---- Total Footer Strip (fixed: NO negative margin clipping scrollbars!) ---- */
.ia-total-strip {
    background: #e8effa;
    border: 1px solid #cbd5e1;
    border-top: 2px solid #002b5c;
    border-radius: 8px;
    padding: 0.55rem 1rem;
    display: flex;
    flex-wrap: wrap;
    gap: 0.6rem 1.6rem;
    font-size: 0.85rem;
    font-weight: 700;
    color: #002b5c;
    margin-top: 0.2rem;
    margin-bottom: 0.85rem;
    font-variant-numeric: tabular-nums;
}

/* ---- Admin Console Executive Table Cards (matches reference index.html .su) ---- */
.ia-admin-hdr {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 0.95rem;
    border-radius: 10px;
    border-bottom: 2px solid #ed1c24;
    color: #ffffff;
    font-weight: 700;
    font-size: 0.9rem;
    height: 2.5rem;
    min-height: 2.5rem;
    margin: 0;
}
.ia-admin-hdr-navy   { background: linear-gradient(90deg, #001f4d 0%, #002b5c 100%); }
.ia-admin-hdr-blue   { background: linear-gradient(90deg, #1e40af 0%, #2563eb 100%); }
.ia-admin-hdr-purple { background: linear-gradient(90deg, #7c3aed 0%, #9333ea 100%); }
.ia-admin-colhdr {
    display: grid;
    padding: 0.48rem 0.65rem;
    background: #eff6ff;
    border-bottom: 2px solid #bfdbfe;
    border-radius: 4px;
    font-size: 0.69rem;
    font-weight: 700;
    color: #002b5c;
    text-transform: uppercase;
    letter-spacing: 0.04em;
    align-items: center;
    margin: 0.25rem 0 0.15rem 0;
}
.ia-admin-num {
    font-size: 0.84rem;
    font-weight: 700;
    color: #002b5c;
    text-align: center;
    padding-top: 0.15rem;
}
.ia-admin-row-text {
    font-size: 0.85rem;
    color: #0f172a;
    padding: 0.2rem 0.25rem;
}
.ia-admin-row-muted {
    font-size: 0.82rem;
    color: #475569;
    padding: 0.2rem 0.25rem;
}
.ia-admin-divider {
    border: none;
    border-top: 1px solid #f1f5f9;
    margin: 0.08rem 0;
}
.ia-floor-badge {
    display: inline-block;
    background: #eff6ff;
    color: #1e40af;
    border: 1px solid #bfdbfe;
    border-radius: 999px;
    padding: 2px 9px;
    font-size: 0.73rem;
    font-weight: 700;
    margin-right: 5px;
}

/* ---- Hide cramped -/+ stepper buttons inside narrow number inputs ---- */
button[data-testid="stNumberInputStepDown"],
button[data-testid="stNumberInputStepUp"] {
    display: none !important;
}
[data-testid="stNumberInput"] input {
    text-align: center !important;
    padding-left: 0.35rem !important;
    padding-right: 0.35rem !important;
}

@media (max-width: 1360px) {
    .ia-kpi-grid { grid-template-columns: repeat(3, 1fr); }
    .ia-kpi-hero { grid-column: span 2; }
}
@media (max-width: 980px) {
    .ia-kpi-grid { grid-template-columns: repeat(2, 1fr); }
    .ia-kpi-hero { grid-column: span 2; }
    .ia-mini-grid { grid-template-columns: 1fr; }
}
@media (max-width: 680px) {
    .ia-kpi-grid { grid-template-columns: 1fr; }
    .ia-kpi-hero { grid-column: span 1; }
}
</style>
"""

st.markdown(CORPORATE_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Cached Data Loaders & Computation Engine
# ---------------------------------------------------------------------------

@st.cache_data(ttl=1800, show_spinner=False)
def load_all_tables() -> Dict[str, Any]:
    """Load all 8 Supabase tables concurrently + pre-filter 100k+ bill_data to active WMS bills."""
    bundle = db.fetch_all_tables_parallel()
    raw_df = bundle.get("raw_df", pd.DataFrame())
    bill_df = bundle.get("bill_df", pd.DataFrame())
    if not raw_df.empty and not bill_df.empty:
        c_rb = find_matching_col(list(raw_df.columns), ["bill_no", "BILL NO", "BILL NO."])
        c_doc = find_matching_col(list(bill_df.columns), ["doc_no", "DOC NO.", "DOC NO", "DOCUMENT NUM", "BILL NO"])
        if c_rb and c_doc:
            from engine import norm_key
            raw_bills = {norm_key(v) for v in raw_df[c_rb].tolist() if v is not None}
            raw_bills.discard("")
            if raw_bills:
                cache_k: Dict[Any, str] = {}
                mask = []
                for dv in bill_df[c_doc].tolist():
                    if dv is None:
                        mask.append(False)
                        continue
                    k = cache_k.get(dv)
                    if k is None:
                        k = norm_key(dv)
                        cache_k[dv] = k
                    mask.append(k in raw_bills)
                bundle["bill_df"] = bill_df.loc[mask].reset_index(drop=True)
    return bundle


@st.cache_data(ttl=300, show_spinner=False)
def load_master_tables() -> Dict[str, Any]:
    """Cache tiny master tables for 5 min (all edits/CRUD/Refresh clear immediately)."""
    from concurrent.futures import ThreadPoolExecutor

    db.get_client()
    with ThreadPoolExecutor(max_workers=4) as pool:
        f_cfg = pool.submit(db.fetch_config)
        f_fc = pool.submit(db.fetch_floor_config)
        f_fm = pool.submit(db.fetch_floor_master)
        f_bw = pool.submit(db.fetch_binner_workforce)
        return {
            "config_rows": f_cfg.result(),
            "floor_config": f_fc.result(),
            "floor_master": f_fm.result(),
            "binner_workforce": f_bw.result(),
        }


@st.cache_data(ttl=1800, show_spinner=False)
def get_stock_index(stock_df: pd.DataFrame) -> Dict[str, str]:
    """Cache stock part_key -> bin_location lookup separately from policy/date filters."""
    return build_stock_index(stock_df)


@st.cache_data(ttl=60, show_spinner=False)
def get_live_counts() -> Dict[str, int]:
    return db.get_all_counts()


@st.cache_data(ttl=1800, show_spinner=False)
def run_calculation(
    raw_df: pd.DataFrame,
    bill_df: pd.DataFrame,
    transfer_df: pd.DataFrame,
    stock_df: pd.DataFrame,
    config_rows: List[Dict[str, Any]],
    floor_config: List[Dict[str, Any]],
    floor_master: List[Dict[str, Any]],
    binner_workforce: List[Dict[str, Any]],
    from_date: str,
    to_date: str,
) -> Dict[str, Any]:
    cfg = parse_config(config_rows)
    parsed_rows, dq = parse_raw(raw_df, cfg, from_date=from_date or None, to_date=to_date or None)
    stock_idx = get_stock_index(stock_df)
    floor_res = compute_floor_lookup(
        parsed_rows=parsed_rows,
        bill_input=bill_df,
        transfer_input=transfer_df,
        stock_input=stock_df,
        cfg=cfg,
        floor_config_rows=floor_config,
        floor_master_rows=floor_master,
        binner_rows=binner_workforce,
        stock_index=stock_idx,
    )
    results = compute_all(parsed_rows, floor_res, cfg)
    results["dq"] = dq
    results["cfg"] = cfg
    return results


@st.cache_data(ttl=1800, show_spinner=False)
def get_unmapped_analysis(
    raw_df: pd.DataFrame,
    bill_df: pd.DataFrame,
    transfer_df: pd.DataFrame,
    stock_df: pd.DataFrame,
    config_rows: List[Dict[str, Any]],
    floor_config: List[Dict[str, Any]],
    floor_master: List[Dict[str, Any]],
    from_date: str,
    to_date: str,
) -> Dict[str, Any]:
    cfg = parse_config(config_rows)
    parsed_rows, _dq = parse_raw(raw_df, cfg, from_date=from_date or None, to_date=to_date or None)
    stock_idx = get_stock_index(stock_df)
    return analyze_unmapped_items(
        parsed_rows=parsed_rows,
        bill_input=bill_df,
        transfer_input=transfer_df,
        stock_input=stock_df,
        cfg=cfg,
        floor_config_rows=floor_config,
        floor_master_rows=floor_master,
        stock_index=stock_idx,
    )


def clear_app_cache() -> None:
    load_all_tables.clear()
    load_master_tables.clear()
    get_stock_index.clear()
    get_live_counts.clear()
    run_calculation.clear()
    get_unmapped_analysis.clear()


def clear_master_cache() -> None:
    """Fast invalidation when only master/config tables change (keeps raw/bill/stock cached!)."""
    load_master_tables.clear()
    run_calculation.clear()
    get_unmapped_analysis.clear()


def _status_badge_text(status: Any) -> str:
    s = str(status or "").strip()
    sl = s.lower()
    if sl == "eligible":
        return f"✅ {s}"
    if "no floor" in sl:
        return f"— {s}"
    if "below" in sl or "gate" in sl or "<" in sl or "not eligible" in sl or "low" in sl:
        return f"❌ {s}"
    return f"⚠️ {s}" if s else ""


# ---------------------------------------------------------------------------
# Filter & Helper Utilities
# ---------------------------------------------------------------------------

def _pill_html(status: str) -> str:
    s = str(status or "").strip()
    sl = s.lower()
    if sl == "eligible":
        cls = "ia-pill-green"
    elif "no floor" in sl:
        cls = "ia-pill-gray"
    elif "below" in sl or "gate" in sl or "<" in sl or "not eligible" in sl or "low" in sl:
        cls = "ia-pill-red"
    else:
        cls = "ia-pill-amber"
    return f'<span class="ia-pill {cls}">{html.escape(s)}</span>'


def _matches_floor(row_floor: str, selected_floor: str) -> bool:
    if selected_floor == "All":
        return True
    if not row_floor:
        return False
    floors = {f.strip().lower() for f in str(row_floor).split(",") if f.strip()}
    return selected_floor.strip().lower() in floors


def _matches_status(row_eligible: bool, selected_status: str) -> bool:
    if selected_status == "All":
        return True
    if selected_status == "Eligible":
        return bool(row_eligible)
    if selected_status == "Not eligible":
        return not bool(row_eligible)
    return True


def _apply_filters(
    results: Dict[str, Any],
    month_filter: str,
    role_filter: str,
    floor_filter: str,
    status_filter: str,
    search_query: str,
) -> Dict[str, Any]:
    q = search_query.strip().lower()

    def _row_ok(r: Dict[str, Any], check_role: bool = True, check_name: bool = True, check_status: bool = True) -> bool:
        if month_filter != "All" and r.get("month") != month_filter:
            return False
        if check_role and role_filter != "All" and r.get("role") != role_filter:
            return False
        if not _matches_floor(r.get("floor", ""), floor_filter):
            return False
        if check_status and not _matches_status(bool(r.get("eligible")), status_filter):
            return False
        if check_name and q and q not in str(r.get("name", "")).lower():
            return False
        return True

    f_daily = [r for r in results["daily_rows"] if _row_ok(r)]
    f_monthly = [r for r in results["monthly_rows"] if _row_ok(r)]
    f_near_miss = [
        r for r in results["near_miss"]
        if (month_filter == "All" or r.get("month") == month_filter)
        and (role_filter in ("All", "Picker"))
        and _matches_floor(r.get("floor", ""), floor_filter)
        and (not q or q in str(r.get("name", "")).lower())
    ]

    f_day_floor = [
        r for r in results["day_floor_status"]
        if (month_filter == "All" or r.get("month") == month_filter)
        and _matches_floor(r.get("floor", ""), floor_filter)
        and (
            status_filter == "All"
            or (status_filter == "Eligible" and r.get("floor_ok"))
            or (status_filter == "Not eligible" and not r.get("floor_ok"))
        )
    ]

    f_binner_split_rows = [
        r for r in results["binner_split_rows"]
        if (month_filter == "All" or r.get("month") == month_filter)
        and _matches_floor(r.get("floor", ""), floor_filter)
        and (not q or q in str(r.get("binner_name", "")).lower())
        and (
            status_filter == "All"
            or (status_filter == "Eligible" and r.get("status") == "Eligible")
            or (status_filter == "Not eligible" and r.get("status") != "Eligible")
        )
    ]

    # Re-aggregate binner split summary for active filters
    bs_acc: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for r in f_binner_split_rows:
        k = (r["floor"], r["binner_name"], r["month"])
        acc = bs_acc.get(k)
        if acc is None:
            acc = {
                "floor": r["floor"],
                "binner_name": r["binner_name"],
                "month": r["month"],
                "days": 0,
                "elig_days": 0,
                "floor_billed": 0,
                "total_share_inr": 0,
                "status": "Not eligible",
            }
            bs_acc[k] = acc
        acc["days"] += 1
        if r["status"] == "Eligible":
            acc["elig_days"] += 1
        acc["floor_billed"] += r["floor_billed"]
        acc["total_share_inr"] += r["share_inr"]
        if acc["total_share_inr"] > 0:
            acc["status"] = "Eligible"
    f_binner_split_summary = sorted(
        bs_acc.values(),
        key=lambda x: (-x["total_share_inr"], x["floor"], x["binner_name"]),
    )

    # Re-aggregate floor pool summary for active month/floor filter
    base_floor_meta = {r["floor"]: r for r in results["floor_pool_summary"]}
    fp_acc: Dict[str, Dict[str, Any]] = {}
    for r in f_day_floor:
        fl = r["floor"]
        meta = base_floor_meta.get(fl, {})
        acc = fp_acc.get(fl)
        if acc is None:
            acc = {
                "floor": fl,
                "rate": meta.get("rate", r.get("rate", 0.0)),
                "min_qty": meta.get("min_qty", r.get("min_qty", 0)),
                "share_pct": meta.get("share_pct", 0.0),
                "binners_count": meta.get("binners_count", r.get("binners_count", 0)),
                "binners": meta.get("binners", ""),
                "working_days": 0,
                "elig_days": 0,
                "pick_qty": 0,
                "billed_qty": 0,
                "pool_inr": 0,
            }
            fp_acc[fl] = acc
        acc["working_days"] += 1
        if r.get("floor_ok"):
            acc["elig_days"] += 1
        acc["pick_qty"] += r.get("floor_pick", 0)
        acc["billed_qty"] += r.get("floor_billed", 0)
        acc["pool_inr"] += r.get("floor_pool", 0)
    f_floor_pool_summary = list(fp_acc.values())

    # Daily totals (filtered by month; incentive lines respond to role/floor/status/search)
    role_by_day: Dict[str, Dict[str, int]] = {}
    for dr in f_daily:
        d = dr["date"]
        if d not in role_by_day:
            role_by_day[d] = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
        role_by_day[d][dr["role"]] += dr["incentive"]

    f_daily_totals: List[Dict[str, Any]] = []
    for dt in results["daily_totals"]:
        if month_filter != "All" and dt["month"] != month_filter:
            continue
        rd = role_by_day.get(dt["date"], {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0})
        f_daily_totals.append(
            {
                "date": dt["date"],
                "month": dt["month"],
                "wms_pick": dt["wms_pick"],
                "wms_billed": dt["wms_billed"],
                "ff_ratio": dt["ff_ratio"],
                "picker_inr": rd["Picker"],
                "checker_inr": rd["Checker"],
                "helper_inr": rd["Helper"],
                "binner_inr": rd["Binner"],
                "total_inr": rd["Picker"] + rd["Checker"] + rd["Helper"] + rd["Binner"],
            }
        )

    # Filtered KPIs (from monthly rows so MONTHLY_GATE stays respected)
    pools = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
    names: Dict[str, set[str]] = {"Picker": set(), "Checker": set(), "Helper": set(), "Binner": set()}
    for mr in f_monthly:
        pools[mr["role"]] += mr["incentive"]
        names[mr["role"]].add(mr["name"])

    wms_pick = sum(dt["wms_pick"] for dt in f_daily_totals)
    wms_billed = sum(dt["wms_billed"] for dt in f_daily_totals)
    f_kpis = {
        "total_pool": sum(pools.values()),
        "picker_pool": pools["Picker"],
        "checker_pool": pools["Checker"],
        "helper_pool": pools["Helper"],
        "binner_pool": pools["Binner"],
        "wms_pick": wms_pick,
        "wms_billed": wms_billed,
        "ff_ratio": (wms_billed / wms_pick) if wms_pick > 0 else 0.0,
        "working_days": len(f_daily_totals),
        "role_counts": {k: len(v) for k, v in names.items()},
    }

    return {
        "daily_rows": f_daily,
        "monthly_rows": f_monthly,
        "near_miss": f_near_miss,
        "daily_totals": f_daily_totals,
        "day_floor_status": f_day_floor,
        "floor_pool_summary": f_floor_pool_summary,
        "binner_split_rows": f_binner_split_rows,
        "binner_split_summary": f_binner_split_summary,
        "kpis": f_kpis,
    }


def _period_label(from_d: str, to_d: str, month_f: str) -> str:
    if month_f != "All":
        return f"Month {month_f}"
    if from_d and to_d:
        return f"{from_d} to {to_d}"
    if from_d:
        return f"From {from_d}"
    if to_d:
        return f"Up to {to_d}"
    return "All Dates"


# ---------------------------------------------------------------------------
# Policy Configuration Modal / Dialog
# ---------------------------------------------------------------------------

def _render_policy_form(cfg: Dict[str, Any]) -> None:
    st.caption("Changes are saved directly to Supabase `config` and trigger an instant recalculation.")
    with st.form("policy_config_form"):
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**Picker Policy**")
            picker_min_qty = st.number_input("Picker Min Qty / Day", min_value=0, value=int(cfg["PICKER_MIN_QTY"]), step=10)
            picker_min_ratio = st.number_input("Picker Min Fill Rate (0–1)", min_value=0.0, max_value=1.0, value=float(cfg["PICKER_MIN_RATIO"]), step=0.01, format="%.2f")
            picker_rate = st.number_input("Picker Rate (₹ / unit)", min_value=0.0, value=float(cfg["PICKER_RATE"]), step=0.01, format="%.2f")
            monthly_gate = st.checkbox("Enable Picker Monthly Gate", value=bool(cfg["MONTHLY_GATE"]))
            picker_monthly_min = st.number_input("Picker Monthly Min Qty", min_value=0, value=int(cfg["PICKER_MONTHLY_MIN"]), step=100)

        with c2:
            st.markdown("**Checker & Helper Pool**")
            ch_min_qty = st.number_input("Checker/Helper Min Qty / Day", min_value=0, value=int(cfg["CHECKER_HELPER_MIN_QTY"]), step=10)
            pool_rate = st.number_input("Combined Pool Rate (₹ / unit)", min_value=0.0, value=float(cfg["POOL_RATE"]), step=0.01, format="%.2f")
            checker_share = st.number_input("Checker Share (0–1)", min_value=0.0, max_value=1.0, value=float(cfg["CHECKER_SHARE"]), step=0.05, format="%.2f")
            helper_share = st.number_input("Helper Share (0–1)", min_value=0.0, max_value=1.0, value=float(cfg["HELPER_SHARE"]), step=0.05, format="%.2f")
            share_sum = checker_share + helper_share
            if abs(share_sum - 1.0) > 1e-6:
                st.warning(f"Checker + Helper shares sum to {share_sum:.2f} (usually 1.00)")

        with c3:
            st.markdown("**Floor, Date & Parsing**")
            floor_rate = st.number_input("Default Floor Rate (₹ / unit)", min_value=0.0, value=float(cfg["FLOOR_RATE"]), step=0.01, format="%.2f")
            db_opts = ["Ticket Entry", "Billing"]
            cur_db = str(cfg.get("DATE_BASIS", "Ticket Entry"))
            db_idx = 1 if cur_db.lower().startswith("b") else 0
            date_basis = st.selectbox("Working Date Basis", options=db_opts, index=db_idx)
            count_cancelled = st.checkbox("Count Cancelled/Assigned in Pick", value=bool(cfg["COUNT_CANCELLED_IN_PICK"]))
            remove_dups = st.checkbox("Deduplicate Tickets (last row wins)", value=bool(cfg["REMOVE_DUPLICATE_TICKETS"]))

        exclude_names = st.text_input(
            "Exclude Placeholder Names (comma-separated)",
            value=str(cfg.get("EXCLUDE_NAMES", "—, -, N/A, NA, NONE")),
        )

        col_s1, col_s2 = st.columns([3, 1])
        with col_s2:
            submitted = st.form_submit_button("💾 Save & Recalculate", type="primary", width="stretch")

        if submitted:
            updates = {
                "PICKER_MIN_QTY": str(int(picker_min_qty)),
                "PICKER_MIN_RATIO": f"{picker_min_ratio:.4f}".rstrip("0").rstrip(".") or "0",
                "PICKER_RATE": f"{picker_rate:.4f}".rstrip("0").rstrip(".") or "0",
                "CHECKER_HELPER_MIN_QTY": str(int(ch_min_qty)),
                "POOL_RATE": f"{pool_rate:.4f}".rstrip("0").rstrip(".") or "0",
                "CHECKER_SHARE": f"{checker_share:.4f}".rstrip("0").rstrip(".") or "0",
                "HELPER_SHARE": f"{helper_share:.4f}".rstrip("0").rstrip(".") or "0",
                "FLOOR_RATE": f"{floor_rate:.4f}".rstrip("0").rstrip(".") or "0",
                "DATE_BASIS": date_basis,
                "MONTHLY_GATE": "true" if monthly_gate else "false",
                "PICKER_MONTHLY_MIN": str(int(picker_monthly_min)),
                "COUNT_CANCELLED_IN_PICK": "true" if count_cancelled else "false",
                "REMOVE_DUPLICATE_TICKETS": "true" if remove_dups else "false",
                "EXCLUDE_NAMES": exclude_names.strip(),
            }
            try:
                db.save_config(updates)
                clear_master_cache()
                st.session_state["show_policy_expander"] = False
                st.success("Policy configuration saved! Recalculating...")
                st.rerun()
            except Exception as exc:
                st.error(f"Failed to save policy configuration: {exc}")


if hasattr(st, "dialog"):
    @st.dialog("⚙️ Incentive Policy Configuration", width="large")
    def open_policy_dialog(cfg: Dict[str, Any]) -> None:
        _render_policy_form(cfg)
else:
    open_policy_dialog = None  # type: ignore


# ---------------------------------------------------------------------------
# View Renderers
# ---------------------------------------------------------------------------

def render_overview(filtered: Dict[str, Any], dq: Dict[str, Any], cfg: Dict[str, Any]) -> None:
    kpis = filtered["kpis"]
    rc = kpis["role_counts"]

    # 5 KPI Cards (Hero Total + 4 Roles)
    st.markdown(
        f"""
        <div class="ia-kpi-grid">
            <div class="ia-kpi-card ia-kpi-hero">
                <div class="ia-kpi-label">Total Incentive Pool</div>
                <div class="ia-kpi-val">{fmt_inr(kpis['total_pool'])}</div>
                <div class="ia-kpi-sub">{sum(rc.values())} active employee-role entries &bull; {cfg['DATE_BASIS']} basis</div>
            </div>
            <div class="ia-kpi-card" style="--accent: {BLUE};">
                <div class="ia-kpi-label">Pickers Pool</div>
                <div class="ia-kpi-val">{fmt_inr(kpis['picker_pool'])}</div>
                <div class="ia-kpi-sub">{rc.get('Picker', 0)} pickers &bull; ₹{cfg['PICKER_RATE']:.2f}/unit</div>
            </div>
            <div class="ia-kpi-card" style="--accent: {TEAL};">
                <div class="ia-kpi-label">Checkers Pool</div>
                <div class="ia-kpi-val">{fmt_inr(kpis['checker_pool'])}</div>
                <div class="ia-kpi-sub">{rc.get('Checker', 0)} checkers &bull; {js_round(cfg['CHECKER_SHARE']*100)}% of ₹{cfg['POOL_RATE']:.2f}</div>
            </div>
            <div class="ia-kpi-card" style="--accent: {PURPLE};">
                <div class="ia-kpi-label">Helpers Pool</div>
                <div class="ia-kpi-val">{fmt_inr(kpis['helper_pool'])}</div>
                <div class="ia-kpi-sub">{rc.get('Helper', 0)} helpers &bull; {js_round(cfg['HELPER_SHARE']*100)}% of ₹{cfg['POOL_RATE']:.2f}</div>
            </div>
            <div class="ia-kpi-card" style="--accent: {RED};">
                <div class="ia-kpi-label">Binners Pool</div>
                <div class="ia-kpi-val">{fmt_inr(kpis['binner_pool'])}</div>
                <div class="ia-kpi-sub">{rc.get('Binner', 0)} binners &bull; Floor-wise equal split</div>
            </div>
        </div>
        <div class="ia-mini-grid">
            <div class="ia-mini-card" style="border-left-color: {BLUE};">
                <span class="ia-mini-label">WMS Billed Qty</span>
                <span class="ia-mini-val">{kpis['wms_billed']:,}</span>
            </div>
            <div class="ia-mini-card" style="border-left-color: {TEAL if kpis['ff_ratio'] >= cfg['PICKER_MIN_RATIO'] else RED};">
                <span class="ia-mini-label">Warehouse Fill Rate</span>
                <span class="ia-mini-val">{kpis['ff_ratio'] * 100:.1f}%</span>
            </div>
            <div class="ia-mini-card" style="border-left-color: {NAVY};">
                <span class="ia-mini-label">Working Days</span>
                <span class="ia-mini-val">{kpis['working_days']:,}</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Compact Data Quality strip
    if dq.get("raw_rows", 0) > 0:
        missing_txt = f" | <b style='color:{RED}'>Missing Cols: {', '.join(dq['missing_cols'])}</b>" if dq.get("missing_cols") else ""
        st.markdown(
            f"""
            <div class="ia-dq-bar">
                <span class="ia-dq-item"><b>WMS Rows:</b> {dq.get('raw_rows', 0):,}</span>
                <span class="ia-dq-item"><b>Valid:</b> {dq.get('valid_rows', 0):,}</span>
                <span class="ia-dq-item"><b>Blank Skipped:</b> {dq.get('blank_skipped', 0):,}</span>
                <span class="ia-dq-item"><b>Duplicates Removed:</b> {dq.get('dup_removed', 0):,}</span>
                <span class="ia-dq-item"><b>Bad Dates:</b> {dq.get('bad_date', 0):,}</span>
                <span class="ia-dq-item"><b>Out of Range:</b> {dq.get('out_of_range', 0):,}</span>
                <span class="ia-dq-item"><b>Cancelled:</b> {dq.get('cancelled', 0):,}</span>
                <span class="ia-dq-item"><b>Assigned:</b> {dq.get('assigned', 0):,}</span>
                {missing_txt}
            </div>
            """,
            unsafe_allow_html=True,
        )

    dt_list = filtered["daily_totals"]
    dt_df = pd.DataFrame(dt_list) if dt_list else pd.DataFrame()

    # 2x2 Interactive Plotly Charts
    r1c1, r1c2 = st.columns([1.45, 1])

    with r1c1:
        with st.container(border=True):
            st.markdown('<div class="ia-card-title"><span class="ia-card-title-accent">Daily Pick vs Billed Qty</span></div>', unsafe_allow_html=True)
            if not dt_df.empty:
                fig1 = go.Figure()
                fig1.add_trace(go.Bar(x=dt_df["date"], y=dt_df["wms_pick"], name="Pick Qty", marker_color="#94a3b8"))
                fig1.add_trace(go.Bar(x=dt_df["date"], y=dt_df["wms_billed"], name="Billed Qty", marker_color=BLUE))
                fig1.update_layout(
                    barmode="group",
                    height=310,
                    margin=dict(l=12, r=12, t=32, b=36),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=12, color="#334155")),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    yaxis=dict(gridcolor="#e2e8f0", tickformat=",", automargin=True, tickfont=dict(size=11, color="#334155")),
                    xaxis=dict(type="category", tickangle=-35, automargin=True, tickfont=dict(size=11, color="#334155")),
                )
                st.plotly_chart(fig1, width="stretch", config={"displayModeBar": False})
            else:
                st.info("No daily volume data matches the active filters.")

    with r1c2:
        with st.container(border=True):
            st.markdown('<div class="ia-card-title"><span class="ia-card-title-accent">Payout Allocation by Role</span></div>', unsafe_allow_html=True)
            alloc_labels = ["Picker", "Checker", "Helper", "Binner"]
            alloc_vals = [kpis["picker_pool"], kpis["checker_pool"], kpis["helper_pool"], kpis["binner_pool"]]
            if sum(alloc_vals) > 0:
                fig2 = go.Figure(
                    data=[
                        go.Pie(
                            labels=alloc_labels,
                            values=alloc_vals,
                            hole=0.58,
                            marker=dict(colors=[BLUE, TEAL, PURPLE, RED]),
                            textinfo="label+percent",
                            textfont=dict(size=12),
                            hovertemplate="<b>%{label}</b><br>₹%{value:,.0f} (%{percent})<extra></extra>",
                        )
                    ]
                )
                fig2.update_layout(
                    height=310,
                    margin=dict(l=10, r=10, t=18, b=32),
                    showlegend=True,
                    legend=dict(orientation="h", y=-0.08, x=0.5, xanchor="center", font=dict(size=12, color="#334155")),
                    annotations=[
                        dict(
                            text=f"<b>{fmt_inr(kpis['total_pool'])}</b>",
                            x=0.5, y=0.5, font_size=15, font_color=NAVY, showarrow=False,
                        )
                    ],
                    paper_bgcolor="rgba(0,0,0,0)",
                )
                st.plotly_chart(fig2, width="stretch", config={"displayModeBar": False})
            else:
                st.info("No incentive payouts calculated for the current selection.")

    r2c1, r2c2 = st.columns([1.45, 1])

    with r2c1:
        with st.container(border=True):
            st.markdown('<div class="ia-card-title"><span class="ia-card-title-accent">Daily Stacked Incentive Payout (₹)</span></div>', unsafe_allow_html=True)
            if not dt_df.empty and dt_df["total_inr"].sum() > 0:
                fig3 = go.Figure()
                for col, label, color in [
                    ("picker_inr", "Picker", BLUE),
                    ("checker_inr", "Checker", TEAL),
                    ("helper_inr", "Helper", PURPLE),
                    ("binner_inr", "Binner", RED),
                ]:
                    fig3.add_trace(
                        go.Bar(
                            x=dt_df["date"],
                            y=dt_df[col],
                            name=label,
                            marker_color=color,
                            hovertemplate=f"<b>{label}</b><br>%{{x}}: ₹%{{y:,.0f}}<extra></extra>",
                        )
                    )
                fig3.update_layout(
                    barmode="stack",
                    height=310,
                    margin=dict(l=12, r=12, t=32, b=36),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=12, color="#334155")),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    yaxis=dict(gridcolor="#e2e8f0", tickprefix="₹", tickformat=",", automargin=True, tickfont=dict(size=11, color="#334155")),
                    xaxis=dict(type="category", tickangle=-35, automargin=True, tickfont=dict(size=11, color="#334155")),
                )
                st.plotly_chart(fig3, width="stretch", config={"displayModeBar": False})
            else:
                st.info("No daily payout data to chart.")

    with r2c2:
        with st.container(border=True):
            st.markdown('<div class="ia-card-title"><span class="ia-card-title-accent">Top 8 Earners (₹)</span></div>', unsafe_allow_html=True)
            m_rows = filtered["monthly_rows"]
            if m_rows:
                agg: Dict[Tuple[str, str], int] = {}
                for r in m_rows:
                    if r["incentive"] > 0:
                        key = (r["name"], r["role"])
                        agg[key] = agg.get(key, 0) + r["incentive"]
                top8 = sorted(agg.items(), key=lambda x: -x[1])[:8]
                if top8:
                    t_df = pd.DataFrame(
                        [
                            {"Label": f"{k[0]} ({k[1][0]})", "Role": k[1], "Incentive": v}
                            for k, v in reversed(top8)
                        ]
                    )
                    fig4 = px.bar(
                        t_df,
                        x="Incentive",
                        y="Label",
                        color="Role",
                        orientation="h",
                        color_discrete_map=ROLE_COLORS,
                        text="Incentive",
                    )
                    fig4.update_traces(
                        texttemplate="₹%{text:,.0f}",
                        textposition="outside",
                        cliponaxis=False,
                        textfont=dict(size=11, color="#0f172a"),
                        hovertemplate="<b>%{y}</b><br>₹%{x:,.0f}<extra></extra>",
                    )
                    fig4.update_layout(
                        height=310,
                        margin=dict(l=8, r=58, t=12, b=28),
                        paper_bgcolor="rgba(0,0,0,0)",
                        plot_bgcolor="rgba(0,0,0,0)",
                        xaxis=dict(gridcolor="#e2e8f0", tickprefix="₹", tickformat=",", title="", automargin=True, tickfont=dict(size=11, color="#334155")),
                        yaxis=dict(title="", automargin=True, tickfont=dict(size=11, color="#0f172a")),
                        showlegend=False,
                    )
                    st.plotly_chart(fig4, width="stretch", config={"displayModeBar": False})
                else:
                    st.info("No eligible earners yet.")
            else:
                st.info("No employee records match the current filters.")

    # Near-Miss Coaching Table
    with st.container(border=True):
        st.markdown(
            '<div class="ia-card-title"><span class="ia-card-title-accent">Near-Miss Coaching List — Top 40 Pickers (≥ 80% of Daily Min Qty)</span></div>',
            unsafe_allow_html=True,
        )
        nm = filtered["near_miss"]
        if nm:
            nm_df = pd.DataFrame(nm)[
                ["date", "name", "floor", "pick", "billed", "ratio", "reason", "gap_qty", "gap_ff_pct", "potential_inr"]
            ].copy()
            nm_df["ratio"] = nm_df["ratio"] * 100.0
            nm_df["reason"] = nm_df["reason"].map(_status_badge_text)
            nm_df.columns = [
                "Date", "Picker Name", "Floor", "Pick Qty", "Billed Qty",
                "Fill Rate %", "Reason", "Qty Gap", "FF% Gap", "Potential (₹)",
            ]
            st.dataframe(
                nm_df,
                width="stretch",
                hide_index=True,
                column_config={
                    "Pick Qty": st.column_config.NumberColumn(format="%d"),
                    "Billed Qty": st.column_config.NumberColumn(format="%d"),
                    "Fill Rate %": st.column_config.NumberColumn(format="%.1f%%"),
                    "Qty Gap": st.column_config.NumberColumn(format="%d"),
                    "FF% Gap": st.column_config.NumberColumn(format="%.1f%%"),
                    "Potential (₹)": st.column_config.NumberColumn(format="₹%d"),
                },
            )
        else:
            st.info("No near-miss picker rows found for the active filters.")


def render_executive_summary(filtered: Dict[str, Any]) -> None:
    st.markdown("### Executive Summary — Role-Wise Payout Breakdown")
    monthly = filtered["monthly_rows"]
    role_order = [
        ("Picker", "Pickers", BLUE),
        ("Checker", "Checkers", TEAL),
        ("Helper", "Helpers", PURPLE),
        ("Binner", "Binners", RED),
    ]

    for row_pair in (role_order[:2], role_order[2:]):
        cols = st.columns(2)
        for col, (role, label, color) in zip(cols, row_pair):
            r_rows = [r for r in monthly if r["role"] == role]
            total_amt = sum(r["incentive"] for r in r_rows)
            elig_cnt = sum(1 for r in r_rows if r["eligible"])
            with col:
                body_html = ""
                if r_rows:
                    for r in r_rows:
                        body_html += (
                            f"<tr>"
                            f"<td>{html.escape(str(r['name']))}</td>"
                            f"<td>{html.escape(str(r['month']))}</td>"
                            f"<td class='num'>{fmt_inr(r['incentive'])}</td>"
                            f"<td>{_pill_html(r['status'])}</td>"
                            f"</tr>"
                        )
                else:
                    body_html = "<tr><td colspan='4' style='text-align:center;color:#64748b;padding:1rem;'>No records match active filters</td></tr>"

                st.markdown(
                    f"""
                    <div class="ia-role-hdr" style="background: {color};">
                        <span>{label} ({len(r_rows)} rows &bull; {elig_cnt} eligible)</span>
                        <span class="ia-role-hdr-amt">{fmt_inr(total_amt)}</span>
                    </div>
                    <div class="ia-exec-tbl-wrap">
                        <table class="ia-table">
                            <thead>
                                <tr>
                                    <th>Employee Name</th>
                                    <th>Month</th>
                                    <th class="num">Incentive (₹)</th>
                                    <th>Status</th>
                                </tr>
                            </thead>
                            <tbody>{body_html}</tbody>
                            <tfoot>
                                <tr>
                                    <td colspan="2">Total {label}</td>
                                    <td class="num">{fmt_inr(total_amt)}</td>
                                    <td></td>
                                </tr>
                            </tfoot>
                        </table>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )


def _style_status_cell(val: Any) -> str:
    s = str(val or "").lower()
    if "eligible" in s and "not eligible" not in s:
        return "background-color: #dcfce7; color: #166534; font-weight: 700;"
    if "no floor" in s:
        return "background-color: #f1f5f9; color: #475569; font-weight: 600;"
    if "below" in s or "gate" in s or "<" in s or "not eligible" in s or "low" in s:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    return ""


def _style_role_df(view_df: pd.DataFrame, status_col: str, accent_hex: str) -> Any:
    """Apply subtle Executive Summary matching colors to Workforce dataframes."""
    styler = view_df.style
    if status_col in view_df.columns:
        styler = styler.map(_style_status_cell, subset=[status_col])
    if "Incentive (₹)" in view_df.columns:
        styler = styler.map(
            lambda v: f"color: {accent_hex}; font-weight: 700;" if clean_num(v) > 0 else "color: #64748b;",
            subset=["Incentive (₹)"],
        )
    return styler


def render_role_view(
    role: str,
    title: str,
    filtered: Dict[str, Any],
    period_label: str,
) -> None:
    color = ROLE_COLORS.get(role, NAVY)
    soft_bg_map = {
        "Picker": "#eff6ff",
        "Checker": "#f0fdfa",
        "Helper": "#f5f3ff",
        "Binner": "#fef2f2",
    }
    soft_bg = soft_bg_map.get(role, "#e8effa")

    monthly_rows = [r for r in filtered["monthly_rows"] if r["role"] == role]
    daily_rows = [r for r in filtered["daily_rows"] if r["role"] == role]

    col_h1, col_h2, col_h3 = st.columns([2.2, 1.75, 1.1], vertical_alignment="center")
    with col_h1:
        st.markdown(
            f"<h3 style='margin:0;color:{NAVY};'><span style='color:{color};'>●</span> {title} Performance</h3>",
            unsafe_allow_html=True,
        )
    with col_h2:
        granularity = st.radio(
            "View Granularity",
            options=["Monthly Summary", "Daily Breakdown"],
            horizontal=True,
            label_visibility="collapsed",
            key=f"gran_{role}",
        )

    with col_h3:
        if granularity == "Monthly Summary":
            fname = f"{title}_{period_label.replace(' ', '_')}.xlsx"
            dl_fn = lambda: build_single_sheet_excel(
                sheet_name=title,
                title=f"{title.upper()} — MONTHLY INCENTIVE PAYOUT",
                period_label=period_label,
                col_specs=ROLE_MONTHLY_COLS,
                rows=monthly_rows,
            )
        else:
            daily_specs = [
                ("Date", "date", "center", 12),
                ("Employee Name", "name", "text", 24),
                ("Floor", "floor", "text", 16),
                ("Tickets", "orders", "int", 10),
                ("Pick Qty", "pick", "int", 12),
                ("Billed Qty", "billed", "int", 12),
                ("Fill Rate %", "ratio", "pct", 11),
                ("Rate (₹)", "rate", "rate", 10),
                ("Gross (₹)", "gross", "inr", 13),
                ("Incentive (₹)", "incentive", "inr", 14),
                ("Status / Reason", "reason", "status", 18),
            ]
            fname = f"{title}_Daily_{period_label.replace(' ', '_')}.xlsx"
            dl_fn = lambda: build_single_sheet_excel(
                sheet_name=f"{title} Daily",
                title=f"{title.upper()} — DAILY BREAKDOWN",
                period_label=period_label,
                col_specs=daily_specs,
                rows=daily_rows,
            )

        st.download_button(
            "⬇️ Export Excel",
            data=dl_fn,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            on_click="ignore",
        )

    rows = monthly_rows if granularity == "Monthly Summary" else daily_rows
    if not rows:
        st.info(f"No {title.lower()} records match the current filters.")
        return

    tot_pick = sum(r["pick"] for r in rows)
    tot_billed = sum(r["billed"] for r in rows)
    tot_gross = sum(r["gross"] for r in rows)
    tot_inc = sum(r["incentive"] for r in rows)
    elig_cnt = sum(1 for r in rows if r.get("eligible"))
    ff = (tot_billed / tot_pick * 100.0) if tot_pick > 0 else 0.0

    # Matching Executive Summary Colored Role Header Bar
    st.markdown(
        f"""
        <div class="ia-role-hdr" style="background:{color}; border-bottom: 3px solid {RED if role != 'Binner' else NAVY}; margin-top: 0.15rem;">
            <span>{title} &bull; {granularity} <span style="font-weight:500;opacity:0.9;font-size:0.82rem;">({len(rows):,} records &bull; {elig_cnt:,} eligible)</span></span>
            <span class="ia-role-hdr-amt">{fmt_inr(tot_inc)}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    df = pd.DataFrame(rows)
    if granularity == "Monthly Summary":
        view_df = df[
            ["name", "month", "floor", "orders", "days", "elig_days", "pick", "billed", "ratio", "rate", "gross", "incentive", "status"]
        ].copy()
        view_df["ratio"] = view_df["ratio"] * 100.0
        view_df["status"] = view_df["status"].map(_status_badge_text)
        view_df.columns = [
            "Employee Name", "Month", "Floor", "Tickets", "Days", "Elig Days",
            "Pick Qty", "Billed Qty", "Fill Rate %", "Rate (₹)", "Gross (₹)", "Incentive (₹)", "Status",
        ]
        st.dataframe(
            _style_role_df(view_df, "Status", color),
            width="stretch",
            hide_index=True,
            height=460,
            column_config={
                "Tickets": st.column_config.NumberColumn(format="%d"),
                "Days": st.column_config.NumberColumn(format="%d"),
                "Elig Days": st.column_config.NumberColumn(format="%d"),
                "Pick Qty": st.column_config.NumberColumn(format="%d"),
                "Billed Qty": st.column_config.NumberColumn(format="%d"),
                "Fill Rate %": st.column_config.NumberColumn(format="%.1f%%"),
                "Rate (₹)": st.column_config.NumberColumn(format="₹%.2f"),
                "Gross (₹)": st.column_config.NumberColumn(format="₹%d"),
                "Incentive (₹)": st.column_config.NumberColumn(format="₹%d"),
            },
        )
    else:
        view_df = df[
            ["date", "name", "floor", "orders", "pick", "billed", "ratio", "rate", "gross", "incentive", "reason"]
        ].copy()
        view_df["ratio"] = view_df["ratio"] * 100.0
        view_df["reason"] = view_df["reason"].map(_status_badge_text)
        view_df.columns = [
            "Date", "Employee Name", "Floor", "Tickets", "Pick Qty", "Billed Qty",
            "Fill Rate %", "Rate (₹)", "Gross (₹)", "Incentive (₹)", "Status / Reason",
        ]
        st.dataframe(
            _style_role_df(view_df, "Status / Reason", color),
            width="stretch",
            hide_index=True,
            height=460,
            column_config={
                "Tickets": st.column_config.NumberColumn(format="%d"),
                "Pick Qty": st.column_config.NumberColumn(format="%d"),
                "Billed Qty": st.column_config.NumberColumn(format="%d"),
                "Fill Rate %": st.column_config.NumberColumn(format="%.1f%%"),
                "Rate (₹)": st.column_config.NumberColumn(format="₹%.2f"),
                "Gross (₹)": st.column_config.NumberColumn(format="₹%d"),
                "Incentive (₹)": st.column_config.NumberColumn(format="₹%d"),
            },
        )

    st.markdown(
        f"""
        <div class="ia-total-strip" style="background:{soft_bg}; border-color:{color}33; border-top:3px solid {color}; color:{NAVY};">
            <span>Rows: {len(rows):,}</span>
            <span>Pick Qty: {tot_pick:,}</span>
            <span>Billed Qty: {tot_billed:,}</span>
            <span>Fill Rate: {ff:.1f}%</span>
            <span>Gross Pool: {fmt_inr(tot_gross)}</span>
            <span style="color:{color};">Final Incentive: {fmt_inr(tot_inc)}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_floor_payout(filtered: Dict[str, Any], lookup_stats: Dict[str, Any], period_label: str) -> None:
    st.markdown("### 🏢 Floor-Wise Payout & Reconciliation")

    # Lookup diagnostics strip
    other_txt = ""
    if lookup_stats.get("other_floor_qty"):
        items = ", ".join(f"{k}: {v:,}" for k, v in lookup_stats["other_floor_qty"].items())
        other_txt = f" | <b style='color:#92400e;'>Unconfigured Prefixes: {html.escape(items)}</b>"
    unmapped_txt = ""
    if lookup_stats.get("unmapped_qty", 0) > 0:
        unmapped_txt = f" | <b style='color:{RED};'>Unmapped Qty: {lookup_stats['unmapped_qty']:,} ({lookup_stats['unmapped_parts_count']} parts)</b>"

    st.markdown(
        f"""
        <div class="ia-dq-bar">
            <span class="ia-dq-item"><b>WMS Bills:</b> {lookup_stats.get('total_wms_bills', 0):,}</span>
            <span class="ia-dq-item"><b>Matched Bills:</b> {lookup_stats.get('matched_bills', 0):,}</span>
            <span class="ia-dq-item"><b>Unmatched Bills:</b> {lookup_stats.get('unmatched_bills', 0):,}</span>
            <span class="ia-dq-item"><b>Stock Keys:</b> {lookup_stats.get('stock_keys_loaded', 0):,}</span>
            <span class="ia-dq-item"><b>Bill Detail Rows:</b> {lookup_stats.get('source_bill_rows_matched', 0):,}</span>
            <span class="ia-dq-item"><b>Transfer Rows:</b> {lookup_stats.get('source_transfer_rows_matched', 0):,}</span>
            {unmapped_txt}{other_txt}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # (a) Day-Wise & Floor-Wise Pool Status — Navy Banner
    df_status = filtered["day_floor_status"]
    tot_pool_a = sum(r["floor_pool"] for r in df_status)
    tot_fb = sum(r["floor_billed"] for r in df_status)
    elig_days_a = sum(1 for r in df_status if r.get("floor_ok"))
    c1, c2 = st.columns([4.6, 1.05], vertical_alignment="center")
    with c1:
        st.markdown(
            f'<div class="ia-admin-hdr ia-admin-hdr-navy">'
            f'<span>(a) Day-Wise &amp; Floor-Wise Pool Status <span style="font-weight:500;opacity:0.86;font-size:0.8rem;">({len(df_status):,} rows &bull; {elig_days_a:,} qualified)</span></span>'
            f'<span style="font-weight:800;font-size:1.05rem;">{fmt_inr(tot_pool_a)}</span></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.download_button(
            "⬇️ Excel",
            data=lambda: build_single_sheet_excel(
                "Day & Floor Status",
                "DAY-WISE & FLOOR-WISE POOL STATUS",
                period_label,
                DAY_FLOOR_COLS,
                filtered["day_floor_status"],
                skip_subtotal_keys=("rate", "min_qty", "binners_count", "wms_pick", "wms_billed"),
            ),
            file_name=f"Day_Floor_Status_{period_label.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            on_click="ignore",
            key="dl_day_floor",
        )
    if df_status:
        t1 = pd.DataFrame(df_status)[
            ["date", "floor", "wms_pick", "wms_billed", "wms_ff_ratio", "floor_pick", "floor_billed", "rate", "min_qty", "floor_pool", "binners_count", "per_binner_inr", "status"]
        ].copy()
        t1["wms_ff_ratio"] = t1["wms_ff_ratio"] * 100.0
        t1["status"] = t1["status"].map(_status_badge_text)
        t1.columns = [
            "Date", "Floor", "WMS Pick", "WMS Billed", "WMS FF%",
            "Floor Pick", "Floor Billed", "Rate (₹)", "Min Qty",
            "Pool (₹)", "Binners", "Per Binner (₹)", "Status",
        ]
        t1_styler = (
            t1.style
            .map(_style_status_cell, subset=["Status"])
            .map(lambda v: f"color: {NAVY}; font-weight: 700;" if clean_num(v) > 0 else "color: #94a3b8;", subset=["Pool (₹)", "Per Binner (₹)"])
            .map(lambda v: f"color: {TEAL}; font-weight: 700;" if clean_num(v) >= 85 else f"color: {RED}; font-weight: 700;", subset=["WMS FF%"])
        )
        st.dataframe(
            t1_styler,
            width="stretch",
            hide_index=True,
            height=340,
            column_config={
                "WMS Pick": st.column_config.NumberColumn(format="%d"),
                "WMS Billed": st.column_config.NumberColumn(format="%d"),
                "WMS FF%": st.column_config.NumberColumn(format="%.1f%%"),
                "Floor Pick": st.column_config.NumberColumn(format="%d"),
                "Floor Billed": st.column_config.NumberColumn(format="%d"),
                "Rate (₹)": st.column_config.NumberColumn(format="₹%.2f"),
                "Min Qty": st.column_config.NumberColumn(format="%d"),
                "Pool (₹)": st.column_config.NumberColumn(format="₹%d"),
                "Binners": st.column_config.NumberColumn(format="%d"),
                "Per Binner (₹)": st.column_config.NumberColumn(format="₹%d"),
            },
        )
        st.markdown(
            f'<div class="ia-total-strip" style="background:#eff6ff; border-color:#bfdbfe; border-top:3px solid {NAVY};"><span>Rows: {len(df_status):,}</span><span>Qualified: {elig_days_a:,}</span><span>Floor Billed Total: {tot_fb:,}</span><span style="color:{NAVY};">Total Floor Pool: {fmt_inr(tot_pool_a)}</span></div>',
            unsafe_allow_html=True,
        )
    else:
        st.info("No day-wise floor data available.")

    # (b) Floor-Wise Pool Summary — Royal Blue Banner
    fp_sum = filtered["floor_pool_summary"]
    tot_pool_b = sum(r["pool_inr"] for r in fp_sum)
    tot_fb_b = sum(r["billed_qty"] for r in fp_sum)
    c1, c2 = st.columns([4.6, 1.05], vertical_alignment="center")
    with c1:
        st.markdown(
            f'<div class="ia-admin-hdr ia-admin-hdr-blue">'
            f'<span>(b) Floor-Wise Pool Summary <span style="font-weight:500;opacity:0.86;font-size:0.8rem;">({len(fp_sum)} floors)</span></span>'
            f'<span style="font-weight:800;font-size:1.05rem;">{fmt_inr(tot_pool_b)}</span></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.download_button(
            "⬇️ Excel",
            data=lambda: build_single_sheet_excel(
                "Floor Pool",
                "FLOOR-WISE POOL SUMMARY",
                period_label,
                FLOOR_POOL_COLS,
                filtered["floor_pool_summary"],
                skip_subtotal_keys=("rate", "min_qty", "share_pct", "working_days", "elig_days"),
            ),
            file_name=f"Floor_Pool_{period_label.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            on_click="ignore",
            key="dl_floor_pool",
        )
    if fp_sum:
        t2 = pd.DataFrame(fp_sum)[
            ["floor", "rate", "min_qty", "share_pct", "binners_count", "binners", "working_days", "elig_days", "pick_qty", "billed_qty", "pool_inr"]
        ].copy()
        t2.columns = [
            "Floor", "Rate (₹)", "Min Qty", "Share %", "Binners",
            "Assigned Names", "Days", "Elig Days", "Pick Qty", "Billed Qty", "Total Pool (₹)",
        ]
        t2_styler = (
            t2.style
            .map(lambda v: f"color: {NAVY}; font-weight: 700;", subset=["Floor"])
            .map(lambda v: f"background-color: #eff6ff; color: {BLUE}; font-weight: 700;", subset=["Share %"])
            .map(lambda v: f"color: {BLUE}; font-weight: 800;" if clean_num(v) > 0 else "color: #94a3b8;", subset=["Total Pool (₹)"])
        )
        st.dataframe(
            t2_styler,
            width="stretch",
            hide_index=True,
            column_config={
                "Rate (₹)": st.column_config.NumberColumn(format="₹%.2f"),
                "Min Qty": st.column_config.NumberColumn(format="%d"),
                "Share %": st.column_config.NumberColumn(format="%.1f%%"),
                "Binners": st.column_config.NumberColumn(format="%d"),
                "Pick Qty": st.column_config.NumberColumn(format="%d"),
                "Billed Qty": st.column_config.NumberColumn(format="%d"),
                "Total Pool (₹)": st.column_config.NumberColumn(format="₹%d"),
            },
        )
        st.markdown(
            f'<div class="ia-total-strip" style="background:#eff6ff; border-color:#bfdbfe; border-top:3px solid {BLUE};"><span>Floors: {len(fp_sum)}</span><span>Billed Qty: {tot_fb_b:,}</span><span style="color:{BLUE};">Total Pool: {fmt_inr(tot_pool_b)}</span></div>',
            unsafe_allow_html=True,
        )
    else:
        st.info("No floor pool summary available.")

    # (c) Binner Floor-Wise Equal Split — Purple Banner
    bs_sum = filtered["binner_split_summary"]
    tot_dist = sum(r["total_share_inr"] for r in bs_sum)
    c1, c2 = st.columns([4.6, 1.05], vertical_alignment="center")
    with c1:
        st.markdown(
            f'<div class="ia-admin-hdr ia-admin-hdr-purple">'
            f'<span>(c) Binner Floor-Wise Equal Split <span style="font-weight:500;opacity:0.86;font-size:0.8rem;">({len(bs_sum)} binners)</span></span>'
            f'<span style="font-weight:800;font-size:1.05rem;">{fmt_inr(tot_dist)}</span></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.download_button(
            "⬇️ Excel",
            data=lambda: build_single_sheet_excel(
                "Binner Split",
                "BINNER FLOOR-WISE EQUAL SPLIT SUMMARY",
                period_label,
                BINNER_SPLIT_COLS,
                filtered["binner_split_summary"],
                skip_subtotal_keys=("days", "elig_days"),
            ),
            file_name=f"Binner_Split_{period_label.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            on_click="ignore",
            key="dl_binner_split",
        )
    if bs_sum:
        t3 = pd.DataFrame(bs_sum)[
            ["floor", "binner_name", "month", "days", "elig_days", "floor_billed", "total_share_inr", "status"]
        ].copy()
        t3["status"] = t3["status"].map(_status_badge_text)
        t3.columns = [
            "Floor", "Binner Name", "Month", "Days", "Elig Days",
            "Floor Billed Qty", "Equal Split Payout (₹)", "Status",
        ]
        t3_styler = (
            t3.style
            .map(_style_status_cell, subset=["Status"])
            .map(lambda v: f"color: {PURPLE}; font-weight: 800;" if clean_num(v) > 0 else "color: #94a3b8;", subset=["Equal Split Payout (₹)"])
        )
        st.dataframe(
            t3_styler,
            width="stretch",
            hide_index=True,
            column_config={
                "Days": st.column_config.NumberColumn(format="%d"),
                "Elig Days": st.column_config.NumberColumn(format="%d"),
                "Floor Billed Qty": st.column_config.NumberColumn(format="%d"),
                "Equal Split Payout (₹)": st.column_config.NumberColumn(format="₹%d"),
            },
        )
        st.markdown(
            f'<div class="ia-total-strip" style="background:#f5f3ff; border-color:#ddd6fe; border-top:3px solid {PURPLE};"><span>Binners: {len(bs_sum)}</span><span style="color:{PURPLE};">Total Distributed Payout: {fmt_inr(tot_dist)}</span></div>',
            unsafe_allow_html=True,
        )
    else:
        st.info("No binner assignments or payouts found. Assign binners in **Admin Console → Binner Workforce Assignment**.")


def render_unmapped_fixer(
    bundle: Dict[str, Any],
    from_str: str,
    to_str: str,
    period_label: str,
) -> None:
    st.markdown("### 🛠️ Unmapped Parts & Prefix Fixer")
    st.caption(
        "Fix unconfigured bin prefixes (e.g. `L`, `O`, `N`) in 1 click, or assign missing bin locations directly into Supabase `stock_data` to improve floor-wise payout accuracy."
    )

    with st.spinner("Analyzing unmapped parts & unconfigured bin prefixes..."):
        analysis = get_unmapped_analysis(
            raw_df=bundle["raw_df"],
            bill_df=bundle["bill_df"],
            transfer_df=bundle["transfer_df"],
            stock_df=bundle["stock_df"],
            config_rows=bundle["config_rows"],
            floor_config=bundle["floor_config"],
            floor_master=bundle["floor_master"],
            from_date=from_str,
            to_date=to_str,
        )

    s = analysis["summary"]
    unmapped_parts = analysis["unmapped_parts"]
    unconf_prefixes = analysis["unconfigured_prefixes"]

    # 4 Executive KPI Cards
    st.markdown(
        f"""
        <div class="ia-kpi-grid" style="grid-template-columns: repeat(4, 1fr);">
            <div class="ia-kpi-card" style="--accent: {RED};">
                <div class="ia-kpi-label">Unmapped Qty (No Bin)</div>
                <div class="ia-kpi-val" style="color:{RED};">{s['unmapped_qty']:,}</div>
                <div class="ia-kpi-sub">Missing or blank bin in stock_data</div>
            </div>
            <div class="ia-kpi-card" style="--accent: {BLUE};">
                <div class="ia-kpi-label">Unmapped Unique Parts</div>
                <div class="ia-kpi-val">{s['unmapped_parts_count']:,}</div>
                <div class="ia-kpi-sub">Sorted by highest volume first</div>
            </div>
            <div class="ia-kpi-card" style="--accent: #d97706;">
                <div class="ia-kpi-label">Unconfigured Prefix Qty</div>
                <div class="ia-kpi-val" style="color:#b45309;">{s['unconfigured_qty']:,}</div>
                <div class="ia-kpi-sub">{s['unconfigured_prefixes_count']} prefix(es) not in Floor Master</div>
            </div>
            <div class="ia-kpi-card ia-kpi-hero">
                <div class="ia-kpi-label">Total Recoverable Qty</div>
                <div class="ia-kpi-val">{s['total_recoverable_qty']:,}</div>
                <div class="ia-kpi-sub">Maps back to floor-wise binner pools</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    floor_choices = sorted(
        {clean_str(r.get("floor")) for r in (bundle.get("floor_config") or DEFAULT_FLOOR_CONFIG) if clean_str(r.get("floor"))}
        | {clean_str(r.get("floor")) for r in (bundle.get("floor_master") or DEFAULT_FLOOR_MASTER) if clean_str(r.get("floor"))}
    ) or ["Basement", "Ground Floor", "First Floor", "Second Floor"]

    # =========================================================================
    # SECTION 1: Quick Fix Unconfigured Bin Prefixes (1-Click Map & Save)
    # =========================================================================
    with st.container(border=True):
        st.markdown(
            f'<div class="ia-admin-hdr ia-admin-hdr-navy">'
            f'<span>1. Unconfigured Bin Prefixes (Quick 1-Click Fix)</span>'
            f'<span style="font-size:0.78rem;opacity:0.9;">{len(unconf_prefixes)} prefixes</span></div>',
            unsafe_allow_html=True,
        )
        if unconf_prefixes:
            st.markdown(
                '<div class="ia-admin-colhdr" style="grid-template-columns: 0.7fr 1.0fr 0.85fr 1.8fr 1.55fr 0.95fr;">'
                '<span>Prefix</span><span>Qty</span><span>Parts</span><span>Sample Bins</span><span>Map to Floor</span><span>Action</span></div>',
                unsafe_allow_html=True,
            )
            for idx, pr in enumerate(unconf_prefixes):
                pref = pr["prefix"]
                c1, c2, c3, c4, c5, c6 = st.columns([0.7, 1.0, 0.85, 1.8, 1.55, 0.95], vertical_alignment="center")
                c1.markdown(f"<span class='ia-floor-badge'>{html.escape(pref)}</span>", unsafe_allow_html=True)
                c2.markdown(f"<div class='ia-admin-row-text'><b>{pr['qty']:,}</b></div>", unsafe_allow_html=True)
                c3.markdown(f"<div class='ia-admin-row-text'>{pr['parts_count']:,}</div>", unsafe_allow_html=True)
                c4.markdown(f"<div class='ia-admin-row-muted'>{html.escape(pr['sample_bins'])}</div>", unsafe_allow_html=True)
                sel_fl = c5.selectbox(
                    "Floor",
                    options=floor_choices + ["➕ New Floor (NOBIN)"],
                    label_visibility="collapsed",
                    key=f"um_pref_fl_{pref}_{idx}",
                )
                if c6.button("Map & Save", type="primary", width="stretch", key=f"um_pref_btn_{pref}_{idx}"):
                    target_fl = "NOBIN" if sel_fl.startswith("➕") else sel_fl
                    try:
                        synced = db.assign_prefix_to_floor(pref, target_fl)
                        clear_master_cache()
                        st.session_state.pop("draft_fm", None)
                        st.toast(f"Mapped prefix '{pref}' → {target_fl}! ({synced})", icon="✅")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not map prefix '{pref}': {exc}")
        else:
            st.success("✅ All bin prefixes found in `stock_data` are mapped in **Floor Master**!")

    # =========================================================================
    # SECTION 2: Fix Missing Bin Locations (Inline Editable Table)
    # =========================================================================
    st.markdown('<div style="height:0.3rem;"></div>', unsafe_allow_html=True)
    with st.container(border=True):
        hc1, hc2 = st.columns([4.4, 1.2], vertical_alignment="center")
        with hc1:
            st.markdown(
                f'<div class="ia-admin-hdr ia-admin-hdr-blue">'
                f'<span>2. Unmapped Parts — Assign Missing Bin Locations</span>'
                f'<span style="font-size:0.78rem;opacity:0.9;">{len(unmapped_parts):,} unique parts</span></div>',
                unsafe_allow_html=True,
            )
        with hc2:
            um_cols = [
                ("Part No", "part_no", "text", 22),
                ("Issue", "issue", "text", 24),
                ("Bill Count", "bill_count", "int", 12),
                ("Total Qty", "qty", "int", 12),
                ("New Bin Location", "new_bin", "text", 18),
            ]
            st.download_button(
                "⬇️ Export Excel",
                data=lambda: build_single_sheet_excel(
                    "Unmapped Parts",
                    "UNMAPPED PARTS — ASSIGN BIN LOCATIONS",
                    period_label,
                    um_cols,
                    unmapped_parts,
                    skip_subtotal_keys=("bill_count",),
                ),
                file_name=f"Unmapped_Parts_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
                on_click="ignore",
                key="dl_unmapped_excel",
            )

        if unmapped_parts:
            fc1, fc2, fc3 = st.columns([2.2, 1.2, 1.6], vertical_alignment="bottom")
            with fc1:
                um_search = st.text_input("Search Part No", placeholder="Filter by part number...", key="um_search")
            with fc2:
                um_issue = st.selectbox("Issue Type", options=["All", "Missing in Stock Master", "Blank Bin in Stock"], key="um_issue")
            with fc3:
                um_limit = st.selectbox("Show Rows", options=["Top 50", "Top 100", "Top 250", "All"], index=0, key="um_limit")

            um_filtered = [
                r for r in unmapped_parts
                if (not um_search.strip() or um_search.strip().lower() in r["part_no"].lower())
                and (um_issue == "All" or r["issue"] == um_issue)
            ]
            if um_limit != "All":
                cap = int(um_limit.replace("Top ", ""))
                um_display = um_filtered[:cap]
            else:
                um_display = um_filtered

            st.caption(
                f"Showing **{len(um_display):,}** of **{len(um_filtered):,}** unmapped parts. "
                "Type a bin location (e.g., `B-12`, `G-04`, `F-01`, `S-02`) in the **New Bin Location** column and click **Save Bin Locations**."
            )

            edit_df = pd.DataFrame(um_display)[["part_no", "issue", "bill_count", "qty", "new_bin"]].copy()
            edit_df.columns = ["Part No", "Issue", "Bills", "Total Qty", "New Bin Location"]

            edited = st.data_editor(
                edit_df,
                width="stretch",
                hide_index=True,
                height=380,
                disabled=["Part No", "Issue", "Bills", "Total Qty"],
                column_config={
                    "Bills": st.column_config.NumberColumn(format="%d"),
                    "Total Qty": st.column_config.NumberColumn(format="%d"),
                    "New Bin Location": st.column_config.TextColumn(
                        "New Bin Location",
                        help="Enter bin code starting with floor prefix (e.g. B-12, G-04, F-02, S-01)",
                    ),
                },
                key="um_editor",
            )

            if st.button("💾 Save Entered Bin Locations to Supabase", type="primary", key="btn_save_um_bins"):
                updates = []
                for _, er in edited.iterrows():
                    nb = clean_str(er.get("New Bin Location")).upper()
                    if nb:
                        updates.append({"part_no": clean_str(er.get("Part No")), "bin_location": nb})
                if not updates:
                    st.warning("No new bin locations entered yet. Type at least one bin in **New Bin Location** first.")
                else:
                    try:
                        with st.spinner(f"Updating {len(updates):,} part bin(s) in Supabase `stock_data`..."):
                            upd, ins = db.upsert_stock_bins_bulk(updates)
                        clear_app_cache()
                        st.success(f"✅ Done! Updated **{upd:,}** existing row(s) and inserted **{ins:,}** new part(s) into `stock_data`.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Failed to save bin locations: {exc}")
        else:
            st.success("🎉 Zero unmapped parts! Every part in your active WMS bills has a valid bin location in `stock_data`.")

    # =========================================================================
    # SECTION 3: Bulk Upload Bin-Fix Sheet (.csv / .xls / .xlsx)
    # =========================================================================
    st.markdown('<div style="height:0.3rem;"></div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown(
            '<div class="ia-admin-hdr ia-admin-hdr-purple">'
            '<span>3. Bulk Fix via Excel / CSV Upload</span>'
            '<span style="font-size:0.78rem;opacity:0.9;">Updates &amp; inserts into stock_data</span></div>',
            unsafe_allow_html=True,
        )
        st.caption(
            "Download the Excel list above, ask your storekeeper to fill **New Bin Location**, then upload it here to update all parts in one click."
        )
        fix_file = st.file_uploader(
            "Upload filled Bin-Fix file",
            type=["csv", "xls", "xlsx"],
            key="um_bulk_upload",
            label_visibility="collapsed",
        )
        if fix_file is not None:
            try:
                fdf = db.read_uploaded_file(fix_file)
                fcols = list(fdf.columns)
                c_part = find_matching_col(fcols, ["PART NO", "PART NO.", "PART NUM", "part_no", "part_num"])
                c_bin = find_matching_col(fcols, ["NEW BIN LOCATION", "BIN LOCATION", "NEW BIN", "BIN", "bin_location", "new_bin"])
                if not c_part or not c_bin:
                    st.error(f"Could not detect `Part No` and `New Bin Location` / `Bin Location` columns. Found: {fcols}")
                else:
                    bulk_updates = []
                    for pv, bv in zip(fdf[c_part].tolist(), fdf[c_bin].tolist()):
                        ps = clean_str(pv)
                        bs = clean_str(bv).upper()
                        if ps and bs:
                            bulk_updates.append({"part_no": ps, "bin_location": bs})
                    st.info(f"Found **{len(bulk_updates):,}** parts with filled bin locations in `{fix_file.name}`.")
                    if bulk_updates and st.button(f"🚀 Apply {len(bulk_updates):,} Bin Fixes to `stock_data`", type="primary", key="btn_apply_bulk_fix"):
                        with st.spinner(f"Applying {len(bulk_updates):,} bin fixes..."):
                            upd, ins = db.upsert_stock_bins_bulk(bulk_updates)
                        clear_app_cache()
                        st.success(f"✅ Applied! Updated **{upd:,}** existing row(s) and inserted **{ins:,}** new row(s) in `stock_data`.")
                        st.rerun()
            except Exception as exc:
                st.error(f"Could not process bulk bin-fix file: {exc}")


def render_uploader_center() -> None:
    st.markdown("### ☁️ Uploader Center — Replace Supabase Data Tables")
    st.caption("Supports `.csv`, `.xls`, and `.xlsx`. Uploads replace existing table rows cleanly in chunks of **2,000 rows** with live progress.")

    counts = get_live_counts()

    cards = [
        {
            "table": "raw_data",
            "title": "WMS Lifecycle Report",
            "desc": "Single Source of Truth for Pick Qty, Billed Qty, Picker/Checker/Helper names & Ticket lifecycle (36 columns).",
            "mapper": "raw",
        },
        {
            "table": "bill_data",
            "title": "Billing Detail Report",
            "desc": "Required: DOC NO / DOCUMENT NUM / BILL NO, PART NO / PART NUM, NET RETAIL QTY / BILL QTY.",
            "mapper": "bill",
        },
        {
            "table": "stock_transfer",
            "title": "Stock Transfer Report",
            "desc": "Required: DOC NO / DOCUMENT NUM / BILL NO, PART NO / PART NUM, NET RETAIL QTY / BILL QTY.",
            "mapper": "bill",
        },
        {
            "table": "stock_data",
            "title": "Stock / Bin Master",
            "desc": "Required: PART NUM / PART NO, ROOT PART NUM (optional fallback), BIN LOCATION.",
            "mapper": "stock",
        },
    ]

    for row_pair in (cards[:2], cards[2:]):
        cols = st.columns(2)
        for col, card in zip(cols, row_pair):
            tbl = card["table"]
            cnt = counts.get(tbl, -1)
            cnt_label = f"{cnt:,} rows" if cnt >= 0 else "Unavailable"
            with col:
                st.markdown(
                    f"""
                    <div class="ia-upload-hdr">
                        <div>
                            <div class="ia-upload-title">{html.escape(card['title'])}</div>
                            <div class="ia-upload-tbl">→ {tbl}</div>
                        </div>
                        <span class="ia-upload-count">{cnt_label}</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                st.caption(card["desc"])
                up_file = st.file_uploader(
                    f"Upload {card['title']}",
                    type=["csv", "xls", "xlsx"],
                    key=f"uploader_{tbl}",
                    label_visibility="collapsed",
                )
                if up_file is not None:
                    try:
                        df = db.read_uploaded_file(up_file)
                        st.info(f"Parsed **{up_file.name}**: `{len(df):,}` rows × `{len(df.columns)}` columns.")
                        with st.expander("Preview first 5 rows", expanded=False):
                            st.dataframe(df.head(5), width="stretch")

                        if st.button(f"🚀 Replace `{tbl}` ({len(df):,} rows)", key=f"btn_up_{tbl}", type="primary", width="stretch"):
                            if card["mapper"] == "raw":
                                records, matched, missing_req = db.map_raw_df(df)
                                if missing_req:
                                    st.warning(f"Missing required WMS columns: {', '.join(missing_req)}")
                                if not records:
                                    st.error("No valid WMS rows detected after mapping headers.")
                                    continue
                            elif card["mapper"] == "bill":
                                records, detected = db.map_bill_df(df)
                                if not detected["doc_no"] or not detected["part_no"]:
                                    st.error(f"Could not detect Doc No / Part No columns. Found: {detected}")
                                    continue
                                if not detected["bill_qty"]:
                                    st.warning("Qty column not found; defaulting qty to 1 per line item.")
                            else:
                                records, detected = db.map_stock_df(df)
                                if not detected["bin_location"] or (not detected["part_num"] and not detected["root_part_num"]):
                                    st.error(f"Could not detect Part Num & Bin Location columns. Found: {detected}")
                                    continue

                            prog = st.progress(0.0, text=f"Preparing upload to `{tbl}`...")
                            status_box = st.empty()

                            def _cb(frac: float, msg: str) -> None:
                                prog.progress(frac, text=msg)
                                status_box.caption(msg)

                            inserted = db.replace_table(tbl, records, chunk_size=2000, progress_cb=_cb)
                            clear_app_cache()
                            st.success(f"✅ Successfully replaced `{tbl}` with **{inserted:,}** rows!")
                            st.rerun()
                    except Exception as exc:
                        st.error(f"Upload failed for `{tbl}`: {exc}")
                st.markdown("<div style='height:0.6rem;'></div>", unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Admin Console Modal Dialogs (Add / Edit / Confirm Delete)
# ---------------------------------------------------------------------------

def _fm_dialog_body(row: Optional[Dict[str, Any]]) -> None:
    with st.form("dlg_fm_form"):
        c1, c2 = st.columns([2, 1])
        with c1:
            fm_floor = st.text_input("Floor Name", value=row["floor"] if row else "", placeholder="e.g. Basement")
        with c2:
            fm_prefix = st.text_input("Bin Prefix", value=row["prefix"] if row else "", placeholder="e.g. B")
        fm_notes = st.text_input("Notes", value=row.get("notes", "") if row else "", placeholder="Optional description")
        c_save, c_cancel = st.columns([1.4, 1])
        with c_save:
            ok = st.form_submit_button("💾 Save Floor & Sync Config", type="primary", width="stretch")
        if ok:
            if not fm_floor.strip() or not fm_prefix.strip():
                st.error("Both Floor Name and Bin Prefix are required.")
            else:
                try:
                    db.upsert_floor_master(
                        floor=fm_floor,
                        prefix=fm_prefix,
                        notes=fm_notes,
                        row_id=row["id"] if row else None,
                    )
                    clear_master_cache()
                    st.rerun()
                except Exception as exc:
                    st.error(f"Error saving Floor Master: {exc}")


def _fc_dialog_body(row: Optional[Dict[str, Any]]) -> None:
    with st.form("dlg_fc_form"):
        c1, c2 = st.columns([1.6, 1])
        with c1:
            fc_floor = st.text_input("Floor Name", value=row["floor"] if row else "", placeholder="e.g. First Floor")
        with c2:
            fc_rate = st.number_input("Rate (₹ / unit)", min_value=0.0, value=float(row["rate"]) if row else 0.25, step=0.01, format="%.2f")
        c3, c4 = st.columns(2)
        with c3:
            fc_min_qty = st.number_input("Min Qty / Day", min_value=0, value=int(clean_num(row["min_qty"])) if row else 0, step=10)
        with c4:
            fc_share = st.number_input("Share %", min_value=0.0, max_value=100.0, value=float(row["share_pct"]) if row else 0.0, step=1.0, format="%.1f")
        fc_notes = st.text_input("Notes", value=row.get("notes", "") if row else "")
        ok = st.form_submit_button("💾 Save Floor Share Rule", type="primary", width="stretch")
        if ok:
            if not fc_floor.strip():
                st.error("Floor Name is required.")
            else:
                try:
                    db.upsert_floor_config(
                        floor=fc_floor,
                        rate=fc_rate,
                        min_qty=fc_min_qty,
                        share_pct=fc_share,
                        notes=fc_notes,
                        row_id=row["id"] if row else None,
                    )
                    clear_master_cache()
                    st.rerun()
                except Exception as exc:
                    st.error(f"Error saving Floor Share Rule: {exc}")


def _bw_dialog_body(row: Optional[Dict[str, Any]], floor_choices: List[str]) -> None:
    with st.form("dlg_bw_form"):
        cur_idx = floor_choices.index(row["floor"]) if (row and row["floor"] in floor_choices) else 0
        bw_floor = st.selectbox("Floor", options=floor_choices or ["Basement"], index=cur_idx)
        bw_name = st.text_input("Binner Name", value=row["binner_name"] if row else "", placeholder="Enter full name")
        bw_notes = st.text_input("Notes", value=row.get("notes", "") if row else "", placeholder="Optional notes")
        ok = st.form_submit_button("💾 Save Binner", type="primary", width="stretch")
        if ok:
            if not bw_name.strip():
                st.error("Binner Name is required.")
            else:
                try:
                    db.upsert_binner_workforce(
                        floor=bw_floor,
                        binner_name=bw_name,
                        notes=bw_notes,
                        row_id=row["id"] if row else None,
                    )
                    clear_master_cache()
                    st.rerun()
                except Exception as exc:
                    st.error(f"Error saving binner: {exc}")


if hasattr(st, "dialog"):
    @st.dialog("Floor Master Entry")
    def open_fm_dialog(row: Optional[Dict[str, Any]] = None) -> None:
        _fm_dialog_body(row)

    @st.dialog("Floor Share % Rule")
    def open_fc_dialog(row: Optional[Dict[str, Any]] = None) -> None:
        _fc_dialog_body(row)

    @st.dialog("Binner Workforce Entry")
    def open_bw_dialog(row: Optional[Dict[str, Any]], floor_choices: List[str]) -> None:
        _bw_dialog_body(row, floor_choices)

    @st.dialog("Confirm Delete")
    def open_delete_dialog(kind: str, row_id: int, label: str) -> None:
        st.warning(f"Are you sure you want to delete **{label}**?")
        c1, c2 = st.columns(2)
        with c1:
            if st.button("🗑️ Yes, Delete", type="primary", width="stretch", key=f"dlg_del_yes_{kind}_{row_id}"):
                try:
                    if kind == "fm":
                        db.delete_floor_master(int(row_id))
                    elif kind == "fc":
                        db.delete_floor_config(int(row_id))
                    else:
                        db.delete_binner_workforce(int(row_id))
                    clear_master_cache()
                    st.rerun()
                except Exception as exc:
                    st.error(f"Delete failed: {exc}")
        with c2:
            if st.button("Cancel", width="stretch", key=f"dlg_del_no_{kind}_{row_id}"):
                st.rerun()
else:
    open_fm_dialog = None  # type: ignore
    open_fc_dialog = None  # type: ignore
    open_bw_dialog = None  # type: ignore
    open_delete_dialog = None  # type: ignore


def _sync_admin_drafts(bundle: Dict[str, Any], force: bool = False) -> None:
    """Initialize editable inline draft lists for Floor Master & Floor Share % cards."""
    if force or "draft_fm" not in st.session_state:
        st.session_state["draft_fm"] = [
            {
                "floor": clean_str(r.get("floor")),
                "prefix": clean_str(r.get("prefix")).upper(),
                "notes": clean_str(r.get("notes", "")),
            }
            for r in (bundle.get("floor_master") or [])
        ]
        st.session_state["draft_fm_ver"] = st.session_state.get("draft_fm_ver", 0) + 1

    if force or "draft_fc" not in st.session_state:
        st.session_state["draft_fc"] = [
            {
                "floor": clean_str(r.get("floor")),
                "rate": float(clean_num(r.get("rate"), 0.25)),
                "min_qty": int(clean_num(r.get("min_qty"), 0)),
                "share_pct": float(clean_num(r.get("share_pct"), 0.0)),
                "notes": clean_str(r.get("notes", "")),
            }
            for r in (bundle.get("floor_config") or [])
        ]
        st.session_state["draft_fc_ver"] = st.session_state.get("draft_fc_ver", 0) + 1


def render_admin_console(bundle: Dict[str, Any]) -> None:
    cfg = parse_config(bundle.get("config_rows", []))
    min_ff_pct = js_round(cfg["PICKER_MIN_RATIO"] * 100)
    _sync_admin_drafts(bundle, force=False)

    fm_draft: List[Dict[str, Any]] = st.session_state["draft_fm"]
    fc_draft: List[Dict[str, Any]] = st.session_state["draft_fc"]
    fm_ver = st.session_state.get("draft_fm_ver", 0)
    fc_ver = st.session_state.get("draft_fc_ver", 0)

    # Pull latest floor names (from draft_fm + saved config/master) for dropdown
    floor_choices = sorted(
        {clean_str(r.get("floor")) for r in fm_draft if clean_str(r.get("floor"))}
        | {clean_str(r.get("floor")) for r in (bundle.get("floor_config") or DEFAULT_FLOOR_CONFIG) if clean_str(r.get("floor"))}
        | {clean_str(r.get("floor")) for r in (bundle.get("floor_master") or DEFAULT_FLOOR_MASTER) if clean_str(r.get("floor"))}
    ) or ["Basement", "Ground Floor", "First Floor", "Second Floor"]

    # =========================================================================
    # TOP ROW: 1. Floor Master (Left)  |  2. Floor Share % (Right)
    # =========================================================================
    col_fm, col_fc = st.columns([1.0, 1.42], gap="medium")

    # ---- Card 1: 1. Floor Master ----
    with col_fm:
        with st.container(border=True):
            h1, h2, h3 = st.columns([2.25, 1.05, 0.9], vertical_alignment="center")
            with h1:
                st.markdown('<div class="ia-admin-hdr ia-admin-hdr-navy"><span>1. Floor Master</span></div>', unsafe_allow_html=True)
            with h2:
                if st.button("+ Floor", key="fm_add_row_btn", width="stretch"):
                    fm_draft.append({"floor": "", "prefix": "", "notes": ""})
                    st.rerun()
            with h3:
                if st.button("Save", key="fm_save_all_btn", type="primary", width="stretch"):
                    try:
                        # Gather current widget values before saving
                        updated_fm = []
                        for i in range(len(fm_draft)):
                            updated_fm.append(
                                {
                                    "floor": st.session_state.get(f"fm_fl_{fm_ver}_{i}", fm_draft[i]["floor"]),
                                    "prefix": st.session_state.get(f"fm_pr_{fm_ver}_{i}", fm_draft[i]["prefix"]),
                                    "notes": st.session_state.get(f"fm_nt_{fm_ver}_{i}", fm_draft[i]["notes"]),
                                }
                            )
                        synced = db.save_floor_master_bulk(updated_fm)
                        clear_master_cache()
                        st.session_state.pop("draft_fm", None)
                        st.toast(f"Saved Floor Master! Synced: {synced}", icon="✅")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not save Floor Master: {exc}")

            st.markdown('<div style="height:0.25rem;"></div>', unsafe_allow_html=True)
            rm_fm_idx: Optional[int] = None
            for i, row in enumerate(fm_draft):
                c_no, c_fl, c_pr, c_nt, c_x = st.columns([0.45, 1.85, 0.8, 1.55, 0.55], vertical_alignment="center")
                c_no.markdown(f'<div class="ia-admin-num">{i + 1}.</div>', unsafe_allow_html=True)
                row["floor"] = c_fl.text_input(
                    "Floor",
                    value=row["floor"],
                    placeholder="Floor name",
                    label_visibility="collapsed",
                    key=f"fm_fl_{fm_ver}_{i}",
                )
                row["prefix"] = c_pr.text_input(
                    "Prefix",
                    value=row["prefix"],
                    placeholder="B",
                    label_visibility="collapsed",
                    key=f"fm_pr_{fm_ver}_{i}",
                )
                row["notes"] = c_nt.text_input(
                    "Notes",
                    value=row["notes"],
                    placeholder="Notes",
                    label_visibility="collapsed",
                    key=f"fm_nt_{fm_ver}_{i}",
                )
                if c_x.button("✕", key=f"fm_rm_{fm_ver}_{i}", width="stretch"):
                    rm_fm_idx = i

            if rm_fm_idx is not None:
                fm_draft.pop(rm_fm_idx)
                st.session_state["draft_fm_ver"] = fm_ver + 1
                st.rerun()

            if not fm_draft:
                st.info("No floors yet. Click **+ Floor** to add one.")

            st.caption("Tip: Use comma-separated prefixes (e.g. `G, L`) for multiple prefixes on the same floor.")

    # ---- Card 2: 2. Floor Share % (FF% >= X%) ----
    with col_fc:
        with st.container(border=True):
            h1, h2, h3 = st.columns([2.65, 0.92, 1.25], vertical_alignment="center")
            with h1:
                st.markdown(
                    f'<div class="ia-admin-hdr ia-admin-hdr-blue"><span>2. Floor Share % (FF% ≥ {min_ff_pct}%)</span></div>',
                    unsafe_allow_html=True,
                )
            with h2:
                if st.button("+ Rule", key="fc_add_row_btn", width="stretch"):
                    fc_draft.append(
                        {
                            "floor": floor_choices[0],
                            "rate": float(cfg.get("FLOOR_RATE", 0.25)),
                            "min_qty": 0,
                            "share_pct": 0.0,
                            "notes": "",
                        }
                    )
                    st.rerun()
            with h3:
                if st.button("Save Rules", key="fc_save_all_btn", type="primary", width="stretch"):
                    try:
                        updated_fc = []
                        for i in range(len(fc_draft)):
                            updated_fc.append(
                                {
                                    "floor": st.session_state.get(f"fc_fl_{fc_ver}_{i}", fc_draft[i]["floor"]),
                                    "rate": st.session_state.get(f"fc_rt_{fc_ver}_{i}", fc_draft[i]["rate"]),
                                    "min_qty": st.session_state.get(f"fc_mq_{fc_ver}_{i}", fc_draft[i]["min_qty"]),
                                    "share_pct": st.session_state.get(f"fc_sh_{fc_ver}_{i}", fc_draft[i]["share_pct"]),
                                    "notes": st.session_state.get(f"fc_nt_{fc_ver}_{i}", fc_draft[i]["notes"]),
                                }
                            )
                        db.save_floor_config_bulk(updated_fc)
                        clear_master_cache()
                        st.session_state.pop("draft_fc", None)
                        st.toast("Saved Floor Share % rules!", icon="✅")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not save Floor Share % rules: {exc}")

            st.markdown(
                '<div class="ia-admin-colhdr" style="grid-template-columns: 1.75fr 0.9fr 0.9fr 0.9fr 1.25fr 0.55fr;">'
                '<span>Floor</span><span>Rate (₹)</span><span>Min Qty</span><span>Share %</span><span>Notes</span><span></span></div>',
                unsafe_allow_html=True,
            )

            rm_fc_idx: Optional[int] = None
            tot_share = 0.0
            for i, row in enumerate(fc_draft):
                opts = list(floor_choices)
                if row["floor"] and row["floor"] not in opts:
                    opts.append(row["floor"])
                sel_idx = opts.index(row["floor"]) if row["floor"] in opts else 0

                c_fl, c_rt, c_mq, c_sh, c_nt, c_x = st.columns([1.75, 0.9, 0.9, 0.9, 1.25, 0.55], vertical_alignment="center")
                row["floor"] = c_fl.selectbox(
                    "Floor",
                    options=opts,
                    index=sel_idx,
                    label_visibility="collapsed",
                    key=f"fc_fl_{fc_ver}_{i}",
                )
                row["rate"] = c_rt.number_input(
                    "Rate",
                    min_value=0.0,
                    value=float(row["rate"]),
                    step=0.01,
                    format="%.2f",
                    label_visibility="collapsed",
                    key=f"fc_rt_{fc_ver}_{i}",
                )
                row["min_qty"] = c_mq.number_input(
                    "Min Qty",
                    min_value=0,
                    value=int(row["min_qty"]),
                    step=10,
                    label_visibility="collapsed",
                    key=f"fc_mq_{fc_ver}_{i}",
                )
                row["share_pct"] = c_sh.number_input(
                    "Share %",
                    min_value=0.0,
                    max_value=100.0,
                    value=float(row["share_pct"]),
                    step=1.0,
                    format="%.0f" if float(row["share_pct"]).is_integer() else "%.1f",
                    label_visibility="collapsed",
                    key=f"fc_sh_{fc_ver}_{i}",
                )
                row["notes"] = c_nt.text_input(
                    "Notes",
                    value=row["notes"],
                    placeholder="Notes",
                    label_visibility="collapsed",
                    key=f"fc_nt_{fc_ver}_{i}",
                )
                tot_share += float(row["share_pct"])
                if c_x.button("✕", key=f"fc_rm_{fc_ver}_{i}", width="stretch"):
                    rm_fc_idx = i

            if rm_fc_idx is not None:
                fc_draft.pop(rm_fc_idx)
                st.session_state["draft_fc_ver"] = fc_ver + 1
                st.rerun()

            if not fc_draft:
                st.info("No rules yet. Click **+ Rule** to add one.")
            elif abs(tot_share - 100.0) > 1e-6:
                st.caption(f"⚠️ Total Share % = **{tot_share:.1f}%** (recommended: 100%)")
            else:
                st.caption(f"✅ Total Share % = **{tot_share:.1f}%**")

    # =========================================================================
    # BOTTOM ROW (Full Width): 3. Binner Workforce Assignment
    # =========================================================================
    bw_rows = bundle.get("binner_workforce", [])
    st.markdown('<div style="height:0.35rem;"></div>', unsafe_allow_html=True)

    with st.container(border=True):
        hc1, hc2 = st.columns([4.8, 1.2], vertical_alignment="center")
        with hc1:
            st.markdown(
                '<div class="ia-admin-hdr ia-admin-hdr-purple">'
                f'<span>3. Binner Workforce Assignment</span>'
                f'<span style="font-size:0.78rem;opacity:0.9;">{len(bw_rows)} binners</span>'
                '</div>',
                unsafe_allow_html=True,
            )
        with hc2:
            if st.button("+ Add Binner", key="btn_add_bw", width="stretch"):
                if open_bw_dialog:
                    open_bw_dialog(None, floor_choices)

        st.markdown(
            '<div class="ia-admin-colhdr" style="grid-template-columns: 1.3fr 2.1fr 2.0fr 1.52fr;">'
            '<span>Floor</span><span>Binner Name</span><span>Notes</span><span style="text-align:right;">Actions</span></div>',
            unsafe_allow_html=True,
        )

        if bw_rows:
            with st.container(height=380, border=False):
                for r in bw_rows:
                    c_fl, c_nm, c_nt, c_ed, c_dl = st.columns([1.3, 2.1, 2.0, 0.72, 0.8], vertical_alignment="center")
                    c_fl.markdown(f"<div class='ia-admin-row-text'>{html.escape(str(r.get('floor','')))}</div>", unsafe_allow_html=True)
                    c_nm.markdown(f"<div class='ia-admin-row-text'><b>{html.escape(str(r.get('binner_name','')))}</b></div>", unsafe_allow_html=True)
                    c_nt.markdown(f"<div class='ia-admin-row-muted'>{html.escape(str(r.get('notes','') or ''))}</div>", unsafe_allow_html=True)
                    if c_ed.button("Edit", key=f"bw_edit_{r['id']}", width="stretch"):
                        if open_bw_dialog:
                            open_bw_dialog(r, floor_choices)
                    if c_dl.button("Delete", key=f"bw_del_{r['id']}", width="stretch"):
                        if open_delete_dialog:
                            open_delete_dialog("bw", int(r["id"]), f"{r['binner_name']} ({r['floor']})")
        else:
            st.info("No binners assigned yet. Click **+ Add Binner** to add one.")


# ---------------------------------------------------------------------------
# Filter Reset Callback
# ---------------------------------------------------------------------------

def _reset_filters() -> None:
    st.session_state["flt_from_date"] = None
    st.session_state["flt_to_date"] = None
    st.session_state["flt_month"] = "All"
    st.session_state["flt_role"] = "All"
    st.session_state["flt_floor"] = "All"
    st.session_state["flt_status"] = "All"
    st.session_state["flt_search"] = ""


# ---------------------------------------------------------------------------
# Main Application Entry Point
# ---------------------------------------------------------------------------

def main() -> None:
    if "active_view" not in st.session_state:
        st.session_state["active_view"] = "Overview"
    if "flt_from_date" not in st.session_state:
        st.session_state["flt_from_date"] = None
    if "flt_to_date" not in st.session_state:
        st.session_state["flt_to_date"] = None
    if "flt_month" not in st.session_state:
        st.session_state["flt_month"] = "All"
    if "flt_role" not in st.session_state:
        st.session_state["flt_role"] = "All"
    if "flt_floor" not in st.session_state:
        st.session_state["flt_floor"] = "All"
    if "flt_status" not in st.session_state:
        st.session_state["flt_status"] = "All"
    if "flt_search" not in st.session_state:
        st.session_state["flt_search"] = ""

    # Top Corporate Ribbon
    st.markdown('<div class="ia-ribbon"></div>', unsafe_allow_html=True)

    # Check Supabase configuration gracefully
    if not db.is_configured():
        with st.sidebar:
            st.markdown(
                """
                <div class="ia-side-brand">
                    <div class="ia-logo-box">IA</div>
                    <div>
                        <div class="ia-side-title">India Automotives</div>
                        <div class="ia-side-sub">Incentive Tracker</div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.warning("Supabase not configured")

        st.markdown(
            """
            <div class="ia-header">
                <div class="ia-header-left">
                    <div class="ia-header-badge">IA</div>
                    <div>
                        <div class="ia-header-title">India Automotives — Warehouse Incentive Tracker</div>
                        <div class="ia-header-sub">Executive Streamlit + Supabase Edition</div>
                    </div>
                </div>
                <div class="ia-header-meta"><span class="ia-header-pill">Setup Required</span></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.error("Supabase credentials are not configured yet.")
        st.markdown(
            """
            #### Quick Setup Steps
            1. Open your Supabase project's **SQL Editor** and run [`schema.sql`](./schema.sql) to create all 8 tables with default seed data.
            2. Copy `.env.example` to `.env` in this folder.
            3. Set `SUPABASE_URL` and `SUPABASE_KEY` in `.env` (or Streamlit `st.secrets`).
            4. Restart or refresh this app: `streamlit run app.py`.
            """
        )
        return

    # Load heavy fact tables (30-min cache) + always-fresh master tables (15s cache)
    t0 = time.perf_counter()
    try:
        with st.spinner("Loading Warehouse Incentive data from Supabase..."):
            bundle = dict(load_all_tables())
            bundle.update(load_master_tables())
    except Exception as exc:
        st.error(f"Could not load data from Supabase: {exc}")
        st.info("Verify your `.env` credentials and confirm that `schema.sql` has been executed in Supabase.")
        if st.button("🔄 Retry Connection"):
            db.reset_client()
            clear_app_cache()
            st.rerun()
        return

    cfg = parse_config(bundle["config_rows"])

    # Read current date filter inputs
    from_val: Optional[date] = st.session_state.get("flt_from_date")
    to_val: Optional[date] = st.session_state.get("flt_to_date")
    from_str = from_val.strftime("%Y-%m-%d") if isinstance(from_val, date) else ""
    to_str = to_val.strftime("%Y-%m-%d") if isinstance(to_val, date) else ""

    # Run calculation engine (cached; stock index cached separately)
    results = run_calculation(
        raw_df=bundle["raw_df"],
        bill_df=bundle["bill_df"],
        transfer_df=bundle["transfer_df"],
        stock_df=bundle["stock_df"],
        config_rows=bundle["config_rows"],
        floor_config=bundle["floor_config"],
        floor_master=bundle["floor_master"],
        binner_workforce=bundle["binner_workforce"],
        from_date=from_str,
        to_date=to_str,
    )
    elapsed_ms = int((time.perf_counter() - t0) * 1000)
    speed_label = f"{elapsed_ms} ms" if elapsed_ms < 1000 else f"{elapsed_ms / 1000:.1f} s"

    all_months = ["All"] + results.get("available_months", [])
    all_floors = ["All"] + results.get("available_floors", [])

    # Ensure stale filter selections revert cleanly if options change
    if st.session_state.get("flt_month", "All") not in all_months:
        st.session_state["flt_month"] = "All"
    if st.session_state.get("flt_floor", "All") not in all_floors:
        st.session_state["flt_floor"] = "All"

    # ---- Sidebar Navigation (Enterprise Grouped Layout) ----
    role_counts = results["kpis"]["role_counts"]
    with st.sidebar:
        st.markdown(
            """
            <div class="ia-side-brand">
                <div class="ia-logo-box">IA</div>
                <div class="ia-side-brand-txt">
                    <div class="ia-side-title">India Automotives</div>
                    <div class="ia-side-sub"><span class="ia-live-dot"></span> Incentive Tracker</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        nav_groups = [
            ("Executive Views", [
                ("Overview", "📊", None),
                ("Executive Summary", "🗂️", None),
            ]),
            ("Workforce", [
                ("Pickers", "📦", "Picker"),
                ("Checkers", "✅", "Checker"),
                ("Helpers", "🤝", "Helper"),
                ("Binners", "🏗️", "Binner"),
            ]),
            ("Floor & Admin", [
                ("Floor-Wise Payout", "🏢", None),
                ("Unmapped Fixer", "🛠️", None),
                ("Uploader Center", "☁️", None),
                ("Admin Console", "⚙️", None),
            ]),
        ]

        unmapped_cnt = results.get("lookup_stats", {}).get("unmapped_parts_count", 0)
        for section_title, items in nav_groups:
            st.markdown(f'<div class="ia-nav-section">{section_title}</div><div style="height:2px"></div>', unsafe_allow_html=True)
            for label, icon, role_key in items:
                if role_key:
                    badge = f"  ({role_counts.get(role_key, 0)})"
                elif label == "Unmapped Fixer" and unmapped_cnt > 0:
                    badge = f"  ({unmapped_cnt:,})"
                else:
                    badge = ""
                is_active = st.session_state["active_view"] == label
                if st.button(
                    f"{icon}  {label}{badge}",
                    key=f"nav_{label}",
                    type="primary" if is_active else "secondary",
                    width="stretch",
                ):
                    st.session_state["active_view"] = label
                    st.rerun()

        st.markdown('<hr class="ia-side-divider">', unsafe_allow_html=True)
        sc1, sc2 = st.columns(2)
        with sc1:
            if st.button("⚙️ Policy", key="side_policy_btn", width="stretch"):
                if open_policy_dialog is not None:
                    open_policy_dialog(cfg)
                else:
                    st.session_state["show_policy_expander"] = not st.session_state.get("show_policy_expander", False)
        with sc2:
            if st.button("🔄 Refresh", key="side_refresh_btn", width="stretch"):
                clear_app_cache()
                st.session_state.pop("draft_fm", None)
                st.session_state.pop("draft_fc", None)
                st.rerun()

        gate_html = '<span class="ia-gate-on">ON</span>' if cfg["MONTHLY_GATE"] else '<span class="ia-gate-off">OFF</span>'
        st.markdown(
            f"""
            <div class="ia-side-status">
                <div class="ia-status-row"><span>Date Basis</span><span class="ia-status-val">{html.escape(str(cfg['DATE_BASIS']))}</span></div>
                <div class="ia-status-row"><span>Min Fill Rate</span><span class="ia-status-val">{js_round(cfg['PICKER_MIN_RATIO']*100)}%</span></div>
                <div class="ia-status-row"><span>Monthly Gate</span>{gate_html}</div>
                <div class="ia-status-row"><span>Working Days</span><span class="ia-status-val">{results['kpis']['working_days']}</span></div>
            </div>
            <div class="ia-side-copy">Supabase Cloud &bull; Live Sync</div>
            """,
            unsafe_allow_html=True,
        )

    # ---- Top Header Bar ----
    active_view = st.session_state["active_view"]
    h_left, h_btn1, h_btn2 = st.columns([4.1, 1.15, 1.15], vertical_alignment="center")
    with h_left:
        st.markdown(
            f"""
            <div class="ia-header">
                <div class="ia-header-left">
                    <div class="ia-header-badge">IA</div>
                    <div>
                        <div class="ia-header-title">Warehouse Incentive Tracker</div>
                        <div class="ia-header-sub">India Automotives &bull; View: <b>{html.escape(active_view)}</b></div>
                    </div>
                </div>
                <div class="ia-header-meta">
                    <span class="ia-header-pill">Min FF: {js_round(cfg['PICKER_MIN_RATIO']*100)}% &bull; Pool: {fmt_inr(results['kpis']['total_pool'])}</span>
                    <span class="ia-speed-pill">⚡ {speed_label}</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with h_btn1:
        if st.button("⚙️ Policy Config", key="hdr_policy_btn", width="stretch"):
            if open_policy_dialog is not None:
                open_policy_dialog(cfg)
            else:
                st.session_state["show_policy_expander"] = not st.session_state.get("show_policy_expander", False)

    # Fallback expander if Streamlit version lacks st.dialog
    if st.session_state.get("show_policy_expander", False) and open_policy_dialog is None:
        with st.expander("⚙️ Incentive Policy Configuration", expanded=True):
            _render_policy_form(cfg)

    # ---- Top Filter Bar (balanced 2-row 4+4 grid — zero truncated dropdowns/dates!) ----
    if active_view not in ("Uploader Center", "Admin Console", "Unmapped Fixer"):
        with st.container(border=True):
            fr1 = st.columns([1, 1, 1, 1], gap="small")
            with fr1[0]:
                st.date_input("From Date", key="flt_from_date")
            with fr1[1]:
                st.date_input("To Date", key="flt_to_date")
            with fr1[2]:
                st.selectbox("Month", options=all_months, key="flt_month")
            with fr1[3]:
                st.selectbox("Role", options=["All", "Picker", "Checker", "Helper", "Binner"], key="flt_role")

            fr2 = st.columns([1, 1, 1.5, 0.5], gap="small", vertical_alignment="bottom")
            with fr2[0]:
                st.selectbox("Floor", options=all_floors, key="flt_floor")
            with fr2[1]:
                st.selectbox("Status", options=["All", "Eligible", "Not eligible"], key="flt_status")
            with fr2[2]:
                st.text_input("Employee Search", placeholder="Type name to filter...", key="flt_search")
            with fr2[3]:
                st.button("↺ Reset", on_click=_reset_filters, width="stretch")

    month_f = st.session_state.get("flt_month", "All")
    role_f = st.session_state.get("flt_role", "All")
    floor_f = st.session_state.get("flt_floor", "All")
    status_f = st.session_state.get("flt_status", "All")
    search_q = st.session_state.get("flt_search", "")

    filtered = _apply_filters(results, month_f, role_f, floor_f, status_f, search_q)
    p_label = _period_label(from_str, to_str, month_f)

    # Global 9-Sheet Excel Export button (DEFERRED: only builds .xlsx when clicked!)
    with h_btn2:
        st.download_button(
            "📥 Export Excel",
            data=lambda: build_full_workbook(
                period_label=p_label,
                kpis=filtered["kpis"],
                daily_totals=filtered["daily_totals"],
                monthly_rows=filtered["monthly_rows"],
                near_miss=filtered["near_miss"],
                day_floor_status=filtered["day_floor_status"],
                floor_pool_summary=filtered["floor_pool_summary"],
                binner_split_summary=filtered["binner_split_summary"],
                cfg=cfg,
            ),
            file_name=f"IA_Incentive_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            on_click="ignore",
        )

    # Empty data nudge (except on Uploader & Admin views)
    if bundle["raw_df"].empty and active_view not in ("Uploader Center", "Admin Console"):
        st.info("No WMS data found in `raw_data` yet. Go to **☁️ Uploader Center** in the sidebar to upload your WMS Lifecycle Report, Billing Detail, Stock Transfer, and Stock/Bin Master files.")

    # ---- Route to Active View ----
    if active_view == "Overview":
        render_overview(filtered, results["dq"], cfg)
    elif active_view == "Executive Summary":
        render_executive_summary(filtered)
    elif active_view == "Pickers":
        render_role_view("Picker", "Pickers", filtered, p_label)
    elif active_view == "Checkers":
        render_role_view("Checker", "Checkers", filtered, p_label)
    elif active_view == "Helpers":
        render_role_view("Helper", "Helpers", filtered, p_label)
    elif active_view == "Binners":
        render_role_view("Binner", "Binners", filtered, p_label)
    elif active_view == "Floor-Wise Payout":
        render_floor_payout(filtered, results["lookup_stats"], p_label)
    elif active_view == "Unmapped Fixer":
        render_unmapped_fixer(bundle, from_str, to_str, p_label)
    elif active_view == "Uploader Center":
        render_uploader_center()
    elif active_view == "Admin Console":
        render_admin_console(bundle)


if __name__ == "__main__":
    main()
