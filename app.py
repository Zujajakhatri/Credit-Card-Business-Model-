"""
Credit Card Business Model for a Digital Retail Bank (DRB) — Streamlit dashboard
Market · payments · competitors · fee economics · DRB proposal

Run with:  streamlit run app.py

Keep these files in the same folder as app.py:
    Credit_Cards_Data_1.xlsx      (data: sheets "Data", "Credit Card Products data ", "Credit_Cards_Issued")
    FT-Logo NEW.png               (logo)
    index.html                    (written dashboard insights)
    your analysis notebook (.ipynb), for the download button
    optional: PDF report, for the download button
"""

import base64
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from streamlit import config as _st_config

# ── Monochrome theme (also set in .streamlit/config.toml) ────────────────────
_THEME = {
    "theme.base": "light",
    "theme.primaryColor": "#000000",
    "theme.backgroundColor": "#FFFFFF",
    "theme.secondaryBackgroundColor": "#F3F3F3",
    "theme.textColor": "#1A1A1A",
}
_needs_rerun = False
for _k, _v in _THEME.items():
    try:
        if _st_config.get_option(_k) != _v:
            _st_config.set_option(_k, _v)
            _needs_rerun = True
    except Exception:
        pass

st.set_page_config(
    page_title="Credit Card Business Model · DRB",
    page_icon="▪",
    layout="wide",
    initial_sidebar_state="expanded",
)
if _needs_rerun:
    st.rerun()

# ════════════════════════════════════════════════════════════════════════════
# CONSTANTS
# ════════════════════════════════════════════════════════════════════════════
DATA_FILE = "Credit_Cards_Data_1.xlsx"
LOGO_FILE = "FT-Logo NEW.png"
REPORT_PDF = "DRB_credit_card_report.pdf"
NOTEBOOK_FILE = "Credit_Card_Analysis.ipynb"
PREPARED_BY = "Prepared by: Zujaja Khatri – Data and Research Analyst"
DISCLAIMER = ("<b style='color:#555;font-weight:600'>Disclaimer:</b> Figures are compiled from publicly available "
              "sources and include estimates; actual values may differ.")

SCHEME_FEE = 0.15          # assumed Visa / Mastercard fee, % of POS value (not in the data)
CORPORATE_ONLY = "Citibank N.A. Pakistan"      # corporate cards only, no published pricing

# Proposed DRB card (a proposal, not data)
DRB_NAME = "DRB (Proposed)"
DRB_MARKUP, DRB_ENTRY_FEE, DRB_LATE_FEE, DRB_MIN_PAY = 40.0, 4000.0, 2000.0, 5.0
DRB_TIERS = pd.DataFrame({
    "Tier": ["Classic", "Gold", "Platinum"],
    "Credit limit (PKR)": ["25k – 250k", "250k – 1m", "1m – 3m"],
    "Annual fee (PKR)": [4000, 10000, 18000],
    "Markup (% p.a.)": [40, 40, 40],
    "Min. payment (%)": [5, 5, 5],
    "Late fee (PKR)": [2000, 2000, 2000],
    "Key benefit": ["Fee waived on PKR 300k yearly spend", "0% instalment plans",
                    "Lounge access, travel insurance"],
})

SHORT_TYPE = {
    "Conventional + Islamic Banking": "Conventional + Islamic",
    "Full Islamic": "Full Islamic",
    "Foreign Commercial": "Foreign",
    "Microfinance Bank": "Microfinance",
    "Digital Bank": "Digital",
    "Islamic Digital Bank": "Islamic Digital",
}

FONT = "IBM Plex Sans, Helvetica Neue, Arial, sans-serif"
GREYS = ["#000000", "#3a3a3a", "#666666", "#8f8f8f", "#b8b8b8", "#dadada"]
HILITE, MUTED = "#000000", "#c4c4c4"

ST_VER = tuple(int(p) for p in st.__version__.split(".")[:2])
HAS_PILLS = hasattr(st, "pills")

# ════════════════════════════════════════════════════════════════════════════
# STYLING
# ════════════════════════════════════════════════════════════════════════════
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@300;400;500;600;700&display=swap');

:root{
  --ink:#000000; --ink-2:#2b2b2b; --mid:#6b6b6b; --soft:#9a9a9a;
  --line:#e2e2e2; --panel:#f5f5f5; --paper:#ffffff;
}
html, body, .stApp, [class*="css"], .stMarkdown, button, input, select, textarea{
  font-family:'IBM Plex Sans', 'Helvetica Neue', Arial, sans-serif !important;
}
.stApp{ background:var(--paper); color:var(--ink-2); }
#MainMenu, footer, [data-testid="stDecoration"]{ display:none !important; }
[data-testid="stHeader"]{ background:transparent; }
.block-container{ padding-top:1.4rem; padding-bottom:3rem; max-width:1500px; }
h1,h2,h3,h4,p,li,label,span,div{ color:inherit; }

/* Sidebar */
[data-testid="stSidebar"]{ background:var(--panel); border-right:1px solid var(--line); }
.sb-logo{ display:flex; justify-content:center; padding:0 0 12px 0; margin-top:-6px; }
.sb-logo img{ width:140px; max-width:100%; height:auto; display:block; }
[data-testid="stSidebarHeader"]{ height:2.25rem !important; min-height:0 !important; padding-top:0.5rem !important;
                                  padding-bottom:0 !important; }
[data-testid="stSidebarUserContent"]{ padding-top:0 !important; }
.sb-brand{ text-align:center; border-bottom:1px solid #d0d0d0; padding:0 0 14px 0; margin-bottom:6px; }
.sb-brand .t1{ font-size:17px; font-weight:700; color:#000; line-height:1.2; letter-spacing:-0.01em; }
.sb-brand .t2{ font-size:12px; color:var(--mid); margin-top:4px; }
.sb-h{ font-size:12px; font-weight:600; color:#000; margin:18px 0 2px 0; }
.sb-ref{ list-style:none; padding:0; margin:6px 0 0 0; }
.sb-ref li{ font-size:11.5px; line-height:1.45; color:#1a1a1a; margin:0 0 9px 0; padding-left:14px; text-indent:-14px;
            word-break:break-word; }
.sb-ref li i{ color:#000; }
.sb-sec{ font-size:11px; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color:var(--mid);
         margin:22px 0 4px 0; padding-top:14px; border-top:1px solid #d9d9d9; }
[data-testid="stSidebar"] [data-testid="stExpander"] details{ border:1px solid #dcdcdc; border-radius:8px; background:#fff; }
[data-testid="stSidebar"] [data-testid="stExpander"] summary p{ font-size:13px; font-weight:600; }
[data-testid="stSidebar"] button[kind="secondary"]{ border-radius:8px; border-color:#cfcfcf; }

/* Navigation radio → list (only the page navigator, keyed "nav") */
.st-key-nav [role="radiogroup"]{ gap:2px; width:100%; }
.st-key-nav [role="radiogroup"] > div{ width:100%; }
.st-key-nav [role="radiogroup"] label{ padding:9px 12px !important; border-radius:6px; margin:0 !important; width:100%;
                   border:1px solid transparent; cursor:pointer; box-sizing:border-box; display:flex !important; }
.st-key-nav [role="radiogroup"] label:hover{ background:#e9e9e9; }
.st-key-nav [role="radiogroup"] label[data-selected="true"], .st-key-nav [role="radiogroup"] label:has(input:checked){ background:#000 !important; border-color:#000; }
.st-key-nav [role="radiogroup"] label[data-selected="true"] *, .st-key-nav [role="radiogroup"] label:has(input:checked) *{ color:#fff !important; }
.st-key-nav div:has(> div[data-testid="stMarkdownContainer"]) > div:first-child:not([data-testid]),
.st-key-nav [role="radiogroup"] > label > div:first-child{ display:none !important; }
.st-key-nav p{ font-size:14px !important; font-weight:500; }

/* Widget accents: neutralise Streamlit red */
span[data-baseweb="tag"]{ background:#1f1f1f !important; border-radius:4px !important; }
span[data-baseweb="tag"], span[data-baseweb="tag"] *{ color:#fff !important; }
div[data-baseweb="select"] > div{ border-color:#cfcfcf !important; border-radius:6px !important; background:#fff !important; }
div[data-baseweb="slider"] div[role="slider"]{ background:#000 !important; border-color:#000 !important; box-shadow:none !important; }
div[data-testid="stSliderThumbValue"], div[data-testid="stTickBarMin"], div[data-testid="stTickBarMax"]{ color:#000 !important; }
div[data-baseweb="slider"] > div > div > div{ background:#000; }
button[data-baseweb="tab"][aria-selected="true"]{ color:#000 !important; }
div[data-baseweb="tab-highlight"]{ background:#000 !important; }
div[data-baseweb="tab-border"]{ background:var(--line) !important; }
button[data-baseweb="tab"] p{ font-weight:500; }

/* Pills: selected = black, unselected = white (old + new Streamlit markup) */
button[kind="pills"], button[data-variant="pills"]{ background:#fff !important; border:1px solid #cfcfcf !important;
  border-radius:999px !important; }
button[kind="pills"] *, button[data-variant="pills"] *{ color:#1a1a1a !important; }
button[kind="pillsActive"], button[data-variant="pills"][aria-pressed="true"]{ background:#000 !important;
  border-color:#000 !important; }
button[kind="pillsActive"] *, button[data-variant="pills"][aria-pressed="true"] *{ color:#fff !important; }

/* Masthead */
.mast{ background:#000; color:#fff; border-radius:10px; padding:22px 28px 20px 28px;
       display:flex; justify-content:space-between; align-items:flex-end; gap:24px; flex-wrap:wrap; margin-bottom:22px; }
.mast .ttl{ font-size:28px; font-weight:700; letter-spacing:-0.02em; color:#fff; line-height:1.1; }
.mast .sub{ font-size:13.5px; color:#bdbdbd; margin-top:6px; }
.mast .meta{ text-align:right; font-size:13px; color:#fff; font-weight:500; letter-spacing:.01em;
             white-space:nowrap; align-self:center; }
.mast .meta .lbl{ color:#9a9a9a; font-weight:400; margin-right:4px; }
.mast .meta .sep{ color:#5c5c5c; margin:0 10px; }

/* Section header */
.sec{ margin:26px 0 12px 0; padding-bottom:8px; border-bottom:2px solid #000; display:flex;
      justify-content:space-between; align-items:baseline; gap:12px; flex-wrap:wrap; }
.sec .h{ font-size:19px; font-weight:700; color:#000; letter-spacing:-0.01em; }
.sec .s{ font-size:12.5px; color:var(--mid); }

/* KPI cards */
.kpi{ background:#fff; border:1px solid var(--line); border-top:3px solid #000; border-radius:4px 4px 8px 8px;
      padding:14px 16px 13px 16px; height:100%; min-height:122px; }
.kpi .l{ font-size:12.5px; color:var(--mid); font-weight:500; line-height:1.3; min-height:16px; }
.kpi .v{ font-size:27px; font-weight:600; color:#000; letter-spacing:-0.02em; margin-top:6px;
         font-variant-numeric:tabular-nums; line-height:1.15; word-break:break-word; }
.kpi .v.sm{ font-size:19px; letter-spacing:-0.01em; }
.kpi .d{ font-size:12.5px; margin-top:7px; font-variant-numeric:tabular-nums; color:var(--mid); }
.kpi .d .up{ color:#000; font-weight:600; }
.kpi .d .dn{ color:#000; font-weight:600; background:#e9e9e9; padding:1px 5px; border-radius:3px; }
.kpi.dark{ background:#000; border-color:#000; }
.kpi.dark .l, .kpi.dark .d{ color:#bdbdbd; }
.kpi.dark .v, .kpi.dark .d .up{ color:#fff; }

/* Chart cards */
.ct{ font-size:15px; font-weight:600; color:#000; letter-spacing:-0.005em; }
.cs{ font-size:12.5px; color:var(--mid); margin-top:2px; margin-bottom:2px; }
div[data-testid="stVerticalBlockBorderWrapper"]{ border-color:var(--line) !important; border-radius:8px !important; background:#fff; }

/* Insights */
.ins{ list-style:none; padding:0; margin:0; }
.ins li{ border-left:3px solid #000; background:#f7f7f7; padding:11px 14px; margin:0 0 8px 0;
         font-size:14px; line-height:1.55; color:#1a1a1a; border-radius:0 6px 6px 0; }
.ins li b{ color:#000; }

.note{ font-size:12.5px; color:var(--mid); background:#f7f7f7; border:1px solid var(--line);
       border-radius:6px; padding:9px 12px; margin:4px 0 10px 0; line-height:1.5; }
.note b{ color:#000; }

/* Product / roadmap cards */
.phase{ border:1px solid var(--line); border-radius:8px; padding:14px 16px; background:#fff; height:100%;
        min-height:205px; box-sizing:border-box; }
.phase.dark{ background:#000; border-color:#000; }
.phase .n{ display:inline-block; background:#000; color:#fff; font-size:12px; font-weight:600;
           border-radius:4px; padding:1px 7px; margin-bottom:6px; }
.phase.dark .n{ background:#fff; color:#000; }
.phase .w{ font-size:12px; color:var(--mid); }
.phase h4{ margin:2px 0 4px; font-size:16px; font-weight:600; color:#000; }
.phase p{ margin:0; font-size:13.5px; color:#333; line-height:1.5; }
.phase.dark h4, .phase.dark p{ color:#fff; }
.phase.dark .w{ color:#bdbdbd; }

[data-testid="stDataFrame"]{ border:1px solid var(--line); border-radius:6px; }
@media (max-width: 900px){ .mast .meta{ text-align:left; white-space:normal; } .kpi .v{ font-size:22px; } }
</style>
""",
    unsafe_allow_html=True,
)


# ════════════════════════════════════════════════════════════════════════════
# DATA LOADING
# ════════════════════════════════════════════════════════════════════════════
def _find(name):
    here = Path(__file__).resolve().parent
    for p in (here / name, here / "data" / name, Path.cwd() / name, Path.cwd() / "data" / name):
        if p.exists():
            return p
    return None


def _find_any(suffix, contains=""):
    """First file in the app folder with this extension (and text in its name)."""
    here = Path(__file__).resolve().parent
    hits = sorted(p for p in here.glob(f"*{suffix}") if contains.lower() in p.name.lower())
    return hits[0] if hits else None


def logo_data_uri():
    path = _find(LOGO_FILE) or _find_any(".png", "logo")
    if path is None:
        return None
    return f"data:image/png;base64,{base64.b64encode(path.read_bytes()).decode()}"


@st.cache_data(show_spinner=False)
def load_data(path_str):
    # Bank financials (PKR Bn)
    bank = pd.read_excel(path_str, sheet_name="Data")
    bank.columns = ["Year", "Bank", "Bank Type", "Advances", "Total Assets", "Deposits",
                    "Consumer Finance", "Card Income"]
    bank["Bank"] = bank["Bank"].str.strip()

    # Market & POS data, one row per year
    mkt = pd.read_excel(path_str, sheet_name="Credit_Cards_Issued")
    mkt.columns = ["Year", "Cards Issued", "Financing", "POS Machines", "POS Merchants", "POS Value",
                   "Debit Share", "Credit Share", "IRF Rate", "MDR Rate", "POS Txn Fee", "Outstanding"]
    mkt = mkt.set_index("Year")
    mkt["Credit Value"] = mkt["POS Value"] * mkt["Credit Share"] / 100
    mkt["Debit Value"] = mkt["POS Value"] * mkt["Debit Share"] / 100
    mkt["Avg Balance"] = mkt["Outstanding"] * 1e9 / mkt["Cards Issued"]
    mkt["Spend per Card"] = mkt["Credit Value"] * 1e9 / mkt["Cards Issued"]
    mkt["IRF Credit"] = mkt["Credit Value"] * mkt["IRF Rate"] / 100
    mkt["IRF Debit"] = mkt["Debit Value"] * mkt["IRF Rate"] / 100
    mkt["IRF per Card"] = mkt["IRF Credit"] * 1e9 / mkt["Cards Issued"]
    mkt["MDR Pool"] = mkt["POS Value"] * mkt["MDR Rate"] / 100
    mkt["Network Fee"] = mkt["POS Value"] * SCHEME_FEE / 100
    mkt["Acquirer Net"] = mkt["MDR Pool"] - mkt["IRF Credit"] - mkt["IRF Debit"] - mkt["Network Fee"]

    # Card products
    prod = pd.read_excel(path_str, sheet_name="Credit Card Products data ")
    prod = prod.loc[:, ~prod.columns.astype(str).str.startswith("Unnamed")]
    prod.columns = ["Bank", "Product", "Network", "Annual Fee", "Limit Min", "Limit Max",
                    "Markup", "Late Fee", "Min Payment"]
    prod = prod.dropna(subset=["Bank"]).copy()
    prod["Bank"] = prod["Bank"].str.strip()
    for c in ["Annual Fee", "Limit Min", "Limit Max", "Markup", "Late Fee", "Min Payment"]:
        prod[c] = pd.to_numeric(prod[c], errors="coerce")
    prod.loc[prod["Product"].str.contains("Saadiq", na=False), "Late Fee"] = 2000   # text in source
    prod["Has Card"] = prod["Product"] != "No Credit Card"
    return bank, mkt, prod


def cagr(start, end, years):
    if years <= 0 or pd.isna(start) or pd.isna(end) or start <= 0:
        return np.nan
    return ((end / start) ** (1 / years) - 1) * 100


# ════════════════════════════════════════════════════════════════════════════
# FORMATTING & UI HELPERS
# ════════════════════════════════════════════════════════════════════════════
def f_bn(v, dec=1):
    if v is None or pd.isna(v):
        return "—"
    return f"PKR {v / 1000:,.2f} Tn" if abs(v) >= 1000 else f"PKR {v:,.{dec}f} Bn"


def f_pkr(v):
    if v is None or pd.isna(v):
        return "—"
    return f"PKR {v / 1000:,.1f}k" if abs(v) >= 1000 else f"PKR {v:,.0f}"


def f_pct(v, dec=1, sign=False):
    if v is None or pd.isna(v):
        return "—"
    v = v + (1e-9 if v >= 0 else -1e-9)
    return f"{v:+,.{dec}f}%" if sign else f"{v:,.{dec}f}%"


def f_num(v, scale=1, dec=0, unit=""):
    if v is None or pd.isna(v):
        return "—"
    return f"{v / scale:,.{dec}f}{unit}"


def delta(v, ref="", unit="%"):
    if v is None or pd.isna(v):
        return "<span>No prior-year comparison</span>"
    cls, arrow = ("up", "▲") if v >= 0 else ("dn", "▼")
    return f"<span class='{cls}'>{arrow} {abs(v):,.1f}{unit}</span> {ref}"


def kpi(label, value, foot="", small=False, dark=False):
    st.markdown(
        f"<div class='kpi{' dark' if dark else ''}'><div class='l'>{label}</div>"
        f"<div class='v{' sm' if small else ''}'>{value}</div><div class='d'>{foot}</div></div>",
        unsafe_allow_html=True,
    )


def section(title, sub=""):
    st.markdown(f"<div class='sec'><div class='h'>{title}</div><div class='s'>{sub}</div></div>",
                unsafe_allow_html=True)


def note(html):
    st.markdown(f"<div class='note'>{html}</div>", unsafe_allow_html=True)


def insights(items):
    st.markdown("<ul class='ins'>" + "".join(f"<li>{i}</li>" for i in items) + "</ul>", unsafe_allow_html=True)


def plot(fig):
    cfg = {"displayModeBar": False, "responsive": True}
    if ST_VER >= (1, 46):
        st.plotly_chart(fig, width="stretch", config=cfg)
    else:
        st.plotly_chart(fig, use_container_width=True, config=cfg)


def show_fig(fig, title, sub="", height=None):
    with st.container(border=True, **({"height": height} if height else {})):
        st.markdown(f"<div class='ct'>{title}</div>" + (f"<div class='cs'>{sub}</div>" if sub else ""),
                    unsafe_allow_html=True)
        plot(fig)


def show_table(df, column_config=None, height=None, hide_index=True):
    kw = dict(hide_index=hide_index, column_config=column_config or {})
    if height:
        kw["height"] = height
    if ST_VER >= (1, 46):
        st.dataframe(df, width="stretch", **kw)
    else:
        st.dataframe(df, use_container_width=True, **kw)


def style(fig, height=360, legend=True, ysuffix="", xsuffix="", ytitle=None, xtitle=None):
    fig.update_layout(
        template="none",
        height=height,
        font=dict(family=FONT, size=12, color="#1f1f1f"),
        paper_bgcolor="white",
        plot_bgcolor="white",
        margin=dict(l=8, r=16, t=36 if legend else 12, b=8),
        showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.0, x=0, xanchor="left",
                    title=None, font=dict(size=11.5), bgcolor="rgba(0,0,0,0)"),
        hoverlabel=dict(bgcolor="white", bordercolor="#000", font=dict(family=FONT, size=12, color="#000")),
        bargap=0.28,
    )
    fig.update_xaxes(showgrid=False, linecolor="#9e9e9e", tickcolor="#9e9e9e", ticks="outside",
                     ticklen=4, ticksuffix=xsuffix, title=xtitle, title_font=dict(size=12, color="#555"),
                     automargin=True)
    fig.update_yaxes(showgrid=True, gridcolor="#ececec", zeroline=False, linecolor="#9e9e9e",
                     ticksuffix=ysuffix, title=ytitle, title_font=dict(size=12, color="#555"), automargin=True)
    return fig


def hbar(df, x, y, height=None, fmt=",.1f", suffix="", highlight=None, prefix=""):
    """Horizontal bar, largest on top. Bars in `highlight` are black, the rest grey."""
    df = df.iloc[::-1]
    colors = [HILITE if (highlight is None or n in highlight) else MUTED for n in df[y]]
    fig = go.Figure(go.Bar(
        x=df[x], y=df[y], orientation="h", marker_color=colors,
        text=[f"{prefix}{v:{fmt}}{suffix}" if pd.notna(v) else "" for v in df[x]],
        textposition="outside", cliponaxis=False, textfont=dict(size=11.5, color="#1f1f1f"),
        hovertemplate=f"<b>%{{y}}</b><br>{prefix}%{{x:{fmt}}}{suffix}<extra></extra>",
    ))
    style(fig, height=height or max(260, 30 * len(df) + 60), legend=False, xsuffix=suffix)
    xmax = pd.to_numeric(df[x], errors="coerce").max()
    xmin = min(0, pd.to_numeric(df[x], errors="coerce").min())
    rng = [xmin * 1.25, xmax * 1.22] if pd.notna(xmax) and xmax > 0 else None
    fig.update_xaxes(showgrid=True, gridcolor="#f0f0f0", showticklabels=False, ticks="", range=rng)
    fig.update_yaxes(showgrid=False, ticks="", linecolor="#ffffff")
    return fig


def card(title, sub, height):
    """Bordered card with a fixed height and a title."""
    box = st.container(border=True, height=height)
    box.markdown(f"<div class='ct'>{title}</div><div class='cs'>{sub}</div>", unsafe_allow_html=True)
    return box


# ════════════════════════════════════════════════════════════════════════════
# LOAD
# ════════════════════════════════════════════════════════════════════════════
data_path = _find(DATA_FILE) or _find_any(".xlsx", "credit")
if data_path is None:
    st.error(f"Data file not found. Place {DATA_FILE} in the same folder as app.py.")
    st.stop()

BANK_ALL, MKT, PROD_ALL = load_data(str(data_path))
YEARS = sorted(MKT.index.tolist())                       # market data: 2020–2026
BANK_YEARS = sorted(BANK_ALL["Year"].unique().tolist())  # bank data: 2020–2025
ALL_TYPES = sorted(BANK_ALL["Bank Type"].unique().tolist())

CARDS = PROD_ALL[PROD_ALL["Has Card"]]
RETAIL = CARDS[CARDS["Bank"] != CORPORATE_ONLY].copy()
ISSUERS = set(CARDS["Bank"])
NO_CARD_BANKS = set(PROD_ALL.loc[~PROD_ALL["Has Card"], "Bank"])

# ════════════════════════════════════════════════════════════════════════════
# SIDEBAR — navigation + filters
# ════════════════════════════════════════════════════════════════════════════
PAGES = ["Executive overview", "Market & payments", "Banks & competition", "Fee economics", "DRB proposal"]


def reset_filters():
    for k in [k for k in st.session_state if str(k).startswith("f_")]:
        del st.session_state[k]


with st.sidebar:
    LOGO_URI = logo_data_uri()
    if LOGO_URI:
        st.markdown(f"<div class='sb-logo'><img src='{LOGO_URI}' alt='Future Technologies'></div>",
                    unsafe_allow_html=True)
    st.markdown("<div class='sb-brand'><div class='t1'>Credit Card<br>Business Model</div>"
                "<div class='t2'>Pakistan market analysis and a card proposal for a Digital Retail Bank</div></div>",
                unsafe_allow_html=True)
    page = st.radio("Dashboard", PAGES, label_visibility="collapsed", key="nav")

    st.markdown("<div class='sb-sec'>Filters</div>", unsafe_allow_html=True)

    st.markdown("<div class='sb-h'>Years</div>", unsafe_allow_html=True)
    if HAS_PILLS:
        sel_years = st.pills("Years", YEARS, selection_mode="multi", default=YEARS, key="f_years",
                             label_visibility="collapsed")
    else:
        sel_years = st.multiselect("Years", YEARS, default=YEARS, key="f_years", label_visibility="collapsed")
    SEL_YEARS = sorted(sel_years) if sel_years else [YEARS[-1]]
    year = SEL_YEARS[-1]                    # snapshot year (latest selected)
    p0, p1 = SEL_YEARS[0], SEL_YEARS[-1]    # growth period (first → last selected)
    # bank data stops at 2025, so bank pages use the latest selected year that exists there
    bank_sel = [y for y in SEL_YEARS if y in BANK_YEARS] or [BANK_YEARS[-1]]
    byear, b0 = bank_sel[-1], bank_sel[0]
    st.caption(f"Snapshot: {year} · Trend: {p0}–{p1}" if p1 > p0 else f"Snapshot: {year}")

    with st.expander("Bank types", expanded=False):
        if HAS_PILLS:
            sel_types = st.pills("Bank types", ALL_TYPES, selection_mode="multi", default=ALL_TYPES,
                                 key="f_types", format_func=lambda v: SHORT_TYPE.get(v, v),
                                 label_visibility="collapsed")
        else:
            sel_types = st.multiselect("Bank types", ALL_TYPES, default=ALL_TYPES, key="f_types",
                                       format_func=lambda v: SHORT_TYPE.get(v, v), label_visibility="collapsed")
        sel_types = list(sel_types or [])
        st.caption(f"{len(sel_types)} of {len(ALL_TYPES)} selected · applies to bank pages")

    st.button("Reset filters", key="reset_btn", on_click=reset_filters,
              **({"width": "stretch"} if ST_VER >= (1, 46) else {"use_container_width": True}))

    # References — edit to match your sources
    REFERENCES = [
        ("State Bank of Pakistan", "2020–2026", "Payment systems review: cards, POS and e-commerce", "SBP"),
        ("State Bank of Pakistan", "2020–2025", "Banking statistics and consumer finance data", "SBP"),
        ("Individual banks", "2025–2026", "Schedule of charges and credit-card product pages", "Bank websites"),
        ("Individual banks", "2020–2025", "Annual reports and financial statements", "Bank websites"),
    ]
    st.markdown("<div class='sb-sec'>References</div>", unsafe_allow_html=True)
    st.markdown(
        "<ul class='sb-ref'>"
        + "".join(f"<li>{a}. ({y}). <i>{t}</i>. {p}.</li>" for a, y, t, p in REFERENCES)
        + "</ul>",
        unsafe_allow_html=True,
    )

if not sel_types:
    st.warning("Select at least one bank type in the sidebar to populate the dashboard.")
    st.stop()

BANK = BANK_ALL[BANK_ALL["Bank Type"].isin(sel_types)].copy()
BY = BANK[BANK["Year"] == byear].copy()
BY["Issues credit card"] = BY["Bank"].isin(ISSUERS)
M = MKT.loc[SEL_YEARS]
N = p1 - p0

# ════════════════════════════════════════════════════════════════════════════
# MASTHEAD
# ════════════════════════════════════════════════════════════════════════════
st.markdown(
    f"<div class='mast'><div><div class='ttl'>{page}</div>"
    f"<div class='sub'>Credit card business model for a Digital Retail Bank · Pakistan market</div></div>"
    f"<div class='meta'><span class='lbl'>Coverage:</span> {BY['Bank'].nunique()} Banks"
    f"<span class='sep'>|</span>{len(RETAIL)} Card Products"
    f"<span class='sep'>|</span>"
    f"{f'{p0}–{p1} Trend Analysis' if p1 > p0 else f'{year} Snapshot'}</div></div>",
    unsafe_allow_html=True,
)


# ════════════════════════════════════════════════════════════════════════════
# SHARED CHART BUILDERS
# ════════════════════════════════════════════════════════════════════════════
def market_growth_fig(height=360):
    """Cards issued (bars, right axis) with outstanding and financing (lines)."""
    # bars on the first axis and lines on the overlaying axis, so the lines are drawn on top
    fig = go.Figure()
    fig.add_bar(x=M.index, y=M["Cards Issued"] / 1e6, name="Cards issued (m)", marker_color="#e3e3e3",
                hovertemplate="<b>%{x}</b><br>Cards: %{y:.2f} m<extra></extra>")
    fig.add_scatter(x=M.index, y=M["Outstanding"], name="Outstanding (PKR Bn)", mode="lines+markers",
                    line=dict(color="#000", width=3), marker=dict(size=8), yaxis="y2",
                    hovertemplate="<b>%{x}</b><br>Outstanding: PKR %{y:,.1f} Bn<extra></extra>")
    fig.add_scatter(x=M.index, y=M["Financing"], name="Financing (PKR Bn)", mode="lines+markers",
                    line=dict(color="#6b6b6b", width=2.5, dash="dash"), marker=dict(size=7), yaxis="y2",
                    hovertemplate="<b>%{x}</b><br>Financing: PKR %{y:,.1f} Bn<extra></extra>")
    style(fig, height=height)

    # both axes get 5 equal steps, so the gridlines line up
    pkr_top = np.ceil(max(M["Outstanding"].max(), M["Financing"].max()) * 1.1 / 50) * 50
    card_top = np.ceil(M["Cards Issued"].max() / 1e6 * 1.1)
    fig.update_layout(
        margin=dict(l=70, r=70, t=36, b=8),
        yaxis=dict(side="right", range=[0, card_top], dtick=card_top / 5, tickformat=".1f",
                   showgrid=False, title="Cards issued (m)", automargin=False),
        yaxis2=dict(overlaying="y", side="left", range=[0, pkr_top], dtick=pkr_top / 5, tickformat=",.0f",
                    showgrid=True, gridcolor="#ececec", title="PKR Bn", automargin=False,
                    title_font=dict(size=12, color="#555"), tickfont=dict(size=12, color="#1f1f1f")),
    )
    fig.update_xaxes(dtick=1)
    return fig


def pos_split_fig(height=360):
    fig = go.Figure()
    fig.add_bar(x=M.index, y=M["Credit Value"], name="Credit card", marker_color=HILITE,
                hovertemplate="<b>%{x}</b><br>Credit: PKR %{y:,.0f} Bn<extra></extra>")
    fig.add_bar(x=M.index, y=M["Debit Value"], name="Debit card", marker_color=MUTED,
                hovertemplate="<b>%{x}</b><br>Debit: PKR %{y:,.0f} Bn<extra></extra>")
    style(fig, height=height, ytitle="PKR Bn")
    fig.update_layout(barmode="stack")
    fig.update_xaxes(dtick=1)
    return fig


def share_lines_fig(height=340):
    fig = go.Figure()
    fig.add_scatter(x=M.index, y=M["Credit Share"], name="Credit card", mode="lines+markers+text",
                    text=[f"{v:.1f}%" for v in M["Credit Share"]], textposition="bottom center",
                    line=dict(color="#000", width=3), marker=dict(size=8))
    fig.add_scatter(x=M.index, y=M["Debit Share"], name="Debit card", mode="lines+markers+text",
                    text=[f"{v:.1f}%" for v in M["Debit Share"]], textposition="top center",
                    line=dict(color="#8f8f8f", width=3, dash="dash"), marker=dict(size=8))
    style(fig, height=height, ysuffix="%")
    fig.update_yaxes(range=[20, 80])
    fig.update_xaxes(dtick=1)
    return fig


def markup_compare(with_drb=False):
    mk = RETAIL.groupby("Bank")["Markup"].max().dropna().rename("Markup").to_frame()
    if with_drb:
        mk.loc[DRB_NAME] = DRB_MARKUP
    return mk.sort_values("Markup", ascending=False).reset_index().rename(columns={"index": "Bank"})


def entry_fee_compare(with_drb=False):
    fee = RETAIL[RETAIL["Annual Fee"] > 0].groupby("Bank")["Annual Fee"].min().rename("Entry Fee").to_frame()
    if with_drb:
        fee.loc[DRB_NAME] = DRB_ENTRY_FEE
    return fee.sort_values("Entry Fee", ascending=False).reset_index().rename(columns={"index": "Bank"})


# ════════════════════════════════════════════════════════════════════════════
# DOWNLOAD BUTTONS + INSIGHTS
# ════════════════════════════════════════════════════════════════════════════
def notebook_download_button():
    nb_path = _find(NOTEBOOK_FILE) or _find_any(".ipynb")
    if nb_path is None:
        st.button("Download data processing file (.ipynb)", key="nb_btn", type="primary", disabled=True,
                  help="Place your analysis notebook (.ipynb) in the same folder as app.py")
        return
    st.download_button("Download data processing file (.ipynb)", data=nb_path.read_bytes(),
                       file_name=nb_path.name, mime="application/x-ipynb+json", key="nb_btn", type="primary")


def pdf_download_button():
    pdf_path = _find(REPORT_PDF) or _find_any(".pdf")
    if pdf_path is None:
        st.button("Download PDF report", key="pdf_btn", type="primary", disabled=True,
                  help=f"Place {REPORT_PDF} in the same folder as app.py")
        return
    st.download_button("Download PDF report", data=pdf_path.read_bytes(), file_name=pdf_path.name,
                       mime="application/pdf", key="pdf_btn", type="primary")


def insights_button():
    """Shows / hides the written Dashboard Insights (index.html)."""
    if "show_insights" not in st.session_state:
        st.session_state["show_insights"] = False
    label = "Hide dashboard insights" if st.session_state["show_insights"] else "Dashboard insights"

    try:
        row = st.container(horizontal=True, gap="small")          # Streamlit 1.48+
        b1 = b2 = b3 = row
    except TypeError:
        b1, b2, b3, _ = st.columns([1, 1, 1.3, 4], gap="small")
    with b1:
        clicked = st.button(label, key="insights_btn", type="primary")
    with b2:
        pdf_download_button()
    with b3:
        notebook_download_button()
    if clicked:
        st.session_state["show_insights"] = not st.session_state["show_insights"]
        st.rerun()

    if st.session_state["show_insights"]:
        html_path = _find("index.html")
        if html_path is None:
            note("<b>index.html</b> not found. Place it in the same folder as app.py.")
        else:
            with st.container(border=True):
                html_text = html_path.read_text(encoding="utf-8")
                if LOGO_URI:                       # the iframe can't read local files, so embed the logo
                    html_text = html_text.replace(f'src="{LOGO_FILE}"', f'src="{LOGO_URI}"')
                if hasattr(st, "iframe"):
                    st.iframe(html_text, height=900)
                else:
                    components.html(html_text, height=900, scrolling=True)
        st.write("")


# ════════════════════════════════════════════════════════════════════════════
# PAGE 1 — EXECUTIVE OVERVIEW
# ════════════════════════════════════════════════════════════════════════════
def page_overview():
    insights_button()

    r = MKT.loc[year]
    prev = MKT.loc[year - 1] if (year - 1) in MKT.index else None
    cards_yoy = (r["Cards Issued"] / prev["Cards Issued"] - 1) * 100 if prev is not None else np.nan
    os_yoy = (r["Outstanding"] / prev["Outstanding"] - 1) * 100 if prev is not None else np.nan
    os_cagr = cagr(MKT.loc[p0, "Outstanding"], r["Outstanding"], N)
    inc = BY["Card Income"].sum()

    c = st.columns(5, gap="small")
    with c[0]:
        kpi(f"Outstanding balance {year}", f_bn(r["Outstanding"]), delta(os_yoy, f"vs {year - 1}"), dark=True)
    with c[1]:
        kpi(f"Credit cards issued {year}", f_num(r["Cards Issued"], 1e6, 2, " m"), delta(cards_yoy, f"vs {year - 1}"))
    with c[2]:
        kpi(f"Balance CAGR {p0}–{p1}", f_pct(os_cagr) if N else "—", "Outstanding, nominal")
    with c[3]:
        kpi(f"Credit share of POS value {year}", f_pct(r["Credit Share"]), f"PKR {r['Credit Value']:,.0f} Bn on credit cards")
    with c[4]:
        kpi(f"Card-related income {byear}", f_bn(inc), "Debit + credit, in-scope banks")

    section("Market at a glance", f"{p0}–{p1}")
    l, rr = st.columns([1.2, 1], gap="medium")
    with l:
        show_fig(market_growth_fig(), "Credit card market growth", "Outstanding and financing (PKR Bn), cards issued (m)")
    with rr:
        show_fig(pos_split_fig(), "POS value by card type", "PKR Bn, stacked")

    section("Key findings")
    a, b = MKT.loc[p0], MKT.loc[p1]
    top = BY.sort_values("Card Income", ascending=False).iloc[0] if len(BY) else None
    insights([
        f"Outstanding balances grew from <b>{f_bn(a['Outstanding'])}</b> to <b>{f_bn(b['Outstanding'])}</b> "
        f"while cards issued went from <b>{a['Cards Issued'] / 1e6:.2f} m</b> to <b>{b['Cards Issued'] / 1e6:.2f} m</b>: "
        "the market is growing faster in value than in number of cards.",
        f"Credit-card POS spend rose to <b>{f_bn(b['Credit Value'], 0)}</b>, but debit grew faster, so credit's share "
        f"moved from <b>{f_pct(a['Credit Share'])}</b> to <b>{f_pct(b['Credit Share'])}</b>.",
        (f"<b>{top['Bank']}</b> earns the most card-related income ({f_bn(top['Card Income'])} in {byear}). "
         if top is not None else "")
        + f"Only <b>{RETAIL['Bank'].nunique()}</b> banks offer retail credit cards, while "
          f"<b>{len(NO_CARD_BANKS)}</b> banks offer none.",
        f"Most banks charge <b>42–45%</b> annual markup (median <b>{RETAIL['Markup'].median():.0f}%</b>); "
        "markup on revolving balances is the main profit pool.",
        f"<b>Proposal:</b> DRB launches a three-tier card at <b>{DRB_MARKUP:.0f}%</b> markup and a "
        f"<b>PKR {DRB_ENTRY_FEE:,.0f}</b> entry fee, cheaper than most issuers.",
    ])


# ════════════════════════════════════════════════════════════════════════════
# PAGE 2 — MARKET & PAYMENTS
# ════════════════════════════════════════════════════════════════════════════
def page_market():
    r = MKT.loc[year]
    c = st.columns(4, gap="small")
    with c[0]:
        kpi(f"POS machines {year}", f_num(r["POS Machines"]),
            f"CAGR {f_pct(cagr(MKT.loc[p0, 'POS Machines'], r['POS Machines'], N))}" if N else "", dark=True)
    with c[1]:
        kpi(f"POS-enabled merchants {year}", f_num(r["POS Merchants"]),
            "Not reported for this year" if pd.isna(r["POS Merchants"]) else "Merchants accepting cards")
    with c[2]:
        kpi(f"POS transaction value {year}", f_bn(r["POS Value"]),
            f"CAGR {f_pct(cagr(MKT.loc[p0, 'POS Value'], r['POS Value'], N))}" if N else "")
    with c[3]:
        kpi(f"Average balance per card {year}", f_pkr(r["Avg Balance"]), f"Spend per card {f_pkr(r['Spend per Card'])}")

    H = 470
    section("Card market", f"{p0}–{p1}")
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        with card("Credit cards issued", "Million cards", H):
            fig = go.Figure(go.Bar(x=M.index, y=M["Cards Issued"] / 1e6, marker_color=HILITE,
                                   text=[f"{v:.2f}" for v in M["Cards Issued"] / 1e6], textposition="outside",
                                   cliponaxis=False))
            style(fig, height=380, legend=False, ytitle="Million")
            fig.update_xaxes(dtick=1)
            plot(fig)
    with rr:
        with card("Balance vs spend per card", "PKR thousand", H):
            fig = go.Figure()
            fig.add_bar(x=M.index, y=M["Spend per Card"] / 1000, name="POS spend per card", marker_color=MUTED)
            fig.add_bar(x=M.index, y=M["Avg Balance"] / 1000, name="Average balance", marker_color=HILITE)
            style(fig, height=380, ytitle="PKR k")
            fig.update_xaxes(dtick=1)
            plot(fig)

    section("Payment ecosystem", "POS acceptance and debit vs credit")
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        with card("POS machines and merchants", "Merchants not reported before 2023", H):
            fig = go.Figure()
            fig.add_bar(x=M.index, y=M["POS Machines"], name="POS machines", marker_color=HILITE)
            fig.add_bar(x=M.index, y=M["POS Merchants"], name="POS-enabled merchants", marker_color=MUTED)
            style(fig, height=380)
            fig.update_xaxes(dtick=1)
            plot(fig)
    with rr:
        with card("Share of POS value", "% of total, credit vs debit", H):
            plot(share_lines_fig(height=380))

    with st.expander("Market data table"):
        t = M[["Cards Issued", "Financing", "Outstanding", "POS Machines", "POS Merchants", "POS Value",
               "Credit Share", "Debit Share", "Avg Balance", "Spend per Card"]].round(2).reset_index()
        show_table(t)


# ════════════════════════════════════════════════════════════════════════════
# PAGE 3 — BANKS & COMPETITION
# ════════════════════════════════════════════════════════════════════════════
def page_banks():
    ranked = BY.sort_values("Card Income", ascending=False).reset_index(drop=True)
    total = ranked["Card Income"].sum()
    ranked["Share (%)"] = ranked["Card Income"] / total * 100 if total else np.nan
    inc0 = BANK[BANK["Year"] == b0]["Card Income"].sum()

    c = st.columns(4, gap="small")
    with c[0]:
        kpi(f"Card-related income {byear}", f_bn(total),
            f"CAGR {f_pct(cagr(inc0, total, byear - b0))} since {b0}" if byear > b0 else "", dark=True)
    with c[1]:
        kpi(f"Largest earner {byear}", ranked.iloc[0]["Bank"] if len(ranked) else "—",
            f_bn(ranked.iloc[0]["Card Income"]) if len(ranked) else "", small=True)
    with c[2]:
        kpi("Retail credit-card issuers", f"{RETAIL['Bank'].nunique()}", f"{len(RETAIL)} card products")
    with c[3]:
        kpi("Banks with no credit card", f"{len(NO_CARD_BANKS)}", "Untapped customer base")

    section("Who earns card income", f"{byear}")
    sl, _ = st.columns([1, 1], gap="medium")
    with sl:
        n = st.slider("Banks to show", 5, 20, 12, key="f_topn")
    top = ranked.head(n)
    h = max(300, 30 * n + 60)
    row_h = h + 90

    l, rr = st.columns([1, 1], gap="medium")
    with l:
        with card(f"Top {n} banks by card-related income", "PKR Bn · black = issues credit cards, grey = no credit card", row_h):
            plot(hbar(top, "Card Income", "Bank", highlight=top.loc[top["Issues credit card"], "Bank"].tolist(),
                      height=h))
    with rr:
        bt = BY.groupby("Bank Type")["Card Income"].sum()
        bt = bt[bt > 0].sort_values(ascending=False)
        with card("Card income by bank type", f"Share of {byear} total", row_h):
            fig = go.Figure(go.Pie(labels=[SHORT_TYPE.get(i, i) for i in bt.index], values=bt.values,
                                   hole=0.45, textinfo="percent", sort=False,
                                   marker=dict(colors=GREYS[:len(bt)], line=dict(color="#fff", width=1))))
            style(fig, height=h)
            fig.update_layout(margin=dict(l=50, r=50, t=50, b=20))
            plot(fig)

    section("Card products", "Retail credit cards offered by each bank")
    comp = RETAIL.groupby("Bank").agg(
        Products=("Product", "count"),
        Network=("Network", lambda x: ", ".join(sorted(set(x)))),
        Fee_min=("Annual Fee", "min"), Fee_max=("Annual Fee", "max"),
        Markup=("Markup", "max"), Late_fee=("Late Fee", "max"), Min_pay=("Min Payment", "max"),
    ).sort_values("Markup").reset_index()
    show_table(comp, column_config={
        "Fee_min": st.column_config.NumberColumn("Fee from (PKR)", format="%,.0f"),
        "Fee_max": st.column_config.NumberColumn("Fee to (PKR)", format="%,.0f"),
        "Markup": st.column_config.NumberColumn("Markup (%)", format="%.2f"),
        "Late_fee": st.column_config.NumberColumn("Late fee (PKR)", format="%,.0f"),
        "Min_pay": st.column_config.NumberColumn("Min. payment (%)", format="%.0f"),
    })
    note(f"<b>Note:</b> {CORPORATE_ONLY} offers corporate cards only and is excluded. "
         "Blank cells = not published by the bank.")

    H = 520
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        mk = markup_compare()
        med = RETAIL["Markup"].median()
        with card("Annual markup by bank", f"% p.a., highest rate per bank · dashed line = median {med:.0f}%", H):
            fig = hbar(mk, "Markup", "Bank", fmt=".4g", suffix="%",
                       highlight=mk.loc[mk["Markup"] < med, "Bank"].tolist(), height=430)
            fig.add_vline(x=med, line_dash="dash", line_color="#6b6b6b")
            plot(fig)
    with rr:
        net = RETAIL["Network"].value_counts()
        net["No credit card"] = len(NO_CARD_BANKS)
        with card("Card network mix", "Card products by network, plus banks with no credit card", H):
            fig = go.Figure(go.Pie(labels=net.index, values=net.values, hole=0.45, textinfo="percent", sort=False,
                                   marker=dict(colors=["#000000", "#3a3a3a", "#666666", "#8f8f8f", "#dadada"],
                                               line=dict(color="#fff", width=1))))
            style(fig, height=430)
            fig.update_layout(margin=dict(l=50, r=50, t=50, b=20))
            plot(fig)

    with st.expander(f"All banks, {byear}"):
        show_table(ranked[["Bank", "Bank Type", "Issues credit card", "Card Income", "Share (%)",
                           "Consumer Finance", "Advances", "Deposits", "Total Assets"]].round(2), height=420)


# ════════════════════════════════════════════════════════════════════════════
# PAGE 4 — FEE ECONOMICS
# ════════════════════════════════════════════════════════════════════════════
def page_fees():
    r = MKT.loc[year]
    c = st.columns(4, gap="small")
    with c[0]:
        kpi(f"Interchange to credit issuers {year}", f_bn(r["IRF Credit"]), f"IRF rate {f_pct(r['IRF Rate'])}",
            dark=True)
    with c[1]:
        kpi(f"Interchange per credit card {year}", f_pkr(r["IRF per Card"]), "Per card, per year")
    with c[2]:
        kpi(f"MDR paid by merchants {year}", f_bn(r["MDR Pool"]), f"MDR rate {f_pct(r['MDR Rate'])}")
    with c[3]:
        kpi("Median markup", f_pct(RETAIL["Markup"].median(), 0), "Annual, on revolving balances")

    H = 470
    section("Interchange and merchant fees", f"{p0}–{p1}")
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        with card("Interchange revenue to issuers", "PKR Bn · POS value × IRF rate", H):
            fig = go.Figure()
            fig.add_bar(x=M.index, y=M["IRF Credit"], name="Credit card", marker_color=HILITE)
            fig.add_bar(x=M.index, y=M["IRF Debit"], name="Debit card", marker_color=MUTED)
            style(fig, height=380, ytitle="PKR Bn")
            fig.update_layout(barmode="stack")
            fig.update_xaxes(dtick=1)
            plot(fig)
    with rr:
        with card("Who earns the MDR", f"PKR Bn · network fee assumed at {SCHEME_FEE}% of value", H):
            fig = go.Figure()
            fig.add_bar(x=M.index, y=M["Acquirer Net"], name="Acquirer", marker_color=HILITE)
            fig.add_bar(x=M.index, y=M["IRF Credit"] + M["IRF Debit"], name="Issuer (IRF)", marker_color="#8f8f8f")
            fig.add_bar(x=M.index, y=M["Network Fee"], name="Visa / Mastercard", marker_color="#dadada")
            style(fig, height=380, ytitle="PKR Bn")
            fig.update_layout(barmode="stack")
            fig.update_xaxes(dtick=1)
            plot(fig)

    split = pd.DataFrame({
        "Part of a PKR 100 card sale": ["Merchant Discount Rate (merchant pays)", "Interchange → card issuer",
                                        "Visa / Mastercard (assumed)", "Acquirer gross margin"],
        f"PKR ({year})": [r["MDR Rate"], r["IRF Rate"], SCHEME_FEE, r["MDR Rate"] - r["IRF Rate"] - SCHEME_FEE],
    })
    show_table(split, column_config={f"PKR ({year})": st.column_config.NumberColumn(format="%.2f")})

    section("Revolving balances", "Pricing that drives markup income")
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        mp = RETAIL["Min Payment"].value_counts().sort_index()
        with card("Minimum payment required", "Number of card products · blank = not published", H):
            fig = go.Figure(go.Bar(x=[f"{v:.0f}%" for v in mp.index], y=mp.values,
                                   marker_color=[HILITE if v == mp.idxmax() else MUTED for v in mp.index],
                                   text=mp.values, textposition="outside", cliponaxis=False))
            style(fig, height=380, legend=False, ytitle="Products")
            fig.update_xaxes(type="category", title="Minimum payment (% of balance)")
            plot(fig)
    with rr:
        lf = RETAIL.groupby("Bank")["Late Fee"].max().dropna().sort_values(ascending=False).reset_index()
        with card("Late payment fee by bank", "PKR, highest per bank", H):
            plot(hbar(lf, "Late Fee", "Bank", fmt=",.0f", height=380, highlight=[]))

    insights([
        f"Interchange is earned on every swipe with no lending risk: about <b>{f_pkr(r['IRF per Card'])}</b> per credit "
        f"card in {year}, enough to fund a small rewards programme.",
        f"Merchants paid <b>{f_bn(r['MDR Pool'])}</b> in MDR in {year}; acquirers keep the largest part.",
        f"Most products require a <b>{RETAIL['Min Payment'].mode()[0]:.0f}%</b> minimum payment; Bank Alfalah and "
        "Standard Chartered ask for 1%, which stretches balances and markup income but raises risk.",
    ])


# ════════════════════════════════════════════════════════════════════════════
# PAGE 5 — DRB PROPOSAL
# ════════════════════════════════════════════════════════════════════════════
def page_drb():
    mk = markup_compare()
    fee = entry_fee_compare()
    c = st.columns(4, gap="small")
    with c[0]:
        kpi("DRB markup", f_pct(DRB_MARKUP, 0), f"Market median {RETAIL['Markup'].median():.0f}%", dark=True)
    with c[1]:
        kpi("Cheaper markup than", f"{(mk['Markup'] > DRB_MARKUP).sum()} of {len(mk)}", "card-issuing banks")
    with c[2]:
        kpi("DRB Classic annual fee", f"PKR {DRB_ENTRY_FEE:,.0f}", f"Market median entry fee PKR {fee['Entry Fee'].median():,.0f}")
    with c[3]:
        kpi("Lower entry fee than", f"{(fee['Entry Fee'] > DRB_ENTRY_FEE).sum()} of {len(fee)}", "card-issuing banks")

    section("Proposed product", "Three tiers, one markup rate")
    cols = st.columns(3, gap="small")
    for i, (col, row) in enumerate(zip(cols, DRB_TIERS.itertuples(index=False))):
        with col:
            st.markdown(
                f"<div class='phase{' dark' if i == 0 else ''}'><span class='n'>{i + 1}</span>"
                f"<div class='w'>Limit PKR {row[1]}</div><h4>DRB {row[0]}</h4>"
                f"<p>Annual fee <b>PKR {row[2]:,.0f}</b> · markup <b>{row[3]}%</b> · minimum payment <b>{row[4]}%</b> · "
                f"late fee PKR {row[5]:,.0f}<br>{row[6]}</p></div>",
                unsafe_allow_html=True)

    section("Pricing vs market", "DRB in black, other banks in grey")
    H = 520
    l, rr = st.columns([1, 1], gap="medium")
    with l:
        d = markup_compare(with_drb=True)
        with card("Annual markup", "% p.a., highest rate per bank", H):
            plot(hbar(d, "Markup", "Bank", fmt=".4g", suffix="%", highlight=[DRB_NAME], height=440))
    with rr:
        d = entry_fee_compare(with_drb=True)
        with card("Entry-level annual fee", "PKR, cheapest paid card per bank", H):
            plot(hbar(d, "Entry Fee", "Bank", fmt=",.0f", highlight=[DRB_NAME], height=440))

    compare = pd.DataFrame({
        "Item": ["Markup (% p.a.)", "Entry annual fee (PKR)", "Late fee (PKR)", "Minimum payment (%)"],
        "Market low": [RETAIL["Markup"].min(), fee["Entry Fee"].min(), RETAIL["Late Fee"].min(),
                       RETAIL["Min Payment"].min()],
        "Market median": [RETAIL["Markup"].median(), fee["Entry Fee"].median(), RETAIL["Late Fee"].median(),
                          RETAIL["Min Payment"].mode()[0]],
        "Market high": [RETAIL["Markup"].max(), fee["Entry Fee"].max(), RETAIL["Late Fee"].max(),
                        RETAIL["Min Payment"].max()],
        "DRB": [DRB_MARKUP, DRB_ENTRY_FEE, DRB_LATE_FEE, DRB_MIN_PAY],
    })
    show_table(compare, column_config={k: st.column_config.NumberColumn(format="%,.2f")
                                       for k in ["Market low", "Market median", "Market high", "DRB"]})
    note("<b>Note:</b> Minimum payment median shows the most common value. DRB pricing is a proposal, not data.")

    section("Revenue model", "Where a DRB card earns, based on market data")
    r = MKT.loc[year]
    streams = pd.DataFrame({
        "Revenue stream": ["Markup on revolving balance", "Interchange (IRF)", "Annual fee", "Late payment fee"],
        "DRB rate": [f"{DRB_MARKUP:.0f}% p.a.", f"{r['IRF Rate']:.1f}% of spend", f"PKR {DRB_ENTRY_FEE:,.0f}+",
                     f"PKR {DRB_LATE_FEE:,.0f}"],
        "Market driver": [f"Average balance {f_pkr(r['Avg Balance'])} per card ({year})",
                          f"Spend {f_pkr(r['Spend per Card'])} per card ({year})",
                          "Waived above a spend threshold to drive usage",
                          "Charged when the minimum payment is missed"],
        "Risk": ["Credit risk and funding cost", "None (paid per swipe)", "Lost if waived", "Customer complaints"],
    })
    show_table(streams)

    section("Launch roadmap")
    phases = [
        ("1", "Year 1", "DRB Classic", "Pre-approved cards for DRB's own salaried and deposit customers, "
         "fully applied for and managed in the app.", True),
        ("2", "Year 2", "Gold, Platinum & instalments", "Higher tiers, 0% instalment plans and rewards "
         "once repayment data builds up.", False),
        ("3", "Year 3", "Islamic card", f"An Ujrah-based card: {len(NO_CARD_BANKS)} banks, including large Islamic "
         "banks, offer no credit card today.", False),
    ]
    cols = st.columns(3, gap="small")
    for col, (n, w, h, p, dark) in zip(cols, phases):
        with col:
            st.markdown(f"<div class='phase{' dark' if dark else ''}'><span class='n'>{n}</span>"
                        f"<div class='w'>{w}</div><h4>{h}</h4><p>{p}</p></div>", unsafe_allow_html=True)

    section("Why this pricing")
    insights([
        f"<b>{DRB_MARKUP:.0f}% markup</b> is below the {RETAIL['Markup'].median():.0f}% median but above Bank AL Habib "
        "(25%) and ABL (34%), so DRB competes on price without starting a rate war.",
        f"<b>PKR {DRB_ENTRY_FEE:,.0f} Classic fee</b> is below most banks' entry-level fee and is waived for active "
        "spenders, which also raises interchange income.",
        f"<b>{DRB_MIN_PAY:.0f}% minimum payment</b> matches most issuers and keeps credit risk lower than the 1% model.",
    ])


# ════════════════════════════════════════════════════════════════════════════
# ROUTER
# ════════════════════════════════════════════════════════════════════════════
if page == PAGES[0]:
    page_overview()
elif page == PAGES[1]:
    page_market()
elif page == PAGES[2]:
    page_banks()
elif page == PAGES[3]:
    page_fees()
else:
    page_drb()

st.markdown(
    "<div style='margin-top:36px;padding-top:12px;border-top:1px solid #e2e2e2;display:flex;"
    "justify-content:space-between;align-items:flex-start;gap:24px;flex-wrap:wrap'>"
    "<div style='font-size:11.5px;color:#8a8a8a'>"
    "Credit Card Business Model for a DRB · figures in PKR billions unless stated · DRB pricing is a proposal"
    f"<div style='margin-top:6px;font-size:12.5px;color:#1a1a1a;font-weight:500'>{PREPARED_BY}</div></div>"
    f"<div style='font-size:11.5px;color:#8a8a8a;max-width:460px;text-align:right'>{DISCLAIMER}</div></div>",
    unsafe_allow_html=True,
)