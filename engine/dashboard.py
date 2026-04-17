"""
dashboard.py  —  saas_intake/ root folder mein jaayegi

SaaS KPI Interactive Dashboard — Streamlit

Features:
  - Dynamic — kpi_summary.csv se driven, koi hardcode nahi
  - 7 sections: Overview, Revenue, Customers, Retention, Financial, Expenses, Unit Economics
  - Scenario Modeling — sliders se real-time KPI impact
  - Color coding — Green/Amber/Red benchmarks
  - All charts — Plotly interactive
  - Auto insights — data se generate hote hain

Install:
  pip install streamlit plotly pandas numpy

Run:
  streamlit run dashboard.py -- --client technova
  OR
  streamlit run dashboard.py
  (then select client from dropdown)
"""

import sys
import json
import argparse
import warnings
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
from pathlib import Path
from datetime import datetime

import streamlit as st

warnings.filterwarnings("ignore")

# ── Paths ──────────────────────────────────────────────────────
ROOT_DIR    = Path(__file__).parent.parent
CLIENTS_DIR = ROOT_DIR / "clients"


# ══════════════════════════════════════════════════════════════
# THEME SYSTEM
# ══════════════════════════════════════════════════════════════

def get_theme_colors(theme: str) -> dict:
    if theme == "dark":
        return {
            "bg":      "#0B1220",
            "bg2":     "#111827",
            "border":  "#1F2937",
            "text":    "#E5E7EB",
            "text2":   "#9CA3AF",
            "primary": "#6366F1",
            "green":   "#22C55E",
            "red":     "#EF4444",
            "amber":   "#F59E0B",
            "blue":    "#3B82F6",
            "teal":    "#14B8A6",
            "purple":  "#8B5CF6",
            "gray":    "#6B7280",
        }
    else:
        return {
            "bg":      "#F8FAFC",   # softer than pure white (better for eyes)
    "bg2":     "#FFFFFF",   # cards
    "border":  "#E2E8F0",   # subtle borders

    "text":    "#0F172A",   # strong readable text
    "text2":   "#64748B",   # secondary text (balanced, not too dull)

    "primary": "#4F46E5",   # keep (good SaaS color)
    
    "green":   "#16A34A",   # slightly deeper (better contrast on white)
    "red":     "#DC2626",   # good, keep
    "amber":   "#F59E0B",   # FIXED (your previous was too dull)

    "blue":    "#2563EB",   # keep
    "teal":    "#0D9488",   # keep
    "purple":  "#7C3AED",   # keep

    "gray":    "#94A3B8"    # softer neutral
        }


# ══════════════════════════════════════════════════════════════
# PAGE CONFIG
# ══════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="SaaS KPI Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Theme Toggle (before CSS so C is available) ─────────────
if "theme" not in st.session_state:
    st.session_state.theme = "dark"

# ── Brand Colors — dynamic ────────────────────────────────────
C = get_theme_colors(st.session_state.theme)

CHART_COLORS = [
    C["primary"],
    C["green"],
    C["teal"],
    C["amber"],
    C["red"],
    C["purple"],
    C["blue"],
    C["gray"],
]

# ── Dynamic CSS ────────────────────────────────────────────────
st.markdown(f"""
<style>
/* ── Global ── */
[data-testid="stAppViewContainer"] {{
    background: {C["bg"]};
}}
[data-testid="stSidebar"] {{
    background: {C["bg2"]} !important;
    border-right: 1px solid {C["border"]};
}}
[data-testid="stSidebar"] .stMarkdown p {{
    color: {C["text2"]};
    font-size: 11px;
}}
.block-container {{
    padding: 1rem 1.5rem !important;
    max-width: 100% !important;
}}

/* ── KPI Cards ── */
.kpi-card {{
    background: {C["bg2"]};
    border: 1px solid {C["border"]};
    border-radius: 14px;
    padding: 14px 16px;
    position: relative;
    overflow: hidden;
    box-shadow: 0 2px 8px rgba(0,0,0,0.10);
}}
.kpi-card::before {{
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 3px;
}}
.kpi-card.green::before  {{ background: {C["green"]}; }}
.kpi-card.red::before    {{ background: {C["red"]}; }}
.kpi-card.blue::before   {{ background: {C["blue"]}; }}
.kpi-card.teal::before   {{ background: {C["teal"]}; }}
.kpi-card.amber::before  {{ background: {C["amber"]}; }}
.kpi-card.purple::before {{ background: {C["purple"]}; }}

.kpi-label {{
    font-size: 10px;
    color: {C["text2"]};
    text-transform: uppercase;
    letter-spacing: 0.5px;
    margin-bottom: 4px;
}}
.kpi-value {{
    font-size: 22px;
    font-weight: 600;
    color: {C["text"]};
    line-height: 1.2;
    margin-bottom: 4px;
}}
.kpi-trend {{
    font-size: 11px;
    display: flex;
    align-items: center;
    gap: 4px;
}}
.kpi-trend.up   {{ color: {C["green"]}; }}
.kpi-trend.down {{ color: {C["red"]}; }}
.kpi-trend.flat {{ color: {C["text2"]}; }}

/* ── Section Headers ── */
.section-header {{
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 12px;
    padding-bottom: 8px;
    border-bottom: 1px solid {C["border"]};
}}
.section-title {{
    font-size: 14px;
    font-weight: 600;
    color: {C["text"]};
}}
.section-sub {{
    font-size: 11px;
    color: {C["text2"]};
}}

/* ── Insight Box ── */
.insight-box {{
    background: {C["bg"]};
    border: 1px solid {C["border"]};
    border-left: 3px solid {C["primary"]};
    border-radius: 10px;
    padding: 10px 14px;
    margin-bottom: 10px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.07);
}}
.insight-text {{
    font-size: 12px;
    color: {C["text2"]};
    line-height: 1.6;
}}
.insight-text strong {{
    color: {C["primary"]};
}}

/* ── Metric Row ── */
.metric-row {{
    display: flex;
    gap: 8px;
    margin-bottom: 8px;
}}

/* ── Impact Card ── */
.impact-card {{
    background: {C["bg2"]};
    border: 1px solid {C["border"]};
    border-radius: 12px;
    padding: 10px 14px;
    text-align: center;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
}}
.impact-label {{
    font-size: 10px;
    color: {C["text2"]};
    text-transform: uppercase;
    letter-spacing: .4px;
    margin-bottom: 4px;
}}
.impact-value {{
    font-size: 16px;
    font-weight: 600;
}}
.impact-value.pos   {{ color: {C["green"]}; }}
.impact-value.neg   {{ color: {C["red"]}; }}
.impact-value.neut  {{ color: {C["text"]}; }}
.impact-delta {{
    font-size: 10px;
    margin-top: 2px;
}}
.impact-delta.pos  {{ color: {C["green"]}; }}
.impact-delta.neg  {{ color: {C["red"]}; }}
.impact-delta.neut {{ color: {C["text2"]}; }}

/* ── Benchmark Badge ── */
.bench {{
    font-size: 10px;
    padding: 2px 8px;
    border-radius: 10px;
    background: {C["bg"]};
    color: {C["primary"]};
    border: 1px solid {C["primary"]};
}}

/* ── Data Available Badge ── */
.avail-badge {{
    display: inline-flex;
    align-items: center;
    gap: 4px;
    font-size: 10px;
    padding: 2px 8px;
    border-radius: 10px;
}}
.avail-badge.yes {{
    background: {C["bg"]};
    color: {C["green"]};
    border: 1px solid {C["green"]};
}}
.avail-badge.no {{
    background: {C["bg"]};
    color: {C["red"]};
    border: 1px solid {C["red"]};
}}

/* ── Hide streamlit elements ── */
#MainMenu, footer, header {{ visibility: hidden; }}
[data-testid="stToolbar"] {{ display: none; }}

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {{
    background: {C["bg2"]};
    border-radius: 10px;
    padding: 4px;
    gap: 2px;
    border: 1px solid {C["border"]};
}}
.stTabs [data-baseweb="tab"] {{
    background: transparent;
    color: {C["text2"]};
    border-radius: 8px;
    font-size: 12px;
    padding: 6px 14px;
}}
.stTabs [aria-selected="true"] {{
    background: {C["primary"]} !important;
    color: #FFFFFF !important;
}}

/* ── Slider ── */
.stSlider [data-baseweb="slider"] {{
    padding: 0 4px;
}}

/* ── Expander ── */
.streamlit-expanderHeader {{
    background: {C["bg2"]} !important;
    border-radius: 10px !important;
}}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
# DATA LOADING
# ══════════════════════════════════════════════════════════════

@st.cache_data(ttl=60)
def load_kpi_data(client_name: str) -> pd.DataFrame:
    path = CLIENTS_DIR / client_name / "output" / "kpi" / "kpi_summary.csv"
    if not path.exists():
        return pd.DataFrame()
    df = pd.read_csv(path)
    df.columns = [c.strip() for c in df.columns]
    for col in df.columns:
        if col != "month":
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


@st.cache_data(ttl=300)
def load_config(client_name: str) -> dict:
    path = CLIENTS_DIR / client_name / "output" / "config.json"
    if not path.exists():
        return {"company_name": client_name}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def get_clients() -> list:
    if not CLIENTS_DIR.exists():
        return []
    return [d.name for d in CLIENTS_DIR.iterdir()
            if d.is_dir() and (d / "output" / "kpi" / "kpi_summary.csv").exists()]


# ══════════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════════

def last_val(df: pd.DataFrame, col: str):
    if col not in df.columns:
        return np.nan
    v = df[col].dropna()
    return v.iloc[-1] if len(v) > 0 else np.nan


def prev_val(df: pd.DataFrame, col: str):
    if col not in df.columns:
        return np.nan
    v = df[col].dropna()
    return v.iloc[-2] if len(v) > 1 else np.nan


def trend_pct(df: pd.DataFrame, col: str) -> float:
    cur  = last_val(df, col)
    pre  = prev_val(df, col)
    if np.isnan(cur) or np.isnan(pre) or pre == 0:
        return np.nan
    return ((cur - pre) / abs(pre)) * 100


def fmt(val, typ="currency") -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/A"
    try:
        v = float(val)
    except (TypeError, ValueError):
        return "N/A"

    if typ == "currency":
        sign = "-" if v < 0 else ""
        a = abs(v)
        if a >= 1e7:  return f"{sign}Rs.{a/1e7:.1f}Cr"
        if a >= 1e5:  return f"{sign}Rs.{a/1e5:.1f}L"
        if a >= 1e3:  return f"{sign}Rs.{a/1e3:.0f}K"
        return f"{sign}Rs.{a:.0f}"
    if typ == "pct":    return f"{v:.1f}%"
    if typ == "ratio":  return f"{v:.2f}x"
    if typ == "int":    return f"{int(v):,}"
    if typ == "months": return f"{v:.1f} mo"
    return f"{v:.2f}"


def health_color(val, good_high=True, warn_thresh=None, bad_thresh=None) -> str:
    """Returns green / amber / red based on thresholds."""
    if val is None or np.isnan(val):
        return "flat"
    if good_high:
        if bad_thresh  is not None and val < bad_thresh:  return "down"
        if warn_thresh is not None and val < warn_thresh: return "amber"
        return "up"
    else:
        if bad_thresh  is not None and val > bad_thresh:  return "down"
        if warn_thresh is not None and val > warn_thresh: return "amber"
        return "up"


# ══════════════════════════════════════════════════════════════
# KPI CARD RENDERER
# ══════════════════════════════════════════════════════════════

def kpi_card(label: str, value: str, trend_pct_val: float = np.nan,
             good_up: bool = True, color: str = "blue"):
    if not np.isnan(trend_pct_val):
        up = trend_pct_val > 0
        icon = "▲" if up else "▼"
        trend_class = "up" if (good_up and up) or (not good_up and not up) else "down"
        trend_html = f'<div class="kpi-trend {trend_class}">{icon} {abs(trend_pct_val):.1f}% vs prev</div>'
    else:
        trend_html = '<div class="kpi-trend flat">— no prior data</div>'

    return f"""
    <div class="kpi-card {color}">
        <div class="kpi-label">{label}</div>
        <div class="kpi-value">{value}</div>
        {trend_html}
    </div>
    """


def render_kpi_row(cards: list):
    """cards = [(label, value, trend_pct, good_up, color), ...]"""
    cols = st.columns(len(cards))
    for i, (label, value, tp, good_up, color) in enumerate(cards):
        with cols[i]:
            st.markdown(kpi_card(label, value, tp, good_up, color),
                        unsafe_allow_html=True)

def hex_to_rgba(hex_color, alpha=0.1):
    hex_color = hex_color.lstrip("#")
    r, g, b = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    return f"rgba({r},{g},{b},{alpha})"
# ══════════════════════════════════════════════════════════════
# INSIGHT GENERATOR
# ══════════════════════════════════════════════════════════════

def generate_insights(df: pd.DataFrame, company: str) -> dict:
    """100% dynamic insights from actual data."""
    ins = {k: [] for k in
           ["revenue", "customer", "financial", "expenses", "unit_econ"]}

    def add(section, text):
        ins[section].append(text)

    # Revenue
    mrr = last_val(df, "MRR")
    mrr_chg = trend_pct(df, "MRR")
    if not np.isnan(mrr):
        d = f" — up <strong>{mrr_chg:.1f}%</strong> month-over-month" \
            if not np.isnan(mrr_chg) and mrr_chg > 0 \
            else f" — down <strong>{abs(mrr_chg):.1f}%</strong> month-over-month" \
            if not np.isnan(mrr_chg) else ""
        add("revenue", f"MRR stands at <strong>{fmt(mrr)}</strong>{d}.")

    avg_mom = df["Revenue_Growth_MoM_Pct"].dropna().mean() \
              if "Revenue_Growth_MoM_Pct" in df.columns else np.nan
    if not np.isnan(avg_mom):
        comment = "consistent expansion" if avg_mom > 5 \
                  else "moderate growth — consider accelerating acquisition"
        add("revenue", f"Average MoM revenue growth is <strong>{avg_mom:.1f}%</strong>"
            f", indicating {comment}.")

    # Customer
    churn = last_val(df, "Churn_Rate_Pct")
    if not np.isnan(churn):
        perf = "excellent retention" if churn < 2 \
               else "acceptable churn" if churn < 5 \
               else "elevated churn requiring immediate attention"
        add("customer", f"Monthly churn rate is <strong>{churn:.2f}%</strong>"
            f" — {perf}.")

    nrr = last_val(df, "NRR_Pct")
    if not np.isnan(nrr):
        assess = "exceptional — existing customers are expanding" if nrr > 110 \
                 else "healthy net retention above 100%" if nrr > 100 \
                 else "net revenue contraction from existing base"
        add("customer", f"NRR of <strong>{nrr:.1f}%</strong> — {assess}.")

    new_c = df["New_Customers"].dropna().sum() \
            if "New_Customers" in df.columns else np.nan
    if not np.isnan(new_c):
        add("customer", f"Total of <strong>{int(new_c):,}</strong> new customers"
            f" acquired during the reporting period.")

    # Financial
    gm = last_val(df, "Gross_Margin_Pct")
    if not np.isnan(gm):
        comment = "strong unit economics" if gm > 70 \
                  else "moderate margins — review cost structure" if gm > 50 \
                  else "compressed margins requiring cost optimization"
        add("financial", f"Gross margin at <strong>{gm:.1f}%</strong> — {comment}.")

    np_val = last_val(df, "Net_Profit")
    if not np.isnan(np_val):
        status = "profitable" if np_val > 0 else "operating at a loss"
        add("financial", f"Business is <strong>{status}</strong> with net profit of"
            f" <strong>{fmt(np_val)}</strong>.")

    r40 = last_val(df, "Rule_of_40")
    if not np.isnan(r40):
        assess = "excellent" if r40 >= 60 else "healthy" if r40 >= 40 \
                 else "below benchmark — balance growth and profitability"
        add("financial", f"Rule of 40 score: <strong>{r40:.0f}</strong> — {assess}.")

    # Expenses
    pct_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")]
    if pct_cols:
        latest_vals = {c: last_val(df, c) for c in pct_cols}
        valid = {c: v for c, v in latest_vals.items() if not np.isnan(v)}
        if valid:
            top = max(valid, key=valid.get)
            top_name = top.replace("_Pct_OpEx", "").replace("_", " ")
            add("expenses", f"<strong>{top_name}</strong> is the largest expense category"
                f" at <strong>{valid[top]:.1f}%</strong> of total OpEx.")

    total_opex = last_val(df, "Total_OpEx")
    if not np.isnan(total_opex):
        add("expenses", f"Total OpEx in the latest period: <strong>{fmt(total_opex)}</strong>.")

    # Unit Economics
    ratio = last_val(df, "LTV_CAC_Ratio")
    if not np.isnan(ratio):
        assess = "excellent unit economics" if ratio >= 5 \
                 else "healthy above 3x benchmark" if ratio >= 3 \
                 else "approaching minimum threshold — review CAC efficiency"
        add("unit_econ", f"LTV:CAC ratio of <strong>{ratio:.1f}x</strong> — {assess}.")

    payback = last_val(df, "CAC_Payback_Months")
    if not np.isnan(payback):
        assess = "excellent payback period" if payback <= 12 \
                 else "healthy payback" if payback <= 18 \
                 else "extended payback increasing capital requirements"
        add("unit_econ", f"CAC payback of <strong>{payback:.1f} months</strong>"
            f" — {assess}.")

    return ins


def render_insights(section: str, insights: dict):
    items = insights.get(section, [])
    if not items:
        return
    for text in items:
        st.markdown(
            f'<div class="insight-box"><div class="insight-text">'
            f'&#8226; {text}</div></div>',
            unsafe_allow_html=True
        )


# ══════════════════════════════════════════════════════════════
# CHART HELPERS — all Plotly
# ══════════════════════════════════════════════════════════════

CHART_LAYOUT = dict(
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor=C["bg2"],
    font=dict(color=C["text2"], size=10),
    margin=dict(l=8, r=8, t=32, b=8),
    xaxis=dict(
        gridcolor=C["border"], linecolor=C["border"],
        tickfont=dict(size=9), showgrid=False
    ),
    yaxis=dict(
        gridcolor=C["border"], linecolor=C["border"],
        tickfont=dict(size=9)
    ),
    legend=dict(
        bgcolor="rgba(0,0,0,0)", font=dict(size=9),
        orientation="h", yanchor="bottom", y=1.02,
        xanchor="left", x=0
    ),
    hovermode="x unified",
)

def apply_layout(fig, title="", yformat=None, y2=False):
    layout = dict(**CHART_LAYOUT, title=dict(
        text=title, font=dict(size=12, color=C["text"]), x=0, y=0.98
    ))
    if yformat == "currency":
        layout["yaxis"]["tickprefix"] = "Rs."
        layout["yaxis"]["tickformat"] = ",.0f"
    elif yformat == "pct":
        layout["yaxis"]["ticksuffix"] = "%"
    fig.update_layout(**layout)
    return fig


def bench_line(fig, y_val, label, color=None, row=None, col=None):
    """Add horizontal benchmark line."""
    line_color = color or C["border"]
    kwargs = dict(y=y_val, line_dash="dash", line_color=line_color,
                  line_width=1, annotation_text=label,
                  annotation_font_size=9, annotation_font_color=line_color)
    if row and col:
        fig.add_hline(row=row, col=col, **kwargs)
    else:
        fig.add_hline(**kwargs)


# ── Line Chart ──────────────────────────────────────────────
def line_chart(df, cols, colors=None, title="", yformat=None,
               benchmark=None, fill=False, height=260):
    fig = go.Figure()
    clrs = colors or CHART_COLORS
    months = df["month"].astype(str).tolist()

    for i, col in enumerate(cols):
        if col not in df.columns:
            continue
        y = df[col].tolist()
        c = clrs[i % len(clrs)]
        fig.add_trace(go.Scatter(
            x=months, y=y, name=col.replace("_", " "),
            line=dict(color=c, width=2),
            fill="tozeroy" if fill and i == 0 else "none",
            fillcolor=hex_to_rgba(c, 0.1),
            mode="lines+markers",
            marker=dict(size=4, color=c),
            hovertemplate="%{y}<extra></extra>",
        ))

    if benchmark:
        for val, label, color in benchmark:
            bench_line(fig, val, label, color)

    fig.update_layout(height=height, **{k: v for k, v in
        {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0)
        }.items()})
    if yformat == "currency":
        fig.update_yaxes(tickprefix="Rs.", tickformat=",.0f")
    elif yformat == "pct":
        fig.update_yaxes(ticksuffix="%")
    return fig


# ── Bar Chart ───────────────────────────────────────────────
def bar_chart(df, col, title="", color_fn=None, yformat=None,
              benchmark=None, height=240):
    months = df["month"].astype(str).tolist()
    y = df[col].tolist() if col in df.columns else []
    if not y:
        return go.Figure()

    colors = [color_fn(v) if color_fn else C["primary"] for v in y]

    fig = go.Figure(go.Bar(
        x=months, y=y, marker_color=colors,
        hovertemplate="%{y}<extra></extra>",
    ))

    if benchmark:
        for val, label, color in benchmark:
            bench_line(fig, val, label, color)

    fig.update_layout(height=height, **{k: v for k, v in
        {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0)
        }.items()})
    if yformat == "pct":
        fig.update_yaxes(ticksuffix="%")
    elif yformat == "currency":
        fig.update_yaxes(tickprefix="Rs.", tickformat=",.0f")
    return fig


# ── Area Chart ──────────────────────────────────────────────
def area_chart(df, cols, colors=None, title="", yformat=None, height=260):
    fig = go.Figure()
    clrs = colors or CHART_COLORS
    months = df["month"].astype(str).tolist()

    for i, col in enumerate(cols):
        if col not in df.columns:
            continue
        y = df[col].tolist()
        c = clrs[i % len(clrs)]
        fig.add_trace(go.Scatter(
            x=months, y=y, name=col.replace("_", " "),
            line=dict(color=c, width=1.5),
            fill="tonexty" if i > 0 else "tozeroy",
            fillcolor=hex_to_rgba(c, 0.15),
            mode="lines",
            hovertemplate="%{y}<extra></extra>",
        ))

    fig.update_layout(height=height, **{k: v for k, v in
        {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0)
        }.items()})
    if yformat == "currency":
        fig.update_yaxes(tickprefix="Rs.", tickformat=",.0f")
    elif yformat == "pct":
        fig.update_yaxes(ticksuffix="%")
    return fig


# ── Waterfall Chart ─────────────────────────────────────────
def waterfall_chart(df, new_col, churned_col, title="", height=260):
    months = df["month"].astype(str).tolist()
    new_vals    = df[new_col].tolist()    if new_col    in df.columns else []
    churn_vals  = df[churned_col].tolist() if churned_col in df.columns else []

    if not new_vals:
        return go.Figure()

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=months, y=new_vals, name="New MRR",
        marker_color=hex_to_rgba(C["green"], 0.8),
        hovertemplate="%{y}<extra>New MRR</extra>",
    ))
    if churn_vals:
        fig.add_trace(go.Bar(
            x=months, y=[-abs(v) if v else 0 for v in churn_vals],
            name="Churned MRR", marker_color=hex_to_rgba(C["red"], 0.8),
            hovertemplate="%{y}<extra>Churned MRR</extra>",
        ))

    fig.update_layout(
        height=height, barmode="overlay",
        **{k: v for k, v in {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0)
        }.items()}
    )
    fig.update_yaxes(tickprefix="Rs.", tickformat=",.0f")
    return fig


# ── Pie Chart ───────────────────────────────────────────────
def pie_chart(df, cols, title="", height=300):
    latest = df.dropna(subset=cols, how="all").iloc[-1] if not df.empty else None
    if latest is None:
        return go.Figure()

    vals   = [abs(latest.get(c, 0) or 0) for c in cols]
    labels = [c.replace("_Pct_OpEx", "").replace("_", " ") for c in cols]
    colors = CHART_COLORS[:len(cols)]

    fig = go.Figure(go.Pie(
        labels=labels, values=vals,
        marker=dict(colors=colors, line=dict(color=C["bg"], width=2)),
        textfont=dict(size=9, color=C["text"]),
        hovertemplate="%{label}: %{value:.1f}%<extra></extra>",
    ))
    fig.update_layout(height=height, **{k: v for k, v in
        {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0),
         "showlegend": True,
         "legend": dict(
             bgcolor="rgba(0,0,0,0)", font=dict(size=9, color=C["text2"]),
             orientation="v", yanchor="middle", y=0.5,
             xanchor="left", x=1.02
         )}.items()})
    return fig


# ── Dual Axis Chart ─────────────────────────────────────────
def dual_axis_chart(df, col1, col2, title="", height=260,
                    y1format=None, y2format=None):
    months = df["month"].astype(str).tolist()
    fig = make_subplots(specs=[[{"secondary_y": True}]])

    if col1 in df.columns:
        fig.add_trace(go.Scatter(
            x=months, y=df[col1].tolist(),
            name=col1.replace("_", " "),
            line=dict(color=C["primary"], width=2),
            mode="lines+markers", marker=dict(size=3),
        ), secondary_y=False)

    if col2 in df.columns:
        fig.add_trace(go.Scatter(
            x=months, y=df[col2].tolist(),
            name=col2.replace("_", " "),
            line=dict(color=C["amber"], width=1.5, dash="dash"),
            mode="lines+markers", marker=dict(size=3),
        ), secondary_y=True)

    fig.update_layout(height=height, **{k: v for k, v in
        {**CHART_LAYOUT, "title": dict(
            text=title, font=dict(size=12, color=C["text"]), x=0)
        }.items()})
    if y1format == "currency":
        fig.update_yaxes(tickprefix="Rs.", tickformat=",.0f",
                         secondary_y=False)
    elif y1format == "pct":
        fig.update_yaxes(ticksuffix="%", secondary_y=False)
    if y2format == "pct":
        fig.update_yaxes(ticksuffix="%", secondary_y=True,
                         showgrid=False)
    return fig


# ══════════════════════════════════════════════════════════════
# SCENARIO MODEL
# ══════════════════════════════════════════════════════════════

def render_scenario(df: pd.DataFrame):
    st.markdown('<div class="section-header"><span class="section-title">Scenario Modeling</span><span class="section-sub">Adjust inputs — KPIs recalculate instantly</span></div>', unsafe_allow_html=True)

    # Base values from latest data
    base_rev   = last_val(df, "Total_Revenue")   or 2000000
    base_opex  = last_val(df, "Total_OpEx")       or 500000
    base_nc    = last_val(df, "New_Customers")    or 10
    base_ltv   = last_val(df, "LTV")             or 1000000
    base_churn = last_val(df, "Churn_Rate_Pct")  or 2.0

    # Get expense category breakdowns
    pct_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")]
    exp_cats = {}
    for c in pct_cols:
        v = last_val(df, c)
        if not np.isnan(v):
            cat = c.replace("_Pct_OpEx", "").replace("_", " ")
            exp_cats[cat] = (v / 100) * base_opex

    col1, col2 = st.columns([1, 1])

    with col1:
        st.markdown("**Revenue & Customer Assumptions**")

        rev_pct = st.slider(
            "Total Revenue change (%)", -50, 100, 0, 5,
            help="Adjust expected revenue vs current baseline"
        )
        nc_pct = st.slider(
            "New Customers change (%)", -50, 100, 0, 5,
            help="Expected change in new customer acquisition"
        )
        churn_delta = st.slider(
            "Churn Rate delta (pp)", -2.0, 5.0, 0.0, 0.1,
            help="Percentage point change in monthly churn rate"
        )

        st.markdown("**Expense Adjustments**")

        # Dynamic expense sliders
        exp_sliders = {}
        if exp_cats:
            for cat, base_amount in list(exp_cats.items())[:6]:
                pct = st.slider(
                    f"{cat} change (%)", -50, 100, 0, 5,
                    key=f"exp_{cat}",
                    help=f"Base: {fmt(base_amount)}"
                )
                exp_sliders[cat] = pct
        else:
            # Fallback generic sliders
            exp_sliders["Salaries"]       = st.slider("Salaries change (%)",       -30, 50, 0, 5)
            exp_sliders["Marketing"]      = st.slider("Marketing change (%)",      -50, 100, 0, 5)
            exp_sliders["Infrastructure"] = st.slider("Infrastructure change (%)", -30, 50, 0, 5)

    # ── Calculate scenario outcomes ──────────────────────────
    sc_rev  = base_rev   * (1 + rev_pct / 100)
    sc_nc   = max(1, base_nc * (1 + nc_pct / 100))

    # Recalculate OpEx with category changes
    if exp_cats:
        sc_opex = 0
        for cat, base_amount in exp_cats.items():
            pct = exp_sliders.get(cat, 0)
            sc_opex += base_amount * (1 + pct / 100)
        # Add any uncategorized opex
        categorized = sum(exp_cats.values())
        uncategorized = max(0, base_opex - categorized)
        sc_opex += uncategorized
    else:
        # Fallback: weighted average of generic sliders
        sal_wt  = 0.55; mkt_wt = 0.20; inf_wt = 0.12; oth_wt = 0.13
        sc_opex = base_opex * (
            sal_wt * (1 + exp_sliders.get("Salaries", 0) / 100) +
            mkt_wt * (1 + exp_sliders.get("Marketing", 0) / 100) +
            inf_wt * (1 + exp_sliders.get("Infrastructure", 0) / 100) +
            oth_wt
        )

    sc_net_profit = sc_rev - sc_opex
    sc_net_margin = (sc_net_profit / sc_rev * 100) if sc_rev > 0 else 0
    sc_gross_margin = ((sc_rev - sc_opex) / sc_rev * 100) if sc_rev > 0 else 0

    # Recalculate marketing spend for CAC
    if exp_cats:
        mkt_keys = [k for k in exp_cats if "market" in k.lower() or "mkt" in k.lower()]
        sc_mkt = sum(exp_cats[k] * (1 + exp_sliders.get(k, 0) / 100) for k in mkt_keys) \
                 if mkt_keys else base_opex * 0.20 * (1 + exp_sliders.get("Marketing", 0) / 100)
    else:
        sc_mkt = base_opex * 0.20 * (1 + exp_sliders.get("Marketing", 0) / 100)

    sc_cac        = sc_mkt / sc_nc if sc_nc > 0 else np.nan
    sc_churn_rate = max(0.1, base_churn + churn_delta)
    sc_arpu       = last_val(df, "ARPU") or (sc_rev / max(1, last_val(df, "Active_Customers") or 100))
    sc_ltv        = sc_arpu / (sc_churn_rate / 100) if sc_churn_rate > 0 else np.nan
    sc_ratio      = sc_ltv / sc_cac if (not np.isnan(sc_cac) and sc_cac > 0 and not np.isnan(sc_ltv)) else np.nan

    # Base KPIs
    base_net_profit  = base_rev - base_opex
    base_net_margin  = (base_net_profit / base_rev * 100) if base_rev > 0 else 0
    base_mkt = base_opex * 0.20
    base_cac  = base_mkt / max(1, base_nc)
    base_arpu = last_val(df, "ARPU") or (base_rev / max(1, last_val(df, "Active_Customers") or 100))
    base_ratio = base_ltv / base_cac if base_cac > 0 else np.nan

    with col2:
        st.markdown("**Scenario Impact**")

        def impact_card(label, base, scenario, typ, good_up=True):
            if np.isnan(base) or np.isnan(scenario):
                return f"""<div class="impact-card">
                    <div class="impact-label">{label}</div>
                    <div class="impact-value neut">N/A</div>
                    <div class="impact-delta neut">—</div></div>"""

            val_str = fmt(scenario, typ)
            diff    = scenario - base
            pct     = (diff / abs(base) * 100) if base != 0 else 0
            good    = (good_up and diff > 0) or (not good_up and diff < 0)
            cls     = "pos" if good else ("neg" if diff != 0 else "neut")
            sign    = "+" if pct > 0 else ""
            return f"""<div class="impact-card">
                <div class="impact-label">{label}</div>
                <div class="impact-value {cls}">{val_str}</div>
                <div class="impact-delta {cls}">{sign}{pct:.1f}% vs base</div>
            </div>"""

        impact_cols = st.columns(2)
        cards = [
            ("Net Profit",    base_net_profit, sc_net_profit,  "currency", True),
            ("Net Margin",    base_net_margin, sc_net_margin,  "pct",      True),
            ("CAC",           base_cac,        sc_cac,          "currency", False),
            ("LTV:CAC Ratio", base_ratio,      sc_ratio,        "ratio",    True),
        ]
        for i, (label, base, sc, typ, good_up) in enumerate(cards):
            with impact_cols[i % 2]:
                st.markdown(impact_card(label, base, sc, typ, good_up),
                            unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # Scenario comparison chart
        if not (np.isnan(base_net_profit) or np.isnan(sc_net_profit)):
            base_vals = [base_rev/1e5, base_opex/1e5,
                         base_net_profit/1e5, base_net_margin,
                         base_cac/1000 if not np.isnan(base_cac) else 0]
            sc_vals   = [sc_rev/1e5, sc_opex/1e5,
                         sc_net_profit/1e5, sc_net_margin,
                         sc_cac/1000 if not np.isnan(sc_cac) else 0]
            labels    = ["Revenue (L)", "OpEx (L)", "Net Profit (L)",
                         "Net Margin%", "CAC (K)"]

            fig = go.Figure()
            fig.add_trace(go.Bar(
                name="Base", x=labels, y=base_vals,
                marker_color=hex_to_rgba(C["primary"], 0.8),
            ))
            fig.add_trace(go.Bar(
                name="Scenario", x=labels, y=sc_vals,
                marker_color=hex_to_rgba(C["teal"], 0.8),
            ))
            fig.update_layout(
                height=220, barmode="group", title="Base vs Scenario",
                **{k: v for k, v in CHART_LAYOUT.items()
                   if k not in ["legend"]},
                legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(size=9),
                            orientation="h", y=1.02),
                title_font=dict(size=11, color=C["text"]),
            )
            st.plotly_chart(fig, use_container_width=True)


# ══════════════════════════════════════════════════════════════
# MAIN DASHBOARD SECTIONS
# ══════════════════════════════════════════════════════════════

def render_overview(df, insights):
    # Row 1: 8 KPI cards
    cards1 = [
        ("MRR",           fmt(last_val(df,"MRR"), "currency"),
         trend_pct(df,"MRR"), True, "blue"),
        ("ARR",           fmt(last_val(df,"ARR"), "currency"),
         trend_pct(df,"ARR"), True, "teal"),
        ("Active Customers", fmt(last_val(df,"Active_Customers"), "int"),
         trend_pct(df,"Active_Customers"), True, "green"),
        ("Churn Rate",    fmt(last_val(df,"Churn_Rate_Pct"), "pct"),
         trend_pct(df,"Churn_Rate_Pct"), False, "red"),
    ]
    cards2 = [
        ("Gross Margin",  fmt(last_val(df,"Gross_Margin_Pct"), "pct"),
         trend_pct(df,"Gross_Margin_Pct"), True, "purple"),
        ("Net Profit",    fmt(last_val(df,"Net_Profit"), "currency"),
         trend_pct(df,"Net_Profit"), True, "green"),
        ("LTV:CAC",       fmt(last_val(df,"LTV_CAC_Ratio"), "ratio"),
         trend_pct(df,"LTV_CAC_Ratio"), True, "teal"),
        ("NRR",           fmt(last_val(df,"NRR_Pct"), "pct"),
         trend_pct(df,"NRR_Pct"), True, "blue"),
    ]
    render_kpi_row(cards1)
    render_kpi_row(cards2)

    # Charts row 1
    c1, c2 = st.columns(2)
    with c1:
        cols = [c for c in ["MRR","ARR"] if c in df.columns]
        if cols:
            st.plotly_chart(line_chart(
                df, cols, title="MRR & ARR Trend",
                yformat="currency", fill=True, height=250
            ), use_container_width=True)
    with c2:
        if "Revenue_Growth_MoM_Pct" in df.columns:
            def mom_color(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v >= 5 else (C["amber"] if v >= 0 else C["red"])
            st.plotly_chart(bar_chart(
                df, "Revenue_Growth_MoM_Pct", "Revenue Growth MoM%",
                color_fn=mom_color, yformat="pct",
                benchmark=[(5, "5% benchmark", C["green"])], height=250
            ), use_container_width=True)

    # Charts row 2
    c3, c4 = st.columns(2)
    with c3:
        cust_cols = [c for c in ["Active_Customers","New_Customers"] if c in df.columns]
        if cust_cols:
            st.plotly_chart(area_chart(
                df, cust_cols, title="Customer Base Trend",
                colors=[C["green"], C["primary"]], height=240
            ), use_container_width=True)
    with c4:
        if "Churn_Rate_Pct" in df.columns:
            def churn_color(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v < 2 else (C["amber"] if v < 5 else C["red"])
            st.plotly_chart(bar_chart(
                df, "Churn_Rate_Pct", "Monthly Churn Rate %",
                color_fn=churn_color, yformat="pct",
                benchmark=[(2, "2% benchmark", C["green"]),
                            (5, "5% critical", C["red"])], height=240
            ), use_container_width=True)


def render_revenue(df, insights):
    render_kpi_row([
        ("MRR",     fmt(last_val(df,"MRR"),     "currency"), trend_pct(df,"MRR"),     True, "blue"),
        ("ARR",     fmt(last_val(df,"ARR"),     "currency"), trend_pct(df,"ARR"),     True, "teal"),
        ("ARPU",    fmt(last_val(df,"ARPU"),    "currency"), trend_pct(df,"ARPU"),    True, "green"),
        ("MoM Growth", fmt(last_val(df,"Revenue_Growth_MoM_Pct"), "pct"),
         trend_pct(df,"Revenue_Growth_MoM_Pct"), True, "amber"),
    ])

    render_insights("revenue", insights)

    # Waterfall
    if "New_MRR" in df.columns or "Churned_MRR" in df.columns:
        st.plotly_chart(waterfall_chart(
            df, "New_MRR", "Churned_MRR",
            "MRR Waterfall — New vs Churned", height=280
        ), use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        cols = [c for c in ["MRR","ARR"] if c in df.columns]
        if cols:
            st.plotly_chart(line_chart(
                df, cols, title="MRR vs ARR",
                yformat="currency", height=240
            ), use_container_width=True)
    with c2:
        if "Revenue_Growth_YoY_Pct" in df.columns:
            def yoy_col(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v >= 20 else (C["amber"] if v >= 0 else C["red"])
            st.plotly_chart(bar_chart(
                df, "Revenue_Growth_YoY_Pct", "Revenue Growth YoY%",
                color_fn=yoy_col, yformat="pct", height=240
            ), use_container_width=True)
        elif "Total_Revenue" in df.columns:
            st.plotly_chart(line_chart(
                df, ["Total_Revenue"], title="Total Revenue Trend",
                yformat="currency", fill=True, height=240
            ), use_container_width=True)


def render_customers(df, insights):
    render_kpi_row([
        ("Active Customers",   fmt(last_val(df,"Active_Customers"),   "int"),
         trend_pct(df,"Active_Customers"),   True,  "green"),
        ("Churn Rate",         fmt(last_val(df,"Churn_Rate_Pct"),     "pct"),
         trend_pct(df,"Churn_Rate_Pct"),     False, "red"),
        ("New Customers",      fmt(last_val(df,"New_Customers"),      "int"),
         trend_pct(df,"New_Customers"),      True,  "blue"),
        ("Logo Retention",     fmt(last_val(df,"Logo_Retention_Rate_Pct"), "pct"),
         trend_pct(df,"Logo_Retention_Rate_Pct"), True, "teal"),
    ])

    render_insights("customer", insights)

    c1, c2 = st.columns(2)
    with c1:
        ret_cols = [c for c in ["GRR_Pct","NRR_Pct"] if c in df.columns]
        if ret_cols:
            st.plotly_chart(line_chart(
                df, ret_cols, title="GRR vs NRR",
                yformat="pct",
                colors=[C["green"], C["teal"]],
                benchmark=[(85, "GRR 85%", C["green"]),
                            (100, "NRR 100%", C["teal"])], height=260
            ), use_container_width=True)
    with c2:
        mv_cols = [c for c in ["New_Customers","Churned_customers"] if c in df.columns]
        if mv_cols:
            st.plotly_chart(line_chart(
                df, mv_cols, title="Customer Movement",
                colors=[C["green"], C["red"]], height=260
            ), use_container_width=True)

    # SaaS Quick Ratio
    if "SaaS_Quick_Ratio" in df.columns:
        st.plotly_chart(dual_axis_chart(
            df, "Active_Customers", "SaaS_Quick_Ratio",
            "Active Customers & SaaS Quick Ratio",
            y1format=None, y2format=None, height=240
        ), use_container_width=True)


def render_financial(df, insights):
    render_kpi_row([
        ("Total Revenue",  fmt(last_val(df,"Total_Revenue"),   "currency"),
         trend_pct(df,"Total_Revenue"),   True,  "green"),
        ("Gross Margin",   fmt(last_val(df,"Gross_Margin_Pct"), "pct"),
         trend_pct(df,"Gross_Margin_Pct"), True,  "teal"),
        ("Net Profit",     fmt(last_val(df,"Net_Profit"),       "currency"),
         trend_pct(df,"Net_Profit"),       True,  "blue"),
        ("Net Margin",     fmt(last_val(df,"Net_Margin_Pct"),   "pct"),
         trend_pct(df,"Net_Margin_Pct"),   True,  "purple"),
    ])

    render_insights("financial", insights)

    # P&L chart
    pl_cols = [c for c in ["Total_Revenue","Total_OpEx","Net_Profit"] if c in df.columns]
    if pl_cols:
        st.plotly_chart(area_chart(
            df, pl_cols, title="P&L Overview — Revenue vs Expenses vs Profit",
            colors=[C["green"], C["red"], C["primary"]],
            yformat="currency", height=280
        ), use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        margin_cols = [c for c in ["Gross_Margin_Pct","Net_Margin_Pct"] if c in df.columns]
        if margin_cols:
            st.plotly_chart(line_chart(
                df, margin_cols, title="Margins Trend",
                colors=[C["teal"], C["primary"]],
                yformat="pct",
                benchmark=[(70, "GM 70%", C["teal"]),
                            (10, "NM 10%", C["primary"])], height=240
            ), use_container_width=True)
    with c2:
        if "Net_Burn_Rate" in df.columns:
            def burn_color(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v <= 0 else C["red"]
            st.plotly_chart(bar_chart(
                df, "Net_Burn_Rate", "Net Burn Rate (negative = profitable)",
                color_fn=burn_color, yformat="currency", height=240
            ), use_container_width=True)
        elif "EBITDA" in df.columns:
            st.plotly_chart(line_chart(
                df, ["EBITDA"], title="EBITDA Trend",
                yformat="currency", fill=True, height=240
            ), use_container_width=True)


def render_expenses(df, insights):
    pct_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")]

    render_kpi_row([
        ("Total OpEx",    fmt(last_val(df,"Total_OpEx"), "currency"),
         trend_pct(df,"Total_OpEx"), False, "red"),
        ("Gross Burn",    fmt(last_val(df,"Gross_Burn_Rate"), "currency"),
         trend_pct(df,"Gross_Burn_Rate"), False, "amber"),
        ("Net Burn",      fmt(last_val(df,"Net_Burn_Rate"), "currency"),
         trend_pct(df,"Net_Burn_Rate"), False, "blue"),
        ("COGS",          fmt(last_val(df,"COGS"), "currency"),
         trend_pct(df,"COGS"), False, "purple"),
    ])

    render_insights("expenses", insights)

    if pct_cols:
        c1, c2 = st.columns([1, 1])
        with c1:
            st.plotly_chart(pie_chart(
                df, pct_cols, "Expense Mix — Latest Period", height=300
            ), use_container_width=True)
        with c2:
            st.plotly_chart(area_chart(
                df, pct_cols,
                title="Expense Categories Over Time (%)",
                colors=CHART_COLORS[:len(pct_cols)],
                yformat="pct", height=300
            ), use_container_width=True)

        # Trend table
        with st.expander("Expense Detail Table — Last 6 Periods"):
            disp_cols = ["month"] + pct_cols
            avail = [c for c in disp_cols if c in df.columns]
            last6 = df[avail].tail(6).copy()
            for c in pct_cols:
                if c in last6.columns:
                    last6[c] = last6[c].apply(
                        lambda v: f"{v:.1f}%" if not pd.isna(v) else "N/A")
            last6.columns = [c.replace("_Pct_OpEx","").replace("_"," ")
                              if c != "month" else "Period"
                              for c in last6.columns]
            st.dataframe(last6, use_container_width=True, hide_index=True)


def render_unit_economics(df, insights):
    render_kpi_row([
        ("LTV",          fmt(last_val(df,"LTV"),                 "currency"),
         trend_pct(df,"LTV"),                 True,  "blue"),
        ("CAC",          fmt(last_val(df,"CAC"),                 "currency"),
         trend_pct(df,"CAC"),                 False, "red"),
        ("LTV:CAC",      fmt(last_val(df,"LTV_CAC_Ratio"),        "ratio"),
         trend_pct(df,"LTV_CAC_Ratio"),        True,  "teal"),
        ("CAC Payback",  fmt(last_val(df,"CAC_Payback_Months"),   "months"),
         trend_pct(df,"CAC_Payback_Months"),   False, "green"),
    ])

    render_insights("unit_econ", insights)

    # LTV vs CAC
    ltv_cac_cols = [c for c in ["LTV","CAC"] if c in df.columns]
    if ltv_cac_cols:
        st.plotly_chart(line_chart(
            df, ltv_cac_cols, title="LTV vs CAC Trend",
            colors=[C["primary"], C["red"]],
            yformat="currency", height=260
        ), use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        if "LTV_CAC_Ratio" in df.columns:
            def ratio_color(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v >= 5 else (C["teal"] if v >= 3 else C["red"])
            st.plotly_chart(bar_chart(
                df, "LTV_CAC_Ratio", "LTV:CAC Ratio",
                color_fn=ratio_color,
                benchmark=[(3, "3x healthy", C["teal"]),
                            (5, "5x excellent", C["green"])], height=240
            ), use_container_width=True)
    with c2:
        if "CAC_Payback_Months" in df.columns:
            def payback_color(v):
                if v is None or np.isnan(v): return C["gray"]
                return C["green"] if v <= 12 else (C["amber"] if v <= 18 else C["red"])
            st.plotly_chart(bar_chart(
                df, "CAC_Payback_Months", "CAC Payback Period (months)",
                color_fn=payback_color,
                benchmark=[(12, "12 mo excellent", C["green"]),
                            (18, "18 mo healthy", C["amber"])], height=240
            ), use_container_width=True)


# ══════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════

def render_sidebar() -> str:
    with st.sidebar:
        st.markdown(f"""
        <div style='padding:4px 0 12px'>
            <div style='font-size:16px;font-weight:700;color:{C["text"]}'>
                📊 SaaS KPI
            </div>
            <div style='font-size:10px;color:{C["text2"]}'>Analytics Dashboard</div>
        </div>
        """, unsafe_allow_html=True)

        # Theme toggle
        dark_mode = st.toggle("🌙 Dark Mode", value=(st.session_state.theme == "dark"))
        if dark_mode and st.session_state.theme != "dark":
            st.session_state.theme = "dark"
            st.rerun()
        elif not dark_mode and st.session_state.theme != "light":
            st.session_state.theme = "light"
            st.rerun()

        # Client selector
        clients = get_clients()
        if not clients:
            st.error("No clients found with KPI data.")
            st.markdown("Run `kpi.py` first to generate data.")
            st.stop()

        # Check if client passed via CLI
        cli_client = None
        if len(sys.argv) > 2 and sys.argv[1] == "--":
            parser = argparse.ArgumentParser()
            parser.add_argument("--client", "-c", default=None)
            args, _ = parser.parse_known_args(sys.argv[2:])
            cli_client = args.client

        if cli_client and cli_client in clients:
            selected = cli_client
        else:
            selected = st.selectbox(
                "Client", clients,
                index=0,
                help="Select client to view dashboard"
            )

        st.markdown("---")

        # Period filter
        st.markdown("**Period Filter**")
        filter_months = st.slider(
            "Last N months", 3, 36, 12,
            help="Filter data to last N months"
        )

        st.markdown("---")

        # Data status
        df = load_kpi_data(selected)
        if not df.empty:
            avail = [c for c in df.columns if c != "month"
                     and not df[c].isna().all()]
            total = len([c for c in df.columns if c != "month"])
            pct   = len(avail) / total * 100 if total > 0 else 0

            st.markdown("**Data Coverage**")
            st.progress(pct / 100)
            st.markdown(
                f'<div style="font-size:11px;color:{C["text2"]}">'
                f'{len(avail)}/{total} KPIs available ({pct:.0f}%)</div>',
                unsafe_allow_html=True
            )
            st.markdown(
                f'<div style="font-size:11px;color:{C["text2"]};margin-top:4px">'
                f'{len(df)} months of data</div>',
                unsafe_allow_html=True
            )

            # Health status
            churn = last_val(df, "Churn_Rate_Pct")
            nrr   = last_val(df, "NRR_Pct")
            gm    = last_val(df, "Gross_Margin_Pct")

            health_items = []
            if not np.isnan(churn):
                c = "green" if churn < 2 else ("amber" if churn < 5 else "red")
                health_items.append((c, f"Churn: {fmt(churn,'pct')}"))
            if not np.isnan(nrr):
                c = "green" if nrr >= 100 else "amber"
                health_items.append((c, f"NRR: {fmt(nrr,'pct')}"))
            if not np.isnan(gm):
                c = "green" if gm >= 70 else ("amber" if gm >= 50 else "red")
                health_items.append((c, f"GM: {fmt(gm,'pct')}"))

            if health_items:
                st.markdown("**Health Indicators**")
                for color, label in health_items:
                    icon = "🟢" if color == "green" else ("🟡" if color == "amber" else "🔴")
                    st.markdown(
                        f'<div style="font-size:11px;color:{C["text2"]};'
                        f'margin-bottom:2px">{icon} {label}</div>',
                        unsafe_allow_html=True
                    )

        st.markdown("---")
        st.markdown(
            f'<div style="font-size:10px;color:{C["text2"]}">'
            f'Updated: {datetime.now().strftime("%d %b %Y %H:%M")}</div>',
            unsafe_allow_html=True
        )

        # Refresh button
        if st.button("🔄 Refresh Data", use_container_width=True):
            st.cache_data.clear()
            st.rerun()

    return selected, filter_months


# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════

def main():
    selected, filter_months = render_sidebar()

    # Load data
    df_full = load_kpi_data(selected)
    config  = load_config(selected)
    company = config.get("company_name", selected)

    if df_full.empty:
        st.error(f"No KPI data found for client: {selected}")
        st.info("Run `python engine/kpi.py --client " + selected + "` first.")
        st.stop()

    # Apply period filter
    df = df_full.tail(filter_months).reset_index(drop=True)

    # Get period
    months = df["month"].dropna().astype(str).tolist()
    period = f"{months[0]} → {months[-1]}" if len(months) >= 2 else "N/A"

    # Generate insights
    insights = generate_insights(df, company)

    # Top bar
    col_title, col_period, col_refresh = st.columns([3, 2, 1])
    with col_title:
        st.markdown(
            f'<h2 style="color:{C["text"]};font-size:18px;font-weight:600;'
            f'margin-bottom:0">{company}</h2>',
            unsafe_allow_html=True
        )
    with col_period:
        st.markdown(
            f'<div style="padding-top:4px;font-size:11px;color:{C["text2"]}">'
            f'Period: <strong style="color:{C["primary"]}">{period}</strong> '
            f'({len(df)} months)</div>',
            unsafe_allow_html=True
        )

    # Tabs
    tabs = st.tabs([
        "📈 Overview",
        "💰 Revenue",
        "👥 Customers",
        "💹 Financial",
        "💸 Expenses",
        "⚡ Unit Economics",
        "🔬 Scenario Model",
    ])

    with tabs[0]:
        render_overview(df, insights)

    with tabs[1]:
        render_revenue(df, insights)

    with tabs[2]:
        render_customers(df, insights)

    with tabs[3]:
        render_financial(df, insights)

    with tabs[4]:
        render_expenses(df, insights)

    with tabs[5]:
        render_unit_economics(df, insights)

    with tabs[6]:
        render_scenario(df)


if __name__ == "__main__":
    main()
