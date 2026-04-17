"""
engine/financial_report.py  —  saas_intake/engine/ folder mein jaayegi

Generates professional financial reports in both PDF and Word (.docx) formats.

Features:
  - 100% dynamic — driven by kpi_summary.csv actual columns
  - Auto-generated insights based on real data trends
  - Charts in PDF (line, bar, pie)
  - Editable Word document
  - Professional financial English throughout

Sections (generated only if data available):
  1. Cover Page
  2. Executive Summary
  3. Revenue Analysis
  4. Customer & Retention Analysis
  5. Financial Health (P&L)
  6. Expense Breakdown
  7. Unit Economics
  8. Data Availability Notes

Usage:
  python engine/financial_report.py --client technova
  from engine.financial_report import run_financial_report
  run_financial_report("technova")
"""

import json
import argparse
import io
import warnings
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from pathlib import Path
from datetime import datetime

# ReportLab
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm, mm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT, TA_JUSTIFY
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, Image, HRFlowable, KeepTogether
)
from reportlab.platypus.flowables import HRFlowable

# python-docx
from docx import Document as DocxDocument
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

warnings.filterwarnings("ignore")

ROOT_DIR    = Path(__file__).parent.parent
CLIENTS_DIR = ROOT_DIR / "clients"

GREEN  = "\033[92m"
YELLOW = "\033[93m"
RED    = "\033[91m"
BLUE   = "\033[94m"
RESET  = "\033[0m"

def ok(msg):     print(f"  {GREEN}OK    {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}WARN  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}INFO  {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")

# ── Brand colors ───────────────────────────────────────────────
BRAND_DARK   = colors.HexColor("#1B2A4A")
BRAND_MID    = colors.HexColor("#2E5090")
BRAND_LIGHT  = colors.HexColor("#D6E4F7")
BRAND_TEAL   = colors.HexColor("#00838F")
BRAND_GREEN  = colors.HexColor("#1A7A4A")
BRAND_RED    = colors.HexColor("#C0392B")
BRAND_ORANGE = colors.HexColor("#E65100")
BRAND_GRAY   = colors.HexColor("#F5F7FA")
BRAND_TEXT   = colors.HexColor("#1B2A4A")

# Matplotlib hex equivalents
MPL_DARK  = "#1B2A4A"
MPL_MID   = "#2E5090"
MPL_TEAL  = "#00838F"
MPL_GREEN = "#1A7A4A"
MPL_RED   = "#C0392B"
MPL_AMBER = "#F39C12"
MPL_GRAY  = "#BDC3C7"

CUR = "Rs."


# ═══════════════════════════════════════════════════════════════
# DATA HELPERS
# ═══════════════════════════════════════════════════════════════

def load_kpi_data(kpi_path: Path) -> pd.DataFrame:
    df = pd.read_csv(kpi_path, dtype=str)
    df.columns = [c.strip() for c in df.columns]
    # Convert numeric columns
    for col in df.columns:
        if col != "month":
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def col(df: pd.DataFrame, name: str) -> "pd.Series | None":
    """Safely get a column — None if missing or all NaN."""
    if name not in df.columns:
        return None
    s = df[name]
    if s.isna().all():
        return None
    return s


def fmt_currency(val, compact=False) -> str:
    """Format number as Indian currency string."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/A"
    try:
        v = float(val)
        if compact:
            if abs(v) >= 1_00_00_000:
                return f"{CUR} {v/1_00_00_000:.1f} Cr"
            elif abs(v) >= 1_00_000:
                return f"{CUR} {v/1_00_000:.1f} L"
            elif abs(v) >= 1_000:
                return f"{CUR} {v/1_000:.1f} K"
        return f"{CUR} {v:,.0f}"
    except (ValueError, TypeError):
        return "N/A"


def fmt_pct(val, decimals=1) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/A"
    try:
        return f"{float(val):.{decimals}f}%"
    except (ValueError, TypeError):
        return "N/A"


def fmt_num(val, decimals=1) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/A"
    try:
        return f"{float(val):,.{decimals}f}"
    except (ValueError, TypeError):
        return "N/A"


def safe_val(series, idx=-1):
    """Get latest non-NaN value from series."""
    if series is None:
        return np.nan
    valid = series.dropna()
    if valid.empty:
        return np.nan
    if idx == -1:
        return valid.iloc[-1]
    return valid.iloc[idx] if idx < len(valid) else np.nan


def pct_change(series, periods=1):
    """Calculate period-over-period change."""
    if series is None:
        return np.nan
    valid = series.dropna()
    if len(valid) < periods + 1:
        return np.nan
    prev = valid.iloc[-(periods+1)]
    curr = valid.iloc[-1]
    if prev == 0:
        return np.nan
    return ((curr - prev) / abs(prev)) * 100


# ═══════════════════════════════════════════════════════════════
# AUTO INSIGHT GENERATOR
# ═══════════════════════════════════════════════════════════════

def generate_insights(df: pd.DataFrame, company: str) -> dict:
    """
    Generate plain English insights from actual data.
    100% dynamic — no hardcoded thresholds in text, derived from data.
    Returns dict of section -> list of insight strings.
    """
    insights = {
        "executive":  [],
        "revenue":    [],
        "customer":   [],
        "financial":  [],
        "expenses":   [],
        "unit_econ":  [],
    }

    actual = df.dropna(subset=["month"])

    # ── Revenue insights ──────────────────────────────────────
    mrr_s    = col(df, "MRR")
    rev_s    = col(df, "Total_Revenue")
    mom_s    = col(df, "Revenue_Growth_MoM_Pct")
    arr_s    = col(df, "ARR")

    if mrr_s is not None:
        latest_mrr = safe_val(mrr_s)
        mrr_change = pct_change(mrr_s)
        if not np.isnan(latest_mrr):
            insights["revenue"].append(
                f"Monthly Recurring Revenue stands at {fmt_currency(latest_mrr, compact=True)}, "
                f"reflecting the company's current subscription base."
            )
        if not np.isnan(mrr_change):
            direction = "increased" if mrr_change > 0 else "declined"
            insights["revenue"].append(
                f"MRR has {direction} by {fmt_pct(abs(mrr_change))} compared to the prior month, "
                f"indicating {'positive momentum in subscription growth' if mrr_change > 0 else 'a contraction in the recurring revenue base that warrants attention'}."
            )

    if arr_s is not None:
        latest_arr = safe_val(arr_s)
        if not np.isnan(latest_arr):
            insights["revenue"].append(
                f"Annualized Recurring Revenue (ARR) is projected at {fmt_currency(latest_arr, compact=True)}, "
                f"based on the current monthly run rate."
            )

    if mom_s is not None:
        avg_mom = mom_s.dropna().mean()
        if not np.isnan(avg_mom):
            insights["revenue"].append(
                f"The average Month-over-Month revenue growth rate across the reporting period is {fmt_pct(avg_mom)}, "
                f"{'demonstrating consistent expansion' if avg_mom > 5 else 'suggesting an opportunity to accelerate top-line growth'}."
            )

    # ── Customer insights ──────────────────────────────────────
    churn_s    = col(df, "Churn_Rate_Pct")
    new_cust_s = col(df, "New_Customers")
    active_s   = col(df, "Active_Customers")
    grr_s      = col(df, "GRR_Pct")
    nrr_s      = col(df, "NRR_Pct")

    if churn_s is not None:
        latest_churn = safe_val(churn_s)
        avg_churn    = churn_s.dropna().mean()
        if not np.isnan(latest_churn):
            churn_assessment = (
                "excellent retention performance" if latest_churn < 2
                else "acceptable retention" if latest_churn < 5
                else "elevated churn that requires immediate strategic focus"
            )
            insights["customer"].append(
                f"The current monthly customer churn rate is {fmt_pct(latest_churn)}, "
                f"which represents {churn_assessment}."
            )
        if not np.isnan(avg_churn) and not np.isnan(latest_churn):
            trend = "improved" if latest_churn < avg_churn else "deteriorated"
            insights["customer"].append(
                f"Churn has {trend} relative to the period average of {fmt_pct(avg_churn)}, "
                f"{'reflecting the effectiveness of retention initiatives' if latest_churn < avg_churn else 'suggesting that customer success efforts may need to be strengthened'}."
            )

    if new_cust_s is not None:
        total_new = new_cust_s.dropna().sum()
        avg_new   = new_cust_s.dropna().mean()
        if not np.isnan(total_new):
            insights["customer"].append(
                f"The company has acquired {int(total_new):,} new customers during the reporting period, "
                f"averaging {fmt_num(avg_new, 0)} new customers per month."
            )

    if active_s is not None:
        latest_active = safe_val(active_s)
        first_active  = safe_val(active_s, 0)
        if not np.isnan(latest_active) and not np.isnan(first_active) and first_active > 0:
            growth_pct = ((latest_active - first_active) / first_active) * 100
            insights["customer"].append(
                f"The active customer base has {'grown' if growth_pct >= 0 else 'contracted'} "
                f"by {fmt_pct(abs(growth_pct))} since the beginning of the reporting period, "
                f"reaching {int(latest_active):,} customers."
            )

    if nrr_s is not None:
        latest_nrr = safe_val(nrr_s)
        if not np.isnan(latest_nrr):
            nrr_assess = (
                "exceptional revenue expansion from existing customers" if latest_nrr > 110
                else "healthy net revenue retention" if latest_nrr > 100
                else "net revenue contraction from the existing customer base"
            )
            insights["customer"].append(
                f"Net Revenue Retention (NRR) stands at {fmt_pct(latest_nrr)}, "
                f"indicating {nrr_assess}."
            )

    # ── Financial insights ─────────────────────────────────────
    gm_s     = col(df, "Gross_Margin_Pct")
    np_s     = col(df, "Net_Profit")
    nm_s     = col(df, "Net_Margin_Pct")
    burn_s   = col(df, "Net_Burn_Rate")
    opex_s   = col(df, "Total_OpEx")
    r40_s    = col(df, "Rule_of_40")

    if gm_s is not None:
        latest_gm = safe_val(gm_s)
        if not np.isnan(latest_gm):
            gm_assess = (
                "strong unit economics" if latest_gm > 70
                else "moderate gross margins with room for improvement" if latest_gm > 50
                else "compressed gross margins that warrant a review of cost structure"
            )
            insights["financial"].append(
                f"The Gross Margin stands at {fmt_pct(latest_gm)}, reflecting {gm_assess}. "
                f"Note: Gross Margin is calculated using total operating expenses as a proxy "
                f"for COGS in the absence of separately tracked direct costs."
            )

    if np_s is not None:
        latest_np = safe_val(np_s)
        if not np.isnan(latest_np):
            profit_status = "profitable" if latest_np > 0 else "operating at a loss"
            insights["financial"].append(
                f"The company is currently {profit_status}, "
                f"with a net profit/(loss) of {fmt_currency(latest_np, compact=True)} in the most recent period."
            )

    if burn_s is not None:
        latest_burn = safe_val(burn_s)
        if not np.isnan(latest_burn) and latest_burn > 0:
            insights["financial"].append(
                f"The net monthly cash burn is {fmt_currency(latest_burn, compact=True)}, "
                f"representing the net cash consumed after accounting for revenue generated."
            )
        elif not np.isnan(latest_burn) and latest_burn <= 0:
            insights["financial"].append(
                f"The business is net cash flow positive, generating a surplus of "
                f"{fmt_currency(abs(latest_burn), compact=True)} per month after expenses."
            )

    if r40_s is not None:
        latest_r40 = safe_val(r40_s)
        if not np.isnan(latest_r40):
            r40_assess = (
                "excellent" if latest_r40 >= 60
                else "healthy" if latest_r40 >= 40
                else "below the benchmark threshold, suggesting a need to balance growth with profitability"
            )
            insights["financial"].append(
                f"The Rule of 40 score is {fmt_num(latest_r40, 1)}, which is considered {r40_assess}. "
                f"This composite metric combines revenue growth rate and profit margin as a measure of overall SaaS health."
            )

    # ── Expense insights ───────────────────────────────────────
    pct_opex_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")]
    if pct_opex_cols and opex_s is not None:
        latest_opex = safe_val(opex_s)
        if not np.isnan(latest_opex):
            insights["expenses"].append(
                f"Total operating expenditure in the most recent period is "
                f"{fmt_currency(latest_opex, compact=True)}."
            )
        # Largest expense category
        cat_vals = {}
        for c in pct_opex_cols:
            cat_s = col(df, c)
            if cat_s is not None:
                v = safe_val(cat_s)
                if not np.isnan(v):
                    cat_name = c.replace("_Pct_OpEx", "").replace("_", " ")
                    cat_vals[cat_name] = v
        if cat_vals:
            largest_cat  = max(cat_vals, key=cat_vals.get)
            largest_pct  = cat_vals[largest_cat]
            insights["expenses"].append(
                f"{largest_cat} represents the largest expense category at "
                f"{fmt_pct(largest_pct)} of total operating expenses, "
                f"which is {'consistent with industry norms for a SaaS business' if largest_cat.lower() in ['salaries', 'people', 'headcount'] else 'an area to monitor for cost efficiency'}."
            )

    # ── Unit economics insights ────────────────────────────────
    ltv_s    = col(df, "LTV")
    cac_s    = col(df, "CAC")
    ratio_s  = col(df, "LTV_CAC_Ratio")
    payback_s= col(df, "CAC_Payback_Months")
    arpu_s   = col(df, "ARPU")

    if arpu_s is not None:
        latest_arpu = safe_val(arpu_s)
        arpu_change = pct_change(arpu_s)
        if not np.isnan(latest_arpu):
            insights["unit_econ"].append(
                f"Average Revenue Per User (ARPU) is {fmt_currency(latest_arpu, compact=True)} per month"
                + (f", having {'increased' if not np.isnan(arpu_change) and arpu_change > 0 else 'declined'} "
                   f"by {fmt_pct(abs(arpu_change))} compared to the prior period."
                   if not np.isnan(arpu_change) else ".")
            )

    if ratio_s is not None:
        latest_ratio = safe_val(ratio_s)
        if not np.isnan(latest_ratio):
            ratio_assess = (
                "excellent unit economics, indicating highly efficient customer acquisition"
                if latest_ratio >= 5
                else "healthy unit economics above the 3x industry benchmark"
                if latest_ratio >= 3
                else "unit economics approaching the minimum viable threshold; a ratio below 3x warrants a review of acquisition costs and monetization strategy"
                if latest_ratio >= 1
                else "unfavorable unit economics where the cost to acquire customers exceeds their lifetime value"
            )
            insights["unit_econ"].append(
                f"The LTV to CAC ratio stands at {fmt_num(latest_ratio, 2)}x, "
                f"reflecting {ratio_assess}."
            )

    if payback_s is not None:
        latest_pb = safe_val(payback_s)
        if not np.isnan(latest_pb):
            pb_assess = (
                "an excellent payback period, enabling rapid reinvestment of recovered capital"
                if latest_pb <= 12
                else "a healthy payback period within the industry benchmark range"
                if latest_pb <= 18
                else "an extended payback period that increases the capital requirements for growth"
            )
            insights["unit_econ"].append(
                f"The CAC Payback Period is {fmt_num(latest_pb, 1)} months, representing {pb_assess}."
            )

    # ── Executive summary insights ─────────────────────────────
    # Pull 3-4 best headline metrics for the executive summary
    if mrr_s is not None:
        latest = safe_val(mrr_s)
        if not np.isnan(latest):
            insights["executive"].append(
                f"{company} reported Monthly Recurring Revenue of "
                f"{fmt_currency(latest, compact=True)} in the most recent period."
            )

    if churn_s is not None:
        latest = safe_val(churn_s)
        if not np.isnan(latest):
            insights["executive"].append(
                f"Customer churn rate is {fmt_pct(latest)} monthly, "
                f"{'indicating strong customer retention' if latest < 3 else 'highlighting an area requiring strategic focus'}."
            )

    if np_s is not None:
        latest = safe_val(np_s)
        if not np.isnan(latest):
            insights["executive"].append(
                f"The business {'achieved net profitability' if latest > 0 else 'recorded a net loss'} "
                f"of {fmt_currency(abs(latest), compact=True)} during the period."
            )

    if ratio_s is not None:
        latest = safe_val(ratio_s)
        if not np.isnan(latest):
            insights["executive"].append(
                f"LTV:CAC ratio of {fmt_num(latest, 2)}x "
                f"{'demonstrates strong unit economics' if latest >= 3 else 'suggests an opportunity to optimize acquisition economics'}."
            )

    return insights


# ═══════════════════════════════════════════════════════════════
# CHART GENERATOR
# ═══════════════════════════════════════════════════════════════

def make_chart(df: pd.DataFrame, col_names: list, chart_type: str,
               title: str, ylabel: str = "", xlabel: str = "Month",
               figsize=(10, 4), compact_y=False) -> "io.BytesIO | None":
    """
    Generate a matplotlib chart and return as BytesIO buffer.
    col_names: list of column names to plot
    chart_type: "line", "bar", "pie", "area"
    """
    # Get months
    months = df["month"].astype(str).tolist()

    # Filter to rows where at least one col has data
    plot_df = df[["month"] + [c for c in col_names if c in df.columns]].copy()
    plot_df = plot_df.dropna(subset=[c for c in col_names if c in df.columns], how="all")

    if plot_df.empty:
        return None

    available = [c for c in col_names if c in plot_df.columns
                 and not plot_df[c].isna().all()]
    if not available:
        return None

    months_plot = plot_df["month"].astype(str).tolist()
    colors_list = [MPL_DARK, MPL_TEAL, MPL_GREEN, MPL_AMBER, MPL_RED, MPL_GRAY]

    fig, ax = plt.subplots(figsize=figsize, dpi=120)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#FAFBFC")

    # Grid
    ax.yaxis.grid(True, linestyle="--", alpha=0.5, color="#CCCCCC")
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CCCCCC")
    ax.spines["bottom"].set_color("#CCCCCC")

    if chart_type == "pie":
        # Last non-NaN values for each col
        pie_vals  = []
        pie_lbls  = []
        pie_colors = []
        for i, c in enumerate(available):
            v = plot_df[c].dropna()
            if not v.empty:
                pie_vals.append(abs(v.iloc[-1]))
                pie_lbls.append(c.replace("_Pct_OpEx", "").replace("_", " "))
                pie_colors.append(colors_list[i % len(colors_list)])

        if not pie_vals:
            plt.close(fig)
            return None

        wedges, texts, autotexts = ax.pie(
            pie_vals, labels=pie_lbls, autopct="%1.1f%%",
            colors=pie_colors, startangle=90,
            textprops={"fontsize": 9, "color": "#333333"},
            wedgeprops={"edgecolor": "white", "linewidth": 1.5}
        )
        for at in autotexts:
            at.set_fontsize(8)
            at.set_color("white")
            at.set_fontweight("bold")

    elif chart_type == "bar":
        x      = np.arange(len(months_plot))
        width  = 0.8 / len(available)
        for i, c in enumerate(available):
            vals = plot_df[c].fillna(0).tolist()
            offset = (i - len(available)/2 + 0.5) * width
            bars = ax.bar(x + offset, vals, width,
                          label=c.replace("_", " "),
                          color=colors_list[i % len(colors_list)],
                          alpha=0.85, edgecolor="white", linewidth=0.5)

        ax.set_xticks(x)
        ax.set_xticklabels(months_plot, rotation=45, ha="right",
                           fontsize=8, color="#555555")

    elif chart_type == "area":
        for i, c in enumerate(available):
            vals = plot_df[c].tolist()
            ax.fill_between(months_plot, vals,
                            alpha=0.25, color=colors_list[i % len(colors_list)])
            ax.plot(months_plot, vals, color=colors_list[i % len(colors_list)],
                    linewidth=2, label=c.replace("_", " "),
                    marker="o", markersize=3)
        ax.set_xticklabels(months_plot, rotation=45, ha="right",
                           fontsize=8, color="#555555")

    else:  # line (default)
        for i, c in enumerate(available):
            vals = plot_df[c].tolist()
            ax.plot(months_plot, vals, color=colors_list[i % len(colors_list)],
                    linewidth=2.5, label=c.replace("_", " "),
                    marker="o", markersize=4,
                    markerfacecolor="white", markeredgewidth=1.5)
        plt.xticks(rotation=45, ha="right", fontsize=8, color="#555555")

    # Format y-axis
    if compact_y:
        ax.yaxis.set_major_formatter(
            plt.FuncFormatter(lambda x, _:
                f"{CUR}{x/1e7:.1f}Cr" if abs(x) >= 1e7
                else f"{CUR}{x/1e5:.1f}L" if abs(x) >= 1e5
                else f"{x:,.0f}")
        )

    ax.set_title(title, fontsize=11, fontweight="bold",
                 color=MPL_DARK, pad=10)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=9, color="#555555")
    if xlabel and chart_type != "pie":
        ax.set_xlabel(xlabel, fontsize=9, color="#555555")

    ax.tick_params(axis="y", labelsize=8, colors="#555555")

    if len(available) > 1:
        ax.legend(fontsize=8, framealpha=0.7,
                  loc="upper left", ncol=min(len(available), 3))

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", bbox_inches="tight",
                dpi=120, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════
# PDF REPORT
# ═══════════════════════════════════════════════════════════════

class PDFNumberedTemplate:
    """Page template with header, footer, and page numbers."""
    def __init__(self, company: str, period: str):
        self.company = company
        self.period  = period

    def __call__(self, canvas, doc):
        canvas.saveState()
        w, h = A4

        # Header bar
        canvas.setFillColor(BRAND_DARK)
        canvas.rect(0, h - 1.5*cm, w, 1.5*cm, fill=1, stroke=0)
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 9)
        canvas.drawString(1.5*cm, h - 1.0*cm, self.company)
        canvas.setFont("Helvetica", 8)
        canvas.drawRightString(w - 1.5*cm, h - 1.0*cm,
                               f"Financial Report  |  {self.period}")

        # Footer
        canvas.setFillColor(BRAND_GRAY)
        canvas.rect(0, 0, w, 1.2*cm, fill=1, stroke=0)
        canvas.setFillColor(BRAND_TEXT)
        canvas.setFont("Helvetica", 8)
        canvas.drawString(1.5*cm, 0.4*cm,
                          f"Confidential  |  Generated {datetime.today().strftime('%d %b %Y')}")
        canvas.drawRightString(w - 1.5*cm, 0.4*cm,
                               f"Page {doc.page}")

        # Thin accent line
        canvas.setStrokeColor(BRAND_TEAL)
        canvas.setLineWidth(2)
        canvas.line(0, h - 1.5*cm, w, h - 1.5*cm)

        canvas.restoreState()


def get_pdf_styles():
    """Return custom ReportLab paragraph styles."""
    styles = getSampleStyleSheet()

    custom = {
        "cover_title": ParagraphStyle(
            "cover_title", fontSize=28, leading=34,
            textColor=colors.white, alignment=TA_CENTER,
            fontName="Helvetica-Bold", spaceAfter=12
        ),
        "cover_sub": ParagraphStyle(
            "cover_sub", fontSize=14, leading=18,
            textColor=colors.HexColor("#D6E4F7"),
            alignment=TA_CENTER, fontName="Helvetica"
        ),
        "cover_meta": ParagraphStyle(
            "cover_meta", fontSize=11, leading=16,
            textColor=colors.HexColor("#A0B4C8"),
            alignment=TA_CENTER, fontName="Helvetica"
        ),
        "h1": ParagraphStyle(
            "h1", fontSize=16, leading=20,
            textColor=BRAND_DARK, fontName="Helvetica-Bold",
            spaceBefore=18, spaceAfter=8,
            borderPadding=(0, 0, 4, 0),
        ),
        "h2": ParagraphStyle(
            "h2", fontSize=13, leading=16,
            textColor=BRAND_MID, fontName="Helvetica-Bold",
            spaceBefore=12, spaceAfter=6,
        ),
        "body": ParagraphStyle(
            "body", fontSize=10, leading=15,
            textColor=BRAND_TEXT, fontName="Helvetica",
            alignment=TA_JUSTIFY, spaceAfter=6,
        ),
        "insight": ParagraphStyle(
            "insight", fontSize=10, leading=15,
            textColor=colors.HexColor("#1A3A2A"),
            fontName="Helvetica", alignment=TA_LEFT,
            spaceBefore=4, spaceAfter=4,
            leftIndent=12,
        ),
        "table_hdr": ParagraphStyle(
            "table_hdr", fontSize=9, leading=11,
            textColor=colors.white, fontName="Helvetica-Bold",
            alignment=TA_CENTER
        ),
        "table_cell": ParagraphStyle(
            "table_cell", fontSize=9, leading=11,
            textColor=BRAND_TEXT, fontName="Helvetica",
            alignment=TA_CENTER
        ),
        "table_label": ParagraphStyle(
            "table_label", fontSize=9, leading=11,
            textColor=BRAND_TEXT, fontName="Helvetica-Bold",
            alignment=TA_LEFT
        ),
        "note": ParagraphStyle(
            "note", fontSize=8, leading=11,
            textColor=colors.HexColor("#666666"),
            fontName="Helvetica-Oblique",
            spaceBefore=4, spaceAfter=4
        ),
        "kpi_card_val": ParagraphStyle(
            "kpi_card_val", fontSize=18, leading=22,
            textColor=colors.white, fontName="Helvetica-Bold",
            alignment=TA_CENTER
        ),
        "kpi_card_lbl": ParagraphStyle(
            "kpi_card_lbl", fontSize=8, leading=10,
            textColor=colors.HexColor("#A0B4C8"),
            fontName="Helvetica", alignment=TA_CENTER
        ),
    }
    return {**{k: styles[k] for k in styles.byName}, **custom}


def kpi_card_table(cards: list, styles: dict) -> "Table | None":
    """
    cards = [(label, value, color_hex), ...]
    Renders 3-per-row KPI hero cards.
    """
    if not cards:
        return None

    rows = []
    for i in range(0, len(cards), 3):
        chunk = cards[i:i+3]
        while len(chunk) < 3:
            chunk.append(("", "", "#F5F7FA"))

        row = []
        for label, value, color in chunk:
            cell_content = [
                Paragraph(str(value), styles["kpi_card_val"]),
                Spacer(1, 4),
                Paragraph(label, styles["kpi_card_lbl"]),
            ]
            row.append(cell_content)
        rows.append(row)

    t = Table(rows, colWidths=[5.5*cm, 5.5*cm, 5.5*cm],
              rowHeights=[2.8*cm] * len(rows))

    # Dynamic background colors per card
    ts_cmds = [
        ("GRID",    (0, 0), (-1, -1), 0.5, colors.white),
        ("ROWPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN",  (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN",   (0, 0), (-1, -1), "CENTRE"),
        ("ROUNDEDCORNERS", [4]),
    ]
    for ri, row_cards in enumerate(
            [cards[i:i+3] for i in range(0, len(cards), 3)]):
        for ci, (_, __, color) in enumerate(row_cards):
            ts_cmds.append(("BACKGROUND", (ci, ri), (ci, ri),
                             colors.HexColor(color)))

    t.setStyle(TableStyle(ts_cmds))
    return t


def data_table_pdf(headers: list, rows: list, styles: dict,
                   col_widths=None) -> Table:
    """Render a styled data table for PDF."""
    table_data = [[Paragraph(h, styles["table_hdr"]) for h in headers]]
    for row in rows:
        table_data.append([
            Paragraph(str(v), styles["table_label"] if i == 0
                      else styles["table_cell"])
            for i, v in enumerate(row)
        ])

    t = Table(table_data, colWidths=col_widths,
              repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (-1, 0),  BRAND_DARK),
        ("TEXTCOLOR",     (0, 0), (-1, 0),  colors.white),
        ("FONTNAME",      (0, 0), (-1, 0),  "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0), (-1, 0),  9),
        ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
        ("ALIGN",         (0, 1), (0, -1),  "LEFT"),
        ("GRID",          (0, 0), (-1, -1), 0.4, colors.HexColor("#DDDDDD")),
        ("ROWBACKGROUNDS",(0, 1), (-1, -1),
         [colors.HexColor("#F5F7FA"), colors.white]),
        ("FONTSIZE",      (0, 1), (-1, -1), 9),
        ("TOPPADDING",    (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING",   (0, 0), (-1, -1), 8),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 8),
    ]))
    return t


def section_divider(title: str, styles: dict) -> list:
    """Section header with accent line."""
    return [
        Spacer(1, 8),
        HRFlowable(width="100%", thickness=2,
                   color=BRAND_MID, spaceAfter=4),
        Paragraph(title, styles["h1"]),
        HRFlowable(width="30%", thickness=1,
                   color=BRAND_TEAL, spaceAfter=6),
    ]


def add_chart_to_story(buf, story: list, width=16*cm, height=7*cm):
    """Add chart buffer to PDF story."""
    if buf is None:
        return
    buf.seek(0)
    img = Image(buf, width=width, height=height)
    story.append(img)
    story.append(Spacer(1, 8))


def build_pdf(df: pd.DataFrame, insights: dict, company: str,
              period: str, out_path: Path):
    """Build the complete PDF report."""

    styles = get_pdf_styles()
    story  = []
    W      = 17*cm  # usable width

    # ── Cover Page ────────────────────────────────────────────
    story.append(Spacer(1, 4*cm))

    # Dark background cover block using table
    cover_data = [[
        Paragraph(company, styles["cover_title"]),
        Paragraph("Financial Performance Report", styles["cover_sub"]),
        Spacer(1, 0.6*cm),
        Paragraph(period, styles["cover_meta"]),
        Paragraph(
            f"Prepared: {datetime.today().strftime('%d %B %Y')}",
            styles["cover_meta"]
        ),
    ]]
    cover_t = Table(cover_data, colWidths=[W])
    cover_t.setStyle(TableStyle([
        ("BACKGROUND",   (0, 0), (-1, -1), BRAND_DARK),
        ("TOPPADDING",   (0, 0), (-1, -1), 40),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 40),
        ("LEFTPADDING",  (0, 0), (-1, -1), 30),
        ("RIGHTPADDING", (0, 0), (-1, -1), 30),
        ("ALIGN",        (0, 0), (-1, -1), "CENTRE"),
        ("VALIGN",       (0, 0), (-1, -1), "MIDDLE"),
    ]))
    story.append(cover_t)
    story.append(Spacer(1, 1.5*cm))

    # Confidentiality note
    story.append(Paragraph(
        "CONFIDENTIAL — This report contains proprietary financial information "
        "intended solely for internal management review.",
        styles["note"]
    ))
    story.append(PageBreak())

    # ── Executive Summary ─────────────────────────────────────
    story += section_divider("1.  Executive Summary", styles)

    # KPI hero cards — dynamic
    mrr_val  = safe_val(col(df, "MRR"))
    arr_val  = safe_val(col(df, "ARR"))
    rev_val  = safe_val(col(df, "Total_Revenue"))
    cust_val = safe_val(col(df, "Active_Customers"))
    churn_val= safe_val(col(df, "Churn_Rate_Pct"))
    gm_val   = safe_val(col(df, "Gross_Margin_Pct"))
    np_val   = safe_val(col(df, "Net_Profit"))
    ratio_val= safe_val(col(df, "LTV_CAC_Ratio"))

    cards = []
    card_defs = [
        ("MRR",              fmt_currency(mrr_val,  compact=True), "#1B2A4A"),
        ("ARR",              fmt_currency(arr_val,  compact=True), "#2E5090"),
        ("Total Revenue",    fmt_currency(rev_val,  compact=True), "#00838F"),
        ("Active Customers", fmt_num(cust_val, 0)
         if not np.isnan(cust_val) else "N/A",                     "#1A7A4A"),
        ("Churn Rate",       fmt_pct(churn_val),                   "#E65100"),
        ("Gross Margin",     fmt_pct(gm_val),                      "#6A1B9A"),
        ("Net Profit",       fmt_currency(np_val,   compact=True), "#00695C"),
        ("LTV : CAC",        f"{fmt_num(ratio_val, 2)}x"
         if not np.isnan(ratio_val) else "N/A",                    "#B71C1C"),
    ]
    for label, value, color in card_defs:
        if value not in ("N/A", "Rs. nan"):
            cards.append((label, value, color))

    ct = kpi_card_table(cards, styles)
    if ct:
        story.append(ct)
        story.append(Spacer(1, 12))

    # Executive insights
    story.append(Paragraph("Business Overview", styles["h2"]))
    for insight in insights["executive"]:
        story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))

    story.append(PageBreak())

    # ── Revenue Analysis ──────────────────────────────────────
    revenue_cols = [c for c in ["MRR", "Total_Revenue", "ARR",
                                 "New_MRR", "Churned_MRR", "Net_New_MRR"]
                    if c in df.columns and not df[c].isna().all()]
    if revenue_cols:
        story += section_divider("2.  Revenue Analysis", styles)

        for insight in insights["revenue"]:
            story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))
        story.append(Spacer(1, 8))

        # MRR trend chart
        mrr_chart = make_chart(
            df, ["MRR", "ARR"], "line",
            "Monthly and Annual Recurring Revenue Trend",
            ylabel="Amount (Rs.)", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_to_story(mrr_chart, story, width=W, height=6*cm)

        # Revenue growth chart
        if "Revenue_Growth_MoM_Pct" in df.columns:
            growth_chart = make_chart(
                df, ["Revenue_Growth_MoM_Pct"], "bar",
                "Month-over-Month Revenue Growth Rate (%)",
                ylabel="Growth (%)", figsize=(10, 3)
            )
            add_chart_to_story(growth_chart, story, width=W, height=5*cm)

        # Revenue table — last 6 months
        rev_table_cols = [c for c in ["month", "MRR", "ARR", "Total_Revenue",
                                       "Revenue_Growth_MoM_Pct"]
                          if c in df.columns]
        rev_df = df[rev_table_cols].dropna(
            subset=[c for c in rev_table_cols if c != "month"], how="all"
        ).tail(6)

        if not rev_df.empty:
            story.append(Paragraph("Revenue Summary — Last 6 Periods", styles["h2"]))
            hdr = []
            for c in rev_table_cols:
                labels = {"month": "Period", "MRR": "MRR", "ARR": "ARR",
                          "Total_Revenue": "Total Revenue",
                          "Revenue_Growth_MoM_Pct": "MoM Growth"}
                hdr.append(labels.get(c, c.replace("_", " ")))

            tbl_rows = []
            for _, r in rev_df.iterrows():
                row = []
                for c in rev_table_cols:
                    v = r.get(c, np.nan)
                    if c == "month":
                        row.append(str(v))
                    elif c == "Revenue_Growth_MoM_Pct":
                        row.append(fmt_pct(v))
                    else:
                        row.append(fmt_currency(v, compact=True))
                tbl_rows.append(row)

            cw = [3*cm] + [3.5*cm] * (len(rev_table_cols)-1)
            story.append(data_table_pdf(hdr, tbl_rows, styles, col_widths=cw))

        story.append(PageBreak())

    # ── Customer & Retention ──────────────────────────────────
    cust_cols = [c for c in ["New_Customers", "Active_Customers",
                              "Churn_Rate_Pct", "GRR_Pct", "NRR_Pct",
                              "SaaS_Quick_Ratio", "Logo_Retention_Rate_Pct"]
                 if c in df.columns and not df[c].isna().all()]
    if cust_cols:
        story += section_divider("3.  Customer & Retention Analysis", styles)

        for insight in insights["customer"]:
            story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))
        story.append(Spacer(1, 8))

        # Customer trend chart
        cust_chart = make_chart(
            df, ["Active_Customers", "New_Customers"], "area",
            "Customer Base Trend",
            ylabel="Number of Customers", figsize=(10, 3.5)
        )
        add_chart_to_story(cust_chart, story, width=W, height=6*cm)

        # Churn chart
        churn_chart = make_chart(
            df, ["Churn_Rate_Pct", "Revenue_Churn_Rate_Pct"], "line",
            "Monthly Churn Rate (%)",
            ylabel="Churn Rate (%)", figsize=(10, 3)
        )
        add_chart_to_story(churn_chart, story, width=W, height=5*cm)

        # Retention table
        ret_cols = [c for c in ["month", "Active_Customers", "New_Customers",
                                  "Churn_Rate_Pct", "GRR_Pct", "NRR_Pct"]
                    if c in df.columns]
        ret_df = df[ret_cols].dropna(
            subset=[c for c in ret_cols if c != "month"], how="all"
        ).tail(6)

        if not ret_df.empty:
            story.append(Paragraph("Customer Metrics — Last 6 Periods", styles["h2"]))
            hdr = [c.replace("_", " ").replace(" Pct", " %") for c in ret_cols]
            hdr[0] = "Period"
            tbl_rows = []
            for _, r in ret_df.iterrows():
                row = []
                for c in ret_cols:
                    v = r.get(c, np.nan)
                    if c == "month":
                        row.append(str(v))
                    elif "Pct" in c or "Rate" in c:
                        row.append(fmt_pct(v))
                    else:
                        row.append(fmt_num(v, 0) if not np.isnan(v)
                                   else "N/A")
                tbl_rows.append(row)
            cw = [3*cm] + [2.8*cm] * (len(ret_cols)-1)
            story.append(data_table_pdf(hdr, tbl_rows, styles, col_widths=cw))

        story.append(PageBreak())

    # ── Financial Health / P&L ────────────────────────────────
    fin_cols = [c for c in ["Total_Revenue", "COGS", "Gross_Profit",
                              "Gross_Margin_Pct", "Total_OpEx",
                              "Net_Profit", "Net_Margin_Pct", "EBITDA"]
                if c in df.columns and not df[c].isna().all()]
    if fin_cols:
        story += section_divider("4.  Financial Health", styles)

        for insight in insights["financial"]:
            story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))
        story.append(Spacer(1, 8))

        # P&L area chart
        pl_chart = make_chart(
            df, ["Total_Revenue", "Total_OpEx", "Net_Profit"], "area",
            "Revenue, Expenses & Net Profit Trend",
            ylabel="Amount (Rs.)", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_to_story(pl_chart, story, width=W, height=6*cm)

        # Margins chart
        margin_chart = make_chart(
            df, ["Gross_Margin_Pct", "Net_Margin_Pct"], "line",
            "Gross & Net Margin Trend (%)",
            ylabel="Margin (%)", figsize=(10, 3)
        )
        add_chart_to_story(margin_chart, story, width=W, height=5*cm)

        # P&L summary table
        pl_items = [
            ("Total Revenue",  "Total_Revenue",  "currency"),
            ("COGS",           "COGS",            "currency"),
            ("Gross Profit",   "Gross_Profit",    "currency"),
            ("Gross Margin",   "Gross_Margin_Pct","pct"),
            ("Total OpEx",     "Total_OpEx",      "currency"),
            ("Net Profit",     "Net_Profit",       "currency"),
            ("Net Margin",     "Net_Margin_Pct",  "pct"),
            ("EBITDA",         "EBITDA",          "currency"),
        ]
        avail_items = [(l, c, f) for l, c, f in pl_items if c in df.columns]
        if avail_items:
            story.append(Paragraph("Profit & Loss Summary — Latest Period", styles["h2"]))
            hdr = ["Line Item", "Latest Period", "Period Average"]
            tbl_rows = []
            for label, c, fmt_type in avail_items:
                s    = col(df, c)
                lat  = safe_val(s)
                avg  = s.dropna().mean() if s is not None else np.nan
                if fmt_type == "currency":
                    tbl_rows.append([label,
                                     fmt_currency(lat, compact=True),
                                     fmt_currency(avg, compact=True)])
                else:
                    tbl_rows.append([label, fmt_pct(lat), fmt_pct(avg)])
            story.append(data_table_pdf(hdr, tbl_rows, styles,
                                        col_widths=[6*cm, 5*cm, 5*cm]))

        story.append(PageBreak())

    # ── Expense Breakdown ─────────────────────────────────────
    pct_opex_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")
                     and not df[c].isna().all()]
    if pct_opex_cols:
        story += section_divider("5.  Expense Breakdown", styles)

        for insight in insights["expenses"]:
            story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))
        story.append(Spacer(1, 8))

        # Pie chart — latest period
        pie_chart = make_chart(
            df.tail(1), pct_opex_cols, "pie",
            "Expense Category Distribution — Latest Period",
            figsize=(8, 5)
        )
        add_chart_to_story(pie_chart, story, width=12*cm, height=9*cm)

        # Stacked bar — over time
        exp_bar = make_chart(
            df, pct_opex_cols, "bar",
            "Expense Category % of Total OpEx — Monthly",
            ylabel="% of OpEx", figsize=(10, 4)
        )
        add_chart_to_story(exp_bar, story, width=W, height=6*cm)

        # Table
        cat_names = [c.replace("_Pct_OpEx", "").replace("_", " ")
                     for c in pct_opex_cols]
        exp_df = df[["month"] + pct_opex_cols].dropna(how="all").tail(6)
        if not exp_df.empty:
            story.append(Paragraph("Expense Breakdown — Last 6 Periods (%)", styles["h2"]))
            hdr = ["Period"] + cat_names
            tbl_rows = []
            for _, r in exp_df.iterrows():
                row = [str(r["month"])]
                for c in pct_opex_cols:
                    row.append(fmt_pct(r.get(c, np.nan), 1))
                tbl_rows.append(row)
            cw = [3*cm] + [max(2.5*cm, 14*cm/len(pct_opex_cols))] * len(pct_opex_cols)
            story.append(data_table_pdf(hdr, tbl_rows, styles, col_widths=cw))

        story.append(PageBreak())

    # ── Unit Economics ────────────────────────────────────────
    ue_cols = [c for c in ["ARPU", "LTV", "CAC", "LTV_CAC_Ratio",
                             "CAC_Payback_Months"]
               if c in df.columns and not df[c].isna().all()]
    if ue_cols:
        story += section_divider("6.  Unit Economics", styles)

        for insight in insights["unit_econ"]:
            story.append(Paragraph(f"&#x2022;  {insight}", styles["insight"]))
        story.append(Spacer(1, 8))

        # LTV vs CAC chart
        ue_chart = make_chart(
            df, ["LTV", "CAC"], "line",
            "LTV vs CAC Trend",
            ylabel="Amount (Rs.)", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_to_story(ue_chart, story, width=W, height=6*cm)

        # LTV:CAC ratio chart
        ratio_chart = make_chart(
            df, ["LTV_CAC_Ratio"], "bar",
            "LTV : CAC Ratio — Monthly",
            ylabel="Ratio (x)", figsize=(10, 3)
        )
        add_chart_to_story(ratio_chart, story, width=W, height=5*cm)

        # UE table
        ue_items = [
            ("ARPU",             "ARPU",              "currency"),
            ("LTV",              "LTV",               "currency"),
            ("CAC",              "CAC",               "currency"),
            ("LTV : CAC Ratio",  "LTV_CAC_Ratio",     "ratio"),
            ("CAC Payback (mo)", "CAC_Payback_Months","number"),
        ]
        avail_ue = [(l, c, f) for l, c, f in ue_items if c in df.columns]
        if avail_ue:
            story.append(Paragraph("Unit Economics Summary", styles["h2"]))
            hdr = ["Metric", "Latest Period", "Period Average"]
            tbl_rows = []
            for label, c, fmt_type in avail_ue:
                s   = col(df, c)
                lat = safe_val(s)
                avg = s.dropna().mean() if s is not None else np.nan
                if fmt_type == "currency":
                    tbl_rows.append([label,
                                     fmt_currency(lat, compact=True),
                                     fmt_currency(avg, compact=True)])
                elif fmt_type == "pct":
                    tbl_rows.append([label, fmt_pct(lat), fmt_pct(avg)])
                elif fmt_type == "ratio":
                    tbl_rows.append([label,
                                     f"{fmt_num(lat, 2)}x" if not np.isnan(lat) else "N/A",
                                     f"{fmt_num(avg, 2)}x" if not np.isnan(avg) else "N/A"])
                else:
                    tbl_rows.append([label, fmt_num(lat, 1), fmt_num(avg, 1)])
            story.append(data_table_pdf(hdr, tbl_rows, styles,
                                        col_widths=[6*cm, 5*cm, 5*cm]))

    # ── Data Availability Notes ───────────────────────────────
    story.append(PageBreak())
    story += section_divider("7.  Data Availability & Methodology Notes", styles)

    # Show what was and wasn't available
    available_kpis = [c for c in df.columns if c != "month"
                      and not df[c].isna().all()]
    unavailable_kpis = [c for c in df.columns if c != "month"
                        and df[c].isna().all()]

    story.append(Paragraph("Metrics Successfully Calculated", styles["h2"]))
    for kpi in available_kpis:
        story.append(Paragraph(
            f"&#x2022;  {kpi.replace('_', ' ')}",
            styles["insight"]
        ))

    if unavailable_kpis:
        story.append(Spacer(1, 8))
        story.append(Paragraph("Metrics Not Available in Source Data", styles["h2"]))
        for kpi in unavailable_kpis:
            story.append(Paragraph(
                f"&#x2022;  {kpi.replace('_', ' ')} — "
                "Data not available for this reporting period.",
                styles["note"]
            ))

    story.append(Spacer(1, 12))
    story.append(Paragraph(
        "Note: Gross Profit and Gross Margin are calculated using total operating "
        "expenses as a proxy for Cost of Goods Sold (COGS), as COGS is not "
        "tracked separately in the source data. This may result in a conservative "
        "representation of gross margins. All other metrics follow industry-standard "
        "SaaS definitions.",
        styles["note"]
    ))

    # Build PDF
    template = PDFNumberedTemplate(company, period)
    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=A4,
        leftMargin=2*cm, rightMargin=2*cm,
        topMargin=2.5*cm, bottomMargin=2*cm,
        title=f"{company} — Financial Report",
        author="SaaS Intake System"
    )
    doc.build(story, onFirstPage=template, onLaterPages=template)
    ok(f"PDF saved → {out_path.name}")


# ═══════════════════════════════════════════════════════════════
# WORD REPORT
# ═══════════════════════════════════════════════════════════════

def set_cell_bg(cell, hex_color: str):
    """Set Word table cell background color."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color.lstrip("#"))
    tcPr.append(shd)


def word_heading(doc, text: str, level: int = 1):
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.runs[0] if p.runs else p.add_run(text)
    run.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    return p


def word_para(doc, text: str, bold=False, italic=False,
              color=None, size=10, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p   = doc.add_paragraph()
    p.alignment = alignment
    run = p.add_run(text)
    run.bold      = bold
    run.italic    = italic
    run.font.size = Pt(size)
    if color:
        r, g, b = int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16)
        run.font.color.rgb = RGBColor(r, g, b)
    return p


def word_bullet(doc, text: str):
    p   = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    run.font.size = Pt(10)
    return p


def word_kpi_table(doc, cards: list):
    """3-column KPI summary table."""
    if not cards:
        return
    rows_needed = (len(cards) + 2) // 3
    t = doc.add_table(rows=rows_needed * 2, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style     = "Table Grid"

    for i, (label, value, color) in enumerate(cards):
        row_val = (i // 3) * 2
        row_lbl = row_val + 1
        col_idx = i % 3

        # Value cell
        v_cell = t.cell(row_val, col_idx)
        v_cell.text = str(value)
        v_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = v_cell.paragraphs[0].runs[0]
        run.bold       = True
        run.font.size  = Pt(16)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_bg(v_cell, color)

        # Label cell
        l_cell = t.cell(row_lbl, col_idx)
        l_cell.text = label
        l_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        lrun = l_cell.paragraphs[0].runs[0]
        lrun.font.size  = Pt(9)
        lrun.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_bg(l_cell, color)

    doc.add_paragraph()


def word_data_table(doc, headers: list, rows: list, col_widths=None):
    """Styled data table in Word."""
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style     = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Set column widths
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)

    # Header row
    hdr_row = t.rows[0]
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.text = h
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cell.paragraphs[0].runs[0]
        run.bold       = True
        run.font.size  = Pt(9)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_bg(cell, "#1B2A4A")

    # Data rows
    for ri, row_data in enumerate(rows):
        tr = t.rows[ri + 1]
        bg = "#F5F7FA" if ri % 2 == 0 else "#FFFFFF"
        for ci, val in enumerate(row_data):
            cell = tr.cells[ci]
            cell.text = str(val)
            cell.paragraphs[0].alignment = (
                WD_ALIGN_PARAGRAPH.LEFT if ci == 0
                else WD_ALIGN_PARAGRAPH.CENTER
            )
            run = cell.paragraphs[0].runs[0]
            run.font.size = Pt(9)
            set_cell_bg(cell, bg)

    doc.add_paragraph()


def add_chart_word(doc, buf, width_inches=6.0):
    """Add chart image to Word document."""
    if buf is None:
        return
    buf.seek(0)
    doc.add_picture(buf, width=Inches(width_inches))
    last_para = doc.paragraphs[-1]
    last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()


def build_word(df: pd.DataFrame, insights: dict, company: str,
               period: str, out_path: Path):
    """Build the complete Word (.docx) report."""

    doc = DocxDocument()

    # Page setup
    section = doc.sections[0]
    section.page_width  = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = section.right_margin   = Cm(2.5)
    section.top_margin  = section.bottom_margin  = Cm(2)

    # Default font
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    # ── Cover Page ────────────────────────────────────────────
    doc.add_paragraph()
    doc.add_paragraph()

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_p.add_run(company)
    title_run.bold      = True
    title_run.font.size = Pt(28)
    title_run.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = sub_p.add_run("Financial Performance Report")
    sub_run.font.size  = Pt(16)
    sub_run.font.color.rgb = RGBColor(0x2E, 0x50, 0x90)

    doc.add_paragraph()
    period_p = doc.add_paragraph()
    period_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_run = period_p.add_run(period)
    p_run.font.size  = Pt(12)
    p_run.font.color.rgb = RGBColor(0x45, 0x5A, 0x64)

    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d_run = date_p.add_run(
        f"Prepared: {datetime.today().strftime('%d %B %Y')}")
    d_run.font.size  = Pt(11)
    d_run.font.color.rgb = RGBColor(0x45, 0x5A, 0x64)

    doc.add_paragraph()
    conf_p = doc.add_paragraph()
    conf_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_run = conf_p.add_run(
        "CONFIDENTIAL — For Internal Management Use Only")
    c_run.bold      = True
    c_run.font.size = Pt(9)
    c_run.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)

    doc.add_page_break()

    # ── Executive Summary ─────────────────────────────────────
    word_heading(doc, "1.  Executive Summary", level=1)

    # KPI cards
    mrr_val   = safe_val(col(df, "MRR"))
    arr_val   = safe_val(col(df, "ARR"))
    rev_val   = safe_val(col(df, "Total_Revenue"))
    cust_val  = safe_val(col(df, "Active_Customers"))
    churn_val = safe_val(col(df, "Churn_Rate_Pct"))
    gm_val    = safe_val(col(df, "Gross_Margin_Pct"))
    np_val    = safe_val(col(df, "Net_Profit"))
    ratio_val = safe_val(col(df, "LTV_CAC_Ratio"))

    card_defs = [
        ("MRR",           fmt_currency(mrr_val,  compact=True), "#1B2A4A"),
        ("ARR",           fmt_currency(arr_val,  compact=True), "#2E5090"),
        ("Total Revenue", fmt_currency(rev_val,  compact=True), "#00838F"),
        ("Active Customers",
         fmt_num(cust_val, 0) if not np.isnan(cust_val) else "N/A", "#1A7A4A"),
        ("Churn Rate",    fmt_pct(churn_val),                   "#E65100"),
        ("Gross Margin",  fmt_pct(gm_val),                      "#6A1B9A"),
        ("Net Profit",    fmt_currency(np_val,   compact=True), "#00695C"),
        ("LTV : CAC",
         f"{fmt_num(ratio_val, 2)}x" if not np.isnan(ratio_val) else "N/A", "#B71C1C"),
    ]
    valid_cards = [(l, v, c) for l, v, c in card_defs
                   if v not in ("N/A", "Rs. nan")]
    word_kpi_table(doc, valid_cards)

    word_heading(doc, "Business Overview", level=2)
    for insight in insights["executive"]:
        word_bullet(doc, insight)

    doc.add_page_break()

    # ── Revenue Analysis ──────────────────────────────────────
    rev_cols = [c for c in ["MRR", "Total_Revenue", "ARR",
                             "New_MRR", "Churned_MRR"]
                if c in df.columns and not df[c].isna().all()]
    if rev_cols:
        word_heading(doc, "2.  Revenue Analysis", level=1)
        for insight in insights["revenue"]:
            word_bullet(doc, insight)
        doc.add_paragraph()

        mrr_chart = make_chart(
            df, ["MRR", "ARR"], "line",
            "MRR and ARR Trend", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_word(doc, mrr_chart, width_inches=6)

        if "Revenue_Growth_MoM_Pct" in df.columns:
            g_chart = make_chart(
                df, ["Revenue_Growth_MoM_Pct"], "bar",
                "Month-over-Month Revenue Growth (%)", figsize=(10, 3)
            )
            add_chart_word(doc, g_chart, width_inches=6)

        # Table
        rev_tbl_cols = [c for c in ["month", "MRR", "ARR",
                                      "Total_Revenue", "Revenue_Growth_MoM_Pct"]
                        if c in df.columns]
        rev_df = df[rev_tbl_cols].dropna(
            subset=[c for c in rev_tbl_cols if c != "month"], how="all"
        ).tail(6)
        if not rev_df.empty:
            word_heading(doc, "Revenue Summary — Last 6 Periods", level=2)
            hdr = [{"month": "Period", "MRR": "MRR", "ARR": "ARR",
                    "Total_Revenue": "Total Revenue",
                    "Revenue_Growth_MoM_Pct": "MoM Growth"}.get(c, c)
                   for c in rev_tbl_cols]
            tbl_rows = []
            for _, r in rev_df.iterrows():
                row = []
                for c in rev_tbl_cols:
                    v = r.get(c, np.nan)
                    if c == "month":
                        row.append(str(v))
                    elif "Pct" in c:
                        row.append(fmt_pct(v))
                    else:
                        row.append(fmt_currency(v, compact=True))
                tbl_rows.append(row)
            word_data_table(doc, hdr, tbl_rows)

        doc.add_page_break()

    # ── Customer & Retention ──────────────────────────────────
    cust_data_cols = [c for c in ["New_Customers", "Active_Customers",
                                   "Churn_Rate_Pct", "GRR_Pct", "NRR_Pct"]
                      if c in df.columns and not df[c].isna().all()]
    if cust_data_cols:
        word_heading(doc, "3.  Customer & Retention Analysis", level=1)
        for insight in insights["customer"]:
            word_bullet(doc, insight)
        doc.add_paragraph()

        cust_chart = make_chart(
            df, ["Active_Customers", "New_Customers"], "area",
            "Customer Base Trend", figsize=(10, 3.5)
        )
        add_chart_word(doc, cust_chart, width_inches=6)

        churn_chart = make_chart(
            df, ["Churn_Rate_Pct"], "line",
            "Monthly Churn Rate (%)", figsize=(10, 3)
        )
        add_chart_word(doc, churn_chart, width_inches=6)

        ret_tbl_cols = [c for c in ["month", "Active_Customers",
                                     "New_Customers", "Churn_Rate_Pct",
                                     "GRR_Pct", "NRR_Pct"]
                        if c in df.columns]
        ret_df = df[ret_tbl_cols].dropna(
            subset=[c for c in ret_tbl_cols if c != "month"], how="all"
        ).tail(6)
        if not ret_df.empty:
            word_heading(doc, "Customer Metrics — Last 6 Periods", level=2)
            hdr = [c.replace("_", " ").replace(" Pct", " %")
                   for c in ret_tbl_cols]
            hdr[0] = "Period"
            tbl_rows = []
            for _, r in ret_df.iterrows():
                row = []
                for c in ret_tbl_cols:
                    v = r.get(c, np.nan)
                    if c == "month":
                        row.append(str(v))
                    elif "Pct" in c or "Rate" in c:
                        row.append(fmt_pct(v))
                    else:
                        row.append(fmt_num(v, 0) if not np.isnan(v) else "N/A")
                tbl_rows.append(row)
            word_data_table(doc, hdr, tbl_rows)

        doc.add_page_break()

    # ── Financial Health ──────────────────────────────────────
    fin_data_cols = [c for c in ["Total_Revenue", "COGS", "Gross_Profit",
                                  "Gross_Margin_Pct", "Total_OpEx",
                                  "Net_Profit", "Net_Margin_Pct"]
                     if c in df.columns and not df[c].isna().all()]
    if fin_data_cols:
        word_heading(doc, "4.  Financial Health", level=1)
        for insight in insights["financial"]:
            word_bullet(doc, insight)
        doc.add_paragraph()

        pl_chart = make_chart(
            df, ["Total_Revenue", "Total_OpEx", "Net_Profit"], "area",
            "Revenue, Expenses & Net Profit", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_word(doc, pl_chart, width_inches=6)

        margin_chart = make_chart(
            df, ["Gross_Margin_Pct", "Net_Margin_Pct"], "line",
            "Gross & Net Margin (%)", figsize=(10, 3)
        )
        add_chart_word(doc, margin_chart, width_inches=6)

        pl_items = [
            ("Total Revenue",  "Total_Revenue",  "currency"),
            ("COGS",           "COGS",            "currency"),
            ("Gross Profit",   "Gross_Profit",    "currency"),
            ("Gross Margin %", "Gross_Margin_Pct","pct"),
            ("Total OpEx",     "Total_OpEx",      "currency"),
            ("Net Profit",     "Net_Profit",       "currency"),
            ("Net Margin %",   "Net_Margin_Pct",  "pct"),
        ]
        avail_pl = [(l, c, f) for l, c, f in pl_items if c in df.columns]
        if avail_pl:
            word_heading(doc, "P&L Summary — Latest Period vs Average", level=2)
            hdr = ["Line Item", "Latest Period", "Period Average"]
            tbl_rows = []
            for label, c, fmt_type in avail_pl:
                s   = col(df, c)
                lat = safe_val(s)
                avg = s.dropna().mean() if s is not None else np.nan
                if fmt_type == "currency":
                    tbl_rows.append([label,
                                     fmt_currency(lat, compact=True),
                                     fmt_currency(avg, compact=True)])
                else:
                    tbl_rows.append([label, fmt_pct(lat), fmt_pct(avg)])
            word_data_table(doc, hdr, tbl_rows, col_widths=[7, 5, 5])

        doc.add_page_break()

    # ── Expense Breakdown ─────────────────────────────────────
    pct_cols = [c for c in df.columns if c.endswith("_Pct_OpEx")
                and not df[c].isna().all()]
    if pct_cols:
        word_heading(doc, "5.  Expense Breakdown", level=1)
        for insight in insights["expenses"]:
            word_bullet(doc, insight)
        doc.add_paragraph()

        pie = make_chart(df.tail(1), pct_cols, "pie",
                         "Expense Category Distribution", figsize=(8, 5))
        add_chart_word(doc, pie, width_inches=5)

        exp_bar = make_chart(df, pct_cols, "bar",
                             "Expense Category % of OpEx — Monthly",
                             ylabel="% of OpEx", figsize=(10, 4))
        add_chart_word(doc, exp_bar, width_inches=6)

        cat_names = [c.replace("_Pct_OpEx", "").replace("_", " ")
                     for c in pct_cols]
        exp_df = df[["month"] + pct_cols].dropna(how="all").tail(6)
        if not exp_df.empty:
            word_heading(doc, "Expense Breakdown — Last 6 Periods (%)", level=2)
            hdr = ["Period"] + cat_names
            tbl_rows = []
            for _, r in exp_df.iterrows():
                row = [str(r["month"])]
                for c in pct_cols:
                    row.append(fmt_pct(r.get(c, np.nan), 1))
                tbl_rows.append(row)
            word_data_table(doc, hdr, tbl_rows)

        doc.add_page_break()

    # ── Unit Economics ────────────────────────────────────────
    ue_data_cols = [c for c in ["ARPU", "LTV", "CAC",
                                  "LTV_CAC_Ratio", "CAC_Payback_Months"]
                    if c in df.columns and not df[c].isna().all()]
    if ue_data_cols:
        word_heading(doc, "6.  Unit Economics", level=1)
        for insight in insights["unit_econ"]:
            word_bullet(doc, insight)
        doc.add_paragraph()

        ue_chart = make_chart(
            df, ["LTV", "CAC"], "line",
            "LTV vs CAC Trend", compact_y=True, figsize=(10, 3.5)
        )
        add_chart_word(doc, ue_chart, width_inches=6)

        ue_items = [
            ("ARPU",             "ARPU",              "currency"),
            ("LTV",              "LTV",               "currency"),
            ("CAC",              "CAC",               "currency"),
            ("LTV : CAC Ratio",  "LTV_CAC_Ratio",     "ratio"),
            ("CAC Payback (mo)", "CAC_Payback_Months","number"),
        ]
        avail_ue = [(l, c, f) for l, c, f in ue_items if c in df.columns]
        if avail_ue:
            word_heading(doc, "Unit Economics Summary", level=2)
            hdr = ["Metric", "Latest Period", "Period Average"]
            tbl_rows = []
            for label, c, fmt_type in avail_ue:
                s   = col(df, c)
                lat = safe_val(s)
                avg = s.dropna().mean() if s is not None else np.nan
                if fmt_type == "currency":
                    tbl_rows.append([label,
                                     fmt_currency(lat, compact=True),
                                     fmt_currency(avg, compact=True)])
                elif fmt_type == "ratio":
                    tbl_rows.append([label,
                                     f"{fmt_num(lat, 2)}x"
                                     if not np.isnan(lat) else "N/A",
                                     f"{fmt_num(avg, 2)}x"
                                     if not np.isnan(avg) else "N/A"])
                else:
                    tbl_rows.append([label, fmt_num(lat, 1), fmt_num(avg, 1)])
            word_data_table(doc, hdr, tbl_rows, col_widths=[7, 5, 5])

    # ── Data Notes ────────────────────────────────────────────
    doc.add_page_break()
    word_heading(doc, "7.  Data Availability & Methodology Notes", level=1)

    available_kpis   = [c for c in df.columns if c != "month"
                        and not df[c].isna().all()]
    unavailable_kpis = [c for c in df.columns if c != "month"
                        and df[c].isna().all()]

    word_heading(doc, "Metrics Successfully Calculated", level=2)
    for kpi in available_kpis:
        word_bullet(doc, kpi.replace("_", " "))

    if unavailable_kpis:
        word_heading(doc, "Metrics Not Available", level=2)
        for kpi in unavailable_kpis:
            word_bullet(doc, f"{kpi.replace('_', ' ')} — "
                        "Data not available in the source files.")

    doc.add_paragraph()
    note_p   = doc.add_paragraph()
    note_run = note_p.add_run(
        "Methodology Note: Gross Profit and Gross Margin are calculated using "
        "total operating expenses as a proxy for COGS. This may result in "
        "a conservative representation of margins. All other metrics follow "
        "industry-standard SaaS definitions."
    )
    note_run.italic    = True
    note_run.font.size = Pt(9)
    note_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.save(str(out_path))
    ok(f"Word saved → {out_path.name}")


# ═══════════════════════════════════════════════════════════════
# MAIN RUNNER
# ═══════════════════════════════════════════════════════════════

def run_financial_report(client_name: str) -> dict:
    client_dir = CLIENTS_DIR / client_name
    config_path = client_dir / "config.json"
    kpi_dir     = client_dir / "output" / "kpi"
    report_dir  = client_dir / "output" / "reports"
    report_dir.mkdir(parents=True, exist_ok=True)

    if not config_path.exists():
        print(f"  ERROR: config.json not found: {config_path}")
        return {}

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
    company = config.get("company_name", client_name)

    kpi_path = kpi_dir / "kpi_summary.csv"
    if not kpi_path.exists():
        print("  ERROR: kpi_summary.csv not found — run kpi.py first")
        return {}

    df = load_kpi_data(kpi_path)
    info(f"Loaded kpi_summary.csv — {len(df)} months, "
         f"{len(df.columns)} columns")

    # Period string
    months = df["month"].dropna().astype(str).tolist()
    period = (f"{months[0]} to {months[-1]}"
              if len(months) >= 2 else months[0] if months else "N/A")

    print(f"\n{'='*55}")
    print(f"  FINANCIAL REPORT GENERATOR")
    print(f"  Company : {company}")
    print(f"  Period  : {period}")
    print(f"  Months  : {len(df)}")
    print(f"{'='*55}\n")

    # Generate insights
    header("GENERATING INSIGHTS")
    insights = generate_insights(df, company)
    total_insights = sum(len(v) for v in insights.values())
    ok(f"{total_insights} insights generated across "
       f"{len([k for k, v in insights.items() if v])} sections")

    date_str = datetime.today().strftime("%Y%m%d")
    results  = {}

    # PDF
    header("BUILDING PDF REPORT")
    pdf_path = report_dir / f"financial_report_{client_name}_{date_str}.pdf"
    try:
        build_pdf(df, insights, company, period, pdf_path)
        results["pdf"] = str(pdf_path)
    except Exception as e:
        print(f"  ERROR building PDF: {e}")
        import traceback
        traceback.print_exc()

    # Word
    header("BUILDING WORD REPORT")
    docx_path = report_dir / f"financial_report_{client_name}_{date_str}.docx"
    try:
        build_word(df, insights, company, period, docx_path)
        results["docx"] = str(docx_path)
    except Exception as e:
        print(f"  ERROR building Word: {e}")
        import traceback
        traceback.print_exc()

    header("REPORTS SAVED")
    for fmt, path in results.items():
        ok(f"{fmt.upper()} → {path}")

    print(f"\n  Run: python engine/financial_report.py "
          f"--client {client_name}\n")
    return results


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Financial Report Generator (PDF + Word)")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    args = parser.parse_args()
    run_financial_report(args.client)