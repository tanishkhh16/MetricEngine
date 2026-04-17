"""
engine/excel_report.py  —  saas_intake/engine/ folder mein jaayegi

Kaam:
  - clients/{client}/output/kpi/kpi_summary.csv padho
  - Jo columns available hain unse automatically sheets banao
  - Koi bhi column hardcode nahi — sab dynamic
  - Industry-level Excel report banao

Design:
  - kpi_summary.csv ke actual columns se driven
  - Jo column nahi → sheet/row skip
  - Naya client, alag columns → automatically handle
  - NaN cells → grey "N/A"
  - Color coding — good/bad/neutral thresholds

Sheets (jo bhi data available ho):
  1. Dashboard       — latest month snapshot + last 6 months trend
  2. Monthly KPIs    — saare KPI columns monthly table
  3. Revenue         — revenue related columns
  4. Customer        — customer related columns
  5. Retention       — GRR, NRR, Quick Ratio
  6. Expenses        — expense breakdown
  7. Financial       — P&L style
  8. Unit Economics  — LTV, CAC, Payback
  9. Formula Notes   — kpi_formula_notes.txt ka content

Usage:
  python engine/excel_report.py --client technova
  from engine.excel_report import run_report
  run_report("technova")
"""

import json
import argparse
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT_DIR    = Path(__file__).parent.parent
CLIENTS_DIR = ROOT_DIR / "clients"

GREEN  = "\033[92m"
YELLOW = "\033[93m"
RED    = "\033[91m"
BLUE   = "\033[94m"
RESET  = "\033[0m"

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}ℹ️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ═══════════════════════════════════════════════════════════════
# COLOR PALETTE
# ═══════════════════════════════════════════════════════════════

DARK_BLUE    = "1B2A4A"
MID_BLUE     = "2E5090"
LIGHT_BLUE   = "D6E4F7"
ACCENT_TEAL  = "00838F"
GREEN_BG     = "1A7A4A"
LIGHT_GREEN  = "E8F5E9"
RED_BG       = "C0392B"
LIGHT_RED    = "FADBD8"
ORANGE       = "E65100"
AMBER        = "FFF3CD"
PURPLE       = "6A1B9A"
WHITE        = "FFFFFF"
GRAY         = "F5F7FA"
MID_GRAY     = "CFD8DC"
DARK_GRAY    = "455A64"

CUR      = "Rs."
NUM_FMT  = '#,##0;-#,##0;"-"'
PCT_FMT  = '0.00%;-0.00%;"-"'
RATIO_FMT= '0.00x;-0.00x;"-"'
INT_FMT  = '#,##0;-#,##0;"-"'


# ═══════════════════════════════════════════════════════════════
# KPI METADATA — thresholds aur formatting
# Sirf column naam → (display_name, format, good_high, warn, bad)
# ═══════════════════════════════════════════════════════════════

KPI_META = {
    # Revenue
    "MRR":                       ("MRR",                    "currency", True,  None, None),
    "ARR":                       ("ARR",                    "currency", True,  None, None),
    "New_MRR":                   ("New MRR",                "currency", True,  None, None),
    "Churned_MRR":               ("Churned MRR",            "currency", False, None, None),
    "Net_New_MRR":               ("Net New MRR",            "currency", True,  None, None),
    "Total_Revenue":             ("Total Revenue",          "currency", True,  None, None),
    "Revenue_Growth_MoM_Pct":    ("Revenue Growth MoM%",   "pct",      True,  5,    0),
    "Revenue_Growth_YoY_Pct":    ("Revenue Growth YoY%",   "pct",      True,  30,   0),
    "ARPU":                      ("ARPU",                   "currency", True,  None, None),
    # Customer
    "Churn_Rate_Pct":            ("Churn Rate %",           "pct",      False, 5,    10),
    "Revenue_Churn_Rate_Pct":    ("Revenue Churn Rate %",   "pct",      False, 2,    5),
    "New_Customers":             ("New Customers",          "int",      True,  None, None),
    "Active_Customers":          ("Active Customers",       "int",      True,  None, None),
    "Customer_Growth_Rate_Pct":  ("Customer Growth Rate %", "pct",      True,  5,    0),
    "Logo_Retention_Rate_Pct":   ("Logo Retention Rate %",  "pct",      True,  90,   80),
    # Retention
    "GRR_Pct":                   ("GRR %",                  "pct",      True,  85,   70),
    "NRR_Pct":                   ("NRR %",                  "pct",      True,  100,  85),
    "SaaS_Quick_Ratio":          ("SaaS Quick Ratio",       "ratio",    True,  4,    1),
    # Expenses
    "Total_OpEx":                ("Total OpEx",             "currency", False, None, None),
    "Gross_Burn_Rate":           ("Gross Burn Rate",        "currency", False, None, None),
    "Net_Burn_Rate":             ("Net Burn Rate",          "currency", False, None, None),
    "COGS":                      ("COGS",                   "currency", False, None, None),
    # Financial
    "Gross_Profit":              ("Gross Profit",           "currency", True,  None, None),
    "Gross_Margin_Pct":          ("Gross Margin %",         "pct",      True,  70,   50),
    "Net_Profit":                ("Net Profit",             "currency", True,  None, None),
    "Net_Margin_Pct":            ("Net Margin %",           "pct",      True,  10,   0),
    "EBITDA":                    ("EBITDA",                 "currency", True,  None, None),
    "Rule_of_40":                ("Rule of 40",             "number",   True,  40,   20),
    # Unit Economics
    "LTV":                       ("LTV",                    "currency", True,  None, None),
    "CAC":                       ("CAC",                    "currency", False, None, None),
    "LTV_CAC_Ratio":             ("LTV:CAC Ratio",          "ratio",    True,  3,    1),
    "CAC_Payback_Months":        ("CAC Payback (months)",   "number",   False, 18,   36),
}

# Sheet ke liye column groups — keywords se match karta hai
SHEET_GROUPS = {
    "Revenue":        ["MRR", "ARR", "New_MRR", "Churned_MRR", "Net_New_MRR",
                       "Total_Revenue", "Revenue_Growth_MoM_Pct",
                       "Revenue_Growth_YoY_Pct", "ARPU"],
    "Customer":       ["New_Customers", "Active_Customers", "Churn_Rate_Pct",
                       "Revenue_Churn_Rate_Pct", "Customer_Growth_Rate_Pct",
                       "Logo_Retention_Rate_Pct"],
    "Retention":      ["GRR_Pct", "NRR_Pct", "SaaS_Quick_Ratio"],
    "Expenses":       ["Total_OpEx", "Gross_Burn_Rate", "Net_Burn_Rate", "COGS"],
    "Financial":      ["Total_Revenue", "COGS", "Gross_Profit", "Gross_Margin_Pct",
                       "Total_OpEx", "Net_Profit", "Net_Margin_Pct",
                       "EBITDA", "Rule_of_40"],
    "Unit Economics": ["ARPU", "LTV", "CAC", "LTV_CAC_Ratio", "CAC_Payback_Months"],
}

SHEET_COLORS = {
    "Revenue":        MID_BLUE,
    "Customer":       GREEN_BG,
    "Retention":      ACCENT_TEAL,
    "Expenses":       ORANGE,
    "Financial":      PURPLE,
    "Unit Economics": "B71C1C",
}




# ═══════════════════════════════════════════════════════════════
# FORMULA NOTES PARSER
# ═══════════════════════════════════════════════════════════════

def parse_formula_notes(notes_path: Path) -> dict:
    """
    kpi_formula_notes.txt parse karo.
    Returns:
      {
        "kpi_display_name": {
          "status":   "calculated" | "skipped",
          "reason":   "reason string",
          "industry": "formula string",
          "applied":  "applied formula string",
        }
      }
    Matching ke liye display name ke words use karo.
    """
    import re
    result = {}

    if not notes_path.exists():
        return result

    lines        = notes_path.read_text(encoding="utf-8").split("\n")
    current_kpi  = None
    current_data = {}

    for line in lines:
        line = line.strip()
        if not line:
            continue

        if line.startswith("KPI") and ":" in line:
            # Save previous
            if current_kpi and current_data:
                result[current_kpi] = current_data.copy()

            parts    = line.split(":", 1)
            kpi_raw  = parts[1].strip()
            status   = "skipped" if "SKIPPED" in kpi_raw else "calculated"
            kpi_name = re.sub(r"\[.*?\]", "", kpi_raw).strip()
            # Remove trailing em-dash artifacts
            kpi_name = re.sub(r"\s+—\s+.*", "", kpi_name).strip()

            current_kpi  = kpi_name
            current_data = {"status": status, "reason": "",
                            "industry": "", "applied": ""}

        elif line.startswith("Industry") and current_kpi:
            parts = line.split(":", 1)
            if len(parts) > 1:
                current_data["industry"] = parts[1].strip()

        elif line.startswith("Applied") and current_kpi:
            parts = line.split(":", 1)
            if len(parts) > 1:
                current_data["applied"] = parts[1].strip()

        elif line.startswith("Reason") and current_kpi:
            parts = line.split(":", 1)
            if len(parts) > 1:
                current_data["reason"] = parts[1].strip()

    # Last entry
    if current_kpi and current_data:
        result[current_kpi] = current_data

    return result


def get_na_reason(col_name: str, notes: dict) -> str:
    """
    Column name se plain English reason return karo.
    1. KPI_META se display name lo
    2. notes dict mein match karo
    3. Best match ka reason return karo
    4. Koi match nahi → generic message
    """
    # Generic fallback messages per column — plain English
    FALLBACK_REASONS = {
        "MRR":                    "Monthly Recurring Revenue data is not available for this period.",
        "ARR":                    "Annual Recurring Revenue data is not available for this period.",
        "New_MRR":                "New revenue from customers who signed up this month is not available.",
        "Churned_MRR":            "Revenue lost from customers who cancelled this month is not available.",
        "Net_New_MRR":            "Net new revenue growth could not be calculated for this period.",
        "Total_Revenue":          "Total revenue data is not available for this period.",
        "Revenue_Growth_MoM_Pct": "Month-over-Month revenue growth could not be calculated for this period.",
        "Revenue_Growth_YoY_Pct": "Year-over-Year revenue growth requires 13 months of data. Not enough data available yet.",
        "ARPU":                   "Average Revenue Per User could not be calculated. MRR or customer count data is missing.",
        "Churn_Rate_Pct":         "Customer Churn Rate is not available for this period.",
        "Revenue_Churn_Rate_Pct": "Revenue Churn Rate could not be calculated. Churned MRR data is missing.",
        "New_Customers":          "New customer count is not available for this period.",
        "Active_Customers":       "Active customer count is not available for this period.",
        "Customer_Growth_Rate_Pct":"Customer Growth Rate could not be calculated for this period.",
        "Logo_Retention_Rate_Pct":"Customer Retention Rate could not be calculated. Churned customer data is missing.",
        "GRR_Pct":                "Gross Revenue Retention could not be calculated. MRR data is missing for this period.",
        "NRR_Pct":                "Net Revenue Retention could not be calculated. MRR data is missing for this period.",
        "SaaS_Quick_Ratio":       "SaaS Quick Ratio could not be calculated. New MRR or churned MRR data is missing.",
        "Total_OpEx":             "Total operating expenses are not available for this period.",
        "Gross_Burn_Rate":        "Gross Burn Rate is not available because expense data is missing for this period.",
        "Net_Burn_Rate":          "Net Burn Rate could not be calculated. Either revenue or expense data is missing.",
        "COGS":                   "Cost of Goods Sold could not be calculated. No infrastructure or technology expense data was found.",
        "Gross_Profit":           "Gross Profit could not be calculated. Revenue or cost data is missing for this period.",
        "Gross_Margin_Pct":       "Gross Margin could not be calculated. Revenue or cost data is missing for this period.",
        "Net_Profit":             "Net Profit could not be calculated. Revenue or expense data is missing for this period.",
        "Net_Margin_Pct":         "Net Margin could not be calculated. Revenue or expense data is missing for this period.",
        "EBITDA":                 "EBITDA could not be calculated. Revenue or expense data is missing for this period.",
        "Rule_of_40":             "Rule of 40 could not be calculated. Revenue growth or margin data is missing.",
        "LTV":                    "Customer Lifetime Value could not be calculated. Churn Rate or revenue per customer data is missing.",
        "CAC":                    "Customer Acquisition Cost could not be calculated. Marketing expense data or new customer count is missing.",
        "LTV_CAC_Ratio":          "LTV to CAC Ratio could not be calculated because either LTV or CAC is missing.",
        "CAC_Payback_Months":     "CAC Payback Period could not be calculated because CAC or revenue per customer data is missing.",
    }

    # 1. Check fallback first for exact column match
    if col_name in FALLBACK_REASONS and not notes:
        return FALLBACK_REASONS[col_name]

    if not notes:
        return FALLBACK_REASONS.get(
            col_name,
            "This metric is not available for this period. "
            "The required data may be missing from the source Excel file."
        )

    # 2. Get display name from KPI_META
    meta    = KPI_META.get(col_name)
    display = meta[0] if meta else col_name.replace("_", " ")

    # 3. Try direct match in notes
    for kpi_name, data in notes.items():
        if display.lower() in kpi_name.lower() or            kpi_name.lower() in display.lower():
            reason = data.get("reason", "").strip()
            if reason:
                return reason

    # 4. Keyword match
    display_words = set(display.lower().split())
    best_match    = None
    best_score    = 0
    for kpi_name, data in notes.items():
        kpi_words = set(kpi_name.lower().split())
        score     = len(display_words & kpi_words)
        if score > best_score:
            best_score = score
            best_match = data

    if best_match and best_score > 0:
        reason = best_match.get("reason", "").strip()
        if reason:
            return reason

    # 5. Final fallback
    return FALLBACK_REASONS.get(
        col_name,
        "This metric is not available for this period. "
        "The required data may be missing from the source Excel file."
    )


# ═══════════════════════════════════════════════════════════════
# STYLE HELPERS
# ═══════════════════════════════════════════════════════════════

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)


def sc(ws, row, col, value="", bold=False, size=10, color="000000",
       bg=None, align="left", border=False, num_fmt=None,
       italic=False, wrap=False):
    """Set cell with full styling."""
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Calibri", bold=bold, size=size,
                       color=color, italic=italic)
    c.alignment = Alignment(horizontal=align, vertical="center",
                             wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    if border:
        c.border = thin_border()
    if num_fmt:
        c.number_format = num_fmt
    return c


def mc(ws, r1, c1, r2, c2, value="", bold=True, size=11,
       color=WHITE, bg=DARK_BLUE, align="center"):
    """Merge cells and style."""
    ws.merge_cells(start_row=r1, start_column=c1,
                   end_row=r2,   end_column=c2)
    c = ws.cell(row=r1, column=c1, value=value)
    c.font      = Font(name="Calibri", bold=bold, size=size, color=color)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center")
    return c


def cw(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width


def rh(ws, row, height):
    ws.row_dimensions[row].height = height


def health_color(val, good_high=True, warn=None, bad=None):
    """Value ke basis pe background color."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return MID_GRAY
    if good_high:
        if bad  is not None and val < bad:  return LIGHT_RED
        if warn is not None and val < warn: return AMBER
        return LIGHT_GREEN
    else:
        if bad  is not None and val > bad:  return LIGHT_RED
        if warn is not None and val > warn: return AMBER
        return LIGHT_GREEN


def format_val(val, fmt_type):
    """Value ko display format mein convert karo."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None, None
    try:
        v = float(val)
    except (ValueError, TypeError):
        return str(val), None

    if fmt_type == "currency":
        return v, NUM_FMT
    elif fmt_type == "pct":
        return v / 100.0, PCT_FMT
    elif fmt_type == "ratio":
        return v, RATIO_FMT
    elif fmt_type == "int":
        return int(v), INT_FMT
    elif fmt_type == "number":
        return v, "0.00"
    else:
        return v, None


# ═══════════════════════════════════════════════════════════════
# DYNAMIC COLUMN DETECTOR
# ═══════════════════════════════════════════════════════════════

def get_available_cols(df: pd.DataFrame, col_list: list) -> list:
    """col_list mein se jo df mein actually hain woh return karo."""
    return [c for c in col_list if c in df.columns]


def get_expense_cat_cols(df: pd.DataFrame) -> list:
    """
    master_expenses ki category columns dynamically dhundo.
    Jo columns '_Pct_OpEx' ya '_Pct_Revenue' suffix se end hon.
    """
    pct_opex    = [c for c in df.columns if c.endswith("_Pct_OpEx")]
    pct_revenue = [c for c in df.columns if c.endswith("_Pct_Revenue")]
    return pct_opex, pct_revenue


def val_or_nan(series: pd.Series, col: str):
    """Safe column get — nahi mila toh NaN."""
    if col not in series.index:
        return np.nan
    v = series[col]
    try:
        f = float(v)
        return f if not np.isnan(f) else np.nan
    except (ValueError, TypeError):
        return np.nan


# ═══════════════════════════════════════════════════════════════
# TITLE ROW HELPER
# ═══════════════════════════════════════════════════════════════

def title_row(ws, row, ncols, text, company):
    rh(ws, row, 48)
    mc(ws, row, 1, row, ncols,
       value=f"{company}  |  {text}  |  {datetime.today().strftime('%d %b %Y')}",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, row+1, 6)


# ═══════════════════════════════════════════════════════════════
# DATA ROW WRITER — dynamic columns ke liye
# ═══════════════════════════════════════════════════════════════

def write_data_rows(ws, df: pd.DataFrame, cols: list, start_row: int,
                    month_col_idx: int = 1,
                    notes: dict = None,
                    na_log: list = None) -> int:
    """
    Dynamic columns ke saath data rows likhna.
    cols    = list of (col_name, display_name, fmt_type, good_high, warn, bad)
    notes   = parse_formula_notes() ka output — N/A reason ke liye
    na_log  = list jo N/A entries collect karta hai {month, kpi, reason}
    Returns: next empty row
    """
    r = start_row
    for ri, row_data in df.iterrows():
        row_bg = GRAY if ri % 2 == 0 else WHITE
        month  = str(row_data.get("month", ""))

        for ci, (col_name, display_name, fmt_type, good_high, warn_t, bad_t) in enumerate(cols, 1):
            if col_name == "month":
                sc(ws, r, ci, month,
                   bg=row_bg, bold=True, border=True, size=9)
                continue

            raw = row_data.get(col_name, np.nan)
            # NaN check
            try:
                f = float(raw)
                is_nan = np.isnan(f)
            except (ValueError, TypeError):
                is_nan = True

            if is_nan:
                cell = sc(ws, r, ci, "N/A", bg=MID_GRAY, align="center",
                          border=True, size=9, italic=True, color="666666")

                # Reason nikalo
                reason = get_na_reason(col_name, notes) if notes else                          "Data not available for this period."

                # Excel comment add karo
                comment_text = f"{display_name}\nReason: {reason}"
                comment = Comment(comment_text, "KPI System")
                comment.width  = 280
                comment.height = 80
                cell.comment   = comment

                # N/A log mein add karo
                if na_log is not None:
                    na_log.append({
                        "Month":    month,
                        "KPI":      display_name,
                        "Column":   col_name,
                        "Reason":   reason,
                    })
                continue

            disp, num_format = format_val(raw, fmt_type)

            # Health color agar threshold defined ho
            if good_high is not None and (warn_t is not None or bad_t is not None):
                cell_bg = health_color(f, good_high, warn_t, bad_t)
            else:
                cell_bg = row_bg

            sc(ws, r, ci, disp, bg=cell_bg, align="center",
               border=True, num_fmt=num_format, size=9)

        rh(ws, r, 20)
        r += 1
    return r


def write_col_headers(ws, cols: list, row: int, bg: str) -> int:
    """Column headers likhna."""
    rh(ws, row, 24)
    for ci, (_, display_name, *_rest) in enumerate(cols, 1):
        sc(ws, row, ci, display_name, bold=True, bg=bg,
           color=WHITE, align="center", border=True, size=9, wrap=True)
    return row + 1


def build_col_defs(df: pd.DataFrame, col_list: list) -> list:
    """
    col_list se jo df mein available hain unka full definition banao.
    Returns: [(col_name, display_name, fmt_type, good_high, warn, bad)]
    """
    result = [("month", "Month", "text", None, None, None)]
    for col in col_list:
        if col not in df.columns:
            continue
        meta = KPI_META.get(col)
        if meta:
            display, fmt, good_high, warn, bad = meta
        else:
            # Dynamic column (expense categories etc.)
            display   = col.replace("_", " ").replace(" Pct ", " % ")
            fmt       = "pct" if "Pct" in col else "currency"
            good_high = None
            warn      = None
            bad       = None
        result.append((col, display, fmt, good_high, warn, bad))
    return result


# ═══════════════════════════════════════════════════════════════
# SHEET 1 — DASHBOARD
# ═══════════════════════════════════════════════════════════════

def build_dashboard(wb: Workbook, df: pd.DataFrame, company: str, notes: dict = None, na_log: list = None):
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False

    ncols = 12
    title_row(ws, 1, ncols, "Executive Dashboard", company)

    # Latest month data
    actual_df = df[df.get("confidence", pd.Series([1]*len(df))).astype(str) != "0"] \
                if "confidence" in df.columns else df
    actual_df = actual_df.dropna(subset=["month"])

    latest = actual_df.iloc[-1] if not actual_df.empty else pd.Series(dtype=object)
    month  = str(latest.get("month", "N/A")) if not latest.empty else "N/A"

    # ── Hero KPI Cards ────────────────────────────────────────
    rh(ws, 3, 22)
    mc(ws, 3, 1, 3, ncols,
       value=f"LATEST MONTH SNAPSHOT  —  {month}",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")

    # Jo KPIs available hain unke cards banao (max 6)
    hero_candidates = [
        ("MRR",              "MRR",            "currency", MID_BLUE),
        ("ARR",              "ARR",            "currency", ACCENT_TEAL),
        ("Total_Revenue",    "Total Revenue",  "currency", GREEN_BG),
        ("Active_Customers", "Active Custs",   "int",      DARK_GRAY),
        ("Gross_Margin_Pct", "Gross Margin",   "pct",      ORANGE),
        ("NRR_Pct",          "NRR",            "pct",      PURPLE),
        ("LTV_CAC_Ratio",    "LTV:CAC",        "ratio",    "B71C1C"),
        ("Net_Profit",       "Net Profit",     "currency", DARK_GRAY),
    ]
    available_heroes = [(c, l, f, bg) for c, l, f, bg in hero_candidates
                        if c in df.columns][:6]

    rows_needed = (len(available_heroes) + 2) // 3
    for idx, (col, label, fmt, bg) in enumerate(available_heroes):
        col_start = (idx % 3) * 4 + 1
        row_base  = 4 + (idx // 3) * 4

        if idx % 3 == 0:
            rh(ws, row_base,   18)
            rh(ws, row_base+1, 38)
            rh(ws, row_base+2, 16)
            rh(ws, row_base+3, 6)

        raw = val_or_nan(latest, col)
        if np.isnan(raw):
            disp = "N/A"
        elif fmt == "currency":
            disp = f"{CUR} {raw:,.0f}"
        elif fmt == "pct":
            disp = f"{raw:.1f}%"
        elif fmt == "ratio":
            disp = f"{raw:.2f}x"
        elif fmt == "int":
            disp = f"{int(raw):,}"
        else:
            disp = f"{raw:.1f}"

        mc(ws, row_base,   col_start, row_base,   col_start+3,
           value=label, bold=True, size=8, bg=bg, color=WHITE)
        mc(ws, row_base+1, col_start, row_base+1, col_start+3,
           value=disp,  bold=True, size=18, bg=bg, color=WHITE)
        mc(ws, row_base+2, col_start, row_base+2, col_start+3,
           value="", bg=bg)

    next_row = 4 + rows_needed * 4 + 2

    # ── Health Scorecard ──────────────────────────────────────
    rh(ws, next_row, 22)
    mc(ws, next_row, 1, next_row, ncols,
       value="FINANCIAL HEALTH SCORECARD",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
    next_row += 1

    scorecard_cols = [
        "Gross_Margin_Pct", "Net_Margin_Pct", "Churn_Rate_Pct",
        "NRR_Pct", "GRR_Pct", "LTV_CAC_Ratio", "CAC_Payback_Months",
        "Revenue_Growth_MoM_Pct", "SaaS_Quick_Ratio", "Rule_of_40",
    ]
    available_sc = [c for c in scorecard_cols if c in df.columns]

    for i, col in enumerate(available_sc):
        meta     = KPI_META.get(col, (col, "number", True, None, None))
        display  = meta[0]
        fmt_type = meta[1]
        good_high= meta[2]
        warn_t   = meta[3]
        bad_t    = meta[4]

        raw  = val_or_nan(latest, col)
        bg   = GRAY if i % 2 == 0 else WHITE

        if np.isnan(raw):
            disp = "N/A"
            h_bg = MID_GRAY
        else:
            disp, _ = format_val(raw, fmt_type)
            h_bg    = health_color(raw, good_high, warn_t, bad_t)
            if fmt_type == "pct":
                disp = f"{raw:.2f}%"
            elif fmt_type == "ratio":
                disp = f"{raw:.2f}x"
            elif fmt_type == "currency":
                disp = f"{CUR} {raw:,.0f}"
            else:
                disp = f"{raw:.1f}"

        mc(ws, next_row, 1,  next_row, 8,  value=display,
           bold=False, size=10, bg=bg,  color=DARK_BLUE, align="left")
        mc(ws, next_row, 9,  next_row, 12, value=disp,
           bold=True,  size=10, bg=h_bg, color="000000", align="center")
        rh(ws, next_row, 22)
        next_row += 1

    # ── Last 6 months trend ───────────────────────────────────
    rh(ws, next_row, 6); next_row += 1
    rh(ws, next_row, 22)
    mc(ws, next_row, 1, next_row, ncols,
       value="MONTHLY TREND — LAST 6 MONTHS",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
    next_row += 1

    # Jo bhi columns available hain trend ke liye (max 8)
    trend_candidates = ["Total_Revenue", "MRR", "Active_Customers",
                        "Churn_Rate_Pct", "Gross_Margin_Pct",
                        "Net_Profit", "New_Customers", "LTV_CAC_Ratio"]
    trend_cols = build_col_defs(df, [c for c in trend_candidates if c in df.columns][:7])

    next_row = write_col_headers(ws, trend_cols, next_row, DARK_GRAY)

    last6 = actual_df.tail(6).reset_index(drop=True)
    next_row = write_data_rows(ws, last6, trend_cols, next_row)

    # Note
    rh(ws, next_row, 6); next_row += 1
    sc(ws, next_row, 1,
       "Color: Green = Good  |  Amber = Watch  |  Red = Action Needed  |  Grey = Data N/A",
       italic=True, size=9, color="555555")
    rh(ws, next_row, 18)

    for col, w in [(1,22),(2,16),(3,16),(4,14),(5,14),(6,14),(7,14),(8,14),(9,14),(10,14),(11,14),(12,14)]:
        cw(ws, col, w)

    ok("Dashboard")


# ═══════════════════════════════════════════════════════════════
# SHEET 2 — FULL MONTHLY KPI TABLE
# ═══════════════════════════════════════════════════════════════

def build_monthly_table(wb: Workbook, df: pd.DataFrame, company: str, notes: dict = None, na_log: list = None):
    ws = wb.create_sheet("Monthly KPIs")
    ws.sheet_view.showGridLines = False

    # All available KPI columns — month chhodke sab
    all_kpi_cols = [c for c in df.columns
                    if c not in ("month", "data_status", "confidence")]
    col_defs = build_col_defs(df, all_kpi_cols)

    ncols = len(col_defs)
    title_row(ws, 1, ncols, "Monthly KPI Detail", company)

    # Section color bands — group ke hisaab se
    section_map = {}
    for group_name, group_cols in SHEET_GROUPS.items():
        color = SHEET_COLORS.get(group_name, MID_BLUE)
        for col in group_cols:
            if col in df.columns:
                section_map[col] = (group_name, color)

    # Section header row
    r = 3
    rh(ws, r, 20)
    current_section = None
    section_start_ci = 1
    for ci, (col_name, *_) in enumerate(col_defs, 1):
        sec = section_map.get(col_name, ("Other", DARK_GRAY))
        if sec[0] != current_section:
            if current_section is not None:
                mc(ws, r, section_start_ci, r, ci-1,
                   value=current_section, bold=True, size=8,
                   bg=current_color, color=WHITE, align="center")
            current_section  = sec[0]
            current_color    = sec[1]
            section_start_ci = ci
    if current_section:
        mc(ws, r, section_start_ci, r, len(col_defs),
           value=current_section, bold=True, size=8,
           bg=current_color, color=WHITE, align="center")
    r += 1

    # Column headers
    r = write_col_headers(ws, col_defs, r, DARK_BLUE)

    # Data rows
    r = write_data_rows(ws, df, col_defs, r, notes=notes, na_log=na_log)

    # Footer — totals/averages
    rh(ws, r, 6); r += 1
    rh(ws, r, 26)
    sc(ws, r, 1, "FY TOTAL / AVG", bold=True, bg=DARK_BLUE,
       color=WHITE, size=10, border=True)

    sum_keywords = ["revenue", "mrr", "arr", "customers", "expenses",
                    "opex", "burn", "profit", "cogs"]
    avg_keywords = ["pct", "rate", "ratio", "margin", "payback", "growth"]

    for ci, (col_name, _, fmt_type, *_rest) in enumerate(col_defs[1:], 2):
        if col_name not in df.columns:
            sc(ws, r, ci, "N/A", bg=MID_GRAY, align="center", border=True,
               italic=True, size=9, color="666666")
            continue
        try:
            col_lower = col_name.lower()
            if any(k in col_lower for k in sum_keywords):
                val = pd.to_numeric(df[col_name], errors="coerce").sum()
            elif any(k in col_lower for k in avg_keywords):
                val = pd.to_numeric(df[col_name], errors="coerce").mean()
            else:
                val = pd.to_numeric(df[col_name], errors="coerce").iloc[-1]

            disp, num_format = format_val(val, fmt_type)
            sc(ws, r, ci, disp, bold=True, bg=LIGHT_BLUE,
               align="center", border=True, num_fmt=num_format, size=9)
        except Exception:
            sc(ws, r, ci, "N/A", bg=MID_GRAY, align="center", border=True,
               italic=True, size=9, color="666666")

    rh(ws, r, 26)

    # Column widths
    for ci in range(1, ncols+1):
        cw(ws, ci, 16 if ci > 1 else 12)

    ok(f"Monthly KPIs ({len(all_kpi_cols)} columns)")


# ═══════════════════════════════════════════════════════════════
# GENERIC SHEET BUILDER — har group ke liye
# ═══════════════════════════════════════════════════════════════

def build_group_sheet(wb: Workbook, df: pd.DataFrame,
                      sheet_name: str, group_cols: list,
                      company: str, color: str,
                      notes: dict = None, na_log: list = None):
    """Ek group ke liye sheet banao — fully dynamic."""

    # Jo columns actually available hain
    avail = [c for c in group_cols if c in df.columns]
    if not avail:
        warn(f"{sheet_name} — koi column available nahi, skip")
        return

    col_defs = build_col_defs(df, avail)
    ncols    = len(col_defs)

    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False

    title_row(ws, 1, ncols, sheet_name, company)

    rh(ws, 3, 22)
    mc(ws, 3, 1, 3, ncols,
       value=f"MONTHLY {sheet_name.upper()} DATA",
       bold=True, size=10, bg=color, color=WHITE, align="left")

    r = write_col_headers(ws, col_defs, 4, color)
    r = write_data_rows(ws, df, col_defs, r, notes=notes, na_log=na_log)

    # FY Summary
    rh(ws, r, 6); r += 1
    rh(ws, r, 22)
    mc(ws, r, 1, r, ncols,
       value=f"FY {sheet_name.upper()} SUMMARY",
       bold=True, size=10, bg=color, color=WHITE, align="left")
    r += 1

    sum_keywords = ["revenue", "mrr", "arr", "customers", "expenses",
                    "opex", "burn", "profit", "cogs", "new", "churned"]
    avg_keywords = ["pct", "rate", "ratio", "margin", "payback", "growth"]

    sc(ws, r, 1, "METRIC", bold=True, bg=DARK_BLUE, color=WHITE,
       border=True, size=10)
    sc(ws, r, 2, "VALUE",  bold=True, bg=DARK_BLUE, color=WHITE,
       align="center", border=True, size=10)
    sc(ws, r, 3, "HEALTH", bold=True, bg=DARK_BLUE, color=WHITE,
       align="center", border=True, size=10)
    rh(ws, r, 22); r += 1

    for i, (col_name, display, fmt_type, good_high, warn_t, bad_t) in enumerate(col_defs[1:]):
        if col_name not in df.columns:
            continue
        bg = GRAY if i % 2 == 0 else WHITE
        try:
            col_lower = col_name.lower()
            if any(k in col_lower for k in sum_keywords):
                val = pd.to_numeric(df[col_name], errors="coerce").sum()
                agg_label = "Total"
            elif any(k in col_lower for k in avg_keywords):
                val = pd.to_numeric(df[col_name], errors="coerce").mean()
                agg_label = "Average"
            else:
                val = pd.to_numeric(df[col_name], errors="coerce").iloc[-1]
                agg_label = "Latest"

            disp, num_format = format_val(val, fmt_type)
            h_bg = health_color(val, good_high, warn_t, bad_t) \
                   if good_high is not None else bg

            sc(ws, r, 1, f"{agg_label} {display}",
               bg=bg, border=True, size=10)
            sc(ws, r, 2, disp, bg=bg, align="center",
               border=True, num_fmt=num_format, bold=True, size=10)
            sc(ws, r, 3, "", bg=h_bg, align="center", border=True)
        except Exception:
            sc(ws, r, 1, display, bg=bg, border=True, size=10)
            sc(ws, r, 2, "N/A", bg=MID_GRAY, align="center",
               border=True, italic=True, size=9, color="666666")
            sc(ws, r, 3, "", bg=MID_GRAY, border=True)

        rh(ws, r, 22); r += 1

    # Color coding note
    rh(ws, r, 6); r += 1
    sc(ws, r, 1,
       "Color: Green = Good  |  Amber = Watch  |  Red = Action Needed  |  Grey = Data N/A",
       italic=True, size=9, color="555555")

    # Column widths
    cw(ws, 1, 14)
    for ci in range(2, ncols+1):
        cw(ws, ci, 16)
    # Summary cols
    cw(ws, 1, 30); cw(ws, 2, 20); cw(ws, 3, 18)

    ok(f"{sheet_name} ({len(avail)} columns)")


# ═══════════════════════════════════════════════════════════════
# SHEET — P&L STATEMENT (dynamic)
# ═══════════════════════════════════════════════════════════════

def build_pl_sheet(wb: Workbook, df: pd.DataFrame, company: str, notes: dict = None, na_log: list = None):
    """
    Dynamic P&L — sirf woh rows banao jo available hain.
    Structure:
      Revenue
      COGS
      Gross Profit / Gross Margin%
      Operating Expenses
      Net Profit / Net Margin%
    """

    pl_sections = [
        ("REVENUE", [
            ("Total Revenue",    "Total_Revenue",          "currency", False),
            ("  Gross Burn Rate","Gross_Burn_Rate",         "currency", False),
        ], MID_BLUE),
        ("COST OF GOODS SOLD", [
            ("COGS",             "COGS",                   "currency", True),
        ], PURPLE),
        ("GROSS PROFIT", [
            ("Gross Profit",     "Gross_Profit",           "currency", True),
            ("Gross Margin %",   "Gross_Margin_Pct",       "pct",      False),
        ], ACCENT_TEAL),
        ("OPERATING EXPENSES", [
            ("Total OpEx",       "Total_OpEx",             "currency", True),
            ("Net Burn Rate",    "Net_Burn_Rate",           "currency", False),
        ], ORANGE),
        ("NET PROFIT", [
            ("Net Profit",       "Net_Profit",             "currency", True),
            ("Net Margin %",     "Net_Margin_Pct",          "pct",      False),
            ("EBITDA",           "EBITDA",                  "currency", False),
        ], GREEN_BG),
    ]

    # Check karo koi bhi row available hai
    any_available = any(
        col in df.columns
        for _, items, _ in pl_sections
        for _, col, _, _ in items
    )
    if not any_available:
        warn("P&L Statement — koi column available nahi, skip")
        return

    months = df["month"].astype(str).tolist()
    ncols  = len(months) + 2  # label + months + FY total

    ws = wb.create_sheet("P&L Statement")
    ws.sheet_view.showGridLines = False

    title_row(ws, 1, ncols, "Profit & Loss Statement", company)

    r = 3
    rh(ws, r, 26)
    sc(ws, r, 1, "LINE ITEM", bold=True, bg=DARK_BLUE,
       color=WHITE, size=11, border=True)
    for i, m in enumerate(months, 2):
        sc(ws, r, i, m, bold=True, bg=DARK_BLUE, color=WHITE,
           align="center", border=True, size=9)
    sc(ws, r, ncols, "FY TOTAL", bold=True, bg=DARK_BLUE,
       color=WHITE, align="center", border=True, size=10)
    r += 1

    for sec_label, items, sec_color in pl_sections:
        # Check if any item in this section is available
        avail_items = [(l, c, f, s) for l, c, f, s in items if c in df.columns]
        if not avail_items:
            continue

        rh(ws, r, 22)
        mc(ws, r, 1, r, ncols, value=sec_label,
           bold=True, size=9, bg=sec_color, color=WHITE, align="left")
        r += 1

        for label, col_name, fmt_type, is_subtotal in avail_items:
            is_pct = fmt_type == "pct"
            row_bg = LIGHT_BLUE if is_subtotal and not is_pct \
                     else (GRAY if r % 2 == 0 else WHITE)

            sc(ws, r, 1, label, bg=row_bg, bold=is_subtotal,
               border=True, size=10)

            fy_total = 0.0
            for i, (_, row_data) in enumerate(df.iterrows(), 2):
                raw = row_data.get(col_name, np.nan)
                try:
                    val = float(raw)
                    is_nan = np.isnan(val)
                except (ValueError, TypeError):
                    is_nan = True

                if is_nan:
                    cell = sc(ws, r, i, "N/A", bg=MID_GRAY, align="center",
                              border=True, size=9, italic=True, color="666666")
                    # Add comment with reason
                    reason = get_na_reason(col_name, notes) if notes else                              "Data not available for this period."
                    comment_text = f"{label}\nReason: {reason}"
                    comment = Comment(comment_text, "KPI System")
                    comment.width  = 280
                    comment.height = 80
                    cell.comment   = comment
                    if na_log is not None:
                        na_log.append({
                            "Month":    str(df["month"].iloc[i-2]) if i-2 < len(df) else "N/A",
                            "KPI":      label,
                            "Column":   col_name,
                            "Reason":   reason,
                        })
                    continue

                if is_pct:
                    disp = val / 100.0
                    fmt  = PCT_FMT
                    if col_name == "Gross_Margin_Pct":
                        cell_bg = health_color(val, True, 70, 50)
                    elif col_name == "Net_Margin_Pct":
                        cell_bg = health_color(val, True, 10, 0)
                    else:
                        cell_bg = row_bg
                    sc(ws, r, i, disp, bg=cell_bg, align="center",
                       border=True, num_fmt=fmt, bold=is_subtotal, size=9)
                else:
                    # Cost columns negative dikhao
                    if col_name in ("COGS", "Total_OpEx", "Gross_Burn_Rate"):
                        disp   = -abs(val)
                        cell_bg = LIGHT_RED if val > 0 else row_bg
                    elif col_name in ("Gross_Profit", "Net_Profit", "EBITDA"):
                        disp   = val
                        cell_bg = LIGHT_GREEN if val > 0 else LIGHT_RED
                    else:
                        disp   = val
                        cell_bg = row_bg
                    sc(ws, r, i, disp, bg=cell_bg, align="center",
                       border=True, num_fmt=NUM_FMT, bold=is_subtotal, size=9)
                    fy_total += disp

            # FY total column
            if not is_pct:
                fy_bg = (LIGHT_GREEN if fy_total > 0 and
                         col_name in ("Gross_Profit", "Net_Profit", "EBITDA", "Total_Revenue")
                         else LIGHT_RED if fy_total < 0 else LIGHT_BLUE)
                sc(ws, r, ncols, fy_total, bold=True, bg=fy_bg,
                   align="center", border=True, num_fmt=NUM_FMT, size=9)

            rh(ws, r, 20); r += 1

    cw(ws, 1, 28)
    for c in range(2, ncols+1):
        cw(ws, c, 14)

    ok("P&L Statement")


# ═══════════════════════════════════════════════════════════════
# SHEET — EXPENSE BREAKDOWN (dynamic categories)
# ═══════════════════════════════════════════════════════════════

def build_expense_breakdown(wb: Workbook, df: pd.DataFrame, company: str, notes: dict = None, na_log: list = None):
    """Dynamic expense category breakdown."""

    pct_opex, pct_rev = get_expense_cat_cols(df)

    # Base expense columns + dynamic category columns
    base_cols = [c for c in ["Total_OpEx", "COGS", "Gross_Burn_Rate", "Net_Burn_Rate"]
                 if c in df.columns]
    all_exp_cols = base_cols + pct_opex + pct_rev

    if not all_exp_cols:
        warn("Expense Breakdown — koi column nahi, skip")
        return

    col_defs = build_col_defs(df, all_exp_cols)
    ncols    = len(col_defs)

    ws = wb.create_sheet("Expense Breakdown")
    ws.sheet_view.showGridLines = False

    title_row(ws, 1, ncols, "Expense Breakdown", company)

    # Base expenses section
    if base_cols:
        rh(ws, 3, 22)
        mc(ws, 3, 1, 3, ncols,
           value="BASE EXPENSE METRICS",
           bold=True, size=10, bg=ORANGE, color=WHITE, align="left")
        base_defs = build_col_defs(df, base_cols)
        r = write_col_headers(ws, base_defs, 4, ORANGE)
        r = write_data_rows(ws, df, base_defs, r, notes=notes, na_log=na_log)
    else:
        r = 3

    # Category % of OpEx
    if pct_opex:
        rh(ws, r, 6); r += 1
        rh(ws, r, 22)
        mc(ws, r, 1, r, len(pct_opex)+1,
           value="EXPENSE CATEGORY % OF TOTAL OPEX",
           bold=True, size=10, bg=DARK_GRAY, color=WHITE, align="left")
        r += 1
        opex_defs = build_col_defs(df, pct_opex)
        r = write_col_headers(ws, opex_defs, r, DARK_GRAY)
        r = write_data_rows(ws, df, opex_defs, r, notes=notes, na_log=na_log)

    # Category % of Revenue
    if pct_rev:
        rh(ws, r, 6); r += 1
        rh(ws, r, 22)
        mc(ws, r, 1, r, len(pct_rev)+1,
           value="EXPENSE CATEGORY % OF TOTAL REVENUE",
           bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
        r += 1
        rev_defs = build_col_defs(df, pct_rev)
        r = write_col_headers(ws, rev_defs, r, MID_BLUE)
        r = write_data_rows(ws, df, rev_defs, r, notes=notes, na_log=na_log)

    cw(ws, 1, 12)
    for ci in range(2, ncols+1):
        cw(ws, ci, 16)

    ok(f"Expense Breakdown ({len(pct_opex)} categories)")


# ═══════════════════════════════════════════════════════════════
# SHEET — FORMULA NOTES
# ═══════════════════════════════════════════════════════════════

def build_formula_notes(wb: Workbook, notes_path: Path, company: str):
    """kpi_formula_notes.txt ka content Excel mein."""

    if not notes_path.exists():
        warn("formula_notes.txt nahi mili — skip")
        return

    ws = wb.create_sheet("Formula Notes")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 48)
    mc(ws, 1, 1, 1, 4,
       value=f"{company}  |  KPI Formula Notes & Assumptions",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    lines = notes_path.read_text(encoding="utf-8").split("\n")

    r = 3
    for line in lines:
        line = line.rstrip()
        if not line:
            rh(ws, r, 8); r += 1
            continue

        if line.startswith("═") or line.startswith("─"):
            rh(ws, r, 4); r += 1
            continue

        # Section headers
        if line.strip().endswith("KPIs") and line.startswith("  ") and not ":" in line:
            rh(ws, r, 24)
            mc(ws, r, 1, r, 4, value=line.strip(),
               bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
            r += 1
            continue

        # KPI lines
        if line.startswith("  KPI"):
            parts = line.split(":", 1)
            label = parts[0].strip()
            value = parts[1].strip() if len(parts) > 1 else ""
            status_bg = LIGHT_GREEN if "[OK]" in value or "[✅]" in value \
                        else AMBER if "SKIPPED" in value else WHITE
            sc(ws, r, 1, label, bold=True, bg=status_bg, border=True, size=10)
            sc(ws, r, 2, value, bg=status_bg, border=True, size=10, wrap=True)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            rh(ws, r, 22); r += 1
            continue

        if line.startswith("  Industry") or line.startswith("  Applied") \
                or line.startswith("  Reason"):
            parts = line.split(":", 1)
            label = parts[0].strip()
            value = parts[1].strip() if len(parts) > 1 else ""
            bg    = GRAY if "Industry" in label else WHITE
            sc(ws, r, 1, label, bold=True, bg=bg, border=True, size=9,
               color=DARK_GRAY)
            sc(ws, r, 2, value, bg=bg, border=True, size=9, wrap=True)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            rh(ws, r, 30); r += 1
            continue

        # Normal lines
        sc(ws, r, 1, line.strip(), size=9, color="333333")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        rh(ws, r, 18); r += 1

    cw(ws, 1, 18); cw(ws, 2, 50); cw(ws, 3, 20); cw(ws, 4, 20)
    ok("Formula Notes")




# ═══════════════════════════════════════════════════════════════
# SHEET — N/A LOG
# ═══════════════════════════════════════════════════════════════

def build_na_log_sheet(wb: Workbook, na_log: list, company: str):
    """
    Saari N/A entries ek sheet mein — Month | KPI | Reason.
    Analyst ko clear picture milti hai ki kya kya missing hai aur kyun.
    """
    if not na_log:
        warn("N/A Log — koi N/A entry nahi mili")
        return

    ws = wb.create_sheet("NA Log")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 48)
    mc(ws, 1, 1, 1, 4,
       value=f"{company}  |  NA Entries — Why Data Is Missing",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    # Info box
    rh(ws, 3, 22)
    mc(ws, 3, 1, 3, 4,
       value="This sheet explains every N/A value in the report. "
             "Each entry shows which month, which KPI, and why it could not be calculated.",
       bold=False, size=9, bg=AMBER, color="5D4037", align="left")
    rh(ws, 4, 6)

    # Summary counts
    rh(ws, 5, 22)
    mc(ws, 5, 1, 5, 4,
       value=f"TOTAL N/A ENTRIES: {len(na_log)}  |  "
             f"UNIQUE KPIs AFFECTED: {len(set(e['KPI'] for e in na_log))}  |  "
             f"MONTHS AFFECTED: {len(set(e['Month'] for e in na_log))}",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
    rh(ws, 6, 6)

    # Column headers
    headers = ["Month", "KPI Name", "Column Key", "Reason / Action Needed"]
    header_colors = [DARK_GRAY, MID_BLUE, ACCENT_TEAL, ORANGE]
    r = 7
    rh(ws, r, 26)
    for ci, (h, bg) in enumerate(zip(headers, header_colors), 1):
        sc(ws, r, ci, h, bold=True, bg=bg, color=WHITE,
           align="center", border=True, size=10)
    r += 1

    # Group by KPI for better readability
    from itertools import groupby
    sorted_log = sorted(na_log, key=lambda x: (x["KPI"], x["Month"]))

    prev_kpi = None
    for i, entry in enumerate(sorted_log):
        kpi     = entry["KPI"]
        month   = entry["Month"]
        col_key = entry["Column"]
        reason  = entry["Reason"]

        # Alternating color per KPI group
        if kpi != prev_kpi:
            row_bg   = LIGHT_BLUE if (i // 1) % 2 == 0 else GRAY
            prev_kpi = kpi
        
        row_bg = GRAY if i % 2 == 0 else WHITE

        sc(ws, r, 1, month,   bg=row_bg, align="center", border=True,
           bold=True, size=9)
        sc(ws, r, 2, kpi,     bg=row_bg, border=True, size=9, bold=False)
        sc(ws, r, 3, col_key, bg=MID_GRAY, align="center", border=True,
           size=8, color="333333", italic=True)
        sc(ws, r, 4, reason,  bg=row_bg, border=True, size=9, wrap=True)
        rh(ws, r, 30)
        r += 1

    # Note at bottom
    rh(ws, r, 6); r += 1
    rh(ws, r, 22)
    mc(ws, r, 1, r, 4,
       value="NOTE: N/A can mean (1) Input data missing for this period, "
             "(2) Required column not in source Excel, "
             "(3) Dependent KPI (e.g. CAC needs Marketing expense data). "
             "Hover over any N/A cell in other sheets to see the reason.",
       bold=False, size=9, bg=LIGHT_GREEN, color="1B5E20", align="left")
    rh(ws, r, 40)

    cw(ws, 1, 12)
    cw(ws, 2, 35)
    cw(ws, 3, 22)
    cw(ws, 4, 60)

    ok(f"N/A Log ({len(na_log)} entries, "
       f"{len(set(e['KPI'] for e in na_log))} unique KPIs)")


# ═══════════════════════════════════════════════════════════════
# MAIN RUNNER
# ═══════════════════════════════════════════════════════════════

def run_report(client_name: str) -> str:
    client_dir  = CLIENTS_DIR / client_name
    config_path = client_dir / "config.json"
    kpi_dir     = client_dir / "output" / "kpi"
    report_dir  = client_dir / "output" / "reports"
    report_dir.mkdir(parents=True, exist_ok=True)

    if not config_path.exists():
        err(f"config.json nahi mila: {config_path}")
        return ""

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
    company = config.get("company_name", client_name)

    # KPI CSV load
    kpi_path = kpi_dir / "kpi_summary.csv"
    if not kpi_path.exists():
        err(f"kpi_summary.csv nahi mili — pehle kpi.py chalao")
        return ""

    df = pd.read_csv(kpi_path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    info(f"Loaded kpi_summary.csv — {len(df)} months, {len(df.columns)} columns")
    info(f"Available columns: {list(df.columns)}")

    notes_path = kpi_dir / "kpi_formula_notes.txt"

    print(f"\n{'='*55}")
    print(f"  EXCEL REPORT GENERATOR")
    print(f"  Company : {company}")
    print(f"  Months  : {len(df)}")
    print(f"  KPIs    : {len(df.columns)-1}")
    print(f"{'='*55}\n")

    # Parse formula notes for N/A reasons
    notes  = parse_formula_notes(notes_path)
    na_log = []  # Collect all N/A entries across all sheets
    info(f"Formula notes parsed: {len(notes)} KPI entries")

    wb = Workbook()

    header("BUILDING SHEETS")

    # Sheet 1: Dashboard
    build_dashboard(wb, df, company, notes=notes, na_log=na_log)

    # Sheet 2: Full Monthly Table
    build_monthly_table(wb, df, company, notes=notes, na_log=na_log)

    # Sheet 3-7: Group sheets — sirf jo available hain
    for group_name, group_cols in SHEET_GROUPS.items():
        if group_name == "Financial":
            build_pl_sheet(wb, df, company, notes=notes, na_log=na_log)
        else:
            build_group_sheet(
                wb, df, group_name, group_cols,
                company, SHEET_COLORS.get(group_name, MID_BLUE),
                notes=notes, na_log=na_log
            )

    # Sheet 8: Expense Breakdown
    build_expense_breakdown(wb, df, company, notes=notes, na_log=na_log)

    # Sheet 9: N/A Log — saari N/A entries with reasons
    build_na_log_sheet(wb, na_log, company)

    # Sheet 10: Formula Notes
    build_formula_notes(wb, notes_path, company)

    # Save
    date_str = datetime.today().strftime("%Y%m%d")
    out_path = report_dir / f"kpi_report_{client_name}_{date_str}.xlsx"
    wb.save(out_path)

    header("REPORT SAVED")
    ok(f"Report → {out_path}")
    print(f"\n  File: {out_path}\n")

    return str(out_path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Excel Report Generator")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    args = parser.parse_args()
    run_report(args.client)