"""
engine/kpi.py  —  saas_intake/engine/ folder mein jaayegi

Kaam:
  - clients/{client}/output/master/ se master CSVs padho
  - Jo columns available hain unse jo KPIs ban sakein calculate karo
  - Missing columns → warn karo, skip karo — kabhi crash nahi
  - clients/{client}/output/kpi/kpi_summary.csv mein save karo
  - clients/{client}/output/kpi/kpi_formula_notes.txt auto-generate karo
    (har KPI ke liye: industry formula, applied formula, reason)
  - Terminal mein summary print karo

Design Rules:
  - Kuch bhi hardcode nahi — sab config aur master files se
  - Naya column aaye → automatically pick up ho jaayega
  - Missing column → warn + skip, error nahi
  - Formula notes automatically generate hoti hain

Usage:
  python engine/kpi.py --client technova
  from engine.kpi import run_kpi
  run_kpi("technova")
"""

import json
import argparse
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

ROOT_DIR    = Path(__file__).parent.parent
CLIENTS_DIR = ROOT_DIR / "clients"

GREEN  = "\033[92m"
YELLOW = "\033[93m"
RED    = "\033[91m"
BLUE   = "\033[94m"
RESET  = "\033[0m"
BOLD   = "\033[1m"

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}ℹ️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ═══════════════════════════════════════════════════════════════
# MASTER FILE LOADER
# ═══════════════════════════════════════════════════════════════

def load_master_files(master_dir: Path) -> dict:
    """
    output/master/ se saari master CSVs load karo.
    Jo file nahi mili → None rakho, warn karo.

    Returns:
      { "customers": df | None,
        "revenue":   df | None,
        "expenses":  df | None }
    """
    file_map = {
        "customers": "aligned_customers.csv",
        "revenue":   "aligned_revenue.csv",
        "expenses":  "aligned_expenses.csv",
    }
    masters = {}
    for key, fname in file_map.items():
        fpath = master_dir / fname
        if fpath.exists():
            try:
                df = pd.read_csv(fpath, dtype=str)
                df.columns = [str(c).strip() for c in df.columns]
                ok(f"Loaded: {fname} → {len(df)} rows, {len(df.columns)} cols")
                masters[key] = df
            except Exception as e:
                warn(f"Load failed {fname}: {e}")
                masters[key] = None
        else:
            warn(f"Master file nahi mili: {fname} — related KPIs skip honge")
            masters[key] = None
    return masters


# ═══════════════════════════════════════════════════════════════
# SAFE HELPERS
# ═══════════════════════════════════════════════════════════════

def to_num(df: pd.DataFrame, col: str) -> "pd.Series | None":
    """Column safely numeric convert karo. Missing → None."""
    if df is None or col not in df.columns:
        return None
    return pd.to_numeric(df[col], errors="coerce")


def has_col(df: "pd.DataFrame | None", col: str) -> bool:
    """DataFrame mein column exist karta hai?"""
    return df is not None and col in df.columns


def safe_div(num: pd.Series, den: pd.Series) -> pd.Series:
    """Zero-safe division → NaN on 0 or NaN denominator."""
    return num / den.replace(0, np.nan)


def to_month(val) -> "str | None":
    """Koi bhi date string → YYYY-MM."""
    if pd.isna(val) or str(val).strip() in ("", "nan", "None", "NaT"):
        return None
    s = str(val).strip()
    if len(s) >= 7 and s[4] == "-":
        return s[:7]
    try:
        return pd.to_datetime(s).strftime("%Y-%m")
    except Exception:
        return None


def build_month_index(masters: dict) -> list:
    """
    Saari master files ke months ka sorted union.
    Yahi KPI table ki rows hongi.
    """
    months = set()
    for df in masters.values():
        if df is not None and "month" in df.columns:
            for v in df["month"].dropna():
                m = to_month(v)
                if m:
                    months.add(m)
    return sorted(months)


def align(df: "pd.DataFrame | None", months: list,
          month_col: str = "month") -> "pd.DataFrame | None":
    if df is None or month_col not in df.columns:
        return None
    d = df.copy()
    d["_mk"] = d[month_col].apply(to_month)
    d = d.dropna(subset=["_mk"])
    d = d.drop_duplicates(subset=["_mk"])
    # Original month column drop karo — _mk se replace hoga
    d = d.drop(columns=[month_col])
    idx    = pd.DataFrame({"_mk": months})
    merged = idx.merge(d, on="_mk", how="left")
    merged = merged.rename(columns={"_mk": month_col})
    return merged.reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════
# FORMULA NOTES TRACKER
# ═══════════════════════════════════════════════════════════════

class FormulaTracker:
    """
    Har KPI ke liye track karo:
      - Industry standard formula
      - Is client ke liye kya apply kiya
      - Kyun (reasoning)
      - Status: calculated / skipped
    """
    def __init__(self, client_name: str, months_covered: list):
        self.client_name    = client_name
        self.months_covered = months_covered
        self.entries        = []

    def add(self, kpi_name: str, category: str,
            industry_formula: str, applied_formula: str,
            reason: str, status: str = "calculated"):
        self.entries.append({
            "kpi_name":         kpi_name,
            "category":         category,
            "industry_formula": industry_formula,
            "applied_formula":  applied_formula,
            "reason":           reason,
            "status":           status,
        })

    def skipped(self, kpi_name: str, category: str,
                industry_formula: str, reason: str):
        self.add(
            kpi_name         = kpi_name,
            category         = category,
            industry_formula = industry_formula,
            applied_formula  = "N/A — Skipped",
            reason           = reason,
            status           = "skipped",
        )

    def save(self, output_path: Path):
        """kpi_formula_notes.txt generate karo."""
        lines = []
        sep   = "═" * 60

        lines.append(sep)
        lines.append(f"  KPI FORMULA NOTES")
        lines.append(f"  CLIENT  : {self.client_name}")
        lines.append(f"  GENERATED : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        if self.months_covered:
            lines.append(f"  PERIOD  : {self.months_covered[0]} → "
                         f"{self.months_covered[-1]}")
            lines.append(f"  MONTHS  : {len(self.months_covered)}")
        lines.append(sep)
        lines.append("")

        # Group by category
        categories = []
        for e in self.entries:
            if e["category"] not in categories:
                categories.append(e["category"])

        for cat in categories:
            cat_entries = [e for e in self.entries if e["category"] == cat]
            lines.append(f"{'─'*60}")
            lines.append(f"  {cat.upper()} KPIs")
            lines.append(f"{'─'*60}")

            for e in cat_entries:
                status_icon = "✅" if e["status"] == "calculated" else "⚠️  SKIPPED"
                lines.append(f"")
                lines.append(f"  KPI     : {e['kpi_name']}  [{status_icon}]")
                lines.append(f"  Industry: {e['industry_formula']}")
                lines.append(f"  Applied : {e['applied_formula']}")
                lines.append(f"  Reason  : {e['reason']}")

            lines.append("")

        # Assumptions summary
        assumptions = [
            e for e in self.entries
            if e["status"] == "skipped" or
            e["applied_formula"] != e["industry_formula"]
        ]
        if assumptions:
            lines.append(sep)
            lines.append("  ASSUMPTIONS & DEVIATIONS SUMMARY")
            lines.append(sep)
            for i, e in enumerate(assumptions, 1):
                lines.append(f"  {i}. {e['kpi_name']}")
                lines.append(f"     → {e['reason']}")
            lines.append("")

        lines.append(sep)
        lines.append("  NOTE: All formulas are industry-standard SaaS metrics.")
        lines.append("  Deviations are due to data availability for this client.")
        lines.append("  Interpret flagged KPIs with the stated assumptions in mind.")
        lines.append(sep)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

        ok(f"Formula notes saved → {output_path.name}")


# ═══════════════════════════════════════════════════════════════
# KPI CALCULATORS — EK GROUP EK FUNCTION
# ═══════════════════════════════════════════════════════════════

def calc_revenue_kpis(kpi: pd.DataFrame,
                      cust: "pd.DataFrame | None",
                      rev:  "pd.DataFrame | None",
                      tracker: FormulaTracker) -> pd.DataFrame:
    """
    Revenue KPIs:
      MRR, ARR, New MRR, Churned MRR, Net New MRR,
      Total Revenue, Revenue Growth MoM%, YoY%, ARPU
    """
    header_done = False

    # ── MRR ──────────────────────────────────────────────────
    end_mrr = to_num(cust, "end_mrr")
    if end_mrr is not None:
        kpi["MRR"] = end_mrr.values
        tracker.add(
            kpi_name         = "MRR — Monthly Recurring Revenue",
            category         = "Revenue",
            industry_formula = "Sum of all active subscription revenue per month",
            applied_formula  = "end_mrr from master_customers",
            reason           = "end_mrr is the closing MRR for each month, "
                            "calculated in convert.py from customer-level MRR data.",
        )
        ok("MRR")
    else:
        tracker.skipped(
            kpi_name         = "MRR — Monthly Recurring Revenue",
            category         = "Revenue",
            industry_formula = "Sum of all active subscription revenue per month",
            reason           = "end_mrr column not found in master_customers.",
        )
        warn("MRR — skipped (end_mrr missing)")

    # ── ARR ──────────────────────────────────────────────────
    if end_mrr is not None:
        kpi["ARR"] = end_mrr.values * 12
        tracker.add(
            kpi_name         = "ARR — Annual Recurring Revenue",
            category         = "Revenue",
            industry_formula = "MRR × 12",
            applied_formula  = "end_mrr × 12",
            reason           = "Standard ARR projection from monthly MRR.",
        )
        ok("ARR")
    else:
        tracker.skipped(
            kpi_name         = "ARR — Annual Recurring Revenue",
            category         = "Revenue",
            industry_formula = "MRR × 12",
            reason           = "end_mrr not available — ARR cannot be calculated.",
        )

    # ── New MRR ──────────────────────────────────────────────
    new_mrr = to_num(cust, "new_mrr")
    if new_mrr is not None:
        kpi["New_MRR"] = new_mrr.values
        tracker.add(
            kpi_name         = "New MRR",
            category         = "Revenue",
            industry_formula = "Sum of MRR from customers who signed up this month",
            applied_formula  = "new_mrr from master_customers",
            reason           = "Directly available from customer-level cohort tracking.",
        )
        ok("New MRR")
    else:
        tracker.skipped(
            kpi_name         = "New MRR",
            category         = "Revenue",
            industry_formula = "Sum of MRR from customers who signed up this month",
            reason           = "new_mrr column not found in master_customers.",
        )

    # ── Churned MRR ──────────────────────────────────────────
    churned_mrr = to_num(cust, "churned_mrr")
    if churned_mrr is not None:
        kpi["Churned_MRR"] = churned_mrr.values
        tracker.add(
            kpi_name         = "Churned MRR",
            category         = "Revenue",
            industry_formula = "Sum of MRR lost from churned customers this month",
            applied_formula  = "churned_mrr from master_customers",
            reason           = "Directly available from customer-level churn tracking.",
        )
        ok("Churned MRR")
    else:
        tracker.skipped(
            kpi_name         = "Churned MRR",
            category         = "Revenue",
            industry_formula = "Sum of MRR lost from churned customers this month",
            reason           = "churned_mrr column not found in master_customers.",
        )

    # ── Net New MRR ──────────────────────────────────────────
    if new_mrr is not None and churned_mrr is not None:
        kpi["Net_New_MRR"] = new_mrr.values - churned_mrr.values
        tracker.add(
            kpi_name         = "Net New MRR",
            category         = "Revenue",
            industry_formula = "New MRR + Expansion MRR − Churned MRR − Contraction MRR",
            applied_formula  = "New MRR − Churned MRR",
            reason           = "Expansion MRR not separately tracked in client data. "
                               "Net New MRR = New MRR minus Churned MRR only.",
        )
        ok("Net New MRR")
    else:
        tracker.skipped(
            kpi_name         = "Net New MRR",
            category         = "Revenue",
            industry_formula = "New MRR + Expansion MRR − Churned MRR − Contraction MRR",
            reason           = "new_mrr or churned_mrr not available.",
        )

    # ── Total Revenue ─────────────────────────────────────────
    total_rev = to_num(rev, "total_revenue")
    if total_rev is not None:
        kpi["Total_Revenue"] = total_rev.values
        tracker.add(
            kpi_name         = "Total Revenue",
            category         = "Revenue",
            industry_formula = "Sum of all revenue (recurring + one-time + services)",
            applied_formula  = "total_revenue from master_revenue",
            reason           = "total_revenue in master_revenue = paid + partial revenue "
                               "aggregated monthly from transaction-level data.",
        )
        ok("Total Revenue")
    else:
        tracker.skipped(
            kpi_name         = "Total Revenue",
            category         = "Revenue",
            industry_formula = "Sum of all revenue",
            reason           = "total_revenue column not found in master_revenue.",
        )

    # ── Revenue Growth MoM% ───────────────────────────────────
    mom = to_num(rev, "mom_growth_pct")
    if mom is not None:
        kpi["Revenue_Growth_MoM_Pct"] = mom.values
        tracker.add(
            kpi_name         = "Revenue Growth Rate MoM%",
            category         = "Revenue",
            industry_formula = "(This Month Revenue − Last Month Revenue) / "
                               "Last Month Revenue × 100",
            applied_formula  = "mom_growth_pct from master_revenue "
                               "(pre-calculated in convert.py)",
            reason           = "Pre-calculated during master file generation. "
                               "Formula: pct_change() on total_revenue series.",
        )
        ok("Revenue Growth MoM%")
    else:
        # Calculate from total_revenue if available
        if total_rev is not None:
            mom_calc = total_rev.pct_change() * 100
            kpi["Revenue_Growth_MoM_Pct"] = mom_calc.values
            tracker.add(
                kpi_name         = "Revenue Growth Rate MoM%",
                category         = "Revenue",
                industry_formula = "(This Month Revenue − Last Month Revenue) / "
                                   "Last Month Revenue × 100",
                applied_formula  = "(total_revenue − prev_month_revenue) / "
                                   "prev_month_revenue × 100",
                reason           = "mom_growth_pct not in master_revenue. "
                                   "Calculated directly from total_revenue.",
            )
            ok("Revenue Growth MoM% (calculated)")
        else:
            tracker.skipped(
                kpi_name         = "Revenue Growth Rate MoM%",
                category         = "Revenue",
                industry_formula = "(This Month Revenue − Last Month Revenue) / "
                                   "Last Month Revenue × 100",
                reason           = "Neither mom_growth_pct nor total_revenue available.",
            )

    # ── Revenue Growth YoY% ───────────────────────────────────
    if total_rev is not None and len(total_rev) >= 13:
        yoy = total_rev.pct_change(periods=12) * 100
        kpi["Revenue_Growth_YoY_Pct"] = yoy.values
        tracker.add(
            kpi_name         = "Revenue Growth Rate YoY%",
            category         = "Revenue",
            industry_formula = "(This Month Revenue − Same Month Last Year) / "
                               "Same Month Last Year × 100",
            applied_formula  = "total_revenue.pct_change(periods=12) × 100",
            reason           = "Calculated by comparing each month to same "
                               "month 12 periods ago.",
        )
        ok("Revenue Growth YoY%")
    else:
        tracker.skipped(
            kpi_name         = "Revenue Growth Rate YoY%",
            category         = "Revenue",
            industry_formula = "(This Month Revenue − Same Month Last Year) / "
                               "Same Month Last Year × 100",
            reason           = f"Less than 13 months of data available. "
                               f"Need at least 13 months for YoY comparison.",
        )

    # ── ARPU ─────────────────────────────────────────────────
    end_cust = to_num(cust, "end_customers")
    if end_mrr is not None and end_cust is not None:
        kpi["ARPU"] = safe_div(
            pd.Series(end_mrr.values),
            pd.Series(end_cust.values)
        ).values
        tracker.add(
            kpi_name         = "ARPU — Average Revenue Per User",
            category         = "Revenue",
            industry_formula = "Total MRR / Active Customer Count",
            applied_formula  = "end_mrr / end_customers",
            reason           = "MRR used (not total_revenue) as ARPU in SaaS "
                               "context refers to recurring revenue per active user.",
        )
        ok("ARPU")
    else:
        tracker.skipped(
            kpi_name         = "ARPU — Average Revenue Per User",
            category         = "Revenue",
            industry_formula = "Total MRR / Active Customer Count",
            reason           = "end_mrr or end_customers not available.",
        )

    return kpi


def calc_customer_kpis(kpi: pd.DataFrame,
                       cust: "pd.DataFrame | None", 
                       tracker: FormulaTracker) -> pd.DataFrame:

    """
    Customer KPIs:
      Churn Rate, Revenue Churn Rate, New Customers,
      Active Customers, Customer Growth Rate, Logo Retention Rate
    """

    # ── Customer Churn Rate ───────────────────────────────────
    churn_pct = to_num(cust, "churn_rate_pct")
    if churn_pct is not None:
        kpi["Churn_Rate_Pct"] = churn_pct.values
        tracker.add(
            kpi_name         = "Customer Churn Rate",
            category         = "Customer",
            industry_formula = "Churned Customers / Beginning Customers × 100",
            applied_formula  = "churn_rate_pct from master_customers "
                               "(pre-calculated in convert.py)",
            reason           = "Formula: churned_customers / (beg_customers + new_customers) × 100. "
                               "Pre-calculated during master file generation.",
        )
        ok("Customer Churn Rate")
    else:
        # Try to calculate from components
        churned_c = to_num(cust, "churned_customers")
        beg_c     = to_num(cust, "beg_customers")
        new_c     = to_num(cust, "new_customers")
        if churned_c is not None and beg_c is not None:
            denom = beg_c + (new_c if new_c is not None else 0)
            kpi["Churn_Rate_Pct"] = safe_div(churned_c, denom).values * 100
            tracker.add(
                kpi_name         = "Customer Churn Rate",
                category         = "Customer",
                industry_formula = "Churned Customers / Beginning Customers × 100",
                applied_formula  = "churned_customers / (beg_customers + new_customers) × 100",
                reason           = "churn_rate_pct not in master_customers. "
                                   "Calculated from raw customer counts.",
            )
            ok("Customer Churn Rate (calculated)")
        else:
            tracker.skipped(
                kpi_name         = "Customer Churn Rate",
                category         = "Customer",
                industry_formula = "Churned Customers / Beginning Customers × 100",
                reason           = "churn_rate_pct, churned_customers, or "
                                   "beg_customers not available.",
            )

    # ── Revenue Churn Rate ────────────────────────────────────
    churned_mrr = to_num(cust, "churned_mrr")
    beg_mrr     = to_num(cust, "beg_mrr")
    if churned_mrr is not None and beg_mrr is not None:
        kpi["Revenue_Churn_Rate_Pct"] = safe_div(churned_mrr, beg_mrr).values * 100
        tracker.add(
            kpi_name         = "Revenue Churn Rate",
            category         = "Customer",
            industry_formula = "Churned MRR / Beginning MRR × 100",
            applied_formula  = "churned_mrr / beg_mrr × 100",
            reason           = "Tracks revenue lost from churn — separate from "
                               "customer count churn. Healthy < 1% monthly.",
        )
        ok("Revenue Churn Rate")
    else:
        tracker.skipped(
            kpi_name         = "Revenue Churn Rate",
            category         = "Customer",
            industry_formula = "Churned MRR / Beginning MRR × 100",
            reason           = "churned_mrr or beg_mrr not available in master_customers.",
        )

    # ── New Customers ─────────────────────────────────────────
    new_c = to_num(cust, "new_customers")
    if new_c is not None:
        kpi["New_Customers"] = new_c.values
        tracker.add(
            kpi_name         = "New Customers",
            category         = "Customer",
            industry_formula = "Count of customers who signed up this month",
            applied_formula  = "new_customers from master_customers",
            reason           = "Directly available from customer signup cohort data.",
        )
        ok("New Customers")
    else:
        tracker.skipped(
            kpi_name         = "New Customers",
            category         = "Customer",
            industry_formula = "Count of customers who signed up this month",
            reason           = "new_customers column not found in master_customers.",
        )

    # ── Active Customers ──────────────────────────────────────
    end_c = to_num(cust, "end_customers")
    if end_c is not None:
        kpi["Active_Customers"] = end_c.values
        tracker.add(
            kpi_name         = "Active Customers",
            category         = "Customer",
            industry_formula = "Count of active customers at end of month",
            applied_formula  = "end_customers from master_customers",
            reason           = "end_customers = beg + new - churned, "
                               "calculated in convert.py.",
        )
        ok("Active Customers")
    else:
        tracker.skipped(
            kpi_name         = "Active Customers",
            category         = "Customer",
            industry_formula = "Count of active customers at end of month",
            reason           = "end_customers not found in master_customers.",
        )

    # ── Customer Growth Rate ──────────────────────────────────
    beg_c     = to_num(cust, "beg_customers")
    churned_c = to_num(cust, "churned_customers")
    if new_c is not None and beg_c is not None:
        net_change = new_c - (churned_c if churned_c is not None else 0)
        kpi["Customer_Growth_Rate_Pct"] = safe_div(net_change, beg_c).values * 100
        applied = ("(new_customers − churned_customers) / beg_customers × 100"
                   if churned_c is not None
                   else "new_customers / beg_customers × 100")
        reason = ("Net customer change (new minus churned) as % of beginning count."
                  if churned_c is not None
                  else "churned_customers not available — only new customers used.")
        tracker.add(
            kpi_name         = "Customer Growth Rate",
            category         = "Customer",
            industry_formula = "(End Customers − Beg Customers) / Beg Customers × 100",
            applied_formula  = applied,
            reason           = reason,
        )
        ok("Customer Growth Rate")
    else:
        tracker.skipped(
            kpi_name         = "Customer Growth Rate",
            category         = "Customer",
            industry_formula = "(End Customers − Beg Customers) / Beg Customers × 100",
            reason           = "new_customers or beg_customers not available.",
        )

    # ── Logo Retention Rate ───────────────────────────────────
    if beg_c is not None and churned_c is not None:
        retained = beg_c - churned_c
        kpi["Logo_Retention_Rate_Pct"] = safe_div(retained, beg_c).values * 100
        tracker.add(
            kpi_name         = "Logo Retention Rate",
            category         = "Customer",
            industry_formula = "(Beg Customers − Churned Customers) / Beg Customers × 100",
            applied_formula  = "(beg_customers − churned_customers) / beg_customers × 100",
            reason           = "Measures what % of customers were retained regardless "
                               "of revenue. Healthy > 90%.",
        )
        ok("Logo Retention Rate")
    else:
        tracker.skipped(
            kpi_name         = "Logo Retention Rate",
            category         = "Customer",
            industry_formula = "(Beg Customers − Churned Customers) / Beg Customers × 100",
            reason           = "beg_customers or churned_customers not available.",
        )

    return kpi


def calc_retention_kpis(kpi: pd.DataFrame,
                         cust: "pd.DataFrame | None",
                         tracker: FormulaTracker) -> pd.DataFrame:
    """
    Retention KPIs:
      GRR, NRR, SaaS Quick Ratio
    """
    beg_mrr     = to_num(cust, "beg_mrr")
    new_mrr     = to_num(cust, "new_mrr")
    churned_mrr = to_num(cust, "churned_mrr")
    exp_mrr     = to_num(cust, "expansion_mrr")  # optional

    # ── GRR — Gross Revenue Retention ────────────────────────
    if beg_mrr is not None and churned_mrr is not None:
        grr = safe_div(beg_mrr - churned_mrr, beg_mrr) * 100
        kpi["GRR_Pct"] = grr.values
        tracker.add(
            kpi_name         = "GRR — Gross Revenue Retention",
            category         = "Retention",
            industry_formula = "(Beg MRR − Churned MRR − Contraction MRR) / Beg MRR × 100",
            applied_formula  = "(beg_mrr − churned_mrr) / beg_mrr × 100",
            reason           = "Contraction MRR not separately tracked. "
                               "Only churned MRR used. Healthy > 85%.",
        )
        ok("GRR")
    else:
        tracker.skipped(
            kpi_name         = "GRR — Gross Revenue Retention",
            category         = "Retention",
            industry_formula = "(Beg MRR − Churned MRR − Contraction MRR) / Beg MRR × 100",
            reason           = "beg_mrr or churned_mrr not available.",
        )

    # ── NRR — Net Revenue Retention ───────────────────────────
    if beg_mrr is not None and new_mrr is not None and churned_mrr is not None:
        expansion = exp_mrr if exp_mrr is not None else pd.Series(
            np.zeros(len(beg_mrr)), index=beg_mrr.index)
        nrr = safe_div(beg_mrr + expansion - churned_mrr, beg_mrr) * 100
        kpi["NRR_Pct"] = nrr.values
        applied = ("(beg_mrr + expansion_mrr − churned_mrr) / beg_mrr × 100"
                   if exp_mrr is not None
                   else "(beg_mrr − churned_mrr) / beg_mrr × 100")
        reason = ("Full NRR with expansion MRR included. Healthy > 100%."
                  if exp_mrr is not None
                  else "expansion_mrr not available — NRR calculated without expansion. "
                       "This understates true NRR. Healthy > 100%.")
        tracker.add(
            kpi_name         = "NRR — Net Revenue Retention",
            category         = "Retention",
            industry_formula = "(Beg MRR + Expansion MRR − Churned MRR − Contraction MRR) "
                               "/ Beg MRR × 100",
            applied_formula  = applied,
            reason           = reason,
        )
        ok("NRR")
    else:
        tracker.skipped(
            kpi_name         = "NRR — Net Revenue Retention",
            category         = "Retention",
            industry_formula = "(Beg MRR + Expansion MRR − Churned MRR) / Beg MRR × 100",
            reason           = "beg_mrr, new_mrr, or churned_mrr not available.",
        )

    # ── SaaS Quick Ratio ──────────────────────────────────────
    if new_mrr is not None and churned_mrr is not None:
        numerator   = (new_mrr + exp_mrr) if exp_mrr is not None else new_mrr
        quick_ratio = safe_div(
            pd.Series(numerator.values),
            pd.Series(churned_mrr.values)
        )
        kpi["SaaS_Quick_Ratio"] = quick_ratio.values
        applied = ("(new_mrr + expansion_mrr) / churned_mrr"
                   if exp_mrr is not None
                   else "new_mrr / churned_mrr")
        reason = ("Full quick ratio with expansion. > 4 excellent."
                  if exp_mrr is not None
                  else "expansion_mrr not available — quick ratio uses new_mrr only. "
                       "> 4 excellent, > 1 ok, < 1 shrinking.")
        tracker.add(
            kpi_name         = "SaaS Quick Ratio",
            category         = "Retention",
            industry_formula = "(New MRR + Expansion MRR) / (Churned MRR + Contraction MRR)",
            applied_formula  = applied,
            reason           = reason,
        )
        ok("SaaS Quick Ratio")
    else:
        tracker.skipped(
            kpi_name         = "SaaS Quick Ratio",
            category         = "Retention",
            industry_formula = "(New MRR + Expansion MRR) / (Churned MRR + Contraction MRR)",
            reason           = "new_mrr or churned_mrr not available.",
        )

    return kpi


def calc_expense_kpis(kpi: pd.DataFrame,
                      exp: "pd.DataFrame | None",
                      rev_series: "pd.Series | None",
                      tracker: FormulaTracker) -> pd.DataFrame:
    """
    Expense KPIs:
      Total OpEx, Burn Rate (Gross + Net),
      Per-category % of OpEx, Per-category % of Revenue
    All category columns are dynamic — no hardcoding.
    """
    total_exp = to_num(exp, "total_expenses")

    # ── Total OpEx ────────────────────────────────────────────
    if total_exp is not None:
        kpi["Total_OpEx"] = total_exp.values
        tracker.add(
            kpi_name         = "Total OpEx",
            category         = "Expenses",
            industry_formula = "Sum of all operating expenses",
            applied_formula  = "total_expenses from master_expenses",
            reason           = "Sum of all expense categories per month.",
        )
        ok("Total OpEx")
    else:
        tracker.skipped(
            kpi_name         = "Total OpEx",
            category         = "Expenses",
            industry_formula = "Sum of all operating expenses",
            reason           = "total_expenses not found in master_expenses.",
        )

    # ── Burn Rate — Gross & Net ───────────────────────────────
    if total_exp is not None:
        kpi["Gross_Burn_Rate"] = total_exp.values
        tracker.add(
            kpi_name         = "Gross Burn Rate",
            category         = "Expenses",
            industry_formula = "Total monthly cash outflow (all expenses)",
            applied_formula  = "total_expenses from master_expenses",
            reason           = "Gross Burn = total spend regardless of revenue.",
        )
        ok("Gross Burn Rate")

        if rev_series is not None:
            net_burn = total_exp.values - rev_series.values
            kpi["Net_Burn_Rate"] = net_burn
            tracker.add(
                kpi_name         = "Net Burn Rate",
                category         = "Expenses",
                industry_formula = "Total Expenses − Total Revenue",
                applied_formula  = "total_expenses − total_revenue",
                reason           = "Net Burn shows actual cash consumption after revenue. "
                                   "Positive = burning cash, Negative = profitable.",
            )
            ok("Net Burn Rate")
        else:
            tracker.skipped(
                kpi_name         = "Net Burn Rate",
                category         = "Expenses",
                industry_formula = "Total Expenses − Total Revenue",
                reason           = "total_revenue not available — net burn cannot be calculated.",
            )
    else:
        tracker.skipped(
            kpi_name         = "Gross Burn Rate",
            category         = "Expenses",
            industry_formula = "Total monthly cash outflow",
            reason           = "total_expenses not available.",
        )

    # ── Dynamic Category % of OpEx & Revenue ─────────────────
    # Jo bhi category columns master_expenses mein hain — sab dynamically pick karo
    # "month" aur "total_expenses" skip karo — baaki sab category columns hain
    skip_cols = {"month", "total_expenses", "s_no"}

    if exp is not None:
        cat_cols = [c for c in exp.columns if c not in skip_cols]

        for cat in cat_cols:
            cat_series = to_num(exp, cat)
            if cat_series is None:
                continue

            col_key = cat.replace(" ", "_").replace("/", "_")

            # % of OpEx
            if total_exp is not None:
                kpi[f"{col_key}_Pct_OpEx"] = safe_div(
                    cat_series, total_exp
                ).values * 100
                tracker.add(
                    kpi_name         = f"{cat} % of OpEx",
                    category         = "Expenses",
                    industry_formula = f"{cat} Spend / Total OpEx × 100",
                    applied_formula  = f"{cat} / total_expenses × 100",
                    reason           = f"Shows {cat}'s share of total operating expenses.",
                )

            # % of Revenue
            if rev_series is not None:
                kpi[f"{col_key}_Pct_Revenue"] = safe_div(
                    cat_series, pd.Series(rev_series.values)
                ).values * 100
                tracker.add(
                    kpi_name         = f"{cat} % of Revenue",
                    category         = "Expenses",
                    industry_formula = f"{cat} Spend / Total Revenue × 100",
                    applied_formula  = f"{cat} / total_revenue × 100",
                    reason           = f"Benchmarks {cat} cost against revenue generated.",
                )

        if cat_cols:
            ok(f"Expense category breakdowns — {len(cat_cols)} categories")

    return kpi


def calc_financial_kpis(kpi: pd.DataFrame,
                        rev_series: "pd.Series | None",
                        total_exp: "pd.Series | None",
                        exp: "pd.DataFrame | None",
                        tracker: FormulaTracker) -> pd.DataFrame:
    """
    Financial KPIs:
      COGS (dynamic — Infrastructure + Tech type columns)
      Gross Profit, Gross Margin%,
      Net Profit, Net Margin%,
      EBITDA, Rule of 40
    """

    # ── COGS — dynamically find karo expense columns se ──────
    # SaaS mein COGS = direct cost of service delivery
    # Keywords: infrastructure, tech, hosting, server, cloud, aws, saas, software
    COGS_KEYWORDS = [
        "infrastructure", "infra", "tech", "technology",
        "hosting", "server", "cloud", "aws", "azure", "gcp",
        "saas", "software", "platform", "devops", "database"
    ]
    skip_cols = {"month", "total_expenses", "s_no"}

    cogs_series = None
    cogs_cols   = []

    if exp is not None:
        # Dynamically COGS columns dhundo
        cogs_cols = [
            c for c in exp.columns
            if c not in skip_cols and
            any(kw in c.lower() for kw in COGS_KEYWORDS)
        ]

        if cogs_cols:
            cogs_total = sum(
                pd.to_numeric(exp[c], errors="coerce").fillna(0)
                for c in cogs_cols
            )
            cogs_series = pd.Series(cogs_total.values)
            kpi["COGS"] = cogs_series.values
            tracker.add(
                kpi_name         = "COGS — Cost of Goods Sold",
                category         = "Financial",
                industry_formula = "Direct costs of delivering the service "
                                   "(Infrastructure + Tech)",
                applied_formula  = f"Sum of: {cogs_cols}",
                reason           = f"COGS columns found dynamically using keywords. "
                                   f"Columns used: {cogs_cols}. "
                                   f"These represent direct service delivery costs.",
            )
            ok(f"COGS (columns: {cogs_cols})")
        else:
            tracker.skipped(
                kpi_name         = "COGS — Cost of Goods Sold",
                category         = "Financial",
                industry_formula = "Infrastructure + Tech costs",
                reason           = "No COGS-related columns found in master_expenses. "
                                   "Keywords checked: infrastructure, tech, hosting, "
                                   "server, cloud, aws, saas, software.",
            )
            warn("COGS — no matching columns found")

    # ── Gross Profit & Gross Margin% ─────────────────────────
    if rev_series is not None and cogs_series is not None:
        # COGS available — sahi formula use karo
        gross_profit = pd.Series(rev_series.values) - cogs_series
        gross_margin = safe_div(gross_profit,
                                pd.Series(rev_series.values)) * 100
        kpi["Gross_Profit"]     = gross_profit.values
        kpi["Gross_Margin_Pct"] = gross_margin.values

        tracker.add(
            kpi_name         = "Gross Profit",
            category         = "Financial",
            industry_formula = "Total Revenue − COGS",
            applied_formula  = f"total_revenue − ({' + '.join(cogs_cols)})",
            reason           = "COGS calculated from Infrastructure + Tech columns. "
                               "True COGS — not total expenses. Healthy SaaS GM > 70%.",
        )
        tracker.add(
            kpi_name         = "Gross Margin %",
            category         = "Financial",
            industry_formula = "Gross Profit / Total Revenue × 100",
            applied_formula  = f"(total_revenue − COGS) / total_revenue × 100",
            reason           = "Based on actual COGS (Infrastructure + Tech). "
                               "More accurate than using total expenses. "
                               "Healthy SaaS > 70%, Excellent > 80%.",
        )
        ok("Gross Profit")
        ok("Gross Margin %")

    elif rev_series is not None and total_exp is not None:
        # COGS nahi mila — total_expenses proxy use karo
        gross_profit = pd.Series(rev_series.values) - pd.Series(total_exp.values)
        gross_margin = safe_div(gross_profit,
                                pd.Series(rev_series.values)) * 100
        kpi["Gross_Profit"]     = gross_profit.values
        kpi["Gross_Margin_Pct"] = gross_margin.values

        tracker.add(
            kpi_name         = "Gross Profit",
            category         = "Financial",
            industry_formula = "Total Revenue − COGS",
            applied_formula  = "total_revenue − total_expenses (proxy)",
            reason           = "COGS columns not found. Total expenses used as proxy. "
                               "This overstates costs — true GM will be higher. "
                               "Interpret with caution.",
        )
        tracker.add(
            kpi_name         = "Gross Margin %",
            category         = "Financial",
            industry_formula = "Gross Profit / Total Revenue × 100",
            applied_formula  = "(total_revenue − total_expenses) / total_revenue × 100",
            reason           = "Proxy GM using total expenses — understated. "
                               "True SaaS GM ~70-80%. Add Infrastructure/Tech "
                               "columns for accurate calculation.",
        )
        ok("Gross Profit (proxy — no COGS)")
        ok("Gross Margin % (proxy)")
    else:
        for kpi_name in ["Gross Profit", "Gross Margin %"]:
            tracker.skipped(
                kpi_name         = kpi_name,
                category         = "Financial",
                industry_formula = "Revenue − COGS",
                reason           = "total_revenue not available.",
            )

    # ── Net Profit & Net Margin% ──────────────────────────────
    # Net Profit = Revenue - Total Expenses (COGS se alag)
    if rev_series is not None and total_exp is not None:
        net_profit = pd.Series(rev_series.values) - pd.Series(total_exp.values)
        net_margin = safe_div(net_profit,
                              pd.Series(rev_series.values)) * 100
        kpi["Net_Profit"]     = net_profit.values
        kpi["Net_Margin_Pct"] = net_margin.values

        tracker.add(
            kpi_name         = "Net Profit / Loss",
            category         = "Financial",
            industry_formula = "Total Revenue − Total Expenses "
                               "(incl. tax, interest)",
            applied_formula  = "total_revenue − total_expenses",
            reason           = "All operating expenses included. "
                               "Tax and interest not separately tracked.",
        )
        tracker.add(
            kpi_name         = "Net Margin %",
            category         = "Financial",
            industry_formula = "Net Profit / Total Revenue × 100",
            applied_formula  = "(total_revenue − total_expenses) "
                               "/ total_revenue × 100",
            reason           = "Based on total expenses. Healthy > 10%.",
        )
        ok("Net Profit")
        ok("Net Margin %")
    else:
        for kpi_name in ["Net Profit / Loss", "Net Margin %"]:
            tracker.skipped(
                kpi_name         = kpi_name,
                category         = "Financial",
                industry_formula = "Revenue − Total Expenses",
                reason           = "total_revenue or total_expenses not available.",
            )

    # ── EBITDA ────────────────────────────────────────────────
    if rev_series is not None and total_exp is not None:
        ebitda = pd.Series(rev_series.values) - pd.Series(total_exp.values)
        kpi["EBITDA"] = ebitda.values
        tracker.add(
            kpi_name         = "EBITDA",
            category         = "Financial",
            industry_formula = "Revenue − OpEx "
                               "(excl. interest, tax, depreciation, amortization)",
            applied_formula  = "total_revenue − total_expenses",
            reason           = "D&A, interest, tax not separately tracked — "
                               "approximated as Revenue minus total operating expenses.",
        )
        ok("EBITDA (approximated)")
    else:
        tracker.skipped(
            kpi_name         = "EBITDA",
            category         = "Financial",
            industry_formula = "Revenue − OpEx (excl. D&A, interest, tax)",
            reason           = "total_revenue or total_expenses not available.",
        )

    # ── Rule of 40 ────────────────────────────────────────────
    if "Revenue_Growth_MoM_Pct" in kpi.columns and \
       "Net_Margin_Pct" in kpi.columns:
        kpi["Rule_of_40"] = (
            pd.to_numeric(kpi["Revenue_Growth_MoM_Pct"], errors="coerce") +
            pd.to_numeric(kpi["Net_Margin_Pct"], errors="coerce")
        )
        tracker.add(
            kpi_name         = "Rule of 40",
            category         = "Financial",
            industry_formula = "Revenue Growth Rate % + Net Profit Margin %",
            applied_formula  = "Revenue_Growth_MoM_Pct + Net_Margin_Pct",
            reason           = "Standard SaaS health score. "
                               "> 40 healthy, > 60 excellent. "
                               "Uses MoM growth rate (monthly basis).",
        )
        ok("Rule of 40")
    else:
        tracker.skipped(
            kpi_name         = "Rule of 40",
            category         = "Financial",
            industry_formula = "Revenue Growth Rate % + Net Profit Margin %",
            reason           = "Revenue growth rate or net margin not available.",
        )

    return kpi

def calc_unit_economics(kpi: pd.DataFrame,
                        cust: "pd.DataFrame | None",
                        exp:  "pd.DataFrame | None",
                        tracker: FormulaTracker) -> pd.DataFrame:
    """
    Unit Economics KPIs:
      LTV, CAC, LTV:CAC Ratio, CAC Payback Period
    All expense categories checked dynamically.
    """

    # ── LTV ──────────────────────────────────────────────────
    # LTV = ARPU / Monthly Churn Rate
    # Better: ARPU × Gross Margin% / Monthly Churn Rate
    # Use what's available
    arpu      = pd.to_numeric(kpi.get("ARPU"),             errors="coerce") \
                if "ARPU" in kpi.columns else None
    churn_pct = pd.to_numeric(kpi.get("Churn_Rate_Pct"),   errors="coerce") \
                if "Churn_Rate_Pct" in kpi.columns else None
    gm_pct    = pd.to_numeric(kpi.get("Gross_Margin_Pct"), errors="coerce") \
                if "Gross_Margin_Pct" in kpi.columns else None

    if arpu is not None and churn_pct is not None:
        churn_decimal = churn_pct / 100
        if gm_pct is not None:
            ltv = safe_div(arpu * (gm_pct / 100), churn_decimal)
            applied = "ARPU × (Gross_Margin_Pct / 100) / (Churn_Rate_Pct / 100)"
            reason  = ("Full LTV formula with gross margin. "
                       "Gross margin uses proxy costs (no COGS). "
                       "Interpret with caution.")
        else:
            ltv     = safe_div(arpu, churn_decimal)
            applied = "ARPU / (Churn_Rate_Pct / 100)"
            reason  = ("Simplified LTV without gross margin — "
                       "gross margin not available. "
                       "True LTV = ARPU × Gross Margin% / Churn Rate.")

        kpi["LTV"] = ltv.values
        tracker.add(
            kpi_name         = "LTV — Customer Lifetime Value",
            category         = "Unit Economics",
            industry_formula = "ARPU × Gross Margin % / Monthly Churn Rate",
            applied_formula  = applied,
            reason           = reason,
        )
        ok("LTV")
    else:
        tracker.skipped(
            kpi_name         = "LTV — Customer Lifetime Value",
            category         = "Unit Economics",
            industry_formula = "ARPU × Gross Margin % / Monthly Churn Rate",
            reason           = "ARPU or Churn Rate not available.",
        )

    # ── CAC ──────────────────────────────────────────────────
    # CAC = Sales & Marketing Spend / New Customers
    # Dynamically find marketing/sales columns from master_expenses
    cac_calculated = False
    if exp is not None:
        # Dynamically find S&M related columns
        sm_keywords  = ["marketing", "sales", "advertising", "ads",
                        "promotion", "campaign", "acquisition","Marketing", "S&M"  ]
        skip_cols    = {"month", "total_expenses", "s_no"}
        sm_cols      = [
            c for c in exp.columns
            if c not in skip_cols and
            any(kw in c.lower() for kw in sm_keywords)
        ]

        new_c = (pd.to_numeric(kpi["New_Customers"], errors="coerce")
                 if "New_Customers" in kpi.columns else None)
       

        if sm_cols and new_c is not None:
            sm_spend = sum(
                to_num(exp, c) for c in sm_cols
                if to_num(exp, c) is not None
            )
            if not isinstance(sm_spend, (int, float)):
                cac = safe_div(
                    pd.Series(sm_spend.values),
                    pd.Series(new_c.values)
                )
                kpi["CAC"] = cac.values
               
                tracker.add(
                    kpi_name         = "CAC — Customer Acquisition Cost",
                    category         = "Unit Economics",
                    industry_formula = "Total Sales & Marketing Spend / New Customers",
                    applied_formula  = f"({' + '.join(sm_cols)}) / new_customers",
                    reason           = f"S&M columns found dynamically: {sm_cols}. "
                                       f"CAC = sum of these categories / new customers acquired.",
                )
                ok(f"CAC (using: {sm_cols})")
                cac_calculated = True
    if not cac_calculated:
        tracker.skipped(
            kpi_name         = "CAC — Customer Acquisition Cost",
            category         = "Unit Economics",
            industry_formula = "Total Sales & Marketing Spend / New Customers",
            reason           = "No Sales/Marketing expense columns found in "
                               "master_expenses, or new_customers not available.",
        )

    # ── LTV:CAC Ratio ─────────────────────────────────────────
    if "LTV" in kpi.columns and "CAC" in kpi.columns:
        ltv_s = pd.to_numeric(kpi["LTV"], errors="coerce")
        cac_s = pd.to_numeric(kpi["CAC"], errors="coerce")
        kpi["LTV_CAC_Ratio"] = safe_div(ltv_s, cac_s).values
        tracker.add(
            kpi_name         = "LTV:CAC Ratio",
            category         = "Unit Economics",
            industry_formula = "LTV / CAC",
            applied_formula  = "LTV / CAC",
            reason           = "3:1 healthy, 5:1+ excellent, <1:1 danger zone.",
        )
        ok("LTV:CAC Ratio")
    else:
        tracker.skipped(
            kpi_name         = "LTV:CAC Ratio",
            category         = "Unit Economics",
            industry_formula = "LTV / CAC",
            reason           = "LTV or CAC not available.",
        )
   
    # ── CAC Payback Period ────────────────────────────────────
    if "CAC" in kpi.columns and "ARPU" in kpi.columns:
        cac_s  = pd.to_numeric(kpi["CAC"],  errors="coerce")
        arpu_s = pd.to_numeric(kpi["ARPU"], errors="coerce")
        gm_s   = (pd.to_numeric(kpi["Gross_Margin_Pct"], errors="coerce") / 100
                  if "Gross_Margin_Pct" in kpi.columns else None)

        if gm_s is not None:
            payback  = safe_div(cac_s, arpu_s * gm_s)
            applied  = "CAC / (ARPU × Gross_Margin_Pct)"
            reason   = ("Full payback formula. Gross margin uses proxy costs. "
                        "< 12 months excellent, < 18 months healthy.")
        else:
            payback  = safe_div(cac_s, arpu_s)
            applied  = "CAC / ARPU"
            reason   = ("Simplified — gross margin not available. "
                        "Understates payback period. "
                        "< 12 months excellent, < 18 months healthy.")

        kpi["CAC_Payback_Months"] = payback.values
        tracker.add(
            kpi_name         = "CAC Payback Period",
            category         = "Unit Economics",
            industry_formula = "CAC / (ARPU × Gross Margin %)",
            applied_formula  = applied,
            reason           = reason,
        )
        ok("CAC Payback Period")
    else:
        tracker.skipped(
            kpi_name         = "CAC Payback Period",
            category         = "Unit Economics",
            industry_formula = "CAC / (ARPU × Gross Margin %)",
            reason           = "CAC or ARPU not available.",
        )



    return kpi



# ═══════════════════════════════════════════════════════════════
# TERMINAL SUMMARY PRINTER
# ═══════════════════════════════════════════════════════════════

def print_kpi_summary(kpi: pd.DataFrame, tracker: FormulaTracker):
    """Terminal mein monthly KPI snapshot print karo."""

    calculated = [e for e in tracker.entries if e["status"] == "calculated"]
    skipped    = [e for e in tracker.entries if e["status"] == "skipped"]

    header("KPI SUMMARY")

    # Latest month snapshot
    if not kpi.empty:
        latest = kpi.iloc[-1]
        month  = latest.get("month", "N/A")
        print(f"\n  Latest Month: {BOLD}{month}{RESET}\n")

        snap_cols = {
            "MRR":                    ("MRR",              "₹{:>15,.0f}"),
            "ARR":                    ("ARR",              "₹{:>15,.0f}"),
            "Total_Revenue":          ("Total Revenue",    "₹{:>15,.0f}"),
            "Active_Customers":       ("Active Customers", "{:>15,.0f}"),
            "Churn_Rate_Pct":         ("Churn Rate",       "{:>14.2f}%"),
            "Revenue_Growth_MoM_Pct": ("MoM Growth",       "{:>14.2f}%"),
            "Gross_Margin_Pct":       ("Gross Margin",     "{:>14.2f}%"),
            "Net_Profit":             ("Net Profit",       "₹{:>15,.0f}"),
            "ARPU":                   ("ARPU",             "₹{:>15,.0f}"),
            "LTV":                    ("LTV",              "₹{:>15,.0f}"),
            "LTV_CAC_Ratio":          ("LTV:CAC",          "{:>15.2f}x"),
            "CAC_Payback_Months":     ("CAC Payback",      "{:>13.1f} mo"),
            "GRR_Pct":                ("GRR",              "{:>14.2f}%"),
            "NRR_Pct":                ("NRR",              "{:>14.2f}%"),
        }

        for col, (label, fmt) in snap_cols.items():
            if col in latest.index:
                val = latest[col]
                try:
                    val_f  = float(val)
                    val_str = fmt.format(val_f)
                except (ValueError, TypeError):
                    val_str = str(val)
                print(f"    {label:<22}: {val_str}")

    # Counts
    print(f"\n{'─'*55}")
    print(f"  {GREEN}✅  Calculated : {len(calculated)} KPIs{RESET}")
    print(f"  {YELLOW}⚠️   Skipped    : {len(skipped)} KPIs{RESET}")

    if skipped:
        print(f"\n  Skipped KPIs (column not available):")
        for e in skipped:
            print(f"    {RED}→{RESET}  {e['kpi_name']}")

    print(f"{'─'*55}\n")


# ═══════════════════════════════════════════════════════════════
# MAIN RUNNER
# ═══════════════════════════════════════════════════════════════

def run_kpi(client_name: str) -> pd.DataFrame:
    """
    Client ke master files se saare KPIs calculate karo.
    Returns: kpi_summary DataFrame
    """
    client_dir = CLIENTS_DIR / client_name
    config_path = client_dir / "output" /"config.json"
    master_dir  = client_dir / "output" / "master"
    kpi_dir     = client_dir / "output" / "kpi"
    kpi_dir.mkdir(parents=True, exist_ok=True)

    if not config_path.exists():
        err(f"config.json nahi mila: {config_path}")
        return pd.DataFrame()

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    company_name = config.get("company_name", client_name)

    print(f"\n{'='*55}")
    print(f"  SAAS INTAKE — KPI CALCULATOR")
    print(f"  Company : {company_name}")
    print(f"  Client  : {client_name}")
    print(f"{'='*55}")

    # ── Step 1: Master files load ─────────────────────────────
    header("LOADING MASTER FILES")
    masters = load_master_files(master_dir)

    # ── Step 2: Month index build ─────────────────────────────
    months = build_month_index(masters)
    if not months:
        err("Koi valid month data nahi mila — kpi calculate nahi ho sakta")
        return pd.DataFrame()
    info(f"Month range: {months[0]} → {months[-1]} ({len(months)} months)")

    # ── Step 3: Align all master files to month index ─────────
    cust = align(masters.get("customers"), months)
    rev  = align(masters.get("revenue"),   months)
    exp  = align(masters.get("expenses"),  months)

    # ── Step 4: KPI table initialize ──────────────────────────
    kpi = pd.DataFrame({"month": months})

    # Formula tracker initialize
    tracker = FormulaTracker(
        client_name    = company_name,
        months_covered = months,
    )

    # Commonly needed series — reuse across calculators
    total_rev_series = to_num(rev, "total_revenue")  if rev  is not None else None
    total_exp_series = to_num(exp, "total_expenses") if exp  is not None else None
    exp_aligned = masters.get("expenses")
    if exp_aligned is not None:
        exp_aligned = align(exp_aligned, months)
    print(type(exp_aligned))
    print(exp_aligned.columns if exp_aligned is not None else "None")
    print(exp_aligned.head(2) if exp_aligned is not None else "None")
    # ── Step 5: Calculate KPI groups ──────────────────────────
    header("CALCULATING REVENUE KPIs")
    kpi = calc_revenue_kpis(kpi, cust, rev, tracker)

    header("CALCULATING CUSTOMER KPIs")
    kpi = calc_customer_kpis(kpi, cust, tracker)

    header("CALCULATING RETENTION KPIs")
    kpi = calc_retention_kpis(kpi, cust, tracker)

    header("CALCULATING EXPENSE KPIs")
    kpi = calc_expense_kpis(kpi, exp_aligned, total_rev_series, tracker)

    header("CALCULATING FINANCIAL KPIs")
    kpi = calc_financial_kpis(kpi, total_rev_series, total_exp_series, exp_aligned, tracker)

    header("CALCULATING UNIT ECONOMICS KPIs")
    kpi = calc_unit_economics(kpi, cust, exp_aligned, tracker)

    # ── Step 6: Round numeric columns ─────────────────────────
    for col in kpi.columns:
        if col != "month":
            kpi[col] = pd.to_numeric(kpi[col], errors="coerce").round(2)

    # ── Step 7: Save CSV ───────────────────────────────────────
    header("SAVING OUTPUT")
    csv_path = kpi_dir / "kpi_summary.csv"
    kpi.to_csv(csv_path, index=False)
    ok(f"KPI summary saved → output/kpi/kpi_summary.csv "
       f"({len(kpi)} months × {len(kpi.columns)} KPIs)")

    # ── Step 8: Save formula notes ────────────────────────────
    notes_path = kpi_dir / "kpi_formula_notes.txt"
    tracker.save(notes_path)

    # ── Step 9: Terminal summary ───────────────────────────────
    print_kpi_summary(kpi, tracker)

    print(f"  ➡️  Ab reports banao:\n"
          f"  python reports/generate.py --client {client_name}\n")

    return kpi 


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="KPI Calculator")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    args = parser.parse_args()
    run_kpi(args.client)