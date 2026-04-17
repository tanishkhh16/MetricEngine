"""
engine/cleaner.py  —  saas_intake/engine/ folder mein jaayegi

Kaam:
  - clients/{client}/config.json padho
  - config ke column_mapping se file columns → standard names
  - base_types se pata karo kaunsi cleaning apply karni hai
  - Har file ko clean karo
  - clients/{client}/output/clean/ mein save karo

Usage:
  python engine/cleaner.py --client technova
  from engine.cleaner import run_cleaner
  run_cleaner("technova")
"""

import os
import sys
import json
import re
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

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}ℹ️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ═══════════════════════════════════════════════════════════════
# STANDARDIZATION MAPS
# ═══════════════════════════════════════════════════════════════

PLAN_MAP = {
    "starter":      "Starter", "start":        "Starter",
    "basic":        "Starter", "free":         "Starter",
    "starter plan": "Starter",
    "growth":       "Growth",  "growth plan":  "Growth",
    "standard":     "Growth",  "medium":       "Growth",
    "pro":          "Pro",     "pro plan":     "Pro",
    "premium":      "Pro",     "enterprise":   "Pro",
    "advanced":     "Pro",
    "trial":        "Trial",   "custom":       "Custom",
}

STATUS_MAP = {
    "active":     "Active",  "actve":     "Active",
    "1":          "Active",  "yes":       "Active",
    "current":    "Active",
    "churned":    "Churned", "cancelled": "Churned",
    "canceled":   "Churned", "inactive":  "Churned",
    "0":          "Churned", "no":        "Churned",
    "trial":      "Trial",   "trialing":  "Trial",
    "free trial": "Trial",
}

COUNTRY_MAP = {
    "us":            "United States", "usa":    "United States",
    "united states": "United States", "u.s.":   "United States",
    "uk":            "United Kingdom","gb":      "United Kingdom",
    "in":            "India",         "india":   "India",
    "au":            "Australia",     "sg":      "Singapore",
    "de":            "Germany",       "fr":      "France",
    "ae":            "UAE",           "uae":     "UAE",
    "dubai":         "UAE",           "canada":  "Canada",
    "ca":            "Canada",
}

CATEGORY_MAP = {
    "salaries":          "Salaries",       "salary":          "Salaries",
    "staff costs":       "Salaries",       "payroll":         "Salaries",
    "wages":             "Salaries",       "hr cost":         "Salaries",
    "compensation":      "Salaries",       "talent":          "Salaries",
    "marketing":         "Marketing",      "mktg":            "Marketing",
    "ads":               "Marketing",      "advertising":     "Marketing",
    "promotions":        "Marketing",      "campaign":        "Marketing",
    "digital marketing": "Marketing",      "pr":              "Marketing",
    "paid social":       "Marketing",      "paid search":     "Marketing",
    "seo":               "Marketing",      "email":           "Marketing",
    "referral":          "Marketing",      "influencer":      "Marketing",
    "webinar":           "Marketing",      "organic social":  "Marketing",
    "content marketing": "Marketing",      "push notification":"Marketing",
    "whatsapp":          "Marketing",      "sms":             "Marketing",
    "display":           "Marketing",      "video":           "Marketing",
    "infrastructure":    "Infrastructure", "infra":           "Infrastructure",
    "aws":               "Infrastructure", "cloud":           "Infrastructure",
    "hosting":           "Infrastructure", "server":          "Infrastructure",
    "tech/saas":         "Tech",           "tech":            "Tech",
    "software":          "Tech",           "saas":            "Tech",
    "office":            "Office",         "rent":            "Office",
    "utilities":         "Office",         "electricity":     "Office",
    "office supplies":   "Office",
    "legal":             "Legal",          "legal fees":      "Legal",
    "compliance":        "Legal",          "audit":           "Legal",
    "professional fees": "Legal",
    "recruitment":       "Recruitment",    "hiring":          "Recruitment",
    "travel":            "Travel",         "conveyance":      "Travel",
    "events":            "Events",         "event":           "Events",
    "miscellaneous":     "Miscellaneous",  "misc":            "Miscellaneous",
    "other":             "Miscellaneous",  "general":         "Miscellaneous",
}

TYPE_MAP = {
    "asset":              "Asset",     "assets":        "Asset",
    "current asset":      "Asset",     "fixed asset":   "Asset",
    "liability":          "Liability", "liabilities":   "Liability",
    "current liability":  "Liability", "long term":     "Liability",
    "equity":             "Equity",    "shareholders":  "Equity",
    "net worth":          "Equity",    "capital":       "Equity",
    "retained earnings":  "Equity",
}

PAYMENT_STATUS_MAP = {
    "paid":           "Paid",
    "partially paid": "Partially Paid",
    "partial":        "Partially Paid",
    "pending":        "Pending",
    "unpaid":         "Pending",
    "cancelled":      "Cancelled",
    "canceled":       "Cancelled",
}


# ═══════════════════════════════════════════════════════════════
# CORE PARSERS
# ═══════════════════════════════════════════════════════════════

def parse_date(val, date_formats: list = None) -> str:
    """Koi bhi date format → YYYY-MM-DD"""
    if date_formats is None:
        date_formats = [
            "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y",
            "%d-%b-%Y", "%d-%b-%y", "%b-%Y", "%b-%y",
            "%B-%Y", "%B-%y", "%Y/%m/%d",
        ]

    if pd.isna(val) or str(val).strip() in (
            "", "None", "N/A", "nan", "NaT", "nat", "TBD", "tbd"):
        return np.nan

    s = str(val).strip()

    # "Mar 1 25" → 2025-03-01
    two_digit = re.match(r"^([A-Za-z]{3})\s+(\d{1,2})\s+(\d{2})$", s)
    if two_digit:
        mon, day, yr = two_digit.groups()
        yr_full = f"20{yr}" if int(yr) <= 50 else f"19{yr}"
        s = f"{mon} {day.zfill(2)} {yr_full}"

    # "15-Apr-24"
    short_dmy = re.match(r"^(\d{1,2})[-/]([A-Za-z]{3,})[-/](\d{2,4})$", s)
    if short_dmy:
        day, mon, yr = short_dmy.groups()
        if len(yr) == 2:
            yr = f"20{yr}" if int(yr) <= 50 else f"19{yr}"
        s_try = f"{day.zfill(2)}-{mon}-{yr}"
        for fmt in ["%d-%b-%Y", "%d-%B-%Y"]:
            try:
                return datetime.strptime(s_try, fmt).strftime("%Y-%m-%d")
            except:
                continue

    # "Aug-15-2024"
    mon_dd_yyyy = re.match(r"^([A-Za-z]{3,})[-/](\d{1,2})[-/](\d{2,4})$", s)
    if mon_dd_yyyy:
        mon, day, yr = mon_dd_yyyy.groups()
        if len(yr) == 2:
            yr = f"20{yr}" if int(yr) <= 50 else f"19{yr}"
        s_try = f"{day.zfill(2)}-{mon}-{yr}"
        for fmt in ["%d-%b-%Y", "%d-%B-%Y"]:
            try:
                return datetime.strptime(s_try, fmt).strftime("%Y-%m-%d")
            except:
                continue

    # "15.02.2025"
    dot_date = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$", s)
    if dot_date:
        day, mon, yr = dot_date.groups()
        if len(yr) == 2:
            yr = f"20{yr}" if int(yr) <= 50 else f"19{yr}"
        s_try = f"{day.zfill(2)}-{mon.zfill(2)}-{yr}"
        try:
            return datetime.strptime(s_try, "%d-%m-%Y").strftime("%Y-%m-%d")
        except:
            pass

    extra_fmts = [
        "%b %d %Y", "%B %d %Y", "%d-%b-%Y", "%d-%b-%y",
        "%b-%d-%Y", "%b-%d-%y", "%d/%b/%Y",
        "%b %d, %Y", "%B %d, %Y", "%d %b %Y", "%d %B %Y",
        "%m-%d-%Y", "%m/%d/%Y", "%Y/%m/%d",
        "%d.%m.%Y", "%d.%m.%y",
        "%b-%y", "%b-%Y", "%B-%y", "%B-%Y",
    ]

    all_fmts = list(date_formats) + [
        f for f in extra_fmts if f not in date_formats
    ]

    for fmt in all_fmts:
        try:
            parsed = datetime.strptime(s, fmt)
            if parsed.year < 1900 or parsed.year > 2100:
                continue
            return parsed.strftime("%Y-%m-%d")
        except:
            continue

    # "Nov-01" / "Sep-25" / "Feb-24" ambiguous
    # num_int 1-12  → month number  (e.g. "Nov-01" = 1st Nov current year)
    # num_int 13-99 → 2-digit year  (e.g. "Sep-25" = Sep 2025, "Feb-24" = Feb 2024)
    # num_int 100+  → impossible, skip
    mon_num = re.match(r"^([A-Za-z]{3,})[- /](\d{1,2})$", s)
    if mon_num:
        mon_str, num_s = mon_num.groups()
        num_int = int(num_s)
        if 13 <= num_int <= 99:
            # 2-digit year — "Sep 25" = September 2025
            yr_full = f"20{num_int:02d}" if num_int <= 50 else f"19{num_int:02d}"
            try:
                parsed = datetime.strptime(
                    f"01-{mon_str}-{yr_full}", "%d-%b-%Y")
                if 1900 <= parsed.year <= 2100:
                    return parsed.strftime("%Y-%m-%d")
            except:
                pass
        elif 1 <= num_int <= 12:
            # Month number — "Nov-01" = 1st Nov, use current year
            yr = datetime.now().year
            try:
                parsed = datetime.strptime(
                    f"{num_int:02d}-{mon_str}-{yr}", "%d-%b-%Y")
                if 1900 <= parsed.year <= 2100:
                    return parsed.strftime("%Y-%m-%d")
            except:
                pass

    try:
        parsed = pd.to_datetime(s, dayfirst=True)
        if 1900 <= parsed.year <= 2100:
            return parsed.strftime("%Y-%m-%d")
    except:
        pass

    try:
        serial = float(s)
        if 1000 < serial < 100000:
            dt = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(serial))
            return dt.strftime("%Y-%m-%d")
    except:
        pass

    return np.nan


def parse_number(val) -> float:
    """Koi bhi number format → float"""
    if val is None:
        return np.nan
    if isinstance(val, (int, float)):
        try:
            import math
            if math.isnan(val): return np.nan
        except:
            pass
        return float(val)

    s = str(val).strip()
    if s in ("", "nan", "None", "NaT", "NaN", "-", "--",
             "N/A", "n/a", "NA", "nil", "null", "?"):
        return np.nan

    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]

    s = re.sub(r"(?i)Rs\.?\s*",  "", s)  # Rs. Rs
    s = re.sub(r"(?i)₹\.?\s*",  "", s)  # Rs. Rs
    s = re.sub(r"(?i)INR\b",     "", s)  # INR
    s = re.sub(r"(?i)USD\b",     "", s)  # USD
    s = re.sub(r"(?i)GBP\b",     "", s)  # GBP
    s = re.sub(r"(?i)EUR\b",     "", s)  # EUR
    s = re.sub(r"(?i)SGD\b",     "", s)  # SGD
    s = re.sub(r"(?i)AED\b",     "", s)  # AED (UAE)
    s = re.sub(r"[₹\$£€¥₩]",    "", s)  # Symbols
    s = re.sub(r"/-\s*$",        "", s)  # trailing /-
    s = s.strip()

    k_match = re.match(r"^(-?\d+\.?\d*)[kK]$", s.strip())
    l_match = re.match(r"^(-?\d+\.?\d*)[lL]$", s.strip())
    if k_match:
        return float(k_match.group(1)) * 1000
    if l_match:
        return float(l_match.group(1)) * 100000

    s = s.replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        match = re.search(r"-?\d+\.?\d*", s)
        if match:
            try:
                return float(match.group())
            except:
                pass
    return np.nan


def clean_text(val) -> str:
    """Strip + Title Case. Blank → np.nan"""
    if pd.isna(val) or str(val).strip() in (
            "", "None", "N/A", "nan", "?", "nil"):
        return np.nan
    return str(val).strip().title()


# ═══════════════════════════════════════════════════════════════
# FILE LOADER
# ═══════════════════════════════════════════════════════════════

def _detect_header_row(df_raw: pd.DataFrame) -> int:
    best_row, best_score = 0, -1
    for i in range(min(15, len(df_raw))):
        row = df_raw.iloc[i].dropna()
        if len(row) < 2:
            continue
        total   = len(row)
        strings = sum(1 for v in row
                      if isinstance(v, str) and
                      not re.match(r"^[\d\.,\-\+]+$", str(v)))
        unique  = len(set(str(v).strip().lower() for v in row))
        score   = (strings / total) * 0.5 + (unique / total) * 0.3
        if score > best_score:
            best_score = score
            best_row   = i
    return best_row


def load_and_rename(filepath: str, col_mapping: dict) -> pd.DataFrame:
    """File load karo aur columns rename karo."""
    path = Path(filepath)
    if not path.exists():
        err(f"File nahi mili: {filepath}")
        return pd.DataFrame()

    try:
        if path.suffix.lower() == ".csv":
            df = pd.read_csv(filepath, dtype=str,
                             encoding="utf-8", on_bad_lines="skip")
        else:
            xl       = pd.ExcelFile(filepath)
            sheets   = xl.sheet_names
            junk     = ["summary", "note", "cover", "readme",
                        "template", "blank", "info", "help"]
            best_sheet, best_count = sheets[0], 0
            for sheet in sheets:
                if any(j in sheet.lower() for j in junk):
                    continue
                try:
                    df_tmp = pd.read_excel(xl, sheet_name=sheet,
                                           header=None, nrows=50)
                    count  = df_tmp.notna().sum().sum()
                    if count > best_count:
                        best_count = count
                        best_sheet = sheet
                except:
                    continue

            df_raw  = pd.read_excel(filepath, sheet_name=best_sheet,
                                    header=None, dtype=str, nrows=20)
            hdr_row = _detect_header_row(df_raw)
            df      = pd.read_excel(filepath, sheet_name=best_sheet,
                                    header=hdr_row, dtype=str)

        df = df.dropna(how="all").dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        df = df[[c for c in df.columns
                 if not c.startswith("Unnamed:")]]
        df = df.reset_index(drop=True)
        ok(f"Loaded: {path.name} — {len(df)} rows, {len(df.columns)} cols")

    except Exception as e:
        err(f"Load failed {path.name}: {e}")
        return pd.DataFrame()

    # Columns rename
    rename_map = {
        actual: standard
        for standard, actual in col_mapping.items()
        if actual in df.columns
    }
    df = df.rename(columns=rename_map)

    # Serial number columns drop
    sno_patterns = ["s.no", "s_no", "sno", "sr", "sr.", "sr.no",
                    "serial", "serial no", "serial_no", "#", "no.",
                    "index", "idx", "row_no", "row no"]
    drop_sno = [
        c for c in df.columns
        if c.strip().lower() in sno_patterns or
        bool(re.match(r"^(s\.?no\.?|sr\.?|serial\.?)$",
                      c.strip().lower()))
    ]
    if drop_sno:
        df = df.drop(columns=drop_sno)
        info(f"Serial number columns dropped: {drop_sno}")

    if rename_map:
        ok(f"Columns renamed: {len(rename_map)} mapped")
    extra_cols = [c for c in df.columns
                  if c not in rename_map.values()]
    if extra_cols:
        info(f"Extra columns (unmapped): {extra_cols}")

    return df


# ═══════════════════════════════════════════════════════════════
# TYPE-SPECIFIC CLEANERS
# ═══════════════════════════════════════════════════════════════

def clean_customers(df: pd.DataFrame, date_formats: list) -> tuple:
    issues = []
    ft     = "customers"

    if "customer_id" in df.columns:
        before = len(df)
        df = df[df["customer_id"].notna()]
        df = df[~df["customer_id"].astype(str).str.strip().isin(
            ["", "None", "nan", "N/A"])]
        removed = before - len(df)
        if removed > 0:
            issues.append(f"{removed} rows with blank customer_id removed")
        ok("customer_id — validated")

    if "customer_name" in df.columns:
        df["customer_name"] = df["customer_name"].apply(clean_text)
        ok("customer_name — cleaned")

    if "email" in df.columns:
        df["email"] = df["email"].str.strip().str.lower()
        df["email"] = df["email"].replace(
            ["", "none", "n/a", "nan", "null"], np.nan)
        invalid = df["email"].dropna()
        invalid = invalid[~invalid.str.contains(
            r"^[^@]+@[^@]+\.[^@]+$", na=False)]
        if len(invalid) > 0:
            warn(f"[{ft}] {len(invalid)} invalid email formats")
            issues.append(f"{len(invalid)} invalid emails")
        ok("email — cleaned")

    if "plan" in df.columns:
        unknown_plans = [
            v for v in df["plan"].dropna().unique()
            if str(v).strip().lower() not in PLAN_MAP
        ]
        if unknown_plans:
            warn(f"[{ft}] Unknown plans: {unknown_plans}")
            issues.append(f"Unknown plans: {unknown_plans}")
        df["plan"] = (df["plan"].astype(str).str.strip().str.lower()
                      .map(PLAN_MAP).fillna("Unknown"))
        ok("plan — standardized")

    if "status" in df.columns:
        df["status"] = (df["status"].astype(str).str.strip().str.lower()
                        .map(STATUS_MAP).fillna("Unknown"))
        ok("status — standardized")

    # signup_date + churn_date explicitly parse karo
    for dc in ["signup_date", "churn_date"]:
        if dc in df.columns:
            df[dc] = df[dc].apply(lambda v: parse_date(v, date_formats))
            if dc == "signup_date":
                nulls = df[dc].isna().sum()
                if nulls > 0:
                    warn(f"[{ft}] {nulls} signup_date parse nahi hue")
                    issues.append(f"{nulls} unparseable signup dates")
            ok(f"{dc} — parsed (YYYY-MM-DD)")

    # churn_date < signup_date fix
    if "signup_date" in df.columns and "churn_date" in df.columns:
        mask = (
            df["churn_date"].notna() &
            df["signup_date"].notna() &
            (df["churn_date"] < df["signup_date"])
        )
        if mask.sum() > 0:
            warn(f"[{ft}] {mask.sum()} rows: churn_date < signup_date — fix kiya")
            df.loc[mask, "churn_date"] = np.nan
            issues.append(f"{mask.sum()} invalid churn dates fixed")

    if "mrr" in df.columns:
        df["mrr"] = df["mrr"].apply(parse_number)
        neg = (df["mrr"].fillna(0) < 0).sum()
        if neg > 0:
            df.loc[df["mrr"] < 0, "mrr"] = np.nan
        df["mrr"] = df["mrr"].fillna(df["mrr"].median())
        ok("mrr — cleaned")

    if "country" in df.columns:
        df["country"] = (df["country"].astype(str).str.strip().str.lower()
                         .map(COUNTRY_MAP).fillna("Unknown"))
        ok("country — standardized")

    if "nps_score" in df.columns:
        df["nps_score"] = df["nps_score"].apply(parse_number)
        ok("nps_score — cleaned")

    # Sort by signup_date
    if "signup_date" in df.columns:
        df = df.sort_values(
            "signup_date", na_position="last").reset_index(drop=True)
        ok("signup_date ke hisaab se sorted")

    # s_no rebuild
    df.insert(0, "s_no", range(1, len(df) + 1))
    return df, issues


def clean_revenue(df: pd.DataFrame, date_formats: list) -> tuple:
    issues = []
    ft     = "revenue"

    # month parse
    date_col = next((c for c in df.columns
                     if c in ["month", "date", "period"]), None)
    if date_col:
        df[date_col] = df[date_col].apply(
            lambda v: parse_date(v, date_formats))
        nulls = df[date_col].isna().sum()
        if nulls > 0:
            warn(f"[{ft}] {nulls} date values parse nahi hue — drop kiye")
            # df = df.dropna(subset=[date_col])
            issues.append(f"{nulls} unparseable dates dropped")
        df = df.sort_values(date_col).reset_index(drop=True)
        if date_col != "month":
            df = df.rename(columns={date_col: "month"})
        ok("month — parsed + sorted (YYYY-MM-DD)")
    else:
        warn(f"[{ft}] Date column nahi mila")
        issues.append("Date column missing")

    # status
    status_col = next((c for c in df.columns
                       if c in ["status", "payment_status"]), None)
    if status_col:
        df[status_col] = (
            df[status_col].astype(str).str.strip().str.lower()
            .map(PAYMENT_STATUS_MAP)
            .fillna(df[status_col].astype(str).str.strip())
        )
        df["is_paid"]    = df[status_col] == "Paid"
        df["is_partial"] = df[status_col] == "Partially Paid"
        df["is_pending"] = df[status_col] == "Pending"

        before    = len(df)
        drop_mask = (
            (df[status_col] == "Cancelled") |
            df[status_col].astype(str).str.strip().isin(["", "nan", "None"])
        )
        df = df[~drop_mask].copy()
        removed = before - len(df)
        if removed > 0:
            warn(f"[{ft}] {removed} cancelled/blank rows removed")
            issues.append(f"{removed} cancelled/blank rows excluded")
        ok("status — standardized")
    else:
        df["is_paid"]    = True
        df["is_partial"] = False
        df["is_pending"] = False

    # amount parse
    for amt_col in ["amount", "revenue", "mrr", "total_revenue"]:
        if amt_col in df.columns:
            df[amt_col] = df[amt_col].apply(parse_number)
            ok(f"{amt_col} — parsed")
    
    if "discount" in df.columns:
        df["discount"] = df["discount"].apply(parse_number)
        ok("discount — parsed")

        # Revenue column dhundo
        rev_col = next((c for c in ["revenue", "amount",
                                     "total_revenue", "mrr"]
                        if c in df.columns), None)

        if rev_col:
            def calc_net_rev(row):
                rev  = row[rev_col]
                disc = row["discount"]
                if pd.isna(rev) or pd.isna(disc) or disc == 0:
                    return rev
                if disc <= 100:
                    # Percentage treat karo
                    return rev - (rev * disc / 100)
                else:
                    # Amount treat karo
                    return rev - disc

            df["net_revenue"] = df.apply(calc_net_rev, axis=1)
            ok("net_revenue — calculated (% aur amount dono handle)")
            

    # Revenue split
    amt = next((c for c in ["amount", "revenue", "mrr", "total_revenue"]
                if c in df.columns), None)
    if amt:
        df["paid_revenue"]     = df[amt].where(df["is_paid"],    other=0)
        df["partial_revenue"]  = df[amt].where(df["is_partial"], other=0)
        df["not_paid_revenue"] = df[amt].where(df["is_pending"], other=0)
        ok(f"Revenue split — Paid: {df['paid_revenue'].sum():,.0f} | "
           f"Partial: {df['partial_revenue'].sum():,.0f} | "
           f"Pending: {df['not_paid_revenue'].sum():,.0f}")

    # new_mrr, churned_mrr
    for mrr_col in ["new_mrr", "churned_mrr", "expansion_mrr"]:
        if mrr_col in df.columns:
            df[mrr_col] = df[mrr_col].apply(parse_number)

    # Sort + s_no rebuild
    if "month" in df.columns:
        df = df.sort_values("month", na_position="last").reset_index(drop=True)
    df.insert(0, "s_no", range(1, len(df) + 1))

    # Boolean flags drop
    drop_cols = ["is_paid", "is_partial", "is_pending", "is_cancelled"]
    df = df.drop(columns=[c for c in drop_cols if c in df.columns])

    return df, issues


def clean_expenses(df: pd.DataFrame, date_formats: list,
                   file_key: str = "expenses") -> tuple:
    issues = []
    ft     = file_key

    # month — sirf agar column hai
    date_col = next((c for c in df.columns
                     if c in ["month", "date", "period"]), None)
    if date_col:
        df[date_col] = df[date_col].apply(
            lambda v: parse_date(v, date_formats))
        if "month" in df.columns:
            df = df.dropna(subset=["month"])
        if date_col != "month":
            df = df.rename(columns={date_col: "month"})
        ok(f"month — parsed (YYYY-MM-DD)")
    else:
        warn(f"[{ft}] Month column nahi mila")
        issues.append("Month column missing")

    if "category" in df.columns:
        unknown = [
            v for v in df["category"].dropna().unique()
            if str(v).strip().lower() not in CATEGORY_MAP
        ]
        if unknown:
            warn(f"[{ft}] Unknown categories: {unknown}")
            issues.append(f"Unknown categories: {unknown}")
        df["category"] = (
            df["category"].astype(str).str.strip().str.lower()
            .map(CATEGORY_MAP).fillna("Miscellaneous")
        )
        ok("category — standardized")

    if "amount" in df.columns:
        before_vals = df["amount"].copy()
        df["amount"] = df["amount"].apply(parse_number)
        suspicious = (
            before_vals.astype(str).str.strip().ne("") &
            ~before_vals.astype(str).str.strip().isin(
                ["nan", "None", "N/A", ""]) &
            df["amount"].isna()
        ).sum()
        if suspicious > 0:
            warn(f"[{ft}] {suspicious} amount values parse nahi hue")
            issues.append(f"{suspicious} amounts could not be parsed")
        neg = (df["amount"].fillna(0) < 0).sum()
        if neg > 0:
            df.loc[df["amount"] < 0, "amount"] = np.nan
            issues.append(f"{neg} negative amounts removed")
        df["amount"] = df["amount"].fillna(df["amount"].median())
        ok("amount — cleaned")

    if "salary" in df.columns:
        df["salary"] = df["salary"].apply(parse_number)
        ok("salary — parsed")

    if "emp_id" in df.columns:
        df["emp_id"] = df["emp_id"].apply(clean_text)
    if "employee_count" in df.columns:
        df["employee_count"] = df["employee_count"].apply(parse_number)
        ok("employee_count — parsed")

    for col in ["vendor", "description"]:
        if col in df.columns:
            df[col] = df[col].apply(clean_text)

    if "month" in df.columns:
        df = df.sort_values("month", na_position="last").reset_index(drop=True)
        ok(f"month ke hisaab se sorted")
    return df, issues


def clean_cash_flow(df: pd.DataFrame, date_formats: list) -> tuple:
    issues = []

    if "month" in df.columns:
        df["month"] = df["month"].apply(
            lambda v: parse_date(v, date_formats))
        df = df.dropna(subset=["month"])
        df = df.sort_values("month").reset_index(drop=True)
        ok("month — parsed, sorted")

    for col in ["cash_inflow_operations", "cash_outflow_operations",
                "cash_inflow_investing", "cash_outflow_investing",
                "net_cash_flow"]:
        if col in df.columns:
            df[col] = df[col].apply(parse_number).fillna(0)

    if "closing_cash_balance" in df.columns:
        df["closing_cash_balance"] = (
            df["closing_cash_balance"].apply(parse_number).ffill()
        )
        ok("closing_cash_balance — parsed + forward filled")

    return df, issues


def clean_balance_sheet(df: pd.DataFrame, date_formats: list) -> tuple:
    issues = []
    ft     = "balance_sheet"

    if "quarter" in df.columns:
        df["quarter"] = df["quarter"].apply(
            lambda v: parse_date(v, date_formats))
        ok("quarter — parsed")

    if "type" in df.columns:
        df["type"] = (df["type"].astype(str).str.strip().str.lower()
                      .map(TYPE_MAP).fillna("Unknown"))
        ok("type — standardized")

    if "category" in df.columns:
        df["category"] = df["category"].apply(clean_text)

    if "amount" in df.columns:
        df["amount"] = df["amount"].apply(parse_number).fillna(0)
        ok("amount — cleaned")

        if "type" in df.columns:
            assets = df[df["type"] == "Asset"]["amount"].sum()
            liab   = df[df["type"] == "Liability"]["amount"].sum()
            equity = df[df["type"] == "Equity"]["amount"].sum()
            diff   = abs(assets - (liab + equity))
            if diff > 1:
                warn(f"[{ft}] Balance sheet mismatch: diff = {diff:,.2f}")
                issues.append(f"Balance sheet mismatch: {diff:,.2f}")
            else:
                ok(f"Balance sheet BALANCED ✓")

    return df, issues


def clean_generic(df: pd.DataFrame, date_formats: list,
                  file_key: str) -> tuple:
    issues = []
    for col in df.columns:
        sample = df[col].dropna().head(10).tolist()
        if not sample:
            continue
        date_hits = sum(
            1 for v in sample
            if not pd.isna(parse_date(v, date_formats))
        )
        if date_hits >= len(sample) * 0.6:
            df[col] = df[col].apply(lambda v: parse_date(v, date_formats))
            ok(f"[{file_key}] '{col}' — date detected, parsed")
            continue
        num_hits = sum(
            1 for v in sample
            if not pd.isna(parse_number(v))
        )
        if num_hits >= len(sample) * 0.7:
            df[col] = df[col].apply(parse_number)
            ok(f"[{file_key}] '{col}' — numeric detected, parsed")
            continue
        df[col] = df[col].apply(clean_text)
    return df, issues


# ═══════════════════════════════════════════════════════════════
# MAIN CLEAN FUNCTION
# ═══════════════════════════════════════════════════════════════

# Date keywords — ek jagah define, poore system mein use
DATE_KEYWORDS = [
    "date", "month", "period", "quarter",
    "signup", "churn", "entry", "joining",
    "created", "updated", "invoice", "billing",
    "transaction", "posting", "renewal", "expiry",
    "activity", "activation", "onboarding", "trial"
]


def clean_one_file(file_key:     str,
                   filepath:     str,
                   col_mapping:  dict,
                   base_type:    str,
                   date_formats: list) -> dict:
    """Ek file load karo, rename karo, clean karo."""
    header(f"CLEANING — {file_key.upper()}")
    info(f"File      : {Path(filepath).name}")
    info(f"Base type : {base_type}")

    df = load_and_rename(filepath, col_mapping)

    if df.empty:
        err(f"[{file_key}] Empty DataFrame — skipping")
        return {"df": pd.DataFrame(), "issues": ["No data"],
                "accuracy": 0, "rows_in": 0, "rows_out": 0}

    rows_in = len(df)
    info(f"Rows in   : {rows_in}")
    info(f"Columns   : {list(df.columns)}")

    before = len(df)
    df     = df.drop_duplicates()
    if before - len(df) > 0:
        warn(f"[{file_key}] {before - len(df)} duplicate rows removed")

    df = df.dropna(how="all")

    # Type-specific cleaning
    if base_type == "customers":
        df, issues = clean_customers(df, date_formats)
    elif base_type == "revenue":
        df, issues = clean_revenue(df, date_formats)
    elif base_type == "expenses":
        df, issues = clean_expenses(df, date_formats, file_key)
    elif base_type == "cash_flow":
        df, issues = clean_cash_flow(df, date_formats)
    elif base_type == "balance_sheet":
        df, issues = clean_balance_sheet(df, date_formats)
    else:
        warn(f"[{file_key}] Unknown base_type '{base_type}' — generic cleaning")
        df, issues = clean_generic(df, date_formats, file_key)

    # ── Unified date parsing — EK JAGAH, SABHI FILES KE LIYE ──
    _already_done = {"month", "churn_date", "quarter"}
    for col in df.columns:
        if col in _already_done:
            continue
        col_lower = col.strip().lower()
        if any(w in col_lower for w in DATE_KEYWORDS):
            sample_chk = df[col].dropna().head(5).tolist()
            if sample_chk:
                df[col] = df[col].apply(
                    lambda v: parse_date(v, date_formats))
                ok(f"{col} — date parsed (YYYY-MM-DD)")

    # ── Auto numeric parsing — EK JAGAH, SABHI FILES KE LIYE ──
    # Text/date/id columns skip karo — baaki sab parse karo
    _skip_num = {
        "month", "date", "s_no", "status", "customer_id",
        "customer_name", "email", "phone", "city", "state",
        "country", "channel", "sub-channel", "source",
        "remarks", "description", "vendor", "category",
        "plan", "owner", "emp_id", "verified", "achieved?",
        "remarks", "tags", "notes", "stage", "gender",
        "department", "designation", "bank_name", "ifsc_code",
        "pan_number", "aadhar_number", "utm_source",
        "utm_medium", "utm_campaign", "platform",
        "campaign_name", "creative_type", "landing_page"
    }
    # Jo columns already type-specific cleaner ne parse kar diye
    _already_num = {"amount", "revenue", "mrr", "salary",
                    "employee_count", "nps_score"}

    for col in df.columns:
        col_lower = col.strip().lower()

        # Skip karo — text/date/id/already done
        if col_lower in _skip_num:
            continue
        if col_lower in _already_num:
            continue
        # Date column skip
        if any(w in col_lower for w in DATE_KEYWORDS):
            continue

        sample = df[col].dropna().head(10).tolist()
        if not sample:
            continue

        # Sample check — numeric hai?
        num_count = 0
        for v in sample:
            s = (str(v).replace(",", "").replace("₹", "")
                 .replace("$", "").replace("%", "")
                 .replace("L", "").replace("K", "")
                 .replace("l", "").replace("k", "").strip())
            try:
                float(s)
                num_count += 1
            except:
                pass

        if num_count >= len(sample) * 0.5:
            df[col] = df[col].apply(parse_number)
            ok(f"{col} — auto numeric parsed")

    # ── Text columns title case ────────────────────────────────
    for col in df.columns:
        sample = df[col].dropna().head(5).tolist()
        if not sample:
            continue
        is_num = all(
            isinstance(v, (int, float)) or
            str(v).replace(".", "").replace("-", "").isdigit()
            for v in sample
        )
        is_date = any(str(v).count("-") == 2 for v in sample)
        if not is_num and not is_date:
            df[col] = df[col].apply(
                lambda v: str(v).strip().title()
                if pd.notna(v) and str(v).strip() not in
                ("", "nan", "None") else v
            )

    df       = df.reset_index(drop=True)
    rows_out = len(df)
    accuracy = max(0.0, round(min(1.0 - (len(issues) * 0.05), 1.0), 2))
    ok(f"[{file_key}] DONE — {rows_out} rows clean (accuracy: {accuracy:.0%})")

    return {
        "df":       df,
        "issues":   issues,
        "accuracy": accuracy,
        "rows_in":  rows_in,
        "rows_out": rows_out,
    }

# ═══════════════════════════════════════════════════════════════
# DATA QUALITY REPORT
# ═══════════════════════════════════════════════════════════════

def generate_quality_report(all_results: dict, company_name: str) -> dict:
    report = {
        "generated_at":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "company":          company_name,
        "files":            {},
        "overall_accuracy": "0%",
        "total_issues":     0,
    }
    total_acc = []
    for file_key, result in all_results.items():
        if result is None:
            report["files"][file_key] = {
                "status": "error", "accuracy": 0,
                "rows": 0, "issues": ["File not processed"]
            }
            continue
        acc    = result.get("accuracy", 0)
        issues = result.get("issues", [])
        rows   = result.get("rows_out", 0)
        total_acc.append(acc)
        report["total_issues"] += len(issues)
        report["files"][file_key] = {
            "status":   "clean" if not issues else "issues_found",
            "accuracy": f"{acc:.0%}",
            "rows":     rows,
            "issues":   issues,
        }
    if total_acc:
        report["overall_accuracy"] = (
            f"{sum(total_acc) / len(total_acc):.0%}")
    return report


def print_quality_report(report: dict, client_name: str):
    print(f"\n{'='*55}")
    print(f"  DATA QUALITY REPORT — {report['company']}")
    print(f"  {report['generated_at']}")
    print(f"{'='*55}")
    print(f"  Overall Accuracy : {report['overall_accuracy']}")
    print(f"  Total Issues     : {report['total_issues']}")
    print(f"{'─'*55}")
    for fk, info_d in report["files"].items():
        icon = "✅" if info_d["status"] == "clean" else "⚠️ "
        print(f"  {icon}  {fk:<30} "
              f"{str(info_d['rows']):>5} rows  "
              f"accuracy: {info_d['accuracy']}")
        for issue in info_d["issues"]:
            print(f"       → {issue}")
    print(f"{'='*55}")
    print(f"  📄 Report: clients/{client_name}/output/data_quality_report.json")
    print(f"{'='*55}\n")


# ═══════════════════════════════════════════════════════════════
# EXCEL SAVE
# ═══════════════════════════════════════════════════════════════

def _save_clean_excel(df: pd.DataFrame, out_path: Path, file_key: str):
    """Clean DataFrame ko Excel mein save karo — proper formatting."""
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = file_key[:31]

    header_fill  = PatternFill("solid", fgColor="1F3864")
    header_font  = Font(bold=True, color="FFFFFF", size=11)
    header_align = Alignment(horizontal="center", vertical="center")
    num_fill     = PatternFill("solid", fgColor="F8F9FA")
    date_fill    = PatternFill("solid", fgColor="F0F4FF")
    normal_fill  = PatternFill("solid", fgColor="FFFFFF")
    thin         = Side(style="thin", color="D0D0D0")
    border       = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_cols  = set()
    date_cols = set()

    for col in df.columns:
        col_lower = str(col).lower()
        # Date column detect
        if any(w in col_lower for w in DATE_KEYWORDS):
            sample_d = df[col].dropna().head(10).tolist()
            date_count = sum(
                1 for v in sample_d
                if re.match(r"^\d{4}-\d{2}-\d{2}", str(v).strip())
            )
            if date_count >= len(sample_d) * 0.3 or not sample_d:
                date_cols.add(col)
                continue
        # Number column detect
        sample = df[col].dropna().head(20)
        if len(sample) == 0:
            continue
        num_count = 0
        for v in sample:
            try:
                float(str(v).replace(",","").replace("₹","")
                      .replace("$","").replace("%","").strip())
                num_count += 1
            except:
                pass
        if num_count >= len(sample) * 0.7:
            num_cols.add(col)

    # Headers
    for c_idx, col in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=c_idx, value=str(col))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border
    ws.row_dimensions[1].height = 20

    # Data
    for r_idx, row in enumerate(df.itertuples(index=False), 2):
        for c_idx, (col, val) in enumerate(zip(df.columns, row), 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            is_blank = (val is None or
                        (isinstance(val, float) and pd.isna(val)) or
                        str(val).strip() in ("", "nan", "None", "NaT"))
            if is_blank:
                cell.value = ""
            elif col in num_cols:
                try:
                    fval = float(str(val).replace(",","")
                                 .replace("₹","").replace("$","")
                                 .replace("%","").strip())
                    cell.value     = fval
                    cell.data_type = "n"
                except:
                    cell.value = str(val)
            elif col in date_cols:
                sval = str(val).strip()
                cell.value = sval if sval not in ("nan","None","") else ""
            else:
                cell.value = str(val).strip() if not is_blank else ""

            if col in num_cols:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.fill = num_fill if r_idx % 2 == 0 else normal_fill
            elif col in date_cols:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = date_fill if r_idx % 2 == 0 else normal_fill
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center",
                                           wrap_text=False)
                cell.fill = normal_fill
            cell.border = border

    # Column widths
    for c_idx, col in enumerate(df.columns, 1):
        col_letter = get_column_letter(c_idx)
        vals = [len(str(v)) for v in df[col].dropna().head(50)
                if v is not None]
        max_len = max([len(str(col))] + vals) if vals else len(str(col))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 8), 30)

    ws.freeze_panes = "A2"
    wb.save(out_path)


# ═══════════════════════════════════════════════════════════════
# RUN CLEANER
# ═══════════════════════════════════════════════════════════════

def run_cleaner(client_name: str) -> dict:
    """Client ke saare files clean karo."""
    client_dir  = CLIENTS_DIR / client_name
    config_path = client_dir / "config.json"
    clean_dir   = client_dir / "output" / "clean"
    clean_dir.mkdir(parents=True, exist_ok=True)

    if not config_path.exists():
        err(f"config.json nahi mila: {config_path}")
        return {}

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    files        = config.get("files", {})
    col_mapping  = config.get("column_mapping", {})
    base_types   = config.get("base_types", {})
    date_formats = config.get("date_formats", [
        "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y",
        "%d-%b-%Y", "%d-%b-%y", "%b-%Y", "%b-%y",
        "%B-%Y", "%B-%y", "%Y/%m/%d",
    ])
    company_name = config.get("company_name", client_name)

    print(f"\n{'='*55}")
    print(f"  SAAS INTAKE — DATA CLEANER")
    print(f"  Company : {company_name}")
    print(f"  Client  : {client_name}")
    print(f"  Files   : {len(files)}")
    print(f"{'='*55}")

    all_results = {}
    saved_dfs   = {}

    for file_key, filepath in files.items():
        fk_lower = file_key.lower()

        if file_key in base_types:
            base_type = base_types[file_key]
        elif any(w in fk_lower for w in
                 ["expense", "opex", "payroll", "hr", "marketing",
                  "salary", "cost", "overhead", "campaign"]):
            base_type = "expenses"
        elif any(w in fk_lower for w in
                 ["revenue", "sales", "invoice", "billing", "income"]):
            base_type = "revenue"
        elif any(w in fk_lower for w in
                 ["customer", "client", "crm", "subscriber"]):
            base_type = "customers"
        elif any(w in fk_lower for w in
                 ["cash", "bank", "flow", "ledger"]):
            base_type = "cash_flow"
        elif any(w in fk_lower for w in
                 ["balance", "bs", "sheet"]):
            base_type = "balance_sheet"
        else:
            base_type = file_key
            warn(f"[{file_key}] Base type detect nahi hua — generic cleaning")

        mapping = col_mapping.get(file_key, {})

        try:
            result = clean_one_file(
                file_key     = file_key,
                filepath     = filepath,
                col_mapping  = mapping,
                base_type    = base_type,
                date_formats = date_formats,
            )
            all_results[file_key] = result
        except Exception as e:
            err(f"[{file_key}] Cleaning failed: {e}")
            import traceback
            err(traceback.format_exc())
            all_results[file_key] = None
            continue

        df_clean = result.get("df")
        if df_clean is not None and not df_clean.empty:
            out_path = clean_dir / f"clean_{file_key}.xlsx"
            _save_clean_excel(df_clean, out_path, file_key)
            ok(f"Saved → output/clean/clean_{file_key}.xlsx "
               f"({len(df_clean)} rows)")
            saved_dfs[file_key] = df_clean
        else:
            warn(f"[{file_key}] Empty result — skip save")

    report = generate_quality_report(all_results, company_name)
    print_quality_report(report, client_name)

    report_path = client_dir / "output" / "data_quality_report.json"
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2, ensure_ascii=False)

    header("CLEANING COMPLETE")
    print(f"  ➡️  Ab convert.py chalao:\n"
          f"  python engine/convert.py --client {client_name}\n")

    return saved_dfs


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Data Cleaner")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    args = parser.parse_args()
    run_cleaner(args.client)