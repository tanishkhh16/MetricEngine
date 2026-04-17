"""
engine/convert.py  —  saas_intake/engine/ folder mein jaayegi

Dynamic, config driven:
  - Config.json se column mappings lo
  - Base_type se decide karo kaunsi master file mein jaayega
  - Jo columns available hain unse jo ban sake banao
  - Hardcode kuch nahi

Rule:
  Nai file/column aaye → sirf config.json update karo
  Code same rahega

Usage:
  python engine/convert.py --client technova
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

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}ℹ️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


def to_month(val):
    if pd.isna(val) or str(val).strip() in ("", "nan", "None", "NaT"):
        return None
    s = str(val).strip()
    if len(s) == 7 and s[4] == "-":
        return s
    if len(s) >= 10 and s[4] == "-":
        return s[:7]
    try:
        return pd.to_datetime(s).strftime("%Y-%m")
    except:
        return None


def to_numeric_series(df, col):
    return pd.to_numeric(df[col], errors="coerce").fillna(0)


def load_clean_file(clean_dir, file_key):
    for ext in [".xlsx", ".csv"]:
        path = clean_dir / f"clean_{file_key}{ext}"
        if path.exists():
            try:
                df = (pd.read_excel(path, dtype=str)
                      if ext == ".xlsx"
                      else pd.read_csv(path, dtype=str))
                df.columns = [str(c).strip() for c in df.columns]
                ok(f"Loaded: clean_{file_key}{ext} — {len(df)} rows")
                return df
            except Exception as e:
                err(f"Load failed {path.name}: {e}")
    warn(f"clean_{file_key} nahi mili — skip")
    return pd.DataFrame()


def get_col(df, mapping, standard):
    """Config mapping se standard → actual column naam"""
    actual = mapping.get(standard)
    if actual and actual in df.columns:
        return actual
    if standard in df.columns:
        return standard
    return None


def find_col(df, candidates):
    """candidates mein se pehla jo df mein mile"""
    for c in candidates:
        if c in df.columns:
            return c
    return None


def save_master(df, master_dir, name):
    if df is None or (isinstance(df, pd.DataFrame) and df.empty):
        warn(f"master_{name} — empty, skip")
        return False
    path = master_dir / f"master_{name}.csv"
    df.to_csv(path, index=False)
    ok(f"Saved → master_{name}.csv ({len(df)} rows)")
    return True


def extract_file_data(df, mapping, base_type):
    """
    Config mapping se file ka data nikalo — fully dynamic.
    
    Amount priority: amount > net_revenue > salary > budget_spent > revenue > mrr
    Month: config mapping se, phir common names se
    Category: config mapping se, phir file_key se guess
    """
    result = {}

    # Month
    month_col = get_col(df, mapping, "month")
    if not month_col:
        month_col = find_col(df, [
            "month", "date", "period",
            "start_date", "entry_date", "invoice_date"
        ])
    result["month_col"] = month_col
    result["month_series"] = (
        df[month_col].apply(to_month)
        if month_col
        else pd.Series([None] * len(df))
    )

    # Amount — priority order
    amount_priority = [
        "amount", "net_revenue", "net_amount",
        "salary", "budget_spent", "spend",
        "revenue", "total_revenue", "mrr"
    ]
    amount_col = None
    for std in amount_priority:
        col = get_col(df, mapping, std)
        if col:
            amount_col = col
            break
    result["amount_col"] = amount_col
    result["amount_series"] = (
        to_numeric_series(df, amount_col)
        if amount_col
        else pd.Series([0.0] * len(df))
    )

    # Category
    cat_col = get_col(df, mapping, "category")
    if not cat_col:
        cat_col = find_col(df, ["category", "type", "expense_type"])
    result["category_col"] = cat_col

    # Revenue specific
    if base_type == "revenue":
        for std in ["paid_revenue", "partial_revenue",
                    "not_paid_revenue", "mrr",
                    "new_mrr", "churned_mrr"]:
            col = get_col(df, mapping, std)
            if col:
                result[f"{std}_col"]    = col
                result[f"{std}_series"] = to_numeric_series(df, col)

    # Customer specific
    if base_type == "customers":
        for std in ["customer_id", "signup_date",
                    "churn_date", "mrr", "plan", "status"]:
            col = get_col(df, mapping, std)
            if col:
                result[f"{std}_col"] = col

    return result


def build_master_revenue(clean_dir, files, col_map, base_types):
    header("BUILDING master_revenue")
    all_rows = []

    for file_key in files:
        bt = base_types.get(file_key, "")
        fk = file_key.lower()
        if bt != "revenue" and not any(
                w in fk for w in
                ["revenue", "sales", "invoice", "billing", "income"]):
            continue

        df = load_clean_file(clean_dir, file_key)
        if df.empty:
            continue

        mapping = col_map.get(file_key, {})
        data    = extract_file_data(df, mapping, "revenue")

        info(f"  month_col:  {data['month_col']}")
        info(f"  amount_col: {data['amount_col']}")

        df["_month"]  = data["month_series"]
        df["_amount"] = data["amount_series"]

        for std in ["paid_revenue", "partial_revenue", "not_paid_revenue"]:
            if f"{std}_series" in data:
                df[f"_{std}"] = data[f"{std}_series"]

        all_rows.append(df)

    if not all_rows:
        warn("Koi revenue data nahi mila")
        return pd.DataFrame()

    combined = pd.concat(all_rows, ignore_index=True)
    combined = combined[combined["_month"].notna()]

    agg_dict = {}
    if "_amount" in combined.columns:
        agg_dict["_amount"] = "sum"
    for std in ["_paid_revenue", "_partial_revenue", "_not_paid_revenue"]:
        if std in combined.columns:
            agg_dict[std] = "sum"

    if not agg_dict:
        warn("Koi numeric column nahi mila")
        return pd.DataFrame()

    monthly = (combined.groupby("_month")
                       .agg(agg_dict)
                       .reset_index()
                       .rename(columns={
                           "_month":           "month",
                           "_amount":          "total_revenue",
                           "_paid_revenue":    "paid_revenue",
                           "_partial_revenue": "partial_revenue",
                           "_not_paid_revenue":"pending_revenue",
                       }))

    if "paid_revenue" in monthly.columns:
        rev_cols = [c for c in ["paid_revenue", "partial_revenue"]
                    if c in monthly.columns]
        monthly["total_revenue"] = monthly[rev_cols].sum(axis=1)

    if "total_revenue" in monthly.columns:
        monthly["mom_growth_pct"] = (
            monthly["total_revenue"].pct_change() * 100
        ).round(2)

    monthly = monthly.sort_values("month").reset_index(drop=True)
    ok(f"master_revenue — {len(monthly)} months")

    print(f"\n  {'Month':<10} {'Total Revenue':>16} {'MoM%':>8}")
    print(f"  {'─'*38}")
    for _, row in monthly.head(6).iterrows():
        rev = row.get("total_revenue", 0)
        mom = row.get("mom_growth_pct", 0)
        mom_str = f"{mom:>7.1f}%" if not pd.isna(mom) else "      —"
        print(f"  {str(row['month']):<10} ₹{rev:>14,.0f} {mom_str}")

    return monthly


def build_master_customers(clean_dir, files, col_map, base_types):
    header("BUILDING master_customers")

    cust_df  = pd.DataFrame()
    cust_map = {}

    for file_key in files:
        bt = base_types.get(file_key, "")
        fk = file_key.lower()
        if bt != "customers" and not any(
                w in fk for w in
                ["customer", "client", "crm", "subscriber"]):
            continue
        df = load_clean_file(clean_dir, file_key)
        if not df.empty:
            cust_df  = df
            cust_map = col_map.get(file_key, {})
            break

    if cust_df.empty:
        warn("Koi customer file nahi mili")
        return pd.DataFrame()

    data = extract_file_data(cust_df, cust_map, "customers")

    signup_col = data.get("signup_date_col")
    churn_col  = data.get("churn_date_col")
    mrr_col    = data.get("mrr_col")

    info(f"  signup_col: {signup_col}")
    info(f"  churn_col:  {churn_col}")
    info(f"  mrr_col:    {mrr_col}")

    if not signup_col:
        warn("signup_date nahi mila")
        return cust_df

    cust_df["_signup_month"] = cust_df[signup_col].apply(to_month)
    cust_df["_churn_month"]  = (
        cust_df[churn_col].apply(to_month)
        if churn_col else None
    )
    cust_df["_mrr"] = (
        to_numeric_series(cust_df, mrr_col)
        if mrr_col else pd.Series([0.0] * len(cust_df))
    )

    signup_months = cust_df["_signup_month"].dropna().tolist()
    churn_months  = (cust_df["_churn_month"].dropna().tolist()
                     if churn_col else [])
    all_months    = sorted(set(signup_months + churn_months))

    if not all_months:
        warn("Koi valid month nahi mila")
        return cust_df

    rows     = []
    beg_cust = 0
    beg_mrr  = 0.0

    for month in all_months:
        new_df       = cust_df[cust_df["_signup_month"] == month]
        new_cust     = len(new_df)
        new_mrr      = new_df["_mrr"].sum()
        churn_df     = (cust_df[cust_df["_churn_month"] == month]
                        if churn_col else pd.DataFrame())
        churned_cust = len(churn_df)
        churned_mrr  = churn_df["_mrr"].sum() if not churn_df.empty else 0.0

        end_cust = max(beg_cust + new_cust - churned_cust, 0)
        end_mrr  = beg_mrr + new_mrr - churned_mrr
        total    = beg_cust + new_cust
        churn_rate = round(
            churned_cust / total * 100 if total > 0 else 0.0, 2)

        row = {
            "month":             month,
            "beg_customers":     beg_cust,
            "new_customers":     new_cust,
            "churned_customers": churned_cust,
            "end_customers":     end_cust,
            "churn_rate_pct":    churn_rate,
        }
        if mrr_col:
            row.update({
                "beg_mrr":     round(beg_mrr,    2),
                "new_mrr":     round(new_mrr,    2),
                "churned_mrr": round(churned_mrr, 2),
                "end_mrr":     round(end_mrr,    2),
                "arr":         round(end_mrr * 12, 2),
            })

        rows.append(row)
        beg_cust = end_cust
        beg_mrr  = end_mrr

    monthly = pd.DataFrame(rows)
    ok(f"master_customers — {len(monthly)} months")

    print(f"\n  {'Month':<10} {'New':>6} {'Churn':>7} {'Active':>8} {'Rate%':>7}")
    print(f"  {'─'*42}")
    for _, row in monthly.head(6).iterrows():
        print(f"  {str(row['month']):<10} "
              f"{int(row['new_customers']):>6} "
              f"{int(row['churned_customers']):>7} "
              f"{int(row['end_customers']):>8} "
              f"{row['churn_rate_pct']:>6.1f}%")

    return monthly


def build_master_expenses(clean_dir, files, col_map, base_types):
    header("BUILDING master_expenses")
    all_rows = []

    for file_key in files:
        bt = base_types.get(file_key, "")
        fk = file_key.lower()
        if bt != "expenses" and not any(
                w in fk for w in
                ["expense", "opex", "payroll", "hr",
                 "marketing", "salary", "cost",
                 "overhead", "campaign"]):
            continue

        df = load_clean_file(clean_dir, file_key)
        if df.empty:
            continue

        mapping = col_map.get(file_key, {})
        data    = extract_file_data(df, mapping, "expenses")

        info(f"  [{file_key}] month:{data['month_col']} "
             f"amount:{data['amount_col']} "
             f"category:{data['category_col']}")

        if not data["month_col"] or not data["amount_col"]:
            warn(f"  {file_key} — month ya amount nahi mila, skip")
            continue

        df["_month"]  = data["month_series"]
        df["_amount"] = data["amount_series"]

        if data["category_col"]:
            df["_category"] = df[data["category_col"]]
        else:
            if any(w in fk for w in ["hr", "payroll", "salary"]):
                df["_category"] = "Salaries"
            elif any(w in fk for w in ["marketing", "campaign"]):
                df["_category"] = "Marketing"
            else:
                df["_category"] = "Miscellaneous"
            info(f"  category default: {df['_category'].iloc[0]}")

        subset = df[["_month", "_amount", "_category"]].copy()
        subset = subset[subset["_month"].notna()]
        subset = subset[subset["_amount"] > 0]

        all_rows.append(subset)
        ok(f"  {file_key} — {len(subset)} rows")

    if not all_rows:
        warn("Koi expense data nahi mila")
        return pd.DataFrame()

    combined = pd.concat(all_rows, ignore_index=True)

    pivot = (combined.groupby(["_month", "_category"])["_amount"]
                     .sum()
                     .reset_index()
                     .pivot_table(
                         index="_month",
                         columns="_category",
                         values="_amount",
                         aggfunc="sum",
                         fill_value=0
                     )
                     .reset_index()
                     .rename(columns={"_month": "month"}))
    pivot.columns.name = None

    num_cols = [c for c in pivot.columns if c != "month"]
    pivot["total_expenses"] = pivot[num_cols].sum(axis=1)
    pivot = pivot.sort_values("month").reset_index(drop=True)

    ok(f"master_expenses — {len(pivot)} months, categories: {num_cols}")
    print(f"\n  {'Month':<10} {'Total Expenses':>16}")
    print(f"  {'─'*28}")
    for _, row in pivot.head(6).iterrows():
        print(f"  {str(row['month']):<10} ₹{row['total_expenses']:>14,.0f}")

    return pivot


def build_master_cash_flow(clean_dir, files, col_map, base_types):
    header("BUILDING master_cash_flow")
    for file_key in files:
        bt = base_types.get(file_key, "")
        fk = file_key.lower()
        if bt != "cash_flow" and not any(
                w in fk for w in ["cash", "bank", "flow", "ledger"]):
            continue
        df = load_clean_file(clean_dir, file_key)
        if not df.empty:
            ok(f"master_cash_flow — {len(df)} rows")
            return df
    warn("Koi cash flow file nahi mili")
    return pd.DataFrame()


def build_master_balance_sheet(clean_dir, files, col_map, base_types):
    header("BUILDING master_balance_sheet")
    for file_key in files:
        bt = base_types.get(file_key, "")
        fk = file_key.lower()
        if bt != "balance_sheet" and not any(
                w in fk for w in ["balance", "bs", "sheet"]):
            continue
        df = load_clean_file(clean_dir, file_key)
        if not df.empty:
            ok(f"master_balance_sheet — {len(df)} rows")
            return df
    warn("Koi balance sheet file nahi mili")
    return pd.DataFrame()


def run_convert(client_name):
    client_dir  = CLIENTS_DIR / client_name
    config_path = client_dir / "config.json"
    clean_dir   = client_dir / "output" / "clean"
    master_dir  = client_dir / "output" / "master"
    master_dir.mkdir(parents=True, exist_ok=True)

    if not config_path.exists():
        err("config.json nahi mila")
        return {}

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    files      = config.get("files", {})
    col_map    = config.get("column_mapping", {})
    base_types = config.get("base_types", {})
    company    = config.get("company_name", client_name)

    print(f"\n{'='*55}")
    print(f"  CONVERT — Clean → Master")
    print(f"  Company : {company}")
    print(f"  Client  : {client_name}")
    print(f"  Files   : {len(files)}")
    print(f"{'='*55}")

    results = {}
    args    = (clean_dir, files, col_map, base_types)

    df_rev = build_master_revenue(*args)
    save_master(df_rev, master_dir, "revenue")
    results["revenue"] = df_rev

    df_cust = build_master_customers(*args)
    save_master(df_cust, master_dir, "customers")
    results["customers"] = df_cust

    df_exp = build_master_expenses(*args)
    save_master(df_exp, master_dir, "expenses")
    results["expenses"] = df_exp

    df_cf = build_master_cash_flow(*args)
    save_master(df_cf, master_dir, "cash_flow")
    results["cash_flow"] = df_cf

    df_bs = build_master_balance_sheet(*args)
    save_master(df_bs, master_dir, "balance_sheet")
    results["balance_sheet"] = df_bs

    # ── master_schema.json generate karo ─────────────────────
    # kpi.py isko padhega — actual columns jo master files mein hain
    schema = {}
    for name, data in results.items():
        if data is not None and isinstance(data, pd.DataFrame) and not data.empty:
            schema[name] = {
                "file":    f"master_{name}.csv",
                "columns": list(data.columns),
            }
        else:
            schema[name] = {
                "file":    f"master_{name}.csv",
                "columns": [],
            }

    schema_path = master_dir / "master_schema.json"
    with open(schema_path, "w", encoding="utf-8") as f:
        json.dump(schema, f, indent=2, ensure_ascii=False)
    ok(f"master_schema.json saved → output/master/master_schema.json")

    header("SUMMARY")
    for name, data in results.items():
        if data is None or (isinstance(data, pd.DataFrame) and data.empty):
            print(f"  ❌  master_{name:<20} — no data")
        else:
            print(f"  ✅  master_{name:<20} — {len(data)} rows")

    print(f"\n  ➡️  Ab kpi.py chalao:")
    print(f"  python engine/kpi.py --client {client_name}\n")
    return results


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--client", "-c", required=True)
    args = parser.parse_args()
    run_convert(args.client)