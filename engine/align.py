"""
engine/align.py

Kaam:
  - master files ko common timeline pe align karna
  - missing months handle karna (config driven)
  - estimation apply karna (ffill / zero / avg_3m / strict)
  - status + confidence track karna

Usage:
  from engine.align import run_alignment
  aligned = run_alignment("technova")
"""

import json
import pandas as pd
import numpy as np
from pathlib import Path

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
# HELPERS
# ═══════════════════════════════════════════════════════════════

def to_month(val):
    if pd.isna(val):
        return None
    try:
        return pd.to_datetime(str(val)).strftime("%Y-%m")
    except:
        return None


def load_master(master_dir, name):
    path = master_dir / f"master_{name}.csv"
    if not path.exists():
        warn(f"{name} master missing")
        return None

    df = pd.read_csv(path, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    if "month" in df.columns:
        df["month"] = df["month"].apply(to_month)

    ok(f"{name} loaded → {len(df)} rows")
    return df


def build_timeline(masters):
    months = set()
    for df in masters.values():
        if df is not None and "month" in df.columns:
            months.update(df["month"].dropna())

    if not months:
        return []

    start = min(months)
    end   = max(months)

    rng = pd.period_range(start=start, end=end, freq="M")
    return [str(p) for p in rng]


# ═══════════════════════════════════════════════════════════════
# ESTIMATION METHODS
# ═══════════════════════════════════════════════════════════════

def forward_fill(df):
    return df.ffill(), "ffill", 0.7


def zero_fill(df):
    return df.fillna(0), "zero", 0.5


def avg_3m(df):
    df_num = df.apply(pd.to_numeric, errors="coerce")
    avg = df_num.rolling(3, min_periods=1).mean()
    return df.fillna(avg), "avg_3m", 0.6


def strict(df):
    return df, "strict", 1.0


# ═══════════════════════════════════════════════════════════════
# APPLY ALIGNMENT
# ═══════════════════════════════════════════════════════════════

def apply_alignment(df, timeline, strategy):

    if df is None or "month" not in df.columns:
        return df

    df = df.copy()
    df = df.drop_duplicates("month")

    df = df.set_index("month")
    df = df.reindex(timeline)

    status = []
    confidence = []

    if strategy == "forward_fill":
        df, method, conf = forward_fill(df)
    elif strategy == "zero_fill":
        df, method, conf = zero_fill(df)
    elif strategy == "avg_3m":
        df, method, conf = avg_3m(df)
    else:
        df, method, conf = strict(df)

# Status tagging

    status = []
    confidence = []
    original_df = df.copy()
    original_index = original_df.dropna(how="all").index

    for idx, row in df.iterrows():

        # Agar original data me exist nahi karta
        if idx not in original_index:

            if row.isna().all():
                status.append("missing")
                confidence.append(0.0)
            else:
                status.append("estimated")
                confidence.append(conf)

        else:
            status.append("actual")
            confidence.append(1.0)

    df["data_status"] = status
    df["confidence"] = confidence

    df = df.reset_index().rename(columns={"index": "month"})

    return df


# ═══════════════════════════════════════════════════════════════
# MAIN RUNNER
# ═══════════════════════════════════════════════════════════════

def run_alignment(client_name):

    header("ALIGNMENT ENGINE")

    client_dir = CLIENTS_DIR / client_name
    master_dir = client_dir / "output" / "master"
    config_path = client_dir / "config.json"

    if not config_path.exists():
        err("config.json missing")
        return {}

    with open(config_path, "r") as f:
        config = json.load(f)

    rules = config.get("alignment_rules", {
        "revenue": "strict",
        "customers": "forward_fill",
        "expenses": "strict"
    })

    masters = {
        "revenue": load_master(master_dir, "revenue"),
        "customers": load_master(master_dir, "customers"),
        "expenses": load_master(master_dir, "expenses"),
    }

    timeline = build_timeline(masters)

    if not timeline:
        err("No valid timeline found")
        return {}

    info(f"Timeline: {timeline[0]} → {timeline[-1]} ({len(timeline)} months)")

    aligned = {}

    for name, df in masters.items():
        strategy = rules.get(name, "strict")

        info(f"{name} → strategy: {strategy}")

        aligned_df = apply_alignment(df, timeline, strategy)

        out_path = master_dir / f"aligned_{name}.csv"
        aligned_df.to_csv(out_path, index=False)

        ok(f"{name} aligned → saved {out_path.name}")

        aligned[name] = aligned_df

    return aligned

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser()
    parser.add_argument("--client", required=True)
    args = parser.parse_args()

    run_alignment(args.client)