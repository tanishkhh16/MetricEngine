"""
config_generator.py  —  saas_intake/ folder mein jaayegi

Kaam:
  - clients/{client}/input/ se ACTUAL Excel/CSV files automatically uthata hai
  - File naam se type detect karta hai (revenue, customers, expenses etc.)
  - column_aliases.json se har column standard name se match karta hai
  - Sirf jo columns ACTUALLY file mein hain unki mapping config mein daalta hai
  - clients/{client}/output/kpi_report.xlsx se available KPIs list leta hai
  - clients/{client}/config.json auto-generate karta hai

File naam se type detection:
  revenue/sales/invoice     → revenue
  customer/client/crm       → customers
  expenses/expense/hr/
  payroll/marketing/opex    → expenses
  bank/cash/cashflow        → cash_flow
  balance/bs                → balance_sheet

Usage:
  python config_generator.py --client technova
"""

import json
import sys
import re
import pandas as pd
from pathlib import Path
from datetime import datetime
from difflib import get_close_matches

# ── Paths ─────────────────────────────────────────────────────
ROOT_DIR      = Path(__file__).parent
CLIENTS_DIR   = ROOT_DIR / "clients"
ALIASES_PATH  = ROOT_DIR / "column_aliases.json"

# ── Terminal colors ───────────────────────────────────────────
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
# FILE NAME → TYPE HINTS
# Naam mein yeh words hain → type yeh hoga
# ═══════════════════════════════════════════════════════════════

FILE_NAME_HINTS = {
    "revenue":       ["revenue", "sales", "invoice", "billing",
                      "income", "receipts"],
    "customers":     ["customer", "customers", "client", "clients",
                      "crm", "subscriber", "subscribers", "accounts"],
    "expenses":      ["expense", "expenses", "opex", "cost", "costs",
                      "hr", "payroll", "salary", "salaries",
                      "marketing", "campaigns", "spend", "overhead"],
    "cash_flow":     ["bank", "cash", "cashflow", "cash_flow",
                      "flow", "ledger", "statement"],
    "balance_sheet": ["balance", "bs", "sheet", "assets",
                      "liabilities", "equity"],
}

# Standard column → file type ownership
COLUMN_FILE_TYPE = {
    # Revenue
    "mrr":                     "revenue",
    "arr":                     "revenue",
    "revenue":                 "revenue",
    "amount":                  "revenue",
    "new_mrr":                 "revenue",
    "churned_mrr":             "revenue",
    "expansion_mrr":           "revenue",
    "contract_value":          "revenue",

    # Customers
    "customer_id":             "customers",
    "customer_name":           "customers",
    "email":                   "customers",
    "phone":                   "customers",
    "plan":                    "customers",
    "status":                  "customers",
    "signup_date":             "customers",
    "churn_date":              "customers",
    "city":                    "customers",
    "state":                   "customers",
    "country":                 "customers",
    "source":                  "customers",
    "owner":                   "customers",
    "nps_score":               "customers",
    "healthscore":             "customers",

    # Expenses
    "category":                "expenses",
    "vendor":                  "expenses",
    "description":             "expenses",
    "department":              "expenses",
    "salary":                  "expenses",
    "emp_id":                  "expenses",
    "employee_count":          "expenses",

    # Cash flow
    "closing_cash_balance":    "cash_flow",
    "cash_inflow_operations":  "cash_flow",
    "cash_outflow_operations": "cash_flow",

    # Balance sheet
    "quarter":                 "balance_sheet",
}

# Month column — multiple file types mein allowed
MONTH_COLUMN   = "month"
MONTH_IN_FILES = ["revenue", "expenses", "cash_flow", "balance_sheet"]
# Base types jo month column allow karte hain
EXPENSE_BASE_TYPE = "expenses"

DATE_FORMATS = [
    "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y",
    "%d-%b-%Y", "%d-%b-%y", "%b-%Y",    "%b-%y",
    "%B-%Y",    "%B-%y",    "%Y/%m/%d",
    "%d.%m.%Y", "%d.%m.%y",
    "%b %d, %Y", "%B %d, %Y", "%Y%m%d"
]

DEFAULT_PLAN_CONFIG = {
    "Starter": 999,
    "Growth":  2499,
    "Pro":     4999
}

DEFAULT_THRESHOLDS = {
    "churn_rate_healthy":    2.0,
    "churn_rate_critical":   5.0,
    "gross_margin_healthy":  70.0,
    "gross_margin_critical": 50.0,
    "ltv_cac_healthy":       3.0,
    "ltv_cac_critical":      1.0,
    "runway_healthy":        18,
    "runway_critical":       6
}


# ═══════════════════════════════════════════════════════════════
# STEP 1 — FILE NAME SE TYPE DETECT KARO
# ═══════════════════════════════════════════════════════════════

def detect_file_type_from_name(filename: str) -> str:
    """
    File naam se type guess karo.

    Examples:
      revenue.xlsx                   → "revenue"
      customer.xlsx                  → "customers"
      expenses.xlsx                  → "expenses"
      expenses_hr_payroll.xlsx       → "expenses"
      expenses_marketing_campaigns   → "expenses"
      bank.xlsx                      → "cash_flow"
      balance_sheet.xlsx             → "balance_sheet"

    Returns: type string ya None agar detect nahi hua
    """
    name_lower = Path(filename).stem.lower()
    # Underscores/hyphens ko spaces mein convert karo
    name_clean = re.sub(r"[_\-]", " ", name_lower)

    best_type  = None
    best_score = 0

    for file_type, hints in FILE_NAME_HINTS.items():
        score = sum(1 for hint in hints if hint in name_clean)
        if score > best_score:
            best_score = score
            best_type  = file_type

    return best_type


def auto_detect_input_files(input_dir: Path) -> dict:
    """
    input/ folder ki saari files scan karo.
    Har file ka UNIQUE KEY banao — file stem se.

    Examples:
      revenue.xlsx                      → key: "revenue",        base: "revenue"
      customer.xlsx                     → key: "customers",      base: "customers"
      expenses.xlsx                     → key: "expenses",       base: "expenses"
      expenses_hr_payroll.xlsx          → key: "expenses_hr_payroll",        base: "expenses"
      expenses_marketing_campaigns.xlsx → key: "expenses_marketing_campaigns", base: "expenses"

    Returns:
      {
        "revenue":                     { "file": "path", "base_type": "revenue" },
        "customers":                   { "file": "path", "base_type": "customers" },
        "expenses":                    { "file": "path", "base_type": "expenses" },
        "expenses_hr_payroll":         { "file": "path", "base_type": "expenses" },
        "expenses_marketing_campaigns":{ "file": "path", "base_type": "expenses" },
      }
    """
    all_files = (
        list(input_dir.glob("*.xlsx")) +
        list(input_dir.glob("*.xls"))  +
        list(input_dir.glob("*.csv"))
    )

    if not all_files:
        return {}

    type_files = {}

    for f in all_files:
        base_type = detect_file_type_from_name(f.name)

        if not base_type:
            warn(f"  {f.name} — type detect nahi hua (skip)")
            continue

        # Unique key = file stem
        file_key = f.stem.lower().strip()

        # "customer" → "customers" normalize
        if file_key == "customer":
            file_key = "customers"

        type_files[file_key] = {
            "file":      str(f),
            "base_type": base_type,
        }
        ok(f"  {f.name} → key: '{file_key}' [{base_type}]")

    return type_files


# ═══════════════════════════════════════════════════════════════
# STEP 2 — column_aliases.json LOAD
# ═══════════════════════════════════════════════════════════════

def load_aliases() -> dict:
    """{ "standard_name": ["alias1", "alias2", ...] }"""
    if not ALIASES_PATH.exists():
        err(f"column_aliases.json nahi mila: {ALIASES_PATH}")
        return {}
    with open(ALIASES_PATH, "r", encoding="utf-8") as f:
        aliases = json.load(f)
    # _readme key skip karo
    aliases = {k: v for k, v in aliases.items()
               if not k.startswith("_")}
    ok(f"column_aliases.json — {len(aliases)} standard columns loaded")
    return aliases


# ═══════════════════════════════════════════════════════════════
# STEP 3 — ACTUAL FILE SE COLUMNS PADHNA
# ═══════════════════════════════════════════════════════════════

def _is_number(val: str) -> bool:
    try:
        float(str(val).replace(",", "").replace("₹", "").replace("$", ""))
        return True
    except:
        return False


def _detect_header_row(df_raw: pd.DataFrame) -> int:
    """Row 0-15 mein best header row dhundo."""
    best_row, best_score = 0, -1
    for i in range(min(15, len(df_raw))):
        row = df_raw.iloc[i].dropna()
        if len(row) < 2:
            continue
        total   = len(row)
        strings = sum(1 for v in row
                      if isinstance(v, str) and not _is_number(str(v)))
        unique  = len(set(str(v).strip().lower() for v in row))
        blanks  = df_raw.iloc[i].isna().sum()
        ncols   = max(len(df_raw.columns), 1)
        score   = ((strings / total) * 0.5 +
                   (unique  / total) * 0.3 -
                   (blanks  / ncols) * 0.2)
        if score > best_score:
            best_score = score
            best_row   = i
    return best_row


def read_file_columns(filepath: str) -> list:
    """
    Excel/CSV file se actual column names lo.
    Returns: ["Col1", "Col2", ...] — original casing mein
    """
    path = Path(filepath)
    if not path.exists():
        warn(f"File nahi mili: {filepath}")
        return []

    try:
        if path.suffix.lower() == ".csv":
            df   = pd.read_csv(filepath, dtype=str, nrows=3,
                               encoding="utf-8", on_bad_lines="skip")
            cols = [str(c).strip() for c in df.columns
                    if not str(c).startswith("Unnamed:")]
            ok(f"  {path.name} — {len(cols)} columns mili")
            return cols

        # Excel — best sheet choose karo
        xl     = pd.ExcelFile(filepath)
        sheets = xl.sheet_names
        junk   = ["summary", "note", "cover", "instruction",
                  "readme", "template", "blank", "info", "help"]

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
                                header=hdr_row, dtype=str, nrows=3)
        cols    = [str(c).strip() for c in df.columns
                   if not str(c).startswith("Unnamed:")]

        ok(f"  {path.name} ('{best_sheet}') — {len(cols)} columns mili")
        return cols

    except Exception as e:
        err(f"  {path.name} read failed: {e}")
        return []


# ═══════════════════════════════════════════════════════════════
# STEP 4 — COLUMN MATCHING (3 layers)
# ═══════════════════════════════════════════════════════════════

def match_one_column(col: str, aliases: dict) -> dict:
    """
    Ek column → standard name match karo.
    Returns: {standard, method, confidence} ya None
    """
    col_clean = col.strip().lower()

    # Layer 1 — Exact
    for std, alias_list in aliases.items():
        if col_clean in [str(a).lower() for a in alias_list]:
            return {"standard": std, "method": "exact", "confidence": 1.0}

    # Layer 2 — Partial (substring)
    for std, alias_list in aliases.items():
        for alias in alias_list:
            a = str(alias).lower()
            if (a in col_clean and len(a) > 3) or \
               (col_clean in a and len(col_clean) > 3):
                return {"standard": std, "method": "partial",
                        "confidence": 0.82}

    # Layer 3 — Fuzzy
    all_aliases = [
        (str(a).lower(), std)
        for std, alist in aliases.items()
        for a in alist
    ]
    matches = get_close_matches(
        col_clean, [a[0] for a in all_aliases], n=1, cutoff=0.80
    )
    if matches:
        std = next(s for a, s in all_aliases if a == matches[0])
        return {"standard": std, "method": "fuzzy", "confidence": 0.75}

    return None


def map_file_columns(actual_cols: list,
                     aliases: dict,
                     base_type: str) -> dict:
    """
    File ke actual columns → standard names mapping.
    base_type ke hisaab se relevant columns hi rakho.

    Returns: { "standard_name": "Actual Column In File" }
    """
    mapping   = {}
    unmatched = []

    for col in actual_cols:
        result = match_one_column(col, aliases)
        if result:
            std = result["standard"]

            # Duplicate standard name → pehla hi rakho
            if std in mapping:
                continue

            # month column — base_type ke hisaab se allow karo
            if std == MONTH_COLUMN:
                if base_type in MONTH_IN_FILES:
                    mapping[std] = col
                    ok(f"    '{col}' → {std} [{result['method']}]")
                continue

            # Column apne base_type ka hai?
            expected_ft = COLUMN_FILE_TYPE.get(std)
            if expected_ft is None or expected_ft == base_type:
                mapping[std] = col
                ok(f"    '{col}' → {std} [{result['method']}]")
            # Doosre type ka column — skip
        else:
            unmatched.append(col)

    if unmatched:
        for u in unmatched:
            warn(f"    '{u}' — match nahi hua")

    return mapping


# ═══════════════════════════════════════════════════════════════
# STEP 5 — MULTIPLE FILES EK TYPE KI → MERGE MAPPING
# Jaise expenses + expenses_hr + expenses_marketing
# ═══════════════════════════════════════════════════════════════

def build_file_type_mappings(type_files: dict, aliases: dict) -> dict:
    """
    Har file ka apna unique key aur mapping.

    Input type_files:
      {
        "revenue":                     { "file": "path", "base_type": "revenue" },
        "expenses":                    { "file": "path", "base_type": "expenses" },
        "expenses_hr_payroll":         { "file": "path", "base_type": "expenses" },
        "expenses_marketing_campaigns":{ "file": "path", "base_type": "expenses" },
      }

    Returns:
      {
        "revenue": {
          "file":      "path/to/revenue.xlsx",
          "base_type": "revenue",
          "mapping":   { "mrr": "Monthly Revenue", "month": "Date" }
        },
        "expenses_hr_payroll": {
          "file":      "path/to/expenses_hr_payroll.xlsx",
          "base_type": "expenses",
          "mapping":   { "month": "Date", "salary": "Basic Salary" }
        },
        ...
      }
    """
    result = {}

    for file_key, file_info in type_files.items():
        filepath  = file_info["file"]
        base_type = file_info["base_type"]

        print(f"\n  [{file_key.upper()}] ({base_type})")

        actual_cols = read_file_columns(filepath)
        if not actual_cols:
            warn(f"  {Path(filepath).name} — columns nahi mile, skip")
            continue

        mapping = map_file_columns(actual_cols, aliases, base_type)

        if mapping:
            result[file_key] = {
                "file":      filepath,
                "base_type": base_type,
                "mapping":   mapping,
            }
            ok(f"  {file_key} — {len(mapping)} columns mapped")
        else:
            warn(f"  {file_key} — koi column match nahi hua")

    return result


# ═══════════════════════════════════════════════════════════════
# STEP 6 — KPI REPORT SE AVAILABLE KPIs
# ═══════════════════════════════════════════════════════════════

def read_available_kpis(kpi_report_path: Path) -> dict:
    """kpi_report.xlsx se possible/partial KPIs lo."""
    empty = {"possible": [], "partial": [],
             "total_possible": 0, "total_partial": 0}

    if not kpi_report_path.exists():
        warn("kpi_report.xlsx nahi mili — KPI list empty rahegi")
        warn("Pehle kpi_identifier.py chalao")
        return empty

    try:
        df       = pd.read_excel(kpi_report_path,
                                 sheet_name="KPI Report",
                                 header=None, dtype=str)
        possible = []
        partial  = []

        for _, row in df.iterrows():
            status   = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            kpi_name = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""

            if not kpi_name or kpi_name in ("KPI Name", "nan", ""):
                continue

            if status == "✅ Possible":
                possible.append(kpi_name)
            elif status == "⚠️ Partial":
                missing_raw = str(row.iloc[6]).strip() \
                              if len(row) > 6 and pd.notna(row.iloc[6]) else "—"
                missing = [] if missing_raw in ("—", "", "nan") \
                          else [c.strip() for c in missing_raw.split(",")]
                partial.append({"kpi": kpi_name, "missing": missing})

        ok(f"KPIs — {len(possible)} possible, {len(partial)} partial")
        return {"possible": possible, "partial": partial,
                "total_possible": len(possible),
                "total_partial":  len(partial)}

    except Exception as e:
        warn(f"kpi_report read failed: {e}")
        return empty


# ═══════════════════════════════════════════════════════════════
# STEP 7 — CLIENT FOLDER BANANA + CONFIG SAVE
# ═══════════════════════════════════════════════════════════════

def create_client_folder(client_name: str) -> Path:
    """clients/{name}/ aur saare output subfolders banao."""
    client_dir = CLIENTS_DIR / client_name
    for folder in [
        client_dir / "input",
        client_dir / "output" / "clean",
        client_dir / "output" / "master",
        client_dir / "output" / "kpi",
        client_dir / "output" / "reports",
        client_dir / "output" / "highlighted",
        client_dir / "output" / "fixed",
    ]:
        folder.mkdir(parents=True, exist_ok=True)
    ok(f"Client folder ready: clients/{client_name}/")
    return client_dir


def build_and_save_config(client_name:    str,
                          file_type_data: dict,
                          available_kpis: dict) -> dict:
    """Final config.json banao aur save karo."""
    client_dir = CLIENTS_DIR / client_name

    # Files config — file_key → file path
    files_config = {
        file_key: data["file"]
        for file_key, data in file_type_data.items()
    }

    # Column mapping — file_key → { standard: actual }
    column_mapping = {
        file_key: data["mapping"]
        for file_key, data in file_type_data.items()
    }

    # Base type mapping — file_key → base_type (cleaner ke liye)
    base_type_mapping = {
        file_key: data["base_type"]
        for file_key, data in file_type_data.items()
    }

    config = {
        "company_name":   client_name.replace("_", " ").title(),
        "client_id":      client_name,
        "generated_at":   datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "generated_by":   "config_generator.py (actual file columns se)",
        "files":          files_config,
        "column_mapping": column_mapping,
        "base_types":     base_type_mapping,
        "date_formats":   DATE_FORMATS,
        "plan_config":    DEFAULT_PLAN_CONFIG,
        "thresholds":     DEFAULT_THRESHOLDS,
        "available_kpis": available_kpis,
        "output": {
            "clean_dir":   str(client_dir / "output" / "clean"),
            "master_dir":  str(client_dir / "output" / "master"),
            "kpi_dir":     str(client_dir / "output" / "kpi"),
            "reports_dir": str(client_dir / "output" / "reports"),
        }
    }

    config_path = client_dir / "config.json"
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)
    ok(f"config.json saved → clients/{client_name}/config.json")
    return config


def print_summary(client_name: str, config: dict):
    """Terminal mein config summary dikhao."""
    avail = config["available_kpis"]
    print(f"\n{'='*55}")
    print(f"  CONFIG READY — {config['company_name']}")
    print(f"{'='*55}")
    print(f"  Client     : {config['client_id']}")
    print(f"  Generated  : {config['generated_at']}")
    print(f"{'─'*55}")
    print(f"  Files      : {len(config['files'])}")
    for ft, path in config["files"].items():
        if isinstance(path, list):
            for p in path:
                print(f"    {ft:<20} → {Path(p).name}")
        else:
            print(f"    {ft:<20} → {Path(path).name}")
    print(f"{'─'*55}")
    total = sum(len(m) for m in config["column_mapping"].values())
    print(f"  Columns    : {total} (actual file columns se)")
    for ft, mapping in config["column_mapping"].items():
        print(f"    {ft:<20} → {len(mapping)} columns")
    print(f"{'─'*55}")
    print(f"  KPIs ✅    : {avail['total_possible']}")
    print(f"  KPIs ⚠️    : {avail['total_partial']}")
    print(f"{'─'*55}")
    print(f"  Output     : clients/{client_name}/")
    print(f"{'='*55}\n")


# ═══════════════════════════════════════════════════════════════
# MAIN FUNCTION
# ═══════════════════════════════════════════════════════════════

def generate_config(client_name:     str,
                    kpi_report_path: Path = None) -> dict:
    """
    Client ka config.json generate karo.
    Sab kuch automatic — sirf client naam chahiye.

    Args:
      client_name:     "technova"
      kpi_report_path: optional
    """
    header(f"CONFIG GENERATOR — {client_name.upper()}")

    client_dir = CLIENTS_DIR / client_name
    input_dir  = client_dir / "input"

    # Client folder check
    if not client_dir.exists():
        err(f"Client folder nahi mila: {client_dir}")
        err(f"Pehle clients/{client_name}/input/ banao aur files daalo.")
        return None

    if not input_dir.exists() or not any(input_dir.iterdir()):
        err(f"clients/{client_name}/input/ mein koi file nahi!")
        return None

    # KPI report path
    if kpi_report_path is None:
        kpi_report_path = client_dir / "output" / "kpi_report.xlsx"

    # Step 1: File naam se type detect karo
    info("Step 1: Input files scan kar raha hoon...")
    type_files = auto_detect_input_files(input_dir)

    if not type_files:
        err("Koi bhi file type detect nahi hua")
        err("Files ko meaningful naam do:")
        err("  revenue.xlsx, customer.xlsx, expenses.xlsx etc.")
        return None

    # Step 2: Aliases load karo
    info("Step 2: column_aliases.json load ho raha hai...")
    aliases = load_aliases()
    if not aliases:
        return None

    # Step 3: Actual columns padho + map karo
    info("Step 3: File columns padh ke mapping bana raha hoon...")
    file_type_data = build_file_type_mappings(type_files, aliases)

    if not file_type_data:
        err("Koi bhi column map nahi hua")
        return None

    # Step 4: Available KPIs
    info("Step 4: Available KPIs check kar raha hoon...")
    available_kpis = read_available_kpis(Path(kpi_report_path))

    # Step 5: Client output folders banao
    info("Step 5: Output folders bana raha hoon...")
    create_client_folder(client_name)

    # Step 6: Config build + save
    info("Step 6: config.json bana raha hoon...")
    config = build_and_save_config(
        client_name    = client_name,
        file_type_data = file_type_data,
        available_kpis = available_kpis,
    )

    print_summary(client_name, config)
    return config


# ═══════════════════════════════════════════════════════════════
# DIRECT RUN
# python config_generator.py --client technova
# ═══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Client config.json auto-generate"
    )
    parser.add_argument(
        "--client", "-c", required=True,
        help="Client name (e.g. technova)"
    )
    parser.add_argument(
        "--report", default=None,
        help="kpi_report.xlsx path (default: clients/{name}/output/kpi_report.xlsx)"
    )
    args = parser.parse_args()

    config = generate_config(
        client_name     = args.client,
        kpi_report_path = Path(args.report) if args.report else None
    )

    if config:
        print(f"  ✅  clients/{args.client}/config.json ready!\n")