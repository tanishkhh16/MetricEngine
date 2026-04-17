"""
kpi_identifier.py  —  saas_intake/ folder mein jaayegi

Kaam:
  - clients/{client}/output/fixed/ se saari fixed Excel files lo
  - Har file ke columns extract karo
  - column_aliases.json se standard names dhundo
  - kpi_definitions.py ke har KPI ke liye check karo
  - Output:
      ✅ Possible   — required columns mil gaye + konsi file se milega
      ⚠️  Partially  — kuch columns missing hain + config mein kya add karo
      ❌  Nahi nikal sakta — zaroori columns nahi hain + kya chahiye

NEW: Har KPI ke liye batayega:
  - Konsi file se data aayega
  - Konsa column use hoga
  - Config mein kya add karna hai (agar missing hai)

Usage:
  python kpi_identifier.py --client technova
"""

import re
import json
import argparse
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich import box

from kpi_definitions import KPI_DEFINITIONS, get_all_categories

# ── Paths ──────────────────────────────────────────────────────
ROOT_DIR     = Path(__file__).parent
CLIENTS_DIR  = ROOT_DIR / "clients"
ALIASES_PATH = ROOT_DIR / "column_aliases.json"

def load_aliases() -> dict:
    if ALIASES_PATH.exists():
        with open(ALIASES_PATH, "r") as f:
            data = json.load(f)
        return {k: v for k, v in data.items() if not k.startswith("_")}
    return {}

COLUMN_ALIASES = load_aliases()
console = Console()


# ══════════════════════════════════════════════════════════════
# STEP 1 — FILE SE COLUMNS EXTRACT KARO
# ══════════════════════════════════════════════════════════════

def find_header_row(ws, max_scan: int = 15) -> int:
    best_row, best_score = 1, -1
    for i in range(1, min(max_scan + 1, ws.max_row + 1)):
        row_vals = [
            str(ws.cell(row=i, column=c).value).strip()
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=i, column=c).value is not None
        ]
        if len(row_vals) < 2:
            continue
        total   = len(row_vals)
        strings = sum(1 for v in row_vals
                      if not re.match(r"^[\d\.,\-\+]+$", v))
        unique  = len(set(v.lower() for v in row_vals))
        score   = (strings / total) * 0.6 + (unique / total) * 0.4
        if score > best_score:
            best_score, best_row = score, i
    return best_row


def extract_columns_from_file(filepath: str) -> list:
    """Excel file se saare column names nikalo."""
    path = Path(filepath)
    if not path.exists():
        return []
    all_columns = []
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        for sheet_name in wb.sheetnames:
            if sheet_name == "Issues Summary":
                continue
            ws         = wb[sheet_name]
            header_row = find_header_row(ws)
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=header_row, column=col_idx).value
                if val and str(val).strip():
                    col = str(val).strip().lower()
                    if col not in all_columns:
                        all_columns.append(col)
        wb.close()
    except Exception as e:
        console.print(f"[red]Error reading {path.name}: {e}[/red]")
    return all_columns


# ══════════════════════════════════════════════════════════════
# STEP 2 — COLUMN RESOLVER
# ══════════════════════════════════════════════════════════════

def build_reverse_mapping() -> dict:
    """column_aliases.json se reverse mapping: alias → standard_name"""
    reverse = {}
    for standard_name, aliases in COLUMN_ALIASES.items():
        std_lower = standard_name.strip().lower()
        reverse[std_lower] = std_lower
        if isinstance(aliases, list):
            for alias in aliases:
                alias_lower = str(alias).strip().lower()
                reverse[alias_lower] = std_lower
    return reverse

REVERSE_MAPPING = build_reverse_mapping()


def resolve_column(col_name: str) -> str:
    col_lower = col_name.strip().lower()
    if col_lower in REVERSE_MAPPING:
        return REVERSE_MAPPING[col_lower]
    for alias, standard in REVERSE_MAPPING.items():
        if alias in col_lower or col_lower in alias:
            return standard
    return col_lower


def resolve_all_columns(raw_columns: list) -> dict:
    """{ raw_name: standard_name }"""
    return {col: resolve_column(col) for col in raw_columns}


# ══════════════════════════════════════════════════════════════
# STEP 3 — FILE → COLUMN SOURCE MAP
# Har standard column → konsi file mein hai
# ══════════════════════════════════════════════════════════════

def build_source_map(file_col_map: dict) -> dict:
    """
    Har standard column ke liye pata karo —
    konsi file mein hai aur original naam kya tha.

    Returns:
    {
      "mrr":         [{ "file": "fixed_customers.xlsx", "raw": "mrr" }],
      "signup_date": [{ "file": "fixed_customers.xlsx", "raw": "signup date" }],
      "amount":      [{ "file": "fixed_expenses.xlsx",  "raw": "amount (inr)" }],
    }
    """
    source_map = {}
    for fname, raw_cols in file_col_map.items():
        for raw in raw_cols:
            std = resolve_column(raw)
            if std not in source_map:
                source_map[std] = []
            source_map[std].append({
                "file": fname,
                "raw":  raw,
            })
    return source_map


# ══════════════════════════════════════════════════════════════
# STEP 4 — KPI CHECK KARO
# ══════════════════════════════════════════════════════════════

def check_kpi(kpi: dict,
              available_standard_cols: set,
              source_map: dict) -> dict:
    """
    Ek KPI ke liye check karo — possible hai?
    Source information bhi include karo.
    """
    required_groups = kpi["required"]
    optional_cols   = kpi.get("optional", [])

    group_results = []
    for group in required_groups:
        missing_in_group = [
            col for col in group
            if col.lower() not in available_standard_cols
        ]
        matched_in_group = [
            col for col in group
            if col.lower() in available_standard_cols
        ]
        group_results.append({
            "group":   group,
            "missing": missing_in_group,
            "matched": matched_in_group,
            "ok":      len(missing_in_group) == 0,
        })

    best_group = min(group_results, key=lambda g: len(g["missing"]))

    # Source info — matched columns ke liye
    def get_sources(cols):
        sources = []
        for col in cols:
            col_lower = col.lower()
            if col_lower in source_map:
                for s in source_map[col_lower]:
                    sources.append(
                        f"{col} → {s['file']} ('{s['raw']}')"
                    )
        return sources

    # Config suggestion — missing columns ke liye
    def get_config_suggestion(missing_cols):
        suggestions = []
        for col in missing_cols:
            suggestions.append(
                f"column_aliases.json mein '{col}' add karo, "
                f"phir config.json mein mapping add karo"
            )
        return suggestions

    if any(g["ok"] for g in group_results):
        missing_optional = [
            col for col in optional_cols
            if col.lower() not in available_standard_cols
        ]
        return {
            "status":             "possible",
            "matched":            best_group["matched"],
            "missing":            [],
            "missing_optional":   missing_optional,
            "sources":            get_sources(best_group["matched"]),
            "config_suggestions": [],
            "reason":             f"Required columns mil gaye",
        }

    matched_pct = (
        len(best_group["matched"]) /
        max(len(best_group["group"]), 1)
    )

    if matched_pct >= 0.5:
        return {
            "status":             "partial",
            "matched":            best_group["matched"],
            "missing":            best_group["missing"],
            "missing_optional":   [],
            "sources":            get_sources(best_group["matched"]),
            "config_suggestions": get_config_suggestion(best_group["missing"]),
            "reason":             f"Kuch columns mile, kuch missing",
        }
    else:
        return {
            "status":             "not_possible",
            "matched":            best_group["matched"],
            "missing":            best_group["missing"],
            "missing_optional":   [],
            "sources":            [],
            "config_suggestions": get_config_suggestion(best_group["missing"]),
            "reason":             f"Required columns nahi mile",
        }


def run_all_kpi_checks(available_standard_cols: set,
                        source_map: dict) -> dict:
    results = {"possible": [], "partial": [], "not_possible": []}
    for kpi in KPI_DEFINITIONS:
        check = check_kpi(kpi, available_standard_cols, source_map)
        entry = {**kpi, **check}
        results[check["status"]].append(entry)
    return results


# ══════════════════════════════════════════════════════════════
# STEP 5 — TERMINAL OUTPUT
# ══════════════════════════════════════════════════════════════

def print_results(results: dict, file_col_map: dict, source_map: dict):
    console.print()

    # Files summary
    console.print(Panel(
        "\n".join(
            f"  [cyan]{fname}[/cyan] → [dim]{len(cols)} columns[/dim]"
            for fname, cols in file_col_map.items()
        ),
        title="Files Scanned",
        border_style="cyan",
        padding=(0, 2),
    ))

    categories = get_all_categories()

    for cat in categories:
        possible     = [k for k in results["possible"]     if k["category"] == cat]
        partial      = [k for k in results["partial"]      if k["category"] == cat]
        not_possible = [k for k in results["not_possible"] if k["category"] == cat]

        if not (possible or partial or not_possible):
            continue

        console.print(f"\n[bold underline]{cat} KPIs[/bold underline]")

        for k in possible:
            console.print(
                f"  [green]✅[/green] [bold]{k['name']}[/bold]"
            )
            # Source info
            for src in k.get("sources", []):
                console.print(f"     [dim cyan]📁 {src}[/dim cyan]")
            # Optional missing
            if k.get("missing_optional"):
                console.print(
                    f"     [dim yellow]Optional missing: "
                    f"{k['missing_optional']}[/dim yellow]"
                )

        for k in partial:
            console.print(
                f"  [yellow]⚠️ [/yellow] [bold]{k['name']}[/bold]"
            )
            # Jo mila
            for src in k.get("sources", []):
                console.print(f"     [dim cyan]📁 {src}[/dim cyan]")
            # Jo missing hai
            console.print(
                f"     [red]Missing: {k['missing']}[/red]"
            )
            # Config suggestion
            for sug in k.get("config_suggestions", []):
                console.print(f"     [dim yellow]💡 {sug}[/dim yellow]")

        for k in not_possible:
            console.print(
                f"  [red]❌[/red] [dim]{k['name']}[/dim]"
            )
            console.print(
                f"     [dim red]Need: {k['missing']}[/dim red]"
            )
            for sug in k.get("config_suggestions", []):
                console.print(f"     [dim yellow]💡 {sug}[/dim yellow]")

    # Summary
    total    = len(KPI_DEFINITIONS)
    possible = len(results["possible"])
    partial  = len(results["partial"])
    nope     = len(results["not_possible"])

    console.print()
    console.print(Panel(
        f"[green]✅ Possible     : {possible}/{total}[/green]\n"
        f"[yellow]⚠️  Partial      : {partial}/{total}[/yellow]\n"
        f"[red]❌ Not possible : {nope}/{total}[/red]",
        title="KPI Summary",
        border_style="green",
        padding=(1, 2),
    ))


# ══════════════════════════════════════════════════════════════
# STEP 6 — EXCEL REPORT
# ══════════════════════════════════════════════════════════════

def save_report(results: dict,
                file_col_map: dict,
                source_map: dict,
                resolved_map: dict,
                output_dir: Path = None):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if output_dir is None:
        output_dir = ROOT_DIR / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()

    FILL_HEADER   = PatternFill("solid", fgColor="1F3864")
    FILL_POSSIBLE = PatternFill("solid", fgColor="C8E6C9")
    FILL_PARTIAL  = PatternFill("solid", fgColor="FFF9C4")
    FILL_NOPE     = PatternFill("solid", fgColor="FFCDD2")
    FILL_CAT      = PatternFill("solid", fgColor="E3F2FD")
    FILL_WHITE    = PatternFill("solid", fgColor="FFFFFF")
    FILL_SOURCE   = PatternFill("solid", fgColor="E8F5E9")
    FILL_CONFIG   = PatternFill("solid", fgColor="FFF8E1")

    FONT_HEADER = Font(bold=True, color="FFFFFF", size=11)
    FONT_TITLE  = Font(bold=True, size=14, color="1F3864")
    FONT_CAT    = Font(bold=True, size=11, color="0D47A1")
    FONT_BOLD   = Font(bold=True, size=10)
    FONT_NORMAL = Font(size=10)
    FONT_DIM    = Font(size=9, color="666666", italic=True)
    FONT_RED    = Font(size=9, color="B71C1C", bold=True)
    FONT_GREEN  = Font(size=9, color="1B5E20")
    FONT_ORANGE = Font(size=9, color="E65100")

    thin = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    def hdr(ws, r, c, val):
        cell = ws.cell(row=r, column=c, value=val)
        cell.fill      = FILL_HEADER
        cell.font      = FONT_HEADER
        cell.alignment = Alignment(horizontal="center",
                                   vertical="center")
        cell.border    = thin
        return cell

    def dat(ws, r, c, val, fill=None, font=None, align="left"):
        cell = ws.cell(row=r, column=c, value=val)
        cell.fill      = fill or FILL_WHITE
        cell.font      = font or FONT_NORMAL
        cell.alignment = Alignment(horizontal=align,
                                   vertical="center",
                                   wrap_text=True)
        cell.border    = thin
        return cell

    # ── SHEET 1 — KPI Report ────────────────────────────────
    ws1 = wb.active
    ws1.title        = "KPI Report"
    ws1.freeze_panes = "A4"

    ws1.merge_cells("A1:I1")
    ws1["A1"].value     = "KPI Identifier Report — Source & Config Guide"
    ws1["A1"].font      = FONT_TITLE
    ws1["A1"].alignment = Alignment(horizontal="center",
                                    vertical="center")
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells("A2:I2")
    ws1["A2"].value = (
        f"Generated: {datetime.now().strftime('%d %b %Y %I:%M %p')}   |   "
        f"Files: {len(file_col_map)}   |   "
        f"Total KPIs: {len(KPI_DEFINITIONS)}"
    )
    ws1["A2"].font      = FONT_DIM
    ws1["A2"].alignment = Alignment(horizontal="center")
    ws1.row_dimensions[2].height = 18

    # Headers — NEW: Source File, Config Action columns added
    headers = [
        "Status", "KPI Name", "Category", "Priority",
        "Formula", "Healthy Range",
        "Source File → Column",    # NEW
        "Missing Columns",
        "Config Action Needed",    # NEW
    ]
    for ci, h in enumerate(headers, 1):
        hdr(ws1, 3, ci, h)
    ws1.row_dimensions[3].height = 22

    row        = 4
    categories = get_all_categories()

    for cat in categories:
        possible     = [k for k in results["possible"]
                        if k["category"] == cat]
        partial      = [k for k in results["partial"]
                        if k["category"] == cat]
        not_possible = [k for k in results["not_possible"]
                        if k["category"] == cat]

        if not (possible or partial or not_possible):
            continue

        ws1.merge_cells(f"A{row}:I{row}")
        cc = ws1.cell(row=row, column=1, value=f"  {cat.upper()}")
        cc.fill      = FILL_CAT
        cc.font      = FONT_CAT
        cc.alignment = Alignment(vertical="center")
        ws1.row_dimensions[row].height = 20
        row += 1

        for k in possible:
            sources_str = "\n".join(k.get("sources", [])) or "—"
            missing_opt = ", ".join(k.get("missing_optional", [])) or "—"
            config_str  = (
                f"Optional add karo: {k['missing_optional']}"
                if k.get("missing_optional") else "✅ Sab set hai"
            )
            dat(ws1, row, 1, "✅ Possible",  FILL_POSSIBLE, FONT_BOLD,   "center")
            dat(ws1, row, 2, k["name"],       FILL_POSSIBLE, FONT_BOLD)
            dat(ws1, row, 3, k["category"],   FILL_POSSIBLE, FONT_NORMAL, "center")
            dat(ws1, row, 4, k["priority"],   FILL_POSSIBLE, FONT_NORMAL, "center")
            dat(ws1, row, 5, k["formula"],    FILL_POSSIBLE, FONT_DIM)
            dat(ws1, row, 6, k["healthy"],    FILL_POSSIBLE, FONT_DIM)
            dat(ws1, row, 7, sources_str,     FILL_SOURCE,   FONT_GREEN)
            dat(ws1, row, 8, missing_opt,     FILL_POSSIBLE, FONT_DIM)
            dat(ws1, row, 9, config_str,      FILL_POSSIBLE, FONT_DIM)
            ws1.row_dimensions[row].height = 40
            row += 1

        for k in partial:
            sources_str = "\n".join(k.get("sources", [])) or "—"
            missing_str = ", ".join(k.get("missing", [])) or "—"
            config_str  = "\n".join(k.get("config_suggestions", [])) or "—"
            dat(ws1, row, 1, "⚠️ Partial",   FILL_PARTIAL, FONT_BOLD,   "center")
            dat(ws1, row, 2, k["name"],        FILL_PARTIAL, FONT_BOLD)
            dat(ws1, row, 3, k["category"],    FILL_PARTIAL, FONT_NORMAL, "center")
            dat(ws1, row, 4, k["priority"],    FILL_PARTIAL, FONT_NORMAL, "center")
            dat(ws1, row, 5, k["formula"],     FILL_PARTIAL, FONT_DIM)
            dat(ws1, row, 6, k["healthy"],     FILL_PARTIAL, FONT_DIM)
            dat(ws1, row, 7, sources_str,      FILL_SOURCE,  FONT_GREEN)
            dat(ws1, row, 8, missing_str,      FILL_PARTIAL, FONT_RED)
            dat(ws1, row, 9, config_str,       FILL_CONFIG,  FONT_ORANGE)
            ws1.row_dimensions[row].height = 50
            row += 1

        for k in not_possible:
            missing_str = ", ".join(k.get("missing", [])) or "—"
            config_str  = "\n".join(k.get("config_suggestions", [])) or "—"
            dat(ws1, row, 1, "❌ Missing",    FILL_NOPE, FONT_BOLD,   "center")
            dat(ws1, row, 2, k["name"],        FILL_NOPE, FONT_BOLD)
            dat(ws1, row, 3, k["category"],    FILL_NOPE, FONT_NORMAL, "center")
            dat(ws1, row, 4, k["priority"],    FILL_NOPE, FONT_NORMAL, "center")
            dat(ws1, row, 5, k["formula"],     FILL_NOPE, FONT_DIM)
            dat(ws1, row, 6, k["healthy"],     FILL_NOPE, FONT_DIM)
            dat(ws1, row, 7, "—",              FILL_NOPE, FONT_DIM)
            dat(ws1, row, 8, missing_str,      FILL_NOPE, FONT_RED)
            dat(ws1, row, 9, config_str,       FILL_CONFIG, FONT_ORANGE)
            ws1.row_dimensions[row].height = 50
            row += 1

    ws1.column_dimensions["A"].width = 14
    ws1.column_dimensions["B"].width = 35
    ws1.column_dimensions["C"].width = 16
    ws1.column_dimensions["D"].width = 12
    ws1.column_dimensions["E"].width = 40
    ws1.column_dimensions["F"].width = 25
    ws1.column_dimensions["G"].width = 45  # Source File → Column
    ws1.column_dimensions["H"].width = 28  # Missing
    ws1.column_dimensions["I"].width = 50  # Config Action

    # ── SHEET 2 — Config Guide ───────────────────────────────
    # NEW SHEET — Exactly kya add karna hai config mein
    ws2          = wb.create_sheet("Config Guide")
    ws2.merge_cells("A1:E1")
    ws2["A1"].value     = "Config Action Guide — Kya Add Karna Hai"
    ws2["A1"].font      = FONT_TITLE
    ws2["A1"].alignment = Alignment(horizontal="center")
    ws2.row_dimensions[1].height = 30

    ws2.merge_cells("A2:E2")
    ws2["A2"].value = (
        "Yeh sheet batati hai ki kaunse KPIs ke liye "
        "config.json aur column_aliases.json mein kya add karna hai"
    )
    ws2["A2"].font      = FONT_DIM
    ws2["A2"].alignment = Alignment(horizontal="center")

    hdr(ws2, 3, 1, "KPI Name")
    hdr(ws2, 3, 2, "Status")
    hdr(ws2, 3, 3, "Missing Column")
    hdr(ws2, 3, 4, "column_aliases.json mein add karo")
    hdr(ws2, 3, 5, "config.json mein add karo")
    ws2.row_dimensions[3].height = 22

    row = 4
    for k in results["partial"] + results["not_possible"]:
        for missing_col in k.get("missing", []):
            status_fill = FILL_PARTIAL if k["status"] == "partial" else FILL_NOPE
            status_text = "⚠️ Partial" if k["status"] == "partial" else "❌ Missing"

            # column_aliases suggestion
            aliases_sug = (
                f'"{missing_col}": [\n'
                f'  "{missing_col}",\n'
                f'  "add your column name here"\n'
                f']'
            )
            # config.json suggestion
            config_sug = (
                f'"column_mapping": {{\n'
                f'  "{missing_col}": "Your Actual Column Name"\n'
                f'}}'
            )

            dat(ws2, row, 1, k["name"],      status_fill, FONT_BOLD)
            dat(ws2, row, 2, status_text,    status_fill, FONT_NORMAL, "center")
            dat(ws2, row, 3, missing_col,    status_fill, FONT_RED)
            dat(ws2, row, 4, aliases_sug,    FILL_CONFIG, FONT_DIM)
            dat(ws2, row, 5, config_sug,     FILL_CONFIG, FONT_DIM)
            ws2.row_dimensions[row].height = 55
            row += 1

    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 22
    ws2.column_dimensions["D"].width = 40
    ws2.column_dimensions["E"].width = 40

    # ── SHEET 3 — Summary ────────────────────────────────────
    ws3 = wb.create_sheet("Summary")
    total      = len(KPI_DEFINITIONS)
    possible_n = len(results["possible"])
    partial_n  = len(results["partial"])
    nope_n     = len(results["not_possible"])

    ws3.merge_cells("A1:D1")
    ws3["A1"].value     = "KPI Summary"
    ws3["A1"].font      = FONT_TITLE
    ws3["A1"].alignment = Alignment(horizontal="center")
    ws3.row_dimensions[1].height = 30

    summary_data = [
        ("✅ Possible",     possible_n, total, "C8E6C9"),
        ("⚠️ Partial",      partial_n,  total, "FFF9C4"),
        ("❌ Not possible", nope_n,     total, "FFCDD2"),
    ]
    row = 3
    for label, count, tot, color in summary_data:
        fill = PatternFill("solid", fgColor=color)
        pct  = round(count / tot * 100, 1) if tot > 0 else 0
        for ci, val in enumerate(
                [label, count, f"out of {tot}", f"{pct}%"], 1):
            c = ws3.cell(row=row, column=ci, value=val)
            c.fill      = fill
            c.font      = Font(bold=True, size=12 if ci == 2 else 10)
            c.alignment = Alignment(horizontal="center",
                                    vertical="center")
            c.border    = thin
        ws3.row_dimensions[row].height = 28
        row += 1

    # Category breakdown
    row += 1
    for ci, h in enumerate(
            ["Category", "✅ Possible", "⚠️ Partial", "❌ Missing"], 1):
        hdr(ws3, row, ci, h)
    row += 1

    categories = get_all_categories()
    for cat in categories:
        p = len([k for k in results["possible"]     if k["category"] == cat])
        w = len([k for k in results["partial"]      if k["category"] == cat])
        n = len([k for k in results["not_possible"] if k["category"] == cat])
        dat(ws3, row, 1, cat, font=FONT_BOLD)
        dat(ws3, row, 2, p,
            fill=FILL_POSSIBLE if p > 0 else FILL_WHITE, align="center")
        dat(ws3, row, 3, w,
            fill=FILL_PARTIAL  if w > 0 else FILL_WHITE, align="center")
        dat(ws3, row, 4, n,
            fill=FILL_NOPE     if n > 0 else FILL_WHITE, align="center")
        ws3.row_dimensions[row].height = 22
        row += 1

    ws3.column_dimensions["A"].width = 28
    ws3.column_dimensions["B"].width = 16
    ws3.column_dimensions["C"].width = 16
    ws3.column_dimensions["D"].width = 16

    # ── SHEET 4 — Column Mapping ─────────────────────────────
    ws4 = wb.create_sheet("Column Mapping")
    ws4.merge_cells("A1:D1")
    ws4["A1"].value     = "Column Mapping — File columns → Standard names"
    ws4["A1"].font      = FONT_TITLE
    ws4["A1"].alignment = Alignment(horizontal="center")
    ws4.row_dimensions[1].height = 28

    for ci, h in enumerate(
            ["File Name", "Raw Column", "Standard Name", "Matched via"], 1):
        hdr(ws4, 2, ci, h)

    row = 3
    for fname, raw_cols in file_col_map.items():
        for raw in raw_cols:
            std         = resolve_column(raw)
            matched_via = "exact" if raw == std else "alias"
            fill        = FILL_WHITE if matched_via == "exact" \
                          else PatternFill("solid", fgColor="E8F5E9")
            dat(ws4, row, 1, fname,       fill=fill, font=FONT_DIM)
            dat(ws4, row, 2, raw,         fill=fill)
            dat(ws4, row, 3, std,         fill=fill, font=FONT_BOLD)
            dat(ws4, row, 4, matched_via, fill=fill,
                font=FONT_DIM, align="center")
            ws4.row_dimensions[row].height = 18
            row += 1

    ws4.column_dimensions["A"].width = 35
    ws4.column_dimensions["B"].width = 30
    ws4.column_dimensions["C"].width = 25
    ws4.column_dimensions["D"].width = 14

    # Save
    report_path = output_dir / "kpi_report.xlsx"
    wb.save(report_path)
    return report_path


# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="KPI Identifier — files scan karke possible KPIs batao"
    )
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    parser.add_argument("--files", "-f", nargs="+", default=None,
                        help="Specific files to scan")
    args = parser.parse_args()

    client_dir = CLIENTS_DIR / args.client
    fixed_dir  = client_dir / "output" / "fixed"
    output_dir = client_dir / "output"

    if not client_dir.exists():
        console.print(
            f"[red]Client folder nahi mila: {client_dir}[/red]")
        return

    console.print()
    console.print(Panel(
        f"[bold cyan]KPI Identifier — Enhanced[/bold cyan]\n"
        f"[dim]Client : {args.client}[/dim]\n"
        f"[dim]Input  → clients/{args.client}/output/fixed/[/dim]\n"
        f"[dim]Output → clients/{args.client}/output/kpi_report.xlsx[/dim]\n\n"
        f"[dim]NEW: Har KPI ke liye source file + config guide bhi milega[/dim]",
        border_style="cyan",
        padding=(1, 2),
    ))

    # Files decide karo
    if args.files:
        files = args.files
    else:
        files  = [str(f) for f in fixed_dir.glob("*.xlsx")]
        files += [str(f) for f in fixed_dir.glob("*.csv")]

    if not files:
        console.print(
            f"[red]Koi file nahi mili {fixed_dir} mein[/red]\n"
            "[dim]Pehle excel_highlighter.py → excel_fixer.py chalao.[/dim]"
        )
        return

    console.print(f"[dim]{len(files)} file(s) mili:[/dim]")
    for f in files:
        console.print(f"  [cyan]→[/cyan] {Path(f).name}")

    # Step 1: Columns extract
    console.print("\n[bold]Columns extract kar raha hun...[/bold]")
    file_col_map = {}
    for filepath in files:
        cols  = extract_columns_from_file(filepath)
        fname = Path(filepath).name
        file_col_map[fname] = cols
        console.print(
            f"  [green]✓[/green] [cyan]{fname}[/cyan] → "
            f"[dim]{len(cols)} columns[/dim]"
        )

    # Step 2: Resolve columns
    all_raw = []
    for cols in file_col_map.values():
        all_raw.extend(cols)
    resolved_map = resolve_all_columns(list(set(all_raw)))

    # Step 3: Source map banao — NEW
    source_map = build_source_map(file_col_map)
    available_standard = set(resolved_map.values())

    console.print(
        f"\n  [dim]{len(all_raw)} raw columns → "
        f"{len(available_standard)} unique standard columns[/dim]"
    )

    # Step 4: KPI checks
    console.print("\n[bold]KPIs check kar raha hun...[/bold]")
    results = run_all_kpi_checks(available_standard, source_map)

    console.print(
        f"  [green]✅ Possible: {len(results['possible'])}[/green]  "
        f"[yellow]⚠️  Partial: {len(results['partial'])}[/yellow]  "
        f"[red]❌ Not possible: {len(results['not_possible'])}[/red]"
    )

    # Step 5: Terminal output
    print_results(results, file_col_map, source_map)

    # Step 6: Report save
    report_path = save_report(
        results, file_col_map, source_map, resolved_map, output_dir)

    console.print(
        f"\n[bold green]Report saved →[/bold green] {report_path}\n"
        f"\n[dim]Next step:[/dim] "
        f"[green]python config_generator.py --client {args.client}[/green]"
    )


if __name__ == "__main__":
    main()