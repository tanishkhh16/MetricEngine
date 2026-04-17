"""
excel_fixer.py  —  saas_intake/ folder mein jaayegi

Kaam:
  - clients/{client}/output/highlighted/ se files lo
  - Har column ke liye rows dekho — numeric hai ya text?
  - Rules apply karo:
      Text column   + blank / N/A / TBD / suspicious  → "Unknown"
      Numeric column + kuch bhi                        → touch nahi (as-is)
  - clients/{client}/output/fixed/ mein fixed file save karo
  - Terminal mein summary print karo

Usage:
  python excel_fixer.py --client technova
  python excel_fixer.py --client technova --file clients/technova/output/highlighted/highlighted_revenue.xlsx
"""

import re
import argparse
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich import box

# ── Paths ──────────────────────────────────────────────────────
ROOT_DIR     = Path(__file__).parent
CLIENTS_DIR  = ROOT_DIR / "clients"

console = Console()

# ── Colors ─────────────────────────────────────────────────────
FILL_FIXED  = PatternFill("solid", fgColor="E8F5E9")  # Light green — fixed cell
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")  # Normal
FILL_GREEN  = PatternFill("solid", fgColor="C8E6C9")  # Header

# ── Suspicious values — same as highlighter ───────────────────
SUSPICIOUS = {
    "tbd", "n/a", "na", "nil", "none", "null", "?", "??", "???",
    "pending", "to be filled", "to be updated", "tbf", "tbu",
    "check", "verify", "recheck", "unknown", "not known",
    "not available", "not applicable", "not filled",
    "enter here", "fill here", "update", "todo", "-", "--", "---",
    "xxx", "xxxx", "test", "dummy", "sample", "temp", "temporary",
    "hold", "on hold", "wip", "work in progress", "incomplete",
    "missing", "not sure", "ask", "confirm", "see above", "same",
    "same as above", "address on file", "as discussed",
}

REPLACE_WITH = "Unknown"


# ══════════════════════════════════════════════════════════════════
# COLUMN TYPE DETECTOR
# ══════════════════════════════════════════════════════════════════

def detect_column_type(ws, col_idx: int, header_row: int,
                       sample_size: int = 50) -> str:
    """
    Poori file scan karo (max 50 non-blank rows) — numeric hai ya text?

    Logic:
      - Blank aur suspicious values SKIP karo — yeh type decide nahi karte
      - Baaki actual values mein se number convert karne ki koshish karo
      - Ek bhi number convert hua → "numeric"
      - Koi bhi number convert nahi hua → "text"

    Returns: "numeric" ya "text"
    """
    numeric_count = 0
    text_count    = 0
    scanned       = 0

    for row_idx in range(header_row + 1, ws.max_row + 1):

        if scanned >= sample_size:
            break

        val = ws.cell(row=row_idx, column=col_idx).value

        # Blank skip — yeh type decide nahi karta
        if val is None:
            continue
        s = str(val).strip()
        if s in ("", "nan", "None"):
            continue

        # Suspicious skip — yeh bhi type decide nahi karta
        if s.lower() in SUSPICIOUS:
            continue

        scanned += 1

        # Number convert karne ki koshish
        cleaned = re.sub(r"[₹$£€,\s]", "", s)
        cleaned = re.sub(r"(?i)^(rs\.?|inr|usd)", "", cleaned).strip()
        cleaned = re.sub(r"/-$", "", cleaned).strip()
        cleaned = re.sub(r"(?i)[kK]$", "", cleaned).strip()
        cleaned = re.sub(r"(?i)[lL]$", "", cleaned).strip()
        cleaned = re.sub(r"[%]$", "", cleaned).strip()

        try:
            float(cleaned)
            numeric_count += 1
        except ValueError:
            text_count += 1

    # Koi actual data nahi mila — text maano
    if scanned == 0:
        return "text"

    # Ek bhi number mila → numeric column hai
    return "numeric" if numeric_count > 0 else "text"


# ══════════════════════════════════════════════════════════════════
# VALUE CHECKS
# ══════════════════════════════════════════════════════════════════

def is_blank(val) -> bool:
    if val is None:
        return True
    return str(val).strip() in ("", "nan", "None")


def needs_fix(val) -> bool:
    """
    Blank hai ya suspicious hai — fix karna chahiye?
    """
    if is_blank(val):
        return True
    return str(val).strip().lower() in SUSPICIOUS


# ══════════════════════════════════════════════════════════════════
# HEADER ROW DETECTOR — same as highlighter
# ══════════════════════════════════════════════════════════════════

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


# ══════════════════════════════════════════════════════════════════
# FIX ONE FILE
# ══════════════════════════════════════════════════════════════════

def fix_file(filepath: str, fixed_dir: Path = None) -> dict:
    path = Path(filepath)
    if not path.exists():
        console.print(f"[red]File nahi mili: {filepath}[/red]")
        return {}
    if fixed_dir is None:
        fixed_dir = ROOT_DIR / "output" / "fixed"
    fixed_dir.mkdir(parents=True, exist_ok=True)

    console.print(f"\n[bold cyan]Loading:[/bold cyan] {path.name}")
    wb = load_workbook(filepath)

    summary = {
        "file":    path.name,
        "fixed":   0,
        "skipped": 0,
        "sheets":  {}
    }

    for sheet_name in wb.sheetnames:

        # Issues Summary sheet skip karo
        if sheet_name == "Issues Summary":
            continue

        ws = wb[sheet_name]
        console.print(f"  [dim]Sheet:[/dim] [yellow]{sheet_name}[/yellow] "
                      f"[dim]({ws.max_row}r × {ws.max_column}c)[/dim]")

        header_row = find_header_row(ws)

        # ── Step 1: Har column ka type detect karo ────────────
        col_types = {}
        for col_idx in range(1, ws.max_column + 1):
            col_type = detect_column_type(ws, col_idx, header_row)
            col_name = str(
                ws.cell(row=header_row, column=col_idx).value or ""
            ).strip()
            col_types[col_idx] = col_type

            # Terminal pe show karo
            icon = "🔢" if col_type == "numeric" else "🔤"
            console.print(
                f"    {icon} [dim]Col {col_idx:>2}[/dim] "
                f"[cyan]{col_name:<25}[/cyan] → [bold]{col_type}[/bold]"
            )

        # ── Step 2: Header row green + bold rakho ─────────────
        for c in range(1, ws.max_column + 1):
            ws.cell(row=header_row, column=c).fill = FILL_GREEN
            ws.cell(row=header_row, column=c).font = Font(bold=True)

        # ── Step 3: Har data cell fix karo ────────────────────
        s_fixed   = 0
        s_skipped = 0

        for row_idx in range(1, ws.max_row + 1):
            if row_idx == header_row:
                continue

            # Bilkul blank row skip
            if not any(
                ws.cell(row=row_idx, column=c).value is not None
                for c in range(1, ws.max_column + 1)
            ):
                continue

            for col_idx in range(1, ws.max_column + 1):
                cell     = ws.cell(row=row_idx, column=col_idx)
                val      = cell.value
                col_type = col_types.get(col_idx, "text")

                if not needs_fix(val):
                    # Normal value — touch nahi
                    continue

                if col_type == "numeric":
                    # Numeric column — bilkul touch nahi, as-is rehne do
                    s_skipped += 1

                else:
                    # Text column — "Unknown" se replace karo
                    cell.value = REPLACE_WITH
                    cell.fill  = FILL_FIXED
                    cell.font  = Font(italic=True, color="2E7D32")
                    s_fixed   += 1

        summary["sheets"][sheet_name] = {
            "fixed":   s_fixed,
            "skipped": s_skipped,
        }
        summary["fixed"]   += s_fixed
        summary["skipped"] += s_skipped

        console.print(
            f"\n  [green]✓[/green] "
            f"[green]Fixed (text): {s_fixed}[/green]  "
            f"[yellow]Skipped (numeric): {s_skipped}[/yellow]"
        )

    # ── Save to output/fixed/ ──────────────────────────────────
    # "highlighted_" prefix hatao, "fixed_" lagao
    stem     = path.stem.replace("highlighted_", "")
    out_name = f"fixed_{stem}.xlsx"
    out_path = fixed_dir / out_name
    wb.save(out_path)
    console.print(f"\n  [bold green]Saved →[/bold green] {out_path}")
    return summary


# ══════════════════════════════════════════════════════════════════
# TERMINAL SUMMARY
# ══════════════════════════════════════════════════════════════════

def print_summary(all_summaries: list):
    console.print()

    table = Table(
        title="Excel Fixer — Results",
        box=box.ROUNDED,
        header_style="bold white on dark_green",
    )
    table.add_column("File",                   style="cyan",   min_width=30)
    table.add_column("Text Fixed → Unknown",   style="green",  justify="right")
    table.add_column("Numeric Skipped",        style="yellow", justify="right")

    t_fixed = t_skipped = 0
    for s in all_summaries:
        t_fixed   += s["fixed"]
        t_skipped += s["skipped"]
        table.add_row(
            s["file"],
            str(s["fixed"]),
            str(s["skipped"]),
        )

    table.add_section()
    table.add_row(
        "[bold]TOTAL[/bold]",
        f"[bold green]{t_fixed}[/bold green]",
        f"[bold yellow]{t_skipped}[/bold yellow]",
    )
    console.print(table)
    console.print()

    console.print(Panel(
        "[bold]Kya hua:[/bold]\n"
        "  [green]Fixed[/green]   → Text columns mein blank/TBD/N/A = \"Unknown\" ho gaya\n"
        "  [yellow]Skipped[/yellow] → Numeric columns mein kuch nahi badla (as-is)\n\n"
        "[bold]Next Step:[/bold]\n"
        "  [green]python kpi_identifier.py --client {name}[/green]",
        title="Summary",
        border_style="green",
        padding=(1, 2),
    ))


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="Excel Fixer")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    parser.add_argument("--file", "-f", default=None,
                        help="Specific file (default: clients/{name}/output/highlighted/)")
    args = parser.parse_args()

    # Client paths
    client_dir      = CLIENTS_DIR / args.client
    highlighted_dir = client_dir / "output" / "highlighted"
    fixed_dir       = client_dir / "output" / "fixed"

    if not client_dir.exists():
        console.print(f"[red]Client folder nahi mila: {client_dir}[/red]")
        return

    console.print()
    console.print(Panel(
        f"[bold green]Excel Fixer[/bold green]\n"
        f"[dim]Client  : {args.client}[/dim]\n"
        f"[dim]Input   → clients/{args.client}/output/highlighted/[/dim]\n"
        f"[dim]Output  → clients/{args.client}/output/fixed/[/dim]\n"
        "[dim]Text columns → blank/suspicious = \"Unknown\"[/dim]\n"
        "[dim]Numeric columns → kuch nahi badlega[/dim]",
        border_style="green", padding=(1, 2),
    ))

    if args.file:
        files = [args.file]
    else:
        files = [str(f) for f in highlighted_dir.glob("highlighted_*.xlsx")]

    if not files:
        console.print(
            f"[red]Koi highlighted file nahi mili clients/{args.client}/output/highlighted/ mein![/red]\n"
            "[dim]Pehle excel_highlighter.py chalao.[/dim]"
        )
        return

    console.print(f"[dim]{len(files)} file(s) mili:[/dim]")
    for f in files:
        console.print(f"  [cyan]→[/cyan] {Path(f).name}")

    all_summaries = [s for f in files if (s := fix_file(f, fixed_dir))]
    if all_summaries:
        print_summary(all_summaries)


if __name__ == "__main__":
    main()