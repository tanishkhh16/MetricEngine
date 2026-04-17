"""
excel_highlighter.py  —  saas_intake/ folder mein jaayegi

Kaam:
  - clients/{client}/input/ se files lo
  - Har cell scan karo
  - Issues highlight karo color se:
      RED    — Bilkul blank / empty cell
      ORANGE — Suspicious values (TBD, N/A, ?, pending...)
      YELLOW — Wrong format (2.9L, Rs 500, #VALUE!, march-24...)
      BLUE   — Duplicate rows
      GREEN  — Header row (reference ke liye)
  - clients/{client}/output/highlighted/ mein save karo
  - Terminal mein summary print karo

Usage:
  python excel_highlighter.py --client technova
  python excel_highlighter.py --client technova --file clients/technova/input/revenue.xlsx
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

# ── Fill colors ────────────────────────────────────────────────
FILL_RED    = PatternFill("solid", fgColor="FFCDD2")  # Blank
FILL_ORANGE = PatternFill("solid", fgColor="FFE0B2")  # Suspicious
FILL_YELLOW = PatternFill("solid", fgColor="FFF9C4")  # Wrong format
FILL_BLUE   = PatternFill("solid", fgColor="BBDEFB")  # Duplicate
FILL_GREEN  = PatternFill("solid", fgColor="C8E6C9")  # Header
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")  # Normal

# ── Suspicious values ──────────────────────────────────────────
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

# ── Wrong format patterns ──────────────────────────────────────
WRONG_FORMAT_PATTERNS = [
    (r"^\d+(\.\d+)?[kK]$",               "Number shorthand (89K)"),
    (r"^\d+(\.\d+)?[lL]$",               "Number shorthand (2.9L)"),
    (r"^Rs\.?\s*\d",                      "Currency prefix (Rs. 500)"),
    (r"^₹[\d,]+",                         "Currency symbol (₹500)"),
    (r"^INR\s*\d",                        "Currency prefix (INR 500)"),
    (r"^\(\d[\d,\.]*\)$",                "Accounting negative ((1500))"),
    (r"#(VALUE|REF|DIV/0|NAME|N/A)!",    "Excel formula error"),
    (r"^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$","Date wrong format (DD/MM/YY)"),
    (r"^[A-Za-z]{3}[-\s]\d{2}$",         "Date wrong format (Mar-24)"),
    (r"^\d+\.\d+\.\d+$",                 "Date wrong format (DD.MM.YYYY)"),
    (r"^[a-zA-Z]+ \d{1,2} \d{4}$",      "Date wrong format (Apr 1 2024)"),
    (r"^\d{1,2}[A-Za-z]{3}\d{2,4}$",    "Date wrong format (15Apr24)"),
    (r"^[a-zA-Z]+-\d{2,4}$",             "Date wrong format (march-24)"),
    (r"^\d+/-$",                          "Amount format (5000/-)"),
    (r"^~\d",                             "Approximate value (~500)"),
    (r"(?i)^approx",                      "Approximate value (approx 500)"),
    (r"^See sheet",                       "Reference to another sheet"),
]

DATE_COLUMN_HINTS = [
    "date", "dob", "joining", "start", "end", "signup", "churn",
    "created", "updated", "modified", "birth", "expiry", "renewal",
    "invoice", "payment", "due", "entry",
]

NUMBER_COLUMN_HINTS = [
    "amount", "revenue", "salary", "mrr", "arr", "cost", "price",
    "rate", "fee", "tax", "gst", "total", "net", "gross", "value",
    "budget", "spend", "expense", "income", "profit", "loss",
    "balance", "charge", "discount", "target", "quantity", "qty",
    "units", "count", "orders", "avg", "average",
]


# ══════════════════════════════════════════════════════════════════
# DETECTION FUNCTIONS
# ══════════════════════════════════════════════════════════════════

def is_blank(val) -> bool:
    if val is None:
        return True
    return str(val).strip() in ("", "nan")


def is_suspicious(val) -> bool:
    if is_blank(val):
        return False
    return str(val).strip().lower() in SUSPICIOUS


def is_wrong_format(val, col_name: str = "") -> bool:
    if is_blank(val) or is_suspicious(val):
        return False

    s       = str(val).strip()
    col_low = col_name.lower()
    is_date = any(h in col_low for h in DATE_COLUMN_HINTS)
    is_num  = any(h in col_low for h in NUMBER_COLUMN_HINTS)

    for pattern, reason in WRONG_FORMAT_PATTERNS:
        # Formula errors + shorthand — saare columns
        if "formula error" in reason or "shorthand" in reason or "Currency" in reason or "prefix" in reason or "symbol" in reason:
            if re.search(pattern, s):
                return True
        # Date/number format — sirf relevant columns
        elif is_date or is_num:
            if re.search(pattern, s):
                return True

    return False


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
        strings = sum(1 for v in row_vals if not re.match(r"^[\d\.,\-\+]+$", v))
        unique  = len(set(v.lower() for v in row_vals))
        score   = (strings / total) * 0.6 + (unique / total) * 0.4
        if score > best_score:
            best_score, best_row = score, i
    return best_row


def find_duplicate_rows(ws, header_row: int) -> set:
    seen, dupes = {}, set()
    for i in range(header_row + 1, ws.max_row + 1):
        row = tuple(
            str(ws.cell(row=i, column=c).value).strip().lower()
            for c in range(1, ws.max_column + 1)
        )
        if all(v in ("none", "", "nan") for v in row):
            continue
        if row in seen:
            dupes.add(i)
            dupes.add(seen[row])
        else:
            seen[row] = i
    return dupes


# ══════════════════════════════════════════════════════════════════
# ISSUES SUMMARY SHEET
# ══════════════════════════════════════════════════════════════════

def add_legend_sheet(wb, summary: dict, filename: str):
    if "Issues Summary" in wb.sheetnames:
        del wb["Issues Summary"]
    ws = wb.create_sheet("Issues Summary", 0)

    ws["A1"] = f"Excel Health Report — {filename}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Generated: {datetime.now().strftime('%d %b %Y %I:%M %p')}"
    ws["A2"].font = Font(size=10, color="888888")
    ws.append([])

    ws.append(["COLOR", "LABEL", "MEANING", "", "COUNT"])
    for c in range(1, 6):
        ws.cell(row=ws.max_row, column=c).font = Font(bold=True)

    for fill, label, meaning, count in [
        (FILL_RED,    "RED",    "Blank / Empty — data fill karo",              summary.get("blank", 0)),
        (FILL_ORANGE, "ORANGE", "Suspicious — TBD/N/A/pending verify karo",    summary.get("suspicious", 0)),
        (FILL_YELLOW, "YELLOW", "Wrong format — date/number fix karo",          summary.get("wrong_format", 0)),
        (FILL_BLUE,   "BLUE",   "Duplicate row — ek rakhke baaki delete karo",  summary.get("duplicate_rows", 0)),
        (FILL_GREEN,  "GREEN",  "Header row — reference ke liye",               1),
    ]:
        r = ws.max_row + 1
        ws.cell(row=r, column=1, value="      ").fill = fill
        ws.cell(row=r, column=2, value=label).font   = Font(bold=True)
        ws.cell(row=r, column=3, value=meaning)
        ws.cell(row=r, column=5, value=count).font   = Font(bold=True)

    ws.append([])
    ws.append(["Sheet", "Total Rows", "Blank", "Suspicious", "Format Issues", "Dup Rows", "Total Issues"])
    hr = ws.max_row
    for c in range(1, 8):
        ws.cell(row=hr, column=c).font = Font(bold=True)
        ws.cell(row=hr, column=c).fill = PatternFill("solid", fgColor="E0E0E0")

    for sname, stats in summary.get("sheets", {}).items():
        ws.append([
            sname,
            stats.get("total_rows",     0),
            stats.get("blank",          0),
            stats.get("suspicious",     0),
            stats.get("wrong_format",   0),
            stats.get("duplicate_rows", 0),
            stats.get("total_issues",   0),
        ])

    ws.append([])
    total = summary.get("blank", 0) + summary.get("suspicious", 0) + summary.get("wrong_format", 0)
    ws.append(["TOTAL ISSUES:", "", "", "", "", "", total])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=ws.max_row, column=7).font = Font(bold=True, size=12, color="D32F2F")

    ws.append([])
    ws.append(["Next Step: Highlighted cells fix karo, phir excel_fixer.py chalao →  output/fixed/ mein clean file milegi."])
    ws.cell(row=ws.max_row, column=1).font = Font(italic=True, color="555555")

    for col, width in zip("ABCDEFG", [8, 12, 48, 5, 15, 12, 14]):
        ws.column_dimensions[col].width = width


# ══════════════════════════════════════════════════════════════════
# HIGHLIGHT ONE FILE
# ══════════════════════════════════════════════════════════════════

def highlight_file(filepath: str, highlighted_dir: Path = None) -> dict:
    path = Path(filepath)
    if not path.exists():
        console.print(f"[red]File nahi mili: {filepath}[/red]")
        return {}
    if highlighted_dir is None:
        highlighted_dir = ROOT_DIR / "output" / "highlighted"
    highlighted_dir.mkdir(parents=True, exist_ok=True)

    console.print(f"\n[bold cyan]Loading:[/bold cyan] {path.name}")
    wb = load_workbook(filepath)

    summary = {
        "file": path.name, "blank": 0, "suspicious": 0,
        "wrong_format": 0, "duplicate_rows": 0, "sheets": {}
    }

    for sheet_name in wb.sheetnames:
        if sheet_name == "Issues Summary":
            continue

        ws = wb[sheet_name]
        console.print(f"  [dim]Sheet:[/dim] [yellow]{sheet_name}[/yellow] "
                      f"[dim]({ws.max_row}r × {ws.max_column}c)[/dim]")

        header_row = find_header_row(ws)
        console.print(f"  [dim]Header: row {header_row}[/dim]")

        col_names = {
            c: str(ws.cell(row=header_row, column=c).value or "").strip()
            for c in range(1, ws.max_column + 1)
        }

        # Header → green + bold
        for c in range(1, ws.max_column + 1):
            ws.cell(row=header_row, column=c).fill = FILL_GREEN
            ws.cell(row=header_row, column=c).font = Font(bold=True)

        dup_rows = find_duplicate_rows(ws, header_row)
        s_blank = s_susp = s_fmt = 0

        for row_idx in range(1, ws.max_row + 1):
            if row_idx == header_row:
                continue
            # Blank row skip
            if not any(ws.cell(row=row_idx, column=c).value is not None
                       for c in range(1, ws.max_column + 1)):
                continue
            # Duplicate → full row blue
            if row_idx in dup_rows:
                for c in range(1, ws.max_column + 1):
                    ws.cell(row=row_idx, column=c).fill = FILL_BLUE
                continue
            # Cell by cell
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                val  = cell.value
                col  = col_names.get(col_idx, "")

                if is_blank(val):
                    cell.fill = FILL_RED
                    s_blank  += 1
                elif is_suspicious(val):
                    cell.fill = FILL_ORANGE
                    s_susp   += 1
                elif is_wrong_format(val, col):
                    cell.fill = FILL_YELLOW
                    s_fmt    += 1
                else:
                    cell.fill = FILL_WHITE

        # Freeze + auto-fit
        ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
        for c in range(1, ws.max_column + 1):
            max_len = max(
                (len(str(ws.cell(row=r, column=c).value or ""))
                 for r in range(1, min(ws.max_row + 1, 50))),
                default=10
            )
            ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 2, 10), 35)

        dup_count = len(dup_rows)
        summary["sheets"][sheet_name] = {
            "total_rows":     ws.max_row - header_row,
            "blank":          s_blank,
            "suspicious":     s_susp,
            "wrong_format":   s_fmt,
            "duplicate_rows": dup_count,
            "total_issues":   s_blank + s_susp + s_fmt + dup_count,
        }
        summary["blank"]          += s_blank
        summary["suspicious"]     += s_susp
        summary["wrong_format"]   += s_fmt
        summary["duplicate_rows"] += dup_count

        console.print(
            f"  [green]✓[/green] "
            f"[red]Blank:{s_blank}[/red]  "
            f"[yellow]Suspicious:{s_susp}[/yellow]  "
            f"[cyan]Format:{s_fmt}[/cyan]  "
            f"[blue]Dupes:{dup_count}[/blue]"
        )

    add_legend_sheet(wb, summary, path.name)

    out_path = highlighted_dir / f"highlighted_{path.stem}.xlsx"
    wb.save(out_path)
    console.print(f"\n  [bold green]Saved →[/bold green] {out_path}")
    return summary


# ══════════════════════════════════════════════════════════════════
# TERMINAL SUMMARY
# ══════════════════════════════════════════════════════════════════

def print_summary(all_summaries: list):
    console.print()
    table = Table(title="Excel Highlighter — Results",
                  box=box.ROUNDED, header_style="bold white on dark_blue")
    table.add_column("File",          style="cyan",   min_width=25)
    table.add_column("Blank",         style="red",    justify="right")
    table.add_column("Suspicious",    style="yellow", justify="right")
    table.add_column("Format Issues", style="cyan",   justify="right")
    table.add_column("Dup Rows",      style="blue",   justify="right")
    table.add_column("Total Issues",  style="bold",   justify="right")

    tb = ts = tf = td = ta = 0
    for s in all_summaries:
        total = s["blank"] + s["suspicious"] + s["wrong_format"] + s["duplicate_rows"]
        tb += s["blank"]; ts += s["suspicious"]
        tf += s["wrong_format"]; td += s["duplicate_rows"]; ta += total
        color = "green" if total == 0 else "yellow" if total < 20 else "red"
        table.add_row(s["file"], str(s["blank"]), str(s["suspicious"]),
                      str(s["wrong_format"]), str(s["duplicate_rows"]),
                      f"[{color}]{total}[/{color}]")

    table.add_section()
    table.add_row("[bold]TOTAL[/bold]",
                  f"[bold red]{tb}[/bold red]",
                  f"[bold yellow]{ts}[/bold yellow]",
                  f"[bold cyan]{tf}[/bold cyan]",
                  f"[bold blue]{td}[/bold blue]",
                  f"[bold]{ta}[/bold]")
    console.print(table)
    console.print()

    legend = Table(box=box.SIMPLE, show_header=False, padding=(0, 2))
    legend.add_column(width=3); legend.add_column(width=10); legend.add_column()
    legend.add_row("🔴", "[red]RED[/red]",          "Blank — data fill karo")
    legend.add_row("🟠", "[yellow]ORANGE[/yellow]", "Suspicious — TBD/N/A/pending")
    legend.add_row("🟡", "[cyan]YELLOW[/cyan]",     "Wrong format — fix karo")
    legend.add_row("🔵", "[blue]BLUE[/blue]",       "Duplicate row")
    legend.add_row("🟢", "[green]GREEN[/green]",    "Header row")
    console.print(Panel(legend, title="Color Legend", border_style="dim"))
    console.print()

    console.print(Panel(
        "[bold]Next Steps:[/bold]\n"
        "1. [cyan]clients/{name}/output/highlighted/[/cyan] mein file dekho\n"
        "2. Red + Orange cells — client se fill karwao\n"
        "3. Yellow cells — format fix karo\n"
        "4. Sab theek ho jaaye toh:\n"
        "   [green]python excel_fixer.py --client {name}[/green]",
        title="What to do next", border_style="green", padding=(1, 2),
    ))


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="Excel Highlighter")
    parser.add_argument("--client", "-c", required=True,
                        help="Client name (e.g. technova)")
    parser.add_argument("--file", "-f", default=None,
                        help="Specific file (default: clients/{name}/input/ ki saari files)")
    args = parser.parse_args()

    # Client paths
    client_dir      = CLIENTS_DIR / args.client
    input_dir       = client_dir / "input"
    highlighted_dir = client_dir / "output" / "highlighted"

    # Validate
    if not client_dir.exists():
        console.print(f"[red]Client folder nahi mila: {client_dir}[/red]")
        console.print(f"[dim]Pehle clients/{args.client}/input/ folder banao aur files daalo.[/dim]")
        return

    console.print()
    console.print(Panel(
        f"[bold cyan]Excel Highlighter[/bold cyan]\n"
        f"[dim]Client : {args.client}[/dim]\n"
        f"[dim]Input  → clients/{args.client}/input/[/dim]\n"
        f"[dim]Output → clients/{args.client}/output/highlighted/[/dim]",
        border_style="cyan", padding=(1, 2),
    ))

    if args.file:
        files = [args.file]
    else:
        files  = [str(f) for f in input_dir.glob("*.xlsx")
                  if not f.name.startswith("highlighted_")]
        files += [str(f) for f in input_dir.glob("*.xls")
                  if not f.name.startswith("highlighted_")]
        files += [str(f) for f in input_dir.glob("*.csv")]

    if not files:
        console.print(f"[red]Koi file nahi mili clients/{args.client}/input/ mein![/red]\n"
                      "[dim]Excel files input/ mein daalo aur dobara chalao.[/dim]")
        return

    console.print(f"[dim]{len(files)} file(s) mili:[/dim]")
    for f in files:
        console.print(f"  [cyan]→[/cyan] {Path(f).name}")

    all_summaries = [s for f in files
                     if (s := highlight_file(f, highlighted_dir))]
    if all_summaries:
        print_summary(all_summaries)


if __name__ == "__main__":
    main()