"""
run.py  —  saas_intake/ ka MASTER ENTRY POINT

Ek command se poora flow chalao:
  1. excel_highlighter.py  — issues highlight karo
  2. excel_fixer.py        — data fix karo
  3. kpi_identifier.py     — possible KPIs identify karo
  4. config_generator.py   — client config.json banao

Usage:
  python run.py --client technova

Folder structure expected:
  clients/
    technova/
      input/          ← Excel files yahan honi chahiye
      output/         ← Auto-banta hai
"""

import sys
import argparse
from pathlib import Path
from datetime import datetime

# ── Rich imports ──────────────────────────────────────────────
from rich.console import Console
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, TextColumn
from rich import box
from rich.table import Table

console = Console()

# ── Paths ─────────────────────────────────────────────────────
ROOT_DIR    = Path(__file__).parent
CLIENTS_DIR = ROOT_DIR / "clients"


# ═══════════════════════════════════════════════════════════════
# STEP RUNNER — ek step chalao, result lo
# ═══════════════════════════════════════════════════════════════

def run_step(step_num: int, total: int, label: str, func) -> bool:
    """
    Ek step chalao.
    Returns True = success, False = failed
    """
    console.print(
        f"\n  [dim][{step_num}/{total}][/dim] "
        f"[bold]{label}[/bold] ..."
    )

    try:
        result = func()
        if result is False:
            console.print(f"  [red]❌  {label} — failed[/red]")
            return False
        console.print(f"  [green]✅  {label} — done[/green]")
        return True

    except SystemExit:
        console.print(f"  [red]❌  {label} — exited[/red]")
        return False

    except Exception as e:
        console.print(f"  [red]❌  {label} — error: {e}[/red]")
        import traceback
        console.print(f"  [dim]{traceback.format_exc()}[/dim]")
        return False


# ═══════════════════════════════════════════════════════════════
# VALIDATION — client folder aur input files check karo
# ═══════════════════════════════════════════════════════════════

def validate_client(client_name: str) -> bool:
    """
    Client folder aur input files exist karti hain?
    """
    client_dir = CLIENTS_DIR / client_name
    input_dir  = client_dir / "input"

    if not client_dir.exists():
        console.print(f"\n  [red]❌  Client folder nahi mila:[/red] {client_dir}")
        console.print(f"  [dim]Banao: clients/{client_name}/input/[/dim]")
        console.print(f"  [dim]Aur usme Excel files daalo.[/dim]")
        return False

    if not input_dir.exists():
        console.print(f"\n  [red]❌  Input folder nahi mila:[/red] {input_dir}")
        console.print(f"  [dim]Banao: clients/{client_name}/input/[/dim]")
        return False

    files = (
        list(input_dir.glob("*.xlsx")) +
        list(input_dir.glob("*.xls"))  +
        list(input_dir.glob("*.csv"))
    )

    if not files:
        console.print(
            f"\n  [red]❌  clients/{client_name}/input/ mein koi file nahi![/red]"
        )
        console.print(f"  [dim]Excel files input/ folder mein daalo.[/dim]")
        return False

    console.print(f"\n  [dim]{len(files)} file(s) mili input/ mein:[/dim]")
    for f in files:
        console.print(f"    [cyan]→[/cyan] {f.name}")

    return True


# ═══════════════════════════════════════════════════════════════
# MAIN FLOW
# ═══════════════════════════════════════════════════════════════

def run_pipeline(client_name: str) -> bool:
    """
    Poora pipeline chalao — ek ke baad ek.
    Koi step fail ho toh rok do.
    """
    total_steps = 4

    # ── Step 1: Excel Highlighter ──────────────────────────
    def step_highlight():
        from excel_highlighter import highlight_file
        client_dir      = CLIENTS_DIR / client_name
        input_dir       = client_dir / "input"
        highlighted_dir = client_dir / "output" / "highlighted"
        highlighted_dir.mkdir(parents=True, exist_ok=True)

        files = (
            list(input_dir.glob("*.xlsx")) +
            list(input_dir.glob("*.xls"))  +
            list(input_dir.glob("*.csv"))
        )

        for f in files:
            result = highlight_file(str(f), highlighted_dir)
            if not result:
                return False
        return True

    # ── Step 2: Excel Fixer ────────────────────────────────
    def step_fix():
        from excel_fixer import fix_file
        client_dir      = CLIENTS_DIR / client_name
        highlighted_dir = client_dir / "output" / "highlighted"
        fixed_dir       = client_dir / "output" / "fixed"
        fixed_dir.mkdir(parents=True, exist_ok=True)

        files = list(highlighted_dir.glob("highlighted_*.xlsx"))

        if not files:
            console.print(
                "  [yellow]⚠️   Koi highlighted file nahi mili — step skip[/yellow]"
            )
            return True

        for f in files:
            result = fix_file(str(f), fixed_dir)
            if not result:
                return False
        return True

    # ── Step 3: KPI Identifier ─────────────────────────────
    def step_kpi():
        from kpi_identifier import (
            extract_columns_from_file,
            resolve_all_columns,
            run_all_kpi_checks,
            print_results,
            save_report,
        )

        client_dir = CLIENTS_DIR / client_name
        fixed_dir  = client_dir / "output" / "fixed"
        output_dir = client_dir / "output"

        files = (
            list(fixed_dir.glob("*.xlsx")) +
            list(fixed_dir.glob("*.csv"))
        )

        if not files:
            console.print(
                "  [yellow]⚠️   Koi fixed file nahi mili — step skip[/yellow]"
            )
            return True

        file_col_map = {}
        all_raw_cols = []

        for filepath in files:
            cols  = extract_columns_from_file(str(filepath))
            fname = filepath.name
            file_col_map[fname] = cols
            all_raw_cols.extend(cols)

        resolved_map       = resolve_all_columns(list(set(all_raw_cols)))
        available_standard = set(resolved_map.values())
        results            = run_all_kpi_checks(available_standard)

        possible = len(results["possible"])
        partial  = len(results["partial"])
        nope     = len(results["not_possible"])

        console.print(
            f"  [dim]KPIs: "
            f"[green]{possible} possible[/green]  "
            f"[yellow]{partial} partial[/yellow]  "
            f"[red]{nope} missing[/red][/dim]"
        )

        save_report(results, file_col_map, resolved_map, output_dir)
        return True

    # ── Step 4: Config Generator ───────────────────────────
    def step_config():
        from config_generator import generate_config
        config = generate_config(client_name=client_name)
        return config is not None

    # ── Pipeline execute karo ─────────────────────────────
    steps = [
        (1, "Highlighting issues",  step_highlight),
        (2, "Fixing data",          step_fix),
        (3, "Identifying KPIs",     step_kpi),
        (4, "Generating config",    step_config),
    ]

    failed_at = None
    for num, label, func in steps:
        success = run_step(num, total_steps, label, func)
        if not success:
            failed_at = label
            break

    return failed_at is None, failed_at


# ═══════════════════════════════════════════════════════════════
# FINAL SUMMARY PRINT
# ═══════════════════════════════════════════════════════════════

def print_final_summary(client_name: str, success: bool,
                        failed_at: str, start_time: datetime):
    elapsed = (datetime.now() - start_time).seconds
    client_dir = CLIENTS_DIR / client_name

    console.print()

    if success:
        console.print(Panel(
            f"[bold green]Pipeline complete![/bold green]\n\n"
            f"  Client     : [cyan]{client_name}[/cyan]\n"
            f"  Time taken : {elapsed}s\n\n"
            f"  [bold]Output files:[/bold]\n"
            f"  [dim]clients/{client_name}/output/highlighted/[/dim]  ← highlighted Excel\n"
            f"  [dim]clients/{client_name}/output/fixed/[/dim]         ← fixed Excel\n"
            f"  [dim]clients/{client_name}/output/kpi_report.xlsx[/dim] ← KPI report\n"
            f"  [dim]clients/{client_name}/config.json[/dim]            ← client config",
            border_style="green",
            padding=(1, 2),
        ))
    else:
        console.print(Panel(
            f"[bold red]Pipeline failed![/bold red]\n\n"
            f"  Client   : [cyan]{client_name}[/cyan]\n"
            f"  Failed at: [red]{failed_at}[/red]\n\n"
            f"  [dim]Upar ka error dekho aur fix karo.[/dim]",
            border_style="red",
            padding=(1, 2),
        ))


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="SAAS Intake — ek command se poora pipeline chalao"
    )
    parser.add_argument(
        "--client", "-c", required=True,
        help="Client name (e.g. technova)"
    )
    args = parser.parse_args()

    start_time = datetime.now()

    console.print()
    console.print(Panel(
        f"[bold cyan]SAAS INTAKE PIPELINE[/bold cyan]\n"
        f"[dim]Client  : {args.client}[/dim]\n"
        f"[dim]Started : {start_time.strftime('%d %b %Y %I:%M %p')}[/dim]\n\n"
        f"[dim]Steps:[/dim]\n"
        f"[dim]  1. Excel Highlighter  — issues mark karo[/dim]\n"
        f"[dim]  2. Excel Fixer        — data fix karo[/dim]\n"
        f"[dim]  3. KPI Identifier     — possible KPIs nikalo[/dim]\n"
        f"[dim]  4. Config Generator   — config.json banao[/dim]",
        border_style="cyan",
        padding=(1, 2),
    ))

    # Validate
    if not validate_client(args.client):
        sys.exit(1)

    # Run pipeline
    success, failed_at = run_pipeline(args.client)

    # Final summary
    print_final_summary(args.client, success, failed_at, start_time)

    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()