"""
kpi_definitions.py  —  saas_intake/ folder mein jaayegi

Kaam:
  - Saare SaaS KPIs define karta hai
  - Har KPI ke liye:
      name        — display name
      category    — Revenue / Customer / Retention / Financial / Growth / Unit Economics / Expenses
      required    — columns jo ZAROOR chahiye (list of lists = OR logic)
                    e.g. [["mrr"], ["revenue","month"]] matlab mrr OR (revenue+month) dono chalega
      optional    — columns jo ho toh better hai, na ho toh bhi chalega
      formula     — human readable formula string
      description — kya measure karta hai
      healthy     — healthy range (string)
      priority    — "core" / "important" / "advanced"

  Import karke use karo:
    from kpi_definitions import KPI_DEFINITIONS, get_kpi_by_category
"""

KPI_DEFINITIONS = [

    # ══════════════════════════════════════════════════════
    # CATEGORY 1 — REVENUE METRICS
    # ══════════════════════════════════════════════════════

    {
        "id":          "mrr",
        "name":        "MRR — Monthly Recurring Revenue",
        "category":    "Revenue",
        "required":    [["mrr"], ["revenue", "month"]],
        "optional":    ["plan", "status"],
        "formula":     "Sum of all active subscription revenue per month",
        "description": "Har mahine kitna recurring revenue aa raha hai",
        "healthy":     "Growing 5-10% MoM",
        "priority":    "core",
    },
    {
        "id":          "arr",
        "name":        "ARR — Annual Recurring Revenue",
        "category":    "Revenue",
        "required":    [["mrr"], ["arr"]],
        "optional":    [],
        "formula":     "MRR × 12",
        "description": "Saalaana recurring revenue projection",
        "healthy":     "Growing 100%+ YoY (early stage)",
        "priority":    "core",
    },
    {
        "id":          "new_mrr",
        "name":        "New MRR",
        "category":    "Revenue",
        "required":    [["signup_date", "mrr"], ["new_mrr"]],
        "optional":    ["month"],
        "formula":     "Sum of MRR from customers who signed up this month",
        "description": "Naye customers se aaya revenue",
        "healthy":     "Increasing trend",
        "priority":    "core",
    },
    {
        "id":          "churned_mrr",
        "name":        "Churned MRR",
        "category":    "Revenue",
        "required":    [["churn_date", "mrr"], ["churned_mrr"]],
        "optional":    [],
        "formula":     "Sum of MRR from customers who churned this month",
        "description": "Churned customers se gaya hua revenue",
        "healthy":     "< 1% of total MRR per month",
        "priority":    "core",
    },
    {
        "id":          "expansion_mrr",
        "name":        "Expansion MRR",
        "category":    "Revenue",
        "required":    [["expansion_mrr"], ["plan", "mrr", "signup_date"]],
        "optional":    [],
        "formula":     "MRR gained from upgrades / upsells",
        "description": "Existing customers ne plan upgrade karke diya revenue",
        "healthy":     "Should offset churned MRR",
        "priority":    "important",
    },
    {
        "id":          "net_new_mrr",
        "name":        "Net New MRR",
        "category":    "Revenue",
        "required":    [["new_mrr", "churned_mrr"]],
        "optional":    ["expansion_mrr"],
        "formula":     "New MRR + Expansion MRR − Churned MRR − Contraction MRR",
        "description": "Is mahine net kitna MRR badha",
        "healthy":     "Positive aur growing",
        "priority":    "core",
    },
    {
        "id":          "total_revenue",
        "name":        "Total Revenue",
        "category":    "Revenue",
        "required":    [["revenue"], ["total_revenue"], ["mrr"]],
        "optional":    ["month"],
        "formula":     "Sum of all revenue (recurring + one-time + professional services)",
        "description": "Kul revenue — saari sources se",
        "healthy":     "Growing consistently",
        "priority":    "core",
    },
    {
        "id":          "mom_growth",
        "name":        "Revenue Growth Rate (MoM)",
        "category":    "Revenue",
        "required":    [["mrr", "month"], ["revenue", "month"]],
        "optional":    [],
        "formula":     "(This month MRR − Last month MRR) / Last month MRR × 100",
        "description": "Mahine dar mahine revenue kitna badha",
        "healthy":     "5-10% MoM (early stage 15-20%)",
        "priority":    "core",
    },
    {
        "id":          "yoy_growth",
        "name":        "Revenue Growth Rate (YoY)",
        "category":    "Revenue",
        "required":    [["mrr", "month"]],
        "optional":    [],
        "formula":     "(This year ARR − Last year ARR) / Last year ARR × 100",
        "description": "Saal dar saal revenue growth",
        "healthy":     "100%+ YoY (early stage), 30%+ (growth stage)",
        "priority":    "important",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 2 — CUSTOMER METRICS
    # ══════════════════════════════════════════════════════

    {
        "id":          "total_customers",
        "name":        "Total Active Customers",
        "category":    "Customer",
        "required":    [["status"], ["signup_date"], ["customer_id"]],
        "optional":    ["churn_date"],
        "formula":     "Count of customers where status = Active",
        "description": "Abhi kitne active customers hain",
        "healthy":     "Growing MoM",
        "priority":    "core",
    },
    {
        "id":          "new_customers",
        "name":        "New Customers (MoM)",
        "category":    "Customer",
        "required":    [["signup_date"], ["new_customers"]],
        "optional":    ["plan", "source"],
        "formula":     "Count of customers signed up this month",
        "description": "Is mahine kitne naye customers aaye",
        "healthy":     "Growing trend",
        "priority":    "core",
    },
    {
        "id":          "churned_customers",
        "name":        "Churned Customers",
        "category":    "Customer",
        "required":    [["churn_date"], ["status"]],
        "optional":    [],
        "formula":     "Count of customers who churned this month",
        "description": "Is mahine kitne customers gaye",
        "healthy":     "Decreasing trend",
        "priority":    "core",
    },
    {
        "id":          "churn_rate",
        "name":        "Customer Churn Rate",
        "category":    "Customer",
        "required":    [["churn_date"], ["status"]],
        "optional":    ["signup_date"],
        "formula":     "Churned customers / Beginning customers × 100",
        "description": "Kitne % customers har mahine chod rahe hain",
        "healthy":     "< 2% monthly (< 5% = critical)",
        "priority":    "core",
    },
    {
        "id":          "customer_growth_rate",
        "name":        "Customer Growth Rate",
        "category":    "Customer",
        "required":    [["signup_date", "month"]],
        "optional":    ["churn_date"],
        "formula":     "(End customers − Beg customers) / Beg customers × 100",
        "description": "Customer base kitni tezi se badh rahi hai",
        "healthy":     "5%+ MoM",
        "priority":    "important",
    },
    {
        "id":          "ltv",
        "name":        "LTV — Customer Lifetime Value",
        "category":    "Customer",
        "required":    [["mrr", "churn_date"], ["mrr", "status"]],
        "optional":    [],
        "formula":     "Avg MRR per customer × Gross Margin % / Monthly Churn Rate",
        "description": "Ek customer apni poori life mein average kitna revenue deta hai",
        "healthy":     "LTV > 3× CAC",
        "priority":    "core",
    },
    {
        "id":          "cac",
        "name":        "CAC — Customer Acquisition Cost",
        "category":    "Customer",
        "required":    [["amount", "category", "signup_date"]],
        "optional":    ["source"],
        "formula":     "Total Sales+Marketing spend / New customers acquired",
        "description": "Ek naya customer lane mein kitna kharch hota hai",
        "healthy":     "< LTV/3",
        "priority":    "core",
    },
    {
        "id":          "ltv_cac",
        "name":        "LTV : CAC Ratio",
        "category":    "Customer",
        "required":    [["mrr", "churn_date", "amount", "category"]],
        "optional":    [],
        "formula":     "LTV / CAC",
        "description": "Customer se milne wala value vs usse lane ka cost",
        "healthy":     "3:1 healthy, 5:1+ excellent, <1:1 danger",
        "priority":    "core",
    },
    {
        "id":          "cac_payback",
        "name":        "CAC Payback Period",
        "category":    "Customer",
        "required":    [["mrr", "amount", "category", "signup_date"]],
        "optional":    [],
        "formula":     "CAC / (Avg MRR per customer × Gross Margin %)",
        "description": "CAC recover karne mein kitne mahine lagte hain",
        "healthy":     "< 12 months excellent, < 18 months healthy",
        "priority":    "core",
    },
    {
        "id":          "nps",
        "name":        "NPS — Net Promoter Score",
        "category":    "Customer",
        "required":    [["nps_score"], ["healthscore"]],
        "optional":    [],
        "formula":     "% Promoters (9-10) − % Detractors (0-6)",
        "description": "Customer satisfaction aur loyalty measure",
        "healthy":     "> 50 excellent, > 30 good, < 0 bad",
        "priority":    "important",
    },
    {
        "id":          "customer_health",
        "name":        "Avg Customer Health Score",
        "category":    "Customer",
        "required":    [["healthscore"], ["nps_score"]],
        "optional":    [],
        "formula":     "Average of all customer health scores",
        "description": "Overall customer satisfaction ka snapshot",
        "healthy":     "> 70 / 100",
        "priority":    "important",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 3 — REVENUE RETENTION
    # ══════════════════════════════════════════════════════

    {
        "id":          "grr",
        "name":        "GRR — Gross Revenue Retention",
        "category":    "Retention",
        "required":    [["mrr", "churn_date"], ["mrr", "churned_mrr"]],
        "optional":    [],
        "formula":     "(Beg MRR − Churned MRR − Contraction MRR) / Beg MRR × 100",
        "description": "Expansion se pehle kitna revenue retain hua",
        "healthy":     "> 85% healthy, > 90% excellent",
        "priority":    "core",
    },
    {
        "id":          "nrr",
        "name":        "NRR — Net Revenue Retention",
        "category":    "Retention",
        "required":    [["mrr", "churn_date", "expansion_mrr"],
                        ["mrr", "churned_mrr", "expansion_mrr"]],
        "optional":    [],
        "formula":     "(Beg MRR + Expansion − Churned − Contraction) / Beg MRR × 100",
        "description": "Existing customers se kitna revenue retain + grow hua",
        "healthy":     "> 100% healthy (expansion offsets churn), > 120% excellent",
        "priority":    "core",
    },
    {
        "id":          "logo_retention",
        "name":        "Logo Retention Rate",
        "category":    "Retention",
        "required":    [["signup_date", "churn_date"]],
        "optional":    [],
        "formula":     "(Beg customers − Churned customers) / Beg customers × 100",
        "description": "Kitne % customers retain hue (revenue ignore karke)",
        "healthy":     "> 90% excellent",
        "priority":    "important",
    },
    {
        "id":          "revenue_churn_rate",
        "name":        "Revenue Churn Rate",
        "category":    "Retention",
        "required":    [["churned_mrr", "mrr"],
                        ["churn_date", "mrr"]],
        "optional":    [],
        "formula":     "Churned MRR / Beginning MRR × 100",
        "description": "Kitna % revenue churn ho raha hai monthly",
        "healthy":     "< 1% monthly excellent, < 2% healthy",
        "priority":    "important",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 4 — FINANCIAL HEALTH
    # ══════════════════════════════════════════════════════

    {
        "id":          "gross_profit",
        "name":        "Gross Profit",
        "category":    "Financial",
        "required":    [["revenue", "amount", "category"]],
        "optional":    [],
        "formula":     "Total Revenue − Cost of Goods Sold (COGS)",
        "description": "Direct costs hatane ke baad ka profit",
        "healthy":     "Positive aur growing",
        "priority":    "core",
    },
    {
        "id":          "gross_margin",
        "name":        "Gross Margin %",
        "category":    "Financial",
        "required":    [["revenue", "amount", "category"]],
        "optional":    [],
        "formula":     "Gross Profit / Revenue × 100",
        "description": "Har rupee revenue mein se COGS hatane ke baad kitna bachta hai",
        "healthy":     "> 70% healthy, > 80% excellent (SaaS)",
        "priority":    "core",
    },
    {
        "id":          "opex",
        "name":        "Total OpEx",
        "category":    "Financial",
        "required":    [["amount", "category"]],
        "optional":    ["month"],
        "formula":     "Sum of all operating expenses",
        "description": "Kul operations kharcha",
        "healthy":     "< Revenue (path to profitability)",
        "priority":    "core",
    },
    {
        "id":          "ebitda",
        "name":        "EBITDA",
        "category":    "Financial",
        "required":    [["revenue", "amount", "category"]],
        "optional":    [],
        "formula":     "Revenue − OpEx (excluding interest, tax, depreciation)",
        "description": "Core operations se profitability",
        "healthy":     "Positive = profitable operations",
        "priority":    "important",
    },
    {
        "id":          "net_profit",
        "name":        "Net Profit / Loss",
        "category":    "Financial",
        "required":    [["revenue", "amount"]],
        "optional":    ["category", "month"],
        "formula":     "Total Revenue − Total Expenses",
        "description": "Bottom line — sab kuch hatane ke baad kya bacha",
        "healthy":     "Positive (profitable) ya controlled negative (growth stage)",
        "priority":    "core",
    },
    {
        "id":          "net_margin",
        "name":        "Net Margin %",
        "category":    "Financial",
        "required":    [["revenue", "amount"]],
        "optional":    [],
        "formula":     "Net Profit / Revenue × 100",
        "description": "Har rupee revenue mein se kitna net profit hai",
        "healthy":     "> 10% healthy, > 20% excellent",
        "priority":    "core",
    },
    {
        "id":          "burn_rate",
        "name":        "Burn Rate",
        "category":    "Financial",
        "required":    [["cash_outflow_operations"],
                        ["amount", "month"]],
        "optional":    [],
        "formula":     "Monthly cash outflow (total expenses)",
        "description": "Har mahine kitna cash khatam ho raha hai",
        "healthy":     "Controlled — should have 12+ months runway",
        "priority":    "core",
    },
    {
        "id":          "runway",
        "name":        "Runway (months)",
        "category":    "Financial",
        "required":    [["closing_cash_balance", "amount"],
                        ["closing_cash_balance", "cash_outflow_operations"]],
        "optional":    [],
        "formula":     "Cash in bank / Monthly burn rate",
        "description": "Bina naya funding ke kitne mahine chal sakte hain",
        "healthy":     "> 18 months safe, > 12 months ok, < 6 months critical",
        "priority":    "core",
    },
    {
        "id":          "cash_burn_multiple",
        "name":        "Cash Burn Multiple",
        "category":    "Financial",
        "required":    [["amount", "month", "mrr"]],
        "optional":    [],
        "formula":     "Net Burn / Net New ARR",
        "description": "Ek rupee ARR paane ke liye kitna burn hua",
        "healthy":     "< 1x excellent, < 1.5x good, > 2x concerning",
        "priority":    "important",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 5 — GROWTH & EFFICIENCY
    # ══════════════════════════════════════════════════════

    {
        "id":          "rule_of_40",
        "name":        "Rule of 40",
        "category":    "Growth",
        "required":    [["mrr", "month", "amount"]],
        "optional":    [],
        "formula":     "Revenue Growth Rate % + Net Profit Margin %",
        "description": "Growth aur profitability ka combined health score",
        "healthy":     "> 40 healthy, > 60 excellent",
        "priority":    "core",
    },
    {
        "id":          "magic_number",
        "name":        "Magic Number",
        "category":    "Growth",
        "required":    [["mrr", "month", "amount", "category"]],
        "optional":    [],
        "formula":     "Net New ARR / Sales+Marketing spend (previous quarter)",
        "description": "Sales efficiency — kitna spend se kitna ARR aaya",
        "healthy":     "> 0.75 good, > 1.0 excellent",
        "priority":    "important",
    },
    {
        "id":          "quick_ratio",
        "name":        "SaaS Quick Ratio",
        "category":    "Growth",
        "required":    [["new_mrr", "churned_mrr"],
                        ["signup_date", "churn_date", "mrr"]],
        "optional":    ["expansion_mrr"],
        "formula":     "(New MRR + Expansion MRR) / (Churned MRR + Contraction MRR)",
        "description": "Growth quality — kitne efficiently grow kar rahe ho",
        "healthy":     "> 4 excellent, > 1 ok, < 1 shrinking",
        "priority":    "core",
    },
    {
        "id":          "arr_per_employee",
        "name":        "ARR per Employee",
        "category":    "Growth",
        "required":    [["mrr", "employee_count"],
                        ["mrr", "emp_id"]],
        "optional":    [],
        "formula":     "ARR / Total headcount",
        "description": "Team efficiency — har employee kitna ARR generate kar raha hai",
        "healthy":     "> ₹50L per employee (India), $100K+ (global)",
        "priority":    "important",
    },
    {
        "id":          "revenue_per_employee",
        "name":        "Revenue per Employee",
        "category":    "Growth",
        "required":    [["revenue", "emp_id"],
                        ["total_revenue", "employee_count"]],
        "optional":    [],
        "formula":     "Total Revenue / Total headcount",
        "description": "Overall team productivity metric",
        "healthy":     "Growing YoY",
        "priority":    "important",
    },
    {
        "id":          "sales_efficiency",
        "name":        "Sales Efficiency Ratio",
        "category":    "Growth",
        "required":    [["revenue", "amount", "category"]],
        "optional":    [],
        "formula":     "Gross Profit / (Sales + Marketing expenses)",
        "description": "Sales investment pe return",
        "healthy":     "> 1.0 excellent",
        "priority":    "advanced",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 6 — UNIT ECONOMICS
    # ══════════════════════════════════════════════════════

    {
        "id":          "arpu",
        "name":        "ARPU — Avg Revenue Per User",
        "category":    "Unit Economics",
        "required":    [["mrr", "customer_id"],
                        ["mrr", "status"]],
        "optional":    [],
        "formula":     "Total MRR / Active customer count",
        "description": "Average mein har customer se kitna revenue aa raha hai",
        "healthy":     "Growing (upsells working)",
        "priority":    "core",
    },
    {
        "id":          "arpa",
        "name":        "ARPA — Avg Revenue Per Account",
        "category":    "Unit Economics",
        "required":    [["mrr", "customer_id"]],
        "optional":    [],
        "formula":     "Total MRR / Total active accounts",
        "description": "ARPU ka account-level version",
        "healthy":     "Growing trend",
        "priority":    "important",
    },
    {
        "id":          "acv",
        "name":        "ACV — Annual Contract Value",
        "category":    "Unit Economics",
        "required":    [["contract_value"]],
        "optional":    ["signup_date", "churn_date"],
        "formula":     "Total contract value / Contract duration in years",
        "description": "Ek contract saalaana average kitne ka hai",
        "healthy":     "Increasing (bigger deals close ho rahe hain)",
        "priority":    "important",
    },
    {
        "id":          "tcv",
        "name":        "TCV — Total Contract Value",
        "category":    "Unit Economics",
        "required":    [["contract_value"]],
        "optional":    [],
        "formula":     "Sum of full contract values",
        "description": "Poore contract period ka total value",
        "healthy":     "Growing",
        "priority":    "advanced",
    },
    {
        "id":          "revenue_by_plan",
        "name":        "Revenue by Plan / Tier",
        "category":    "Unit Economics",
        "required":    [["plan", "mrr"]],
        "optional":    ["status"],
        "formula":     "MRR grouped by Starter / Growth / Pro",
        "description": "Kaun se plan se kitna revenue aa raha hai",
        "healthy":     "Higher tier plans dominating",
        "priority":    "core",
    },
    {
        "id":          "revenue_by_channel",
        "name":        "Revenue by Channel",
        "category":    "Unit Economics",
        "required":    [["source", "mrr"]],
        "optional":    [],
        "formula":     "MRR grouped by acquisition channel",
        "description": "Kaun se channel se aaye customers zyada revenue de rahe hain",
        "healthy":     "Diverse channels",
        "priority":    "important",
    },

    # ══════════════════════════════════════════════════════
    # CATEGORY 7 — EXPENSE BREAKDOWN
    # ══════════════════════════════════════════════════════

    {
        "id":          "sm_spend_pct",
        "name":        "Sales & Marketing Spend %",
        "category":    "Expenses",
        "required":    [["amount", "category", "revenue"]],
        "optional":    ["month"],
        "formula":     "S&M expenses / Revenue × 100",
        "description": "Revenue ka kitna % sales+marketing pe ja raha hai",
        "healthy":     "20-40% revenue (growth stage)",
        "priority":    "core",
    },
    {
        "id":          "rd_spend_pct",
        "name":        "R&D / Tech Spend %",
        "category":    "Expenses",
        "required":    [["amount", "category", "revenue"]],
        "optional":    [],
        "formula":     "Tech+Dev expenses / Revenue × 100",
        "description": "Product development pe kitna invest ho raha hai",
        "healthy":     "15-25% revenue",
        "priority":    "important",
    },
    {
        "id":          "ga_spend_pct",
        "name":        "G&A Spend %",
        "category":    "Expenses",
        "required":    [["amount", "category", "revenue"]],
        "optional":    [],
        "formula":     "Admin+Office expenses / Revenue × 100",
        "description": "Overhead kitna hai",
        "healthy":     "< 15% revenue",
        "priority":    "important",
    },
    {
        "id":          "headcount_cost_pct",
        "name":        "Headcount Cost %",
        "category":    "Expenses",
        "required":    [["amount", "category", "revenue"]],
        "optional":    [],
        "formula":     "Total salary expenses / Revenue × 100",
        "description": "People cost kitna % hai revenue ka",
        "healthy":     "40-60% revenue (SaaS)",
        "priority":    "important",
    },
    {
        "id":          "expense_by_category",
        "name":        "Expense by Category",
        "category":    "Expenses",
        "required":    [["amount", "category"]],
        "optional":    ["month", "vendor"],
        "formula":     "Group all expenses by category",
        "description": "Paise kahan ja rahe hain — complete breakdown",
        "healthy":     "No single category > 40% of total",
        "priority":    "core",
    },
]


# ══════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════

def get_kpi_by_category(category: str) -> list:
    """Ek category ke saare KPIs lo"""
    return [k for k in KPI_DEFINITIONS if k["category"] == category]


def get_kpi_by_priority(priority: str) -> list:
    """Ek priority ke saare KPIs lo: 'core' / 'important' / 'advanced'"""
    return [k for k in KPI_DEFINITIONS if k["priority"] == priority]


def get_kpi_by_id(kpi_id: str) -> dict:
    """ID se ek KPI lo"""
    return next((k for k in KPI_DEFINITIONS if k["id"] == kpi_id), None)


def get_all_categories() -> list:
    """Saari unique categories lo"""
    seen = []
    for k in KPI_DEFINITIONS:
        if k["category"] not in seen:
            seen.append(k["category"])
    return seen


def get_all_required_columns() -> set:
    """
    Saare KPIs ke saare required columns ka flat set —
    kpi_identifier.py mein use hoga file scan ke liye
    """
    cols = set()
    for kpi in KPI_DEFINITIONS:
        for req_group in kpi["required"]:
            for col in req_group:
                cols.add(col.lower())
    return cols


if __name__ == "__main__":
    # Quick test — saare KPIs print karo
    from rich.console import Console
    from rich.table import Table
    from rich import box

    console = Console()

    table = Table(
        title=f"SaaS KPI Definitions — Total: {len(KPI_DEFINITIONS)}",
        box=box.ROUNDED,
        header_style="bold white on dark_blue",
    )
    table.add_column("ID",          style="cyan",   min_width=20)
    table.add_column("Category",    style="yellow", min_width=15)
    table.add_column("Priority",    style="green",  min_width=10)
    table.add_column("Required Columns", style="dim", min_width=35)

    for kpi in KPI_DEFINITIONS:
        req_str = " OR ".join(
            "+".join(grp) for grp in kpi["required"]
        )
        priority_color = {
            "core":      "[green]core[/green]",
            "important": "[yellow]important[/yellow]",
            "advanced":  "[red]advanced[/red]",
        }.get(kpi["priority"], kpi["priority"])

        table.add_row(
            kpi["id"],
            kpi["category"],
            priority_color,
            req_str,
        )

    console.print(table)
    console.print(f"\n[dim]Categories: {get_all_categories()}[/dim]")
    console.print(f"[dim]Unique columns needed: {len(get_all_required_columns())}[/dim]\n")