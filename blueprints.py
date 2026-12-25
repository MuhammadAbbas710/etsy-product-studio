"""Offline blueprint generator (used when Gemini is unavailable) and feature derivation.

The fallback is *composed* from reusable modules (finance, business, tasks, habits & goals) according
to keywords in the user's prompt, so different requests still produce different worksheet sets.
Everything here emits the same JSON blueprint format that Gemini produces.
"""
from __future__ import annotations

import random
import re
from datetime import date, timedelta

from design import PRESETS, match_preset


def _iso(y: int, m: int, d: int) -> str:
    return f"{y:04d}-{m:02d}-{d:02d}"


def _sheet(name: str, type_: str, description: str = "", **kw) -> dict:
    base = {"name": name, "type": type_, "description": description}
    base.update(kw)
    return base


def _col(name: str, kind: str = "text", **kw) -> dict:
    return {"name": name, "kind": kind, **kw}


MONTH_CHART = {"type": "column"}


# ----------------------------------------------------------------------------- modules


def _finance() -> dict:
    y = date.today().year
    groc = [352, 371, 389, 364, 402, 380, 395, 377, 410, 386, 421, 438]
    rows = []
    for m in range(1, 13):
        rows += [[_iso(y, m, 1), "Income", "Salary", "Monthly salary", 3200],
                 [_iso(y, m, 3), "Expense", "Housing", "Rent", 1200],
                 [_iso(y, m, 12), "Expense", "Groceries", "Weekly shopping", groc[m - 1]]]
    extras = {3: ("Health", "Dental check-up", 140), 6: ("Entertainment", "Concert tickets", 180),
              9: ("Transport", "Car service", 260), 12: ("Dining Out", "Holiday dinner", 210)}
    for m, (cat, desc, amt) in extras.items():
        rows.append([_iso(y, m, 20), "Expense", cat, desc, amt])
    rows.sort(key=lambda r: r[0])
    cats = ["Salary", "Freelance", "Housing", "Groceries", "Transport", "Utilities", "Dining Out", "Health", "Entertainment", "Savings", "Other"]
    budgets = [None, None, 14400, 4800, 2400, 2000, 1800, 1500, 1800, 3000, 1200]
    return {
        "lists": {"Transaction Type": ["Income", "Expense"], "Categories": cats},
        "sheets": [
            _sheet("Transactions", "table", "Log every income and expense. Pick the type and category from the dropdowns.",
                   columns=[_col("Date", "date"), _col("Type", list="Transaction Type", cf="status"),
                            _col("Category", list="Categories"), _col("Description", width=30),
                            _col("Amount", "currency"),
                            _col("Month", "integer", formula="=MONTH([Date])", width=9)],
                   sample_rows=rows[:40], rows=300),
            _sheet("Monthly Summary", "summary", "Income, expenses and savings for each month - calculated automatically.",
                   label_header="Month", row_labels="months", total_row=True,
                   columns=[_col("Income", "currency", formula='=SUMIFS({Transactions.Amount},{Transactions.Month},{idx},{Transactions.Type},"Income")', total="sum"),
                            _col("Expenses", "currency", formula='=SUMIFS({Transactions.Amount},{Transactions.Month},{idx},{Transactions.Type},"Expense")', total="sum"),
                            _col("Net", "currency", formula="=[Income]-[Expenses]", total="sum", cf="posneg"),
                            _col("Savings Rate", "percent", formula="=IFERROR([Net]/[Income],0)", total="=IFERROR([Net]/[Income],0)", cf="progress")]),
            _sheet("Category Summary", "summary", "See where your money goes and compare spending with your yearly budget (edit the yellow budget cells).",
                   label_header="Category", label_list="Categories", total_row=True,
                   columns=[_col("Spent", "currency", formula='=SUMIFS({Transactions.Amount},{Transactions.Category},{label},{Transactions.Type},"Expense")', total="sum", cf="databar"),
                            _col("Yearly Budget", "currency", values=budgets, total="sum"),
                            _col("Remaining", "currency", formula='=IF([Yearly Budget]="","",[Yearly Budget]-[Spent])', cf="posneg"),
                            _col("Used", "percent", formula='=IF([Yearly Budget]="","",IFERROR([Spent]/[Yearly Budget],0))', cf="progress")]),
        ],
        "kpis": [
            {"label": "Total Income", "formula": "={Monthly Summary.Income@total}", "kind": "currency", "note": "all months"},
            {"label": "Total Expenses", "formula": "={Monthly Summary.Expenses@total}", "kind": "currency", "note": "all months"},
            {"label": "Net Savings", "formula": "={Monthly Summary.Net@total}", "kind": "currency", "note": "income minus expenses"},
            {"label": "Savings Rate", "formula": "={Monthly Summary.Savings Rate@total}", "kind": "percent", "note": "of income"},
        ],
        "charts": [
            {"type": "column", "title": "Income vs Expenses by Month", "sheet": "Monthly Summary", "series": ["Income", "Expenses"]},
            {"type": "doughnut", "title": "Spending by Category", "sheet": "Category Summary", "series": ["Spent"]},
            {"type": "line", "title": "Net Savings Trend", "sheet": "Monthly Summary", "series": ["Net"]},
        ],
        "steps": ["Open Transactions and enter each income or expense (yellow cells).",
                  "Check Monthly Summary and Category Summary - they update by themselves.",
                  "Set your yearly budgets on Category Summary, then watch the Dashboard."],
    }


def _business() -> dict:
    y = date.today().year
    products = {"Handmade Candle": 24, "Soy Wax Melts": 12, "Gift Set": 45, "Reed Diffuser": 32, "Custom Order": 60}
    plist = list(products)
    customers = ["Emma R.", "Liam K.", "Olivia T.", "Noah P.", "Ava S.", "Lucas M.", "Mia D.", "Ethan W."]
    orders = []
    n = 1000
    for m in range(1, 13):
        for k, day in enumerate((5, 19)):
            n += 1
            p = plist[(m * 2 + k) % 5]
            status = "Paid"
            if m == 4 and k == 1:
                status = "Refunded"
            if m == 12 and k == 1:
                status = "Pending"
            orders.append([_iso(y, m, day), f"#{n}", customers[(m + k) % 8], p, 2 + (m + k) % 5, products[p], status])
    exp = []
    for m in range(1, 13):
        exp.append([_iso(y, m, 2), "Wax & Supplies Co.", "Supplies", 70 + (m * 17) % 60])
        exp.append([_iso(y, m, 15), "Postal Service", "Shipping", 20 + (m * 11) % 25])
    return {
        "lists": {"Products": plist, "Order Status": ["Paid", "Pending", "Refunded"],
                  "Expense Categories": ["Supplies", "Shipping", "Marketing", "Fees", "Software", "Other"]},
        "sheets": [
            _sheet("Orders", "table", "Record each customer order. Revenue is calculated for you (refunds count as zero).",
                   columns=[_col("Date", "date"), _col("Order #", width=12), _col("Customer", width=18),
                            _col("Product", list="Products", width=20), _col("Qty", "integer"),
                            _col("Unit Price", "currency"), _col("Status", list="Order Status", cf="status"),
                            _col("Revenue", "currency", formula='=IF([Status]="Refunded",0,[Qty]*[Unit Price])'),
                            _col("Month", "integer", formula="=MONTH([Date])", width=9)],
                   sample_rows=orders, rows=400),
            _sheet("Expenses", "table", "Log business spending by category.",
                   columns=[_col("Date", "date"), _col("Vendor", width=24), _col("Category", list="Expense Categories"),
                            _col("Amount", "currency"), _col("Month", "integer", formula="=MONTH([Date])", width=9)],
                   sample_rows=exp, rows=300),
            _sheet("Inventory", "table", "Track stock. Units sold come from Orders, and low stock is flagged automatically.",
                   columns=[_col("Product", list="Products", width=22), _col("SKU", width=12), _col("In Stock", "integer"),
                            _col("Reorder Level", "integer"), _col("Unit Cost", "currency"),
                            _col("Units Sold", "integer", formula='=SUMIFS({Orders.Qty},{Orders.Product},[Product],{Orders.Status},"<>Refunded")'),
                            _col("Remaining", "integer", formula="=[In Stock]-[Units Sold]"),
                            _col("Stock Value", "currency", formula="=[Remaining]*[Unit Cost]"),
                            _col("Stock Status", formula='=IF([Remaining]<=[Reorder Level],"Reorder","OK")', cf="status")],
                   sample_rows=[["Handmade Candle", "CND-01", 60, 20, 8.5], ["Soy Wax Melts", "MLT-02", 90, 25, 3.2],
                                ["Gift Set", "GFT-03", 40, 35, 17], ["Reed Diffuser", "DIF-04", 45, 10, 11], ["Custom Order", "CST-05", 30, 10, 22]],
                   rows=100),
            _sheet("Monthly P&L", "summary", "Revenue, expenses and profit for every month.",
                   label_header="Month", row_labels="months", total_row=True,
                   columns=[_col("Revenue", "currency", formula="=SUMIFS({Orders.Revenue},{Orders.Month},{idx})", total="sum"),
                            _col("Expenses", "currency", formula="=SUMIFS({Expenses.Amount},{Expenses.Month},{idx})", total="sum"),
                            _col("Profit", "currency", formula="=[Revenue]-[Expenses]", total="sum", cf="posneg"),
                            _col("Margin", "percent", formula="=IFERROR([Profit]/[Revenue],0)", total="=IFERROR([Profit]/[Revenue],0)", cf="progress")]),
            _sheet("Product Sales", "summary", "Units and revenue per product.", label_header="Product", label_list="Products", total_row=True,
                   columns=[_col("Units", "integer", formula='=SUMIFS({Orders.Qty},{Orders.Product},{label},{Orders.Status},"<>Refunded")', total="sum"),
                            _col("Revenue", "currency", formula="=SUMIFS({Orders.Revenue},{Orders.Product},{label})", total="sum", cf="databar")]),
            _sheet("Expense Summary", "summary", "Spending by category.", label_header="Category", label_list="Expense Categories", total_row=True,
                   columns=[_col("Spent", "currency", formula="=SUMIFS({Expenses.Amount},{Expenses.Category},{label})", total="sum", cf="databar"),
                            _col("Share", "percent", formula="=IFERROR([Spent]/{Expense Summary.Spent@total},0)", total="sum")]),
        ],
        "kpis": [
            {"label": "Total Revenue", "formula": "={Monthly P&L.Revenue@total}", "kind": "currency", "note": "excl. refunds"},
            {"label": "Total Expenses", "formula": "={Monthly P&L.Expenses@total}", "kind": "currency", "note": "all categories"},
            {"label": "Net Profit", "formula": "={Monthly P&L.Profit@total}", "kind": "currency", "note": "revenue minus expenses"},
            {"label": "Profit Margin", "formula": "={Monthly P&L.Margin@total}", "kind": "percent", "note": "of revenue"},
            {"label": "Orders", "formula": "=COUNTA({Orders.Order #})", "kind": "integer", "note": "recorded"},
            {"label": "Items to Reorder", "formula": '=COUNTIF({Inventory.Stock Status},"Reorder")', "kind": "integer", "note": "low stock"},
        ],
        "charts": [
            {"type": "column", "title": "Revenue vs Expenses by Month", "sheet": "Monthly P&L", "series": ["Revenue", "Expenses"]},
            {"type": "line", "title": "Monthly Profit", "sheet": "Monthly P&L", "series": ["Profit"]},
            {"type": "bar", "title": "Revenue by Product", "sheet": "Product Sales", "series": ["Revenue"]},
            {"type": "doughnut", "title": "Expenses by Category", "sheet": "Expense Summary", "series": ["Spent"]},
        ],
        "steps": ["Add your orders on the Orders sheet and your costs on Expenses.",
                  "Fill in Inventory once - units sold and low-stock alerts calculate automatically.",
                  "Review Monthly P&L and the Dashboard for profit and margin."],
    }


def _tasks() -> dict:
    b = date.today()
    d = lambda off: (b + timedelta(days=off)).isoformat()
    rows = [
        ["Define project scope", "Website Launch", "Alex", "High", "Done", d(-40), d(-30), 1.0],
        ["Design homepage", "Website Launch", "Sam", "High", "Done", d(-28), d(-14), 1.0],
        ["Write product pages", "Website Launch", "Jordan", "Medium", "In Progress", d(-10), d(6), 0.6],
        ["Set up payment gateway", "Website Launch", "Alex", "High", "In Progress", d(-5), d(9), 0.4],
        ["Plan launch campaign", "Marketing Plan", "Taylor", "High", "In Progress", d(-12), d(-2), 0.7],
        ["Create social content", "Marketing Plan", "Sam", "Medium", "Not Started", d(3), d(18), 0.0],
        ["Email welcome series", "Marketing Plan", "Taylor", "Low", "Not Started", d(5), d(25), 0.0],
        ["Prototype v1", "Product Development", "Jordan", "High", "Done", d(-45), d(-20), 1.0],
        ["User testing round", "Product Development", "Alex", "Medium", "Blocked", d(-6), d(4), 0.25],
        ["Finalise packaging", "Product Development", "Sam", "Medium", "In Progress", d(-3), d(12), 0.5],
        ["Choose supplier", "Operations", "Taylor", "High", "Done", d(-33), d(-18), 1.0],
        ["Shipping process", "Operations", "Jordan", "Medium", "Not Started", d(7), d(21), 0.0],
        ["Customer support template", "Operations", "Alex", "Low", "In Progress", d(-2), d(10), 0.3],
        ["Review analytics setup", "Website Launch", "Sam", "Low", "Not Started", d(8), d(28), 0.0],
    ]
    return {
        "lists": {"Project": ["Website Launch", "Marketing Plan", "Product Development", "Operations"],
                  "Owner": ["Alex", "Sam", "Jordan", "Taylor"], "Priority": ["High", "Medium", "Low"],
                  "Task Status": ["Not Started", "In Progress", "Done", "Blocked"]},
        "sheets": [
            _sheet("Tasks", "table", "List every task with owner, priority, dates and progress. Days Left updates daily.",
                   columns=[_col("Task", width=32), _col("Project", list="Project", width=22), _col("Owner", list="Owner"),
                            _col("Priority", list="Priority", cf="status"), _col("Status", list="Task Status", cf="status"),
                            _col("Start", "date"), _col("Due", "date"), _col("Progress", "percent", cf="progress"),
                            _col("Days Left", "integer", formula='=IF(OR([Status]="Done",[Due]=""),"",[Due]-TODAY())', cf="posneg")],
                   sample_rows=rows, rows=300),
            _sheet("Status Summary", "summary", "How many tasks sit in each status.", label_header="Status", label_list="Task Status", total_row=True,
                   columns=[_col("Tasks", "integer", formula="=COUNTIFS({Tasks.Status},{label})", total="sum", cf="databar"),
                            _col("Share", "percent", formula="=IFERROR([Tasks]/{Status Summary.Tasks@total},0)", total="sum")]),
            _sheet("Project Summary", "summary", "Completion by project.", label_header="Project", label_list="Project", total_row=True,
                   columns=[_col("Tasks", "integer", formula="=COUNTIFS({Tasks.Project},{label})", total="sum"),
                            _col("Done", "integer", formula='=COUNTIFS({Tasks.Project},{label},{Tasks.Status},"Done")', total="sum"),
                            _col("Completion", "percent", formula="=IFERROR([Done]/[Tasks],0)", total="=IFERROR([Done]/[Tasks],0)", cf="progress")]),
            _sheet("Team Workload", "summary", "Open tasks per team member.", label_header="Owner", label_list="Owner", total_row=True,
                   columns=[_col("Open Tasks", "integer", formula='=COUNTIFS({Tasks.Owner},{label},{Tasks.Status},"<>Done")', total="sum", cf="databar")]),
        ],
        "kpis": [
            {"label": "Total Tasks", "formula": "=COUNTA({Tasks.Task})", "kind": "integer", "note": "across all projects"},
            {"label": "Completed", "formula": '=COUNTIF({Tasks.Status},"Done")', "kind": "integer", "note": "marked Done"},
            {"label": "Overdue", "formula": '=COUNTIFS({Tasks.Due},"<"&TODAY(),{Tasks.Status},"<>Done")', "kind": "integer", "note": "past due date"},
            {"label": "Completion Rate", "formula": '=IFERROR(COUNTIF({Tasks.Status},"Done")/COUNTA({Tasks.Task}),0)', "kind": "percent", "note": "of all tasks"},
        ],
        "charts": [
            {"type": "doughnut", "title": "Tasks by Status", "sheet": "Status Summary", "series": ["Tasks"]},
            {"type": "column", "title": "Progress by Project", "sheet": "Project Summary", "series": ["Tasks", "Done"]},
            {"type": "bar", "title": "Open Tasks by Owner", "sheet": "Team Workload", "series": ["Open Tasks"]},
        ],
        "steps": ["Add tasks on the Tasks sheet - choose project, owner, priority and status from the dropdowns.",
                  "Update Status and Progress as work moves forward.",
                  "Use the Dashboard to see overdue work and team workload."],
    }


def _habits() -> dict:
    y = date.today().year
    habits = ["Exercise", "Read 20 min", "Meditate", "Drink Water", "Sleep 8h"]
    rows = []
    for day in range(1, 8):
        for i, h in enumerate(habits):
            rows.append([_iso(y, 1, day), h, "No" if (day + i) % 4 == 0 else "Yes", ""])
    goals = [["Build emergency fund", "Finance", 5000, 3200, _iso(y, 12, 31)], ["Run a 10K (km per week)", "Health", 10, 6, _iso(y, 9, 30)],
             ["Read 24 books", "Personal", 24, 9, _iso(y, 12, 31)], ["Finish certification (modules)", "Career", 10, 10, _iso(y, 6, 30)],
             ["Plan monthly family day", "Relationships", 12, 4, _iso(y, 12, 15)]]
    return {
        "lists": {"Habit": habits, "Yes/No": ["Yes", "No"], "Life Area": ["Health", "Career", "Finance", "Personal", "Relationships"]},
        "sheets": [
            _sheet("Habit Log", "table", "Log each habit every day - pick Yes or No.",
                   columns=[_col("Date", "date"), _col("Habit", list="Habit", width=20), _col("Done", list="Yes/No", cf="status"),
                            _col("Notes", width=30), _col("Month", "integer", formula="=MONTH([Date])", width=9)],
                   sample_rows=rows, rows=500),
            _sheet("Habit Summary", "summary", "Success rate for every habit.", label_header="Habit", label_list="Habit", total_row=True,
                   columns=[_col("Completed", "integer", formula='=COUNTIFS({Habit Log.Habit},{label},{Habit Log.Done},"Yes")', total="sum"),
                            _col("Logged", "integer", formula="=COUNTIFS({Habit Log.Habit},{label})", total="sum"),
                            _col("Success Rate", "percent", formula="=IFERROR([Completed]/[Logged],0)", total="=IFERROR([Completed]/[Logged],0)", cf="progress")]),
            _sheet("Goals", "table", "Set a target, update your current value, and watch progress and status calculate.",
                   columns=[_col("Goal", width=32), _col("Area", list="Life Area"), _col("Target", "number"), _col("Current", "number"),
                            _col("Deadline", "date"), _col("Progress", "percent", formula="=IFERROR([Current]/[Target],0)", cf="progress"),
                            _col("Status", formula='=IF([Progress]>=1,"Achieved",IF(AND([Deadline]<>"",[Deadline]<TODAY()),"Overdue","On track"))', cf="status")],
                   sample_rows=goals, rows=60),
        ],
        "kpis": [
            {"label": "Habit Success Rate", "formula": "={Habit Summary.Success Rate@total}", "kind": "percent", "note": "completed vs logged"},
            {"label": "Habits Completed", "formula": "={Habit Summary.Completed@total}", "kind": "integer", "note": "check-ins"},
            {"label": "Goals Achieved", "formula": '=COUNTIF({Goals.Status},"Achieved")', "kind": "integer", "note": "target reached"},
            {"label": "Goals Overdue", "formula": '=COUNTIF({Goals.Status},"Overdue")', "kind": "integer", "note": "past deadline"},
        ],
        "charts": [
            {"type": "column", "title": "Habit Check-ins", "sheet": "Habit Summary", "series": ["Completed", "Logged"]},
        ],
        "steps": ["Log your habits daily on Habit Log (Yes/No).", "Set goals with a target and deadline, then update Current as you go.",
                  "Check the Dashboard for success rates and goal status."],
    }


MODULES = {"finance": _finance, "business": _business, "tasks": _tasks, "habits": _habits}
MODULE_TITLES = {"finance": "Budget Planner", "business": "Small Business Tracker", "tasks": "Project & Task Planner", "habits": "Habit & Goal Planner"}
MODULE_THEME = {"finance": "sage_green", "business": "ocean_blue", "tasks": "lavender", "habits": "blush_pink"}
KEYWORDS = {
    "business": r"business|sales|inventory|order|bookkeep|accounting|pricing|etsy|shop|store|profit|restaurant|invoice|customer|stock",
    "finance": r"budget|financ|money|expense|income|saving|debt|bill|spend|payc",
    "tasks": r"project|task|team|kanban|to-?do|productiv|work ?flow|schedule|wedding|event|travel|trip|student|study|class",
    "habits": r"habit|goal|routine|wellness|self.?care|journal|fitness|mood|meal|workout|health",
}


def detect_modules(prompt: str) -> list[str]:
    p = (prompt or "").lower()
    found = [(m.start(), k) for k, rx in KEYWORDS.items() if (m := re.search(rx, p))]
    mods = [k for _, k in sorted(found)]
    if re.search(r"life ?plan|all.in.one|ultimate planner|planner bundle", p):
        for k in ("finance", "habits", "tasks"):
            if k not in mods:
                mods.append(k)
    return (mods or ["finance"])[:3]


def fallback_blueprint(prompt: str = "", theme: str | None = None, currency: str = "$") -> dict:
    mods = detect_modules(prompt)
    parts = [MODULES[m]() for m in mods]
    lists: dict[str, list] = {}
    sheets: list[dict] = []
    kpis: list[dict] = []
    charts: list[dict] = []
    steps: list[str] = []
    for p in parts:
        lists.update(p["lists"])
        sheets += p["sheets"]
        kpis += p["kpis"]
        charts += p["charts"]
        steps += p["steps"][:2] if len(parts) > 1 else p["steps"]
    kpis = kpis[:8] if len(parts) > 1 else kpis
    if len(parts) > 1:
        charts = [c for part in parts for c in part["charts"][:2]][:6]

    life = len(mods) > 1 and re.search(r"life", (prompt or "").lower())
    name = ("Ultimate Life Planner" if life else
            "All-in-One Planner Bundle" if len(mods) > 1 else f"Ultimate {MODULE_TITLES[mods[0]]}")
    words = re.findall(r"[a-z]+", (prompt or "").lower())
    chosen = next((match_preset(w) for w in words if match_preset(w)), None) or (theme if theme in PRESETS else None) or MODULE_THEME[mods[0]]
    dashboard = _sheet("Dashboard", "dashboard", "Your key numbers at a glance - everything updates automatically.", kpis=kpis, charts=charts)
    start = _sheet("Start", "instructions", "Welcome! Start here for a quick tour.")
    bp = {
        "product_name": name,
        "tagline": "Automated Excel workbook with dashboard, charts and dropdowns",
        "purpose": f"An all-in-one automated Excel workbook for {', '.join(MODULE_TITLES[m].lower() for m in mods)}.",
        "target_customer": "Individuals, creators and small business owners who want an organised, automated spreadsheet.",
        "niche": ", ".join(mods),
        "currency": currency,
        "theme": {"name": chosen},
        "lists": lists,
        "settings": {},
        "instructions": steps[:8],
        "sheets": [start, dashboard] + sheets,
        "narration": "",
    }
    bp["features"] = []
    return bp


def derive_features(bp: dict) -> list[str]:
    """Grounded, structure-based feature bullets (never invented)."""
    sheets = bp.get("sheets", [])
    dash = [s for s in sheets if s["type"] == "dashboard"]
    kpis = sum(len(d.get("kpis", [])) for d in dash)
    charts = sum(len(d.get("charts", [])) for d in dash)
    feats = [f"{len(sheets)} connected worksheets"]
    if dash and (kpis or charts):
        feats.append(f"Dashboard with {kpis} KPI cards and {charts} charts" if kpis and charts else "Automatic dashboard")
    summaries = [s["name"] for s in sheets if s["type"] == "summary"]
    if summaries:
        feats.append("Automatic reports: " + ", ".join(summaries[:3]))
    if bp.get("lists"):
        feats.append("Dropdown lists you can edit in Settings")
    feats.append("Formulas calculate automatically")
    feats.append("Colour-coded input cells, protected formulas (no password)")
    feats.append("Sample data included so you can see it working")
    return feats
