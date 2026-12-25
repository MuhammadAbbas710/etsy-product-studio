"""Deterministic Excel workbook engine.

Turns a *validated* JSON blueprint into a real, formula-driven .xlsx with openpyxl (pandas is used to
coerce sample data). No AI-written code is ever executed; the blueprint only selects from the
building blocks implemented here:

    instructions  -> "Start" sheet with navigation links, colour guide and tips
    settings      -> editable dropdown lists (named ranges) and options
    table         -> input sheet: Excel table, dropdowns, validation, calculated columns, formatting
    summary       -> report sheet: formulas per row (months, categories, ...), totals, charts source
    dashboard     -> KPI cards + native Excel charts
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

from design import mix, resolve_theme, tint
from utils import (COL0, FIRST_ROW, HEADER_ROW, KPI_COLS, KPI_PER_ROW, KPI_ROW0, KPI_ROWS, Layouts, SheetLayout, build_layout,
                   col_letter, fmt_for_kind, quote_sheet, resolve_formula, san_name)

DASH_COLS = 24          # dashboard grid width (columns B..Y)
CHART_ROWS = 17         # rows reserved per chart row on the dashboard


@dataclass
class BuildResult:
    path: Path
    layouts: Layouts
    theme: dict
    stats: dict = field(default_factory=dict)


# =============================================================================
# Styling helpers
# =============================================================================


class Style:
    def __init__(self, theme: dict, currency: str):
        self.t = theme
        self.cur = currency
        thin = Side(style="thin", color=theme["border"])
        self.box = Border(left=thin, right=thin, top=thin, bottom=thin)

    def fill(self, color: str) -> PatternFill:
        return PatternFill("solid", start_color=color, end_color=color)

    def font(self, size: float = 11, bold: bool = False, italic: bool = False, color: str | None = None, underline: str | None = None) -> Font:
        return Font(name=self.t["font"], size=size, bold=bold, italic=italic, color=color or self.t["text"], underline=underline)


def _status_class(word: str) -> str | None:
    w = word.strip().lower()
    good = {"done", "complete", "completed", "paid", "achieved", "ok", "yes", "on track", "received", "active", "delivered", "income", "low"}
    warn = {"in progress", "pending", "partial", "medium", "ongoing", "review", "shipped", "in review"}
    bad = {"overdue", "late", "unpaid", "refunded", "reorder", "blocked", "no", "cancelled", "canceled", "high", "expense", "urgent"}
    return "good" if w in good else "warn" if w in warn else "bad" if w in bad else None


DEFAULT_STATUS_WORDS = ["Done", "Paid", "OK", "Yes", "Achieved", "On track", "In Progress", "Pending", "Overdue", "Reorder", "Blocked", "No"]


def _order_sheets(bp: dict) -> list[dict]:
    sheets = bp["sheets"]
    first = [s for s in sheets if s["type"] == "instructions"]
    dash = [s for s in sheets if s["type"] == "dashboard"]
    last = [s for s in sheets if s["type"] == "settings"]
    mid = [s for s in sheets if s["type"] in ("table", "summary")]
    return first + dash + mid + last


# =============================================================================
# Sheet scaffold
# =============================================================================


def _scaffold(ws, st: Style, title: str, desc: str, last_col: int, last_row: int, start_name: str | None, is_start: bool = False) -> int:
    t = st.t
    last_col = max(last_col, COL0 + 4)
    ws.sheet_view.showGridLines = False
    bg = st.fill(t["background"])
    for r in range(1, last_row + 7):
        for c in range(1, last_col + 3):
            ws.cell(r, c).fill = bg
    ws.column_dimensions["A"].width = 2
    ws.row_dimensions[1].height = 10
    ws.row_dimensions[2].height = 40
    ws.row_dimensions[3].height = 24
    ws.row_dimensions[4].height = 8
    ws.merge_cells(start_row=2, start_column=COL0, end_row=2, end_column=last_col)
    c = ws.cell(2, COL0, title)
    c.font = st.font(20, True, color=t["header_text"])
    c.fill = st.fill(t["primary"])
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    desc_end = last_col - 1 if (start_name and not is_start) else last_col
    ws.merge_cells(start_row=3, start_column=COL0, end_row=3, end_column=desc_end)
    d = ws.cell(3, COL0, desc)
    d.font = st.font(10.5, italic=True, color=t["muted"])
    d.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    if start_name and not is_start:
        link = ws.cell(3, last_col, "◀ Start")
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"{quote_sheet(start_name)}!A1", display="◀ Start")
        link.font = st.font(10.5, True, color=t["primary"] if not t["dark"] else t["accent"], underline="single")
        link.alignment = Alignment(horizontal="right", vertical="center")
    # Hide unused columns to the right for a clean "app" look
    hide_from = last_col + 3
    cd = ws.column_dimensions[col_letter(hide_from)]
    cd.min, cd.max, cd.hidden = hide_from, 16384, True
    return last_col


def _page_setup(ws, preview: bool, print_area: str | None, title_rows: str | None = None) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if preview else 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.35
    ws.print_options.horizontalCentered = True
    if print_area:
        ws.print_area = print_area
    if title_rows and not preview:
        ws.print_title_rows = title_rows


def _protect(ws) -> None:
    p = ws.protection
    p.sheet = True
    p.formatColumns = False
    p.formatRows = False
    p.autoFilter = False
    p.sort = False


def _width_for(c: dict) -> float:
    if c.get("width"):
        return float(c["width"])
    k = c.get("kind", "text")
    base = {"date": 15, "currency": 15, "number": 13, "integer": 11, "percent": 12}.get(k, 18)
    return max(base, min(34, len(c["name"]) + 5))


# =============================================================================
# Sheet builders
# =============================================================================


def _build_start(ws, sh: dict, bp: dict, st: Style, L: Layouts, ordered: list[dict], preview: bool) -> None:
    t = st.t
    last_col = COL0 + 3
    for col, w in zip("BCDE", (6, 28, 78, 16)):
        ws.column_dimensions[col].width = w
    rows_needed = 40 + len(ordered) + len(bp.get("instructions") or [])
    sub = bp.get("tagline") or sh.get("description") or "Start here"
    if bp.get("brand"):
        sub = f"{sub}  ·  by {bp['brand']}"
    _scaffold(ws, st, bp["product_name"], sub, last_col, rows_needed, None, is_start=True)
    r = 5

    def section(text: str) -> None:
        nonlocal r
        ws.merge_cells(start_row=r, start_column=COL0, end_row=r, end_column=last_col)
        c = ws.cell(r, COL0, text.upper())
        c.font = st.font(11, True, color=t["primary"] if not t["dark"] else t["accent"])
        c.alignment = Alignment(vertical="bottom")
        for cc in range(COL0, last_col + 1):
            ws.cell(r, cc).border = Border(bottom=Side(style="medium", color=t["accent"]))
        ws.row_dimensions[r].height = 26
        r += 1

    def para(text: str, italic: bool = False) -> None:
        nonlocal r
        ws.merge_cells(start_row=r, start_column=COL0, end_row=r, end_column=last_col)
        c = ws.cell(r, COL0, text)
        c.font = st.font(11, italic=italic)
        c.alignment = Alignment(wrap_text=True, vertical="top", indent=1)
        ws.row_dimensions[r].height = max(20, 16 * math.ceil(len(text) / 115) + 6)
        r += 1

    section("Welcome")
    para(bp.get("purpose") or bp.get("tagline") or "This workbook calculates everything automatically - just enter your data.")
    r += 1
    steps = bp.get("instructions") or ["Enter your data in the highlighted input cells.", "Open the Dashboard to see results update automatically."]
    section("How to get started")
    for i, s in enumerate(steps, 1):
        n = ws.cell(r, COL0, i)
        n.font = st.font(11, True, color=t["header_text"])
        n.fill = st.fill(t["accent"] if luminance_ok(t["accent"]) else t["primary"])
        n.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r, start_column=COL0 + 1, end_row=r, end_column=last_col)
        c = ws.cell(r, COL0 + 1, s)
        c.font = st.font(11)
        c.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        ws.row_dimensions[r].height = max(24, 16 * math.ceil(len(s) / 100) + 8)
        r += 1
    r += 1
    section("Your worksheets")
    for i, h in enumerate(("#", "Worksheet", "What it does", "Type")):
        c = ws.cell(r, COL0 + i, h)
        c.font = st.font(10.5, True, color=t["header_text"])
        c.fill = st.fill(t["primary"])
        c.alignment = Alignment(horizontal="left" if i else "center", vertical="center", indent=0 if not i else 1)
    ws.row_dimensions[r].height = 24
    r += 1
    labels = {"instructions": "Guide", "dashboard": "Dashboard", "table": "Input", "summary": "Auto-calculated", "settings": "Settings"}
    for i, s in enumerate(ordered, 1):
        ws.cell(r, COL0, i).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, COL0).font = st.font(10.5, color=t["muted"])
        if s["type"] == "instructions":
            link = ws.cell(r, COL0 + 1, s["name"])
        else:
            link = ws.cell(r, COL0 + 1, s["name"])
            link.hyperlink = Hyperlink(ref=link.coordinate, location=f"{quote_sheet(s['name'])}!A1", display=s["name"])
        link.font = st.font(11, True, color=t["primary"] if not t["dark"] else t["accent"], underline="single" if s["type"] != "instructions" else None)
        link.alignment = Alignment(vertical="center", indent=1)
        dsc = ws.cell(r, COL0 + 2, s.get("description") or "")
        dsc.font = st.font(10.5)
        dsc.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        ty = ws.cell(r, COL0 + 3, labels[s["type"]])
        ty.font = st.font(10, True, color=t["muted"])
        ty.alignment = Alignment(vertical="center", indent=1)
        for cc in range(COL0, last_col + 1):
            ws.cell(r, cc).border = Border(bottom=Side(style="thin", color=t["border"]))
            ws.cell(r, cc).fill = st.fill(t["surface"])
        ws.row_dimensions[r].height = max(24, 15 * math.ceil(len(s.get("description") or "") / 80) + 8)
        r += 1
    r += 1
    section("Colour guide")
    a = ws.cell(r, COL0 + 1, "Input cell")
    a.fill, a.border, a.font = st.fill(t["input"]), st.box, st.font(10.5, True)
    a.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r, COL0 + 2, "Tinted cells with a border are yours - type or pick from a dropdown.").font = st.font(10.5)
    ws.cell(r, COL0 + 2).alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[r].height = 24
    r += 1
    b = ws.cell(r, COL0 + 1, "Calculated cell")
    b.fill, b.border, b.font = st.fill(t["calc"]), st.box, st.font(10.5, True)
    b.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r, COL0 + 2, "Shaded cells are formulas - they calculate automatically and are protected.").font = st.font(10.5)
    ws.cell(r, COL0 + 2).alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[r].height = 24
    r += 2
    section("Good to know")
    tips = ["Sheets are protected without a password so formulas are not overwritten by accident. To edit one: Review > Unprotect Sheet."]
    if bp.get("lists"):
        tips.append(f"Dropdown choices live on the '{L.settings_name}' sheet. Insert new items inside a list (not below it) so dropdowns pick them up.")
    tips.append("Formulas calculate automatically when the file opens. The sample data can be deleted from the input cells.")
    for tip in tips:
        para("•  " + tip)
    last = r
    _page_setup(ws, preview, f"A1:{col_letter(last_col + 1)}{last}")
    _protect(ws)


def luminance_ok(c: str) -> bool:
    from design import luminance
    return luminance(c) < 0.62


def _build_settings(ws, sh: dict, bp: dict, st: Style, L: Layouts, start_name: str | None, preview: bool) -> None:
    t = st.t
    lists = bp.get("lists") or {}
    longest = max([len(v) for v in lists.values()] + [1])
    last_col = COL0 + max(len(lists), 2) - 1
    last_row = L.settings_header_row + longest + 3
    ws.column_dimensions["B"].width = 30
    _scaffold(ws, st, sh["name"], sh.get("description") or "Edit your dropdown lists and options here.", last_col, last_row, start_name)
    if bp.get("settings"):
        h = ws.cell(5, COL0, "OPTIONS")
        h.font = st.font(11, True, color=t["primary"] if not t["dark"] else t["accent"])
        for i, (k, v) in enumerate(bp["settings"].items()):
            r = 6 + i
            ws.cell(r, COL0, k).font = st.font(11, True)
            c = ws.cell(r, COL0 + 1, v)
            c.fill, c.border, c.font = st.fill(t["input"]), st.box, st.font(11)
            c.protection = Protection(locked=False)
            c.alignment = Alignment(horizontal="left", indent=1)
            ws.parent.defined_names["cfg_" + san_name(k)] = DefinedName("cfg_" + san_name(k), attr_text=f"{quote_sheet(ws.title)}!$C${r}")
    for i, (name, items) in enumerate(lists.items()):
        lr = L.lists[name]
        col = COL0 + i
        if col > COL0:
            ws.column_dimensions[col_letter(col)].width = 26
        h = ws.cell(lr.header_row, col, name)
        h.font, h.fill = st.font(11, True, color=t["header_text"]), st.fill(t["primary"])
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for j, item in enumerate(items):
            c = ws.cell(lr.first_row + j, col, item)
            c.fill, c.border, c.font = st.fill(t["input"]), st.box, st.font(11)
            c.alignment = Alignment(indent=1)
        ws.parent.defined_names[lr.defined_name] = DefinedName(
            lr.defined_name, attr_text=f"{quote_sheet(ws.title)}!${lr.letter}${lr.first_row}:${lr.letter}${lr.last_row}")
    ws.row_dimensions[L.settings_header_row].height = 28
    _page_setup(ws, preview, f"A1:{col_letter(last_col + 1)}{last_row}")


def _sample_frame(sh: dict) -> pd.DataFrame:
    """Sample rows -> typed DataFrame (pandas does the date/number coercion)."""
    cols = [c for c in sh["columns"] if not c.get("formula")]
    df = pd.DataFrame(sh.get("sample_rows") or [], columns=[c["name"] for c in cols] if sh.get("sample_rows") else [c["name"] for c in cols])
    for c in cols:
        n = c["name"]
        if n not in df:
            continue
        if c["kind"] == "date":
            df[n] = pd.to_datetime(df[n], errors="coerce")
        elif c["kind"] in ("currency", "number", "integer", "percent"):
            df[n] = pd.to_numeric(df[n], errors="coerce")
    return df


def _py(v):
    if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime().date()
    if hasattr(v, "item"):
        v = v.item()
    return None if (isinstance(v, float) and math.isnan(v)) else v


def _add_cf(ws, rng: str, cf: str, words: list[str], st: Style) -> None:
    t = st.t
    if cf == "databar":
        ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="max", color=t["accent"], showValue=True))
    elif cf == "progress":
        ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=t["primary"], showValue=True))
    elif cf == "posneg":
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=Font(color=t["bad"], bold=True)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=Font(color=t["good"])))
    elif cf == "status":
        for w in dict.fromkeys(words):
            cls = _status_class(w)
            if cls:
                bgc, fg = t[f"{cls}_bg"], t[cls]
                ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{w}"'], font=Font(color=fg, bold=True),
                                                              fill=PatternFill("solid", start_color=bgc, end_color=bgc)))


def _validation(kind: str, list_name: str | None) -> DataValidation | None:
    if list_name:
        return DataValidation(type="list", formula1=f"={list_name}", allow_blank=True, showErrorMessage=True, errorStyle="warning",
                              errorTitle="Not in the list", error="Pick an item from the dropdown, or add it to the list in Settings.")
    if kind == "date":
        return DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, showErrorMessage=True,
                              errorTitle="Date expected", error="Please enter a valid date, e.g. 2027-03-15.")
    if kind == "integer":
        return DataValidation(type="whole", operator="between", formula1="-1000000000", formula2="1000000000", allow_blank=True,
                              showErrorMessage=True, errorTitle="Whole number expected", error="Please enter a whole number.")
    if kind in ("currency", "number", "percent"):
        return DataValidation(type="decimal", operator="between", formula1="-1000000000000", formula2="1000000000000", allow_blank=True,
                              showErrorMessage=True, errorTitle="Number expected", error="Please enter a number.")
    return None


def _build_table(ws, sh: dict, bp: dict, st: Style, L: Layouts, lay: SheetLayout, start_name: str | None, preview: bool, used_tables: set) -> None:
    t = st.t
    cols = sh["columns"]
    last_col = COL0 + len(cols) - 1
    last_row = lay.last_row
    last_col = _scaffold(ws, st, sh["name"], sh.get("description") or "", last_col, last_row, start_name)
    ws.column_dimensions["A"].width = 2
    for i, c in enumerate(cols):
        ws.column_dimensions[col_letter(COL0 + i)].width = _width_for(c)
    for i, c in enumerate(cols):
        h = ws.cell(HEADER_ROW, COL0 + i, c["name"])
        h.font = st.font(11, True, color=t["header_text"])
        h.fill = st.fill(t["calc_header"] if c.get("formula") else t["primary"])
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HEADER_ROW].height = 32

    df = _sample_frame(sh)
    in_names = [c["name"] for c in cols if not c.get("formula")]
    first_input = lay.letters[in_names[0]]
    calc_fill, in_fill = st.fill(t["calc"]), st.fill(t["input"])
    for ri in range(last_row - FIRST_ROW + 1):
        r = FIRST_ROW + ri
        ws.row_dimensions[r].height = 21
        for i, c in enumerate(cols):
            cell = ws.cell(r, COL0 + i)
            cell.number_format = fmt_for_kind(c["kind"], bp["currency"])
            cell.border = st.box
            cell.font = st.font(10.5)
            cell.alignment = Alignment(horizontal="left" if c["kind"] == "text" else "center" if c["kind"] == "date" else "right",
                                       vertical="center", indent=1 if c["kind"] == "text" else 0)
            if c.get("formula"):
                expr = resolve_formula(c["formula"], L, sh["name"], row=r)
                if c.get("wrap", True):
                    expr = f'=IF({first_input}{r}="","",{expr[1:]})'
                cell.value = expr
                cell.fill = calc_fill
            else:
                cell.fill = in_fill
                cell.protection = Protection(locked=False)
                if ri < len(df):
                    cell.value = _py(df.iloc[ri][c["name"]])
    # Excel table (filter buttons) over header + data
    name = "tbl_" + san_name(sh["name"])
    while name in used_tables:
        name += "_2"
    used_tables.add(name)
    tbl = Table(displayName=name, ref=f"{col_letter(COL0)}{HEADER_ROW}:{col_letter(COL0 + len(cols) - 1)}{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showFirstColumn=False, showLastColumn=False, showRowStripes=False, showColumnStripes=False)
    ws.add_table(tbl)
    # Validation + conditional formatting per column
    for i, c in enumerate(cols):
        letter = col_letter(COL0 + i)
        rng = f"{letter}{FIRST_ROW}:{letter}{last_row}"
        if not c.get("formula"):
            lname = L.lists[c["list"]].defined_name if c.get("list") else None
            dv = _validation(c["kind"], lname)
            if dv:
                ws.add_data_validation(dv)
                dv.add(rng)
        if c.get("cf") and c["cf"] != "none":
            words = list(bp["lists"].get(c.get("list") or "", [])) or DEFAULT_STATUS_WORDS
            _add_cf(ws, rng, c["cf"], words, st)
    ws.freeze_panes = f"A{FIRST_ROW}"
    shown = min(last_row, FIRST_ROW + min(max(len(df), 6), 16) - 1)
    _page_setup(ws, preview, f"A1:{col_letter(last_col + 1)}{shown if preview else last_row}", f"{HEADER_ROW}:{HEADER_ROW}")
    _protect(ws)


def _build_summary(ws, sh: dict, bp: dict, st: Style, L: Layouts, lay: SheetLayout, start_name: str | None, preview: bool) -> None:
    t = st.t
    cols = sh["columns"]
    last_col = COL0 + len(cols)
    last_row = lay.total_row or lay.last_row
    last_col = _scaffold(ws, st, sh["name"], sh.get("description") or "", last_col, last_row, start_name)
    ws.column_dimensions[col_letter(COL0)].width = 22
    for i, c in enumerate(cols):
        ws.column_dimensions[col_letter(COL0 + 1 + i)].width = max(15, min(24, len(c["name"]) + 6))
    heads = [lay.columns[0]] + [c["name"] for c in cols]
    for i, name in enumerate(heads):
        h = ws.cell(HEADER_ROW, COL0 + i, name)
        is_input = i > 0 and not cols[i - 1].get("formula")
        h.font = st.font(11, True, color=t["header_text"])
        h.fill = st.fill(t["primary"] if (i == 0 or is_input) else t["calc_header"])
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HEADER_ROW].height = 30
    calc_fill, in_fill = st.fill(t["calc"]), st.fill(t["input"])
    settings_q = quote_sheet(L.settings_name)
    for ri in range(lay.last_row - FIRST_ROW + 1):
        r = FIRST_ROW + ri
        ws.row_dimensions[r].height = 21
        lab = ws.cell(r, COL0)
        if lay.label_list:
            lr = L.lists[lay.label_list]
            lab.value = f"={settings_q}!${lr.letter}${lr.first_row + ri}"
        else:
            lab.value = lay.labels[ri]
        lab.font, lab.fill, lab.border = st.font(10.5, True), calc_fill, st.box
        lab.alignment = Alignment(vertical="center", indent=1)
        for i, c in enumerate(cols):
            cell = ws.cell(r, COL0 + 1 + i)
            cell.number_format = fmt_for_kind(c["kind"], bp["currency"])
            cell.border, cell.font = st.box, st.font(10.5)
            cell.alignment = Alignment(horizontal="right", vertical="center")
            if c.get("formula"):
                cell.value = resolve_formula(c["formula"], L, sh["name"], row=r, label_ref=f"$B{r}", idx=ri + 1)
                cell.fill = calc_fill
            else:
                vals = c.get("values") or []
                cell.value = vals[ri] if ri < len(vals) else None
                cell.fill = in_fill
                cell.protection = Protection(locked=False)
    if lay.total_row:
        r = lay.total_row
        ws.row_dimensions[r].height = 24
        top = Border(top=Side(style="medium", color=t["primary"]), left=st.box.left, right=st.box.right, bottom=st.box.bottom)
        tl = ws.cell(r, COL0, "Total")
        tl.font, tl.fill, tl.border = st.font(11, True), st.fill(mix(t["primary"], t["surface"], 0.82)), top
        tl.alignment = Alignment(vertical="center", indent=1)
        for i, c in enumerate(cols):
            letter = col_letter(COL0 + 1 + i)
            cell = ws.cell(r, COL0 + 1 + i)
            tot = str(c.get("total") or "none")
            rng = f"{letter}{FIRST_ROW}:{letter}{lay.last_row}"
            if tot.startswith("="):
                cell.value = resolve_formula(tot, L, sh["name"], row=r, label_ref=f"$B{r}", idx=1)
            elif tot in ("sum", "avg", "count", "min", "max"):
                fn = {"sum": "SUM", "avg": "AVERAGE", "count": "COUNT", "min": "MIN", "max": "MAX"}[tot]
                cell.value = f"={fn}({rng})"
            cell.number_format = fmt_for_kind(c["kind"], bp["currency"])
            cell.font, cell.fill, cell.border = st.font(11, True), st.fill(mix(t["primary"], t["surface"], 0.82)), top
            cell.alignment = Alignment(horizontal="right", vertical="center")
    for i, c in enumerate(cols):
        letter = col_letter(COL0 + 1 + i)
        rng = f"{letter}{FIRST_ROW}:{letter}{lay.last_row}"
        if not c.get("formula"):
            dv = _validation(c["kind"], None)
            if dv:
                ws.add_data_validation(dv)
                dv.add(rng)
        if c.get("cf") and c["cf"] != "none":
            _add_cf(ws, rng, c["cf"], DEFAULT_STATUS_WORDS, st)
    ws.freeze_panes = f"A{FIRST_ROW}"
    _page_setup(ws, preview, f"A1:{col_letter(last_col + 1)}{last_row + 1}", f"{HEADER_ROW}:{HEADER_ROW}")
    _protect(ws)


# ---- dashboard ---------------------------------------------------------------


def _rich(color: str, size: int = 900, bold: bool = False) -> RichText:
    cp = CharacterProperties(sz=size, b=bold, solidFill=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _title(text: str, color: str) -> Title:
    cp = CharacterProperties(sz=1200, b=True, solidFill=color)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=text)])
    return Title(tx=Text(rich=RichText(p=[para])), overlay=False)


def _palette(t: dict, n: int) -> list[str]:
    base = list(t["chart_colors"])
    out = base[:]
    i = 0
    while len(out) < n:
        out.append(mix(base[i % len(base)], "FFFFFF", 0.35))
        i += 1
    return out[:max(n, len(base))]


def _make_chart(spec: dict, wsd, lay: SheetLayout, kinds: dict, t: dict):
    kind = spec["type"]
    n_pts = lay.last_row - lay.first_row + 1
    if kind in ("column", "bar"):
        ch = BarChart()
        ch.type = "col" if kind == "column" else "bar"
        ch.grouping = "clustered"
        ch.gapWidth = 60
    elif kind == "line":
        ch = LineChart()
    elif kind == "pie":
        ch = PieChart()
    else:
        ch = DoughnutChart()
        ch.holeSize = 58
    for name in spec["series"]:
        idx = COL0 + lay.columns.index(name)
        ch.add_data(Reference(wsd, min_col=idx, min_row=lay.first_row - 1, max_row=lay.last_row), titles_from_data=True)
    ch.set_categories(Reference(wsd, min_col=COL0, min_row=lay.first_row, max_row=lay.last_row))
    colors = _palette(t, max(len(spec["series"]), n_pts))
    ch.title = _title(spec.get("title") or "", t["text"])
    ch.width, ch.height = 14.2, 7.9
    ch.roundedCorners = False
    ch.graphical_properties = GraphicalProperties(solidFill=t["surface"], ln=LineProperties(solidFill=t["border"], w=9525))
    ch.plot_area.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    if kind in ("pie", "doughnut"):
        s = ch.series[0]
        for i in range(n_pts):
            pt = DataPoint(idx=i)
            pt.graphicalProperties = GraphicalProperties(solidFill=colors[i % len(colors)], ln=LineProperties(solidFill=t["surface"], w=12700))
            s.dPt.append(pt)
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showPercent = True
        for a in ("showVal", "showCatName", "showSerName", "showLegendKey", "showLeaderLines"):
            setattr(ch.dataLabels, a, False)
        ch.dataLabels.txPr = _rich(t["text"] if not t["dark"] else "FFFFFF", 900, True)
        ch.legend.position = "r"
        ch.legend.txPr = _rich(t["text"], 900)
        return ch
    for i, s in enumerate(ch.series):
        c = colors[i % len(colors)]
        s.graphicalProperties = GraphicalProperties(solidFill=c, ln=LineProperties(solidFill=c, w=31750 if kind == "line" else 9525))
        if kind == "line":
            s.smooth = False
            s.marker = Marker(symbol="circle", size=7)
            s.marker.graphicalProperties = GraphicalProperties(solidFill=c, ln=LineProperties(solidFill=t["surface"]))
    first_kind = kinds.get(spec["series"][0], "number")
    fmt = {"percent": "0%", "currency": "#,##0", "integer": "#,##0"}.get(first_kind, "#,##0")
    ch.y_axis.number_format = fmt
    ch.y_axis.numFmt.sourceLinked = False if ch.y_axis.numFmt else None
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=t["border"], w=6350))
    ch.x_axis.txPr = _rich(t["muted"], 900)
    ch.y_axis.txPr = _rich(t["muted"], 900)
    ch.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=t["border"]))
    ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    if len(spec["series"]) > 1:
        ch.legend.position = "b"
        ch.legend.txPr = _rich(t["text"], 900)
    else:
        ch.legend = None
    return ch


def _build_dashboard(ws, sh: dict, bp: dict, st: Style, L: Layouts, start_name: str | None, preview: bool) -> None:
    t = st.t
    kpis = sh.get("kpis", [])[:KPI_PER_ROW * 2]
    charts = sh.get("charts", [])
    kpi_rows = math.ceil(len(kpis) / KPI_PER_ROW) * KPI_ROWS if kpis else 0
    chart_start = KPI_ROW0 + kpi_rows + (1 if kpis else 0)
    last_row = chart_start + math.ceil(len(charts) / 2) * CHART_ROWS + 1
    last_col = COL0 + DASH_COLS - 1
    for i in range(DASH_COLS):
        ws.column_dimensions[col_letter(COL0 + i)].width = 6.4
    _scaffold(ws, st, f"{bp['product_name']} - {sh['name']}", sh.get("description") or "", last_col, last_row, start_name)
    accent_top = Side(style="thick", color=t["accent"])
    edge = Side(style="thin", color=t["border"])
    for i, k in enumerate(kpis):
        r0 = KPI_ROW0 + (i // KPI_PER_ROW) * KPI_ROWS
        c0 = COL0 + (i % KPI_PER_ROW) * KPI_COLS
        c1 = c0 + KPI_COLS - 1
        for dr, (txt, font, h) in enumerate([
            (k["label"].upper(), st.font(9, True, color=t["muted"]), 22),
            (None, st.font(24, True, color=t["primary"] if not t["dark"] else t["accent"]), 40),
            (k.get("note") or "", st.font(8.5, italic=True, color=t["muted"]), 18),
        ]):
            r = r0 + dr
            ws.row_dimensions[r].height = h
            ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            cell = ws.cell(r, c0)
            if dr == 1:
                cell.value = resolve_formula(k["formula"], L, sh["name"])
                cell.number_format = fmt_for_kind(k["kind"], bp["currency"])
            else:
                cell.value = txt
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            for cc in range(c0, c1 + 1):
                x = ws.cell(r, cc)
                x.fill = st.fill(t["surface"])
                x.border = Border(left=edge if cc == c0 else None, right=edge if cc == c1 else None,
                                  top=accent_top if dr == 0 else None, bottom=edge if dr == 2 else None)
        ws.row_dimensions[r0 + 3].height = 10
    for j, spec in enumerate(charts):
        lay = L.sheets[spec["sheet"]]
        wsd = ws.parent[spec["sheet"]]
        sheet_def = next(s for s in bp["sheets"] if s["name"] == spec["sheet"])
        kinds = {c["name"]: c["kind"] for c in sheet_def["columns"]}
        ch = _make_chart(spec, wsd, lay, kinds, t)
        anchor = f"{col_letter(COL0 + (12 if j % 2 else 0))}{chart_start + (j // 2) * CHART_ROWS}"
        ws.add_chart(ch, anchor)
    ws.sheet_view.zoomScale = 90
    _page_setup(ws, preview, f"A1:{col_letter(last_col + 1)}{last_row}")
    _protect(ws)


# =============================================================================
# Public API
# =============================================================================


def build_workbook(bp: dict, path: Path, preview: bool = False) -> BuildResult:
    """Create the .xlsx. `preview=True` limits print areas to one page per sheet (used for rendering only)."""
    theme = resolve_theme(bp.get("theme"))
    st = Style(theme, bp.get("currency", "$"))
    L = build_layout(bp)
    ordered = _order_sheets(bp)
    start = next((s["name"] for s in ordered if s["type"] == "instructions"), None)
    wb = Workbook()
    wb.remove(wb.active)
    wss = {s["name"]: wb.create_sheet(s["name"]) for s in ordered}
    tab_color = {"instructions": theme["accent"], "dashboard": theme["primary"], "table": theme["secondary"],
                 "summary": mix(theme["primary"], theme["secondary"], 0.5), "settings": theme["muted"]}
    used_tables: set[str] = set()
    # Settings first so named ranges exist before other sheets reference them
    for s in ordered:
        if s["type"] == "settings":
            _build_settings(wss[s["name"]], s, bp, st, L, start, preview)
    for s in ordered:
        ws, t = wss[s["name"]], s["type"]
        if t == "instructions":
            _build_start(ws, s, bp, st, L, ordered, preview)
        elif t == "table":
            _build_table(ws, s, bp, st, L, L.sheets[s["name"]], start, preview, used_tables)
        elif t == "summary":
            _build_summary(ws, s, bp, st, L, L.sheets[s["name"]], start, preview)
    for s in ordered:
        if s["type"] == "dashboard":
            _build_dashboard(wss[s["name"]], s, bp, st, L, start, preview)
    for s in ordered:
        wss[s["name"]].sheet_properties.tabColor = tab_color[s["type"]]
        wss[s["name"]].sheet_view.tabSelected = s is ordered[0]
    wb.active = 0
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.properties.title = bp["product_name"]
    wb.properties.subject = bp.get("tagline") or ""
    wb.properties.creator = "Etsy Product Studio"
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    stats = {"sheets": len(ordered), "tables": len(used_tables),
             "charts": sum(len(s.get("charts", [])) for s in ordered if s["type"] == "dashboard"),
             "kpis": sum(len(s.get("kpis", [])) for s in ordered if s["type"] == "dashboard")}
    return BuildResult(path=path, layouts=L, theme=theme, stats=stats)
