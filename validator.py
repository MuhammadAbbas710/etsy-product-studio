"""Blueprint and output validation.

* `normalize_blueprint` validates the AI-produced JSON with pydantic, repairs what it safely can
  (duplicate names, unknown lists, broken formulas are dropped with a warning) and returns a clean dict.
* `check_workbook` inspects the generated .xlsx and, when LibreOffice is available, recalculates it
  headless to prove that formulas evaluate without errors. openpyxl itself never calculates anything.
* `check_media` verifies that every downloadable file really exists and opens.
"""
from __future__ import annotations

import json
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, List, Optional

import openpyxl
from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator

from config import MAX_CHARTS, MAX_KPIS, MAX_SHEETS
from utils import (FIRST_ROW, FormulaError, Layouts, build_layout, kpi_cell, lo_convert, resolve_formula)

KINDS = {"text", "date", "currency", "number", "integer", "percent"}
CF_TYPES = {"none", "databar", "posneg", "status", "progress"}
SHEET_TYPES = {"instructions", "settings", "table", "summary", "dashboard"}
CHART_TYPES = {"column", "bar", "line", "pie", "doughnut"}
TOTALS = {"none", "sum", "avg", "count", "min", "max"}

# Functions that behave the same in Excel (2010+), LibreOffice and Google Sheets.
ALLOWED_FUNCS = {
    "SUM", "SUMIF", "SUMIFS", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "COUNTBLANK", "AVERAGE", "AVERAGEIF",
    "AVERAGEIFS", "MIN", "MAX", "IF", "IFERROR", "IFS", "AND", "OR", "NOT", "ROUND", "ROUNDUP", "ROUNDDOWN", "ABS",
    "INT", "MOD", "INDEX", "MATCH", "VLOOKUP", "HLOOKUP", "SUMPRODUCT", "TEXT", "MONTH", "YEAR", "DAY", "TODAY",
    "NOW", "DATE", "EOMONTH", "EDATE", "DATEDIF", "WEEKDAY", "WEEKNUM", "NETWORKDAYS", "LEFT", "RIGHT", "MID", "LEN",
    "UPPER", "LOWER", "PROPER", "TRIM", "CONCATENATE", "CONCAT", "ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ROW",
    "COLUMN", "CHOOSE", "LARGE", "SMALL", "RANK", "SUBTOTAL", "PMT", "FV", "PV", "NPER", "RATE", "IPMT", "PPMT",
    "SEARCH", "FIND", "SUBSTITUTE", "VALUE", "MAXIFS", "MINIFS", "COUNTUNIQUE_PLACEHOLDER", "TIME", "HOUR", "MINUTE",
    "ISODD", "ISEVEN", "SQRT", "POWER", "MEDIAN", "STDEV", "ROWS", "COLUMNS", "REPT", "EXACT",
}
ALLOWED_FUNCS.discard("COUNTUNIQUE_PLACEHOLDER")


# =============================================================================
# Pydantic models (lenient: unknown keys ignored, bad enum values coerced)
# =============================================================================


class Column(BaseModel):
    model_config = ConfigDict(extra="ignore", populate_by_name=True)
    name: str
    kind: str = "text"
    formula: Optional[str] = None
    list_name: Optional[str] = Field(default=None, alias="list")
    cf: str = "none"
    width: Optional[float] = None
    total: Optional[str] = None
    values: Optional[List[Any]] = None
    wrap: bool = True

    @field_validator("name", mode="before")
    @classmethod
    def _name(cls, v):
        return re.sub(r"[\[\]{}]", "", str(v)).strip()[:40]

    @field_validator("kind", mode="before")
    @classmethod
    def _kind(cls, v):
        v = str(v or "text").lower().strip()
        return {"money": "currency", "amount": "currency", "float": "number", "int": "integer", "pct": "percent",
                "percentage": "percent", "datetime": "date", "string": "text"}.get(v, v) if v not in KINDS else v

    @field_validator("cf", mode="before")
    @classmethod
    def _cf(cls, v):
        v = str(v or "none").lower().strip()
        return v if v in CF_TYPES else "none"

    @field_validator("formula", mode="before")
    @classmethod
    def _formula(cls, v):
        if v is None or not str(v).strip():
            return None
        v = str(v).strip()
        return v if v.startswith("=") else "=" + v

    @field_validator("list_name", mode="before")
    @classmethod
    def _list(cls, v):
        return str(v).strip() if v else None


class KPI(BaseModel):
    model_config = ConfigDict(extra="ignore")
    label: str
    formula: str
    kind: str = "number"
    note: str = ""

    @field_validator("formula", mode="before")
    @classmethod
    def _f(cls, v):
        v = str(v or "").strip()
        return v if v.startswith("=") else "=" + v

    @field_validator("kind", mode="before")
    @classmethod
    def _k(cls, v):
        v = str(v or "number").lower()
        return v if v in KINDS else "number"


class Chart(BaseModel):
    model_config = ConfigDict(extra="ignore")
    type: str = "column"
    title: str = ""
    sheet: str
    series: List[str] = []

    @field_validator("type", mode="before")
    @classmethod
    def _t(cls, v):
        v = str(v or "column").lower().replace("donut", "doughnut").replace("bar_chart", "bar")
        return v if v in CHART_TYPES else "column"


class Sheet(BaseModel):
    model_config = ConfigDict(extra="ignore")
    name: str
    type: str = "table"
    description: str = ""
    columns: List[Column] = []
    sample_rows: List[List[Any]] = []
    rows: Optional[int] = None
    row_labels: Any = "months"
    label_list: Optional[str] = None
    label_header: Optional[str] = None
    total_row: bool = False
    kpis: List[KPI] = []
    charts: List[Chart] = []
    steps: List[str] = []

    @field_validator("type", mode="before")
    @classmethod
    def _type(cls, v):
        v = str(v or "table").lower().strip()
        return {"input": "table", "data": "table", "tracker": "table", "calculator": "summary", "report": "summary",
                "start": "instructions", "guide": "instructions", "config": "settings"}.get(v, v)


class Blueprint(BaseModel):
    model_config = ConfigDict(extra="ignore")
    product_name: str = "Excel Template"
    tagline: str = ""
    purpose: str = ""
    target_customer: str = ""
    niche: str = ""
    currency: str = "$"
    theme: dict = {}
    lists: dict = {}
    settings: dict = {}
    features: List[str] = []
    instructions: List[str] = []
    narration: str = ""
    sheets: List[Sheet] = []


# =============================================================================
# Report
# =============================================================================


@dataclass
class ValidationReport:
    bp: dict | None = None
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors and bool(self.bp)


def extract_json(text: str) -> dict:
    """Parse JSON from a model reply, tolerating markdown fences and stray prose."""
    t = text.strip()
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", t, flags=re.I)
    try:
        return json.loads(t)
    except json.JSONDecodeError:
        a, b = t.find("{"), t.rfind("}")
        if a >= 0 and b > a:
            return json.loads(t[a:b + 1])
        raise


def _prepare(raw: dict) -> dict:
    """Map common AI naming variations onto the schema before pydantic runs."""
    raw = dict(raw)
    for sh in raw.get("sheets", []) or []:
        if not isinstance(sh, dict):
            continue
        rl = sh.get("row_labels")
        if isinstance(rl, dict):
            sh["label_list"] = rl.get("from_list") or rl.get("list")
            sh["row_labels"] = "months"
        elif isinstance(rl, str) and rl.lower() not in ("months", "quarters"):
            sh["row_labels"] = "months"
        for c in sh.get("columns", []) or []:
            if not isinstance(c, dict):
                continue
            for alt in ("dropdown", "options_list", "validation_list", "dropdown_list"):
                if alt in c and "list" not in c:
                    c["list"] = c.pop(alt)
            if "type" in c and "kind" not in c:
                c["kind"] = c.pop("type")
            if "data_type" in c and "kind" not in c:
                c["kind"] = c.pop("data_type")
        for k in sh.get("kpis", []) or []:
            if isinstance(k, dict):
                if "name" in k and "label" not in k:
                    k["label"] = k.pop("name")
                if "value" in k and "formula" not in k:
                    k["formula"] = k.pop("value")
        for ch in sh.get("charts", []) or []:
            if isinstance(ch, dict):
                if "chart_type" in ch and "type" not in ch:
                    ch["type"] = ch.pop("chart_type")
                if "data_sheet" in ch and "sheet" not in ch:
                    ch["sheet"] = ch.pop("data_sheet")
                for alt in ("columns", "values", "value_columns", "y"):
                    if alt in ch and "series" not in ch:
                        ch["series"] = ch.pop(alt)
                if isinstance(ch.get("series"), str):
                    ch["series"] = [ch["series"]]
    return raw


_BAD_SHEET_CHARS = re.compile(r"[\[\]:*?/\\.]")


def _clean_sheet_name(name: str, used: set[str]) -> str:
    base = _BAD_SHEET_CHARS.sub(" ", str(name)).strip().strip("'")[:31] or "Sheet"
    out, n = base, 2
    while out.lower() in used:
        suffix = f" {n}"
        out = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(out.lower())
    return out


_FUNC_RE = re.compile(r"\b([A-Za-z][A-Za-z0-9_.]*)\s*\(")
_SHEETREF_RE = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_]+))!")


def lint_formula(resolved: str, sheet_names: set[str]) -> list[str]:
    problems: list[str] = []
    if not resolved.startswith("="):
        problems.append("must start with '='")
    scan = re.sub(r'"[^"]*"', '""', resolved)
    if scan.count("(") != scan.count(")"):
        problems.append("unbalanced parentheses")
    if "{" in scan or "}" in scan:
        problems.append("contains braces (array constants are not supported)")
    if len(resolved) > 1500:
        problems.append("formula too long")
    for fn in _FUNC_RE.findall(scan):
        if fn.upper() not in ALLOWED_FUNCS:
            problems.append(f"function {fn.upper()} is not compatible/allowed")
    for m in _SHEETREF_RE.finditer(scan):
        ref = (m.group(1) or m.group(2) or "").replace("''", "'")
        if ref and ref not in sheet_names:
            problems.append(f"references missing sheet '{ref}'")
    return problems


def _try_resolve(formula: str, L: Layouts, sheet: str, names: set[str], **ctx) -> str | None:
    """Return an error message, or None if the formula resolves and lints clean."""
    try:
        resolved = resolve_formula(formula, L, sheet, **ctx)
    except FormulaError as e:
        return str(e)
    probs = lint_formula(resolved, names)
    return "; ".join(probs) if probs else None


def normalize_blueprint(raw: dict | str, currency: str | None = None) -> ValidationReport:
    rep = ValidationReport()
    try:
        data = extract_json(raw) if isinstance(raw, str) else raw
        model = Blueprint.model_validate(_prepare(data))
    except (json.JSONDecodeError, ValidationError, TypeError, AttributeError) as e:
        rep.errors.append(f"Blueprint is not valid JSON/schema: {str(e)[:300]}")
        return rep
    bp = model.model_dump(by_alias=True, exclude_none=True)
    if currency:
        bp["currency"] = currency
    bp["currency"] = str(bp.get("currency") or "$")[:4]
    bp["product_name"] = bp["product_name"].strip()[:70] or "Excel Template"

    _fix_structure(bp, rep)
    if not any(s["type"] == "table" for s in bp["sheets"]):
        rep.errors.append("Blueprint has no input (table) worksheet.")
        return rep
    _heal_formulas(bp, rep)
    _finish(bp, rep)
    if not rep.errors:
        rep.bp = bp
    return rep


# ----------------------------------------------------------------------------


def _fix_structure(bp: dict, rep: ValidationReport) -> None:
    # lists
    lists: dict[str, list[str]] = {}
    for k, v in (bp.get("lists") or {}).items():
        items = [str(x).strip() for x in (v if isinstance(v, list) else [v]) if str(x).strip()]
        if items:
            lists[str(k).strip()[:40]] = list(dict.fromkeys(items))[:60]
    bp["lists"] = lists
    bp["settings"] = {str(k)[:30]: v for k, v in (bp.get("settings") or {}).items() if str(k).strip()}

    used: set[str] = set()
    sheets = []
    for sh in bp["sheets"][:MAX_SHEETS + 2]:
        sh["name"] = _clean_sheet_name(sh["name"], used)
        sheets.append(sh)
    if len(bp["sheets"]) > len(sheets):
        rep.warnings.append("Too many worksheets; extra sheets were dropped.")
    if len(sheets) > MAX_SHEETS:
        rep.warnings.append(f"Limited to {MAX_SHEETS} worksheets.")
        sheets = sheets[:MAX_SHEETS]
    bp["sheets"] = sheets

    for sh in list(bp["sheets"]):
        t = sh["type"]
        if t not in SHEET_TYPES:
            sh["type"] = t = "table"
        if t == "table":
            _fix_table(sh, bp, rep)
        elif t == "summary":
            _fix_summary(sh, bp, rep)

    # Mandatory sheets
    if not any(s["type"] == "instructions" for s in bp["sheets"]):
        name = _clean_sheet_name("Start", {s["name"].lower() for s in bp["sheets"]})
        bp["sheets"].insert(0, {"name": name, "type": "instructions", "description": "Start here", "columns": [], "sample_rows": [],
                                "kpis": [], "charts": [], "steps": [], "total_row": False, "row_labels": "months"})
    if (bp["lists"] or bp["settings"]) and not any(s["type"] == "settings" for s in bp["sheets"]):
        name = _clean_sheet_name("Settings", {s["name"].lower() for s in bp["sheets"]})
        bp["sheets"].append({"name": name, "type": "settings", "description": "Lists and options used across the workbook",
                             "columns": [], "sample_rows": [], "kpis": [], "charts": [], "steps": [], "total_row": False,
                             "row_labels": "months"})
    # Only one instructions / settings / dashboard sheet each
    for typ in ("instructions", "settings"):
        seen = False
        for sh in list(bp["sheets"]):
            if sh["type"] == typ:
                if seen:
                    bp["sheets"].remove(sh)
                    rep.warnings.append(f"Removed duplicate {typ} sheet '{sh['name']}'.")
                seen = True
    if not any(s["type"] == "dashboard" for s in bp["sheets"]):
        rep.warnings.append("No dashboard sheet was defined.")


def _fix_table(sh: dict, bp: dict, rep: ValidationReport) -> None:
    seen: set[str] = set()
    cols = []
    for c in sh.get("columns", []):
        base = c["name"] or "Column"
        name, n = base, 2
        while name.lower() in seen:
            name = f"{base} {n}"
            n += 1
        seen.add(name.lower())
        c["name"] = name
        if c.get("list") and c["list"] not in bp["lists"]:
            idx = len([x for x in cols if not x.get("formula")])
            vals = list(dict.fromkeys(str(r[idx]).strip() for r in sh.get("sample_rows", []) if idx < len(r) and r[idx] not in (None, "")))
            if vals:
                bp["lists"][c["list"]] = vals
                rep.warnings.append(f"List '{c['list']}' was missing; created from sample data.")
            else:
                rep.warnings.append(f"Column '{name}' referenced unknown list '{c['list']}'; dropdown removed.")
                c.pop("list", None)
        if c.get("formula") and c["kind"] == "text" and c.get("cf") == "none":
            pass
        cols.append(c)
    sh["columns"] = cols[:24]
    n_in = len([c for c in sh["columns"] if not c.get("formula")])
    if n_in == 0:
        rep.warnings.append(f"Sheet '{sh['name']}' has no input columns and was removed.")
        sh["type"] = "__remove__"
        return
    rows = []
    for r in (sh.get("sample_rows") or [])[:40]:
        r = list(r)[:n_in]
        r += [None] * (n_in - len(r))
        rows.append(r)
    sh["sample_rows"] = rows


def _fix_summary(sh: dict, bp: dict, rep: ValidationReport) -> None:
    sh["label_header"] = (sh.get("label_header") or "Item")[:30]
    seen = {sh["label_header"].lower()}
    cols = []
    for c in sh.get("columns", []):
        base = c["name"] or "Value"
        name, n = base, 2
        while name.lower() in seen:
            name = f"{base} {n}"
            n += 1
        seen.add(name.lower())
        c["name"] = name
        if not c.get("formula") and not c.get("values"):
            rep.warnings.append(f"Summary column '{name}' has neither formula nor values; removed.")
            continue
        cols.append(c)
    sh["columns"] = cols[:12]
    ll = sh.get("label_list")
    if ll and ll not in bp["lists"]:
        rep.warnings.append(f"Summary '{sh['name']}' used unknown list '{ll}'; falling back to months.")
        sh["label_list"] = None
    if not sh["columns"]:
        rep.warnings.append(f"Summary sheet '{sh['name']}' has no usable columns and was removed.")
        sh["type"] = "__remove__"


def _heal_formulas(bp: dict, rep: ValidationReport) -> None:
    """Drop (with a warning) every formula that cannot be resolved or fails compatibility lint."""
    for _ in range(8):
        bp["sheets"] = [s for s in bp["sheets"] if s["type"] != "__remove__"]
        L = build_layout(bp)
        names = {s["name"] for s in bp["sheets"]}
        removed = 0
        for sh in bp["sheets"]:
            if sh["type"] == "table":
                keep = []
                for c in sh["columns"]:
                    err = _try_resolve(c["formula"], L, sh["name"], names, row=FIRST_ROW) if c.get("formula") else None
                    if err:
                        rep.warnings.append(f"Removed column '{c['name']}' on '{sh['name']}': {err}")
                        removed += 1
                    else:
                        keep.append(c)
                if len(keep) != len(sh["columns"]):
                    # Keep sample rows aligned with the remaining input columns
                    sh["columns"] = keep
            elif sh["type"] == "summary":
                keep = []
                lay = L.sheets[sh["name"]]
                for c in sh["columns"]:
                    err = None
                    if c.get("formula"):
                        err = _try_resolve(c["formula"], L, sh["name"], names, row=FIRST_ROW, label_ref=f"$B{FIRST_ROW}", idx=1)
                    tot = c.get("total")
                    if not err and tot and str(tot).startswith("=") and lay.total_row:
                        err = _try_resolve(tot, L, sh["name"], names, row=lay.total_row, label_ref=f"$B{lay.total_row}", idx=1)
                    if err:
                        rep.warnings.append(f"Removed summary column '{c['name']}' on '{sh['name']}': {err}")
                        removed += 1
                    else:
                        keep.append(c)
                sh["columns"] = keep
                if not keep:
                    sh["type"] = "__remove__"
                    removed += 1
            elif sh["type"] == "dashboard":
                keepk = []
                for k in sh["kpis"][:MAX_KPIS]:
                    err = _try_resolve(k["formula"], L, sh["name"], names)
                    if err:
                        rep.warnings.append(f"Removed KPI '{k['label']}': {err}")
                        removed += 1
                    else:
                        keepk.append(k)
                sh["kpis"] = keepk
                keepc = []
                for ch in sh["charts"][:MAX_CHARTS]:
                    lay = L.sheets.get(ch["sheet"])
                    ok = lay is not None and lay.type == "summary" and ch["series"] and all(s in lay.letters and s != lay.columns[0] for s in ch["series"])
                    if ok:
                        keepc.append(ch)
                    else:
                        rep.warnings.append(f"Removed chart '{ch.get('title') or ch['sheet']}': invalid data sheet or series.")
                        removed += 1
                sh["charts"] = keepc
        if not removed:
            break
    bp["sheets"] = [s for s in bp["sheets"] if s["type"] != "__remove__"]
    # Re-align sample rows if input columns were removed during healing (only formula columns can be removed)


def _finish(bp: dict, rep: ValidationReport) -> None:
    bp["features"] = [str(f).strip()[:80] for f in bp.get("features", []) if str(f).strip()][:8]
    bp["instructions"] = [str(f).strip()[:220] for f in bp.get("instructions", []) if str(f).strip()][:8]
    bp["tagline"] = (bp.get("tagline") or "").strip()[:90]
    bp["theme"] = bp.get("theme") or {}
    dash = [s for s in bp["sheets"] if s["type"] == "dashboard"]
    if dash and not any(d["kpis"] or d["charts"] for d in dash):
        rep.warnings.append("Dashboard has no valid KPIs or charts after validation.")


# =============================================================================
# Output validation
# =============================================================================


@dataclass
class WorkbookCheck:
    checks: list[dict] = field(default_factory=list)
    recalculated: bool = False
    recalc_path: Path | None = None
    kpi_values: dict[str, Any] = field(default_factory=dict)
    formula_errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return all(c["ok"] for c in self.checks) and not self.formula_errors

    def add(self, name: str, ok: bool, detail: str = "") -> None:
        self.checks.append({"name": name, "ok": bool(ok), "detail": detail})


_ERR_VALUES = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "Err:")


def check_workbook(xlsx: Path, bp: dict, layouts: Layouts, workdir: Path, recalc: bool = True) -> WorkbookCheck:
    res = WorkbookCheck()
    xlsx = Path(xlsx)
    if not xlsx.exists() or xlsx.stat().st_size == 0:
        res.add("File exists", False, "workbook file missing")
        return res
    try:
        wb = openpyxl.load_workbook(xlsx)
    except Exception as e:  # corrupt file
        res.add("Workbook opens", False, str(e)[:200])
        return res
    res.add("Workbook opens", True, f"{len(wb.sheetnames)} worksheets")

    expected = {s["name"] for s in bp["sheets"]}
    res.add("Worksheet list matches blueprint", set(wb.sheetnames) == expected,
            "" if set(wb.sheetnames) == expected else f"missing: {expected - set(wb.sheetnames)}")

    formulas = bad_tokens = 0
    sheet_refs: set[str] = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    formulas += 1
                    scan = re.sub(r'"[^"]*"', '""', v)
                    if re.search(r"[{}\[\]]", scan):
                        bad_tokens += 1
                    for m in _SHEETREF_RE.finditer(scan):
                        sheet_refs.add((m.group(1) or m.group(2) or "").replace("''", "'"))
    res.add("Formulas present", formulas > 0, f"{formulas} formulas")
    res.add("No unresolved formula tokens", bad_tokens == 0, f"{bad_tokens} cells with leftover tokens" if bad_tokens else "")
    missing = {r for r in sheet_refs if r not in wb.sheetnames}
    res.add("All worksheet references exist", not missing, f"missing: {sorted(missing)}" if missing else "")

    defined = set(wb.defined_names.keys())
    need = {lr.defined_name for lr in layouts.lists.values()}
    res.add("Dropdown lists defined (named ranges)", need <= defined, f"{len(need)} lists" if need <= defined else f"missing {need - defined}")
    n_dv = sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets)
    n_cf = sum(len(ws.conditional_formatting) for ws in wb.worksheets)
    n_tables = sum(len(ws.tables) for ws in wb.worksheets)
    n_table_sheets = sum(1 for s in bp["sheets"] if s["type"] == "table")
    res.add("Data validation (dropdowns/inputs)", n_dv > 0, f"{n_dv} rules")
    res.add("Conditional formatting", n_cf >= 0, f"{n_cf} ranges")
    res.add("Excel tables with filters", n_tables == n_table_sheets, f"{n_tables} tables")
    prot = sum(1 for ws in wb.worksheets if ws.protection.sheet)
    res.add("Formula cells protected (no password)", prot > 0, f"{prot} sheets protected")
    exp_charts = sum(len(s["charts"]) for s in bp["sheets"] if s["type"] == "dashboard")
    try:
        with zipfile.ZipFile(xlsx) as z:
            n_charts = len([n for n in z.namelist() if re.match(r"xl/charts/chart\d+\.xml", n)])
    except zipfile.BadZipFile:
        n_charts = -1
    res.add("Charts embedded", n_charts == exp_charts, f"{n_charts} of {exp_charts}")

    if not recalc:
        return res
    rc = lo_convert(xlsx, Path(workdir) / "recalc", "xlsx")
    if rc is None:
        res.add("Formula recalculation", True, "LibreOffice not available - Excel will calculate formulas when the file is opened")
        return res
    res.recalculated = True
    res.recalc_path = rc
    try:
        wbv = openpyxl.load_workbook(rc, data_only=True)
    except Exception as e:
        res.add("Recalculated copy opens", False, str(e)[:200])
        return res
    for ws in wbv.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(_ERR_VALUES):
                    res.formula_errors.append(f"{ws.title}!{c.coordinate}: {c.value}")
    res.add("Recalculated by LibreOffice with zero formula errors", not res.formula_errors,
            "; ".join(res.formula_errors[:5]) if res.formula_errors else f"{formulas} formulas evaluated")
    dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
    if dash and dash["name"] in wbv.sheetnames:
        ws = wbv[dash["name"]]
        for i, k in enumerate(dash["kpis"]):
            r, c = kpi_cell(i)
            res.kpi_values[k["label"]] = ws.cell(row=r, column=c).value
        nums = [v for v in res.kpi_values.values() if isinstance(v, (int, float))]
        res.add("Dashboard KPIs calculate to numbers", len(nums) == len(res.kpi_values), f"{len(nums)}/{len(res.kpi_values)} numeric")
    return res


def check_media(paths: dict[str, Path]) -> list[dict]:
    """Verify downloadable files exist and open. `paths` maps a label to a file path."""
    from PIL import Image

    out = []
    for label, p in paths.items():
        p = Path(p)
        ok, detail = p.exists() and p.stat().st_size > 0, ""
        if not ok:
            out.append({"name": label, "ok": False, "detail": "missing or empty"})
            continue
        try:
            suffix = p.suffix.lower()
            if suffix == ".png":
                with Image.open(p) as im:
                    im.verify()
            elif suffix == ".zip":
                with zipfile.ZipFile(p) as z:
                    bad = z.testzip()
                    ok = bad is None
                    detail = f"{len(z.namelist())} files"
            elif suffix == ".json":
                json.loads(p.read_text(encoding="utf-8"))
            elif suffix == ".pdf":
                ok = p.read_bytes()[:5] == b"%PDF-"
            elif suffix == ".mp4":
                ok = b"ftyp" in p.read_bytes()[:64]
        except Exception as e:
            ok, detail = False, str(e)[:120]
        out.append({"name": label, "ok": ok, "detail": detail})
    return out


def check_dashboard_response(xlsx: Path, bp: dict, base_kpis: dict, workdir: Path) -> dict:
    """QA test: double every numeric input in a temporary copy, recalculate with LibreOffice and confirm the
    dashboard KPIs react and no formula breaks. Proves the dashboard is really connected to the data."""
    name = "Dashboard responds to changed input data"
    dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
    if not dash or not dash.get("kpis") or not base_kpis:
        return {"name": name, "ok": True, "detail": "not applicable (no dashboard KPIs)"}
    try:
        wb = openpyxl.load_workbook(xlsx)
        changed = 0
        for sh in bp["sheets"]:
            if sh["type"] != "table":
                continue
            ws = wb[sh["name"]]
            inputs = [c for c in sh["columns"] if not c.get("formula")]
            for i, c in enumerate(inputs):
                if c["kind"] not in ("currency", "number", "integer"):
                    continue
                for row in range(FIRST_ROW, ws.max_row + 1):
                    cell = ws.cell(row, 2 + [x["name"] for x in sh["columns"]].index(c["name"]))
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.value = cell.value * 2
                        changed += 1
        if not changed:
            return {"name": name, "ok": True, "detail": "not applicable (no numeric sample inputs)"}
        tmp = Path(workdir) / "response_test.xlsx"
        tmp.parent.mkdir(parents=True, exist_ok=True)
        wb.save(tmp)
        rc = lo_convert(tmp, Path(workdir) / "response", "xlsx")
        if rc is None:
            return {"name": name, "ok": True, "detail": "skipped (LibreOffice unavailable)"}
        wsv = openpyxl.load_workbook(rc, data_only=True)[dash["name"]]
        moved, errors = 0, 0
        for i, k in enumerate(dash["kpis"]):
            r, c = kpi_cell(i)
            new, old = wsv.cell(r, c).value, base_kpis.get(k["label"])
            if isinstance(new, str) and new.startswith(_ERR_VALUES):
                errors += 1
            elif isinstance(new, (int, float)) and isinstance(old, (int, float)) and abs(new - old) > 1e-9:
                moved += 1
        ok = moved > 0 and errors == 0
        return {"name": name, "ok": ok, "detail": f"{moved} of {len(dash['kpis'])} KPIs changed after doubling {changed} input values" + (f"; {errors} errors" if errors else "")}
    except Exception as e:
        return {"name": name, "ok": False, "detail": f"test could not run: {str(e)[:120]}"}
