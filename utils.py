"""Shared helpers: sheet layout model, formula-token resolver, LibreOffice runner, file utilities.

The blueprint uses friendly formula tokens so the AI never has to count cell addresses:

    [Column]            same-row cell of a column on the current sheet
    {Sheet.Column}      the full data range of a column on another sheet
    {Sheet.Column@total} the total-row cell of a summary column
    {label}             the row-label cell (summary sheets)
    {idx}               the 1-based row number inside a summary sheet (month number, etc.)
    {list:Name}         a Settings drop-down list (named range)
    {cfg:Key}           a Settings value (named cell)
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from config import (DEFAULT_TABLE_ROWS, KEEP_RUNS, LIBREOFFICE_TIMEOUT, MAX_TABLE_ROWS, OUTPUT_ROOT)

HEADER_ROW = 5
FIRST_ROW = 6
COL0 = 2  # column B
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
QUARTERS = ["Q1", "Q2", "Q3", "Q4"]

# Dashboard geometry (shared by the engine, validator and previews)
KPI_ROW0 = 6        # first KPI card row
KPI_COLS = 6        # columns per card
KPI_ROWS = 4        # rows per card incl. spacer
KPI_PER_ROW = 4


def kpi_cell(i: int) -> tuple[int, int]:
    """(row, first_col_index) of the VALUE cell of KPI card i on the dashboard."""
    return KPI_ROW0 + (i // KPI_PER_ROW) * KPI_ROWS + 1, COL0 + (i % KPI_PER_ROW) * KPI_COLS


ProgressFn = Callable[[float, str], None]


def noop_progress(frac: float, msg: str) -> None:  # pragma: no cover - trivial
    return None


# =============================================================================
# Small helpers
# =============================================================================


def col_letter(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def san_name(s: str) -> str:
    out = re.sub(r"[^A-Za-z0-9_]", "_", str(s)).strip("_") or "x"
    if out[0].isdigit():
        out = "_" + out
    return out[:40]


def slugify(s: str, default: str = "product") -> str:
    out = re.sub(r"[^a-z0-9]+", "-", str(s).lower()).strip("-")
    return (out or default)[:40]


def quote_sheet(name: str) -> str:
    return "'" + str(name).replace("'", "''") + "'"


def stable_hash(*parts) -> str:
    h = hashlib.sha256()
    for p in parts:
        if isinstance(p, bytes):
            h.update(p)
        else:
            h.update(json.dumps(p, sort_keys=True, default=str).encode())
    return h.hexdigest()[:16]


def fmt_for_kind(kind: str, currency: str = "$") -> str:
    cur = str(currency or "$").replace('"', "")
    return {
        "currency": f'"{cur}"#,##0.00;[Red]-"{cur}"#,##0.00',
        "number": "#,##0.00",
        "integer": "#,##0",
        "percent": "0.0%",
        "date": "mmm d, yyyy",
    }.get(kind, "General")


def human_size(path: Path) -> str:
    n = Path(path).stat().st_size
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n} B"


# =============================================================================
# Layout model
# =============================================================================


class FormulaError(ValueError):
    pass


@dataclass
class ListRange:
    name: str
    letter: str
    header_row: int
    first_row: int
    last_row: int

    @property
    def defined_name(self) -> str:
        return "list_" + san_name(self.name)


@dataclass
class SheetLayout:
    name: str
    type: str
    columns: list[str] = field(default_factory=list)
    letters: dict[str, str] = field(default_factory=dict)
    input_cols: list[str] = field(default_factory=list)
    first_row: int = FIRST_ROW
    last_row: int = FIRST_ROW
    total_row: int | None = None
    labels: list[str] = field(default_factory=list)
    label_list: str | None = None

    @property
    def last_col_idx(self) -> int:
        return COL0 + max(len(self.columns) - 1, 0)


@dataclass
class Layouts:
    sheets: dict[str, SheetLayout] = field(default_factory=dict)
    lists: dict[str, ListRange] = field(default_factory=dict)
    config: dict[str, str] = field(default_factory=dict)       # key -> cell address on Settings
    settings_name: str = "Settings"
    settings_header_row: int = 6


def build_layout(bp: dict) -> Layouts:
    """Compute where everything lives. Used by the validator, the engine and the previews."""
    L = Layouts()
    sheets = bp.get("sheets", [])
    settings = next((s for s in sheets if s.get("type") == "settings"), None)
    L.settings_name = settings["name"] if settings else "Settings"

    cfg = bp.get("settings") or {}
    row = 6
    for key in cfg:
        L.config[key] = f"C{row}"
        row += 1
    list_header = row + 2 if cfg else 6
    L.settings_header_row = list_header
    for i, (lname, items) in enumerate((bp.get("lists") or {}).items()):
        letter = col_letter(COL0 + i)
        n = max(len(items), 1)
        L.lists[lname] = ListRange(lname, letter, list_header, list_header + 1, list_header + n)

    for s in sheets:
        t = s.get("type")
        lay = SheetLayout(name=s["name"], type=t)
        if t == "table":
            cols = s.get("columns", [])
            lay.columns = [c["name"] for c in cols]
            lay.letters = {n: col_letter(COL0 + i) for i, n in enumerate(lay.columns)}
            lay.input_cols = [c["name"] for c in cols if not c.get("formula")]
            n_rows = min(MAX_TABLE_ROWS, max(int(s.get("rows") or DEFAULT_TABLE_ROWS), len(s.get("sample_rows") or []) + 10))
            lay.last_row = FIRST_ROW + n_rows - 1
        elif t == "summary":
            lay.columns = [s.get("label_header") or "Label"] + [c["name"] for c in s.get("columns", [])]
            lay.letters = {n: col_letter(COL0 + i) for i, n in enumerate(lay.columns)}
            lay.input_cols = [c["name"] for c in s.get("columns", []) if not c.get("formula")]
            ll = s.get("label_list")
            rl = s.get("row_labels", "months")
            if ll and ll in L.lists:
                lay.label_list = ll
                n = L.lists[ll].last_row - L.lists[ll].first_row + 1
                lay.labels = [str(x) for x in (bp.get("lists", {}).get(ll) or [""])]
            elif isinstance(rl, list):
                lay.labels = [str(x) for x in rl]
                n = len(lay.labels)
            elif rl == "quarters":
                lay.labels, n = list(QUARTERS), 4
            else:
                lay.labels, n = list(MONTHS), 12
            lay.last_row = FIRST_ROW + max(n, 1) - 1
            if s.get("total_row"):
                lay.total_row = lay.last_row + 1
        L.sheets[s["name"]] = lay
    return L


_BRACE = re.compile(r"\{([^{}]*)\}")
_COL = re.compile(r"\[([^\[\]]+)\]")


def resolve_formula(f: str, L: Layouts, sheet: str, row: int | None = None, label_ref: str | None = None, idx: int | None = None) -> str:
    """Translate blueprint tokens into real Excel references. Raises FormulaError when something does not exist."""
    cur = L.sheets.get(sheet)

    def brace(m: re.Match) -> str:
        tok = m.group(1).strip()
        low = tok.lower()
        if low == "label":
            if not label_ref:
                raise FormulaError("{label} is only valid in summary rows")
            return label_ref
        if low == "idx":
            if idx is None:
                raise FormulaError("{idx} is only valid in summary rows")
            return str(idx)
        if low == "row":
            if row is None:
                raise FormulaError("{row} needs a row")
            return str(row)
        if low.startswith("list:"):
            name = tok[5:].strip()
            if name not in L.lists:
                raise FormulaError(f"unknown list '{name}'")
            return L.lists[name].defined_name
        if low.startswith("cfg:"):
            key = tok[4:].strip()
            if key not in L.config:
                raise FormulaError(f"unknown setting '{key}'")
            return "cfg_" + san_name(key)
        if "." in tok:
            sh, col = tok.split(".", 1)
            sh, col = sh.strip(), col.strip()
            total = col.endswith("@total")
            if total:
                col = col[:-6].strip()
            lay = L.sheets.get(sh)
            if lay is None or lay.type not in ("table", "summary"):
                raise FormulaError(f"unknown sheet '{sh}'")
            if col not in lay.letters:
                raise FormulaError(f"unknown column '{col}' on '{sh}'")
            letter = lay.letters[col]
            if total:
                if lay.total_row is None:
                    raise FormulaError(f"'{sh}' has no total row")
                return f"{quote_sheet(sh)}!${letter}${lay.total_row}"
            return f"{quote_sheet(sh)}!${letter}${lay.first_row}:${letter}${lay.last_row}"
        raise FormulaError(f"unknown token {{{tok}}}")

    out = _BRACE.sub(brace, f)

    def col(m: re.Match) -> str:
        name = m.group(1).strip()
        if cur is None or name not in cur.letters:
            raise FormulaError(f"unknown column [{name}] on '{sheet}'")
        if row is None:
            raise FormulaError(f"[{name}] needs a row context")
        return f"{cur.letters[name]}{row}"

    return _COL.sub(col, out)


# =============================================================================
# LibreOffice (optional dependency)
# =============================================================================


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(p).exists():
            return p
    return None


def lo_convert(src: Path, outdir: Path, fmt: str, timeout: int = LIBREOFFICE_TIMEOUT) -> Path | None:
    """Headless LibreOffice conversion. Returns the output path or None when unavailable/failed."""
    exe = find_soffice()
    if not exe:
        return None
    outdir.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    env = dict(os.environ, HOME=str(profile))
    cmd = [exe, "--headless", "--norestore", "--nolockcheck", "--nodefault", "--nofirststartwizard",
           f"-env:UserInstallation={profile.as_uri()}", "--convert-to", fmt, "--outdir", str(outdir), str(src)]
    try:
        subprocess.run(cmd, capture_output=True, timeout=timeout, check=False, env=env)
    except (subprocess.TimeoutExpired, OSError):
        return None
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    out = outdir / (Path(src).stem + "." + fmt.split(":")[0])
    return out if out.exists() and out.stat().st_size > 0 else None


# =============================================================================
# Files
# =============================================================================


def new_run_dir(name: str) -> Path:
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    d = OUTPUT_ROOT / f"{slugify(name)}-{time.strftime('%Y%m%d-%H%M%S')}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def cleanup_old_runs(keep: int = KEEP_RUNS) -> None:
    try:
        runs = sorted((p for p in OUTPUT_ROOT.iterdir() if p.is_dir()), key=lambda p: p.stat().st_mtime, reverse=True)
        for p in runs[keep:]:
            shutil.rmtree(p, ignore_errors=True)
    except OSError:
        pass


def make_zip(files: dict[str, Path], out: Path) -> Path:
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for arc, p in files.items():
            if Path(p).exists():
                z.write(p, arc)
    return out
