"""Gemini integration (official `google-genai` SDK), prompt processing and blueprint editing.

Design rules
* Gemini only returns SHORT structured JSON (a blueprint or an edit patch). Its output is validated by
  `validator.normalize_blueprint` and is never executed as code.
* Cheap things (theme/currency/rename/remove-sheet edits) are handled locally with no API call.
* Every AI failure is turned into an `AIError` with a friendly message; callers fall back to offline blueprints.
"""
from __future__ import annotations

import copy
import io
import json
import re
import time
from datetime import date

from PIL import Image

from config import (MAX_EXCEL_UPLOAD_MB, GEMINI_BUDGET_S, GEMINI_TIMEOUT_S, MAX_IMAGE_MB, MAX_PROMPT_CHARS, TEXT_MODEL_FALLBACKS, get_setting, text_model)
from design import PRESETS, luminance, match_preset, norm_hex, shade, tint, hex_rgb, rgb_hex
from validator import extract_json


class AIError(Exception):
    """User-presentable AI failure."""


def get_api_key(override: str | None = None) -> str:
    return (override or get_setting("GEMINI_API_KEY") or get_setting("GOOGLE_API_KEY") or "").strip()


def get_client(api_key: str):
    if not api_key:
        raise AIError("No Gemini API key found. Add GEMINI_API_KEY to Streamlit secrets (see README).")
    try:
        from google import genai
        from google.genai import types

        try:  # one attempt per call: our own loop handles retries so a request can never hang for minutes
            opts = types.HttpOptions(timeout=GEMINI_TIMEOUT_S * 1000, retry_options=types.HttpRetryOptions(attempts=1))
        except Exception:
            opts = types.HttpOptions(timeout=GEMINI_TIMEOUT_S * 1000)
        return genai.Client(api_key=api_key, http_options=opts)
    except Exception as e:  # pragma: no cover - import/config problems
        raise AIError(f"Could not start the Gemini client: {str(e)[:160]}")


# =============================================================================
# Low-level call with retries and model fallback
# =============================================================================


def _status(e: Exception) -> int:
    for attr in ("code", "status_code"):
        v = getattr(e, attr, None)
        if isinstance(v, int):
            return v
    m = re.search(r"\b(4\d\d|5\d\d)\b", str(e))
    return int(m.group(1)) if m else 0


def _thinking_config():
    """Keep Gemini's internal 'thinking' short: it is the main cause of slow answers."""
    from google.genai import types

    for kw in ({"thinking_level": "low"}, {"thinking_budget": 0}):
        try:
            return types.ThinkingConfig(**kw)
        except Exception:
            continue
    return None


def _generate(client, contents, system: str | None = None, json_mode: bool = True, max_tokens: int = 8192, temperature: float = 0.4) -> str:
    from google.genai import types

    cfg = dict(temperature=temperature, max_output_tokens=max_tokens)
    if system:
        cfg["system_instruction"] = system
    if json_mode:
        cfg["response_mime_type"] = "application/json"
    think = _thinking_config()
    if think is not None:
        cfg["thinking_config"] = think
    last = ""
    deadline = time.time() + GEMINI_BUDGET_S
    models = list(dict.fromkeys([text_model(), *TEXT_MODEL_FALLBACKS]))
    for model in models:
        for attempt in range(2):
            if time.time() > deadline:
                raise AIError("Gemini took too long to answer.")
            try:
                resp = client.models.generate_content(model=model, contents=contents, config=types.GenerateContentConfig(**cfg))
                text = (resp.text or "").strip()
                if not text:
                    raise AIError("Gemini returned an empty answer (the request may have been blocked). Try rephrasing.")
                return text
            except AIError:
                raise
            except Exception as e:
                code = _status(e)
                last = str(e)[:200]
                if "thinking" in last.lower() and "thinking_config" in cfg:
                    cfg.pop("thinking_config")      # this model does not accept the option: retry without it
                    continue
                if code in (401, 403) or (code == 400 and ("API key" in last or "API_KEY" in last)):
                    raise AIError("Gemini rejected the API key. Check GEMINI_API_KEY in your secrets.")
                if "timed out" in last.lower() or "timeout" in last.lower() or "DEADLINE" in last:
                    raise AIError("Gemini took too long to answer.")  # do not wait again on other models
                if code == 404:
                    break  # unknown model name -> next fallback model
                if code in (500, 502, 503, 504) and attempt == 0 and time.time() + 4 < deadline:
                    time.sleep(3)
                    continue
                break
    if "429" in last or "quota" in last.lower() or "RESOURCE_EXHAUSTED" in last:
        raise AIError("Gemini rate limit or free-tier quota reached. Wait a minute and try again.")
    if "timed out" in last.lower() or "timeout" in last.lower() or "DEADLINE" in last:
        raise AIError("Gemini took too long to answer.")
    raise AIError(f"Gemini request failed: {last or 'unknown error'}")


# =============================================================================
# Blueprint prompt
# =============================================================================

SYSTEM_BLUEPRINT = """You design professional Excel product blueprints as COMPACT JSON for a deterministic generator. Output ONLY one JSON object, no prose.
SCHEMA
{"product_name":"","tagline":"<=80 chars","purpose":"1 sentence","target_customer":"","niche":"","currency":"$","theme":{"name":"sage_green|ocean_blue|blush_pink|lavender|sunset_peach|slate_teal|charcoal_gold|midnight_blue"},"lists":{"ListName":["item",...]},"settings":{},"instructions":["3-5 short setup steps"],"features":["4-6 short truthful benefits"],"sheets":[...]}
SHEETS (order: instructions, dashboard, input tables, summaries, settings; total <=18)
{"name":"Start","type":"instructions","description":""}
{"name":"","type":"table","description":"","columns":[{"name":"","kind":"text|date|currency|number|integer|percent","list":"ListName?","formula":"=...?","cf":"none|status|posneg|databar|progress"}],"sample_rows":[[values for NON-formula columns only, in order]],"rows":300}
{"name":"","type":"summary","description":"","label_header":"Month","row_labels":"months|quarters","label_list":"ListName?","total_row":true,"columns":[{"name":"","kind":"","formula":"=...","values":[...]?,"total":"sum|avg|none|=formula","cf":""}]}
{"name":"Dashboard","type":"dashboard","description":"","kpis":[{"label":"","formula":"=...","kind":"currency|number|integer|percent","note":""}],"charts":[{"type":"column|bar|line|pie|doughnut","title":"","sheet":"<summary sheet>","series":["<summary column names>"]}]}
{"name":"Settings","type":"settings"}
FORMULA TOKENS (never write cell addresses)
[Column] = same row of a column on this sheet | {Sheet.Column} = whole data range of a column on another sheet | {Sheet.Column@total} = total-row cell of a summary column | {label} = row label in summary rows | {idx} = 1-based row number in summary rows (month number for months) | {list:Name} = list range.
EXAMPLES: =SUMIFS({Transactions.Amount},{Transactions.Month},{idx},{Transactions.Type},"Income") ; =[Qty]*[Unit Price] ; =IFERROR([Net]/[Income],0) ; =COUNTIFS({Tasks.Status},{label}) ; KPI: ={Monthly Summary.Net@total}
RULES: only these functions: SUM SUMIF SUMIFS COUNT COUNTA COUNTIF COUNTIFS AVERAGE AVERAGEIF IF IFERROR AND OR ROUND ABS INDEX MATCH VLOOKUP SUMPRODUCT TEXT MONTH YEAR DAY TODAY DATE EOMONTH MIN MAX LEFT RIGHT. No macros, no dynamic arrays, no whole-column refs.
Every time-based table needs a "Month" integer column with formula =MONTH([Date]). Summary sheets with row_labels months have 12 rows and use {idx}. Summary sheets with label_list have one row per list item and use {label}. Summary columns with "values" are user inputs (e.g. budgets). cf "status" only for columns whose list items are words like Paid/Done/Overdue. A summary column referenced by a chart must exist; chart series must be numeric columns of that summary sheet.
Make it feel premium and specific to the niche: 3-6 input/summary sheets, 4-8 KPIs, 2-4 charts, realistic sample_rows (8-20 rows; 6-10 when there are more than 10 sheets; dates in the current year as YYYY-MM-DD, spread over several months). Use short names. Respect user instructions about sheets, theme and features exactly."""

SYSTEM_STYLE = """Analyse this Etsy product thumbnail for visual style. Return ONLY JSON: {"layout":"left|right|center","headline_case":"upper|title","mood":"3 words","mockup":"laptop|window","dark":false,"palette":{"primary":"hex","secondary":"hex","accent":"hex","background":"hex"}}. layout = where the headline text sits. Palette = the 4 dominant brand colours. Do not copy any text."""

SYSTEM_PATCH = SYSTEM_BLUEPRINT.split("SHEETS")[0].split("SCHEMA")[0] + """You EDIT an existing blueprint by returning a JSON patch. Output ONLY {"ops":[...]} with at most 6 ops.
OPS: {"op":"add_sheet","sheet":<sheet object>} | {"op":"remove_sheet","name":""} | {"op":"add_column","sheet":"","column":{...},"sample":[values per existing sample row, optional]} | {"op":"set_theme","theme":{"name":"preset"}} | {"op":"set_list","name":"","items":[...]} | {"op":"add_kpi","kpi":{"label":"","formula":"","kind":"","note":""}} | {"op":"add_chart","chart":{"type":"","title":"","sheet":"","series":[]}} | {"op":"set_field","field":"product_name|tagline|currency|purpose","value":""}
Sheet objects, columns and formulas use the same schema as the blueprint: tokens [Column] {Sheet.Column} {Sheet.Column@total} {label} {idx} {list:Name}; only common functions (SUMIFS, COUNTIFS, IF, IFERROR, INDEX, MATCH, SUMPRODUCT, MONTH, TODAY...). New table sheets need realistic sample_rows. New dashboard items must reference existing sheets and columns."""


_SKIP_SECTION = re.compile(r"deliverable|quality|technical|final|testing|test the|compatib|instruction guide|reference|important|project:|implementation|design|dark mode|light mode|palette|automation|user experience|sample data|professional|main objective", re.I)


def condense_prompt(text: str, limit: int = 3600) -> str:
    """Shrink very long specs to headings + feature bullets so Gemini answers quickly (and cheaply)."""
    t = re.sub(r"https?://\S+", "", text or "")
    t = re.sub(r"[ \t]+", " ", t).strip()
    if len(t) <= limit:
        return t
    sections: list[tuple[str, list[str]]] = []
    for raw in t.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("#"):
            sections.append((line.lstrip("# ").strip()[:70], []))
        elif sections:
            item = line.lstrip("-*• ").strip()
            if item and not item.endswith(":") and len(item) < 120:
                sections[-1][1].append(item[:38])
        else:
            sections.append((line[:200], []))
    out = []
    for head, items in sections:
        if _SKIP_SECTION.search(head):
            continue
        out.append(head[:60] + (": " + "; ".join(items[:7]) if items else ""))
    s = "\n".join(out)
    return s[:limit]


def parse_palette(text: str) -> dict | None:
    """Pick up brand colours written in the prompt, e.g. 'Main background: #17191F', 'Primary accent: #8B9CF6'."""
    found: dict[str, str] = {}
    for key, rx in (("background", r"(?:main\s+)?background"), ("primary", r"primary\s+accent|primary\s+colou?r"),
                    ("secondary", r"secondary\s+accent|secondary\s+colou?r"), ("accent", r"highlight|accent\s+colou?r")):
        m = re.search(r"(?:" + rx + r")[^#\n]{0,25}#([0-9a-fA-F]{6})\b", text or "", re.I)
        if m:
            found[key] = m.group(1).upper()
    return found if len(found) >= 3 and "primary" in found else None


def _clip(s: str, n: int) -> str:
    return (s or "").strip()[:n]


def generate_blueprint(client, prompt: str, theme_hint: str | None, currency: str, style: dict | None = None) -> dict:
    prompt = condense_prompt(_clip(prompt, 20000), 3600)
    parts = [f"Today's date: {date.today().isoformat()} (use the year {date.today().year} for sample dates).",
             f"Currency symbol: {currency}."]
    if theme_hint:
        parts.append(f"Use theme preset: {theme_hint}.")
    if style and style.get("mood"):
        parts.append(f"Brand mood from the reference image: {style['mood']}.")
    parts.append("PRODUCT REQUEST:\n" + prompt)
    text = _generate(client, "\n".join(parts), SYSTEM_BLUEPRINT, True, 14000, 0.4)
    try:
        return extract_json(text)
    except json.JSONDecodeError:
        raise AIError("Gemini returned malformed JSON. Please try again.")


# =============================================================================
# Reference image / audio
# =============================================================================


def check_image(data: bytes) -> tuple[bool, str]:
    if len(data) > MAX_IMAGE_MB * 1024 * 1024:
        return False, f"Image is larger than {MAX_IMAGE_MB} MB."
    try:
        Image.open(io.BytesIO(data)).verify()
    except Exception:
        return False, "That file is not a valid image."
    return True, "ok"


def _prep_image(data: bytes) -> tuple[bytes, str]:
    im = Image.open(io.BytesIO(data)).convert("RGB")
    im.thumbnail((1024, 1024))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return buf.getvalue(), "image/jpeg"


def palette_from_image(data: bytes) -> dict:
    """Local, free palette extraction used when Gemini is unavailable (and as a sanity fallback)."""
    im = Image.open(io.BytesIO(data)).convert("RGB")
    im.thumbnail((160, 160))
    q = im.quantize(colors=8, method=Image.MEDIANCUT)
    pal = q.getpalette()[:24]
    counts = sorted(q.getcolors(), reverse=True)
    cols = []
    for n, idx in counts:
        r, g, b = pal[idx * 3: idx * 3 + 3]
        cols.append((n, (r, g, b)))

    def sat(c):
        mx, mn = max(c), min(c)
        return 0 if mx == 0 else (mx - mn) / mx

    colourful = [c for n, c in cols if sat(c) > 0.28 and 0.12 < luminance(rgb_hex(c)) < 0.8]
    primary = rgb_hex(colourful[0]) if colourful else "2F6DB5"
    accent = next((rgb_hex(c) for c in colourful[1:] if abs(sum(a - b for a, b in zip(c, hex_rgb(primary)))) > 90), "F28C5B")
    lightest = max((c for _, c in cols), key=lambda c: luminance(rgb_hex(c)))
    bg = rgb_hex(lightest) if luminance(rgb_hex(lightest)) > 0.8 else tint(primary, 0.93)
    return {"primary": primary, "secondary": tint(primary, 0.55), "accent": accent, "background": tint(bg, 0.5)}


def analyze_reference(client, data: bytes) -> dict:
    """Style spec from a reference thumbnail. Works offline (palette only) when `client` is None."""
    style = {"layout": "left", "headline_case": "title", "mood": "clean modern", "mockup": "window"}
    try:
        style["palette"] = palette_from_image(data)
    except Exception:
        pass
    if client is None:
        return style
    try:
        from google.genai import types

        img, mime = _prep_image(data)
        text = _generate(client, [types.Part.from_bytes(data=img, mime_type=mime), "Analyse the style."], SYSTEM_STYLE, True, 600, 0.2)
        got = extract_json(text)
        if got.get("layout") in ("left", "right", "center"):
            style["layout"] = got["layout"]
        if got.get("headline_case") in ("upper", "title"):
            style["headline_case"] = got["headline_case"]
        if got.get("mood"):
            style["mood"] = str(got["mood"])[:40]
        pal = got.get("palette") or {}
        if all(re.fullmatch(r"#?[0-9a-fA-F]{6}", str(pal.get(k, ""))) for k in ("primary", "accent")):
            style["palette"] = {k: norm_hex(pal.get(k), style.get("palette", {}).get(k, "2F6DB5")) for k in ("primary", "secondary", "accent", "background")}
        style["dark"] = bool(got.get("dark"))
    except AIError:
        raise
    except Exception:
        pass
    return style


def transcribe(client, data: bytes, mime: str) -> str:
    from google.genai import types

    text = _generate(client, [types.Part.from_bytes(data=data, mime_type=mime),
                              "Transcribe this audio exactly. If it describes an Excel product or edits to one, keep every detail. Return plain text only."],
                     None, False, 1200, 0.0)
    return text.strip()


# =============================================================================
# Editing: local rules first, Gemini patch second
# =============================================================================

CURRENCIES = {"euro": "€", "eur": "€", "€": "€", "pound": "£", "gbp": "£", "£": "£", "dollar": "$", "usd": "$", "$": "$", "yen": "¥", "¥": "¥",
              "rupee": "₹", "inr": "₹", "₹": "₹", "cad": "C$", "peso": "$"}


def local_edit(bp: dict, instruction: str) -> tuple[dict | None, list[str]]:
    """Deterministic edits that need no AI. Returns (new bp or None if nothing matched, change log)."""
    text = instruction.strip()
    low = text.lower()
    new = copy.deepcopy(bp)
    log: list[str] = []
    if re.search(r"\b(theme|colou?rs?|palette|style)\b", low):
        words = re.findall(r"[a-z]+", low)
        for n in (3, 2, 1):
            for i in range(len(words) - n + 1):
                preset = match_preset(" ".join(words[i:i + n]))
                if preset and words[i] not in ("theme", "colour", "color", "change", "make", "the", "to"):
                    new["theme"] = {"name": preset}
                    log.append(f"Theme changed to {preset.replace('_', ' ')}.")
                    break
            if log:
                break
        m = re.search(r"#?([0-9a-f]{6})\b", low)
        if m and not log:
            new["theme"] = {**(new.get("theme") or {}), "primary": m.group(1)}
            log.append(f"Primary colour set to #{m.group(1).upper()}.")
    if re.search(r"\bfix\b.*\b(formula|error|broken)", low):
        return new, ["All formulas were re-validated; invalid ones were removed and the workbook rebuilt."]
    m = re.search(r"currency\b.*?\b(euro|eur|€|pound|gbp|£|dollar|usd|\$|yen|¥|rupee|inr|₹|cad)", low)
    if m:
        new["currency"] = CURRENCIES.get(m.group(1), "$")
        log.append(f"Currency set to {new['currency']}.")
    m = re.search(r"\b(?:rename|call|name)\b(?: the)?(?: product| workbook| template)?(?: it)? (?:to|as) ['\"]?(.+?)['\"]?$", text, re.I)
    if m:
        new["product_name"] = m.group(1).strip()[:70]
        log.append(f"Product renamed to '{new['product_name']}'.")
    m = re.search(r"\b(?:remove|delete|drop)\b(?: the)? (.+?)(?: sheet| tab| worksheet)\b", low)
    if m:
        target = next((s for s in new["sheets"] if s["name"].lower() == m.group(1).strip()), None)
        if target and target["type"] not in ("instructions",):
            new["sheets"].remove(target)
            # drop dashboard items that referenced it
            for s in new["sheets"]:
                if s["type"] == "dashboard":
                    s["charts"] = [c for c in s.get("charts", []) if c.get("sheet") != target["name"]]
            log.append(f"Removed sheet '{target['name']}'.")
    return (new, log) if log else (None, [])


def apply_patch(bp: dict, ops: list[dict]) -> tuple[dict, list[str]]:
    new = copy.deepcopy(bp)
    log: list[str] = []

    def sheet(name):
        return next((s for s in new["sheets"] if s["name"].lower() == str(name).lower()), None)

    for op in ops[:6]:
        kind = op.get("op")
        try:
            if kind == "add_sheet" and isinstance(op.get("sheet"), dict):
                sh = op["sheet"]
                at = next((i for i, s in enumerate(new["sheets"]) if s["type"] == "settings"), len(new["sheets"]))
                new["sheets"].insert(at, sh)
                log.append(f"Added sheet '{sh.get('name')}'.")
            elif kind == "remove_sheet":
                s = sheet(op.get("name"))
                if s and s["type"] != "instructions":
                    new["sheets"].remove(s)
                    log.append(f"Removed sheet '{s['name']}'.")
            elif kind == "add_column":
                s = sheet(op.get("sheet"))
                col = op.get("column") or {}
                if s and s["type"] in ("table", "summary") and col.get("name"):
                    s["columns"].append(col)
                    if s["type"] == "table" and not col.get("formula"):
                        sample = op.get("sample") or []
                        s["sample_rows"] = [list(r) + [sample[i] if i < len(sample) else None] for i, r in enumerate(s.get("sample_rows", []))]
                    log.append(f"Added column '{col['name']}' to '{s['name']}'.")
            elif kind == "set_theme":
                new["theme"] = op.get("theme") or new.get("theme")
                log.append("Theme updated.")
            elif kind == "set_list" and op.get("name"):
                new.setdefault("lists", {})[op["name"]] = list(op.get("items") or [])
                log.append(f"List '{op['name']}' updated.")
            elif kind == "add_kpi":
                d = next((s for s in new["sheets"] if s["type"] == "dashboard"), None)
                if d is None:
                    d = {"name": "Dashboard", "type": "dashboard", "description": "Key numbers at a glance", "kpis": [], "charts": []}
                    new["sheets"].insert(1 if new["sheets"] else 0, d)
                d.setdefault("kpis", []).append(op["kpi"])
                log.append(f"Added KPI '{op['kpi'].get('label')}'.")
            elif kind == "add_chart":
                d = next((s for s in new["sheets"] if s["type"] == "dashboard"), None)
                if d is not None:
                    d.setdefault("charts", []).append(op["chart"])
                    log.append(f"Added chart '{op['chart'].get('title')}'.")
            elif kind == "set_field" and op.get("field") in ("product_name", "tagline", "currency", "purpose"):
                new[op["field"]] = str(op.get("value", ""))[:200]
                log.append(f"{op['field'].replace('_', ' ').title()} updated.")
        except (KeyError, TypeError, AttributeError):
            continue
    return new, log


def _summary(bp: dict) -> dict:
    out = {"product_name": bp["product_name"], "currency": bp.get("currency"), "theme": bp.get("theme"), "lists": {k: v[:12] for k, v in bp.get("lists", {}).items()}, "sheets": []}
    for s in bp["sheets"]:
        item = {"name": s["name"], "type": s["type"]}
        if s["type"] == "table":
            item["columns"] = [c["name"] + ("(f)" if c.get("formula") else "") for c in s["columns"]]
        elif s["type"] == "summary":
            item["label_header"] = s.get("label_header")
            item["columns"] = [c["name"] for c in s["columns"]]
        elif s["type"] == "dashboard":
            item["kpis"] = [k["label"] for k in s.get("kpis", [])]
            item["charts"] = [c.get("title") for c in s.get("charts", [])]
        out["sheets"].append(item)
    return out


def edit_with_ai(client, bp: dict, instruction: str) -> tuple[dict, list[str]]:
    msg = "CURRENT BLUEPRINT SUMMARY:\n" + json.dumps(_summary(bp), separators=(",", ":")) + "\n\nREQUEST: " + _clip(instruction, 1200)
    text = _generate(client, msg, SYSTEM_PATCH, True, 6000, 0.3)
    try:
        ops = extract_json(text).get("ops", [])
    except (json.JSONDecodeError, AttributeError):
        raise AIError("Gemini returned an unreadable edit. Please rephrase the request.")
    if not isinstance(ops, list) or not ops:
        raise AIError("Gemini did not propose any change. Try describing the edit more specifically.")
    return apply_patch(bp, [o for o in ops if isinstance(o, dict)])


def summarize_workbook(data: bytes) -> tuple[bool, str, str]:
    """Read an uploaded .xlsx and describe its structure so it can inspire the new product. Returns (ok, message, text)."""
    if len(data) > MAX_EXCEL_UPLOAD_MB * 1024 * 1024:
        return False, f"The Excel file is larger than {MAX_EXCEL_UPLOAD_MB} MB.", ""
    try:
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    except Exception:
        return False, "That file is not a valid .xlsx workbook (or it is password protected).", ""
    parts = []
    for ws in wb.worksheets[:20]:
        header = []
        for row in ws.iter_rows(min_row=1, max_row=15, values_only=True):
            cells = [str(c).strip()[:24] for c in row if c not in (None, "") and not str(c).startswith("=")]
            if len(cells) >= 2:
                header = cells[:10]
                break
        parts.append(f"Sheet '{ws.title[:30]}'" + (": " + ", ".join(header) if header else ""))
    wb.close()
    if not parts:
        return False, "The workbook has no readable worksheets.", ""
    return True, f"{len(parts)} worksheets read.", "EXISTING WORKBOOK STRUCTURE (use as inspiration; create an original, improved product):\n" + "\n".join(parts)
