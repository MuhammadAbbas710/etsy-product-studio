"""Etsy listing thumbnails (2000x1500 PNG) composed with Pillow from the real workbook previews.

All text comes from the blueprint (sheet names, KPI labels, chart titles, derived features) or from fixed
neutral phrases - nothing is invented, and there are no testimonials or unsupported claims.
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image

from blueprints import derive_features
from config import THUMB_SIZE
from design import (background, card, contain, cover, draw_block, draw_text, fill_rounded, icon, mix, paste_with_shadow, pill,
                    readable_on, rgba, tint, window)
from utils import ProgressFn, noop_progress

W, H = THUMB_SIZE
PAD = 110

CONCEPTS = ["hero", "dashboard", "overview", "features", "charts", "tracking", "custom", "included", "compat", "final"]
# order in which concepts are kept when fewer than 10 are requested
PRIORITY = ["hero", "dashboard", "overview", "features", "included", "charts", "tracking", "custom", "compat", "final"]

DEFAULT_STYLE = {"layout": "left", "headline_case": "title", "badge_shape": "pill", "mood": "clean", "mockup": "window"}


def _case(s: str, style: dict) -> str:
    return s.upper() if style.get("headline_case") == "upper" else s


class Ctx:
    def __init__(self, bp: dict, previews: dict[str, Image.Image], theme: dict, style: dict):
        self.bp, self.pv, self.t = bp, previews, theme
        self.style = {**DEFAULT_STYLE, **(style or {})}
        self.sheets = bp["sheets"]
        self.n = len(self.sheets)
        self.dash = next((s for s in self.sheets if s["type"] == "dashboard"), None)
        self.summ = [s for s in self.sheets if s["type"] == "summary"]
        self.tabs = [s["name"] for s in self.sheets]
        self.features = (bp.get("features") or []) or derive_features(bp)

    def img(self, name: str | None) -> Image.Image:
        if name and name in self.pv:
            return self.pv[name]
        return next(iter(self.pv.values()))

    def dash_img(self) -> Image.Image:
        return self.img(self.dash["name"] if self.dash else self.sheets[0]["name"])

    def mock(self, name: str | None, width: int, active: bool = True, src: Image.Image | None = None, max_h: int | None = None) -> Image.Image:
        im = src or self.img(name)
        aspect = max(0.42, min(0.82, im.height / im.width))
        if max_h:
            width = int(min(width, max_h / (aspect + 0.08)))
        idx = self.tabs.index(name) if name in self.tabs else 0
        return window(im, width, self.t, self.tabs, idx, aspect)


def _title(c: Image.Image, cx: Ctx, title: str, sub: str = "") -> int:
    t = cx.t
    box = draw_block(c, (PAD, 80, W - PAD, 250), _case(title, cx.style), t["text"], 104, 56, True, "left", "top", 1.05)
    y = box[3] + 18
    fill_rounded(c, (PAD, y, PAD + 150, y + 12), 6, t["accent"])
    y += 34
    if sub:
        b = draw_block(c, (PAD, y, W - PAD, y + 90), sub, t["muted"], 44, 28, False, "left", "top", 1.15)
        y = b[3]
    return y + 30


def _badge_row(c: Image.Image, cx: Ctx, x: int, y: int, labels: list[tuple[str, str | None]], size: int = 36) -> int:
    t = cx.t
    for label, ic in labels:
        px = 30
        if ic:
            w, h = pill(c, x, y, "     " + label, t["surface"], t["text"], size, px, 16, outline=t["primary"])
            icon(c, ic, x + px + size // 2 + 4, y + h // 2, int(size * 0.62), t["primary"] if ic != "play" else "E02424")
        else:
            w, h = pill(c, x, y, label, t["primary"], t["header_text"], size, px, 16)
        x += w + 20
    return x


# ----------------------------------------------------------------------------- concepts


def hero(c, cx: Ctx):
    t, bp = cx.t, cx.bp
    left = cx.style["layout"] != "right"
    tx0, tx1 = (PAD, 960) if left else (1040, W - PAD)
    mx = 880 if left else 40
    box = draw_block(c, (tx0, 130, tx1, 650), _case(bp["product_name"], cx.style), t["text"], 118, 56, True, "left", "top", 1.04)
    y = box[3] + 22
    fill_rounded(c, (tx0, y, tx0 + 160, y + 14), 7, t["accent"])
    y += 44
    tag = bp.get("tagline") or "Automated Excel workbook"
    b = draw_block(c, (tx0, y, tx1, y + 190), tag, t["muted"], 48, 30, False, "left", "top", 1.2)
    # laptop + secondary window
    lp_w = 1000
    lp = _laptop_dash(cx, lp_w)
    paste_with_shadow(c, lp, (940 if left else 60, 200))
    second = next((s for s in cx.sheets if s["type"] == "table"), None)
    if second:
        w2 = cx.mock(second["name"], 600)
        paste_with_shadow(c, w2, (mx - 120 if left else mx + 40, 820), 14, 90)
    yb = 1230
    x = PAD
    _badge_row(c, cx, x, yb, [("Google Sheets | Excel", "grid")], 36)
    _badge_row(c, cx, x, yb + 100, [(f"Instant Download | {cx.n} Tabs | Easy to Use", "check")], 36)
    _badge_row(c, cx, x, yb + 200 - 10, [], 36)
    pill(c, W - PAD - 640, 1290, "       Includes a Video Tutorial", "FFFFFF", "1F2937", 34, 30, 16, outline="E02424")
    icon(c, "play", W - PAD - 640 + 52, 1290 + 33, 26, "E02424")


def _laptop_dash(cx: Ctx, width: int) -> Image.Image:
    from design import laptop
    return laptop(cx.dash_img(), width)


def dashboard(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "Automated Dashboard", "Key numbers and charts update as you enter your data")
    m = cx.mock(cx.dash["name"] if cx.dash else None, 1500, max_h=H - y - 70)
    paste_with_shadow(c, m, (W - PAD - m.width, y + 20))
    all_k = (cx.dash or {}).get("kpis", [])
    labels = [k["label"] for k in all_k][:5]
    ys = y + 40
    for lab in labels:
        card(c, (PAD, ys, PAD + 330, ys + 110), t, 24)
        icon(c, "bars", PAD + 55, ys + 55, 28, t["primary"])
        draw_block(c, (PAD + 100, ys + 10, PAD + 320, ys + 100), lab, t["text"], 34, 20, True, "left", "middle", 1.1)
        ys += 140
    pill(c, PAD, H - 150, f"{len((cx.dash or {}).get('charts', []))} charts · {len(all_k)} KPI cards", t["primary"], t["header_text"], 38, 34, 18)


def overview(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "Complete Workbook", f"{cx.n} connected worksheets in one file")
    show = cx.sheets[:6]
    cols, gap = 3, 40
    cw = (W - 2 * PAD - gap * (cols - 1)) // cols
    for i, s in enumerate(show):
        r, k = divmod(i, cols)
        x = PAD + k * (cw + gap)
        yy = y + 10 + r * 480
        shot = contain(cx.img(s["name"]), cw, 330)
        card(c, (x, yy, x + cw, yy + 440), t, 26)
        c.alpha_composite(shot, (x + (cw - shot.width) // 2, yy + 22))
        draw_block(c, (x + 20, yy + 370, x + cw - 20, yy + 430), s["name"], t["text"], 36, 22, True, "center", "middle")
    if cx.n > 6:
        pill(c, W - PAD - 330, H - 130, f"+ {cx.n - 6} more worksheets", t["primary"], t["header_text"], 34, 30, 14)


def features(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "Features & Benefits")
    feats = cx.features[:6]
    rh = min(150, (H - y - 120) // max(len(feats), 1))
    for i, f in enumerate(feats):
        yy = y + 20 + i * (rh + 14)
        card(c, (PAD, yy, 1000, yy + rh), t, 28)
        icon(c, "check", PAD + 62, yy + rh // 2, 32, t["primary"])
        draw_block(c, (PAD + 120, yy + 8, 980, yy + rh - 8), f, t["text"], 38, 22, True, "left", "middle", 1.12)
    lp = _laptop_dash(cx, 880)
    paste_with_shadow(c, lp, (1030, y + 120))


def charts(c, cx: Ctx):
    t = cx.t
    ch = (cx.dash or {}).get("charts", [])
    y = _title(c, cx, "Charts & Automation", "Visuals redraw themselves whenever your data changes")
    im = cx.dash_img()
    crop = im.crop((0, int(im.height * 0.33), im.width, im.height))
    m = cx.mock(cx.dash["name"] if cx.dash else None, 1300, src=crop, max_h=H - y - 90)
    paste_with_shadow(c, m, (W - PAD - m.width, y + 40))
    ys = y + 60
    for i, ctitle in enumerate([x.get("title") for x in ch][:5] or ["Dashboard charts"]):
        card(c, (PAD, ys, PAD + 520, ys + 120), t, 24)
        icon(c, "bars", PAD + 56, ys + 60, 28, t["accent"] if i % 2 else t["primary"])
        draw_block(c, (PAD + 105, ys + 8, PAD + 510, ys + 112), ctitle or "", t["text"], 30, 18, True, "left", "middle", 1.1)
        ys += 148


def tracking(c, cx: Ctx):
    t = cx.t
    s = next((x for x in cx.summ if x.get("label_list") is None and x.get("row_labels") in ("months", "quarters")), None) or (cx.summ[0] if cx.summ else None)
    months = bool(s and s.get("row_labels") == "months" and not s.get("label_list"))
    y = _title(c, cx, "Monthly & Yearly Tracking" if months else "Automatic Reports", "Totals are calculated for you - no manual maths")
    name = s["name"] if s else None
    m = cx.mock(name, 1400, src=cx.img(name) if name else cx.dash_img(), max_h=H - y - 90)
    paste_with_shadow(c, m, (PAD, y + 30))
    cols = [x["name"] for x in (s or {}).get("columns", [])][:5]
    ys = y + 60
    for col in cols:
        pill(c, 1600, ys, col, t["surface"], t["text"], 34, 34, 16, outline=t["primary"])
        ys += 105
    if s and s.get("total_row"):
        pill(c, 1600, ys + 10, "Automatic totals row", t["primary"], t["header_text"], 32, 30, 16)


def custom(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "Easy to Customise", "Make it yours in a few clicks")
    sett = next((s for s in cx.sheets if s["type"] == "settings"), None)
    name = sett["name"] if sett else (cx.summ[0]["name"] if cx.summ else cx.sheets[0]["name"])
    m = cx.mock(name, 1100, max_h=H - y - 120)
    paste_with_shadow(c, m, (PAD, y + 40))
    x0 = 1290
    card(c, (x0, y + 40, W - PAD, y + 640), t, 30)
    draw_text(c, (x0 + 40, y + 85), "COLOUR THEME", 28, t["muted"], True, "lm")
    for i, col in enumerate([t["primary"], t["secondary"], t["accent"], t["background"]]):
        cxp = x0 + 90 + i * 130
        c.paste(Image.new("RGBA", (96, 96), rgba(t["border"])), (cxp - 48, y + 140), _circle_mask(96))
        c.paste(Image.new("RGBA", (88, 88), rgba(col)), (cxp - 44, y + 144), _circle_mask(88))
    pts = ["Edit dropdown lists in Settings" if sett else "Change categories and labels", "Add or remove your own rows", "Unprotect sheets any time (no password)"]
    ys = y + 290
    for p in pts:
        icon(c, "check", x0 + 58, ys + 48, 24, t["primary"])
        draw_block(c, (x0 + 100, ys, W - PAD - 24, ys + 96), p, t["text"], 32, 20, True, "left", "middle", 1.1)
        ys += 112


def _circle_mask(d: int):
    from design import _circle
    return _circle(d // 2)


def included(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "What's Included", "Everything you need in one download")
    items = [("doc", f"Excel workbook (.xlsx)", f"{cx.n} worksheets with formulas, dropdowns and a dashboard"),
             ("doc", "Instruction guide (PDF)", "Step-by-step guide to every worksheet"),
             ("play", "Video tutorial (MP4)", "A short demonstration of the workbook")]
    ys = y + 20
    for ic, head, sub in items:
        card(c, (PAD, ys, 1130, ys + 210), t, 30)
        icon(c, ic, PAD + 85, ys + 105, 48, t["primary"] if ic != "play" else "E02424")
        draw_block(c, (PAD + 170, ys + 28, 1100, ys + 100), head, t["text"], 46, 28, True, "left", "middle")
        draw_block(c, (PAD + 170, ys + 102, 1100, ys + 190), sub, t["muted"], 32, 20, False, "left", "top", 1.15)
        ys += 245
    x, yy = 1200, y + 20
    draw_text(c, (x, yy + 20), "WORKSHEETS", 28, t["muted"], True, "lm")
    yy += 60
    for s in cx.sheets[:12]:
        w = int(__import__("design").get_font(32, True).getlength(s["name"])) + 56
        if x + w > W - PAD:
            x, yy = 1200, yy + 82
        pill(c, x, yy, s["name"], t["surface"], t["text"], 32, 26, 12, outline=t["border"])
        x += w + 14


def compat(c, cx: Ctx):
    t = cx.t
    y = _title(c, cx, "Works Where You Work", "No macros, no add-ins, no subscription needed")
    cards = [("Microsoft Excel", "Open the .xlsx file on Windows or Mac", "grid"),
             ("Google Sheets", "Upload to Google Drive and open with Sheets", "grid"),
             ("Easy to Use", "Colour-coded input cells and built-in instructions", "check")]
    cw = (W - 2 * PAD - 80) // 3
    for i, (head, sub, ic) in enumerate(cards):
        x = PAD + i * (cw + 40)
        card(c, (x, y + 40, x + cw, y + 640), t, 36)
        icon(c, ic, x + cw // 2, y + 180, 80, t["primary"] if i < 2 else t["accent"])
        draw_block(c, (x + 30, y + 300, x + cw - 30, y + 400), head, t["text"], 54, 30, True, "center", "middle")
        draw_block(c, (x + 40, y + 410, x + cw - 40, y + 620), sub, t["muted"], 36, 22, False, "center", "top", 1.2)
    pill(c, W // 2 - 460, y + 720, f"Instant Download | {cx.n} Tabs | Easy to Use", t["primary"], t["header_text"], 44, 50, 22)


def final(c, cx: Ctx):
    t = cx.t
    draw_block(c, (PAD, 90, 880, 520), _case(cx.bp["product_name"], cx.style), t["text"], 104, 52, True, "left", "top", 1.04)
    y = 560
    for f in cx.features[:5]:
        icon(c, "check", PAD + 30, y + 40, 28, t["primary"])
        draw_block(c, (PAD + 80, y, 900, y + 82), f, t["text"], 38, 22, True, "left", "middle", 1.1)
        y += 100
    paste_with_shadow(c, _laptop_dash(cx, 860), (1030, 200))
    paste_with_shadow(c, cx.mock(next((s["name"] for s in cx.sheets if s["type"] == "summary"), None), 520, max_h=520), (1330, 840), 14, 90)
    pill(c, PAD, H - 190, "Instant Download", t["primary"], t["header_text"], 52, 60, 26)
    pill(c, PAD + 560, H - 190, "Google Sheets | Excel", t["surface"], t["text"], 40, 40, 24, outline=t["primary"])


FUNCS = dict(hero=hero, dashboard=dashboard, overview=overview, features=features, charts=charts, tracking=tracking, custom=custom,
             included=included, compat=compat, final=final)


def pick_concepts(cx: Ctx, count: int) -> list[str]:
    ok = []
    for k in PRIORITY:
        if k == "charts" and not (cx.dash and cx.dash.get("charts")):
            continue
        if k == "tracking" and not cx.summ:
            continue
        ok.append(k)
    chosen = ok[:count]
    return [k for k in CONCEPTS if k in chosen]


def make_thumbnails(bp: dict, previews: dict[str, Image.Image], theme: dict, style: dict | None, count: int, out_dir: Path,
                    progress: ProgressFn = noop_progress, only: list[str] | None = None) -> list[Path]:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    cx = Ctx(bp, previews, theme, style or {})
    kinds = pick_concepts(cx, count)
    paths = []
    for i, k in enumerate(kinds):
        progress(i / len(kinds), f"Thumbnail {i + 1}/{len(kinds)}: {k}")
        if only and k not in only:
            paths.append(out_dir / f"thumb_{CONCEPTS.index(k) + 1:02d}_{k}.png")
            continue
        canvas = background((W, H), theme, i)
        FUNCS[k](canvas, cx)
        if bp.get("brand"):
            draw_text(canvas, (W - PAD, H - 44), str(bp["brand"])[:40], 34, theme["muted"], True, "rm")
        p = out_dir / f"thumb_{CONCEPTS.index(k) + 1:02d}_{k}.png"
        canvas.convert("RGB").save(p, "PNG", optimize=True)
        paths.append(p)
    return paths
