"""Design toolkit shared by previews, thumbnails and video.

Contains the theme system (colour palettes used consistently by the workbook,
thumbnails and video) and Pillow drawing primitives: anti-aliased rounded
shapes, shadows, text fitting, badges, icons and device mockups.
"""
from __future__ import annotations

import re
from functools import lru_cache
from pathlib import Path
from typing import Callable, Iterable

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

from config import FONTS_DIR

# =============================================================================
# Colour helpers (hex strings without '#')
# =============================================================================


def norm_hex(value, default: str = "000000") -> str:
    s = str(value or "").strip().lstrip("#")
    if re.fullmatch(r"[0-9a-fA-F]{3}", s):
        s = "".join(ch * 2 for ch in s)
    return s.upper() if re.fullmatch(r"[0-9a-fA-F]{6}", s) else default


def hex_rgb(c: str) -> tuple[int, int, int]:
    c = norm_hex(c)
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def rgb_hex(t: Iterable[int]) -> str:
    r, g, b = (max(0, min(255, int(round(v)))) for v in t)
    return f"{r:02X}{g:02X}{b:02X}"


def mix(a: str, b: str, t: float) -> str:
    ra, rb = hex_rgb(a), hex_rgb(b)
    return rgb_hex(ra[i] * (1 - t) + rb[i] * t for i in range(3))


def tint(c: str, t: float) -> str:
    return mix(c, "FFFFFF", t)


def shade(c: str, t: float) -> str:
    return mix(c, "000000", t)


def luminance(c: str) -> float:
    r, g, b = (v / 255 for v in hex_rgb(c))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def readable_on(c: str) -> str:
    return "1F2937" if luminance(c) > 0.58 else "FFFFFF"


def rgba(c: str, a: int = 255) -> tuple[int, int, int, int]:
    r, g, b = hex_rgb(c)
    return r, g, b, a


# =============================================================================
# Theme system
# =============================================================================

PRESETS: dict[str, dict] = {
    "sage_green": dict(primary="4F7F68", secondary="A8C3A0", accent="E3B778", background="F4F8F3"),
    "ocean_blue": dict(primary="2F6DB5", secondary="8EC1E8", accent="F28C5B", background="F1F6FC"),
    "blush_pink": dict(primary="C9577E", secondary="F4C2D3", accent="6F9BB3", background="FFF5F8"),
    "lavender": dict(primary="6F5FB0", secondary="CBC2EC", accent="F0A55A", background="F6F4FC"),
    "sunset_peach": dict(primary="E07B54", secondary="F6C7A8", accent="3E6F8E", background="FFF5EE"),
    "slate_teal": dict(primary="2A7F86", secondary="9FD3D3", accent="F2B544", background="F1F8F8"),
    "charcoal_gold": dict(primary="D8B25A", secondary="5E81AC", accent="88C0D0", background="1F232B", dark=True),
    "midnight_blue": dict(primary="5B8DEF", secondary="9B7BF0", accent="4FD1C5", background="141B2D", dark=True),
    "minimal_gray": dict(primary="4B5563", secondary="D1D5DB", accent="10A37F", background="F5F6F7"),
    "neutral_sand": dict(primary="8A6F52", secondary="E6D9C6", accent="C2703D", background="FAF7F2"),
    "pastel_dream": dict(primary="8E7CC3", secondary="CFE8E1", accent="F4A6B8", background="FBF8FF"),
}
# Design themes offered in the UI: name -> (preset, Excel font)
DESIGN_THEMES = {
    "Minimalist": ("minimal_gray", "Calibri"), "Luxury": ("charcoal_gold", "Georgia"), "Corporate": ("ocean_blue", "Calibri"),
    "Modern": ("slate_teal", "Calibri"), "Neutral": ("neutral_sand", "Calibri"), "Pastel": ("pastel_dream", "Calibri"),
    "Elegant": ("lavender", "Cambria"),
}
ALIASES = {
    "sage": "sage_green", "green": "sage_green", "mint": "sage_green", "olive": "sage_green",
    "blue": "ocean_blue", "ocean": "ocean_blue", "navy": "midnight_blue", "midnight": "midnight_blue",
    "pink": "blush_pink", "blush": "blush_pink", "rose": "blush_pink",
    "purple": "lavender", "lilac": "lavender", "violet": "lavender",
    "orange": "sunset_peach", "peach": "sunset_peach", "coral": "sunset_peach", "sunset": "sunset_peach",
    "teal": "slate_teal", "aqua": "slate_teal",
    "dark": "charcoal_gold", "gold": "charcoal_gold", "charcoal": "charcoal_gold", "black": "charcoal_gold",
    "gray": "minimal_gray", "grey": "minimal_gray", "minimal": "minimal_gray", "minimalist": "minimal_gray",
    "sand": "neutral_sand", "beige": "neutral_sand", "neutral": "neutral_sand", "pastel": "pastel_dream",
    "luxury": "charcoal_gold", "corporate": "ocean_blue", "elegant": "lavender", "modern": "slate_teal",
}
PRESET_LABELS = {k: k.replace("_", " ").title() for k in PRESETS}


def match_preset(name: str | None) -> str | None:
    key = re.sub(r"[^a-z]+", "_", str(name or "").lower()).strip("_")
    if key in PRESETS:
        return key
    for word, preset in ALIASES.items():
        if word in key.split("_") or (len(word) > 3 and word in key):
            return preset
    return None


def resolve_theme(spec) -> dict:
    """Turn a loose theme description into a complete palette dictionary."""
    spec = spec if isinstance(spec, dict) else {"name": spec}
    preset_key = match_preset(spec.get("name")) or "ocean_blue"
    base = dict(PRESETS[preset_key])
    for k in ("primary", "secondary", "accent", "background"):
        if spec.get(k):
            base[k] = norm_hex(spec[k], base[k])
    dark = bool(spec.get("dark", base.get("dark", False)))
    if "background" in spec and spec.get("background") and "dark" not in spec:
        dark = luminance(base["background"]) < 0.25
    p, s, a, bg = base["primary"], base["secondary"], base["accent"], base["background"]
    if dark:
        surface = mix(bg, "FFFFFF", 0.07)
        text, muted = "E8EAF0", "9AA3B2"
        border = mix(bg, "FFFFFF", 0.20)
        input_fill = mix(bg, "FFFFFF", 0.15)
        calc = surface
        good, bad, warn = "7BD389", "FF8A8A", "FFC86B"
        good_bg, bad_bg, warn_bg = "1F4A2B", "5A2326", "5A4515"
    else:
        surface = "FFFFFF"
        text, muted = norm_hex(spec.get("text"), "2B2F36"), "6B7280"
        border = mix(p, "FFFFFF", 0.78)
        input_fill = mix(a, "FFFFFF", 0.86)
        calc = mix(p, "FFFFFF", 0.93)
        good, bad, warn = "2E7D32", "C62828", "B26A00"
        good_bg, bad_bg, warn_bg = "DFF3E4", "FBE0E0", "FFF1CC"
    header_text = readable_on(p)
    calc_header = shade(p, 0.28) if luminance(p) > 0.3 else tint(p, 0.18)
    return {
        "name": preset_key if not spec.get("name") else str(spec.get("name")),
        "preset": preset_key,
        "dark": dark,
        "font": str(spec.get("font") or "Calibri"),
        "primary": p, "secondary": s, "accent": a, "background": bg,
        "surface": surface, "text": text, "muted": muted, "border": border,
        "input": input_fill, "calc": calc, "header_text": header_text, "calc_header": calc_header,
        "good": good, "bad": bad, "warn": warn, "good_bg": good_bg, "bad_bg": bad_bg, "warn_bg": warn_bg,
        "chart_colors": [p, a, mix(s, p, 0.35), mix(a, p, 0.5), s, shade(p, 0.35)],
    }


# =============================================================================
# Fonts and text
# =============================================================================

_FONT_CANDIDATES = {
    True: [
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf",
    ],
    False: [
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
    ],
}


def _matplotlib_font(bold: bool) -> str | None:
    try:
        import matplotlib

        p = Path(matplotlib.get_data_path()) / "fonts" / "ttf" / ("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf")
        return str(p) if p.exists() else None
    except Exception:
        return None


@lru_cache(maxsize=256)
def get_font(size: int, bold: bool = True) -> ImageFont.FreeTypeFont:
    size = max(8, int(size))
    custom = FONTS_DIR / ("heading.ttf" if bold else "body.ttf")
    paths = [str(custom)] + _FONT_CANDIDATES[bold] + [_matplotlib_font(bold) or ""]
    for p in paths:
        if p and Path(p).exists():
            try:
                return ImageFont.truetype(p, size)
            except OSError:
                continue
    return ImageFont.load_default(size)


def wrap_text(s: str, font, max_w: float) -> list[str]:
    lines: list[str] = []
    for para in str(s).split("\n"):
        cur = ""
        for word in para.split():
            trial = f"{cur} {word}".strip()
            if font.getlength(trial) <= max_w or not cur:
                cur = trial
            else:
                lines.append(cur)
                cur = word
        lines.append(cur)
    return lines


def fit_block(s: str, max_w: int, max_h: int, max_size: int, min_size: int = 14, bold: bool = True, spacing: float = 1.15):
    size = int(max_size)
    while True:
        font = get_font(size, bold)
        lines = wrap_text(s, font, max_w)
        line_h = int(size * spacing)
        widest = max((font.getlength(l) for l in lines), default=0)
        if (line_h * len(lines) <= max_h and widest <= max_w) or size <= min_size:
            return font, lines, line_h
        size -= 2


def draw_block(img: Image.Image, box, s: str, fill: str, max_size: int, min_size: int = 14, bold: bool = True,
               align: str = "left", valign: str = "top", spacing: float = 1.15) -> tuple[int, int, int, int]:
    """Draw wrapped text that shrinks to fit `box`. Returns the used bounding box."""
    x0, y0, x1, y1 = (int(v) for v in box)
    font, lines, line_h = fit_block(s, x1 - x0, y1 - y0, max_size, min_size, bold, spacing)
    total_h = line_h * len(lines)
    y = y0 + {"top": 0, "middle": (y1 - y0 - total_h) // 2, "bottom": (y1 - y0 - total_h)}[valign]
    d = ImageDraw.Draw(img)
    widest = 0
    for line in lines:
        w = font.getlength(line)
        widest = max(widest, w)
        x = x0 if align == "left" else (x0 + (x1 - x0 - w) / 2 if align == "center" else x1 - w)
        d.text((x, y), line, font=font, fill=rgba(fill))
        y += line_h
    ux0 = x0 if align == "left" else (x0 + (x1 - x0 - widest) / 2 if align == "center" else x1 - widest)
    return int(ux0), int(y - total_h), int(ux0 + widest), int(y)


def draw_text(img: Image.Image, xy, s: str, size: int, fill: str, bold: bool = True, anchor: str = "la") -> None:
    ImageDraw.Draw(img).text(xy, s, font=get_font(size, bold), fill=rgba(fill), anchor=anchor)


# =============================================================================
# Shapes
# =============================================================================


@lru_cache(maxsize=64)
def _circle(r: int) -> Image.Image:
    big = Image.new("L", (8 * r, 8 * r), 0)
    ImageDraw.Draw(big).ellipse((0, 0, 8 * r - 1, 8 * r - 1), fill=255)
    return big.resize((2 * r, 2 * r), Image.LANCZOS)


def rounded_mask(size, radius: int) -> Image.Image:
    w, h = int(size[0]), int(size[1])
    r = int(max(0, min(radius, w // 2, h // 2)))
    if r <= 0:
        return Image.new("L", (w, h), 255)
    c = _circle(r)
    m = Image.new("L", (w, h), 255)
    m.paste(c.crop((0, 0, r, r)), (0, 0))
    m.paste(c.crop((r, 0, 2 * r, r)), (w - r, 0))
    m.paste(c.crop((0, r, r, 2 * r)), (0, h - r))
    m.paste(c.crop((r, r, 2 * r, 2 * r)), (w - r, h - r))
    return m


def _scale_alpha(mask: Image.Image, alpha: int) -> Image.Image:
    return mask if alpha >= 255 else mask.point(lambda v: v * alpha // 255)


def fill_rounded(img: Image.Image, box, radius: int, fill: str, outline: str | None = None, ow: int = 0, alpha: int = 255) -> None:
    x0, y0, x1, y1 = (int(v) for v in box)
    w, h = x1 - x0, y1 - y0
    if w <= 0 or h <= 0:
        return
    if outline and ow > 0:
        img.paste(Image.new("RGBA", (w, h), rgba(outline)), (x0, y0), _scale_alpha(rounded_mask((w, h), radius), alpha))
        fill_rounded(img, (x0 + ow, y0 + ow, x1 - ow, y1 - ow), max(0, radius - ow), fill, alpha=alpha)
        return
    img.paste(Image.new("RGBA", (w, h), rgba(fill)), (x0, y0), _scale_alpha(rounded_mask((w, h), radius), alpha))


def shadow(img: Image.Image, box, radius: int = 24, blur: int = 26, dy: int = 14, opacity: int = 70) -> None:
    x0, y0, x1, y1 = (int(v) for v in box)
    pad = blur * 3
    w, h = x1 - x0 + 2 * pad, y1 - y0 + 2 * pad
    m = Image.new("L", (w, h), 0)
    m.paste(rounded_mask((x1 - x0, y1 - y0), radius), (pad, pad))
    m = m.filter(ImageFilter.GaussianBlur(blur)).point(lambda v: v * opacity // 255)
    img.paste(Image.new("RGBA", (w, h), (15, 23, 42, 255)), (x0 - pad, y0 - pad + dy), m)


def card(img: Image.Image, box, theme: dict, radius: int = 28, fill: str | None = None, shadow_on: bool = True) -> None:
    if shadow_on:
        shadow(img, box, radius, blur=22, dy=10, opacity=55 if not theme["dark"] else 90)
    fill_rounded(img, box, radius, fill or theme["surface"], outline=theme["border"], ow=2)


def paste_rounded(img: Image.Image, src: Image.Image, xy, radius: int) -> None:
    src = src.convert("RGBA")
    img.paste(src, (int(xy[0]), int(xy[1])), rounded_mask(src.size, radius))


def cover(src: Image.Image, w: int, h: int, anchor=(0.0, 0.0)) -> Image.Image:
    src = src.convert("RGBA")
    scale = max(w / src.width, h / src.height)
    nw, nh = max(1, int(src.width * scale)), max(1, int(src.height * scale))
    r = src.resize((nw, nh), Image.LANCZOS)
    x = int((nw - w) * anchor[0])
    y = int((nh - h) * anchor[1])
    return r.crop((x, y, x + w, y + h))


def contain(src: Image.Image, w: int, h: int) -> Image.Image:
    src = src.convert("RGBA")
    scale = min(w / src.width, h / src.height)
    return src.resize((max(1, int(src.width * scale)), max(1, int(src.height * scale))), Image.LANCZOS)


def gradient(size, c1: str, c2: str, diagonal: bool = True) -> Image.Image:
    w, h = size
    x = np.linspace(0, 1, w)[None, :]
    y = np.linspace(0, 1, h)[:, None]
    t = (x * 0.45 + y * 0.55) if diagonal else y + 0 * x
    a, b = np.array(hex_rgb(c1), dtype=float), np.array(hex_rgb(c2), dtype=float)
    arr = (a[None, None, :] * (1 - t[..., None]) + b[None, None, :] * t[..., None]).astype(np.uint8)
    return Image.fromarray(arr, "RGB").convert("RGBA")


def background(size, theme: dict, variant: int = 0) -> Image.Image:
    """Soft branded background with translucent colour blobs."""
    w, h = size
    if theme["dark"]:
        img = gradient(size, shade(theme["background"], 0.1), mix(theme["background"], theme["primary"], 0.12))
    else:
        img = gradient(size, theme["background"], mix(theme["background"], theme["secondary"], 0.45))
    layer = Image.new("RGBA", size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    spots = [
        [(w * 0.92, h * 0.08, w * 0.34), (w * 0.05, h * 1.0, w * 0.30), (w * 0.62, h * 1.05, w * 0.22)],
        [(w * 0.05, h * 0.05, w * 0.30), (w * 0.95, h * 0.95, w * 0.34), (w * 0.40, h * -0.05, w * 0.18)],
        [(w * 1.0, h * 0.5, w * 0.32), (w * 0.0, h * 0.6, w * 0.26), (w * 0.5, h * 1.1, w * 0.25)],
    ][variant % 3]
    cols = [theme["secondary"], theme["accent"], theme["primary"]]
    alphas = [95, 70, 60] if not theme["dark"] else [70, 55, 60]
    for (cx, cy, r), c, a in zip(spots, cols, alphas):
        d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=rgba(c, a))
    layer = layer.filter(ImageFilter.GaussianBlur(38))
    return Image.alpha_composite(img, layer)


# =============================================================================
# Badges and icons
# =============================================================================


def pill(img: Image.Image, x: int, y: int, label: str, fill: str, fg: str, size: int = 34, px: int = 28, py: int = 15,
         outline: str | None = None, bold: bool = True) -> tuple[int, int]:
    font = get_font(size, bold)
    w, h = int(font.getlength(label) + 2 * px), size + 2 * py
    fill_rounded(img, (x, y, x + w, y + h), h // 2, fill, outline=outline, ow=3 if outline else 0)
    ImageDraw.Draw(img).text((x + w / 2, y + h / 2), label, font=font, fill=rgba(fg), anchor="mm")
    return w, h


def aa_layer(w: int, h: int, fn: Callable, scale: int = 4) -> Image.Image:
    big = Image.new("RGBA", (w * scale, h * scale), (0, 0, 0, 0))
    fn(ImageDraw.Draw(big), scale)
    return big.resize((w, h), Image.LANCZOS)


def icon(img: Image.Image, kind: str, cx: int, cy: int, r: int, bg: str, fg: str = "FFFFFF") -> None:
    """Round icon badge. kinds: check, bars, grid, calendar, star, doc, play."""
    size = 2 * r

    def draw(d, s):
        d.ellipse((0, 0, size * s - 1, size * s - 1), fill=rgba(bg))
        c = r * s
        u = r * s / 10  # unit
        f = rgba(fg)
        if kind == "check":
            d.line([(c - 4.2 * u, c + 0.2 * u), (c - 1.2 * u, c + 3.2 * u), (c + 4.4 * u, c - 3.4 * u)], fill=f, width=int(1.7 * u), joint="curve")
        elif kind == "bars":
            for i, hh in enumerate((3.0, 5.4, 7.6)):
                x0 = c - 4.6 * u + i * 3.3 * u
                d.rounded_rectangle((x0, c + 4 * u - hh * u, x0 + 2.2 * u, c + 4 * u), radius=0.6 * u, fill=f)
        elif kind == "grid":
            for i in range(2):
                for j in range(2):
                    x0, y0 = c - 4.6 * u + i * 5.0 * u, c - 4.6 * u + j * 5.0 * u
                    d.rounded_rectangle((x0, y0, x0 + 4.2 * u, y0 + 4.2 * u), radius=0.7 * u, fill=f)
        elif kind == "calendar":
            d.rounded_rectangle((c - 4.8 * u, c - 4.2 * u, c + 4.8 * u, c + 4.8 * u), radius=1.0 * u, outline=f, width=int(0.9 * u))
            d.rectangle((c - 4.8 * u, c - 4.2 * u, c + 4.8 * u, c - 1.8 * u), fill=f)
            for i in range(3):
                d.ellipse((c - 3.2 * u + i * 3.0 * u, c + 0.4 * u, c - 2.0 * u + i * 3.0 * u, c + 1.6 * u), fill=f)
        elif kind == "star":
            import math
            pts = []
            for k in range(10):
                ang = -math.pi / 2 + k * math.pi / 5
                rad = 5.4 * u if k % 2 == 0 else 2.4 * u
                pts.append((c + rad * math.cos(ang), c + rad * math.sin(ang)))
            d.polygon(pts, fill=f)
        elif kind == "doc":
            d.rounded_rectangle((c - 3.6 * u, c - 4.8 * u, c + 3.6 * u, c + 4.8 * u), radius=0.9 * u, outline=f, width=int(0.9 * u))
            for i in range(3):
                d.line([(c - 2 * u, c - 2 * u + i * 2.2 * u), (c + 2 * u, c - 2 * u + i * 2.2 * u)], fill=f, width=int(0.7 * u))
        elif kind == "play":
            d.polygon([(c - 2.4 * u, c - 3.6 * u), (c - 2.4 * u, c + 3.6 * u), (c + 3.8 * u, c)], fill=f)

    layer = aa_layer(size, size, draw)
    img.paste(layer, (int(cx - r), int(cy - r)), layer)


# =============================================================================
# Device mockups
# =============================================================================


def laptop(screen: Image.Image, width: int, aspect=(16, 10)) -> Image.Image:
    bez = max(6, int(width * 0.022))
    sw = int(width * 0.88)
    sh = int(sw * aspect[1] / aspect[0])
    lid_w, lid_h = sw + 2 * bez, sh + 2 * bez
    base_h = max(10, int(width * 0.03))
    out = Image.new("RGBA", (width, lid_h + base_h), (0, 0, 0, 0))
    lx = (width - lid_w) // 2
    fill_rounded(out, (lx, 0, lx + lid_w, lid_h), int(bez * 1.7), "1A1C21")
    paste_rounded(out, cover(screen, sw, sh, (0, 0)), (lx + bez, bez), int(bez * 0.45))
    ImageDraw.Draw(out).ellipse((width / 2 - 3, bez * 0.38, width / 2 + 3, bez * 0.38 + 6), fill=(60, 64, 72, 255))
    fill_rounded(out, (0, lid_h, width, lid_h + base_h), base_h // 2, "C7CBD2")
    fill_rounded(out, (int(width * 0.43), lid_h, int(width * 0.57), lid_h + max(4, base_h // 2)), base_h // 3, "9EA3AB")
    return out


def window(screen: Image.Image, width: int, theme: dict, tabs: list[str] | None = None, active: int = 0, aspect: float = 0.60) -> Image.Image:
    """App-window mockup with traffic-light dots and a sheet-tab bar like a spreadsheet app."""
    tb = max(24, int(width * 0.034))
    sh = int(width * aspect)
    bar = max(28, int(width * 0.04)) if tabs else 0
    H = tb + sh + bar
    out = Image.new("RGBA", (width, H), rgba("F3F4F6"))
    d = ImageDraw.Draw(out)
    d.rectangle((0, 0, width, tb), fill=rgba("E5E7EB"))
    for i, c in enumerate(("FF5F57", "FEBC2E", "28C840")):
        cx = tb * 0.9 + i * tb * 0.62
        d.ellipse((cx - tb * 0.2, tb / 2 - tb * 0.2, cx + tb * 0.2, tb / 2 + tb * 0.2), fill=rgba(c))
    out.paste(cover(screen, width, sh, (0, 0)), (0, tb))
    if tabs:
        d.rectangle((0, tb + sh, width, H), fill=rgba("E5E7EB"))
        fsz = max(11, int(bar * 0.40))
        x = int(bar * 0.4)
        for i, name in enumerate(tabs):
            f = get_font(fsz, i == active)
            label = name if len(name) <= 16 else name[:15] + "…"
            tw = int(f.getlength(label)) + int(bar * 0.8)
            if x + tw > width - 10:
                break
            if i == active:
                d.rectangle((x, tb + sh, x + tw, H), fill=rgba("FFFFFF"))
                d.rectangle((x, H - max(3, bar // 12), x + tw, H), fill=rgba(theme["primary"]))
            d.text((x + tw / 2, tb + sh + bar / 2), label, font=f, fill=rgba("1F2937" if i == active else "6B7280"), anchor="mm")
            x += tw + 2
    mask = rounded_mask(out.size, max(8, int(width * 0.012)))
    final = Image.new("RGBA", out.size, (0, 0, 0, 0))
    final.paste(out, (0, 0), mask)
    return final


def paste_with_shadow(canvas: Image.Image, mock: Image.Image, xy, radius: int = 18, opacity: int = 80) -> None:
    x, y = int(xy[0]), int(xy[1])
    shadow(canvas, (x, y, x + mock.width, y + mock.height), radius, blur=30, dy=22, opacity=opacity)
    canvas.alpha_composite(mock, (x, y))


def ease_out(t: float) -> float:
    t = max(0.0, min(1.0, t))
    return 1 - (1 - t) ** 3


def ease_in_out(t: float) -> float:
    t = max(0.0, min(1.0, t))
    return 3 * t * t - 2 * t * t * t
