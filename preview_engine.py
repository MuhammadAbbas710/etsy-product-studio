"""Workbook previews.

Primary path: build a one-page-per-sheet copy of the workbook, let LibreOffice (headless) render it to PDF
and rasterise each page, so thumbnails and video show the REAL workbook (real formulas, charts, colours).
Fallback (no LibreOffice): draw simplified Pillow previews from the blueprint structure and sample data.
"""
from __future__ import annotations

import shutil
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw

from design import (background, card, draw_block, draw_text, fill_rounded, get_font, mix, rgba, tint)
from excel_engine import _order_sheets, build_workbook
from utils import ProgressFn, find_soffice, lo_convert, noop_progress

DPI = 130


def _rasterise(pdf: Path, out_dir: Path) -> list[Image.Image]:
    imgs: list[Image.Image] = []
    try:
        import pymupdf as fitz  # type: ignore
    except Exception:
        try:
            import fitz  # type: ignore
        except Exception:
            fitz = None
    if fitz is not None:
        doc = fitz.open(pdf)
        for page in doc:
            pix = page.get_pixmap(dpi=DPI, alpha=False)
            imgs.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        doc.close()
        return imgs
    import subprocess

    if shutil.which("pdftoppm"):
        prefix = out_dir / "pg"
        subprocess.run(["pdftoppm", "-r", str(DPI), "-png", str(pdf), str(prefix)], check=False, timeout=120)
        for p in sorted(out_dir.glob("pg-*.png"), key=lambda x: int(x.stem.split("-")[-1])):
            imgs.append(Image.open(p).convert("RGB"))
    return imgs


def _crop_page(im: Image.Image) -> Image.Image:
    """Trim the white page margin around the sheet."""
    bg = Image.new("RGB", im.size, (255, 255, 255))
    box = ImageChops.difference(im, bg).getbbox()
    if not box:
        return im
    x0, y0, x1, y1 = box
    return im.crop((max(0, x0 + 2), max(0, y0 + 2), min(im.width, x1 - 2), min(im.height, y1 - 2)))


def render_previews(bp: dict, work: Path, theme: dict, progress: ProgressFn = noop_progress) -> tuple[dict[str, Image.Image], str]:
    """Returns ({sheet name: image}, mode) where mode is 'libreoffice' or 'fallback'."""
    work = Path(work)
    work.mkdir(parents=True, exist_ok=True)
    ordered = _order_sheets(bp)
    if find_soffice():
        try:
            progress(0.0, "Rendering real workbook pages")
            prev = work / "preview_build.xlsx"
            build_workbook(bp, prev, preview=True)
            pdf = lo_convert(prev, work, "pdf")
            if pdf:
                pages = _rasterise(pdf, work)
                if len(pages) >= len(ordered):
                    out = {s["name"]: _crop_page(pages[i]) for i, s in enumerate(ordered)}
                    return out, "libreoffice"
        except Exception:
            pass
    return _fallback(bp, ordered, theme), "fallback"


# ----------------------------------------------------------------------------- Pillow fallback


def _fallback(bp: dict, ordered: list[dict], theme: dict) -> dict[str, Image.Image]:
    out = {}
    for s in ordered:
        out[s["name"]] = _draw_sheet(bp, s, theme)
    return out


def _draw_sheet(bp: dict, sh: dict, t: dict) -> Image.Image:
    W, H = 1500, 950
    img = Image.new("RGBA", (W, H), rgba(t["background"]))
    fill_rounded(img, (40, 40, W - 40, 130), 0, t["primary"])
    draw_text(img, (70, 85), sh["name"] if sh["type"] != "dashboard" else f"{bp['product_name']} - Dashboard", 44, t["header_text"], True, "lm")
    desc = sh.get("description") or ""
    draw_text(img, (60, 160), desc[:110], 22, t["muted"], False, "lm")
    if sh["type"] == "dashboard":
        kp = sh.get("kpis", [])[:4]
        cw = (W - 80 - 3 * 24) // max(len(kp), 1) if kp else 0
        for i, k in enumerate(kp):
            x = 40 + i * (cw + 24)
            card(img, (x, 210, x + cw, 400), t, 16, shadow_on=False)
            draw_text(img, (x + cw / 2, 260), k["label"].upper()[:22], 20, t["muted"], True, "mm")
            draw_text(img, (x + cw / 2, 330), "auto", 46, t["primary"], True, "mm")
        for j, ch in enumerate(sh.get("charts", [])[:2]):
            x = 40 + j * (W // 2 - 20)
            card(img, (x, 440, x + W // 2 - 60, 900), t, 16, shadow_on=False)
            draw_text(img, (x + 30, 475), ch.get("title", ""), 26, t["text"], True, "lm")
            for b in range(7):
                h = 60 + (b * 53) % 220
                bx = x + 60 + b * 85
                fill_rounded(img, (bx, 850 - h, bx + 50, 850), 6, t["chart_colors"][b % 2])
    elif sh["type"] in ("table", "summary"):
        cols = [c["name"] for c in sh["columns"]]
        if sh["type"] == "summary":
            cols = [sh.get("label_header") or "Item"] + cols
        cols = cols[:8]
        cw = (W - 80) // max(len(cols), 1)
        for i, c in enumerate(cols):
            fill_rounded(img, (40 + i * cw, 210, 40 + (i + 1) * cw - 3, 260), 0, t["primary"])
            draw_text(img, (40 + i * cw + cw / 2, 235), c[:16], 21, t["header_text"], True, "mm")
        rows = sh.get("sample_rows") or [[""] * len(cols)] * 8
        for r in range(11):
            y = 266 + r * 44
            for i in range(len(cols)):
                fill_rounded(img, (40 + i * cw, y, 40 + (i + 1) * cw - 3, y + 40), 0, t["input"] if sh["type"] == "table" else t["calc"])
                if sh["type"] == "table" and r < len(rows) and i < len(rows[r]) and rows[r][i] is not None:
                    draw_text(img, (40 + i * cw + 10, y + 20), str(rows[r][i])[:16], 19, t["text"], False, "lm")
    else:
        for i, line in enumerate((bp.get("instructions") or [])[:6]):
            y = 230 + i * 110
            card(img, (60, y, W - 60, y + 90), t, 14, shadow_on=False)
            draw_text(img, (110, y + 45), f"{i + 1}", 34, t["primary"], True, "mm")
            draw_text(img, (160, y + 45), line[:95], 24, t["text"], False, "lm")
    return img.convert("RGB")
