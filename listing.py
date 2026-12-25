"""Etsy listing text (title, 13 tags, description) and the package README, generated from the blueprint.

Everything is derived from the real workbook structure - no AI tokens and no invented claims.
"""
from __future__ import annotations

import re


def _trim(s: str, n: int) -> str:
    if len(s) <= n:
        return s
    cut = s[:n].rsplit(" ", 1)[0].rstrip(" |,-")
    return cut or s[:n]


def _clean_tag(t: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", t.lower())).strip()


def build_listing(bp: dict) -> dict:
    name = bp["product_name"]
    sheets = [s for s in bp["sheets"] if s["type"] in ("table", "summary")]
    names = [s["name"] for s in sheets]
    title = _trim(" | ".join([name, "Excel & Google Sheets Template", *names[:2], "Instant Download"]), 140)

    cands = [name, "excel template", "google sheets", "spreadsheet template", "excel dashboard", "digital download", "instant download"]
    cands += [n for n in names]
    for w in re.split(r"[,/]| and ", bp.get("niche") or ""):
        w = w.strip()
        if len(w) > 3:
            cands += [w, w + " template", w + " tracker"]
    cands += ["excel planner", "editable template", "spreadsheet tracker", "automated excel", "google sheets template", "tracker template"]
    tags: list[str] = []
    for c in cands:
        t = _clean_tag(c)
        if 3 <= len(t) <= 20 and t not in tags:
            tags.append(t)
        elif len(t) > 20:  # shorten a long phrase to its first words that fit
            short = _trim(t, 20)
            if len(short) >= 3 and short not in tags:
                tags.append(short)
        if len(tags) == 13:
            break

    dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
    L: list[str] = [f"{name}" + (f" - {bp['tagline']}" if bp.get("tagline") else ""), ""]
    if bp.get("purpose"):
        L += [bp["purpose"], ""]
    L += ["WHAT'S INCLUDED", "• Excel workbook (.xlsx), customer version: blank and ready to use",
          "• Excel workbook (.xlsx), sample-data version: see every formula and chart working",
          "• PDF instruction guide", "• Short video tutorial (MP4)", ""]
    L += [f"WORKSHEETS ({len(bp['sheets'])})"]
    for i, s in enumerate(bp["sheets"], 1):
        L.append(f"{i}. {s['name']}" + (f" - {s['description']}" if s.get("description") else ""))
    L += ["", "FEATURES"]
    for f in bp.get("features") or []:
        L.append("• " + f)
    if dash and dash.get("kpis"):
        L.append("• Dashboard cards: " + ", ".join(k["label"] for k in dash["kpis"]))
    if dash and dash.get("charts"):
        L.append("• Charts: " + ", ".join(c.get("title") or c["sheet"] for c in dash["charts"]))
    L += ["", "HOW IT WORKS"]
    for i, s in enumerate(bp.get("instructions") or ["Enter your data in the highlighted input cells.", "Open the Dashboard to see results update automatically."], 1):
        L.append(f"{i}. {s}")
    L += ["", "COMPATIBILITY",
          "• Microsoft Excel (Windows and Mac): open the .xlsx file.",
          "• Google Sheets: upload the .xlsx to Google Drive and open it with Google Sheets. Check formulas and formatting after import, because some Excel styling can look different.",
          "• No macros, no add-ins.", "",
          "GOOD TO KNOW",
          "• This is a digital download. No physical item will be shipped.",
          "• Sheets are protected without a password so formulas are not overwritten by accident; you can unprotect them at any time.",
          "• Sample data in the preview version is for demonstration only."]
    return {"title": title, "tags": tags, "description": "\n".join(L)}


def listing_text(listing: dict) -> str:
    return ("TITLE (max 140 characters)\n" + listing["title"] + f"\n[{len(listing['title'])} characters]\n\n"
            "TAGS (13, max 20 characters each)\n" + ", ".join(listing["tags"]) + "\n\n"
            "DESCRIPTION\n" + listing["description"] + "\n")


def build_readme(bp: dict, files: dict[str, bool], notes: list[str]) -> str:
    slug_lines = {
        "Workbook/…-customer-blank.xlsx": "The workbook for your customers: blank input cells.",
        "Workbook/…-sample-data.xlsx": "Same workbook filled with demo data, to see how it works.",
        "Guide/…-guide.pdf": "Step-by-step instruction guide.",
        "Thumbnails/*.png": "Etsy listing images (2000 x 1500 px).",
        "Video/…-demo.mp4": "Short how-to video.",
        "Listing/product-description.txt": "Etsy title, tags and description.",
        "Blueprint/…-blueprint.json": "The machine-readable product plan and validation report.",
    }
    out = [f"{bp['product_name']} - product package", "=" * 60, "", "CONTENTS"]
    out += [f"  {k:<36} {v}" for k, v in slug_lines.items()]
    missing = [k for k, ok in files.items() if not ok]
    if missing:
        out += ["", "NOT INCLUDED (generation failed or was unavailable):"] + [f"  - {m}" for m in missing]
    out += ["", "HOW TO USE", "  1. Open the sample-data workbook first to see the dashboard working.",
            "  2. Sell/deliver the customer-blank workbook. Dropdown lists on the Settings sheet contain example items: replace them with your own.",
            "  3. Upload the thumbnails to your Etsy listing and paste the text from Listing/product-description.txt.",
            "  4. Read the PDF guide and watch the video before publishing so you can answer customer questions.", "",
            "GOOGLE SHEETS", "  Upload the .xlsx to Google Drive, right-click > Open with > Google Sheets, then check formulas, dropdowns and formatting.",
            "  The file is an Excel workbook; it is not a native Google Sheets document until you convert it.", ""]
    if notes:
        out += ["NOTES"] + [f"  - {n}" for n in notes if n and not n.startswith("Traceback")] + [""]
    out += ["Before publishing, check the thumbnails and text yourself. Do not add claims the product does not support."]
    return "\n".join(out)
