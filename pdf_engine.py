"""Workbook instruction guide (PDF) generated with ReportLab from the blueprint."""
from __future__ import annotations

import io
from pathlib import Path

from PIL import Image
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (BaseDocTemplate, Frame, Image as RLImage, KeepTogether, PageBreak, PageTemplate, Paragraph, Spacer, Table,
                                TableStyle)
from xml.sax.saxutils import escape

from blueprints import derive_features


def _c(hexv: str):
    return colors.HexColor("#" + hexv)


def build_guide(bp: dict, theme: dict, previews: dict[str, Image.Image], out: Path) -> Path:
    out = Path(out)
    PW, PH = landscape(A4)
    prim, acc, txt, mut = _c(theme["primary"]), _c(theme["accent"]), _c("1F2937"), _c("6B7280")
    soft = _c(theme["secondary"])
    h1 = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=26, leading=30, textColor=prim, spaceAfter=6)
    h2 = ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=15, leading=19, textColor=prim, spaceBefore=8, spaceAfter=4)
    body = ParagraphStyle("b", fontName="Helvetica", fontSize=10.5, leading=15, textColor=txt)
    small = ParagraphStyle("s", fontName="Helvetica", fontSize=9, leading=12, textColor=mut)
    cell = ParagraphStyle("c", fontName="Helvetica", fontSize=9.5, leading=12, textColor=txt)
    cellb = ParagraphStyle("cb", parent=cell, fontName="Helvetica-Bold")
    P = lambda s, st=body: Paragraph(escape(str(s)), st)

    def on_page(canv, doc):
        canv.saveState()
        canv.setFillColor(prim)
        canv.rect(0, PH - 9 * mm, PW, 9 * mm, stroke=0, fill=1)
        canv.setFillColor(colors.white)
        canv.setFont("Helvetica-Bold", 9)
        canv.drawString(15 * mm, PH - 6 * mm, bp["product_name"] + (f"  ·  {bp['brand']}" if bp.get("brand") else ""))
        canv.setFillColor(mut)
        canv.setFont("Helvetica", 8.5)
        canv.drawRightString(PW - 15 * mm, 8 * mm, f"Page {doc.page}")
        canv.drawString(15 * mm, 8 * mm, "Instruction guide")
        canv.restoreState()

    doc = BaseDocTemplate(str(out), pagesize=(PW, PH), leftMargin=15 * mm, rightMargin=15 * mm, topMargin=18 * mm, bottomMargin=16 * mm,
                          title=f"{bp['product_name']} - Instruction guide", author="Etsy Product Studio")
    frame = Frame(doc.leftMargin, doc.bottomMargin, PW - 30 * mm, PH - 34 * mm, id="f")
    doc.addPageTemplates([PageTemplate(id="p", frames=[frame], onPage=on_page)])

    def img_flow(name: str, max_w: float, max_h: float):
        im = previews.get(name)
        if im is None:
            return Spacer(1, 1)
        buf = io.BytesIO()
        im.convert("RGB").save(buf, "JPEG", quality=88)
        buf.seek(0)
        r = min(max_w / im.width, max_h / im.height)
        return RLImage(buf, width=im.width * r, height=im.height * r)

    story = [Spacer(1, 6 * mm), Paragraph(escape(bp["product_name"]), ParagraphStyle("t", parent=h1, fontSize=34, leading=38)),
             P(bp.get("tagline") or "Instruction guide", ParagraphStyle("tg", parent=body, fontSize=14, leading=18, textColor=mut)), Spacer(1, 5 * mm)]
    if bp.get("purpose"):
        story += [P(bp["purpose"]), Spacer(1, 3 * mm)]
    dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
    story.append(img_flow(dash["name"] if dash else bp["sheets"][0]["name"], PW - 60 * mm, 105 * mm))
    story += [PageBreak(), Paragraph("Getting started", h1)]
    steps = bp.get("instructions") or ["Enter your data in the highlighted input cells.", "Open the Dashboard to see everything update."]
    for i, s in enumerate(steps, 1):
        t = Table([[P(i, ParagraphStyle("n", parent=cellb, textColor=colors.white, alignment=1)), P(s)]], colWidths=[9 * mm, PW - 54 * mm])
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (0, 0), acc if theme["accent"] else prim), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5), ("LEFTPADDING", (1, 0), (1, 0), 8)]))
        story += [t, Spacer(1, 2 * mm)]
    story += [Paragraph("What you get", h2)]
    for f in (bp.get("features") or derive_features(bp)):
        story.append(P("•  " + f))
    story += [Paragraph("Colour guide", h2)]
    cg = Table([[P("Input cell", cellb), P("Tinted cells with a border: type here or pick from a dropdown.")],
                [P("Calculated cell", cellb), P("Shaded cells hold formulas. They calculate automatically and are protected.")]],
               colWidths=[40 * mm, PW - 85 * mm])
    cg.setStyle(TableStyle([("BACKGROUND", (0, 0), (0, 0), _c(theme["input"])), ("BACKGROUND", (0, 1), (0, 1), _c(theme["calc"])),
                            ("BOX", (0, 0), (-1, -1), 0.5, soft), ("INNERGRID", (0, 0), (-1, -1), 0.5, soft), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                            ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))
    story += [cg, Spacer(1, 4 * mm),
              P("Sheets are protected without a password so formulas are not overwritten by accident. To edit a sheet: Review > Unprotect Sheet "
                "(Excel) or Data > Protect sheets and ranges (Google Sheets). Formulas calculate automatically when the file opens.", small)]
    labels = {"instructions": "Guide", "dashboard": "Dashboard", "table": "Input sheet", "summary": "Automatic report", "settings": "Settings"}
    for s in [x for x in bp["sheets"] if x["type"] != "instructions"]:
        block = [Paragraph(f"{escape(s['name'])} <font size=10 color='#{theme['muted']}'>({labels[s['type']]})</font>", h1)]
        if s.get("description"):
            block.append(P(s["description"]))
        block.append(Spacer(1, 3 * mm))
        story += [PageBreak()] + block
        story.append(img_flow(s["name"], PW - 140 * mm if s["type"] in ("table", "summary") else PW - 60 * mm, 80 * mm))
        if s["type"] in ("table", "summary"):
            rows = [[P("Column", cellb), P("What goes here", cellb)]]
            for c in s["columns"]:
                if c.get("formula"):
                    what = "Calculated automatically - do not type here."
                elif c.get("list"):
                    what = f"Pick from the dropdown ({c['list']})."
                else:
                    what = {"date": "Enter a date.", "currency": "Enter an amount.", "number": "Enter a number.", "integer": "Enter a whole number.",
                            "percent": "Enter a percentage."}.get(c["kind"], "Enter text.")
                rows.append([P(c["name"], cell), P(what, cell)])
            tb = Table(rows[:16], colWidths=[50 * mm, 95 * mm], repeatRows=1)
            tb.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), soft), ("GRID", (0, 0), (-1, -1), 0.4, soft), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                    ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
            story += [Spacer(1, 3 * mm), tb]
        elif s["type"] == "dashboard":
            story += [Spacer(1, 3 * mm), P("Dashboard cards: " + ", ".join(k["label"] for k in s.get("kpis", [])) if s.get("kpis") else "")]
            if s.get("charts"):
                story.append(P("Charts: " + ", ".join(c.get("title") or c["sheet"] for c in s["charts"])))
    doc.build(story)
    return out
