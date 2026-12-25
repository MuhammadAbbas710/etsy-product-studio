"""Orchestration: prompt/reference/voice -> blueprint -> workbooks + thumbnails + video + PDF + listing + README + ZIPs.

Also contains the *selective regeneration* functions (thumbnails / PDF / video only) so the user never has to
rebuild everything for a small change.
"""
from __future__ import annotations

import copy
import json
import re
import shutil
import traceback
from dataclasses import dataclass, field
from pathlib import Path

import ai_engine
import blueprints
import listing as listing_mod
import voice_engine
from config import THUMB_DEFAULT, VIDEO_DEFAULT, tts_model
from design import match_preset, resolve_theme
from excel_engine import build_workbook
from pdf_engine import build_guide
from preview_engine import render_previews
from thumbnail_engine import make_thumbnails
from utils import ProgressFn, cleanup_old_runs, make_zip, new_run_dir, noop_progress, slugify
from validator import (WorkbookCheck, check_dashboard_response, check_media, check_workbook, normalize_blueprint)
from video_engine import build_narration, render_video


@dataclass
class Settings:
    thumb_count: int = THUMB_DEFAULT
    video_seconds: int = VIDEO_DEFAULT
    voiceover: bool = True
    theme: str | None = None           # preset key, or None = automatic
    font: str | None = None
    custom: dict | None = None         # {"primary","secondary","accent","background"} when the user picks custom colours
    currency: str = "$"
    category: str | None = None
    brand: str = ""
    use_ai: bool = True


@dataclass
class Package:
    run_dir: Path
    bp: dict
    style: dict
    theme: dict
    xlsx: Path | None = None            # sample-data version (validated, used for previews)
    xlsx_blank: Path | None = None      # customer version
    check: WorkbookCheck | None = None
    check_blank: WorkbookCheck | None = None
    preview_mode: str = ""
    previews: dict = field(default_factory=dict)
    thumbs: list[Path] = field(default_factory=list)
    thumbs_zip: Path | None = None
    video: Path | None = None
    pdf: Path | None = None
    json_path: Path | None = None
    listing: dict = field(default_factory=dict)
    listing_path: Path | None = None
    readme_path: Path | None = None
    package_zip: Path | None = None
    warnings: list[str] = field(default_factory=list)
    corrections: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    media_checks: list[dict] = field(default_factory=list)
    voice: str = ""
    source: str = ""


def _sub(progress: ProgressFn, lo: float, hi: float) -> ProgressFn:
    return lambda f, m: progress(lo + (hi - lo) * max(0.0, min(1.0, f)), m)


def make_blank(bp: dict) -> dict:
    """Customer version: same structure and formulas, but no demonstration data."""
    b = copy.deepcopy(bp)
    for s in b["sheets"]:
        if s["type"] == "table":
            s["sample_rows"] = []
        elif s["type"] == "summary":
            for c in s["columns"]:
                if c.get("values"):
                    c["values"] = []
    return b


# =============================================================================
# Blueprint creation
# =============================================================================


def prompt_theme(prompt: str) -> str | None:
    for w in re.findall(r"[a-z]+", (prompt or "").lower()):
        p = match_preset(w) if w not in ("dark", "black", "gold") else None
        if p:
            return p
    return "charcoal_gold" if re.search(r"dark ?mode|dark theme|black", (prompt or "").lower()) else None


def create_blueprint(prompt: str, settings: Settings, client, ref_bytes: bytes | None = None, audio: tuple[bytes, str] | None = None,
                     progress: ProgressFn = noop_progress, colour_bytes: bytes | None = None, excel_text: str = "") -> tuple[dict, dict, list[str], str, str]:
    """Returns (blueprint, style, warnings, source label, final prompt text). Corrections are stored in bp['_corrections']."""
    warnings: list[str] = []
    text = (prompt or "").strip()
    style: dict = {}
    if audio and client is not None:
        progress(0.05, "Transcribing voice instructions")
        try:
            spoken = ai_engine.transcribe(client, audio[0], audio[1])
            if spoken:
                text = (text + "\n" + spoken).strip()
                warnings.append(f"Voice understood: \"{spoken[:200]}\"")
        except ai_engine.AIError as e:
            warnings.append(f"Voice could not be transcribed ({e}). Type your instructions instead.")
    elif audio:
        warnings.append("Voice input needs a Gemini API key; it was ignored.")
    if not text:
        text = settings.category or "Complete automated budget and savings planner with dashboard"
        warnings.append("No instructions given, so the product was created from the category / a default budget planner.")
    if settings.category and settings.category.lower() not in text.lower():
        text = f"Product category: {settings.category}.\n{text}"
    if excel_text:
        text += "\n" + excel_text
    if ref_bytes:
        progress(0.15, "Analysing reference thumbnail")
        try:
            style = ai_engine.analyze_reference(client if settings.use_ai else None, ref_bytes)
        except ai_engine.AIError as e:
            style = ai_engine.analyze_reference(None, ref_bytes)
            warnings.append(f"Reference style analysed locally ({e}).")
    colour_pal = None
    if colour_bytes:
        try:
            colour_pal = ai_engine.palette_from_image(colour_bytes)
        except Exception:
            warnings.append("The colour reference image could not be read; it was ignored.")
    theme_hint = settings.theme or prompt_theme(text)
    raw, source = None, "offline builder"
    if client is not None and settings.use_ai:
        progress(0.3, "Gemini is planning the product blueprint (up to ~2 minutes for big products)")
        try:
            raw = ai_engine.generate_blueprint(client, text, theme_hint, settings.currency, style)
            source = "Gemini"
        except ai_engine.AIError as e:
            warnings.append(f"{e} Using the offline builder instead.")
    report = normalize_blueprint(raw, settings.currency) if raw is not None else None
    if report is not None and not report.ok:
        warnings.append("Gemini's blueprint was invalid (" + "; ".join(report.errors[:2]) + "). Using the offline builder instead.")
        report, source = None, "offline builder"
    if report is None:
        report = normalize_blueprint(blueprints.fallback_blueprint(text, theme_hint, settings.currency), settings.currency)
    bp = report.bp
    bp["_corrections"] = list(report.warnings)
    # Theme priority: custom colours > chosen design theme > colour reference image > colours written in the prompt > reference thumbnail
    prompt_pal = ai_engine.parse_palette(text)
    if settings.custom:
        bp["theme"] = {**settings.custom, **({"font": settings.font} if settings.font else {})}
    elif settings.theme:
        bp["theme"] = {"name": settings.theme, **({"font": settings.font} if settings.font else {})}
    elif colour_pal:
        bp["theme"] = {**colour_pal}
        warnings.append("Theme colours were taken from your colour reference image.")
    elif prompt_pal:
        bp["theme"] = dict(prompt_pal)
        warnings.append("Colours from your prompt were applied to the theme.")
    elif style.get("palette") and ref_bytes:
        bp["theme"] = {**style["palette"], "dark": bool(style.get("dark"))}
    bp["brand"] = settings.brand.strip()[:40]
    bp["category"] = settings.category or ""
    bp["features"] = list(bp.get("features") or []) or blueprints.derive_features(bp)
    return bp, style, warnings, source, text


# =============================================================================
# Build every deliverable
# =============================================================================


def build_package(bp: dict, style: dict, settings: Settings, client=None, progress: ProgressFn = noop_progress,
                  run_dir: Path | None = None, make_video: bool = True) -> Package:
    cleanup_old_runs()
    run_dir = run_dir or new_run_dir(bp["product_name"])
    work = run_dir / "_work"
    work.mkdir(parents=True, exist_ok=True)
    slug = slugify(bp["product_name"])
    theme = resolve_theme(bp.get("theme"))
    pkg = Package(run_dir=run_dir, bp=bp, style=style or {}, theme=theme, corrections=list(bp.get("_corrections", [])))

    progress(0.02, "Building Excel workbooks (sample-data and customer versions)")
    res = build_workbook(bp, run_dir / f"{slug}-sample-data.xlsx")
    pkg.xlsx = res.path
    blank_bp = make_blank(bp)
    pkg.xlsx_blank = build_workbook(blank_bp, run_dir / f"{slug}-customer-blank.xlsx").path

    progress(0.12, "Quality check: recalculating formulas with LibreOffice when available")
    pkg.check = check_workbook(res.path, bp, res.layouts, work)
    if pkg.check.recalculated:
        progress(0.17, "Quality check: testing that the dashboard reacts to new data")
        pkg.check.checks.append(check_dashboard_response(res.path, bp, pkg.check.kpi_values, work))
    else:
        pkg.notes.append("LibreOffice was not available, so formulas were not recalculated here. Excel calculates them when the file is opened. "
                         "Formula validation is therefore NOT complete.")
    pkg.check_blank = check_workbook(pkg.xlsx_blank, blank_bp, res.layouts, work / "blank", recalc=pkg.check.recalculated)
    if pkg.check.formula_errors:
        pkg.warnings.append("Formula errors found: " + "; ".join(pkg.check.formula_errors[:3]))
    if pkg.check_blank.formula_errors:
        pkg.warnings.append("The blank customer version shows formula errors when empty: " + "; ".join(pkg.check_blank.formula_errors[:3]))

    progress(0.25, "Rendering workbook previews")
    pkg.previews, pkg.preview_mode = render_previews(bp, work, theme, _sub(progress, 0.25, 0.32))
    if pkg.preview_mode == "fallback":
        pkg.notes.append("Previews were drawn with the built-in fallback renderer (LibreOffice not available), not from the real workbook.")

    progress(0.34, "Designing thumbnails")
    pkg.thumbs = make_thumbnails(bp, pkg.previews, theme, style, settings.thumb_count, run_dir / "thumbnails", _sub(progress, 0.34, 0.55))
    pkg.thumbs_zip = make_zip({p.name: p for p in pkg.thumbs}, run_dir / f"{slug}-thumbnails.zip")

    progress(0.57, "Writing instruction guide (PDF)")
    pkg.pdf = build_guide(bp, theme, pkg.previews, run_dir / f"{slug}-guide.pdf")

    if make_video:
        pkg = build_video_only(pkg, settings, client, _sub(progress, 0.6, 0.93), slug)

    progress(0.95, "Writing listing text, README and package")
    pkg.listing = listing_mod.build_listing(bp)
    pkg.listing_path = run_dir / "product-description.txt"
    pkg.listing_path.write_text(listing_mod.listing_text(pkg.listing), encoding="utf-8")
    save_json(pkg)
    finalize(pkg, slug)
    shutil.rmtree(work, ignore_errors=True)
    progress(1.0, "Done")
    return pkg


def ensure_previews(pkg: Package) -> None:
    """History-loaded products have no cached previews; render them again only when needed."""
    if pkg.previews:
        return
    work = pkg.run_dir / "_work"
    work.mkdir(parents=True, exist_ok=True)
    pkg.previews, pkg.preview_mode = render_previews(pkg.bp, work, pkg.theme)
    shutil.rmtree(work, ignore_errors=True)


def build_video_only(pkg: Package, settings: Settings, client, progress: ProgressFn, slug: str | None = None) -> Package:
    slug = slug or slugify(pkg.bp["product_name"])
    ensure_previews(pkg)
    work = pkg.run_dir / "_work"
    work.mkdir(parents=True, exist_ok=True)
    captions = build_narration(pkg.bp, settings.video_seconds) if settings.voiceover else None
    audio = None
    pkg.voice = ""
    if settings.voiceover and captions:
        progress(0.02, "Creating voice-over")
        script = " ".join(c for c in captions if c)
        audio, pkg.voice = voice_engine.synthesize(script, work, client if settings.use_ai else None, tts_model())
        if audio is None:
            pkg.notes.append("Voice-over could not be created (no internet access to the speech service); the video has captions only.")
    progress(0.1, "Rendering video")
    try:
        pkg.video = render_video(pkg.bp, pkg.previews, pkg.theme, pkg.style, settings.video_seconds, pkg.run_dir / f"{slug}-demo.mp4",
                                 audio, captions, _sub(progress, 0.1, 1.0))
    except Exception as e:  # keep the rest of the package usable, but never hide the failure
        pkg.video = None
        pkg.warnings.append(f"Video could not be rendered: {str(e)[:200]}")
        pkg.notes.append(traceback.format_exc(limit=2))
    shutil.rmtree(work, ignore_errors=True)
    return pkg


def regen_thumbnails(pkg: Package, settings: Settings, title: str | None = None, tagline: str | None = None, brand: str | None = None,
                     count: int | None = None, progress: ProgressFn = noop_progress) -> Package:
    """Redraw only the thumbnails (optionally with different headline text / brand / quantity)."""
    ensure_previews(pkg)
    bp = copy.deepcopy(pkg.bp)
    if title:
        bp["product_name"] = title.strip()[:70]
    if tagline is not None and tagline.strip():
        bp["tagline"] = tagline.strip()[:90]
    if brand is not None:
        bp["brand"] = brand.strip()[:40]
    folder = pkg.run_dir / "thumbnails"
    for old in folder.glob("thumb_*.png"):
        old.unlink()
    pkg.thumbs = make_thumbnails(bp, pkg.previews, pkg.theme, pkg.style, count or settings.thumb_count, folder, progress)
    slug = slugify(pkg.bp["product_name"])
    pkg.thumbs_zip = make_zip({p.name: p for p in pkg.thumbs}, pkg.run_dir / f"{slug}-thumbnails.zip")
    save_json(pkg)
    finalize(pkg, slug)
    return pkg


def regen_pdf(pkg: Package) -> Package:
    ensure_previews(pkg)
    slug = slugify(pkg.bp["product_name"])
    pkg.pdf = build_guide(pkg.bp, pkg.theme, pkg.previews, pkg.run_dir / f"{slug}-guide.pdf")
    finalize(pkg, slug)
    return pkg


def save_json(pkg: Package) -> None:
    slug = slugify(pkg.bp["product_name"])
    bp = {k: v for k, v in pkg.bp.items() if k != "_corrections"}
    data = {"blueprint": bp, "style": {k: v for k, v in pkg.style.items()},
            "validation": {"checks": pkg.check.checks if pkg.check else [], "kpi_values": pkg.check.kpi_values if pkg.check else {},
                           "recalculated_with_libreoffice": bool(pkg.check and pkg.check.recalculated),
                           "blank_version_errors": pkg.check_blank.formula_errors if pkg.check_blank else []},
            "corrections": pkg.corrections, "warnings": pkg.warnings, "notes": [n for n in pkg.notes if not n.startswith("Traceback")],
            "source": pkg.source}
    pkg.json_path = pkg.run_dir / f"{slug}-blueprint.json"
    pkg.json_path.write_text(json.dumps(data, indent=2, default=str, ensure_ascii=False), encoding="utf-8")


def finalize(pkg: Package, slug: str) -> None:
    present = {"Workbook (customer version)": pkg.xlsx_blank, "Workbook (sample-data version)": pkg.xlsx, "PDF guide": pkg.pdf,
               "Thumbnails": pkg.thumbs[0] if pkg.thumbs else None, "Video": pkg.video, "Listing text": pkg.listing_path}
    ok_map = {k: bool(v and Path(v).exists()) for k, v in present.items()}
    pkg.readme_path = pkg.run_dir / "README.txt"
    pkg.readme_path.write_text(listing_mod.build_readme(pkg.bp, ok_map, pkg.warnings + pkg.notes), encoding="utf-8")
    files: dict[str, Path] = {}
    if pkg.xlsx_blank:
        files[f"Workbook/{pkg.xlsx_blank.name}"] = pkg.xlsx_blank
    if pkg.xlsx:
        files[f"Workbook/{pkg.xlsx.name}"] = pkg.xlsx
    if pkg.pdf:
        files[f"Guide/{pkg.pdf.name}"] = pkg.pdf
    for p in pkg.thumbs:
        files[f"Thumbnails/{p.name}"] = p
    if pkg.video:
        files[f"Video/{pkg.video.name}"] = pkg.video
    if pkg.listing_path:
        files["Listing/product-description.txt"] = pkg.listing_path
    if pkg.json_path:
        files[f"Blueprint/{pkg.json_path.name}"] = pkg.json_path
    files["README.txt"] = pkg.readme_path
    pkg.package_zip = make_zip(files, pkg.run_dir / f"{slug}-product-package.zip")
    labelled = {p.name: p for p in pkg.thumbs}
    for lab, p in (("Thumbnail ZIP", pkg.thumbs_zip), ("Video", pkg.video), ("PDF guide", pkg.pdf), ("Blueprint JSON", pkg.json_path),
                   ("Listing text", pkg.listing_path), ("README", pkg.readme_path), ("Package ZIP", pkg.package_zip)):
        if p:
            labelled[lab] = p
    pkg.media_checks = check_media(labelled)
    for lab, p, chk in (("Excel workbook (customer version)", pkg.xlsx_blank, pkg.check_blank), ("Excel workbook (sample-data version)", pkg.xlsx, pkg.check)):
        ok = bool(p and Path(p).exists() and chk and chk.checks and chk.checks[0]["ok"])
        pkg.media_checks.insert(0, {"name": lab, "ok": ok, "detail": Path(p).name if p else "missing"})
    if pkg.video is None:
        pkg.media_checks.append({"name": "Video", "ok": False, "detail": "not created - see warnings"})
