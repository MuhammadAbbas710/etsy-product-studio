"""AI Etsy Product Studio - Streamlit app.

Idea (text / reference image / colour image / existing Excel / voice) -> Excel workbook (customer + sample versions),
5-10 Etsy thumbnails, PDF guide, how-to video, listing text, README and a final ZIP.
Run locally:  streamlit run app.py
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

import ai_engine
import blueprints
import history
import pipeline
import voice_engine
from config import (APP_NAME, CATEGORIES, MAX_EXCEL_UPLOAD_MB, MAX_IMAGE_MB, OUTPUT_ROOT, THUMB_DEFAULT, THUMB_MAX, THUMB_MIN, VIDEO_DEFAULT,
                    VIDEO_MAX, VIDEO_MIN, get_setting, text_model, tts_model)
from design import DESIGN_THEMES, PRESETS
from utils import find_soffice, human_size
from validator import normalize_blueprint

st.set_page_config(page_title=APP_NAME, page_icon="📊", layout="wide")
st.markdown("""
<style>
.block-container {padding-top: 1.4rem; max-width: 1280px;}
h1 {font-weight: 800; letter-spacing: -0.02em;}
div[data-testid="stMetricValue"] {font-size: 1.5rem;}
.stDownloadButton button, .stButton button {border-radius: 10px; font-weight: 600;}
.small {color: #6b7280; font-size: 0.9rem;}
</style>""", unsafe_allow_html=True)

SS = st.session_state
for _k, _v in (("pkg", None), ("log", []), ("session_key", ""), ("last_prompt", ""), ("settings", None), ("use_ai", True), ("page", "Dashboard"),
               ("history_notice", "")):
    SS.setdefault(_k, _v)

PAGES = ["Dashboard", "Create New Product", "Workbook Editor", "Thumbnail Studio", "Video Studio", "Product History", "Settings"]
ICONS = {"Dashboard": "🏠", "Create New Product": "🪄", "Workbook Editor": "✏️", "Thumbnail Studio": "🖼️", "Video Studio": "🎬",
         "Product History": "🗂️", "Settings": "⚙️"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
CURRENCIES = ["$", "€", "£", "¥", "₹", "C$", "A$", "R$", "Bs"]


# ----------------------------------------------------------------------------- helpers


def api_key() -> str:
    return ai_engine.get_api_key(SS.get("session_key"))


@st.cache_resource(show_spinner=False)
def _client_for(key: str):
    return ai_engine.get_client(key)


def get_client():
    key = api_key()
    if not key:
        return None
    try:
        return _client_for(key)
    except ai_engine.AIError:
        return None


def read_bytes(p) -> bytes:
    return Path(p).read_bytes() if p and Path(p).exists() else b""


def current_settings() -> pipeline.Settings:
    s = SS.get("settings") or pipeline.Settings()
    return pipeline.Settings(**{**s.__dict__, "use_ai": bool(SS.get("use_ai")) and bool(api_key())})


def run_with_progress(label: str, fn):
    bar = st.progress(0.0, text=label)
    status = st.status(label, expanded=True)

    def cb(frac: float, msg: str):
        bar.progress(max(0.0, min(1.0, frac)), text=msg)
        status.update(label=msg)

    try:
        out = fn(cb)
        status.update(label="Finished", state="complete", expanded=False)
        bar.progress(1.0, text="Done")
        return out
    except Exception as e:  # friendly error, app stays alive
        status.update(label="Something went wrong", state="error")
        st.error(f"{type(e).__name__}: {str(e)[:400]}")
        return None


def audio_input(label: str, key: str) -> tuple[bytes, str] | None:
    c1, c2 = st.columns(2)
    rec = c1.audio_input(label, key=f"rec_{key}")
    up = c2.file_uploader("...or upload audio", type=["wav", "mp3", "m4a", "ogg", "flac", "aac"], key=f"up_{key}")
    data, name = (rec.getvalue(), "recording.wav") if rec else ((up.getvalue(), up.name) if up else (None, ""))
    if not data:
        return None
    ok, msg, mime = voice_engine.validate_audio(data, name)
    if not ok:
        st.error(msg)
        return None
    return data, mime


def need_pkg() -> pipeline.Package | None:
    pkg = SS.get("pkg")
    if not pkg:
        st.info("No product open yet. Use **Create New Product**, or reopen one from **Product History**.")
    return pkg


def dl(label: str, path, mime: str, key: str, primary: bool = False):
    if path and Path(path).exists():
        st.download_button(label, read_bytes(path), file_name=Path(path).name, mime=mime, key=key, type="primary" if primary else "secondary")
    else:
        st.caption(f"{label}: not available")


def ensure_previews_ui(pkg):
    if not pkg.previews:
        with st.spinner("Rendering real workbook pages (needed once for reopened products)..."):
            pipeline.ensure_previews(pkg)


def finish_update(pkg, msg: str):
    SS["pkg"] = pkg
    st.success(msg)


# ----------------------------------------------------------------------------- result tabs


def render_results(pkg: pipeline.Package, pfx: str = "res"):
    bp = pkg.bp
    st.markdown(f"### {bp['product_name']}")
    st.caption((bp.get("tagline") or "") + (f" · by {bp['brand']}" if bp.get("brand") else ""))
    tabs = st.tabs(["📗 Workbook Preview", "📊 Dashboard Preview", "🗒️ Worksheets", "🖼️ Thumbnails", "📘 PDF Guide", "🎬 Instruction Video", "⬇️ Downloads"])

    with tabs[0]:
        ensure_previews_ui(pkg)
        names = list(pkg.previews)
        if names:
            pick = st.selectbox("Worksheet", names, key=f"{pfx}_sheetpick")
            st.image(pkg.previews[pick], width="stretch")
            st.caption("Real page rendering with LibreOffice." if pkg.preview_mode == "libreoffice" else
                       "Simplified preview (LibreOffice not available here). The Excel file itself is complete.")
        else:
            st.warning("No preview available.")

    with tabs[1]:
        ensure_previews_ui(pkg)
        dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
        if dash and dash["name"] in pkg.previews:
            st.image(pkg.previews[dash["name"]], width="stretch")
        elif not dash:
            st.info("This product has no dashboard sheet.")
        if pkg.check and pkg.check.kpi_values:
            st.markdown("##### KPI values calculated from the sample data")
            cols = st.columns(min(4, len(pkg.check.kpi_values)))
            for i, (k, v) in enumerate(pkg.check.kpi_values.items()):
                cols[i % len(cols)].metric(k, f"{v:,.2f}" if isinstance(v, (int, float)) else str(v))
        if dash:
            st.caption(f"{len(dash.get('kpis', []))} KPI cards · {len(dash.get('charts', []))} charts. "
                       "All values are live formulas that update when the customer enters data.")

    with tabs[2]:
        labels = {"instructions": "Guide", "dashboard": "Dashboard", "table": "Input", "summary": "Auto report", "settings": "Settings"}
        st.dataframe(pd.DataFrame([{"Sheet": s["name"], "Type": labels.get(s["type"], s["type"]), "What it does": s.get("description", ""),
                                    "Columns": ", ".join(c["name"] for c in s.get("columns", []))[:90]} for s in bp["sheets"]]),
                     hide_index=True, width="stretch")
        render_quality_report(pkg)

    with tabs[3]:
        st.caption(f"{len(pkg.thumbs)} Etsy images · 2000 × 1500 px · PNG. Edit text and redraw them in **Thumbnail Studio**.")
        cols = st.columns(2)
        for i, p in enumerate(pkg.thumbs):
            with cols[i % 2]:
                st.image(str(p), width="stretch")
        dl("⬇️ All thumbnails (.zip)", pkg.thumbs_zip, "application/zip", f"{pfx}_tz")

    with tabs[4]:
        if pkg.pdf and Path(pkg.pdf).exists():
            try:
                import pymupdf as fitz  # type: ignore
            except Exception:
                try:
                    import fitz  # type: ignore
                except Exception:
                    fitz = None
            if fitz:
                doc = fitz.open(str(pkg.pdf))
                st.caption(f"{doc.page_count} pages. First pages:")
                cols = st.columns(3)
                for i in range(min(3, doc.page_count)):
                    cols[i].image(doc[i].get_pixmap(dpi=70).tobytes("png"), width="stretch")
                doc.close()
            dl("⬇️ Download PDF guide", pkg.pdf, "application/pdf", f"{pfx}_pdf", True)
        else:
            st.warning("The PDF guide is not available for this product.")

    with tabs[5]:
        if pkg.video and Path(pkg.video).exists():
            st.video(read_bytes(pkg.video))
            st.caption(f"1080p MP4 · {human_size(pkg.video)}" + (f" · voice-over: {pkg.voice}" if pkg.voice else " · captions only"))
            dl("⬇️ Download video (.mp4)", pkg.video, "video/mp4", f"{pfx}_vid", True)
        else:
            st.warning("No video for this product. See the warnings in the Worksheets tab, or re-render it in **Video Studio**.")

    with tabs[6]:
        render_downloads(pkg, pfx)


def render_quality_report(pkg):
    st.markdown("##### Quality report")
    chk = pkg.check
    checks = list(chk.checks if chk else [])
    passed = [c for c in checks if c["ok"]]
    failed = [c for c in checks if not c["ok"]]
    media_failed = [c for c in pkg.media_checks if not c["ok"]]
    m = st.columns(4)
    m[0].metric("Passed", len(passed))
    m[1].metric("Failed", len(failed) + len(media_failed))
    m[2].metric("Warnings", len(pkg.warnings))
    m[3].metric("Corrections", len(pkg.corrections))
    if chk is not None:
        if chk.recalculated:
            st.success("Formulas were recalculated with LibreOffice and scanned for errors.")
        else:
            st.warning("LibreOffice was not available, so formulas were NOT recalculated. Only structural checks ran. Open the file in Excel to confirm the values.")
    if pkg.check_blank is not None:
        st.write(("✅ " if pkg.check_blank.ok else "❌ ") + "Customer (blank) version: " + ("no formula errors" if pkg.check_blank.ok else "problems found"))
    with st.expander(f"Passed checks ({len(passed)})"):
        for c in passed:
            st.write("✅ " + c["name"] + (f" — {c['detail']}" if c["detail"] else ""))
    for c in failed:
        st.error(f"{c['name']} — {c['detail']}")
    for c in media_failed:
        st.error(f"{c['name']} — {c['detail']}")
    if pkg.warnings:
        with st.expander(f"Warnings ({len(pkg.warnings)})", expanded=True):
            for w in pkg.warnings:
                st.warning(w)
    if pkg.corrections:
        with st.expander(f"Corrections applied automatically ({len(pkg.corrections)})"):
            for c in pkg.corrections:
                st.write("🔧 " + c)
    for n in pkg.notes:
        if n and not n.startswith("Traceback"):
            st.caption("ℹ️ " + n)


def render_downloads(pkg, pfx: str):
    if pkg.package_zip and Path(pkg.package_zip).exists():
        st.download_button(f"⬇️ Complete product package (.zip) · {human_size(pkg.package_zip)}", read_bytes(pkg.package_zip),
                           file_name=Path(pkg.package_zip).name, mime="application/zip", key=f"{pfx}_zip", type="primary", width="stretch")
    st.caption("ZIP contents: Workbook (customer + sample-data), Guide, Thumbnails, Video, Listing, Blueprint and README.")
    c1, c2 = st.columns(2)
    with c1:
        dl("Excel · customer version (blank)", pkg.xlsx_blank, XLSX_MIME, f"{pfx}_xb")
        dl("Excel · sample-data preview version", pkg.xlsx, XLSX_MIME, f"{pfx}_xs")
        dl("PDF user guide", pkg.pdf, "application/pdf", f"{pfx}_dpdf")
        dl("Video (.mp4)", pkg.video, "video/mp4", f"{pfx}_dvid")
    with c2:
        dl("Thumbnails (.zip)", pkg.thumbs_zip, "application/zip", f"{pfx}_dtz")
        dl("Product description (.txt)", pkg.listing_path, "text/plain", f"{pfx}_dlist")
        dl("README (.txt)", pkg.readme_path, "text/plain", f"{pfx}_dread")
        dl("Blueprint (.json)", pkg.json_path, "application/json", f"{pfx}_djson")
    if pkg.listing:
        with st.expander("Etsy listing text (title, tags, description)"):
            st.text_input("Title", pkg.listing.get("title", ""), key=f"{pfx}_lt")
            st.text_area("Tags", ", ".join(pkg.listing.get("tags", [])), key=f"{pfx}_ltags", height=70)
            st.text_area("Description", pkg.listing.get("description", ""), key=f"{pfx}_ldesc", height=260)


# ----------------------------------------------------------------------------- pages


def page_dashboard():
    st.title(APP_NAME)
    st.caption("From one idea to a complete Etsy digital product: Excel workbook, thumbnails, PDF guide, how-to video and listing text.")
    runs = history.list_runs()
    pkg = SS.get("pkg")
    c = st.columns(4)
    c[0].metric("Saved products", len(runs))
    c[1].metric("Gemini AI", "Connected" if api_key() else "Offline builder")
    c[2].metric("LibreOffice", "Available" if find_soffice() else "Not found")
    c[3].metric("Open product", pkg.bp["product_name"][:22] if pkg else "None")
    st.markdown("##### How it works")
    st.markdown("1. **Create New Product**: describe the idea (text, voice, reference images, optional Excel).\n"
                "2. Review the **quality report**, previews, thumbnails, PDF and video.\n"
                "3. Fix anything in **Workbook Editor**, **Thumbnail Studio** or **Video Studio** without rebuilding everything.\n"
                "4. Download the **ZIP package** and upload it to Etsy.")
    if not api_key():
        st.info("No Gemini key: the offline builder is used (finance, business, tasks and habit planners). Add a key in **Settings** for any niche.")
    if pkg:
        st.markdown("##### Current product")
        st.write(f"**{pkg.bp['product_name']}** · {len(pkg.bp['sheets'])} sheets · {len(pkg.thumbs)} thumbnails · video: {'yes' if pkg.video else 'no'}")
        if st.button("Open results"):
            SS["nav_to"] = "Create New Product"
            st.rerun()
    if runs:
        st.markdown("##### Recent products")
        st.dataframe(pd.DataFrame([{"Product": r["name"], "Sheets": r["sheets"], "Created": r["created"], "ZIP size": r["size"]} for r in runs[:5]]),
                     hide_index=True, width="stretch")


def page_create():
    st.title("Create New Product")
    prompt = st.text_area("1 · Product prompt", height=150, value=SS.get("last_prompt", ""),
                          placeholder="Create a complete automated Small Business Management System with sales, expenses, inventory, orders, pricing, profit & loss and a KPI dashboard.",
                          help="Niche, worksheets, features, theme, currency... the more specific, the better. A text prompt alone is enough.")
    c1, c2, c3 = st.columns(3)
    ref_bytes = colour_bytes = None
    excel_text = ""
    with c1:
        ref = st.file_uploader(f"2 · Reference image (optional, max {MAX_IMAGE_MB} MB)", type=["png", "jpg", "jpeg", "webp"], key="ref_up")
        if ref:
            ok, msg = ai_engine.check_image(ref.getvalue())
            if ok:
                ref_bytes = ref.getvalue()
                st.image(ref_bytes, width=180, caption="Style inspiration only")
            else:
                st.error(msg)
    with c2:
        col = st.file_uploader("3 · Colour reference (optional)", type=["png", "jpg", "jpeg", "webp"], key="col_up")
        if col:
            ok, msg = ai_engine.check_image(col.getvalue())
            if ok:
                colour_bytes = col.getvalue()
                pal = ai_engine.palette_from_image(colour_bytes)
                st.image(colour_bytes, width=180)
                st.markdown(" ".join(f"<span style='background:#{pal[k]};padding:2px 14px;border-radius:6px;border:1px solid #ccc'>&nbsp;</span>"
                                     for k in ("primary", "secondary", "accent", "background") if k in pal), unsafe_allow_html=True)
                st.caption("Dominant colours detected")
            else:
                st.error(msg)
    with c3:
        xl = st.file_uploader(f"4 · Existing Excel (optional, max {MAX_EXCEL_UPLOAD_MB} MB)", type=["xlsx"], key="xl_up")
        if xl:
            ok, msg, text = ai_engine.summarize_workbook(xl.getvalue())
            if ok:
                excel_text = text
                st.success(msg + " Its structure inspires the new product (the original is not edited).")
            else:
                st.error(msg)
    st.markdown("---")
    d1, d2, d3, d4 = st.columns(4)
    cat_choice = d1.selectbox("5 · Product category", ["Auto-detect"] + CATEGORIES)
    theme_choice = d2.selectbox("6 · Design theme", ["Automatic"] + list(DESIGN_THEMES) + ["Custom"])
    currency = d3.selectbox("7 · Currency", CURRENCIES)
    brand = d4.text_input("Brand name (optional)", max_chars=40, placeholder="Your shop name")
    custom = None
    if theme_choice == "Custom":
        cc = st.columns(4)
        custom = {"primary": cc[0].color_picker("Primary", "#2F5D8A").lstrip("#"), "secondary": cc[1].color_picker("Secondary", "#DCE6F2").lstrip("#"),
                  "accent": cc[2].color_picker("Accent", "#E08A3C").lstrip("#"), "background": cc[3].color_picker("Background", "#F7F9FC").lstrip("#")}
    e1, e2, e3 = st.columns(3)
    n_thumbs = e1.slider("8 · Thumbnails", THUMB_MIN, THUMB_MAX, THUMB_DEFAULT)
    seconds = e2.slider("9 · Video duration (s)", VIDEO_MIN, VIDEO_MAX, VIDEO_DEFAULT)
    voiceover = e3.toggle("10 · Voice-over + captions", value=True)
    st.markdown("**Voice assistant** (optional): speak your instructions; Gemini transcribes them and adds them to the prompt.")
    audio = audio_input("Record instructions", "create")
    if audio and not api_key():
        st.warning("Voice needs a Gemini API key (Settings).")
    preset, font = (DESIGN_THEMES[theme_choice] if theme_choice in DESIGN_THEMES else (None, None))
    settings = pipeline.Settings(thumb_count=n_thumbs, video_seconds=seconds, voiceover=voiceover, theme=preset, font=font, custom=custom,
                                 currency=currency, category=None if cat_choice == "Auto-detect" else cat_choice, brand=brand,
                                 use_ai=bool(SS.get("use_ai")) and bool(api_key()))
    if st.button("🚀 11 · Generate Product", type="primary", width="stretch"):
        if not prompt.strip() and not audio and cat_choice == "Auto-detect":
            st.warning("Write a prompt, record your voice, or pick a category first.")
        else:
            SS["last_prompt"] = prompt
            SS["settings"] = settings

            def job(cb):
                client = get_client()
                bp, style, warns, source, _ = pipeline.create_blueprint(prompt, settings, client, ref_bytes, audio, lambda f, m: cb(f * 0.15, m),
                                                                        colour_bytes, excel_text)
                pkg = pipeline.build_package(bp, style, settings, client, lambda f, m: cb(0.15 + f * 0.85, m))
                pkg.warnings = warns + pkg.warnings
                pkg.source = source
                pipeline.save_json(pkg)
                pipeline.finalize(pkg, Path(pkg.xlsx).stem.replace("-sample-data", ""))
                return pkg

            pkg = run_with_progress("Creating your product", job)
            if pkg:
                SS["pkg"] = pkg
                SS["log"] = []
                st.success(f"Created **{pkg.bp['product_name']}** with {pkg.source}. Review the results below.")
    pkg = SS.get("pkg")
    if pkg:
        st.markdown("---")
        render_results(pkg, "create")


def apply_edit(pkg, instruction: str, settings, client):
    new_bp, log = ai_engine.local_edit(pkg.bp, instruction)
    if new_bp is None:
        if client is None or not settings.use_ai:
            return None, "That edit needs Gemini AI. Add an API key in Settings, or use simple edits: theme, currency, rename, remove a sheet, fix formula errors."
        try:
            new_bp, log = ai_engine.edit_with_ai(client, pkg.bp, instruction)
        except ai_engine.AIError as e:
            return None, str(e)
    rep = normalize_blueprint(new_bp, new_bp.get("currency"))
    if not rep.ok:
        return None, "The change produced an invalid workbook: " + "; ".join(rep.errors[:2]) + ". Nothing was changed."
    bp = rep.bp
    bp["brand"], bp["category"] = pkg.bp.get("brand", ""), pkg.bp.get("category", "")
    bp["features"] = blueprints.derive_features(bp)
    bp["_corrections"] = list(rep.warnings)
    return (bp, log), ""


def page_editor():
    st.title("Workbook Editor")
    pkg = need_pkg()
    if not pkg:
        return
    settings = current_settings()
    st.caption(f"Editing: **{pkg.bp['product_name']}**. Existing sheets and unrelated formulas are preserved; the result is re-validated.")
    st.markdown("<span class='small'>Try: “Change the theme to sage green” · “Add a monthly dashboard” · “Add profit margin calculations” · “Add an inventory sheet” · "
                "“Change currency to USD” · “Fix formula errors”</span>", unsafe_allow_html=True)
    text = st.text_area("Your instruction", height=90, key="edit_text")
    audio = audio_input("...or speak the change", "edit")
    regen_all = st.checkbox("Also redraw thumbnails, PDF and video after the change", value=True,
                            help="Off = only the Excel files are rebuilt (fast). You can regenerate the rest later.")
    if st.button("✏️ Apply change", type="primary"):
        client = get_client()
        instruction = text.strip()
        if audio:
            if client is None:
                st.warning("Voice editing needs a Gemini API key.")
            else:
                try:
                    spoken = ai_engine.transcribe(client, audio[0], audio[1])
                    st.info(f"Heard: “{spoken}”")
                    instruction = (instruction + "\n" + spoken).strip()
                except ai_engine.AIError as e:
                    st.error(str(e))
        if not instruction:
            st.warning("Type or record an instruction first.")
        else:
            res, err = apply_edit(pkg, instruction, settings, client)
            if res is None:
                st.error(err)
            else:
                bp, log = res

                def job(cb):
                    p = pipeline.build_package(bp, pkg.style, settings, client, cb, make_video=regen_all)
                    p.source = pkg.source
                    pipeline.save_json(p)
                    pipeline.finalize(p, Path(p.xlsx).stem.replace("-sample-data", ""))
                    return p

                out = run_with_progress("Rebuilding the product", job)
                if out:
                    SS["pkg"] = out
                    SS["log"] = log + SS.get("log", [])[:20]
                    st.success("Applied: " + " ".join(log))
                    st.rerun()
    if SS.get("log"):
        st.markdown("##### Change history")
        for line in SS["log"][:12]:
            st.write("• " + line)
    st.markdown("---")
    st.markdown("##### Regenerate only what you need")
    r = st.columns(3)
    if r[0].button("🖼️ Thumbnails only", width="stretch"):
        out = run_with_progress("Redrawing thumbnails", lambda cb: pipeline.regen_thumbnails(pkg, settings, progress=cb))
        if out:
            finish_update(out, "Thumbnails regenerated.")
    if r[1].button("📘 PDF guide only", width="stretch"):
        with st.spinner("Building the PDF guide"):
            finish_update(pipeline.regen_pdf(pkg), "PDF guide regenerated.")
    if r[2].button("🎬 Video only", width="stretch"):
        def job(cb):
            p = pipeline.build_video_only(pkg, settings, get_client(), cb)
            pipeline.save_json(p)
            pipeline.finalize(p, Path(p.xlsx).stem.replace("-sample-data", ""))
            return p

        out = run_with_progress("Rendering video", job)
        if out:
            finish_update(out, "Video regenerated.")


def page_thumbs():
    st.title("Thumbnail Studio")
    pkg = need_pkg()
    if not pkg:
        return
    settings = current_settings()
    st.caption("Edit the text on the images and redraw only the thumbnails. The workbook stays untouched.")
    c = st.columns(2)
    title = c[0].text_input("Product title", pkg.bp["product_name"], max_chars=70)
    brand = c[1].text_input("Brand name", pkg.bp.get("brand", ""), max_chars=40)
    tagline = st.text_input("Tagline", pkg.bp.get("tagline", ""), max_chars=90)
    n = st.slider("Number of thumbnails", THUMB_MIN, THUMB_MAX, max(THUMB_MIN, min(THUMB_MAX, len(pkg.thumbs) or THUMB_DEFAULT)))
    st.caption("To change the colour theme, use **Workbook Editor** (“change the theme to ...”), which redraws everything consistently.")
    if st.button("🖼️ Redraw thumbnails", type="primary"):
        ensure_previews_ui(pkg)
        out = run_with_progress("Redrawing thumbnails", lambda cb: pipeline.regen_thumbnails(pkg, settings, title, tagline, brand, n, cb))
        if out:
            finish_update(out, "Thumbnails updated.")
    cols = st.columns(2)
    for i, p in enumerate(pkg.thumbs):
        with cols[i % 2]:
            st.image(str(p), width="stretch")
            dl(f"⬇️ {p.name}", p, "image/png", f"ts_{p.name}")
    dl("⬇️ All thumbnails (.zip)", pkg.thumbs_zip, "application/zip", "ts_zip", True)


def page_video():
    st.title("Video Studio")
    pkg = need_pkg()
    if not pkg:
        return
    settings = current_settings()
    if pkg.video and Path(pkg.video).exists():
        st.video(read_bytes(pkg.video))
        st.caption(f"1080p MP4 · {human_size(pkg.video)}" + (f" · voice-over: {pkg.voice}" if pkg.voice else " · captions only"))
        dl("⬇️ Download video (.mp4)", pkg.video, "video/mp4", "vs_dl", True)
    else:
        st.warning("No video available for this product yet.")
    c1, c2 = st.columns(2)
    secs = c1.slider("Duration (seconds)", VIDEO_MIN, VIDEO_MAX, settings.video_seconds, key="vid_secs")
    vo = c2.toggle("Voice-over and captions", value=settings.voiceover, key="vid_vo")
    if vo and not (SS.get("use_ai") and api_key()):
        st.caption("Voice-over uses the free Google voice (needs internet). Gemini voice is optional (Settings).")
    if st.button("🎬 Render video"):
        s2 = pipeline.Settings(**{**settings.__dict__, "video_seconds": secs, "voiceover": vo})

        def job(cb):
            p = pipeline.build_video_only(pkg, s2, get_client(), cb)
            pipeline.save_json(p)
            pipeline.finalize(p, Path(p.xlsx).stem.replace("-sample-data", ""))
            return p

        out = run_with_progress("Rendering video", job)
        if out:
            SS["pkg"] = out
            st.rerun()


def page_history():
    st.title("Product History")
    st.warning("Products are saved in this app's `outputs/` folder. On **Streamlit Community Cloud** this storage is temporary: it is cleared when the app "
               "restarts or sleeps. Always download the ZIP of products you want to keep. Locally, history is permanent (up to a few recent runs).")
    runs = history.list_runs()
    if not runs:
        st.info("No saved products yet.")
        return
    for i, r in enumerate(runs):
        with st.container(border=True):
            c = st.columns([4, 1, 1, 1, 1])
            c[0].markdown(f"**{r['name']}**  \n<span class='small'>{r['created']} · {r['sheets']} sheets · {r['size']} · {r['source'] or '-'}</span>", unsafe_allow_html=True)
            if r["zip"]:
                c[1].download_button("⬇️ ZIP", read_bytes(r["zip"]), file_name=Path(r["zip"]).name, mime="application/zip", key=f"h_zip_{i}")
            if c[2].button("📂 Open", key=f"h_open_{i}"):
                try:
                    SS["pkg"] = history.load_package(r["path"])
                    SS["log"] = []
                    SS["nav_to"] = "Create New Product"
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not open this product: {e}")
            if c[3].button("✏️ Edit", key=f"h_edit_{i}"):
                try:
                    SS["pkg"] = history.load_package(r["path"])
                    SS["log"] = []
                    SS["nav_to"] = "Workbook Editor"
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not open this product: {e}")
            if c[4].button("🗑️ Delete", key=f"h_del_{i}"):
                if SS.get("pkg") and Path(SS["pkg"].run_dir) == Path(r["path"]):
                    SS["pkg"] = None
                st.session_state["history_notice"] = "Deleted." if history.delete_run(r["path"]) else "Could not delete that folder."
                st.rerun()
    if SS.get("history_notice"):
        st.info(SS.pop("history_notice"))


def page_settings():
    st.title("Settings")
    st.markdown("##### Gemini API (Google AI Studio)")
    if get_setting("GEMINI_API_KEY") or get_setting("GOOGLE_API_KEY"):
        st.success("API key found in Streamlit secrets / environment.")
    else:
        st.info("No key in secrets. Paste one below for this session only (never saved or written to disk), or add `GEMINI_API_KEY` to Streamlit secrets.")
        SS["session_key"] = st.text_input("Gemini API key (session only)", type="password", value=SS.get("session_key", ""))
    SS["use_ai"] = st.toggle("Use Gemini AI for planning and editing", value=bool(SS.get("use_ai")),
                             help="Off = free offline builder, no API calls and no tokens used.")
    if SS["use_ai"] and not api_key():
        st.warning("Gemini is on but no key is set; the offline builder will be used.")
    st.markdown("##### Models in use")
    st.table(pd.DataFrame([{"Task": "Planning / editing / voice transcription", "Model": text_model()},
                           {"Task": "Gemini voice-over (optional)", "Model": tts_model() or "off (free gTTS voice is used)"}]))
    st.caption("Change models with `GEMINI_TEXT_MODEL` / `GEMINI_TTS_MODEL` in Streamlit secrets if Google renames them.")
    st.markdown("##### System")
    st.write(f"LibreOffice: **{'available (real previews, formula recalculation)' if find_soffice() else 'not found (fallback preview, formulas not recalculated)'}**")
    st.write(f"Output folder: `{OUTPUT_ROOT}`")
    st.caption("Security: keys are never hard-coded, never logged and never included in the ZIP. Do not upload `.streamlit/secrets.toml` to GitHub.")


# ----------------------------------------------------------------------------- main

if SS.get("nav_to") in PAGES:
    SS["page"] = SS.pop("nav_to")
with st.sidebar:
    st.markdown(f"## 📊 {APP_NAME}")
    page = st.radio("Navigation", PAGES, key="page", format_func=lambda p: f"{ICONS[p]}  {p}", label_visibility="collapsed")
    st.divider()
    st.caption("Gemini: " + ("connected" if api_key() and SS.get("use_ai") else "off (offline builder)"))
    _p = SS.get("pkg")
    st.caption("Open product: " + (_p.bp["product_name"][:30] if _p else "none"))

{"Dashboard": page_dashboard, "Create New Product": page_create, "Workbook Editor": page_editor, "Thumbnail Studio": page_thumbs,
 "Video Studio": page_video, "Product History": page_history, "Settings": page_settings}[page]()
