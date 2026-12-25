"""Generation history stored on disk (outputs/ folder).

Streamlit Community Cloud storage is TEMPORARY: files disappear when the app restarts or sleeps. The app therefore
tells users to download packages they want to keep. `HISTORY_ROOT` can be pointed at a persistent folder with the
STUDIO_OUTPUT_DIR environment variable when you run the app on your own computer or server.
"""
from __future__ import annotations

import json
import shutil
import time
from pathlib import Path

from config import OUTPUT_ROOT
from design import resolve_theme
from pipeline import Package
from utils import human_size
from validator import WorkbookCheck, check_media


def list_runs() -> list[dict]:
    out = []
    if not OUTPUT_ROOT.exists():
        return out
    for d in OUTPUT_ROOT.iterdir():
        if not d.is_dir():
            continue
        js = next(d.glob("*-blueprint.json"), None)
        if not js:
            continue
        try:
            data = json.loads(js.read_text(encoding="utf-8"))
            bp = data["blueprint"]
        except Exception:
            continue
        z = next(d.glob("*-product-package.zip"), None)
        out.append({"path": d, "name": bp.get("product_name", d.name), "sheets": len(bp.get("sheets", [])),
                    "created": time.strftime("%Y-%m-%d %H:%M", time.localtime(d.stat().st_mtime)), "mtime": d.stat().st_mtime,
                    "size": human_size(z) if z else "-", "zip": z, "source": data.get("source", "")})
    return sorted(out, key=lambda r: r["mtime"], reverse=True)


def delete_run(path: Path) -> bool:
    path = Path(path).resolve()
    if OUTPUT_ROOT.resolve() not in path.parents:   # never delete anything outside the history folder
        return False
    shutil.rmtree(path, ignore_errors=True)
    return not path.exists()


def load_package(run_dir: Path) -> Package:
    run_dir = Path(run_dir)
    js = next(run_dir.glob("*-blueprint.json"))
    data = json.loads(js.read_text(encoding="utf-8"))
    bp = data["blueprint"]
    val = data.get("validation", {})
    pkg = Package(run_dir=run_dir, bp=bp, style=data.get("style", {}), theme=resolve_theme(bp.get("theme")))
    pkg.xlsx = next(run_dir.glob("*-sample-data.xlsx"), None)
    pkg.xlsx_blank = next(run_dir.glob("*-customer-blank.xlsx"), None)
    pkg.thumbs = sorted((run_dir / "thumbnails").glob("thumb_*.png"))
    pkg.thumbs_zip = next(run_dir.glob("*-thumbnails.zip"), None)
    pkg.video = next(run_dir.glob("*-demo.mp4"), None)
    pkg.pdf = next(run_dir.glob("*-guide.pdf"), None)
    pkg.json_path = js
    pkg.listing_path = run_dir / "product-description.txt" if (run_dir / "product-description.txt").exists() else None
    pkg.readme_path = run_dir / "README.txt" if (run_dir / "README.txt").exists() else None
    pkg.package_zip = next(run_dir.glob("*-product-package.zip"), None)
    pkg.check = WorkbookCheck(checks=val.get("checks", []), recalculated=bool(val.get("recalculated_with_libreoffice")),
                              kpi_values=val.get("kpi_values", {}))
    pkg.warnings, pkg.corrections, pkg.notes = data.get("warnings", []), data.get("corrections", []), data.get("notes", [])
    pkg.source = data.get("source", "")
    from listing import build_listing
    pkg.listing = build_listing(bp)
    labelled = {p.name: p for p in pkg.thumbs}
    for lab, p in (("Video", pkg.video), ("PDF guide", pkg.pdf), ("Package ZIP", pkg.package_zip)):
        if p:
            labelled[lab] = p
    pkg.media_checks = check_media(labelled)
    return pkg
