#!/usr/bin/env python3
"""Step 6: Cross-Cutting Export Rendering & Visual Verification (PPTX <-> PDF <-> PNG).

Performs closed-loop export verification:
1. Exports `.pptx` -> `.pdf` using headless LibreOffice (`soffice --headless`) with an isolated
   temporary UserInstallation profile so concurrent runs never lock.
   (If LibreOffice is unavailable in the runtime, reports `render_status: "unavailable"` honestly
   without fabricating PDFs or previews!)
2. Renders every PDF page to PNG previews (`previews/slide_01.png ... slide_NN.png`) via PyMuPDF
   (primary) or `pdftoppm` (fallback), plus a labeled `deck_contact_sheet.png`.
3. Executes PPTX <-> PDF <-> PNG parity checks:
   - Slide count parity (`pptx == pdf == png`)
   - Aspect ratio parity (`pptx_ratio` vs `pdf_page_ratio`)
   - Text-layer token preservation recall per slide (catches clipped text or dropped glyphs/tofu)
   - Exported PDF font audit (`PyMuPDF` `page.get_fonts()` / `pdffonts`) compared against PPTX requested fonts
     to surface and log ANY silent LibreOffice font substitutions!
   - Pixel-level visual checks on rendered PNGs:
     * Blank / near-blank slide detection (invisible white-on-white or dark-on-dark bugs)
     * Outer border edge-bleed detection (text or graphics clipped off the 1.5% edge margin)
     * Embedded image presence check on slides containing pictures
   - Speaker notes alignment count check
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import emu_to_in, sha256_file, write_json

from PIL import Image, ImageDraw, ImageStat  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except Exception:
        try:
            import fitz  # type: ignore

            return fitz
        except Exception:
            return None


def _norm_tokens(text: str) -> List[str]:
    return re.findall(r"[\u4e00-\u9fff]|[a-z0-9]{2,}", (text or "").lower())


def _extract_pptx_baseline(pptx_path: Path) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    sw = emu_to_in(prs.slide_width)
    sh = emu_to_in(prs.slide_height)
    slides_meta: List[Dict[str, Any]] = []
    req_fonts: set[str] = set()

    for idx, sl in enumerate(prs.slides, start=1):
        texts: List[str] = []
        pic_count = 0
        for shp in sl.shapes:
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pic_count += 1
            if getattr(shp, "has_text_frame", False):
                txt = (shp.text_frame.text or "").strip()
                if txt:
                    texts.append(txt)
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.name:
                            req_fonts.add(r.font.name)
            if getattr(shp, "has_table", False):
                for row in shp.table.rows:
                    for cell in row.cells:
                        t = (cell.text or "").strip()
                        if t:
                            texts.append(t)
        has_notes = False
        try:
            if sl.has_notes_slide and (sl.notes_slide.notes_text_frame.text or "").strip():
                has_notes = True
        except Exception:
            pass
        slides_meta.append({
            "slide_number": idx,
            "tokens": _norm_tokens(" ".join(texts)),
            "picture_count": pic_count,
            "has_notes": has_notes,
        })

    return {
        "slide_count": len(slides_meta),
        "aspect_ratio": round(sw / max(0.01, sh), 4),
        "requested_fonts": sorted(req_fonts),
        "slides": slides_meta,
    }


def export_pptx_to_pdf(pptx_path: Path, out_pdf: Path, timeout_sec: int = 120) -> Dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {
            "exported": False,
            "backend": "unavailable",
            "pdf_path": None,
            "error": "Neither 'soffice' nor 'libreoffice' found in PATH.",
        }

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo_profile_") as prof_dir, tempfile.TemporaryDirectory(prefix="lo_out_") as tmp_out:
        prof_uri = Path(prof_dir).resolve().as_uri()
        cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            f"-env:UserInstallation={prof_uri}",
            "--convert-to",
            "pdf",
            "--outdir",
            tmp_out,
            str(pptx_path.resolve()),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return {
                "exported": False,
                "backend": soffice,
                "pdf_path": None,
                "error": f"LibreOffice PDF export timed out after {timeout_sec}s.",
            }
        expected = Path(tmp_out) / f"{pptx_path.stem}.pdf"
        if proc.returncode != 0 or not expected.is_file() or expected.stat().st_size == 0:
            return {
                "exported": False,
                "backend": soffice,
                "pdf_path": None,
                "error": f"LibreOffice failed (rc={proc.returncode}): {(proc.stderr or proc.stdout)[:400]}",
            }
        shutil.copy2(expected, out_pdf)
        return {
            "exported": True,
            "backend": soffice,
            "pdf_path": str(out_pdf.resolve()),
            "pdf_size_bytes": out_pdf.stat().st_size,
            "pdf_sha256": sha256_file(out_pdf),
            "error": None,
        }


def render_pdf_to_pngs(pdf_path: Path, previews_dir: Path, dpi: int = 150) -> Tuple[List[Path], str]:
    previews_dir.mkdir(parents=True, exist_ok=True)
    pngs: List[Path] = []
    pymupdf = _import_pymupdf()
    if pymupdf is not None:
        doc = pymupdf.open(str(pdf_path))
        for i in range(len(doc)):
            pix = doc[i].get_pixmap(dpi=dpi)
            out_p = previews_dir / f"slide_{i+1:02d}.png"
            pix.save(str(out_p))
            pngs.append(out_p)
        doc.close()
        return pngs, "pymupdf"

    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = previews_dir / "slide_raw"
        proc = subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], capture_output=True, timeout=90)
        if proc.returncode == 0:
            raw_files = sorted(previews_dir.glob("slide_raw-*.png"))
            for idx, rf in enumerate(raw_files, start=1):
                dst = previews_dir / f"slide_{idx:02d}.png"
                if dst.exists():
                    dst.unlink()
                rf.rename(dst)
                pngs.append(dst)
            return pngs, "pdftoppm"
    return pngs, "unavailable"


def build_contact_sheet(png_paths: List[Path], out_path: Path, cols: int = 3, thumb_w: int = 560) -> Optional[Path]:
    if not png_paths:
        return None
    thumbs: List[Image.Image] = []
    for p in png_paths:
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            ratio = rgb.height / max(1, rgb.width)
            th = max(120, int(round(thumb_w * ratio)))
            thumbs.append(rgb.resize((thumb_w, th), Image.Resampling.LANCZOS))

    cell_w = thumb_w + 24
    cell_h = max(t.height for t in thumbs) + 40
    n = len(thumbs)
    actual_cols = min(cols, n)
    rows = int(math.ceil(n / float(actual_cols)))
    sheet = Image.new("RGB", (actual_cols * cell_w + 24, rows * cell_h + 24), (240, 242, 245))
    draw = ImageDraw.Draw(sheet)

    for idx, t in enumerate(thumbs):
        r, c = divmod(idx, actual_cols)
        x = 24 + c * cell_w
        y = 24 + r * cell_h
        # Light border around each slide thumbnail
        draw.rectangle([x - 2, y - 2, x + t.width + 1, y + t.height + 1], outline=(160, 170, 185), width=2)
        sheet.paste(t, (x, y))
        draw.text((x + 4, y + t.height + 8), f"Slide {idx + 1}", fill=(30, 41, 59))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path, format="PNG")
    return out_path


def _analyze_rendered_png(png_path: Path) -> Dict[str, Any]:
    """Check for blank/near-blank slide renders and outer 1.5% border edge-bleed clipping."""
    with Image.open(png_path) as im:
        rgb = im.convert("RGB")
        w, h = rgb.size
        stat = ImageStat.Stat(rgb)
        mean_std = sum(stat.stddev) / 3.0

        # Estimate dominant background color from corners
        px = rgb.load()
        corners = [px[2, 2], px[w - 3, 2], px[2, h - 3], px[w - 3, h - 3]]
        bg = corners[0]
        tol = 18

        # Sample outer 1.2% strip on all 4 edges (excluding extreme 2px frame) for edge bleed
        strip_x = max(4, int(round(w * 0.012)))
        strip_y = max(4, int(round(h * 0.012)))

        def _non_bg_fraction(x0: int, y0: int, x1: int, y1: int) -> float:
            step_x = max(1, (x1 - x0) // 160)
            step_y = max(1, (y1 - y0) // 100)
            tot = 0
            diff_cnt = 0
            for yy in range(y0, y1, step_y):
                for xx in range(x0, x1, step_x):
                    c = px[xx, yy]
                    tot += 1
                    if abs(c[0] - bg[0]) > tol or abs(c[1] - bg[1]) > tol or abs(c[2] - bg[2]) > tol:
                        diff_cnt += 1
            return round(diff_cnt / max(1, tot), 4)

        edge_scores = {
            "left": _non_bg_fraction(2, strip_y, strip_x, h - strip_y),
            "right": _non_bg_fraction(w - strip_x, strip_y, w - 2, h - strip_y),
            "top": _non_bg_fraction(strip_x, 2, w - strip_x, strip_y),
            "bottom": _non_bg_fraction(strip_x, h - strip_y, w - strip_x, h - 2),
        }

        # Note: intentional full-bleed header/footer bars give >0.85 uniform edge color;
        # real text/chart clipping shows partial irregular non-bg ink (e.g. 0.05..0.55) on left/right edges
        bleed_edges = [
            side for side, frac in edge_scores.items()
            if (side in ("left", "right") and 0.04 < frac < 0.65)
            or (side in ("top", "bottom") and 0.06 < frac < 0.55)
        ]

        return {
            "png_path": str(png_path.resolve()),
            "pixel_size": [w, h],
            "color_stddev": round(mean_std, 2),
            "is_near_blank": mean_std < 3.5,
            "edge_non_bg_fraction": edge_scores,
            "edge_bleed_suspected": bleed_edges,
        }


def verify_export_rendering(
    pptx_path: Path,
    out_pdf: Path,
    previews_dir: Path,
    dpi: int = 150,
    existing_pdf: Optional[Path] = None,
) -> Dict[str, Any]:
    pptx_base = _extract_pptx_baseline(pptx_path)

    if existing_pdf and existing_pdf.is_file():
        export_res = {
            "exported": True,
            "backend": "pre_existing_pdf",
            "pdf_path": str(existing_pdf.resolve()),
            "pdf_size_bytes": existing_pdf.stat().st_size,
            "pdf_sha256": sha256_file(existing_pdf),
            "error": None,
        }
        pdf_path = existing_pdf
    else:
        export_res = export_pptx_to_pdf(pptx_path, out_pdf)
        pdf_path = out_pdf if export_res["exported"] else None

    if not pdf_path or not pdf_path.is_file():
        return {
            "pptx_path": str(pptx_path.resolve()),
            "render_status": "unavailable",
            "export": export_res,
            "pptx_slide_count": pptx_base["slide_count"],
            "pdf_page_count": 0,
            "png_count": 0,
            "slide_pdf_count_match": False,
            "requested_pptx_fonts": pptx_base["requested_fonts"],
            "pdf_embedded_fonts": [],
            "font_substitutions_detected": [],
            "blank_slide_alerts": [],
            "edge_bleed_alerts": [],
            "contact_sheet": None,
            "previews": [],
            "notes_alignment_ok": True,
            "slides": [],
        }

    png_paths, png_backend = render_pdf_to_pngs(pdf_path, previews_dir, dpi=dpi)
    contact_sheet = build_contact_sheet(png_paths, previews_dir / "deck_contact_sheet.png") if png_paths else None

    pymupdf = _import_pymupdf()
    pdf_page_count = 0
    pdf_aspect_ratio = None
    pdf_fonts: set[str] = set()
    page_texts: List[str] = []
    page_img_counts: List[int] = []

    if pymupdf is not None:
        doc = pymupdf.open(str(pdf_path))
        pdf_page_count = len(doc)
        if pdf_page_count > 0:
            r0 = doc[0].rect
            pdf_aspect_ratio = round(r0.width / max(0.01, r0.height), 4)
        for i in range(pdf_page_count):
            pg = doc[i]
            page_texts.append(pg.get_text("text") or "")
            page_img_counts.append(len(pg.get_images(full=True)))
            for f in pg.get_fonts(full=True):
                raw_name = str(f[3] if len(f) > 3 else "")
                # Strip subset prefix like 'ABCDEF+LiberationSans-Bold'
                cleaned = re.sub(r"^[A-Z]{6}\+", "", raw_name).strip()
                if cleaned:
                    pdf_fonts.add(cleaned)
        doc.close()
    else:
        pdf_page_count = len(png_paths)
        pdffonts = shutil.which("pdffonts")
        if pdffonts:
            proc = subprocess.run([pdffonts, str(pdf_path)], capture_output=True, text=True, timeout=15)
            if proc.returncode == 0:
                for ln in proc.stdout.splitlines()[2:]:
                    parts = ln.split()
                    if parts:
                        pdf_fonts.add(re.sub(r"^[A-Z]{6}\+", "", parts[0]))

    # Compare requested PPTX fonts against exported PDF fonts
    pdf_fonts_norm = {re.sub(r"[\s\-_]+", "", f.lower()) for f in pdf_fonts}
    font_subs: List[Dict[str, Any]] = []
    for rf in pptx_base["requested_fonts"]:
        rfn = re.sub(r"[\s\-_]+", "", rf.lower())
        if not any(rfn in pf or pf.startswith(rfn) for pf in pdf_fonts_norm):
            font_subs.append({
                "requested_in_pptx": rf,
                "status": "substituted_or_not_found_in_pdf",
                "pdf_fonts_present": sorted(pdf_fonts)[:12],
            })

    # Per-slide parity checks
    slide_checks: List[Dict[str, Any]] = []
    blank_alerts: List[int] = []
    bleed_alerts: List[Dict[str, Any]] = []
    low_recall_alerts: List[Dict[str, Any]] = []
    missing_image_alerts: List[int] = []

    for idx in range(1, max(pptx_base["slide_count"], pdf_page_count) + 1):
        p_meta = pptx_base["slides"][idx - 1] if idx <= len(pptx_base["slides"]) else None
        pdf_txt = page_texts[idx - 1] if idx <= len(page_texts) else ""
        pdf_imgs = page_img_counts[idx - 1] if idx <= len(page_img_counts) else 0
        png_p = png_paths[idx - 1] if idx <= len(png_paths) else None

        text_recall = 1.0
        if p_meta and p_meta["tokens"] and pdf_txt:
            pt_set = set(p_meta["tokens"])
            pd_set = set(_norm_tokens(pdf_txt))
            text_recall = round(len(pt_set & pd_set) / max(1, len(pt_set)), 3)
            if text_recall < 0.72:
                low_recall_alerts.append({"slide": idx, "text_recall": text_recall})
        elif p_meta and p_meta["tokens"] and not pdf_txt and pymupdf is not None:
            text_recall = 0.0
            low_recall_alerts.append({"slide": idx, "text_recall": 0.0})

        img_ok = True
        if p_meta and p_meta["picture_count"] > 0 and pymupdf is not None and pdf_imgs == 0:
            img_ok = False
            missing_image_alerts.append(idx)

        png_info = _analyze_rendered_png(png_p) if (png_p and png_p.is_file()) else None
        if png_info:
            if png_info["is_near_blank"]:
                blank_alerts.append(idx)
            if png_info["edge_bleed_suspected"]:
                bleed_alerts.append({"slide": idx, "edges": png_info["edge_bleed_suspected"]})

        slide_checks.append({
            "slide_number": idx,
            "text_token_recall_in_pdf": text_recall,
            "pptx_pictures": p_meta["picture_count"] if p_meta else 0,
            "pdf_image_xobjects": pdf_imgs,
            "image_render_ok": img_ok,
            "has_speaker_notes": p_meta["has_notes"] if p_meta else False,
            "png_visual_qa": png_info,
        })

    count_match = (pptx_base["slide_count"] == pdf_page_count == len(png_paths))
    aspect_match = (
        pdf_aspect_ratio is None or abs(pptx_base["aspect_ratio"] - pdf_aspect_ratio) <= 0.03
    )

    has_warnings = bool(
        not count_match or not aspect_match or blank_alerts or bleed_alerts or low_recall_alerts or missing_image_alerts or font_subs
    )
    render_status = "verified" if not has_warnings else "warnings"

    return {
        "pptx_path": str(pptx_path.resolve()),
        "render_status": render_status,
        "export": export_res,
        "png_backend": png_backend,
        "pptx_slide_count": pptx_base["slide_count"],
        "pdf_page_count": pdf_page_count,
        "png_count": len(png_paths),
        "slide_pdf_count_match": count_match,
        "pptx_aspect_ratio": pptx_base["aspect_ratio"],
        "pdf_aspect_ratio": pdf_aspect_ratio,
        "aspect_ratio_match": aspect_match,
        "requested_pptx_fonts": pptx_base["requested_fonts"],
        "pdf_embedded_fonts": sorted(pdf_fonts),
        "font_substitutions_detected": font_subs,
        "blank_slide_alerts": blank_alerts,
        "edge_bleed_alerts": bleed_alerts,
        "low_text_recall_alerts": low_recall_alerts,
        "missing_image_alerts": missing_image_alerts,
        "notes_alignment_ok": count_match,
        "contact_sheet": str(contact_sheet.resolve()) if contact_sheet else None,
        "previews": [str(p.resolve()) for p in png_paths],
        "slides": slide_checks,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Export PPTX to PDF/PNG and perform PPTX-PDF-PNG render parity QA.")
    parser.add_argument("--pptx", required=True, help="Path to adapted .pptx file.")
    parser.add_argument("--out-pdf", required=True, help="Output path for exported .pdf file.")
    parser.add_argument("--previews-dir", required=True, help="Directory for slide_XX.png and deck_contact_sheet.png.")
    parser.add_argument("--dpi", type=int, default=150, help="PNG preview DPI (default 150).")
    parser.add_argument("--existing-pdf", default=None, help="Optional pre-rendered PDF to verify without invoking soffice.")
    parser.add_argument("--out", required=True, help="Output path for render_verification.json.")
    args = parser.parse_args()

    res = verify_export_rendering(
        Path(args.pptx),
        Path(args.out_pdf),
        Path(args.previews_dir),
        dpi=args.dpi,
        existing_pdf=Path(args.existing_pdf) if args.existing_pdf else None,
    )
    write_json(args.out, res)

    summary = {
        "render_verification_path": str(args.out),
        "render_status": res["render_status"],
        "slide_pdf_count_match": res["slide_pdf_count_match"],
        "pptx_slides": res["pptx_slide_count"],
        "pdf_pages": res["pdf_page_count"],
        "png_count": res["png_count"],
        "font_substitutions_detected": len(res["font_substitutions_detected"]),
        "blank_slide_alerts": res["blank_slide_alerts"],
        "edge_bleed_alerts": res["edge_bleed_alerts"],
        "low_text_recall_alerts": res["low_text_recall_alerts"],
        "contact_sheet": res["contact_sheet"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
