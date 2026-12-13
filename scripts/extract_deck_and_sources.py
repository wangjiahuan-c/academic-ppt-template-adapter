#!/usr/bin/env python3
"""Step 2: Unified extraction from starting PPTX deck AND/OR source paper PDF/Markdown/Figures.

Produces `source_inventory.json` containing:
- Starting deck structured slide-by-slide inventory (text, bullet hierarchy, native tables,
  native charts with numeric series, extracted image files with natural px dimensions & distortion diagnostics,
  speaker notes, citations, and pre-adaptation defect counts).
- Paper / research material inventory (page-by-page text, headings, quantitative metric anchors,
  Figure/Table captions, high-DPI extracted/cropped figure PNGs with exact provenance).
- Unified figure/table catalog & metric anchor table for downstream evidence mapping and hallucination checks.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import emu_to_in, emu_to_pt, write_json

from PIL import Image  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

FIG_REF_RE = re.compile(r"\b(?:Fig(?:ure)?s?\.?\s*\d+[A-Za-z]?|Extended\s+Data\s+Fig\.?\s*\d+[A-Za-z]?)\b|图\s*\d+[A-Za-z]?", re.IGNORECASE)
TBL_REF_RE = re.compile(r"\b(?:Table\s*\d+[A-Za-z]?|Tab\.?\s*\d+[A-Za-z]?)\b|表\s*\d+[A-Za-z]?", re.IGNORECASE)
CAPTION_LINE_RE = re.compile(
    r"^\s*((?:Fig(?:ure)?\.?|Table|Extended\s+Data\s+Fig\.?|图|表)\s*\d+[A-Za-z]?)\s*[:.：\-–—]?\s*(.+)$",
    re.IGNORECASE,
)
METRIC_RE = re.compile(
    r"(?:(?:\b\d+(?:\.\d+)?)\s*(?:%|±\s*\d+(?:\.\d+)?%?|ms|s|min|h|Hz|kHz|MHz|GHz|nm|μm|um|mm|cm|m|km|mg|g|kg|mL|L|mol|mM|μM|K|°C|eV|meV|GeV|TeV|W|mW|kW|V|mV|A|mA|Pa|kPa|MPa|GPa|bar|atm|dB|fps|FLOPs|M|B|K)\b|"
    r"(?:p\s*[<≤=]\s*0?\.\d+(?:e-?\d+)?)|(?:R\^?2\s*=\s*0?\.\d+)|(?:n\s*=\s*\d+(?:,\d+)*)|(?:F1\s*=\s*\d+(?:\.\d+)?%?))",
    re.IGNORECASE,
)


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


def _normalize_ref_id(raw: str) -> str:
    s = re.sub(r"\s+", " ", raw.strip())
    s = re.sub(r"^Figures?\b\.?", "Fig.", s, flags=re.IGNORECASE)
    s = re.sub(r"^Fig\.?\s*", "Fig. ", s, flags=re.IGNORECASE)
    s = re.sub(r"^Tab\.?\s*", "Table ", s, flags=re.IGNORECASE)
    s = re.sub(r"^Table\s*", "Table ", s, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", s).strip()


def _extract_refs_and_metrics(text: str) -> Tuple[List[str], List[str], List[str]]:
    figs = sorted({_normalize_ref_id(m.group(0)) for m in FIG_REF_RE.finditer(text or "")})
    tbls = sorted({_normalize_ref_id(m.group(0)) for m in TBL_REF_RE.finditer(text or "")})
    metrics = []
    seen = set()
    for m in METRIC_RE.finditer(text or ""):
        val = re.sub(r"\s+", " ", m.group(0).strip())
        if val not in seen:
            seen.add(val)
            metrics.append(val)
    return figs, tbls, metrics[:60]


def _chart_type_to_simple(ct: Any) -> str:
    name = str(ct).upper()
    if "BAR" in name:
        return "bar_clustered"
    if "LINE" in name:
        return "line"
    if "PIE" in name or "DOUGHNUT" in name:
        return "pie"
    return "column_clustered"


def extract_starting_deck(deck_path: Path, media_dir: Path) -> Dict[str, Any]:
    """Extract complete editable content + defect diagnostics from an existing starting PPTX."""
    media_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(deck_path))
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)

    slides_out: List[Dict[str, Any]] = []
    defect_counts = {
        "stretched_images": 0,
        "tiny_font_runs_lt_12pt": 0,
        "out_of_bounds_shapes": 0,
        "missing_speaker_notes": 0,
    }

    for s_idx, slide in enumerate(prs.slides, start=1):
        title_text = ""
        subtitle_text = ""
        body_bullets: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        charts: List[Dict[str, Any]] = []
        images: List[Dict[str, Any]] = []
        all_slide_text_parts: List[str] = []

        # Identify title placeholder first
        title_shape_id = None
        if slide.shapes.title is not None:
            title_shape_id = slide.shapes.title.shape_id
            title_text = (slide.shapes.title.text or "").strip()

        # Sort shapes top-to-bottom, left-to-right for deterministic reading order
        ordered_shapes = sorted(slide.shapes, key=lambda sh: (int(sh.top or 0), int(sh.left or 0)))

        for sh_idx, shp in enumerate(ordered_shapes):
            left = emu_to_in(shp.left)
            top = emu_to_in(shp.top)
            width = emu_to_in(shp.width)
            height = emu_to_in(shp.height)
            if left < -0.05 or top < -0.05 or (left + width) > slide_w + 0.08 or (top + height) > slide_h + 0.08:
                defect_counts["out_of_bounds_shapes"] += 1

            # Native Table
            if getattr(shp, "has_table", False):
                tbl = shp.table
                raw_rows = []
                for r in tbl.rows:
                    raw_rows.append([re.sub(r"\s+", " ", (c.text or "").strip()) for c in r.cells])
                if raw_rows:
                    headers = raw_rows[0]
                    rows = raw_rows[1:]
                    tables.append({
                        "table_id": f"SourceSlide{s_idx}_Table{len(tables) + 1}",
                        "headers": headers,
                        "rows": rows,
                        "bbox": {"left": left, "top": top, "width": width, "height": height},
                    })
                    all_slide_text_parts.extend(" ".join(r) for r in raw_rows)
                continue

            # Native Chart
            if getattr(shp, "has_chart", False):
                ch = shp.chart
                ch_title = ""
                try:
                    if ch.has_title and ch.chart_title.has_text_frame:
                        ch_title = ch.chart_title.text_frame.text.strip()
                except Exception:
                    pass
                cats: List[str] = []
                series_list: List[Dict[str, Any]] = []
                try:
                    if ch.plots:
                        plot = ch.plots[0]
                        try:
                            cats = [str(c.label) for c in plot.categories]
                        except Exception:
                            cats = []
                        for ser in plot.series:
                            vals = []
                            for v in ser.values:
                                try:
                                    vals.append(float(v) if v is not None else None)
                                except Exception:
                                    vals.append(None)
                            series_list.append({"name": str(ser.name or f"Series {len(series_list)+1}"), "values": vals})
                except Exception:
                    pass
                if series_list:
                    if not cats and series_list[0]["values"]:
                        cats = [f"Item {i+1}" for i in range(len(series_list[0]["values"]))]
                    charts.append({
                        "chart_id": f"SourceSlide{s_idx}_Chart{len(charts) + 1}",
                        "chart_type": _chart_type_to_simple(ch.chart_type),
                        "title": ch_title or f"Chart {len(charts) + 1}",
                        "categories": cats,
                        "series": series_list,
                        "bbox": {"left": left, "top": top, "width": width, "height": height},
                    })
                    all_slide_text_parts.append(ch_title)
                continue

            # Embedded Picture
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    blob = shp.image.blob
                    ext = (shp.image.ext or "png").lower()
                    if ext == "jpeg":
                        ext = "jpg"
                    im = Image.open(io.BytesIO(blob))
                    px_w, px_h = im.size
                    out_img = media_dir / f"slide{s_idx:02d}_img{len(images) + 1:02d}.png"
                    im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(out_img, format="PNG")
                    nat_ratio = px_w / max(1, px_h)
                    placed_ratio = width / max(0.01, height)
                    distortion = abs(placed_ratio / max(0.001, nat_ratio) - 1.0)
                    if distortion > 0.03:
                        defect_counts["stretched_images"] += 1
                    images.append({
                        "figure_id": f"SourceSlide{s_idx}_Fig{len(images) + 1}",
                        "source_path": str(out_img.resolve()),
                        "original_ext": ext,
                        "pixel_width": px_w,
                        "pixel_height": px_h,
                        "placed_bbox": {"left": left, "top": top, "width": width, "height": height},
                        "source_aspect_distortion": round(distortion, 4),
                    })
                except Exception:
                    pass
                continue

            # Text frames
            if getattr(shp, "has_text_frame", False):
                is_footer_ph = False
                if getattr(shp, "is_placeholder", False):
                    try:
                        pht = shp.placeholder_format.type.name
                        if pht in ("FOOTER", "SLIDE_NUMBER", "DATE"):
                            is_footer_ph = True
                    except Exception:
                        pass
                # Also skip tiny bottom slide numbers or footers if they're purely numeric page stamps
                raw_txt = (shp.text_frame.text or "").strip()
                if not raw_txt:
                    continue
                if is_footer_ph or (top > slide_h * 0.89 and len(raw_txt) <= 40 and height < 0.45):
                    continue

                # Check font sizes for tiny font defects
                for p in shp.text_frame.paragraphs:
                    for run in p.runs:
                        if run.font.size is not None and emu_to_pt(run.font.size) < 12.0:
                            defect_counts["tiny_font_runs_lt_12pt"] += 1

                if shp.shape_id == title_shape_id:
                    all_slide_text_parts.append(title_text)
                    continue

                # Fallback title detection if slide has no title placeholder
                if not title_text and top < slide_h * 0.25 and len(raw_txt) < 140:
                    title_text = re.sub(r"\s+", " ", raw_txt)
                    all_slide_text_parts.append(title_text)
                    continue

                # Subtitle on cover slide
                if s_idx == 1 and not subtitle_text:
                    subtitle_text = raw_txt
                    all_slide_text_parts.append(raw_txt)
                    continue

                for p in shp.text_frame.paragraphs:
                    ptxt = re.sub(r"\s+", " ", (p.text or "").strip())
                    if not ptxt:
                        continue
                    body_bullets.append({
                        "level": int(p.level or 0),
                        "text": ptxt,
                    })
                    all_slide_text_parts.append(ptxt)

        # Speaker notes
        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:
            notes_text = ""
        if not notes_text:
            defect_counts["missing_speaker_notes"] += 1

        combined = "\n".join(all_slide_text_parts + ([notes_text] if notes_text else []))
        fig_refs, tbl_refs, metrics = _extract_refs_and_metrics(combined)

        # Attach nearby figure caption hints to extracted images
        for idx_im, im_info in enumerate(images):
            if idx_im < len(fig_refs):
                im_info["caption_hint"] = fig_refs[idx_im]

        slides_out.append({
            "source_slide_index": s_idx,
            "source_layout_name": slide.slide_layout.name,
            "title": title_text or f"Slide {s_idx}",
            "subtitle": subtitle_text,
            "bullets": body_bullets,
            "tables": tables,
            "charts": charts,
            "images": images,
            "speaker_notes": notes_text,
            "figure_refs": fig_refs,
            "table_refs": tbl_refs,
            "metrics": metrics,
        })

    return {
        "source_path": str(deck_path.resolve()),
        "slide_count": len(slides_out),
        "dimensions": {"width_in": slide_w, "height_in": slide_h},
        "pre_adaptation_defects": defect_counts,
        "slides": slides_out,
    }


def extract_pdf_paper(pdf_path: Path, figures_dir: Path, render_dpi: int = 220) -> Dict[str, Any]:
    """Extract page-anchored text, captions, metrics, and figures from a scientific PDF."""
    figures_dir.mkdir(parents=True, exist_ok=True)
    pymupdf = _import_pymupdf()
    pages_out: List[Dict[str, Any]] = []
    captions: List[Dict[str, Any]] = []
    extracted_figures: List[Dict[str, Any]] = []
    all_metrics: List[str] = []
    seen_metrics: set[str] = set()
    method = "none"

    if pymupdf is not None:
        method = "pymupdf"
        doc = pymupdf.open(str(pdf_path))
        for pno in range(len(doc)):
            page = doc[pno]
            text = page.get_text("text") or ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            page_caps: List[Dict[str, Any]] = []
            for ln in lines:
                m = CAPTION_LINE_RE.match(ln)
                if m:
                    cid = _normalize_ref_id(m.group(1))
                    cap_obj = {
                        "id": cid,
                        "kind": "table" if cid.lower().startswith("table") or cid.startswith("表") else "figure",
                        "page": pno + 1,
                        "caption": ln[:360],
                        "source_pdf": pdf_path.name,
                    }
                    page_caps.append(cap_obj)
                    captions.append(cap_obj)

            figs_ref, tbls_ref, p_metrics = _extract_refs_and_metrics(text)
            for mt in p_metrics:
                if mt not in seen_metrics:
                    seen_metrics.add(mt)
                    all_metrics.append(mt)

            # Extract embedded raster images >= 180x140 px
            page_images = page.get_images(full=True)
            img_count_this_page = 0
            for img_info in page_images:
                xref = img_info[0]
                try:
                    base = doc.extract_image(xref)
                    w, h = int(base.get("width", 0)), int(base.get("height", 0))
                    if w < 160 or h < 120:
                        continue
                    im = Image.open(io.BytesIO(base["image"]))
                    img_count_this_page += 1
                    out_p = figures_dir / f"{pdf_path.stem}_p{pno+1:02d}_img{img_count_this_page:02d}.png"
                    im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(out_p, format="PNG")
                    matched_cap = next((c for c in page_caps if c["kind"] == "figure"), None)
                    extracted_figures.append({
                        "figure_id": matched_cap["id"] if matched_cap else f"PDF_p{pno+1}_img{img_count_this_page}",
                        "source_path": str(out_p.resolve()),
                        "source_pdf": pdf_path.name,
                        "page": pno + 1,
                        "extraction_method": "embedded_raster",
                        "pixel_width": w,
                        "pixel_height": h,
                        "caption": matched_cap["caption"] if matched_cap else "",
                    })
                except Exception:
                    continue

            # If page has a figure caption but no large embedded raster (e.g. vector plot), render high-DPI page crop
            fig_caps_on_page = [c for c in page_caps if c["kind"] == "figure"]
            if fig_caps_on_page and img_count_this_page == 0:
                try:
                    pix = page.get_pixmap(dpi=render_dpi)
                    im = Image.open(io.BytesIO(pix.tobytes("png")))
                    out_p = figures_dir / f"{pdf_path.stem}_p{pno+1:02d}_vector_render.png"
                    im.save(out_p, format="PNG")
                    extracted_figures.append({
                        "figure_id": fig_caps_on_page[0]["id"],
                        "source_path": str(out_p.resolve()),
                        "source_pdf": pdf_path.name,
                        "page": pno + 1,
                        "extraction_method": f"page_render_{render_dpi}dpi_needs_bbox_crop",
                        "pixel_width": im.size[0],
                        "pixel_height": im.size[1],
                        "caption": fig_caps_on_page[0]["caption"],
                    })
                except Exception:
                    pass

            pages_out.append({
                "page": pno + 1,
                "char_count": len(text),
                "preview_lines": lines[:18],
                "full_text": text[:12000],
                "figure_refs": figs_ref,
                "table_refs": tbls_ref,
                "captions": page_caps,
            })
        doc.close()
    else:
        pdftotext = shutil.which("pdftotext")
        if pdftotext:
            method = "pdftotext"
            proc = subprocess.run([pdftotext, str(pdf_path), "-"], capture_output=True, text=True, errors="replace", timeout=30)
            if proc.returncode == 0:
                raw_pages = proc.stdout.split("\x0c")
                for pno, ptxt in enumerate(raw_pages, start=1):
                    if not ptxt.strip():
                        continue
                    lines = [ln.strip() for ln in ptxt.splitlines() if ln.strip()]
                    figs_ref, tbls_ref, p_metrics = _extract_refs_and_metrics(ptxt)
                    for mt in p_metrics:
                        if mt not in seen_metrics:
                            seen_metrics.add(mt)
                            all_metrics.append(mt)
                    pages_out.append({
                        "page": pno,
                        "char_count": len(ptxt),
                        "preview_lines": lines[:18],
                        "full_text": ptxt[:12000],
                        "figure_refs": figs_ref,
                        "table_refs": tbls_ref,
                        "captions": [],
                    })

    return {
        "source_path": str(pdf_path.resolve()),
        "file_name": pdf_path.name,
        "extraction_method": method,
        "page_count": len(pages_out),
        "captions": captions,
        "extracted_figures": extracted_figures,
        "metrics": all_metrics[:120],
        "pages": pages_out,
    }


def extract_standalone_image(img_path: Path) -> Dict[str, Any]:
    info: Dict[str, Any] = {
        "figure_id": img_path.stem,
        "source_path": str(img_path.resolve()),
        "file_name": img_path.name,
        "ext": img_path.suffix.lower(),
        "pixel_width": None,
        "pixel_height": None,
    }
    if img_path.suffix.lower() != ".svg":
        try:
            with Image.open(img_path) as im:
                info["pixel_width"], info["pixel_height"] = im.size
        except Exception:
            pass
    return info


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract structured content, figures, tables, charts, and evidence anchors.")
    parser.add_argument("--input-dir", default="/input", help="Input directory containing research materials.")
    parser.add_argument("--starting-deck", default=None, help="Optional path to starting .pptx deck.")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for extracted assets and inventory.")
    parser.add_argument("--pdf-dpi", type=int, default=220, help="DPI when rendering vector PDF figure pages.")
    parser.add_argument("--out", default=None, help="Path to write source_inventory.json.")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    starting_deck_data = None
    if args.starting_deck and Path(args.starting_deck).is_file():
        starting_deck_data = extract_starting_deck(Path(args.starting_deck), work_dir / "extracted_deck_media")

    pdfs_data: List[Dict[str, Any]] = []
    text_docs: List[Dict[str, Any]] = []
    standalone_images: List[Dict[str, Any]] = []

    if input_dir.exists():
        for fp in sorted(input_dir.rglob("*")):
            if not fp.is_file():
                continue
            suf = fp.suffix.lower()
            if suf == ".pdf":
                pdfs_data.append(extract_pdf_paper(fp, work_dir / "extracted_pdf_figures", render_dpi=args.pdf_dpi))
            elif suf in (".md", ".txt", ".tex", ".rst") and fp.name.lower() != "task.md":
                txt = fp.read_text(encoding="utf-8", errors="replace")
                figs_r, tbls_r, metrics = _extract_refs_and_metrics(txt)
                text_docs.append({
                    "source_path": str(fp.resolve()),
                    "file_name": fp.name,
                    "char_count": len(txt),
                    "preview": txt[:4000],
                    "figure_refs": figs_r,
                    "table_refs": tbls_r,
                    "metrics": metrics,
                })
            elif suf in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".svg"):
                standalone_images.append(extract_standalone_image(fp))

    # Build unified known figure/table IDs and metric anchors for downstream audit
    known_figure_ids: set[str] = set()
    known_table_ids: set[str] = set()
    known_metrics: set[str] = set()

    if starting_deck_data:
        for sl in starting_deck_data["slides"]:
            known_figure_ids.update(sl["figure_refs"])
            known_table_ids.update(sl["table_refs"])
            known_metrics.update(sl["metrics"])
            for im in sl["images"]:
                known_figure_ids.add(im["figure_id"])
            for tb in sl["tables"]:
                known_table_ids.add(tb["table_id"])

    for pdf in pdfs_data:
        for cap in pdf["captions"]:
            if cap["kind"] == "table":
                known_table_ids.add(cap["id"])
            else:
                known_figure_ids.add(cap["id"])
        for ef in pdf["extracted_figures"]:
            known_figure_ids.add(ef["figure_id"])
        known_metrics.update(pdf["metrics"])

    for td in text_docs:
        known_figure_ids.update(td["figure_refs"])
        known_table_ids.update(td["table_refs"])
        known_metrics.update(td["metrics"])

    for si in standalone_images:
        known_figure_ids.add(si["figure_id"])

    inventory = {
        "starting_deck": starting_deck_data,
        "pdfs": pdfs_data,
        "text_docs": text_docs,
        "standalone_images": standalone_images,
        "catalog": {
            "known_figure_ids": sorted(known_figure_ids),
            "known_table_ids": sorted(known_table_ids),
            "known_metrics": sorted(known_metrics)[:250],
        },
    }

    out_path = Path(args.out) if args.out else (work_dir / "source_inventory.json")
    write_json(out_path, inventory)

    summary = {
        "source_inventory_path": str(out_path),
        "starting_deck_slides": starting_deck_data["slide_count"] if starting_deck_data else 0,
        "starting_deck_defects": starting_deck_data["pre_adaptation_defects"] if starting_deck_data else {},
        "pdfs_extracted": len(pdfs_data),
        "pdf_figures_extracted": sum(len(p["extracted_figures"]) for p in pdfs_data),
        "standalone_images": len(standalone_images),
        "known_figure_ids": sorted(known_figure_ids)[:25],
        "known_table_ids": sorted(known_table_ids)[:25],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
