#!/usr/bin/env python3
"""Step 4: True Master/Layout/Placeholder-Inheriting OOXML PPTX Builder & Migrator.

Key engineering guarantees:
1. True target template inheritance: opens target .pptx (auto-converting .potx if needed),
   removes sample template slides with full XML relationship cleanup (`drop_rel`), and
   instantiates EVERY output slide from `prs.slide_layouts[layout_idx]`.
2. Real placeholder population + clean unused-placeholder removal (zero stray "Click to add text"),
   with explicit `placeholder_fallback` logging whenever a template layout lacks a required slot.
3. Dual-script OOXML font binding (`a:latin` + `a:ea`) and WCAG-verified theme color tokens
   (seamlessly handling light <-> dark template migrations!).
4. Zero-distortion figure adaptation (`<= 1%` distortion), optional `safe_trim` whitespace
   removal with axis-label padding guard, SVG/PDF-to-300DPI-PNG conversion, multi-figure aligned grids,
   and aligned source-attributed captions.
5. Editable native PowerPoint tables and native PowerPoint charts styled with target theme colors.
6. Deck-wide batch consistency: uniform footer text, monotonic slide numbering across slides 1..N,
   consistent safe-box margins, and structured non-copy-paste speaker notes.
7. Outputs editable `.pptx`, `evidence_map.json`, and `change_log.json`.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    NS,
    contains_cjk,
    emu_to_in,
    get_preset_for_aspect,
    in_to_emu,
    load_typography_presets,
    normalize_hex,
    read_json,
    sha256_file,
    write_json,
)
from scripts.inspect_template_ooxml import ensure_openable_pptx

from PIL import Image  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.chart.data import CategoryChartData  # type: ignore
from pptx.dml.color import RGBColor  # type: ignore
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION  # type: ignore
from pptx.enum.shapes import MSO_SHAPE  # type: ignore
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # type: ignore
from pptx.oxml.ns import qn  # type: ignore
from pptx.oxml.xmlchemy import OxmlElement  # type: ignore
from pptx.util import Inches, Pt  # type: ignore


def _rgb(hex_str: str) -> RGBColor:
    h = normalize_hex(hex_str)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_run_dual_font(
    run: Any,
    latin_font: str,
    ea_font: str,
    size_pt: float,
    color_hex: str,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Explicitly set both a:latin and a:ea typefaces in OOXML so mixed EN/ZH never falls back to tofu."""
    run.font.name = latin_font
    run.font.size = Pt(float(size_pt))
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color_hex)

    rPr = run._r.get_or_add_rPr()
    for tag, typeface in (("a:latin", latin_font), ("a:ea", ea_font), ("a:cs", latin_font)):
        existing = rPr.find(qn(tag))
        if existing is not None:
            rPr.remove(existing)
        el = OxmlElement(tag)
        el.set("typeface", typeface)
        rPr.append(el)


def _remove_shape_element(shape: Any) -> None:
    sp = shape._element
    parent = sp.getparent()
    if parent is not None:
        parent.remove(sp)


def clear_template_sample_slides(prs: Presentation) -> int:
    """Safely remove all pre-existing sample slides from a template while keeping masters/layouts intact."""
    sldIdLst = prs.slides._sldIdLst
    removed = 0
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass
        sldIdLst.remove(sldId)
        removed += 1
    return removed


def _set_paragraph_bullet(paragraph: Any, enable: bool = True, char: str = "•") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        old = pPr.find(qn(tag))
        if old is not None:
            pPr.remove(old)
    if not enable:
        pPr.append(OxmlElement("a:buNone"))
    else:
        buChar = OxmlElement("a:buChar")
        buChar.set("char", char)
        pPr.append(buChar)


def _populate_bullets_in_tf(
    tf: Any,
    bullets: List[Dict[str, Any]],
    latin_font: str,
    ea_font: str,
    body_pt: float,
    body_color: str,
    accent_color: str,
    line_spacing: float = 1.15,
    space_after_pt: float = 6.0,
    heading: Optional[str] = None,
    heading_pt: Optional[float] = None,
) -> None:
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)

    first_para = True
    if heading:
        p = tf.paragraphs[0]
        first_para = False
        _set_paragraph_bullet(p, enable=False)
        p.space_after = Pt(space_after_pt + 2)
        p.line_spacing = 1.12
        r = p.add_run()
        r.text = heading
        _set_run_dual_font(
            r,
            latin_font=latin_font,
            ea_font=ea_font,
            size_pt=heading_pt or (body_pt + 2.0),
            color_hex=accent_color,
            bold=True,
        )

    for b in bullets:
        p = tf.paragraphs[0] if first_para else tf.add_paragraph()
        first_para = False
        lvl = max(0, min(3, int(b.get("level", 0) or 0)))
        p.level = lvl
        p.line_spacing = float(line_spacing)
        p.space_after = Pt(float(space_after_pt))
        _set_paragraph_bullet(p, enable=True, char="•" if lvl == 0 else "–")

        pt_val = max(12.0, float(body_pt) - min(2.0, lvl * 1.5))
        bold_prefix = (b.get("bold_prefix") or "").strip()
        text = (b.get("text") or "").strip()

        if bold_prefix:
            r1 = p.add_run()
            r1.text = bold_prefix + (" " if text and not bold_prefix.endswith(("：", ":")) else "")
            _set_run_dual_font(r1, latin_font, ea_font, pt_val, accent_color, bold=True)
        if text:
            r2 = p.add_run()
            r2.text = text
            _set_run_dual_font(r2, latin_font, ea_font, pt_val, body_color, bold=False)


def _prepare_figure_image(
    fig_spec: Dict[str, Any],
    work_media_dir: Path,
    fig_rules: Dict[str, Any],
) -> Tuple[Optional[Path], Dict[str, Any]]:
    """Prepare a figure image: convert SVG/PDF to high-DPI PNG, apply optional safe_trim or bbox crop."""
    raw_path = Path(fig_spec["source_path"])
    meta: Dict[str, Any] = {
        "source_path": str(raw_path),
        "crop_applied": "none",
        "converted_from_vector": False,
        "error": None,
    }
    if not raw_path.is_file():
        meta["error"] = f"Figure source file not found: {raw_path}"
        return None, meta

    work_media_dir.mkdir(parents=True, exist_ok=True)
    suf = raw_path.suffix.lower()
    working_png: Optional[Path] = None

    # Handle vector inputs (SVG / PDF)
    if suf == ".svg":
        out_png = work_media_dir / f"{raw_path.stem}_svg300.png"
        rsvg = shutil.which("rsvg-convert")
        if rsvg:
            proc = subprocess.run([rsvg, "-d", "300", "-p", "300", "-o", str(out_png), str(raw_path)], capture_output=True)
            if proc.returncode == 0 and out_png.is_file():
                working_png = out_png
                meta["converted_from_vector"] = True
        if working_png is None:
            try:
                import cairosvg  # type: ignore

                cairosvg.svg2png(url=str(raw_path), write_to=str(out_png), dpi=300)
                if out_png.is_file():
                    working_png = out_png
                    meta["converted_from_vector"] = True
            except Exception:
                pass
        if working_png is None:
            meta["error"] = f"Could not rasterize SVG {raw_path} (no rsvg-convert/cairosvg available)."
            return None, meta
    elif suf == ".pdf":
        out_png = work_media_dir / f"{raw_path.stem}_pdf300.png"
        try:
            try:
                import pymupdf as fitz_mod  # type: ignore
            except Exception:
                import fitz as fitz_mod  # type: ignore
            doc = fitz_mod.open(str(raw_path))
            pix = doc[0].get_pixmap(dpi=300)
            pix.save(str(out_png))
            doc.close()
            working_png = out_png
            meta["converted_from_vector"] = True
        except Exception as exc:
            meta["error"] = f"Could not rasterize PDF figure {raw_path}: {exc}"
            return None, meta
    else:
        working_png = raw_path

    try:
        im = Image.open(working_png)
        im.load()
    except Exception as exc:
        meta["error"] = f"Failed to open image {working_png}: {exc}"
        return None, meta

    orig_w, orig_h = im.size
    meta["original_pixel_size"] = [orig_w, orig_h]

    crop_mode = fig_spec.get("crop_mode", "none")
    bbox_norm = fig_spec.get("bbox_norm")

    if crop_mode == "bbox" and isinstance(bbox_norm, list) and len(bbox_norm) == 4:
        x0 = max(0, min(orig_w - 1, int(round(float(bbox_norm[0]) * orig_w))))
        y0 = max(0, min(orig_h - 1, int(round(float(bbox_norm[1]) * orig_h))))
        x1 = max(x0 + 10, min(orig_w, int(round(float(bbox_norm[2]) * orig_w))))
        y1 = max(y0 + 10, min(orig_h, int(round(float(bbox_norm[3]) * orig_h))))
        im = im.crop((x0, y0, x1, y1))
        meta["crop_applied"] = f"bbox({x0},{y0},{x1},{y1})"
    elif crop_mode == "safe_trim":
        # Trim ONLY uniform outer background margins while keeping a safety buffer so axis ticks/labels are never clipped
        rgb = im.convert("RGB")
        px = rgb.load()
        bg_samples = [px[0, 0], px[orig_w - 1, 0], px[0, orig_h - 1], px[orig_w - 1, orig_h - 1]]
        bg = bg_samples[0]
        tol = int(fig_rules.get("safe_trim_bg_tolerance", 14))
        corners_uniform = all(
            abs(c[0] - bg[0]) <= tol and abs(c[1] - bg[1]) <= tol and abs(c[2] - bg[2]) <= tol
            for c in bg_samples
        )
        if corners_uniform and orig_w >= 80 and orig_h >= 80:
            # Find bounding box of non-background pixels
            diff_im = Image.new("L", (orig_w, orig_h), 0)
            # Fast bounding box via channel difference
            bg_img = Image.new("RGB", (orig_w, orig_h), bg)
            from PIL import ImageChops  # type: ignore

            diff = ImageChops.difference(rgb, bg_img).convert("L")
            mask = diff.point(lambda v: 255 if v > tol else 0)
            bbox = mask.getbbox()
            if bbox:
                pad = int(fig_rules.get("safe_trim_padding_px", 10))
                nx0 = max(0, bbox[0] - pad)
                ny0 = max(0, bbox[1] - pad)
                nx1 = min(orig_w, bbox[2] + pad)
                ny1 = min(orig_h, bbox[3] + pad)
                trimmed_area_ratio = ((nx1 - nx0) * (ny1 - ny0)) / max(1, orig_w * orig_h)
                # Only apply trim if meaningful whitespace removed (>4%) and not collapsing image (<15%)
                if 0.15 < trimmed_area_ratio < 0.96:
                    im = im.crop((nx0, ny0, nx1, ny1))
                    meta["crop_applied"] = f"safe_trim({nx0},{ny0},{nx1},{ny1},pad={pad}px)"

    final_w, final_h = im.size
    meta["final_pixel_size"] = [final_w, final_h]
    out_final = work_media_dir / f"prepared_{abs(hash((str(raw_path), meta['crop_applied']))) % 10**9}_{raw_path.stem}.png"
    im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(out_final, format="PNG")
    return out_final, meta


def _place_picture_contain(
    slide: Any,
    img_path: Path,
    slot: Dict[str, float],
    caption: Optional[str],
    source_citation: Optional[str],
    latin_font: str,
    ea_font: str,
    caption_color: str,
    caption_pt: float,
    fig_rules: Dict[str, Any],
) -> Dict[str, Any]:
    """Place an image inside `slot` with STRICT aspect-ratio preservation (distortion < 0.5%) + aligned caption."""
    with Image.open(img_path) as im:
        px_w, px_h = im.size

    cap_text = ""
    if caption and source_citation and source_citation.lower() not in caption.lower():
        cap_text = f"{caption}  [{source_citation}]"
    else:
        cap_text = caption or source_citation or ""

    cap_h = float(fig_rules.get("caption_height_in", 0.42)) if cap_text else 0.0
    cap_gap = float(fig_rules.get("caption_gap_in", 0.06)) if cap_text else 0.0
    img_max_h = max(0.6, slot["height"] - cap_h - cap_gap)
    img_max_w = max(0.6, slot["width"])

    nat_ratio = px_w / max(1.0, float(px_h))
    slot_ratio = img_max_w / max(0.01, img_max_h)

    if nat_ratio >= slot_ratio:
        placed_w = img_max_w
        placed_h = placed_w / nat_ratio
    else:
        placed_h = img_max_h
        placed_w = placed_h * nat_ratio

    placed_left = slot["left"] + (img_max_w - placed_w) / 2.0
    placed_top = slot["top"] + (img_max_h - placed_h) / 2.0

    # Pass ONLY width (or height) or exact proportional width & height in EMU
    w_emu = in_to_emu(placed_w)
    h_emu = int(round(w_emu / nat_ratio))
    pic = slide.shapes.add_picture(str(img_path), in_to_emu(placed_left), in_to_emu(placed_top), width=w_emu, height=h_emu)

    actual_w = emu_to_in(pic.width)
    actual_h = emu_to_in(pic.height)
    eff_dpi = round(min(px_w / max(0.05, actual_w), px_h / max(0.05, actual_h)), 1)
    distortion = round(abs((actual_w / max(0.01, actual_h)) / nat_ratio - 1.0), 5)

    if cap_text:
        cap_top = placed_top + actual_h + cap_gap
        cap_box = slide.shapes.add_textbox(
            in_to_emu(slot["left"]),
            in_to_emu(min(cap_top, slot["top"] + slot["height"] - cap_h)),
            in_to_emu(slot["width"]),
            in_to_emu(cap_h),
        )
        cap_box.name = f"Caption_{img_path.stem[:18]}"
        tf = cap_box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 1.08
        r = p.add_run()
        r.text = cap_text[:180]
        _set_run_dual_font(r, latin_font, ea_font, caption_pt, caption_color, italic=False)

    return {
        "placed_bbox": {
            "left": round(placed_left, 3),
            "top": round(placed_top, 3),
            "width": round(actual_w, 3),
            "height": round(actual_h, 3),
        },
        "pixel_size": [px_w, px_h],
        "effective_dpi": eff_dpi,
        "aspect_distortion": distortion,
        "caption_placed": bool(cap_text),
    }


def _place_native_table(
    slide: Any,
    tbl_spec: Dict[str, Any],
    slot: Dict[str, float],
    latin_font: str,
    ea_font: str,
    colors: Dict[str, Any],
    preset: Dict[str, Any],
) -> Dict[str, Any]:
    headers = tbl_spec.get("headers") or []
    rows = tbl_spec.get("rows") or []
    if not headers and rows:
        headers = [f"Col {i+1}" for i in range(len(rows[0]))]
    ncols = max(1, len(headers), max((len(r) for r in rows), default=0))
    nrows = 1 + len(rows)

    cap_text = "  ".join(x for x in (tbl_spec.get("caption"), tbl_spec.get("source_citation")) if x)
    cap_h = 0.36 if cap_text else 0.0
    tbl_h = max(1.0, min(slot["height"] - cap_h - 0.08, nrows * 0.48 + 0.15))

    tbl_shape = slide.shapes.add_table(
        nrows,
        ncols,
        in_to_emu(slot["left"]),
        in_to_emu(slot["top"]),
        in_to_emu(slot["width"]),
        in_to_emu(tbl_h),
    )
    tbl = tbl_shape.table

    # Smart proportional column widths based on max char length per column
    col_weights = []
    for c in range(ncols):
        max_len = len(str(headers[c])) if c < len(headers) else 4
        for r in rows:
            if c < len(r):
                max_len = max(max_len, len(str(r[c])))
        col_weights.append(max(5, min(32, max_len)))
    total_w = float(sum(col_weights))
    for c in range(ncols):
        tbl.columns[c].width = in_to_emu(slot["width"] * (col_weights[c] / total_w))

    hdr_pt = float(preset["table_header_pt_ladder"][0 if ncols <= 6 else -1])
    body_pt = float(preset["table_body_pt_ladder"][0 if (nrows <= 7 and ncols <= 6) else -1])

    # Style header row
    for c in range(ncols):
        cell = tbl.cell(0, c)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(colors["table_header_bg"])
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(headers[c]) if c < len(headers) else ""
        _set_run_dual_font(r, latin_font, ea_font, hdr_pt, colors["table_header_fg"], bold=True)

    # Style data rows with theme-compatible zebra banding
    for r_idx, row in enumerate(rows, start=1):
        for c in range(ncols):
            cell = tbl.cell(r_idx, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(colors["table_row_alt_bg"] if r_idx % 2 == 0 else colors["background"])
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(row[c]) if c < len(row) else ""
            _set_run_dual_font(r, latin_font, ea_font, body_pt, colors["body"], bold=(c == 0))

    if cap_text:
        cap_box = slide.shapes.add_textbox(
            in_to_emu(slot["left"]),
            in_to_emu(slot["top"] + tbl_h + 0.06),
            in_to_emu(slot["width"]),
            in_to_emu(cap_h),
        )
        cap_box.name = "TableCaption"
        p = cap_box.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = cap_text[:180]
        _set_run_dual_font(r, latin_font, ea_font, preset["caption_pt_ladder"][0], colors["muted"])

    return {"rows": nrows, "cols": ncols, "editable_native_table": True}


def _place_native_chart(
    slide: Any,
    ch_spec: Dict[str, Any],
    slot: Dict[str, float],
    latin_font: str,
    ea_font: str,
    colors: Dict[str, Any],
    preset: Dict[str, Any],
) -> Dict[str, Any]:
    ct_map = {
        "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
    }
    xl_type = ct_map.get(ch_spec.get("chart_type", "column_clustered"), XL_CHART_TYPE.COLUMN_CLUSTERED)
    chart_data = CategoryChartData()
    cats = [str(c) for c in (ch_spec.get("categories") or [])]
    chart_data.categories = cats
    for ser in ch_spec.get("series") or []:
        vals = [float(v) if v is not None else 0.0 for v in ser.get("values", [])]
        chart_data.add_series(str(ser.get("name", "Series")), vals)

    cap_text = "  ".join(x for x in (ch_spec.get("caption"), ch_spec.get("source_citation")) if x)
    cap_h = 0.36 if cap_text else 0.0
    ch_h = max(1.8, slot["height"] - cap_h - 0.08)

    graphic = slide.shapes.add_chart(
        xl_type,
        in_to_emu(slot["left"]),
        in_to_emu(slot["top"]),
        in_to_emu(slot["width"]),
        in_to_emu(ch_h),
        chart_data,
    )
    chart = graphic.chart
    chart.has_legend = len(ch_spec.get("series") or []) > 1 or xl_type == XL_CHART_TYPE.PIE
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        try:
            chart.legend.font.name = latin_font
            chart.legend.font.size = Pt(11)
            chart.legend.font.color.rgb = _rgb(colors["body"])
        except Exception:
            pass

    if ch_spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = ch_spec["title"]
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                _set_run_dual_font(r, latin_font, ea_font, 13, colors["title"], bold=True)

    palette = colors.get("chart_palette") or ["1D4ED8", "0F766E", "B45309", "6D28D9", "BE123C", "0369A1"]
    try:
        plot = chart.plots[0]
        for s_idx, ser in enumerate(plot.series):
            c_hex = palette[s_idx % len(palette)]
            if xl_type == XL_CHART_TYPE.LINE_MARKERS:
                ser.format.line.color.rgb = _rgb(c_hex)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = _rgb(c_hex)
    except Exception:
        pass

    # Style category & value axes with theme contrast colors
    for ax_attr in ("category_axis", "value_axis"):
        try:
            ax = getattr(chart, ax_attr)
            ax.tick_labels.font.name = latin_font
            ax.tick_labels.font.size = Pt(11)
            ax.tick_labels.font.color.rgb = _rgb(colors["body"])
        except Exception:
            pass

    if cap_text:
        cap_box = slide.shapes.add_textbox(
            in_to_emu(slot["left"]),
            in_to_emu(slot["top"] + ch_h + 0.06),
            in_to_emu(slot["width"]),
            in_to_emu(cap_h),
        )
        cap_box.name = "ChartCaption"
        p = cap_box.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = cap_text[:180]
        _set_run_dual_font(r, latin_font, ea_font, preset["caption_pt_ladder"][0], colors["muted"])

    return {"chart_type": ch_spec.get("chart_type"), "series_count": len(ch_spec.get("series") or []), "editable_native_chart": True}


def _apply_uniform_footer_and_number(
    slide: Any,
    slide_num: int,
    total_slides: int,
    role: str,
    footer_policy: Dict[str, Any],
    slide_w: float,
    slide_h: float,
    latin_font: str,
    ea_font: str,
    muted_color: str,
    footer_pt: float,
) -> Dict[str, Any]:
    """Populate layout FOOTER / SLIDE_NUMBER placeholders if present, else place master-aligned footer band."""
    if not footer_policy.get("enabled", True):
        return {"footer_applied": False}
    if role == "cover" and footer_policy.get("skip_cover_slide_number", True):
        # Clean empty footer placeholders on cover slide
        for ph in list(slide.placeholders):
            try:
                if ph.placeholder_format.type.name in ("FOOTER", "SLIDE_NUMBER", "DATE"):
                    _remove_shape_element(ph)
            except Exception:
                pass
        return {"footer_applied": False, "skipped_cover": True}

    ft_text = (footer_policy.get("footer_text") or "").strip()
    num_text = f"{slide_num} / {total_slides}" if footer_policy.get("show_slide_number", True) else ""
    date_text = (footer_policy.get("date_text") or "").strip()

    used_ft_ph = False
    used_num_ph = False
    used_date_ph = False

    for ph in list(slide.placeholders):
        try:
            pht = ph.placeholder_format.type.name
        except Exception:
            continue
        if pht == "FOOTER":
            if ft_text:
                ph.text_frame.clear()
                p = ph.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = ft_text
                _set_run_dual_font(r, latin_font, ea_font, footer_pt, muted_color)
                used_ft_ph = True
            else:
                _remove_shape_element(ph)
        elif pht == "SLIDE_NUMBER":
            if num_text:
                ph.text_frame.clear()
                p = ph.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.RIGHT
                r = p.add_run()
                r.text = num_text
                _set_run_dual_font(r, latin_font, ea_font, footer_pt, muted_color)
                used_num_ph = True
            else:
                _remove_shape_element(ph)
        elif pht == "DATE":
            if date_text:
                ph.text_frame.clear()
                p = ph.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = date_text
                _set_run_dual_font(r, latin_font, ea_font, footer_pt, muted_color)
                used_date_ph = True
            else:
                _remove_shape_element(ph)

    band_top = slide_h - 0.38
    if ft_text and not used_ft_ph:
        fb = slide.shapes.add_textbox(Inches(0.55), Inches(band_top), Inches(slide_w - 2.3), Inches(0.28))
        fb.name = "BatchFooterText"
        p = fb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = ft_text
        _set_run_dual_font(r, latin_font, ea_font, footer_pt, muted_color)

    if num_text and not used_num_ph:
        nb = slide.shapes.add_textbox(Inches(slide_w - 1.55), Inches(band_top), Inches(1.0), Inches(0.28))
        nb.name = "BatchSlideNumber"
        p = nb.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = num_text
        _set_run_dual_font(r, latin_font, ea_font, footer_pt, muted_color)

    return {
        "footer_applied": True,
        "used_footer_placeholder": used_ft_ph,
        "used_slide_number_placeholder": used_num_ph,
    }


def _write_speaker_notes(slide: Any, notes_spec: Any) -> bool:
    lines: List[str] = []
    if isinstance(notes_spec, str) and notes_spec.strip():
        lines.append(notes_spec.strip())
    elif isinstance(notes_spec, dict):
        dps = notes_spec.get("delivery_points") or []
        if dps:
            lines.append("[Delivery Key Points]")
            for d in dps:
                if str(d).strip():
                    lines.append(f"- {str(d).strip()}")
        if notes_spec.get("transition"):
            lines.append(f"[Transition] {str(notes_spec['transition']).strip()}")
        if notes_spec.get("evidence_anchor"):
            lines.append(f"[Evidence Anchor] {str(notes_spec['evidence_anchor']).strip()}")
        if notes_spec.get("qa_backup"):
            lines.append(f"[Q&A Backup] {str(notes_spec['qa_backup']).strip()}")

    if not lines:
        return False
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    tf.clear()
    tf.text = "\n".join(lines)
    return True


def build_adapted_deck(
    plan: Dict[str, Any],
    template_spec_payload: Dict[str, Any],
    work_dir: Path,
    output_pptx_override: Optional[Path] = None,
) -> Dict[str, Any]:
    target_spec = template_spec_payload["target_template"]
    openable_template, converted_potx = ensure_openable_pptx(Path(target_spec["source_path"]), work_dir)
    prs = Presentation(str(openable_template))

    removed_samples = clear_template_sample_slides(prs)

    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    aspect_label = target_spec["dimensions"]["aspect_ratio_label"]
    preset = get_preset_for_aspect(aspect_label)
    fig_rules = load_typography_presets()["figure_rules"]

    ta = plan["theme_adaptation"]
    fonts = ta["fonts"]
    colors = ta["colors"]
    latin_major = fonts.get("latin_major", "Liberation Sans")
    latin_minor = fonts.get("latin_minor", latin_major)
    ea_major = fonts.get("ea_major", "Noto Sans CJK SC")
    ea_minor = fonts.get("ea_minor", ea_major)

    layouts_by_idx = {l["layout_index"]: l for l in target_spec["layouts"]}
    footer_policy = plan.get("footer_policy") or {"enabled": True, "show_slide_number": True, "skip_cover_slide_number": True}

    slides_plan = plan.get("slides") or []
    total_slides = len(slides_plan)
    work_media_dir = work_dir / "prepared_figures"

    change_records: List[Dict[str, Any]] = []
    if converted_potx:
        change_records.append({
            "scope": "deck",
            "action": "potx_content_type_conversion",
            "detail": f"Converted .potx template {target_spec['source_path']} to editable .pptx preserving all masters, layouts, and theme XML.",
        })
    if removed_samples > 0:
        change_records.append({
            "scope": "deck",
            "action": "removed_template_sample_slides",
            "detail": f"Cleanly removed {removed_samples} pre-existing template sample slide(s) with OOXML relationship cleanup.",
        })
    for sub in fonts.get("substitutions") or []:
        change_records.append({
            "scope": "theme_fonts",
            "action": "metric_font_fallback",
            "detail": f"{sub['slot']}: {sub['requested']} -> {sub['resolved']} ({sub['status']}, width_factor={sub['width_factor']}).",
        })

    evidence_slides: List[Dict[str, Any]] = []
    placeholder_stats = {"total_slots": 0, "native_placeholder_slots": 0, "fallback_slots": 0}

    for sl_spec in slides_plan:
        snum = int(sl_spec["slide_number"])
        role = sl_spec.get("role", "content")
        l_idx = int(sl_spec.get("target_layout_index", 0))
        if l_idx < 0 or l_idx >= len(prs.slide_layouts):
            l_idx = 0
        layout_obj = prs.slide_layouts[l_idx]
        layout_meta = layouts_by_idx.get(l_idx, target_spec["layouts"][0])
        safe = layout_meta["safe_box"]

        slide = prs.slides.add_slide(layout_obj)

        typo = sl_spec.get("typography_override") or {}
        title_pt = float(typo.get("title_pt") or preset["title_pt_ladder"][0])
        body_pt = float(typo.get("body_pt") or preset["body_l1_pt_ladder"][0])
        line_spacing = float(typo.get("line_spacing") or preset["line_spacing_ladder"][0])
        space_after_pt = float(typo.get("space_after_pt") or preset["space_after_pt_ladder"][0])

        used_ph_ids: set[int] = set()
        slide_changes: List[str] = []

        # 1) Populate Title placeholder (or clean master-aligned fallback if layout has no title PH)
        title_text = (sl_spec.get("title") or "").strip()
        title_ph = slide.shapes.title
        placeholder_stats["total_slots"] += 1
        if title_ph is not None:
            used_ph_ids.add(title_ph.shape_id)
            placeholder_stats["native_placeholder_slots"] += 1
            tf = title_ph.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.line_spacing = 1.08
            r = p.add_run()
            r.text = title_text
            _set_run_dual_font(r, latin_major, ea_major, title_pt, colors["title"], bold=True)
        else:
            placeholder_stats["fallback_slots"] += 1
            slide_changes.append("placeholder_fallback:layout_missing_title_placeholder")
            tb = slide.shapes.add_textbox(Inches(safe["left"]), Inches(0.38), Inches(safe["width"]), Inches(0.75))
            tb.name = "FallbackTitle"
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = title_text
            _set_run_dual_font(r, latin_major, ea_major, title_pt, colors["title"], bold=True)

        # Collect available body/object/subtitle/picture placeholders on this slide (sorted left-to-right)
        body_phs = []
        sub_phs = []
        pic_phs = []
        for ph in slide.placeholders:
            if ph.shape_id in used_ph_ids:
                continue
            try:
                pht = ph.placeholder_format.type.name
            except Exception:
                continue
            if pht == "SUBTITLE":
                sub_phs.append(ph)
            elif pht in ("BODY", "OBJECT", "CONTENT"):
                body_phs.append(ph)
            elif pht == "PICTURE":
                pic_phs.append(ph)
        body_phs.sort(key=lambda x: (int(x.left or 0), int(x.top or 0)))

        # 2) Role-specific layout population
        bullets = sl_spec.get("bullets") or []
        columns = sl_spec.get("columns") or []
        figures = sl_spec.get("figures") or []
        tables = sl_spec.get("tables") or []
        charts = sl_spec.get("charts") or []

        placed_figs_meta: List[Dict[str, Any]] = []
        placed_tbls_meta: List[Dict[str, Any]] = []
        placed_charts_meta: List[Dict[str, Any]] = []

        if role == "cover":
            sub_lines = []
            if sl_spec.get("subtitle"):
                sub_lines.append(str(sl_spec["subtitle"]))
            sub_lines.extend(str(m) for m in (sl_spec.get("metadata_lines") or []) if str(m).strip())
            if sub_lines:
                placeholder_stats["total_slots"] += 1
                target_sub = sub_phs[0] if sub_phs else (body_phs[0] if body_phs else None)
                if target_sub is not None:
                    used_ph_ids.add(target_sub.shape_id)
                    placeholder_stats["native_placeholder_slots"] += 1
                    tf = target_sub.text_frame
                    tf.clear()
                    tf.word_wrap = True
                    for idx_l, ln in enumerate(sub_lines):
                        p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
                        p.space_after = Pt(6)
                        r = p.add_run()
                        r.text = ln
                        _set_run_dual_font(
                            r,
                            latin_minor,
                            ea_minor,
                            preset["subtitle_pt_ladder"][0] if idx_l == 0 else max(13.0, preset["subtitle_pt_ladder"][-1] - 1),
                            colors["body"] if idx_l == 0 else colors["muted"],
                        )
                else:
                    placeholder_stats["fallback_slots"] += 1
                    slide_changes.append("placeholder_fallback:cover_subtitle")
                    sb = slide.shapes.add_textbox(Inches(safe["left"]), Inches(safe["top"] + 0.5), Inches(safe["width"]), Inches(1.8))
                    sb.name = "FallbackCoverSubtitle"
                    tf = sb.text_frame
                    tf.word_wrap = True
                    for idx_l, ln in enumerate(sub_lines):
                        p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
                        p.space_after = Pt(6)
                        r = p.add_run()
                        r.text = ln
                        _set_run_dual_font(r, latin_minor, ea_minor, preset["subtitle_pt_ladder"][0], colors["body"])

        elif role == "section":
            if sl_spec.get("subtitle"):
                target_sub = sub_phs[0] if sub_phs else (body_phs[0] if body_phs else None)
                if target_sub is not None:
                    used_ph_ids.add(target_sub.shape_id)
                    tf = target_sub.text_frame
                    tf.clear()
                    p = tf.paragraphs[0]
                    r = p.add_run()
                    r.text = str(sl_spec["subtitle"])
                    _set_run_dual_font(r, latin_minor, ea_minor, preset["subtitle_pt_ladder"][0], colors["muted"])

        elif figures and bullets:
            # Text + Figure split (Left bullets 44%, Right figure(s) 53%, gutter 0.28 in)
            gutter = 0.28
            left_w = round(safe["width"] * 0.44, 3)
            right_w = round(safe["width"] - left_w - gutter, 3)
            left_slot = {"left": safe["left"], "top": safe["top"], "width": left_w, "height": safe["height"]}
            right_slot = {"left": round(safe["left"] + left_w + gutter, 3), "top": safe["top"], "width": right_w, "height": safe["height"]}

            placeholder_stats["total_slots"] += 1
            if len(body_phs) >= 2:
                # Use left native placeholder for text!
                ph_l = body_phs[0]
                used_ph_ids.add(ph_l.shape_id)
                placeholder_stats["native_placeholder_slots"] += 1
                _populate_bullets_in_tf(
                    ph_l.text_frame, bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt
                )
                # Align right slot to right placeholder geometry clamped inside safe_box
                ph_r = body_phs[1]
                r_left = max(safe["left"], emu_to_in(ph_r.left))
                r_top = max(safe["top"], emu_to_in(ph_r.top))
                r_right = min(safe["left"] + safe["width"], emu_to_in(ph_r.left) + emu_to_in(ph_r.width))
                r_bottom = min(safe["top"] + safe["height"], emu_to_in(ph_r.top) + emu_to_in(ph_r.height))
                if r_right - r_left >= 2.0 and r_bottom - r_top >= 2.0:
                    right_slot = {
                        "left": round(r_left, 3),
                        "top": round(r_top, 3),
                        "width": round(r_right - r_left, 3),
                        "height": round(r_bottom - r_top, 3),
                    }
            else:
                placeholder_stats["fallback_slots"] += 1
                slide_changes.append("placeholder_fallback:text_and_figure_split")
                tb = slide.shapes.add_textbox(
                    in_to_emu(left_slot["left"]), in_to_emu(left_slot["top"]), in_to_emu(left_slot["width"]), in_to_emu(left_slot["height"])
                )
                tb.name = "AdaptedTextPanel"
                _populate_bullets_in_tf(
                    tb.text_frame, bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt
                )

            # Place 1 or 2 stacked figures on the right
            n_figs = len(figures)
            slot_h = (right_slot["height"] - 0.16 * (n_figs - 1)) / max(1, n_figs)
            for f_i, fspec in enumerate(figures):
                prep_p, prep_meta = _prepare_figure_image(fspec, work_media_dir, fig_rules)
                if prep_p is None:
                    slide_changes.append(f"figure_error:{prep_meta['error']}")
                    continue
                sub_slot = {
                    "left": right_slot["left"],
                    "top": round(right_slot["top"] + f_i * (slot_h + 0.16), 3),
                    "width": right_slot["width"],
                    "height": round(slot_h, 3),
                }
                pm = _place_picture_contain(
                    slide, prep_p, sub_slot, fspec.get("caption"), fspec.get("source_citation"),
                    latin_minor, ea_minor, colors["muted"], preset["caption_pt_ladder"][0], fig_rules,
                )
                placed_figs_meta.append({"figure_id": fspec.get("figure_id"), **prep_meta, **pm})

        elif figures and not bullets:
            # Single figure focus or multi-figure aligned grid inside safe_box
            n_figs = len(figures)
            gutter = float(fig_rules.get("min_gutter_in", 0.22))
            slots: List[Dict[str, float]] = []
            if n_figs == 1:
                if pic_phs:
                    p0 = pic_phs[0]
                    pl = max(safe["left"], emu_to_in(p0.left))
                    pt = max(safe["top"], emu_to_in(p0.top))
                    pr = min(safe["left"] + safe["width"], emu_to_in(p0.left) + emu_to_in(p0.width))
                    pb = min(safe["top"] + safe["height"], emu_to_in(p0.top) + emu_to_in(p0.height))
                    if pr - pl >= 2.5 and pb - pt >= 2.0:
                        slots.append({"left": round(pl, 3), "top": round(pt, 3), "width": round(pr - pl, 3), "height": round(pb - pt, 3)})
                    else:
                        slots.append(dict(safe))
                else:
                    slots.append(dict(safe))
            elif n_figs <= 3:
                col_w = (safe["width"] - gutter * (n_figs - 1)) / n_figs
                for i in range(n_figs):
                    slots.append({
                        "left": round(safe["left"] + i * (col_w + gutter), 3),
                        "top": safe["top"],
                        "width": round(col_w, 3),
                        "height": safe["height"],
                    })
            else:
                # 2x2 grid
                col_w = (safe["width"] - gutter) / 2.0
                row_h = (safe["height"] - gutter) / 2.0
                for i in range(min(4, n_figs)):
                    r_i, c_i = divmod(i, 2)
                    slots.append({
                        "left": round(safe["left"] + c_i * (col_w + gutter), 3),
                        "top": round(safe["top"] + r_i * (row_h + gutter), 3),
                        "width": round(col_w, 3),
                        "height": round(row_h, 3),
                    })

            for fspec, slt in zip(figures, slots):
                prep_p, prep_meta = _prepare_figure_image(fspec, work_media_dir, fig_rules)
                if prep_p is None:
                    slide_changes.append(f"figure_error:{prep_meta['error']}")
                    continue
                pm = _place_picture_contain(
                    slide, prep_p, slt, fspec.get("caption"), fspec.get("source_citation"),
                    latin_minor, ea_minor, colors["muted"], preset["caption_pt_ladder"][0], fig_rules,
                )
                placed_figs_meta.append({"figure_id": fspec.get("figure_id"), **prep_meta, **pm})

        elif tables or charts:
            # Optional top concise bullets + bottom native table or native chart
            cur_top = safe["top"]
            rem_h = safe["height"]
            if bullets:
                top_h = round(min(1.65, safe["height"] * 0.32), 3)
                tb = slide.shapes.add_textbox(in_to_emu(safe["left"]), in_to_emu(cur_top), in_to_emu(safe["width"]), in_to_emu(top_h))
                tb.name = "DataSlideSummaryBullets"
                _populate_bullets_in_tf(
                    tb.text_frame, bullets[:4], latin_minor, ea_minor, min(body_pt, 15.0), colors["body"], colors["accent"], 1.12, 4.0
                )
                cur_top = round(cur_top + top_h + 0.14, 3)
                rem_h = round(safe["top"] + safe["height"] - cur_top, 3)

            data_slot = {"left": safe["left"], "top": cur_top, "width": safe["width"], "height": max(1.8, rem_h)}
            if tables:
                tm = _place_native_table(slide, tables[0], data_slot, latin_minor, ea_minor, colors, preset)
                placed_tbls_meta.append({"table_id": tables[0].get("table_id"), **tm})
            elif charts:
                cm = _place_native_chart(slide, charts[0], data_slot, latin_minor, ea_minor, colors, preset)
                placed_charts_meta.append({"chart_id": charts[0].get("chart_id"), **cm})

        elif columns and len(columns) >= 2:
            # Two-column / Comparison layout: use native two-content placeholders when available!
            gutter = 0.28
            col_w = round((safe["width"] - gutter) / 2.0, 3)
            for c_i, col in enumerate(columns[:2]):
                placeholder_stats["total_slots"] += 1
                if c_i < len(body_phs):
                    ph = body_phs[c_i]
                    used_ph_ids.add(ph.shape_id)
                    placeholder_stats["native_placeholder_slots"] += 1
                    _populate_bullets_in_tf(
                        ph.text_frame,
                        col.get("bullets") or [],
                        latin_minor,
                        ea_minor,
                        body_pt,
                        colors["body"],
                        colors["accent"],
                        line_spacing,
                        space_after_pt,
                        heading=col.get("heading"),
                        heading_pt=preset["col_header_pt_ladder"][0],
                    )
                else:
                    placeholder_stats["fallback_slots"] += 1
                    slide_changes.append(f"placeholder_fallback:column_{c_i+1}")
                    left_x = round(safe["left"] + c_i * (col_w + gutter), 3)
                    tb = slide.shapes.add_textbox(in_to_emu(left_x), in_to_emu(safe["top"]), in_to_emu(col_w), in_to_emu(safe["height"]))
                    tb.name = f"AdaptedColumn_{c_i+1}"
                    _populate_bullets_in_tf(
                        tb.text_frame,
                        col.get("bullets") or [],
                        latin_minor,
                        ea_minor,
                        body_pt,
                        colors["body"],
                        colors["accent"],
                        line_spacing,
                        space_after_pt,
                        heading=col.get("heading"),
                        heading_pt=preset["col_header_pt_ladder"][0],
                    )

        else:
            # Standard content / outline / limitations / conclusion / references slide
            if bullets:
                placeholder_stats["total_slots"] += 1
                if body_phs:
                    ph = body_phs[0]
                    used_ph_ids.add(ph.shape_id)
                    placeholder_stats["native_placeholder_slots"] += 1
                    _populate_bullets_in_tf(
                        ph.text_frame, bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt
                    )
                else:
                    placeholder_stats["fallback_slots"] += 1
                    slide_changes.append("placeholder_fallback:body_content")
                    tb = slide.shapes.add_textbox(
                        in_to_emu(safe["left"]), in_to_emu(safe["top"]), in_to_emu(safe["width"]), in_to_emu(safe["height"])
                    )
                    tb.name = "AdaptedBodyContent"
                    _populate_bullets_in_tf(
                        tb.text_frame, bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt
                    )

        # 3) Cleanly remove unused non-footer placeholders so no stray "Click to add text" leaks into PDF!
        for ph in list(slide.placeholders):
            if ph.shape_id in used_ph_ids:
                continue
            try:
                pht = ph.placeholder_format.type.name
            except Exception:
                pht = ""
            if pht in ("FOOTER", "SLIDE_NUMBER", "DATE"):
                continue
            _remove_shape_element(ph)

        # 4) Enforce uniform footer & monotonic slide number across ALL slides (1..N)
        _apply_uniform_footer_and_number(
            slide, snum, total_slides, role, footer_policy, slide_w, slide_h, latin_minor, ea_minor, colors["muted"], preset["footer_pt"]
        )

        # 5) Write structured speaker notes
        notes_written = _write_speaker_notes(slide, sl_spec.get("speaker_notes"))

        if slide_changes:
            for ch_msg in slide_changes:
                change_records.append({"scope": f"slide_{snum}", "action": ch_msg.split(":")[0], "detail": ch_msg})
        change_records.append({
            "scope": f"slide_{snum}",
            "action": "adapted_to_target_layout",
            "detail": f"Slide {snum} ({role}) -> layout[{l_idx}] '{layout_obj.name}', title={title_pt}pt, body={body_pt}pt, notes={notes_written}.",
        })

        evidence_slides.append({
            "slide_number": snum,
            "source_slide_index": sl_spec.get("source_slide_index"),
            "title": title_text,
            "role": role,
            "target_layout": layout_obj.name,
            "master_inherited": True,
            "claim_summary": title_text,
            "evidence_refs": sl_spec.get("evidence_refs") or [],
            "figures_on_slide": placed_figs_meta,
            "tables_on_slide": placed_tbls_meta,
            "charts_on_slide": placed_charts_meta,
            "notes_evidence_anchor": (sl_spec.get("speaker_notes") or {}).get("evidence_anchor", "") if isinstance(sl_spec.get("speaker_notes"), dict) else "",
            "uncertainty": sl_spec.get("uncertainty_notes") or [],
        })

    out_pptx = output_pptx_override or Path(plan["output_pptx_path"])
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    out_dir = out_pptx.parent
    evidence_map_path = out_dir / "evidence_map.json"
    change_log_path = out_dir / "change_log.json"

    evidence_map = {
        "schema_version": "1.0.0",
        "case_id": plan.get("case_id", "unknown_case"),
        "output_pptx": str(out_pptx.resolve()),
        "source_files": [x for x in (plan.get("target_template_path"), plan.get("starting_deck_path")) if x],
        "slides": evidence_slides,
    }
    write_json(evidence_map_path, evidence_map)

    adoption_rate = round(
        placeholder_stats["native_placeholder_slots"] / max(1, placeholder_stats["total_slots"]), 3
    )
    change_log = {
        "schema_version": "1.0.0",
        "case_id": plan.get("case_id", "unknown_case"),
        "target_template": target_spec["source_path"],
        "starting_deck": plan.get("starting_deck_path"),
        "output_pptx": str(out_pptx.resolve()),
        "output_pptx_sha256": sha256_file(out_pptx),
        "slide_count": total_slides,
        "placeholder_stats": {**placeholder_stats, "adoption_rate": adoption_rate},
        "changes": change_records,
    }
    write_json(change_log_path, change_log)

    return {
        "output_pptx": str(out_pptx.resolve()),
        "evidence_map": str(evidence_map_path.resolve()),
        "change_log": str(change_log_path.resolve()),
        "slide_count": total_slides,
        "placeholder_adoption_rate": adoption_rate,
        "change_count": len(change_records),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Build/migrate editable PPTX inheriting target template masters and layouts.")
    parser.add_argument("--plan", required=True, help="Path to solved adaptation_plan.json.")
    parser.add_argument("--template-spec", required=True, help="Path to template_spec.json.")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for temporary media/potx conversion.")
    parser.add_argument("--out-pptx", default=None, help="Optional override path for output .pptx.")
    args = parser.parse_args()

    plan = read_json(args.plan)
    template_spec = read_json(args.template_spec)
    res = build_adapted_deck(
        plan,
        template_spec,
        Path(args.work_dir),
        Path(args.out_pptx) if args.out_pptx else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
