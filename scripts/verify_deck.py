#!/usr/bin/env python3
"""Step 3 (Unified): 15-Dimension Pure-Stdlib OOXML/Evidence Auditor + Headless LibreOffice Export & Visual QA.

100% pure Python stdlib core (zero python-pptx / lxml / PyMuPDF / Pillow required for OOXML + poppler + LibreOffice checks).
Automatically enhances PNG contact sheet & pixel checks with Pillow when available.
"""

from __future__ import annotations

import argparse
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

from scripts import (
    estimate_text_height_in,
    load_typography_presets,
    read_json,
    rect_area,
    rect_intersection_area,
    sha256_file,
    write_json,
)
from scripts.ooxml_engine import (
    extract_refs_and_metrics,
    normalize_ref_id,
    read_built_deck_ooxml,
)

PROMPT_LEAK_RE = re.compile(
    r"(click to add|单击此处添加|点击此处添加|insert text here|lorem ipsum|\bTODO\b|\bTBD\b|sample slide)",
    re.IGNORECASE,
)
GENERIC_TOPIC_TITLE_RE = re.compile(
    r"^(?:slide\s*\d+|introduction|background|motivation|method|methods|methodology|results|experiments|evaluation|discussion|conclusion|conclusions|summary|overview|引言|背景|方法|实验|结果|实验结果|讨论|结论|总结)\s*[:：.]?$",
    re.IGNORECASE,
)
BOILERPLATE_NOTE_RE = re.compile(
    r"(emphasize the core claim of|walk the audience through key evidence|transition smoothly to slide \d+|prepare to clarify experimental settings, sample sizes)",
    re.IGNORECASE,
)


def _norm_tokens(text: str) -> List[str]:
    return re.findall(r"[\u4e00-\u9fff]|[a-z0-9]{2,}", (text or "").lower())


def _jaccard(a: str, b: str) -> float:
    sa, sb = set(_norm_tokens(a)), set(_norm_tokens(b))
    if not sa or not sb:
        return 0.0
    return round(len(sa & sb) / float(len(sa | sb)), 3)


def audit_deck_ooxml(
    pptx_path: Path,
    analysis: Dict[str, Any],
    evidence_map: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Run independent 14-dimension OOXML, layout, contrast, consistency, and scientific evidence audit."""
    deck = read_built_deck_ooxml(pptx_path)
    if not deck.get("valid_ooxml"):
        return {
            "status": "fail",
            "composite_score": 0.0,
            "blocker_count": len(deck.get("integrity_errors") or [1]),
            "warning_count": 0,
            "ooxml_integrity": {"valid_ooxml": False, "errors": deck.get("integrity_errors", [])},
            "slide_count": 0,
            "metrics": {},
            "remediation_queue": [{"slide": 0, "severity": "blocker", "code": "ooxml_invalid", "detail": e} for e in deck.get("integrity_errors", [])],
        }

    ts = analysis.get("template_spec") or {}
    target_masters = {m["part"] for m in (ts.get("masters") or [])}
    wf = float(((ts.get("resolved_fonts") or {}).get("max_width_factor")) or 1.0)
    presets_all = load_typography_presets()
    wcag_cfg = presets_all["wcag_contrast"]
    fig_cfg = presets_all["figure_rules"]
    cons_cfg = presets_all["consistency_thresholds"]

    catalog = analysis.get("catalog") or {}
    known_figs = {normalize_ref_id(x).lower() for x in (catalog.get("known_figure_ids") or [])}
    known_tbls = {normalize_ref_id(x).lower() for x in (catalog.get("known_table_ids") or [])}
    known_metrics = {re.sub(r"\s+", "", x).lower() for x in (catalog.get("known_metrics") or [])}

    # Include figure/table IDs declared on slides in evidence_map
    if evidence_map:
        for es in evidence_map.get("slides") or []:
            for f in es.get("figures_on_slide") or []:
                if f.get("figure_id"):
                    known_figs.add(normalize_ref_id(str(f["figure_id"])).lower())
            for t in es.get("tables_on_slide") or []:
                if t.get("table_id"):
                    known_tbls.add(normalize_ref_id(str(t["table_id"])).lower())

    sw = deck["slide_width_in"]
    sh = deck["slide_height_in"]
    slides = deck["slides"]
    total = len(slides)

    remediation: List[Dict[str, Any]] = []
    inherited_all = 0
    inherited_1_3, total_1_3 = 0, 0
    inherited_4_n, total_4_n = 0, 0
    content_overlaps = 0
    chrome_collisions = 0
    out_of_bounds = 0
    tiny_fonts = 0
    overflow_frames = 0
    missing_ea_cjk = 0
    wcag_violations = 0
    distorted_images = 0
    max_distortion = 0.0
    low_dpi_images = 0
    prompt_leaks = 0
    dangling_refs = 0
    ungrounded_metrics = 0
    generic_titles = 0
    boilerplate_notes = 0
    copy_paste_notes = 0
    notes_present = 0
    flattened_slides = 0
    native_ph_titles = 0

    title_lefts: List[float] = []
    title_tops: List[float] = []
    title_sizes: List[float] = []
    footers_seen: List[str] = []
    slide_nums_seen: List[Tuple[int, str]] = []

    def _add_issue(slide_num: int, severity: str, code: str, detail: str) -> None:
        remediation.append({"slide": slide_num, "severity": severity, "code": code, "detail": detail})

    for sl in slides:
        sn = sl["slide_number"]
        mp = sl["master_part"]
        is_inh = (not target_masters) or (mp in target_masters)
        if is_inh:
            inherited_all += 1
        else:
            _add_issue(sn, "blocker", "master_lineage_broken", f"Slide {sn} master '{mp}' does not match target template masters {sorted(target_masters)}.")
        if sn <= 3:
            total_1_3 += 1
            if is_inh:
                inherited_1_3 += 1
        else:
            total_4_n += 1
            if is_inh:
                inherited_4_n += 1

        content_boxes: List[Tuple[str, Dict[str, float]]] = []
        slide_text_all: List[str] = []
        slide_title_txt = ""
        has_native_text = False
        full_canvas_pic = False

        for shp in sl["shapes"]:
            kind = shp["kind"]
            name = shp["name"]
            bb = shp["bbox"]
            pht = shp.get("ph_type", "")
            is_footer_or_num = pht in ("FOOTER", "SLIDE_NUMBER", "DATE") or name.startswith(("BatchFooter", "BatchSlideNumber"))
            is_caption = name.startswith(("Caption_", "TableCaption_", "ChartCaption_"))
            is_backing_card = name.startswith("DarkModeFigureCard_")

            if bb["width"] > 0.05 and bb["height"] > 0.05:
                if bb["left"] < -0.06 or bb["top"] < -0.06 or (bb["left"] + bb["width"]) > sw + 0.08 or (bb["top"] + bb["height"]) > sh + 0.08:
                    out_of_bounds += 1
                    _add_issue(sn, "blocker", "out_of_bounds", f"Shape '{name}' exceeds slide canvas ({bb}).")
                if not is_footer_or_num and not is_backing_card and kind != "decoration":
                    content_boxes.append((name, bb))
                    for ch in sl["chrome_shapes"]:
                        inter = rect_intersection_area(bb, ch["bbox"])
                        min_a = min(rect_area(bb), rect_area(ch["bbox"]))
                        if min_a > 0.01 and (inter / min_a) > 0.08:
                            chrome_collisions += 1
                            _add_issue(sn, "blocker", "master_chrome_collision", f"Shape '{name}' collides with master chrome '{ch['name']}'.")

            if kind == "picture":
                dist = float(shp.get("aspect_distortion") or 0.0)
                max_distortion = max(max_distortion, dist)
                if dist > float(fig_cfg["max_aspect_distortion_ratio"]):
                    distorted_images += 1
                    _add_issue(sn, "blocker", "image_aspect_distortion", f"Picture '{name}' distorted by {dist * 100:.1f}% (> 1.5%).")
                dpi = shp.get("effective_dpi")
                if dpi is not None and dpi < float(fig_cfg["min_effective_dpi"]):
                    low_dpi_images += 1
                    _add_issue(sn, "warning", "low_effective_dpi", f"Picture '{name}' effective DPI is {dpi} (< 120).")
                if bb["width"] * bb["height"] >= 0.88 * sw * sh:
                    full_canvas_pic = True
                continue

            txt = (shp.get("text") or "").strip()
            if txt:
                has_native_text = True
                if PROMPT_LEAK_RE.search(txt):
                    prompt_leaks += 1
                    _add_issue(sn, "blocker", "placeholder_prompt_leak", f"Stray prompt/placeholder text leaked in '{name}': '{txt[:60]}'.")
                if not is_footer_or_num:
                    slide_text_all.append(txt)

                if pht == "FOOTER" or name.startswith("BatchFooter"):
                    footers_seen.append(txt)
                if pht == "SLIDE_NUMBER" or name.startswith("BatchSlideNumber"):
                    slide_nums_seen.append((sn, txt))

                if pht in ("TITLE", "CENTER_TITLE") or name == "FallbackTitle" or (not slide_title_txt and not is_footer_or_num and bb["width"] > 1.0 and bb["top"] < sh * 0.22 and len(txt) < 140):
                    slide_title_txt = txt
                    if shp.get("is_placeholder"):
                        native_ph_titles += 1
                    if sn > 1 and bb["width"] > 0:
                        title_lefts.append(bb["left"])
                        title_tops.append(bb["top"])
                    if shp.get("runs") and shp["runs"][0].get("size_pt"):
                        if sn > 1:
                            title_sizes.append(float(shp["runs"][0]["size_pt"]))
                    if sn > 1 and GENERIC_TOPIC_TITLE_RE.match(txt):
                        generic_titles += 1
                        _add_issue(sn, "warning", "generic_topic_title", f"Slide {sn} title '{txt}' is a generic topic label; rewrite as an assertion-evidence claim.")

            # Run-level typography, CJK a:ea, and WCAG 2.1 contrast checks
            for run in shp.get("runs") or []:
                pt = run.get("size_pt")
                is_bold = bool(run.get("bold"))
                if pt is not None:
                    if kind == "text" and not is_footer_or_num and not is_caption and not name.startswith("KPICard_"):
                        if pt < 12.0:
                            tiny_fonts += 1
                            _add_issue(sn, "blocker", "tiny_font_lt_12pt", f"Body text in '{name}' shrunk to {pt}pt (< 12pt floor): '{run['text'][:40]}'.")
                if run.get("has_cjk") and not run.get("ea_font"):
                    missing_ea_cjk += 1
                    _add_issue(sn, "blocker", "missing_ea_cjk_font", f"CJK run in '{name}' lacks explicit <a:ea> font binding.")
                cr = run.get("contrast_ratio")
                if cr is not None:
                    is_large = (pt is not None and (pt >= float(wcag_cfg["large_text_pt_threshold"]) or (is_bold and pt >= float(wcag_cfg["bold_large_text_pt_threshold"]))))
                    min_cr = float(wcag_cfg["large_text_min_ratio"] if is_large else wcag_cfg["normal_text_min_ratio"])
                    if cr < min_cr:
                        wcag_violations += 1
                        _add_issue(sn, "blocker", "wcag_contrast_fail", f"Low contrast {cr}:1 (< {min_cr}:1) for fg=#{run.get('fg_hex')} on bg=#{run.get('bg_hex')} in '{name}'.")

            # Overflow check on multi-paragraph content boxes
            if kind == "text" and not is_footer_or_num and not is_caption and pht not in ("TITLE", "CENTER_TITLE") and shp.get("paragraphs") and bb["width"] > 0.5 and bb["height"] > 0.4:
                est = estimate_text_height_in(shp["paragraphs"], bb["width"], float(shp["paragraphs"][0].get("font_pt") or 16.0), 1.15, 5.0, wf)
                if est["required_height_in"] > bb["height"] * 1.08:
                    overflow_frames += 1
                    _add_issue(sn, "warning", "predicted_text_overflow", f"Text frame '{name}' needs ~{est['required_height_in']}in > box {bb['height']}in.")

        # Pairwise content overlap check
        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                n1, b1 = content_boxes[i]
                n2, b2 = content_boxes[j]
                inter = rect_intersection_area(b1, b2)
                min_a = min(rect_area(b1), rect_area(b2))
                if min_a > 0.02 and (inter / min_a) > float(cons_cfg["max_overlap_area_ratio"]):
                    content_overlaps += 1
                    _add_issue(sn, "blocker", "content_overlap", f"Shapes '{n1}' and '{n2}' overlap ({inter / min_a * 100:.1f}% of smaller box).")

        if full_canvas_pic and not has_native_text:
            flattened_slides += 1
            _add_issue(sn, "blocker", "flattened_raster_slide", f"Slide {sn} appears flattened to a full-slide image without editable text.")

        # Cross-reference & numeric grounding check
        joined_slide = "\n".join(slide_text_all)
        frefs, trefs, smetrics = extract_refs_and_metrics(joined_slide)
        if known_figs:
            for fr in frefs:
                if fr.lower() not in known_figs:
                    dangling_refs += 1
                    _add_issue(sn, "blocker", "dangling_figure_ref", f"Slide {sn} cites '{fr}', not found in source catalog or slide exhibits.")
        if known_tbls:
            for tr in trefs:
                if tr.lower() not in known_tbls:
                    dangling_refs += 1
                    _add_issue(sn, "blocker", "dangling_table_ref", f"Slide {sn} cites '{tr}', not found in source catalog or slide exhibits.")
        if known_metrics:
            for mt in smetrics:
                norm_m = re.sub(r"\s+", "", mt).lower()
                if norm_m not in known_metrics and not any(norm_m in km or km in norm_m for km in known_metrics):
                    ungrounded_metrics += 1

        # Speaker notes check
        ntxt = sl["notes_text"]
        if ntxt:
            notes_present += 1
            if BOILERPLATE_NOTE_RE.search(ntxt):
                boilerplate_notes += 1
                _add_issue(sn, "warning", "boilerplate_speaker_notes", f"Slide {sn} speaker notes contain generic filler phrasing; write concrete scientific talking points.")
            if _jaccard(joined_slide, ntxt) > float(cons_cfg["max_notes_slide_jaccard"]) and len(_norm_tokens(joined_slide)) >= 12:
                copy_paste_notes += 1
                _add_issue(sn, "warning", "notes_copy_paste", f"Slide {sn} speaker notes closely duplicate on-slide bullets.")
        else:
            _add_issue(sn, "warning", "missing_speaker_notes", f"Slide {sn} has no speaker notes.")

    # Batch consistency checks across Slides 2..N
    title_left_drift = round(max(title_lefts) - min(title_lefts), 3) if len(title_lefts) >= 2 else 0.0
    title_top_drift = round(max(title_tops) - min(title_tops), 3) if len(title_tops) >= 2 else 0.0
    title_size_drift = round(max(title_sizes) - min(title_sizes), 2) if len(title_sizes) >= 2 else 0.0
    if title_left_drift > float(cons_cfg["max_title_left_drift_in"]) or title_top_drift > float(cons_cfg["max_title_top_drift_in"]):
        _add_issue(0, "warning", "title_position_drift", f"Title coordinates drift across slides 2..N (left_drift={title_left_drift}in, top_drift={title_top_drift}in).")

    distinct_footers = sorted(set(footers_seen))
    if len(distinct_footers) > 1:
        _add_issue(0, "warning", "inconsistent_footer", f"Multiple distinct footer strings across deck: {distinct_footers[:4]}.")

    # Evidence map coverage
    em_cov = 1.0
    if evidence_map and total > 0:
        with_refs = sum(1 for s in (evidence_map.get("slides") or []) if s.get("evidence_refs"))
        em_cov = round(with_refs / float(total), 3)
        if em_cov < 1.0:
            _add_issue(0, "warning", "incomplete_evidence_map", f"Only {with_refs}/{total} slides have source evidence_refs in evidence_map.json.")

    # Compute transparent composite score (0-100)
    score = 100.0
    inh_rate = round(inherited_all / max(1, total), 3)
    inh_1_3 = round(inherited_1_3 / max(1, total_1_3), 3) if total_1_3 else 1.0
    inh_4_n = round(inherited_4_n / max(1, total_4_n), 3) if total_4_n else 1.0
    notes_cov = round(notes_present / max(1, total), 3)

    score -= (1.0 - inh_rate) * 28.0
    score -= min(18.0, content_overlaps * 6.0)
    score -= min(18.0, chrome_collisions * 6.0)
    score -= min(15.0, out_of_bounds * 5.0)
    score -= min(15.0, tiny_fonts * 5.0)
    score -= min(18.0, wcag_violations * 4.5)
    score -= min(15.0, distorted_images * 6.0)
    score -= min(12.0, prompt_leaks * 6.0)
    score -= min(12.0, dangling_refs * 6.0)
    score -= min(10.0, missing_ea_cjk * 3.0)
    score -= min(20.0, flattened_slides * 10.0)
    score -= min(8.0, overflow_frames * 2.5)
    score -= min(6.0, generic_titles * 2.0)
    score -= min(6.0, boilerplate_notes * 2.0)
    score -= min(4.0, copy_paste_notes * 2.0)
    score -= (1.0 - notes_cov) * 6.0
    score -= (1.0 - em_cov) * 6.0
    score = round(max(0.0, score), 1)

    blockers = [r for r in remediation if r["severity"] == "blocker"]
    warnings = [r for r in remediation if r["severity"] == "warning"]
    status = "fail" if (blockers or score < 80.0) else ("warn" if (warnings or score < 92.0) else "pass")

    return {
        "status": status,
        "composite_score": score,
        "blocker_count": len(blockers),
        "warning_count": len(warnings),
        "ooxml_integrity": {"valid_ooxml": True, "errors": []},
        "slide_count": total,
        "requested_fonts": deck["requested_fonts"],
        "metrics": {
            "target_master_inheritance_rate": inh_rate,
            "slides_1_to_3_inheritance_rate": inh_1_3,
            "slides_4_to_n_inheritance_rate": inh_4_n,
            "native_title_placeholder_rate": round(native_ph_titles / max(1, total), 3),
            "content_overlaps": content_overlaps,
            "master_chrome_collisions": chrome_collisions,
            "out_of_bounds_shapes": out_of_bounds,
            "tiny_font_violations_lt_12pt": tiny_fonts,
            "predicted_overflow_frames": overflow_frames,
            "missing_ea_cjk_runs": missing_ea_cjk,
            "wcag_contrast_violations": wcag_violations,
            "distorted_images": distorted_images,
            "max_image_aspect_distortion": round(max_distortion, 5),
            "low_dpi_images": low_dpi_images,
            "sample_placeholder_text_leaks": prompt_leaks,
            "dangling_figure_table_refs": dangling_refs,
            "ungrounded_metric_warnings": ungrounded_metrics,
            "generic_topic_titles": generic_titles,
            "boilerplate_notes_count": boilerplate_notes,
            "copy_paste_notes_count": copy_paste_notes,
            "speaker_notes_coverage": notes_cov,
            "evidence_map_coverage": em_cov,
            "flattened_raster_slides": flattened_slides,
            "title_left_drift_in": title_left_drift,
            "title_top_drift_in": title_top_drift,
            "title_size_drift_pt": title_size_drift,
            "distinct_footer_variants": len(distinct_footers),
        },
        "remediation_queue": remediation,
    }


# ---------------------------------------------------------------------------
# Headless LibreOffice Export + Poppler/PyMuPDF Render Parity QA (Pure Stdlib Core)
# ---------------------------------------------------------------------------

def export_pptx_to_pdf(pptx_path: Path, out_pdf: Path, timeout_sec: int = 120) -> Dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {"exported": False, "backend": "unavailable", "pdf_path": None, "error": "Neither 'soffice' nor 'libreoffice' found in PATH."}
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo_prof_") as prof_dir, tempfile.TemporaryDirectory(prefix="lo_out_") as tmp_out:
        prof_uri = Path(prof_dir).resolve().as_uri()
        cmd = [
            soffice, "--headless", "--nologo", "--nofirststartwizard",
            f"-env:UserInstallation={prof_uri}",
            "--convert-to", "pdf", "--outdir", tmp_out, str(pptx_path.resolve()),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return {"exported": False, "backend": soffice, "pdf_path": None, "error": f"LibreOffice timed out after {timeout_sec}s."}
        cand = Path(tmp_out) / f"{pptx_path.stem}.pdf"
        if proc.returncode != 0 or not cand.is_file() or cand.stat().st_size == 0:
            return {"exported": False, "backend": soffice, "pdf_path": None, "error": f"LibreOffice failed (rc={proc.returncode}): {(proc.stderr or proc.stdout)[:400]}"}
        shutil.copy2(cand, out_pdf)
        return {
            "exported": True, "backend": soffice, "pdf_path": str(out_pdf.resolve()),
            "pdf_size_bytes": out_pdf.stat().st_size, "pdf_sha256": sha256_file(out_pdf), "error": None,
        }


def render_pdf_to_pngs(pdf_path: Path, previews_dir: Path, dpi: int = 150) -> Tuple[List[Path], str]:
    previews_dir.mkdir(parents=True, exist_ok=True)
    for old in previews_dir.glob("slide_*.png"):
        try:
            old.unlink()
        except Exception:
            pass
    pngs: List[Path] = []

    # Tier 1: pdftoppm (guaranteed in Harbor pdf-render-tool!)
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = previews_dir / "slide_raw"
        proc = subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], capture_output=True, timeout=90)
        if proc.returncode == 0:
            for idx, rf in enumerate(sorted(previews_dir.glob("slide_raw-*.png")), start=1):
                dst = previews_dir / f"slide_{idx:02d}.png"
                rf.rename(dst)
                pngs.append(dst)
            if pngs:
                return pngs, "pdftoppm"

    # Tier 2: PyMuPDF fallback
    try:
        try:
            import pymupdf as fitz_mod  # type: ignore
        except Exception:
            import fitz as fitz_mod  # type: ignore
        doc = fitz_mod.open(str(pdf_path))
        for i in range(len(doc)):
            out_p = previews_dir / f"slide_{i + 1:02d}.png"
            doc[i].get_pixmap(dpi=dpi).save(str(out_p))
            pngs.append(out_p)
        doc.close()
        return pngs, "pymupdf"
    except Exception:
        return [], "unavailable"


def _build_contact_sheet_and_pixel_qa(png_paths: List[Path], out_sheet: Path) -> Tuple[Optional[str], List[int], List[int], str]:
    if not png_paths:
        return None, [], [], "no_pngs"
    try:
        from PIL import Image, ImageDraw, ImageStat  # type: ignore
    except Exception:
        return None, [], [], "pillow_unavailable"

    blank_alerts: List[int] = []
    edge_bleed_alerts: List[int] = []
    thumbs: List[Any] = []
    thumb_w = 540

    for idx, p in enumerate(png_paths, start=1):
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            w, h = rgb.size
            stat = ImageStat.Stat(rgb)
            if (sum(stat.stddev) / 3.0) < 3.5:
                blank_alerts.append(idx)

            # Check outer 1.2% left/right/bottom margins for clipped text/graphics
            px = rgb.load()
            corners = [px[2, 2], px[w - 3, 2], px[2, h - 3], px[w - 3, h - 3]]
            bg = corners[0]
            sx = max(4, int(round(w * 0.012)))
            sy = max(4, int(round(h * 0.012)))

            def _non_bg(x0: int, y0: int, x1: int, y1: int) -> float:
                tot, diff = 0, 0
                for yy in range(y0, y1, max(1, (y1 - y0) // 100)):
                    for xx in range(x0, x1, max(1, (x1 - x0) // 100)):
                        c = px[xx, yy]
                        tot += 1
                        if abs(c[0] - bg[0]) > 20 or abs(c[1] - bg[1]) > 20 or abs(c[2] - bg[2]) > 20:
                            diff += 1
                return diff / max(1, tot)

            # Check left, right, bottom borders (top border often has intentional full-width master accent bar!)
            if max(_non_bg(2, sy, sx, h - sy), _non_bg(w - sx, sy, w - 2, h - sy), _non_bg(sx, h - sy, w - sx, h - 2)) > 0.30:
                edge_bleed_alerts.append(idx)

            th = max(120, int(round(thumb_w * (h / max(1, w)))))
            thumbs.append(rgb.resize((thumb_w, th), Image.Resampling.LANCZOS))

    cols = min(3, len(thumbs))
    rows = int(math.ceil(len(thumbs) / float(cols)))
    cell_w, cell_h = thumb_w + 24, max(t.height for t in thumbs) + 38
    sheet = Image.new("RGB", (cols * cell_w + 24, rows * cell_h + 24), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)
    for i, t in enumerate(thumbs):
        r, c = divmod(i, cols)
        x, y = 24 + c * cell_w, 24 + r * cell_h
        draw.rectangle([x - 2, y - 2, x + t.width + 1, y + t.height + 1], outline=(148, 163, 184), width=2)
        sheet.paste(t, (x, y))
        draw.text((x + 4, y + t.height + 8), f"Slide {i + 1}", fill=(15, 23, 42))
    out_sheet.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_sheet, format="PNG")
    return str(out_sheet.resolve()), blank_alerts, edge_bleed_alerts, "pillow"


def verify_export_rendering(pptx_path: Path, out_pdf: Path, previews_dir: Path, dpi: int = 150) -> Dict[str, Any]:
    deck = read_built_deck_ooxml(pptx_path)
    pptx_slides = deck.get("slides") or []
    pptx_count = len(pptx_slides)
    pptx_ar = float(deck.get("aspect_ratio") or 1.7778)
    req_fonts = [f.lower() for f in (deck.get("requested_fonts") or [])]

    exp = export_pptx_to_pdf(pptx_path, out_pdf)
    if not exp["exported"]:
        return {
            "render_status": "unavailable",
            "export": exp,
            "slide_pdf_count_match": False,
            "aspect_ratio_match": False,
            "previews": [],
            "contact_sheet": None,
            "font_substitutions_detected": [],
            "blank_slide_alerts": [],
            "edge_bleed_alerts": [],
            "low_text_recall_alerts": [],
            "notes_alignment_ok": all(bool(s["notes_text"]) for s in pptx_slides) if pptx_slides else False,
        }

    pngs, png_backend = render_pdf_to_pngs(out_pdf, previews_dir, dpi=dpi)
    sheet_path, blank_alerts, edge_bleed_alerts, pixel_backend = _build_contact_sheet_and_pixel_qa(
        pngs, previews_dir / "deck_contact_sheet.png"
    )

    # Extract PDF page count, aspect ratio, per-page text, and actual embedded fonts (poppler OR PyMuPDF)
    pdf_pages = 0
    pdf_ar = None
    pdf_page_texts: List[str] = []
    pdf_fonts: set[str] = set()

    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        p = subprocess.run([pdfinfo, str(out_pdf)], capture_output=True, text=True, errors="replace", timeout=15)
        if p.returncode == 0:
            mp = re.search(r"Pages:\s*(\d+)", p.stdout)
            if mp:
                pdf_pages = int(mp.group(1))
            ms = re.search(r"Page size:\s*([\d.]+)\s*x\s*([\d.]+)\s*pts", p.stdout)
            if ms and float(ms.group(2)) > 0:
                pdf_ar = round(float(ms.group(1)) / float(ms.group(2)), 4)

    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        p = subprocess.run([pdftotext, str(out_pdf), "-"], capture_output=True, text=True, errors="replace", timeout=25)
        if p.returncode == 0:
            raw = p.stdout.split("\x0c")
            pdf_page_texts = raw[:-1] if (raw and not raw[-1].strip()) else raw
            if not pdf_pages:
                pdf_pages = len(pdf_page_texts)

    pdffonts = shutil.which("pdffonts")
    if pdffonts:
        p = subprocess.run([pdffonts, str(out_pdf)], capture_output=True, text=True, errors="replace", timeout=15)
        if p.returncode == 0:
            for ln in p.stdout.splitlines()[2:]:
                cols = ln.split()
                if cols:
                    fn = cols[0].split("+")[-1]
                    pdf_fonts.add(fn)

    # PyMuPDF fallback if poppler tools weren't present
    if pdf_pages == 0 or not pdf_page_texts:
        try:
            try:
                import pymupdf as fitz_mod  # type: ignore
            except Exception:
                import fitz as fitz_mod  # type: ignore
            doc = fitz_mod.open(str(out_pdf))
            pdf_pages = len(doc)
            if pdf_pages > 0:
                r = doc[0].rect
                pdf_ar = round(r.width / max(1.0, r.height), 4)
            pdf_page_texts = [doc[i].get_text("text") or "" for i in range(pdf_pages)]
            for i in range(pdf_pages):
                for f in doc[i].get_fonts(full=True):
                    if len(f) >= 4 and f[3]:
                        pdf_fonts.add(str(f[3]).split("+")[-1])
            doc.close()
        except Exception:
            pass

    if not pdf_pages and pngs:
        pdf_pages = len(pngs)

    count_match = (pptx_count == pdf_pages) and (len(pngs) == pptx_count if pngs else True)
    ar_match = (pdf_ar is None) or (abs(pdf_ar - pptx_ar) <= 0.05)

    # Per-slide text-layer recall
    low_recall: List[Dict[str, Any]] = []
    for i, sl in enumerate(pptx_slides):
        pptx_toks = set(_norm_tokens(" ".join(s.get("text", "") for s in sl["shapes"])))
        if not pptx_toks or i >= len(pdf_page_texts):
            continue
        pdf_toks = set(_norm_tokens(pdf_page_texts[i]))
        rec = round(len(pptx_toks & pdf_toks) / float(len(pptx_toks)), 3)
        if rec < 0.72 and len(pptx_toks) >= 6:
            low_recall.append({"slide": i + 1, "text_recall": rec})

    # Detect PDF fonts that weren't among requested PPTX fonts (silent LibreOffice substitution)
    pdf_fonts_sorted = sorted(pdf_fonts)
    subs_detected = [
        pf for pf in pdf_fonts_sorted
        if req_fonts and not any(rf.replace(" ", "") in pf.lower().replace("-", "").replace(" ", "") or pf.lower().split("-")[0] in rf for rf in req_fonts)
    ]

    r_status = "pass"
    if not count_match or not ar_match or blank_alerts:
        r_status = "fail"
    elif edge_bleed_alerts or low_recall or subs_detected:
        r_status = "warn"

    return {
        "render_status": r_status,
        "export": exp,
        "png_backend": png_backend,
        "pixel_qa_backend": pixel_backend,
        "pptx_slide_count": pptx_count,
        "pdf_page_count": pdf_pages,
        "png_count": len(pngs),
        "slide_pdf_count_match": count_match,
        "pptx_aspect_ratio": pptx_ar,
        "pdf_aspect_ratio": pdf_ar,
        "aspect_ratio_match": ar_match,
        "previews": [str(p.resolve()) for p in pngs],
        "contact_sheet": sheet_path,
        "pdf_fonts_embedded": pdf_fonts_sorted,
        "font_substitutions_detected": subs_detected,
        "blank_slide_alerts": blank_alerts,
        "edge_bleed_alerts": edge_bleed_alerts,
        "low_text_recall_alerts": low_recall,
        "notes_alignment_ok": all(bool(s["notes_text"]) for s in pptx_slides) if pptx_slides else False,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Step 3: Unified 15-dim pure-stdlib OOXML audit + LibreOffice PDF/PNG render QA.")
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--analysis", default="/app/work/case_analysis.json")
    parser.add_argument("--evidence-map", default="/app/output/evidence_map.json")
    parser.add_argument("--out-pdf", default=None)
    parser.add_argument("--previews-dir", default="/app/output/previews")
    parser.add_argument("--dpi", type=int, default=150)
    parser.add_argument("--skip-render", action="store_true")
    parser.add_argument("--out", default="/app/work/verification_report.json")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    analysis = read_json(args.analysis) if Path(args.analysis).is_file() else {}
    em = read_json(args.evidence_map) if Path(args.evidence_map).is_file() else None

    audit = audit_deck_ooxml(pptx_path, analysis, em)
    out_pdf = Path(args.out_pdf) if args.out_pdf else pptx_path.with_suffix(".pdf")
    render = {"render_status": "skipped", "export": {"exported": False}, "previews": [], "contact_sheet": None}
    if not args.skip_render:
        render = verify_export_rendering(pptx_path, out_pdf, Path(args.previews_dir), dpi=args.dpi)

    report = {
        "pptx_path": str(pptx_path.resolve()),
        "consistency_audit": audit,
        "render_verification": render,
    }
    write_json(args.out, report)

    print(json.dumps({
        "verification_report": str(Path(args.out).resolve()),
        "audit_status": audit["status"],
        "composite_score": audit["composite_score"],
        "blocker_count": audit["blocker_count"],
        "warning_count": audit["warning_count"],
        "render_status": render.get("render_status"),
        "pdf_path": (render.get("export") or {}).get("pdf_path"),
        "png_count": render.get("png_count", 0),
        "contact_sheet": render.get("contact_sheet"),
        "blank_slide_alerts": render.get("blank_slide_alerts", []),
        "edge_bleed_alerts": render.get("edge_bleed_alerts", []),
        "font_substitutions_detected": render.get("font_substitutions_detected", []),
        "top_remediation_items": audit.get("remediation_queue", [])[:15],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
