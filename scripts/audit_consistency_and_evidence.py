#!/usr/bin/env python3
"""Step 5: Independent 12-Dimension Deck-Wide Consistency, Template Fidelity & Evidence Auditor.

Audits ANY PPTX deck against the target template spec, source inventory, and evidence map:
 1. OOXML package & reload integrity (ZIP, relationships, zero-byte media)
 2. True Target Slide Master & Layout lineage (100% inheritance across slides 1..N + zero sample placeholders)
 3. Geometry, slide-bounds clearance, zero content-vs-content overlap, zero content-vs-master-chrome overlap
 4. Text overflow simulation & minimum readable font-size floor (flagging <12pt hard violations)
 5. Typography hierarchy & dual-script (`a:latin` + `a:ea`) font governance
 6. WCAG 2.1 contrast ratio across resolved shape/slide/layout/master backgrounds
 7. Figure adaptation quality (aspect-ratio distortion <= 1.5%, effective DPI >= 120)
 8. Figure/Table numbering & cross-reference bijection against source catalog
 9. Numeric/unit grounding check against source inventory (hallucination guard)
10. Deck-wide batch consistency (title coordinate/size drift, footer/slide-number consistency,
    and explicit Slides 1..3 vs Slides 4..N parity check!)
11. Speaker notes coverage & anti-copy-paste lexical Jaccard check
12. Editability check (real editable text frames / tables / charts, NOT flattened slide screenshots)

Emits `consistency_audit.json` with a 0..100 composite quality score and an actionable per-slide `remediation_queue`.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    NS,
    contains_cjk,
    contrast_ratio,
    emu_to_in,
    emu_to_pt,
    estimate_text_height_in,
    load_typography_presets,
    normalize_hex,
    read_json,
    rect_area,
    rect_intersection_area,
    write_json,
)
from scripts.extract_deck_and_sources import _extract_refs_and_metrics
from scripts.inspect_template_ooxml import _extract_color_from_elem, _resolve_bg_hex_from_xml, parse_theme_xml

from PIL import Image  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

SAMPLE_TEXT_RE = re.compile(r"click to add|lorem ipsum|单击此处添加|点击此处添加", re.IGNORECASE)


def _check_ooxml_zip_integrity(pptx_path: Path) -> Dict[str, Any]:
    issues: List[str] = []
    media_count = 0
    zero_byte_media = 0
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            bad = zf.testzip()
            if bad:
                issues.append(f"Corrupt ZIP member: {bad}")
            names = set(zf.namelist())
            for req in ("[Content_Types].xml", "ppt/presentation.xml"):
                if req not in names:
                    issues.append(f"Missing required OOXML part: {req}")
            for info in zf.infolist():
                if info.filename.startswith("ppt/media/"):
                    media_count += 1
                    if info.file_size == 0:
                        zero_byte_media += 1
                        issues.append(f"Zero-byte media file: {info.filename}")
            # Verify slide relationship targets exist
            for name in names:
                if name.endswith(".rels"):
                    try:
                        root = ET.fromstring(zf.read(name))
                    except Exception as exc:
                        issues.append(f"Invalid XML in {name}: {exc}")
                        continue
                    base_dir = Path(name).parent.parent  # e.g. ppt/slides/_rels -> ppt/slides
                    for rel in root.findall("rel:Relationship", NS):
                        if rel.attrib.get("TargetMode") == "External":
                            continue
                        target = rel.attrib.get("Target", "")
                        if not target:
                            continue
                        norm = (base_dir / target).as_posix()
                        # Resolve .. segments
                        parts: List[str] = []
                        for seg in norm.split("/"):
                            if seg == "..":
                                if parts:
                                    parts.pop()
                            elif seg and seg != ".":
                                parts.append(seg)
                        resolved = "/".join(parts)
                        if resolved not in names:
                            issues.append(f"Dangling relationship in {name} -> {resolved}")
    except Exception as exc:
        issues.append(f"Failed to open PPTX zip: {exc}")

    return {
        "valid_ooxml": len(issues) == 0,
        "media_count": media_count,
        "zero_byte_media": zero_byte_media,
        "issues": issues[:20],
    }


def _resolve_shape_fill_hex(shape: Any, clr_scheme: Dict[str, str]) -> Optional[str]:
    try:
        raw = ET.fromstring(shape._element.xml)
        spPr = raw.find("p:spPr", NS)
        if spPr is not None:
            sf = spPr.find("a:solidFill", NS)
            if sf is not None:
                return _extract_color_from_elem(sf, clr_scheme)
    except Exception:
        pass
    return None


def _resolve_run_color_hex(run: Any, clr_scheme: Dict[str, str], default_hex: str) -> str:
    try:
        raw = ET.fromstring(run._r.xml)
        rPr = raw.find("a:rPr", NS)
        if rPr is not None:
            sf = rPr.find("a:solidFill", NS)
            if sf is not None:
                c = _extract_color_from_elem(sf, clr_scheme)
                if c:
                    return c
    except Exception:
        pass
    return default_hex


def _run_has_ea_font(run: Any) -> bool:
    try:
        raw = ET.fromstring(run._r.xml)
        rPr = raw.find("a:rPr", NS)
        if rPr is not None:
            ea = rPr.find("a:ea", NS)
            if ea is not None and (ea.attrib.get("typeface") or "").strip():
                return True
    except Exception:
        pass
    return False


def _token_set(text: str) -> set[str]:
    toks = re.findall(r"[\u4e00-\u9fff]|[a-z0-9]{2,}", (text or "").lower())
    return set(toks)


def audit_deck(
    pptx_path: Path,
    template_spec_payload: Optional[Dict[str, Any]] = None,
    source_inventory: Optional[Dict[str, Any]] = None,
    evidence_map: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    thresholds = load_typography_presets()["consistency_thresholds"]
    wcag = load_typography_presets()["wcag_contrast"]
    fig_rules = load_typography_presets()["figure_rules"]

    ooxml_check = _check_ooxml_zip_integrity(pptx_path)
    prs = Presentation(str(pptx_path))
    theme_info = parse_theme_xml(pptx_path)
    clr_scheme = theme_info["clr_scheme"]

    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)

    target_spec = template_spec_payload.get("target_template") if template_spec_payload else None
    target_layout_names = {l["name"] for l in target_spec["layouts"]} if target_spec else set()
    target_master_chrome = (
        [ch for m in target_spec["masters"] for ch in m["chrome_shapes"]] if target_spec else []
    )
    width_factor = float(target_spec["resolved_fonts"]["max_width_factor"]) if target_spec else 1.0
    body_font_file = target_spec["resolved_fonts"]["latin_minor"].get("font_file") if target_spec else None

    known_figs = set((source_inventory or {}).get("catalog", {}).get("known_figure_ids", []))
    known_tbls = set((source_inventory or {}).get("catalog", {}).get("known_table_ids", []))
    known_metrics = set((source_inventory or {}).get("catalog", {}).get("known_metrics", []))
    # Normalize numeric substrings for lenient exact-number grounding
    known_num_tokens: set[str] = set()
    if source_inventory:
        inv_text = json.dumps(source_inventory, ensure_ascii=False)
        known_num_tokens = set(re.findall(r"\b\d+(?:\.\d+)?%?", inv_text))

    # Master background fallback
    master_bg = _resolve_bg_hex_from_xml(prs.slide_masters[0]._element, clr_scheme) if prs.slide_masters else None
    if not master_bg:
        master_bg = clr_scheme.get("lt1", "FFFFFF")

    total_slides = len(prs.slides)
    remediation_queue: List[Dict[str, Any]] = []
    per_slide_results: List[Dict[str, Any]] = []

    inherited_count = 0
    inherited_first3 = 0
    inherited_rest = 0
    title_lefts: List[float] = []
    title_tops: List[float] = []
    title_sizes: List[float] = []
    footer_slides = 0
    slide_num_slides = 0
    notes_present_count = 0
    notes_copypaste_count = 0
    flattened_screenshot_slides = 0

    total_overlaps = 0
    total_chrome_collisions = 0
    total_oob = 0
    total_tiny_fonts = 0
    total_overflow_frames = 0
    total_wcag_violations = 0
    total_missing_cjk_ea = 0
    total_distorted_images = 0
    total_low_dpi_images = 0
    max_image_distortion = 0.0
    total_dangling_refs = 0
    total_ungrounded_metrics = 0
    total_sample_leaks = 0
    used_font_families: set[str] = set()

    for s_idx, slide in enumerate(prs.slides, start=1):
        layout_name = slide.slide_layout.name
        is_target_layout = (layout_name in target_layout_names) if target_layout_names else True
        if is_target_layout:
            inherited_count += 1
            if s_idx <= 3:
                inherited_first3 += 1
            else:
                inherited_rest += 1
        else:
            remediation_queue.append({
                "slide": s_idx,
                "severity": "high",
                "category": "template_lineage",
                "message": f"Slide {s_idx} uses layout '{layout_name}' not found in target template masters.",
            })

        slide_bg = (
            _resolve_bg_hex_from_xml(slide._element, clr_scheme)
            or _resolve_bg_hex_from_xml(slide.slide_layout._element, clr_scheme)
            or master_bg
        )
        default_fg = clr_scheme.get("lt1", "FFFFFF") if contrast_ratio("FFFFFF", slide_bg) >= contrast_ratio("111827", slide_bg) else clr_scheme.get("dk1", "111827")

        content_boxes: List[Dict[str, Any]] = []
        slide_text_accum: List[str] = []
        slide_issues: List[str] = []
        has_footer = False
        has_snum = False
        has_editable_text = False
        full_slide_picture = False

        title_shp = slide.shapes.title
        if title_shp is not None and (title_shp.text or "").strip() and s_idx > 1:
            title_lefts.append(emu_to_in(title_shp.left))
            title_tops.append(emu_to_in(title_shp.top))
            for p in title_shp.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size:
                        title_sizes.append(emu_to_pt(r.font.size))
                        break
                if title_sizes:
                    break

        for shp in slide.shapes:
            left = emu_to_in(shp.left)
            top = emu_to_in(shp.top)
            width = emu_to_in(shp.width)
            height = emu_to_in(shp.height)
            box = {"left": left, "top": top, "width": width, "height": height, "name": shp.name}

            is_footer_elem = False
            if getattr(shp, "is_placeholder", False):
                try:
                    pht = shp.placeholder_format.type.name
                    if pht in ("FOOTER", "DATE"):
                        is_footer_elem = True
                        if (shp.text or "").strip():
                            has_footer = True
                    elif pht == "SLIDE_NUMBER":
                        is_footer_elem = True
                        if (shp.text or "").strip():
                            has_snum = True
                except Exception:
                    pass
            if shp.name == "BatchFooterText":
                is_footer_elem = True
                has_footer = True
            elif shp.name == "BatchSlideNumber":
                is_footer_elem = True
                has_snum = True

            # Bounds check
            if left < -0.05 or top < -0.05 or (left + width) > slide_w + 0.08 or (top + height) > slide_h + 0.08:
                total_oob += 1
                msg = f"Out-of-bounds shape '{shp.name}' ({left:.2f},{top:.2f},{width:.2f}x{height:.2f} in)."
                slide_issues.append(msg)
                remediation_queue.append({"slide": s_idx, "severity": "high", "category": "geometry_oob", "message": msg})

            # Picture checks
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if (width * height) / max(0.01, slide_w * slide_h) > 0.85:
                    full_slide_picture = True
                try:
                    with Image.open(io.BytesIO(shp.image.blob)) as im:
                        px_w, px_h = im.size
                    nat_r = px_w / max(1.0, float(px_h))
                    pl_r = width / max(0.01, height)
                    dist = abs(pl_r / nat_r - 1.0)
                    max_image_distortion = max(max_image_distortion, dist)
                    if dist > float(fig_rules["max_aspect_distortion_ratio"]):
                        total_distorted_images += 1
                        msg = f"Stretched/distorted image '{shp.name}': distortion={dist:.3f} (> {fig_rules['max_aspect_distortion_ratio']})."
                        slide_issues.append(msg)
                        remediation_queue.append({"slide": s_idx, "severity": "high", "category": "figure_distortion", "message": msg})
                    eff_dpi = min(px_w / max(0.05, width), px_h / max(0.05, height))
                    if eff_dpi < float(fig_rules["min_effective_dpi"]):
                        total_low_dpi_images += 1
                        slide_issues.append(f"Low effective DPI ({eff_dpi:.0f} DPI) on image '{shp.name}'.")
                except Exception:
                    pass
                content_boxes.append(box)
                continue

            if getattr(shp, "has_table", False) or getattr(shp, "has_chart", False):
                has_editable_text = True
                content_boxes.append(box)
                if getattr(shp, "has_table", False):
                    for row in shp.table.rows:
                        for cell in row.cells:
                            slide_text_accum.append((cell.text or "").strip())
                continue

            if getattr(shp, "has_text_frame", False):
                raw_txt = (shp.text_frame.text or "").strip()
                if not raw_txt:
                    continue
                if SAMPLE_TEXT_RE.search(raw_txt):
                    total_sample_leaks += 1
                    msg = f"Leftover template placeholder text detected in '{shp.name}': '{raw_txt[:40]}'."
                    slide_issues.append(msg)
                    remediation_queue.append({"slide": s_idx, "severity": "high", "category": "sample_text_leak", "message": msg})

                if not is_footer_elem:
                    has_editable_text = True
                    content_boxes.append(box)
                slide_text_accum.append(raw_txt)

                eff_bg = _resolve_shape_fill_hex(shp, clr_scheme) or slide_bg
                paras_for_overflow: List[Dict[str, Any]] = []
                min_run_pt: Optional[float] = None

                for p in shp.text_frame.paragraphs:
                    ptxt = (p.text or "").strip()
                    if not ptxt:
                        continue
                    para_pt = None
                    for r in p.runs:
                        rtxt = (r.text or "").strip()
                        if not rtxt:
                            continue
                        if r.font.name:
                            used_font_families.add(r.font.name)
                        rpt = emu_to_pt(r.font.size) if r.font.size else 16.0
                        para_pt = para_pt or rpt
                        min_run_pt = rpt if min_run_pt is None else min(min_run_pt, rpt)

                        # Hard readability floor check on non-footer/non-caption text
                        is_caption_box = "caption" in shp.name.lower() or is_footer_elem
                        if not is_caption_box and rpt < 12.0:
                            total_tiny_fonts += 1
                            msg = f"Unreadable font size {rpt}pt (< 12pt floor) in '{shp.name}'."
                            slide_issues.append(msg)
                            remediation_queue.append({"slide": s_idx, "severity": "high", "category": "tiny_font", "message": msg})

                        # Dual-script CJK a:ea check
                        if contains_cjk(rtxt) and not _run_has_ea_font(r):
                            total_missing_cjk_ea += 1

                        # WCAG 2.1 contrast check
                        fg_hex = _resolve_run_color_hex(r, clr_scheme, default_fg)
                        cr = contrast_ratio(fg_hex, eff_bg)
                        is_large = rpt >= float(wcag["large_text_pt_threshold"]) or (bool(r.font.bold) and rpt >= float(wcag["bold_large_text_pt_threshold"]))
                        req_cr = float(wcag["large_text_min_ratio"] if is_large else wcag["normal_text_min_ratio"])
                        if cr < req_cr:
                            total_wcag_violations += 1
                            msg = f"WCAG contrast fail in '{shp.name}': fg=#{fg_hex} on bg=#{eff_bg} -> {cr}:1 (< {req_cr}:1)."
                            slide_issues.append(msg)
                            remediation_queue.append({"slide": s_idx, "severity": "high", "category": "wcag_contrast", "message": msg})

                    paras_for_overflow.append({
                        "text": ptxt,
                        "level": int(p.level or 0),
                        "font_pt": para_pt or 16.0,
                        "is_bullet": not is_footer_elem and shp != title_shp,
                    })

                # Overflow estimation on non-footer boxes with meaningful height
                if not is_footer_elem and paras_for_overflow and width >= 1.0 and height >= 0.4:
                    est = estimate_text_height_in(
                        paras_for_overflow,
                        box_width_in=width,
                        default_font_pt=min_run_pt or 16.0,
                        line_spacing=1.15,
                        space_after_pt=5.0,
                        width_factor=width_factor,
                        font_file_path=body_font_file,
                    )
                    if est["required_height_in"] > height * 1.08:
                        total_overflow_frames += 1
                        msg = (
                            f"Predicted text overflow in '{shp.name}': required {est['required_height_in']:.2f} in > "
                            f"box height {height:.2f} in."
                        )
                        slide_issues.append(msg)
                        remediation_queue.append({"slide": s_idx, "severity": "medium", "category": "text_overflow", "message": msg})

        if full_slide_picture and not has_editable_text:
            flattened_screenshot_slides += 1
            remediation_queue.append({"slide": s_idx, "severity": "high", "category": "non_editable_slide", "message": f"Slide {s_idx} appears to be a flattened image rather than editable shapes."})

        if has_footer:
            footer_slides += 1
        if has_snum:
            slide_num_slides += 1

        # Pairwise overlap check across content shapes
        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                a, b = content_boxes[i], content_boxes[j]
                inter = rect_intersection_area(a, b)
                min_a = min(rect_area(a), rect_area(b))
                if min_a > 0 and (inter / min_a) > float(thresholds["max_overlap_area_ratio"]):
                    total_overlaps += 1
                    msg = f"Content overlap between '{a['name']}' and '{b['name']}' (ratio={inter/min_a:.2f})."
                    slide_issues.append(msg)
                    remediation_queue.append({"slide": s_idx, "severity": "high", "category": "shape_overlap", "message": msg})

        # Collision against target master non-placeholder chrome (logos, header/footer bars)
        for cb in content_boxes:
            for ch in target_master_chrome:
                inter = rect_intersection_area(cb, ch)
                ch_area = rect_area(ch)
                if ch_area > 0 and (inter / ch_area) > 0.08:
                    total_chrome_collisions += 1
                    msg = f"Content '{cb['name']}' collides with master chrome '{ch['name']}' ({ch['zone']})."
                    slide_issues.append(msg)
                    remediation_queue.append({"slide": s_idx, "severity": "high", "category": "master_chrome_collision", "message": msg})

        # Speaker notes audit
        notes_txt = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_txt = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:
            notes_txt = ""
        notes_jaccard = 0.0
        if notes_txt:
            notes_present_count += 1
            st = _token_set(" ".join(slide_text_accum))
            nt = _token_set(notes_txt)
            if st and nt:
                notes_jaccard = round(len(st & nt) / max(1, len(st | nt)), 3)
                if notes_jaccard > float(thresholds["max_notes_slide_jaccard"]):
                    notes_copypaste_count += 1
                    slide_issues.append(f"Speaker notes closely duplicate slide text (Jaccard={notes_jaccard}).")

        # Figure/Table cross-reference & numeric grounding audit
        full_slide_str = "\n".join(slide_text_accum + ([notes_txt] if notes_txt else []))
        f_refs, t_refs, s_metrics = _extract_refs_and_metrics(full_slide_str)
        if known_figs:
            for fr in f_refs:
                if fr not in known_figs and not any(fr.lower() in kf.lower() or kf.lower() in fr.lower() for kf in known_figs):
                    total_dangling_refs += 1
                    msg = f"Unverified figure citation '{fr}' not present in source catalog."
                    slide_issues.append(msg)
                    remediation_queue.append({"slide": s_idx, "severity": "high", "category": "dangling_figure_ref", "message": msg})
        if known_tbls:
            for tr in t_refs:
                if tr not in known_tbls and not any(tr.lower() in kt.lower() or kt.lower() in tr.lower() for kt in known_tbls):
                    total_dangling_refs += 1
                    msg = f"Unverified table citation '{tr}' not present in source catalog."
                    slide_issues.append(msg)
                    remediation_queue.append({"slide": s_idx, "severity": "high", "category": "dangling_table_ref", "message": msg})

        if known_num_tokens:
            for mt in s_metrics:
                nums = re.findall(r"\b\d+(?:\.\d+)?%?", mt)
                if nums and not any(n in known_num_tokens for n in nums):
                    total_ungrounded_metrics += 1
                    slide_issues.append(f"Metric '{mt}' not directly matched in extracted source numbers (verify manually).")

        per_slide_results.append({
            "slide_number": s_idx,
            "layout_name": layout_name,
            "target_master_inherited": is_target_layout,
            "slide_background_hex": slide_bg,
            "has_footer": has_footer,
            "has_slide_number": has_snum,
            "has_notes": bool(notes_txt),
            "notes_slide_jaccard": notes_jaccard,
            "figure_refs": f_refs,
            "table_refs": t_refs,
            "issue_count": len(slide_issues),
            "issues": slide_issues,
        })

    # Deck-wide drift metrics
    title_left_drift = round(max(title_lefts) - min(title_lefts), 3) if len(title_lefts) >= 2 else 0.0
    title_top_drift = round(max(title_tops) - min(title_tops), 3) if len(title_tops) >= 2 else 0.0
    title_size_drift = round(max(title_sizes) - min(title_sizes), 2) if len(title_sizes) >= 2 else 0.0

    inheritance_rate = round(inherited_count / max(1, total_slides), 3)
    first3_denom = min(3, total_slides)
    rest_denom = max(0, total_slides - 3)
    slides_1_to_3_rate = round(inherited_first3 / max(1, first3_denom), 3)
    slides_4_to_n_rate = round(inherited_rest / rest_denom, 3) if rest_denom > 0 else 1.0
    notes_coverage = round(notes_present_count / max(1, total_slides), 3)

    # Compute transparent composite audit score (0..100)
    score = 100.0
    if not ooxml_check["valid_ooxml"]:
        score -= 20.0
    score -= (1.0 - inheritance_rate) * 25.0
    score -= min(18.0, total_overlaps * 4.0 + total_chrome_collisions * 4.0 + total_oob * 3.0)
    score -= min(15.0, total_wcag_violations * 3.0)
    score -= min(12.0, total_tiny_fonts * 3.0 + total_overflow_frames * 2.5)
    score -= min(12.0, total_distorted_images * 5.0 + total_low_dpi_images * 1.5)
    score -= min(10.0, total_dangling_refs * 4.0 + total_sample_leaks * 4.0)
    score -= min(6.0, total_missing_cjk_ea * 1.0)
    score -= min(6.0, flattened_screenshot_slides * 6.0)
    if title_left_drift > float(thresholds["max_title_left_drift_in"]) or title_top_drift > float(thresholds["max_title_top_drift_in"]):
        score -= 4.0
    if notes_coverage < 0.8:
        score -= (0.8 - notes_coverage) * 8.0
    if total_slides > 1 and slide_num_slides < total_slides - 1:
        score -= 3.0
    score = round(max(0.0, min(100.0, score)), 1)

    high_sev = sum(1 for r in remediation_queue if r["severity"] == "high")
    status = "pass" if (high_sev == 0 and score >= 88.0) else ("warn" if score >= 70.0 else "fail")

    return {
        "pptx_path": str(pptx_path.resolve()),
        "status": status,
        "composite_score": score,
        "slide_count": total_slides,
        "ooxml_integrity": ooxml_check,
        "metrics": {
            "target_master_inheritance_rate": inheritance_rate,
            "slides_1_to_3_inheritance_rate": slides_1_to_3_rate,
            "slides_4_to_n_inheritance_rate": slides_4_to_n_rate,
            "content_overlaps": total_overlaps,
            "master_chrome_collisions": total_chrome_collisions,
            "out_of_bounds_shapes": total_oob,
            "predicted_overflow_frames": total_overflow_frames,
            "tiny_font_violations_lt_12pt": total_tiny_fonts,
            "wcag_contrast_violations": total_wcag_violations,
            "missing_cjk_ea_font_runs": total_missing_cjk_ea,
            "distorted_images": total_distorted_images,
            "max_image_aspect_distortion": round(max_image_distortion, 4),
            "low_dpi_images": total_low_dpi_images,
            "dangling_figure_table_refs": total_dangling_refs,
            "ungrounded_metric_warnings": total_ungrounded_metrics,
            "sample_placeholder_text_leaks": total_sample_leaks,
            "flattened_screenshot_slides": flattened_screenshot_slides,
            "title_left_drift_in": title_left_drift,
            "title_top_drift_in": title_top_drift,
            "title_size_drift_pt": title_size_drift,
            "footer_slide_count": footer_slides,
            "slide_number_count": slide_num_slides,
            "speaker_notes_coverage": notes_coverage,
            "notes_copypaste_warnings": notes_copypaste_count,
            "distinct_font_families": sorted(used_font_families),
        },
        "remediation_queue": remediation_queue,
        "slides": per_slide_results,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="12-dimension consistency, template lineage, geometry, contrast, and evidence auditor.")
    parser.add_argument("--pptx", required=True, help="Path to adapted .pptx file to audit.")
    parser.add_argument("--template-spec", default=None, help="Path to template_spec.json.")
    parser.add_argument("--source-inventory", default=None, help="Path to source_inventory.json.")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json.")
    parser.add_argument("--out", required=True, help="Output path for consistency_audit.json.")
    args = parser.parse_args()

    tspec = read_json(args.template_spec) if args.template_spec and Path(args.template_spec).is_file() else None
    sinv = read_json(args.source_inventory) if args.source_inventory and Path(args.source_inventory).is_file() else None
    emap = read_json(args.evidence_map) if args.evidence_map and Path(args.evidence_map).is_file() else None

    report = audit_deck(Path(args.pptx), tspec, sinv, emap)
    write_json(args.out, report)

    print(
        json.dumps(
            {
                "audit_path": str(args.out),
                "status": report["status"],
                "composite_score": report["composite_score"],
                "metrics": report["metrics"],
                "remediation_count": len(report["remediation_queue"]),
                "top_remediations": report["remediation_queue"][:8],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
