#!/usr/bin/env python3
"""Step 2 (Unified): Preflight Typography/Overflow + Pure-Stdlib True-Inheritance PPTX Build + Early Save.

100% pure Python stdlib core (zero python-pptx / lxml / Pillow requirement).
Capabilities:
1. Optional `--auto-draft-from-deck`: scaffolds a structured deck_plan.json from starting_deck
   WITHOUT injecting generic robot filler speaker notes (flags slides needing agent enrichment).
2. Auto-hydrates omitted theme colors/fonts, layout indices, and output paths from case_analysis.json.
3. Runs deterministic typography & geometry preflight (explainable font ladder, 12pt hard floor,
   width_factor substitution compensation, actionable split/compression diagnostics).
4. Builds true master/layout/placeholder-inheriting `.pptx` via `OOXMLDeckBuilder`.
5. Emits `/app/output/evidence_map.json`, `/app/output/evidence_map.md`, `/app/output/speaker_notes.md`,
   `/app/work/change_log.json`, `/app/work/preflight_report.json`.
6. Optionally persists an honest early-checkpoint `/app/output/result.json` (`--early-save`).
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    contains_cjk,
    estimate_text_height_in,
    get_preset_for_aspect,
    read_json,
    strip_inline_markup,
    write_json,
)
from scripts.ooxml_engine import OOXMLDeckBuilder


def _infer_slide_role(sl: Dict[str, Any], idx: int) -> str:
    tl = (sl.get("title") or "").lower()
    imgs = sl.get("images") or []
    tbls = sl.get("tables") or []
    charts = sl.get("charts") or []
    bullets = sl.get("bullets") or []
    if idx == 1:
        return "cover"
    if not bullets and not imgs and not tbls and not charts:
        return "section"
    if any(k in tl for k in ("outline", "agenda", "目录", "提纲")):
        return "outline"
    if any(k in tl for k in ("limitation", "future work", "局限", "不足", "展望")):
        return "limitations"
    if any(k in tl for k in ("conclusion", "summary", "takeaway", "总结", "结论")):
        return "conclusion"
    if any(k in tl for k in ("reference", "参考文献")):
        return "references"
    if imgs and (tbls or charts):
        return "figure_and_table"
    if len(imgs) >= 2:
        return "multi_figure"
    if len(imgs) == 1 and bullets:
        return "text_and_figure"
    if len(imgs) == 1:
        return "figure_focus"
    if charts:
        return "chart_data"
    if tbls:
        return "table_data"
    if len(bullets) >= 7:
        return "two_column"
    return "content"


def build_theme_adaptation(template_spec: Dict[str, Any], override: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    rf = template_spec["resolved_fonts"]
    rc = template_spec["resolved_colors"]
    subs = []
    for slot in ("latin_major", "latin_minor", "ea_major", "ea_minor"):
        info = rf[slot]
        if info["requested"].lower() != info["resolved"].lower():
            subs.append({
                "slot": slot, "requested": info["requested"], "resolved": info["resolved"],
                "status": info["status"], "width_factor": info["width_factor"],
            })
    ta = {
        "background_mode": rc["background_mode"],
        "aspect_ratio_label": template_spec["dimensions"]["aspect_ratio_label"],
        "fonts": {
            "latin_major": rf["latin_major"]["resolved"],
            "latin_minor": rf["latin_minor"]["resolved"],
            "ea_major": rf["ea_major"]["resolved"],
            "ea_minor": rf["ea_minor"]["resolved"],
            "latin_major_file": rf["latin_major"].get("font_file"),
            "latin_minor_file": rf["latin_minor"].get("font_file"),
            "width_factor": rf["max_width_factor"],
            "substitutions": subs,
        },
        "colors": {k: rc[k] for k in (
            "background", "title", "body", "muted", "accent", "accent_secondary",
            "surface", "border", "table_header_bg", "table_header_fg",
            "table_row_alt_bg", "table_highlight_bg", "chart_palette",
        ) if k in rc},
    }
    if isinstance(override, dict):
        if isinstance(override.get("fonts"), dict):
            ta["fonts"].update(override["fonts"])
        if isinstance(override.get("colors"), dict):
            ta["colors"].update(override["colors"])
    return ta


def evaluate_slide_count_alignment(slides: List[Dict[str, Any]], contract: Dict[str, Any]) -> Dict[str, Any]:
    actual = len(slides)
    mode = contract.get("slide_count_mode") or "unspecified"
    exact = contract.get("slide_count_exact")
    mn = contract.get("slide_count_min")
    mx = contract.get("slide_count_max")
    # Backward compatibility if older analysis JSON only had slide_count_target
    if mode == "unspecified" and contract.get("slide_count_target") is not None:
        mode = "exact"
        exact = int(contract["slide_count_target"])
        mn = exact
        mx = exact

    def _richness(sl: Dict[str, Any]) -> int:
        return (
            len(sl.get("bullets") or [])
            + sum(len(c.get("bullets") or []) for c in (sl.get("columns") or []))
            + 3 * len(sl.get("figures") or [])
            + 3 * len(sl.get("tables") or [])
            + 3 * len(sl.get("charts") or [])
            + 2 * len(sl.get("kpi_cards") or [])
        )

    non_cover = [sl for sl in slides if (sl.get("role") != "cover" and sl.get("slide_number", 0) != 1)]
    split_cands = [
        {"slide_number": sl.get("slide_number"), "title": sl.get("title", ""), "richness": _richness(sl)}
        for sl in sorted(non_cover, key=_richness, reverse=True)
    ]
    merge_cands = [
        {"slide_number": sl.get("slide_number"), "title": sl.get("title", ""), "richness": _richness(sl)}
        for sl in sorted(non_cover, key=_richness)
    ]

    ok = True
    delta = 0
    action = None
    if mode == "exact" and exact is not None:
        delta = int(exact) - actual
        ok = (actual == int(exact))
        if delta > 0:
            action = f"Need +{delta} slide(s) to reach exact={exact}. Restructure by splitting dense slides or incorporating unused source evidence; do NOT clone blank slides."
        elif delta < 0:
            action = f"Need {delta} slide(s) to reach exact={exact}. Merge sparse slides while preserving all required exhibits."
    elif mode == "max" and mx is not None:
        ok = (actual <= int(mx))
        delta = min(0, int(mx) - actual)
        if not ok:
            action = f"Exceeds max_slides={mx} by {actual - int(mx)}. Merge sparse slides while preserving evidence."
    elif mode == "min" and mn is not None:
        ok = (actual >= int(mn))
        delta = max(0, int(mn) - actual)
        if not ok:
            action = f"Below min_slides={mn} by {delta}. Split dense slides using source evidence; do NOT clone blank slides."
    elif mode == "range":
        if mn is not None and actual < int(mn):
            ok = False
            delta = int(mn) - actual
            action = f"Below min_slides={mn} (range {mn}..{mx}). Split dense slides using source evidence; do NOT clone blank slides."
        elif mx is not None and actual > int(mx):
            ok = False
            delta = int(mx) - actual
            action = f"Above max_slides={mx} (range {mn}..{mx}). Merge sparse slides while preserving evidence."

    return {
        "status": "ok" if ok else "mismatch",
        "mode": mode,
        "actual_slides": actual,
        "exact_required": exact,
        "min_allowed": mn,
        "max_allowed": mx,
        "delta": delta,
        "split_candidates": split_cands[:4] if delta > 0 else [],
        "merge_candidates": merge_cands[:4] if delta < 0 else [],
        "action_required": action,
    }


def compute_source_disposition(slides: List[Dict[str, Any]], analysis: Dict[str, Any]) -> Dict[str, Any]:
    """Track where every starting-deck slide and exhibit (image/table/chart) went in the planned deck."""
    sd = analysis.get("starting_deck")
    if not sd or not sd.get("slides"):
        return {"has_starting_deck": False, "slide_mapping": [], "unaccounted_source_slides": [], "object_disposition": [], "missing_must_preserve_objects": []}

    src_to_targets: Dict[int, List[int]] = {}
    planned_figs: Dict[str, List[int]] = {}
    planned_tbls: Dict[str, List[int]] = {}
    planned_charts: Dict[str, List[int]] = {}

    for pos, sl in enumerate(slides, start=1):
        sn = sl.get("slide_number") or pos
        idxs: List[int] = []
        if isinstance(sl.get("source_slide_index"), int):
            idxs.append(sl["source_slide_index"])
        for si in sl.get("source_slide_indices") or []:
            if isinstance(si, int) and si not in idxs:
                idxs.append(si)
        for ref in sl.get("evidence_refs") or []:
            loc = str(ref.get("locator") or "")
            for m in re.finditer(r"\bSlide\s+(\d+)\b", loc, re.IGNORECASE):
                si = int(m.group(1))
                if si not in idxs:
                    idxs.append(si)
        for si in idxs:
            src_to_targets.setdefault(si, [])
            if sn not in src_to_targets[si]:
                src_to_targets[si].append(sn)
        for f in sl.get("figures") or []:
            fid = str(f.get("figure_id") or "")
            if fid:
                planned_figs.setdefault(fid.lower(), []).append(sn)
        for t in sl.get("tables") or []:
            tid = str(t.get("table_id") or "")
            if tid:
                planned_tbls.setdefault(tid.lower(), []).append(sn)
        for c in sl.get("charts") or []:
            cid = str(c.get("chart_id") or "")
            if cid:
                planned_charts.setdefault(cid.lower(), []).append(sn)

    slide_mapping: List[Dict[str, Any]] = []
    unaccounted: List[int] = []
    obj_disp: List[Dict[str, Any]] = []
    missing_objs: List[Dict[str, Any]] = []

    for s_idx, ssl in enumerate(sd["slides"], start=1):
        tgts = sorted(set(src_to_targets.get(s_idx, [])))
        if len(tgts) == 1:
            disp = "kept"
        elif len(tgts) > 1:
            disp = "split_into"
        else:
            disp = "unaccounted"
            unaccounted.append(s_idx)
        slide_mapping.append({
            "source_slide": s_idx,
            "source_title": ssl.get("title", ""),
            "target_slides": tgts,
            "disposition": disp,
        })
        for im in ssl.get("images") or []:
            oid = str(im.get("figure_id") or "")
            t_list = planned_figs.get(oid.lower(), [])
            rec = {"kind": "image", "id": oid, "source_slide": s_idx, "target_slides": t_list, "status": "preserved" if t_list else "missing"}
            obj_disp.append(rec)
            if not t_list:
                missing_objs.append(rec)
        for tb in ssl.get("tables") or []:
            oid = str(tb.get("table_id") or "")
            t_list = planned_tbls.get(oid.lower(), [])
            rec = {"kind": "table", "id": oid, "source_slide": s_idx, "target_slides": t_list, "status": "preserved" if t_list else "missing"}
            obj_disp.append(rec)
            if not t_list:
                missing_objs.append(rec)
        for ch in ssl.get("charts") or []:
            oid = str(ch.get("chart_id") or "")
            t_list = planned_charts.get(oid.lower(), [])
            rec = {"kind": "chart", "id": oid, "source_slide": s_idx, "target_slides": t_list, "status": "preserved" if t_list else "missing"}
            obj_disp.append(rec)
            if not t_list:
                missing_objs.append(rec)

    return {
        "has_starting_deck": True,
        "source_slide_count": len(sd["slides"]),
        "slide_mapping": slide_mapping,
        "unaccounted_source_slides": unaccounted,
        "object_disposition": obj_disp,
        "missing_must_preserve_objects": missing_objs,
    }


def draft_plan_from_starting_deck(analysis: Dict[str, Any]) -> Dict[str, Any]:
    """Scaffold a faithful migration plan from starting_deck WITHOUT generic robot filler notes or blank slide cloning."""
    ts = analysis["template_spec"]
    sd = analysis.get("starting_deck")
    if not sd or not sd.get("slides"):
        raise ValueError("Cannot auto-draft plan: analysis.starting_deck is empty.")

    rec_map = ts["recommended_layout_map"]
    layouts_by_idx = {l["layout_index"]: l for l in ts["layouts"]}
    contract = analysis["contract"]
    out_dir = Path(analysis["runtime"]["output_dir"])
    out_pptx = str(out_dir / contract["expected_pptx_name"])

    src_slides = sd["slides"]
    deck_title = src_slides[0].get("title") or "Academic Presentation"
    has_cjk = any(contains_cjk(s.get("title", "") + " " + " ".join(b.get("text", "") for b in s.get("bullets", []))) for s in src_slides)

    planned: List[Dict[str, Any]] = []
    for idx, sl in enumerate(src_slides, start=1):
        role = _infer_slide_role(sl, idx)
        l_idx = int(rec_map.get(role, rec_map.get("content", 0)))
        bullets = list(sl.get("bullets", []))
        columns = []
        if role == "two_column" and len(bullets) >= 4:
            mid = (len(bullets) + 1) // 2
            columns = [{"heading": None, "bullets": bullets[:mid]}, {"heading": None, "bullets": bullets[mid:]}]
            bullets = []

        figures = [
            {
                "figure_id": im.get("figure_id", f"Fig_S{idx}"),
                "source_path": im["source_path"],
                "caption": im.get("caption_hint") or im.get("figure_id", "Figure"),
                "source_citation": f"{Path(sd['source_path']).name} (Slide {idx})",
                "crop_mode": "safe_trim",
                "is_schematic": False,
            }
            for im in sl.get("images", [])
        ]
        tables = [
            {
                "table_id": tb["table_id"], "headers": tb["headers"], "rows": tb["rows"],
                "caption": tb.get("caption_hint") or tb["table_id"], "source_citation": f"{Path(sd['source_path']).name} (Slide {idx})",
            }
            for tb in sl.get("tables", [])
        ]
        charts = [
            {
                "chart_id": ch["chart_id"], "chart_type": ch["chart_type"], "title": ch["title"],
                "categories": ch["categories"], "series": ch["series"],
                "caption": ch["title"], "source_citation": f"{Path(sd['source_path']).name} (Slide {idx})",
            }
            for ch in sl.get("charts", [])
        ]

        orig_notes = (sl.get("speaker_notes") or "").strip()
        notes_obj = (
            {
                "delivery_points": [orig_notes],
                "evidence_anchor": f"Preserved from {Path(sd['source_path']).name} Slide {idx}.",
            }
            if orig_notes
            else None
        )

        planned.append({
            "slide_number": idx,
            "source_slide_index": idx,
            "role": role,
            "target_layout_index": l_idx,
            "target_layout_name": layouts_by_idx.get(l_idx, {}).get("name", f"Layout_{l_idx}"),
            "title": sl.get("title") or f"Slide {idx}",
            "subtitle": sl.get("subtitle") or None,
            "metadata_lines": [],
            "bullets": bullets,
            "columns": columns,
            "kpi_cards": [],
            "figures": figures,
            "tables": tables,
            "charts": charts,
            "typography_override": {},
            "speaker_notes": notes_obj,
            "needs_agent_enrichment": (not orig_notes),
            "evidence_refs": [{
                "source_file": Path(sd["source_path"]).name,
                "locator": f"Slide {idx}",
                "figure_or_table_id": (sl.get("figure_refs") or sl.get("table_refs") or [None])[0],
                "quoted_metrics": sl.get("metrics", [])[:10],
                "claim_type": role,
            }],
            "uncertainty_notes": [],
        })

    alignment = evaluate_slide_count_alignment(planned, contract)
    disposition = compute_source_disposition(planned, analysis)

    return {
        "plan_version": "2.1.0",
        "case_id": contract["case_id"],
        "mode": analysis["assets"]["mode"],
        "target_template_path": ts["source_path"],
        "starting_deck_path": sd["source_path"],
        "output_pptx_path": out_pptx,
        "language": contract.get("language") or ("zh" if has_cjk else "en"),
        "audience": contract.get("audience"),
        "duration_seconds": contract.get("duration_seconds"),
        "duration_minutes": contract.get("duration_minutes"),
        "slide_count_mode": contract.get("slide_count_mode", "unspecified"),
        "slide_count_exact": contract.get("slide_count_exact"),
        "slide_count_max": contract.get("slide_count_max"),
        "slide_count_target": contract.get("slide_count_target") or len(src_slides),
        "slide_count_alignment": alignment,
        "source_disposition": disposition,
        "footer_policy": {
            "enabled": True, "footer_text": deck_title[:56],
            "show_slide_number": True, "skip_cover_slide_number": True, "date_text": None,
        },
        "slides": planned,
    }


def _solve_typography(
    paragraphs: List[Dict[str, Any]],
    box_w: float,
    box_h: float,
    pt_ladder: List[float],
    ls_ladder: List[float],
    sa_ladder: List[float],
    width_factor: float,
    font_file: Optional[str],
    hard_floor_pt: float,
) -> Dict[str, Any]:
    if not paragraphs:
        return {"chosen_pt": pt_ladder[0], "chosen_line_spacing": ls_ladder[0], "chosen_space_after_pt": sa_ladder[0], "fits": True, "estimated_lines": 0, "required_height_in": 0.0, "available_height_in": round(box_h, 3), "utilization": 0.0}
    best = None
    for pt in pt_ladder:
        for ls, sa in zip(ls_ladder, sa_ladder):
            est = estimate_text_height_in(paragraphs, box_w, pt, ls, sa, width_factor, font_file_path=font_file)
            fits = est["required_height_in"] <= box_h * 0.96
            cand = {
                "chosen_pt": pt, "chosen_line_spacing": ls, "chosen_space_after_pt": sa,
                "fits": fits, "estimated_lines": est["estimated_lines"],
                "required_height_in": est["required_height_in"], "available_height_in": round(box_h, 3),
                "utilization": round(est["required_height_in"] / max(0.05, box_h), 3),
            }
            best = cand
            if fits:
                return cand
    if best and best["chosen_pt"] > hard_floor_pt:
        est = estimate_text_height_in(paragraphs, box_w, hard_floor_pt, ls_ladder[-1], sa_ladder[-1], width_factor, font_file_path=font_file)
        best = {
            "chosen_pt": hard_floor_pt, "chosen_line_spacing": ls_ladder[-1], "chosen_space_after_pt": sa_ladder[-1],
            "fits": est["required_height_in"] <= box_h * 0.96, "estimated_lines": est["estimated_lines"],
            "required_height_in": est["required_height_in"], "available_height_in": round(box_h, 3),
            "utilization": round(est["required_height_in"] / max(0.05, box_h), 3),
        }
    return best or {"chosen_pt": hard_floor_pt, "chosen_line_spacing": ls_ladder[-1], "chosen_space_after_pt": sa_ladder[-1], "fits": False, "estimated_lines": 0, "required_height_in": 0.0, "available_height_in": round(box_h, 3), "utilization": 1.0}


def hydrate_and_preflight_plan(raw_plan: Dict[str, Any], analysis: Dict[str, Any]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    plan = copy.deepcopy(raw_plan)
    ts = analysis["template_spec"]
    contract = analysis["contract"]
    out_dir = Path(analysis["runtime"]["output_dir"])

    plan.setdefault("case_id", contract["case_id"])
    plan.setdefault("mode", analysis["assets"]["mode"])
    plan.setdefault("target_template_path", ts["source_path"])
    plan.setdefault("starting_deck_path", analysis["assets"].get("starting_deck"))
    expected_pptx_path = str(out_dir / contract["expected_pptx_name"])
    if not plan.get("output_pptx_path") or (
        Path(str(plan["output_pptx_path"])).name == "adapted_presentation.pptx"
        and contract["expected_pptx_name"] != "adapted_presentation.pptx"
    ):
        plan["output_pptx_path"] = expected_pptx_path
    if contract.get("audience") and not plan.get("audience"):
        plan["audience"] = contract["audience"]
    if contract.get("language") and not plan.get("language"):
        plan["language"] = contract["language"]
    if contract.get("duration_seconds") is not None and plan.get("duration_seconds") is None:
        plan["duration_seconds"] = contract["duration_seconds"]
    if contract.get("duration_minutes") is not None and plan.get("duration_minutes") is None:
        plan["duration_minutes"] = contract["duration_minutes"]
    plan["theme_adaptation"] = build_theme_adaptation(ts, plan.get("theme_override"))

    aspect = ts["dimensions"]["aspect_ratio_label"]
    preset = get_preset_for_aspect(aspect)
    rec_map = ts["recommended_layout_map"]
    layouts_by_idx = {l["layout_index"]: l for l in ts["layouts"]}
    default_l = ts["layouts"][0]

    fonts = plan["theme_adaptation"]["fonts"]
    wf = float(fonts.get("width_factor", 1.0))
    f_maj = fonts.get("latin_major_file")
    f_min = fonts.get("latin_minor_file")

    slide_reports: List[Dict[str, Any]] = []
    overflow_slides: List[int] = []
    missing_notes_slides: List[int] = []

    for i, sl in enumerate(plan.get("slides") or [], start=1):
        sl["slide_number"] = i
        role = sl.get("role", "content")
        l_idx = sl.get("target_layout_index")
        if l_idx is None or l_idx not in layouts_by_idx:
            l_idx = int(rec_map.get(role, rec_map.get("content", default_l["layout_index"])))
            sl["target_layout_index"] = l_idx
        lay = layouts_by_idx.get(l_idx, default_l)
        sl["target_layout_name"] = lay["name"]
        safe = dict(lay["safe_box"])

        # Normalize string bullets to objects
        norm_bullets = []
        for b in sl.get("bullets") or []:
            norm_bullets.append({"level": 0, "text": b} if isinstance(b, str) else b)
        sl["bullets"] = norm_bullets

        # Solve title ladder
        title_ph = next((p for p in lay["placeholders"] if p["type"] in ("TITLE", "CENTER_TITLE")), None)
        tw = title_ph["bbox"]["width"] if title_ph else safe["width"]
        th = title_ph["bbox"]["height"] if title_ph else 0.85
        t_ladder = preset["cover_title_pt_ladder"] if role == "cover" else (preset["section_title_pt_ladder"] if role == "section" else preset["title_pt_ladder"])
        title_sol = _solve_typography(
            [{"text": sl.get("title", ""), "is_bullet": False, "bold": True}],
            tw, max(0.75, th), t_ladder, [1.08], [0.0], wf, f_maj, float(preset["title_hard_floor_pt"]),
        )

        # Available body area accounting for KPI strip & figures/tables
        avail_h = safe["height"] - (1.36 if sl.get("kpi_cards") else 0.0)
        avail_w = safe["width"]
        if sl.get("figures") and norm_bullets:
            avail_w = safe["width"] * 0.44
        elif (sl.get("tables") or sl.get("charts")) and norm_bullets:
            avail_h = min(1.55, avail_h * 0.30)

        body_sol = None
        if sl.get("columns"):
            n_cols = min(3, len(sl["columns"]))
            cw = (safe["width"] - 0.26 * (n_cols - 1)) / float(n_cols)
            worst = None
            for col in sl["columns"][:n_cols]:
                c_paras = []
                if col.get("heading"):
                    c_paras.append({"text": col["heading"], "is_bullet": False, "bold": True, "font_pt": preset["col_header_pt_ladder"][0]})
                for cb in col.get("bullets") or []:
                    c_paras.append({"level": 0, "text": cb} if isinstance(cb, str) else cb)
                s_col = _solve_typography(c_paras, cw, max(1.2, avail_h), preset["body_l1_pt_ladder"], preset["line_spacing_ladder"], preset["space_after_pt_ladder"], wf, f_min, float(preset["body_hard_floor_pt"]))
                if worst is None or s_col["utilization"] > worst["utilization"]:
                    worst = s_col
            body_sol = worst
        elif norm_bullets and role not in ("cover", "section"):
            body_sol = _solve_typography(norm_bullets, avail_w, max(1.2, avail_h), preset["body_l1_pt_ladder"], preset["line_spacing_ladder"], preset["space_after_pt_ladder"], wf, f_min, float(preset["body_hard_floor_pt"]))

        typo_ov = sl.setdefault("typography_override", {})
        typo_ov.setdefault("title_pt", title_sol["chosen_pt"])
        if body_sol:
            typo_ov.setdefault("body_pt", body_sol["chosen_pt"])
            typo_ov.setdefault("line_spacing", body_sol["chosen_line_spacing"])
            typo_ov.setdefault("space_after_pt", body_sol["chosen_space_after_pt"])

        issues: List[str] = []
        if title_sol["estimated_lines"] > preset["title_max_lines"] and role != "cover":
            issues.append(f"Title wraps to {title_sol['estimated_lines']} lines (> {preset['title_max_lines']}); tighten wording.")
        if body_sol and not body_sol["fits"]:
            issues.append(f"Body overflows box ({body_sol['required_height_in']}in > {body_sol['available_height_in']}in at {body_sol['chosen_pt']}pt floor); compress wording, move details to speaker_notes, switch to two_column, or split slide.")
            overflow_slides.append(i)
        if not sl.get("speaker_notes"):
            missing_notes_slides.append(i)

        slide_reports.append({
            "slide_number": i, "role": role, "layout": lay["name"],
            "title_pt": typo_ov["title_pt"], "title_lines": title_sol["estimated_lines"],
            "body_pt": typo_ov.get("body_pt"), "body_fits": body_sol["fits"] if body_sol else True,
            "body_utilization": body_sol["utilization"] if body_sol else 0.0,
            "issues": issues,
        })

    slide_count_alignment = evaluate_slide_count_alignment(plan.get("slides") or [], contract)
    source_disposition = compute_source_disposition(plan.get("slides") or [], analysis)

    pacing_vals: List[int] = []
    for sl in plan.get("slides") or []:
        sn_obj = sl.get("speaker_notes")
        if isinstance(sn_obj, dict) and isinstance(sn_obj.get("pacing_seconds"), (int, float)):
            pacing_vals.append(int(round(float(sn_obj["pacing_seconds"]))))
    target_sec = contract.get("duration_seconds")
    duration_alignment = {
        "target_seconds": target_sec,
        "planned_pacing_seconds": sum(pacing_vals) if pacing_vals else None,
        "slides_with_pacing": len(pacing_vals),
        "status": (
            "ok"
            if (target_sec is None or not pacing_vals or abs(sum(pacing_vals) - target_sec) <= max(15, int(target_sec * 0.10)))
            else "mismatch"
        ),
    }

    preflight = {
        "slide_count": len(plan.get("slides") or []),
        "expected_pptx_name": contract.get("expected_pptx_name"),
        "actual_pptx_name": Path(str(plan.get("output_pptx_path") or "")).name,
        "filename_aligned": Path(str(plan.get("output_pptx_path") or "")).name == contract.get("expected_pptx_name"),
        "audience": plan.get("audience"),
        "slide_count_alignment": slide_count_alignment,
        "duration_alignment": duration_alignment,
        "source_disposition": source_disposition,
        "wcag_pass": ts["resolved_colors"]["contrast_checks"]["wcag_aa_normal_pass"],
        "font_width_factor": wf,
        "overflow_slides": overflow_slides,
        "missing_notes_slides": missing_notes_slides,
        "slides": slide_reports,
    }
    plan["slide_count_alignment"] = slide_count_alignment
    plan["source_disposition"] = source_disposition
    return plan, preflight


def _render_evidence_markdown(evidence_map: Dict[str, Any]) -> str:
    lines = [
        f"# Page-Level Evidence Map — `{evidence_map.get('case_id')}`",
        "",
        f"- **Deliverable PPTX**: `{evidence_map.get('output_pptx')}`",
        f"- **Slides**: {len(evidence_map.get('slides') or [])}",
        "",
        "| Slide | Role | Layout | Governing Claim / Title | Source Locators & Verified Metrics | Exhibits | Uncertainty |",
        "|---|---|---|---|---|---|---|",
    ]
    for sl in evidence_map.get("slides") or []:
        refs_str = "; ".join(
            f"`{r.get('source_file', '')}` ({r.get('locator', '')})"
            + (f" [{r['figure_or_table_id']}]" if r.get("figure_or_table_id") else "")
            + (f": {', '.join(r.get('quoted_metrics', [])[:4])}" if r.get("quoted_metrics") else "")
            for r in (sl.get("evidence_refs") or [])
        ) or "—"
        exhibits = []
        for f in sl.get("figures_on_slide") or []:
            exhibits.append(f"Fig:{f.get('figure_id')} (dist={f.get('aspect_distortion')})")
        for t in sl.get("tables_on_slide") or []:
            exhibits.append(f"Tbl:{t.get('table_id')} ({t.get('rows')}x{t.get('cols')})")
        for c in sl.get("charts_on_slide") or []:
            exhibits.append(f"Chart:{c.get('chart_id')}")
        ex_str = "; ".join(exhibits) or "—"
        unc_str = "; ".join(sl.get("uncertainty") or []) or "None"
        title_clean = str(sl.get("title", "")).replace("|", "/")
        lines.append(
            f"| {sl['slide_number']} | {sl['role']} | {sl['target_layout']} | {title_clean} | {refs_str.replace('|', '/')} | {ex_str.replace('|', '/')} | {unc_str.replace('|', '/')} |"
        )
    return "\n".join(lines) + "\n"


def build_from_plan(
    analysis: Dict[str, Any],
    raw_plan: Dict[str, Any],
    work_dir: Path,
    output_dir: Path,
    out_pptx_override: Optional[Path] = None,
    early_save: bool = False,
) -> Dict[str, Any]:
    solved_plan, preflight = hydrate_and_preflight_plan(raw_plan, analysis)
    write_json(work_dir / "solved_deck_plan.json", solved_plan)
    write_json(work_dir / "preflight_report.json", preflight)

    out_pptx = out_pptx_override or Path(solved_plan["output_pptx_path"])
    builder = OOXMLDeckBuilder(analysis["template_spec"], work_dir)
    build_res = builder.build(solved_plan, out_pptx)

    output_dir.mkdir(parents=True, exist_ok=True)
    em_path = output_dir / "evidence_map.json"
    em_md_path = output_dir / "evidence_map.md"
    notes_md_path = output_dir / "speaker_notes.md"
    cl_path = work_dir / "change_log.json"

    evidence_map = {
        "schema_version": "2.0.0",
        "case_id": solved_plan["case_id"],
        "output_pptx": build_res["output_pptx"],
        "source_files": [x for x in (solved_plan.get("target_template_path"), solved_plan.get("starting_deck_path")) if x],
        "slides": build_res["evidence_slides"],
    }
    write_json(em_path, evidence_map)
    em_md_path.write_text(_render_evidence_markdown(evidence_map), encoding="utf-8")
    notes_md_path.write_text(build_res["speaker_notes_md"], encoding="utf-8")

    change_log = {
        "schema_version": "2.0.0",
        "case_id": solved_plan["case_id"],
        "target_template": analysis["template_spec"]["source_path"],
        "starting_deck": solved_plan.get("starting_deck_path"),
        "output_pptx": build_res["output_pptx"],
        "output_pptx_sha256": build_res["output_pptx_sha256"],
        "slide_count": build_res["slide_count"],
        "placeholder_stats": build_res["placeholder_stats"],
        "changes": build_res["change_records"],
    }
    write_json(cl_path, change_log)

    early_result_path = None
    if early_save or not (output_dir / "result.json").is_file():
        from scripts.finalize_result import assemble_and_write_result
        early_res = assemble_and_write_result(
            analysis=analysis,
            output_dir=output_dir,
            pptx_path=out_pptx,
            evidence_map_path=em_path,
            evidence_map_md_path=em_md_path,
            speaker_notes_md_path=notes_md_path,
            change_log_path=cl_path,
            verification_path=None,
            early_save=True,
        )
        early_result_path = early_res["result_json_path"]

    return {
        "output_pptx": build_res["output_pptx"],
        "output_pptx_sha256": build_res["output_pptx_sha256"],
        "slide_count": build_res["slide_count"],
        "placeholder_adoption_rate": build_res["placeholder_stats"]["adoption_rate"],
        "evidence_map_json": str(em_path.resolve()),
        "evidence_map_md": str(em_md_path.resolve()),
        "speaker_notes_md": str(notes_md_path.resolve()),
        "change_log": str(cl_path.resolve()),
        "preflight": {
            "overflow_slides": preflight["overflow_slides"],
            "missing_notes_slides": preflight["missing_notes_slides"],
            "wcag_pass": preflight["wcag_pass"],
            "filename_aligned": preflight["filename_aligned"],
            "slide_count_alignment": preflight["slide_count_alignment"],
            "duration_alignment": preflight["duration_alignment"],
            "unaccounted_source_slides": preflight["source_disposition"].get("unaccounted_source_slides", []),
            "missing_must_preserve_objects": preflight["source_disposition"].get("missing_must_preserve_objects", []),
        },
        "early_checkpoint_result_json": early_result_path,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Step 2: Preflight + pure-stdlib true-inheritance PPTX builder.")
    parser.add_argument("--analysis", default="/app/work/case_analysis.json")
    parser.add_argument("--plan", default=None, help="Path to deck_plan.json.")
    parser.add_argument("--auto-draft-from-deck", action="store_true", help="Auto-draft initial plan from starting_deck and write to --out-plan.")
    parser.add_argument("--out-plan", default="/app/work/deck_plan.json")
    parser.add_argument("--work-dir", default="/app/work")
    parser.add_argument("--output-dir", default="/app/output")
    parser.add_argument("--out-pptx", default=None)
    parser.add_argument("--early-save", action="store_true", help="Persist honest early checkpoint result.json immediately.")
    args = parser.parse_args()

    analysis = read_json(args.analysis)
    work_dir = Path(args.work_dir)
    output_dir = Path(args.output_dir)

    if args.auto_draft_from_deck:
        draft = draft_plan_from_starting_deck(analysis)
        write_json(args.out_plan, draft)
        if not args.plan:
            print(json.dumps({
                "drafted_plan": str(Path(args.out_plan).resolve()),
                "slide_count": len(draft["slides"]),
                "expected_pptx_name": analysis["contract"].get("expected_pptx_name"),
                "duration_seconds": draft.get("duration_seconds"),
                "audience": draft.get("audience"),
                "slide_count_alignment": draft.get("slide_count_alignment"),
                "source_disposition_summary": {
                    "unaccounted_source_slides": (draft.get("source_disposition") or {}).get("unaccounted_source_slides", []),
                    "missing_must_preserve_objects": (draft.get("source_disposition") or {}).get("missing_must_preserve_objects", []),
                },
                "slides_needing_notes_enrichment": [s["slide_number"] for s in draft["slides"] if s.get("needs_agent_enrichment")],
                "next_action": "Align slide_count/duration/audience (split or merge by evidence—never clone blank slides), enrich assertion titles, evidence_refs, and concrete speaker_notes in deck_plan.json, then run build_deck.py --plan <deck_plan.json> --early-save.",
            }, ensure_ascii=False, indent=2))
            return 0
        raw_plan = draft
    else:
        plan_path = Path(args.plan or args.out_plan)
        raw_plan = read_json(plan_path)

    res = build_from_plan(
        analysis=analysis,
        raw_plan=raw_plan,
        work_dir=work_dir,
        output_dir=output_dir,
        out_pptx_override=Path(args.out_pptx) if args.out_pptx else None,
        early_save=args.early_save,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
