#!/usr/bin/env python3
"""Step 3: Deterministic Template Adaptation & Layout Planner.

Supports two complementary modes:
1. `--from-starting-deck`: Auto-drafts a complete, layout-mapped, contrast-safe `adaptation_plan.json`
   migrating EVERY slide (1..N) of a starting deck into the target template's layouts.
2. `--plan <plan.json>`: Validates, enriches, and solves geometry + explainable typography ladders
   for an agent-authored (or auto-drafted) adaptation plan, predicting exact text overflow using
   Pillow font metrics scaled by font-substitution `width_factor`.

Emits:
- `adaptation_plan.json` (ready for `adapt_and_build_deck.py`)
- `layout_preflight.json` (per-slide overflow predictions, typography ladder picks, contrast checks,
  and exact line/word budgets for any slide needing semantic compression or continuation split)
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    contains_cjk,
    contrast_ratio,
    estimate_text_height_in,
    get_preset_for_aspect,
    load_typography_presets,
    read_json,
    write_json,
)


def _infer_slide_role(sl: Dict[str, Any], idx: int, total: int) -> str:
    title_l = (sl.get("title") or "").lower()
    imgs = sl.get("images") or []
    tbls = sl.get("tables") or []
    charts = sl.get("charts") or []
    bullets = sl.get("bullets") or []

    if idx == 1:
        return "cover"
    if not bullets and not imgs and not tbls and not charts:
        return "section"
    if any(k in title_l for k in ("outline", "agenda", "目录", "提纲")):
        return "outline"
    if any(k in title_l for k in ("limitation", "future work", "局限", "不足", "展望")):
        return "limitations"
    if any(k in title_l for k in ("conclusion", "summary", "takeaway", "总结", "结论")):
        return "conclusion"
    if any(k in title_l for k in ("reference", "参考文献")):
        return "references"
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


def _build_default_theme_adaptation(target_spec: Dict[str, Any]) -> Dict[str, Any]:
    rf = target_spec["resolved_fonts"]
    rc = target_spec["resolved_colors"]
    subs = []
    for slot in ("latin_major", "latin_minor", "ea_major", "ea_minor"):
        info = rf[slot]
        if info["requested"].lower() != info["resolved"].lower():
            subs.append({
                "slot": slot,
                "requested": info["requested"],
                "resolved": info["resolved"],
                "status": info["status"],
                "width_factor": info["width_factor"],
            })
    return {
        "background_mode": rc["background_mode"],
        "aspect_ratio_label": target_spec["dimensions"]["aspect_ratio_label"],
        "fonts": {
            "latin_major": rf["latin_major"]["resolved"],
            "latin_minor": rf["latin_minor"]["resolved"],
            "ea_major": rf["ea_major"]["resolved"],
            "ea_minor": rf["ea_minor"]["resolved"],
            "latin_minor_file": rf["latin_minor"].get("font_file"),
            "latin_major_file": rf["latin_major"].get("font_file"),
            "width_factor": rf["max_width_factor"],
            "substitutions": subs,
        },
        "colors": {
            "background": rc["background"],
            "title": rc["title"],
            "body": rc["body"],
            "muted": rc["muted"],
            "accent": rc["accent"],
            "accent_secondary": rc["accent_secondary"],
            "surface": rc["surface"],
            "border": rc["border"],
            "table_header_bg": rc["table_header_bg"],
            "table_header_fg": rc["table_header_fg"],
            "table_row_alt_bg": rc["table_row_alt_bg"],
            "chart_palette": rc["chart_palette"],
        },
    }


def draft_plan_from_starting_deck(
    env_report: Dict[str, Any],
    template_spec_payload: Dict[str, Any],
    source_inventory: Dict[str, Any],
) -> Dict[str, Any]:
    target_spec = template_spec_payload["target_template"]
    start_deck = source_inventory.get("starting_deck")
    if not start_deck or not start_deck.get("slides"):
        raise ValueError("Cannot auto-draft migration plan: source_inventory.starting_deck is empty.")

    rec_map = target_spec["recommended_layout_map"]
    layouts_by_idx = {l["layout_index"]: l for l in target_spec["layouts"]}
    contract = env_report.get("contract", {})
    output_dir = Path(env_report.get("runtime", {}).get("output_dir", "/app/output"))
    out_pptx = str(output_dir / contract.get("expected_pptx_name", "adapted_presentation.pptx"))

    src_slides = start_deck["slides"]
    total = len(src_slides)
    deck_title = src_slides[0].get("title") or "Academic Presentation"
    has_cjk_deck = any(
        contains_cjk(s.get("title", "") + " " + " ".join(b.get("text", "") for b in s.get("bullets", [])))
        for s in src_slides
    )

    planned_slides: List[Dict[str, Any]] = []
    for idx, sl in enumerate(src_slides, start=1):
        role = _infer_slide_role(sl, idx, total)
        layout_idx = int(rec_map.get(role, rec_map.get("content", 0)))
        layout_name = layouts_by_idx.get(layout_idx, {}).get("name", f"Layout_{layout_idx}")

        bullets = list(sl.get("bullets", []))
        columns: List[Dict[str, Any]] = []
        if role == "two_column" and len(bullets) >= 4:
            mid = (len(bullets) + 1) // 2
            columns = [
                {"heading": None, "bullets": bullets[:mid]},
                {"heading": None, "bullets": bullets[mid:]},
            ]
            bullets = []

        figures = []
        for im in sl.get("images", []):
            cap = im.get("caption_hint") or im.get("figure_id", "Figure")
            figures.append({
                "figure_id": im.get("figure_id", f"Fig_S{idx}"),
                "source_path": im["source_path"],
                "caption": cap,
                "source_citation": f"{Path(start_deck['source_path']).name} (Slide {idx})",
                "crop_mode": "safe_trim",
                "bbox_norm": None,
                "is_schematic": False,
            })

        tables = []
        for tb in sl.get("tables", []):
            tables.append({
                "table_id": tb["table_id"],
                "headers": tb["headers"],
                "rows": tb["rows"],
                "caption": tb["table_id"],
                "source_citation": f"{Path(start_deck['source_path']).name} (Slide {idx})",
            })

        charts = []
        for ch in sl.get("charts", []):
            charts.append({
                "chart_id": ch["chart_id"],
                "chart_type": ch["chart_type"],
                "title": ch["title"],
                "categories": ch["categories"],
                "series": ch["series"],
                "value_axis_title": None,
                "caption": ch["title"],
                "source_citation": f"{Path(start_deck['source_path']).name} (Slide {idx})",
            })

        orig_notes = (sl.get("speaker_notes") or "").strip()
        if orig_notes:
            notes_obj = {
                "delivery_points": [orig_notes],
                "transition": f"Connect Slide {idx} findings to the next section." if idx < total else "Close talk and invite questions.",
                "evidence_anchor": f"Migrated from {Path(start_deck['source_path']).name} Slide {idx}.",
                "qa_backup": "Verify exact parameters and units against source paper/material.",
            }
        else:
            ref_list = ", ".join(sl.get("figure_refs", []) + sl.get("table_refs", [])) or f"Source Slide {idx}"
            notes_obj = {
                "delivery_points": [
                    f"Emphasize the core claim of '{sl.get('title', f'Slide {idx}')}' without reading bullets verbatim.",
                    f"Walk the audience through key evidence ({ref_list}) and explain how it supports the thesis.",
                ],
                "transition": f"Transition smoothly to Slide {idx + 1}." if idx < total else "Summarize key contributions and open for Q&A.",
                "evidence_anchor": f"{Path(start_deck['source_path']).name} Slide {idx}; refs: {ref_list}",
                "qa_backup": "Prepare to clarify experimental settings, sample sizes, and methodological assumptions from source materials.",
            }

        evidence_refs = [
            {
                "source_file": Path(start_deck["source_path"]).name,
                "locator": f"Slide {idx}",
                "figure_or_table_id": (sl.get("figure_refs") or sl.get("table_refs") or [None])[0],
                "quoted_metrics": sl.get("metrics", [])[:10],
                "claim_type": role,
            }
        ]

        planned_slides.append({
            "slide_number": idx,
            "source_slide_index": idx,
            "role": role,
            "target_layout_index": layout_idx,
            "target_layout_name": layout_name,
            "title": sl.get("title") or f"Slide {idx}",
            "subtitle": sl.get("subtitle") or None,
            "metadata_lines": [],
            "bullets": bullets,
            "columns": columns,
            "figures": figures,
            "tables": tables,
            "charts": charts,
            "typography_override": {},
            "speaker_notes": notes_obj,
            "evidence_refs": evidence_refs,
            "uncertainty_notes": (
                ["Original starting slide lacked speaker notes; generated structured delivery scaffolding referencing source slide."]
                if not orig_notes
                else []
            ),
        })

    return {
        "plan_version": "1.0.0",
        "case_id": contract.get("case_id", "unknown_case"),
        "mode": env_report.get("assets", {}).get("mode", "migrate_deck"),
        "target_template_path": target_spec["source_path"],
        "starting_deck_path": start_deck["source_path"],
        "output_pptx_path": out_pptx,
        "language": contract.get("language") or ("zh" if has_cjk_deck else "en"),
        "audience": contract.get("audience"),
        "duration_minutes": contract.get("duration_minutes"),
        "slide_count_target": contract.get("slide_count_target") or total,
        "theme_adaptation": _build_default_theme_adaptation(target_spec),
        "footer_policy": {
            "enabled": True,
            "footer_text": deck_title[:56],
            "show_slide_number": True,
            "skip_cover_slide_number": True,
            "date_text": None,
        },
        "slides": planned_slides,
    }


def _solve_typography_for_box(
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
        return {
            "chosen_pt": pt_ladder[0],
            "chosen_line_spacing": ls_ladder[0],
            "chosen_space_after_pt": sa_ladder[0],
            "fits": True,
            "estimated_lines": 0,
            "required_height_in": 0.0,
            "available_height_in": round(box_h, 3),
            "utilization": 0.0,
            "ladder_step_index": 0,
        }

    best_attempt = None
    step_idx = 0
    for pt in pt_ladder:
        for ls, sa in zip(ls_ladder, sa_ladder):
            est = estimate_text_height_in(
                paragraphs,
                box_width_in=box_w,
                default_font_pt=pt,
                line_spacing=ls,
                space_after_pt=sa,
                width_factor=width_factor,
                font_file_path=font_file,
            )
            req_h = est["required_height_in"]
            util = round(req_h / max(0.1, box_h), 3)
            attempt = {
                "chosen_pt": pt,
                "chosen_line_spacing": ls,
                "chosen_space_after_pt": sa,
                "fits": req_h <= box_h * 0.98,
                "estimated_lines": est["estimated_lines"],
                "required_height_in": req_h,
                "available_height_in": round(box_h, 3),
                "utilization": util,
                "ladder_step_index": step_idx,
            }
            best_attempt = attempt
            if attempt["fits"]:
                return attempt
            step_idx += 1

    if hard_floor_pt < pt_ladder[-1]:
        est = estimate_text_height_in(
            paragraphs,
            box_width_in=box_w,
            default_font_pt=hard_floor_pt,
            line_spacing=ls_ladder[-1],
            space_after_pt=sa_ladder[-1],
            width_factor=width_factor,
            font_file_path=font_file,
        )
        req_h = est["required_height_in"]
        return {
            "chosen_pt": hard_floor_pt,
            "chosen_line_spacing": ls_ladder[-1],
            "chosen_space_after_pt": sa_ladder[-1],
            "fits": req_h <= box_h * 0.98,
            "estimated_lines": est["estimated_lines"],
            "required_height_in": req_h,
            "available_height_in": round(box_h, 3),
            "utilization": round(req_h / max(0.1, box_h), 3),
            "ladder_step_index": step_idx,
            "hit_hard_floor": True,
        }

    return best_attempt  # type: ignore


def solve_and_preflight_plan(
    plan: Dict[str, Any],
    template_spec_payload: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    target_spec = template_spec_payload["target_template"]
    layouts_by_idx = {l["layout_index"]: l for l in target_spec["layouts"]}
    rec_map = target_spec["recommended_layout_map"]
    aspect_label = target_spec["dimensions"]["aspect_ratio_label"]
    preset = get_preset_for_aspect(aspect_label)
    wcag = load_typography_presets()["wcag_contrast"]

    enriched = copy.deepcopy(plan)
    if not enriched.get("theme_adaptation"):
        enriched["theme_adaptation"] = _build_default_theme_adaptation(target_spec)

    ta = enriched["theme_adaptation"]
    fonts = ta["fonts"]
    colors = ta["colors"]
    wf = float(fonts.get("width_factor", 1.0))
    body_font_file = fonts.get("latin_minor_file")
    title_font_file = fonts.get("latin_major_file")

    contrast_checks = {
        "title_on_bg": contrast_ratio(colors["title"], colors["background"]),
        "body_on_bg": contrast_ratio(colors["body"], colors["background"]),
        "muted_on_bg": contrast_ratio(colors["muted"], colors["background"]),
        "table_hdr_fg_on_bg": contrast_ratio(colors["table_header_fg"], colors["table_header_bg"]),
    }

    slide_reports: List[Dict[str, Any]] = []
    overflow_slides: List[int] = []

    for sl in enriched.get("slides", []):
        snum = int(sl["slide_number"])
        role = sl.get("role", "content")
        l_idx = sl.get("target_layout_index")
        if l_idx is None or l_idx not in layouts_by_idx:
            l_idx = int(rec_map.get(role, rec_map.get("content", 0)))
            sl["target_layout_index"] = l_idx
        layout = layouts_by_idx[l_idx]
        sl["target_layout_name"] = layout["name"]
        safe = layout["safe_box"]

        title_phs = [p for p in layout["placeholders"] if p["ph_type"] in ("TITLE", "CENTER_TITLE")]
        title_w = title_phs[0]["width"] if title_phs else safe["width"]
        title_h = title_phs[0]["height"] if title_phs else 0.95
        title_ladder = preset["cover_title_pt_ladder"] if role == "cover" else (
            preset["section_title_pt_ladder"] if role == "section" else preset["title_pt_ladder"]
        )
        title_solve = _solve_typography_for_box(
            [{"text": sl.get("title", ""), "bold": True, "is_bullet": False}],
            box_w=title_w,
            box_h=max(0.75, title_h),
            pt_ladder=title_ladder,
            ls_ladder=[1.12, 1.08],
            sa_ladder=[2.0, 0.0],
            width_factor=wf,
            font_file=title_font_file,
            hard_floor_pt=preset["title_hard_floor_pt"],
        )

        figs = sl.get("figures") or []
        tbls = sl.get("tables") or []
        charts = sl.get("charts") or []
        cols = sl.get("columns") or []
        bullets = sl.get("bullets") or []

        if role in ("text_and_figure",) or (bullets and figs):
            body_w = safe["width"] * 0.44
            body_h = safe["height"]
        elif role in ("two_column", "comparison") or len(cols) >= 2:
            body_w = (safe["width"] - 0.30) / 2.0
            body_h = safe["height"] - 0.35
        elif bullets and (tbls or charts):
            body_w = safe["width"]
            body_h = safe["height"] * 0.34
        else:
            body_w = safe["width"]
            body_h = safe["height"]

        sim_paras = bullets
        if cols:
            sim_paras = max((c.get("bullets", []) for c in cols), key=len, default=[])

        body_solve = _solve_typography_for_box(
            sim_paras,
            box_w=body_w,
            box_h=body_h,
            pt_ladder=preset["body_l1_pt_ladder"],
            ls_ladder=preset["line_spacing_ladder"],
            sa_ladder=preset["space_after_pt_ladder"],
            width_factor=wf,
            font_file=body_font_file,
            hard_floor_pt=preset["body_hard_floor_pt"],
        )

        override = sl.setdefault("typography_override", {})
        if not override.get("title_pt"):
            override["title_pt"] = title_solve["chosen_pt"]
        if not override.get("body_pt"):
            override["body_pt"] = body_solve["chosen_pt"]
        if not override.get("line_spacing"):
            override["line_spacing"] = body_solve["chosen_line_spacing"]
        if not override.get("space_after_pt"):
            override["space_after_pt"] = body_solve["chosen_space_after_pt"]

        needs_action = False
        action_hint = None
        if not body_solve["fits"]:
            needs_action = True
            overflow_slides.append(snum)
            excess_pct = int(round((body_solve["utilization"] - 1.0) * 100))
            action_hint = (
                f"Predicted body overflow (+{excess_pct}% height even at {body_solve['chosen_pt']}pt floor). "
                f"Recommended: (1) tighten bullet wording by ~{min(45, excess_pct + 10)}% preserving exact numbers/units, "
                "or (2) move secondary detail to speaker_notes, or (3) split into continuation slide (1/2, 2/2)."
            )
            sl["overflow_strategy_applied"] = "flagged_for_semantic_compression_or_split"
        elif body_solve["chosen_pt"] < preset["body_l1_pt_ladder"][0]:
            sl["overflow_strategy_applied"] = f"typography_ladder_step_{body_solve['chosen_pt']}pt"
        else:
            sl["overflow_strategy_applied"] = "nominal_ladder_fit"

        slide_reports.append({
            "slide_number": snum,
            "role": role,
            "layout_index": l_idx,
            "layout_name": layout["name"],
            "safe_box": safe,
            "title_check": title_solve,
            "body_check": body_solve,
            "needs_overflow_action": needs_action,
            "action_hint": action_hint,
        })

    preflight = {
        "case_id": enriched.get("case_id"),
        "slide_count": len(enriched.get("slides", [])),
        "aspect_ratio_label": aspect_label,
        "wcag_contrast_checks": contrast_checks,
        "wcag_pass": (
            contrast_checks["body_on_bg"] >= wcag["normal_text_min_ratio"]
            and contrast_checks["title_on_bg"] >= wcag["large_text_min_ratio"]
        ),
        "overflow_slide_numbers": overflow_slides,
        "slides": slide_reports,
    }
    return enriched, preflight


def main() -> int:
    parser = argparse.ArgumentParser(description="Plan and preflight academic PPT template adaptation.")
    parser.add_argument("--template-spec", required=True, help="Path to template_spec.json from Step 1.")
    parser.add_argument("--env-report", default=None, help="Path to case_env_report.json from Step 0.")
    parser.add_argument("--source-inventory", default=None, help="Path to source_inventory.json from Step 2.")
    parser.add_argument("--plan", default=None, help="Existing adaptation_plan.json to validate & solve typography for.")
    parser.add_argument("--from-starting-deck", action="store_true", help="Auto-draft plan from starting deck in source_inventory.json.")
    parser.add_argument("--out-plan", required=True, help="Output path for solved adaptation_plan.json.")
    parser.add_argument("--out-preflight", default=None, help="Output path for layout_preflight.json.")
    args = parser.parse_args()

    template_spec = read_json(args.template_spec)
    env_report = read_json(args.env_report) if args.env_report and Path(args.env_report).is_file() else {}
    source_inv = read_json(args.source_inventory) if args.source_inventory and Path(args.source_inventory).is_file() else {}

    if args.plan and Path(args.plan).is_file():
        base_plan = read_json(args.plan)
    elif args.from_starting_deck:
        base_plan = draft_plan_from_starting_deck(env_report, template_spec, source_inv)
    else:
        raise SystemExit("Error: pass either --plan <plan.json> or --from-starting-deck.")

    solved_plan, preflight = solve_and_preflight_plan(base_plan, template_spec)
    write_json(args.out_plan, solved_plan)
    preflight_path = Path(args.out_preflight) if args.out_preflight else (Path(args.out_plan).parent / "layout_preflight.json")
    write_json(preflight_path, preflight)

    print(
        json.dumps(
            {
                "adaptation_plan_path": str(args.out_plan),
                "layout_preflight_path": str(preflight_path),
                "slide_count": preflight["slide_count"],
                "wcag_pass": preflight["wcag_pass"],
                "wcag_contrast_checks": preflight["wcag_contrast_checks"],
                "overflow_slide_numbers": preflight["overflow_slide_numbers"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
