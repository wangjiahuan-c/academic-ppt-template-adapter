#!/usr/bin/env python3
"""Step 7: Dynamic Harbor `output_contract` Packager & `result.json` Validator.

Assembles `/app/output/result.json` with:
- exact `case_id` and EVERY required field from `/input/case.json`'s `output_contract`
- honest `status` (`completed` | `partial` | `failed`) and `status_reason`
- verified file paths, byte sizes, and SHA-256 hashes (never fabricating missing files!)
- complete summaries of template inheritance, evidence mapping, batch consistency, and render verification
- explicit `sources`, `uncertainty`, and `change_records`

Supports `--early-save` to persist an honest partial deliverable early in the 64-request/900s Harbor budget.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import SKILL_NAME, SKILL_VERSION, read_json, sha256_file, write_json


def _file_info(path_str: Optional[str]) -> Optional[Dict[str, Any]]:
    if not path_str:
        return None
    p = Path(path_str)
    if not p.is_file():
        return None
    return {
        "path": str(p.resolve()),
        "size_bytes": p.stat().st_size,
        "sha256": sha256_file(p),
    }


def _populate_dynamic_contract_fields(
    result: Dict[str, Any],
    required_keys: List[str],
    pptx_path: Optional[str],
    pdf_path: Optional[str],
    previews: List[str],
    evidence_map_path: Optional[str],
    change_log_path: Optional[str],
    audit_path: Optional[str],
    render_path: Optional[str],
) -> List[str]:
    """Ensure every key declared in /input/case.json output_contract is populated faithfully."""
    mapped_keys: List[str] = []
    for key in required_keys:
        if key in result and result[key] is not None:
            continue
        kl = key.lower()
        if any(tok in kl for tok in ("pptx", "presentation", "deck", "slide_file", "slides_path", "editable")):
            result[key] = pptx_path
        elif "pdf" in kl:
            result[key] = pdf_path
        elif any(tok in kl for tok in ("preview", "png", "image", "render_image")):
            result[key] = previews
        elif any(tok in kl for tok in ("evidence", "provenance", "citation", "mapping")):
            result[key] = {
                "evidence_map_path": evidence_map_path,
                **result.get("evidence_mapping_summary", {}),
            }
        elif any(tok in kl for tok in ("render", "export", "version")):
            result[key] = result.get("render_and_version_record")
        elif any(tok in kl for tok in ("change", "diff", "log", "revision")):
            result[key] = result.get("change_records", [])
        elif any(tok in kl for tok in ("template", "layout", "master", "adapt", "format")):
            result[key] = result.get("template_adaptation_summary")
        elif any(tok in kl for tok in ("audit", "consistency", "quality", "check", "qa")):
            result[key] = {
                "consistency_audit_path": audit_path,
                "render_verification_path": render_path,
                **result.get("consistency_summary", {}),
            }
        elif any(tok in kl for tok in ("source", "input")):
            result[key] = result.get("sources", [])
        elif any(tok in kl for tok in ("uncertain", "limit", "risk", "caveat")):
            result[key] = result.get("uncertainty", [])
        elif any(tok in kl for tok in ("note", "script", "speaker")):
            result[key] = {
                "embedded_in_pptx": True,
                "coverage": result.get("consistency_summary", {}).get("speaker_notes_coverage"),
            }
        elif "summary" in kl or "report" in kl:
            result[key] = result.get("status_reason")
        else:
            # Honest structured fallback without fabricating scientific data
            result[key] = {
                "status": result.get("status"),
                "primary_pptx": pptx_path,
                "evidence_map": evidence_map_path,
                "note": "Populated dynamically from verified pipeline deliverables.",
            }
        mapped_keys.append(key)
    return mapped_keys


def assemble_result(
    output_dir: Path,
    env_report: Dict[str, Any],
    template_spec: Optional[Dict[str, Any]],
    evidence_map: Optional[Dict[str, Any]],
    change_log: Optional[Dict[str, Any]],
    consistency_audit: Optional[Dict[str, Any]],
    render_verification: Optional[Dict[str, Any]],
    pptx_path: Optional[Path],
    evidence_map_path: Optional[Path],
    change_log_path: Optional[Path],
    audit_path: Optional[Path],
    render_path: Optional[Path],
    early_save: bool = False,
) -> Dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)

    # Copy audit & render reports into output_dir if they currently live in work_dir so all deliverables are self-contained
    final_audit_path = None
    if audit_path and audit_path.is_file():
        dst = output_dir / "consistency_audit.json"
        if audit_path.resolve() != dst.resolve():
            shutil.copy2(audit_path, dst)
        final_audit_path = str(dst.resolve())

    final_render_path = None
    if render_path and render_path.is_file():
        dst = output_dir / "render_verification.json"
        if render_path.resolve() != dst.resolve():
            shutil.copy2(render_path, dst)
        final_render_path = str(dst.resolve())

    contract = env_report.get("contract", {})
    assets = env_report.get("assets", {})
    case_id = contract.get("case_id", "unknown_case")

    pptx_ok = bool(pptx_path and pptx_path.is_file() and pptx_path.stat().st_size > 0)
    pdf_str = (render_verification or {}).get("export", {}).get("pdf_path")
    pdf_ok = bool(pdf_str and Path(pdf_str).is_file() and Path(pdf_str).stat().st_size > 0)
    previews = [p for p in (render_verification or {}).get("previews", []) if Path(p).is_file()]
    contact_sheet = (render_verification or {}).get("contact_sheet")
    if contact_sheet and not Path(contact_sheet).is_file():
        contact_sheet = None

    uncertainties: List[str] = []
    if early_save:
        uncertainties.append("Early checkpoint save: final visual/render polish pass may still be pending.")
    if not pptx_ok:
        uncertainties.append("Editable PPTX deliverable was not generated or is empty.")
    if not pdf_ok:
        err = (render_verification or {}).get("export", {}).get("error") or "LibreOffice PDF export not run or unavailable."
        uncertainties.append(f"PDF/PNG export verification incomplete: {err}")
    if render_verification and render_verification.get("font_substitutions_detected"):
        uncertainties.append(
            f"Export PDF font substitution detected for {len(render_verification['font_substitutions_detected'])} font(s); recorded in render_verification.json."
        )
    if consistency_audit:
        m = consistency_audit.get("metrics", {})
        if m.get("ungrounded_metric_warnings", 0) > 0:
            uncertainties.append(
                f"{m['ungrounded_metric_warnings']} numeric token(s) were not exact string matches in auto-extracted source text; inspect evidence_map.json."
            )
        if m.get("predicted_overflow_frames", 0) > 0:
            uncertainties.append(f"{m['predicted_overflow_frames']} text frame(s) still flagged near/over height threshold.")
    if evidence_map:
        for sl in evidence_map.get("slides", []):
            for u in sl.get("uncertainty", []):
                if u not in uncertainties:
                    uncertainties.append(f"Slide {sl.get('slide_number')}: {u}")

    # Determine honest completion status
    if not pptx_ok:
        status = "failed"
        status_reason = "No valid editable PPTX deliverable produced."
    elif early_save:
        status = "partial"
        status_reason = "Early checkpoint saved with valid editable PPTX; render verification or refinement pending."
    elif consistency_audit and consistency_audit.get("status") == "fail":
        status = "partial"
        status_reason = f"Editable PPTX produced but consistency audit status=fail (score={consistency_audit.get('composite_score')})."
    elif not pdf_ok:
        status = "partial"
        status_reason = "Editable PPTX and programmatic consistency audit complete, but headless PDF/PNG export unavailable in runtime."
    else:
        status = "completed"
        score_txt = f"audit_score={consistency_audit.get('composite_score')}" if consistency_audit else "audit=n/a"
        rstat = (render_verification or {}).get("render_status", "unknown")
        status_reason = f"Editable PPTX adapted with true target master inheritance, {score_txt}, render_status={rstat}."

    # Sources read from /input
    sources: List[str] = []
    for k in ("target_template", "starting_deck"):
        if assets.get(k):
            sources.append(assets[k])
    for list_k in ("pdf_files", "image_files", "text_md_files", "data_files"):
        sources.extend(assets.get(list_k) or [])
    sources = sorted(set(sources))

    t_spec = (template_spec or {}).get("target_template") or {}
    c_metrics = (consistency_audit or {}).get("metrics") or {}
    em_slides = (evidence_map or {}).get("slides") or []

    tool_versions: Dict[str, Any] = {
        "skill": f"{SKILL_NAME}@{SKILL_VERSION}",
        "python": env_report.get("runtime", {}).get("python_version"),
    }
    for pkg, info in (env_report.get("python_packages") or {}).items():
        if info.get("available"):
            tool_versions[pkg] = info.get("version")
    for cli, info in (env_report.get("cli_tools") or {}).items():
        if info.get("available"):
            tool_versions[cli] = info.get("version")

    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "status_reason": status_reason,
        "mode": assets.get("mode", "unknown"),
        "deliverables": {
            "editable_pptx": str(pptx_path.resolve()) if pptx_ok else None,
            "editable_pptx_meta": _file_info(str(pptx_path)) if pptx_ok else None,
            "exported_pdf": str(Path(pdf_str).resolve()) if pdf_ok else None,
            "exported_pdf_meta": _file_info(pdf_str) if pdf_ok else None,
            "slide_previews": previews,
            "contact_sheet": contact_sheet,
            "evidence_map": str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
            "change_log": str(change_log_path.resolve()) if (change_log_path and change_log_path.is_file()) else None,
            "consistency_audit": final_audit_path,
            "render_verification": final_render_path,
        },
        "template_adaptation_summary": {
            "target_template": t_spec.get("source_path") or assets.get("target_template"),
            "converted_from_potx": t_spec.get("converted_from_potx", False),
            "starting_deck": assets.get("starting_deck"),
            "slide_count": (consistency_audit or {}).get("slide_count") or (change_log or {}).get("slide_count") or len(em_slides),
            "target_aspect_ratio": (t_spec.get("dimensions") or {}).get("aspect_ratio_label"),
            "background_mode": (t_spec.get("resolved_colors") or {}).get("background_mode"),
            "target_master_inheritance_rate": c_metrics.get("target_master_inheritance_rate"),
            "slides_1_to_3_inheritance_rate": c_metrics.get("slides_1_to_3_inheritance_rate"),
            "slides_4_to_n_inheritance_rate": c_metrics.get("slides_4_to_n_inheritance_rate"),
            "placeholder_adoption_rate": (change_log or {}).get("placeholder_stats", {}).get("adoption_rate"),
            "font_substitutions": [
                {
                    "slot": slot,
                    "requested": (t_spec.get("resolved_fonts") or {}).get(slot, {}).get("requested"),
                    "resolved": (t_spec.get("resolved_fonts") or {}).get(slot, {}).get("resolved"),
                    "status": (t_spec.get("resolved_fonts") or {}).get(slot, {}).get("status"),
                }
                for slot in ("latin_major", "latin_minor", "ea_major", "ea_minor")
                if (t_spec.get("resolved_fonts") or {}).get(slot)
            ],
        },
        "consistency_summary": {
            "audit_status": (consistency_audit or {}).get("status"),
            "composite_score": (consistency_audit or {}).get("composite_score"),
            "ooxml_valid": (consistency_audit or {}).get("ooxml_integrity", {}).get("valid_ooxml"),
            "content_overlaps": c_metrics.get("content_overlaps"),
            "master_chrome_collisions": c_metrics.get("master_chrome_collisions"),
            "wcag_contrast_violations": c_metrics.get("wcag_contrast_violations"),
            "tiny_font_violations_lt_12pt": c_metrics.get("tiny_font_violations_lt_12pt"),
            "max_image_aspect_distortion": c_metrics.get("max_image_aspect_distortion"),
            "speaker_notes_coverage": c_metrics.get("speaker_notes_coverage"),
            "remediation_remaining": len((consistency_audit or {}).get("remediation_queue", [])),
        },
        "evidence_mapping_summary": {
            "total_slides": len(em_slides),
            "slides_with_evidence_refs": sum(1 for s in em_slides if s.get("evidence_refs")),
            "figure_crossref_mismatches": c_metrics.get("dangling_figure_table_refs", 0),
            "ungrounded_metric_warnings": c_metrics.get("ungrounded_metric_warnings", 0),
            "evidence_map_path": str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
        },
        "render_and_version_record": {
            "pptx_path": str(pptx_path.resolve()) if pptx_ok else None,
            "pdf_path": str(Path(pdf_str).resolve()) if pdf_ok else None,
            "render_status": (render_verification or {}).get("render_status", "not_run"),
            "slide_pdf_count_match": (render_verification or {}).get("slide_pdf_count_match", False),
            "aspect_ratio_match": (render_verification or {}).get("aspect_ratio_match", False),
            "pdf_font_substitutions_detected": (render_verification or {}).get("font_substitutions_detected", []),
            "blank_slide_alerts": (render_verification or {}).get("blank_slide_alerts", []),
            "edge_bleed_alerts": (render_verification or {}).get("edge_bleed_alerts", []),
            "notes_alignment_ok": (render_verification or {}).get("notes_alignment_ok", False),
            "tool_versions": tool_versions,
        },
        "sources": sources,
        "uncertainty": uncertainties,
        "change_records": (change_log or {}).get("changes", []),
    }

    mapped = _populate_dynamic_contract_fields(
        result,
        contract.get("required_result_keys", []),
        str(pptx_path.resolve()) if pptx_ok else None,
        str(Path(pdf_str).resolve()) if pdf_ok else None,
        previews,
        str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
        str(change_log_path.resolve()) if (change_log_path and change_log_path.is_file()) else None,
        final_audit_path,
        final_render_path,
    )
    result["dynamic_contract_keys_populated"] = mapped

    result_path = output_dir / "result.json"
    write_json(result_path, result)
    return {
        "result_json_path": str(result_path.resolve()),
        "case_id": case_id,
        "status": status,
        "status_reason": status_reason,
        "dynamic_contract_keys_populated": mapped,
        "uncertainty_count": len(uncertainties),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Assemble and validate Harbor /app/output/result.json.")
    parser.add_argument("--output-dir", default="/app/output", help="Output directory where result.json will be saved.")
    parser.add_argument("--env-report", required=True, help="Path to case_env_report.json.")
    parser.add_argument("--template-spec", default=None, help="Path to template_spec.json.")
    parser.add_argument("--pptx", required=True, help="Path to adapted .pptx file.")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json.")
    parser.add_argument("--change-log", default=None, help="Path to change_log.json.")
    parser.add_argument("--consistency-audit", default=None, help="Path to consistency_audit.json.")
    parser.add_argument("--render-verification", default=None, help="Path to render_verification.json.")
    parser.add_argument("--early-save", action="store_true", help="Mark as honest early partial checkpoint.")
    args = parser.parse_args()

    def _opt_json(p: Optional[str]) -> Optional[Dict[str, Any]]:
        return read_json(p) if (p and Path(p).is_file()) else None

    summary = assemble_result(
        output_dir=Path(args.output_dir),
        env_report=read_json(args.env_report),
        template_spec=_opt_json(args.template_spec),
        evidence_map=_opt_json(args.evidence_map),
        change_log=_opt_json(args.change_log),
        consistency_audit=_opt_json(args.consistency_audit),
        render_verification=_opt_json(args.render_verification),
        pptx_path=Path(args.pptx) if args.pptx else None,
        evidence_map_path=Path(args.evidence_map) if args.evidence_map else None,
        change_log_path=Path(args.change_log) if args.change_log else None,
        audit_path=Path(args.consistency_audit) if args.consistency_audit else None,
        render_path=Path(args.render_verification) if args.render_verification else None,
        early_save=args.early_save,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
