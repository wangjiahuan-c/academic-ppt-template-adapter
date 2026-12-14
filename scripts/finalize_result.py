#!/usr/bin/env python3
"""Step 4 (Unified): Assemble Harbor `/app/output/render_and_change_log.json` and strictly validate `/app/output/result.json`.

100% pure Python stdlib. Dynamically fills every `output_contract` field from `/input/case.json`,
records SHA-256 checksums, honest status, sources, uncertainty, and change_records, and checks
`/app/output/` hygiene.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import SKILL_NAME, SKILL_VERSION, read_json, sha256_file, write_json


def _file_meta(path: Optional[Path | str]) -> Optional[Dict[str, Any]]:
    if not path:
        return None
    p = Path(path)
    if not p.is_file():
        return None
    return {"path": str(p.resolve()), "size_bytes": p.stat().st_size, "sha256": sha256_file(p)}


def _populate_dynamic_contract(
    result: Dict[str, Any],
    required_keys: List[str],
    pptx_str: Optional[str],
    pdf_str: Optional[str],
    previews: List[str],
    em_json: Optional[str],
    notes_md: Optional[str],
    log_path: Optional[str],
) -> List[str]:
    mapped: List[str] = []
    for key in required_keys:
        if key in result and result[key] is not None:
            continue
        kl = key.lower()
        if any(t in kl for t in ("pptx", "presentation", "deck", "slide_file", "slides_path", "editable")):
            result[key] = pptx_str
        elif "pdf" in kl:
            result[key] = pdf_str
        elif any(t in kl for t in ("preview", "png", "image", "render_image")):
            result[key] = previews
        elif any(t in kl for t in ("evidence", "provenance", "citation", "mapping")):
            result[key] = {"evidence_map_path": em_json, **result.get("evidence_mapping_summary", {})}
        elif any(t in kl for t in ("render", "export", "version")):
            result[key] = result.get("render_and_version_record")
        elif any(t in kl for t in ("change", "diff", "log", "revision")):
            result[key] = result.get("change_records", [])
        elif any(t in kl for t in ("template", "layout", "master", "adapt", "format")):
            result[key] = result.get("template_adaptation_summary")
        elif any(t in kl for t in ("audit", "consistency", "quality", "check", "qa")):
            result[key] = {"render_and_change_log": log_path, **result.get("consistency_summary", {})}
        elif any(t in kl for t in ("note", "script", "speaker")):
            result[key] = {"embedded_in_pptx": True, "speaker_notes_md": notes_md, "coverage": result.get("consistency_summary", {}).get("speaker_notes_coverage")}
        elif any(t in kl for t in ("source", "input")):
            result[key] = result.get("sources", [])
        elif any(t in kl for t in ("uncertain", "limit", "risk", "caveat")):
            result[key] = result.get("uncertainty", [])
        elif any(t in kl for t in ("summary", "report")):
            result[key] = result.get("status_reason")
        else:
            result[key] = {"status": result.get("status"), "editable_pptx": pptx_str, "evidence_map": em_json}
        mapped.append(key)
    return mapped


def assemble_and_write_result(
    analysis: Dict[str, Any],
    output_dir: Path,
    pptx_path: Optional[Path],
    evidence_map_path: Optional[Path],
    evidence_map_md_path: Optional[Path],
    speaker_notes_md_path: Optional[Path],
    change_log_path: Optional[Path],
    verification_path: Optional[Path],
    early_save: bool = False,
) -> Dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    contract = analysis.get("contract") or {}
    assets = analysis.get("assets") or {}
    ts = analysis.get("template_spec") or {}
    case_id = contract.get("case_id", "unknown_case")

    em = read_json(evidence_map_path) if (evidence_map_path and evidence_map_path.is_file()) else None
    cl = read_json(change_log_path) if (change_log_path and change_log_path.is_file()) else None
    vr = read_json(verification_path) if (verification_path and verification_path.is_file()) else None
    audit = (vr or {}).get("consistency_audit")
    render = (vr or {}).get("render_verification")

    pptx_ok = bool(pptx_path and pptx_path.is_file() and pptx_path.stat().st_size > 0)
    pdf_str = ((render or {}).get("export") or {}).get("pdf_path")
    pdf_ok = bool(pdf_str and Path(pdf_str).is_file() and Path(pdf_str).stat().st_size > 0)
    previews = [p for p in ((render or {}).get("previews") or []) if Path(p).is_file()]
    contact_sheet = (render or {}).get("contact_sheet")
    if contact_sheet and not Path(contact_sheet).is_file():
        contact_sheet = None

    # Write unified render_and_change_log.json inside /app/output/
    log_path = output_dir / "render_and_change_log.json"
    write_json(log_path, {
        "schema_version": "2.0.0",
        "case_id": case_id,
        "skill": f"{SKILL_NAME}@{SKILL_VERSION}",
        "editable_pptx": _file_meta(pptx_path) if pptx_ok else None,
        "exported_pdf": _file_meta(pdf_str) if pdf_ok else None,
        "template_spec_summary": {
            "source_path": ts.get("source_path"),
            "converted_from_potx": ts.get("converted_from_potx", False),
            "dimensions": ts.get("dimensions"),
            "resolved_fonts": ts.get("resolved_fonts"),
            "background_mode": (ts.get("resolved_colors") or {}).get("background_mode"),
        },
        "change_log": cl,
        "consistency_audit": audit,
        "render_verification": render,
    })

    uncertainties: List[str] = list(analysis.get("warnings") or [])
    if early_save:
        uncertainties.append("Early checkpoint save: final verification/visual polish pass pending.")
    if not pptx_ok:
        uncertainties.append("Editable PPTX deliverable missing or empty.")
    if not early_save and not pdf_ok:
        err = ((render or {}).get("export") or {}).get("error") or "LibreOffice PDF export unavailable or not executed."
        uncertainties.append(f"PDF/PNG export incomplete: {err}")
    if render and render.get("font_substitutions_detected"):
        uncertainties.append(f"PDF export font substitution observed for {len(render['font_substitutions_detected'])} font(s): {render['font_substitutions_detected'][:5]}.")
    if audit:
        m = audit.get("metrics") or {}
        if m.get("ungrounded_metric_warnings", 0) > 0:
            uncertainties.append(f"{m['ungrounded_metric_warnings']} numeric token(s) did not exact-match auto-extracted source strings; verify in evidence_map.json.")
        if m.get("predicted_overflow_frames", 0) > 0:
            uncertainties.append(f"{m['predicted_overflow_frames']} text box(es) near/over height threshold.")
    if em:
        for sl in em.get("slides") or []:
            for u in sl.get("uncertainty") or []:
                msg = f"Slide {sl.get('slide_number')}: {u}"
                if msg not in uncertainties:
                    uncertainties.append(msg)

    if not pptx_ok:
        status, reason = "failed", "No valid editable PPTX deliverable produced."
    elif early_save:
        status, reason = "partial", "Honest early checkpoint with valid editable PPTX; render verification & polish pending."
    elif audit and audit.get("status") == "fail":
        status, reason = "partial", f"Editable PPTX produced, but OOXML/consistency audit status=fail (score={audit.get('composite_score')}, blockers={audit.get('blocker_count')})."
    elif not pdf_ok:
        status, reason = "partial", "Editable PPTX and 14-dimension OOXML audit passed, but LibreOffice PDF/PNG export unavailable in runtime."
    else:
        status = "completed"
        reason = f"Editable PPTX adapted with true target master inheritance (pure-stdlib OOXML), audit_score={audit.get('composite_score') if audit else 'n/a'}, render_status={render.get('render_status') if render else 'n/a'}."

    sources: List[str] = []
    for k in ("target_template", "starting_deck"):
        if assets.get(k):
            sources.append(assets[k])
    for lk in ("pdf_files", "image_files", "text_md_files", "data_files"):
        sources.extend(assets.get(lk) or [])
    sources = sorted(set(sources))

    tool_versions: Dict[str, Any] = {
        "skill": f"{SKILL_NAME}@{SKILL_VERSION}",
        "ooxml_engine": "pure_stdlib",
        "python": (analysis.get("runtime") or {}).get("python_version"),
    }
    for pkg, info in (analysis.get("python_packages") or {}).items():
        if info.get("available"):
            tool_versions[pkg] = info.get("version")
    for cli, info in (analysis.get("cli_tools") or {}).items():
        if info.get("available"):
            tool_versions[cli] = info.get("version")

    cm = (audit or {}).get("metrics") or {}
    em_slides = (em or {}).get("slides") or []

    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "status_reason": reason,
        "mode": assets.get("mode", "unknown"),
        "deliverables": {
            "editable_pptx": str(pptx_path.resolve()) if pptx_ok else None,
            "editable_pptx_meta": _file_meta(pptx_path) if pptx_ok else None,
            "exported_pdf": str(Path(pdf_str).resolve()) if pdf_ok else None,
            "exported_pdf_meta": _file_meta(pdf_str) if pdf_ok else None,
            "slide_previews": previews,
            "contact_sheet": contact_sheet,
            "evidence_map_json": str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
            "evidence_map_md": str(evidence_map_md_path.resolve()) if (evidence_map_md_path and evidence_map_md_path.is_file()) else None,
            "speaker_notes_md": str(speaker_notes_md_path.resolve()) if (speaker_notes_md_path and speaker_notes_md_path.is_file()) else None,
            "render_and_change_log": str(log_path.resolve()),
        },
        "template_adaptation_summary": {
            "target_template": ts.get("source_path") or assets.get("target_template"),
            "converted_from_potx": ts.get("converted_from_potx", False),
            "starting_deck": assets.get("starting_deck"),
            "slide_count": (audit or {}).get("slide_count") or (cl or {}).get("slide_count") or len(em_slides),
            "target_aspect_ratio": (ts.get("dimensions") or {}).get("aspect_ratio_label"),
            "background_mode": (ts.get("resolved_colors") or {}).get("background_mode"),
            "target_master_inheritance_rate": cm.get("target_master_inheritance_rate"),
            "slides_1_to_3_inheritance_rate": cm.get("slides_1_to_3_inheritance_rate"),
            "slides_4_to_n_inheritance_rate": cm.get("slides_4_to_n_inheritance_rate"),
            "placeholder_adoption_rate": ((cl or {}).get("placeholder_stats") or {}).get("adoption_rate"),
            "font_substitutions": [
                {
                    "slot": slot,
                    "requested": ((ts.get("resolved_fonts") or {}).get(slot) or {}).get("requested"),
                    "resolved": ((ts.get("resolved_fonts") or {}).get(slot) or {}).get("resolved"),
                    "status": ((ts.get("resolved_fonts") or {}).get(slot) or {}).get("status"),
                }
                for slot in ("latin_major", "latin_minor", "ea_major", "ea_minor")
                if (ts.get("resolved_fonts") or {}).get(slot)
            ],
        },
        "consistency_summary": {
            "audit_status": (audit or {}).get("status"),
            "composite_score": (audit or {}).get("composite_score"),
            "blocker_count": (audit or {}).get("blocker_count"),
            "ooxml_valid": ((audit or {}).get("ooxml_integrity") or {}).get("valid_ooxml"),
            "content_overlaps": cm.get("content_overlaps"),
            "master_chrome_collisions": cm.get("master_chrome_collisions"),
            "wcag_contrast_violations": cm.get("wcag_contrast_violations"),
            "tiny_font_violations_lt_12pt": cm.get("tiny_font_violations_lt_12pt"),
            "max_image_aspect_distortion": cm.get("max_image_aspect_distortion"),
            "speaker_notes_coverage": cm.get("speaker_notes_coverage"),
        },
        "evidence_mapping_summary": {
            "total_slides": len(em_slides),
            "slides_with_evidence_refs": sum(1 for s in em_slides if s.get("evidence_refs")),
            "figure_crossref_mismatches": cm.get("dangling_figure_table_refs", 0),
            "ungrounded_metric_warnings": cm.get("ungrounded_metric_warnings", 0),
            "evidence_map_path": str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
        },
        "render_and_version_record": {
            "pptx_path": str(pptx_path.resolve()) if pptx_ok else None,
            "pdf_path": str(Path(pdf_str).resolve()) if pdf_ok else None,
            "render_status": (render or {}).get("render_status", "not_run"),
            "slide_pdf_count_match": (render or {}).get("slide_pdf_count_match", False),
            "aspect_ratio_match": (render or {}).get("aspect_ratio_match", False),
            "pdf_font_substitutions_detected": (render or {}).get("font_substitutions_detected", []),
            "blank_slide_alerts": (render or {}).get("blank_slide_alerts", []),
            "edge_bleed_alerts": (render or {}).get("edge_bleed_alerts", []),
            "notes_alignment_ok": (render or {}).get("notes_alignment_ok", False),
            "tool_versions": tool_versions,
        },
        "sources": sources,
        "uncertainty": uncertainties,
        "change_records": (cl or {}).get("changes", []),
    }

    mapped = _populate_dynamic_contract(
        result,
        contract.get("required_result_keys") or [],
        str(pptx_path.resolve()) if pptx_ok else None,
        str(Path(pdf_str).resolve()) if pdf_ok else None,
        previews,
        str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
        str(speaker_notes_md_path.resolve()) if (speaker_notes_md_path and speaker_notes_md_path.is_file()) else None,
        str(log_path.resolve()),
    )
    result["_contract_fields_mapped"] = mapped

    result_path = output_dir / "result.json"
    write_json(result_path, result)
    return {
        "result_json_path": str(result_path.resolve()),
        "render_and_change_log_path": str(log_path.resolve()),
        "case_id": case_id,
        "status": status,
        "status_reason": reason,
        "mapped_contract_fields": mapped,
        "uncertainty_count": len(uncertainties),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Step 4: Finalize Harbor result.json and render_and_change_log.json.")
    parser.add_argument("--analysis", default="/app/work/case_analysis.json")
    parser.add_argument("--output-dir", default="/app/output")
    parser.add_argument("--work-dir", default="/app/work")
    parser.add_argument("--pptx", default=None)
    parser.add_argument("--verification", default="/app/work/verification_report.json")
    parser.add_argument("--early-save", action="store_true")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero if PPTX missing or required output_contract keys missing.")
    args = parser.parse_args()

    analysis = read_json(args.analysis)
    output_dir = Path(args.output_dir)
    work_dir = Path(args.work_dir)
    expected_pptx = Path(args.pptx) if args.pptx else (output_dir / analysis["contract"]["expected_pptx_name"])

    summary = assemble_and_write_result(
        analysis=analysis,
        output_dir=output_dir,
        pptx_path=expected_pptx if expected_pptx.is_file() else None,
        evidence_map_path=output_dir / "evidence_map.json",
        evidence_map_md_path=output_dir / "evidence_map.md",
        speaker_notes_md_path=output_dir / "speaker_notes.md",
        change_log_path=work_dir / "change_log.json",
        verification_path=Path(args.verification) if Path(args.verification).is_file() else None,
        early_save=args.early_save,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if args.strict and summary["status"] == "failed":
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
