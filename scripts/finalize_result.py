#!/usr/bin/env python3
"""Step 4 (Unified): Assemble Harbor `/app/output/render_and_change_log.json` and strictly validate `/app/output/result.json`.

100% pure Python stdlib. Validates required files, actual field types against `output_contract`,
slide count compliance, real rendered PDF page count, and PPTX<->PDF SHA-256 version linkage.
Never fabricates arbitrary objects for unknown or type-mismatched contract keys and never declares
`completed` when required deliverables, field types, or fresh render verification fail.
Early checkpoints (`--early-save`) always succeed with honest `status: "partial"`.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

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


def _matches_declared_type(value: Any, declared_type: Optional[str]) -> bool:
    if declared_type is None:
        return value is not None
    if declared_type == "integer":
        return isinstance(value, int) and not isinstance(value, bool)
    if declared_type == "number":
        return isinstance(value, (int, float)) and not isinstance(value, bool)
    if declared_type == "string":
        return isinstance(value, str) and len(value) > 0
    if declared_type == "boolean":
        return isinstance(value, bool)
    if declared_type == "array":
        return isinstance(value, list)
    if declared_type == "object":
        return isinstance(value, dict)
    return value is not None


def _populate_verified_contract_fields(
    result: Dict[str, Any],
    required_keys: List[str],
    field_specs: Dict[str, Dict[str, Any]],
    pptx_str: Optional[str],
    pdf_str: Optional[str],
    previews: List[str],
    em_json: Optional[str],
    notes_md: Optional[str],
    log_path: Optional[str],
    slide_count: int,
) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Populate ONLY verified semantic fields matching expected types; never fabricate placeholder objects."""
    mapped: List[str] = []
    violations: List[Dict[str, Any]] = []

    exact_map: Dict[str, Any] = {
        "case_id": result.get("case_id"),
        "status": result.get("status"),
        "status_reason": result.get("status_reason"),
        "artifacts": result.get("deliverables"),
        "deliverables": result.get("deliverables"),
        "sources": result.get("sources"),
        "uncertainty": result.get("uncertainty"),
        "change_records": result.get("change_records"),
        "evidence_map_summary": result.get("evidence_mapping_summary"),
        "evidence_mapping_summary": result.get("evidence_mapping_summary"),
        "evidence_provenance": {"evidence_map_path": em_json, **(result.get("evidence_mapping_summary") or {})} if em_json else None,
        "presentation_pptx": pptx_str,
        "editable_pptx": pptx_str,
        "pptx_path": pptx_str,
        "exported_pdf": pdf_str,
        "pdf_path": pdf_str,
        "slide_previews": previews,
        "previews": previews,
        "slide_count": slide_count if slide_count > 0 else None,
        "total_slides": slide_count if slide_count > 0 else None,
        "render_and_version_record": result.get("render_and_version_record"),
        "template_adaptation_summary": result.get("template_adaptation_summary"),
        "consistency_summary": result.get("consistency_summary"),
        "render_and_change_log": log_path,
        "notes_record": (
            {
                "embedded_in_pptx": bool((result.get("consistency_summary") or {}).get("speaker_notes_coverage")),
                "speaker_notes_md": notes_md,
                "coverage": (result.get("consistency_summary") or {}).get("speaker_notes_coverage"),
            }
            if notes_md
            else None
        ),
        "speaker_notes": notes_md,
    }

    for key in required_keys:
        spec = field_specs.get(key) or {}
        declared_type = spec.get("type")

        if key in result and result[key] is not None:
            if not _matches_declared_type(result[key], declared_type):
                violations.append({
                    "field": key,
                    "issue": "type_mismatch",
                    "expected_type": declared_type,
                    "actual_type": type(result[key]).__name__,
                })
            continue

        cand = exact_map.get(key)
        if cand is None:
            kl = key.lower()
            if kl in exact_map:
                cand = exact_map[kl]
            elif kl.endswith("_pptx") or kl in ("presentation", "deck_path", "slides_path", "editable_presentation"):
                cand = pptx_str
            elif kl.endswith("_pdf"):
                cand = pdf_str
            elif kl.endswith("_previews") or kl == "preview_images":
                cand = previews
            elif kl in ("evidence_map", "evidence_summary"):
                cand = {"evidence_map_path": em_json, **(result.get("evidence_mapping_summary") or {})} if em_json else None

        if cand is None:
            violations.append({
                "field": key,
                "issue": "missing_required_field",
                "expected_type": declared_type,
                "actual_type": "NoneType",
            })
            continue

        if not _matches_declared_type(cand, declared_type):
            violations.append({
                "field": key,
                "issue": "type_mismatch",
                "expected_type": declared_type,
                "actual_type": type(cand).__name__,
            })
            continue

        result[key] = cand
        mapped.append(key)

    return mapped, violations


def _check_slide_count_against_contract(actual_slides: int, contract: Dict[str, Any]) -> Optional[str]:
    mode = contract.get("slide_count_mode") or "unspecified"
    exact = contract.get("slide_count_exact")
    mn = contract.get("slide_count_min")
    mx = contract.get("slide_count_max")
    if mode == "exact" and exact is not None and actual_slides != int(exact):
        return f"Slide count {actual_slides} does not match required exact={exact}."
    if mode == "max" and mx is not None and actual_slides > int(mx):
        return f"Slide count {actual_slides} exceeds max_slides={mx}."
    if mode == "min" and mn is not None and actual_slides < int(mn):
        return f"Slide count {actual_slides} is below min_slides={mn}."
    if mode == "range":
        if mn is not None and actual_slides < int(mn):
            return f"Slide count {actual_slides} is below range [{mn}, {mx}]."
        if mx is not None and actual_slides > int(mx):
            return f"Slide count {actual_slides} exceeds range [{mn}, {mx}]."
    return None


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
    extra_fields: Optional[Dict[str, Any]] = None,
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
    current_pptx_sha = sha256_file(pptx_path) if pptx_ok else None

    pdf_str = ((render or {}).get("export") or {}).get("pdf_path")
    pdf_path_obj = Path(pdf_str) if pdf_str else None
    pdf_exists = bool(pdf_path_obj and pdf_path_obj.is_file() and pdf_path_obj.stat().st_size > 0)
    current_pdf_sha = sha256_file(pdf_path_obj) if pdf_exists else None

    # Version linkage verification (detect stale PDF or stale verification_report)
    version_linkage_issues: List[str] = []
    if not early_save:
        if not vr:
            version_linkage_issues.append("verification_report.json missing; final PPTX/PDF verification not executed.")
        else:
            vr_pptx_sha = vr.get("pptx_sha256")
            if pptx_ok and vr_pptx_sha and current_pptx_sha and vr_pptx_sha != current_pptx_sha:
                version_linkage_issues.append(
                    f"Stale verification_report: verified pptx sha256 ({vr_pptx_sha[:12]}) != current on-disk pptx ({current_pptx_sha[:12]})."
                )
            if render:
                r_src_sha = render.get("source_pptx_sha256")
                if pptx_ok and r_src_sha and current_pptx_sha and r_src_sha != current_pptx_sha:
                    version_linkage_issues.append(
                        f"Stale render output: PDF rendered from pptx ({r_src_sha[:12]}) != current on-disk pptx ({current_pptx_sha[:12]})."
                    )
                exp_pdf_sha = (render.get("export") or {}).get("pdf_sha256")
                if pdf_exists and exp_pdf_sha and current_pdf_sha and exp_pdf_sha != current_pdf_sha:
                    version_linkage_issues.append(
                        f"Stale or altered PDF on disk: expected sha256 ({exp_pdf_sha[:12]}) != current pdf ({current_pdf_sha[:12]})."
                    )
                if pdf_exists and pptx_ok and not exp_pdf_sha:
                    if pdf_path_obj.stat().st_mtime + 1.0 < pptx_path.stat().st_mtime:
                        version_linkage_issues.append("PDF mtime is older than current PPTX without matching verification hash.")

    render_status = (render or {}).get("render_status", "not_run")
    slide_pdf_count_match = bool((render or {}).get("slide_pdf_count_match", False))
    pdf_ok = bool(
        pdf_exists
        and render_status not in ("fail", "unavailable", "skipped", "not_run")
        and slide_pdf_count_match
        and not version_linkage_issues
    )

    previews = [p for p in ((render or {}).get("previews") or []) if Path(p).is_file()]
    contact_sheet = (render or {}).get("contact_sheet")
    if contact_sheet and not Path(contact_sheet).is_file():
        contact_sheet = None

    # Verify required files exist and are readable & non-empty
    missing_required_files: List[str] = []
    req_files = list(contract.get("required_files") or [])
    if contract.get("require_speaker_notes") and "speaker_notes.md" not in req_files:
        req_files.append("speaker_notes.md")
    for rf in req_files:
        cand_path = output_dir / rf
        if not cand_path.is_file() or cand_path.stat().st_size == 0:
            missing_required_files.append(rf)
        else:
            try:
                with open(cand_path, "rb") as fh:
                    fh.read(16)
            except Exception:
                missing_required_files.append(f"{rf} (unreadable)")

    # Write unified render_and_change_log.json inside /app/output/
    log_path = output_dir / "render_and_change_log.json"
    write_json(log_path, {
        "schema_version": "2.1.0",
        "case_id": case_id,
        "skill": f"{SKILL_NAME}@{SKILL_VERSION}",
        "editable_pptx": _file_meta(pptx_path) if pptx_ok else None,
        "exported_pdf": _file_meta(pdf_str) if pdf_exists else None,
        "version_linkage_ok": not version_linkage_issues,
        "version_linkage_issues": version_linkage_issues,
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
    for v_err in version_linkage_issues:
        uncertainties.append(v_err)
    if not early_save and not pdf_ok:
        err = ((render or {}).get("export") or {}).get("error") or f"render_status={render_status}, slide_pdf_count_match={slide_pdf_count_match}"
        uncertainties.append(f"PDF/PNG export verification incomplete: {err}")
    if render and render.get("font_substitutions_detected"):
        uncertainties.append(f"PDF export font substitution observed for {len(render['font_substitutions_detected'])} font(s): {render['font_substitutions_detected'][:5]}.")
    if audit:
        m = audit.get("metrics") or {}
        u_details = audit.get("ungrounded_metric_details") or []
        if u_details:
            preview_u = "; ".join(f"S{d['slide']}({d['shape']}):{d['token']}" for d in u_details[:8])
            uncertainties.append(f"{len(u_details)} numeric token(s) require manual verification against original sources: {preview_u}.")
        elif m.get("ungrounded_metric_warnings", 0) > 0:
            uncertainties.append(f"{m['ungrounded_metric_warnings']} numeric token(s) did not exact-match auto-extracted source strings; verify in evidence_map.json.")
        sd_only = audit.get("starting_deck_only_metrics") or []
        if sd_only:
            preview_sd = "; ".join(f"S{d['slide']}({d['shape']}):{d['token']}" for d in sd_only[:8])
            uncertainties.append(f"{len(sd_only)} numeric token(s) appear only in starting_deck (not in primary sources); verify against raw paper/data: {preview_sd}.")
        if m.get("predicted_overflow_frames", 0) > 0:
            uncertainties.append(f"{m['predicted_overflow_frames']} text box(es) near/over height threshold.")
    if em:
        for sl in em.get("slides") or []:
            for u in sl.get("uncertainty") or []:
                msg = f"Slide {sl.get('slide_number')}: {u}"
                if msg not in uncertainties:
                    uncertainties.append(msg)

    cm = (audit or {}).get("metrics") or {}
    em_slides = (em or {}).get("slides") or []
    actual_slide_count = int((audit or {}).get("slide_count") or (cl or {}).get("slide_count") or len(em_slides) or 0)
    slide_count_err = _check_slide_count_against_contract(actual_slide_count, contract) if actual_slide_count > 0 else None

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

    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": "partial" if early_save else "completed",
        "status_reason": "",
        "mode": assets.get("mode", "unknown"),
        "deliverables": {
            "editable_pptx": str(pptx_path.resolve()) if pptx_ok else None,
            "editable_pptx_meta": _file_meta(pptx_path) if pptx_ok else None,
            "exported_pdf": str(pdf_path_obj.resolve()) if pdf_exists else None,
            "exported_pdf_meta": _file_meta(pdf_str) if pdf_exists else None,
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
            "slide_count": actual_slide_count,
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
            "broken_layout_master_theme_chains": cm.get("broken_layout_master_theme_chains"),
            "native_exhibit_mismatches": cm.get("native_exhibit_mismatches"),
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
            "pptx_sha256": current_pptx_sha,
            "pdf_path": str(pdf_path_obj.resolve()) if pdf_exists else None,
            "pdf_sha256": current_pdf_sha,
            "version_linkage_ok": not version_linkage_issues,
            "render_status": render_status,
            "slide_pdf_count_match": slide_pdf_count_match,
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

    if isinstance(extra_fields, dict):
        for ek, ev in extra_fields.items():
            result[ek] = ev

    mapped, contract_violations = _populate_verified_contract_fields(
        result=result,
        required_keys=contract.get("required_result_keys") or [],
        field_specs=contract.get("field_specs") or {},
        pptx_str=str(pptx_path.resolve()) if pptx_ok else None,
        pdf_str=str(pdf_path_obj.resolve()) if pdf_exists else None,
        previews=previews,
        em_json=str(evidence_map_path.resolve()) if (evidence_map_path and evidence_map_path.is_file()) else None,
        notes_md=str(speaker_notes_md_path.resolve()) if (speaker_notes_md_path and speaker_notes_md_path.is_file()) else None,
        log_path=str(log_path.resolve()),
        slide_count=actual_slide_count,
    )

    failed_checks: List[str] = []
    if not pptx_ok:
        failed_checks.append("missing_editable_pptx")
    if not early_save:
        if missing_required_files:
            failed_checks.append(f"missing_required_files:{','.join(missing_required_files)}")
            uncertainties.append(f"Required deliverable file(s) missing or unreadable: {missing_required_files}")
        if contract_violations:
            failed_checks.append(f"contract_field_violations:{len(contract_violations)}")
            for cv in contract_violations:
                uncertainties.append(
                    f"Contract field '{cv['field']}' failed ({cv['issue']}: expected={cv['expected_type']}, actual={cv['actual_type']})."
                )
        if slide_count_err:
            failed_checks.append(f"slide_count_violation:{slide_count_err}")
            uncertainties.append(slide_count_err)
        if audit and audit.get("status") == "fail":
            failed_checks.append(f"ooxml_audit_fail:blockers={audit.get('blocker_count')}")
        if version_linkage_issues:
            failed_checks.append("stale_or_unlinked_render_version")
        if not pdf_ok:
            failed_checks.append(f"render_verification_failed:render_status={render_status},count_match={slide_pdf_count_match}")

    if not pptx_ok:
        status, reason = "failed", "No valid editable PPTX deliverable produced."
    elif early_save:
        status, reason = "partial", "Honest early checkpoint with valid editable PPTX; render verification & polish pending."
    elif failed_checks:
        status = "partial"
        reason = f"Usable PPTX retained, but final strict verification failed: {'; '.join(failed_checks)}."
    else:
        status = "completed"
        reason = (
            f"Editable PPTX adapted with verified target master/layout/theme inheritance, "
            f"contract compliance, and fresh PDF/PNG render parity (render_status={render_status})."
        )

    result["status"] = status
    result["status_reason"] = reason
    result["uncertainty"] = uncertainties
    result["failed_checks"] = failed_checks
    result["contract_violations"] = contract_violations
    result["_contract_fields_mapped"] = mapped

    result_path = output_dir / "result.json"
    write_json(result_path, result)
    return {
        "result_json_path": str(result_path.resolve()),
        "render_and_change_log_path": str(log_path.resolve()),
        "case_id": case_id,
        "status": status,
        "status_reason": reason,
        "failed_checks": failed_checks,
        "contract_violations": contract_violations,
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
    parser.add_argument("--extra-fields", default=None, help="Optional JSON file with explicit case-specific contract fields.")
    parser.add_argument("--early-save", action="store_true")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero if any final contract, file, type, or render check fails (ignored for --early-save).")
    args = parser.parse_args()

    analysis = read_json(args.analysis)
    output_dir = Path(args.output_dir)
    work_dir = Path(args.work_dir)
    expected_pptx = Path(args.pptx) if args.pptx else (output_dir / analysis["contract"]["expected_pptx_name"])
    extra = read_json(args.extra_fields) if (args.extra_fields and Path(args.extra_fields).is_file()) else None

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
        extra_fields=extra,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if args.strict and not args.early_save:
        if summary["status"] != "completed" or summary["failed_checks"]:
            return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
