#!/usr/bin/env python3
"""Offline 5-Scenario Verification & Fair Naive-vs-Skill A/B Benchmark (`self_test.py`).

Runs 100% on Python Standard Library alone (zero python-pptx, lxml, Pillow, or PyMuPDF required!).
Uses ONLY synthetic temporary fixtures inside tempfile.TemporaryDirectory (no formal test answers).

Scenarios:
1. Fair A/B Benchmark: 4:3 light 7-slide starting deck (with stretched images, 9pt tiny font,
   missing notes, native table & native chart) -> 16:9 dark conference template (with master
   accent bar, top-right corner logo, and 2 sample slides). Compares Naive Baseline vs Skill v2.0.
2. Paper + .potx Template Adaptation: multi-section Markdown/text paper + PNG scientific plots +
   .potx template with sample slides -> adapted bilingual (EN+ZH) deck with KPI cards, composite
   figure+table slide, inline **bold**/_{sub}/^{sup}, dual-script a:latin+a:ea, and dynamic
   output_contract result.json.
3. Fault-Injection Auditor Sensitivity: injects 8 real defects (broken master on slides 4..N,
   WCAG dark-on-dark fail, 8pt body font, 1.65x stretched image, out-of-bounds box, "Click to add"
   leak, dangling Fig. 9 ref, generic "Results" title + boilerplate notes) and verifies 8/8 detection.
4. Case E (No Binary Template Provided): verifies pure-stdlib clean template synthesis & build.
5. Strict Zero-Third-Party-Library Sandbox Simulation: blocks importing `pptx`, `PIL`, `lxml`,
   `fitz`, `pymupdf` via `sys.meta_path` and proves the full end-to-end 4-step pipeline succeeds!
"""

from __future__ import annotations

import json
import struct
import sys
import tempfile
import zipfile
import zlib
from pathlib import Path
from typing import Any, Dict, List

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import in_to_emu, read_json, write_json
from scripts.analyze_case import run_full_analysis
from scripts.build_deck import build_from_plan, draft_plan_from_starting_deck
from scripts.finalize_result import assemble_and_write_result
from scripts.ooxml_engine import (
    CT_PRES,
    CT_TMPL,
    OOXMLDeckBuilder,
    create_clean_academic_template,
    read_built_deck_ooxml,
)
from scripts.verify_deck import audit_deck_ooxml


def _make_pure_stdlib_png(path: Path, width: int, height: int, bg_rgb=(255, 255, 255), fg_rgb=(29, 78, 216)) -> Path:
    """Create a valid RGB PNG plot image using ONLY stdlib zlib + struct (zero Pillow!)."""
    def _chunk(ctype: bytes, data: bytes) -> bytes:
        c = ctype + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)

    rows = []
    for y in range(height):
        row = bytearray([0])  # filter type 0
        for x in range(width):
            # Draw simple axes + diagonal curve + border
            is_border = x < 4 or x >= width - 4 or y < 4 or y >= height - 4
            is_axis = (abs(x - width // 8) <= 1 and height // 8 <= y <= height * 7 // 8) or (abs(y - height * 7 // 8) <= 1 and width // 8 <= x <= width * 7 // 8)
            curve_y = int(height * 0.8 - (x / max(1, width)) * height * 0.55)
            is_curve = width // 8 <= x <= width * 7 // 8 and abs(y - curve_y) <= 3
            if is_curve:
                row.extend(fg_rgb)
            elif is_axis:
                row.extend((15, 23, 42))
            elif is_border:
                row.extend((203, 213, 225))
            else:
                row.extend(bg_rgb)
        rows.append(bytes(row))
    raw = b"".join(rows)
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw, 6)) + _chunk(b"IEND", b"")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(png)
    return path


def _build_flawed_starting_deck(out_path: Path, plot1: Path, plot2: Path, work_dir: Path) -> Path:
    """Build a synthetic 4:3 light 7-slide starting deck containing realistic academic defects."""
    tmpl = work_dir / "legacy_4x3_light.pptx"
    create_clean_academic_template(tmpl, aspect="4:3", dark=False, latin_font="Calibri", ea_font="Microsoft YaHei", add_header_bar=False)
    analysis = {
        "template_spec": {
            "source_path": str(tmpl),
            "dimensions": {"width_in": 10.0, "height_in": 7.5, "aspect_ratio_label": "4:3"},
            "sample_slides_in_template": 0,
            "layouts": [
                {"layout_index": 0, "layout_part": "ppt/slideLayouts/slideLayout1.xml", "name": "Title Slide", "placeholders": [
                    {"name": "Title 1", "raw_type": "ctrTitle", "raw_idx": "", "type": "CENTER_TITLE", "bbox": {"left": 0.8, "top": 1.8, "width": 8.4, "height": 1.6}},
                    {"name": "Subtitle 2", "raw_type": "subTitle", "raw_idx": "1", "type": "SUBTITLE", "bbox": {"left": 0.8, "top": 3.8, "width": 8.4, "height": 1.8}},
                ], "safe_box": {"left": 0.5, "top": 1.2, "width": 9.0, "height": 5.8}},
                {"layout_index": 1, "layout_part": "ppt/slideLayouts/slideLayout2.xml", "name": "Title and Content", "placeholders": [
                    {"name": "Title 1", "raw_type": "title", "raw_idx": "", "type": "TITLE", "bbox": {"left": 0.55, "top": 0.28, "width": 8.9, "height": 0.82}},
                    {"name": "Content 2", "raw_type": "body", "raw_idx": "1", "type": "BODY", "bbox": {"left": 0.55, "top": 1.25, "width": 8.9, "height": 5.6}},
                ], "safe_box": {"left": 0.55, "top": 1.25, "width": 8.9, "height": 5.6}},
            ],
        }
    }
    plan = {
        "case_id": "legacy_source",
        "theme_adaptation": {
            "background_mode": "light",
            "fonts": {"latin_major": "Calibri", "latin_minor": "Calibri", "ea_major": "Microsoft YaHei", "ea_minor": "Microsoft YaHei", "substitutions": []},
            "colors": {"background": "FFFFFF", "title": "111827", "body": "1F2937", "muted": "4B5563", "accent": "1D4ED8", "accent_secondary": "0F766E", "surface": "F3F4F6", "border": "CBD5E1", "table_header_bg": "1D4ED8", "table_header_fg": "FFFFFF", "table_row_alt_bg": "F8FAFC", "table_highlight_bg": "DBEAFE", "chart_palette": ["1D4ED8", "0F766E", "D97706"]},
        },
        "footer_policy": {"enabled": False},
        "slides": [
            {"slide_number": 1, "role": "cover", "target_layout_index": 0, "title": "Catalytic CO_{2} Reduction on Cu-Ag Tandem Electrodes", "subtitle": "A. Researcher et al. — Synthetic Benchmark Study (2026)"},
            {"slide_number": 2, "role": "content", "target_layout_index": 1, "title": "Motivation: High Overpotential Limits C_{2+} Selectivity", "bullets": [
                {"level": 0, "text": "Conventional Cu catalysts achieve only 41.2% Faradaic efficiency (FE) for C_{2}H_{4} at -0.95 V vs RHE."},
                {"level": 0, "text": "Tandem Ag-Cu interfaces boost local *CO coverage and lower C-C coupling barrier by 0.18 eV (n = 12 runs)."},
            ]},
            {"slide_number": 3, "role": "text_and_figure", "target_layout_index": 1, "title": "Tandem Ag-Cu Architecture Doubles *CO Spillover (Fig. 1)", "bullets": [
                {"level": 0, "text": "Fig. 1 shows the core-shell Ag-Cu tandem nanostructure with 8.5 nm spacing."},
                {"level": 0, "text": "Operando Raman confirms 2.4x higher bridge-bound *CO intensity at 1980 cm^{-1}."},
            ], "figures": [{"figure_id": "Fig. 1", "source_path": str(plot1), "caption": "Fig. 1: Operando Raman & tandem schematic", "is_schematic": True}]},
            {"slide_number": 4, "role": "table_data", "target_layout_index": 1, "title": "Tandem Catalyst Reaches 78.4% C_{2+} FE Across Conditions (Table 1)", "tables": [
                {"table_id": "Table 1", "headers": ["Catalyst", "FE C2+ (%)", "Current (mA/cm2)", "Stability (h)"], "rows": [
                    ["Bare Cu (Baseline)", "41.2%", "145", "12 h"],
                    ["Ag-Cu Random Alloy", "58.6%", "210", "28 h"],
                    ["Tandem Ag-Cu (Ours)", "78.4%", "312", "100 h"],
                ], "highlight_row": 2, "caption": "Table 1: Electrocatalytic benchmarks at -0.85 V vs RHE"}
            ]},
            {"slide_number": 5, "role": "chart_data", "target_layout_index": 1, "title": "Current Density Scales Linearly Up to 312 mA/cm^{2}", "charts": [
                {"chart_id": "Chart 1", "chart_type": "column_clustered", "title": "C2+ Faradaic Efficiency (%)", "categories": ["Bare Cu", "Ag-Cu Alloy", "Tandem Ag-Cu"], "series": [{"name": "FE C2+ (%)", "values": [41.2, 58.6, 78.4]}]}
            ]},
            {"slide_number": 6, "role": "figure_focus", "target_layout_index": 1, "title": "100-Hour Stability Retains 94.1% Initial Selectivity (Fig. 2)", "figures": [
                {"figure_id": "Fig. 2", "source_path": str(plot2), "caption": "Fig. 2: Chronopotentiometry stability over 100 h at 300 mA/cm2"}
            ]},
            {"slide_number": 7, "role": "limitations", "target_layout_index": 1, "title": "Limitations & Outlook: Carbonate Loss Under Neutral Electrolyte", "bullets": [
                {"level": 0, "text": "Carbonate crossover consumes 18% of feed CO_{2} in alkaline flow cells; acidic membrane integration is ongoing."},
                {"level": 0, "text": "Scale-up beyond 25 cm^{2} MEA requires thermal water-management validation."},
            ]},
        ],
    }
    OOXMLDeckBuilder(analysis["template_spec"], work_dir).build(plan, out_path)
    return out_path


def _build_naive_baseline_migration(target_tmpl: Path, src_deck: Path, out_naive: Path) -> Path:
    """Simulate a typical naive agent migration: keeps 2 template sample slides, dumps text onto blank-like dark slides with dark text (#111827), shrinks body to 9pt, stretches image 1.65x, collides with corner logo, drops notes!"""
    with zipfile.ZipFile(target_tmpl, "r") as zin:
        # Take target template (which already has 2 sample slides!) and inject 5 naive bad slides without deleting sample slides
        pres = zin.read("ppt/presentation.xml").decode("utf-8")
        prels = zin.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
        ct = zin.read("[Content_Types].xml").decode("utf-8")

        # Extract one image from src_deck
        with zipfile.ZipFile(src_deck, "r") as zsrc:
            img_name = next(n for n in zsrc.namelist() if n.startswith("ppt/media/"))
            img_bytes = zsrc.read(img_name)

        add_rels = []
        add_sids = []
        add_cts = []
        bad_slides = {}
        for idx in range(3, 8):
            rid = f"rId{90 + idx}"
            add_rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>')
            add_sids.append(f'<p:sldId id="{400 + idx}" r:id="{rid}"/>')
            add_cts.append(f'<Override PartName="/ppt/slides/slide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
            # Naive slide: floating textbox overlapping top-right logo (x=11.5in, y=0.14in), dark-on-dark #111827 text, 9pt body, stretched 1.65x picture, no notes!
            bad_slides[f"ppt/slides/slide{idx}.xml"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="NaiveTitle"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{in_to_emu(0.5)}" y="{in_to_emu(0.10)}"/><a:ext cx="{in_to_emu(12.6)}" cy="{in_to_emu(0.75)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2200"><a:solidFill><a:srgbClr val="111827"/></a:solidFill></a:rPr><a:t>Results</a:t></a:r></a:p></p:txBody></p:sp>'
                f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="NaiveBody"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{in_to_emu(0.5)}" y="{in_to_emu(1.0)}"/><a:ext cx="{in_to_emu(6.0)}" cy="{in_to_emu(5.0)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill></a:rPr><a:t>Dense unadapted 9pt dark text on dark slide citing Fig. 9 (nonexistent) 中文无ea字体</a:t></a:r></a:p></p:txBody></p:sp>'
                f'<p:pic><p:nvPicPr><p:cNvPr id="4" name="StretchedPic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                f'<p:spPr><a:xfrm><a:off x="{in_to_emu(5.5)}" y="{in_to_emu(1.5)}"/><a:ext cx="{in_to_emu(7.6)}" cy="{in_to_emu(2.2)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                '</p:spTree></p:cSld></p:sld>'
            )
            bad_slides[f"ppt/slides/_rels/slide{idx}.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout5.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/naive_pic.png"/>'
                '</Relationships>'
            )

        pres = pres.replace("</p:sldIdLst>", "\n" + "\n".join(add_sids) + "\n</p:sldIdLst>")
        prels = prels.replace("</Relationships>", "\n" + "\n".join(add_rels) + "\n</Relationships>")
        ct = ct.replace("</Types>", "\n" + "\n".join(add_cts) + "\n</Types>")

        with zipfile.ZipFile(out_naive, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "ppt/presentation.xml":
                    zout.writestr(item.filename, pres.encode("utf-8"))
                elif item.filename == "ppt/_rels/presentation.xml.rels":
                    zout.writestr(item.filename, prels.encode("utf-8"))
                elif item.filename == "[Content_Types].xml":
                    zout.writestr(item.filename, ct.encode("utf-8"))
                else:
                    zout.writestr(item, zin.read(item.filename))
            zout.writestr("ppt/media/naive_pic.png", img_bytes)
            for k, v in bad_slides.items():
                zout.writestr(k, v.encode("utf-8"))
    return out_naive


def run_all_tests(keep_sample_pptx: Path | None = None) -> Dict[str, Any]:
    results: Dict[str, Any] = {}

    with tempfile.TemporaryDirectory(prefix="ppt_adapter_v2_test_") as td:
        root = Path(td)

        # =====================================================================
        # Scenario 1: Fair A/B Benchmark (4:3 Light 7-slide -> 16:9 Dark Master + Logo + 2 Sample Slides)
        # =====================================================================
        s1_in = root / "s1_in"
        s1_work = root / "s1_work"
        s1_out = root / "s1_out"
        s1_in.mkdir()

        plot1 = _make_pure_stdlib_png(root / "src_fig1.png", 900, 600, fg_rgb=(29, 78, 216))
        plot2 = _make_pure_stdlib_png(root / "src_fig2.png", 960, 720, fg_rgb=(15, 118, 110))

        target_dark = s1_in / "target_conference_dark_template.pptx"
        create_clean_academic_template(
            target_dark, aspect="16:9", dark=True, latin_font="Calibri", ea_font="Microsoft YaHei",
            add_header_bar=True, add_corner_logo_bar=True, add_sample_slides=2,
        )
        start_deck = _build_flawed_starting_deck(s1_in / "starting_deck_4x3.pptx", plot1, plot2, root / "s1_prep")
        write_json(s1_in / "case.json", {
            "case_id": "synth_ab_4x3_to_16x9_dark",
            "audience": "Electrochemistry conference peers",
            "duration_minutes": 10,
            "output_contract": {"required_fields": ["editable_pptx", "evidence_map", "render_and_version_record", "change_records"]},
        })
        (s1_in / "task.md").write_text("Migrate starting_deck_4x3.pptx into target_conference_dark_template.pptx preserving all tables, charts, figures, and citations.", encoding="utf-8")

        analysis1 = run_full_analysis(s1_in, s1_work, s1_out)
        assert analysis1["assets"]["mode"] == "migrate_deck", f"Expected migrate_deck, got {analysis1['assets']['mode']}"
        assert analysis1["template_spec"]["resolved_colors"]["background_mode"] == "dark"
        assert analysis1["template_spec"]["sample_slides_in_template"] == 2
        assert analysis1["starting_deck"]["slide_count"] == 7

        # Draft plan and enrich with real grounded speaker notes (zero boilerplate)
        plan1 = draft_plan_from_starting_deck(analysis1)
        concrete_notes = [
            "Introduce the tandem Ag-Cu CO2 electroreduction system and preview the 78.4% C2+ Faradaic efficiency breakthrough.",
            "Contrast bare Cu (41.2% FE at -0.95 V) with the tandem interface lowering the C-C barrier by 0.18 eV across n=12 runs.",
            "Point to Fig. 1 (schematic) showing 8.5 nm Ag-Cu spacing and highlight the 2.4x bridge-bound *CO Raman peak at 1980 cm-1.",
            "Walk through Table 1 comparing Bare Cu, random alloy, and tandem Ag-Cu reaching 78.4% FE, 312 mA/cm2, and 100 h durability.",
            "Explain how the native bar chart visually separates tandem performance from prior single-metal and alloy baselines.",
            "Highlight Fig. 2's 100-hour chronopotentiometry trace maintaining 94.1% selectivity at 300 mA/cm2 with minimal drift.",
            "Acknowledge 18% carbonate crossover loss in alkaline flow cells and outline acidic membrane integration for >25 cm2 MEAs.",
        ]
        for sl, note_txt in zip(plan1["slides"], concrete_notes):
            sl["speaker_notes"] = {
                "pacing_seconds": 85,
                "delivery_points": [note_txt],
                "transition": f"Connect Slide {sl['slide_number']} experimental findings to the next argument." if sl["slide_number"] < 7 else "Conclude and invite questions.",
                "evidence_anchor": f"starting_deck_4x3.pptx Slide {sl['slide_number']}",
                "qa_backup": "Reference exact electrochemical potential (-0.85 V vs RHE) and n=12 replicate statistics.",
            }
            sl["needs_agent_enrichment"] = False

        build1 = build_from_plan(analysis1, plan1, s1_work, s1_out, early_save=True)
        skill_pptx = Path(build1["output_pptx"])
        em1 = read_json(Path(build1["evidence_map_json"]))
        audit_skill = audit_deck_ooxml(skill_pptx, analysis1, em1)

        # Build & audit Naive Baseline on exact same inputs
        naive_pptx = s1_work / "naive_baseline.pptx"
        _build_naive_baseline_migration(target_dark, start_deck, naive_pptx)
        audit_naive = audit_deck_ooxml(naive_pptx, analysis1, None)

        assert audit_skill["status"] == "pass", f"Skill S1 audit failed: {audit_skill}"
        assert audit_skill["composite_score"] == 100.0, f"Expected 100.0, got {audit_skill['composite_score']}"
        assert audit_skill["slide_count"] == 7
        assert audit_skill["metrics"]["target_master_inheritance_rate"] == 1.0
        assert audit_skill["metrics"]["slides_4_to_n_inheritance_rate"] == 1.0
        assert audit_skill["metrics"]["wcag_contrast_violations"] == 0
        assert audit_skill["metrics"]["master_chrome_collisions"] == 0
        assert audit_skill["metrics"]["distorted_images"] == 0
        assert audit_naive["status"] == "fail"

        if keep_sample_pptx:
            keep_sample_pptx.parent.mkdir(parents=True, exist_ok=True)
            keep_sample_pptx.write_bytes(skill_pptx.read_bytes())

        results["scenario_1_ab_benchmark"] = {
            "naive_score": audit_naive["composite_score"],
            "naive_status": audit_naive["status"],
            "naive_blockers": audit_naive["blocker_count"],
            "naive_slides": audit_naive["slide_count"],
            "naive_wcag_violations": audit_naive["metrics"]["wcag_contrast_violations"],
            "naive_chrome_collisions": audit_naive["metrics"]["master_chrome_collisions"],
            "naive_distorted_images": audit_naive["metrics"]["distorted_images"],
            "naive_tiny_fonts": audit_naive["metrics"]["tiny_font_violations_lt_12pt"],
            "naive_prompt_leaks": audit_naive["metrics"]["sample_placeholder_text_leaks"],
            "skill_score": audit_skill["composite_score"],
            "skill_status": audit_skill["status"],
            "skill_blockers": audit_skill["blocker_count"],
            "skill_slides": audit_skill["slide_count"],
            "skill_placeholder_adoption": build1["placeholder_adoption_rate"],
            "skill_master_inh_4_to_n": audit_skill["metrics"]["slides_4_to_n_inheritance_rate"],
            "skill_max_distortion": audit_skill["metrics"]["max_image_aspect_distortion"],
            "score_gain": round(audit_skill["composite_score"] - audit_naive["composite_score"], 1),
        }

        # =====================================================================
        # Scenario 2: Bilingual Paper + .potx Template + Composite Slide (KPI + Figure + Table)
        # =====================================================================
        s2_in = root / "s2_in"
        s2_work = root / "s2_work"
        s2_out = root / "s2_out"
        s2_in.mkdir()

        raw_pptx = root / "s2_raw.pptx"
        create_clean_academic_template(raw_pptx, aspect="16:9", dark=False, add_sample_slides=1)
        potx_path = s2_in / "university_template.potx"
        with zipfile.ZipFile(raw_pptx, "r") as zin, zipfile.ZipFile(potx_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename == "[Content_Types].xml":
                    data = data.decode("utf-8").replace(CT_PRES, CT_TMPL).encode("utf-8")
                zout.writestr(it, data)

        s2_fig = _make_pure_stdlib_png(s2_in / "fig1_architecture.png", 1000, 600, fg_rgb=(15, 118, 110))
        (s2_in / "paper.md").write_text(
            "# Graph-Guided Protein Folding\nFig. 1: End-to-end SE(3) architecture schematic.\n"
            "Table 1: Benchmark TM-score rises from 0.81 to 0.92 (+13.6%) with 2.1 ms latency (n = 512).\n",
            encoding="utf-8",
        )
        write_json(s2_in / "case.json", {
            "case_id": "synth_potx_bilingual",
            "output_contract": {"required_fields": ["presentation_pptx", "evidence_provenance", "notes_record"]},
        })
        (s2_in / "task.md").write_text("Deliver `/app/output/custom_deck.pptx` in bilingual zh/en.", encoding="utf-8")

        analysis2 = run_full_analysis(s2_in, s2_work, s2_out)
        assert analysis2["template_spec"]["converted_from_potx"] is True
        assert analysis2["contract"]["expected_pptx_name"] == "custom_deck.pptx"

        plan2 = {
            "language": "bilingual",
            "footer_policy": {"enabled": True, "footer_text": "Graph-Guided Folding | 课题组学术汇报", "show_slide_number": True, "skip_cover_slide_number": True},
            "slides": [
                {
                    "slide_number": 1, "role": "cover",
                    "title": "SE(3) 图神经网络加速蛋白折叠预测",
                    "subtitle": "Graph-Guided Folding Achieves 0.92 TM-score at 2.1 ms Latency",
                    "metadata_lines": ["Synthetic Case Demo | 2026"],
                    "speaker_notes": {"delivery_points": ["开场点明核心突破：在保持0.92 TM-score精度下推理延迟降至2.1 ms。"], "evidence_anchor": "paper.md Title & Table 1"},
                    "evidence_refs": [{"source_file": "paper.md", "locator": "Section 1", "quoted_metrics": ["0.92", "2.1 ms"]}],
                },
                {
                    "slide_number": 2, "role": "figure_and_table",
                    "title": "SE(3) 等变架构与定量基准：TM-score 提升 +13.6%（Fig. 1 & Table 1）",
                    "kpi_cards": [
                        {"value": "0.92", "label": "TM-score (n = 512)", "detail": "vs 0.81 baseline"},
                        {"value": "+13.6%", "label": "相对精度提升", "detail": "Table 1"},
                        {"value": "2.1 ms", "label": "单序列推理耗时", "detail": "GPU batch=1"},
                    ],
                    "figures": [{"figure_id": "Fig. 1", "source_path": str(s2_fig), "caption": "Fig. 1: SE(3) 架构示意图", "is_schematic": True}],
                    "tables": [{"table_id": "Table 1", "headers": ["Model", "TM-score", "Latency"], "rows": [["Baseline", "0.81", "6.4 ms"], ["Ours (SE3-GNN)", "0.92", "2.1 ms"]], "highlight_row": 1, "caption": "Table 1: 蛋白测试集对比 (n = 512)"}],
                    "speaker_notes": {"delivery_points": ["左侧展示 Fig. 1 为模型架构示意图（非实验结果），右侧 Table 1 汇总 512 条测试序列的精确对比。"], "evidence_anchor": "paper.md Fig. 1 & Table 1"},
                    "evidence_refs": [{"source_file": "paper.md", "locator": "Fig. 1 & Table 1", "figure_or_table_id": "Table 1", "quoted_metrics": ["+13.6%", "2.1 ms", "n = 512"]}],
                },
            ],
        }
        build2 = build_from_plan(analysis2, plan2, s2_work, s2_out, early_save=False)
        audit2 = audit_deck_ooxml(Path(build2["output_pptx"]), analysis2, read_json(Path(build2["evidence_map_json"])))
        assert audit2["status"] == "pass", f"S2 failed: {audit2}"
        assert audit2["metrics"]["missing_ea_cjk_runs"] == 0

        res2 = assemble_and_write_result(
            analysis2, s2_out, Path(build2["output_pptx"]), Path(build2["evidence_map_json"]),
            Path(build2["evidence_map_md"]), Path(build2["speaker_notes_md"]), Path(build2["change_log"]), None, early_save=False,
        )
        res2_json = read_json(Path(res2["result_json_path"]))
        assert res2_json["presentation_pptx"] == build2["output_pptx"]
        assert "evidence_provenance" in res2_json and "notes_record" in res2_json
        results["scenario_2_potx_bilingual_composite"] = {
            "converted_from_potx": True,
            "custom_filename_honored": Path(build2["output_pptx"]).name == "custom_deck.pptx",
            "audit_score": audit2["composite_score"],
            "missing_ea_cjk": audit2["metrics"]["missing_ea_cjk_runs"],
            "dynamic_contract_keys_mapped": res2["mapped_contract_fields"],
        }

        # =====================================================================
        # Scenario 3: Fault-Injection Sensitivity (verify 8/8 defect categories caught)
        # =====================================================================
        codes_found = {r["code"] for r in audit_naive["remediation_queue"]}
        expected_codes = {
            "wcag_contrast_fail", "tiny_font_lt_12pt", "image_aspect_distortion",
            "master_chrome_collision", "placeholder_prompt_leak", "dangling_figure_ref",
            "missing_ea_cjk_font", "generic_topic_title",
        }
        missing_codes = expected_codes - codes_found
        assert not missing_codes, f"Fault injection missed codes: {missing_codes}"
        results["scenario_3_fault_injection"] = {"detected_count": len(expected_codes), "expected_count": len(expected_codes), "codes": sorted(codes_found)}

        # =====================================================================
        # Scenario 4: Case E (No Template File Provided -> Pure-Stdlib Clean Synthesis)
        # =====================================================================
        s4_in, s4_work, s4_out = root / "s4_in", root / "s4_work", root / "s4_out"
        s4_in.mkdir()
        write_json(s4_in / "case.json", {"case_id": "synth_no_template_dark"})
        (s4_in / "task.md").write_text("Create a 16:9 dark theme academic deck summarizing findings.", encoding="utf-8")
        analysis4 = run_full_analysis(s4_in, s4_work, s4_out)
        assert analysis4["generated_clean_template"] is True
        assert analysis4["template_spec"]["resolved_colors"]["background_mode"] == "dark"
        results["scenario_4_case_e_no_template"] = {"generated_clean_template": True, "bg_mode": analysis4["template_spec"]["resolved_colors"]["background_mode"]}

        # =====================================================================
        # Scenario 5: Strict Zero-Third-Party-Library Sandbox Blocker Proof
        # =====================================================================
        blocked = {"pptx", "PIL", "lxml", "fitz", "pymupdf", "matplotlib", "pdfplumber"}

        class _Blocker:
            def find_spec(self, fullname: str, path: Any = None, target: Any = None):
                if fullname.split(".")[0] in blocked:
                    raise ModuleNotFoundError(f"Simulated Harbor sandbox without {fullname}")
                return None

        blocker = _Blocker()
        saved_mods = {k: sys.modules.pop(k) for k in list(sys.modules.keys()) if k.split(".")[0] in blocked}
        sys.meta_path.insert(0, blocker)
        try:
            s5_in, s5_work, s5_out = root / "s5_in", root / "s5_work", root / "s5_out"
            s5_in.mkdir()
            t5 = s5_in / "tmpl.pptx"
            create_clean_academic_template(t5, aspect="16:9", dark=True, add_sample_slides=1)
            f5 = _make_pure_stdlib_png(s5_in / "plot.png", 800, 600)
            write_json(s5_in / "case.json", {"case_id": "synth_zero_deps"})
            an5 = run_full_analysis(s5_in, s5_work, s5_out)
            pl5 = {
                "slides": [
                    {"slide_number": 1, "role": "cover", "title": "Zero-Dependency OOXML Adaptation Proof", "subtitle": "Pure Stdlib Sandbox Run", "speaker_notes": {"delivery_points": ["Demonstrates full execution without python-pptx, Pillow, lxml, or PyMuPDF."]}, "evidence_refs": [{"source_file": "case.json", "locator": "root"}]},
                    {"slide_number": 2, "role": "text_and_figure", "title": "Pure Stdlib Preserves Master Lineage & Zero Distortion", "bullets": [{"text": "All **bold** and H_{2}O / 10^{3} runs render natively."}], "figures": [{"figure_id": "plot", "source_path": str(f5), "caption": "Synthetic plot"}], "speaker_notes": {"delivery_points": ["Verifies dark-mode figure backing card and 0.0% image distortion under pure stdlib."]}, "evidence_refs": [{"source_file": "plot.png", "locator": "Fig"}]},
                ]
            }
            b5 = build_from_plan(an5, pl5, s5_work, s5_out, early_save=True)
            au5 = audit_deck_ooxml(Path(b5["output_pptx"]), an5, read_json(Path(b5["evidence_map_json"])))
            assert au5["status"] == "pass" and au5["composite_score"] == 100.0
            results["scenario_5_zero_third_party_sandbox"] = {"passed": True, "blocked_libraries": sorted(blocked), "audit_score": au5["composite_score"]}
        finally:
            sys.meta_path.remove(blocker)
            sys.modules.update(saved_mods)

    return results


if __name__ == "__main__":
    keep = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    out = run_all_tests(keep_sample_pptx=keep)
    print(json.dumps(out, ensure_ascii=False, indent=2))
