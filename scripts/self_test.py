#!/usr/bin/env python3
"""Comprehensive offline self-test and fair Naive-vs-Skill benchmark for `academic-ppt-template-adapter`.

Creates ALL binary test fixtures (4:3 legacy deck, 16:9 dark target template with master chrome,
.potx conference template with sample slides, multi-page scientific PDF with embedded plots)
inside an ephemeral TemporaryDirectory so zero binary files ever enter the Skill submission.

Tests 4 scenarios:
  1. Cross-ratio Light (4:3) -> Dark (16:9) 7-slide Deck Migration + Fair A/B Baseline vs Skill comparison
  2. Multi-page Scientific PDF -> .potx Template Adaptation with dynamic Harbor output_contract verification
  3. 7-Defect Injection Audit Sensitivity Test (verifies auditor catches every failure mode)
  4. Render Verification Pipeline Test (real soffice if installed, plus synthetic PDF fallback parity check)
"""

from __future__ import annotations

import json
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import in_to_emu, read_json, write_json
from scripts.adapt_and_build_deck import build_adapted_deck
from scripts.audit_consistency_and_evidence import audit_deck
from scripts.extract_deck_and_sources import extract_pdf_paper, extract_starting_deck
from scripts.inspect_case_and_env import classify_input_assets, discover_installed_fonts, extract_constraints_and_contract, probe_cli_tools, probe_python_packages
from scripts.inspect_template_ooxml import compute_migration_diff, inspect_presentation_template
from scripts.package_result import assemble_result
from scripts.plan_template_adaptation import draft_plan_from_starting_deck, solve_and_preflight_plan
from scripts.render_and_verify import verify_export_rendering

from PIL import Image, ImageDraw  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.chart.data import CategoryChartData  # type: ignore
from pptx.dml.color import RGBColor  # type: ignore
from pptx.enum.chart import XL_CHART_TYPE  # type: ignore
from pptx.enum.shapes import MSO_SHAPE  # type: ignore
from pptx.oxml.ns import qn  # type: ignore
from pptx.oxml.xmlchemy import OxmlElement  # type: ignore
from pptx.util import Inches, Pt  # type: ignore


def _make_scientific_plot_png(path: Path, width: int = 1200, height: int = 750, pad_margin: int = 70, title: str = "Fig. 1 Performance") -> Path:
    im = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(im)
    x0, y0 = pad_margin + 70, pad_margin + 50
    x1, y1 = width - pad_margin - 40, height - pad_margin - 60
    draw.rectangle([x0, y0, x1, y1], outline=(30, 41, 59), width=3)
    bars = [0.42, 0.64, 0.78, 0.94]
    colors = [(100, 116, 139), (59, 130, 246), (14, 165, 233), (16, 185, 129)]
    bw = (x1 - x0) // (len(bars) * 2 + 1)
    for i, (val, col) in enumerate(zip(bars, colors)):
        bx0 = x0 + bw + i * bw * 2
        bx1 = bx0 + bw
        by0 = int(y1 - val * (y1 - y0 - 20))
        draw.rectangle([bx0, by0, bx1, y1 - 2], fill=col, outline=(15, 23, 42), width=2)
    draw.text((x0 + 10, pad_margin + 12), title, fill=(15, 23, 42))
    draw.text((x0 + 10, y1 + 14), "Baseline   Method A   Method B   Proposed (94.2%)", fill=(30, 41, 59))
    im.save(path, format="PNG")
    return path


def _set_slide_master_bg(master: Any, hex_rgb: str) -> None:
    cSld = master._element.find(qn("p:cSld"))
    existing = cSld.find(qn("p:bg"))
    if existing is not None:
        cSld.remove(existing)
    bg = OxmlElement("p:bg")
    bgPr = OxmlElement("p:bgPr")
    solidFill = OxmlElement("a:solidFill")
    srgbClr = OxmlElement("a:srgbClr")
    srgbClr.set("val", hex_rgb)
    solidFill.append(srgbClr)
    bgPr.append(solidFill)
    bg.append(bgPr)
    cSld.insert(0, bg)


def _add_master_chrome_rect(
    master: Any,
    shape_id: int,
    name: str,
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    fill_hex: str,
    label: str = "",
) -> None:
    """Insert a genuine OOXML non-placeholder <p:sp> shape into slideMaster spTree."""
    from lxml import etree  # type: ignore

    spTree = master._element.find(qn("p:cSld")).find(qn("p:spTree"))
    sp_xml = (
        f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{in_to_emu(left_in)}" y="{in_to_emu(top_in)}"/>'
        f'<a:ext cx="{in_to_emu(w_in)}" cy="{in_to_emu(h_in)}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        f'<a:ln><a:noFill/></a:ln></p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/>'
        f'<a:t>{label}</a:t></a:r></a:p></p:txBody></p:sp>'
    )
    spTree.append(etree.fromstring(sp_xml))


def _create_dark_16x9_template(path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    master = prs.slide_masters[0]
    _set_slide_master_bg(master, "0F172A")  # Dark navy background

    # Add non-placeholder master chrome: top accent bar + upper-right university logo badge
    _add_master_chrome_rect(master, 901, "MasterTopAccentBar", 0.0, 0.0, 13.333, 0.18, "38BDF8")
    _add_master_chrome_rect(master, 902, "MasterUniversityLogo", 11.55, 0.24, 1.45, 0.55, "1E3A8A", "LAB LOGO")

    # Add 2 template sample slides (must be cleanly removed by our adapter!)
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "TEMPLATE SAMPLE COVER - DELETE ME"
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "TEMPLATE SAMPLE CONTENT - DELETE ME"

    prs.save(str(path))
    return path


def _create_potx_light_template(path: Path) -> Path:
    tmp_pptx = path.with_suffix(".tmp.pptx")
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    master = prs.slide_masters[0]
    _set_slide_master_bg(master, "F8FAFC")
    _add_master_chrome_rect(master, 903, "ConferenceHeaderStripe", 0.0, 0.0, 13.333, 0.14, "1D4ED8")

    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "SAMPLE POTX SLIDE"
    prs.save(str(tmp_pptx))

    # Repack as genuine .potx content type!
    with zipfile.ZipFile(tmp_pptx, "r") as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                txt = data.decode("utf-8").replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                )
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    tmp_pptx.unlink()
    return path


def _create_legacy_4x3_deck(path: Path, plot1: Path, plot2: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(7.5)

    # Slide 1: Cover
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Catalytic CO2 Hydrogenation over Cu-ZnO Interfaces"
    s1.placeholders[1].text = "Dr. Lin Chen et al. | Dept. of Chemical Engineering | 2026"
    s1.notes_slide.notes_text_frame.text = "Introduce team motivation and industrial decarbonization context."

    # Slide 2: Research Question (EN + ZH bilingual terms)
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Research Question & 关键科学问题"
    tf = s2.placeholders[1].text_frame
    tf.text = "Conventional Cu/ZnO/Al2O3 catalysts lose 28.4% selectivity above 280 °C."
    for b in [
        "Active interface sintering degrades methanol selectivity under 5.0 MPa pressure.",
        "目标：量化 Cu-ZnO 界面氧空位（oxygen vacancy）对反应路径的调控作用。",
        "Hypothesis: Atomic-layer ZrO2 confinement stabilizes active sites over 120 h.",
    ]:
        p = tf.add_paragraph()
        p.text = b
    s2.notes_slide.notes_text_frame.text = "Highlight why thermal stability at 280 °C is the bottleneck."

    # Slide 3: Methodology (with deliberate overflowing verbose bullets)
    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = "Operando Characterization & DFT Workflow"
    tf = s3.placeholders[1].text_frame
    tf.text = "Operando XANES/EXAFS collected at 240–300 °C under 5.0 MPa H2/CO2 = 3:1 (n = 12 runs)."
    for b in [
        "Spin-polarized PBE+U DFT slab models compute activation barriers for formate vs RWGS pathways.",
        "Microkinetic modeling integrates adsorption enthalpies with reactor conversion profiles.",
        "All catalysts tested in fixed-bed quartz reactor with GC-TCD/FID calibration (±0.4% error).",
    ]:
        p = tf.add_paragraph()
        p.text = b
    s3.notes_slide.notes_text_frame.text = "Explain how operando spectroscopy anchors the DFT slab geometry."

    # Slide 4: Experimental Figure (DELIBERATELY pre-stretched 1.48x & NO speaker notes!)
    s4 = prs.slides.add_slide(prs.slide_layouts[5])
    s4.shapes.title.text = "Fig. 1: Selectivity & Activity Benchmark"
    # Pre-stretched distorted placement in legacy deck!
    s4.shapes.add_picture(str(plot1), Inches(0.6), Inches(1.6), width=Inches(8.8), height=Inches(3.7))
    tb = s4.shapes.add_textbox(Inches(0.6), Inches(5.5), Inches(8.8), Inches(1.4))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Fig. 1 demonstrates 94.2% methanol selectivity (p < 0.001, n = 12) versus 68.5% baseline."
    r.font.size = Pt(10)  # Deliberately tiny in legacy deck

    # Slide 5: Multi-Figure Comparison (NO speaker notes!)
    s5 = prs.slides.add_slide(prs.slide_layouts[5])
    s5.shapes.title.text = "Fig. 1 & Fig. 2: Stability Across 120 h TOS"
    s5.shapes.add_picture(str(plot1), Inches(0.5), Inches(1.8), width=Inches(4.3), height=Inches(2.8))
    s5.shapes.add_picture(str(plot2), Inches(5.1), Inches(1.8), width=Inches(4.3), height=Inches(2.8))

    # Slide 6: Native Table (NO speaker notes!)
    s6 = prs.slides.add_slide(prs.slide_layouts[5])
    s6.shapes.title.text = "Table 1: Catalytic Performance Summary"
    tbl = s6.shapes.add_table(4, 4, Inches(0.6), Inches(1.8), Inches(8.8), Inches(3.2)).table
    rows = [
        ["Catalyst", "Conv. (%)", "MeOH Sel. (%)", "120 h Retention (%)"],
        ["Cu/ZnO Baseline", "14.2 ± 0.4", "68.5 ± 0.8", "71.6"],
        ["Cu/ZnO/Al2O3", "18.6 ± 0.5", "79.1 ± 0.6", "82.4"],
        ["Cu-ZnO@ZrO2 (Ours)", "24.8 ± 0.3", "94.2 ± 0.4", "97.8"],
    ]
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            tbl.cell(ri, ci).text = val

    # Slide 7: Native Chart + Limitations (NO speaker notes!)
    s7 = prs.slides.add_slide(prs.slide_layouts[5])
    s7.shapes.title.text = "Selectivity Progression & Limitations"
    cd = CategoryChartData()
    cd.categories = ["240 °C", "260 °C", "280 °C", "300 °C"]
    cd.add_series("Baseline", (76.0, 72.4, 68.5, 61.2))
    cd.add_series("Cu-ZnO@ZrO2", (96.1, 95.4, 94.2, 91.8))
    s7.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(1.7), Inches(8.6), Inches(4.5), cd)

    prs.save(str(path))
    return path


def _build_naive_baseline_migration(template_path: Path, start_deck_path: Path, out_path: Path) -> Path:
    """Realistic Naive Baseline Agent: copies content onto dark 16:9 template WITHOUT Skill rules.

    Exhibits the classic failure modes called out in ppt-710fbc72/task.md:
    - Keeps dark black text (#111827) on dark navy template background (#0F172A) -> WCAG fail!
    - Stretches pictures into raw fixed boxes -> distortion > 30%!
    - Collides with master corner logo!
    - Shrinks overflowing text to 9pt instead of using typography ladder!
    - Leaves template sample slides OR skips slides 4..7 footers/notes/formatting!
    """
    src = Presentation(str(start_deck_path))
    dst = Presentation(str(template_path))
    # Naive agent uses Blank layout and slaps floating textboxes without removing sample slides cleanly or inverting colors
    blank_layout = dst.slide_layouts[6] if len(dst.slide_layouts) > 6 else dst.slide_layouts[-1]

    for idx, s in enumerate(src.slides, start=1):
        ns = dst.slides.add_slide(blank_layout)
        # Naive title collides with master logo on right + uses black text on dark background!
        tb = ns.shapes.add_textbox(Inches(0.3), Inches(0.15), Inches(12.8), Inches(0.75))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = (s.shapes.title.text if s.shapes.title else f"Slide {idx}")
        r.font.size = Pt(24)
        r.font.color.rgb = RGBColor(17, 24, 39)  # Black text on dark navy!

        body_lines = []
        for shp in s.shapes:
            if shp.has_text_frame and shp != s.shapes.title:
                t = shp.text_frame.text.strip()
                if t:
                    body_lines.append(t)
            if shp.shape_type == 13:  # PICTURE
                # Naive stretched placement!
                import io
                ns.shapes.add_picture(io.BytesIO(shp.image.blob), Inches(0.5), Inches(1.5), width=Inches(12.2), height=Inches(3.2))
        if body_lines:
            btb = ns.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(12.0), Inches(5.0))
            bp = btb.text_frame.paragraphs[0]
            br = bp.add_run()
            br.text = "\n".join(body_lines)
            br.font.size = Pt(9.5 if idx >= 3 else 14)  # Crushed font!
            br.font.color.rgb = RGBColor(30, 30, 30)  # Dark on dark!

    dst.save(str(out_path))
    return out_path


def _create_synthetic_paper_pdf(pdf_path: Path, plot1: Path, plot2: Path) -> Path:
    try:
        import pymupdf as fitz  # type: ignore
    except Exception:
        import fitz  # type: ignore

    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((50, 60), "Atomic-Layer ZrO2 Confinement for Stable CO2 Hydrogenation", fontsize=16)
    p1.insert_text((50, 95), "Abstract: We report a Cu-ZnO@ZrO2 catalyst achieving 94.2% methanol selectivity", fontsize=11)
    p1.insert_text((50, 115), "at 280 C and 5.0 MPa (n = 12, p < 0.001) with 97.8% retention over 120 h.", fontsize=11)
    p1.insert_text((50, 150), "1. Introduction: Conventional Cu/ZnO/Al2O3 drops to 68.5% selectivity at 280 C.", fontsize=11)
    p1.insert_text((50, 175), "Table 1: Performance summary across three catalyst formulations (Conv 24.8%, Sel 94.2%).", fontsize=11)

    p2 = doc.new_page(width=595, height=842)
    p2.insert_text((50, 50), "2. Experimental Results", fontsize=14)
    p2.insert_image(fitz.Rect(60, 80, 535, 380), filename=str(plot1))
    p2.insert_text((60, 400), "Fig. 1: Methanol selectivity benchmark across catalysts (94.2% vs 68.5%, n = 12).", fontsize=11)
    p2.insert_image(fitz.Rect(60, 440, 535, 740), filename=str(plot2))
    p2.insert_text((60, 760), "Fig. 2: Long-term 120 h stability retention (97.8% vs 71.6% baseline).", fontsize=11)

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


def _create_defect_injected_deck(target_template: Path, plot1: Path, out_path: Path) -> Path:
    """Inject 7 distinct failure modes to prove auditor sensitivity."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    # Defect 1: Uses default master/layout names unrelated to a custom layout check if needed,
    # plus dark background with black text (Defect 2: WCAG contrast fail)
    _set_slide_master_bg(prs.slide_masters[0], "0F172A")

    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Broken Slide with Dangling Fig. 9 Reference"
    # Defect 2: dark text on dark bg + Defect 3: crushed 8pt font + Defect 4: leftover sample text
    tf = s1.placeholders[1].text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "Click to add text. See Fig. 9 for unverified numbers (999.9%)."
    r.font.size = Pt(8.0)
    r.font.color.rgb = RGBColor(15, 23, 42)
    # Defect 5: Stretched 1.6x image + Defect 6: collides with upper-right logo & overlaps body!
    s1.shapes.add_picture(str(plot1), Inches(1.5), Inches(0.2), width=Inches(11.6), height=Inches(4.2))
    # Defect 7: Out-of-bounds shape
    oob = s1.shapes.add_textbox(Inches(12.5), Inches(6.9), Inches(2.5), Inches(1.2))
    oob.text_frame.text = "Overflowing past right/bottom edge"

    prs.save(str(out_path))
    return out_path


def run_all_tests() -> Dict[str, Any]:
    with tempfile.TemporaryDirectory(prefix="ppt_adapter_selftest_") as tmp_str:
        root = Path(tmp_str)
        work = root / "work"
        out1 = root / "output_s1"
        out2 = root / "output_s2"
        in1 = root / "input_s1"
        in2 = root / "input_s2"
        for d in (work, out1, out2, in1, in2):
            d.mkdir(parents=True, exist_ok=True)

        plot1 = _make_scientific_plot_png(root / "plot1.png", title="Fig. 1: Methanol Selectivity (%)")
        plot2 = _make_scientific_plot_png(root / "plot2.png", title="Fig. 2: 120 h Stability Retention (%)")

        # ---------- SCENARIO 1: Cross-Ratio 4:3 Light -> 16:9 Dark Deck Migration + A/B ----------
        dark_tpl = _create_dark_16x9_template(in1 / "target_conference_dark_template.pptx")
        legacy_deck = _create_legacy_4x3_deck(in1 / "starting_legacy_4x3_deck.pptx", plot1, plot2)
        case1 = {
            "case_id": "selftest-s1-migrate-4x3-to-dark-16x9",
            "audience": "International Catalysis Conference",
            "duration_minutes": 10,
            "slide_count": 7,
            "output_contract": {
                "required_fields": ["case_id", "status", "editable_presentation", "evidence_map", "render_record", "change_records"],
                "files": ["adapted_catalysis_talk.pptx", "adapted_catalysis_talk.pdf"],
            },
        }
        write_json(in1 / "case.json", case1)
        (in1 / "task.md").write_text("Migrate starting 4:3 deck into target dark 16:9 template.", encoding="utf-8")

        py_pkgs = probe_python_packages()
        cli_tools = probe_cli_tools()
        fonts = discover_installed_fonts(cli_tools)
        assets1 = classify_input_assets(in1, case1)
        contract1 = extract_constraints_and_contract(case1, (in1 / "task.md").read_text(encoding="utf-8"))
        assert assets1["mode"] == "migrate_deck", f"Expected migrate_deck, got {assets1['mode']}"
        assert Path(assets1["target_template"]).name == dark_tpl.name
        assert Path(assets1["starting_deck"]).name == legacy_deck.name

        env_rep1 = {
            "runtime": {"python_version": sys.version.split()[0], "output_dir": str(out1)},
            "contract": contract1,
            "assets": assets1,
            "python_packages": py_pkgs,
            "cli_tools": cli_tools,
            "fonts": fonts,
        }
        installed_idx = {k.lower(): (v[0] if v else k) for k, v in fonts["families"].items()}
        t_spec1 = inspect_presentation_template(dark_tpl, work / "s1_t", installed_idx)
        s_spec1 = inspect_presentation_template(legacy_deck, work / "s1_s", installed_idx)
        diff1 = compute_migration_diff(t_spec1, s_spec1)
        tspec_payload1 = {"target_template": t_spec1, "starting_deck_template": s_spec1, "migration_diff": diff1}

        assert t_spec1["resolved_colors"]["background_mode"] == "dark", "Dark template must be detected as dark"
        assert diff1["background_polarity_flip"] is True, "Polarity flip light->dark must be detected"

        start_ext1 = extract_starting_deck(legacy_deck, work / "s1_media")
        assert start_ext1["pre_adaptation_defects"]["stretched_images"] >= 1, "Legacy stretched image should be detected"
        assert start_ext1["pre_adaptation_defects"]["tiny_font_runs_lt_12pt"] >= 1, "Legacy tiny font should be detected"
        inv1 = {
            "starting_deck": start_ext1,
            "pdfs": [],
            "text_docs": [],
            "standalone_images": [],
            "catalog": {
                "known_figure_ids": sorted({r for sl in start_ext1["slides"] for r in sl["figure_refs"]} | {im["figure_id"] for sl in start_ext1["slides"] for im in sl["images"]}),
                "known_table_ids": sorted({r for sl in start_ext1["slides"] for r in sl["table_refs"]} | {tb["table_id"] for sl in start_ext1["slides"] for tb in sl["tables"]}),
                "known_metrics": sorted({m for sl in start_ext1["slides"] for m in sl["metrics"]}),
            },
        }

        draft_plan1 = draft_plan_from_starting_deck(env_rep1, tspec_payload1, inv1)
        solved_plan1, preflight1 = solve_and_preflight_plan(draft_plan1, tspec_payload1)
        assert preflight1["wcag_pass"] is True, f"Dark theme contrast must pass WCAG: {preflight1['wcag_contrast_checks']}"

        build_res1 = build_adapted_deck(solved_plan1, tspec_payload1, work / "s1_build")
        skill_pptx1 = Path(build_res1["output_pptx"])
        skill_audit1 = audit_deck(skill_pptx1, tspec_payload1, inv1, read_json(build_res1["evidence_map"]))

        # Run Naive Baseline on exact same input + template and audit with SAME auditor!
        naive_pptx1 = _build_naive_baseline_migration(dark_tpl, legacy_deck, root / "naive_s1.pptx")
        naive_audit1 = audit_deck(naive_pptx1, tspec_payload1, inv1)

        assert skill_audit1["composite_score"] >= 92.0, f"Skill audit score too low: {skill_audit1['composite_score']}"
        assert skill_audit1["composite_score"] > naive_audit1["composite_score"] + 25.0, (
            f"Skill ({skill_audit1['composite_score']}) must strongly beat Naive ({naive_audit1['composite_score']})"
        )
        assert skill_audit1["metrics"]["target_master_inheritance_rate"] == 1.0
        assert skill_audit1["metrics"]["slides_4_to_n_inheritance_rate"] == 1.0
        assert skill_audit1["metrics"]["wcag_contrast_violations"] == 0
        assert skill_audit1["metrics"]["distorted_images"] == 0
        assert skill_audit1["metrics"]["master_chrome_collisions"] == 0
        assert skill_audit1["metrics"]["missing_cjk_ea_font_runs"] == 0
        assert skill_audit1["metrics"]["sample_placeholder_text_leaks"] == 0

        # Package Scenario 1 result.json and verify dynamic output_contract keys
        audit1_path = write_json(work / "s1_audit.json", skill_audit1)
        render1 = verify_export_rendering(skill_pptx1, out1 / "adapted_catalysis_talk.pdf", out1 / "previews")
        render1_path = write_json(work / "s1_render.json", render1)
        pkg1 = assemble_result(
            output_dir=out1,
            env_report=env_rep1,
            template_spec=tspec_payload1,
            evidence_map=read_json(build_res1["evidence_map"]),
            change_log=read_json(build_res1["change_log"]),
            consistency_audit=skill_audit1,
            render_verification=render1,
            pptx_path=skill_pptx1,
            evidence_map_path=Path(build_res1["evidence_map"]),
            change_log_path=Path(build_res1["change_log"]),
            audit_path=audit1_path,
            render_path=render1_path,
        )
        res1_data = read_json(pkg1["result_json_path"])
        for req_k in case1["output_contract"]["required_fields"]:
            assert req_k in res1_data and res1_data[req_k] is not None, f"Missing contract key {req_k}"

        # ---------- SCENARIO 2: Scientific PDF -> .potx Template Adaptation ----------
        potx_tpl = _create_potx_light_template(in2 / "conference_template.potx")
        paper_pdf = _create_synthetic_paper_pdf(in2 / "catalysis_paper.pdf", plot1, plot2)
        t_spec2 = inspect_presentation_template(potx_tpl, work / "s2_t", installed_idx)
        assert t_spec2["converted_from_potx"] is True, ".potx must be detected and converted"
        assert t_spec2["existing_sample_slide_count"] == 1

        pdf_ext = extract_pdf_paper(paper_pdf, work / "s2_pdf_figs")
        assert len(pdf_ext["extracted_figures"]) >= 2, f"Expected >=2 figures from PDF, got {len(pdf_ext['extracted_figures'])}"

        tspec_payload2 = {"target_template": t_spec2, "starting_deck_template": None, "migration_diff": None}
        inv2 = {
            "starting_deck": None,
            "pdfs": [pdf_ext],
            "text_docs": [],
            "standalone_images": [],
            "catalog": {
                "known_figure_ids": sorted({c["id"] for c in pdf_ext["captions"] if c["kind"] == "figure"} | {f["figure_id"] for f in pdf_ext["extracted_figures"]}),
                "known_table_ids": sorted({c["id"] for c in pdf_ext["captions"] if c["kind"] == "table"}),
                "known_metrics": pdf_ext["metrics"],
            },
        }
        plan2_raw = {
            "plan_version": "1.0.0",
            "case_id": "selftest-s2-pdf-to-potx",
            "mode": "adapt_from_paper",
            "target_template_path": str(potx_tpl),
            "starting_deck_path": None,
            "output_pptx_path": str(out2 / "paper_adapted.pptx"),
            "language": "bilingual",
            "footer_policy": {"enabled": True, "footer_text": "ZrO2 Confinement Study", "show_slide_number": True, "skip_cover_slide_number": True},
            "slides": [
                {
                    "slide_number": 1,
                    "role": "cover",
                    "target_layout_index": t_spec2["recommended_layout_map"]["cover"],
                    "title": "Atomic-Layer ZrO2 Confinement for Stable CO2 Hydrogenation",
                    "subtitle": "Paper-to-Template Adaptation (POTX) · 中英双语学术汇报",
                    "speaker_notes": {"delivery_points": ["Open with industrial significance."], "evidence_anchor": "catalysis_paper.pdf p.1"},
                    "evidence_refs": [{"source_file": "catalysis_paper.pdf", "locator": "p.1 Title/Abstract", "quoted_metrics": ["94.2%", "280 C"]}],
                },
                {
                    "slide_number": 2,
                    "role": "text_and_figure",
                    "target_layout_index": t_spec2["recommended_layout_map"]["text_and_figure"],
                    "title": "Fig. 1 Confirms 94.2% Methanol Selectivity at 280 C",
                    "bullets": [
                        {"level": 0, "bold_prefix": "Selectivity Gain:", "text": "Reaches 94.2% vs 68.5% baseline (p < 0.001, n = 12)."},
                        {"level": 0, "bold_prefix": "稳定性提升：", "text": "120 h 持续反应后保留率仍达 97.8%。"},
                    ],
                    "figures": [
                        {
                            "figure_id": "Fig. 1",
                            "source_path": pdf_ext["extracted_figures"][0]["source_path"],
                            "caption": "Fig. 1: Methanol selectivity benchmark (n = 12).",
                            "source_citation": "catalysis_paper.pdf p.2",
                            "crop_mode": "safe_trim",
                            "is_schematic": False,
                        }
                    ],
                    "speaker_notes": {
                        "delivery_points": ["Explain why ZrO2 suppresses Cu sintering under 5.0 MPa."],
                        "transition": "Next compare long-term durability.",
                        "evidence_anchor": "catalysis_paper.pdf p.2 Fig. 1",
                        "qa_backup": "Error bars represent 1 SD across n = 12 replicates.",
                    },
                    "evidence_refs": [{"source_file": "catalysis_paper.pdf", "locator": "p.2 Fig. 1", "figure_or_table_id": "Fig. 1", "quoted_metrics": ["94.2%", "68.5%", "97.8%"]}],
                },
                {
                    "slide_number": 3,
                    "role": "multi_figure",
                    "target_layout_index": t_spec2["recommended_layout_map"]["multi_figure"],
                    "title": "Side-by-Side Comparison: Fig. 1 & Fig. 2",
                    "figures": [
                        {
                            "figure_id": "Fig. 1",
                            "source_path": pdf_ext["extracted_figures"][0]["source_path"],
                            "caption": "Fig. 1: Selectivity benchmark",
                            "source_citation": "p.2",
                            "crop_mode": "safe_trim",
                        },
                        {
                            "figure_id": "Fig. 2",
                            "source_path": pdf_ext["extracted_figures"][1]["source_path"],
                            "caption": "Fig. 2: 120 h stability retention (97.8%)",
                            "source_citation": "p.2",
                            "crop_mode": "safe_trim",
                        },
                    ],
                    "speaker_notes": {"delivery_points": ["Contrast initial selectivity with 120 h retention."], "evidence_anchor": "catalysis_paper.pdf p.2 Fig. 1-2"},
                    "evidence_refs": [{"source_file": "catalysis_paper.pdf", "locator": "p.2 Fig. 1-2", "figure_or_table_id": "Fig. 2"}],
                },
            ],
        }
        solved_plan2, _ = solve_and_preflight_plan(plan2_raw, tspec_payload2)
        build_res2 = build_adapted_deck(solved_plan2, tspec_payload2, work / "s2_build")
        audit2 = audit_deck(Path(build_res2["output_pptx"]), tspec_payload2, inv2, read_json(build_res2["evidence_map"]))
        assert audit2["status"] == "pass" and audit2["composite_score"] >= 95.0, f"POTX adaptation failed: {audit2}"
        assert audit2["slide_count"] == 3, "Sample slide in .potx was not removed cleanly"
        assert audit2["metrics"]["missing_cjk_ea_font_runs"] == 0

        # ---------- SCENARIO 3: 7-Defect Injection Auditor Sensitivity ----------
        broken_pptx = _create_defect_injected_deck(dark_tpl, plot1, root / "broken_defects.pptx")
        broken_audit = audit_deck(broken_pptx, tspec_payload1, inv1)
        bm = broken_audit["metrics"]
        assert broken_audit["status"] == "fail", "Broken deck must fail audit"
        assert bm["wcag_contrast_violations"] >= 1, "Auditor missed WCAG contrast failure"
        assert bm["tiny_font_violations_lt_12pt"] >= 1, "Auditor missed 8pt font violation"
        assert bm["distorted_images"] >= 1, "Auditor missed stretched image"
        assert bm["out_of_bounds_shapes"] >= 1, "Auditor missed out-of-bounds shape"
        assert bm["sample_placeholder_text_leaks"] >= 1, "Auditor missed sample placeholder leak"
        assert bm["dangling_figure_table_refs"] >= 1, "Auditor missed dangling Fig. 9 citation"
        assert bm["master_chrome_collisions"] >= 1, "Auditor missed master logo collision"

        # ---------- SCENARIO 4: Render Verifier Parity Check (with PDF->PNG->Contact Sheet) ----------
        # Create a 3-page synthetic PDF matching Scenario 2's 3-slide PPTX so PNG/contact-sheet/pixel QA is verified even without soffice
        try:
            import pymupdf as fitz  # type: ignore
        except Exception:
            import fitz  # type: ignore
        syn_pdf = out2 / "synthetic_export.pdf"
        sdoc = fitz.open()
        for sl_i, heading in enumerate(
            [
                "Atomic-Layer ZrO2 Confinement for Stable CO2 Hydrogenation",
                "Fig. 1 Confirms 94.2% Methanol Selectivity at 280 C",
                "Side-by-Side Comparison: Fig. 1 & Fig. 2",
            ],
            start=1,
        ):
            pg = sdoc.new_page(width=960, height=540)
            pg.insert_text((45, 55), heading, fontsize=20)
            if sl_i >= 2:
                pg.insert_image(fitz.Rect(460, 110, 900, 440), filename=str(plot1))
        sdoc.save(str(syn_pdf))
        sdoc.close()

        render_s4 = verify_export_rendering(
            Path(build_res2["output_pptx"]),
            syn_pdf,
            out2 / "previews_s4",
            dpi=120,
            existing_pdf=syn_pdf,
        )
        assert render_s4["slide_pdf_count_match"] is True
        assert render_s4["png_count"] == 3
        assert render_s4["contact_sheet"] and Path(render_s4["contact_sheet"]).is_file()
        assert len(render_s4["blank_slide_alerts"]) == 0

        return {
            "all_tests_passed": True,
            "scenario_1_ab_comparison": {
                "naive_baseline": {
                    "status": naive_audit1["status"],
                    "composite_score": naive_audit1["composite_score"],
                    "slide_count": naive_audit1["slide_count"],
                    "wcag_contrast_violations": naive_audit1["metrics"]["wcag_contrast_violations"],
                    "tiny_font_violations": naive_audit1["metrics"]["tiny_font_violations_lt_12pt"],
                    "distorted_images": naive_audit1["metrics"]["distorted_images"],
                    "max_image_distortion": naive_audit1["metrics"]["max_image_aspect_distortion"],
                    "master_chrome_collisions": naive_audit1["metrics"]["master_chrome_collisions"],
                    "missing_cjk_ea_runs": naive_audit1["metrics"]["missing_cjk_ea_font_runs"],
                    "speaker_notes_coverage": naive_audit1["metrics"]["speaker_notes_coverage"],
                    "remediation_items": len(naive_audit1["remediation_queue"]),
                },
                "skill_adapted": {
                    "status": skill_audit1["status"],
                    "composite_score": skill_audit1["composite_score"],
                    "slide_count": skill_audit1["slide_count"],
                    "target_master_inheritance_rate": skill_audit1["metrics"]["target_master_inheritance_rate"],
                    "slides_4_to_n_inheritance_rate": skill_audit1["metrics"]["slides_4_to_n_inheritance_rate"],
                    "placeholder_adoption_rate": build_res1["placeholder_adoption_rate"],
                    "wcag_contrast_violations": skill_audit1["metrics"]["wcag_contrast_violations"],
                    "tiny_font_violations": skill_audit1["metrics"]["tiny_font_violations_lt_12pt"],
                    "distorted_images": skill_audit1["metrics"]["distorted_images"],
                    "max_image_distortion": skill_audit1["metrics"]["max_image_aspect_distortion"],
                    "master_chrome_collisions": skill_audit1["metrics"]["master_chrome_collisions"],
                    "missing_cjk_ea_runs": skill_audit1["metrics"]["missing_cjk_ea_font_runs"],
                    "speaker_notes_coverage": skill_audit1["metrics"]["speaker_notes_coverage"],
                    "remediation_items": len(skill_audit1["remediation_queue"]),
                },
            },
            "scenario_2_pdf_to_potx": {
                "converted_from_potx": t_spec2["converted_from_potx"],
                "sample_slides_removed": 1,
                "audit_status": audit2["status"],
                "composite_score": audit2["composite_score"],
                "slide_count": audit2["slide_count"],
                "max_image_distortion": audit2["metrics"]["max_image_aspect_distortion"],
            },
            "scenario_3_defect_detection": {
                "broken_deck_status": broken_audit["status"],
                "broken_deck_score": broken_audit["composite_score"],
                "defects_caught": {
                    "wcag_contrast": bm["wcag_contrast_violations"],
                    "tiny_fonts": bm["tiny_font_violations_lt_12pt"],
                    "distorted_images": bm["distorted_images"],
                    "out_of_bounds": bm["out_of_bounds_shapes"],
                    "sample_text_leaks": bm["sample_placeholder_text_leaks"],
                    "dangling_refs": bm["dangling_figure_table_refs"],
                    "master_chrome_collisions": bm["master_chrome_collisions"],
                },
            },
            "scenario_4_render_qa": {
                "slide_pdf_count_match": render_s4["slide_pdf_count_match"],
                "aspect_ratio_match": render_s4["aspect_ratio_match"],
                "png_count": render_s4["png_count"],
                "contact_sheet_generated": bool(render_s4["contact_sheet"]),
                "blank_slide_alerts": render_s4["blank_slide_alerts"],
            },
        }


def main() -> int:
    report = run_all_tests()
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
