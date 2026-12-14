---
name: academic-ppt-template-adapter
description: "Pure-stdlib Academic Presentation Template and Layout Adaptation Skill for Harbor (ppt-710fbc72). Adapts or builds editable academic PowerPoint presentations (.pptx/.potx) without requiring python-pptx, lxml, Pillow, or PyMuPDF. Enforces true OOXML Slide Master, Layout, and Placeholder inheritance across slides 1..N, collision-free master-chrome safe boxes, explainable typography ladders with a 12pt floor, WCAG 2.1 light/dark contrast adaptation with dark-mode figure backing cards, dual-script Latin+CJK (a:latin+a:ea) metric font fallbacks, zero-distortion figures, pure-stdlib native editable tables and charts, assertion-evidence narrative discipline, page-level evidence mapping, non-redundant speaker notes, and headless LibreOffice PDF/PNG export verification."
---

# Academic Presentation Template & Layout Adaptation (`academic-ppt-template-adapter` v2.0)

Use this Skill whenever you must migrate an existing academic deck into a new `.pptx`/`.potx` template, convert a research paper/materials into a specified institutional Slide Master template, or batch-normalize an inconsistent academic presentation so **every slide (1..N)** truly inherits the target master/layouts, stays fully editable, preserves scientific accuracy and page-level evidence mapping, and passes closed-loop PDF/PNG render QA.

> **Zero-Dependency Guarantee**: All core scripts (`ooxml_engine.py`, `analyze_case.py`, `build_deck.py`, `verify_deck.py`, `finalize_result.py`) run on **100% Python Standard Library** (`zipfile`, `xml.etree.ElementTree`, `struct`) + standard Harbor CLI tools (`soffice`, `pdftoppm`, `pdftotext`, `pdfimages`, `pdffonts`, `pdfinfo`, `fc-list`, `tesseract`). **Do NOT run `pip install` or rewrite OOXML writers from scratch even if `python-pptx` is absent.**

Set `SKILL_DIR` once at the start of execution:
```bash
SKILL_DIR="$(dirname "$(realpath /skills/weekly-skill/SKILL.md 2>/dev/null || echo ./SKILL.md)")"
```

---

## Non-Negotiable Rules (Read First)

1. **Ground Truth Only**: Always read `/input/case.json`, `/input/task.md`, `environment/resources.yaml` (if present), and the actual template, starting deck, PDF paper, figures, and data files. **Never infer scientific facts from domain labels or filenames**, never swap units (`ms`/`s`, `μm`/`nm`, `°C`/`K`, `%`/pp), and never fabricate missing numbers or software states (mark absent values `Not reported in source` and log in `uncertainty`).
2. **True Master / Layout / Placeholder Inheritance Across ALL Slides (1..N)**:
   - `build_deck.py` clones the target template ZIP byte-for-byte (transparently converting `.potx` content-types and cleanly stripping template sample slides + orphaned rels/overrides), allocates a dedicated theme part for `notesMaster1.xml` (PowerPoint 16 compliant), and binds **every slide `1..N`** to target `slideLayout*.xml` with real `<p:ph>` inheritance.
   - **Never stop at slides 1–3**: slides `4..N` must match slides `1..3` in master lineage, title coordinates, margins, typography, contrast, footers, slide numbers, and speaker notes.
3. **Assertion-Evidence Titles & Academic Density Discipline**:
   - Pass the **Ghost-Deck Test**: reading ONLY the slide titles `1..N` must tell the complete scientific story (Cover → Problem/Gap → Method → Core Quantitative Findings → Ablations/Validation → Limitations → Conclusions). **Never write lazy topic titles like `"Results"`, `"Method"`, or `"实验结果"`.**
   - Keep body scannable (≤ 5 concise bullets/panel; use inline `**bold**`, `*italic*`, `_{sub}`, `^{sup}` for formulas like `CO_{2}`, `10^{-3}`, `R^{2}`). Follow the explainable typography ladder (**hard body floor `12 pt`** — never shrink to 8–10 pt). Resolve overflow via semantic compression, moving detail to `speaker_notes`, `two_column`, or splitting `(1/2)` / `(2/2)`.
4. **Zero-Distortion Exhibits, Native Tables/Charts & Dark-Mode Contrast Safety**:
   - Aspect-ratio distortion must stay `<= 1.5%` (builder locks `0.000`). On dark templates, the builder automatically adds crisp light backing cards behind academic plots so black-ink axes and transparent PNGs stay readable (set `no_backing: true` only for dark-native photography).
   - Keep quantitative tables and charts as **native editable OOXML tables (`<a:tbl>`) and charts (`<c:chartSpace>`)** — never flatten slides or tables into static screenshots.
   - Keep Figure/Table numbering (`Fig. 1`, `Table 1`, `图 1`) bijectively synced between slide text, captions, and speaker notes. Explicitly label schematics (`is_schematic: true` → `[Schematic]`) and attribute prior baselines (`Author et al.` / `Baseline`).
5. **Dual-Script Fonts (`a:latin` + `a:ea`) & Concrete Non-Redundant Speaker Notes**:
   - Missing Windows/macOS fonts (`Calibri`, `Arial`, `Microsoft YaHei`, `SimHei`) are mapped automatically to metric-compatible installed Linux fonts (`Carlito`, `Liberation Sans`, `Noto Sans CJK SC`, `WenQuanYi Zen Hei`) with `width_factor` expansion guards and dual `a:latin` + `a:ea` XML tags on every run.
   - Write concrete, evidence-anchored presenter notes (`pacing_seconds`, `delivery_points`, `transition`, `evidence_anchor`, `qa_backup`) for **every slide** — never copy-paste slide bullets and never leave generic boilerplate.
6. **Budget Discipline (`64 requests / 900 s`) & Clean `/app/output/` Hygiene**:
   - Keep working files in `/app/work/`; place ONLY final deliverables + `result.json` in `/app/output/`.
   - Reach a valid, honest early checkpoint (`build_deck.py --early-save`) by **~Request 5**, then run LibreOffice render verification and 1–2 surgical visual polish passes.

---

## Streamlined 4-Step Execution Workflow

### Step 1 — Unified Case, Template, Deck & Paper Analysis (1–2 requests)
Run ONE command to parse `/input/case.json` + `task.md`, probe fonts & CLI tools, deep-inspect the target `.pptx`/`.potx` template, extract any starting `.pptx` deck (preserving inline markup, tables, charts, media, and notes), and parse PDF/Markdown/CSV/image sources (with automatic `PyMuPDF` → `pdftotext`+`pdfimages`+`pdftoppm` → `tesseract` OCR fallback):
```bash
python3 "$SKILL_DIR/scripts/analyze_case.py" \
  --input-dir /input --work-dir /app/work --output-dir /app/output
```
Also read `/input/task.md` and `/input/case.json` directly so you honor exact slide count, talk duration, audience, language, and output filename requirements (`expected_pptx_name`, `expected_pdf_name`, `required_result_keys`).

- **Cropping Vector PDF Figures cleanly at 240 DPI** (works via pure `pdftoppm -x -y -W -H` even without PyMuPDF/Pillow):
  If any extracted PDF figure is marked `needs_crop_pdf`, inspect the rendered page PNG and crop tightly:
  ```bash
  python3 "$SKILL_DIR/scripts/analyze_case.py" crop-pdf \
    --pdf /input/<paper.pdf> --page 4 --bbox 0.08,0.12,0.92,0.52 \
    --dpi 240 --out /app/work/extracted_pdf_figures/fig2_cropped.png
  ```

### Step 2 — Author `deck_plan.json`, Preflight, Build PPTX & Early Checkpoint (2–4 requests)
- **If migrating an existing starting deck (`migrate_deck` / `hybrid_migrate_and_enrich` / `normalize_deck`)**:
  Optionally scaffold `/app/work/deck_plan.json` from the starting deck first, then **edit it** to upgrade generic titles into assertion-evidence claims, verify exact numbers/units/citations, fix figure crops/tables, and fill concrete speaker notes on every slide:
  ```bash
  python3 "$SKILL_DIR/scripts/build_deck.py" \
    --analysis /app/work/case_analysis.json \
    --auto-draft-from-deck --out-plan /app/work/deck_plan.json
  ```
- **Author / edit `/app/work/deck_plan.json`** following `templates/deck_plan_schema.json` (see `examples/sample_deck_plan.json`). Omitted theme colors, fonts, layout indices, and output paths hydrate automatically from `case_analysis.json`. Supports composite layouts: `kpi_cards` + `bullets`, `bullets` + `figures`, `figures` + `tables`/`charts`, `columns` (2–3 cols), and 1–4 figure grids.
- **Run preflight + pure-stdlib OOXML build + honest early checkpoint**:
  ```bash
  python3 "$SKILL_DIR/scripts/build_deck.py" \
    --analysis /app/work/case_analysis.json \
    --plan /app/work/deck_plan.json \
    --work-dir /app/work --output-dir /app/output --early-save
  ```
  If stdout reports any `overflow_slides`, apply the 4-tier overflow hierarchy (`references/layout_typography_and_contrast_rules.md`) in `/app/work/deck_plan.json` and rebuild until `overflow_slides == []`.

### Step 3 — 15-Dimension Audit + LibreOffice PDF/PNG Render Verification (1–3 requests)
Run ONE command to execute the independent 14-dimension pure-stdlib OOXML/layout/contrast/evidence/ghost-deck/notes audit **plus** headless LibreOffice PDF export, `pdftoppm` PNG previews, contact sheet, `pdftotext` text-layer recall, `pdffonts` substitution audit, and blank/edge-bleed checks:
```bash
python3 "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx "/app/output/<expected_pptx_name>" \
  --analysis /app/work/case_analysis.json \
  --evidence-map /app/output/evidence_map.json \
  --out-pdf "/app/output/<expected_pdf_name>" \
  --previews-dir /app/output/previews \
  --out /app/work/verification_report.json
```
Inspect `/app/work/verification_report.json` AND visually inspect `/app/output/previews/deck_contact_sheet.png` (or individual `slide_XX.png` previews).
- **Surgical Repair Loop**: If `blocker_count > 0`, `audit_status != "pass"`, `blank_slide_alerts != []`, `edge_bleed_alerts != []`, or visual inspection reveals cramped/clipped elements, edit **only the affected slides** in `/app/work/deck_plan.json` and re-run Step 2 (without `--early-save`) → Step 3 until clean (`composite_score >= 92`, `blocker_count == 0`, `target_master_inheritance_rate == 1.0`, `slides_4_to_n_inheritance_rate == 1.0`).

### Step 4 — Finalize Harbor Contract Result & Hygiene Check (1 request)
Write unified `/app/output/render_and_change_log.json` and final `/app/output/result.json` satisfying every dynamic `output_contract` key, SHA-256 checksums, honest `status`, `sources`, `uncertainty`, and `change_records`:
```bash
python3 "$SKILL_DIR/scripts/finalize_result.py" \
  --analysis /app/work/case_analysis.json \
  --output-dir /app/output --work-dir /app/work \
  --verification /app/work/verification_report.json --strict
```
Confirm `/app/output/` contains ONLY final deliverables (`<expected_pptx_name>`, `<expected_pdf_name>`, `previews/`, `evidence_map.json`, `evidence_map.md`, `speaker_notes.md`, `render_and_change_log.json`, `result.json`) and no scratch artifacts.

---

## Bundled Resources

- **Core Pure-Stdlib Toolchain (`scripts/`)**: `ooxml_engine.py`, `analyze_case.py`, `build_deck.py`, `verify_deck.py`, `finalize_result.py`, `self_test.py`.
- **Schemas & Registries (`templates/`)**: `deck_plan_schema.json`, `evidence_map_schema.json`, `font_fallback_registry.json`, `typography_ladder_presets.json`, `result_contract_template.json`.
- **Technical Playbooks (`references/`)**:
  - `template_ooxml_inheritance_guide.md`: `.potx` conversion, pure-stdlib ZIP cloning, `<p:ph>` inheritance, PowerPoint 16 `notesMaster` dedicated theme rule, dual-script `a:latin`/`a:ea`.
  - `layout_typography_and_contrast_rules.md`: typography ladder, 4-tier overflow resolution, WCAG 2.1 light/dark contrast, dark-mode figure cards, slides 1..N parity.
  - `figure_adaptation_and_evidence_rules.md`: zero-distortion scaling, `crop-pdf`, native `<a:tbl>` & `<c:chartSpace>`, assertion-evidence & schematic/attribution guards.
  - `export_render_and_exception_playbook.md`: headless LibreOffice/poppler QA, Harbor 64-req/900s pacing, exception recovery matrix.
- **Illustrative Examples (`examples/`)**: `minimal_walkthrough.md`, `sample_deck_plan.json` *(EXAMPLE ONLY — never formal test answers)*.
