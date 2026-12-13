---
name: academic-ppt-template-adapter
description: Reusable Academic Presentation Template and Layout Adaptation Skill for Harbor (`ppt-710fbc72`). Guides an AI agent to adapt, migrate, or build editable academic PowerPoint presentations (.pptx/.potx) with verifiable Slide Master, Slide Layout, and Placeholder inheritance, collision-free master-chrome safe boxes, explainable typography and spacing ladders, WCAG 2.1 light/dark theme contrast adaptation, dual-script Latin+CJK (`a:latin`+`a:ea`) metric-compatible font fallbacks, zero-distortion figure scaling and native table/chart migration, deck-wide batch consistency across all slides 1..N, page-level scientific evidence mapping, and closed-loop LibreOffice PDF/PNG export rendering verification.
---

# Academic Presentation Template & Layout Adaptation (`academic-ppt-template-adapter`)

Use this Skill whenever you must migrate an existing academic presentation deck to a new `.pptx`/`.potx` template, adapt a research paper/materials into a specified institutional Slide Master template, or batch-normalize and repair an academic presentation so that **every slide (1..N)** truly inherits the target master/layouts, respects safe layout geometry and readable typography, preserves scientific accuracy and figure-to-text correspondence, remains fully editable, and passes closed-loop PDF/PNG render verification.

All scripts live alongside this `SKILL.md`. At Harbor runtime, set:
```bash
SKILL_DIR="$(dirname "$(realpath /skills/weekly-skill/SKILL.md 2>/dev/null || echo ./SKILL.md)")"
```
Never hardcode personal paths or assume pre-extracted answer files.

---

## Non-Negotiable Rules (Read Before Doing Anything)

1. **Read Actual Ground-Truth Inputs First**:
   - Always inspect `/input/case.json`, `/input/task.md`, `environment/resources.yaml` (if present), the actual target `.pptx`/`.potx` template, any starting `.pptx` deck, and actual source paper PDFs/figures/data files.
   - **Never infer scientific facts from domain labels or filenames** — actual input files and the source paper are the sole ground truth. Never fabricate numbers, citations, software state, or benchmark scores.
2. **True OOXML Master/Layout/Placeholder Inheritance Across ALL Slides (1..N)**:
   - Open the target `.pptx` (auto-converting `.potx` content-type cleanly via `ensure_openable_pptx`), remove any template sample slides cleanly (`drop_rel`), and instantiate **every single output slide** from the target template's `prs.slide_layouts[...]`.
   - Populate real placeholders (`TITLE`, `SUBTITLE`, `BODY`/`OBJECT`, `FOOTER`, `SLIDE_NUMBER`) first; remove unused non-footer placeholders so zero `"Click to add text"` prompts leak into PDF export; log any missing-placeholder fallback explicitly as `placeholder_fallback`.
   - **Never stop at slides 1–3**: slides `4..N` must match slides `1..3` in master lineage, title coordinates, margins, typography hierarchy, contrast, footers, slide numbers, and speaker notes.
3. **Never Crush Fonts or Stretch Figures**:
   - Follow the explainable typography ladder (`templates/typography_ladder_presets.json`): Title `28→22 pt` (≤ 2 lines), Body L1 `18→14 pt` (**hard floor `12 pt` — never shrink to 8–10 pt to brute-force fit**). Resolve overflow via semantic compression, moving detail to `speaker_notes`, switching to `two_column`, or splitting into `(1/2)` / `(2/2)` continuation slides.
   - Lock image aspect ratios strictly (`aspect_distortion <= 1.5%`, typically `0.000`). Preserve starting-deck tables and charts as **native editable OOXML tables and charts** styled with target theme colors — never flatten slides or tables to static screenshots.
4. **Dual-Script Fonts (`a:latin` + `a:ea`) & WCAG 2.1 Contrast Safety**:
   - Audit template fonts against installed Linux/OS fonts (`fc-list`/`fc-match`). Substitute missing Windows/macOS fonts (`Calibri`, `Arial`, `Microsoft YaHei`, `SimHei`, etc.) with metric-compatible installed fonts (`Carlito`, `Liberation Sans`, `Noto Sans CJK SC`, `WenQuanYi Zen Hei`), apply `width_factor` expansion during layout preflight, and write **both** `a:latin` and `a:ea` XML tags on every run.
   - Detect dark vs light target templates automatically and enforce WCAG 2.1 contrast (`>= 4.5:1` normal text, `>= 3.0:1` large text) across titles, body, captions, tables, and charts.
5. **Preserve Evidence Traceability & Non-Redundant Speaker Notes**:
   - Every slide must map to exact source locators (`source_file`, page/section/slide/figure/table ID, verified numbers/units) in `evidence_map.json`.
   - Keep figure/table numbering (`Fig. 1`, `Table 1`, `图 1`) bijectively synchronized across slide text, captions, and speaker notes; clearly distinguish schematics (`is_schematic: true`) from experimental results and baseline work from current-study results.
   - Write structured presenter notes (`[Delivery Key Points]`, `[Transition]`, `[Evidence Anchor]`, `[Q&A Backup]`) that complement rather than copy-paste slide bullets.
6. **Closed-Loop Export Render QA & Budget Discipline (`64 requests / 900 s`)**:
   - Always save an **honest early partial deliverable** (`package_result.py --early-save`) right after the first valid `.pptx` build, then run programmatic 12-dimension audit + headless LibreOffice PDF/PNG render verification, inspect `deck_contact_sheet.png` and flagged slides, apply surgical fixes, and write final `/app/output/result.json`.
   - Dynamically satisfy **every required field** in `/input/case.json`'s `output_contract` plus `case_id`, `status`, `sources`, `uncertainty`, and `change_records`.

---

## Deterministic 7-Step Workflow

### Step 0 — Inspect Case Contract, Assets, Toolchain & Fonts (1–2 requests)
Run immediately to discover `/input/case.json`'s `output_contract`, classify `.pptx`/`.potx`/`.pdf`/image inputs into an adaptation mode (`migrate_deck`, `hybrid_migrate_and_enrich`, `adapt_from_paper`, `normalize_deck`, or `build_clean_template`), and inventory installed fonts and CLI tools:
```bash
python3 "$SKILL_DIR/scripts/inspect_case_and_env.py" \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --out /app/work/case_env_report.json
```
Also read `/input/task.md` and `/input/case.json` directly so you never miss case-specific audience, time limit, slide count, language, or rubric rules.

### Step 1 — Deep OOXML Inspection of Target Template (& Starting Deck Diff) (1 request)
Inspect masters, layouts, placeholders, theme `clrScheme`/`fontScheme`, dark/light background mode, non-placeholder master chrome (logos/header bars), layout-specific `safe_box`, and font-fallback `width_factor`:
```bash
python3 "$SKILL_DIR/scripts/inspect_template_ooxml.py" \
  --template "<target_template_path>" \
  --starting-deck "<starting_deck_path_if_any>" \
  --env-report /app/work/case_env_report.json \
  --work-dir /app/work \
  --out /app/work/template_spec.json
```
*If the case provides NO `.pptx`/`.potx` template (`mode == "build_clean_template"`), create a clean 16:9 master template with `python-pptx` matching the case's stated style rules, inspect it with Step 1, and record the absence of an organizer template in `uncertainty`.*

### Step 2 — Unified Extraction of Starting Deck & Paper Materials (1–2 requests)
Extract every slide, bullet hierarchy, native table, native chart, embedded media image (with source distortion scan), speaker note, PDF page text, Figure/Table caption, high-DPI figure crop, and numeric metric anchor:
```bash
python3 "$SKILL_DIR/scripts/extract_deck_and_sources.py" \
  --input-dir /input \
  --starting-deck "<starting_deck_path_if_any>" \
  --work-dir /app/work \
  --pdf-dpi 220 \
  --out /app/work/source_inventory.json
```
Review `/app/work/source_inventory.json` to ground your storyline, verify exact figure/table IDs and quantitative values, and spot any vector PDF pages marked `needs_bbox_crop` (inspect rendered PNG and set `crop_mode: "bbox"` + `bbox_norm: [x0, y0, x1, y1]` in Step 3).

### Step 3 — Plan Template Adaptation & Preflight Typography/Overflow (2–4 requests)
- **If migrating/normalizing an existing starting deck (`migrate_deck` / `hybrid_migrate_and_enrich` / `normalize_deck`)**:
  First auto-draft the full 1..N slide migration plan, then inspect and enrich titles, claims, evidence refs, speaker notes, and overflow slides:
  ```bash
  python3 "$SKILL_DIR/scripts/plan_template_adaptation.py" \
    --template-spec /app/work/template_spec.json \
    --env-report /app/work/case_env_report.json \
    --source-inventory /app/work/source_inventory.json \
    --from-starting-deck \
    --out-plan /app/work/adaptation_plan.json \
    --out-preflight /app/work/layout_preflight.json
  ```
- **If adapting from a paper/materials (`adapt_from_paper`) — or after editing `/app/work/adaptation_plan.json`**:
  Author `/app/work/adaptation_plan.json` conforming to `templates/adaptation_plan_schema.json` (covering the paper's narrative spine: cover → motivation/problem → method → key quantitative results with exact figures/tables/charts → limitations → conclusions, matching fixed slide count/audience/language rules), then run preflight geometry & typography solving:
  ```bash
  python3 "$SKILL_DIR/scripts/plan_template_adaptation.py" \
    --template-spec /app/work/template_spec.json \
    --env-report /app/work/case_env_report.json \
    --source-inventory /app/work/source_inventory.json \
    --plan /app/work/adaptation_plan.json \
    --out-plan /app/work/adaptation_plan.json \
    --out-preflight /app/work/layout_preflight.json
  ```
- Check `layout_preflight.json`:
  - Confirm `wcag_pass == true`.
  - For every slide in `overflow_slide_numbers`, follow the 4-tier overflow hierarchy in `references/layout_typography_and_contrast_rules.md` (compress wording preserving exact numbers/units, move details to `speaker_notes`, switch to `two_column`, or split into `(1/2)`/`(2/2)`) and re-run Step 3 until `overflow_slide_numbers == []`.

### Step 4 — Build True-Inheritance Editable PPTX & Save Early Checkpoint (2 requests)
Generate the editable `.pptx`, `evidence_map.json`, and `change_log.json`, and **immediately persist an honest early checkpoint** of `/app/output/result.json`:
```bash
python3 "$SKILL_DIR/scripts/adapt_and_build_deck.py" \
  --plan /app/work/adaptation_plan.json \
  --template-spec /app/work/template_spec.json \
  --work-dir /app/work \
  --out-pptx "/app/output/<expected_pptx_name>"

python3 "$SKILL_DIR/scripts/package_result.py" \
  --output-dir /app/output \
  --env-report /app/work/case_env_report.json \
  --template-spec /app/work/template_spec.json \
  --pptx "/app/output/<expected_pptx_name>" \
  --evidence-map /app/output/evidence_map.json \
  --change-log /app/output/change_log.json \
  --early-save
```

### Step 5 — Independent 12-Dimension Consistency & Evidence Audit (1 request)
Run the deck-wide auditor across **all slides 1..N** (checking OOXML integrity, 100% target master lineage, slides 1..3 vs 4..N parity, zero overlap against content & master chrome, overflow & 12pt floor, `a:ea` CJK fonts, WCAG 2.1 contrast, figure aspect distortion & DPI, figure/table cross-reference bijection, numeric grounding, footer/title drift, speaker notes coverage & anti-copy-paste, and editability):
```bash
python3 "$SKILL_DIR/scripts/audit_consistency_and_evidence.py" \
  --pptx "/app/output/<expected_pptx_name>" \
  --template-spec /app/work/template_spec.json \
  --source-inventory /app/work/source_inventory.json \
  --evidence-map /app/output/evidence_map.json \
  --out /app/work/consistency_audit.json
```

### Step 6 — Cross-Cutting Export Rendering & Visual Verification (1–3 requests)
Convert `.pptx` → `.pdf` via isolated headless LibreOffice, render slide PNGs + `deck_contact_sheet.png`, and check PPTX ↔ PDF ↔ PNG parity (slide count, aspect ratio, text-layer token recall, actual PDF font substitutions, blank slide detection, outer edge-bleed pixel check, embedded image rendering):
```bash
python3 "$SKILL_DIR/scripts/render_and_verify.py" \
  --pptx "/app/output/<expected_pptx_name>" \
  --out-pdf "/app/output/<expected_pdf_name>" \
  --previews-dir /app/output/previews \
  --dpi 150 \
  --out /app/work/render_verification.json
```
Visually inspect `/app/output/previews/deck_contact_sheet.png` (and any individual slide PNGs flagged by `remediation_queue`, `edge_bleed_alerts`, `blank_slide_alerts`, or `low_text_recall_alerts`).

### Step 7 — Surgical Repair Loop & Final Harbor Result Packaging (2–4 requests)
- If Step 5 (`remediation_queue`) or Step 6 (`render_verification.json` / visual check) flags ANY issue, edit ONLY the affected slides in `/app/work/adaptation_plan.json`, re-run Steps 3 → 4 → 5 → 6 until:
  - `consistency_audit.status == "pass"` (`composite_score >= 92`, `target_master_inheritance_rate == 1.0`, `slides_4_to_n_inheritance_rate == 1.0`, `wcag_contrast_violations == 0`, `distorted_images == 0`, `content_overlaps == 0`, `master_chrome_collisions == 0`, `sample_placeholder_text_leaks == 0`)
  - `render_verification.slide_pdf_count_match == true` and `blank_slide_alerts == []` (or honest partial disclosure if LibreOffice is absent)
- Run final packaging (without `--early-save`):
```bash
python3 "$SKILL_DIR/scripts/package_result.py" \
  --output-dir /app/output \
  --env-report /app/work/case_env_report.json \
  --template-spec /app/work/template_spec.json \
  --pptx "/app/output/<expected_pptx_name>" \
  --evidence-map /app/output/evidence_map.json \
  --change-log /app/output/change_log.json \
  --consistency-audit /app/work/consistency_audit.json \
  --render-verification /app/work/render_verification.json
```

---

## Bundled Resources & References

- **Schemas & Registries (`templates/`)**:
  - `templates/adaptation_plan_schema.json`: Formal contract for slide-by-slide adaptation plans.
  - `templates/evidence_map_schema.json`: Page-level provenance and attribution schema.
  - `templates/font_fallback_registry.json`: Curated Latin & CJK metric-compatible font fallbacks with width-expansion factors.
  - `templates/typography_ladder_presets.json`: Aspect-ratio-aware typography/spacing ladders, WCAG thresholds, figure rules, and batch consistency limits.
  - `templates/result_contract_template.json`: Reference Harbor `/app/output/result.json` layout.
- **Technical Playbooks (`references/`)**:
  - `references/template_ooxml_inheritance_guide.md`: `.potx` conversion, OOXML slide removal, chrome collision boxes, dual-script `a:latin`/`a:ea` fonts.
  - `references/layout_typography_and_contrast_rules.md`: Typography ladder, 4-tier overflow resolution, dark/light theme WCAG contrast, slides 1..N batch parity.
  - `references/figure_adaptation_and_evidence_rules.md`: Zero-distortion scaling, `safe_trim` axis guard, native table/chart restyling, evidence & citation bijection.
  - `references/export_render_and_exception_playbook.md`: LibreOffice headless export, pixel QA, Harbor 64-req/900s budget allocation, exception recovery matrix.
- **Minimal Illustrative Example (`examples/`)**:
  - `examples/minimal_walkthrough.md` & `examples/sample_adaptation_plan.json` *(explicitly labeled EXAMPLE ONLY)*.
- **Offline Self-Test (`scripts/self_test.py`)**:
  - End-to-end 4-scenario test suite + fair Naive-vs-Skill benchmark (`python3 "$SKILL_DIR/scripts/self_test.py"`).
