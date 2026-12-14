---
name: academic-ppt-template-adapter
description: "Pure-stdlib Academic Presentation Template and Layout Adaptation Skill for Harbor (ppt-710fbc72). Adapts or builds editable academic PowerPoint presentations (.pptx/.potx) without third-party Python libraries. Reads workorders and source contracts with provenance, aligns slide count/duration/filename/source disposition before building, enforces slide->layout->master->theme inheritance across slides 1..N, verifies native tables/charts and exported PDF/PNG version parity, and enforces strict contract validation."
---

# Academic Presentation Template & Layout Adaptation (`academic-ppt-template-adapter` v2.1)

## First Screen — Four Essentials

1. **When to use / when to bypass**:
   - **Use** when migrating an existing academic deck into a target `.pptx`/`.potx` template, adapting a research paper/data into an institutional Slide Master template, or batch-normalizing slides `1..N` for template inheritance, typography, contrast, and PDF/PNG render parity.
   - **Bypass** for surgical single-run edits inside an existing deck where template migration is explicitly forbidden, or non-slide tasks. Do **not** read `scripts/ooxml_engine.py` (176 KB) or dump full XML by default.
2. **Real files to read first**:
   - Read `/input/case.json`, `/input/task.md`, any referenced workorder/brief (e.g., `artifacts/slide-workorder.json`), `environment/resources.yaml` (if present), and the actual template, starting deck, PDF/Markdown/CSV/figure inputs. Never infer numbers from domain labels or filenames.
3. **Shortest runnable command sequence** (100% Python stdlib core — do NOT run `pip install`):
   ```bash
   SKILL_DIR="$(dirname "$(realpath /skills/weekly-skill/SKILL.md 2>/dev/null || echo ./SKILL.md)")"
   python3 "$SKILL_DIR/scripts/analyze_case.py" --input-dir /input --work-dir /app/work --output-dir /app/output
   # Optional for starting-deck migration:
   python3 "$SKILL_DIR/scripts/build_deck.py" --analysis /app/work/case_analysis.json --auto-draft-from-deck --out-plan /app/work/deck_plan.json
   # After editing /app/work/deck_plan.json to align slide count, duration, audience, titles, evidence & notes:
   python3 "$SKILL_DIR/scripts/build_deck.py" --analysis /app/work/case_analysis.json --plan /app/work/deck_plan.json --work-dir /app/work --output-dir /app/output --early-save
   python3 "$SKILL_DIR/scripts/verify_deck.py" --pptx "/app/output/<expected_pptx_name>" --analysis /app/work/case_analysis.json --evidence-map /app/output/evidence_map.json --out-pdf "/app/output/<expected_pdf_name>" --previews-dir /app/output/previews --out /app/work/verification_report.json
   python3 "$SKILL_DIR/scripts/finalize_result.py" --analysis /app/work/case_analysis.json --output-dir /app/output --work-dir /app/work --verification /app/work/verification_report.json --strict
   ```
4. **Checkpoints, saving & stop discipline (64 req / 900 s / 16,384 tokens)**:
   - **≤ 6 req or ~120 s**: Run `analyze_case.py`, inspect workorders/sources/conflicts, confirm exact vs max slide count, total seconds/minutes, required files, field types, and `case_id`.
   - **~24 req or ~420 s**: Build first openable PPTX in `/app/output` + honest early checkpoint `result.json` (`--early-save` is never blocked). Save real artifacts early; do not wait for polish.
   - **~44 req or ~650 s**: Freeze scope and run full PDF/PNG export + `verify_deck.py`. Leave ~20 req / 250 s for inspection, targeted repair, and final verification.
   - **~56 req or ~800 s**: Freeze content. Apply **one batch check → one surgical fix → one re-verification**. Never loop on soft warnings or chase an internal numeric score. Fix confirmed contract violations, missing required files, broken master/layout/theme chains, wrong numbers, or render failures; disclose unconfirmed heuristic alerts in `uncertainty` and stop.

---

## Mode Jump & Execution Details

### Mode A — Migrate Starting Deck (`migrate_deck` / `hybrid_migrate_and_enrich` / `normalize_deck`)
1. Run `analyze_case.py` and inspect `constraints` (`slide_count_mode`, `slide_count_exact`/`max`, `duration_seconds`, `audience`, `expected_pptx_name`, `required_files`, `field_specs`, `conflicts`) and full CSV `row_count`.
2. Run `build_deck.py --auto-draft-from-deck --out-plan /app/work/deck_plan.json`.
3. Check `slide_count_alignment` and `source_disposition`:
   - If `slide_count_mode == "exact"` and slide count differs, restructure content by splitting dense slides (`split_candidates`) or adding evidence-backed slides from source PDF/CSV/MD (or merging `merge_candidates`). **Never clone blank slides.**
   - If `slide_count_mode == "max"` and `actual <= max`, keep the valid count.
   - Account for every starting slide (`source_slide_index` / `source_slide_indices`) and every must-preserve image, native table, and native chart.
   - Do not let starting-deck numbers self-certify when primary sources (PDF/CSV/MD) exist; verify `starting_deck_only_metrics` against raw materials.

### Mode B — Build From Paper/Materials (`adapt_from_paper` / `build_clean_template`)
1. Run `analyze_case.py`. For vector PDF figures flagged `needs_crop_pdf`, run:
   ```bash
   python3 "$SKILL_DIR/scripts/analyze_case.py" crop-pdf --pdf /input/<paper.pdf> --page 4 --bbox 0.08,0.12,0.92,0.52 --dpi 240 --out /app/work/extracted_pdf_figures/fig2.png
   ```
2. Author `/app/work/deck_plan.json` per `templates/deck_plan_schema.json` (illustrative example: `examples/sample_deck_plan.json`).
   - Write assertion-evidence slide titles across slides `1..N`, keep body `>= 12 pt`, keep tables (`<a:tbl>`) and charts (`<c:chartSpace>`) native editable, mark schematics `is_schematic: true`, and write non-redundant `speaker_notes` (`pacing_seconds` aligned to `duration_seconds` when given).

### Step 3 — Audit & Real Render Parity (One Batch Check)
- `verify_deck.py` checks slides `1..N` with identical strictness on slides `4..N` as slides `1..3`:
  - Per-slide `slide -> slideLayout -> slideMaster -> theme` chain integrity.
  - Native table and chart readback (headers, categories, series, values, units/captions).
  - Geometry, master chrome clearance, 12 pt floor, WCAG 2.1 light/dark contrast, dual-script `a:latin`+`a:ea`, image distortion `<= 1.5%`.
  - Per-slide/shape `ungrounded_metric_details` and `starting_deck_only_metrics` (for targeted fact verification, not blind substring acquittal).
  - Real PDF/PNG export (`soffice` + `pdftoppm`), page count parity, text recall, font substitution, blank/edge-bleed alerts, and `pptx_sha256`/`pdf_sha256` linkage.
- Open the rendered PNGs (`previews/slide_XX.png` or `deck_contact_sheet.png`) to inspect master/logo/footer, CJK text, tables/charts, and speaker notes alignment.
- Fix only confirmed defects on affected slides in `/app/work/deck_plan.json`, rebuild (without `--early-save`), and re-run `verify_deck.py` once.

### Step 4 — Strict Contract Finalization
- `finalize_result.py --strict` verifies:
  1. Every file in `required_files` (including `speaker_notes.md` when required) exists and is readable.
  2. Every required key in `output_contract` is present and matches its declared JSON type (`integer`/`number`/`string`/`array`/`object`/`boolean`)—no guessing arbitrary objects. Pass `--extra-fields /app/work/extra_fields.json` if a case requires custom domain fields.
  3. Slide count satisfies `slide_count_mode`, audit has no blockers, PDF export succeeded with matching page count, and `pptx_sha256`/`pdf_sha256` match current on-disk files (rejecting stale PDFs).
- If any final check fails, usable deliverables remain on disk, `result.json` records honest `status: "partial"` (or `"failed"` if PPTX is missing) with `failed_checks` and `uncertainty`, and `--strict` exits non-zero.

---

## Bundled References (Read On Demand Only)
- `templates/deck_plan_schema.json`, `templates/result_contract_template.json`
- `examples/minimal_walkthrough.md`, `examples/sample_deck_plan.json` *(illustrative only)*
- `references/template_ooxml_inheritance_guide.md`
- `references/layout_typography_and_contrast_rules.md`
- `references/figure_adaptation_and_evidence_rules.md`
- `references/export_render_and_exception_playbook.md`
