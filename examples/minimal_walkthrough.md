# Minimal End-to-End Walkthrough (ILLUSTRATIVE EXAMPLE ONLY)

> **Notice**: All filenames, paper claims, and outputs below are **illustrative synthetic examples** showing the exact 4-step CLI interface and outputs. They are **not** formal test cases or prepared benchmark answers.

## Scenario
Adapt a 4:3 legacy starting deck (`/input/draft_slides.pptx`) plus a paper PDF (`/input/paper.pdf`) into a 16:9 dark institutional template (`/input/conf_dark_template.potx`) using pure Python stdlib (no `python-pptx` installed).

## Step 1 — Unified Analysis
```bash
SKILL_DIR="$(dirname "$(realpath /skills/weekly-skill/SKILL.md 2>/dev/null || echo ./SKILL.md)")"
python3 "$SKILL_DIR/scripts/analyze_case.py" \
  --input-dir /input --work-dir /app/work --output-dir /app/output
```
Illustrative stdout excerpt:
```json
{
  "case_id": "example_catalyst_talk",
  "mode": "hybrid_migrate_and_enrich",
  "template_summary": {
    "converted_from_potx": true,
    "aspect": "16:9",
    "background_mode": "dark",
    "sample_slides_to_strip": 2,
    "resolved_fonts": {
      "latin_major": "Calibri -> Carlito (substituted_metric_compatible, wf=1.0)",
      "ea_major": "Microsoft YaHei -> Noto Sans CJK SC (substituted_metric_compatible, wf=1.0)"
    }
  }
}
```

If a vector plot on PDF page 4 needs cropping:
```bash
python3 "$SKILL_DIR/scripts/analyze_case.py" crop-pdf \
  --pdf /input/paper.pdf --page 4 --bbox 0.08,0.14,0.92,0.52 \
  --dpi 240 --out /app/work/extracted_pdf_figures/fig2_cropped.png
```

## Step 2 — Author Plan, Preflight, Build PPTX & Early Checkpoint
Write `/app/work/deck_plan.json` (see `examples/sample_deck_plan.json` for exact structure), then run:
```bash
python3 "$SKILL_DIR/scripts/build_deck.py" \
  --analysis /app/work/case_analysis.json \
  --plan /app/work/deck_plan.json \
  --work-dir /app/work --output-dir /app/output --early-save
```
This builds `/app/output/adapted_presentation.pptx` via pure-stdlib OOXML, writes `/app/output/evidence_map.json`, `/app/output/evidence_map.md`, `/app/output/speaker_notes.md`, and saves an honest early `/app/output/result.json`.

## Step 3 — 15-Dimension Audit & LibreOffice Render Verification
```bash
python3 "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/adapted_presentation.pptx \
  --analysis /app/work/case_analysis.json \
  --evidence-map /app/output/evidence_map.json \
  --out-pdf /app/output/adapted_presentation.pdf \
  --previews-dir /app/output/previews \
  --out /app/work/verification_report.json
```
Inspect `/app/output/previews/deck_contact_sheet.png` and `verification_report.json["consistency_audit"]["remediation_queue"]`. If any slide is flagged, edit ONLY that slide in `/app/work/deck_plan.json` and re-run Steps 2–3.

## Step 4 — Finalize Harbor Contract Result
```bash
python3 "$SKILL_DIR/scripts/finalize_result.py" \
  --analysis /app/work/case_analysis.json \
  --output-dir /app/output --work-dir /app/work \
  --verification /app/work/verification_report.json --strict
```
Deliverables in `/app/output/`:
- `adapted_presentation.pptx` (100% target master lineage, native editable placeholders/tables/charts/notes)
- `adapted_presentation.pdf` + `previews/slide_01.png ...` + `previews/deck_contact_sheet.png`
- `evidence_map.json`, `evidence_map.md`, `speaker_notes.md`, `render_and_change_log.json`, `result.json`
