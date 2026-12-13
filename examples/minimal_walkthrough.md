# Minimal Invocation Walkthrough (EXAMPLE / ILLUSTRATIVE ONLY)

> **IMPORTANT**: Everything in this file is a **minimal illustrative example** demonstrating the CLI interface, inputs, step-by-step commands, and expected output format of `academic-ppt-template-adapter`. It is **NOT** a formal test case answer or pre-generated competition output.

---

## Scenario (Illustrative)
- **Input Directory (`/input/`)**:
  - `case.json` (`case_id: "example-demo-001"`, `slide_count: 7`, `duration_minutes: 10`, `output_contract` requiring `editable_presentation`, `evidence_map`, `render_record`)
  - `task.md` (instructions: migrate a legacy 4:3 academic talk into the target 16:9 dark conference template while keeping all figures undistorted and all citations intact)
  - `target_conference_dark_template.pptx` (16:9 dark navy master with corner logo and 2 sample slides)
  - `starting_legacy_4x3_deck.pptx` (7-slide 4:3 light deck with embedded figures, native table, native chart)
- **Skill Location**: `SKILL_DIR=/skills/weekly-skill` (or local path to this Skill directory)

---

## Step-by-Step Commands

### Step 0 — Inspect Case, Output Contract, Toolchain & Fonts
```bash
python3 "$SKILL_DIR/scripts/inspect_case_and_env.py" \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --out /app/work/case_env_report.json
```

### Step 1 — Deep OOXML Template Inspection & Migration Diff
```bash
python3 "$SKILL_DIR/scripts/inspect_template_ooxml.py" \
  --template /input/target_conference_dark_template.pptx \
  --starting-deck /input/starting_legacy_4x3_deck.pptx \
  --env-report /app/work/case_env_report.json \
  --work-dir /app/work \
  --out /app/work/template_spec.json
```

### Step 2 — Extract Starting Deck & Research Source Inventory
```bash
python3 "$SKILL_DIR/scripts/extract_deck_and_sources.py" \
  --input-dir /input \
  --starting-deck /input/starting_legacy_4x3_deck.pptx \
  --work-dir /app/work \
  --out /app/work/source_inventory.json
```

### Step 3 — Plan Template Adaptation & Preflight Typography/Overflow
For starting-deck migration (auto-drafts `adaptation_plan.json` for all slides `1..N`, which the Agent then reviews and refines):
```bash
python3 "$SKILL_DIR/scripts/plan_template_adaptation.py" \
  --template-spec /app/work/template_spec.json \
  --env-report /app/work/case_env_report.json \
  --source-inventory /app/work/source_inventory.json \
  --from-starting-deck \
  --out-plan /app/work/adaptation_plan.json \
  --out-preflight /app/work/layout_preflight.json
```
*(Or, for paper-to-template tasks, write `/app/work/adaptation_plan.json` following `examples/sample_adaptation_plan.json` and pass `--plan /app/work/adaptation_plan.json`.)*

### Step 4 — Build True-Inheritance Editable PPTX + Save Early Checkpoint
```bash
python3 "$SKILL_DIR/scripts/adapt_and_build_deck.py" \
  --plan /app/work/adaptation_plan.json \
  --template-spec /app/work/template_spec.json \
  --work-dir /app/work \
  --out-pptx /app/output/adapted_presentation.pptx

# Early honest checkpoint save (Harbor budget safety)
python3 "$SKILL_DIR/scripts/package_result.py" \
  --output-dir /app/output \
  --env-report /app/work/case_env_report.json \
  --template-spec /app/work/template_spec.json \
  --pptx /app/output/adapted_presentation.pptx \
  --evidence-map /app/output/evidence_map.json \
  --change-log /app/output/change_log.json \
  --early-save
```

### Step 5 — Run Independent 12-Dimension Consistency & Evidence Audit
```bash
python3 "$SKILL_DIR/scripts/audit_consistency_and_evidence.py" \
  --pptx /app/output/adapted_presentation.pptx \
  --template-spec /app/work/template_spec.json \
  --source-inventory /app/work/source_inventory.json \
  --evidence-map /app/output/evidence_map.json \
  --out /app/work/consistency_audit.json
```

### Step 6 — Cross-Cutting Export Rendering & Visual Verification (PPTX → PDF → PNG)
```bash
python3 "$SKILL_DIR/scripts/render_and_verify.py" \
  --pptx /app/output/adapted_presentation.pptx \
  --out-pdf /app/output/adapted_presentation.pdf \
  --previews-dir /app/output/previews \
  --dpi 150 \
  --out /app/work/render_verification.json
```
Inspect `/app/output/previews/deck_contact_sheet.png` and any slides listed in `remediation_queue` or `edge_bleed_alerts`. If adjustments are needed, update `/app/work/adaptation_plan.json` and re-run Steps 3–6.

### Step 7 — Final Validated Harbor Packaging
```bash
python3 "$SKILL_DIR/scripts/package_result.py" \
  --output-dir /app/output \
  --env-report /app/work/case_env_report.json \
  --template-spec /app/work/template_spec.json \
  --pptx /app/output/adapted_presentation.pptx \
  --evidence-map /app/output/evidence_map.json \
  --change-log /app/output/change_log.json \
  --consistency-audit /app/work/consistency_audit.json \
  --render-verification /app/work/render_verification.json
```

---

## Illustrative Final `result.json` Excerpt (EXAMPLE ONLY)
```json
{
  "case_id": "example-demo-001",
  "status": "completed",
  "status_reason": "Editable PPTX adapted with true target master inheritance, audit_score=100.0, render_status=verified.",
  "mode": "migrate_deck",
  "deliverables": {
    "editable_pptx": "/app/output/adapted_presentation.pptx",
    "exported_pdf": "/app/output/adapted_presentation.pdf",
    "slide_previews": ["/app/output/previews/slide_01.png"],
    "contact_sheet": "/app/output/previews/deck_contact_sheet.png",
    "evidence_map": "/app/output/evidence_map.json",
    "change_log": "/app/output/change_log.json",
    "consistency_audit": "/app/output/consistency_audit.json",
    "render_verification": "/app/output/render_verification.json"
  },
  "template_adaptation_summary": {
    "target_aspect_ratio": "16:9",
    "background_mode": "dark",
    "target_master_inheritance_rate": 1.0,
    "slides_4_to_n_inheritance_rate": 1.0,
    "placeholder_adoption_rate": 1.0
  }
}
```

---

## Standalone Offline Verification
Run the built-in self-test suite (generates ephemeral synthetic fixtures in a temp dir and cleans up automatically):
```bash
python3 "$SKILL_DIR/scripts/self_test.py"
```
