# Academic PPT Template & Layout Adaptation Skill (`academic-ppt-template-adapter`)

An agent-ready Skill and deterministic Python OOXML toolkit for **Academic Presentation Template and Layout Adaptation** (built for Agentic Science Playground challenge `ppt-710fbc72`).

It solves the real scientific slide-migration and template-compliance problem end-to-end:
- **True Slide Master / Slide Layout / Placeholder Inheritance** (`.pptx` and `.potx`, clean OOXML sample-slide removal via `drop_rel`, zero `"Click to add text"` leaks)
- **Collision-Free Geometry & Explainable Typography Ladder** (master logo/chrome avoidance via computed `safe_box`, Pillow + font-substitution `width_factor` overflow prediction, hard `12 pt` readability floor)
- **Dark ↔ Light Theme Migration & Dual-Script Font Governance** (WCAG 2.1 contrast tokens across text/tables/charts, metric-compatible Latin & CJK fallback registry, explicit OOXML `a:latin` + `a:ea` + `a:cs` bindings)
- **Zero-Distortion Figure Adaptation & Native Object Preservation** (`<= 1.5%` aspect distortion, axis-safe whitespace trimming, SVG/PDF 300 DPI rasterization, native editable PowerPoint tables & charts)
- **Deck-Wide Batch Consistency (Slides 1..N) & Page-Level Evidence Mapping** (independent 12-dimension auditor with explicit `slides 1..3 vs 4..N` parity check, figure/table cross-reference bijection, numeric grounding, structured non-copy-paste speaker notes)
- **Closed-Loop Export Render Verification** (isolated headless LibreOffice `.pptx` → `.pdf` → `.png` + `deck_contact_sheet.png`, text-layer recall, PDF font substitution diff, blank-slide & edge-bleed pixel QA)

---

## Repository Layout

```text
.
├── SKILL.md                                        # Agent Skill definition (YAML frontmatter + 7-step playbook)
├── SUBMISSION.md                                   # Competition summary (好任务 / 好作品 / 好效果)
├── GITHUB_URL.txt                                  # Public repository pointer
├── README.md                                       # Standalone documentation
├── LICENSE                                         # MIT License
├── scripts/
│   ├── __init__.py                                 # Shared geometry, WCAG 2.1 contrast, text metrics & IO helpers
│   ├── inspect_case_and_env.py                     # Step 0: Harbor contract, asset classifier, toolchain & font discovery
│   ├── inspect_template_ooxml.py                   # Step 1: Deep OOXML template inspector, .potx handler, safe_box & migration diff
│   ├── extract_deck_and_sources.py                 # Step 2: Unified starting-deck + PDF paper/figure/metric extractor
│   ├── plan_template_adaptation.py                 # Step 3: Layout planner, typography ladder solver & overflow preflight
│   ├── adapt_and_build_deck.py                     # Step 4: True-inheritance OOXML PPTX builder/migrator + evidence/change logs
│   ├── audit_consistency_and_evidence.py           # Step 5: Independent 12-dimension deck-wide consistency & evidence auditor
│   ├── render_and_verify.py                        # Step 6: Headless LibreOffice PDF/PNG export & pixel/font parity verifier
│   ├── package_result.py                           # Step 7: Dynamic Harbor output_contract result.json assembler (--early-save)
│   └── self_test.py                                # Offline 4-scenario verification & Naive-vs-Skill A/B benchmark
├── templates/
│   ├── adaptation_plan_schema.json                 # Adaptation plan JSON schema
│   ├── evidence_map_schema.json                    # Page-level evidence provenance schema
│   ├── font_fallback_registry.json                 # Metric-compatible Latin & CJK fallback registry with width factors
│   ├── typography_ladder_presets.json              # 16:9 / 4:3 / 16:10 typography, spacing, WCAG & figure presets
│   └── result_contract_template.json               # Reference Harbor result.json contract
├── references/
│   ├── template_ooxml_inheritance_guide.md         # OOXML masters, layouts, .potx, master chrome, a:latin/a:ea
│   ├── layout_typography_and_contrast_rules.md     # Typography ladder, 4-tier overflow rules, WCAG contrast, batch parity
│   ├── figure_adaptation_and_evidence_rules.md     # Zero-distortion figures, native tables/charts, citation & evidence rules
│   └── export_render_and_exception_playbook.md     # Export render QA, Harbor budget allocation, exception recovery matrix
└── examples/
    ├── minimal_walkthrough.md                      # Illustrative step-by-step CLI walkthrough (EXAMPLE ONLY)
    └── sample_adaptation_plan.json                 # Illustrative JSON plan (EXAMPLE ONLY)
```

---

## Requirements & Installation

- **Python**: 3.9+
- **Required Python packages**:
  ```bash
  pip install python-pptx Pillow lxml
  ```
- **Recommended PDF & Rendering Tools** (preinstalled in Harbor containers):
  ```bash
  pip install pymupdf
  # System packages (Linux): libreoffice-impress poppler-utils fontconfig fonts-crosextra-carlito fonts-liberation fonts-noto-cjk
  ```

---

## Quick Verification (Offline Self-Test & A/B Benchmark)

Run the standalone verification suite (creates all temporary `.pptx`, `.potx`, `.pdf`, `.png` fixtures in an ephemeral temp directory and cleans up automatically):

```bash
python3 scripts/self_test.py
```

Expected output includes:
- **Scenario 1 (4:3 Light → 16:9 Dark Migration A/B Benchmark)**: Naive Baseline (`37.6 / 100`, 32 remediation items) vs Skill-Adapted (`100.0 / 100`, 0 remediation items, 100% target master inheritance across slides 1..N, 0 WCAG violations, 0 distorted images, 0 master logo collisions).
- **Scenario 2 (PDF → `.potx` Template Adaptation)**: `.potx` conversion verified, sample slides removed cleanly, `100.0 / 100` audit score.
- **Scenario 3 (7-Defect Injection Sensitivity)**: 7/7 injected template, layout, contrast, distortion, and citation defects detected.
- **Scenario 4 (Render QA Pipeline)**: PDF→PNG rendering, contact-sheet creation, count/aspect parity, and pixel QA verified.

---

## Usage with an AI Agent

Install this directory as a Skill (e.g., `/skills/weekly-skill/` in Harbor or your local agent skills folder). The Agent follows `SKILL.md` through Steps 0–7; see `examples/minimal_walkthrough.md` for a full command-by-command walkthrough.

## License

MIT License — see `LICENSE`.
