# `academic-ppt-template-adapter` (v2.0)

A **zero-dependency, pure-Python standard library** Agent Skill for **Academic Presentation Template & Layout Adaptation** (`ppt-710fbc72` on Agentic Science Playground).

## Why v2.0?

Standard PPTX skills depend on `python-pptx`, `lxml`, `Pillow`, or `PyMuPDF`—which crash immediately in restricted/sandboxed scientific containers that lack `python-pptx` or `pip`. **`academic-ppt-template-adapter` v2.0** replaces those brittle dependencies with a battle-tested **pure-stdlib OOXML engine (`scripts/ooxml_engine.py`)** verified against both `python-pptx` and **Microsoft PowerPoint 16.0** (zero repair prompts) and **LibreOffice Impress** headless PDF export.

## Key Capabilities

1. **Zero-Dependency Pure-Stdlib OOXML Core**:
   - Transparent `.potx` / `.ppsx` → `.pptx` conversion preserving all masters, layouts, themes, logos, and color maps byte-for-byte.
   - Clean removal of pre-existing template sample slides + orphaned rels/overrides + `docProps/app.xml` slide-count repair.
   - Automatic PowerPoint 16–compliant `notesMaster1.xml` injection paired with its own dedicated `ppt/theme/theme{N+1}.xml`.
   - True `<p:ph>` placeholder inheritance across **all slides 1..N** (omitting `<a:xfrm>` when native layout geometry fits safely; keeping `<p:ph>` even on split text+figure slides).
2. **Academic Typography, Contrast & Exhibits**:
   - Explainable aspect-aware typography ladders (`16:9`, `4:3`, `16:10`) with a **hard 12 pt body floor** and font-substitution `width_factor` expansion guards.
   - Dual-script Latin + CJK (`a:latin` + `a:ea` + `a:cs`) binding on every run, plus native inline scientific markup (`**bold**`, `*italic*`, `_{sub}`, `^{sup}`).
   - WCAG 2.1 light/dark theme contrast adaptation (`>= 4.5:1` body, `>= 3.0:1` large titles) plus **automatic light backing cards behind figures on dark templates** so black-ink plots and transparent PNGs remain crisp.
   - Zero-distortion figure scaling (`0.0%` distortion via pure-stdlib PNG/JPEG/GIF/BMP/WebP header parsing), poppler `pdftoppm -x -y -W -H` vector PDF figure cropping (`analyze_case.py crop-pdf`), composite layouts (KPI cards + bullets + figures + tables/charts), pure-stdlib native editable `<a:tbl>` tables, and pure-stdlib native editable `<c:chartSpace>` vector charts.
3. **15-Dimension Independent Audit & Closed-Loop Export Verification**:
   - Audits OOXML integrity, slides 1..3 vs 4..N master lineage parity, chrome collisions, overlaps, 12 pt floor, `a:ea` CJK fonts, WCAG contrast, image distortion/DPI, bijective Figure/Table references, numeric grounding, Assertion-Evidence ghost-deck titles, anti-boilerplate non-redundant speaker notes, editability, and headless LibreOffice `.pptx → .pdf → .png` parity (`pdftotext`, `pdffonts`, contact sheet, blank/edge-bleed checks).

## Quick Start (4-Step Pipeline)

```bash
# 1. Unified environment, template OOXML, starting-deck & PDF/paper analysis
python3 scripts/analyze_case.py --input-dir /input --work-dir /app/work --output-dir /app/output

# 2. Preflight typography + pure-stdlib OOXML PPTX build + honest early checkpoint
python3 scripts/build_deck.py --analysis /app/work/case_analysis.json --plan /app/work/deck_plan.json --work-dir /app/work --output-dir /app/output --early-save

# 3. 15-dimension OOXML/evidence audit + headless LibreOffice PDF/PNG render QA
python3 scripts/verify_deck.py --pptx /app/output/adapted_presentation.pptx --analysis /app/work/case_analysis.json --evidence-map /app/output/evidence_map.json --out /app/work/verification_report.json

# 4. Finalize Harbor result.json & render_and_change_log.json
python3 scripts/finalize_result.py --analysis /app/work/case_analysis.json --output-dir /app/output --work-dir /app/work --verification /app/work/verification_report.json --strict
```

## Offline Reproducible Self-Test

Runs 5 end-to-end synthetic scenarios—including a strict zero-third-party-library import blocker test and a fair Naive-vs-Skill A/B benchmark—using pure Python 3.9+ stdlib:

```bash
python3 scripts/self_test.py
```

## Repository Layout

- `SKILL.md` — Agent skill entrypoint with strict YAML frontmatter and 4-step workflow.
- `SUBMISSION.md` — Challenge submission report (`好任务` / `好作品` / `好效果`).
- `scripts/` — `ooxml_engine.py`, `analyze_case.py`, `build_deck.py`, `verify_deck.py`, `finalize_result.py`, `self_test.py`, `__init__.py`.
- `templates/` — JSON schemas (`deck_plan_schema.json`, `evidence_map_schema.json`, `result_contract_template.json`) & registries (`font_fallback_registry.json`, `typography_ladder_presets.json`).
- `references/` — 4 focused engineering playbooks.
- `examples/` — Illustrative walkthrough & synthetic `sample_deck_plan.json` *(EXAMPLE ONLY)*.

## License

MIT License (see `LICENSE`).
