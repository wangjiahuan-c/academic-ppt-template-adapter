# Export Rendering QA, Budget Discipline & Exception Recovery Playbook

This reference covers closed-loop PPTX ↔ PDF ↔ PNG verification, Harbor runtime budget management (`64 requests / 900 s / 16384 tokens`), and concrete failure-recovery actions.

---

## 1. Closed-Loop Export Verification (`render_and_verify.py`)

A `.pptx` that looks valid in XML can still fail catastrophically when exported to PDF or opened on another machine. Always run `render_and_verify.py` after building the deck:

1. **Isolated Headless LibreOffice Conversion**:
   - Runs `soffice --headless --nologo --nofirststartwizard -env:UserInstallation=file://<tmp_profile> --convert-to pdf` so parallel runs never contend on `~/.config/libreoffice`.
   - If `soffice` is unavailable in the runtime, records `render_status: "unavailable"` honestly without fabricating PDFs or previews.
2. **PNG Previews & Contact Sheet**:
   - Renders every slide to `/app/output/previews/slide_01.png ... slide_NN.png` (`150 DPI`) via `PyMuPDF` (primary) or `pdftoppm` (fallback), plus a labeled `deck_contact_sheet.png`.
3. **Six Parity & Visual Checks**:
   - **Slide-to-PDF Count Parity**: `pptx_slides == pdf_pages == png_count`.
   - **Aspect Ratio Parity**: Confirms PDF page dimensions match PPTX slide ratio (`<= 0.03` tolerance).
   - **Text-Layer Preservation Recall**: Compares normalized text tokens on each PPTX slide against the exported PDF page text layer (`< 0.72` recall flags clipped boxes, hidden layers, or missing CJK glyphs).
   - **Actual Font Substitution Audit**: Compares PPTX requested fonts against actual embedded PDF fonts (`PyMuPDF` `get_fonts()` / `pdffonts`) and records any substitution performed by LibreOffice in `render_verification.json`.
   - **Blank / Near-Blank Slide Detection**: Flags slides with RGB pixel standard deviation `< 3.5` (catches white-on-white or dark-on-dark rendering bugs).
   - **Edge-Bleed Detection**: Measures irregular non-background ink pixels in the outer `1.2%` border strip on all four edges (catches text or plots clipping off the slide canvas).

---

## 2. Harbor Execution Budget Discipline (64 Requests / 900 s)

Follow this disciplined request allocation so you finish reliably with verified previews and spare budget:

| Phase | Target Requests | Goal |
|---|---|---|
| Phase 0–1 (Inspect Env + Template OOXML) | 2–3 | Run `inspect_case_and_env.py` and `inspect_template_ooxml.py`; read `/input/task.md` and `/input/case.json`. |
| Phase 2 (Extract Sources) | 2–4 | Run `extract_deck_and_sources.py`; inspect extracted text/figures/captions. |
| Phase 3 (Plan & Preflight) | 2–4 | Draft/refine `adaptation_plan.json`; run `plan_template_adaptation.py` until `overflow_slide_numbers == []` and `wcag_pass == true`. |
| Phase 4 (Build + Early Checkpoint!) | 2 | Run `adapt_and_build_deck.py` and `package_result.py --early-save` to persist valid editable `.pptx` + `result.json` early! |
| Phase 5–6 (Audit + Render + Visual Inspect) | 3–6 | Run `audit_consistency_and_evidence.py` and `render_and_verify.py`; inspect `remediation_queue` + `deck_contact_sheet.png` + any flagged slide PNGs. |
| Phase 7 (Surgical Fix + Final Package) | 2–6 | Fix ONLY flagged slides in `adaptation_plan.json`, rebuild, re-audit, re-render, and run final `package_result.py` (without `--early-save`). |

Total typical budget: **13–25 requests** (~25–40% of the 64-request budget), leaving wide safety margin for complex PDFs or multi-round layout polish.

---

## 3. Exception & Edge-Case Recovery Matrix

| Exception / Edge Case | Detection Signal | Required Recovery Action |
|---|---|---|
| **`.potx` template input** | `converted_from_potx: true` in `template_spec.json` | Handled automatically via `ensure_openable_pptx()`; preserve original `.potx` filename in `sources` and log conversion in `change_log.json`. |
| **Template lacks needed layout or placeholders** | `placeholder_fallback` in `change_log.json` | Select closest top-title layout (`Title Only` or `Title and Content`), place master-aligned frames strictly inside `safe_box`, delete unused prompt boxes, record fallback honestly. |
| **Dark ↔ Light background polarity flip** | `background_polarity_flip: true` in `migration_diff` | Use `template_spec.json`'s WCAG-verified `resolved_colors` tokens uniformly across text, tables, charts, captions, and footers. Re-check `wcag_contrast_violations == 0`. |
| **Missing Windows/macOS fonts (Calibri, YaHei, etc.)** | `status != "installed"` in `template_spec.json` | Apply metric-compatible Linux fallback (`Carlito`, `Liberation Sans`, `Noto Sans CJK SC`), apply `width_factor` expansion during preflight, write both `a:latin` and `a:ea`, and log substitution. |
| **Text box overflow after adaptation** | `overflow_slide_numbers` non-empty or `predicted_overflow_frames > 0` | Never shrink below `12 pt`. Compress verbose prose into crisp bullets preserving exact numbers/units, move detail to `speaker_notes`, switch to `two_column`, or split into `(1/2)`/`(2/2)` slides. |
| **Broken / missing figure file or unreadable SVG/PDF** | `figure_error` in `change_log.json` | Check alternate extracted path or render vector page via `PyMuPDF` at 300 DPI + `bbox_norm` crop; if source asset is genuinely missing/corrupt, never fabricate a fake chart — note missing source explicitly on slide & in `uncertainty`. |
| **PDF is scanned / image-only (no text layer)** | `char_count == 0` in `source_inventory.json` | Run `tesseract` OCR (`ocr-tool`) on rendered PDF pages if installed; mark OCR-derived numbers in `uncertainty` for manual verification. |
| **LibreOffice export fails or times out** | `render_status: "unavailable"` or `export.error` | Retry once with fresh temporary profile and check for corrupt embedded image; if still unavailable, set `status: "partial"`, keep full programmatic `consistency_audit.json`, and document exact stderr error in `uncertainty`. |
| **Conflicting domain label vs actual paper content** | Mismatch between case label and `/input/*.pdf` | **Always treat actual input files and source paper as ground truth**; never fabricate numbers to match an erroneous label; note the discrepancy in `uncertainty`. |
