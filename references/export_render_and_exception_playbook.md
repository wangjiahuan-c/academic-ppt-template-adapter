# Export Rendering Verification, Budget Pacing & Exception Playbook

## 1. Closed-Loop Headless LibreOffice Export & Parity Checks

`scripts/verify_deck.py` executes cross-format verification using standard Harbor CLI tools (`soffice`, `pdftoppm`, `pdfinfo`, `pdftotext`, `pdffonts`):
1. **Isolated LibreOffice Export**: Invokes `soffice --headless --nologo --nofirststartwizard -env:UserInstallation=<tmp_uri> --convert-to pdf` so concurrent runs never hit profile locks.
2. **Slide Previews & Contact Sheet**: Renders `previews/slide_01.png ... slide_NN.png` at 150 DPI via `pdftoppm` (primary) or `PyMuPDF`, and stitches `previews/deck_contact_sheet.png` (when Pillow is available).
3. **Cross-Format Parity Checks**:
   - Slide count parity (`pptx == pdf == png`) and aspect ratio parity (`|pdf_ar - pptx_ar| <= 0.05`).
   - Per-slide PDF text-layer token recall via `pdftotext` (catches clipped frames or dropped glyphs).
   - Actual exported PDF font inventory via `pdffonts` compared against PPTX requested fonts to expose any silent LibreOffice font substitution.
   - Pixel-level blank/near-blank slide detection and 1.2% outer border edge-bleed checks.

## 2. Harbor Execution Budget Pacing (`64 requests / 900 seconds`)

| Phase | Target Requests | Goal |
|---|---|---|
| Step 1 (`analyze_case.py` + read `task.md`/`case.json`) | Requests 1–2 | Full env/template/deck/PDF analysis & constraint lock |
| Planning & PDF Figure Cropping (`crop-pdf`) | Requests 3–4 | Read extracted paper text, crop vector figures, author `deck_plan.json` |
| Step 2 (`build_deck.py --early-save`) | Request 5 | Build `.pptx` + `evidence_map` + `speaker_notes.md` + honest early `result.json` checkpoint |
| Step 3 (`verify_deck.py` + inspect PNGs) | Requests 6–7 | 15-dim audit + LibreOffice PDF/PNG export + visual check |
| Surgical Polish Loop (1–2 rounds max) | Requests 8–12 | Edit ONLY flagged slides in `deck_plan.json`, rebuild & re-verify |
| Step 4 (`finalize_result.py --strict`) | Request 13 | Finalize `/app/output/result.json` & `/app/output/render_and_change_log.json` |

## 3. Exception Recovery Matrix

| Runtime Exception | Detection | Deterministic Remediation |
|---|---|---|
| `python-pptx` / `lxml` / `Pillow` / `PyMuPDF` absent | `analyze_case.py` | Handled natively — all core OOXML, PDF (`pdftotext`/`pdfimages`/`pdftoppm`), and audit scripts run on pure Python stdlib + poppler. Never fail or try `pip install`. |
| `.potx` / `.ppsx` template | `ensure_openable_pptx()` | Automatically converts main presentation content-type into `/app/work/` while preserving masters/layouts/themes byte-for-byte. |
| Template contains sample slides | `sample_slides_in_template > 0` | Automatically stripped cleanly with rels & `[Content_Types].xml` cleanup. |
| No `.pptx`/`.potx` template in `/input` | `mode == "build_clean_template"` | `analyze_case.py` generates a clean pure-stdlib academic master template matching `task.md` aspect/theme cues and logs it in `uncertainty`. |
| Missing layout or missing placeholder | `placeholder_fallback` | Uses best available layout, keeps native `<p:ph>` where possible, falls back cleanly inside `safe_box`, and records `placeholder_fallback` in `change_records`. |
| Missing template fonts on Linux | `resolved_fonts` + `pdffonts` | Maps via `font_fallback_registry.json`, applies `width_factor`, binds `a:latin` + `a:ea`, and records substitutions in `result.json`. |
| Encrypted or scanned PDF | `parse_status` / `char_count < 40` | Runs `tesseract` OCR automatically on scanned pages; if encrypted and unreadable, marks `failed_encrypted_pdf`, checks alternate inputs, and NEVER fabricates content. |
| Broken/missing figure file | `_prepare_figure_file()` | Logs explicit `figure_error` in `change_records` & `uncertainty` without crashing deck build. |
| `soffice` unavailable in runtime | `render_status == "unavailable"` | Keeps verified `.pptx` + 14-dim OOXML audit, sets honest `status: "partial"` in `result.json`, and discloses missing renderer in `uncertainty`. |
