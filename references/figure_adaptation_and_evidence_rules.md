# Figure/Table/Chart Adaptation & Page-Level Evidence Mapping Rules

This reference specifies how visual assets, quantitative tables, native charts, and scientific citations are migrated and audited without distortion or factual drift.

---

## 1. Zero-Distortion Figure Adaptation

### Aspect Ratio Lock (`<= 1.5%` Tolerance)
- **Never pass arbitrary independent `(width, height)` values** when placing images into a new aspect-ratio template (e.g., migrating a `4:3` deck to `16:9`).
- `_place_picture_contain` computes natural ratio $r_{\text{nat}} = W_{\text{px}} / H_{\text{px}}$ and fits strictly inside the available container minus the reserved caption band (`caption_height_in = 0.42 in`, `caption_gap_in = 0.06 in`), computing `h_emu = round(w_emu / r_nat)`. This keeps aspect distortion `< 0.5%` (typically `0.0000`).

### Safe Whitespace Trimming (`crop_mode: "safe_trim"`)
- Many extracted PDF figures or legacy slide images contain oversized white margins that waste scarce slide space and shrink axis labels.
- `safe_trim` trims outer margins **ONLY** when:
  1. All four corner pixels share a uniform background color within tolerance (`±14` RGB).
  2. A protective `10 px` safety buffer (`safe_trim_padding_px`) is preserved around the non-background ink bounding box so axis tick marks, superscripts, error-bar caps, and legends are **never clipped**.
  3. Trimmed area ratio falls in `(0.15, 0.96)` (prevents collapsing near-blank graphics or trimming negligible borders).
- For multi-panel PDF pages where a vector plot was rendered as a full page (`page_render_220dpi_needs_bbox_crop`), inspect the rendered page image and specify an explicit normalized `bbox_norm: [x0, y0, x1, y1]` with `crop_mode: "bbox"`.

### Resolution & Vector/Raster Rules
- **Effective DPI**: Audit flags any embedded figure placed below `120 DPI` (`min_effective_dpi`). When sourcing from PDFs, extract embedded rasters at native resolution or render vector plots at `220–300 DPI`.
- **Vector Inputs (SVG / PDF)**: Automatically rasterize to `300 DPI` PNG via `rsvg-convert` / `cairosvg` / `PyMuPDF` prior to PPTX embedding (avoiding LibreOffice EMF/SVG drop-outs on Linux) while recording `converted_from_vector: true` and the original source file in `evidence_map.json`.
- **Multi-Figure Grids**: Align 2-up, 3-up, or 2×2 panels inside `safe_box` with uniform gutter (`>= 0.20 in`) and aligned caption bands underneath each panel.

---

## 2. Preserving Editable Native Tables & Charts

- **Never screenshot or flatten tables or PowerPoint charts into static PNGs!**
- **Starting-deck tables** extracted by `extract_deck_and_sources.py` are rebuilt as native OOXML tables (`slide.shapes.add_table`) with:
  - Smart proportional column widths scaled to column text lengths
  - Target theme header fill (`table_header_bg`) + WCAG-verified header ink (`table_header_fg`)
  - Theme-compatible alternating row shading (`table_row_alt_bg` vs `background`)
  - Readable cell font sizes (`>= 10.5–12 pt`) and both `a:latin` + `a:ea` bindings
- **Starting-deck native charts** (column, bar, line, pie) are rebuilt as native editable OOXML charts (`CategoryChartData` + `add_chart`) restyled with the target template's `accent1..accent6` `chart_palette` and WCAG-checked axis/legend text colors, keeping the underlying embedded chart data editable!

---

## 3. Page-Level Evidence Mapping & Scientific Fidelity

Every slide in `adaptation_plan.json` and `evidence_map.json` must preserve strict traceability:

1. **Exact Source Locators**: Record `source_file` and concrete `locator` (e.g., `paper.pdf p.4 Sec. 3.2 Fig. 2`, `starting_deck.pptx Slide 5 Table 1`).
2. **Figure/Table Numbering Bijection**:
   - Preserve original paper numbering (`Fig. 1`, `Table 2`, `图 1`) consistently across slide titles, body bullets, figure captions, and speaker notes.
   - `audit_consistency_and_evidence.py` cross-checks every `Fig./Table` citation on every slide against `source_inventory.json`'s catalog and flags any dangling or mismatched reference.
3. **Numeric & Unit Fidelity**:
   - Preserve exact values, error bars (`± SD` / `95% CI`), units (`°C`, `MPa`, `nm`, `%`), sample sizes (`n = ...`), and significance (`p < 0.001`). Never round away key digits or invent missing values.
   - Clearly distinguish **schematics / architecture diagrams** (`is_schematic: true`, `claim_type: "schematic"`) from **experimental data figures** (`is_schematic: false`, `claim_type: "main_result"`).
   - Clearly distinguish **prior work / baseline comparisons** from **this study's own findings**.
4. **Structured, Non-Redundant Speaker Notes**:
   - Speaker notes must add presenter value (`[Delivery Key Points]`, `[Transition]`, `[Evidence Anchor]`, `[Q&A Backup]`) rather than copy-pasting slide bullet text verbatim (auditor flags notes with Jaccard overlap `> 0.78` with slide text).
