# Figure Adaptation, Native Exhibits & Scientific Evidence Rules

## 1. Zero-Distortion Figure Scaling & Vector PDF Extraction

- **Pure-Stdlib Dimension Reading**: `probe_image_file()` parses PNG/JPEG/GIF/BMP/WebP pixel dimensions directly via `struct` (no Pillow required). Placed EMU dimensions lock the exact natural ratio (`aspect_distortion == 0.0000`, audit threshold `<= 1.5%`).
- **Safe Cropping**:
  - For PDF vector plots (`needs_crop_pdf`), inspect the rendered page PNG and run `analyze_case.py crop-pdf --pdf ... --page P --bbox x0,y0,x1,y1 --dpi 240 --out ...` (works using pure poppler `pdftoppm -x -y -W -H` + `pdfinfo` even when PyMuPDF and Pillow are absent!).
  - Leave generous padding around axis titles, tick numbers, scale bars, and legends so nothing is clipped.
- **Composite Slides**: Never drop exhibits when a slide contains multiple elements. Supported composite compositions include:
  - `bullets` + `figures` (native body placeholder on left + 1–2 stacked figures on right)
  - `figures` + `tables` or `charts` (side-by-side)
  - `kpi_cards` + `bullets` / `figures` / `tables` / `charts`
  - `multi_figure` (2–3 side-by-side or 2×2 aligned grid)

## 2. Native Editable Tables & Native Editable Charts (Pure Stdlib)

- **Native Tables (`<a:tbl>`)**: Generated directly in DrawingML with academic booktabs horizontal borders, theme-matched header fill, WCAG-verified foreground text, alternating zebra rows, proportional column widths, and optional `highlight_row` (0-based data row index) to spotlight the proposed method.
- **Native Charts (`<c:chartSpace>`)**: Generated directly as standalone `ppt/charts/adapted_chart_*.xml` parts (`column_clustered`, `bar_clustered`, `line`, `pie`) using inline `<c:strLit>` / `<c:numLit>` data caches, theme-harmonized series fills, and WCAG-verified axis/legend ink for both light and dark templates.

## 3. Scientific Evidence Mapping, Schematic Guard & Attribution Discipline

1. **Assertion-Evidence Titles & Ghost-Deck Test**: Every content slide title states a concrete, verifiable takeaway (e.g., `"Tandem Ag-Cu Reaches 78.4% C_{2+} FE at -0.85 V (Table 1)"`) rather than a generic topic (`"Results"`).
2. **Bijective Figure/Table Numbering**: Every `Fig. N` / `Table N` / `图 N` / `表 N` cited in slide text or speaker notes must correspond to an actual exhibit or verified paper asset (`dangling_figure_table_refs == 0`).
3. **Schematic vs Empirical Separation**: Set `"is_schematic": true` on workflow/architecture/mechanism diagrams; the builder automatically tags captions with `[Schematic]` so conceptual diagrams are never misrepresented as empirical measurements.
4. **Prior Work vs Current Study Attribution**: Explicitly label baseline rows/curves (`Baseline`, `Author et al. (2024)`, `已有方法`) vs current work (`Ours`).
5. **Non-Redundant Speaker Notes**: Structure every slide's notes with `pacing_seconds`, `delivery_points` (talking points explaining *why*, never copy-pasting bullets), `transition`, `evidence_anchor`, and `qa_backup`. `verify_deck.py` flags missing notes, high Jaccard copy-paste overlap, and robotic boilerplate phrases.
