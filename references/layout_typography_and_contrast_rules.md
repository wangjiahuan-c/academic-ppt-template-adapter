# Layout, Typography Ladder, WCAG 2.1 Contrast & Batch Parity Rules

## 1. Collision-Free Master Chrome `safe_box`

`inspect_template_ooxml()` scans every `slideMaster*.xml` and `slideLayout*.xml` for non-placeholder shapes (top accent bars, corner logos, footers, sidebars — ignoring full-canvas backgrounds) and shrinks each layout's `safe_box` automatically so neither text nor exhibits collide with institutional branding.

## 2. Explainable Typography & Spacing Ladder (12 pt Hard Floor)

Defined in `templates/typography_ladder_presets.json` per aspect ratio (`16:9`, `4:3`, `16:10`):
- **Content Title (16:9)**: `26 → 24 → 22 → 20 pt` (hard floor `19 pt`, max `2` lines).
- **Body Level 1 (16:9)**: `17 → 16 → 15 → 14 pt`, **hard floor `12 pt`** (never crush to 8–10 pt!).
- **Line Spacing / Paragraph Gap**: `(1.18, 8 pt) → (1.14, 6 pt) → (1.10, 4 pt)`.
- **Font Substitution Width Guard**: When a template font (`Calibri`, `Arial`, `Microsoft YaHei`) is substituted by a slightly wider installed Linux font (`Liberation Sans`, `DejaVu Sans`), preflight multiplies measured glyph widths by `width_factor` (e.g. `1.04–1.12`) so LibreOffice PDF export does not trigger surprise extra line wraps.

## 3. 4-Tier Overflow Resolution Hierarchy (Never Brute-Force Shrink Below 12 pt)

When `build_deck.py` flags a slide in `preflight.overflow_slides`:
1. **Tier 1 — Semantic Compression**: Trim filler prose into crisp assertion phrases while preserving 100% of quantitative numbers, units, sample sizes, and figure/table IDs.
2. **Tier 2 — Offload Detail to Speaker Notes**: Move secondary derivations, experimental protocols, and caveats into `speaker_notes.delivery_points` / `qa_backup`.
3. **Tier 3 — Spatial Restructure**: Convert 6+ bullets into a `two_column` layout or add a compact `kpi_cards` header strip.
4. **Tier 4 — Split into Continuation Slides**: Split dense topics into `Claim Part 1 (1/2)` and `Claim Part 2 (2/2)` inheriting the exact same target layout.

## 4. WCAG 2.1 Light/Dark Contrast & Dark-Mode Figure Backing Cards

- `inspect_template_ooxml()` resolves `p:bgPr`, `p:bgRef`, and `p:clrMap` (`bg1`/`tx1`) to detect dark vs light templates accurately (`relative_luminance < 0.25` → `"dark"`).
- Enforces **≥ 4.5:1** contrast for normal body/muted/table text and **≥ 3.0:1** for large titles/accents across slides, KPI cards, native tables, and native chart axes.
- **Dark-Mode Figure Backing Cards**: Academic plots from papers typically use black axes/ticks on white or transparent PNG backgrounds. Placing a transparent black-ink PNG directly onto a `#0F172A` dark slide renders axes invisible. `OOXMLDeckBuilder` automatically adds a subtle rounded white backing card (`0.06 in` padding, `#CBD5E1` hairline border) behind figures on dark templates (`no_backing: true` disables this for dark-native photos).

## 5. Deck-Wide Batch Consistency (Slides 1..N Parity)

Every slide `1..N` is audited equally, explicitly reporting `slides_1_to_3_inheritance_rate` vs `slides_4_to_n_inheritance_rate`, title `(left, top)` coordinate drift (`<= 0.14 in`), uniform footer text, and monotonic slide numbers (`2 / N ... N / N`).
