# Layout Constraints, Explainable Typography Ladder & WCAG Contrast Rules

This reference defines the deterministic rules governing content-box geometry, overflow resolution, font-size hierarchy, dark/light theme adaptation, and batch consistency across all slides `1..N`.

---

## 1. Explainable Typography & Spacing Ladder

Never fix a text overflow by crushing font size to an unreadable 7–10 pt or silently deleting scientific qualifiers and numbers. Instead, step deterministically through the preset ladder (`templates/typography_ladder_presets.json`):

| Element | 16:9 Ladder (pt) | 4:3 Ladder (pt) | Hard Readability Floor |
|---|---|---|---|
| Cover Title | `38 → 34 → 30 → 26` | `34 → 30 → 26 → 24` | `24 pt` |
| Slide Title (≤ 2 lines) | `28 → 26 → 24 → 22` | `26 → 24 → 22 → 20` | `20 pt` (16:9) / `19 pt` (4:3) |
| Column / Section Heading | `18 → 16 → 15` | `16 → 15 → 14` | `14 pt` |
| Body Level-1 Bullets | `18 → 16 → 15 → 14` | `16 → 15 → 14 → 13` | `14 pt` recommended / **`12 pt` hard floor** |
| Body Level-2 Sub-bullets | `15 → 14 → 13 → 12` | `14 → 13 → 12` | `12 pt` |
| Native Table Header / Body | `13→11` / `12→10.5` | `12→10.5` / `11→10` | `10 pt` (16:9) / `9.5 pt` (4:3) |
| Figure/Table Caption & Source | `11 → 10.5 → 10` | `10.5 → 10 → 9.5` | `9.5 pt` |
| Footer & Slide Number | `10` | `9.5` | `9 pt` |

Spacing steps in tandem:
- `line_spacing`: `1.20 → 1.15 → 1.10`
- `space_after_pt`: `8 pt → 6 pt → 4 pt`

---

## 2. Four-Tier Overflow Resolution Hierarchy

When `plan_template_adaptation.py` flags `needs_overflow_action: true` (meaning predicted height exceeds `98%` of container height even at the `14 pt` / `12 pt` ladder floor), resolve strictly in this order:

1. **Concise Semantic Compression (Agent-Side)**: Rewrite verbose prose paragraphs into crisp, slide-ready bullet phrases (`bold_prefix` + short factual clause) while **preserving 100% of numbers, units, sample sizes, p-values, and key experimental conditions**. Move narrative background and transitional explanation into `speaker_notes`.
2. **Layout Reflow**: Reassign dense single-column bullets (`>= 7` points) to `two_column`, or split a heavy text+figure slide into a concise `text_and_figure` slide plus a dedicated `figure_focus` or `table_data` slide if slide-count constraints permit.
3. **Continuation Slide Split (`Title (1/2)` / `Title (2/2)`)**: When the slide budget allows and data cannot be compressed without losing scientific fidelity, split logically by sub-claim or dataset rather than violating the `12 pt` readability floor.
4. **Honest Partial / Constraint Disclosure**: If a strict case slide-count cap prevents splitting AND full content still presses against the `12 pt` floor, keep all critical facts readable (`>= 12 pt`), place overflow backup details in `speaker_notes`, and record the constraint trade-off transparently in `uncertainty`.

---

## 3. Dark ↔ Light Theme Migration & WCAG 2.1 Contrast Governance

Migrating a legacy light-background deck (`#FFFFFF`) into a dark-background institutional template (`#0F172A`, `#1E293B`) — or vice versa — is one of the most frequent catastrophic failures when agents copy explicit `r.font.color.rgb` values verbatim.

### Automated Color Token Resolution (`build_theme_color_tokens`)
1. Resolves the target Slide Master & Slide Layout background hex (`p:bg` → `srgbClr` / `sysClr` / `schemeClr` resolved against `theme1.xml`).
2. Computes relative luminance $L$ and classifies background mode (`dark` if $L < 0.25$, else `light`).
3. Selects theme-anchored foreground tokens (`title`, `body`, `muted`, `accent`, `table_header_bg`, `table_header_fg`, `table_row_alt_bg`) verifying WCAG 2.1 contrast ratio:
   $$\text{CR} = \frac{L_{\text{lighter}} + 0.05}{L_{\text{darker}} + 0.05}$$
   - Normal body / table / caption text: **$\text{CR} \ge 4.5:1$** (target $\ge 7.0:1$ for primary body)
   - Large title text ($\ge 18\text{ pt}$ or bold $\ge 14\text{ pt}$): **$\text{CR} \ge 3.0:1$** (target $\ge 5.5:1$)
4. Applies contrast-safe colors uniformly across titles, bullets, table headers/cells, chart titles/axes/legends, captions, and footers.

---

## 4. Deck-Wide Batch Consistency Contract (Slides 1..N)

To prevent the classic "cover + first 3 slides adapted, slides 4..N left stale" bug, every deck is checked across ALL slides (`1..N`) and explicitly split-audited (`slides_1_to_3` vs `slides_4_to_n`):
- **100% target master/layout lineage** on every slide `1..N`.
- **Title alignment drift**: `max(left) - min(left) <= 0.12 in`, `max(top) - min(top) <= 0.12 in`, `max(size) - min(size) <= 4.0 pt` across content slides (`2..N`).
- **Uniform footer & monotonic slide numbering**: Present on all non-cover slides (skipping cover if policy specifies), never duplicated, never colliding with `safe_box`.
- **Consistent typography palette**: Prefer ≤ 2 Latin + ≤ 2 East Asian font families across the entire deck.
- **Zero leftover template sample slides or prompt strings** (`"Click to add..."`, `"Lorem ipsum"`).
