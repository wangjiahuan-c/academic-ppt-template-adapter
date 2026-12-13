# Template OOXML Inheritance, `.potx` Handling & Font Governance Guide

This reference explains how `inspect_template_ooxml.py` and `adapt_and_build_deck.py` achieve **verifiable Slide Master, Slide Layout, and Placeholder inheritance** instead of superficial visual mimicry.

---

## 1. Why True OOXML Inheritance Matters

A common failure in generic AI PPT generation is pasting content into `Blank` slides or overlaying arbitrary floating rectangles on top of a default presentation. That breaks downstream scientific workflows because:
- Changing the institutional Slide Master later does not propagate to slides.
- Slides 4..N frequently retain an old deck's master, fonts, margins, or footer bars.
- Leftover template sample slides or empty `"Click to add text"` placeholders leak into PDF export.
- `.potx` (PowerPoint Template) files fail to open in `python-pptx` unless their OOXML content type is rewritten cleanly.

### How This Skill Enforces Inheritance
1. **Transparent `.potx` Conversion (`ensure_openable_pptx`)**:
   - Inspects `[Content_Types].xml`. When `application/vnd.openxmlformats-officedocument.presentationml.template.main+xml` is detected, rewrites ONLY that content-type string to `presentation.main+xml` into a working `.pptx` copy, preserving 100% of `ppt/slideMasters/*`, `ppt/slideLayouts/*`, `ppt/theme/*`, `ppt/notesMasters/*`, and embedded master media.
2. **Clean Sample Slide Removal (`clear_template_sample_slides`)**:
   - Removes template placeholder/sample slides by iterating `<p:sldIdLst>`, calling `prs.part.drop_rel(rId)` for every dropped slide, and removing `<p:sldId>`. This guarantees zero dangling `.rels` pointers and zero PowerPoint "repair file" dialogs.
3. **Layout-Role Classification & Top-Title Alignment**:
   - Classifies each layout in the target template (`cover`, `section`, `content`, `two_column`, `comparison`, `figure_focus`, `title_only`, `blank`) while checking title placeholder vertical position (`top < 0.30 * slide_h`).
   - Avoids accidentally mapping multi-figure or data slides onto bottom-title layouts (such as PowerPoint's built-in `Picture with Caption`, whose `Title 1` sits at `top ≈ 4.8 in`), thereby eliminating title coordinate drift and title-vs-figure overlap.
4. **Placeholder-First Population + Explicit Fallback Logging**:
   - Writes titles into `slide.shapes.title` and body/column content into `BODY`/`OBJECT`/`CONTENT` placeholders whenever present.
   - Removes unused non-footer placeholders (`_remove_shape_element`) so zero `"Click to add text"` boxes leak into exported PDFs.
   - When a target layout lacks a needed slot (e.g., two-column content on a template that only ships `Title and Content` and `Title Only`), places a master-aligned frame strictly inside `safe_box` and logs `placeholder_fallback:<slot>` in `change_log.json`.

---

## 2. Master & Layout Chrome Collision Avoidance (`safe_box`)

Institutional templates almost always place non-placeholder chrome inside `slideMaster1.xml` or `slideLayout*.xml`:
- University/conference logos in the upper-right or lower-left corner
- Top colored header banners or bottom accent stripes
- Left or right vertical navigation sidebars

`inspect_template_ooxml.py` scans every non-placeholder shape on each Slide Master and Slide Layout (ignoring full-bleed background fills covering `>= 75%` of slide area), classifies its zone (`top_chrome`, `bottom_chrome`, `left_sidebar`, `right_sidebar`, `body_obstacle`), and computes a layout-specific **`safe_box`** subtracting:
- Title placeholder bounding box (whether top or bottom)
- Footer / Slide Number / Date placeholder bands
- All master & layout chrome zones plus a clearance gutter (`>= 0.12 in`)

Every content box, figure slot, table, and chart is constrained strictly inside `safe_box`, and `audit_consistency_and_evidence.py` independently verifies `master_chrome_collisions == 0`.

---

## 3. Dual-Script OOXML Font Binding (`a:latin` + `a:ea`) & Metric Fallbacks

### The Linux LibreOffice Font-Substitution Trap
Many institutional `.pptx`/`.potx` templates specify Windows/macOS fonts (`Calibri`, `Arial`, `Times New Roman`, `Cambria`, `Microsoft YaHei`, `SimHei`, `PingFang SC`) that are NOT installed in Linux Harbor containers. When LibreOffice converts `.pptx` → `.pdf`, it silently substitutes a missing font (often with `DejaVu Sans`, which is **~10–12% wider** than `Calibri`!). That silent metric expansion causes wrapped lines to grow by 1–2 lines and overflow text boxes.

Similarly, setting only `run.font.name` in `python-pptx` sets `<a:latin>`, leaving `<a:ea>` unset — which causes Chinese characters in mixed EN/ZH slides to fall back unpredictably or render as tofu (`□□□`).

### Our Governance Protocol
1. **Runtime Discovery**: `inspect_case_and_env.py` inventories installed system fonts via `fc-list` (with filesystem scan fallback).
2. **Metric-Compatible Fallback Registry (`templates/font_fallback_registry.json`)**:
   - `Calibri` → `Carlito` (1.00×) → `Liberation Sans` (1.04×) → `Noto Sans` (1.05×) → `DejaVu Sans` (1.12×)
   - `Arial` / `Helvetica` → `Liberation Sans` (1.00×) / `Arimo` (1.00×)
   - `Times New Roman` → `Liberation Serif` (1.00×) / `Tinos` (1.00×)
   - `Cambria` → `Caladea` (1.00×)
   - `Microsoft YaHei` / `SimHei` / `PingFang SC` → `Noto Sans CJK SC` / `Noto Sans SC` / `WenQuanYi Zen Hei`
3. **Width-Factor Pre-Compensation**: When only a wider fallback (e.g., `1.08×` or `1.12×`) is installed, `plan_template_adaptation.py` multiplies simulated text widths by `width_factor` BEFORE generating the deck, guaranteeing zero post-export line overflow!
4. **Explicit Dual-Script XML**: Every text run explicitly writes `<a:latin typeface="..."/>`, `<a:ea typeface="..."/>`, and `<a:cs typeface="..."/>`, and records every font substitution in `change_log.json` and `render_verification.json`.
