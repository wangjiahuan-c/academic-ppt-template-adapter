# OOXML Template Inheritance & Pure-Stdlib Engineering Guide

## 1. Why Pure-Stdlib OOXML Beats `python-pptx`-Only Scripts in Sandboxed Containers

Harbor and headless scientific containers frequently omit `python-pptx`, `lxml`, `Pillow`, or `pip` network access. `scripts/ooxml_engine.py` operates strictly on Python's standard library (`zipfile`, `xml.etree.ElementTree`, `struct`) so the full pipeline executes reliably in any Python 3.9+ environment while guaranteeing Microsoft PowerPoint 16 and LibreOffice Impress compatibility.

## 2. Byte-for-Byte Template Cloning & Clean `.potx` Conversion

1. **`.potx` / `.ppsx` Handling**: `ensure_openable_pptx()` copies the archive into `/app/work/` and replaces only the main presentation content-type in `[Content_Types].xml`:
   - `presentationml.template.main+xml` → `presentationml.presentation.main+xml`
   - Every Slide Master, Slide Layout, Theme, Logo, Color Map, and Master Drawing is preserved byte-for-byte.
2. **Sample Slide Removal**: Pre-existing template sample slides (`ppt/slides/slide*.xml`, `_rels`, `notesSlides`, `presentation.xml` `<p:sldId>`, `presentation.xml.rels`, and `[Content_Types].xml` overrides) are cleanly removed during ZIP reconstruction. `docProps/app.xml` updates `<Slides>` / `<Notes>` and strips stale `<HeadingPairs>` / `<TitlesOfParts>` so PowerPoint shows zero repair dialogs.
3. **PowerPoint 16 `notesMaster` Dedicated Theme Rule**: Microsoft PowerPoint 16 rejects presentations whose `notesMaster1.xml` shares the same `ppt/theme/theme1.xml` part as `slideMaster1.xml`. Whenever speaker notes are written and the template lacks a `notesMaster`, `OOXMLDeckBuilder` automatically injects `ppt/notesMasters/notesMaster1.xml` paired with its **own dedicated** `ppt/theme/theme{N+1}.xml` and registers both in `[Content_Types].xml` and `presentation.xml.rels`.

## 3. True Placeholder Inheritance (`<p:ph>`) vs Destructive Floating Boxes

- Every slide `ppt/slides/slide{k}.xml` links via `ppt/slides/_rels/slide{k}.xml.rels` to its chosen target `../slideLayouts/slideLayout{L}.xml`.
- Populated placeholders emit `<p:nvPr><p:ph type="..." idx="..."/></p:nvPr>` matching the layout's exact attributes:
  - **Geometry Inheritance**: When a placeholder's inherited layout bbox already sits safely inside `safe_box` and does not require a horizontal split, `<p:spPr/>` is left **empty** so PowerPoint and LibreOffice inherit position, size, margins, and master styles natively.
  - **Split-Layout Preservation**: When placing text beside a figure on a single-body layout, the builder **retains `<p:ph type="body" idx="..."/>`** while applying a safe left-column `<a:xfrm>`, preserving native placeholder lineage instead of deleting the placeholder.
  - **Zero Prompt Leaks**: Unused layout placeholders are simply not emitted on the slide, mathematically eliminating `"Click to add text"` / `"单击此处添加文本"` leaks in PDF export.

## 4. Dual-Script Fonts (`a:latin` + `a:ea` + `a:cs`) & XML Hygiene

- Every `<a:rPr>` writes explicit `<a:latin>`, `<a:ea>`, and `<a:cs>` in strict DrawingML XSD child order (`a:solidFill` → `a:latin` → `a:ea` → `a:cs`).
- All text passes through `sanitize_xml_text()` (removing illegal XML 1.0 control characters) and `xml_escape()` (preventing literal `&`, `<`, `>` from corrupting OOXML parts).
- Inline scientific markup (`**bold**`, `*italic*`, `_{sub}`, `^{sup}`) compiles directly into native `<a:rPr b="1"/>`, `<a:rPr i="1"/>`, `<a:rPr baseline="-25000"/>`, and `<a:rPr baseline="30000"/>`.
