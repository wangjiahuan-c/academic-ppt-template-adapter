#!/usr/bin/env python3
"""Pure-Python Standard Library OOXML Presentation Engine (`ooxml_engine.py`).

Zero third-party dependencies (NO python-pptx, NO lxml, NO Pillow required).
Optional Pillow / rsvg-convert / pdftoppm are leveraged automatically if available
for figure trimming or vector rasterization, with safe pure-stdlib fallbacks.

Provides:
1. `ensure_openable_pptx`: transparent .potx -> .pptx conversion preserving all bytes.
2. `create_clean_academic_template`: pure-stdlib valid PPTX master/layout generator (for Case E & self-tests).
3. `inspect_template_ooxml`: deep ZIP/XML inspection of masters, layouts, placeholders, clrMap, theme, chrome, safe_box, WCAG palette, and font fallbacks.
4. `extract_starting_deck_ooxml`: full slide/text/inline-markup/table/chart/image/notes extractor with pre-adaptation defect diagnostics.
5. `OOXMLDeckBuilder`: byte-for-byte template-cloning, true-inheritance slide/table/chart/figure/notes PPTX writer.
6. `read_built_deck_ooxml`: independent pure-stdlib OOXML deck verifier & geometry/inheritance/font/contrast reader.
"""

from __future__ import annotations

import copy
import io
import math
import posixpath
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

from scripts import (
    EMU_PER_INCH,
    NS,
    blend_hex,
    classify_aspect_ratio,
    contains_cjk,
    contrast_ratio,
    emu_to_in,
    emu_to_pt,
    get_preset_for_aspect,
    in_to_emu,
    is_dark_color,
    load_font_registry,
    load_typography_presets,
    normalize_hex,
    parse_inline_markup,
    pick_best_contrast_color,
    probe_image_bytes,
    probe_image_file,
    pt_to_emu,
    rect_area,
    rect_intersection_area,
    sanitize_xml_text,
    sha256_file,
    strip_inline_markup,
    xml_escape,
)

# Register canonical OOXML prefixes so ET.tostring never invents broken ns0 prefixes on mutated parts
for _pfx, _uri in [
    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    ("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
    ("p", "http://schemas.openxmlformats.org/presentationml/2006/main"),
    ("c", "http://schemas.openxmlformats.org/drawingml/2006/chart"),
    ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
    ("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main"),
    ("a14", "http://schemas.microsoft.com/office/drawing/2010/main"),
]:
    ET.register_namespace(_pfx, _uri)

REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"

CT_PRES = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_TMPL = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
CT_SHOW = "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

IMAGE_CONTENT_TYPES = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "webp": "image/webp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
}

DEFAULT_CLR_SCHEME = {
    "dk1": "111827",
    "lt1": "FFFFFF",
    "dk2": "1F2937",
    "lt2": "F3F4F6",
    "accent1": "1D4ED8",
    "accent2": "0F766E",
    "accent3": "B45309",
    "accent4": "6D28D9",
    "accent5": "BE123C",
    "accent6": "0369A1",
    "hlink": "1D4ED8",
    "folHlink": "6D28D9",
}

DEFAULT_CLR_MAP = {
    "bg1": "lt1",
    "tx1": "dk1",
    "bg2": "lt2",
    "tx2": "dk2",
    "accent1": "accent1",
    "accent2": "accent2",
    "accent3": "accent3",
    "accent4": "accent4",
    "accent5": "accent5",
    "accent6": "accent6",
    "hlink": "hlink",
    "folHlink": "folHlink",
}

PH_TYPE_CANON = {
    "title": "TITLE",
    "ctrTitle": "CENTER_TITLE",
    "subTitle": "SUBTITLE",
    "body": "BODY",
    "obj": "OBJECT",
    "pic": "PICTURE",
    "tbl": "TABLE",
    "chart": "CHART",
    "ftr": "FOOTER",
    "sldNum": "SLIDE_NUMBER",
    "dt": "DATE",
    "hdr": "HEADER",
    "sldImg": "SLIDE_IMAGE",
    "media": "MEDIA",
    "clipArt": "CLIP_ART",
    "dgm": "DIAGRAM",
}

FIG_REF_RE = re.compile(
    r"\b(?:Fig(?:ure)?s?\.?\s*\d+[A-Za-z]?|Extended\s+Data\s+Fig\.?\s*\d+[A-Za-z]?)\b|图\s*\d+[A-Za-z]?",
    re.IGNORECASE,
)
TBL_REF_RE = re.compile(r"\b(?:Table\s*\d+[A-Za-z]?|Tab\.?\s*\d+[A-Za-z]?)\b|表\s*\d+[A-Za-z]?", re.IGNORECASE)
METRIC_RE = re.compile(
    r"(?:(?:\b\d+(?:\.\d+)?)\s*(?:%|±\s*\d+(?:\.\d+)?%?|ms|s|min|h|Hz|kHz|MHz|GHz|nm|μm|um|mm|cm|m|km|mg|g|kg|mL|L|mol|mM|μM|K|°C|eV|meV|GeV|TeV|W|mW|kW|V|mV|A|mA|Pa|kPa|MPa|GPa|bar|atm|dB|fps|FLOPs|M|B)\b|"
    r"(?:p\s*[<≤=]\s*0?\.\d+(?:e-?\d+)?)|(?:R\^?2\s*=\s*0?\.\d+)|(?:n\s*=\s*\d+(?:,\d+)*)|(?:F1\s*=\s*\d+(?:\.\d+)?%?))",
    re.IGNORECASE,
)


def normalize_ref_id(raw: str) -> str:
    s = re.sub(r"\s+", " ", (raw or "").strip())
    s = re.sub(r"^Figures?\b\.?\s*", "Fig. ", s, flags=re.IGNORECASE)
    s = re.sub(r"^Fig\b\.?\s*", "Fig. ", s, flags=re.IGNORECASE)
    s = re.sub(r"^Tables?\b\.?\s*", "Table ", s, flags=re.IGNORECASE)
    s = re.sub(r"^Tab\b\.?\s*", "Table ", s, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", s).strip()


def extract_refs_and_metrics(text: str) -> Tuple[List[str], List[str], List[str]]:
    figs = sorted({normalize_ref_id(m.group(0)) for m in FIG_REF_RE.finditer(text or "")})
    tbls = sorted({normalize_ref_id(m.group(0)) for m in TBL_REF_RE.finditer(text or "")})
    metrics: List[str] = []
    seen: set[str] = set()
    for m in METRIC_RE.finditer(text or ""):
        val = re.sub(r"\s+", " ", m.group(0).strip())
        if val not in seen:
            seen.add(val)
            metrics.append(val)
    return figs, tbls, metrics[:80]


def _rels_path_for(part_path: str) -> str:
    d, f = posixpath.split(part_path)
    return posixpath.join(d, "_rels", f + ".rels") if d else f"_rels/{f}.rels"


def _resolve_target(part_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = posixpath.dirname(part_path)
    return posixpath.normpath(posixpath.join(base, target))


def _parse_rels(zf: zipfile.ZipFile, part_path: str) -> Dict[str, Dict[str, str]]:
    rp = _rels_path_for(part_path)
    out: Dict[str, Dict[str, str]] = {}
    if rp not in zf.namelist():
        return out
    try:
        root = ET.fromstring(zf.read(rp))
    except Exception:
        return out
    for rel in root:
        if not rel.tag.endswith("Relationship"):
            continue
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        tmode = rel.attrib.get("TargetMode", "")
        if rid:
            out[rid] = {
                "id": rid,
                "type": rtype,
                "target": target,
                "resolved": target if tmode == "External" else _resolve_target(part_path, target),
                "mode": tmode,
            }
    return out


def _apply_color_transforms(hex_col: str, elem: ET.Element) -> str:
    """Apply basic OOXML DrawingML color modifiers (lumMod/lumOff/tint/shade)."""
    r, g, b = int(hex_col[0:2], 16), int(hex_col[2:4], 16), int(hex_col[4:6], 16)
    for child in elem:
        tag = child.tag.split("}")[-1]
        val_s = child.attrib.get("val")
        if not val_s:
            continue
        try:
            v = float(val_s) / 100000.0
        except Exception:
            continue
        if tag == "tint":
            r = int(round(r + (255 - r) * (1.0 - v)))
            g = int(round(g + (255 - g) * (1.0 - v)))
            b = int(round(b + (255 - b) * (1.0 - v)))
        elif tag == "shade":
            r = int(round(r * v))
            g = int(round(g * v))
            b = int(round(b * v))
        elif tag == "lumMod":
            r = min(255, int(round(r * v)))
            g = min(255, int(round(g * v)))
            b = min(255, int(round(b * v)))
        elif tag == "lumOff":
            r = max(0, min(255, int(round(r + 255 * v))))
            g = max(0, min(255, int(round(g + 255 * v))))
            b = max(0, min(255, int(round(b + 255 * v))))
    return f"{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"


def extract_color_from_elem(
    elem: Optional[ET.Element],
    clr_scheme: Dict[str, str],
    clr_map: Optional[Dict[str, str]] = None,
) -> Optional[str]:
    if elem is None:
        return None
    cmap = clr_map or DEFAULT_CLR_MAP
    srgb = elem.find("a:srgbClr", NS)
    if srgb is not None and srgb.attrib.get("val"):
        base = normalize_hex(srgb.attrib["val"])
        return _apply_color_transforms(base, srgb)
    sys_clr = elem.find("a:sysClr", NS)
    if sys_clr is not None:
        val = sys_clr.attrib.get("lastClr") or sys_clr.attrib.get("val")
        if val and len(val) == 6:
            return _apply_color_transforms(normalize_hex(val), sys_clr)
    scheme = elem.find("a:schemeClr", NS)
    if scheme is not None and scheme.attrib.get("val"):
        key = scheme.attrib["val"]
        mapped = cmap.get(key, DEFAULT_CLR_MAP.get(key, key))
        if mapped in clr_scheme:
            return _apply_color_transforms(clr_scheme[mapped], scheme)
    return None


def _parse_xfrm_in(elem: Optional[ET.Element]) -> Optional[Dict[str, float]]:
    if elem is None:
        return None
    xfrm = elem.find("a:xfrm", NS)
    if xfrm is None:
        xfrm = elem.find("p:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        x = int(off.attrib.get("x", "0"))
        y = int(off.attrib.get("y", "0"))
        cx = int(ext.attrib.get("cx", "0"))
        cy = int(ext.attrib.get("cy", "0"))
        return {
            "left": emu_to_in(x),
            "top": emu_to_in(y),
            "width": emu_to_in(cx),
            "height": emu_to_in(cy),
        }
    except Exception:
        return None


def _resolve_bg_hex(root: ET.Element, clr_scheme: Dict[str, str], clr_map: Dict[str, str]) -> Optional[str]:
    bg = root.find("p:cSld/p:bg", NS)
    if bg is None:
        return None
    bg_pr = bg.find("p:bgPr", NS)
    if bg_pr is not None:
        solid = bg_pr.find("a:solidFill", NS)
        if solid is not None:
            return extract_color_from_elem(solid, clr_scheme, clr_map)
        grad = bg_pr.find("a:gradFill", NS)
        if grad is not None:
            gs = grad.find(".//a:gs", NS)
            if gs is not None:
                return extract_color_from_elem(gs, clr_scheme, clr_map)
    bg_ref = bg.find("p:bgRef", NS)
    if bg_ref is not None:
        return extract_color_from_elem(bg_ref, clr_scheme, clr_map)
    return None


def ensure_openable_pptx(src_path: Path, work_dir: Path) -> Tuple[Path, bool]:
    """Convert .potx / .ppsx (template/slideshow content type) to a standard .pptx cleanly."""
    needs_convert = src_path.suffix.lower() in (".potx", ".ppsx")
    if not needs_convert:
        try:
            with zipfile.ZipFile(src_path, "r") as zf:
                if "[Content_Types].xml" in zf.namelist():
                    ct = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                    if CT_TMPL in ct or CT_SHOW in ct:
                        needs_convert = True
        except Exception:
            pass
    if not needs_convert:
        return src_path, False

    work_dir.mkdir(parents=True, exist_ok=True)
    out_pptx = work_dir / f"{src_path.stem}_converted_from_potx.pptx"
    with zipfile.ZipFile(src_path, "r") as zin, zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8", errors="replace")
                text = text.replace(CT_TMPL, CT_PRES).replace(CT_SHOW, CT_PRES)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    return out_pptx, True


# ---------------------------------------------------------------------------
# Clean Academic Template Generator (100% pure stdlib, valid OOXML)
# ---------------------------------------------------------------------------

def create_clean_academic_template(
    out_path: Path,
    aspect: str = "16:9",
    dark: bool = False,
    accent1: Optional[str] = None,
    accent2: Optional[str] = None,
    latin_font: str = "Carlito",
    ea_font: str = "Noto Sans CJK SC",
    add_header_bar: bool = True,
    add_corner_logo_bar: bool = False,
    add_sample_slides: int = 0,
) -> Path:
    """Create a 100% PowerPoint- & LibreOffice-valid academic .pptx template using pure stdlib."""
    if aspect == "4:3":
        sw_in, sh_in = 10.0, 7.5
        sld_sz_type = ' type="screen4x3"'
    elif aspect == "16:10":
        sw_in, sh_in = 12.8, 8.0
        sld_sz_type = ""
    else:
        sw_in, sh_in = 13.3333, 7.5
        sld_sz_type = ""
    sw, sh = (12192000, 6858000) if aspect == "16:9" else (in_to_emu(sw_in), in_to_emu(sh_in))

    bg_hex = "0F172A" if dark else "FFFFFF"
    bg2_hex = "1E293B" if dark else "F1F5F9"
    tx_hex = "F8FAFC" if dark else "0F172A"
    tx2_hex = "CBD5E1" if dark else "334155"
    ac1 = normalize_hex(accent1 or ("38BDF8" if dark else "1D4ED8"))
    ac2 = normalize_hex(accent2 or ("34D399" if dark else "0F766E"))

    lf = xml_escape(latin_font)
    ef = xml_escape(ea_font)

    ct_overrides = [
        f'  <Override PartName="/ppt/presentation.xml" ContentType="{CT_PRES}"/>',
        '  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        f'  <Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="{CT_NOTES_MASTER}"/>',
        '  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '  <Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
        '  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
        '  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
        '  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(1, 6):
        ct_overrides.append(
            f'  <Override PartName="/ppt/slideLayouts/slideLayout{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        )
    for i in range(1, add_sample_slides + 1):
        ct_overrides.append(
            f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="{CT_SLIDE}"/>'
        )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
        '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
        '  <Default Extension="xml" ContentType="application/xml"/>\n'
        '  <Default Extension="png" ContentType="image/png"/>\n'
        '  <Default Extension="jpg" ContentType="image/jpeg"/>\n'
        '  <Default Extension="jpeg" ContentType="image/jpeg"/>\n'
        + "\n".join(ct_overrides)
        + "\n</Types>\n"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>\n'
        '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>\n'
        '  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>\n'
        '</Relationships>\n'
    )

    pres_rels_lines = [
        f'  <Relationship Id="rId1" Type="{REL_MASTER}" Target="slideMasters/slideMaster1.xml"/>',
        f'  <Relationship Id="rId2" Type="{REL_NOTES_MASTER}" Target="notesMasters/notesMaster1.xml"/>',
        f'  <Relationship Id="rId3" Type="{REL_THEME}" Target="theme/theme1.xml"/>',
        '  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
        '  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
        '  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>',
    ]
    sld_id_lines = []
    for i in range(1, add_sample_slides + 1):
        rid = f"rId{6 + i}"
        pres_rels_lines.append(f'  <Relationship Id="{rid}" Type="{REL_SLIDE}" Target="slides/slide{i}.xml"/>')
        sld_id_lines.append(f'    <p:sldId id="{255 + i}" r:id="{rid}"/>')

    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        + "\n".join(pres_rels_lines)
        + "\n</Relationships>\n"
    )

    sld_id_block = (
        "  <p:sldIdLst>\n" + "\n".join(sld_id_lines) + "\n  </p:sldIdLst>\n"
        if sld_id_lines
        else ""
    )
    presentation_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">\n'
        '  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>\n'
        '  <p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>\n'
        + sld_id_block
        + f'  <p:sldSz cx="{sw}" cy="{sh}"{sld_sz_type}/>\n'
        '  <p:notesSz cx="6858000" cy="9144000"/>\n'
        '</p:presentation>\n'
    )

    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AcademicCleanTheme">\n'
        '  <a:themeElements>\n'
        '    <a:clrScheme name="AcademicClean">\n'
        f'      <a:dk1><a:srgbClr val="{"0F172A" if not dark else "0F172A"}"/></a:dk1>\n'
        f'      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>\n'
        f'      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>\n'
        f'      <a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>\n'
        f'      <a:accent1><a:srgbClr val="{ac1}"/></a:accent1>\n'
        f'      <a:accent2><a:srgbClr val="{ac2}"/></a:accent2>\n'
        '      <a:accent3><a:srgbClr val="D97706"/></a:accent3>\n'
        '      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>\n'
        '      <a:accent5><a:srgbClr val="E11D48"/></a:accent5>\n'
        '      <a:accent6><a:srgbClr val="0284C7"/></a:accent6>\n'
        f'      <a:hlink><a:srgbClr val="{ac1}"/></a:hlink>\n'
        '      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>\n'
        '    </a:clrScheme>\n'
        '    <a:fontScheme name="AcademicFonts">\n'
        '      <a:majorFont>\n'
        f'        <a:latin typeface="{lf}"/>\n'
        f'        <a:ea typeface="{ef}"/>\n'
        f'        <a:cs typeface="{lf}"/>\n'
        f'        <a:font script="Hans" typeface="{ef}"/>\n'
        '      </a:majorFont>\n'
        '      <a:minorFont>\n'
        f'        <a:latin typeface="{lf}"/>\n'
        f'        <a:ea typeface="{ef}"/>\n'
        f'        <a:cs typeface="{lf}"/>\n'
        f'        <a:font script="Hans" typeface="{ef}"/>\n'
        '      </a:minorFont>\n'
        '    </a:fontScheme>\n'
        '    <a:fmtScheme name="AcademicFmt">\n'
        '      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>\n'
        '      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>\n'
        '      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>\n'
        '      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>\n'
        '    </a:fmtScheme>\n'
        '  </a:themeElements>\n'
        '</a:theme>\n'
    )

    # Master chrome shapes (top accent rule + optional corner logo badge)
    master_chrome = []
    next_id = 10
    if add_header_bar:
        bar_h = in_to_emu(0.08)
        master_chrome.append(
            f'      <p:sp><p:nvSpPr><p:cNvPr id="{next_id}" name="MasterTopAccentBar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{sw}" cy="{bar_h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{ac1}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>'
        )
        next_id += 1
    if add_corner_logo_bar:
        lx = in_to_emu(sw_in - 1.45)
        ly = in_to_emu(0.14)
        lw = in_to_emu(1.15)
        lh = in_to_emu(0.42)
        master_chrome.append(
            f'      <p:sp><p:nvSpPr><p:cNvPr id="{next_id}" name="MasterCornerLogoBadge"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{lx}" y="{ly}"/><a:ext cx="{lw}" cy="{lh}"/></a:xfrm>'
            f'<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{ac2}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            f'<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1000" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>LAB LOGO</a:t></a:r></a:p></p:txBody></p:sp>'
        )
        next_id += 1

    clr_map_attr = (
        'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"'
        if dark
        else 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"'
    )

    m_title_x, m_title_y = in_to_emu(0.55), in_to_emu(0.28)
    m_title_w, m_title_h = in_to_emu(sw_in - (2.15 if add_corner_logo_bar else 1.10)), in_to_emu(0.82)
    m_body_x, m_body_y = in_to_emu(0.55), in_to_emu(1.26)
    m_body_w, m_body_h = in_to_emu(sw_in - 1.10), in_to_emu(sh_in - 1.80)
    m_ftr_y, m_ftr_h = in_to_emu(sh_in - 0.42), in_to_emu(0.30)

    slide_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
        '  <p:cSld>\n'
        f'    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>\n'
        '    <p:spTree>\n'
        '      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
        '      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
        + ("\n".join(master_chrome) + "\n" if master_chrome else "")
        + f'      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{m_title_x}" y="{m_title_y}"/><a:ext cx="{m_title_w}" cy="{m_title_h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        f'      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{m_body_x}" y="{m_body_y}"/><a:ext cx="{m_body_w}" cy="{m_body_h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        f'      <p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" idx="10"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{in_to_emu(0.55)}" y="{m_ftr_y}"/><a:ext cx="{in_to_emu(sw_in - 2.30)}" cy="{m_ftr_h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        f'      <p:sp><p:nvSpPr><p:cNvPr id="5" name="Slide Number Placeholder 4"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" idx="11"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{in_to_emu(sw_in - 1.55)}" y="{m_ftr_y}"/><a:ext cx="{in_to_emu(1.00)}" cy="{m_ftr_h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        '    </p:spTree>\n'
        '  </p:cSld>\n'
        f'  <p:clrMap {clr_map_attr} accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>\n'
        '  <p:sldLayoutIdLst>\n'
        '    <p:sldLayoutId id="2147483649" r:id="rId1"/>\n'
        '    <p:sldLayoutId id="2147483650" r:id="rId2"/>\n'
        '    <p:sldLayoutId id="2147483651" r:id="rId3"/>\n'
        '    <p:sldLayoutId id="2147483652" r:id="rId4"/>\n'
        '    <p:sldLayoutId id="2147483653" r:id="rId5"/>\n'
        '  </p:sldLayoutIdLst>\n'
        '  <p:txStyles>\n'
        f'    <p:titleStyle><a:lvl1pPr><a:defRPr sz="2600" b="1"><a:solidFill><a:srgbClr val="{tx_hex}"/></a:solidFill><a:latin typeface="{lf}"/><a:ea typeface="{ef}"/></a:defRPr></a:lvl1pPr></p:titleStyle>\n'
        f'    <p:bodyStyle><a:lvl1pPr><a:defRPr sz="1600"><a:solidFill><a:srgbClr val="{tx_hex}"/></a:solidFill><a:latin typeface="{lf}"/><a:ea typeface="{ef}"/></a:defRPr></a:lvl1pPr></p:bodyStyle>\n'
        f'    <p:otherStyle><a:lvl1pPr><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="{tx2_hex}"/></a:solidFill><a:latin typeface="{lf}"/><a:ea typeface="{ef}"/></a:defRPr></a:lvl1pPr></p:otherStyle>\n'
        '  </p:txStyles>\n'
        '</p:sldMaster>\n'
    )

    master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        f'  <Relationship Id="rId1" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>\n'
        f'  <Relationship Id="rId2" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout2.xml"/>\n'
        f'  <Relationship Id="rId3" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout3.xml"/>\n'
        f'  <Relationship Id="rId4" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout4.xml"/>\n'
        f'  <Relationship Id="rId5" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout5.xml"/>\n'
        f'  <Relationship Id="rId6" Type="{REL_THEME}" Target="../theme/theme1.xml"/>\n'
        '</Relationships>\n'
    )

    layout_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        f'  <Relationship Id="rId1" Type="{REL_MASTER}" Target="../slideMasters/slideMaster1.xml"/>\n'
        '</Relationships>\n'
    )

    def _ph_sp(sid: int, name: str, ph_attrs: str, x: int, y: int, cx: int, cy: int, anchor: str = "t") -> str:
        return (
            f'      <p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr><p:ph {ph_attrs}/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr anchor="{anchor}"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
        )

    def _wrap_layout(name: str, ltype: str, shapes: List[str]) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="{ltype}" preserve="1">\n'
            f'  <p:cSld name="{xml_escape(name)}">\n'
            '    <p:spTree>\n'
            '      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
            '      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
            + "\n".join(shapes)
            + "\n    </p:spTree>\n  </p:cSld>\n  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n</p:sldLayout>\n"
        )

    ftr_ph = _ph_sp(10, "Footer Placeholder", 'type="ftr" idx="10"', in_to_emu(0.55), m_ftr_y, in_to_emu(sw_in - 2.30), m_ftr_h)
    num_ph = _ph_sp(11, "Slide Number Placeholder", 'type="sldNum" idx="11"', in_to_emu(sw_in - 1.55), m_ftr_y, in_to_emu(1.00), m_ftr_h)

    col_gap = 0.28
    col_w = (sw_in - 1.10 - col_gap) / 2.0
    layouts = {
        1: _wrap_layout("Title Slide", "title", [
            _ph_sp(2, "Title 1", 'type="ctrTitle"', in_to_emu(0.80), in_to_emu(sh_in * 0.24), in_to_emu(sw_in - 1.60), in_to_emu(1.75), "b"),
            _ph_sp(3, "Subtitle 2", 'type="subTitle" idx="1"', in_to_emu(0.80), in_to_emu(sh_in * 0.52), in_to_emu(sw_in - 1.60), in_to_emu(1.85), "t"),
        ]),
        2: _wrap_layout("Title and Content", "obj", [
            _ph_sp(2, "Title 1", 'type="title"', m_title_x, m_title_y, m_title_w, m_title_h, "ctr"),
            _ph_sp(3, "Content Placeholder 2", 'type="body" idx="1"', m_body_x, m_body_y, m_body_w, m_body_h, "t"),
            ftr_ph,
            num_ph,
        ]),
        3: _wrap_layout("Two Content", "twoObj", [
            _ph_sp(2, "Title 1", 'type="title"', m_title_x, m_title_y, m_title_w, m_title_h, "ctr"),
            _ph_sp(3, "Content Placeholder Left", 'type="body" idx="1"', m_body_x, m_body_y, in_to_emu(col_w), m_body_h, "t"),
            _ph_sp(4, "Content Placeholder Right", 'type="body" idx="2"', in_to_emu(0.55 + col_w + col_gap), m_body_y, in_to_emu(col_w), m_body_h, "t"),
            ftr_ph,
            num_ph,
        ]),
        4: _wrap_layout("Section Header", "secHead", [
            _ph_sp(2, "Title 1", 'type="title"', in_to_emu(0.80), in_to_emu(sh_in * 0.34), in_to_emu(sw_in - 1.60), in_to_emu(1.30), "b"),
            _ph_sp(3, "Text Placeholder 2", 'type="body" idx="1"', in_to_emu(0.80), in_to_emu(sh_in * 0.54), in_to_emu(sw_in - 1.60), in_to_emu(1.20), "t"),
        ]),
        5: _wrap_layout("Title Only", "titleOnly", [
            _ph_sp(2, "Title 1", 'type="title"', m_title_x, m_title_y, m_title_w, m_title_h, "ctr"),
            ftr_ph,
            num_ph,
        ]),
    }

    notes_master_xml = _minimal_notes_master_xml()
    notes_master_rels = _minimal_notes_master_rels("../theme/theme2.xml")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", presentation_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        zf.writestr("ppt/theme/theme2.xml", theme_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
        zf.writestr("ppt/notesMasters/notesMaster1.xml", notes_master_xml)
        zf.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels", notes_master_rels)
        for idx, lxml_str in layouts.items():
            zf.writestr(f"ppt/slideLayouts/slideLayout{idx}.xml", lxml_str)
            zf.writestr(f"ppt/slideLayouts/_rels/slideLayout{idx}.xml.rels", layout_rels)
        for s_i in range(1, add_sample_slides + 1):
            sample_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
                '  <p:cSld><p:spTree>\n'
                '    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
                '    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
                '    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
                '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Template Sample Slide ' + str(s_i) + ' — Click to add title</a:t></a:r></a:p></p:txBody></p:sp>\n'
                '  </p:spTree></p:cSld>\n  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n</p:sld>\n'
            )
            sample_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
                f'  <Relationship Id="rId1" Type="{REL_LAYOUT}" Target="../slideLayouts/slideLayout2.xml"/>\n'
                '</Relationships>\n'
            )
            zf.writestr(f"ppt/slides/slide{s_i}.xml", sample_xml)
            zf.writestr(f"ppt/slides/_rels/slide{s_i}.xml.rels", sample_rels)

        zf.writestr("ppt/presProps.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')
        zf.writestr("ppt/viewProps.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr></p:viewPr>')
        zf.writestr("ppt/tableStyles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>')
        zf.writestr("docProps/core.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Academic Presentation</dc:title><dc:creator>academic-ppt-template-adapter</dc:creator></cp:coreProperties>')
        zf.writestr("docProps/app.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Academic PPT Template Adapter</Application><Slides>{add_sample_slides}</Slides><Notes>0</Notes></Properties>')
    return out_path


def _minimal_notes_master_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
        '  <p:cSld>\n'
        '    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>\n'
        '    <p:spTree>\n'
        '      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
        '      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
        '      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="3429000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr>'
        '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        '      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        '      <p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="5"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="3884613" y="8685213"/><a:ext cx="2971800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="b"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>\n'
        '    </p:spTree>\n'
        '  </p:cSld>\n'
        '  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>\n'
        '  <p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>\n'
        '</p:notesMaster>\n'
    )


def _minimal_notes_master_rels(theme_rel_target: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        f'  <Relationship Id="rId1" Type="{REL_THEME}" Target="{xml_escape(theme_rel_target)}"/>\n'
        '</Relationships>\n'
    )


# ---------------------------------------------------------------------------
# Deep Pure-Stdlib OOXML Template Inspector
# ---------------------------------------------------------------------------

def _parse_theme_part(zf: zipfile.ZipFile, theme_part: Optional[str]) -> Dict[str, Any]:
    clr_scheme = dict(DEFAULT_CLR_SCHEME)
    font_scheme: Dict[str, Optional[str]] = {
        "major_latin": None, "major_ea": None, "major_cs": None,
        "minor_latin": None, "minor_ea": None, "minor_cs": None,
    }
    theme_name = "default"
    explicit_fonts: set[str] = set()

    if not theme_part:
        themes = sorted(n for n in zf.namelist() if re.match(r"^ppt/theme/theme\d+\.xml$", n))
        theme_part = themes[0] if themes else None

    if theme_part and theme_part in zf.namelist():
        try:
            root = ET.fromstring(zf.read(theme_part))
            theme_name = root.attrib.get("name", "unnamed_theme")
            cs = root.find(".//a:clrScheme", NS)
            if cs is not None:
                for ch in cs:
                    tag = ch.tag.split("}")[-1]
                    c = extract_color_from_elem(ch, clr_scheme)
                    if c:
                        clr_scheme[tag] = c
            fs = root.find(".//a:fontScheme", NS)
            if fs is not None:
                for grp, pfx in (("majorFont", "major"), ("minorFont", "minor")):
                    g = fs.find(f"a:{grp}", NS)
                    if g is None:
                        continue
                    for tag_n, key in (("latin", "latin"), ("ea", "ea"), ("cs", "cs")):
                        fe = g.find(f"a:{tag_n}", NS)
                        if fe is not None and fe.attrib.get("typeface"):
                            tf = fe.attrib["typeface"].strip()
                            if tf:
                                font_scheme[f"{pfx}_{key}"] = tf
                                explicit_fonts.add(tf)
                    for sc in g.findall("a:font", NS):
                        if sc.attrib.get("script") in ("Hans", "Hant") and sc.attrib.get("typeface"):
                            tf = sc.attrib["typeface"].strip()
                            if tf:
                                if not font_scheme[f"{pfx}_ea"]:
                                    font_scheme[f"{pfx}_ea"] = tf
                                explicit_fonts.add(tf)
        except Exception:
            pass

    for name in zf.namelist():
        if not re.match(r"^ppt/(slideMasters|slideLayouts|slides)/.*\.xml$", name):
            continue
        try:
            xroot = ET.fromstring(zf.read(name))
        except Exception:
            continue
        for tag in ("latin", "ea", "cs"):
            for fe in xroot.findall(f".//a:{tag}", NS):
                tf = (fe.attrib.get("typeface") or "").strip()
                if tf and not tf.startswith("+"):
                    explicit_fonts.add(tf)

    return {
        "theme_part": theme_part,
        "theme_name": theme_name,
        "clr_scheme": clr_scheme,
        "font_scheme": font_scheme,
        "explicit_fonts_found": sorted(explicit_fonts),
    }


def _resolve_single_font(
    requested: Optional[str],
    is_cjk: bool,
    installed_idx: Dict[str, str],
    registry: Dict[str, Any],
) -> Dict[str, Any]:
    req = (requested or "").strip() or ("Microsoft YaHei" if is_cjk else "Calibri")

    def _find_installed(name: str) -> Optional[Tuple[str, str]]:
        nl = name.lower()
        if nl in installed_idx:
            return name, installed_idx[nl]
        for k, v in installed_idx.items():
            if nl in k or k in nl:
                return name, v
        return None

    direct = _find_installed(req)
    if direct:
        return {
            "requested": req, "resolved": direct[0], "font_file": direct[1],
            "status": "exact_installed", "width_factor": 1.0, "metric_compatible": True,
        }

    table = registry["cjk_fonts"] if is_cjk else registry["latin_fonts"]
    entry = None
    for k, v in table.items():
        if k.lower() == req.lower():
            entry = v
            break
        if is_cjk and any(al.lower() == req.lower() for al in v.get("aliases", [])):
            entry = v
            break

    if entry:
        for fb in entry.get("fallbacks", []):
            hit = _find_installed(fb["name"])
            if hit:
                return {
                    "requested": req, "resolved": hit[0], "font_file": hit[1],
                    "status": "substituted_metric_compatible" if fb.get("metric_compatible") else "substituted_fallback",
                    "width_factor": float(fb.get("width_factor", 1.05)),
                    "metric_compatible": bool(fb.get("metric_compatible", False)),
                }

    cat = entry.get("category") if entry else ("cjk-sans" if is_cjk else "sans-serif")
    for cand in registry["default_fallbacks_by_category"].get(cat, []):
        hit = _find_installed(cand)
        if hit:
            return {
                "requested": req, "resolved": hit[0], "font_file": hit[1],
                "status": "substituted_category_default",
                "width_factor": 1.05 if not is_cjk else 1.02,
                "metric_compatible": False,
            }

    fc_match = shutil.which("fc-match")
    if fc_match:
        try:
            proc = subprocess.run([fc_match, "-f", "%{family[0]}|%{file}\n", req], capture_output=True, text=True, timeout=6)
            if proc.returncode == 0 and "|" in proc.stdout:
                fam, fp = proc.stdout.strip().splitlines()[0].split("|", 1)
                if fam.strip():
                    return {
                        "requested": req, "resolved": fam.strip(), "font_file": fp.strip() or None,
                        "status": "substituted_fc_match",
                        "width_factor": 1.08, "metric_compatible": False,
                    }
        except Exception:
            pass

    fallback_name = "Noto Sans CJK SC" if is_cjk else "Liberation Sans"
    return {
        "requested": req, "resolved": fallback_name, "font_file": None,
        "status": "unresolved_fallback_declared",
        "width_factor": 1.08, "metric_compatible": False,
    }


def _collect_chrome_and_placeholders(
    root: ET.Element,
    slide_w: float,
    slide_h: float,
    master_ph_boxes: Optional[Dict[Tuple[str, str], Dict[str, float]]] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Extract (placeholders, non_placeholder_chrome) from a slideMaster or slideLayout XML."""
    sp_tree = root.find("p:cSld/p:spTree", NS)
    if sp_tree is None:
        return [], []
    placeholders: List[Dict[str, Any]] = []
    chrome: List[Dict[str, Any]] = []
    m_boxes = master_ph_boxes or {}

    for child in sp_tree:
        tag = child.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        nv = child.find(f"p:nv{tag[0].upper()}{tag[1:]}Pr", NS)
        if nv is None:
            for cand_nv in ("p:nvSpPr", "p:nvPicPr", "p:nvGraphicFramePr", "p:nvCxnSpPr", "p:nvGrpSpPr"):
                nv = child.find(cand_nv, NS)
                if nv is not None:
                    break
        c_nv = nv.find("p:cNvPr", NS) if nv is not None else None
        nv_pr = nv.find("p:nvPr", NS) if nv is not None else None
        name = c_nv.attrib.get("name", tag) if c_nv is not None else tag
        ph_el = nv_pr.find("p:ph", NS) if nv_pr is not None else None

        sp_pr = child.find("p:spPr", NS)
        if sp_pr is None:
            sp_pr = child.find("p:grpSpPr", NS)
        bbox = _parse_xfrm_in(sp_pr) or _parse_xfrm_in(child)

        if ph_el is not None:
            raw_type = ph_el.attrib.get("type", "")
            raw_idx = ph_el.attrib.get("idx", "")
            canon_type = PH_TYPE_CANON.get(raw_type, "OBJECT" if not raw_type else raw_type.upper())
            # Inherit bbox from slideMaster if omitted in slideLayout
            if bbox is None:
                bbox = (
                    m_boxes.get((raw_type, raw_idx))
                    or m_boxes.get((raw_type, ""))
                    or m_boxes.get(("", raw_idx))
                    or m_boxes.get(("body", "1") if canon_type in ("BODY", "OBJECT") else ("title", ""))
                )
            placeholders.append({
                "name": name,
                "raw_type": raw_type,
                "raw_idx": raw_idx,
                "idx": int(raw_idx) if raw_idx.isdigit() else (-1 if not raw_idx else raw_idx),
                "type": canon_type,
                "bbox": bbox or {"left": 0.55, "top": 1.25, "width": round(slide_w - 1.1, 3), "height": round(slide_h - 1.8, 3)},
                "has_explicit_xfrm": _parse_xfrm_in(sp_pr) is not None,
            })
        elif bbox and bbox["width"] > 0.02 and bbox["height"] > 0.02:
            # Skip full-slide background fills/images
            if bbox["width"] >= slide_w * 0.90 and bbox["height"] >= slide_h * 0.85:
                continue
            chrome.append({"name": name, "tag": tag, "bbox": bbox})
    return placeholders, chrome


def _compute_safe_box(
    slide_w: float,
    slide_h: float,
    preset: Dict[str, Any],
    chrome_shapes: List[Dict[str, Any]],
    title_ph: Optional[Dict[str, Any]],
) -> Dict[str, float]:
    m = preset["safe_margins_in"]
    left = float(m["left"])
    right = slide_w - float(m["right"])
    top = float(m["top_header_reserved"])
    bottom = slide_h - float(m["bottom_footer_reserved"])

    if title_ph and title_ph.get("bbox"):
        tb = title_ph["bbox"]
        t_bottom = tb["top"] + tb["height"]
        if 0.4 < t_bottom < slide_h * 0.40:
            top = max(top, t_bottom + 0.14)

    for ch in chrome_shapes:
        b = ch["bbox"]
        cx1, cy1 = b["left"], b["top"]
        cx2, cy2 = cx1 + b["width"], cy1 + b["height"]
        # Top banner / top-corner logo
        if cy2 <= slide_h * 0.25:
            if b["width"] > slide_w * 0.35 or (cy2 > top - 0.15):
                top = max(top, cy2 + 0.14)
        # Bottom footer bar / bottom-corner logo
        elif cy1 >= slide_h * 0.78:
            bottom = min(bottom, cy1 - 0.12)
        # Left sidebar
        elif cx2 <= slide_w * 0.24 and b["height"] >= slide_h * 0.35:
            left = max(left, cx2 + 0.18)
        # Right sidebar
        elif cx1 >= slide_w * 0.76 and b["height"] >= slide_h * 0.35:
            right = min(right, cx1 - 0.18)

    if right - left < slide_w * 0.48:
        left, right = float(m["left"]), slide_w - float(m["right"])
    if bottom - top < slide_h * 0.42:
        top, bottom = float(m["top_header_reserved"]), slide_h - float(m["bottom_footer_reserved"])

    return {
        "left": round(left, 3),
        "top": round(top, 3),
        "width": round(right - left, 3),
        "height": round(bottom - top, 3),
    }


def _build_wcag_palette(bg_hex: str, clr_scheme: Dict[str, str], clr_map: Dict[str, str]) -> Dict[str, Any]:
    bg = normalize_hex(bg_hex, "FFFFFF")
    dark = is_dark_color(bg)

    tx1_key = clr_map.get("tx1", "dk1")
    tx2_key = clr_map.get("tx2", "dk2")
    bg2_key = clr_map.get("bg2", "lt2")
    tx1_col = clr_scheme.get(tx1_key, "F8FAFC" if dark else "111827")
    tx2_col = clr_scheme.get(tx2_key, "CBD5E1" if dark else "374151")

    title_c, title_cr = pick_best_contrast_color(
        bg, [tx1_col, clr_scheme.get("lt1" if dark else "dk1", ""), clr_scheme.get("accent1", "")], min_ratio=4.5
    )
    body_c, body_cr = pick_best_contrast_color(
        bg, [tx1_col, tx2_col, clr_scheme.get("lt1" if dark else "dk1", "")], min_ratio=7.0
    )
    muted_target = blend_hex(body_c, bg, 0.72)
    muted_c, muted_cr = pick_best_contrast_color(bg, [muted_target, tx2_col, body_c], min_ratio=4.5)

    acc1_raw = clr_scheme.get("accent1", "38BDF8" if dark else "1D4ED8")
    acc2_raw = clr_scheme.get("accent2", "34D399" if dark else "0F766E")
    if contrast_ratio(acc1_raw, bg) < 3.5:
        acc1_raw = blend_hex(acc1_raw, "FFFFFF" if dark else "000000", 0.55)
    acc1_c, acc1_cr = pick_best_contrast_color(bg, [acc1_raw, "38BDF8" if dark else "1D4ED8"], min_ratio=3.5)

    if contrast_ratio(acc2_raw, bg) < 3.5:
        acc2_raw = blend_hex(acc2_raw, "FFFFFF" if dark else "000000", 0.55)
    acc2_c, acc2_cr = pick_best_contrast_color(bg, [acc2_raw, "34D399" if dark else "0F766E"], min_ratio=3.5)

    surface_c = blend_hex(clr_scheme.get(bg2_key, bg), "FFFFFF" if dark else "000000", 0.90 if not dark else 0.14)
    if contrast_ratio(body_c, surface_c) < 4.5:
        surface_c = blend_hex(bg, "FFFFFF" if dark else "000000", 0.92 if dark else 0.94)
    border_c = blend_hex(body_c, bg, 0.28)

    tbl_hdr_bg = clr_scheme.get("accent1", "1D4ED8")
    if is_dark_color(bg) and contrast_ratio(tbl_hdr_bg, bg) < 1.6:
        tbl_hdr_bg = blend_hex(tbl_hdr_bg, "FFFFFF", 0.72)
    tbl_hdr_fg, tbl_hdr_cr = pick_best_contrast_color(tbl_hdr_bg, ["FFFFFF", "0F172A"], min_ratio=4.5)
    tbl_alt_bg = blend_hex(bg, "FFFFFF" if dark else "000000", 0.90 if dark else 0.94)
    tbl_hi_bg = blend_hex(acc1_c, bg, 0.22 if dark else 0.14)

    chart_palette: List[str] = []
    for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
        raw = clr_scheme.get(k)
        if raw:
            c = raw if contrast_ratio(raw, bg) >= 2.6 else blend_hex(raw, "FFFFFF" if dark else "000000", 0.55)
            chart_palette.append(c)

    return {
        "background_mode": "dark" if dark else "light",
        "background": bg,
        "title": title_c,
        "body": body_c,
        "muted": muted_c,
        "accent": acc1_c,
        "accent_secondary": acc2_c,
        "surface": surface_c,
        "border": border_c,
        "table_header_bg": tbl_hdr_bg,
        "table_header_fg": tbl_hdr_fg,
        "table_row_alt_bg": tbl_alt_bg,
        "table_highlight_bg": tbl_hi_bg,
        "chart_palette": chart_palette or ["1D4ED8", "0F766E", "D97706", "7C3AED", "E11D48", "0284C7"],
        "contrast_checks": {
            "title_vs_bg": title_cr,
            "body_vs_bg": body_cr,
            "muted_vs_bg": muted_cr,
            "accent_vs_bg": acc1_cr,
            "table_header_fg_vs_bg": tbl_hdr_cr,
            "wcag_aa_normal_pass": min(body_cr, muted_cr, tbl_hdr_cr) >= 4.5 and title_cr >= 3.0,
        },
    }


def _recommend_layouts(layouts: List[Dict[str, Any]]) -> Dict[str, int]:
    if not layouts:
        return {}

    def _score_role(lay: Dict[str, Any], role: str) -> float:
        name = lay["name"].lower()
        types = [p["type"] for p in lay["placeholders"]]
        body_cnt = sum(1 for t in types if t in ("BODY", "OBJECT"))
        has_title = any(t in ("TITLE", "CENTER_TITLE") for t in types)
        has_sub = "SUBTITLE" in types
        has_pic = "PICTURE" in types
        sc = 0.0
        if role == "cover":
            if "CENTER_TITLE" in types:
                sc += 6
            if has_sub:
                sc += 5
            if any(k in name for k in ("title slide", "cover", "封面", "首页", "标题幻灯片")):
                sc += 6
            if body_cnt >= 2:
                sc -= 3
        elif role == "section":
            if any(k in name for k in ("section", "divider", "章节", "过渡", "节标题")):
                sc += 8
            if has_title and body_cnt <= 1:
                sc += 3
        elif role in ("two_column", "text_and_figure", "figure_and_table"):
            if body_cnt >= 2:
                sc += 8
            if any(k in name for k in ("two content", "comparison", "two", "两栏", "比较", "双栏")):
                sc += 6
            if role == "text_and_figure" and has_pic and body_cnt >= 1:
                sc += 7
            if has_title:
                sc += 2
        elif role in ("figure_focus", "multi_figure", "table_data", "chart_data", "kpi_summary"):
            if any(k in name for k in ("title only", "仅标题")):
                sc += 7
            if role == "figure_focus" and has_pic:
                sc += 6
            if has_title and body_cnt == 1:
                sc += 5
            if has_title and body_cnt == 0:
                sc += 4
        else:
            if has_title and body_cnt == 1:
                sc += 8
            if any(k in name for k in ("title and content", "标题和内容", "content", "正文")):
                sc += 6
            if has_title and body_cnt >= 2:
                sc += 3
            if "blank" in name or "空白" in name:
                sc -= 4
        return sc

    roles = [
        "cover", "section", "outline", "content", "two_column",
        "text_and_figure", "figure_focus", "multi_figure",
        "table_data", "chart_data", "figure_and_table",
        "kpi_summary", "limitations", "conclusion", "references",
    ]
    return {r: max(layouts, key=lambda l: _score_role(l, r))["layout_index"] for r in roles}


def inspect_template_ooxml(
    template_path: Path,
    installed_font_index: Dict[str, str],
    work_dir: Path,
) -> Dict[str, Any]:
    """Deep pure-stdlib OOXML inspection of a target .pptx/.potx template."""
    openable, converted_potx = ensure_openable_pptx(template_path, work_dir)
    registry = load_font_registry()

    with zipfile.ZipFile(openable, "r") as zf:
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _parse_rels(zf, "ppt/presentation.xml")

        sld_sz = pres_root.find("p:sldSz", NS)
        sw_emu = int(sld_sz.attrib.get("cx", str(in_to_emu(13.3333)))) if sld_sz is not None else in_to_emu(13.3333)
        sh_emu = int(sld_sz.attrib.get("cy", str(in_to_emu(7.5)))) if sld_sz is not None else in_to_emu(7.5)
        slide_w = emu_to_in(sw_emu)
        slide_h = emu_to_in(sh_emu)
        aspect_label = classify_aspect_ratio(slide_w, slide_h)
        preset = get_preset_for_aspect(aspect_label)

        sample_slide_count = len(pres_root.findall("p:sldIdLst/p:sldId", NS))

        # Locate Slide Masters in presentation order
        master_parts: List[str] = []
        for mid in pres_root.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            rid = mid.attrib.get(f"{{{NS['r']}}}id", "")
            if rid in pres_rels:
                master_parts.append(pres_rels[rid]["resolved"])
        if not master_parts:
            master_parts = sorted(n for n in zf.namelist() if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n))

        masters_info: List[Dict[str, Any]] = []
        layouts_info: List[Dict[str, Any]] = []
        primary_theme = None
        primary_clr_map = dict(DEFAULT_CLR_MAP)
        primary_bg = "FFFFFF"

        global_layout_idx = 0
        for m_i, m_part in enumerate(master_parts):
            if m_part not in zf.namelist():
                continue
            m_root = ET.fromstring(zf.read(m_part))
            m_rels = _parse_rels(zf, m_part)

            # Resolve master's linked theme
            theme_part = next((r["resolved"] for r in m_rels.values() if r["type"] == REL_THEME), None)
            theme_data = _parse_theme_part(zf, theme_part)
            if primary_theme is None:
                primary_theme = theme_data

            clr_map = dict(DEFAULT_CLR_MAP)
            cm_el = m_root.find("p:clrMap", NS)
            if cm_el is not None:
                for k in DEFAULT_CLR_MAP:
                    if k in cm_el.attrib:
                        clr_map[k] = cm_el.attrib[k]

            m_bg = _resolve_bg_hex(m_root, theme_data["clr_scheme"], clr_map)
            if not m_bg:
                bg1_scheme = clr_map.get("bg1", "lt1")
                m_bg = theme_data["clr_scheme"].get(bg1_scheme, "FFFFFF")
            if m_i == 0:
                primary_clr_map = clr_map
                primary_bg = m_bg

            m_phs, m_chrome = _collect_chrome_and_placeholders(m_root, slide_w, slide_h)
            master_ph_boxes: Dict[Tuple[str, str], Dict[str, float]] = {}
            for ph in m_phs:
                if ph["has_explicit_xfrm"]:
                    master_ph_boxes[(ph["raw_type"], ph["raw_idx"])] = ph["bbox"]
                    master_ph_boxes.setdefault((ph["raw_type"], ""), ph["bbox"])
                    master_ph_boxes.setdefault(("", ph["raw_idx"]), ph["bbox"])

            # Collect this master's slideLayouts in sldLayoutIdLst order
            m_layout_parts: List[str] = []
            for lid in m_root.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                lrid = lid.attrib.get(f"{{{NS['r']}}}id", "")
                if lrid in m_rels:
                    m_layout_parts.append(m_rels[lrid]["resolved"])
            if not m_layout_parts:
                m_layout_parts = sorted(r["resolved"] for r in m_rels.values() if r["type"] == REL_LAYOUT)

            masters_info.append({
                "master_index": m_i,
                "part": m_part,
                "theme_part": theme_data["theme_part"],
                "background_hex": m_bg,
                "clr_map": clr_map,
                "layout_count": len(m_layout_parts),
                "chrome_shapes": m_chrome,
            })

            for l_part in m_layout_parts:
                if l_part not in zf.namelist():
                    continue
                l_root = ET.fromstring(zf.read(l_part))
                csld = l_root.find("p:cSld", NS)
                l_name = (csld.attrib.get("name") if csld is not None else "") or posixpath.basename(l_part)
                l_bg = _resolve_bg_hex(l_root, theme_data["clr_scheme"], clr_map) or m_bg
                l_phs, l_chrome = _collect_chrome_and_placeholders(l_root, slide_w, slide_h, master_ph_boxes)
                all_chrome = m_chrome + l_chrome
                title_ph = next((p for p in l_phs if p["type"] in ("TITLE", "CENTER_TITLE")), None)
                safe_box = _compute_safe_box(slide_w, slide_h, preset, all_chrome, title_ph)
                layouts_info.append({
                    "layout_index": global_layout_idx,
                    "master_index": m_i,
                    "master_part": m_part,
                    "layout_part": l_part,
                    "name": l_name,
                    "background_hex": l_bg,
                    "background_mode": "dark" if is_dark_color(l_bg) else "light",
                    "placeholders": l_phs,
                    "chrome_shapes": all_chrome,
                    "safe_box": safe_box,
                })
                global_layout_idx += 1

    if primary_theme is None:
        primary_theme = {
            "theme_part": None, "theme_name": "default",
            "clr_scheme": dict(DEFAULT_CLR_SCHEME),
            "font_scheme": {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None},
            "explicit_fonts_found": [],
        }

    # If the primary content layout has a different bg than master, use content layout bg for WCAG palette
    rec_map = _recommend_layouts(layouts_info)
    content_l = next((l for l in layouts_info if l["layout_index"] == rec_map.get("content", 0)), None)
    effective_bg = content_l["background_hex"] if content_l else primary_bg
    resolved_colors = _build_wcag_palette(effective_bg, primary_theme["clr_scheme"], primary_clr_map)

    fs = primary_theme["font_scheme"]
    lat_maj = _resolve_single_font(fs.get("major_latin"), False, installed_font_index, registry)
    lat_min = _resolve_single_font(fs.get("minor_latin") or fs.get("major_latin"), False, installed_font_index, registry)
    ea_maj = _resolve_single_font(fs.get("major_ea"), True, installed_font_index, registry)
    ea_min = _resolve_single_font(fs.get("minor_ea") or fs.get("major_ea"), True, installed_font_index, registry)
    max_wf = max(lat_maj["width_factor"], lat_min["width_factor"], ea_maj["width_factor"], ea_min["width_factor"])

    return {
        "source_path": str(template_path.resolve()),
        "openable_path": str(openable.resolve()),
        "converted_from_potx": converted_potx,
        "dimensions": {
            "width_in": slide_w,
            "height_in": slide_h,
            "width_emu": sw_emu,
            "height_emu": sh_emu,
            "aspect_ratio_label": aspect_label,
            "aspect_ratio_float": round(slide_w / max(0.01, slide_h), 4),
        },
        "sample_slides_in_template": sample_slide_count,
        "theme": primary_theme,
        "resolved_colors": resolved_colors,
        "resolved_fonts": {
            "latin_major": lat_maj,
            "latin_minor": lat_min,
            "ea_major": ea_maj,
            "ea_minor": ea_min,
            "max_width_factor": round(max_wf, 3),
        },
        "masters": masters_info,
        "layouts": layouts_info,
        "recommended_layout_map": rec_map,
    }


# ---------------------------------------------------------------------------
# Deep Pure-Stdlib Starting-Deck Extractor (preserves inline markup, tables, charts, media, notes)
# ---------------------------------------------------------------------------

def _extract_paragraphs_with_markup(tx_body: ET.Element) -> Tuple[List[Dict[str, Any]], int]:
    """Extract paragraphs with inline **bold**/*italic*/_{sub}/^{sup} markup & count <12pt runs."""
    paras: List[Dict[str, Any]] = []
    tiny_runs = 0
    for p in tx_body.findall("a:p", NS):
        ppr = p.find("a:pPr", NS)
        lvl = int(ppr.attrib.get("lvl", "0")) if (ppr is not None and ppr.attrib.get("lvl", "").isdigit()) else 0
        parts: List[str] = []
        raw_parts: List[str] = []
        for child in p:
            ctag = child.tag.split("}")[-1]
            if ctag == "r":
                t_el = child.find("a:t", NS)
                txt = t_el.text if (t_el is not None and t_el.text) else ""
                if not txt:
                    continue
                raw_parts.append(txt)
                rpr = child.find("a:rPr", NS)
                b_flag = False
                i_flag = False
                base_val = 0
                if rpr is not None:
                    sz = rpr.attrib.get("sz")
                    if sz and sz.isdigit() and int(sz) < 1200:
                        tiny_runs += 1
                    b_flag = rpr.attrib.get("b") in ("1", "true")
                    i_flag = rpr.attrib.get("i") in ("1", "true")
                    bl = rpr.attrib.get("baseline")
                    if bl:
                        try:
                            base_val = int(bl)
                        except Exception:
                            base_val = 0
                seg = txt
                if base_val >= 15000:
                    seg = f"^{{{seg}}}"
                elif base_val <= -15000:
                    seg = f"_{{{seg}}}"
                elif b_flag and len(seg.strip()) >= 1 and len(raw_parts) > 0:
                    seg = f"**{seg.strip()}**" if seg == seg.strip() else seg
                elif i_flag and len(seg.strip()) >= 1:
                    seg = f"*{seg.strip()}*" if seg == seg.strip() else seg
                parts.append(seg)
            elif ctag == "fld":
                t_el = child.find("a:t", NS)
                if t_el is not None and t_el.text:
                    parts.append(t_el.text)
                    raw_parts.append(t_el.text)
            elif ctag == "br":
                parts.append(" ")
                raw_parts.append(" ")
        raw_joined = re.sub(r"\s+", " ", "".join(raw_parts).strip())
        if not raw_joined:
            continue
        marked = re.sub(r"\s+", " ", "".join(parts).strip())
        # Avoid wrapping an entire single-run paragraph in **...**
        if marked.startswith("**") and marked.endswith("**") and marked.count("**") == 2:
            marked = marked[2:-2]
        paras.append({"level": lvl, "text": marked, "plain_text": raw_joined})
    return paras, tiny_runs


def _parse_chart_xml_pure(zf: zipfile.ZipFile, chart_part: str) -> Optional[Dict[str, Any]]:
    if chart_part not in zf.namelist():
        return None
    try:
        root = ET.fromstring(zf.read(chart_part))
    except Exception:
        return None

    title_texts = [t.text.strip() for t in root.findall(".//c:chart/c:title//a:t", NS) if t.text and t.text.strip()]
    title = " ".join(title_texts)

    chart_type = "column_clustered"
    plot_area = root.find(".//c:plotArea", NS)
    if plot_area is None:
        return None
    chart_node = None
    for tag_n, simple in (
        ("barChart", "column_clustered"),
        ("bar3DChart", "column_clustered"),
        ("lineChart", "line"),
        ("pieChart", "pie"),
        ("doughnutChart", "pie"),
    ):
        found = plot_area.find(f"c:{tag_n}", NS)
        if found is not None:
            chart_node = found
            chart_type = simple
            if "bar" in tag_n:
                bd = found.find("c:barDir", NS)
                if bd is not None and bd.attrib.get("val") == "bar":
                    chart_type = "bar_clustered"
            break
    if chart_node is None:
        return None

    cats: List[str] = []
    series_list: List[Dict[str, Any]] = []
    for s_idx, ser in enumerate(chart_node.findall("c:ser", NS), start=1):
        sname_el = ser.find("c:tx//c:v", NS)
        sname = (sname_el.text.strip() if (sname_el is not None and sname_el.text) else f"Series {s_idx}")
        if not cats:
            cat_pts = ser.findall("c:cat//c:pt", NS)
            if cat_pts:
                cat_pts_sorted = sorted(cat_pts, key=lambda e: int(e.attrib.get("idx", "0")))
                cats = [(p.findtext("c:v", "", NS) or "").strip() for p in cat_pts_sorted]
        val_pts = ser.findall("c:val//c:pt", NS)
        vals: List[Optional[float]] = []
        if val_pts:
            for pt in sorted(val_pts, key=lambda e: int(e.attrib.get("idx", "0"))):
                vt = pt.findtext("c:v", "", NS)
                try:
                    vals.append(float(vt))
                except Exception:
                    vals.append(None)
        if vals:
            series_list.append({"name": sname, "values": vals})

    if not series_list:
        return None
    if not cats:
        cats = [f"Item {i + 1}" for i in range(len(series_list[0]["values"]))]
    return {"chart_type": chart_type, "title": title, "categories": cats, "series": series_list}


def extract_starting_deck_ooxml(deck_path: Path, media_dir: Path) -> Dict[str, Any]:
    """Extract every slide, bullet (with inline markup), table, chart, image, note, and defect using pure stdlib."""
    media_dir.mkdir(parents=True, exist_ok=True)
    slides_out: List[Dict[str, Any]] = []
    defects = {
        "stretched_images": 0,
        "tiny_font_runs_lt_12pt": 0,
        "out_of_bounds_shapes": 0,
        "missing_speaker_notes": 0,
        "distinct_masters": 0,
    }
    masters_seen: set[str] = set()

    with zipfile.ZipFile(deck_path, "r") as zf:
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _parse_rels(zf, "ppt/presentation.xml")
        sld_sz = pres_root.find("p:sldSz", NS)
        slide_w = emu_to_in(int(sld_sz.attrib.get("cx", str(in_to_emu(13.3333))))) if sld_sz is not None else 13.3333
        slide_h = emu_to_in(int(sld_sz.attrib.get("cy", str(in_to_emu(7.5))))) if sld_sz is not None else 7.5

        slide_parts: List[str] = []
        for sid in pres_root.findall("p:sldIdLst/p:sldId", NS):
            rid = sid.attrib.get(f"{{{NS['r']}}}id", "")
            if rid in pres_rels:
                slide_parts.append(pres_rels[rid]["resolved"])

        for s_idx, s_part in enumerate(slide_parts, start=1):
            if s_part not in zf.namelist():
                continue
            s_root = ET.fromstring(zf.read(s_part))
            s_rels = _parse_rels(zf, s_part)

            # Resolve layout & master
            layout_part = next((r["resolved"] for r in s_rels.values() if r["type"] == REL_LAYOUT), "")
            layout_name = posixpath.basename(layout_part) if layout_part else "unknown"
            master_part = ""
            if layout_part and layout_part in zf.namelist():
                l_root = ET.fromstring(zf.read(layout_part))
                csld = l_root.find("p:cSld", NS)
                if csld is not None and csld.attrib.get("name"):
                    layout_name = csld.attrib["name"]
                l_rels = _parse_rels(zf, layout_part)
                master_part = next((r["resolved"] for r in l_rels.values() if r["type"] == REL_MASTER), "")
                if master_part:
                    masters_seen.add(master_part)

            title_text = ""
            subtitle_text = ""
            body_bullets: List[Dict[str, Any]] = []
            tables: List[Dict[str, Any]] = []
            charts: List[Dict[str, Any]] = []
            images: List[Dict[str, Any]] = []
            all_text: List[str] = []

            def _walk_shapes(container: ET.Element) -> None:
                nonlocal title_text, subtitle_text
                # Collect with sort key (top, left)
                items: List[Tuple[float, float, ET.Element]] = []
                for ch in container:
                    tg = ch.tag.split("}")[-1]
                    if tg in ("nvGrpSpPr", "grpSpPr"):
                        continue
                    sp_pr = ch.find("p:spPr", NS) or ch.find("p:grpSpPr", NS)
                    bb = _parse_xfrm_in(sp_pr) or _parse_xfrm_in(ch) or {"left": 0.0, "top": 0.0, "width": 0.0, "height": 0.0}
                    items.append((bb["top"], bb["left"], ch))
                items.sort(key=lambda x: (x[0], x[1]))

                for _, _, ch in items:
                    tg = ch.tag.split("}")[-1]
                    if tg == "grpSp":
                        _walk_shapes(ch)
                        continue
                    sp_pr = ch.find("p:spPr", NS)
                    bb = _parse_xfrm_in(sp_pr) or _parse_xfrm_in(ch)
                    if bb and bb["width"] > 0 and bb["height"] > 0:
                        if bb["left"] < -0.06 or bb["top"] < -0.06 or (bb["left"] + bb["width"]) > slide_w + 0.08 or (bb["top"] + bb["height"]) > slide_h + 0.08:
                            defects["out_of_bounds_shapes"] += 1

                    if tg == "pic":
                        blip = ch.find(".//a:blip", NS)
                        rid = blip.attrib.get(f"{{{NS['r']}}}embed", "") if blip is not None else ""
                        if rid in s_rels:
                            mp = s_rels[rid]["resolved"]
                            if mp in zf.namelist():
                                blob = zf.read(mp)
                                px_w, px_h, fmt = probe_image_bytes(blob)
                                ext = fmt if fmt != "bin" else (Path(mp).suffix.lstrip(".").lower() or "png")
                                out_img = media_dir / f"slide{s_idx:02d}_img{len(images) + 1:02d}.{ext}"
                                out_img.write_bytes(blob)
                                dist = 0.0
                                if px_w and px_h and bb and bb["width"] > 0 and bb["height"] > 0:
                                    nat_r = px_w / float(px_h)
                                    plc_r = bb["width"] / float(bb["height"])
                                    dist = round(abs(plc_r / max(0.001, nat_r) - 1.0), 4)
                                    if dist > 0.03:
                                        defects["stretched_images"] += 1
                                images.append({
                                    "figure_id": f"SourceSlide{s_idx}_Fig{len(images) + 1}",
                                    "source_path": str(out_img.resolve()),
                                    "original_ext": ext,
                                    "pixel_width": px_w,
                                    "pixel_height": px_h,
                                    "placed_bbox": bb,
                                    "source_aspect_distortion": dist,
                                })
                        continue

                    if tg == "graphicFrame":
                        tbl = ch.find(".//a:tbl", NS)
                        if tbl is not None:
                            raw_rows = []
                            for tr in tbl.findall("a:tr", NS):
                                row_vals = []
                                for tc in tr.findall("a:tc", NS):
                                    tx = tc.find("a:txBody", NS)
                                    if tx is not None:
                                        ps, truns = _extract_paragraphs_with_markup(tx)
                                        defects["tiny_font_runs_lt_12pt"] += truns
                                        row_vals.append(" ".join(p["plain_text"] for p in ps))
                                    else:
                                        row_vals.append("")
                                raw_rows.append(row_vals)
                            if raw_rows:
                                tables.append({
                                    "table_id": f"SourceSlide{s_idx}_Table{len(tables) + 1}",
                                    "headers": raw_rows[0],
                                    "rows": raw_rows[1:],
                                    "bbox": bb,
                                })
                                all_text.extend(" ".join(r) for r in raw_rows)
                            continue
                        ch_ref = ch.find(".//c:chart", NS)
                        if ch_ref is not None:
                            crid = ch_ref.attrib.get(f"{{{NS['r']}}}id", "")
                            if crid in s_rels:
                                parsed_ch = _parse_chart_xml_pure(zf, s_rels[crid]["resolved"])
                                if parsed_ch:
                                    charts.append({
                                        "chart_id": f"SourceSlide{s_idx}_Chart{len(charts) + 1}",
                                        **parsed_ch,
                                        "bbox": bb,
                                    })
                                    if parsed_ch.get("title"):
                                        all_text.append(parsed_ch["title"])
                        continue

                    if tg == "sp":
                        tx = ch.find("p:txBody", NS)
                        if tx is None:
                            continue
                        ph = ch.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        raw_pt = ph.attrib.get("type", "") if ph is not None else ""
                        canon_pt = PH_TYPE_CANON.get(raw_pt, "")
                        if canon_pt in ("FOOTER", "SLIDE_NUMBER", "DATE"):
                            continue
                        paras, truns = _extract_paragraphs_with_markup(tx)
                        if not paras:
                            continue
                        plain_all = " ".join(p["plain_text"] for p in paras).strip()
                        if bb and bb["top"] > slide_h * 0.89 and len(plain_all) <= 45 and bb["height"] < 0.45:
                            continue
                        defects["tiny_font_runs_lt_12pt"] += truns
                        all_text.append(plain_all)
                        marked_all = " ".join(p["text"] for p in paras).strip()

                        # Detect standalone figure/table caption boxes so they don't duplicate into body bullets
                        c_nv_sp = ch.find("p:nvSpPr/p:cNvPr", NS)
                        sp_name = c_nv_sp.attrib.get("name", "") if c_nv_sp is not None else ""
                        if sp_name.startswith(("Caption_", "TableCaption_", "ChartCaption_")):
                            if sp_name.startswith("TableCaption_") and tables:
                                tables[-1]["caption_hint"] = plain_all
                            elif images:
                                images[-1]["caption_hint"] = plain_all
                            continue

                        if canon_pt in ("TITLE", "CENTER_TITLE"):
                            if not title_text:
                                title_text = marked_all
                            continue
                        if canon_pt == "SUBTITLE" or (s_idx == 1 and not subtitle_text and title_text):
                            subtitle_text = "\n".join(p["text"] for p in paras)
                            continue
                        if not title_text and bb and bb["top"] < slide_h * 0.25 and len(plain_all) < 140:
                            title_text = marked_all
                            continue
                        for p in paras:
                            body_bullets.append({"level": p["level"], "text": p["text"]})

            sp_tree = s_root.find("p:cSld/p:spTree", NS)
            if sp_tree is not None:
                _walk_shapes(sp_tree)

            # Speaker notes
            notes_text = ""
            notes_part = next((r["resolved"] for r in s_rels.values() if r["type"] == REL_NOTES_SLIDE), "")
            if notes_part and notes_part in zf.namelist():
                try:
                    n_root = ET.fromstring(zf.read(notes_part))
                    n_lines: List[str] = []
                    for sp in n_root.findall(".//p:sp", NS):
                        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        if ph is not None and ph.attrib.get("type") == "body":
                            tx = sp.find("p:txBody", NS)
                            if tx is not None:
                                ps, _ = _extract_paragraphs_with_markup(tx)
                                n_lines.extend(p["plain_text"] for p in ps)
                    notes_text = "\n".join(n_lines).strip()
                except Exception:
                    notes_text = ""
            if not notes_text:
                defects["missing_speaker_notes"] += 1

            combined = "\n".join(all_text + ([notes_text] if notes_text else []))
            fig_refs, tbl_refs, metrics = extract_refs_and_metrics(combined)
            for idx_im, im_info in enumerate(images):
                if idx_im < len(fig_refs):
                    im_info["caption_hint"] = fig_refs[idx_im]

            slides_out.append({
                "source_slide_index": s_idx,
                "source_layout_name": layout_name,
                "source_master_part": master_part,
                "title": title_text or f"Slide {s_idx}",
                "subtitle": subtitle_text,
                "bullets": body_bullets,
                "tables": tables,
                "charts": charts,
                "images": images,
                "speaker_notes": notes_text,
                "figure_refs": fig_refs,
                "table_refs": tbl_refs,
                "metrics": metrics,
            })

    defects["distinct_masters"] = len(masters_seen)
    return {
        "source_path": str(deck_path.resolve()),
        "slide_count": len(slides_out),
        "dimensions": {
            "width_in": slide_w,
            "height_in": slide_h,
            "aspect_ratio_label": classify_aspect_ratio(slide_w, slide_h),
        },
        "pre_adaptation_defects": defects,
        "slides": slides_out,
    }


# ---------------------------------------------------------------------------
# Pure-Stdlib True-Inheritance OOXML Deck Builder
# ---------------------------------------------------------------------------

def _build_runs_xml(
    text: str,
    latin_font: str,
    ea_font: str,
    size_pt: float,
    color_hex: str,
    bold: bool = False,
    italic: bool = False,
    accent_color: Optional[str] = None,
) -> str:
    """Emit canonical DrawingML <a:r> runs with inline markup + dual-script a:latin/a:ea/a:cs."""
    segs = parse_inline_markup(text)
    if not segs:
        return ""
    sz = int(round(float(size_pt) * 100))
    lf = xml_escape(latin_font)
    ef = xml_escape(ea_font)
    out: List[str] = []
    for seg in segs:
        s_txt = seg["text"]
        if not s_txt:
            continue
        is_b = bold or seg["bold"]
        is_i = italic or seg["italic"]
        bl = seg["baseline"]
        col = normalize_hex(accent_color if (seg["bold"] and accent_color and not bold) else color_hex)
        attrs = [f'lang="en-US"', f'sz="{sz}"']
        if is_b:
            attrs.append('b="1"')
        if is_i:
            attrs.append('i="1"')
        if bl:
            attrs.append(f'baseline="{bl}"')
        out.append(
            f'<a:r><a:rPr {" ".join(attrs)}>'
            f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
            f'<a:latin typeface="{lf}"/><a:ea typeface="{ef}"/><a:cs typeface="{lf}"/>'
            f'</a:rPr><a:t xml:space="preserve">{xml_escape(s_txt)}</a:t></a:r>'
        )
    return "".join(out)


def _build_bullets_txbody(
    bullets: List[Dict[str, Any]],
    latin_font: str,
    ea_font: str,
    body_pt: float,
    body_color: str,
    accent_color: str,
    line_spacing: float = 1.15,
    space_after_pt: float = 6.0,
    heading: Optional[str] = None,
    heading_pt: Optional[float] = None,
    enable_bullets: bool = True,
) -> str:
    ln_pct = int(round(float(line_spacing) * 100000))
    sa_val = int(round(float(space_after_pt) * 100))
    p_xml: List[str] = []

    if heading:
        h_runs = _build_runs_xml(heading, latin_font, ea_font, heading_pt or (body_pt + 2.0), accent_color, bold=True)
        p_xml.append(
            f'<a:p><a:pPr><a:lnSpc><a:spcPct val="112000"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{sa_val + 200}"/></a:spcAft><a:buNone/></a:pPr>{h_runs}</a:p>'
        )

    for b in bullets:
        if isinstance(b, str):
            b = {"level": 0, "text": b}
        lvl = max(0, min(3, int(b.get("level", 0) or 0)))
        pt_val = max(12.0, float(body_pt) - min(2.0, lvl * 1.5))
        bold_prefix = sanitize_xml_text(b.get("bold_prefix") or "").strip()
        text = sanitize_xml_text(b.get("text") or "").strip()
        if not bold_prefix and not text:
            continue

        runs = ""
        if bold_prefix:
            sep = " " if (text and not bold_prefix.endswith(("：", ":"))) else ""
            runs += _build_runs_xml(bold_prefix + sep, latin_font, ea_font, pt_val, accent_color, bold=True)
        if text:
            runs += _build_runs_xml(text, latin_font, ea_font, pt_val, body_color, bold=False, accent_color=accent_color)

        if enable_bullets:
            mar_l = in_to_emu(0.24 + lvl * 0.24)
            indent = -in_to_emu(0.18)
            bu_char = "•" if lvl == 0 else "–"
            bu_xml = f'<a:buClr><a:srgbClr val="{normalize_hex(accent_color)}"/></a:buClr><a:buChar char="{bu_char}"/>'
            ppr = f'<a:pPr marL="{mar_l}" indent="{indent}" lvl="{lvl}"><a:lnSpc><a:spcPct val="{ln_pct}"/></a:lnSpc><a:spcAft><a:spcPts val="{sa_val}"/></a:spcAft>{bu_xml}</a:pPr>'
        else:
            ppr = f'<a:pPr lvl="{lvl}"><a:lnSpc><a:spcPct val="{ln_pct}"/></a:lnSpc><a:spcAft><a:spcPts val="{sa_val}"/></a:spcAft><a:buNone/></a:pPr>'
        p_xml.append(f"<a:p>{ppr}{runs}</a:p>")

    if not p_xml:
        p_xml.append('<a:p><a:endParaRPr lang="en-US"/></a:p>')
    return (
        '<p:txBody>'
        '<a:bodyPr wrap="square" lIns="73152" tIns="45720" rIns="73152" bIns="45720"><a:noAutofit/></a:bodyPr>'
        '<a:lstStyle/>'
        + "".join(p_xml)
        + '</p:txBody>'
    )


def _ph_attrs_str(ph_meta: Dict[str, Any]) -> str:
    parts: List[str] = []
    if ph_meta.get("raw_type"):
        parts.append(f'type="{xml_escape(ph_meta["raw_type"])}"')
    if ph_meta.get("raw_idx") != "" and ph_meta.get("raw_idx") is not None:
        parts.append(f'idx="{xml_escape(str(ph_meta["raw_idx"]))}"')
    return " ".join(parts)


def _xfrm_xml(bbox: Dict[str, float]) -> str:
    return (
        f'<a:xfrm><a:off x="{in_to_emu(bbox["left"])}" y="{in_to_emu(bbox["top"])}"/>'
        f'<a:ext cx="{in_to_emu(max(0.05, bbox["width"]))}" cy="{in_to_emu(max(0.05, bbox["height"]))}"/></a:xfrm>'
    )


def _prepare_figure_file(
    fig_spec: Dict[str, Any],
    work_media_dir: Path,
    fig_rules: Dict[str, Any],
) -> Tuple[Optional[Path], Dict[str, Any]]:
    """Prepare figure asset (handles PNG/JPG/BMP/GIF/WebP in pure stdlib, plus SVG/PDF/crop/trim)."""
    raw_path = Path(fig_spec["source_path"])
    meta: Dict[str, Any] = {
        "source_path": str(raw_path),
        "crop_applied": "none",
        "converted_from_vector": False,
        "error": None,
    }
    if not raw_path.is_file():
        meta["error"] = f"Figure source file not found: {raw_path}"
        return None, meta

    work_media_dir.mkdir(parents=True, exist_ok=True)
    suf = raw_path.suffix.lower()
    working_path: Optional[Path] = None

    if suf == ".svg":
        out_png = work_media_dir / f"{raw_path.stem}_svg300.png"
        rsvg = shutil.which("rsvg-convert")
        if rsvg:
            proc = subprocess.run([rsvg, "-d", "300", "-p", "300", "-o", str(out_png), str(raw_path)], capture_output=True)
            if proc.returncode == 0 and out_png.is_file():
                working_path = out_png
                meta["converted_from_vector"] = True
        if working_path is None:
            try:
                import cairosvg  # type: ignore
                cairosvg.svg2png(url=str(raw_path), write_to=str(out_png), dpi=300)
                if out_png.is_file():
                    working_path = out_png
                    meta["converted_from_vector"] = True
            except Exception:
                pass
        if working_path is None:
            meta["error"] = f"Cannot rasterize SVG {raw_path} (rsvg-convert / cairosvg unavailable)."
            return None, meta
    elif suf == ".pdf":
        out_png = work_media_dir / f"{raw_path.stem}_pdf300.png"
        # Try pdftoppm first (guaranteed in Harbor pdf-render-tool), then PyMuPDF
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            prefix = work_media_dir / f"{raw_path.stem}_pdf300_tmp"
            proc = subprocess.run([pdftoppm, "-png", "-r", "300", "-f", "1", "-l", "1", "-singlefile", str(raw_path), str(prefix)], capture_output=True, timeout=60)
            cand = Path(str(prefix) + ".png")
            if proc.returncode == 0 and cand.is_file():
                shutil.move(str(cand), str(out_png))
                working_path = out_png
                meta["converted_from_vector"] = True
        if working_path is None:
            try:
                try:
                    import pymupdf as fitz_mod  # type: ignore
                except Exception:
                    import fitz as fitz_mod  # type: ignore
                doc = fitz_mod.open(str(raw_path))
                doc[0].get_pixmap(dpi=300).save(str(out_png))
                doc.close()
                working_path = out_png
                meta["converted_from_vector"] = True
            except Exception as exc:
                meta["error"] = f"Cannot rasterize PDF figure {raw_path}: {exc}"
                return None, meta
    else:
        working_path = raw_path

    orig_w, orig_h, fmt = probe_image_file(working_path)
    if not orig_w or not orig_h:
        meta["error"] = f"Unreadable image file or unsupported format: {working_path}"
        return None, meta
    meta["original_pixel_size"] = [orig_w, orig_h]

    crop_mode = fig_spec.get("crop_mode", "none")
    bbox_norm = fig_spec.get("bbox_norm")

    # Apply optional Pillow crop / safe_trim if Pillow is available (gracefully skipped in pure-stdlib mode)
    if crop_mode in ("bbox", "safe_trim"):
        try:
            from PIL import Image, ImageChops  # type: ignore

            with Image.open(working_path) as im_raw:
                im = im_raw.copy()
            changed = False
            if crop_mode == "bbox" and isinstance(bbox_norm, list) and len(bbox_norm) == 4:
                x0 = max(0, min(orig_w - 1, int(round(float(bbox_norm[0]) * orig_w))))
                y0 = max(0, min(orig_h - 1, int(round(float(bbox_norm[1]) * orig_h))))
                x1 = max(x0 + 10, min(orig_w, int(round(float(bbox_norm[2]) * orig_w))))
                y1 = max(y0 + 10, min(orig_h, int(round(float(bbox_norm[3]) * orig_h))))
                im = im.crop((x0, y0, x1, y1))
                meta["crop_applied"] = f"bbox({x0},{y0},{x1},{y1})"
                changed = True
            elif crop_mode == "safe_trim" and orig_w >= 80 and orig_h >= 80:
                rgb = im.convert("RGB")
                px = rgb.load()
                corners = [px[0, 0], px[orig_w - 1, 0], px[0, orig_h - 1], px[orig_w - 1, orig_h - 1]]
                bg = corners[0]
                tol = int(fig_rules.get("safe_trim_bg_tolerance", 14))
                if all(abs(c[0] - bg[0]) <= tol and abs(c[1] - bg[1]) <= tol and abs(c[2] - bg[2]) <= tol for c in corners):
                    diff = ImageChops.difference(rgb, Image.new("RGB", (orig_w, orig_h), bg)).convert("L")
                    mask = diff.point(lambda v: 255 if v > tol else 0)
                    bbox = mask.getbbox()
                    if bbox:
                        pad = int(fig_rules.get("safe_trim_padding_px", 10))
                        nx0, ny0 = max(0, bbox[0] - pad), max(0, bbox[1] - pad)
                        nx1, ny1 = min(orig_w, bbox[2] + pad), min(orig_h, bbox[3] + pad)
                        ratio = ((nx1 - nx0) * (ny1 - ny0)) / max(1, orig_w * orig_h)
                        if 0.15 < ratio < 0.96:
                            im = im.crop((nx0, ny0, nx1, ny1))
                            meta["crop_applied"] = f"safe_trim({nx0},{ny0},{nx1},{ny1},pad={pad}px)"
                            changed = True
            if changed:
                out_final = work_media_dir / f"prep_{abs(hash((str(raw_path), meta['crop_applied']))) % 10**9}_{raw_path.stem}.png"
                im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(out_final, format="PNG")
                meta["final_pixel_size"] = [im.size[0], im.size[1]]
                return out_final, meta
        except Exception:
            if crop_mode == "bbox":
                meta["crop_applied"] = "skipped_pillow_unavailable"

    meta["final_pixel_size"] = [orig_w, orig_h]
    return working_path, meta


def _build_native_table_xml(
    shape_id: int,
    tbl_spec: Dict[str, Any],
    slot: Dict[str, float],
    latin_font: str,
    ea_font: str,
    colors: Dict[str, Any],
    preset: Dict[str, Any],
) -> Tuple[str, Dict[str, Any], Optional[str]]:
    """Generate a native editable OOXML table (<p:graphicFrame>...<a:tbl>) + optional caption shape."""
    headers = [str(h) for h in (tbl_spec.get("headers") or [])]
    rows = tbl_spec.get("rows") or []
    if not headers and rows:
        headers = [f"Col {i + 1}" for i in range(len(rows[0]))]
    ncols = max(1, len(headers), max((len(r) for r in rows), default=0))
    nrows = 1 + len(rows)

    cap_text = "  ".join(x for x in (tbl_spec.get("caption"), tbl_spec.get("source_citation")) if x)
    cap_h = 0.36 if cap_text else 0.0
    row_h_in = min(0.46, max(0.30, (slot["height"] - cap_h - 0.08) / max(1, nrows)))
    tbl_h = round(min(slot["height"] - cap_h - 0.08, nrows * row_h_in), 3)

    col_weights: List[int] = []
    for c in range(ncols):
        mx = len(strip_inline_markup(headers[c])) if c < len(headers) else 4
        for r in rows:
            if c < len(r):
                mx = max(mx, len(strip_inline_markup(str(r[c]))))
        col_weights.append(max(5, min(32, mx)))
    tot_w = float(sum(col_weights))
    col_emus = [in_to_emu(slot["width"] * (w / tot_w)) for w in col_weights]

    hdr_pt = float(preset["table_header_pt_ladder"][0 if ncols <= 6 else -1])
    body_pt = float(preset["table_body_pt_ladder"][0 if (nrows <= 7 and ncols <= 6) else -1])
    border_col = normalize_hex(colors.get("border", "CBD5E1"))
    hi_row = tbl_spec.get("highlight_row")

    def _cell_xml(text: str, bg_hex: str, fg_hex: str, pt: float, bold: bool, align: str, is_header: bool = False) -> str:
        runs = _build_runs_xml(text, latin_font, ea_font, pt, fg_hex, bold=bold)
        p_inner = runs if runs else '<a:endParaRPr lang="en-US"/>'
        top_w = "19050" if is_header else "6350"
        bot_w = "19050" if is_header else "6350"
        return (
            '<a:tc>'
            f'<a:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="{align}"/>{p_inner}</a:p></a:txBody>'
            '<a:tcPr marL="73152" marR="73152" marT="36576" marB="36576" anchor="ctr">'
            '<a:lnL w="0"><a:noFill/></a:lnL>'
            '<a:lnR w="0"><a:noFill/></a:lnR>'
            f'<a:lnT w="{top_w}"><a:solidFill><a:srgbClr val="{border_col}"/></a:solidFill></a:lnT>'
            f'<a:lnB w="{bot_w}"><a:solidFill><a:srgbClr val="{border_col}"/></a:solidFill></a:lnB>'
            f'<a:solidFill><a:srgbClr val="{normalize_hex(bg_hex)}"/></a:solidFill>'
            '</a:tcPr></a:tc>'
        )

    grid_cols = "".join(f'<a:gridCol w="{cw}"/>' for cw in col_emus)
    tr_xmls: List[str] = []
    rh_emu = in_to_emu(row_h_in)

    # Header row
    hdr_cells = []
    for c in range(ncols):
        ht = headers[c] if c < len(headers) else ""
        hdr_cells.append(_cell_xml(ht, colors["table_header_bg"], colors["table_header_fg"], hdr_pt, True, "l" if c == 0 else "ctr", is_header=True))
    tr_xmls.append(f'<a:tr h="{rh_emu}">{"".join(hdr_cells)}</a:tr>')

    # Data rows
    for r_i, row in enumerate(rows):
        is_hi = (hi_row is not None and int(hi_row) == r_i)
        r_bg = colors.get("table_highlight_bg", colors["table_row_alt_bg"]) if is_hi else (colors["table_row_alt_bg"] if (r_i + 1) % 2 == 0 else colors["background"])
        cells = []
        for c in range(ncols):
            val = str(row[c]) if c < len(row) else ""
            cells.append(_cell_xml(val, r_bg, colors["body"], body_pt, bold=(c == 0 or is_hi), align="l" if c == 0 else "ctr"))
        tr_xmls.append(f'<a:tr h="{rh_emu}">{"".join(cells)}</a:tr>')

    tbl_bbox = {"left": slot["left"], "top": slot["top"], "width": slot["width"], "height": tbl_h}
    gf_xml = (
        '<p:graphicFrame>'
        f'<p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="NativeTable_{shape_id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{in_to_emu(tbl_bbox["left"])}" y="{in_to_emu(tbl_bbox["top"])}"/><a:ext cx="{in_to_emu(tbl_bbox["width"])}" cy="{in_to_emu(tbl_bbox["height"])}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xmls)}</a:tbl>'
        '</a:graphicData></a:graphic></p:graphicFrame>'
    )

    cap_xml = None
    if cap_text:
        cap_top = round(slot["top"] + tbl_h + 0.06, 3)
        cap_runs = _build_runs_xml(cap_text[:200], latin_font, ea_font, preset["caption_pt_ladder"][0], colors["muted"])
        cap_xml = (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id + 1}" name="TableCaption_{shape_id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{_xfrm_xml({"left": slot["left"], "top": cap_top, "width": slot["width"], "height": cap_h})}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="36576" tIns="18288" rIns="36576" bIns="18288"/><a:lstStyle/><a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="108000"/></a:lnSpc></a:pPr>{cap_runs}</a:p></p:txBody></p:sp>'
        )

    return gf_xml, {"rows": nrows, "cols": ncols, "editable_native_table": True, "bbox": tbl_bbox}, cap_xml


def _build_native_chart_part_xml(
    ch_spec: Dict[str, Any],
    latin_font: str,
    ea_font: str,
    colors: Dict[str, Any],
) -> str:
    """Build a standalone, Microsoft PowerPoint & LibreOffice-compatible OOXML <c:chartSpace>."""
    ctype = ch_spec.get("chart_type", "column_clustered")
    cats = [str(c) for c in (ch_spec.get("categories") or [])]
    series_list = ch_spec.get("series") or []
    palette = colors.get("chart_palette") or ["1D4ED8", "0F766E", "D97706", "7C3AED", "E11D48", "0284C7"]
    body_col = normalize_hex(colors["body"])
    title_col = normalize_hex(colors["title"])
    grid_col = normalize_hex(colors.get("border", "CBD5E1"))
    lf = xml_escape(latin_font)
    ef = xml_escape(ea_font)

    def _tx_pr(sz_hundredths: int, col: str, bold: bool = False) -> str:
        b_attr = ' b="1"' if bold else ""
        return (
            f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
            f'<a:defRPr sz="{sz_hundredths}"{b_attr}><a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
            f'<a:latin typeface="{lf}"/><a:ea typeface="{ef}"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
        )

    title_xml = ""
    if ch_spec.get("title"):
        t_runs = _build_runs_xml(str(ch_spec["title"]), latin_font, ea_font, 13.0, title_col, bold=True)
        title_xml = (
            '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>'
            f'<a:p><a:pPr algn="ctr"/>{t_runs}</a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
        )

    cat_pts = "".join(f'<c:pt idx="{i}"><c:v>{xml_escape(c)}</c:v></c:pt>' for i, c in enumerate(cats))
    cat_block = f'<c:cat><c:strLit><c:ptCount val="{len(cats)}"/>{cat_pts}</c:strLit></c:cat>'

    ser_blocks: List[str] = []
    for s_idx, ser in enumerate(series_list):
        col = normalize_hex(palette[s_idx % len(palette)])
        sname = xml_escape(str(ser.get("name", f"Series {s_idx + 1}")))
        vals = ser.get("values") or []
        v_pts = "".join(
            f'<c:pt idx="{i}"><c:v>{float(v) if v is not None else 0.0}</c:v></c:pt>'
            for i, v in enumerate(vals)
        )
        if ctype == "line":
            sp_pr = f'<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>'
        elif ctype == "pie":
            dpts = "".join(
                f'<c:dPt><c:idx val="{i}"/><c:spPr><a:solidFill><a:srgbClr val="{normalize_hex(palette[i % len(palette)])}"/></a:solidFill></c:spPr></c:dPt>'
                for i in range(len(vals))
            )
            sp_pr = dpts
        else:
            sp_pr = f'<c:spPr><a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
        ser_blocks.append(
            f'<c:ser><c:idx val="{s_idx}"/><c:order val="{s_idx}"/>'
            f'<c:tx><c:v>{sname}</c:v></c:tx>{sp_pr}{cat_block}'
            f'<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{len(vals)}"/>{v_pts}</c:numLit></c:val></c:ser>'
        )

    ax_xml = ""
    if ctype == "pie":
        plot_inner = f'<c:pieChart><c:varyColors val="1"/>{"".join(ser_blocks)}</c:pieChart>'
    elif ctype == "line":
        plot_inner = (
            f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{"".join(ser_blocks)}'
            '<c:axId val="1001"/><c:axId val="1002"/></c:lineChart>'
        )
    else:
        bdir = "bar" if ctype == "bar_clustered" else "col"
        plot_inner = (
            f'<c:barChart><c:barDir val="{bdir}"/><c:grouping val="clustered"/><c:varyColors val="0"/>{"".join(ser_blocks)}'
            '<c:gapWidth val="80"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>'
        )

    if ctype != "pie":
        cat_pos = "l" if ctype == "bar_clustered" else "b"
        val_pos = "b" if ctype == "bar_clustered" else "l"
        ax_xml = (
            f'<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
            f'<c:axPos val="{cat_pos}"/><c:tickLblPos val="nextTo"/>'
            f'<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="{grid_col}"/></a:solidFill></a:ln></c:spPr>'
            f'{_tx_pr(1100, body_col)}<c:crossAx val="1002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>'
            f'<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
            f'<c:axPos val="{val_pos}"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="{grid_col}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
            f'<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>'
            f'<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="{grid_col}"/></a:solidFill></a:ln></c:spPr>'
            f'{_tx_pr(1100, body_col)}<c:crossAx val="1001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
        )

    legend_xml = ""
    if len(series_list) > 1 or ctype == "pie":
        legend_xml = f'<c:legend><c:legendPos val="b"/><c:overlay val="0"/>{_tx_pr(1100, body_col)}</c:legend>'

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
        '  <c:roundedCorners val="0"/>\n'
        '  <c:chart>\n'
        f'    {title_xml}\n'
        f'    <c:autoTitleDeleted val="{"0" if title_xml else "1"}"/>\n'
        f'    <c:plotArea><c:layout/>{plot_inner}{ax_xml}</c:plotArea>\n'
        f'    {legend_xml}\n'
        '    <c:plotVisOnly val="1"/>\n'
        '  </c:chart>\n'
        '  <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>\n'
        '</c:chartSpace>\n'
    )


class OOXMLDeckBuilder:
    """True Master/Layout/Placeholder-Inheriting Pure-Stdlib OOXML PPTX Builder."""

    def __init__(self, template_spec: Dict[str, Any], work_dir: Path):
        self.target_spec = template_spec
        self.work_dir = work_dir
        self.openable_template, self.converted_potx = ensure_openable_pptx(
            Path(template_spec["source_path"]), work_dir
        )
        self.slide_w = float(template_spec["dimensions"]["width_in"])
        self.slide_h = float(template_spec["dimensions"]["height_in"])
        self.aspect_label = template_spec["dimensions"]["aspect_ratio_label"]
        self.preset = get_preset_for_aspect(self.aspect_label)
        self.fig_rules = load_typography_presets()["figure_rules"]
        self.layouts_by_idx = {l["layout_index"]: l for l in template_spec["layouts"]}
        self.media_counter = 0
        self.chart_counter = 0
        self.media_parts: Dict[str, bytes] = {}
        self.media_exts: set[str] = set()
        self.chart_parts: Dict[str, str] = {}
        self.slide_parts: List[Tuple[int, str, str, Optional[str], Optional[str]]] = []

    def _register_media(self, img_path: Path) -> Tuple[str, str]:
        data = img_path.read_bytes()
        _, _, fmt = probe_image_bytes(data)
        ext = fmt if fmt in IMAGE_CONTENT_TYPES else (img_path.suffix.lstrip(".").lower() or "png")
        if ext not in IMAGE_CONTENT_TYPES:
            ext = "png"
        self.media_counter += 1
        part_name = f"ppt/media/adapted_img_{self.media_counter:03d}.{ext}"
        self.media_parts[part_name] = data
        self.media_exts.add(ext)
        return part_name, f"../media/adapted_img_{self.media_counter:03d}.{ext}"

    def _register_chart(self, chart_xml: str) -> Tuple[str, str]:
        self.chart_counter += 1
        part_name = f"ppt/charts/adapted_chart_{self.chart_counter:03d}.xml"
        self.chart_parts[part_name] = chart_xml
        return part_name, f"../charts/adapted_chart_{self.chart_counter:03d}.xml"

    def build(
        self,
        plan: Dict[str, Any],
        out_pptx: Path,
    ) -> Dict[str, Any]:
        ta = plan["theme_adaptation"]
        fonts = ta["fonts"]
        colors = ta["colors"]
        bg_mode = ta.get("background_mode", "light")
        latin_major = fonts.get("latin_major", "Carlito")
        latin_minor = fonts.get("latin_minor", latin_major)
        ea_major = fonts.get("ea_major", "Noto Sans CJK SC")
        ea_minor = fonts.get("ea_minor", ea_major)

        footer_policy = plan.get("footer_policy") or {
            "enabled": True, "show_slide_number": True, "skip_cover_slide_number": True
        }
        slides_plan = plan.get("slides") or []
        total_slides = len(slides_plan)
        work_media_dir = self.work_dir / "prepared_figures"

        change_records: List[Dict[str, Any]] = []
        if self.converted_potx:
            change_records.append({
                "scope": "deck",
                "action": "potx_content_type_conversion",
                "detail": f"Converted .potx template {self.target_spec['source_path']} to editable .pptx preserving all masters/layouts/theme byte-for-byte.",
            })
        removed_samples = int(self.target_spec.get("sample_slides_in_template", 0))
        if removed_samples > 0:
            change_records.append({
                "scope": "deck",
                "action": "removed_template_sample_slides",
                "detail": f"Cleanly stripped {removed_samples} template sample slide(s) plus orphaned rels/overrides.",
            })
        for sub in fonts.get("substitutions") or []:
            change_records.append({
                "scope": "theme_fonts",
                "action": "metric_font_fallback",
                "detail": f"{sub['slot']}: {sub['requested']} -> {sub['resolved']} ({sub['status']}, width_factor={sub['width_factor']}).",
            })

        evidence_slides: List[Dict[str, Any]] = []
        notes_md_sections: List[str] = [f"# Speaker Notes — {plan.get('case_id', 'Academic Presentation')}\n"]
        placeholder_stats = {"total_slots": 0, "native_placeholder_slots": 0, "fallback_slots": 0}

        for sl_spec in slides_plan:
            snum = int(sl_spec["slide_number"])
            role = sl_spec.get("role", "content")
            l_idx = int(sl_spec.get("target_layout_index", 0))
            layout_meta = self.layouts_by_idx.get(l_idx) or self.target_spec["layouts"][0]
            l_part = layout_meta["layout_part"]
            l_rel_target = posixpath.relpath(l_part, "ppt/slides")
            safe = dict(layout_meta["safe_box"])

            typo = sl_spec.get("typography_override") or {}
            title_pt = float(typo.get("title_pt") or self.preset["title_pt_ladder"][0])
            body_pt = float(typo.get("body_pt") or self.preset["body_l1_pt_ladder"][0])
            line_spacing = float(typo.get("line_spacing") or self.preset["line_spacing_ladder"][0])
            space_after_pt = float(typo.get("space_after_pt") or self.preset["space_after_pt_ladder"][0])

            phs = layout_meta["placeholders"]
            title_ph = next((p for p in phs if p["type"] in ("TITLE", "CENTER_TITLE")), None)
            sub_phs = [p for p in phs if p["type"] == "SUBTITLE"]
            body_phs = sorted(
                [p for p in phs if p["type"] in ("BODY", "OBJECT")],
                key=lambda x: (x["bbox"]["left"], x["bbox"]["top"]),
            )
            pic_phs = [p for p in phs if p["type"] == "PICTURE"]
            ftr_ph = next((p for p in phs if p["type"] == "FOOTER"), None)
            num_ph = next((p for p in phs if p["type"] == "SLIDE_NUMBER"), None)
            dt_ph = next((p for p in phs if p["type"] == "DATE"), None)

            shapes_xml: List[str] = []
            slide_rels_entries: List[Tuple[str, str, str]] = [("rId1", REL_LAYOUT, l_rel_target)]
            next_rid = 2
            next_sp_id = 2
            slide_changes: List[str] = []

            def _alloc_id(n: int = 1) -> int:
                nonlocal next_sp_id
                cur = next_sp_id
                next_sp_id += n
                return cur

            def _alloc_rid() -> str:
                nonlocal next_rid
                r = f"rId{next_rid}"
                next_rid += 1
                return r

            def _emit_textbox(name: str, bbox: Dict[str, float], txbody_xml: str, ph_meta: Optional[Dict[str, Any]] = None, omit_xfrm: bool = False) -> None:
                sid = _alloc_id()
                if ph_meta is not None:
                    ph_str = _ph_attrs_str(ph_meta)
                    nv = f'<p:nvSpPr><p:cNvPr id="{sid}" name="{xml_escape(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph {ph_str}/></p:nvPr></p:nvSpPr>'
                    sppr = '<p:spPr/>' if omit_xfrm else f'<p:spPr>{_xfrm_xml(bbox)}</p:spPr>'
                else:
                    nv = f'<p:nvSpPr><p:cNvPr id="{sid}" name="{xml_escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                    sppr = f'<p:spPr>{_xfrm_xml(bbox)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                shapes_xml.append(f'<p:sp>{nv}{sppr}{txbody_xml}</p:sp>')

            def _bbox_inside_safe(b: Dict[str, float]) -> bool:
                return (
                    b["left"] >= safe["left"] - 0.15
                    and b["top"] >= safe["top"] - 0.15
                    and (b["left"] + b["width"]) <= (safe["left"] + safe["width"]) + 0.15
                    and (b["top"] + b["height"]) <= (safe["top"] + safe["height"]) + 0.15
                )

            def _place_figure(fspec: Dict[str, Any], slot: Dict[str, float]) -> Optional[Dict[str, Any]]:
                prep_p, prep_meta = _prepare_figure_file(fspec, work_media_dir, self.fig_rules)
                if prep_p is None:
                    slide_changes.append(f"figure_error:{prep_meta['error']}")
                    return None
                px_w, px_h = prep_meta["final_pixel_size"]
                cap = sanitize_xml_text(fspec.get("caption") or "").strip()
                cit = sanitize_xml_text(fspec.get("source_citation") or "").strip()
                if fspec.get("is_schematic") and cap and "schematic" not in cap.lower() and "示意" not in cap:
                    cap = f"[Schematic] {cap}"
                cap_text = f"{cap}  [{cit}]" if (cap and cit and cit.lower() not in cap.lower()) else (cap or cit)

                cap_h = float(self.fig_rules.get("caption_height_in", 0.42)) if cap_text else 0.0
                cap_gap = float(self.fig_rules.get("caption_gap_in", 0.06)) if cap_text else 0.0

                use_backing = (
                    bg_mode == "dark"
                    and bool(self.fig_rules.get("dark_template_backing_card", True))
                    and not bool(fspec.get("no_backing", False))
                )
                pad = float(self.fig_rules.get("dark_backing_pad_in", 0.06)) if use_backing else 0.0

                img_max_h = max(0.55, slot["height"] - cap_h - cap_gap - 2 * pad)
                img_max_w = max(0.55, slot["width"] - 2 * pad)
                nat_r = px_w / max(1.0, float(px_h))
                slot_r = img_max_w / max(0.01, img_max_h)
                if nat_r >= slot_r:
                    pw = img_max_w
                    ph = pw / nat_r
                else:
                    ph = img_max_h
                    pw = ph * nat_r
                pl = slot["left"] + pad + (img_max_w - pw) / 2.0
                pt = slot["top"] + pad + (img_max_h - ph) / 2.0

                # Exact EMU ratio lock (distortion == 0.0000)
                w_emu = in_to_emu(pw)
                h_emu = max(1000, int(round(w_emu / nat_r)))
                actual_w = emu_to_in(w_emu)
                actual_h = emu_to_in(h_emu)
                eff_dpi = round(min(px_w / max(0.05, actual_w), px_h / max(0.05, actual_h)), 1)
                dist = round(abs((actual_w / max(0.01, actual_h)) / nat_r - 1.0), 5)

                if use_backing:
                    card_bbox = {
                        "left": round(pl - pad, 3),
                        "top": round(pt - pad, 3),
                        "width": round(actual_w + 2 * pad, 3),
                        "height": round(actual_h + 2 * pad, 3),
                    }
                    cid = _alloc_id()
                    fill_hex = normalize_hex(self.fig_rules.get("dark_backing_fill_hex", "FFFFFF"))
                    bdr_hex = normalize_hex(self.fig_rules.get("dark_backing_border_hex", "CBD5E1"))
                    shapes_xml.append(
                        f'<p:sp><p:nvSpPr><p:cNvPr id="{cid}" name="DarkModeFigureCard_{cid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                        f'<p:spPr>{_xfrm_xml(card_bbox)}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 3500"/></a:avLst></a:prstGeom>'
                        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
                        f'<a:ln w="9525"><a:solidFill><a:srgbClr val="{bdr_hex}"/></a:solidFill></a:ln></p:spPr></p:sp>'
                    )

                _, rel_target = self._register_media(prep_p)
                rid = _alloc_rid()
                slide_rels_entries.append((rid, REL_IMAGE, rel_target))
                pid = _alloc_id()
                shapes_xml.append(
                    f'<p:pic><p:nvPicPr><p:cNvPr id="{pid}" name="Figure_{xml_escape(str(fspec.get("figure_id") or pid))}" descr="{xml_escape(cap_text[:120])}"/>'
                    f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                    f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    f'<p:spPr><a:xfrm><a:off x="{in_to_emu(pl)}" y="{in_to_emu(pt)}"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
                    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                )

                if cap_text:
                    cap_top = min(slot["top"] + slot["height"] - cap_h, pt + actual_h + pad + cap_gap)
                    cap_runs = _build_runs_xml(cap_text[:200], latin_minor, ea_minor, self.preset["caption_pt_ladder"][0], colors["muted"])
                    cap_tx = (
                        '<p:txBody><a:bodyPr wrap="square" lIns="36576" tIns="18288" rIns="36576" bIns="18288"/><a:lstStyle/>'
                        f'<a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPct val="108000"/></a:lnSpc></a:pPr>{cap_runs}</a:p></p:txBody>'
                    )
                    _emit_textbox(
                        f"Caption_{pid}",
                        {"left": slot["left"], "top": round(cap_top, 3), "width": slot["width"], "height": cap_h},
                        cap_tx,
                    )

                return {
                    "figure_id": fspec.get("figure_id"),
                    **prep_meta,
                    "placed_bbox": {"left": round(pl, 3), "top": round(pt, 3), "width": round(actual_w, 3), "height": round(actual_h, 3)},
                    "pixel_size": [px_w, px_h],
                    "effective_dpi": eff_dpi,
                    "aspect_distortion": dist,
                    "dark_backing_applied": use_backing,
                    "caption_placed": bool(cap_text),
                }

            def _place_chart(ch_spec: Dict[str, Any], slot: Dict[str, float]) -> Dict[str, Any]:
                cap_text = "  ".join(x for x in (ch_spec.get("caption"), ch_spec.get("source_citation")) if x)
                cap_h = 0.36 if cap_text else 0.0
                ch_h = round(max(1.6, slot["height"] - cap_h - 0.06), 3)
                ch_xml = _build_native_chart_part_xml(ch_spec, latin_minor, ea_minor, colors)
                _, rel_target = self._register_chart(ch_xml)
                rid = _alloc_rid()
                slide_rels_entries.append((rid, REL_CHART, rel_target))
                cid = _alloc_id()
                ch_bbox = {"left": slot["left"], "top": slot["top"], "width": slot["width"], "height": ch_h}
                shapes_xml.append(
                    '<p:graphicFrame>'
                    f'<p:nvGraphicFramePr><p:cNvPr id="{cid}" name="NativeChart_{cid}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    f'<p:xfrm><a:off x="{in_to_emu(ch_bbox["left"])}" y="{in_to_emu(ch_bbox["top"])}"/><a:ext cx="{in_to_emu(ch_bbox["width"])}" cy="{in_to_emu(ch_bbox["height"])}"/></p:xfrm>'
                    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                    f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}"/>'
                    '</a:graphicData></a:graphic></p:graphicFrame>'
                )
                if cap_text:
                    cap_runs = _build_runs_xml(cap_text[:200], latin_minor, ea_minor, self.preset["caption_pt_ladder"][0], colors["muted"])
                    cap_tx = (
                        '<p:txBody><a:bodyPr wrap="square" lIns="36576" tIns="18288" rIns="36576" bIns="18288"/><a:lstStyle/>'
                        f'<a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPct val="108000"/></a:lnSpc></a:pPr>{cap_runs}</a:p></p:txBody>'
                    )
                    _emit_textbox(f"ChartCaption_{cid}", {"left": slot["left"], "top": round(slot["top"] + ch_h + 0.06, 3), "width": slot["width"], "height": cap_h}, cap_tx)
                return {"chart_id": ch_spec.get("chart_id"), "chart_type": ch_spec.get("chart_type"), "series_count": len(ch_spec.get("series") or []), "editable_native_chart": True, "bbox": ch_bbox}

            # --- 1) Title placeholder ---
            title_text = sanitize_xml_text(sl_spec.get("title") or "").strip()
            placeholder_stats["total_slots"] += 1
            title_runs = _build_runs_xml(title_text, latin_major, ea_major, title_pt, colors["title"], bold=True)
            title_algn = "ctr" if role in ("cover", "section") and title_ph and title_ph["type"] == "CENTER_TITLE" else "l"
            title_tx = (
                '<p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="45720" tIns="27432" rIns="45720" bIns="27432"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
                f'<a:p><a:pPr algn="{title_algn}"><a:lnSpc><a:spcPct val="108000"/></a:lnSpc><a:buNone/></a:pPr>{title_runs}</a:p></p:txBody>'
            )
            if title_ph is not None:
                placeholder_stats["native_placeholder_slots"] += 1
                # Inherit exact layout title geometry natively (omit xfrm!)
                _emit_textbox(title_ph["name"], title_ph["bbox"], title_tx, ph_meta=title_ph, omit_xfrm=True)
            else:
                placeholder_stats["fallback_slots"] += 1
                slide_changes.append("placeholder_fallback:layout_missing_title_placeholder")
                _emit_textbox("FallbackTitle", {"left": safe["left"], "top": 0.34, "width": safe["width"], "height": 0.80}, title_tx)

            # --- 2) Optional KPI summary strip at top of safe_box ---
            kpi_cards = sl_spec.get("kpi_cards") or []
            content_box = dict(safe)
            if kpi_cards and role not in ("cover", "section"):
                n_kpi = min(4, len(kpi_cards))
                k_gap = 0.20
                k_h = 1.18 if (sl_spec.get("bullets") or sl_spec.get("figures") or sl_spec.get("tables") or sl_spec.get("charts") or sl_spec.get("columns")) else min(2.2, content_box["height"] * 0.45)
                k_w = (content_box["width"] - k_gap * (n_kpi - 1)) / float(n_kpi)
                val_pt = float(self.preset.get("kpi_value_pt", 26))
                lbl_pt = float(self.preset.get("kpi_label_pt", 12.5))
                for ki, card in enumerate(kpi_cards[:n_kpi]):
                    kb = {
                        "left": round(content_box["left"] + ki * (k_w + k_gap), 3),
                        "top": content_box["top"],
                        "width": round(k_w, 3),
                        "height": round(k_h, 3),
                    }
                    cid = _alloc_id()
                    accent_col = colors["accent"] if ki % 2 == 0 else colors["accent_secondary"]
                    val_runs = _build_runs_xml(str(card.get("value", "")), latin_major, ea_major, val_pt, accent_col, bold=True)
                    lbl_runs = _build_runs_xml(str(card.get("label", "")), latin_minor, ea_minor, lbl_pt, colors["body"], bold=True)
                    det_p = ""
                    if card.get("detail"):
                        det_runs = _build_runs_xml(str(card["detail"]), latin_minor, ea_minor, max(10.5, lbl_pt - 1.5), colors["muted"])
                        det_p = f'<a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="150"/></a:spcBef><a:buNone/></a:pPr>{det_runs}</a:p>'
                    shapes_xml.append(
                        f'<p:sp><p:nvSpPr><p:cNvPr id="{cid}" name="KPICard_{ki + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                        f'<p:spPr>{_xfrm_xml(kb)}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst></a:prstGeom>'
                        f'<a:solidFill><a:srgbClr val="{normalize_hex(colors["surface"])}"/></a:solidFill>'
                        f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{normalize_hex(accent_col)}"/></a:solidFill></a:ln></p:spPr>'
                        f'<p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="73152" tIns="45720" rIns="73152" bIns="45720"/><a:lstStyle/>'
                        f'<a:p><a:pPr algn="ctr"><a:buNone/></a:pPr>{val_runs}</a:p>'
                        f'<a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="250"/></a:spcBef><a:buNone/></a:pPr>{lbl_runs}</a:p>'
                        f'{det_p}</p:txBody></p:sp>'
                    )
                content_box["top"] = round(content_box["top"] + k_h + 0.18, 3)
                content_box["height"] = round(max(1.2, safe["top"] + safe["height"] - content_box["top"]), 3)

            # --- 3) Body / Composite Exhibit Composition (fixes v1.0 elif drop bug!) ---
            bullets = sl_spec.get("bullets") or []
            columns = sl_spec.get("columns") or []
            figures = sl_spec.get("figures") or []
            tables = sl_spec.get("tables") or []
            charts = sl_spec.get("charts") or []

            placed_figs: List[Dict[str, Any]] = []
            placed_tbls: List[Dict[str, Any]] = []
            placed_charts: List[Dict[str, Any]] = []

            if role == "cover":
                sub_lines: List[str] = []
                if sl_spec.get("subtitle"):
                    sub_lines.append(str(sl_spec["subtitle"]))
                sub_lines.extend(str(m) for m in (sl_spec.get("metadata_lines") or []) if str(m).strip())
                if sub_lines:
                    placeholder_stats["total_slots"] += 1
                    p_list = []
                    for i_l, ln in enumerate(sub_lines):
                        pt_s = self.preset["subtitle_pt_ladder"][0] if i_l == 0 else max(13.0, self.preset["subtitle_pt_ladder"][-1] - 1.0)
                        col_s = colors["body"] if i_l == 0 else colors["muted"]
                        runs = _build_runs_xml(ln, latin_minor, ea_minor, pt_s, col_s, bold=(i_l == 0))
                        p_list.append(f'<a:p><a:pPr algn="{title_algn}"><a:spcAft><a:spcPts val="600"/></a:spcAft><a:buNone/></a:pPr>{runs}</a:p>')
                    sub_tx = '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>' + "".join(p_list) + '</p:txBody>'
                    target_sub = sub_phs[0] if sub_phs else (body_phs[0] if body_phs else None)
                    if target_sub is not None:
                        placeholder_stats["native_placeholder_slots"] += 1
                        _emit_textbox(target_sub["name"], target_sub["bbox"], sub_tx, ph_meta=target_sub, omit_xfrm=True)
                    else:
                        placeholder_stats["fallback_slots"] += 1
                        slide_changes.append("placeholder_fallback:cover_subtitle")
                        _emit_textbox("FallbackCoverSubtitle", {"left": safe["left"], "top": round(self.slide_h * 0.50, 3), "width": safe["width"], "height": 2.0}, sub_tx)

            elif role == "section":
                if sl_spec.get("subtitle"):
                    runs = _build_runs_xml(str(sl_spec["subtitle"]), latin_minor, ea_minor, self.preset["subtitle_pt_ladder"][0], colors["muted"])
                    sub_tx = f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="l"><a:buNone/></a:pPr>{runs}</a:p></p:txBody>'
                    target_sub = sub_phs[0] if sub_phs else (body_phs[0] if body_phs else None)
                    if target_sub is not None:
                        placeholder_stats["total_slots"] += 1
                        placeholder_stats["native_placeholder_slots"] += 1
                        _emit_textbox(target_sub["name"], target_sub["bbox"], sub_tx, ph_meta=target_sub, omit_xfrm=True)
                    else:
                        _emit_textbox("SectionSubtitle", {"left": safe["left"], "top": round(self.slide_h * 0.54, 3), "width": safe["width"], "height": 1.2}, sub_tx)

            elif figures and (tables or charts):
                # Composite Figure + Table/Chart side-by-side (never drops either!)
                gutter = 0.24
                lw = round(content_box["width"] * 0.50, 3)
                rw = round(content_box["width"] - lw - gutter, 3)
                l_slot = {"left": content_box["left"], "top": content_box["top"], "width": lw, "height": content_box["height"]}
                r_slot = {"left": round(content_box["left"] + lw + gutter, 3), "top": content_box["top"], "width": rw, "height": content_box["height"]}
                pm = _place_figure(figures[0], l_slot)
                if pm:
                    placed_figs.append(pm)
                if tables:
                    tid = _alloc_id(2)
                    gf_xml, tm, cap_xml = _build_native_table_xml(tid, tables[0], r_slot, latin_minor, ea_minor, colors, self.preset)
                    shapes_xml.append(gf_xml)
                    if cap_xml:
                        shapes_xml.append(cap_xml)
                    placed_tbls.append({"table_id": tables[0].get("table_id"), **tm})
                elif charts:
                    placed_charts.append(_place_chart(charts[0], r_slot))

            elif figures and bullets:
                # Text + Figure split: ALWAYS keep native BODY placeholder on left!
                gutter = 0.26
                lw = round(content_box["width"] * 0.44, 3)
                rw = round(content_box["width"] - lw - gutter, 3)
                l_slot = {"left": content_box["left"], "top": content_box["top"], "width": lw, "height": content_box["height"]}
                r_slot = {"left": round(content_box["left"] + lw + gutter, 3), "top": content_box["top"], "width": rw, "height": content_box["height"]}

                placeholder_stats["total_slots"] += 1
                tx_xml = _build_bullets_txbody(bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt)
                if len(body_phs) >= 2 and not kpi_cards:
                    ph_l, ph_r = body_phs[0], body_phs[1]
                    placeholder_stats["native_placeholder_slots"] += 1
                    _emit_textbox(ph_l["name"], l_slot, tx_xml, ph_meta=ph_l, omit_xfrm=_bbox_inside_safe(ph_l["bbox"]))
                    rb = ph_r["bbox"]
                    rl = max(content_box["left"] + lw + 0.12, rb["left"])
                    rt = max(content_box["top"], rb["top"])
                    rr = min(content_box["left"] + content_box["width"], rb["left"] + rb["width"])
                    rbot = min(content_box["top"] + content_box["height"], rb["top"] + rb["height"])
                    if rr - rl >= 2.0 and rbot - rt >= 2.0:
                        r_slot = {"left": round(rl, 3), "top": round(rt, 3), "width": round(rr - rl, 3), "height": round(rbot - rt, 3)}
                elif len(body_phs) >= 1:
                    # Reuse & resize native BODY placeholder cleanly so placeholder inheritance stays 100%!
                    ph_l = body_phs[0]
                    placeholder_stats["native_placeholder_slots"] += 1
                    _emit_textbox(ph_l["name"], l_slot, tx_xml, ph_meta=ph_l, omit_xfrm=False)
                else:
                    placeholder_stats["fallback_slots"] += 1
                    slide_changes.append("placeholder_fallback:text_and_figure_split")
                    _emit_textbox("AdaptedTextPanel", l_slot, tx_xml)

                n_f = len(figures)
                sh_each = (r_slot["height"] - 0.14 * (n_f - 1)) / max(1, n_f)
                for fi, fspec in enumerate(figures):
                    sub = {"left": r_slot["left"], "top": round(r_slot["top"] + fi * (sh_each + 0.14), 3), "width": r_slot["width"], "height": round(sh_each, 3)}
                    pm = _place_figure(fspec, sub)
                    if pm:
                        placed_figs.append(pm)

            elif figures and not bullets:
                n_f = len(figures)
                gutter = float(self.fig_rules.get("min_gutter_in", 0.22))
                slots: List[Dict[str, float]] = []
                if n_f == 1:
                    if pic_phs and not kpi_cards:
                        pb = pic_phs[0]["bbox"]
                        pl = max(content_box["left"], pb["left"])
                        pt = max(content_box["top"], pb["top"])
                        pr = min(content_box["left"] + content_box["width"], pb["left"] + pb["width"])
                        pbot = min(content_box["top"] + content_box["height"], pb["top"] + pb["height"])
                        slots.append({"left": round(pl, 3), "top": round(pt, 3), "width": round(pr - pl, 3), "height": round(pbot - pt, 3)} if (pr - pl >= 2.5 and pbot - pt >= 2.0) else dict(content_box))
                    else:
                        slots.append(dict(content_box))
                elif n_f <= 3:
                    cw = (content_box["width"] - gutter * (n_f - 1)) / float(n_f)
                    for i in range(n_f):
                        slots.append({"left": round(content_box["left"] + i * (cw + gutter), 3), "top": content_box["top"], "width": round(cw, 3), "height": content_box["height"]})
                else:
                    cw = (content_box["width"] - gutter) / 2.0
                    rh = (content_box["height"] - gutter) / 2.0
                    for i in range(min(4, n_f)):
                        ri, ci = divmod(i, 2)
                        slots.append({"left": round(content_box["left"] + ci * (cw + gutter), 3), "top": round(content_box["top"] + ri * (rh + gutter), 3), "width": round(cw, 3), "height": round(rh, 3)})
                for fspec, slt in zip(figures, slots):
                    pm = _place_figure(fspec, slt)
                    if pm:
                        placed_figs.append(pm)

            elif tables or charts:
                cur_top = content_box["top"]
                rem_h = content_box["height"]
                if bullets:
                    top_h = round(min(1.55, content_box["height"] * 0.30), 3)
                    tx_xml = _build_bullets_txbody(bullets[:4], latin_minor, ea_minor, min(body_pt, 15.0), colors["body"], colors["accent"], 1.12, 4.0)
                    b_slot = {"left": content_box["left"], "top": cur_top, "width": content_box["width"], "height": top_h}
                    placeholder_stats["total_slots"] += 1
                    if body_phs:
                        placeholder_stats["native_placeholder_slots"] += 1
                        _emit_textbox(body_phs[0]["name"], b_slot, tx_xml, ph_meta=body_phs[0], omit_xfrm=False)
                    else:
                        placeholder_stats["fallback_slots"] += 1
                        _emit_textbox("DataSlideSummaryBullets", b_slot, tx_xml)
                    cur_top = round(cur_top + top_h + 0.14, 3)
                    rem_h = round(content_box["top"] + content_box["height"] - cur_top, 3)

                data_slot = {"left": content_box["left"], "top": cur_top, "width": content_box["width"], "height": max(1.6, rem_h)}
                if tables and charts:
                    g = 0.24
                    hw = round((data_slot["width"] - g) / 2.0, 3)
                    ls = {"left": data_slot["left"], "top": data_slot["top"], "width": hw, "height": data_slot["height"]}
                    rs = {"left": round(data_slot["left"] + hw + g, 3), "top": data_slot["top"], "width": hw, "height": data_slot["height"]}
                    tid = _alloc_id(2)
                    gf_xml, tm, cap_xml = _build_native_table_xml(tid, tables[0], ls, latin_minor, ea_minor, colors, self.preset)
                    shapes_xml.append(gf_xml)
                    if cap_xml:
                        shapes_xml.append(cap_xml)
                    placed_tbls.append({"table_id": tables[0].get("table_id"), **tm})
                    placed_charts.append(_place_chart(charts[0], rs))
                elif tables:
                    tid = _alloc_id(2)
                    gf_xml, tm, cap_xml = _build_native_table_xml(tid, tables[0], data_slot, latin_minor, ea_minor, colors, self.preset)
                    shapes_xml.append(gf_xml)
                    if cap_xml:
                        shapes_xml.append(cap_xml)
                    placed_tbls.append({"table_id": tables[0].get("table_id"), **tm})
                elif charts:
                    placed_charts.append(_place_chart(charts[0], data_slot))

            elif columns and len(columns) >= 2:
                n_cols = min(3, len(columns))
                gutter = 0.26
                cw = round((content_box["width"] - gutter * (n_cols - 1)) / float(n_cols), 3)
                for ci, col in enumerate(columns[:n_cols]):
                    placeholder_stats["total_slots"] += 1
                    c_slot = {"left": round(content_box["left"] + ci * (cw + gutter), 3), "top": content_box["top"], "width": cw, "height": content_box["height"]}
                    tx_xml = _build_bullets_txbody(
                        col.get("bullets") or [], latin_minor, ea_minor, body_pt, colors["body"], colors["accent"],
                        line_spacing, space_after_pt, heading=col.get("heading"), heading_pt=self.preset["col_header_pt_ladder"][0],
                    )
                    if ci < len(body_phs) and n_cols == 2:
                        ph = body_phs[ci]
                        placeholder_stats["native_placeholder_slots"] += 1
                        _emit_textbox(ph["name"], c_slot, tx_xml, ph_meta=ph, omit_xfrm=(not kpi_cards and _bbox_inside_safe(ph["bbox"])))
                    else:
                        placeholder_stats["fallback_slots"] += 1
                        slide_changes.append(f"placeholder_fallback:column_{ci + 1}")
                        _emit_textbox(f"AdaptedColumn_{ci + 1}", c_slot, tx_xml)

            elif bullets:
                placeholder_stats["total_slots"] += 1
                tx_xml = _build_bullets_txbody(bullets, latin_minor, ea_minor, body_pt, colors["body"], colors["accent"], line_spacing, space_after_pt)
                if body_phs:
                    ph = body_phs[0]
                    placeholder_stats["native_placeholder_slots"] += 1
                    _emit_textbox(ph["name"], content_box, tx_xml, ph_meta=ph, omit_xfrm=(not kpi_cards and _bbox_inside_safe(ph["bbox"])))
                else:
                    placeholder_stats["fallback_slots"] += 1
                    slide_changes.append("placeholder_fallback:body_content")
                    _emit_textbox("AdaptedBodyContent", content_box, tx_xml)

            # --- 4) Uniform Footer & Monotonic Slide Number across Slides 1..N ---
            if footer_policy.get("enabled", True) and not (role == "cover" and footer_policy.get("skip_cover_slide_number", True)):
                ft_text = sanitize_xml_text(footer_policy.get("footer_text") or "").strip()
                num_text = f"{snum} / {total_slides}" if footer_policy.get("show_slide_number", True) else ""
                date_text = sanitize_xml_text(footer_policy.get("date_text") or "").strip()
                f_pt = float(self.preset["footer_pt"])
                band_top = round(self.slide_h - 0.38, 3)

                if ft_text:
                    runs = _build_runs_xml(ft_text, latin_minor, ea_minor, f_pt, colors["muted"])
                    ftx = f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="l"><a:buNone/></a:pPr>{runs}</a:p></p:txBody>'
                    if ftr_ph:
                        _emit_textbox(ftr_ph["name"], ftr_ph["bbox"], ftx, ph_meta=ftr_ph, omit_xfrm=True)
                    else:
                        _emit_textbox("BatchFooterText", {"left": safe["left"], "top": band_top, "width": round(self.slide_w - 2.3, 3), "height": 0.28}, ftx)

                if num_text:
                    runs = _build_runs_xml(num_text, latin_minor, ea_minor, f_pt, colors["muted"])
                    ntx = f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="r"><a:buNone/></a:pPr>{runs}</a:p></p:txBody>'
                    if num_ph:
                        _emit_textbox(num_ph["name"], num_ph["bbox"], ntx, ph_meta=num_ph, omit_xfrm=True)
                    else:
                        _emit_textbox("BatchSlideNumber", {"left": round(self.slide_w - 1.55, 3), "top": band_top, "width": 1.0, "height": 0.28}, ntx)

                if date_text and dt_ph:
                    runs = _build_runs_xml(date_text, latin_minor, ea_minor, f_pt, colors["muted"])
                    dtx = f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="l"><a:buNone/></a:pPr>{runs}</a:p></p:txBody>'
                    _emit_textbox(dt_ph["name"], dt_ph["bbox"], dtx, ph_meta=dt_ph, omit_xfrm=True)

            # --- 5) Structured Speaker Notes ---
            notes_lines = _format_speaker_notes(sl_spec.get("speaker_notes"))
            notes_xml = None
            notes_rels = None
            if notes_lines:
                n_rid = _alloc_rid()
                slide_rels_entries.append((n_rid, REL_NOTES_SLIDE, f"../notesSlides/notesSlide{snum}.xml"))
                notes_xml = _build_notes_slide_xml(notes_lines)
                notes_rels = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
                    f'  <Relationship Id="rId1" Type="{REL_NOTES_MASTER}" Target="../notesMasters/notesMaster1.xml"/>\n'
                    f'  <Relationship Id="rId2" Type="{REL_SLIDE}" Target="../slides/slide{snum}.xml"/>\n'
                    '</Relationships>\n'
                )
                notes_md_sections.append(f"## Slide {snum}: {strip_inline_markup(title_text)}\n" + "\n".join(notes_lines) + "\n")

            # Assemble final slide XML & rels
            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
                '  <p:cSld>\n'
                '    <p:spTree>\n'
                '      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
                '      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
                + "\n".join("      " + sx for sx in shapes_xml)
                + "\n    </p:spTree>\n  </p:cSld>\n  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n</p:sld>\n"
            )
            slide_rels_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
                + "\n".join(f'  <Relationship Id="{rid}" Type="{rtype}" Target="{xml_escape(tgt)}"/>' for rid, rtype, tgt in slide_rels_entries)
                + "\n</Relationships>\n"
            )
            self.slide_parts.append((snum, slide_xml, slide_rels_xml, notes_xml, notes_rels))

            for ch_msg in slide_changes:
                change_records.append({"scope": f"slide_{snum}", "action": ch_msg.split(":")[0], "detail": ch_msg})
            change_records.append({
                "scope": f"slide_{snum}",
                "action": "adapted_to_target_layout",
                "detail": f"Slide {snum} ({role}) -> layout[{layout_meta['layout_index']}] '{layout_meta['name']}' ({l_part}), title={title_pt}pt, body={body_pt}pt, notes={bool(notes_lines)}.",
            })

            evidence_slides.append({
                "slide_number": snum,
                "source_slide_index": sl_spec.get("source_slide_index"),
                "title": strip_inline_markup(title_text),
                "role": role,
                "target_layout": layout_meta["name"],
                "target_layout_part": l_part,
                "master_inherited": True,
                "claim_summary": strip_inline_markup(title_text),
                "evidence_refs": sl_spec.get("evidence_refs") or [],
                "figures_on_slide": placed_figs,
                "tables_on_slide": placed_tbls,
                "charts_on_slide": placed_charts,
                "notes_evidence_anchor": (sl_spec.get("speaker_notes") or {}).get("evidence_anchor", "") if isinstance(sl_spec.get("speaker_notes"), dict) else "",
                "uncertainty": sl_spec.get("uncertainty_notes") or [],
            })

        # --- Write final byte-faithful cloned ZIP archive ---
        self._write_cloned_pptx(out_pptx)

        adoption_rate = round(
            placeholder_stats["native_placeholder_slots"] / max(1, placeholder_stats["total_slots"]), 3
        )
        return {
            "output_pptx": str(out_pptx.resolve()),
            "output_pptx_sha256": sha256_file(out_pptx),
            "slide_count": total_slides,
            "placeholder_stats": {**placeholder_stats, "adoption_rate": adoption_rate},
            "evidence_slides": evidence_slides,
            "change_records": change_records,
            "speaker_notes_md": "\n".join(notes_md_sections),
        }

    def _write_cloned_pptx(self, out_pptx: Path) -> None:
        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        has_any_notes = any(nx is not None for _, _, _, nx, _ in self.slide_parts)

        with zipfile.ZipFile(self.openable_template, "r") as zin:
            existing_names = set(zin.namelist())
            has_notes_master = any(re.match(r"^ppt/notesMasters/notesMaster\d+\.xml$", n) for n in existing_names)
            need_create_nm = has_any_notes and not has_notes_master

            # Read & mutate presentation.xml, presentation.xml.rels, [Content_Types].xml
            pres_root = ET.fromstring(zin.read("ppt/presentation.xml"))
            prels_root = ET.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
            ct_root = ET.fromstring(zin.read("[Content_Types].xml"))

            # Remove old slide relationships from presentation.xml.rels
            max_rid_num = 0
            old_rel_nodes = []
            for rel in list(prels_root):
                rid = rel.attrib.get("Id", "")
                m = re.match(r"^rId(\d+)$", rid)
                if m:
                    max_rid_num = max(max_rid_num, int(m.group(1)))
                if rel.attrib.get("Type") == REL_SLIDE:
                    old_rel_nodes.append(rel)
            for node in old_rel_nodes:
                prels_root.remove(node)

            rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
            if need_create_nm:
                max_rid_num += 1
                nm_rid = f"rId{max_rid_num}"
                nm_rel = ET.SubElement(prels_root, f"{{{rel_ns}}}Relationship")
                nm_rel.set("Id", nm_rid)
                nm_rel.set("Type", REL_NOTES_MASTER)
                nm_rel.set("Target", "notesMasters/notesMaster1.xml")

                # Insert <p:notesMasterIdLst> immediately after <p:sldMasterIdLst>
                existing_nml = pres_root.find("p:notesMasterIdLst", NS)
                if existing_nml is None:
                    nml = ET.Element(f"{{{NS['p']}}}notesMasterIdLst")
                    nmid = ET.SubElement(nml, f"{{{NS['p']}}}notesMasterId")
                    nmid.set(f"{{{NS['r']}}}id", nm_rid)
                    insert_at = 0
                    for idx_c, ch in enumerate(list(pres_root)):
                        if ch.tag == f"{{{NS['p']}}}sldMasterIdLst":
                            insert_at = idx_c + 1
                            break
                    pres_root.insert(insert_at, nml)

            # Rebuild <p:sldIdLst> in exact XSD position (after notesMasterIdLst/handoutMasterIdLst, before sldSz)
            old_sld_lst = pres_root.find("p:sldIdLst", NS)
            if old_sld_lst is not None:
                pres_root.remove(old_sld_lst)
            new_sld_lst = ET.Element(f"{{{NS['p']}}}sldIdLst")
            for idx_s, (snum, _, _, _, _) in enumerate(self.slide_parts):
                max_rid_num += 1
                s_rid = f"rId{max_rid_num}"
                s_rel = ET.SubElement(prels_root, f"{{{rel_ns}}}Relationship")
                s_rel.set("Id", s_rid)
                s_rel.set("Type", REL_SLIDE)
                s_rel.set("Target", f"slides/slide{snum}.xml")

                sid_el = ET.SubElement(new_sld_lst, f"{{{NS['p']}}}sldId")
                sid_el.set("id", str(256 + idx_s))
                sid_el.set(f"{{{NS['r']}}}id", s_rid)

            insert_sld_at = len(list(pres_root))
            for idx_c, ch in enumerate(list(pres_root)):
                local = ch.tag.split("}")[-1]
                if local in ("sldSz", "notesSz", "smartTags", "embeddedFontLst", "defaultTextStyle", "extLst"):
                    insert_sld_at = idx_c
                    break
            pres_root.insert(insert_sld_at, new_sld_lst)

            # Update [Content_Types].xml
            ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
            existing_defaults: set[str] = set()
            for node in list(ct_root):
                tag_l = node.tag.split("}")[-1]
                if tag_l == "Default":
                    existing_defaults.add((node.attrib.get("Extension") or "").lower())
                elif tag_l == "Override":
                    pn = node.attrib.get("PartName", "")
                    if re.match(r"^/ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml$", pn):
                        ct_root.remove(node)
                    elif pn == "/ppt/presentation.xml":
                        node.set("ContentType", CT_PRES)

            for ext in sorted(self.media_exts):
                if ext not in existing_defaults and ext in IMAGE_CONTENT_TYPES:
                    d = ET.SubElement(ct_root, f"{{{ct_ns}}}Default")
                    d.set("Extension", ext)
                    d.set("ContentType", IMAGE_CONTENT_TYPES[ext])
                    existing_defaults.add(ext)

            # Allocate a dedicated theme part for notesMaster1 (PowerPoint 16 rejects sharing slideMaster's theme1.xml!)
            nm_theme_part = None
            nm_theme_bytes = None
            if need_create_nm:
                existing_themes = sorted(n for n in existing_names if re.match(r"^ppt/theme/theme\d+\.xml$", n))
                max_t = 0
                for tn in existing_themes:
                    m_t = re.search(r"theme(\d+)\.xml$", tn)
                    if m_t:
                        max_t = max(max_t, int(m_t.group(1)))
                nm_theme_part = f"ppt/theme/theme{max_t + 1}.xml"
                nm_theme_bytes = zin.read(existing_themes[0]) if existing_themes else None
                ov = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
                ov.set("PartName", "/ppt/notesMasters/notesMaster1.xml")
                ov.set("ContentType", CT_NOTES_MASTER)
                ov_th = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
                ov_th.set("PartName", "/" + nm_theme_part)
                ov_th.set("ContentType", "application/vnd.openxmlformats-officedocument.theme+xml")

            for snum, _, _, nx, _ in self.slide_parts:
                ov = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
                ov.set("PartName", f"/ppt/slides/slide{snum}.xml")
                ov.set("ContentType", CT_SLIDE)
                if nx is not None:
                    nov = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
                    nov.set("PartName", f"/ppt/notesSlides/notesSlide{snum}.xml")
                    nov.set("ContentType", CT_NOTES_SLIDE)

            for cpart in sorted(self.chart_parts.keys()):
                cov = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
                cov.set("PartName", "/" + cpart)
                cov.set("ContentType", CT_CHART)

            # Serialize mutated XML parts cleanly
            ET.register_namespace("", ct_ns)
            ct_bytes = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)
            ET.register_namespace("", rel_ns)
            prels_bytes = ET.tostring(prels_root, encoding="utf-8", xml_declaration=True)
            pres_bytes = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

            nm_theme_target = posixpath.relpath(nm_theme_part, "ppt/notesMasters") if nm_theme_part else "../theme/theme2.xml"

            with zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    fn = item.filename
                    # Strip old sample slides, old notesSlides, and their rels
                    if re.match(r"^ppt/slides/slide\d+\.xml$", fn):
                        continue
                    if re.match(r"^ppt/slides/_rels/slide\d+\.xml\.rels$", fn):
                        continue
                    if re.match(r"^ppt/notesSlides/notesSlide\d+\.xml$", fn):
                        continue
                    if re.match(r"^ppt/notesSlides/_rels/notesSlide\d+\.xml\.rels$", fn):
                        continue
                    if fn == "[Content_Types].xml":
                        zout.writestr(fn, ct_bytes)
                    elif fn == "ppt/presentation.xml":
                        zout.writestr(fn, pres_bytes)
                    elif fn == "ppt/_rels/presentation.xml.rels":
                        zout.writestr(fn, prels_bytes)
                    elif fn == "docProps/app.xml":
                        zout.writestr(fn, _clean_app_xml(zin.read(fn), len(self.slide_parts), sum(1 for x in self.slide_parts if x[3])))
                    else:
                        zout.writestr(item, zin.read(fn))

                if need_create_nm:
                    if nm_theme_part and nm_theme_bytes:
                        zout.writestr(nm_theme_part, nm_theme_bytes)
                    zout.writestr("ppt/notesMasters/notesMaster1.xml", _minimal_notes_master_xml().encode("utf-8"))
                    zout.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels", _minimal_notes_master_rels(nm_theme_target).encode("utf-8"))

                for snum, sxml, srels, nxml, nrels in self.slide_parts:
                    zout.writestr(f"ppt/slides/slide{snum}.xml", sxml.encode("utf-8"))
                    zout.writestr(f"ppt/slides/_rels/slide{snum}.xml.rels", srels.encode("utf-8"))
                    if nxml and nrels:
                        zout.writestr(f"ppt/notesSlides/notesSlide{snum}.xml", nxml.encode("utf-8"))
                        zout.writestr(f"ppt/notesSlides/_rels/notesSlide{snum}.xml.rels", nrels.encode("utf-8"))

                for mpart, mbytes in self.media_parts.items():
                    zout.writestr(mpart, mbytes)
                for cpart, cxml in self.chart_parts.items():
                    zout.writestr(cpart, cxml.encode("utf-8"))


def _clean_app_xml(raw: bytes, slide_count: int, notes_count: int) -> bytes:
    """Update Slides/Notes count and strip stale TitlesOfParts/HeadingPairs to prevent PowerPoint warnings."""
    try:
        ns_ep = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
        ET.register_namespace("", ns_ep)
        root = ET.fromstring(raw)
        for drop_tag in ("HeadingPairs", "TitlesOfParts"):
            el = root.find(f"{{{ns_ep}}}{drop_tag}")
            if el is not None:
                root.remove(el)
        sl = root.find(f"{{{ns_ep}}}Slides")
        if sl is not None:
            sl.text = str(slide_count)
        nt = root.find(f"{{{ns_ep}}}Notes")
        if nt is not None:
            nt.text = str(notes_count)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    except Exception:
        return raw


def _format_speaker_notes(notes_spec: Any) -> List[str]:
    lines: List[str] = []
    if isinstance(notes_spec, str) and notes_spec.strip():
        lines.extend(ln.strip() for ln in sanitize_xml_text(notes_spec).splitlines() if ln.strip())
    elif isinstance(notes_spec, dict):
        if notes_spec.get("pacing_seconds"):
            lines.append(f"[Pacing] ~{int(notes_spec['pacing_seconds'])}s")
        dps = notes_spec.get("delivery_points") or []
        if dps:
            lines.append("[Delivery Key Points]")
            for d in dps:
                s = sanitize_xml_text(d).strip()
                if s:
                    lines.append(f"- {s}")
        if notes_spec.get("transition"):
            lines.append(f"[Transition] {sanitize_xml_text(notes_spec['transition']).strip()}")
        if notes_spec.get("evidence_anchor"):
            lines.append(f"[Evidence Anchor] {sanitize_xml_text(notes_spec['evidence_anchor']).strip()}")
        if notes_spec.get("qa_backup"):
            lines.append(f"[Q&A Backup] {sanitize_xml_text(notes_spec['qa_backup']).strip()}")
    return lines


def _build_notes_slide_xml(lines: List[str]) -> str:
    p_xml = "".join(
        f'<a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t xml:space="preserve">{xml_escape(ln)}</a:t></a:r></a:p>'
        for ln in lines
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
        '  <p:cSld><p:spTree>\n'
        '    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n'
        '    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>\n'
        '    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>\n'
        '    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{p_xml}</p:txBody></p:sp>\n'
        '  </p:spTree></p:cSld>\n  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n</p:notes>\n'
    )


# ---------------------------------------------------------------------------
# Pure-Stdlib Built-Deck Reader (for independent 15-dim audit without python-pptx)
# ---------------------------------------------------------------------------

def read_built_deck_ooxml(pptx_path: Path) -> Dict[str, Any]:
    """Read an arbitrary .pptx completely in pure stdlib for independent OOXML & visual auditing."""
    integrity_errors: List[str] = []
    if not pptx_path.is_file() or pptx_path.stat().st_size == 0:
        return {"valid_ooxml": False, "integrity_errors": ["File missing or empty"], "slides": []}

    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except Exception as exc:
        return {"valid_ooxml": False, "integrity_errors": [f"Not a valid ZIP archive: {exc}"], "slides": []}

    with zf:
        names = set(zf.namelist())
        for req in ("[Content_Types].xml", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
            if req not in names:
                integrity_errors.append(f"Missing required OPC part: {req}")

        # Verify XML well-formedness & internal relationship targets
        for n in sorted(names):
            if n.endswith(".xml") or n.endswith(".rels"):
                try:
                    root = ET.fromstring(zf.read(n))
                except Exception as exc:
                    integrity_errors.append(f"Malformed XML {n}: {exc}")
                    continue
                if n.endswith(".rels"):
                    # Derive owner part
                    owner = n.replace("/_rels/", "/").replace("_rels/", "")[:-5]
                    for rel in root:
                        if rel.tag.endswith("Relationship") and rel.attrib.get("TargetMode") != "External":
                            tgt = rel.attrib.get("Target", "")
                            if tgt:
                                resolved = _resolve_target(owner, tgt)
                                if resolved not in names:
                                    integrity_errors.append(f"Broken rel in {n}: {tgt} -> {resolved}")

        if integrity_errors:
            return {"valid_ooxml": False, "integrity_errors": integrity_errors[:25], "slides": []}

        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _parse_rels(zf, "ppt/presentation.xml")
        sld_sz = pres_root.find("p:sldSz", NS)
        slide_w = emu_to_in(int(sld_sz.attrib.get("cx", str(in_to_emu(13.3333))))) if sld_sz is not None else 13.3333
        slide_h = emu_to_in(int(sld_sz.attrib.get("cy", str(in_to_emu(7.5))))) if sld_sz is not None else 7.5

        # Cache masters and layouts for inherited bbox & background lookup
        master_cache: Dict[str, Dict[str, Any]] = {}
        layout_cache: Dict[str, Dict[str, Any]] = {}

        def _get_master(mp: str) -> Dict[str, Any]:
            if mp in master_cache:
                return master_cache[mp]
            m_root = ET.fromstring(zf.read(mp))
            m_rels = _parse_rels(zf, mp)
            tp = next((r["resolved"] for r in m_rels.values() if r["type"] == REL_THEME), None)
            th = _parse_theme_part(zf, tp)
            cm = dict(DEFAULT_CLR_MAP)
            cm_el = m_root.find("p:clrMap", NS)
            if cm_el is not None:
                for k in DEFAULT_CLR_MAP:
                    if k in cm_el.attrib:
                        cm[k] = cm_el.attrib[k]
            bg = _resolve_bg_hex(m_root, th["clr_scheme"], cm) or th["clr_scheme"].get(cm.get("bg1", "lt1"), "FFFFFF")
            phs, chrome = _collect_chrome_and_placeholders(m_root, slide_w, slide_h)
            ph_map: Dict[Tuple[str, str], Dict[str, float]] = {}
            for p in phs:
                if p["has_explicit_xfrm"]:
                    ph_map[(p["raw_type"], p["raw_idx"])] = p["bbox"]
                    ph_map.setdefault((p["raw_type"], ""), p["bbox"])
                    ph_map.setdefault(("", p["raw_idx"]), p["bbox"])
            info = {"part": mp, "clr_scheme": th["clr_scheme"], "clr_map": cm, "bg": bg, "ph_map": ph_map, "chrome": chrome}
            master_cache[mp] = info
            return info

        def _get_layout(lp: str) -> Dict[str, Any]:
            if lp in layout_cache:
                return layout_cache[lp]
            l_root = ET.fromstring(zf.read(lp))
            l_rels = _parse_rels(zf, lp)
            mp = next((r["resolved"] for r in l_rels.values() if r["type"] == REL_MASTER), "")
            m_info = _get_master(mp) if (mp and mp in names) else {"part": "", "clr_scheme": dict(DEFAULT_CLR_SCHEME), "clr_map": dict(DEFAULT_CLR_MAP), "bg": "FFFFFF", "ph_map": {}, "chrome": []}
            csld = l_root.find("p:cSld", NS)
            l_name = (csld.attrib.get("name") if csld is not None else "") or posixpath.basename(lp)
            bg = _resolve_bg_hex(l_root, m_info["clr_scheme"], m_info["clr_map"]) or m_info["bg"]
            phs, l_chrome = _collect_chrome_and_placeholders(l_root, slide_w, slide_h, m_info["ph_map"])
            ph_map = dict(m_info["ph_map"])
            for p in phs:
                ph_map[(p["raw_type"], p["raw_idx"])] = p["bbox"]
                ph_map.setdefault((p["raw_type"], ""), p["bbox"])
                ph_map.setdefault(("", p["raw_idx"]), p["bbox"])
            info = {
                "part": lp, "name": l_name, "master_part": m_info["part"],
                "clr_scheme": m_info["clr_scheme"], "clr_map": m_info["clr_map"],
                "bg": bg, "ph_map": ph_map, "chrome": m_info["chrome"] + l_chrome,
            }
            layout_cache[lp] = info
            return info

        slides_data: List[Dict[str, Any]] = []
        all_req_fonts: set[str] = set()
        for s_idx, sid in enumerate(pres_root.findall("p:sldIdLst/p:sldId", NS), start=1):
            rid = sid.attrib.get(f"{{{NS['r']}}}id", "")
            if rid not in pres_rels:
                continue
            s_part = pres_rels[rid]["resolved"]
            s_root = ET.fromstring(zf.read(s_part))
            s_rels = _parse_rels(zf, s_part)
            lp = next((r["resolved"] for r in s_rels.values() if r["type"] == REL_LAYOUT), "")
            l_info = _get_layout(lp) if (lp and lp in names) else {
                "part": "", "name": "none", "master_part": "", "clr_scheme": dict(DEFAULT_CLR_SCHEME),
                "clr_map": dict(DEFAULT_CLR_MAP), "bg": "FFFFFF", "ph_map": {}, "chrome": [],
            }
            s_bg = _resolve_bg_hex(s_root, l_info["clr_scheme"], l_info["clr_map"]) or l_info["bg"]

            shapes: List[Dict[str, Any]] = []
            pics: List[Dict[str, Any]] = []
            table_cnt = 0
            chart_cnt = 0

            sp_tree = s_root.find("p:cSld/p:spTree", NS)
            if sp_tree is not None:
                for ch in sp_tree:
                    tg = ch.tag.split("}")[-1]
                    if tg in ("nvGrpSpPr", "grpSpPr"):
                        continue
                    nv = ch.find("p:nvSpPr", NS) or ch.find("p:nvPicPr", NS) or ch.find("p:nvGraphicFramePr", NS)
                    c_nv = nv.find("p:cNvPr", NS) if nv is not None else None
                    name = c_nv.attrib.get("name", tg) if c_nv is not None else tg
                    ph = nv.find("p:nvPr/p:ph", NS) if nv is not None else None
                    raw_pt = ph.attrib.get("type", "") if ph is not None else ""
                    raw_idx = ph.attrib.get("idx", "") if ph is not None else ""
                    canon_pt = PH_TYPE_CANON.get(raw_pt, "OBJECT" if (ph is not None and not raw_pt) else raw_pt.upper())

                    sp_pr = ch.find("p:spPr", NS)
                    bbox = _parse_xfrm_in(sp_pr) or _parse_xfrm_in(ch)
                    if bbox is None and ph is not None:
                        bbox = (
                            l_info["ph_map"].get((raw_pt, raw_idx))
                            or l_info["ph_map"].get((raw_pt, ""))
                            or l_info["ph_map"].get(("", raw_idx))
                        )
                    bbox = bbox or {"left": 0.0, "top": 0.0, "width": 0.0, "height": 0.0}

                    # Determine shape own fill (for card/table cell contrast)
                    shape_bg = s_bg
                    if sp_pr is not None:
                        sf = sp_pr.find("a:solidFill", NS)
                        if sf is not None:
                            fc = extract_color_from_elem(sf, l_info["clr_scheme"], l_info["clr_map"])
                            if fc:
                                shape_bg = fc

                    if tg == "pic":
                        blip = ch.find(".//a:blip", NS)
                        brid = blip.attrib.get(f"{{{NS['r']}}}embed", "") if blip is not None else ""
                        px_w, px_h = None, None
                        if brid in s_rels and s_rels[brid]["resolved"] in names:
                            px_w, px_h, _ = probe_image_bytes(zf.read(s_rels[brid]["resolved"]))
                        dist = 0.0
                        eff_dpi = None
                        if px_w and px_h and bbox["width"] > 0 and bbox["height"] > 0:
                            nat_r = px_w / float(px_h)
                            plc_r = bbox["width"] / float(bbox["height"])
                            dist = round(abs(plc_r / max(0.001, nat_r) - 1.0), 5)
                            eff_dpi = round(min(px_w / bbox["width"], px_h / bbox["height"]), 1)
                        pic_info = {"name": name, "bbox": bbox, "pixel_size": [px_w, px_h], "aspect_distortion": dist, "effective_dpi": eff_dpi}
                        pics.append(pic_info)
                        shapes.append({"kind": "picture", **pic_info, "is_placeholder": ph is not None, "ph_type": canon_pt})
                        continue

                    if tg == "graphicFrame":
                        tbl = ch.find(".//a:tbl", NS)
                        if tbl is not None:
                            table_cnt += 1
                            tbl_runs = []
                            tbl_texts = []
                            for tc in tbl.findall(".//a:tc", NS):
                                tc_bg = s_bg
                                tcpr = tc.find("a:tcPr", NS)
                                if tcpr is not None:
                                    tcf = tcpr.find("a:solidFill", NS)
                                    if tcf is not None:
                                        fc = extract_color_from_elem(tcf, l_info["clr_scheme"], l_info["clr_map"])
                                        if fc:
                                            tc_bg = fc
                                for r in tc.findall(".//a:r", NS):
                                    t = r.findtext("a:t", "", NS)
                                    if not t or not t.strip():
                                        continue
                                    tbl_texts.append(t)
                                    rpr = r.find("a:rPr", NS)
                                    r_info = _inspect_rpr(rpr, t, tc_bg, l_info["clr_scheme"], l_info["clr_map"], all_req_fonts)
                                    tbl_runs.append(r_info)
                            shapes.append({"kind": "table", "name": name, "bbox": bbox, "text": " ".join(tbl_texts), "runs": tbl_runs, "is_placeholder": False, "ph_type": ""})
                            continue
                        if ch.find(".//c:chart", NS) is not None:
                            chart_cnt += 1
                            shapes.append({"kind": "chart", "name": name, "bbox": bbox, "text": "", "runs": [], "is_placeholder": False, "ph_type": ""})
                            continue

                    if tg == "sp":
                        tx = ch.find("p:txBody", NS)
                        runs_info: List[Dict[str, Any]] = []
                        paras_plain: List[Dict[str, Any]] = []
                        if tx is not None:
                            for p in tx.findall("a:p", NS):
                                p_txt = []
                                p_pt = None
                                for r in p.findall("a:r", NS):
                                    t = r.findtext("a:t", "", NS)
                                    if t:
                                        p_txt.append(t)
                                    rpr = r.find("a:rPr", NS)
                                    ri = _inspect_rpr(rpr, t, shape_bg, l_info["clr_scheme"], l_info["clr_map"], all_req_fonts)
                                    if ri["size_pt"] and p_pt is None:
                                        p_pt = ri["size_pt"]
                                    if t and t.strip():
                                        runs_info.append(ri)
                                joined = "".join(p_txt).strip()
                                if joined:
                                    paras_plain.append({"text": joined, "font_pt": p_pt or 16.0})
                        shapes.append({
                            "kind": "text" if tx is not None else "decoration",
                            "name": name,
                            "bbox": bbox,
                            "is_placeholder": ph is not None,
                            "ph_type": canon_pt,
                            "text": "\n".join(p["text"] for p in paras_plain),
                            "paragraphs": paras_plain,
                            "runs": runs_info,
                            "bg_hex": shape_bg,
                        })

            # Speaker notes
            notes_text = ""
            npart = next((r["resolved"] for r in s_rels.values() if r["type"] == REL_NOTES_SLIDE), "")
            if npart and npart in names:
                nroot = ET.fromstring(zf.read(npart))
                nlines = [t.text for t in nroot.findall(".//p:sp//a:t", NS) if t.text and t.text.strip()]
                notes_text = "\n".join(nlines).strip()

            slides_data.append({
                "slide_number": s_idx,
                "slide_part": s_part,
                "layout_part": l_info["part"],
                "layout_name": l_info["name"],
                "master_part": l_info["master_part"],
                "background_hex": s_bg,
                "chrome_shapes": l_info["chrome"],
                "shapes": shapes,
                "pictures": pics,
                "table_count": table_cnt,
                "chart_count": chart_cnt,
                "notes_text": notes_text,
            })

    return {
        "valid_ooxml": True,
        "integrity_errors": [],
        "slide_width_in": slide_w,
        "slide_height_in": slide_h,
        "aspect_ratio": round(slide_w / max(0.01, slide_h), 4),
        "slide_count": len(slides_data),
        "requested_fonts": sorted(all_req_fonts),
        "slides": slides_data,
    }


def _inspect_rpr(
    rpr: Optional[ET.Element],
    text: str,
    bg_hex: str,
    clr_scheme: Dict[str, str],
    clr_map: Dict[str, str],
    font_acc: set[str],
) -> Dict[str, Any]:
    sz_pt = None
    bold = False
    fg_hex = None
    latin_tf = None
    ea_tf = None
    if rpr is not None:
        sz = rpr.attrib.get("sz")
        if sz and sz.isdigit():
            sz_pt = round(int(sz) / 100.0, 2)
        bold = rpr.attrib.get("b") in ("1", "true")
        sf = rpr.find("a:solidFill", NS)
        if sf is not None:
            fg_hex = extract_color_from_elem(sf, clr_scheme, clr_map)
        lat = rpr.find("a:latin", NS)
        if lat is not None and lat.attrib.get("typeface"):
            latin_tf = lat.attrib["typeface"]
            if not latin_tf.startswith("+"):
                font_acc.add(latin_tf)
        ea = rpr.find("a:ea", NS)
        if ea is not None and ea.attrib.get("typeface"):
            ea_tf = ea.attrib["typeface"]
            if not ea_tf.startswith("+"):
                font_acc.add(ea_tf)
    cr = contrast_ratio(fg_hex, bg_hex) if fg_hex else None
    return {
        "text": text,
        "size_pt": sz_pt,
        "bold": bold,
        "fg_hex": fg_hex,
        "bg_hex": bg_hex,
        "contrast_ratio": cr,
        "latin_font": latin_tf,
        "ea_font": ea_tf,
        "has_cjk": contains_cjk(text),
    }
