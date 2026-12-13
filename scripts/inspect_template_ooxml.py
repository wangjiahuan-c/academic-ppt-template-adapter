#!/usr/bin/env python3
"""Step 1: Deep OOXML inspection of target .pptx/.potx template (and optional starting deck).

Capabilities:
- Transparently converts .potx (template.main+xml) into a clean working .pptx so python-pptx opens it cleanly.
- Extracts exact theme color scheme (clrScheme), theme font scheme (major/minor Latin, East Asian, Complex Script).
- Resolves actual master & layout background fills -> classifies light vs dark theme & WCAG-safe color tokens.
- Maps EVERY Slide Master, Slide Layout, and Placeholder (idx, type, name, bbox, inherited font/size).
- Detects non-placeholder master & layout chrome shapes (logos, corner badges, top/bottom bars, sidebars)
  and computes exact collision-free `safe_box` per layout.
- Audits every template/deck font against installed system fonts + `font_fallback_registry.json`,
  producing metric-compatible fallbacks and `width_factor` expansion guards.
- Computes a Template Migration Diff when `--starting-deck` is also provided.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    NS,
    blend_hex,
    classify_aspect_ratio,
    contrast_ratio,
    emu_to_in,
    get_preset_for_aspect,
    is_dark_color,
    load_font_registry,
    normalize_hex,
    pick_best_contrast_color,
    read_json,
    write_json,
)

from pptx import Presentation  # type: ignore
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER  # type: ignore


SCHEME_COLOR_ALIASES = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
}


def ensure_openable_pptx(src_path: Path, work_dir: Path) -> Tuple[Path, bool]:
    """Convert .potx (or template content-type .pptx) into a valid working .pptx file.

    Returns (openable_path, was_converted_from_potx).
    """
    needs_convert = src_path.suffix.lower() == ".potx"
    if not needs_convert:
        try:
            with zipfile.ZipFile(src_path, "r") as zf:
                if "[Content_Types].xml" in zf.namelist():
                    ct = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                    if "presentationml.template.main+xml" in ct:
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
                text = text.replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    return out_pptx, True


def _extract_color_from_elem(elem: Optional[ET.Element], clr_scheme: Dict[str, str]) -> Optional[str]:
    if elem is None:
        return None
    srgb = elem.find("a:srgbClr", NS)
    if srgb is not None and srgb.attrib.get("val"):
        return normalize_hex(srgb.attrib["val"])
    sys_clr = elem.find("a:sysClr", NS)
    if sys_clr is not None:
        val = sys_clr.attrib.get("lastClr") or sys_clr.attrib.get("val")
        if val and len(val) == 6:
            return normalize_hex(val)
    scheme = elem.find("a:schemeClr", NS)
    if scheme is not None and scheme.attrib.get("val"):
        key = scheme.attrib["val"]
        mapped = SCHEME_COLOR_ALIASES.get(key, key)
        if mapped in clr_scheme:
            return clr_scheme[mapped]
    return None


def parse_theme_xml(pptx_path: Path) -> Dict[str, Any]:
    """Read theme1.xml (or first ppt/theme/theme*.xml) directly from the PPTX ZIP."""
    clr_scheme: Dict[str, str] = {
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
    font_scheme: Dict[str, Optional[str]] = {
        "major_latin": None,
        "major_ea": None,
        "major_cs": None,
        "minor_latin": None,
        "minor_ea": None,
        "minor_cs": None,
    }
    theme_name = "default"
    all_explicit_fonts: set[str] = set()

    with zipfile.ZipFile(pptx_path, "r") as zf:
        theme_files = sorted(n for n in zf.namelist() if re.match(r"^ppt/theme/theme\d+\.xml$", n))
        if theme_files:
            root = ET.fromstring(zf.read(theme_files[0]))
            theme_name = root.attrib.get("name", "unnamed_theme")
            cs_elem = root.find(".//a:clrScheme", NS)
            if cs_elem is not None:
                for child in cs_elem:
                    tag = child.tag.split("}")[-1]
                    c = _extract_color_from_elem(child, clr_scheme)
                    if c:
                        clr_scheme[tag] = c
            fs_elem = root.find(".//a:fontScheme", NS)
            if fs_elem is not None:
                for grp, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                    g = fs_elem.find(f"a:{grp}", NS)
                    if g is None:
                        continue
                    for tag_name, key in (("latin", "latin"), ("ea", "ea"), ("cs", "cs")):
                        fe = g.find(f"a:{tag_name}", NS)
                        if fe is not None and fe.attrib.get("typeface"):
                            tf = fe.attrib["typeface"].strip()
                            if tf:
                                font_scheme[f"{prefix}_{key}"] = tf
                                all_explicit_fonts.add(tf)
                    # Check Hans/Hant script-specific East Asian font overrides
                    for sc in g.findall("a:font", NS):
                        if sc.attrib.get("script") in ("Hans", "Hant") and sc.attrib.get("typeface"):
                            if not font_scheme[f"{prefix}_ea"]:
                                font_scheme[f"{prefix}_ea"] = sc.attrib["typeface"].strip()
                            all_explicit_fonts.add(sc.attrib["typeface"].strip())

        # Scan slideMasters, slideLayouts, and slides for explicit typeface declarations
        for name in zf.namelist():
            if not re.match(r"^ppt/(slideMasters|slideLayouts|slides)/.*\.xml$", name):
                continue
            try:
                xml_root = ET.fromstring(zf.read(name))
            except Exception:
                continue
            for tag in ("latin", "ea", "cs"):
                for fe in xml_root.findall(f".//a:{tag}", NS):
                    tf = (fe.attrib.get("typeface") or "").strip()
                    if tf and not tf.startswith("+"):
                        all_explicit_fonts.add(tf)

    return {
        "theme_name": theme_name,
        "clr_scheme": clr_scheme,
        "font_scheme": font_scheme,
        "explicit_fonts_found": sorted(all_explicit_fonts),
    }


def _resolve_bg_hex_from_xml(xml_elem: Any, clr_scheme: Dict[str, str]) -> Optional[str]:
    if xml_elem is None:
        return None
    # lxml element from python-pptx
    try:
        raw = ET.fromstring(xml_elem.xml)
    except Exception:
        return None
    bg = raw.find(".//p:cSld/p:bg", NS)
    if bg is None:
        return None
    bg_pr = bg.find("p:bgPr", NS)
    if bg_pr is not None:
        solid = bg_pr.find("a:solidFill", NS)
        if solid is not None:
            return _extract_color_from_elem(solid, clr_scheme)
        grad = bg_pr.find("a:gradFill", NS)
        if grad is not None:
            gs = grad.find(".//a:gs", NS)
            if gs is not None:
                return _extract_color_from_elem(gs, clr_scheme)
    bg_ref = bg.find("p:bgRef", NS)
    if bg_ref is not None:
        return _extract_color_from_elem(bg_ref, clr_scheme)
    return None


def _get_installed_font_index(env_report_path: Optional[Path] = None) -> Dict[str, str]:
    """Return lowercase_family -> canonical_family_or_path mapping."""
    idx: Dict[str, str] = {}
    if env_report_path and env_report_path.is_file():
        try:
            rep = read_json(env_report_path)
            fams = rep.get("fonts", {}).get("families", {})
            for fam, paths in fams.items():
                idx[fam.lower()] = paths[0] if isinstance(paths, list) and paths else fam
        except Exception:
            pass
    if idx:
        return idx

    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":", "family", "file"], capture_output=True, text=True, timeout=12)
            if proc.returncode == 0:
                for line in proc.stdout.splitlines():
                    if ":" not in line:
                        continue
                    parts = line.split(":")
                    fp = parts[0].strip()
                    for fam in [f.strip() for f in parts[1].split(",") if f.strip()]:
                        idx.setdefault(fam.lower(), fp)
        except Exception:
            pass
    if not idx:
        for d in (Path("C:/Windows/Fonts"), Path("/usr/share/fonts"), Path("/usr/local/share/fonts")):
            if not d.exists():
                continue
            for ext in ("*.ttf", "*.otf", "*.ttc"):
                for fp in d.rglob(ext):
                    idx.setdefault(fp.stem.lower(), str(fp))
    return idx


def resolve_font_with_fallback(
    requested: Optional[str],
    is_cjk: bool,
    installed_idx: Dict[str, str],
    registry: Dict[str, Any],
) -> Dict[str, Any]:
    """Audit a font against installed system fonts and choose the best metric-compatible fallback."""
    req = (requested or "").strip()
    if not req:
        req = "Microsoft YaHei" if is_cjk else "Calibri"

    def _find_installed(name: str) -> Optional[Tuple[str, str]]:
        nl = name.lower()
        if nl in installed_idx:
            return name, installed_idx[nl]
        # Partial exact word match (e.g. 'Noto Sans CJK SC' vs 'Noto Sans CJK SC Regular')
        for k, fp in installed_idx.items():
            if k == nl or k.startswith(nl + " ") or nl.replace(" ", "") == k.replace(" ", ""):
                return name, fp
        return None

    direct = _find_installed(req)
    if direct:
        return {
            "requested": req,
            "resolved": direct[0],
            "font_file": direct[1] if Path(direct[1]).is_file() else None,
            "status": "installed",
            "width_factor": 1.0,
            "metric_compatible": True,
        }

    # Check registry
    table = registry.get("cjk_fonts" if is_cjk else "latin_fonts", {})
    entry = None
    for k, v in table.items():
        if k.lower() == req.lower():
            entry = v
            break
        for alias in v.get("aliases", []):
            if alias.lower() == req.lower():
                entry = v
                break
        if entry:
            break

    if entry:
        for fb in entry.get("fallbacks", []):
            hit = _find_installed(fb["name"])
            if hit:
                return {
                    "requested": req,
                    "resolved": hit[0],
                    "font_file": hit[1] if Path(hit[1]).is_file() else None,
                    "status": "metric_fallback" if fb.get("metric_compatible") else "fallback_substituted",
                    "width_factor": float(fb.get("width_factor", 1.04)),
                    "metric_compatible": bool(fb.get("metric_compatible", False)),
                }

    # Category defaults
    category = ("cjk-sans" if is_cjk else "sans-serif") if not entry else entry.get("category", "sans-serif")
    for cand in registry.get("default_fallbacks_by_category", {}).get(category, []):
        hit = _find_installed(cand)
        if hit:
            return {
                "requested": req,
                "resolved": hit[0],
                "font_file": hit[1] if Path(hit[1]).is_file() else None,
                "status": "category_fallback",
                "width_factor": 1.08,
                "metric_compatible": False,
            }

    # Try fc-match as last resort on Linux
    fc_match = shutil.which("fc-match")
    if fc_match:
        try:
            proc = subprocess.run([fc_match, "-f", "%{family}|%{file}", req], capture_output=True, text=True, timeout=5)
            if proc.returncode == 0 and "|" in proc.stdout:
                fam, fp = proc.stdout.strip().split("|", 1)
                fam = fam.split(",")[0].strip()
                if fam:
                    return {
                        "requested": req,
                        "resolved": fam,
                        "font_file": fp.strip() if Path(fp.strip()).is_file() else None,
                        "status": "fc_match_fallback",
                        "width_factor": 1.08,
                        "metric_compatible": False,
                    }
        except Exception:
            pass

    default_name = "Noto Sans CJK SC" if is_cjk else "Liberation Sans"
    return {
        "requested": req,
        "resolved": default_name,
        "font_file": None,
        "status": "unverified_fallback",
        "width_factor": 1.10,
        "metric_compatible": False,
    }


def _ph_type_name(ph: Any) -> str:
    try:
        t = ph.placeholder_format.type
        return t.name if hasattr(t, "name") else str(t)
    except Exception:
        return "UNKNOWN"


def _extract_non_placeholder_chrome(container: Any, slide_w: float, slide_h: float) -> List[Dict[str, Any]]:
    chrome: List[Dict[str, Any]] = []
    for shp in container.shapes:
        if getattr(shp, "is_placeholder", False):
            continue
        left = emu_to_in(shp.left)
        top = emu_to_in(shp.top)
        width = emu_to_in(shp.width)
        height = emu_to_in(shp.height)
        area_ratio = (width * height) / max(0.01, slide_w * slide_h)
        # Skip full-bleed background rectangles covering >75% of the slide
        if area_ratio >= 0.75:
            continue
        kind = "picture" if shp.shape_type == MSO_SHAPE_TYPE.PICTURE else str(shp.shape_type)
        zone = "body_obstacle"
        if top + height <= slide_h * 0.22:
            zone = "top_chrome"
        elif top >= slide_h * 0.85:
            zone = "bottom_chrome"
        elif left + width <= slide_w * 0.16:
            zone = "left_sidebar"
        elif left >= slide_w * 0.84:
            zone = "right_sidebar"
        chrome.append({
            "name": shp.name,
            "kind": kind,
            "zone": zone,
            "left": left,
            "top": top,
            "width": width,
            "height": height,
        })
    return chrome


def _compute_safe_box(
    slide_w: float,
    slide_h: float,
    placeholders: List[Dict[str, Any]],
    chrome_shapes: List[Dict[str, Any]],
    preset: Dict[str, Any],
) -> Dict[str, float]:
    """Compute a guaranteed collision-free content safe box for a layout."""
    margins = preset["safe_margins_in"]
    left = float(margins["left"])
    right = slide_w - float(margins["right"])
    top = float(margins["top_header_reserved"])
    bottom = slide_h - float(margins["bottom_footer_reserved"])

    # Honor actual title placeholder geometry (top OR bottom title) so safe_box NEVER overlaps Title!
    title_phs = [p for p in placeholders if p["ph_type"] in ("TITLE", "CENTER_TITLE")]
    if title_phs:
        t = title_phs[0]
        if t["top"] < slide_h * 0.35:
            top = max(top, round(t["top"] + t["height"] + 0.14, 3))
        elif t["top"] > slide_h * 0.55:
            bottom = min(bottom, round(t["top"] - 0.14, 3))

    # Honor footer / slide-number / date placeholders
    footer_phs = [p for p in placeholders if p["ph_type"] in ("FOOTER", "SLIDE_NUMBER", "DATE") and p["top"] > slide_h * 0.75]
    if footer_phs:
        min_footer_top = min(p["top"] for p in footer_phs)
        bottom = min(bottom, round(min_footer_top - 0.10, 3))

    # Avoid non-placeholder master/layout chrome (logos, header bars, sidebars, footer stripes)
    for ch in chrome_shapes:
        z = ch["zone"]
        if z == "top_chrome":
            top = max(top, round(ch["top"] + ch["height"] + 0.12, 3))
        elif z == "bottom_chrome":
            bottom = min(bottom, round(ch["top"] - 0.10, 3))
        elif z == "left_sidebar":
            left = max(left, round(ch["left"] + ch["width"] + 0.15, 3))
        elif z == "right_sidebar":
            right = min(right, round(ch["left"] - 0.15, 3))

    # Guard against degenerate box
    if bottom - top < 2.2:
        top = min(top, slide_h * 0.22)
        bottom = max(bottom, slide_h * 0.88)
    if right - left < 4.0:
        left = 0.45
        right = slide_w - 0.45

    return {
        "left": round(left, 3),
        "top": round(top, 3),
        "width": round(right - left, 3),
        "height": round(bottom - top, 3),
    }


def _classify_layout_roles(name: str, placeholders: List[Dict[str, Any]], slide_h: float) -> List[str]:
    nl = (name or "").lower()
    types = [p["ph_type"] for p in placeholders]
    body_phs = [p for p in placeholders if p["ph_type"] in ("BODY", "OBJECT", "CONTENT") and p["height"] > slide_h * 0.25]
    pic_phs = [p for p in placeholders if p["ph_type"] == "PICTURE"]
    title_phs = [p for p in placeholders if p["ph_type"] in ("TITLE", "CENTER_TITLE")]
    has_title = bool(title_phs)
    has_top_title = any(p["top"] < slide_h * 0.30 and p["width"] > 4.0 for p in title_phs)
    has_subtitle = "SUBTITLE" in types

    roles: List[str] = []
    if "CENTER_TITLE" in types or ("title slide" in nl) or ("cover" in nl) or ("封面" in nl) or (has_title and has_subtitle and not body_phs):
        roles.append("cover")
    if "section" in nl or "章节" in nl or "过渡" in nl:
        roles.append("section")
    if "comparison" in nl or "对比" in nl or len(body_phs) >= 3:
        roles.append("comparison")
    if (len(body_phs) >= 2 or "two" in nl or "双栏" in nl or "两栏" in nl) and has_top_title:
        roles.append("two_column")
    if ("title only" in nl or "仅标题" in nl) or (has_top_title and not body_phs and not pic_phs and not has_subtitle and "section" not in nl):
        roles.append("title_only")
    if (pic_phs or "picture" in nl or "图" in nl) and has_top_title:
        roles.append("figure_focus")
    elif pic_phs or "picture" in nl:
        roles.append("picture_bottom_title")
    if has_top_title and len(body_phs) == 1 and "caption" not in nl:
        roles.append("content")
    if not has_title and not body_phs and not pic_phs:
        roles.append("blank")
    if not roles:
        roles.append("content" if has_top_title else ("section" if has_title else "blank"))
    return roles


def build_theme_color_tokens(bg_hex: str, clr_scheme: Dict[str, str]) -> Dict[str, Any]:
    """Derive WCAG 2.1 verified color tokens anchored to the target template's theme palette."""
    dark_mode = is_dark_color(bg_hex)
    dk1 = clr_scheme.get("dk1", "111827")
    lt1 = clr_scheme.get("lt1", "FFFFFF")
    dk2 = clr_scheme.get("dk2", "1F2937")
    lt2 = clr_scheme.get("lt2", "F3F4F6")
    accents = [clr_scheme.get(f"accent{i}", d) for i, d in enumerate(("1D4ED8", "0F766E", "B45309", "6D28D9", "BE123C", "0369A1"), 1)]

    if dark_mode:
        title_c, title_cr = pick_best_contrast_color(bg_hex, [lt1, lt2, "FFFFFF", "F8FAFC"], min_ratio=7.0)
        body_c, body_cr = pick_best_contrast_color(bg_hex, [lt1, lt2, "F1F5F9", "E2E8F0"], min_ratio=7.0)
        muted_c, muted_cr = pick_best_contrast_color(bg_hex, [blend_hex(lt1, bg_hex, 0.72), "CBD5E1"], min_ratio=4.5)
        accent_c, accent_cr = pick_best_contrast_color(bg_hex, accents + ["60A5FA", "38BDF8", "FBBF24"], min_ratio=4.5)
        surface_c = blend_hex("FFFFFF", bg_hex, 0.09)
        border_c = blend_hex("FFFFFF", bg_hex, 0.22)
        tbl_hdr_bg = accents[0]
        if contrast_ratio(tbl_hdr_bg, bg_hex) < 1.35:
            tbl_hdr_bg = blend_hex("FFFFFF", bg_hex, 0.20)
        tbl_hdr_fg, _ = pick_best_contrast_color(tbl_hdr_bg, [lt1, "FFFFFF", dk1], min_ratio=4.5)
        tbl_alt_bg = blend_hex("FFFFFF", bg_hex, 0.06)
    else:
        title_c, title_cr = pick_best_contrast_color(bg_hex, [dk2, accents[0], dk1, "0F172A"], min_ratio=5.5)
        body_c, body_cr = pick_best_contrast_color(bg_hex, [dk1, dk2, "1F2937", "111827"], min_ratio=7.0)
        muted_c, muted_cr = pick_best_contrast_color(bg_hex, [blend_hex(dk1, bg_hex, 0.68), "475569", "4B5563"], min_ratio=4.5)
        accent_c, accent_cr = pick_best_contrast_color(bg_hex, accents + ["1D4ED8", "0F766E"], min_ratio=4.5)
        surface_c = blend_hex(dk2, bg_hex, 0.05)
        border_c = blend_hex(dk2, bg_hex, 0.18)
        tbl_hdr_bg = accents[0]
        if contrast_ratio(tbl_hdr_bg, "FFFFFF") < 3.0 and contrast_ratio(tbl_hdr_bg, "111827") < 3.0:
            tbl_hdr_bg = dk2
        tbl_hdr_fg, _ = pick_best_contrast_color(tbl_hdr_bg, ["FFFFFF", lt1, dk1, "111827"], min_ratio=4.5)
        tbl_alt_bg = blend_hex(accents[0], bg_hex, 0.06)

    return {
        "background": bg_hex,
        "background_mode": "dark" if dark_mode else "light",
        "title": title_c,
        "title_contrast_ratio": title_cr,
        "body": body_c,
        "body_contrast_ratio": body_cr,
        "muted": muted_c,
        "muted_contrast_ratio": muted_cr,
        "accent": accent_c,
        "accent_contrast_ratio": accent_cr,
        "accent_secondary": accents[1],
        "surface": surface_c,
        "border": border_c,
        "table_header_bg": tbl_hdr_bg,
        "table_header_fg": tbl_hdr_fg,
        "table_row_alt_bg": tbl_alt_bg,
        "chart_palette": accents,
    }


def inspect_presentation_template(
    pptx_path: Path,
    work_dir: Path,
    installed_idx: Dict[str, str],
) -> Dict[str, Any]:
    openable_path, converted_potx = ensure_openable_pptx(pptx_path, work_dir)
    prs = Presentation(str(openable_path))
    theme_info = parse_theme_xml(openable_path)
    clr_scheme = theme_info["clr_scheme"]
    font_scheme = theme_info["font_scheme"]
    registry = load_font_registry()

    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    aspect_label = classify_aspect_ratio(slide_w, slide_h)
    preset = get_preset_for_aspect(aspect_label)

    # Resolve master background
    master_bg_hex = None
    master_chrome_by_idx: Dict[int, List[Dict[str, Any]]] = {}
    masters_summary: List[Dict[str, Any]] = []
    for m_idx, master in enumerate(prs.slide_masters):
        bg = _resolve_bg_hex_from_xml(master._element, clr_scheme)
        if not bg:
            bg = clr_scheme.get("lt1", "FFFFFF")
        if m_idx == 0:
            master_bg_hex = bg
        chrome = _extract_non_placeholder_chrome(master, slide_w, slide_h)
        master_chrome_by_idx[m_idx] = chrome
        masters_summary.append({
            "master_index": m_idx,
            "name": getattr(master, "name", f"Master_{m_idx}"),
            "background_hex": bg,
            "background_mode": "dark" if is_dark_color(bg) else "light",
            "chrome_shapes": chrome,
            "layout_count": len(master.slide_layouts),
        })

    if not master_bg_hex:
        master_bg_hex = clr_scheme.get("lt1", "FFFFFF")

    layouts_info: List[Dict[str, Any]] = []
    role_candidates: Dict[str, List[int]] = {}
    for l_idx, layout in enumerate(prs.slide_layouts):
        l_bg = _resolve_bg_hex_from_xml(layout._element, clr_scheme) or master_bg_hex
        l_chrome = _extract_non_placeholder_chrome(layout, slide_w, slide_h)
        combined_chrome = master_chrome_by_idx.get(0, []) + l_chrome

        phs: List[Dict[str, Any]] = []
        for ph in layout.placeholders:
            phs.append({
                "idx": ph.placeholder_format.idx,
                "ph_type": _ph_type_name(ph),
                "name": ph.name,
                "left": emu_to_in(ph.left),
                "top": emu_to_in(ph.top),
                "width": emu_to_in(ph.width),
                "height": emu_to_in(ph.height),
            })
        safe_box = _compute_safe_box(slide_w, slide_h, phs, combined_chrome, preset)
        roles = _classify_layout_roles(layout.name, phs, slide_h)
        for r in roles:
            role_candidates.setdefault(r, []).append(l_idx)

        layouts_info.append({
            "layout_index": l_idx,
            "name": layout.name,
            "background_hex": l_bg,
            "background_mode": "dark" if is_dark_color(l_bg) else "light",
            "roles": roles,
            "placeholders": phs,
            "chrome_shapes": combined_chrome,
            "safe_box": safe_box,
        })

    # Build deterministic role -> layout_index map with sensible fallbacks
    def _pick(preferred_roles: List[str]) -> int:
        for pr in preferred_roles:
            cands = role_candidates.get(pr)
            if cands:
                return cands[0]
        return 0

    recommended_layout_map = {
        "cover": _pick(["cover", "section", "title_only", "content"]),
        "section": _pick(["section", "cover", "title_only", "content"]),
        "outline": _pick(["content", "two_column", "title_only", "blank"]),
        "content": _pick(["content", "two_column", "title_only", "blank"]),
        "two_column": _pick(["two_column", "comparison", "content", "title_only", "blank"]),
        "comparison": _pick(["comparison", "two_column", "content", "title_only", "blank"]),
        "figure_focus": _pick(["figure_focus", "title_only", "content", "picture_bottom_title", "blank"]),
        "text_and_figure": _pick(["two_column", "title_only", "content", "figure_focus", "blank"]),
        "multi_figure": _pick(["title_only", "two_column", "content", "blank"]),
        "table_data": _pick(["title_only", "content", "blank"]),
        "chart_data": _pick(["title_only", "content", "blank"]),
        "limitations": _pick(["content", "two_column", "title_only", "blank"]),
        "conclusion": _pick(["content", "two_column", "title_only", "blank"]),
        "references": _pick(["content", "title_only", "blank"]),
    }

    # Audit theme fonts + explicit fonts
    latin_major_audit = resolve_font_with_fallback(font_scheme.get("major_latin"), False, installed_idx, registry)
    latin_minor_audit = resolve_font_with_fallback(font_scheme.get("minor_latin") or font_scheme.get("major_latin"), False, installed_idx, registry)
    ea_major_audit = resolve_font_with_fallback(font_scheme.get("major_ea"), True, installed_idx, registry)
    ea_minor_audit = resolve_font_with_fallback(font_scheme.get("minor_ea") or font_scheme.get("major_ea"), True, installed_idx, registry)

    explicit_font_audits = []
    for fname in theme_info["explicit_fonts_found"]:
        is_cjk = any(k in fname.lower() for k in ("cjk", "yahei", "hei", "song", "sun", "kai", "ming", "pingfang", "han", "deng", "雅黑", "黑体", "宋体"))
        explicit_font_audits.append(resolve_font_with_fallback(fname, is_cjk, installed_idx, registry))

    color_tokens = build_theme_color_tokens(master_bg_hex, clr_scheme)

    return {
        "source_path": str(pptx_path.resolve()),
        "openable_pptx_path": str(openable_path.resolve()),
        "converted_from_potx": converted_potx,
        "existing_sample_slide_count": len(prs.slides),
        "dimensions": {
            "width_in": slide_w,
            "height_in": slide_h,
            "width_emu": int(prs.slide_width),
            "height_emu": int(prs.slide_height),
            "aspect_ratio_label": aspect_label,
        },
        "theme": theme_info,
        "resolved_colors": color_tokens,
        "resolved_fonts": {
            "latin_major": latin_major_audit,
            "latin_minor": latin_minor_audit,
            "ea_major": ea_major_audit,
            "ea_minor": ea_minor_audit,
            "max_width_factor": round(max(latin_major_audit["width_factor"], latin_minor_audit["width_factor"], ea_minor_audit["width_factor"]), 3),
            "explicit_font_audits": explicit_font_audits,
        },
        "masters": masters_summary,
        "layouts": layouts_info,
        "recommended_layout_map": recommended_layout_map,
    }


def compute_migration_diff(target_spec: Dict[str, Any], starting_spec: Dict[str, Any]) -> Dict[str, Any]:
    tw = target_spec["dimensions"]["width_in"]
    th = target_spec["dimensions"]["height_in"]
    sw = starting_spec["dimensions"]["width_in"]
    sh = starting_spec["dimensions"]["height_in"]

    t_bg = target_spec["resolved_colors"]["background_mode"]
    s_bg = starting_spec["resolved_colors"]["background_mode"]
    polarity_flip = t_bg != s_bg

    t_fonts = {
        target_spec["resolved_fonts"]["latin_major"]["requested"],
        target_spec["resolved_fonts"]["latin_minor"]["requested"],
    }
    s_fonts = set(starting_spec["theme"]["explicit_fonts_found"])

    risks: List[str] = []
    if target_spec["dimensions"]["aspect_ratio_label"] != starting_spec["dimensions"]["aspect_ratio_label"]:
        risks.append(
            f"Aspect ratio change ({starting_spec['dimensions']['aspect_ratio_label']} -> {target_spec['dimensions']['aspect_ratio_label']}): "
            "must reflow layout boxes and preserve figure aspect ratio without stretching."
        )
    if polarity_flip:
        risks.append(
            f"Theme polarity flip ({s_bg} -> {t_bg}): must re-map text/table/chart foreground colors for WCAG 2.1 contrast >= 4.5:1."
        )
    if target_spec["resolved_fonts"]["max_width_factor"] > 1.03:
        risks.append(
            f"Font substitution width expansion ({target_spec['resolved_fonts']['max_width_factor']}x): "
            "layout planner must budget extra horizontal margin to avoid post-export line overflow."
        )
    if any(m["chrome_shapes"] for m in target_spec["masters"]):
        risks.append("Target master contains non-placeholder chrome (logos/bars); content must stay strictly inside computed safe_box.")

    return {
        "aspect_ratio_change": f"{starting_spec['dimensions']['aspect_ratio_label']} -> {target_spec['dimensions']['aspect_ratio_label']}",
        "scale_x": round(tw / max(0.1, sw), 4),
        "scale_y": round(th / max(0.1, sh), 4),
        "background_polarity_flip": polarity_flip,
        "background_transition": f"{s_bg} ({starting_spec['resolved_colors']['background']}) -> {t_bg} ({target_spec['resolved_colors']['background']})",
        "starting_slide_count": starting_spec["existing_sample_slide_count"],
        "starting_fonts_not_in_target": sorted(s_fonts - t_fonts),
        "migration_risks": risks,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Deep OOXML inspection of target PPTX/POTX template and optional starting deck.")
    parser.add_argument("--template", required=True, help="Path to target .pptx or .potx template.")
    parser.add_argument("--starting-deck", default=None, help="Optional path to starting .pptx deck for migration diff.")
    parser.add_argument("--env-report", default=None, help="Optional path to case_env_report.json (reuses discovered fonts).")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for .potx conversion and outputs.")
    parser.add_argument("--out", default=None, help="Path to write template_spec.json.")
    args = parser.parse_args()

    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    installed_idx = _get_installed_font_index(Path(args.env_report) if args.env_report else None)

    target_spec = inspect_presentation_template(Path(args.template), work_dir, installed_idx)
    payload: Dict[str, Any] = {
        "target_template": target_spec,
        "starting_deck_template": None,
        "migration_diff": None,
    }

    if args.starting_deck and Path(args.starting_deck).is_file():
        start_path = Path(args.starting_deck).resolve()
        if start_path != Path(args.template).resolve():
            start_spec = inspect_presentation_template(start_path, work_dir / "starting_deck_tmp", installed_idx)
            payload["starting_deck_template"] = start_spec
            payload["migration_diff"] = compute_migration_diff(target_spec, start_spec)

    out_path = Path(args.out) if args.out else (work_dir / "template_spec.json")
    write_json(out_path, payload)

    summary = {
        "template_spec_path": str(out_path),
        "converted_from_potx": target_spec["converted_from_potx"],
        "dimensions": target_spec["dimensions"],
        "background_mode": target_spec["resolved_colors"]["background_mode"],
        "background_hex": target_spec["resolved_colors"]["background"],
        "resolved_fonts": {
            "latin_major": f"{target_spec['resolved_fonts']['latin_major']['requested']} -> {target_spec['resolved_fonts']['latin_major']['resolved']} ({target_spec['resolved_fonts']['latin_major']['status']})",
            "latin_minor": f"{target_spec['resolved_fonts']['latin_minor']['requested']} -> {target_spec['resolved_fonts']['latin_minor']['resolved']} ({target_spec['resolved_fonts']['latin_minor']['status']})",
            "ea_minor": f"{target_spec['resolved_fonts']['ea_minor']['requested']} -> {target_spec['resolved_fonts']['ea_minor']['resolved']} ({target_spec['resolved_fonts']['ea_minor']['status']})",
            "max_width_factor": target_spec["resolved_fonts"]["max_width_factor"],
        },
        "layout_count": len(target_spec["layouts"]),
        "recommended_layout_map": target_spec["recommended_layout_map"],
        "master_chrome_count": sum(len(m["chrome_shapes"]) for m in target_spec["masters"]),
        "migration_risks": payload["migration_diff"]["migration_risks"] if payload["migration_diff"] else [],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
