"""Academic PPT Template & Layout Adaptation Skill (`academic-ppt-template-adapter` v2.0).

100% Python Standard Library shared utilities:
- EMU / inch / pt geometry conversions & rectangle intersection checks
- WCAG 2.1 relative luminance, contrast ratio, dark/light detection, theme-safe color solver
- Pure-stdlib image header parser (PNG / JPEG / GIF / BMP / WebP) requiring ZERO Pillow
- Safe XML 1.0 text sanitization & inline academic markup parser (**bold**, *italic*, _{sub}, ^{sup})
- Calibrated CJK + Latin text-wrapping & height estimator (optionally enhanced by Pillow TTF if present)
- JSON / SHA-256 safe I/O
"""

from __future__ import annotations

import hashlib
import json
import math
import re
import struct
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.sax.saxutils import escape as _xml_escape

SKILL_NAME = "academic-ppt-template-adapter"
SKILL_VERSION = "2.0.0"

SKILL_ROOT = Path(__file__).resolve().parent.parent
TEMPLATES_DIR = SKILL_ROOT / "templates"
REFERENCES_DIR = SKILL_ROOT / "references"

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u3000-\u303f\uff00-\uffef]")
ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f\ud800-\udfff\ufffe\uffff]")

# Inline academic markup tokenizer: **bold**, *italic*, ^{sup}, _{sub}
INLINE_MARKUP_RE = re.compile(
    r"(\*\*[^*]+?\*\*|\*[^*\s][^*]*?\*|\^\{[^}]+?\}|_\{[^}]+?\})"
)


def sanitize_xml_text(text: Any) -> str:
    """Remove illegal XML 1.0 control chars while preserving unicode & line breaks."""
    if text is None:
        return ""
    s = str(text).replace("\r\n", "\n").replace("\r", "\n")
    return ILLEGAL_XML_RE.sub("", s)


def xml_escape(text: Any) -> str:
    return _xml_escape(sanitize_xml_text(text), {'"': "&quot;", "'": "&apos;"})


def parse_inline_markup(text: str) -> List[Dict[str, Any]]:
    """Parse lightweight scientific inline markup into styled run segments.

    Supports: **bold**, *italic*, ^{superscript}, _{subscript}.
    Plain text without valid balanced markers passes through verbatim.
    """
    cleaned = sanitize_xml_text(text)
    if not cleaned:
        return []
    segments: List[Dict[str, Any]] = []
    pos = 0
    for m in INLINE_MARKUP_RE.finditer(cleaned):
        if m.start() > pos:
            segments.append({"text": cleaned[pos:m.start()], "bold": False, "italic": False, "baseline": 0})
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            segments.append({"text": tok[2:-2], "bold": True, "italic": False, "baseline": 0})
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            segments.append({"text": tok[1:-1], "bold": False, "italic": True, "baseline": 0})
        elif tok.startswith("^{") and tok.endswith("}") and len(tok) > 3:
            segments.append({"text": tok[2:-1], "bold": False, "italic": False, "baseline": 30000})
        elif tok.startswith("_{") and tok.endswith("}") and len(tok) > 3:
            segments.append({"text": tok[2:-1], "bold": False, "italic": False, "baseline": -25000})
        else:
            segments.append({"text": tok, "bold": False, "italic": False, "baseline": 0})
        pos = m.end()
    if pos < len(cleaned):
        segments.append({"text": cleaned[pos:], "bold": False, "italic": False, "baseline": 0})
    return segments


def strip_inline_markup(text: str) -> str:
    return "".join(seg["text"] for seg in parse_inline_markup(text))


def emu_to_in(emu: Optional[int | float]) -> float:
    if emu is None:
        return 0.0
    return round(float(emu) / EMU_PER_INCH, 4)


def in_to_emu(inches: float) -> int:
    return int(round(float(inches) * EMU_PER_INCH))


def emu_to_pt(emu: Optional[int | float]) -> float:
    if emu is None:
        return 0.0
    return round(float(emu) / EMU_PER_PT, 2)


def pt_to_emu(pt: float) -> int:
    return int(round(float(pt) * EMU_PER_PT))


def contains_cjk(text: str) -> bool:
    return bool(CJK_RE.search(text or ""))


def read_json(path: Path | str) -> Any:
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path: Path | str, data: Any) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return target


def sha256_file(path: Path | str) -> Optional[str]:
    p = Path(path)
    if not p.is_file():
        return None
    h = hashlib.sha256()
    with open(p, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def normalize_hex(color: Optional[str], default: str = "1F2937") -> str:
    if not color:
        return default
    cleaned = str(color).strip().lstrip("#").upper()
    if len(cleaned) == 3 and all(c in "0123456789ABCDEF" for c in cleaned):
        cleaned = "".join(c * 2 for c in cleaned)
    if len(cleaned) == 6 and all(c in "0123456789ABCDEF" for c in cleaned):
        return cleaned
    return default


def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    h = normalize_hex(hex_color)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb_to_hex(rgb: Tuple[int | float, int | float, int | float]) -> str:
    r, g, b = (max(0, min(255, int(round(v)))) for v in rgb)
    return f"{r:02X}{g:02X}{b:02X}"


def relative_luminance(hex_color: str) -> float:
    r, g, b = hex_to_rgb(hex_color)

    def _lin(channel: int) -> float:
        s = channel / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(hex1: str, hex2: str) -> float:
    l1 = relative_luminance(hex1)
    l2 = relative_luminance(hex2)
    lighter = max(l1, l2)
    darker = min(l1, l2)
    return round((lighter + 0.05) / (darker + 0.05), 2)


def is_dark_color(hex_color: str, threshold: float = 0.25) -> bool:
    return relative_luminance(hex_color) < threshold


def blend_hex(fg_hex: str, bg_hex: str, alpha: float) -> str:
    fr, fg, fb = hex_to_rgb(fg_hex)
    br, bg, bb = hex_to_rgb(bg_hex)
    a = max(0.0, min(1.0, float(alpha)))
    return rgb_to_hex((fr * a + br * (1 - a), fg * a + bg * (1 - a), fb * a + bb * (1 - a)))


def pick_best_contrast_color(
    bg_hex: str,
    candidates: Iterable[str],
    min_ratio: float = 4.5,
) -> Tuple[str, float]:
    bg = normalize_hex(bg_hex, "FFFFFF")
    best_hex = "FFFFFF" if is_dark_color(bg) else "111827"
    best_ratio = contrast_ratio(best_hex, bg)
    for cand in candidates:
        if not cand:
            continue
        c = normalize_hex(cand)
        ratio = contrast_ratio(c, bg)
        if ratio >= min_ratio:
            return c, ratio
        if ratio > best_ratio:
            best_hex, best_ratio = c, ratio
    for fallback in ("FFFFFF", "F8FAFC", "111827", "000000"):
        ratio = contrast_ratio(fallback, bg)
        if ratio > best_ratio:
            best_hex, best_ratio = fallback, ratio
    return best_hex, best_ratio


def classify_aspect_ratio(width_in: float, height_in: float) -> str:
    if height_in <= 0:
        return "16:9"
    ratio = width_in / height_in
    if abs(ratio - 16.0 / 9.0) <= 0.06:
        return "16:9"
    if abs(ratio - 4.0 / 3.0) <= 0.06:
        return "4:3"
    if abs(ratio - 16.0 / 10.0) <= 0.06:
        return "16:10"
    return f"custom({ratio:.2f}:1)"


def load_font_registry() -> Dict[str, Any]:
    return read_json(TEMPLATES_DIR / "font_fallback_registry.json")


def load_typography_presets() -> Dict[str, Any]:
    return read_json(TEMPLATES_DIR / "typography_ladder_presets.json")


def get_preset_for_aspect(aspect_label: str) -> Dict[str, Any]:
    presets = load_typography_presets()["presets"]
    if aspect_label in presets:
        return presets[aspect_label]
    if aspect_label.startswith("custom("):
        m = re.search(r"([\d.]+):1", aspect_label)
        if m:
            r = float(m.group(1))
            if r < 1.47:
                return presets["4:3"]
            if r < 1.68:
                return presets["16:10"]
    return presets["16:9"]


def rect_intersection_area(a: Dict[str, float], b: Dict[str, float]) -> float:
    x1 = max(a["left"], b["left"])
    y1 = max(a["top"], b["top"])
    x2 = min(a["left"] + a["width"], b["left"] + b["width"])
    y2 = min(a["top"] + a["height"], b["top"] + b["height"])
    if x2 <= x1 or y2 <= y1:
        return 0.0
    return (x2 - x1) * (y2 - y1)


def rect_area(r: Dict[str, float]) -> float:
    return max(0.0, r["width"]) * max(0.0, r["height"])


def probe_image_bytes(data: bytes) -> Tuple[Optional[int], Optional[int], str]:
    """Pure-stdlib image dimension & format detector (PNG, JPEG, GIF, BMP, WebP).

    Returns (width, height, ext). Falls back to Pillow if installed for exotic formats (TIFF, etc.).
    """
    n = len(data)
    if n >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return int(w), int(h), "png"
    if n >= 10 and data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        return int(w), int(h), "gif"
    if n >= 26 and data[:2] == b"BM":
        w, h = struct.unpack("<ii", data[18:26])
        return abs(int(w)), abs(int(h)), "bmp"
    if n >= 30 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        chunk = data[12:16]
        if chunk == b"VP8X" and n >= 30:
            w = 1 + int.from_bytes(data[24:27], "little")
            h = 1 + int.from_bytes(data[27:30], "little")
            return w, h, "webp"
        if chunk == b"VP8 " and n >= 30:
            w, h = struct.unpack("<HH", data[26:30])
            return w & 0x3FFF, h & 0x3FFF, "webp"
        if chunk == b"VP8L" and n >= 25:
            bits = struct.unpack("<I", data[21:25])[0]
            w = (bits & 0x3FFF) + 1
            h = ((bits >> 14) & 0x3FFF) + 1
            return w, h, "webp"
    if n >= 4 and data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            while i < n and data[i] == 0xFF:
                i += 1
            if i >= n:
                break
            marker = data[i]
            i += 1
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", data[i:i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 7 <= n:
                    h, w = struct.unpack(">HH", data[i + 3:i + 7])
                    return int(w), int(h), "jpg"
                break
            if seg_len < 2:
                break
            i += seg_len
    # Optional Pillow fallback for TIFF/ICO/exotic encodings
    try:
        import io
        from PIL import Image  # type: ignore

        with Image.open(io.BytesIO(data)) as im:
            fmt = (im.format or "png").lower()
            if fmt == "jpeg":
                fmt = "jpg"
            return int(im.size[0]), int(im.size[1]), fmt
    except Exception:
        return None, None, "bin"


def probe_image_file(path: Path | str) -> Tuple[Optional[int], Optional[int], str]:
    p = Path(path)
    if not p.is_file():
        return None, None, ""
    try:
        # Read first 256 KB (enough for virtually all JPEG/PNG/WebP/GIF headers)
        with open(p, "rb") as fh:
            head = fh.read(262144)
        w, h, ext = probe_image_bytes(head)
        if w and h:
            return w, h, ext
        # Retry full file if JPEG SOF appeared after large EXIF/ICC chunk
        data = p.read_bytes()
        return probe_image_bytes(data)
    except Exception:
        return None, None, p.suffix.lstrip(".").lower()


def estimate_text_height_in(
    paragraphs: List[Dict[str, Any]],
    box_width_in: float,
    default_font_pt: float,
    line_spacing: float = 1.15,
    space_after_pt: float = 6.0,
    width_factor: float = 1.0,
    margin_lr_in: float = 0.16,
    margin_tb_in: float = 0.10,
    font_file_path: Optional[str] = None,
) -> Dict[str, Any]:
    """Estimate wrapped line count and required vertical height in inches.

    Uses Pillow TrueType glyph metrics when Pillow + TTF are available,
    otherwise uses calibrated CJK/Latin character-width physics scaled by width_factor.
    """
    usable_w_in = max(0.3, float(box_width_in) - margin_lr_in)
    usable_w_pt = usable_w_in * 72.0

    pil_font_cache: Dict[int, Any] = {}
    pil_available = False
    _ImageFont = None
    if font_file_path and Path(font_file_path).is_file():
        try:
            from PIL import ImageFont  # type: ignore

            pil_available = True
            _ImageFont = ImageFont
        except Exception:
            pil_available = False

    def _measure_str_pt(s: str, pt: float, is_bold: bool = False) -> float:
        if not s:
            return 0.0
        bold_boost = 1.06 if is_bold else 1.0
        if pil_available and _ImageFont is not None and not contains_cjk(s):
            px_size = max(8, int(round(pt * 2)))
            if px_size not in pil_font_cache:
                try:
                    pil_font_cache[px_size] = _ImageFont.truetype(font_file_path, px_size)
                except Exception:
                    pil_font_cache[px_size] = None
            fnt = pil_font_cache.get(px_size)
            if fnt is not None:
                try:
                    bbox = fnt.getbbox(s)
                    w_px = max(0.0, float(bbox[2] - bbox[0]))
                    return (w_px / 2.0) * bold_boost * width_factor
                except Exception:
                    pass
        total = 0.0
        for ch in s:
            if CJK_RE.match(ch):
                total += pt * 1.04
            elif ch.isupper():
                total += pt * 0.64
            elif ch.isdigit():
                total += pt * 0.56
            elif ch in " ilI.,;:'|!()[]":
                total += pt * 0.30
            elif ch in "mwMW@%":
                total += pt * 0.80
            else:
                total += pt * 0.52
        return total * bold_boost * width_factor

    total_lines = 0
    total_height_pt = margin_tb_in * 72.0

    for idx, para in enumerate(paragraphs):
        raw_text = strip_inline_markup(str(para.get("text", "") or ""))
        prefix = strip_inline_markup(str(para.get("bold_prefix", "") or ""))
        level = int(para.get("level", 0) or 0)
        pt = float(para.get("font_pt") or default_font_pt)
        if level > 0 and not para.get("font_pt"):
            pt = max(10.0, pt - min(2.0, level * 1.5))
        indent_pt = 14.0 + level * 16.0 if para.get("is_bullet", True) else 0.0
        avail_pt = max(36.0, usable_w_pt - indent_pt)

        full_text = f"{prefix} {raw_text}".strip() if prefix else raw_text.strip()
        if not full_text:
            total_lines += 1
            total_height_pt += pt * line_spacing
            continue

        sublines = full_text.splitlines() or [full_text]
        para_lines = 0
        for raw_line in sublines:
            tokens = re.findall(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]|\S+\s*", raw_line)
            if not tokens:
                para_lines += 1
                continue
            cur_w = 0.0
            lines_this = 1
            for tok in tokens:
                tw = _measure_str_pt(tok, pt, is_bold=bool(para.get("bold")))
                if cur_w > 0.0 and cur_w + tw > avail_pt:
                    lines_this += 1
                    cur_w = tw
                else:
                    cur_w += tw
                while cur_w > avail_pt * 1.02:
                    lines_this += 1
                    cur_w -= avail_pt
            para_lines += lines_this

        total_lines += para_lines
        total_height_pt += para_lines * pt * line_spacing
        if idx < len(paragraphs) - 1:
            total_height_pt += space_after_pt

    return {
        "estimated_lines": total_lines,
        "required_height_in": round(total_height_pt / 72.0, 3),
        "usable_width_in": round(usable_w_in, 3),
        "measurement_backend": "pillow_truetype" if pil_available else "calibrated_unicode_metrics",
    }
