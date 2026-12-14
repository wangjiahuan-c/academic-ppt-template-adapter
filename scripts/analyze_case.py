#!/usr/bin/env python3
"""Step 1 (Unified): Inspect Harbor runtime, case contract, template OOXML, starting deck, and source PDFs/materials.

100% pure Python stdlib core (NO python-pptx, NO lxml, NO Pillow, NO PyMuPDF required).
Leverages Harbor CLI tools (`pdftotext`, `pdfimages`, `pdftoppm`, `pdfinfo`, `tesseract`,
`fc-list`, `fc-match`, `soffice`) and optional Python libraries automatically when available.

Commands:
  python3 scripts/analyze_case.py --input-dir /input --work-dir /app/work --output-dir /app/output
  python3 scripts/analyze_case.py crop-pdf --pdf /input/paper.pdf --page 4 --bbox 0.08,0.12,0.92,0.52 --dpi 240 --out /app/work/fig2.png
"""

from __future__ import annotations

import argparse
import csv
import importlib
import io
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR.parent) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR.parent))

from scripts import (
    SKILL_NAME,
    SKILL_VERSION,
    probe_image_file,
    read_json,
    write_json,
)
from scripts.ooxml_engine import (
    CT_TMPL,
    create_clean_academic_template,
    extract_refs_and_metrics,
    extract_starting_deck_ooxml,
    inspect_template_ooxml,
    normalize_ref_id,
)

TEMPLATE_HINTS = ("template", "master", "theme", "target", "brand", "style", "模板", "母版", "目标")
STARTING_DECK_HINTS = ("start", "source", "draft", "original", "input", "old", "legacy", "raw", "deck", "slides", "原始", "初稿", "旧版")

CAPTION_LINE_RE = re.compile(
    r"^\s*((?:Fig(?:ure)?\.?|Table|Tab\.?|Extended\s+Data\s+Fig\.?|图|表)\s*\d+[A-Za-z]?)\s*[:.：\-–—]?\s*(.+)$",
    re.IGNORECASE,
)
SCHEMATIC_CUE_RE = re.compile(
    r"\b(schematic|overview|architecture|workflow|pipeline|framework|diagram|illustration|mechanism|concept)\b|示意|架构|流程|框架|原理图",
    re.IGNORECASE,
)


def _run_cmd(cmd: List[str], timeout: int = 25) -> Tuple[int, str, str]:
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
        return proc.returncode, proc.stdout.strip(), proc.stderr.strip()
    except FileNotFoundError:
        return 127, "", "not found"
    except subprocess.TimeoutExpired:
        return 124, "", "timeout"
    except Exception as exc:
        return 1, "", str(exc)


def probe_python_packages() -> Dict[str, Dict[str, Any]]:
    pkgs = {
        "python-pptx": "pptx",
        "Pillow": "PIL",
        "PyMuPDF": "pymupdf",
        "lxml": "lxml",
        "matplotlib": "matplotlib",
        "numpy": "numpy",
        "pdfplumber": "pdfplumber",
    }
    out: Dict[str, Dict[str, Any]] = {}
    for label, mod_name in pkgs.items():
        try:
            mod = importlib.import_module(mod_name)
            ver = getattr(mod, "__version__", None) or getattr(mod, "version", None) or "installed"
            out[label] = {"available": True, "version": str(ver)}
        except Exception:
            out[label] = {"available": False, "version": None}
    if not out["PyMuPDF"]["available"]:
        try:
            mod = importlib.import_module("fitz")
            out["PyMuPDF"] = {"available": True, "version": str(getattr(mod, "__version__", "installed"))}
        except Exception:
            pass
    return out


def probe_cli_tools() -> Dict[str, Dict[str, Any]]:
    candidates = {
        "soffice": ["soffice", "libreoffice"],
        "pdftoppm": ["pdftoppm"],
        "pdftotext": ["pdftotext"],
        "pdfimages": ["pdfimages"],
        "pdffonts": ["pdffonts"],
        "pdfinfo": ["pdfinfo"],
        "fc-list": ["fc-list"],
        "fc-match": ["fc-match"],
        "rsvg-convert": ["rsvg-convert"],
        "tesseract": ["tesseract"],
        "xelatex": ["xelatex"],
        "pdflatex": ["pdflatex"],
    }
    tools: Dict[str, Dict[str, Any]] = {}
    for name, bins in candidates.items():
        found = next((shutil.which(b) for b in bins if shutil.which(b)), None)
        ver = None
        if found:
            flag = "-v" if name in ("pdftoppm", "pdftotext", "pdfimages", "pdffonts", "pdfinfo") else "--version"
            rc, so, se = _run_cmd([found, flag], timeout=8)
            line = (so or se).splitlines()[0] if (so or se) else ""
            ver = line[:120] if line else f"rc={rc}"
        tools[name] = {"available": bool(found), "path": found, "version": ver}
    return tools


def discover_installed_fonts(cli_tools: Dict[str, Dict[str, Any]]) -> Tuple[Dict[str, Any], Dict[str, str]]:
    families: Dict[str, List[str]] = {}
    method = "none"
    fc_list = cli_tools.get("fc-list", {}).get("path")
    if fc_list:
        rc, so, _ = _run_cmd([fc_list, ":", "family", "file"], timeout=15)
        if rc == 0 and so:
            method = "fc-list"
            for line in so.splitlines():
                if ":" not in line:
                    continue
                parts = line.split(":")
                fp = parts[0].strip()
                fams_part = parts[1].strip() if len(parts) > 1 else ""
                for fam in [f.strip() for f in fams_part.split(",") if f.strip()]:
                    families.setdefault(fam, [])
                    if fp and fp not in families[fam]:
                        families[fam].append(fp)
    if not families:
        for d in (
            Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
            Path.home() / ".fonts", Path.home() / ".local/share/fonts",
            Path("C:/Windows/Fonts"), Path("/System/Library/Fonts"), Path("/Library/Fonts"),
        ):
            if not d.exists():
                continue
            for ext in ("*.ttf", "*.otf", "*.ttc"):
                for fp in d.rglob(ext):
                    families.setdefault(fp.stem, []).append(str(fp))
        if families:
            method = "filesystem-scan"

    sorted_names = sorted(families.keys(), key=lambda s: s.lower())
    cjk = [
        n for n in sorted_names
        if any(k in n.lower() for k in ("cjk", "noto sans sc", "noto serif sc", "han", "yahei", "simhei", "simsun", "wenquanyi", "wqy", "pingfang", "ming", "hei", "song", "kai", "droid sans fallback", "msyh", "deng"))
    ]
    font_index = {k.lower(): (families[k][0] if families[k] else k) for k in sorted_names}
    return {
        "discovery_method": method,
        "total_families": len(sorted_names),
        "cjk_capable_families": cjk[:40],
        "sample_families": sorted_names[:60],
    }, font_index


def _quick_pptx_info(path: Path) -> Tuple[int, bool]:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            slides = [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)]
            is_potx = path.suffix.lower() == ".potx"
            if "[Content_Types].xml" in names:
                ct = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                if CT_TMPL in ct:
                    is_potx = True
            return len(slides), is_potx
    except Exception:
        return -1, path.suffix.lower() == ".potx"


def _extract_explicit_paths(case_data: Dict[str, Any], input_dir: Path) -> Dict[str, Optional[str]]:
    found: Dict[str, Optional[str]] = {"template": None, "starting_deck": None, "paper": None}

    def _res(val: Any) -> Optional[str]:
        if not isinstance(val, str) or not val.strip():
            return None
        s = val.strip()
        p = Path(s)
        if p.is_file():
            return str(p.resolve())
        c = input_dir / s.lstrip("/")
        if c.is_file():
            return str(c.resolve())
        return None

    def _walk(obj: Any, pk: str = "") -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                kl = k.lower()
                if isinstance(v, str):
                    rp = _res(v)
                    if rp:
                        suf = Path(rp).suffix.lower()
                        if suf in (".pptx", ".potx"):
                            if any(h in kl for h in ("template", "master", "target", "theme")) and not found["template"]:
                                found["template"] = rp
                            elif any(h in kl for h in ("start", "source", "draft", "input", "deck", "existing", "initial", "slide")) and not found["starting_deck"]:
                                found["starting_deck"] = rp
                        elif suf == ".pdf" and not found["paper"]:
                            found["paper"] = rp
                else:
                    _walk(v, kl)
        elif isinstance(obj, list):
            for it in obj:
                _walk(it, pk)

    _walk(case_data)
    return found


def classify_input_assets(input_dir: Path, case_data: Dict[str, Any]) -> Dict[str, Any]:
    pptx_files: List[Dict[str, Any]] = []
    pdf_files: List[str] = []
    image_files: List[str] = []
    text_md_files: List[str] = []
    data_files: List[str] = []

    if input_dir.exists():
        for fp in sorted(input_dir.rglob("*")):
            if not fp.is_file():
                continue
            rel = str(fp.relative_to(input_dir)).replace("\\", "/")
            suf = fp.suffix.lower()
            if suf in (".pptx", ".potx"):
                sc, is_potx = _quick_pptx_info(fp)
                pptx_files.append({"path": str(fp.resolve()), "rel_path": rel, "name": fp.name, "slide_count": sc, "is_potx": is_potx})
            elif suf == ".pdf":
                pdf_files.append(str(fp.resolve()))
            elif suf in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".svg"):
                image_files.append(str(fp.resolve()))
            elif suf in (".md", ".txt", ".tex", ".rst") and fp.name.lower() != "task.md":
                text_md_files.append(str(fp.resolve()))
            elif suf in (".csv", ".tsv", ".json", ".yaml", ".yml") and fp.name.lower() != "case.json":
                data_files.append(str(fp.resolve()))

    exp = _extract_explicit_paths(case_data, input_dir)
    target_template = exp["template"]
    starting_deck = exp["starting_deck"]

    if pptx_files:
        for it in pptx_files:
            p, nl = it["path"], it["rel_path"].lower()
            if p in (target_template, starting_deck):
                continue
            if it["is_potx"] or any(h in nl for h in TEMPLATE_HINTS):
                if not target_template:
                    target_template = p
                    continue
            if any(h in nl for h in STARTING_DECK_HINTS):
                if not starting_deck:
                    starting_deck = p
                    continue
        rem = [it for it in pptx_files if it["path"] not in (target_template, starting_deck)]
        if len(pptx_files) == 1 and not target_template and not starting_deck:
            only = pptx_files[0]
            if only["is_potx"] or only["slide_count"] <= 3:
                target_template = only["path"]
            else:
                starting_deck = only["path"]
                target_template = only["path"]
        elif rem:
            for it in sorted(rem, key=lambda x: (0 if x["is_potx"] else 1, x["slide_count"])):
                if not target_template:
                    target_template = it["path"]
                elif not starting_deck:
                    starting_deck = it["path"]

    if target_template and starting_deck and target_template != starting_deck:
        mode = "hybrid_migrate_and_enrich" if (pdf_files or text_md_files or data_files) else "migrate_deck"
    elif target_template and starting_deck and target_template == starting_deck:
        mode = "normalize_deck"
    elif target_template and not starting_deck:
        mode = "adapt_from_paper"
    elif starting_deck and not target_template:
        mode = "normalize_deck"
        target_template = starting_deck
    else:
        mode = "build_clean_template"

    return {
        "mode": mode,
        "target_template": target_template,
        "starting_deck": starting_deck if (starting_deck != target_template or mode == "normalize_deck") else None,
        "pptx_files": pptx_files,
        "pdf_files": pdf_files,
        "image_files": image_files,
        "text_md_files": text_md_files,
        "data_files": data_files,
    }


def extract_constraints_and_contract(case_data: Dict[str, Any], task_md: str) -> Dict[str, Any]:
    oc = case_data.get("output_contract") or case_data.get("expected_outputs") or {}
    req_keys: List[str] = []
    expected_pptx: Optional[str] = None
    expected_pdf: Optional[str] = None

    def _scan_filenames(val: Any) -> None:
        nonlocal expected_pptx, expected_pdf
        if isinstance(val, str):
            for tok in re.findall(r"[\w\-./]+\.(?:pptx|pdf)", val, re.IGNORECASE):
                name = Path(tok).name
                if name.lower().endswith(".pptx") and not expected_pptx:
                    expected_pptx = name
                elif name.lower().endswith(".pdf") and not expected_pdf:
                    expected_pdf = name
        elif isinstance(val, dict):
            for v in val.values():
                _scan_filenames(v)
        elif isinstance(val, list):
            for v in val:
                _scan_filenames(v)

    if isinstance(oc, dict):
        for klist in ("required_fields", "result_json_fields", "required"):
            if isinstance(oc.get(klist), list):
                req_keys.extend(str(x) for x in oc[klist])
        for kdict in ("fields", "properties"):
            if isinstance(oc.get(kdict), dict):
                req_keys.extend(str(k) for k in oc[kdict].keys())
            elif isinstance(oc.get(kdict), list):
                for it in oc[kdict]:
                    if isinstance(it, str):
                        req_keys.append(it)
                    elif isinstance(it, dict) and it.get("name"):
                        req_keys.append(str(it["name"]))
        skip = {"required_fields", "fields", "result_json_fields", "properties", "required", "type", "description", "files", "artifacts", "required_files"}
        for k in oc.keys():
            if k not in skip:
                req_keys.append(str(k))
        _scan_filenames(oc)
    elif isinstance(oc, list):
        for it in oc:
            if isinstance(it, str):
                req_keys.append(it)
            elif isinstance(it, dict) and it.get("name"):
                req_keys.append(str(it["name"]))
        _scan_filenames(oc)

    # Also scan task.md for explicit /app/output/<name>.pptx mentions
    for m in re.finditer(r"/app/output/([\w\-.]+\.(?:pptx|pdf))", task_md, re.IGNORECASE):
        fn = m.group(1)
        if fn.lower().endswith(".pptx") and not expected_pptx:
            expected_pptx = fn
        elif fn.lower().endswith(".pdf") and not expected_pdf:
            expected_pdf = fn

    dedup_keys: List[str] = []
    for k in req_keys:
        if k not in dedup_keys:
            dedup_keys.append(k)

    combined = json.dumps(case_data, ensure_ascii=False) + "\n" + task_md
    slide_target = case_data.get("slide_count") or case_data.get("target_slides") or case_data.get("max_slides")
    if slide_target is None:
        m = re.search(r"(\d{1,2})\s*(?:slides?|页|张)", combined, re.IGNORECASE)
        if m and 3 <= int(m.group(1)) <= 40:
            slide_target = int(m.group(1))
    duration_min = case_data.get("duration_minutes") or case_data.get("time_limit_minutes")
    if duration_min is None:
        m = re.search(r"(\d{1,2})\s*(?:minutes?|mins?|分钟)", combined, re.IGNORECASE)
        if m and 2 <= int(m.group(1)) <= 90:
            duration_min = int(m.group(1))

    return {
        "case_id": case_data.get("case_id") or case_data.get("id") or "unknown_case",
        "output_contract_raw": oc,
        "required_result_keys": dedup_keys,
        "expected_pptx_name": expected_pptx or "adapted_presentation.pptx",
        "expected_pdf_name": expected_pdf or (Path(expected_pptx).with_suffix(".pdf").name if expected_pptx else "adapted_presentation.pdf"),
        "slide_count_target": slide_target,
        "duration_minutes": duration_min,
        "audience": case_data.get("audience") or case_data.get("target_audience"),
        "language": case_data.get("language") or case_data.get("output_language"),
    }


def _extract_captions_from_lines(lines: List[str], page_num: int, pdf_name: str) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for ln in lines:
        m = CAPTION_LINE_RE.match(ln)
        if m:
            cid = normalize_ref_id(m.group(1))
            is_tbl = cid.lower().startswith("table") or cid.startswith("表")
            out.append({
                "id": cid,
                "kind": "table" if is_tbl else "figure",
                "visual_kind": "table" if is_tbl else ("schematic_diagram" if SCHEMATIC_CUE_RE.search(ln) else "empirical_data"),
                "page": page_num,
                "caption": ln[:360],
                "source_pdf": pdf_name,
            })
    return out


def extract_pdf_paper(pdf_path: Path, figures_dir: Path, cli_tools: Dict[str, Any], render_dpi: int = 200) -> Dict[str, Any]:
    """4-tier zero-crash PDF parser: PyMuPDF -> poppler (pdftotext + pdfimages + pdftoppm) -> tesseract OCR."""
    figures_dir.mkdir(parents=True, exist_ok=True)
    pages_out: List[Dict[str, Any]] = []
    captions: List[Dict[str, Any]] = []
    extracted_figures: List[Dict[str, Any]] = []
    all_metrics: List[str] = []
    seen_metrics: set[str] = set()
    method = "none"
    parse_status = "ok"

    fitz_mod = None
    try:
        import pymupdf as fitz_mod  # type: ignore
    except Exception:
        try:
            import fitz as fitz_mod  # type: ignore
        except Exception:
            fitz_mod = None

    if fitz_mod is not None:
        method = "pymupdf"
        try:
            doc = fitz_mod.open(str(pdf_path))
            if getattr(doc, "is_encrypted", False) and not doc.authenticate(""):
                doc.close()
                return {"source_path": str(pdf_path.resolve()), "file_name": pdf_path.name, "parse_status": "failed_encrypted_pdf", "extraction_method": method, "page_count": 0, "captions": [], "extracted_figures": [], "metrics": [], "pages": []}
            for pno in range(len(doc)):
                page = doc[pno]
                text = page.get_text("text") or ""
                lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
                pcaps = _extract_captions_from_lines(lines, pno + 1, pdf_path.name)
                captions.extend(pcaps)
                fref, tref, pm = extract_refs_and_metrics(text)
                for mt in pm:
                    if mt not in seen_metrics:
                        seen_metrics.add(mt)
                        all_metrics.append(mt)

                img_cnt = 0
                for img_info in page.get_images(full=True):
                    try:
                        base = doc.extract_image(img_info[0])
                        w, h = int(base.get("width", 0)), int(base.get("height", 0))
                        if w < 160 or h < 120:
                            continue
                        img_cnt += 1
                        ext = (base.get("ext") or "png").lower()
                        if ext == "jpeg":
                            ext = "jpg"
                        out_p = figures_dir / f"{pdf_path.stem}_p{pno + 1:02d}_img{img_cnt:02d}.{ext}"
                        out_p.write_bytes(base["image"])
                        mcap = next((c for c in pcaps if c["kind"] == "figure"), None)
                        extracted_figures.append({
                            "figure_id": mcap["id"] if mcap else f"PDF_p{pno + 1}_img{img_cnt}",
                            "source_path": str(out_p.resolve()),
                            "source_pdf": pdf_path.name,
                            "page": pno + 1,
                            "extraction_method": "embedded_raster",
                            "visual_kind": mcap["visual_kind"] if mcap else "unknown",
                            "pixel_width": w,
                            "pixel_height": h,
                            "caption": mcap["caption"] if mcap else "",
                        })
                    except Exception:
                        continue

                fig_caps = [c for c in pcaps if c["kind"] == "figure"]
                if fig_caps and img_cnt == 0:
                    try:
                        pix = page.get_pixmap(dpi=render_dpi)
                        out_p = figures_dir / f"{pdf_path.stem}_p{pno + 1:02d}_page_render.png"
                        pix.save(str(out_p))
                        extracted_figures.append({
                            "figure_id": fig_caps[0]["id"],
                            "source_path": str(out_p.resolve()),
                            "source_pdf": pdf_path.name,
                            "page": pno + 1,
                            "extraction_method": f"page_render_{render_dpi}dpi_needs_crop_pdf",
                            "visual_kind": fig_caps[0]["visual_kind"],
                            "pixel_width": pix.width,
                            "pixel_height": pix.height,
                            "caption": fig_caps[0]["caption"],
                        })
                    except Exception:
                        pass

                pages_out.append({
                    "page": pno + 1, "char_count": len(text), "preview_lines": lines[:18],
                    "full_text": text[:14000], "figure_refs": fref, "table_refs": tref, "captions": pcaps,
                })
            doc.close()
        except Exception as exc:
            parse_status = f"error:{exc}"
    else:
        pdftotext = cli_tools.get("pdftotext", {}).get("path")
        pdftoppm = cli_tools.get("pdftoppm", {}).get("path")
        pdfimages = cli_tools.get("pdfimages", {}).get("path")
        tesseract = cli_tools.get("tesseract", {}).get("path")

        if pdftotext:
            method = "poppler_pdftotext"
            rc, so, se = _run_cmd([pdftotext, str(pdf_path), "-"], timeout=30)
            if rc != 0 and ("encrypt" in se.lower() or "password" in se.lower()):
                return {"source_path": str(pdf_path.resolve()), "file_name": pdf_path.name, "parse_status": "failed_encrypted_pdf", "extraction_method": method, "page_count": 0, "captions": [], "extracted_figures": [], "metrics": [], "pages": []}
            if rc == 0:
                raw_pages = so.split("\x0c")
                # Drop trailing empty formfeed split
                if raw_pages and not raw_pages[-1].strip():
                    raw_pages = raw_pages[:-1]
                for pno, ptxt in enumerate(raw_pages, start=1):
                    # OCR fallback if scanned page has almost no text
                    if len(ptxt.strip()) < 40 and pdftoppm and tesseract:
                        ocr_prefix = figures_dir / f"{pdf_path.stem}_ocr_p{pno:02d}"
                        rc_r, _, _ = _run_cmd([pdftoppm, "-png", "-r", "200", "-f", str(pno), "-l", str(pno), "-singlefile", str(pdf_path), str(ocr_prefix)], timeout=30)
                        ocr_png = Path(str(ocr_prefix) + ".png")
                        if rc_r == 0 and ocr_png.is_file():
                            rc_o, ocr_txt, _ = _run_cmd([tesseract, str(ocr_png), "stdout"], timeout=30)
                            if rc_o == 0 and len(ocr_txt.strip()) > len(ptxt.strip()):
                                ptxt = ocr_txt
                                method = "poppler+tesseract_ocr"

                    lines = [ln.strip() for ln in ptxt.splitlines() if ln.strip()]
                    pcaps = _extract_captions_from_lines(lines, pno, pdf_path.name)
                    captions.extend(pcaps)
                    fref, tref, pm = extract_refs_and_metrics(ptxt)
                    for mt in pm:
                        if mt not in seen_metrics:
                            seen_metrics.add(mt)
                            all_metrics.append(mt)
                    pages_out.append({
                        "page": pno, "char_count": len(ptxt), "preview_lines": lines[:18],
                        "full_text": ptxt[:14000], "figure_refs": fref, "table_refs": tref, "captions": pcaps,
                    })

        # Extract embedded raster images via pdfimages -png -p (poppler)
        pages_with_rasters: set[int] = set()
        if pdfimages:
            prefix = figures_dir / f"{pdf_path.stem}_pimg"
            rc_i, _, _ = _run_cmd([pdfimages, "-png", "-p", str(pdf_path), str(prefix)], timeout=45)
            if rc_i == 0:
                for fp in sorted(figures_dir.glob(f"{pdf_path.stem}_pimg-*.png")):
                    pw, ph, _ = probe_image_file(fp)
                    if not pw or not ph or pw < 160 or ph < 120:
                        try:
                            fp.unlink()
                        except Exception:
                            pass
                        continue
                    pmatch = re.search(r"_pimg-(\d+)-", fp.name)
                    pno = int(pmatch.group(1)) if pmatch else 1
                    pages_with_rasters.add(pno)
                    mcap = next((c for c in captions if c["kind"] == "figure" and c["page"] == pno), None)
                    extracted_figures.append({
                        "figure_id": mcap["id"] if mcap else f"PDF_p{pno}_{fp.stem[-4:]}",
                        "source_path": str(fp.resolve()),
                        "source_pdf": pdf_path.name,
                        "page": pno,
                        "extraction_method": "poppler_pdfimages",
                        "visual_kind": mcap["visual_kind"] if mcap else "unknown",
                        "pixel_width": pw,
                        "pixel_height": ph,
                        "caption": mcap["caption"] if mcap else "",
                    })

        # Render vector figure pages via pdftoppm when a page has figure captions but no extracted raster
        if pdftoppm:
            fig_pages = sorted({c["page"] for c in captions if c["kind"] == "figure" and c["page"] not in pages_with_rasters})
            for pno in fig_pages[:12]:
                prefix = figures_dir / f"{pdf_path.stem}_p{pno:02d}_page_render"
                rc_r, _, _ = _run_cmd([pdftoppm, "-png", "-r", str(render_dpi), "-f", str(pno), "-l", str(pno), "-singlefile", str(pdf_path), str(prefix)], timeout=30)
                out_p = Path(str(prefix) + ".png")
                if rc_r == 0 and out_p.is_file():
                    pw, ph, _ = probe_image_file(out_p)
                    mcap = next((c for c in captions if c["kind"] == "figure" and c["page"] == pno), None)
                    extracted_figures.append({
                        "figure_id": mcap["id"] if mcap else f"PDF_p{pno}_vector",
                        "source_path": str(out_p.resolve()),
                        "source_pdf": pdf_path.name,
                        "page": pno,
                        "extraction_method": f"pdftoppm_{render_dpi}dpi_needs_crop_pdf",
                        "visual_kind": mcap["visual_kind"] if mcap else "unknown",
                        "pixel_width": pw,
                        "pixel_height": ph,
                        "caption": mcap["caption"] if mcap else "",
                    })

    return {
        "source_path": str(pdf_path.resolve()),
        "file_name": pdf_path.name,
        "parse_status": parse_status,
        "extraction_method": method,
        "page_count": len(pages_out),
        "captions": captions,
        "extracted_figures": extracted_figures,
        "metrics": all_metrics[:140],
        "pages": pages_out,
    }


def crop_pdf_region(pdf_path: Path, page_num: int, bbox_norm: List[float], dpi: int, out_path: Path) -> Dict[str, Any]:
    """Crop a normalized [x0, y0, x1, y1] region from a PDF page at high DPI (works with pure pdftoppm OR PyMuPDF!)."""
    x0, y0, x1, y1 = [max(0.0, min(1.0, float(v))) for v in bbox_norm]
    out_path.parent.mkdir(parents=True, exist_ok=True)

    # Tier 1: PyMuPDF
    try:
        try:
            import pymupdf as fitz_mod  # type: ignore
        except Exception:
            import fitz as fitz_mod  # type: ignore
        doc = fitz_mod.open(str(pdf_path))
        page = doc[page_num - 1]
        r = page.rect
        clip = fitz_mod.Rect(r.width * x0, r.height * y0, r.width * x1, r.height * y1)
        pix = page.get_pixmap(dpi=dpi, clip=clip)
        pix.save(str(out_path))
        w, h = pix.width, pix.height
        doc.close()
        return {"cropped": True, "backend": "pymupdf", "out_path": str(out_path.resolve()), "pixel_size": [w, h]}
    except Exception:
        pass

    # Tier 2: Pure poppler pdftoppm -x -y -W -H (ZERO Pillow/PyMuPDF needed!)
    pdftoppm = shutil.which("pdftoppm")
    pdfinfo = shutil.which("pdfinfo")
    if pdftoppm and pdfinfo:
        rc, so, _ = _run_cmd([pdfinfo, "-f", str(page_num), "-l", str(page_num), str(pdf_path)], timeout=15)
        m = re.search(r"Page\s+\d+\s+size:\s*([\d.]+)\s*x\s*([\d.]+)\s*pts", so) or re.search(r"Page\s+size:\s*([\d.]+)\s*x\s*([\d.]+)\s*pts", so)
        if rc == 0 and m:
            pw_pt, ph_pt = float(m.group(1)), float(m.group(2))
            full_w = int(round(pw_pt / 72.0 * dpi))
            full_h = int(round(ph_pt / 72.0 * dpi))
            cx = int(round(x0 * full_w))
            cy = int(round(y0 * full_h))
            cw = max(16, int(round((x1 - x0) * full_w)))
            ch = max(16, int(round((y1 - y0) * full_h)))
            prefix = out_path.with_suffix("")
            rc2, _, se2 = _run_cmd([
                pdftoppm, "-png", "-r", str(dpi), "-f", str(page_num), "-l", str(page_num),
                "-x", str(cx), "-y", str(cy), "-W", str(cw), "-H", str(ch),
                "-singlefile", str(pdf_path), str(prefix),
            ], timeout=45)
            cand = Path(str(prefix) + ".png")
            if rc2 == 0 and cand.is_file():
                if cand.resolve() != out_path.resolve():
                    shutil.move(str(cand), str(out_path))
                w, h, _ = probe_image_file(out_path)
                return {"cropped": True, "backend": "poppler_pdftoppm_crop", "out_path": str(out_path.resolve()), "pixel_size": [w, h]}
            return {"cropped": False, "error": f"pdftoppm crop failed: {se2}"}

    return {"cropped": False, "error": "Neither PyMuPDF nor poppler (pdftoppm + pdfinfo) available for PDF cropping."}


def compute_migration_diff(target_spec: Dict[str, Any], starting_deck: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    if not starting_deck:
        return None
    risks: List[str] = []
    t_ar = target_spec["dimensions"]["aspect_ratio_label"]
    s_ar = starting_deck["dimensions"]["aspect_ratio_label"]
    if t_ar != s_ar:
        risks.append(f"aspect_ratio_shift:{s_ar}->{t_ar} (recompute safe_box & lock image ratios)")
    if target_spec["resolved_colors"]["background_mode"] == "dark":
        risks.append("dark_target_template:invert_text_table_chart_colors_and_apply_figure_backing_cards")
    defs = starting_deck.get("pre_adaptation_defects") or {}
    if defs.get("stretched_images", 0) > 0:
        risks.append(f"source_stretched_images:{defs['stretched_images']}")
    if defs.get("tiny_font_runs_lt_12pt", 0) > 0:
        risks.append(f"source_tiny_fonts:{defs['tiny_font_runs_lt_12pt']}")
    if defs.get("missing_speaker_notes", 0) > 0:
        risks.append(f"source_missing_notes:{defs['missing_speaker_notes']}/{starting_deck['slide_count']}")
    if defs.get("distinct_masters", 0) > 1:
        risks.append(f"source_inconsistent_masters:{defs['distinct_masters']}_masters")
    for slot in ("latin_major", "latin_minor", "ea_major", "ea_minor"):
        fi = target_spec["resolved_fonts"][slot]
        if fi["status"] != "exact_installed":
            risks.append(f"font_substitution:{slot}:{fi['requested']}->{fi['resolved']}(wf={fi['width_factor']})")
    return {
        "starting_aspect": s_ar,
        "target_aspect": t_ar,
        "target_background_mode": target_spec["resolved_colors"]["background_mode"],
        "starting_slide_count": starting_deck["slide_count"],
        "risks": risks,
    }


def run_full_analysis(input_dir: Path, work_dir: Path, output_dir: Path, pdf_dpi: int = 200) -> Dict[str, Any]:
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    case_data: Dict[str, Any] = {}
    warnings: List[str] = []
    cj = input_dir / "case.json"
    if cj.is_file():
        try:
            case_data = read_json(cj)
        except Exception as exc:
            warnings.append(f"Failed to parse case.json: {exc}")
    else:
        warnings.append(f"case.json not found under {input_dir}")

    task_md = ""
    tm = input_dir / "task.md"
    if tm.is_file():
        task_md = tm.read_text(encoding="utf-8", errors="replace")

    py_pkgs = probe_python_packages()
    cli_tools = probe_cli_tools()
    fonts_info, font_index = discover_installed_fonts(cli_tools)
    assets = classify_input_assets(input_dir, case_data)
    contract = extract_constraints_and_contract(case_data, task_md)

    # Case E: generate clean academic master template if no template was supplied
    target_template_path = assets["target_template"]
    generated_template = False
    if not target_template_path:
        dark_cue = bool(re.search(r"\bdark\s*(?:theme|mode|template|background)\b|深色", task_md, re.IGNORECASE))
        aspect_cue = "4:3" if "4:3" in task_md else ("16:10" if "16:10" in task_md else "16:9")
        gen_path = work_dir / "generated_clean_template.pptx"
        create_clean_academic_template(gen_path, aspect=aspect_cue, dark=dark_cue)
        target_template_path = str(gen_path.resolve())
        assets["target_template"] = target_template_path
        generated_template = True
        warnings.append(f"No .pptx/.potx template provided in /input; generated clean pure-stdlib {aspect_cue} {'dark' if dark_cue else 'light'} master template at {target_template_path}.")

    template_spec = inspect_template_ooxml(Path(target_template_path), font_index, work_dir)

    starting_deck_data = None
    if assets["starting_deck"] and Path(assets["starting_deck"]).is_file():
        starting_deck_data = extract_starting_deck_ooxml(Path(assets["starting_deck"]), work_dir / "extracted_deck_media")

    migration_diff = compute_migration_diff(template_spec, starting_deck_data)

    pdfs_data = [
        extract_pdf_paper(Path(p), work_dir / "extracted_pdf_figures", cli_tools, render_dpi=pdf_dpi)
        for p in assets["pdf_files"]
    ]

    text_docs: List[Dict[str, Any]] = []
    for tp in assets["text_md_files"]:
        fp = Path(tp)
        txt = fp.read_text(encoding="utf-8", errors="replace")
        fr, tr, mt = extract_refs_and_metrics(txt)
        text_docs.append({
            "source_path": str(fp.resolve()), "file_name": fp.name,
            "char_count": len(txt), "preview": txt[:6000],
            "figure_refs": fr, "table_refs": tr, "metrics": mt,
        })

    data_tables: List[Dict[str, Any]] = []
    for dp in assets["data_files"]:
        fp = Path(dp)
        if fp.suffix.lower() in (".csv", ".tsv"):
            try:
                delim = "\t" if fp.suffix.lower() == ".tsv" else ","
                with open(fp, "r", encoding="utf-8", errors="replace") as fh:
                    rows = list(csv.reader(fh, delimiter=delim))[:30]
                if rows:
                    data_tables.append({"file_name": fp.name, "source_path": str(fp.resolve()), "headers": rows[0], "preview_rows": rows[1:12], "row_count": len(rows) - 1})
            except Exception:
                pass

    standalone_images: List[Dict[str, Any]] = []
    for ip in assets["image_files"]:
        fp = Path(ip)
        pw, ph, _ = probe_image_file(fp) if fp.suffix.lower() != ".svg" else (None, None, "svg")
        standalone_images.append({"figure_id": fp.stem, "source_path": str(fp.resolve()), "file_name": fp.name, "ext": fp.suffix.lower(), "pixel_width": pw, "pixel_height": ph})

    # Build unified evidence catalog
    known_figs: set[str] = set()
    known_tbls: set[str] = set()
    known_metrics: set[str] = set()
    if starting_deck_data:
        for sl in starting_deck_data["slides"]:
            known_figs.update(sl["figure_refs"])
            known_tbls.update(sl["table_refs"])
            known_metrics.update(sl["metrics"])
            for im in sl["images"]:
                known_figs.add(im["figure_id"])
            for tb in sl["tables"]:
                known_tbls.add(tb["table_id"])
    for pdf in pdfs_data:
        for c in pdf["captions"]:
            (known_tbls if c["kind"] == "table" else known_figs).add(c["id"])
        for ef in pdf["extracted_figures"]:
            known_figs.add(ef["figure_id"])
        known_metrics.update(pdf["metrics"])
    for td in text_docs:
        known_figs.update(td["figure_refs"])
        known_tbls.update(td["table_refs"])
        known_metrics.update(td["metrics"])
    for si in standalone_images:
        known_figs.add(si["figure_id"])

    return {
        "skill": {"name": SKILL_NAME, "version": SKILL_VERSION},
        "runtime": {
            "python_version": platform.python_version(),
            "platform": platform.platform(),
            "ooxml_engine": "pure_stdlib",
            "input_dir": str(input_dir.resolve()) if input_dir.exists() else str(input_dir),
            "work_dir": str(work_dir.resolve()),
            "output_dir": str(output_dir.resolve()),
        },
        "contract": contract,
        "assets": assets,
        "generated_clean_template": generated_template,
        "python_packages": py_pkgs,
        "cli_tools": cli_tools,
        "fonts": fonts_info,
        "template_spec": template_spec,
        "migration_diff": migration_diff,
        "starting_deck": starting_deck_data,
        "pdfs": pdfs_data,
        "text_docs": text_docs,
        "data_tables": data_tables,
        "standalone_images": standalone_images,
        "catalog": {
            "known_figure_ids": sorted(known_figs),
            "known_table_ids": sorted(known_tbls),
            "known_metrics": sorted(known_metrics)[:300],
        },
        "warnings": warnings,
    }


def main() -> int:
    if len(sys.argv) > 1 and sys.argv[1] == "crop-pdf":
        p = argparse.ArgumentParser(prog="analyze_case.py crop-pdf", description="Crop normalized bbox from a PDF page.")
        p.add_argument("--pdf", required=True)
        p.add_argument("--page", type=int, required=True, help="1-based page number")
        p.add_argument("--bbox", required=True, help="x0,y0,x1,y1 normalized in [0,1]")
        p.add_argument("--dpi", type=int, default=240)
        p.add_argument("--out", required=True)
        args = p.parse_args(sys.argv[2:])
        vals = [float(x.strip()) for x in args.bbox.split(",")]
        res = crop_pdf_region(Path(args.pdf), args.page, vals, args.dpi, Path(args.out))
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("cropped") else 1

    parser = argparse.ArgumentParser(description="Unified Step 1 case, template, deck, PDF, and environment analyzer (pure stdlib).")
    parser.add_argument("--input-dir", default="/input")
    parser.add_argument("--work-dir", default="/app/work")
    parser.add_argument("--output-dir", default="/app/output")
    parser.add_argument("--pdf-dpi", type=int, default=200)
    parser.add_argument("--out", default=None)
    args = parser.parse_args()

    analysis = run_full_analysis(Path(args.input_dir), Path(args.work_dir), Path(args.output_dir), pdf_dpi=args.pdf_dpi)
    out_path = Path(args.out) if args.out else (Path(args.work_dir) / "case_analysis.json")
    write_json(out_path, analysis)

    ts = analysis["template_spec"]
    digest = {
        "analysis_path": str(out_path),
        "case_id": analysis["contract"]["case_id"],
        "mode": analysis["assets"]["mode"],
        "expected_pptx_name": analysis["contract"]["expected_pptx_name"],
        "expected_pdf_name": analysis["contract"]["expected_pdf_name"],
        "required_result_keys": analysis["contract"]["required_result_keys"],
        "constraints": {
            "slide_count_target": analysis["contract"]["slide_count_target"],
            "duration_minutes": analysis["contract"]["duration_minutes"],
            "audience": analysis["contract"]["audience"],
            "language": analysis["contract"]["language"],
        },
        "template_summary": {
            "path": ts["source_path"],
            "converted_from_potx": ts["converted_from_potx"],
            "aspect": ts["dimensions"]["aspect_ratio_label"],
            "background_mode": ts["resolved_colors"]["background_mode"],
            "background_hex": ts["resolved_colors"]["background"],
            "sample_slides_to_strip": ts["sample_slides_in_template"],
            "layout_count": len(ts["layouts"]),
            "layouts": [{"idx": l["layout_index"], "name": l["name"], "safe_box": l["safe_box"], "ph_types": [p["type"] for p in l["placeholders"]]} for l in ts["layouts"]],
            "recommended_layout_map": ts["recommended_layout_map"],
            "resolved_fonts": {k: f"{v['requested']} -> {v['resolved']} ({v['status']}, wf={v['width_factor']})" for k, v in ts["resolved_fonts"].items() if isinstance(v, dict)},
        },
        "starting_deck_slides": analysis["starting_deck"]["slide_count"] if analysis["starting_deck"] else 0,
        "migration_risks": (analysis["migration_diff"] or {}).get("risks", []),
        "pdfs": [{"file": p["file_name"], "pages": p["page_count"], "status": p["parse_status"], "method": p["extraction_method"], "captions": len(p["captions"]), "figures": len(p["extracted_figures"])} for p in analysis["pdfs"]],
        "standalone_images": [i["file_name"] for i in analysis["standalone_images"]],
        "known_figure_ids": analysis["catalog"]["known_figure_ids"][:20],
        "known_table_ids": analysis["catalog"]["known_table_ids"][:20],
        "cli_ready": {k: v["available"] for k, v in analysis["cli_tools"].items() if k in ("soffice", "pdftoppm", "pdftotext", "pdfimages", "pdffonts", "fc-list", "tesseract")},
        "warnings": analysis["warnings"],
    }
    print(json.dumps(digest, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
