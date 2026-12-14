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


WORKORDER_HINTS = ("workorder", "work_order", "work-order", "brief", "spec", "order", "instruction", "requirement", "rubric", "prompt", "contract", "工单", "要求", "规范")


def _discover_and_load_workorders(input_dir: Path, case_data: Dict[str, Any], task_md: str) -> List[Dict[str, Any]]:
    """Discover and read explicitly referenced or input-directory workorder/brief files."""
    candidates: List[Tuple[int, str, Path]] = []
    seen: set[str] = set()

    def _add(priority: int, ref_source: str, p: Path) -> None:
        if not p.is_file():
            return
        rp = str(p.resolve())
        if rp in seen:
            return
        if p.name.lower() in ("case.json", "task.md"):
            return
        if p.suffix.lower() not in (".json", ".md", ".txt", ".yaml", ".yml"):
            return
        seen.add(rp)
        candidates.append((priority, ref_source, p))

    def _resolve_rel(raw: str) -> Optional[Path]:
        s = raw.strip().strip("`'\"()[]")
        if not s or len(s) > 260:
            return None
        p = Path(s)
        if p.is_file():
            return p
        c = input_dir / s.lstrip("/")
        if c.is_file():
            return c
        return None

    # Priority 1: explicitly referenced in case.json
    def _walk_case(obj: Any, pk: str = "") -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                _walk_case(v, f"{pk}.{k}" if pk else str(k))
        elif isinstance(obj, list):
            for it in obj:
                _walk_case(it, pk)
        elif isinstance(obj, str):
            rp = _resolve_rel(obj)
            if rp is not None:
                _add(1, f"case.json:{pk}", rp)

    _walk_case(case_data)

    # Priority 2: explicitly referenced in task.md
    for tok in re.findall(r"[\w\-./]+\.(?:json|md|txt|yaml|yml)", task_md, re.IGNORECASE):
        rp = _resolve_rel(tok)
        if rp is not None:
            _add(2, "task.md", rp)

    # Priority 3: workorder-like filenames inside input_dir
    if input_dir.exists():
        for fp in sorted(input_dir.rglob("*")):
            if not fp.is_file():
                continue
            rel_l = str(fp.relative_to(input_dir)).replace("\\", "/").lower()
            if any(h in rel_l for h in WORKORDER_HINTS):
                _add(3, "input_dir_scan", fp)

    workorders: List[Dict[str, Any]] = []
    for prio, ref_src, fp in sorted(candidates, key=lambda x: (x[0], str(x[2]))):
        rel = str(fp.relative_to(input_dir)).replace("\\", "/") if input_dir.exists() and str(fp.resolve()).startswith(str(input_dir.resolve())) else fp.name
        raw_text = fp.read_text(encoding="utf-8", errors="replace")
        parsed: Optional[Dict[str, Any]] = None
        fmt = fp.suffix.lower().lstrip(".")
        if fmt == "json":
            try:
                obj = json.loads(raw_text)
                if isinstance(obj, dict):
                    parsed = obj
            except Exception:
                parsed = None
        workorders.append({
            "source_path": str(fp.resolve()),
            "rel_path": rel,
            "referenced_by": ref_src,
            "priority": prio,
            "format": fmt,
            "parsed": parsed,
            "raw_text": raw_text[:8000],
        })
    return workorders


def _normalize_schema_type(raw_type: Any) -> Optional[str]:
    if not isinstance(raw_type, str) or not raw_type.strip():
        return None
    tl = raw_type.strip().lower()
    mapping = {
        "int": "integer",
        "integer": "integer",
        "float": "number",
        "double": "number",
        "number": "number",
        "str": "string",
        "string": "string",
        "bool": "boolean",
        "boolean": "boolean",
        "list": "array",
        "array": "array",
        "dict": "object",
        "object": "object",
    }
    return mapping.get(tl, tl)


def _extract_slide_constraint_from_dict(d: Dict[str, Any], src_label: str) -> Optional[Dict[str, Any]]:
    if not isinstance(d, dict):
        return None
    if d.get("exact_slides") is not None or d.get("slide_count") is not None or d.get("target_slides") is not None:
        key = "exact_slides" if d.get("exact_slides") is not None else ("slide_count" if d.get("slide_count") is not None else "target_slides")
        val = d[key]
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            n = int(val)
            return {"mode": "exact", "exact": n, "min": n, "max": n, "target": n, "source": f"{src_label}:{key}"}
        if isinstance(val, dict):
            mn = val.get("min")
            mx = val.get("max")
            ex = val.get("exact")
            if ex is not None:
                return {"mode": "exact", "exact": int(ex), "min": int(ex), "max": int(ex), "target": int(ex), "source": f"{src_label}:{key}.exact"}
            if mn is not None and mx is not None:
                return {"mode": "range", "exact": None, "min": int(mn), "max": int(mx), "target": int(mx), "source": f"{src_label}:{key}"}
            if mx is not None:
                return {"mode": "max", "exact": None, "min": None, "max": int(mx), "target": int(mx), "source": f"{src_label}:{key}.max"}
    if d.get("max_slides") is not None or d.get("slide_limit") is not None or d.get("max_slide_count") is not None:
        key = "max_slides" if d.get("max_slides") is not None else ("slide_limit" if d.get("slide_limit") is not None else "max_slide_count")
        mx = int(d[key])
        mn = int(d["min_slides"]) if d.get("min_slides") is not None else None
        mode = "range" if mn is not None else "max"
        return {"mode": mode, "exact": None, "min": mn, "max": mx, "target": mx, "source": f"{src_label}:{key}"}
    if d.get("min_slides") is not None:
        mn = int(d["min_slides"])
        return {"mode": "min", "exact": None, "min": mn, "max": None, "target": mn, "source": f"{src_label}:min_slides"}
    return None


def _extract_slide_constraint_from_text(text: str, src_label: str) -> Optional[Dict[str, Any]]:
    if not text:
        return None
    m_range = re.search(r"(\d{1,2})\s*(?:[-–~到至]|to)\s*(\d{1,2})\s*(?:slides?|页|张)", text, re.IGNORECASE)
    if m_range:
        lo, hi = int(m_range.group(1)), int(m_range.group(2))
        if 2 <= lo <= hi <= 50:
            return {"mode": "range", "exact": None, "min": lo, "max": hi, "target": hi, "source": f"{src_label}:text_range"}
    m_max = re.search(r"(?:at\s+most|up\s+to|no\s+more\s+than|max(?:imum)?|<=|≤|最多|不超过|至多)\s*(\d{1,2})\s*(?:slides?|页|张)", text, re.IGNORECASE)
    if m_max:
        mx = int(m_max.group(1))
        if 2 <= mx <= 50:
            return {"mode": "max", "exact": None, "min": None, "max": mx, "target": mx, "source": f"{src_label}:text_max"}
    m_ex = re.search(r"(?:exact(?:ly)?\s+)?(\d{1,2})\s*[-\s]?(?:slides?|页|张)", text, re.IGNORECASE)
    if m_ex:
        n = int(m_ex.group(1))
        if 2 <= n <= 50:
            return {"mode": "exact", "exact": n, "min": n, "max": n, "target": n, "source": f"{src_label}:text_exact"}
    return None


def _extract_duration_from_dict(d: Dict[str, Any], src_label: str) -> Optional[Dict[str, Any]]:
    if not isinstance(d, dict):
        return None
    for k in ("duration_seconds", "time_limit_seconds", "talk_seconds", "total_seconds"):
        if d.get(k) is not None and isinstance(d[k], (int, float)) and not isinstance(d[k], bool):
            sec = int(round(float(d[k])))
            return {"seconds": sec, "minutes": round(sec / 60.0, 2), "unit": "seconds", "source": f"{src_label}:{k}"}
    for k in ("duration_minutes", "time_limit_minutes", "talk_minutes", "duration_min"):
        if d.get(k) is not None and isinstance(d[k], (int, float)) and not isinstance(d[k], bool):
            mins = float(d[k])
            return {"seconds": int(round(mins * 60)), "minutes": round(mins, 2), "unit": "minutes", "source": f"{src_label}:{k}"}
    return None


def _extract_duration_from_text(text: str, src_label: str) -> Optional[Dict[str, Any]]:
    if not text:
        return None
    m_sec = re.search(r"(\d{2,4})\s*[-\s]?(?:seconds?|secs?|秒)", text, re.IGNORECASE)
    if m_sec:
        sec = int(m_sec.group(1))
        if 30 <= sec <= 7200:
            return {"seconds": sec, "minutes": round(sec / 60.0, 2), "unit": "seconds", "source": f"{src_label}:text_seconds"}
    m_min = re.search(r"(\d{1,2}(?:\.\d+)?)\s*[-\s]?(?:minutes?|mins?|分钟)", text, re.IGNORECASE)
    if m_min:
        mins = float(m_min.group(1))
        if 1 <= mins <= 120:
            return {"seconds": int(round(mins * 60)), "minutes": round(mins, 2), "unit": "minutes", "source": f"{src_label}:text_minutes"}
    return None


def extract_constraints_and_contract(
    case_data: Dict[str, Any],
    task_md: str,
    workorders: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    workorders = workorders or []
    oc = case_data.get("output_contract") or case_data.get("expected_outputs") or {}
    req_keys: List[str] = []
    opt_keys: List[str] = []
    field_specs: Dict[str, Dict[str, Any]] = {}
    req_files: List[str] = []
    opt_files: List[str] = []

    def _register_field(name: str, required: bool, ftype: Optional[str], src: str) -> None:
        if not name:
            return
        cur = field_specs.get(name)
        if cur is None:
            field_specs[name] = {"required": required, "type": ftype, "source": src}
        else:
            cur["required"] = bool(cur["required"] or required)
            if ftype and not cur.get("type"):
                cur["type"] = ftype
        if required:
            if name not in req_keys:
                req_keys.append(name)
            if name in opt_keys:
                opt_keys.remove(name)
        elif name not in req_keys and name not in opt_keys:
            opt_keys.append(name)

    def _register_files(val: Any, target_list: List[str]) -> None:
        if isinstance(val, str) and val.strip():
            fn = Path(val.strip()).name
            if fn not in target_list:
                target_list.append(fn)
        elif isinstance(val, list):
            for it in val:
                if isinstance(it, str) and it.strip():
                    fn = Path(it.strip()).name
                    if fn not in target_list:
                        target_list.append(fn)
                elif isinstance(it, dict) and (it.get("path") or it.get("filename") or it.get("name")):
                    fn = Path(str(it.get("path") or it.get("filename") or it.get("name"))).name
                    if fn not in target_list:
                        target_list.append(fn)
        elif isinstance(val, dict):
            for k, v in val.items():
                if isinstance(v, str) and "." in Path(v).name:
                    fn = Path(v).name
                    if fn not in target_list:
                        target_list.append(fn)
                elif isinstance(v, dict) and (v.get("path") or v.get("filename")):
                    fn = Path(str(v.get("path") or v.get("filename"))).name
                    if fn not in target_list:
                        target_list.append(fn)

    if isinstance(oc, dict):
        explicit_req_set: set[str] = set()
        for klist in ("required_fields", "result_json_fields", "required"):
            if isinstance(oc.get(klist), list):
                for x in oc[klist]:
                    sx = str(x)
                    explicit_req_set.add(sx)
                    _register_field(sx, True, None, f"case.json:output_contract.{klist}")
        for klist in ("optional_fields", "optional"):
            if isinstance(oc.get(klist), list):
                for x in oc[klist]:
                    _register_field(str(x), False, None, f"case.json:output_contract.{klist}")
        for kdict in ("fields", "properties"):
            raw_spec = oc.get(kdict)
            if isinstance(raw_spec, dict):
                for fname, fmeta in raw_spec.items():
                    if isinstance(fmeta, dict):
                        ftype = _normalize_schema_type(fmeta.get("type"))
                        is_req = fmeta.get("required")
                        if is_req is None:
                            is_req = (fname in explicit_req_set) if explicit_req_set else True
                        _register_field(str(fname), bool(is_req), ftype, f"case.json:output_contract.{kdict}.{fname}")
                    elif isinstance(fmeta, str):
                        ftype = _normalize_schema_type(fmeta)
                        is_req = (fname in explicit_req_set) if explicit_req_set else True
                        _register_field(str(fname), bool(is_req), ftype, f"case.json:output_contract.{kdict}.{fname}")
                    else:
                        _register_field(str(fname), True, None, f"case.json:output_contract.{kdict}.{fname}")
            elif isinstance(raw_spec, list):
                for it in raw_spec:
                    if isinstance(it, str):
                        _register_field(it, True, None, f"case.json:output_contract.{kdict}")
                    elif isinstance(it, dict) and it.get("name"):
                        _register_field(
                            str(it["name"]),
                            bool(it.get("required", True)),
                            _normalize_schema_type(it.get("type")),
                            f"case.json:output_contract.{kdict}.{it['name']}",
                        )
        for fk in ("required_files", "expected_files", "files"):
            if oc.get(fk) is not None:
                _register_files(oc.get(fk), req_files)
        for fk in ("optional_files",):
            if oc.get(fk) is not None:
                _register_files(oc.get(fk), opt_files)
        skip = {
            "required_fields", "optional_fields", "fields", "result_json_fields",
            "properties", "required", "optional", "type", "description",
            "files", "artifacts", "required_files", "optional_files", "expected_files",
        }
        for k, v in oc.items():
            if k not in skip:
                ftype = _normalize_schema_type(v.get("type")) if isinstance(v, dict) else None
                _register_field(str(k), True, ftype, f"case.json:output_contract.{k}")
    elif isinstance(oc, list):
        for it in oc:
            if isinstance(it, str):
                _register_field(it, True, None, "case.json:output_contract")
            elif isinstance(it, dict) and it.get("name"):
                _register_field(str(it["name"]), bool(it.get("required", True)), _normalize_schema_type(it.get("type")), "case.json:output_contract")

    # Collect candidates across sources with explicit provenance and conflict checking
    constraint_sources: Dict[str, str] = {}
    constraint_conflicts: List[Dict[str, Any]] = []

    def _pick_first_and_record_conflicts(field_name: str, items: List[Tuple[Any, str]], norm_fn=lambda x: x) -> Tuple[Any, Optional[str]]:
        valid = [(v, s) for v, s in items if v is not None and v != ""]
        if not valid:
            return None, None
        chosen_val, chosen_src = valid[0]
        chosen_norm = norm_fn(chosen_val)
        distinct = [(chosen_val, chosen_src)]
        seen_norms = {chosen_norm}
        for v, s in valid[1:]:
            nv = norm_fn(v)
            if nv not in seen_norms:
                seen_norms.add(nv)
                distinct.append((v, s))
        if len(distinct) > 1:
            constraint_conflicts.append({
                "field": field_name,
                "chosen_value": chosen_val,
                "chosen_source": chosen_src,
                "alternatives": [{"value": v, "source": s} for v, s in distinct[1:]],
                "resolution": "priority_order",
            })
        constraint_sources[field_name] = chosen_src
        return chosen_val, chosen_src

    pptx_cands: List[Tuple[str, str]] = []
    pdf_cands: List[Tuple[str, str]] = []
    slide_cands: List[Tuple[Dict[str, Any], str]] = []
    dur_cands: List[Tuple[Dict[str, Any], str]] = []
    aud_cands: List[Tuple[str, str]] = []
    lang_cands: List[Tuple[str, str]] = []
    notes_req_cands: List[Tuple[bool, str]] = []

    def _scan_filenames_into(val: Any, src_lbl: str) -> None:
        if isinstance(val, str):
            for tok in re.findall(r"[\w\-./]+\.(?:pptx|pdf)", val, re.IGNORECASE):
                name = Path(tok).name
                if name.lower().endswith(".pptx"):
                    pptx_cands.append((name, src_lbl))
                elif name.lower().endswith(".pdf"):
                    pdf_cands.append((name, src_lbl))
        elif isinstance(val, dict):
            for k, v in val.items():
                if k.lower() in ("starting_deck", "target_template", "template", "input_pptx", "source_pptx", "paper", "paper_pdf", "source_pdf"):
                    continue
                _scan_filenames_into(v, f"{src_lbl}.{k}")
        elif isinstance(val, list):
            for v in val:
                _scan_filenames_into(v, src_lbl)

    # Source 1: case.json
    _scan_filenames_into(oc, "case.json:output_contract")
    for k in ("output_filename", "expected_pptx_name", "output_pptx"):
        if isinstance(case_data.get(k), str) and case_data[k].lower().endswith(".pptx"):
            pptx_cands.append((Path(case_data[k]).name, f"case.json:{k}"))
    for k in ("expected_pdf_name", "output_pdf"):
        if isinstance(case_data.get(k), str) and case_data[k].lower().endswith(".pdf"):
            pdf_cands.append((Path(case_data[k]).name, f"case.json:{k}"))
    sc_case = _extract_slide_constraint_from_dict(case_data, "case.json")
    if sc_case:
        slide_cands.append((sc_case, sc_case["source"]))
    dc_case = _extract_duration_from_dict(case_data, "case.json")
    if dc_case:
        dur_cands.append((dc_case, dc_case["source"]))
    if case_data.get("audience") or case_data.get("target_audience"):
        aud_cands.append((str(case_data.get("audience") or case_data.get("target_audience")), "case.json:audience"))
    if case_data.get("language") or case_data.get("output_language"):
        lang_cands.append((str(case_data.get("language") or case_data.get("output_language")), "case.json:language"))
    if isinstance(case_data.get("require_speaker_notes"), bool):
        notes_req_cands.append((case_data["require_speaker_notes"], "case.json:require_speaker_notes"))

    # Source 2: explicit & discovered workorders (in priority order)
    for wo in workorders:
        wlbl = wo["rel_path"]
        pd = wo.get("parsed")
        if isinstance(pd, dict):
            for k in ("output_filename", "expected_pptx_name", "output_pptx", "pptx_filename"):
                if isinstance(pd.get(k), str) and pd[k].lower().endswith(".pptx"):
                    pptx_cands.append((Path(pd[k]).name, f"{wlbl}:{k}"))
            for k in ("expected_pdf_name", "output_pdf", "pdf_filename"):
                if isinstance(pd.get(k), str) and pd[k].lower().endswith(".pdf"):
                    pdf_cands.append((Path(pd[k]).name, f"{wlbl}:{k}"))
            if pd.get("required_files") is not None:
                _register_files(pd.get("required_files"), req_files)
            if pd.get("optional_files") is not None:
                _register_files(pd.get("optional_files"), opt_files)
            sc_wo = _extract_slide_constraint_from_dict(pd, wlbl)
            if sc_wo:
                slide_cands.append((sc_wo, sc_wo["source"]))
            dc_wo = _extract_duration_from_dict(pd, wlbl)
            if dc_wo:
                dur_cands.append((dc_wo, dc_wo["source"]))
            if pd.get("audience") or pd.get("target_audience"):
                aud_cands.append((str(pd.get("audience") or pd.get("target_audience")), f"{wlbl}:audience"))
            if pd.get("language") or pd.get("output_language"):
                lang_cands.append((str(pd.get("language") or pd.get("output_language")), f"{wlbl}:language"))
            if isinstance(pd.get("require_speaker_notes"), bool):
                notes_req_cands.append((pd["require_speaker_notes"], f"{wlbl}:require_speaker_notes"))
        else:
            raw_w = wo.get("raw_text") or ""
            for m in re.finditer(r"/app/output/([\w\-.]+\.(?:pptx|pdf))", raw_w, re.IGNORECASE):
                fn = m.group(1)
                (pptx_cands if fn.lower().endswith(".pptx") else pdf_cands).append((fn, f"{wlbl}:output_path"))
            sc_wt = _extract_slide_constraint_from_text(raw_w, wlbl)
            if sc_wt:
                slide_cands.append((sc_wt, sc_wt["source"]))
            dc_wt = _extract_duration_from_text(raw_w, wlbl)
            if dc_wt:
                dur_cands.append((dc_wt, dc_wt["source"]))

    # Source 3: task.md
    for m in re.finditer(r"/app/output/([\w\-.]+\.(?:pptx|pdf))", task_md, re.IGNORECASE):
        fn = m.group(1)
        (pptx_cands if fn.lower().endswith(".pptx") else pdf_cands).append((fn, "task.md:/app/output"))
    sc_tm = _extract_slide_constraint_from_text(task_md, "task.md")
    if sc_tm:
        slide_cands.append((sc_tm, sc_tm["source"]))
    dc_tm = _extract_duration_from_text(task_md, "task.md")
    if dc_tm:
        dur_cands.append((dc_tm, dc_tm["source"]))

    # Check if case_data declares explicit priority order (e.g. ["task.md", "workorder", "case.json"])
    prio_decl = case_data.get("constraint_priority") or case_data.get("precedence")
    if isinstance(prio_decl, list) and prio_decl:
        def _rank(src_str: str) -> int:
            sl = src_str.lower()
            for idx, tok in enumerate(prio_decl):
                if str(tok).lower() in sl:
                    return idx
            return len(prio_decl) + 1
        pptx_cands.sort(key=lambda x: _rank(x[1]))
        pdf_cands.sort(key=lambda x: _rank(x[1]))
        slide_cands.sort(key=lambda x: _rank(x[1]))
        dur_cands.sort(key=lambda x: _rank(x[1]))
        aud_cands.sort(key=lambda x: _rank(x[1]))
        lang_cands.sort(key=lambda x: _rank(x[1]))

    expected_pptx, _ = _pick_first_and_record_conflicts("expected_pptx_name", pptx_cands, lambda s: s.lower())
    expected_pdf, _ = _pick_first_and_record_conflicts("expected_pdf_name", pdf_cands, lambda s: s.lower())
    slide_constraint, _ = _pick_first_and_record_conflicts(
        "slide_count",
        slide_cands,
        lambda d: (d.get("mode"), d.get("exact"), d.get("min"), d.get("max")),
    )
    dur_constraint, _ = _pick_first_and_record_conflicts(
        "duration_seconds",
        dur_cands,
        lambda d: d.get("seconds"),
    )
    audience, _ = _pick_first_and_record_conflicts("audience", aud_cands, lambda s: s.strip().lower())
    language, _ = _pick_first_and_record_conflicts("language", lang_cands, lambda s: s.strip().lower())
    req_notes_flag, _ = _pick_first_and_record_conflicts("require_speaker_notes", notes_req_cands)

    final_pptx = expected_pptx or "adapted_presentation.pptx"
    final_pdf = expected_pdf or Path(final_pptx).with_suffix(".pdf").name
    if "expected_pptx_name" not in constraint_sources:
        constraint_sources["expected_pptx_name"] = "default"
    if "expected_pdf_name" not in constraint_sources:
        constraint_sources["expected_pdf_name"] = "derived_from_pptx"

    if req_notes_flag is True and "speaker_notes.md" not in req_files:
        req_files.append("speaker_notes.md")
    if any(f.lower() == "speaker_notes.md" for f in req_files) and req_notes_flag is None:
        req_notes_flag = True
        constraint_sources["require_speaker_notes"] = "required_files:speaker_notes.md"

    return {
        "case_id": case_data.get("case_id") or case_data.get("id") or "unknown_case",
        "output_contract_raw": oc,
        "required_result_keys": req_keys,
        "optional_result_keys": opt_keys,
        "field_specs": field_specs,
        "required_files": req_files,
        "optional_files": opt_files,
        "require_speaker_notes": bool(req_notes_flag) if req_notes_flag is not None else False,
        "expected_pptx_name": final_pptx,
        "expected_pdf_name": final_pdf,
        "slide_count_mode": (slide_constraint or {}).get("mode", "unspecified"),
        "slide_count_exact": (slide_constraint or {}).get("exact"),
        "slide_count_min": (slide_constraint or {}).get("min"),
        "slide_count_max": (slide_constraint or {}).get("max"),
        "slide_count_target": (slide_constraint or {}).get("target"),
        "duration_seconds": (dur_constraint or {}).get("seconds"),
        "duration_minutes": (dur_constraint or {}).get("minutes"),
        "duration_unit_declared": (dur_constraint or {}).get("unit"),
        "audience": audience,
        "language": language,
        "constraint_sources": constraint_sources,
        "constraint_conflicts": constraint_conflicts,
        "workorders_loaded": [w["rel_path"] for w in workorders],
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
    workorders = _discover_and_load_workorders(input_dir, case_data, task_md)
    contract = extract_constraints_and_contract(case_data, task_md, workorders=workorders)
    for conf in contract.get("constraint_conflicts") or []:
        warnings.append(
            f"Constraint conflict on '{conf['field']}': chose {conf['chosen_value']!r} ({conf['chosen_source']}) "
            f"over {[(a['value'], a['source']) for a in conf['alternatives']]}."
        )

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
    csv_metrics: set[str] = set()
    for dp in assets["data_files"]:
        fp = Path(dp)
        if fp.suffix.lower() in (".csv", ".tsv"):
            try:
                delim = "\t" if fp.suffix.lower() == ".tsv" else ","
                headers: List[str] = []
                preview_rows: List[List[str]] = []
                total_data_rows = 0
                with open(fp, "r", encoding="utf-8", errors="replace", newline="") as fh:
                    reader = csv.reader(fh, delimiter=delim)
                    for r_idx, row in enumerate(reader):
                        if r_idx == 0:
                            headers = row
                            continue
                        if not any(cell.strip() for cell in row):
                            continue
                        total_data_rows += 1
                        if len(preview_rows) < 12:
                            preview_rows.append(row)
                        if total_data_rows <= 500:
                            _, _, r_mt = extract_refs_and_metrics(" ".join(row))
                            csv_metrics.update(r_mt)
                if headers or total_data_rows > 0:
                    data_tables.append({
                        "file_name": fp.name,
                        "source_path": str(fp.resolve()),
                        "headers": headers,
                        "preview_rows": preview_rows,
                        "preview_row_count": len(preview_rows),
                        "preview_truncated": total_data_rows > len(preview_rows),
                        "row_count": total_data_rows,
                    })
            except Exception as exc:
                warnings.append(f"Failed to parse data table {fp.name}: {exc}")

    standalone_images: List[Dict[str, Any]] = []
    for ip in assets["image_files"]:
        fp = Path(ip)
        pw, ph, _ = probe_image_file(fp) if fp.suffix.lower() != ".svg" else (None, None, "svg")
        standalone_images.append({"figure_id": fp.stem, "source_path": str(fp.resolve()), "file_name": fp.name, "ext": fp.suffix.lower(), "pixel_width": pw, "pixel_height": ph})

    # Build unified evidence catalog separating primary source metrics from starting-deck metrics
    known_figs: set[str] = set()
    known_tbls: set[str] = set()
    primary_source_metrics: set[str] = set(csv_metrics)
    starting_deck_metrics: set[str] = set()
    if starting_deck_data:
        for sl in starting_deck_data["slides"]:
            known_figs.update(sl["figure_refs"])
            known_tbls.update(sl["table_refs"])
            starting_deck_metrics.update(sl["metrics"])
            for im in sl["images"]:
                known_figs.add(im["figure_id"])
            for tb in sl["tables"]:
                known_tbls.add(tb["table_id"])
    for pdf in pdfs_data:
        for c in pdf["captions"]:
            (known_tbls if c["kind"] == "table" else known_figs).add(c["id"])
        for ef in pdf["extracted_figures"]:
            known_figs.add(ef["figure_id"])
        primary_source_metrics.update(pdf["metrics"])
    for td in text_docs:
        known_figs.update(td["figure_refs"])
        known_tbls.update(td["table_refs"])
        primary_source_metrics.update(td["metrics"])
    for si in standalone_images:
        known_figs.add(si["figure_id"])

    known_metrics = primary_source_metrics | starting_deck_metrics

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
        "workorders": [{"rel_path": w["rel_path"], "referenced_by": w["referenced_by"], "format": w["format"], "parsed": w["parsed"]} for w in workorders],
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
            "known_metrics": sorted(known_metrics)[:1000],
            "primary_source_metrics": sorted(primary_source_metrics)[:1000],
            "starting_deck_metrics": sorted(starting_deck_metrics)[:1000],
            "has_primary_sources": bool(pdfs_data or text_docs or data_tables),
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
        "optional_result_keys": analysis["contract"].get("optional_result_keys", []),
        "required_files": analysis["contract"].get("required_files", []),
        "workorders_loaded": analysis["contract"].get("workorders_loaded", []),
        "constraints": {
            "slide_count_mode": analysis["contract"].get("slide_count_mode"),
            "slide_count_exact": analysis["contract"].get("slide_count_exact"),
            "slide_count_min": analysis["contract"].get("slide_count_min"),
            "slide_count_max": analysis["contract"].get("slide_count_max"),
            "slide_count_target": analysis["contract"]["slide_count_target"],
            "duration_seconds": analysis["contract"].get("duration_seconds"),
            "duration_minutes": analysis["contract"]["duration_minutes"],
            "audience": analysis["contract"]["audience"],
            "language": analysis["contract"]["language"],
            "require_speaker_notes": analysis["contract"].get("require_speaker_notes"),
            "sources": analysis["contract"].get("constraint_sources", {}),
            "conflicts": analysis["contract"].get("constraint_conflicts", []),
        },
        "data_tables": [{"file": dt["file_name"], "row_count": dt["row_count"], "preview_row_count": dt["preview_row_count"], "headers": dt["headers"][:12]} for dt in analysis.get("data_tables") or []],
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
