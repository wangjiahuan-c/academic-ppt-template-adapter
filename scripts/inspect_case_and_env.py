#!/usr/bin/env python3
"""Step 0: Inspect Harbor runtime environment, /input/case.json, task.md, assets, and installed fonts.

Produces a compact, machine-readable `case_env_report.json` so the Agent knows:
- exact `case_id`, `output_contract` required fields, and target output paths
- classified input files (`target_template`, `starting_deck`, `papers`, `figures`, `data_files`)
- adaptation mode (`migrate_deck`, `adapt_from_paper`, `normalize_deck`, `hybrid_migrate_and_enrich`, `build_clean_template`)
- available Python libraries, CLI tools (`soffice`, `pdftoppm`, `pdffonts`, `fc-list`, `fc-match`), and installed fonts
"""

from __future__ import annotations

import argparse
import importlib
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

from scripts import SKILL_NAME, SKILL_VERSION, read_json, write_json


TEMPLATE_HINTS = ("template", "master", "theme", "target", "brand", "style", "模板", "母版", "目标")
STARTING_DECK_HINTS = ("start", "source", "draft", "original", "input", "old", "legacy", "raw", "deck", "slides", "原始", "初稿", "旧版")


def _run_cmd(cmd: List[str], timeout: int = 12) -> Tuple[int, str, str]:
    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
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
        "pdfplumber": "pdfplumber",
        "lxml": "lxml",
        "matplotlib": "matplotlib",
        "numpy": "numpy",
        "pypdf": "pypdf",
        "cairosvg": "cairosvg",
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
            ver = getattr(mod, "__version__", None) or "installed"
            out["PyMuPDF"] = {"available": True, "version": str(ver)}
        except Exception:
            pass
    return out


def probe_cli_tools() -> Dict[str, Dict[str, Any]]:
    candidates = {
        "soffice": ["soffice", "libreoffice"],
        "pdftoppm": ["pdftoppm"],
        "pdftotext": ["pdftotext"],
        "pdffonts": ["pdffonts"],
        "pdfinfo": ["pdfinfo"],
        "fc-list": ["fc-list"],
        "fc-match": ["fc-match"],
        "rsvg-convert": ["rsvg-convert"],
        "inkscape": ["inkscape"],
        "tesseract": ["tesseract"],
        "xelatex": ["xelatex"],
        "pdflatex": ["pdflatex"],
    }
    tools: Dict[str, Dict[str, Any]] = {}
    for name, bins in candidates.items():
        found = None
        for b in bins:
            p = shutil.which(b)
            if p:
                found = p
                break
        ver = None
        if found:
            flag = "--version" if name not in ("pdftoppm", "pdftotext", "pdffonts", "pdfinfo") else "-v"
            rc, so, se = _run_cmd([found, flag], timeout=8)
            line = (so or se).splitlines()[0] if (so or se) else ""
            ver = line[:120] if line else f"rc={rc}"
        tools[name] = {"available": bool(found), "path": found, "version": ver}
    return tools


def discover_installed_fonts(cli_tools: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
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
                fpath = parts[0].strip()
                fams_part = parts[1].strip() if len(parts) > 1 else ""
                for fam in [f.strip() for f in fams_part.split(",") if f.strip()]:
                    families.setdefault(fam, [])
                    if fpath and fpath not in families[fam]:
                        families[fam].append(fpath)
    if not families:
        # Cross-platform fallback scan of standard font directories
        font_dirs = [
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".fonts",
            Path.home() / ".local/share/fonts",
            Path("C:/Windows/Fonts"),
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
        ]
        found_any = False
        for d in font_dirs:
            if not d.exists():
                continue
            for ext in ("*.ttf", "*.otf", "*.ttc"):
                for fp in d.rglob(ext):
                    found_any = True
                    stem = fp.stem
                    families.setdefault(stem, []).append(str(fp))
        if found_any:
            method = "filesystem-scan"

    sorted_names = sorted(families.keys(), key=lambda s: s.lower())
    cjk_candidates = [
        n for n in sorted_names
        if any(k in n.lower() for k in ("cjk", "noto sans sc", "noto serif sc", "han", "yahei", "simhei", "simsun", "wenquanyi", "wqy", "pingfang", "ming", "hei", "song", "kai", "droid sans fallback", "msyh", "deng"))
    ]
    return {
        "discovery_method": method,
        "total_families": len(sorted_names),
        "cjk_capable_families": cjk_candidates[:40],
        "families": {k: families[k][:3] for k in sorted_names[:500]},
    }


def _quick_pptx_slide_count(path: Path) -> Tuple[int, bool]:
    """Return (slide_count, is_potx_content_type) via ZIP inspection without crashing on .potx."""
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            slides = [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)]
            is_potx = path.suffix.lower() == ".potx"
            if "[Content_Types].xml" in names:
                ct = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                if "presentationml.template.main+xml" in ct:
                    is_potx = True
            return len(slides), is_potx
    except Exception:
        return -1, path.suffix.lower() == ".potx"


def _extract_case_paths(case_data: Dict[str, Any], input_dir: Path) -> Dict[str, Optional[str]]:
    """Look for explicit template / starting_deck / paper paths mentioned inside case.json."""
    found: Dict[str, Optional[str]] = {
        "explicit_template": None,
        "explicit_starting_deck": None,
        "explicit_paper": None,
    }

    def _resolve(val: Any) -> Optional[str]:
        if not isinstance(val, str) or not val.strip():
            return None
        p = Path(val.strip())
        if p.exists():
            return str(p.resolve())
        cand = input_dir / val.strip().lstrip("/")
        if cand.exists():
            return str(cand.resolve())
        return None

    def _walk(obj: Any, parent_key: str = "") -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                kl = k.lower()
                if isinstance(v, str):
                    resolved = _resolve(v)
                    if resolved:
                        rp = Path(resolved)
                        if rp.suffix.lower() in (".pptx", ".potx"):
                            if any(h in kl for h in ("template", "master", "target", "theme")) and not found["explicit_template"]:
                                found["explicit_template"] = resolved
                            elif any(h in kl for h in ("start", "source", "draft", "input", "deck", "existing", "initial", "slide")) and not found["explicit_starting_deck"]:
                                found["explicit_starting_deck"] = resolved
                        elif rp.suffix.lower() == ".pdf" and not found["explicit_paper"]:
                            found["explicit_paper"] = resolved
                else:
                    _walk(v, kl)
        elif isinstance(obj, list):
            for item in obj:
                _walk(item, parent_key)

    _walk(case_data)
    return found


def classify_input_assets(input_dir: Path, case_data: Dict[str, Any]) -> Dict[str, Any]:
    pptx_files: List[Dict[str, Any]] = []
    pdf_files: List[str] = []
    image_files: List[str] = []
    text_md_files: List[str] = []
    data_files: List[str] = []
    other_files: List[str] = []

    if input_dir.exists():
        for fp in sorted(input_dir.rglob("*")):
            if not fp.is_file():
                continue
            rel = str(fp.relative_to(input_dir)).replace("\\", "/")
            suf = fp.suffix.lower()
            if suf in (".pptx", ".potx"):
                sc, is_potx = _quick_pptx_slide_count(fp)
                pptx_files.append({
                    "path": str(fp.resolve()),
                    "rel_path": rel,
                    "name": fp.name,
                    "size_bytes": fp.stat().st_size,
                    "slide_count": sc,
                    "is_potx": is_potx,
                })
            elif suf == ".pdf":
                pdf_files.append(str(fp.resolve()))
            elif suf in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".svg"):
                image_files.append(str(fp.resolve()))
            elif suf in (".md", ".txt", ".tex", ".rst") and fp.name.lower() != "task.md":
                text_md_files.append(str(fp.resolve()))
            elif suf in (".csv", ".tsv", ".json", ".yaml", ".yml", ".xlsx") and fp.name.lower() != "case.json":
                data_files.append(str(fp.resolve()))
            elif fp.name.lower() not in ("case.json", "task.md"):
                other_files.append(str(fp.resolve()))

    explicit = _extract_case_paths(case_data, input_dir)
    target_template = explicit["explicit_template"]
    starting_deck = explicit["explicit_starting_deck"]

    # Heuristic disambiguation if multiple PPTX/POTX files exist and case.json didn't label them explicitly
    if pptx_files:
        for item in pptx_files:
            p = item["path"]
            nl = item["rel_path"].lower()
            if p == target_template or p == starting_deck:
                continue
            if item["is_potx"] or any(h in nl for h in TEMPLATE_HINTS):
                if not target_template:
                    target_template = p
                    continue
            if any(h in nl for h in STARTING_DECK_HINTS):
                if not starting_deck:
                    starting_deck = p
                    continue

        remaining = [it for it in pptx_files if it["path"] not in (target_template, starting_deck)]
        if len(pptx_files) == 1 and not target_template and not starting_deck:
            only = pptx_files[0]
            # If <=3 slides or .potx, likely a template; if >3 slides and no PDF, likely starting deck to normalize
            if only["is_potx"] or only["slide_count"] <= 3:
                target_template = only["path"]
            elif pdf_files:
                # Could be either starting deck or template with sample slides; inspect carefully
                starting_deck = only["path"]
                target_template = only["path"]
            else:
                starting_deck = only["path"]
                target_template = only["path"]
        elif remaining:
            # Sort by slide_count ascending: fewer slides -> likely template, more slides -> starting deck
            rem_sorted = sorted(remaining, key=lambda x: (0 if x["is_potx"] else 1, x["slide_count"]))
            for it in rem_sorted:
                if not target_template:
                    target_template = it["path"]
                elif not starting_deck:
                    starting_deck = it["path"]

    # Determine task mode
    if target_template and starting_deck and target_template != starting_deck:
        if pdf_files or text_md_files or data_files:
            mode = "hybrid_migrate_and_enrich"
        else:
            mode = "migrate_deck"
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
        "starting_deck": starting_deck if starting_deck != target_template or mode == "normalize_deck" else None,
        "pptx_files": pptx_files,
        "pdf_files": pdf_files,
        "image_files": image_files,
        "text_md_files": text_md_files,
        "data_files": data_files,
        "other_files": other_files,
    }


def extract_constraints_and_contract(case_data: Dict[str, Any], task_md: str) -> Dict[str, Any]:
    """Parse output_contract, slide count, audience, time budget, language, and output filenames."""
    output_contract = case_data.get("output_contract") or case_data.get("expected_outputs") or {}
    required_keys: List[str] = []
    expected_pptx_name: Optional[str] = None
    expected_pdf_name: Optional[str] = None

    if isinstance(output_contract, dict):
        if isinstance(output_contract.get("required_fields"), list):
            required_keys.extend(str(x) for x in output_contract["required_fields"])
        if isinstance(output_contract.get("fields"), dict):
            required_keys.extend(str(k) for k in output_contract["fields"].keys())
        elif isinstance(output_contract.get("fields"), list):
            for item in output_contract["fields"]:
                if isinstance(item, str):
                    required_keys.append(item)
                elif isinstance(item, dict) and item.get("name"):
                    required_keys.append(str(item["name"]))
        if isinstance(output_contract.get("result_json_fields"), list):
            required_keys.extend(str(x) for x in output_contract["result_json_fields"])
        if isinstance(output_contract.get("properties"), dict):
            required_keys.extend(str(k) for k in output_contract["properties"].keys())
        # Direct key-value schema
        skip_meta = {"required_fields", "fields", "result_json_fields", "properties", "type", "description", "files", "artifacts"}
        for k, v in output_contract.items():
            if k not in skip_meta:
                required_keys.append(str(k))
            if isinstance(v, str):
                if v.lower().endswith(".pptx") and not expected_pptx_name:
                    expected_pptx_name = Path(v).name
                elif v.lower().endswith(".pdf") and not expected_pdf_name:
                    expected_pdf_name = Path(v).name
        for file_list_key in ("files", "artifacts", "required_files"):
            fl = output_contract.get(file_list_key)
            if isinstance(fl, list):
                for entry in fl:
                    s = entry if isinstance(entry, str) else (entry.get("path") or entry.get("name") or "") if isinstance(entry, dict) else ""
                    if s.lower().endswith(".pptx") and not expected_pptx_name:
                        expected_pptx_name = Path(s).name
                    elif s.lower().endswith(".pdf") and not expected_pdf_name:
                        expected_pdf_name = Path(s).name
    elif isinstance(output_contract, list):
        for entry in output_contract:
            if isinstance(entry, str):
                required_keys.append(entry)
            elif isinstance(entry, dict) and entry.get("name"):
                required_keys.append(str(entry["name"]))

    # Deduplicate while preserving order
    seen = set()
    dedup_keys: List[str] = []
    for k in required_keys:
        if k not in seen:
            seen.add(k)
            dedup_keys.append(k)

    # Extract slide count, duration, audience, language from case.json or task.md
    combined_text = json.dumps(case_data, ensure_ascii=False) + "\n" + task_md
    slide_target = case_data.get("slide_count") or case_data.get("target_slides") or case_data.get("max_slides")
    if slide_target is None:
        m = re.search(r"(\d{1,2})\s*(?:slides?|页|张)", combined_text, re.IGNORECASE)
        if m:
            val = int(m.group(1))
            if 3 <= val <= 40:
                slide_target = val

    duration_min = case_data.get("duration_minutes") or case_data.get("time_limit_minutes")
    if duration_min is None:
        m = re.search(r"(\d{1,2})\s*(?:minutes?|mins?|分钟)", combined_text, re.IGNORECASE)
        if m:
            val = int(m.group(1))
            if 2 <= val <= 90:
                duration_min = val

    audience = case_data.get("audience") or case_data.get("target_audience")
    language = case_data.get("language") or case_data.get("output_language")

    return {
        "case_id": case_data.get("case_id") or case_data.get("id") or "unknown_case",
        "output_contract_raw": output_contract,
        "required_result_keys": dedup_keys,
        "expected_pptx_name": expected_pptx_name or "adapted_presentation.pptx",
        "expected_pdf_name": expected_pdf_name or "adapted_presentation.pdf",
        "slide_count_target": slide_target,
        "duration_minutes": duration_min,
        "audience": audience,
        "language": language,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect Harbor case inputs, output contract, toolchain, and fonts.")
    parser.add_argument("--input-dir", default="/input", help="Input directory containing case.json, task.md, and assets.")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for intermediate files.")
    parser.add_argument("--output-dir", default="/app/output", help="Final output directory.")
    parser.add_argument("--resources-yaml", default="environment/resources.yaml", help="Optional path to environment/resources.yaml.")
    parser.add_argument("--out", default=None, help="Path to write case_env_report.json (default: <work-dir>/case_env_report.json).")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    output_dir = Path(args.output_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    case_json_path = input_dir / "case.json"
    task_md_path = input_dir / "task.md"

    case_data: Dict[str, Any] = {}
    warnings: List[str] = []
    if case_json_path.is_file():
        try:
            case_data = read_json(case_json_path)
        except Exception as exc:
            warnings.append(f"Failed to parse {case_json_path}: {exc}")
    else:
        warnings.append(f"case.json not found at {case_json_path}")

    task_md = ""
    if task_md_path.is_file():
        task_md = task_md_path.read_text(encoding="utf-8", errors="replace")
    else:
        warnings.append(f"task.md not found at {task_md_path}")

    resources_text = None
    for cand in (Path(args.resources_yaml), input_dir / "environment/resources.yaml", Path("/app/environment/resources.yaml")):
        if cand.is_file():
            resources_text = cand.read_text(encoding="utf-8", errors="replace")[:4000]
            break

    py_pkgs = probe_python_packages()
    cli_tools = probe_cli_tools()
    fonts = discover_installed_fonts(cli_tools)
    assets = classify_input_assets(input_dir, case_data)
    contract = extract_constraints_and_contract(case_data, task_md)

    report = {
        "skill": {"name": SKILL_NAME, "version": SKILL_VERSION},
        "runtime": {
            "python_version": platform.python_version(),
            "platform": platform.platform(),
            "cwd": os.getcwd(),
            "input_dir": str(input_dir.resolve()) if input_dir.exists() else str(input_dir),
            "work_dir": str(work_dir.resolve()),
            "output_dir": str(output_dir.resolve()),
        },
        "contract": contract,
        "assets": assets,
        "python_packages": py_pkgs,
        "cli_tools": cli_tools,
        "fonts": fonts,
        "resources_yaml_found": resources_text is not None,
        "warnings": warnings,
    }

    out_path = Path(args.out) if args.out else (work_dir / "case_env_report.json")
    write_json(out_path, report)

    summary = {
        "report_path": str(out_path),
        "case_id": contract["case_id"],
        "mode": assets["mode"],
        "target_template": assets["target_template"],
        "starting_deck": assets["starting_deck"],
        "pdf_count": len(assets["pdf_files"]),
        "image_count": len(assets["image_files"]),
        "required_result_keys": contract["required_result_keys"],
        "expected_pptx_name": contract["expected_pptx_name"],
        "tools_ready": {
            "python_pptx": py_pkgs["python-pptx"]["available"],
            "Pillow": py_pkgs["Pillow"]["available"],
            "PyMuPDF": py_pkgs["PyMuPDF"]["available"],
            "soffice": cli_tools["soffice"]["available"],
            "pdftoppm": cli_tools["pdftoppm"]["available"],
            "fc_list": cli_tools["fc-list"]["available"],
        },
        "cjk_fonts_found": len(fonts["cjk_capable_families"]),
        "warnings": warnings,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
