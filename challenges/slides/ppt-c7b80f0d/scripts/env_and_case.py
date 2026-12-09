#!/usr/bin/env python3
"""Step 0: Environment capability probing + adaptive /input/case.json & template discovery.

Reads /input/case.json and /input/task.md (or overrides via CLI/env) without
hardcoding case.json field names, inspects any template (.pptx/.potx) or
starting deck, and writes:
  - <work_dir>/env_capabilities.json
  - <work_dir>/case_profile.json
  - <work_dir>/template_profile.json (when a template is found)
  - <work_dir>/starting_deck_profile.json (when a starting deck is found)
Optionally writes an initial honest partial <output_dir>/result.json so early
deliverables exist before heavier steps run.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
import importlib.metadata
import importlib.util
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    emit_budget_heartbeat,
    get_budget_status,
    get_runtime_paths,
    list_installed_fonts,
    read_json,
    rewrite_paths_to_platform,
    run_cmd,
    sha256_file,
    utc_now_iso,
    write_json,
)


def probe_python_module(import_name: str, dist_name: Optional[str] = None) -> Dict[str, Any]:
    """Check Python module availability & version without eagerly importing heavy packages (e.g. jsonschema ~3s)."""
    try:
        spec = importlib.util.find_spec(import_name)
        if spec is None:
            return {"available": False, "error": f"No module named '{import_name}'"}
        ver = None
        for cand_dist in (dist_name, import_name):
            if not cand_dist:
                continue
            try:
                ver = importlib.metadata.version(cand_dist)
                if ver:
                    break
            except importlib.metadata.PackageNotFoundError:
                pass
        return {"available": True, "version": str(ver) if ver else "installed"}
    except Exception as exc:
        return {"available": False, "error": str(exc)}


def probe_binary(names: List[str], version_arg: str = "--version") -> Dict[str, Any]:
    env = dict(os.environ)
    env["SAL_USE_VCLPLUGIN"] = "svp"
    for name in names:
        path = shutil.which(name)
        if path:
            rc, out, err = run_cmd([path, version_arg], timeout=10, env=env)
            ver_line = (out or err).strip().splitlines()[0] if (out or err).strip() else ""
            return {"available": True, "binary": name, "path": path, "version": ver_line}
    return {"available": False, "binary": names[0], "path": None, "version": None}


def probe_environment() -> Dict[str, Any]:
    py_mods = {
        "python_pptx": probe_python_module("pptx", "python-pptx"),
        "pymupdf": probe_python_module("fitz", "PyMuPDF"),
        "pdfplumber": probe_python_module("pdfplumber", "pdfplumber"),
        "pypdf": probe_python_module("pypdf", "pypdf"),
        "pillow": probe_python_module("PIL", "Pillow"),
        "numpy": probe_python_module("numpy", "numpy"),
        "jsonschema": probe_python_module("jsonschema", "jsonschema"),
        "lxml": probe_python_module("lxml", "lxml"),
        "pyyaml": probe_python_module("yaml", "PyYAML"),
    }
    bin_specs = [
        ("soffice", ["soffice", "libreoffice"], "--version"),
        ("pdftotext", ["pdftotext"], "-v"),
        ("pdftoppm", ["pdftoppm"], "-v"),
        ("pdfinfo", ["pdfinfo"], "-v"),
        ("pdffonts", ["pdffonts"], "-v"),
        ("pandoc", ["pandoc"], "--version"),
        ("fc_list", ["fc-list"], "--version"),
        ("tesseract", ["tesseract"], "--version"),
    ]
    bins: Dict[str, Dict[str, Any]] = {}
    with ThreadPoolExecutor(max_workers=6) as pool:
        bin_futs = {k: pool.submit(probe_binary, names, arg) for k, names, arg in bin_specs}
        fc_fut = pool.submit(list_installed_fonts)
        for k, fut in bin_futs.items():
            bins[k] = fut.result()
        fc_ok, fonts = fc_fut.result()

    # Select best PDF backend
    pdf_backend = None
    for cand, ok in [
        ("fitz", py_mods["pymupdf"]["available"]),
        ("pdfplumber", py_mods["pdfplumber"]["available"]),
        ("pypdf", py_mods["pypdf"]["available"]),
        ("pdftotext", bins["pdftotext"]["available"]),
    ]:
        if ok:
            pdf_backend = cand
            break

    # Check if environment/resources.yaml exists
    resources_yaml = None
    for cand_path in [Path("/environment/resources.yaml"), Path("environment/resources.yaml")]:
        if cand_path.is_file():
            resources_yaml = str(cand_path)
            break

    return {
        "probed_at": utc_now_iso(),
        "python_version": sys.version.split()[0],
        "python_executable": sys.executable,
        "python_packages": py_mods,
        "cli_tools": bins,
        "selected_pdf_backend": pdf_backend,
        "can_build_pptx": py_mods["python_pptx"]["available"],
        "can_render_pdf": bins["soffice"]["available"],
        "can_render_png": bins["pdftoppm"]["available"] or py_mods["pymupdf"]["available"],
        "font_discovery_available": fc_ok,
        "installed_font_count": len(fonts),
        "installed_fonts_sample": fonts[:60],
        "installed_fonts": fonts,
        "resources_yaml_path": resources_yaml,
    }


def _flatten_kv(obj: Any, prefix: str = "") -> List[Tuple[str, Any]]:
    items: List[Tuple[str, Any]] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            full = f"{prefix}.{k}" if prefix else str(k)
            items.append((full, v))
            items.extend(_flatten_kv(v, full))
    elif isinstance(obj, list):
        for idx, v in enumerate(obj):
            full = f"{prefix}[{idx}]"
            items.append((full, v))
            items.extend(_flatten_kv(v, full))
    return items


def _resolve_candidate_path(val: str, input_dir: Path) -> Optional[Path]:
    if not isinstance(val, str) or not val.strip() or len(val) > 300:
        return None
    s = val.strip()
    if "\n" in s or "://" in s:
        return None
    p = Path(s)
    if p.is_absolute() and p.exists():
        return p
    rel = input_dir / s.lstrip("./")
    if rel.exists():
        return rel
    # Try matching basename inside input_dir
    if "/" not in s and "." in s:
        for found in input_dir.rglob(s):
            if found.is_file():
                return found
    return None


def _extract_int_constraint(val: Any) -> Optional[int]:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)) and 1 <= val <= 200:
        return int(val)
    if isinstance(val, str):
        m = re.search(r"\b(\d{1,3})\b", val)
        if m:
            n = int(m.group(1))
            if 1 <= n <= 200:
                return n
    return None


def _extract_task_md_constraints(task_text: str) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    if not task_text:
        return out

    # Slide limit patterns (EN & ZH)
    max_patterns = [
        r"(?:max(?:imum)?|at most|no more than|up to|<=|≤)\s*(\d{1,2})\s*(?:slides?|pages?|页)",
        r"(?:最多|不超过|上限(?:为|是)?)\s*(\d{1,2})\s*(?:页|张)",
        r"(\d{1,2})\s*[-–~]\s*(\d{1,2})\s*(?:slides?|pages?|页)",
        r"(?:exactly|target(?:ing)?|共|需要)\s*(\d{1,2})\s*(?:slides?|页)",
    ]
    for pat in max_patterns:
        m = re.search(pat, task_text, re.IGNORECASE)
        if m:
            if m.lastindex and m.lastindex >= 2:
                out["min_slides_from_md"] = int(m.group(1))
                out["max_slides_from_md"] = int(m.group(2))
            else:
                out["max_slides_from_md"] = int(m.group(1))
            break

    # Duration patterns
    dur_m = re.search(
        r"(\d{1,3})\s*(?:-?\s*min(?:ute)?s?|分钟)\s*(?:talk|presentation|slot|speech|汇报|演讲|报告)?",
        task_text,
        re.IGNORECASE,
    )
    if dur_m:
        out["duration_minutes_from_md"] = int(dur_m.group(1))

    # Audience hints
    aud_m = re.search(
        r"(?:audience|listeners|听众|受众|面向)\s*[:：是为]\s*([^\n。.;；]{3,120})",
        task_text,
        re.IGNORECASE,
    )
    if aud_m:
        out["audience_from_md"] = aud_m.group(1).strip()

    # Language hint
    zh_chars = len(re.findall(r"[\u4e00-\u9fff]", task_text))
    en_words = len(re.findall(r"\b[A-Za-z]{3,}\b", task_text))
    if re.search(r"\b(?:in English|English slides)\b", task_text, re.IGNORECASE):
        out["language_hint"] = "en"
    elif re.search(r"(?:中文(?:PPT|幻灯片|汇报)|用中文)", task_text):
        out["language_hint"] = "zh"
    elif zh_chars > en_words * 1.2:
        out["language_hint"] = "zh"
    else:
        out["language_hint"] = "en"

    # Extract numbered/bulleted mandatory narrative / adaptation points from task.md
    req_points: List[Dict[str, Any]] = []
    in_req_section = False
    sec_title = ""
    for raw_ln in task_text.splitlines():
        ln = raw_ln.strip()
        if ln.startswith("#"):
            hdr_low = ln.lstrip("#").strip().lower()
            in_req_section = any(
                kw in hdr_low
                for kw in [
                    "narrative", "content requirement", "starting deck", "adaptation",
                    "required", "must cover", "必讲", "内容要求", "主线", "修订要求",
                ]
            )
            sec_title = ln.lstrip("#").strip()
            continue
        if in_req_section:
            m_item = re.match(r"^(?:(\d+)[\.)]\s+|[-*]\s+)(.+)$", ln)
            if m_item:
                txt = m_item.group(2).strip()
                if len(txt) >= 12:
                    req_points.append(
                        {
                            "req_id": f"R{len(req_points) + 1:02d}",
                            "section": sec_title,
                            "requirement": txt[:260],
                        }
                    )
    if req_points:
        out["required_narrative_points"] = req_points

    return out


def convert_potx_to_pptx(potx_path: Path, dst_pptx: Path) -> Path:
    """Convert a .potx template archive into a .pptx readable by python-pptx."""
    dst_pptx.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(potx_path, "r") as zin, zipfile.ZipFile(dst_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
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
    return dst_pptx


def _extract_theme_fonts_from_pptx(pptx_path: Path) -> List[str]:
    fonts: List[str] = []
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            for name in zf.namelist():
                if name.startswith("ppt/theme/theme") and name.endswith(".xml"):
                    xml_text = zf.read(name).decode("utf-8", errors="ignore")
                    # Only extract active latin/ea/cs theme fonts, not unused 30-script fallback tables
                    for m in re.finditer(r'<(?:a:)?(?:latin|ea|cs)\b[^>]*\btypeface="([^"]+)"', xml_text):
                        tf = m.group(1).strip()
                        if tf and not tf.startswith("+") and tf not in fonts:
                            fonts.append(tf)
    except Exception:
        pass
    return fonts


def inspect_pptx_file(pptx_path: Path, work_dir: Path, is_template_hint: bool = True) -> Dict[str, Any]:
    """Inspect slide master, layouts, placeholders, dimensions, and existing slides."""
    actual_path = pptx_path
    converted_from_potx = False
    if pptx_path.suffix.lower() == ".potx":
        actual_path = convert_potx_to_pptx(pptx_path, work_dir / f"{pptx_path.stem}_converted.pptx")
        converted_from_potx = True

    try:
        from pptx import Presentation
    except ImportError:
        return {
            "source_path": str(pptx_path),
            "usable_path": str(actual_path),
            "inspected": False,
            "reason": "python-pptx not installed",
        }

    prs = Presentation(str(actual_path))
    emu_per_in = 914400.0
    width_in = round(prs.slide_width / emu_per_in, 3)
    height_in = round(prs.slide_height / emu_per_in, 3)

    layouts_info: List[Dict[str, Any]] = []
    for idx, layout in enumerate(prs.slide_layouts):
        phs = []
        for ph in layout.placeholders:
            ph_type = str(ph.placeholder_format.type)
            phs.append(
                {
                    "idx": ph.placeholder_format.idx,
                    "type": ph_type,
                    "name": ph.name,
                    "left_in": round(ph.left / emu_per_in, 3),
                    "top_in": round(ph.top / emu_per_in, 3),
                    "width_in": round(ph.width / emu_per_in, 3),
                    "height_in": round(ph.height / emu_per_in, 3),
                }
            )
        non_ph_shapes = []
        for sh in layout.shapes:
            if not sh.is_placeholder:
                non_ph_shapes.append(
                    {
                        "name": sh.name,
                        "shape_type": str(sh.shape_type),
                        "left_in": round(sh.left / emu_per_in, 3),
                        "top_in": round(sh.top / emu_per_in, 3),
                        "width_in": round(sh.width / emu_per_in, 3),
                        "height_in": round(sh.height / emu_per_in, 3),
                        "text_preview": sh.text.strip()[:80] if sh.has_text_frame else "",
                    }
                )
        layouts_info.append(
            {
                "index": idx,
                "name": layout.name,
                "placeholders": phs,
                "static_shapes_count": len(non_ph_shapes),
                "static_shapes": non_ph_shapes,
            }
        )

    master_shapes = []
    for sh in prs.slide_master.shapes:
        master_shapes.append(
            {
                "name": sh.name,
                "is_placeholder": sh.is_placeholder,
                "left_in": round(sh.left / emu_per_in, 3),
                "top_in": round(sh.top / emu_per_in, 3),
                "width_in": round(sh.width / emu_per_in, 3),
                "height_in": round(sh.height / emu_per_in, 3),
                "text_preview": sh.text.strip()[:80] if sh.has_text_frame else "",
            }
        )

    draft_scan_re = re.compile(
        r"\b(?:TBD|TODO|XXX|FIXME|DRAFT|lorem\s+ipsum)\b|\?\?|\[(?:Placeholder|citation\s+needed|insert\b)",
        re.IGNORECASE,
    )
    existing_slides = []
    for s_idx, slide in enumerate(prs.slides):
        title_txt = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title_txt = slide.shapes.title.text.strip()
        texts = []
        pic_count = 0
        table_count = 0
        draft_shape_names: List[str] = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    texts.append(t[:160])
                if not sh.is_placeholder and not sh.has_table:
                    nm_low = (sh.name or "").lower()
                    if any(k in nm_low for k in ("draft", "todo", "placeholder", "fixme")) or (t and draft_scan_re.search(t)):
                        if sh.name not in draft_shape_names:
                            draft_shape_names.append(sh.name)
            if sh.shape_type == 13:  # PICTURE
                pic_count += 1
            if sh.has_table:
                table_count += 1
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()[:200]
        existing_slides.append(
            {
                "index": s_idx,
                "layout_name": slide.slide_layout.name,
                "title": title_txt,
                "text_snippets": texts[:6],
                "picture_count": pic_count,
                "table_count": table_count,
                "draft_shape_names": draft_shape_names,
                "notes_preview": notes_txt,
            }
        )

    return {
        "source_path": str(pptx_path),
        "usable_path": str(actual_path),
        "converted_from_potx": converted_from_potx,
        "inspected": True,
        "slide_width_in": width_in,
        "slide_height_in": height_in,
        "aspect_ratio": "16:9" if abs(width_in / max(height_in, 0.1) - 16 / 9) < 0.1 else f"{width_in}:{height_in}",
        "theme_fonts": _extract_theme_fonts_from_pptx(actual_path),
        "master_shapes": master_shapes,
        "layouts": layouts_info,
        "existing_slide_count": len(existing_slides),
        "existing_slides": existing_slides,
    }


def discover_case(input_dir: Path, work_dir: Path, env_caps: Dict[str, Any]) -> Dict[str, Any]:
    """Adaptively parse /input/case.json, /input/task.md, and all input files."""
    # Find case.json
    case_json_path = input_dir / "case.json"
    if not case_json_path.is_file():
        cands = sorted(input_dir.glob("*case*.json"))
        case_json_path = cands[0] if cands else case_json_path
    case_raw: Dict[str, Any] = read_json(case_json_path) if case_json_path.is_file() else {}

    # Find task.md
    task_md_path = input_dir / "task.md"
    if not task_md_path.is_file():
        cands = sorted(input_dir.glob("*task*.md")) or sorted(input_dir.glob("*.md"))
        task_md_path = cands[0] if cands else task_md_path
    task_text = task_md_path.read_text(encoding="utf-8", errors="replace") if task_md_path.is_file() else ""

    # Scan all files under input_dir
    all_files: List[Path] = []
    if input_dir.exists():
        for p in sorted(input_dir.rglob("*")):
            if p.is_file():
                all_files.append(p)

    flat = _flatten_kv(case_raw)

    # 1. Discover case_id
    case_id = None
    for k, v in flat:
        leaf = k.split(".")[-1].lower()
        if leaf in {"case_id", "id", "task_id", "instance_id", "slug"} and isinstance(v, str) and v.strip():
            case_id = v.strip()
            break
    if not case_id:
        case_id = input_dir.name or "unknown_case"

    # 2. Discover output_contract (raw preservation!)
    output_contract: Any = None
    output_contract_key: Optional[str] = None
    for k, v in flat:
        leaf = k.split(".")[-1].lower()
        if leaf in {"output_contract", "output_schema", "result_contract", "expected_outputs", "deliverables", "outputs"}:
            output_contract = v
            output_contract_key = k
            break

    # Extract explicit required field names & expected paths from output_contract
    contract_fields: Dict[str, Any] = {}
    if isinstance(output_contract, dict):
        if "required_fields" in output_contract and isinstance(output_contract["required_fields"], list):
            for fname in output_contract["required_fields"]:
                if isinstance(fname, str):
                    contract_fields[fname] = None
        if "fields" in output_contract and isinstance(output_contract["fields"], dict):
            contract_fields.update(output_contract["fields"])
        if "properties" in output_contract and isinstance(output_contract["properties"], dict):
            for fname, spec in output_contract["properties"].items():
                contract_fields[fname] = spec
        # If flat key->description/path dict
        if not contract_fields:
            for fk, fv in output_contract.items():
                if fk not in {"format", "version", "description", "notes", "result_json"}:
                    contract_fields[fk] = fv
    elif isinstance(output_contract, list):
        for item in output_contract:
            if isinstance(item, str):
                contract_fields[item] = None
            elif isinstance(item, dict) and "name" in item:
                contract_fields[str(item["name"])] = item

    # 3. Classify input files using both case.json key context and filesystem scan
    pdf_files: List[Dict[str, Any]] = []
    template_files: List[Dict[str, Any]] = []
    starting_deck_files: List[Dict[str, Any]] = []
    other_files: List[Dict[str, Any]] = []

    key_hints_by_path: Dict[str, List[str]] = {}
    for k, v in flat:
        if isinstance(v, str):
            rp = _resolve_candidate_path(v, input_dir)
            if rp and rp.is_file():
                key_hints_by_path.setdefault(str(rp.resolve()), []).append(k.lower())

    _REVIEWER_ONLY_FILES = {"expected.md", "rubric.json", "answer.md", "reference_answer.md", "ground_truth.md", "ground_truth.json"}
    for f in all_files:
        if f in {case_json_path, task_md_path}:
            continue
        if f.name.lower() in _REVIEWER_ONLY_FILES or f.name.lower().startswith("expected_"):
            continue
        ext = f.suffix.lower()
        resolved_str = str(f.resolve())
        hints = " ".join(key_hints_by_path.get(resolved_str, []))
        name_low = f.name.lower()
        info = {
            "path": str(f),
            "rel_path": str(f.relative_to(input_dir)),
            "size_bytes": f.stat().st_size,
            "sha256": sha256_file(f),
            "case_json_keys": key_hints_by_path.get(resolved_str, []),
        }
        if ext == ".pdf":
            pdf_files.append(info)
        elif ext == ".potx":
            template_files.append(info)
        elif ext == ".pptx":
            # Decide template vs starting deck
            is_start = any(tok in hints or tok in name_low for tok in ["start", "draft", "initial", "existing", "input_deck", "source_deck", "base_deck", "current_deck"])
            is_tmpl = any(tok in hints or tok in name_low for tok in ["template", "master", "theme", "layout", "style", "potx"])
            if is_start and not is_tmpl:
                starting_deck_files.append(info)
            elif is_tmpl and not is_start:
                template_files.append(info)
            else:
                # Inspect slide count to disambiguate
                insp = inspect_pptx_file(f, work_dir)
                if insp.get("inspected") and insp.get("existing_slide_count", 0) >= 2:
                    starting_deck_files.append(info)
                else:
                    template_files.append(info)
        else:
            other_files.append(info)

    # Prioritize paper PDFs (main paper before supplement/appendix)
    def pdf_rank(item: Dict[str, Any]) -> Tuple[int, int]:
        s = (item["rel_path"] + " " + " ".join(item["case_json_keys"])).lower()
        is_supp = 1 if any(w in s for w in ["supp", "appendix", "si_", "extra"]) else 0
        is_main = 0 if any(w in s for w in ["paper", "manuscript", "main", "article", "source"]) else 1
        return (is_supp, is_main)

    pdf_files.sort(key=pdf_rank)

    # 4. Extract constraints from case.json + task.md
    constraints: Dict[str, Any] = {
        "audience": None,
        "duration_minutes": None,
        "max_slides": None,
        "min_slides": None,
        "target_slides": None,
        "language": None,
        "uncertainty_rules": [],
        "raw_constraint_fields": {},
    }

    for k, v in flat:
        leaf = k.split(".")[-1].lower()
        kl = k.lower()
        if any(tok in leaf for tok in ["max_slide", "slide_limit", "max_page", "page_limit", "slide_cap", "pages_cap"]):
            n = _extract_int_constraint(v)
            if n is not None:
                constraints["max_slides"] = n
                constraints["raw_constraint_fields"][k] = v
        elif any(tok in leaf for tok in ["min_slide", "min_page"]):
            n = _extract_int_constraint(v)
            if n is not None:
                constraints["min_slides"] = n
                constraints["raw_constraint_fields"][k] = v
        elif leaf in {"slide_count", "slides", "num_slides", "target_slides", "page_count"}:
            if isinstance(v, dict):
                if "max" in v:
                    constraints["max_slides"] = _extract_int_constraint(v["max"])
                if "min" in v:
                    constraints["min_slides"] = _extract_int_constraint(v["min"])
                constraints["raw_constraint_fields"][k] = v
            else:
                n = _extract_int_constraint(v)
                if n is not None:
                    constraints["target_slides"] = n
                    if constraints["max_slides"] is None:
                        constraints["max_slides"] = n
                    constraints["raw_constraint_fields"][k] = v
        elif any(tok in leaf for tok in ["duration", "minutes", "talk_time", "time_limit", "length_min", "slot_min"]):
            if not any(bad in kl for bad in ["timeout", "budget", "execution"]):
                n = _extract_int_constraint(v)
                if n is not None:
                    constraints["duration_minutes"] = n
                    constraints["raw_constraint_fields"][k] = v
        elif any(tok in leaf for tok in ["audience", "listeners", "listener_group", "venue", "setting", "occasion"]):
            if isinstance(v, str) and v.strip():
                constraints["audience"] = v.strip()
                constraints["raw_constraint_fields"][k] = v
        elif leaf in {"language", "lang", "output_language", "deck_language", "presentation_language", "deck_locale", "deck_lang"}:
            if isinstance(v, str) and v.strip():
                constraints["language"] = v.strip()
                constraints["raw_constraint_fields"][k] = v
        elif any(tok in leaf for tok in ["uncertain", "evidence_rule", "source_rule", "grounding", "policy", "rubric", "fidelity"]):
            if isinstance(v, (str, list, dict)):
                constraints["uncertainty_rules"].append({"key": k, "value": v})

    md_hints = _extract_task_md_constraints(task_text)
    if constraints["max_slides"] is None and "max_slides_from_md" in md_hints:
        constraints["max_slides"] = md_hints["max_slides_from_md"]
    if constraints["min_slides"] is None and "min_slides_from_md" in md_hints:
        constraints["min_slides"] = md_hints["min_slides_from_md"]
    if constraints["duration_minutes"] is None and "duration_minutes_from_md" in md_hints:
        constraints["duration_minutes"] = md_hints["duration_minutes_from_md"]
    if constraints["audience"] is None and "audience_from_md" in md_hints:
        constraints["audience"] = md_hints["audience_from_md"]
    if constraints["language"] is None and "language_hint" in md_hints:
        constraints["language"] = md_hints["language_hint"]

    # Build structured task requirements checklist (constraints + task.md narrative points)
    task_requirements: List[Dict[str, Any]] = []
    if constraints.get("audience"):
        task_requirements.append({"req_id": "C01", "category": "audience", "requirement": f"Target audience: {constraints['audience']}"})
    if constraints.get("duration_minutes"):
        task_requirements.append({"req_id": "C02", "category": "duration", "requirement": f"Talk duration: {constraints['duration_minutes']} minutes"})
    if constraints.get("max_slides"):
        task_requirements.append({"req_id": "C03", "category": "slide_limit", "requirement": f"Slide count <= {constraints['max_slides']}"})
    if template_files:
        task_requirements.append({"req_id": "C04", "category": "template", "requirement": f"Preserve template: {Path(template_files[0]['path']).name}"})
    if starting_deck_files:
        task_requirements.append({"req_id": "C05", "category": "starting_deck", "requirement": f"Audit & adapt starting deck: {Path(starting_deck_files[0]['path']).name}"})
    if constraints.get("uncertainty_rules"):
        task_requirements.append({"req_id": "C06", "category": "uncertainty_rules", "requirement": f"Follow {len(constraints['uncertainty_rules'])} source-fidelity/uncertainty rule block(s)"})
    for pt in md_hints.get("required_narrative_points", []):
        task_requirements.append({"req_id": pt["req_id"], "category": "narrative_point", "section": pt["section"], "requirement": pt["requirement"]})

    # Inspect template and starting deck if present
    template_profile_path = None
    template_profile = None
    if template_files:
        tpath = Path(template_files[0]["path"])
        template_profile = inspect_pptx_file(tpath, work_dir, is_template_hint=True)
        template_profile_path = str(work_dir / "template_profile.json")
        write_json(work_dir / "template_profile.json", template_profile)

    starting_deck_profile_path = None
    starting_deck_profile = None
    if starting_deck_files:
        spath = Path(starting_deck_files[0]["path"])
        starting_deck_profile = inspect_pptx_file(spath, work_dir, is_template_hint=False)
        starting_deck_profile_path = str(work_dir / "starting_deck_profile.json")
        write_json(work_dir / "starting_deck_profile.json", starting_deck_profile)

    return {
        "discovered_at": utc_now_iso(),
        "input_dir": str(input_dir),
        "case_id": case_id,
        "case_json_path": str(case_json_path) if case_json_path.is_file() else None,
        "task_md_path": str(task_md_path) if task_md_path.is_file() else None,
        "task_md_excerpt": task_text[:2500],
        "raw_case_json": case_raw,
        "output_contract_key": output_contract_key,
        "output_contract": output_contract,
        "discovered_contract_fields": contract_fields,
        "constraints": constraints,
        "task_requirements": task_requirements,
        "md_hints": md_hints,
        "files": {
            "paper_pdfs": pdf_files,
            "templates": template_files,
            "starting_decks": starting_deck_files,
            "other_materials": other_files,
        },
        "primary_paper_pdf": pdf_files[0]["path"] if pdf_files else None,
        "primary_template_path": (
            template_profile["usable_path"]
            if template_profile and template_profile.get("usable_path")
            else (template_files[0]["path"] if template_files else None)
        ),
        "original_template_path": template_files[0]["path"] if template_files else None,
        "starting_deck_path": starting_deck_files[0]["path"] if starting_deck_files else None,
        "template_profile_path": template_profile_path,
        "starting_deck_profile_path": starting_deck_profile_path,
    }


def write_bootstrap_result(output_dir: Path, case_profile: Dict[str, Any], env_caps: Dict[str, Any]) -> Path:
    """Save an honest early partial result.json before heavy work begins."""
    result_path = output_dir / "result.json"
    if result_path.exists():
        return result_path
    sources = []
    for role, key in [
        ("paper_pdf", "paper_pdfs"),
        ("template", "templates"),
        ("starting_deck", "starting_decks"),
        ("supplemental", "other_materials"),
    ]:
        for item in case_profile["files"].get(key, []):
            sources.append(
                {
                    "path": item["path"],
                    "role": role,
                    "sha256": item.get("sha256"),
                    "pages": None,
                    "notes": "Discovered at Step 0",
                }
            )
    payload: Dict[str, Any] = {
        "case_id": case_profile["case_id"],
        "status": "partial",
        "limits": ["Bootstrap placeholder created during Step 0 before extraction/build completed."],
        "sources": sources,
        "uncertainty": [],
        "change_log": [
            {
                "timestamp": utc_now_iso(),
                "step": "step0_env_and_case",
                "action": "bootstrap_result_json",
                "details": {
                    "pdf_backend": env_caps.get("selected_pdf_backend"),
                    "can_build_pptx": env_caps.get("can_build_pptx"),
                    "can_render_pdf": env_caps.get("can_render_pdf"),
                },
            }
        ],
    }
    for fname in case_profile.get("discovered_contract_fields", {}):
        if fname not in payload:
            payload[fname] = None
    input_dir_p = Path(case_profile["input_dir"]) if case_profile.get("input_dir") else None
    payload = rewrite_paths_to_platform(payload, output_dir=output_dir, input_dir=input_dir_p)
    write_json(result_path, payload)
    return result_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Probe runtime environment and adaptively discover case inputs.")
    parser.add_argument("--input-dir", default=None, help="Input directory (default: $SKILL_INPUT_DIR or /input)")
    parser.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    parser.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    parser.add_argument("--no-bootstrap", action="store_true", help="Do not write initial partial result.json")
    args = parser.parse_args()

    paths = get_runtime_paths(args.input_dir, args.work_dir, args.output_dir)
    paths["work_dir"].mkdir(parents=True, exist_ok=True)
    paths["output_dir"].mkdir(parents=True, exist_ok=True)
    get_budget_status(paths["work_dir"])  # Initialize .budget_start before Step 0 probing

    env_caps = probe_environment()
    write_json(paths["work_dir"] / "env_capabilities.json", env_caps)

    case_profile = discover_case(paths["input_dir"], paths["work_dir"], env_caps)
    write_json(paths["work_dir"] / "case_profile.json", case_profile)

    if not args.no_bootstrap:
        write_bootstrap_result(paths["output_dir"], case_profile, env_caps)

    budget_info = emit_budget_heartbeat(paths["work_dir"], "step0_env_and_case")

    summary = {
        "case_id": case_profile["case_id"],
        "primary_paper_pdf": case_profile["primary_paper_pdf"],
        "original_template_path": case_profile["original_template_path"],
        "starting_deck_path": case_profile["starting_deck_path"],
        "constraints": case_profile["constraints"],
        "task_requirements_count": len(case_profile.get("task_requirements", [])),
        "contract_fields": list(case_profile.get("discovered_contract_fields", {}).keys()),
        "capabilities": {
            "pdf_backend": env_caps["selected_pdf_backend"],
            "can_build_pptx": env_caps["can_build_pptx"],
            "can_render_pdf": env_caps["can_render_pdf"],
            "can_render_png": env_caps["can_render_png"],
            "has_pandoc": env_caps["cli_tools"]["pandoc"]["available"],
            "has_pdffonts": env_caps["cli_tools"]["pdffonts"]["available"],
            "installed_font_count": env_caps["installed_font_count"],
        },
        "budget": budget_info,
        "written": [
            str(paths["work_dir"] / "env_capabilities.json"),
            str(paths["work_dir"] / "case_profile.json"),
        ],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    import json

    sys.exit(main())
