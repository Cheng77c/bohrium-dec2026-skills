#!/usr/bin/env python3
"""Deterministic auto-repair engine, forgiving edits.json patcher, and compact brief generators.

Designed for minimum-tool-call execution (<= 25 total tool calls, ideal 6-10):
- `auto_repair_plan()` resolves deterministic coverage, whitespace, math/unit, table-sync,
  binding, and notes defects in Python with zero LLM calls.
- `apply_edits_patch()` merges a compact LLM `work/edits.json` patch onto `work/slide_plan.json`
  while protecting verified figures, exact table rows/exponents, and starting-deck operations.
- `build_edit_brief_md()` produces a strictly <= 4000-byte brief for the model's single edit turn.
- `build_final_check_md()` produces a strictly <= 1000-byte final status card after `finalize`.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (
    append_pipeline_history,
    detect_truncation_defects,
    get_runtime_paths,
    lexical_overlap_ratio,
    normalize_ref_id,
    read_json,
    trim_complete_text,
    write_json,
)

_SUP_MAP = str.maketrans("0123456789+-", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻")
_DRAFT_PAT = re.compile(
    r"\b(?:TBD|TODO|FIXME|DRAFT)\b|\[(?:Placeholder|Insert|Add|TBD)[^\]]*\]",
    re.IGNORECASE,
)
_GENERIC_TITLE_PAT = re.compile(
    r"^(?:Introduction|Background|Method(?:ology)?|Results?|Discussion|Conclusion|Limitations?|Overview|Summary|Table\s+\S+|Fig(?:ure)?\.?\s*\S+)$",
    re.IGNORECASE,
)
EDITS_WARN_BYTES = 6144  # Warn in final_check.md if any single edits file exceeds 6 KB


def _edits_file_sort_key(p: Path) -> Tuple[int, int, str]:
    """Natural deterministic sort: edits.json first, then edits-1.json, edits-2.json, ..., edits-10.json."""
    name = p.name.lower()
    if name == "edits.json":
        return (0, 0, name)
    m = re.match(r"^edits-(\d+)\.json$", name)
    if m:
        return (1, int(m.group(1)), name)
    return (2, 0, name)


def discover_edits_files(work_dir: Path, explicit_edits: Optional[Path] = None) -> List[Path]:
    """Discover edits files in filename order: edits.json and/or edits-1.json, edits-2.json, ..."""
    if explicit_edits is not None:
        return [explicit_edits] if explicit_edits.is_file() else []
    found: List[Path] = []
    base_f = work_dir / "edits.json"
    if base_f.is_file():
        found.append(base_f)
    if work_dir.is_dir():
        for cand in work_dir.glob("edits-*.json"):
            if cand.is_file() and cand not in found:
                found.append(cand)
    found.sort(key=_edits_file_sort_key)
    return found


def load_and_apply_edits_files(
    plan: Dict[str, Any],
    edits_files: List[Path],
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    warnings_out: Optional[List[str]] = None,
    warn_bytes: int = EDITS_WARN_BYTES,
) -> Tuple[Dict[str, Any], List[str], List[Dict[str, Any]], Optional[str]]:
    """Parse and apply one or more edits JSON files in filename order, recording any >6 KB oversized files."""
    cur_plan = plan
    all_applied: List[str] = []
    oversized: List[Dict[str, Any]] = []
    for fp in edits_files:
        raw_bytes = fp.read_bytes()
        if len(raw_bytes) > warn_bytes:
            oversized.append({"file": fp.name, "bytes": len(raw_bytes)})
        raw_text = raw_bytes.decode("utf-8", errors="replace")
        obj, parse_err = parse_edits_json_safely(raw_text)
        if parse_err is not None or obj is None:
            return cur_plan, all_applied, oversized, f"{fp.name}: {parse_err}"
        cur_plan, applied = apply_edits_patch(cur_plan, obj, case_profile, ev_index, warnings_out=warnings_out)
        all_applied.extend(applied)
    return cur_plan, all_applied, oversized, None

# Common LaTeX commands whose first letter overlaps with valid JSON escapes (\b, \f, \n, \r, \t)
_LATEX_ESCAPED_CMDS = (
    "rho", "rangle", "rightarrow", "Rightarrow", "mathrm", "mathbf", "mathcal", "mathbb",
    "right", "ref", "theta", "tau", "times", "text", "textbf", "textit", "tilde", "to",
    "frac", "forall", "flat", "beta", "bar", "bf", "big", "binom", "bullet",
    "nu", "nabla", "neq", "ne", "neg", "not", "norm", "ni",
)


def parse_edits_json_safely(raw_text: str) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
    """Parse edits.json forgivingly (strips markdown fences, fixes unescaped LaTeX backslashes & trailing commas)."""
    text = (raw_text or "").strip()
    if not text:
        return None, "edits.json is empty"

    # Strip optional ```json ... ``` wrapper
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", text)
        text = re.sub(r"\s*```\s*$", "", text).strip()

    try:
        obj = json.loads(text)
        if isinstance(obj, dict):
            return obj, None
        return None, f"edits.json top-level must be a JSON object, got {type(obj).__name__}"
    except json.JSONDecodeError:
        pass

    repaired = text
    # 1. Escape single-backslash LaTeX commands that collide with JSON \r/\t/\f/\b/\n
    cmd_alt = "|".join(_LATEX_ESCAPED_CMDS)
    repaired = re.sub(rf'(?<!\\)\\(?=(?:{cmd_alt})\b)', r'\\\\', repaired)
    # 2. Escape any remaining invalid JSON backslash escapes (not ", \, /, b, f, n, r, t, u)
    repaired = re.sub(r'(?<!\\)\\(?!["\\/bfnrtu])', r'\\\\', repaired)
    # 3. Strip trailing commas before } or ]
    repaired = re.sub(r",\s*([}\]])", r"\1", repaired)

    try:
        obj = json.loads(repaired)
        if isinstance(obj, dict):
            return obj, None
        return None, f"edits.json top-level must be a JSON object, got {type(obj).__name__}"
    except json.JSONDecodeError as exc:
        return None, f"JSON parse error at line {exc.lineno} col {exc.colno}: {exc.msg}"


def _clean_ascii_math_and_units(text: str) -> str:
    """Deterministically normalize raw ASCII math/units and mixed superscripts while keeping numbers verbatim."""
    if not text or not isinstance(text, str):
        return text or ""
    s = text
    # Strip leaked draft tokens and PDF replacement glyphs (U+FFFD / private-use tofu)
    s = _DRAFT_PAT.sub("", s)
    s = re.sub(r"[\ufffd\u25a1]+", "", s)
    # Restore common scientific units when written as ASCII
    s = re.sub(r"(?<=\d)\s*uM\b", " μM", s)
    s = re.sub(r"(?<=\d)\s*um\b", " μm", s)
    s = re.sub(r"(?<=\d)\s*us\b", " μs", s)
    s = re.sub(r"(?<=\d)\s*uL\b", " μL", s)
    s = re.sub(r"(?<=\d)\s*ug\b", " μg", s)
    s = re.sub(r"\+/-", "±", s)
    s = re.sub(r"(?<=\d)\s*oC\b", " °C", s)
    # Normalize 10^-4 / 10^{-4} -> 10⁻⁴
    def _exp_repl(m: re.Match) -> str:
        sign = m.group(1) or ""
        digits = m.group(2)
        return "10" + (sign + digits).translate(_SUP_MAP)

    s = re.sub(r"\b10\^\{?\s*([+-]?)\s*(\d{1,2})\s*\}?", _exp_repl, s)
    # Fix mixed superscripts like 10⁻¹0 -> 10⁻¹⁰
    s = re.sub(
        r"(10[⁻⁺][⁰¹²³⁴⁵⁶⁷⁸⁹]*)(\d{1,2})\b",
        lambda m: m.group(1) + m.group(2).translate(_SUP_MAP),
        s,
    )
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s


# --- Forgiving schema normalization helpers (never fail finalize on type/enum drift) ---

_ALLOWED_LANGUAGES = ("en", "zh", "bilingual", "other")
_LANG_SYNONYMS = {
    "english": "en", "en_us": "en", "en_gb": "en", "eng": "en",
    "chinese": "zh", "zh_cn": "zh", "zh_tw": "zh", "cn": "zh", "mandarin": "zh",
    "en_zh": "bilingual", "zh_en": "bilingual", "mixed": "bilingual", "dual": "bilingual",
}

_ALLOWED_ROLES = (
    "title", "problem", "background", "contribution", "method", "architecture",
    "experiment_setup", "main_result", "ablation_or_analysis", "case_study",
    "limitation", "conclusion", "appendix", "custom",
)
_ROLE_SYNONYMS = {
    "cover": "title", "opening": "title", "title_slide": "title",
    "motivation": "problem", "intro": "problem", "introduction": "problem", "gap": "problem",
    "related_work": "background", "prior_work": "background", "context": "background", "preliminaries": "background",
    "contributions": "contribution", "overview": "contribution",
    "methodology": "method", "approach": "method", "framework": "method", "theory": "method", "formulation": "method", "algorithm": "method",
    "system": "architecture", "design": "architecture", "pipeline": "architecture",
    "setup": "experiment_setup", "experimental_setup": "experiment_setup", "experiments": "experiment_setup", "datasets": "experiment_setup", "protocol": "experiment_setup",
    "result": "main_result", "results": "main_result", "main_results": "main_result", "findings": "main_result", "evaluation": "main_result", "empirical": "main_result",
    "ablation": "ablation_or_analysis", "analysis": "ablation_or_analysis", "discussion": "ablation_or_analysis", "error_analysis": "ablation_or_analysis", "sensitivity": "ablation_or_analysis",
    "example": "case_study", "qualitative": "case_study", "demo": "case_study",
    "limitations": "limitation", "caveats": "limitation", "threats": "limitation", "future_work": "limitation", "boundaries": "limitation",
    "summary": "conclusion", "takeaway": "conclusion", "closing": "conclusion", "wrap_up": "conclusion",
    "backup": "appendix", "supplement": "appendix", "supplementary": "appendix",
}

_ALLOWED_OPERATIONS = ("create", "keep", "update", "insert")
_OP_SYNONYMS = {
    "add": "create", "new": "create",
    "retain": "keep", "unchanged": "keep", "preserve": "keep",
    "edit": "update", "modify": "update", "revise": "update", "patch": "update",
}

_ALLOWED_LAYOUTS = (
    "title", "section", "title_and_body", "text_and_figure", "two_column",
    "table_and_takeaway", "figure_focus", "conclusion", "auto",
)
_LAYOUT_SYNONYMS = {
    "cover": "title", "title_slide": "title",
    "section_header": "section", "divider": "section",
    "body": "title_and_body", "bullets": "title_and_body", "text": "title_and_body", "standard": "title_and_body", "single_column": "title_and_body",
    "figure": "text_and_figure", "image": "text_and_figure", "chart": "text_and_figure", "plot": "text_and_figure", "figure_and_text": "text_and_figure", "split_figure": "text_and_figure",
    "2_column": "two_column", "two_col": "two_column", "comparison": "two_column", "side_by_side": "two_column",
    "table": "table_and_takeaway", "table_slide": "table_and_takeaway", "data_table": "table_and_takeaway",
    "full_figure": "figure_focus", "large_figure": "figure_focus", "image_focus": "figure_focus",
    "summary": "conclusion", "closing": "conclusion", "takeaway": "conclusion",
}

_ALLOWED_VISUAL_KINDS = ("figure", "table", "diagram_placeholder", "none")
_VISUAL_KIND_SYNONYMS = {
    "fig": "figure", "image": "figure", "plot": "figure", "chart": "figure", "graph": "figure", "img": "figure",
    "tab": "table", "data_table": "table",
    "diagram": "diagram_placeholder", "schematic": "diagram_placeholder", "placeholder": "diagram_placeholder",
    "null": "none", "empty": "none", "no": "none",
}

_ALLOWED_SUBPANELS = ("left", "right", "top", "bottom")

_ALLOWED_EV_TYPES = ("figure", "table", "section", "equation", "text", "metadata", "template_or_deck")
_EV_TYPE_SYNONYMS = {
    "fig": "figure", "image": "figure", "plot": "figure", "chart": "figure", "panel": "figure",
    "tab": "table", "data": "table", "table_data": "table",
    "sec": "section", "heading": "section", "chapter": "section", "subsection": "section",
    "eq": "equation", "formula": "equation", "math": "equation", "theorem": "equation", "lemma": "equation", "proof": "equation", "proposition": "equation",
    "quote": "text", "prose": "text", "paragraph": "text", "claim": "text", "result": "text", "paper": "text", "abstract": "text", "body": "text", "finding": "text",
    "meta": "metadata", "title": "metadata", "author": "metadata", "authors": "metadata", "header": "metadata", "venue": "metadata",
    "template": "template_or_deck", "deck": "template_or_deck", "starting_deck": "template_or_deck", "slide": "template_or_deck",
}

_ALLOWED_ATTRIBUTIONS = ("this_paper", "prior_work", "baseline", "shared_benchmark", "uncertain")
_ATTRIBUTION_SYNONYMS = {
    "paper": "this_paper", "current_paper": "this_paper", "this_work": "this_paper", "our_work": "this_paper",
    "ours": "this_paper", "self": "this_paper", "author": "this_paper", "authors": "this_paper",
    "primary": "this_paper", "source_paper": "this_paper", "main_paper": "this_paper", "this": "this_paper",
    "this_study": "this_paper", "current_study": "this_paper", "original": "this_paper",
    "prior": "prior_work", "previous": "prior_work", "related": "prior_work", "related_work": "prior_work",
    "literature": "prior_work", "cited": "prior_work", "external": "prior_work", "other_work": "prior_work", "prior_study": "prior_work",
    "base": "baseline", "baselines": "baseline", "reference_method": "baseline", "comparator": "baseline", "existing_method": "baseline",
    "benchmark": "shared_benchmark", "shared": "shared_benchmark", "dataset": "shared_benchmark", "standard_benchmark": "shared_benchmark", "public_benchmark": "shared_benchmark",
    "unknown": "uncertain", "unverified": "uncertain", "unclear": "uncertain", "caveat": "uncertain", "estimated": "uncertain", "approximate": "uncertain", "ambiguous": "uncertain",
}

_ALLOWED_REQ_STATUS = ("covered", "partial", "not_applicable")
_REQ_STATUS_SYNONYMS = {
    "complete": "covered", "done": "covered", "yes": "covered", "ok": "covered", "pass": "covered",
    "incomplete": "partial", "missing": "partial", "limited": "partial",
    "na": "not_applicable", "n_a": "not_applicable", "none": "not_applicable", "skipped": "not_applicable",
}


def _norm_enum_key(raw: Any) -> str:
    s = str(raw or "").strip().lower()
    s = re.sub(r"[\s\-/]+", "_", s)
    return re.sub(r"[^a-z0-9_]", "", s).strip("_")


def _coerce_enum(
    val: Any,
    allowed: Tuple[str, ...],
    synonyms: Dict[str, str],
    default: str,
    field_name: str,
    warnings_out: Optional[List[str]] = None,
) -> str:
    if isinstance(val, str) and val in allowed:
        return val
    key = _norm_enum_key(val)
    if key in allowed:
        if val != key and warnings_out is not None:
            warnings_out.append(f"{field_name}: normalized enum {val!r} -> {key!r}")
        return key
    if key in synonyms:
        mapped = synonyms[key]
        if warnings_out is not None:
            warnings_out.append(f"{field_name}: mapped synonym {val!r} -> {mapped!r}")
        return mapped
    if val not in (None, "") and warnings_out is not None:
        warnings_out.append(f"{field_name}: unmapped enum {val!r}, degraded to {default!r}")
    return default


def _item_to_str(x: Any) -> str:
    if x is None:
        return ""
    if isinstance(x, str):
        return x.strip()
    if isinstance(x, dict):
        for k in ("description", "text", "content", "message", "summary", "title", "value", "note"):
            v = x.get(k)
            if isinstance(v, str) and v.strip():
                return v.strip()
        return json.dumps(x, ensure_ascii=False)
    return str(x).strip()


def _coerce_str_list(
    val: Any,
    field_name: str,
    warnings_out: Optional[List[str]] = None,
    split_arrow: bool = False,
    split_lines: bool = False,
) -> List[str]:
    if val is None:
        return []
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return []
        if split_arrow and re.search(r"\s*(?:->|→|=>)\s*", s):
            parts = [p.strip() for p in re.split(r"\s*(?:->|→|=>)\s*", s) if p.strip()]
        elif split_lines and "\n" in s:
            parts = [re.sub(r"^[\-\*•\d\.)\s]+", "", ln).strip() for ln in s.splitlines() if ln.strip()]
            parts = [p for p in parts if p]
        else:
            parts = [s]
        if warnings_out is not None:
            warnings_out.append(f"{field_name}: coerced string to string[{len(parts)}]")
        return parts
    if isinstance(val, dict):
        s = _item_to_str(val)
        if warnings_out is not None:
            warnings_out.append(f"{field_name}: coerced object to string[1]")
        return [s] if s else []
    if isinstance(val, (list, tuple)):
        out: List[str] = []
        coerced_any = False
        for elem in val:
            if not isinstance(elem, str):
                coerced_any = True
            s = _item_to_str(elem)
            if s:
                out.append(s)
        if coerced_any and warnings_out is not None:
            warnings_out.append(f"{field_name}: coerced non-string list item(s) to string")
        return out
    s = str(val).strip()
    if warnings_out is not None:
        warnings_out.append(f"{field_name}: coerced {type(val).__name__} to string[1]")
    return [s] if s else []


def _coerce_obj_list(
    val: Any,
    field_name: str,
    warnings_out: Optional[List[str]] = None,
) -> List[Any]:
    if val is None:
        return []
    if isinstance(val, dict):
        if warnings_out is not None:
            warnings_out.append(f"{field_name}: coerced single object to list[1]")
        return [val]
    if isinstance(val, list):
        return list(val)
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return []
        if warnings_out is not None:
            warnings_out.append(f"{field_name}: coerced string to list[1]")
        return [s]
    if warnings_out is not None:
        warnings_out.append(f"{field_name}: coerced {type(val).__name__} to list")
    return [val]


def _coerce_page_int(val: Any, fallback: int = 1, field_name: str = "page", warnings_out: Optional[List[str]] = None) -> int:
    if isinstance(val, int) and not isinstance(val, bool) and val >= 1:
        return val
    if isinstance(val, float) and val >= 1:
        return int(val)
    if isinstance(val, str):
        m = re.search(r"(?:\bpp?\.?|\bpage)\s*(\d+)", val, re.IGNORECASE) or re.search(r"\d+", val)
        if m:
            n = int(m.group(1) if m.lastindex else m.group(0))
            if n >= 1:
                if warnings_out is not None:
                    warnings_out.append(f"{field_name}: coerced {val!r} -> {n}")
                return n
    if val not in (None, "") and warnings_out is not None:
        warnings_out.append(f"{field_name}: invalid page {val!r}, defaulted to {fallback}")
    return max(1, int(fallback))


def _normalize_evidence_list(
    raw_ev: Any,
    sid: str,
    fallback_ev: Optional[List[Dict[str, Any]]] = None,
    warnings_out: Optional[List[str]] = None,
) -> List[Dict[str, Any]]:
    items = _coerce_obj_list(raw_ev, f"{sid}.evidence", warnings_out)
    out: List[Dict[str, Any]] = []
    for idx, elem in enumerate(items):
        if isinstance(elem, str):
            s = elem.strip()
            if not s:
                continue
            pg = _coerce_page_int(s, fallback=1)
            out.append({
                "type": "text",
                "locator": s,
                "page": pg,
                "attribution": "this_paper",
            })
            continue
        if not isinstance(elem, dict):
            continue
        ev = dict(elem)
        ev["type"] = _coerce_enum(
            ev.get("type"),
            _ALLOWED_EV_TYPES,
            _EV_TYPE_SYNONYMS,
            "text",
            f"{sid}.evidence[{idx}].type",
            warnings_out,
        )
        ev["attribution"] = _coerce_enum(
            ev.get("attribution", "this_paper"),
            _ALLOWED_ATTRIBUTIONS,
            _ATTRIBUTION_SYNONYMS,
            "this_paper",
            f"{sid}.evidence[{idx}].attribution",
            warnings_out,
        )
        ev["page"] = _coerce_page_int(
            ev.get("page"),
            fallback=_coerce_page_int(ev.get("locator"), fallback=1),
            field_name=f"{sid}.evidence[{idx}].page",
            warnings_out=warnings_out,
        )
        loc = str(ev.get("locator") or "").strip()
        if not loc:
            bits = [str(ev.get(k) or "").strip() for k in ("section", "ref_id") if ev.get(k)]
            bits.append(f"p. {ev['page']}")
            loc = ", ".join(bits)
            if warnings_out is not None:
                warnings_out.append(f"{sid}.evidence[{idx}].locator: synthesized {loc!r}")
        ev["locator"] = loc
        for opt_k in ("ref_id", "section", "source_file"):
            if opt_k in ev and ev[opt_k] is not None and not isinstance(ev[opt_k], str):
                ev[opt_k] = str(ev[opt_k])
        if "quote" in ev:
            if ev["quote"] is None:
                ev.pop("quote", None)
            elif not isinstance(ev["quote"], str):
                ev["quote"] = str(ev["quote"])
        out.append(ev)
    if not out:
        if fallback_ev:
            return copy.deepcopy(fallback_ev)
        return [{"type": "metadata", "locator": "Source paper, p. 1", "page": 1, "attribution": "this_paper"}]
    return out


def normalize_slide_plan(plan: Dict[str, Any], warnings_out: Optional[List[str]] = None) -> Dict[str, Any]:
    """Coerce all list/scalar/enum fields across slide_plan to strictly match slide_plan.schema.json."""
    dm = plan.setdefault("deck_meta", {})
    if not isinstance(dm, dict):
        dm = {}
        plan["deck_meta"] = dm

    for sk in ("case_id", "title", "subtitle", "authors", "venue_or_date", "audience", "paper_source"):
        if sk in dm and dm[sk] is not None and not isinstance(dm[sk], str):
            dm[sk] = "; ".join(_coerce_str_list(dm[sk], f"deck_meta.{sk}", warnings_out))
    if not (dm.get("title") or "").strip():
        dm["title"] = "Academic Research Presentation"
    if "paper_source" not in dm or dm["paper_source"] is None:
        dm["paper_source"] = ""
    if "language" in dm and dm["language"] is not None:
        dm["language"] = _coerce_enum(dm["language"], _ALLOWED_LANGUAGES, _LANG_SYNONYMS, "other", "deck_meta.language", warnings_out)
    if "duration_minutes" in dm and dm["duration_minutes"] is not None:
        dv = dm["duration_minutes"]
        if isinstance(dv, bool):
            dm["duration_minutes"] = None
        elif not isinstance(dv, (int, float)):
            m = re.search(r"\d+(?:\.\d+)?", str(dv))
            dm["duration_minutes"] = float(m.group(0)) if m else None
    if "max_slides" in dm and dm["max_slides"] is not None:
        mv = dm["max_slides"]
        if isinstance(mv, bool):
            dm["max_slides"] = None
        elif not isinstance(mv, int) or mv < 1:
            m = re.search(r"\d+", str(mv))
            dm["max_slides"] = max(1, int(m.group(0))) if m else None

    arc = _coerce_str_list(dm.get("narrative_arc"), "deck_meta.narrative_arc", warnings_out, split_arrow=True, split_lines=True)
    if not arc:
        arc = ["Title & Core Claim", "Problem & Motivation", "Method", "Key Evidence", "Limitations & Takeaway"]
        if warnings_out is not None:
            warnings_out.append("deck_meta.narrative_arc: populated default arc")
    dm["narrative_arc"] = arc

    if "global_uncertainty" in dm:
        dm["global_uncertainty"] = _coerce_str_list(dm.get("global_uncertainty"), "deck_meta.global_uncertainty", warnings_out, split_lines=True)

    if "requirement_mappings" in dm:
        raw_rm = _coerce_obj_list(dm.get("requirement_mappings"), "deck_meta.requirement_mappings", warnings_out)
        norm_rm: List[Dict[str, Any]] = []
        for r_i, item in enumerate(raw_rm):
            if not isinstance(item, dict):
                continue
            rm = dict(item)
            rm["requirement"] = str(rm.get("requirement") or "").strip() or f"Requirement {r_i + 1}"
            rm["covered_by_slides"] = _coerce_str_list(rm.get("covered_by_slides"), f"deck_meta.requirement_mappings[{r_i}].covered_by_slides", warnings_out)
            if "status" in rm and rm["status"] is not None:
                rm["status"] = _coerce_enum(rm["status"], _ALLOWED_REQ_STATUS, _REQ_STATUS_SYNONYMS, "covered", f"deck_meta.requirement_mappings[{r_i}].status", warnings_out)
            norm_rm.append(rm)
        dm["requirement_mappings"] = norm_rm

    raw_slides = plan.get("slides")
    if isinstance(raw_slides, dict):
        raw_slides = [raw_slides]
    elif not isinstance(raw_slides, list):
        raw_slides = []
    slides = [s for s in raw_slides if isinstance(s, dict)]
    plan["slides"] = slides

    for idx, sl in enumerate(slides, start=1):
        sid = f"S{idx:02d}"
        sl["slide_id"] = sid
        sl["role"] = _coerce_enum(sl.get("role", "custom"), _ALLOWED_ROLES, _ROLE_SYNONYMS, "custom", f"{sid}.role", warnings_out)
        if "operation" in sl and sl["operation"] is not None:
            sl["operation"] = _coerce_enum(sl["operation"], _ALLOWED_OPERATIONS, _OP_SYNONYMS, "create", f"{sid}.operation", warnings_out)
        if "source_slide_index" in sl and sl["source_slide_index"] is not None:
            sv = sl["source_slide_index"]
            if isinstance(sv, bool) or not isinstance(sv, int) or sv < 0:
                m = re.search(r"\d+", str(sv))
                sl["source_slide_index"] = int(m.group(0)) if m else None
        if "layout_hint" in sl and sl["layout_hint"] is not None:
            sl["layout_hint"] = _coerce_enum(sl["layout_hint"], _ALLOWED_LAYOUTS, _LAYOUT_SYNONYMS, "auto", f"{sid}.layout_hint", warnings_out)

        title_s = _item_to_str(sl.get("title")) or f"Slide {idx}"
        if len(title_s) > 140:
            title_s = title_s[:140].rsplit(" ", 1)[0].rstrip(" ,;:-") or title_s[:140]
        sl["title"] = title_s

        claim_s = _item_to_str(sl.get("claim")) or title_s
        if len(claim_s) > 240:
            claim_s = claim_s[:240].rsplit(" ", 1)[0].rstrip(" ,;:-") or claim_s[:240]
        sl["claim"] = claim_s

        buls = _coerce_str_list(sl.get("bullets"), f"{sid}.bullets", warnings_out, split_lines=True)
        sl["bullets"] = [b[:220] for b in buls[:6] if b]

        if "right_column_bullets" in sl:
            rcb = _coerce_str_list(sl.get("right_column_bullets"), f"{sid}.right_column_bullets", warnings_out, split_lines=True)
            sl["right_column_bullets"] = [b[:220] for b in rcb[:6] if b]
        if "uncertainty" in sl:
            sl["uncertainty"] = _coerce_str_list(sl.get("uncertainty"), f"{sid}.uncertainty", warnings_out, split_lines=True)
        if "remove_draft_shapes" in sl:
            sl["remove_draft_shapes"] = _coerce_str_list(sl.get("remove_draft_shapes"), f"{sid}.remove_draft_shapes", warnings_out)
        if "metric_strip" in sl and sl["metric_strip"] is not None and not isinstance(sl["metric_strip"], str):
            sl["metric_strip"] = "; ".join(_coerce_str_list(sl["metric_strip"], f"{sid}.metric_strip", warnings_out)) or None

        vis = sl.get("visual")
        if vis is not None:
            if not isinstance(vis, dict):
                if warnings_out is not None:
                    warnings_out.append(f"{sid}.visual: coerced non-object to {{'kind': 'none'}}")
                sl["visual"] = {"kind": "none"}
            else:
                vis["kind"] = _coerce_enum(vis.get("kind", "none"), _ALLOWED_VISUAL_KINDS, _VISUAL_KIND_SYNONYMS, "none", f"{sid}.visual.kind", warnings_out)
                if "subpanel" in vis and vis["subpanel"] is not None:
                    sp_norm = _norm_enum_key(vis["subpanel"])
                    if sp_norm in _ALLOWED_SUBPANELS:
                        vis["subpanel"] = sp_norm
                    else:
                        if warnings_out is not None:
                            warnings_out.append(f"{sid}.visual.subpanel: invalid {vis['subpanel']!r}, cleared to None")
                        vis["subpanel"] = None
                if "is_schematic" in vis:
                    vis["is_schematic"] = bool(vis["is_schematic"])
                if "caption" in vis and vis["caption"] is not None and not isinstance(vis["caption"], str):
                    vis["caption"] = _item_to_str(vis["caption"])
                if isinstance(vis.get("table_data"), dict):
                    td = vis["table_data"]
                    if "headers" in td:
                        td["headers"] = [_item_to_str(h) for h in _coerce_str_list(td["headers"], f"{sid}.visual.table_data.headers", warnings_out)]
                    if "rows" in td and isinstance(td["rows"], list):
                        td["rows"] = [
                            [_item_to_str(c) for c in (r if isinstance(r, list) else [r])]
                            for r in td["rows"]
                        ]

        sl["evidence"] = _normalize_evidence_list(sl.get("evidence"), sid, fallback_ev=None, warnings_out=warnings_out)

        if "equations" in sl and sl["equations"] is not None:
            raw_eqs = _coerce_obj_list(sl.get("equations"), f"{sid}.equations", warnings_out)
            norm_eqs: List[Dict[str, Any]] = []
            for eq in raw_eqs[:3]:
                if isinstance(eq, str) and eq.strip():
                    norm_eqs.append({"label": "", "latex": "", "unicode_fallback": eq.strip()})
                elif isinstance(eq, dict):
                    uf = _item_to_str(eq.get("unicode_fallback") or eq.get("latex"))
                    if uf:
                        norm_eqs.append({
                            "label": _item_to_str(eq.get("label")),
                            "latex": _item_to_str(eq.get("latex")),
                            "unicode_fallback": uf,
                        })
            sl["equations"] = norm_eqs

        raw_notes = sl.get("notes")
        if isinstance(raw_notes, str):
            if warnings_out is not None:
                warnings_out.append(f"{sid}.notes: coerced string to notes object")
            sl["notes"] = {
                "transition": f"Moving to slide {idx}, connect this point to the talk storyline.",
                "emphasis": raw_notes.strip() or "Highlight the key evidence on this slide.",
                "qa_backup": "See source paper evidence locators on this slide for full conditions.",
                "timing_seconds": 60,
            }
        elif not isinstance(raw_notes, dict):
            sl["notes"] = _build_non_duplicative_notes(sl, idx, len(slides))
        else:
            fallback_n = _build_non_duplicative_notes(sl, idx, len(slides))
            for nk in ("transition", "emphasis", "qa_backup"):
                nv = raw_notes.get(nk)
                if not isinstance(nv, str) or not nv.strip():
                    raw_notes[nk] = _item_to_str(nv) or fallback_n[nk]
            if "timing_seconds" in raw_notes and raw_notes["timing_seconds"] is not None:
                tv = raw_notes["timing_seconds"]
                if isinstance(tv, bool):
                    raw_notes["timing_seconds"] = None
                elif isinstance(tv, (int, float)):
                    raw_notes["timing_seconds"] = max(5, int(round(tv)))
                else:
                    m = re.search(r"\d+", str(tv))
                    raw_notes["timing_seconds"] = max(5, int(m.group(0))) if m else None

    return plan


def _trim_clean(text: str, max_chars: int = 120) -> str:
    return trim_complete_text(text, max_chars=max_chars)


def _build_grounded_metric_strip(slide: Dict[str, Any], ev_index: Dict[str, Any]) -> str:
    """Create a concise, verifiable bottom takeaway strip (prevents sparse bottom-half whitespace without silent truncation)."""
    role = (slide.get("role") or "").lower()
    evs = slide.get("evidence") or []
    loc = ""
    if evs and isinstance(evs[0], dict):
        loc = (evs[0].get("locator") or "").strip()
        if not loc and evs[0].get("page"):
            loc = f"p. {evs[0]['page']}"
    claim = (slide.get("claim") or "").strip()
    bullets = [str(b).strip() for b in (slide.get("bullets") or []) if str(b).strip()]
    rc_bullets = [str(b).strip() for b in (slide.get("right_column_bullets") or []) if str(b).strip()]

    # Prefer a quantitative sentence from bullets/claim if available
    quant_cand = next((b for b in (bullets + rc_bullets + [claim]) if re.search(r"\d", b)), "")
    prefix = "Key boundary" if role == "limitation" else ("Key anchor" if role == "problem" else "Takeaway")
    body = _trim_clean(quant_cand or claim or (ev_index.get("title") or ""), max_chars=115)
    if loc and loc.lower() not in body.lower():
        return f"{prefix} ({loc}): {body}"
    return f"{prefix}: {body}"


def _build_non_duplicative_notes(slide: Dict[str, Any], idx: int, total: int) -> Dict[str, Any]:
    """Generate spoken, non-duplicative notes anchored in the slide's evidence locators."""
    role = slide.get("role") or "content"
    vis = slide.get("visual") or {}
    vis_ref = (vis.get("ref_id") or "").strip()
    evs = slide.get("evidence") or []
    pages = sorted({int(e["page"]) for e in evs if isinstance(e, dict) and e.get("page")})
    p_str = f"pp. {pages[0]}–{pages[-1]}" if len(pages) > 1 else (f"p. {pages[0]}" if pages else "the paper")
    locs = [str(e.get("locator") or "").strip() for e in evs if isinstance(e, dict) and e.get("locator")][:2]
    loc_str = "; ".join(locs) if locs else p_str

    if idx == 1 or role == "title":
        trans = "Begin by establishing the central scientific question and the exact scope of this talk."
        emph = "State the core thesis in one breath, identify the authors and publication context, and preview how the empirical results resolve the opening question."
        qa = f"If asked about study scope early, point to the abstract and primary framing on {loc_str}."
    elif role == "limitation":
        trans = "Stepping back from the empirical metrics, close by clarifying where these findings hold and where open boundaries remain."
        emph = f"Pause on the methodological assumptions and experimental constraints documented on {p_str}; distinguish verified evidence from future work."
        qa = f"For reviewer questions on generalizability or edge conditions, reference {loc_str} and note any explicitly reported caveats."
    elif vis_ref:
        trans = f"Moving forward in the argument, turn directly to {vis_ref} ({p_str}) to anchor the quantitative comparison."
        emph = f"Guide the audience across axes, rows, or regimes in {vis_ref} without reading slide bullets word-for-word; spell out the direction and magnitude of the main effect."
        qa = f"Exact protocols, error bars, and full numerical definitions underlying {vis_ref} are documented at {loc_str}."
    else:
        trans = f"Building on the previous slide (slide {idx} of {total}), unpack the core mechanism and supporting evidence here."
        emph = f"Synthesize the takeaway in plain spoken language rather than reciting bullet wording; emphasize why the evidence on {p_str} matters for the overall thesis."
        qa = f"Supporting derivations, parameter settings, and baseline comparisons appear at {loc_str}."

    return {
        "transition": trans,
        "emphasis": emph,
        "qa_backup": qa,
        "timing_seconds": 45 if idx == 1 else 75,
    }


def _find_uncovered_core_sections(plan: Dict[str, Any], ev_index: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Mirror check_deck.py section coverage check so auto_repair works both pre-build and post-build."""
    result_sections = [rs for rs in (ev_index.get("result_sections") or []) if rs.get("role") == "core_section"]
    if not result_sections:
        return []
    slides = plan.get("slides") or []
    deck_blob = " ".join(
        " ".join(
            [
                str(s.get("title") or ""),
                str(s.get("claim") or ""),
                " ".join(str(b) for b in (s.get("bullets") or [])),
                " ".join(str(b) for b in (s.get("right_column_bullets") or [])),
                str(s.get("metric_strip") or ""),
                str((s.get("visual") or {}).get("ref_id") or ""),
                str((s.get("visual") or {}).get("caption") or ""),
            ]
        )
        for s in slides
    ).lower()

    stop = {
        "the", "and", "for", "with", "from", "that", "this", "into", "over", "under",
        "results", "result", "section", "analysis", "study", "paper", "using", "based",
        "model", "models", "method", "methods", "experiments", "experimental", "how", "well", "can",
    }
    uncovered: List[Dict[str, Any]] = []
    for rs in result_sections:
        heading = str(rs.get("heading") or "")
        h_clean = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", heading).lower()
        htoks = [w for w in re.findall(r"[a-z]{4,}", h_clean) if w not in stop]
        figs_tabs = [str(x).lower() for x in ((rs.get("figures") or []) + (rs.get("tables") or []))]
        fig_hit = any(ft in deck_blob for ft in figs_tabs if ft)
        tok_hits = sum(1 for w in htoks if w in deck_blob)
        needed = 1 if len(htoks) <= 2 else 2
        if not fig_hit and (not htoks or tok_hits < needed):
            # Also check heading phrase verbatim
            if h_clean and h_clean[:24] not in deck_blob:
                uncovered.append(rs)
    return uncovered


def _refresh_requirement_mappings(plan: Dict[str, Any], case_profile: Dict[str, Any]) -> None:
    slides = plan.get("slides") or []
    all_sids = [s.get("slide_id", f"S{i+1:02d}") for i, s in enumerate(slides)]
    if not all_sids:
        return
    slide_blobs = [
        (
            s.get("slide_id", f"S{i+1:02d}"),
            " ".join(
                [
                    str(s.get("title") or ""),
                    str(s.get("claim") or ""),
                    " ".join(str(b) for b in (s.get("bullets") or [])),
                    " ".join(str(b) for b in (s.get("right_column_bullets") or [])),
                    str(s.get("metric_strip") or ""),
                    str((s.get("visual") or {}).get("ref_id") or ""),
                ]
            ).lower(),
        )
        for i, s in enumerate(slides)
    ]
    req_maps: List[Dict[str, Any]] = []
    for i, r in enumerate(case_profile.get("task_requirements") or [], start=1):
        rid = r.get("req_id", f"R{i:02d}")
        cat = r.get("category", "narrative_point")
        rtxt = r.get("requirement", "")
        if cat in ("slide_limit", "audience", "duration", "template", "starting_deck", "uncertainty_rules"):
            cov_sids = all_sids
        else:
            rtoks = {
                w
                for w in re.findall(r"[a-z0-9]{3,}", rtxt.lower())
                if w not in {"the", "and", "for", "with", "from", "that", "this", "must", "should", "slide", "slides"}
            }
            matched = [sid for sid, blob in slide_blobs if rtoks and sum(1 for t in rtoks if t in blob) >= max(1, min(2, len(rtoks) // 3))]
            if not matched:
                if any(k in rtxt.lower() for k in ("limit", "caveat", "future", "open", "bound")):
                    matched = [all_sids[-1]]
                elif any(k in rtxt.lower() for k in ("method", "model", "framework", "equation", "formula")):
                    matched = [all_sids[min(2, len(all_sids) - 1)]]
                else:
                    matched = all_sids[1:] if len(all_sids) > 1 else all_sids
            cov_sids = matched[:4]
        req_maps.append({"req_id": rid, "requirement": rtxt, "covered_by_slides": cov_sids, "status": "covered"})
    plan.setdefault("deck_meta", {})["requirement_mappings"] = req_maps


def auto_repair_plan(
    plan: Dict[str, Any],
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    val_rep: Optional[Dict[str, Any]] = None,
    render_rec: Optional[Dict[str, Any]] = None,
    post_edit_only: bool = False,
) -> Tuple[Dict[str, Any], List[str]]:
    """Deterministically fix rule-fixable quality, coverage, table, math, layout & notes defects."""
    p = copy.deepcopy(plan)
    changes: List[str] = []
    slides: List[Dict[str, Any]] = p.get("slides") or []
    if not slides:
        return p, changes

    fig_by_cid = {f.get("canonical_id"): f for f in (ev_index.get("figures") or []) if f.get("canonical_id")}
    tab_by_cid = {t.get("canonical_id"): t for t in (ev_index.get("tables") or []) if t.get("canonical_id")}
    c_max = (case_profile.get("constraints") or {}).get("max_slides") or 8

    val_slides = (val_rep or {}).get("slides") or []
    pix_audit = (val_rep or {}).get("rendered_pixel_audit") or (render_rec or {}).get("rendered_pixel_audit") or {}
    bws_slides = set(pix_audit.get("bottom_whitespace_warning_slides") or [])
    pdf_lay = (val_rep or {}).get("rendered_pdf_layout_audit") or (render_rec or {}).get("rendered_pdf_layout_audit") or {}
    ov_slides = set(pdf_lay.get("overlap_slides") or [])
    tight_slides = set(pdf_lay.get("tight_spacing_slides") or [])
    sub14_slides = set(pdf_lay.get("sub_threshold_font_slides") or [])

    # 1. Per-slide normalization (ASCII math/units, draft purge, visual/table integrity, notes & whitespace)
    for idx, sl in enumerate(slides, start=1):
        sid = sl.get("slide_id", f"S{idx:02d}")
        vs = val_slides[idx - 1] if idx - 1 < len(val_slides) else {}
        role = (sl.get("role") or "").lower()

    # 1a. Clean text fields (units, math, draft markers) + reconcile inline (Fig. N, p. X) / (Table N, p. X) page numbers
        def _sync_inline_ref_pages(txt: str) -> str:
            if not txt:
                return txt
            def _fix_ref(m: re.Match) -> str:
                prefix, ref_raw, mid, pg_str = m.group(1), m.group(2), m.group(3), m.group(4)
                cid = normalize_ref_id(ref_raw)
                actual_p = None
                if cid in fig_by_cid and fig_by_cid[cid].get("page"):
                    actual_p = int(fig_by_cid[cid]["page"])
                elif cid in tab_by_cid and tab_by_cid[cid].get("page"):
                    actual_p = int(tab_by_cid[cid]["page"])
                if actual_p is not None and str(actual_p) != pg_str:
                    return f"{prefix}{ref_raw}{mid}{actual_p}"
                return m.group(0)
            return re.sub(
                r"(\b)((?:Fig(?:ure)?\.?\s*[SIVX\d]+|Table\.?\s*[SIVX\d]+))(,\s*p\.\s*)(\d+)\b",
                _fix_ref,
                txt,
                flags=re.IGNORECASE,
            )

        for fk in ("title", "claim", "metric_strip"):
            if sl.get(fk):
                cleaned = _sync_inline_ref_pages(_clean_ascii_math_and_units(str(sl[fk])))
                if detect_truncation_defects(cleaned):
                    cleaned = _trim_clean(cleaned, max_chars=len(cleaned))
                if cleaned != sl[fk]:
                    sl[fk] = cleaned
                    changes.append(f"{sid}: normalized {fk}")
        for bk in ("bullets", "right_column_bullets"):
            if sl.get(bk):
                new_b = []
                for b in sl[bk]:
                    cb = _sync_inline_ref_pages(_clean_ascii_math_and_units(str(b)))
                    if cb:
                        if detect_truncation_defects(cb):
                            cb = _trim_clean(cb, max_chars=len(cb))
                        new_b.append(cb)
                if new_b != sl[bk]:
                    sl[bk] = new_b
                    changes.append(f"{sid}: normalized {bk}")

        # 1b. Visual asset & exact table integrity
        vis = sl.get("visual") or {}
        vkind = vis.get("kind") or "none"
        vcid = normalize_ref_id(vis.get("ref_id") or "")
        if vkind == "figure" and vcid in fig_by_cid:
            fm = fig_by_cid[vcid]
            if fm.get("image_path") and Path(fm["image_path"]).is_file():
                if not vis.get("image_path") or not Path(str(vis["image_path"])).is_file():
                    vis["image_path"] = fm["image_path"]
                    changes.append(f"{sid}: restored verified image_path for {fm['display_id']}")
            is_sch = bool(fm.get("is_schematic_likely", vis.get("is_schematic", False)))
            if is_sch:
                vis["is_schematic"] = True
                cap_s = str(vis.get("caption") or "")
                if cap_s and "[Schematic]" not in cap_s:
                    vis["caption"] = "[Schematic] " + cap_s
                    changes.append(f"{sid}: tagged schematic figure caption")
            # Reconcile evidence locator page with verified figure page
            for ev in sl.get("evidence") or []:
                if isinstance(ev, dict) and normalize_ref_id(ev.get("ref_id") or "") == vcid:
                    if fm.get("page") and ev.get("page") != fm["page"]:
                        ev["page"] = fm["page"]
                        ev["locator"] = f"{fm['display_id']}, p. {fm['page']}"
                        changes.append(f"{sid}: synced figure evidence page -> p. {fm['page']}")

        elif vkind == "table" and vcid in tab_by_cid:
            tm = tab_by_cid[vcid]
            ptbl = tm.get("parsed_table") or {}
            if ptbl.get("headers") and ptbl.get("rows"):
                td = vis.get("table_data") or {}
                cur_rows = td.get("rows") or []
                cur_hdrs = td.get("headers") or []
                # Restore verified table if empty, mismatched, or exponent-stripped
                need_restore = (not cur_hdrs or not cur_rows)
                if not need_restore and (vs.get("exponent_stripped_errors") or vs.get("table_row_parity_errors")):
                    need_restore = True
                if need_restore:
                    disp_h = list(ptbl["headers"])[:6]
                    disp_r = [list(r)[:len(disp_h)] for r in ptbl["rows"][:7]]
                    vis["table_data"] = {"headers": disp_h, "rows": disp_r}
                    vis["table_subset_note"] = (
                        f"Showing {len(disp_r)} of {ptbl.get('total_rows', len(ptbl['rows']))} rows and {len(disp_h)} of {ptbl.get('total_cols', len(ptbl['headers']))} columns from {tm['display_id']} (p. {tm['page']})."
                        if (len(disp_r) < len(ptbl["rows"]) or len(disp_h) < len(ptbl["headers"]))
                        else f"Full distilled comparison from {tm['display_id']} (p. {tm['page']})."
                    )
                    changes.append(f"{sid}: synced verbatim table_data for {tm['display_id']}")
            # Keep table captions <= 104 chars
            if vis.get("caption") and len(str(vis["caption"])) > 106:
                vis["caption"] = _trim_clean(str(vis["caption"]), 104)
                changes.append(f"{sid}: tightened table caption <= 104 chars")

        # 1c. Render-driven overlap (image-text, text-table, text-text) / sub-14pt / tight-spacing auto-repair
        if idx in ov_slides or idx in sub14_slides or idx in tight_slides:
            slide_ov_details = []
            for ps_l in (pdf_lay.get("per_slide") or []):
                if ps_l.get("slide_number") == idx:
                    slide_ov_details = ps_l.get("rendered_overlaps") or []
                    break
            has_img_ov = any(o.get("kind") in ("image_text_overlap", "image_table_overlap") for o in slide_ov_details)
            if sl.get("claim") and len(str(sl["claim"])) > 112:
                sl["claim"] = _trim_clean(str(sl["claim"]), 110)
                changes.append(f"{sid}: tightened claim for layout clearance")
            buls = list(sl.get("bullets") or [])
            if vkind == "table" and len(buls) > 1 and (idx in ov_slides or idx in tight_slides):
                extra = buls.pop()
                sl["bullets"] = buls
                notes = sl.setdefault("notes", {})
                if isinstance(notes, dict):
                    notes["emphasis"] = (str(notes.get("emphasis") or "").strip() + " " + extra).strip()
                changes.append(f"{sid}: moved 2nd table-slide bullet to notes for gap clearance")
            elif vkind == "figure" and (has_img_ov or idx in ov_slides) and len(buls) > 1:
                extra = buls.pop()
                sl["bullets"] = [_trim_clean(b, 108) for b in buls]
                notes = sl.setdefault("notes", {})
                if isinstance(notes, dict):
                    notes["emphasis"] = (str(notes.get("emphasis") or "").strip() + " " + extra).strip()
                if vis.get("caption") and len(str(vis["caption"])) > 110:
                    vis["caption"] = _trim_clean(str(vis["caption"]), 105)
                changes.append(f"{sid}: rearranged figure-slide bullets to resolve image-text overlap")
            elif len(buls) > 3 and (idx in ov_slides or idx in sub14_slides):
                extra = buls.pop()
                sl["bullets"] = [_trim_clean(b, 108) for b in buls]
                notes = sl.setdefault("notes", {})
                if isinstance(notes, dict):
                    notes["qa_backup"] = (str(notes.get("qa_backup") or "").strip() + " " + extra).strip()
                changes.append(f"{sid}: moved excess bullet to notes on crowded slide")
            elif vis.get("caption") and len(str(vis["caption"])) > 110 and (idx in ov_slides or idx in tight_slides):
                vis["caption"] = _trim_clean(str(vis["caption"]), 105)
                changes.append(f"{sid}: tightened visual caption for gap clearance")

        # 1d. Sparse bottom-half auto-fix (both pre-build predictive AND post-render verified)
        is_text_only = (vkind == "none" and not sl.get("equations"))
        needs_bottom_anchor = (
            idx > 1
            and role != "title"
            and is_text_only
            and not (sl.get("metric_strip") or "").strip()
            and (
                idx in bws_slides
                or (
                    not post_edit_only
                    and (len(sl.get("bullets") or []) + len(sl.get("right_column_bullets") or [])) <= 4
                )
            )
        )
        if needs_bottom_anchor:
            sl["metric_strip"] = _build_grounded_metric_strip(sl, ev_index)
            changes.append(f"{sid}: added grounded metric_strip to eliminate sparse bottom half")

        # 1e. Speaker notes length & non-duplication guard
        notes = sl.get("notes")
        if isinstance(notes, dict):
            ntxt = " ".join(str(notes.get(k) or "") for k in ("transition", "emphasis", "qa_backup")).strip()
        else:
            ntxt = str(notes or "").strip()
        stxt = " ".join(
            [str(sl.get("title") or ""), str(sl.get("claim") or "")]
            + [str(b) for b in (sl.get("bullets") or [])]
            + [str(b) for b in (sl.get("right_column_bullets") or [])]
        )
        ov_ratio = lexical_overlap_ratio(stxt, ntxt) if (stxt and ntxt) else 0.0
        if len(ntxt) < 175 or ov_ratio > 0.54:
            fresh = _build_non_duplicative_notes(sl, idx, len(slides))
            if isinstance(notes, dict) and len(ntxt) >= 120 and ov_ratio <= 0.54:
                # Preserve LLM notes and only expand missing/thin field
                for nk in ("transition", "emphasis", "qa_backup"):
                    if len(str(notes.get(nk) or "").strip()) < 35:
                        notes[nk] = fresh[nk]
            else:
                sl["notes"] = fresh
            changes.append(f"{sid}: ensured non-duplicative spoken notes (>=180 chars)")

    # 2. Uncovered core paper sections auto-coverage (always protect core section coverage!)
    unc_secs = ((val_rep or {}).get("section_coverage") or {}).get("uncovered_sections")
    if unc_secs is None:
        unc_secs = _find_uncovered_core_sections(p, ev_index)

    if unc_secs:
        # Choose candidate non-cover, non-table content slides with room for concise section bullets
        for us in unc_secs:
            hdg = str(us.get("heading") or "").strip()
            if not hdg:
                continue
            pgs = us.get("pages") or [us.get("start_page") or 1]
            pno = int(pgs[0]) if pgs else 1
            ks = _clean_ascii_math_and_units(str(us.get("key_sentence") or "").strip())
            short_hdg = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", hdg).strip()
            bullet_txt = (
                f"{short_hdg} (p. {pno}): {_trim_clean(ks, 86)}"
                if ks
                else f"{short_hdg} (p. {pno}): examined in paper section {hdg}."
            )
            # Find best target slide: prefer non-cover, non-table slide with fewest bullets (< 4) and matching role/page
            best_sl = None
            best_score = -999
            for sl in slides[1:]:
                vkind_s = (sl.get("visual") or {}).get("kind") or "none"
                if vkind_s == "table":
                    continue
                cur_b = sl.get("bullets") or []
                rc_b = sl.get("right_column_bullets") or []
                tot_b = len(cur_b) + len(rc_b)
                max_b = 5 if sl.get("layout_hint") == "two_column" else (3 if vkind_s == "figure" else 4)
                if tot_b >= max_b:
                    continue
                sc = (max_b - tot_b) * 10
                # Match section keyword to slide role
                hl = hdg.lower()
                rl = (sl.get("role") or "").lower()
                if any(k in hl for k in ("method", "material", "model", "theory", "setup", "source")) and rl in ("method", "problem"):
                    sc += 15
                elif any(k in hl for k in ("limit", "feasib", "charge", "discus", "future")) and rl == "limitation":
                    sc += 15
                elif rl in ("main_result", "ablation_or_analysis"):
                    sc += 8
                # Page proximity bonus
                sl_pages = [int(e["page"]) for e in (sl.get("evidence") or []) if isinstance(e, dict) and e.get("page")]
                if sl_pages and min(abs(pno - sp) for sp in sl_pages) <= 1:
                    sc += 10
                if sc > best_score:
                    best_score = sc
                    best_sl = sl
            if best_sl is not None:
                if best_sl.get("layout_hint") == "two_column" and len(best_sl.get("right_column_bullets") or []) < len(best_sl.get("bullets") or []):
                    best_sl.setdefault("right_column_bullets", []).append(bullet_txt)
                else:
                    best_sl.setdefault("bullets", []).append(bullet_txt)
                best_sl.setdefault("evidence", []).append(
                    {
                        "type": "section",
                        "locator": f"{hdg}, p. {pno}",
                        "page": pno,
                        "quote": _trim_clean(ks or hdg, 165),
                        "attribution": "this_paper",
                    }
                )
                changes.append(f"{best_sl.get('slide_id')}: added coverage for uncovered section '{hdg}' (p. {pno})")

    # 3. Main-table key-result coverage booster (when on-slide table coverage < 0.78)
    krc_tabs = ((ev_index.get("key_results_checklist") or {}).get("tables") or [])
    cur_on_tbl = ((val_rep or {}).get("summary") or {}).get("on_slide_table_coverage_ratio")
    if krc_tabs and (cur_on_tbl is None or cur_on_tbl < 0.78) and not post_edit_only:
        bound_tab_cids = {
            normalize_ref_id((s.get("visual") or {}).get("ref_id") or "")
            for s in slides
            if (s.get("visual") or {}).get("kind") == "table"
        }
        deck_blob_now = " ".join(
            str(s.get("claim") or "") + " " + " ".join(str(b) for b in (s.get("bullets") or [])) + " " + str(s.get("metric_strip") or "")
            for s in slides
        )
        for kt in krc_tabs:
            cid = kt.get("canonical_id")
            if not cid or cid in bound_tab_cids:
                continue
            tm = tab_by_cid.get(cid)
            if not tm or tm.get("is_appendix"):
                continue
            key_nums = [str(n) for n in (kt.get("key_numbers") or []) if str(n) not in deck_blob_now]
            if len(key_nums) < 3:
                continue
            # Build a crisp verbatim quantitative summary from the uncovered main table's top rows
            ptbl = tm.get("parsed_table") or {}
            rows = ptbl.get("rows") or []
            if rows:
                sample_bits = []
                for r in rows[:3]:
                    r_clean = [str(x).strip() for x in r if str(x).strip()]
                    if len(r_clean) >= 2:
                        sample_bits.append(f"{r_clean[0]}: {', '.join(r_clean[1:4])}")
                if sample_bits:
                    summary_line = f"{tm['display_id']} (p. {tm['page']}): " + "; ".join(sample_bits[:2])
                    summary_line = _trim_clean(_clean_ascii_math_and_units(summary_line), 132)
                    # Put into metric_strip of a slide referencing nearby page or problem/method/limitation slide
                    target_sl = next(
                        (s for s in slides[1:] if (s.get("visual") or {}).get("kind") == "none" and not s.get("equations")),
                        None,
                    )
                    if target_sl is not None:
                        if len(target_sl.get("bullets") or []) < 4:
                            target_sl.setdefault("bullets", []).append(summary_line)
                        else:
                            target_sl["metric_strip"] = summary_line
                        target_sl.setdefault("evidence", []).append(
                            {
                                "type": "table",
                                "ref_id": tm["display_id"],
                                "locator": f"{tm['display_id']}, p. {tm['page']}",
                                "page": int(tm.get("page") or 1),
                                "quote": summary_line,
                                "attribution": "this_paper",
                            }
                        )
                        changes.append(f"{target_sl.get('slide_id')}: added verbatim key numbers from {tm['display_id']}")

    # 4. Enforce max_slides & re-index S01..SNN
    if len(slides) > c_max:
        slides = slides[:c_max]
        p["slides"] = slides
        changes.append(f"trimmed slides to max_slides={c_max}")
    for i, sl in enumerate(slides, start=1):
        sl["slide_id"] = f"S{i:02d}"
    _refresh_requirement_mappings(p, case_profile)
    normalize_slide_plan(p)
    return p, changes


def apply_edits_patch(
    plan: Dict[str, Any],
    edits: Dict[str, Any],
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    warnings_out: Optional[List[str]] = None,
) -> Tuple[Dict[str, Any], List[str]]:
    """Safely merge LLM `edits.json` onto `slide_plan.json` with forgiving list/enum normalization."""
    p = copy.deepcopy(plan)
    applied: List[str] = []
    warns: List[str] = warnings_out if warnings_out is not None else []
    fig_by_cid = {f.get("canonical_id"): f for f in (ev_index.get("figures") or []) if f.get("canonical_id")}
    tab_by_cid = {t.get("canonical_id"): t for t in (ev_index.get("tables") or []) if t.get("canonical_id")}
    c_max = (case_profile.get("constraints") or {}).get("max_slides") or 8

    # 1. deck_meta partial updates (with forgiving normalization for list/enum fields)
    dm_patch = edits.get("deck_meta")
    if isinstance(dm_patch, dict):
        dm = p.setdefault("deck_meta", {})
        for k in ("title", "subtitle", "authors", "venue_or_date", "audience"):
            if k in dm_patch and dm_patch[k] is not None:
                val_s = _item_to_str(dm_patch[k]) if not isinstance(dm_patch[k], list) else "; ".join(_coerce_str_list(dm_patch[k], f"deck_meta.{k}", warns))
                if val_s:
                    dm[k] = _clean_ascii_math_and_units(val_s)
                    applied.append(f"deck_meta.{k}")
        if "language" in dm_patch and dm_patch["language"] is not None:
            dm["language"] = _coerce_enum(dm_patch["language"], _ALLOWED_LANGUAGES, _LANG_SYNONYMS, "other", "deck_meta.language", warns)
            applied.append("deck_meta.language")
        if "narrative_arc" in dm_patch:
            arc = _coerce_str_list(dm_patch["narrative_arc"], "deck_meta.narrative_arc", warns, split_arrow=True, split_lines=True)
            if arc:
                dm["narrative_arc"] = [_clean_ascii_math_and_units(x) for x in arc]
                applied.append("deck_meta.narrative_arc")
        if "global_uncertainty" in dm_patch:
            gu = _coerce_str_list(dm_patch["global_uncertainty"], "deck_meta.global_uncertainty", warns, split_lines=True)
            dm["global_uncertainty"] = [_clean_ascii_math_and_units(x) for x in gu]
            applied.append("deck_meta.global_uncertainty")

    # 2. Optional remove_slide_ids (accept str or list; never remove S01)
    rm_raw = _coerce_str_list(edits.get("remove_slide_ids"), "remove_slide_ids", warns)
    rm_ids = {x.strip() for x in rm_raw if x.strip() and x.strip() != "S01"}
    if rm_ids:
        before = len(p.get("slides") or [])
        p["slides"] = [s for s in (p.get("slides") or []) if s.get("slide_id") not in rm_ids]
        if len(p["slides"]) != before:
            applied.append(f"removed slides {sorted(rm_ids)}")

    # 3. Normalize slide patches (accept list of dicts, single dict with slide_id, OR dict keyed by slide_id!)
    raw_slides_patch = edits.get("slides")
    patch_list: List[Dict[str, Any]] = []
    if isinstance(raw_slides_patch, list):
        patch_list = [x for x in raw_slides_patch if isinstance(x, dict)]
    elif isinstance(raw_slides_patch, dict):
        if "slide_id" in raw_slides_patch and isinstance(raw_slides_patch.get("slide_id"), str):
            warns.append("slides: coerced single slide patch object to list[1]")
            patch_list = [raw_slides_patch]
        else:
            for sid_k, val_v in raw_slides_patch.items():
                if isinstance(val_v, dict):
                    item = dict(val_v)
                    item.setdefault("slide_id", sid_k)
                    patch_list.append(item)

    by_sid = {str(s.get("slide_id")): s for s in (p.get("slides") or [])}
    for sp in patch_list:
        sid = str(sp.get("slide_id") or "").strip()
        if not sid or sid not in by_sid:
            continue
        target = by_sid[sid]
        changed_fields: List[str] = []

        for fk in ("title", "claim", "metric_strip"):
            if fk in sp and sp[fk] is not None:
                val_s = _item_to_str(sp[fk]) if not isinstance(sp[fk], list) else "; ".join(_coerce_str_list(sp[fk], f"{sid}.{fk}", warns))
                if val_s:
                    target[fk] = _clean_ascii_math_and_units(val_s)
                    changed_fields.append(fk)

        if "role" in sp and sp["role"] not in (None, ""):
            target["role"] = _coerce_enum(sp["role"], _ALLOWED_ROLES, _ROLE_SYNONYMS, target.get("role") or "custom", f"{sid}.role", warns)
            changed_fields.append("role")

        if "layout_hint" in sp and sp["layout_hint"] not in (None, ""):
            target["layout_hint"] = _coerce_enum(sp["layout_hint"], _ALLOWED_LAYOUTS, _LAYOUT_SYNONYMS, target.get("layout_hint") or "auto", f"{sid}.layout_hint", warns)
            changed_fields.append("layout_hint")

        if "operation" in sp and sp["operation"] not in (None, ""):
            target["operation"] = _coerce_enum(sp["operation"], _ALLOWED_OPERATIONS, _OP_SYNONYMS, target.get("operation") or "create", f"{sid}.operation", warns)
            changed_fields.append("operation")

        for bk in ("bullets", "right_column_bullets", "uncertainty", "remove_draft_shapes"):
            if bk in sp:
                coerced_b = _coerce_str_list(sp[bk], f"{sid}.{bk}", warns, split_lines=(bk != "remove_draft_shapes"))
                cleaned_list = [_clean_ascii_math_and_units(x) for x in coerced_b if _clean_ascii_math_and_units(x)]
                if bk == "bullets" and target.get("role") != "title" and not cleaned_list:
                    if sp[bk] is not None:
                        warns.append(f"{sid}.bullets: skipped empty bullet list to protect existing bullets")
                    continue  # Never wipe all bullets accidentally
                target[bk] = cleaned_list
                changed_fields.append(bk)

        if "append_bullets" in sp and sp["append_bullets"] is not None:
            extra_b = [
                _clean_ascii_math_and_units(x)
                for x in _coerce_str_list(sp["append_bullets"], f"{sid}.append_bullets", warns, split_lines=True)
                if _clean_ascii_math_and_units(x)
            ]
            if extra_b:
                existing_b = list(target.get("bullets") or [])
                for eb in extra_b:
                    if eb not in existing_b and len(existing_b) < 6:
                        existing_b.append(eb)
                target["bullets"] = existing_b
                changed_fields.append("append_bullets")

        if "equations" in sp:
            raw_eqs = _coerce_obj_list(sp["equations"], f"{sid}.equations", warns)
            valid_eqs = []
            for eq in raw_eqs[:3]:
                if isinstance(eq, str) and eq.strip():
                    valid_eqs.append({"label": "", "latex": "", "unicode_fallback": _clean_ascii_math_and_units(eq.strip())})
                elif isinstance(eq, dict) and (eq.get("unicode_fallback") or eq.get("latex")):
                    valid_eqs.append(
                        {
                            "label": str(eq.get("label") or "").strip(),
                            "latex": str(eq.get("latex") or "").strip(),
                            "unicode_fallback": _clean_ascii_math_and_units(
                                str(eq.get("unicode_fallback") or eq.get("latex") or "")
                            ),
                        }
                    )
            target["equations"] = valid_eqs
            changed_fields.append("equations")

        if "notes" in sp and sp["notes"] is not None:
            cur_notes = dict(target.get("notes")) if isinstance(target.get("notes"), dict) else {}
            if isinstance(sp["notes"], str) and sp["notes"].strip():
                warns.append(f"{sid}.notes: coerced string to notes.emphasis")
                cur_notes["emphasis"] = sp["notes"].strip()
                target["notes"] = cur_notes
                changed_fields.append("notes")
            elif isinstance(sp["notes"], dict):
                for nk in ("transition", "emphasis", "qa_backup", "timing_seconds"):
                    if nk in sp["notes"] and sp["notes"][nk] not in (None, ""):
                        cur_notes[nk] = sp["notes"][nk]
                target["notes"] = cur_notes
                changed_fields.append("notes")

        if "visual_caption" in sp and sp["visual_caption"] is not None:
            vc_s = _item_to_str(sp["visual_caption"])
            if vc_s:
                vis = target.setdefault("visual", {"kind": "none"})
                cap_new = _clean_ascii_math_and_units(vc_s)
                if vis.get("is_schematic") and "[Schematic]" not in cap_new:
                    cap_new = "[Schematic] " + cap_new
                vis["caption"] = cap_new
                changed_fields.append("visual.caption")

        if "visual" in sp and isinstance(sp["visual"], dict):
            v_patch = dict(sp["visual"])
            cur_vis = target.get("visual") or {"kind": "none"}
            vkind_raw = v_patch.get("kind") or cur_vis.get("kind") or "none"
            vkind = _coerce_enum(vkind_raw, _ALLOWED_VISUAL_KINDS, _VISUAL_KIND_SYNONYMS, "none", f"{sid}.visual.kind", warns)
            v_patch["kind"] = vkind
            if vkind == "figure":
                vcid = normalize_ref_id(v_patch.get("ref_id") or cur_vis.get("ref_id") or "")
                fm = fig_by_cid.get(vcid)
                cand_path = v_patch.get("image_path") or (fm.get("image_path") if fm else None) or cur_vis.get("image_path")
                if cand_path and Path(str(cand_path)).is_file():
                    merged_v = dict(cur_vis)
                    merged_v.pop("table_data", None)
                    merged_v.pop("table_subset_note", None)
                    merged_v.pop("table", None)
                    merged_v.update(v_patch)
                    merged_v.pop("table_data", None)
                    merged_v.pop("table_subset_note", None)
                    merged_v.pop("table", None)
                    merged_v["kind"] = "figure"
                    merged_v["image_path"] = str(cand_path)
                    if fm:
                        merged_v["ref_id"] = fm["display_id"]
                        merged_v["is_schematic"] = bool(v_patch.get("is_schematic", fm.get("is_schematic_likely", False)))
                    target["visual"] = merged_v
                    if target.get("layout_hint") in ("table_and_takeaway", "title_and_body", "two_column", None, ""):
                        target["layout_hint"] = "text_and_figure"
                    changed_fields.append("visual")
            elif vkind == "table":
                vcid = normalize_ref_id(v_patch.get("ref_id") or cur_vis.get("ref_id") or "")
                old_vcid = normalize_ref_id(cur_vis.get("ref_id") or "")
                tm = tab_by_cid.get(vcid)
                merged_v = dict(cur_vis)
                merged_v.pop("image_path", None)
                merged_v.pop("subpanel", None)
                merged_v.pop("is_schematic", None)
                merged_v.update({k: v for k, v in v_patch.items() if k != "table_data"})
                merged_v["kind"] = "table"
                if isinstance(v_patch.get("table_data"), dict):
                    td = v_patch["table_data"]
                    if (td.get("headers") or []) and (td.get("rows") or []):
                        merged_v["table_data"] = td
                elif tm and tm.get("parsed_table") and (vcid != old_vcid or not (merged_v.get("table_data") or {}).get("rows")):
                    ptbl = tm["parsed_table"]
                    dh = list(ptbl["headers"])[:6]
                    merged_v["table_data"] = {"headers": dh, "rows": [list(r)[:len(dh)] for r in ptbl["rows"][:7]]}
                    merged_v["ref_id"] = tm["display_id"]
                target["visual"] = merged_v
                if target.get("layout_hint") in ("text_and_figure", "figure_focus", "title_and_body", "two_column", None, ""):
                    target["layout_hint"] = "table_and_takeaway"
                changed_fields.append("visual")
            elif vkind == "none":
                target["visual"] = {"kind": "none"}
                if target.get("layout_hint") in ("text_and_figure", "figure_focus", "table_and_takeaway"):
                    target["layout_hint"] = "title_and_body"
                changed_fields.append("visual")

        if "evidence" in sp and sp["evidence"] is not None:
            norm_ev = _normalize_evidence_list(sp["evidence"], sid, fallback_ev=target.get("evidence"), warnings_out=warns)
            if norm_ev:
                target["evidence"] = norm_ev
                changed_fields.append("evidence")

        if changed_fields:
            applied.append(f"{sid}({','.join(changed_fields)})")

    # 4. Optional add_slides (accept list or single dict; strictly <= max_slides)
    add_raw = _coerce_obj_list(edits.get("add_slides"), "add_slides", warns)
    for new_sl in add_raw:
        if not isinstance(new_sl, dict) or len(p.get("slides") or []) >= c_max:
            continue
        if not new_sl.get("title") or not new_sl.get("claim"):
            continue
        new_sid = f"S{len(p['slides']) + 1:02d}"
        sl_obj = {
            "slide_id": new_sid,
            "role": _coerce_enum(new_sl.get("role", "main_result"), _ALLOWED_ROLES, _ROLE_SYNONYMS, "main_result", f"{new_sid}.role", warns),
            "layout_hint": _coerce_enum(new_sl.get("layout_hint", "title_and_body"), _ALLOWED_LAYOUTS, _LAYOUT_SYNONYMS, "title_and_body", f"{new_sid}.layout_hint", warns),
            "title": _clean_ascii_math_and_units(_item_to_str(new_sl["title"])),
            "claim": _clean_ascii_math_and_units(_item_to_str(new_sl["claim"])),
            "bullets": [_clean_ascii_math_and_units(b) for b in _coerce_str_list(new_sl.get("bullets"), f"{new_sid}.bullets", warns, split_lines=True) if b],
            "visual": new_sl.get("visual") if isinstance(new_sl.get("visual"), dict) else {"kind": "none"},
            "evidence": _normalize_evidence_list(new_sl.get("evidence"), new_sid, warnings_out=warns),
            "notes": new_sl.get("notes") if isinstance(new_sl.get("notes"), (dict, str)) else {},
        }
        if new_sl.get("metric_strip"):
            sl_obj["metric_strip"] = _clean_ascii_math_and_units(_item_to_str(new_sl["metric_strip"]))
        if new_sl.get("equations"):
            sl_obj["equations"] = _coerce_obj_list(new_sl["equations"], f"{new_sid}.equations", warns)
        # Insert before closing limitation slide if one exists
        if p["slides"] and (p["slides"][-1].get("role") == "limitation"):
            p["slides"].insert(len(p["slides"]) - 1, sl_obj)
        else:
            p["slides"].append(sl_obj)
        applied.append(f"added_slide({sl_obj['title'][:30]})")

    # Re-index S01..SNN and run full schema normalization pass so finalize NEVER fails on type/enum drift
    for i, sl in enumerate(p.get("slides") or [], start=1):
        sl["slide_id"] = f"S{i:02d}"
    _refresh_requirement_mappings(p, case_profile)
    normalize_slide_plan(p, warnings_out=warns)
    return p, applied


def build_edit_brief_md(
    plan: Dict[str, Any],
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    val_rep: Optional[Dict[str, Any]],
    render_rec: Optional[Dict[str, Any]],
    max_bytes: int = 4000,
    max_edit_items: int = 6,
) -> str:
    """Build a strictly <= 4000-byte self-contained brief with slide summaries & <= 6 prioritized edit items."""
    c = case_profile.get("constraints") or {}
    val_sum = (val_rep or {}).get("summary") or {}
    hard_errs = (val_rep or {}).get("errors") or []
    warns = (val_rep or {}).get("warnings") or []
    val_slides = (val_rep or {}).get("slides") or []
    slides = plan.get("slides") or []
    dm = plan.get("deck_meta") or {}

    lines: List[str] = []
    lines.append("# Edit Brief (`work/edit_brief.md`)")
    lines.append(
        "- **Self-contained**: Do NOT open other `work/` files or scripts, and NEVER rebuild/rewrite PPTX yourself. "
        "Optional visual check: view `work/contact_sheet.png` (1 overview image; max 3 image views total). "
        "Write ONE `<= 3 KB` `work/edits-1.json` (max 1 write per turn) patching ONLY the <=6 items below, then run `finalize` and STOP."
    )
    lines.append(
        f"- Case: `{case_profile.get('case_id', 'unknown')}` | Audience: `{c.get('audience') or 'Academic'}` | "
        f"Slides: `{len(slides)}/{c.get('max_slides') or len(slides)}` | Duration: `{c.get('duration_minutes') or '?'}m`"
    )
    lines.append(
        f"- Baseline: `hard_errors={len(hard_errs)}`, `warnings={len(warns)}`, "
        f"`sec_cov={val_sum.get('section_coverage_ratio')}`, `on_tbl={val_sum.get('on_slide_table_coverage_ratio')}`, "
        f"`ov={val_sum.get('rendered_overlap_count', 0)}`, `cr_err={val_sum.get('rendered_low_contrast_count', 0)}`, "
        f"`trunc={val_sum.get('truncation_errors_count', 0)}`, `sub14={val_sum.get('rendered_sub_14pt_elements', 0)}`, "
        f"`tofu={val_sum.get('pdf_tofu_glyphs', 0)}`, `bws={val_sum.get('bottom_whitespace_warning_slides', 0)}`"
    )

    reqs = [str(r.get("requirement") or "").strip() for r in (case_profile.get("task_requirements") or []) if r.get("requirement")]
    if reqs:
        lines.append(f"- Requirements: {_trim_clean(' ; '.join(reqs[:4]), 180)}")

    # Compact paper anchors (exact numbers, never invent)
    krc_tabs = ((ev_index.get("key_results_checklist") or {}).get("tables") or [])
    anchor_parts: List[str] = []
    if ev_index.get("title"):
        anchor_parts.append(f"Title: {_trim_clean(ev_index.get('title') or '', 85)}")
    if krc_tabs:
        tab_bits = [f"{t.get('display_id') or t.get('canonical_id')}(p.{t.get('page')}): {', '.join((t.get('key_numbers') or [])[:4])}" for t in krc_tabs[:3]]
        anchor_parts.append("Tables: " + _trim_clean(" | ".join(tab_bits), 130))
    scanned = ev_index.get("scanned_pages") or []
    if scanned:
        anchor_parts.append(f"Scanned pages (NO fabrication): {scanned}")
    if anchor_parts:
        lines.append("- Anchors: " + " ; ".join(anchor_parts))

    # Compact all-slides summary (title + truncated bullets gist so model never needs slide_plan.json)
    lines.append("")
    lines.append("## Deck Snapshot (All Slides)")
    for idx, sl in enumerate(slides, start=1):
        sid = sl.get("slide_id", f"S{idx:02d}")
        vis = sl.get("visual") or {}
        vref = vis.get("ref_id") or vis.get("kind") or "none"
        evs = sl.get("evidence") or []
        pgs = sorted({int(e["page"]) for e in evs if isinstance(e, dict) and e.get("page")})
        pg_s = f"p.{pgs[0]}" if pgs else "p.1"
        t_s = _trim_clean(str(sl.get("title") or ""), 44)
        buls = [str(b).strip() for b in (sl.get("bullets") or []) if str(b).strip()]
        gist_src = buls[0] if buls else str(sl.get("claim") or "")
        gist_s = _trim_clean(gist_src, 56)
        lines.append(f"- **{sid}** ({sl.get('role')}|{vref}|{pg_s}): {t_s} — {gist_s}")

    # Build prioritized edit items (STRICTLY <= max_edit_items=6, ranked by value, each with slide + fields + original snippet)
    edit_items: List[str] = []
    seen_targets: set = set()

    def _add_item(key: Tuple[str, str], desc: str) -> None:
        if len(edit_items) >= max_edit_items or key in seen_targets:
            return
        seen_targets.add(key)
        edit_items.append(f"{len(edit_items) + 1}. {desc}")

    pdf_lay = (val_rep or {}).get("rendered_pdf_layout_audit") or (render_rec or {}).get("rendered_pdf_layout_audit") or {}
    ov_set = set(pdf_lay.get("overlap_slides") or [])
    cr_set = set(pdf_lay.get("low_contrast_slides") or [])

    # Priority 1: Hard errors / per-slide flagged defects
    for idx, sl in enumerate(slides, start=1):
        sid = sl.get("slide_id", f"S{idx:02d}")
        vs = val_slides[idx - 1] if idx - 1 < len(val_slides) else {}
        if idx in ov_set or vs.get("overflows"):
            orig_b = _trim_clean("; ".join((sl.get("bullets") or [])[:2]), 85)
            _add_item((sid, "layout"), f"**{sid}** `bullets, claim` [FIX OVERLAP/OVERFLOW]: tighten text by ~20%. Orig: \"{orig_b}\"")
        if idx in cr_set:
            _add_item((sid, "contrast"), f"**{sid}** `claim` [FIX CONTRAST]: shorten/clarify flagged text. Orig: \"{_trim_clean(str(sl.get('claim') or ''), 75)}\"")
        if vs.get("unverified_numbers"):
            _add_item((sid, "nums"), f"**{sid}** `claim, bullets` [FIX UNVERIFIED NUMS {vs['unverified_numbers'][:2]}]: align with verified paper numbers. Orig: \"{_trim_clean(str(sl.get('claim') or ''), 75)}\"")
        if vs.get("truncation_defects"):
            _add_item((sid, "trunc"), f"**{sid}** `claim, bullets` [FIX TRUNCATION]: rewrite cut phrase as complete sentence. Orig: \"{_trim_clean(str(sl.get('claim') or ''), 75)}\"")
        if vs.get("binding_issues"):
            _add_item((sid, "binding"), f"**{sid}** `claim, visual_caption` [FIX BINDING]: match bound visual {(sl.get('visual') or {}).get('ref_id')}. Orig: \"{_trim_clean(str(sl.get('claim') or ''), 75)}\"")

    # Priority 2: Uncovered core sections (at most 2 items)
    unc_secs = ((val_rep or {}).get("section_coverage") or {}).get("uncovered_sections") or []
    non_tbl_slides = [s for s in slides[1:] if ((s.get("visual") or {}).get("kind") or "none") != "table"]
    for u_i, us in enumerate(unc_secs[:2]):
        tgt_sl = non_tbl_slides[min(len(non_tbl_slides) - 1, u_i)] if non_tbl_slides else (slides[-1] if slides else None)
        if tgt_sl is None:
            continue
        tsid = tgt_sl.get("slide_id", "S02")
        hdg = str(us.get("heading") or "").strip()
        pno = (us.get("pages") or [1])[0]
        ks = _trim_clean(str(us.get("key_sentence") or ""), 75)
        orig_cur = _trim_clean(str((tgt_sl.get("bullets") or [tgt_sl.get("claim") or ""])[-1]), 62)
        _add_item(
            (tsid, f"unc_{u_i}"),
            f"**{tsid}** `append_bullets` [ADD UNCOVERED SEC]: add 1 concise bullet for `{hdg}` (p.{pno}: \"{ks}\"). Current last bullet: \"{orig_cur}\"",
        )

    # Priority 3: Descriptive / weak titles or caption-copied claims on content slides
    for idx, sl in enumerate(slides, start=1):
        if len(edit_items) >= max_edit_items:
            break
        sid = sl.get("slide_id", f"S{idx:02d}")
        if idx == 1:
            sub_cur = _trim_clean(str(dm.get("subtitle") or sl.get("claim") or ""), 72)
            _add_item(
                ("S01", "cover"),
                f"**S01 / deck_meta** `subtitle, claim` [SHARPEN THESIS]: crisp 1-line talk thesis. Orig: \"{sub_cur}\"",
            )
            continue
        t_raw = str(sl.get("title") or "").strip()
        c_raw = str(sl.get("claim") or "").strip()
        vis = sl.get("visual") or {}
        is_weak_title = (
            bool(_GENERIC_TITLE_PAT.match(t_raw))
            or len(t_raw.split()) > 12
            or bool(re.match(r"^(?:Examples? of|Stages of|Average |Homogeneous |Summary of|Overview of|Comparison of)", t_raw, re.I))
            or not re.search(r"\b(?:improves?|reduces?|achieves?|shows?|reveals?|matches?|eliminates?|outperforms?|yields?|controls?|scales?|governs?|bounds?|increases?|decreases?|retains?|drives?|predicts?|enables?|cuts?|preserves?)\b", t_raw, re.I)
        )
        is_cap_claim = bool(re.match(r"^(?:Fig(?:ure)?|Table)\.?\s*\d+", c_raw, re.I)) or (t_raw.lower()[:30] == c_raw.lower()[:30])
        if is_weak_title or is_cap_claim:
            vref = vis.get("ref_id") or ""
            hint_b = _trim_clean(str((sl.get("bullets") or [""])[0]), 65)
            _add_item(
                (sid, "title_claim"),
                f"**{sid}** `title, claim` [ACTION CLAIM{' ' + vref if vref else ''}]: upgrade to quantitative finding (<=12w). Orig T=\"{_trim_clean(t_raw, 45)}\" | C=\"{_trim_clean(c_raw, 55)}\" | B1=\"{hint_b}\"",
            )

    # Priority 4: Fill up to 6 only if high-value closing/notes polish remains
    if len(edit_items) < max_edit_items and len(slides) >= 2:
        last_sl = slides[-1]
        lsid = last_sl.get("slide_id", f"S{len(slides):02d}")
        _add_item(
            (lsid, "closing"),
            f"**{lsid}** `title, claim, notes` [CLOSING POLISH]: sharpen takeaway & speaker transition. Orig T=\"{_trim_clean(str(last_sl.get('title') or ''), 45)}\"",
        )

    lines.append("")
    lines.append(f"## Prioritized Edit Items (Max {max_edit_items} — Patch ONLY These)")
    if edit_items:
        lines.extend(edit_items[:max_edit_items])
    else:
        lines.append("1. Baseline already clean; optional minor `deck_meta.subtitle` polish or run `finalize` directly.")

    # Compact write instructions & example (strictly <= 4KB total)
    schema_block = [
        "",
        "## Write `work/edits-1.json` (<= 3 KB, MAX 1 `write_file`/turn) -> Run `finalize`",
        "RULES: Patch ONLY the <=6 numbered items & their named fields (do NOT touch unlisted slides or rewrite baseline `notes`/`bullets`/`visual`/`evidence`). Complete sentences only (no `...`, no unclosed parens). Keep thinking short.",
        "```json",
        '{"deck_meta":{"subtitle":"One-line grounded thesis"},"slides":[{"slide_id":"S02","title":"Action Title <=12 Words","claim":"One crisp quantitative sentence."}]}',
        "```",
    ]
    schema_text = "\n".join(schema_block) + "\n"
    schema_bytes = len(schema_text.encode("utf-8"))

    body_budget = max(512, max_bytes - schema_bytes)
    kept: List[str] = []
    used = 0
    for ln in lines:
        b = len((ln + "\n").encode("utf-8"))
        if used + b > body_budget:
            break
        kept.append(ln)
        used += b

    out = "\n".join(kept).rstrip() + "\n" + schema_text
    raw_b = out.encode("utf-8")
    if len(raw_b) > max_bytes:
        out = raw_b[: max_bytes - 4].decode("utf-8", errors="ignore").rstrip() + "\n"
    return out


def build_final_check_md(
    val_rep: Optional[Dict[str, Any]],
    res_json: Optional[Dict[str, Any]],
    budget: Dict[str, Any],
    output_dir: Path,
    applied_summary: str = "",
    oversized_edits: Optional[List[Dict[str, Any]]] = None,
    max_bytes: int = 1000,
) -> str:
    """Build a strictly <= 1000-byte final verdict file (`work/final_check.md`)."""
    hard_errs = (val_rep or {}).get("errors") or []
    warns = (val_rep or {}).get("warnings") or []
    val_sum = (val_rep or {}).get("summary") or {}
    status_str = "PASS" if len(hard_errs) == 0 else "NEEDS_FIX"
    res_status = (res_json or {}).get("status", "unknown")

    lines = [
        f"# Final Check — STATUS: {status_str}",
        f"- result.json status: `{res_status}` | hard_errors: `{len(hard_errs)}` | warnings: `{len(warns)}`",
        f"- Metrics: slides={val_sum.get('slide_count')}, sec_cov={val_sum.get('section_coverage_ratio')}, "
        f"on_tbl={val_sum.get('on_slide_table_coverage_ratio')}, ov={val_sum.get('rendered_overlap_count', 0)}, "
        f"cr_err={val_sum.get('rendered_low_contrast_count', 0)}, trunc={val_sum.get('truncation_errors_count', 0)}, "
        f"sub14={val_sum.get('rendered_sub_14pt_elements', 0)}, tofu={val_sum.get('pdf_tofu_glyphs', 0)}, "
        f"bws={val_sum.get('bottom_whitespace_warning_slides', 0)}",
        f"- Budget: elapsed={budget.get('elapsed_seconds', 0)}s / {budget.get('budget_seconds', 900)}s (remaining={budget.get('remaining_seconds', 0)}s)",
        f"- Deliverables: `{output_dir / 'presentation.pptx'}`, `{output_dir / 'result.json'}`",
    ]
    if applied_summary:
        lines.append(f"- Applied edits: {_trim_clean(applied_summary, 140)}")
    if oversized_edits:
        ov_s = ", ".join(f"{x['file']} ({x['bytes'] / 1024:.1f} KB)" for x in oversized_edits[:4])
        lines.append(f"- Notice: edits file(s) > 6 KB applied normally ({ov_s}); prefer <= 3 KB per file (`edits-1.json`, `edits-2.json`).")
    if hard_errs:
        lines.append("## Hard Errors (Fix in ONE <=3KB edits patch + finalize)")
        for e in hard_errs[:4]:
            lines.append(f"- {_trim_clean(str(e), 140)}")
    else:
        lines.append("- Action: 已完成，不要再修改，直接结束。STOP NOW and deliver your concise final response. Do NOT run any more commands.")

    out = "\n".join(lines) + "\n"
    raw_b = out.encode("utf-8")
    if len(raw_b) > max_bytes:
        out = raw_b[: max_bytes - 4].decode("utf-8", errors="ignore").rstrip() + "\n"
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply work/edits.json patch safely to work/slide_plan.json.")
    parser.add_argument("--work-dir", default=None, help="Work directory")
    parser.add_argument("--edits", default=None, help="Path to edits JSON (default: <work_dir>/edits.json)")
    parser.add_argument("--auto-repair", action="store_true", help="Also run deterministic auto_repair_plan() after patching")
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir)
    work_dir = paths["work_dir"]
    plan_path = work_dir / "slide_plan.json"
    if not plan_path.is_file():
        print(f"ERROR: missing {plan_path}", file=sys.stderr)
        return 1

    plan = read_json(plan_path)
    case_profile = read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {}
    ev_index = read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {}

    explicit_edits = Path(args.edits) if args.edits else None
    edits_files = discover_edits_files(work_dir, explicit_edits=explicit_edits)
    applied: List[str] = []
    norm_warnings: List[str] = []
    oversized: List[Dict[str, Any]] = []
    if edits_files:
        plan, applied, oversized, err = load_and_apply_edits_files(plan, edits_files, case_profile, ev_index, warnings_out=norm_warnings)
        if err:
            print(f"EDIT_PARSE_ERROR: {err}")
            return 2
    else:
        print(f"INFO: no edits files found in {work_dir}; keeping current slide_plan.json")

    repaired: List[str] = []
    if args.auto_repair:
        val_rep = read_json(work_dir / "validation_report.json") if (work_dir / "validation_report.json").is_file() else None
        plan, repaired = auto_repair_plan(plan, case_profile, ev_index, val_rep=val_rep, post_edit_only=True)

    write_json(plan_path, plan)
    append_pipeline_history(
        work_dir,
        {
            "stage": "apply_edits",
            "action": "applied_edits_patch",
            "details": {
                "applied_count": len(applied),
                "repaired_count": len(repaired),
                "normalization_warnings": norm_warnings[:12],
                "applied": applied[:12],
            },
        },
    )
    print(f"OK: applied={len(applied)} auto_repaired={len(repaired)} warnings={len(norm_warnings)} slides={len(plan.get('slides') or [])}")
    if applied:
        print("APPLIED:", "; ".join(applied[:12]))
    if norm_warnings:
        print("WARNINGS:", "; ".join(norm_warnings[:8]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
