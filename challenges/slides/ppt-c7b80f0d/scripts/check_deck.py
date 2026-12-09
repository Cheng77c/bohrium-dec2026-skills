#!/usr/bin/env python3
"""Step 3: Deterministic academic PPTX & slide_plan validator.

Verifies:
  1. Slide count against case max_slides / min_slides constraints
  2. Evidence coverage per slide
  3. Figure/Table reference grounding against evidence_index.json
  4. Quantitative number+unit fidelity against source paper full text
  5. Text box overflow estimation & canvas bounds & minimum font sizes
  6. Shape bounding-box overlap detection
  7. Template preservation (dimensions, layouts, footers)
  8. Speaker notes presence and anti-duplication (lexical overlap ratio)
  9. Font availability check against fc-list installed fonts
 10. Optional slide_plan.json schema validation & schematic-vs-data sanity check

Can validate both Skill-produced decks (with slide_plan.json) and arbitrary
baseline PPTX files (without slide_plan.json) for fair comparison.
"""

from __future__ import annotations

import argparse
import html
import io
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    detect_truncation_defects,
    emit_budget_heartbeat,
    estimate_box_overflow,
    extract_formula_symbol_tokens,
    extract_numeric_claims,
    extract_ref_mentions,
    get_runtime_paths,
    lexical_overlap_ratio,
    list_installed_fonts,
    load_presentation_rules,
    normalize_ref_id,
    numeric_claim_in_source,
    parent_ref_id,
    read_json,
    run_cmd,
    utc_now_iso,
    write_json,
)

_RULES = load_presentation_rules()
_TYPO_RULES = _RULES.get("typography_and_layout") or {}
_FIG_RULES = _RULES.get("figure_layout_geometry") or {}
_NOTES_RULES = _RULES.get("speaker_notes") or {}

MIN_READABLE_PT = float(_TYPO_RULES.get("min_body_font_pt", 14.0))
MIN_EFFECTIVE_PPI = float(_FIG_RULES.get("min_effective_ppi", 120.0))
MIN_FIGURE_AREA_RATIO = float(_FIG_RULES.get("min_figure_area_ratio", 0.08))
MAX_NOTES_OVERLAP = float(_NOTES_RULES.get("max_lexical_overlap_ratio", 0.55))

_PLACEHOLDER_LEAK_RE = re.compile(
    r"(?:\b(?:TODO\s*:|TBD|FIXME)\b|\bDRAFT\b|\(draft\)|lorem\s+ipsum|点击添加|Click\s+to\s+add|\[Placeholder|\[insert)",
)
_RAW_MATH_SKIP_RE = re.compile(
    r"https?://\S+|(?<![A-Za-z0-9α-ωΑ-Ω)])(?:\.{1,2}/|(?:work|output|input|dev|app|scripts|extracted_figures|previews)/|/(?:app|input|output|tmp|work|var|usr|etc|opt|home|root|share)/)[A-Za-z0-9_./-]+|\b[A-Za-z0-9_.-]+\.(?:png|jpg|jpeg|pdf|pptx|json|csv|py|md|yaml|yml|tex|txt)\b",
    re.IGNORECASE,
)
_RAW_ASCII_MATH_RE = re.compile(
    r"(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱℓ∞∇∂0-9•\)\]][_^]\{[^}\n]{1,28}\})"
    r"|(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱℓ∞∇∂0-9\)]\^(?:\([^)\n]{1,18}\)|[+-−]?\d+[A-Za-z]?|[+-−]?[A-Za-zℓ∞]|[+-−]))"
    r"|(?:(?<![A-Za-z0-9_.])(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱℓ]{1,2}|pi|kappa|alpha|beta|gamma|delta|theta|sigma|lambda|omega|KL)_(?:[+-−]?\d+|[A-Za-z0-9α-ωΑ-Ωϕϵϑϰϱℓ∞]{1,6}|[*+])(?![A-Za-z0-9_]))"
    r"|(?:[A-Za-z0-9α-ωΑ-Ω][•·]_[A-Za-z0-9]{1,6}(?![A-Za-z0-9_]))"
    r"|(?:(?<![A-Za-z0-9_.])[A-Z][A-Za-z0-9]{1,8}_\d{1,3}(?![a-z0-9_]))"
)
_SUBSUP_TO_ASCII = str.maketrans("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻−", "01234567890123456789+--")


def _norm_eq_match_key(s: str) -> str:
    """Normalize equation text (unescaped XML entities + Unicode sub/sup digits -> ASCII) for parity matching."""
    t = html.unescape(s or "").translate(_SUBSUP_TO_ASCII).lower()
    return re.sub(r"[^a-z0-9α-ω]", "", t)


def _find_raw_ascii_math(text: str) -> List[str]:
    """Detect residual unformatted ASCII math tokens like x_i, k_B, x_{-1}, e^(-x), 10^4, A^b_c."""
    if not text or ("_" not in text and "^" not in text):
        return []
    cleaned = _RAW_MATH_SKIP_RE.sub(" ", text)
    hits: List[str] = []
    seen = set()
    for m in _RAW_ASCII_MATH_RE.finditer(cleaned):
        tok = m.group(0).strip()
        if tok and tok not in seen:
            seen.add(tok)
            hits.append(tok)
    return hits


def _extract_claim_ref_targets(title: str, claim: str) -> Dict[str, List[str]]:
    """Extract explicit Eq./Fig./Table references from a slide's title + claim (expanding ranges like Eqs. 4-7)."""
    txt = f"{title or ''} {claim or ''}"
    eq_nums: List[str] = []
    seen_eq = set()
    # Range form: Eqs. 4-7 / Eqs. (4)–(7)
    for m in re.finditer(r"\bEq(?:uation)?s?\.?\s*\(?(\d{1,2})\)?\s*[-–—~]\s*\(?(\d{1,2})\)?", txt, re.IGNORECASE):
        a, b = int(m.group(1)), int(m.group(2))
        if 1 <= a <= b <= 50 and (b - a) <= 8:
            for k in range(a, b + 1):
                if str(k) not in seen_eq:
                    seen_eq.add(str(k))
                    eq_nums.append(str(k))
    # Single form: Eq. 4 / Equation (3)
    for m in re.finditer(r"\bEq(?:uation)?s?\.?\s*\(?(\d{1,2})\)?", txt, re.IGNORECASE):
        k = str(int(m.group(1)))
        if k not in seen_eq:
            seen_eq.add(k)
            eq_nums.append(k)
    fig_tab = [cid for _, cid in extract_ref_mentions(txt)]
    return {"equations": eq_nums, "fig_tables": sorted(set(fig_tab))}


METRIC_COMPATIBLE_MAP = {
    "calibri": ["carlito", "liberation sans", "dejavu sans"],
    "cambria": ["caladea", "liberation serif", "dejavu serif"],
    "arial": ["liberation sans", "arimo", "dejavu sans"],
    "times new roman": ["liberation serif", "tinos", "dejavu serif"],
    "courier new": ["liberation mono", "cousine", "dejavu sans mono"],
    "segoe ui": ["carlito", "dejavu sans", "noto sans"],
    "helvetica": ["liberation sans", "nimbus sans", "dejavu sans"],
    "simsun": ["ar pl uming cn", "noto serif cjk sc"],
    "microsoft yahei": ["noto sans cjk sc", "wenquanyi micro hei", "droid sans fallback"],
}


def _extract_pptx_fonts(pptx_path: Path) -> List[str]:
    fonts = set()
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            for name in zf.namelist():
                if not name.endswith(".xml"):
                    continue
                if name == "ppt/theme/theme1.xml":
                    xml_txt = zf.read(name).decode("utf-8", errors="ignore")
                    # Active Latin/EA/CS theme fonts only (skip unused script fallback table & secondary themes)
                    for m in re.finditer(r'<(?:a:)?(?:latin|ea|cs)\b[^>]*\btypeface="([^"]+)"', xml_txt):
                        tf = m.group(1).strip()
                        if tf and not tf.startswith("+"):
                            fonts.add(tf)
                elif (
                    name.startswith("ppt/slides/slide")
                    or name.startswith("ppt/slideMasters/")
                    or name.startswith("ppt/slideLayouts/")
                ):
                    xml_txt = zf.read(name).decode("utf-8", errors="ignore")
                    for m in re.finditer(r'typeface="([^"]+)"', xml_txt):
                        tf = m.group(1).strip()
                        if tf and not tf.startswith("+"):
                            fonts.add(tf)
    except Exception:
        pass
    return sorted(fonts)


def _check_fonts(pptx_path: Path, env_caps: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    declared = _extract_pptx_fonts(pptx_path)
    installed_list = (env_caps or {}).get("installed_fonts")
    if installed_list is None:
        _, installed_list = list_installed_fonts()
    installed_low = {f.lower() for f in installed_list}

    missing_hard: List[str] = []
    substituted_compat: List[Dict[str, str]] = []
    present: List[str] = []

    for f in declared:
        fl = f.lower()
        if fl in installed_low:
            present.append(f)
            continue
        # Check metric-compatible substitution
        compats = METRIC_COMPATIBLE_MAP.get(fl, [])
        matched_sub = next((c for c in compats if c in installed_low), None)
        if matched_sub:
            substituted_compat.append({"declared": f, "metric_compatible_installed": matched_sub})
        else:
            missing_hard.append(f)

    return {
        "declared_fonts": declared,
        "installed_matches": present,
        "metric_compatible_substitutions": substituted_compat,
        "missing_fonts": missing_hard,
    }


def _rect_overlap_area(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    ix = max(0.0, min(ax1, bx1) - max(ax0, bx0))
    iy = max(0.0, min(ay1, by1) - max(ay0, by0))
    return ix * iy


_SCHEMA_ALLOWED_LANGUAGES = {"en", "zh", "bilingual", "other"}
_SCHEMA_ALLOWED_ROLES = {
    "title", "problem", "background", "contribution", "method", "architecture",
    "experiment_setup", "main_result", "ablation_or_analysis", "case_study",
    "limitation", "conclusion", "appendix", "custom",
}
_SCHEMA_ALLOWED_OPS = {"create", "keep", "update", "insert"}
_SCHEMA_ALLOWED_LAYOUTS = {
    "title", "section", "title_and_body", "text_and_figure", "two_column",
    "table_and_takeaway", "figure_focus", "conclusion", "auto",
}
_SCHEMA_ALLOWED_VIS_KINDS = {"figure", "table", "diagram_placeholder", "none"}
_SCHEMA_ALLOWED_SUBPANELS = {"left", "right", "top", "bottom", None}
_SCHEMA_ALLOWED_EV_TYPES = {"figure", "table", "section", "equation", "text", "metadata", "template_or_deck"}
_SCHEMA_ALLOWED_ATTRIBUTIONS = {"this_paper", "prior_work", "baseline", "shared_benchmark", "uncertain"}
_SCHEMA_ALLOWED_REQ_STATUS = {"covered", "partial", "not_applicable"}
_SLIDE_ID_RE = re.compile(r"^S[0-9]{2,}$")


def _validate_slide_plan_schema(plan: Dict[str, Any]) -> List[str]:
    """Fast pure-Python validator faithfully enforcing schemas/slide_plan.schema.json (<1 ms vs ~3s jsonschema import)."""
    errs: List[str] = []
    if not isinstance(plan, dict):
        return ["<root>: slide_plan must be a JSON object"]

    dm = plan.get("deck_meta")
    if not isinstance(dm, dict):
        errs.append("deck_meta: missing or non-object")
    else:
        if not isinstance(dm.get("title"), str) or not dm["title"]:
            errs.append("deck_meta.title: missing non-empty string")
        if not isinstance(dm.get("paper_source"), str):
            errs.append("deck_meta.paper_source: missing string")
        arc = dm.get("narrative_arc")
        if not isinstance(arc, list) or len(arc) < 1 or not all(isinstance(x, str) for x in arc):
            errs.append("deck_meta.narrative_arc: must be a non-empty array of strings")
        if "language" in dm and dm["language"] is not None and dm["language"] not in _SCHEMA_ALLOWED_LANGUAGES:
            errs.append(f"deck_meta.language: invalid value {dm['language']!r}")
        if "duration_minutes" in dm and dm["duration_minutes"] is not None:
            if isinstance(dm["duration_minutes"], bool) or not isinstance(dm["duration_minutes"], (int, float)):
                errs.append("deck_meta.duration_minutes: must be number or null")
        if "max_slides" in dm and dm["max_slides"] is not None:
            if isinstance(dm["max_slides"], bool) or not isinstance(dm["max_slides"], int) or dm["max_slides"] < 1:
                errs.append("deck_meta.max_slides: must be integer >= 1 or null")
        if "global_uncertainty" in dm and dm["global_uncertainty"] is not None:
            gu = dm["global_uncertainty"]
            if not isinstance(gu, list) or not all(isinstance(x, str) for x in gu):
                errs.append("deck_meta.global_uncertainty: must be array of strings")
        if "requirement_mappings" in dm and dm["requirement_mappings"] is not None:
            rms = dm["requirement_mappings"]
            if not isinstance(rms, list):
                errs.append("deck_meta.requirement_mappings: must be array")
            else:
                for ri, rm in enumerate(rms):
                    if not isinstance(rm, dict):
                        errs.append(f"deck_meta.requirement_mappings.{ri}: must be object")
                        continue
                    if not isinstance(rm.get("requirement"), str):
                        errs.append(f"deck_meta.requirement_mappings.{ri}.requirement: must be string")
                    cbs = rm.get("covered_by_slides")
                    if not isinstance(cbs, list) or not all(isinstance(x, str) for x in cbs):
                        errs.append(f"deck_meta.requirement_mappings.{ri}.covered_by_slides: must be array of strings")
                    if "status" in rm and rm["status"] is not None and rm["status"] not in _SCHEMA_ALLOWED_REQ_STATUS:
                        errs.append(f"deck_meta.requirement_mappings.{ri}.status: invalid {rm['status']!r}")

    slides = plan.get("slides")
    if not isinstance(slides, list) or len(slides) < 1:
        errs.append("slides: must be a non-empty array")
    else:
        for si, sl in enumerate(slides):
            if not isinstance(sl, dict):
                errs.append(f"slides.{si}: must be an object")
                continue
            for req_k in ("slide_id", "role", "title", "claim", "bullets", "evidence", "notes"):
                if req_k not in sl:
                    errs.append(f"slides.{si}.{req_k}: missing required field")
            sid_v = sl.get("slide_id")
            if not isinstance(sid_v, str) or not _SLIDE_ID_RE.match(sid_v):
                errs.append(f"slides.{si}.slide_id: must match ^S[0-9]{{2,}}$")
            if sl.get("role") not in _SCHEMA_ALLOWED_ROLES:
                errs.append(f"slides.{si}.role: invalid {sl.get('role')!r}")
            if "operation" in sl and sl["operation"] is not None and sl["operation"] not in _SCHEMA_ALLOWED_OPS:
                errs.append(f"slides.{si}.operation: invalid {sl['operation']!r}")
            if "source_slide_index" in sl and sl["source_slide_index"] is not None:
                ssi = sl["source_slide_index"]
                if isinstance(ssi, bool) or not isinstance(ssi, int) or ssi < 0:
                    errs.append(f"slides.{si}.source_slide_index: must be integer >= 0 or null")
            if "layout_hint" in sl and sl["layout_hint"] is not None and sl["layout_hint"] not in _SCHEMA_ALLOWED_LAYOUTS:
                errs.append(f"slides.{si}.layout_hint: invalid {sl['layout_hint']!r}")
            t_v = sl.get("title")
            if not isinstance(t_v, str) or not (1 <= len(t_v) <= 140):
                errs.append(f"slides.{si}.title: must be string of length 1..140")
            c_v = sl.get("claim")
            if not isinstance(c_v, str) or not (1 <= len(c_v) <= 240):
                errs.append(f"slides.{si}.claim: must be string of length 1..240")
            buls = sl.get("bullets")
            if not isinstance(buls, list) or len(buls) > 6 or not all(isinstance(b, str) and 1 <= len(b) <= 220 for b in buls):
                errs.append(f"slides.{si}.bullets: must be array of <=6 strings (1..220 chars)")
            if "right_column_bullets" in sl and sl["right_column_bullets"] is not None:
                rcb = sl["right_column_bullets"]
                if not isinstance(rcb, list) or len(rcb) > 6 or not all(isinstance(b, str) and len(b) <= 220 for b in rcb):
                    errs.append(f"slides.{si}.right_column_bullets: must be array of <=6 strings (<=220 chars)")
            vis = sl.get("visual")
            if vis is not None:
                if not isinstance(vis, dict):
                    errs.append(f"slides.{si}.visual: must be object or null")
                else:
                    if "kind" in vis and vis["kind"] not in _SCHEMA_ALLOWED_VIS_KINDS:
                        errs.append(f"slides.{si}.visual.kind: invalid {vis['kind']!r}")
                    if "subpanel" in vis and vis["subpanel"] not in _SCHEMA_ALLOWED_SUBPANELS:
                        errs.append(f"slides.{si}.visual.subpanel: invalid {vis['subpanel']!r}")
            evs = sl.get("evidence")
            if not isinstance(evs, list) or len(evs) < 1:
                errs.append(f"slides.{si}.evidence: must be non-empty array")
            else:
                for ei, ev in enumerate(evs):
                    if not isinstance(ev, dict):
                        errs.append(f"slides.{si}.evidence.{ei}: must be object")
                        continue
                    if ev.get("type") not in _SCHEMA_ALLOWED_EV_TYPES:
                        errs.append(f"slides.{si}.evidence.{ei}.type: invalid {ev.get('type')!r}")
                    if not isinstance(ev.get("locator"), str) or not ev["locator"]:
                        errs.append(f"slides.{si}.evidence.{ei}.locator: missing non-empty string")
                    pg = ev.get("page")
                    if isinstance(pg, bool) or not isinstance(pg, int) or pg < 1:
                        errs.append(f"slides.{si}.evidence.{ei}.page: must be integer >= 1")
                    if "attribution" in ev and ev["attribution"] is not None and ev["attribution"] not in _SCHEMA_ALLOWED_ATTRIBUTIONS:
                        errs.append(f"slides.{si}.evidence.{ei}.attribution: invalid {ev['attribution']!r}")
            nts = sl.get("notes")
            if not isinstance(nts, dict):
                errs.append(f"slides.{si}.notes: must be object")
            else:
                for nk in ("transition", "emphasis", "qa_backup"):
                    if not isinstance(nts.get(nk), str):
                        errs.append(f"slides.{si}.notes.{nk}: must be string")
                if "timing_seconds" in nts and nts["timing_seconds"] is not None:
                    ts_v = nts["timing_seconds"]
                    if isinstance(ts_v, bool) or not isinstance(ts_v, int) or ts_v < 5:
                        errs.append(f"slides.{si}.notes.timing_seconds: must be integer >= 5 or null")
            if "equations" in sl and sl["equations"] is not None:
                eqs = sl["equations"]
                if not isinstance(eqs, list) or len(eqs) > 3:
                    errs.append(f"slides.{si}.equations: must be array of <=3 objects")
                else:
                    for qi, eq in enumerate(eqs):
                        if not isinstance(eq, dict) or not isinstance(eq.get("unicode_fallback"), str) or not eq["unicode_fallback"]:
                            errs.append(f"slides.{si}.equations.{qi}.unicode_fallback: missing non-empty string")
    return errs[:30]


def _check_shape_norm_autofit(shape: Any) -> Optional[int]:
    """Return fontScale (e.g. 75000 = 75%) if shape has <a:normAutofit fontScale=.../> shrinking text."""
    try:
        A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
        txBody = shape._element.find(f".//{{{A_NS}}}bodyPr")
        if txBody is not None:
            naf = txBody.find(f"{{{A_NS}}}normAutofit")
            if naf is not None:
                fs = naf.get("fontScale")
                if fs and fs.isdigit():
                    return int(fs)
    except Exception:
        pass
    return None


def _inspect_picture_ppi(shape: Any, w_in: float, h_in: float, slide_area_sq_in: float) -> Optional[Dict[str, Any]]:
    """Compute effective PPI and slide area fraction for a picture shape."""
    try:
        px_w, px_h = shape.image.size
    except Exception:
        try:
            from PIL import Image

            with Image.open(io.BytesIO(shape.image.blob)) as im:
                px_w, px_h = im.size
        except Exception:
            return None
    if w_in <= 0.05 or h_in <= 0.05:
        return None
    eff_ppi = round(min(px_w / w_in, px_h / h_in), 1)
    area_ratio = round((w_in * h_in) / max(slide_area_sq_in, 1.0), 3)
    # Ignore tiny template corner logos (< 0.65 in wide and high)
    is_tiny_logo = w_in < 0.7 and h_in < 0.7
    return {
        "shape": shape.name,
        "px_size": [px_w, px_h],
        "size_in": [round(w_in, 2), round(h_in, 2)],
        "effective_ppi": eff_ppi,
        "area_ratio": area_ratio,
        "low_ppi_warning": (not is_tiny_logo) and (eff_ppi < MIN_EFFECTIVE_PPI),
        "small_area_warning": (not is_tiny_logo) and (area_ratio < MIN_FIGURE_AREA_RATIO),
    }


def _audit_pdf_directly(pdf_path: Path, declared_fonts: List[str]) -> Dict[str, Any]:
    """Direct PDF font embedding & tofu audit when render_record.json isn't provided yet."""
    audit: Dict[str, Any] = {
        "pdf_checked": False,
        "embedded_fonts": [],
        "unembedded_fonts": [],
        "font_substitutions_detected": [],
        "tofu_or_replacement_glyph_count": 0,
        "tofu_pages": [],
    }
    if not pdf_path.is_file():
        return audit
    audit["pdf_checked"] = True
    pdffonts_bin = shutil.which("pdffonts")
    if pdffonts_bin:
        rc, out, _ = run_cmd([pdffonts_bin, str(pdf_path)], timeout=20)
        if rc == 0 and out.strip():
            seen_emb, seen_unemb = set(), set()
            for ln in out.splitlines()[2:]:
                parts = ln.split()
                if len(parts) < 6:
                    continue
                cname = parts[0].split("+", 1)[1] if "+" in parts[0] else parts[0]
                yn = [p for p in parts[1:] if p in ("yes", "no")]
                emb = yn[0] if yn else "yes"
                if emb == "yes":
                    if cname not in seen_emb:
                        seen_emb.add(cname)
                        audit["embedded_fonts"].append(cname)
                else:
                    if cname not in seen_unemb:
                        seen_unemb.add(cname)
                        audit["unembedded_fonts"].append(cname)
            emb_compact = re.sub(r"[\s\-_]+", "", " ".join(audit["embedded_fonts"]).lower())
            for decl in declared_fonts:
                dc = re.sub(r"[\s\-_]+", "", decl.lower())
                if dc and dc not in emb_compact:
                    audit["font_substitutions_detected"].append({"declared_in_pptx": decl, "embedded_in_pdf": audit["embedded_fonts"][:8]})
    try:
        import fitz  # type: ignore

        tofu_re = re.compile(r"[\ufffd\u25a1\u25af]")
        with fitz.open(str(pdf_path)) as doc:
            for i, pg in enumerate(doc, start=1):
                hits = len(tofu_re.findall(pg.get_text("text") or ""))
                if hits > 0:
                    audit["tofu_or_replacement_glyph_count"] += hits
                    audit["tofu_pages"].append(i)
    except Exception:
        pass
    return audit


def check_deck(
    pptx_path: Optional[Path],
    evidence_index: Dict[str, Any],
    plan: Optional[Dict[str, Any]],
    case_profile: Optional[Dict[str, Any]],
    env_caps: Optional[Dict[str, Any]],
    template_profile: Optional[Dict[str, Any]],
    render_record: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    emu = 914400.0
    full_paper_text = "\n".join(p.get("text", "") for p in evidence_index.get("pages", []))
    valid_refs = set(evidence_index.get("valid_ref_ids") or [])
    schematic_refs = {
        f["canonical_id"]
        for f in evidence_index.get("figures", [])
        if f.get("canonical_id") and f.get("is_schematic_likely")
    }

    constraints = (case_profile or {}).get("constraints") or {}
    max_slides = constraints.get("max_slides") or ((plan or {}).get("deck_meta") or {}).get("max_slides")
    min_slides = constraints.get("min_slides")

    schema_errors = _validate_slide_plan_schema(plan) if plan else []

    if not pptx_path or not pptx_path.is_file():
        return {
            "checked_at": utc_now_iso(),
            "status": "no_pptx",
            "pptx_path": str(pptx_path) if pptx_path else None,
            "schema_errors": schema_errors,
            "summary": {
                "passed": False,
                "hard_error_count": 1 + len(schema_errors),
                "warning_count": 0,
            },
            "errors": ["PPTX file not found for inspection."],
            "warnings": [],
        }

    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER

    prs = Presentation(str(pptx_path))
    slide_w_in = prs.slide_width / emu
    slide_h_in = prs.slide_height / emu
    slide_count = len(prs.slides)

    # Template preservation check
    template_check: Dict[str, Any] = {"template_checked": False}
    if template_profile and template_profile.get("inspected"):
        tw = template_profile.get("slide_width_in")
        th = template_profile.get("slide_height_in")
        tmpl_layout_names = {l["name"] for l in template_profile.get("layouts", [])}
        used_layouts = [s.slide_layout.name for s in prs.slides]
        dim_match = abs(slide_w_in - tw) < 0.05 and abs(slide_h_in - th) < 0.05
        layouts_from_tmpl = all(ln in tmpl_layout_names for ln in used_layouts) if tmpl_layout_names else True
        template_check = {
            "template_checked": True,
            "dimensions_preserved": dim_match,
            "expected_dimensions_in": [tw, th],
            "actual_dimensions_in": [round(slide_w_in, 3), round(slide_h_in, 3)],
            "layouts_from_template": layouts_from_tmpl,
            "used_layouts": used_layouts,
            "master_shapes_count": len(prs.slide_master.shapes),
        }

    font_check = _check_fonts(pptx_path, env_caps)

    plan_slides = (plan or {}).get("slides") or []
    per_slide: List[Dict[str, Any]] = []
    errors: List[str] = []
    warnings: List[str] = []

    if max_slides and slide_count > max_slides:
        errors.append(f"Slide count {slide_count} exceeds max_slides limit {max_slides}.")
    if min_slides and slide_count < min_slides:
        warnings.append(f"Slide count {slide_count} is below min_slides hint {min_slides}.")

    total_fig_mismatches = 0
    total_unverified_nums = 0
    overflow_slide_nums: List[int] = []
    no_evidence_slide_nums: List[int] = []
    missing_notes_slide_nums: List[int] = []
    high_overlap_notes_slides: List[int] = []
    tiny_font_slide_nums: List[int] = []
    overlap_shape_slides: List[int] = []
    placeholder_leak_slides: List[int] = []
    low_ppi_slides: List[int] = []
    small_image_slides: List[int] = []
    autofit_shrink_slides: List[int] = []
    low_bullet_slides: List[int] = []
    missing_visual_errors: List[str] = []
    content_parity_errors: List[str] = []
    exponent_stripped_errors: List[str] = []
    stale_locator_errors: List[str] = []
    truncation_errors: List[str] = []
    formula_fidelity_errors: List[str] = []
    binding_warnings: List[str] = []
    truncated_caption_slides: List[int] = []
    native_table_slide_nums: List[int] = []
    figure_slide_nums: List[int] = []
    content_title_geoms: List[Dict[str, Any]] = []
    schematic_warnings: List[Dict[str, Any]] = []

    # Pre-index scientific notation mantissas that ALWAYS carry ×10^E in the paper (catches stripped exponents)
    sci_only_mantissas: Dict[str, str] = {}
    if full_paper_text.strip():
        sci_pat = re.compile(r"(\d+\.\d{2,})\s*(?:[×x·]\s*10(?:\s*\^?\s*[+-−]?\d+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)|[eE][+-−]\d+)")
        for sm in sci_pat.finditer(full_paper_text):
            mant = sm.group(1)
            full_tok = re.sub(r"\s+", "", sm.group(0))
            if mant not in sci_only_mantissas:
                bare_hits = 0
                for bm in re.finditer(rf"(?<![\d.]){re.escape(mant)}(?![\d.])", full_paper_text):
                    after = full_paper_text[bm.end() : bm.end() + 14]
                    if not re.match(r"^\s*(?:[×x·]\s*10|[eE][+-−]\d)", after):
                        bare_hits += 1
                        break
                if bare_hits == 0:
                    sci_only_mantissas[mant] = full_tok

    fig_by_cid = {f.get("canonical_id"): f for f in (evidence_index.get("figures") or []) if f.get("canonical_id")}
    tab_by_cid = {t.get("canonical_id"): t for t in (evidence_index.get("tables") or []) if t.get("canonical_id")}
    _STOP_BIND = {
        "this", "that", "with", "from", "have", "were", "been", "into", "over", "under", "more", "than",
        "shows", "show", "shown", "figure", "table", "model", "models", "results", "result", "paper",
        "method", "using", "across", "between", "their", "these", "which", "where", "when",
        "also", "both", "each", "only", "compared", "comparison", "baseline", "value", "values", "data",
    }
    _DANGLING_TRUNC_RE = re.compile(r"(?:\|\s*(?:Sec|pp|p|Fig|Eq|Tab)\.|\b(?:Sec|pp|vs|Fig|Eq)\.)\s*$", re.IGNORECASE)

    slide_area_sq_in = slide_w_in * slide_h_in
    source_locator_re = re.compile(r"\b(?:Source|Ref|Evidence|Fig\.?|Figure|Table|Sec\.?|Section|p\.\s*\d+|页|图\d+|表\d+|来源)", re.IGNORECASE)

    for idx, slide in enumerate(prs.slides, start=1):
        ps = plan_slides[idx - 1] if idx - 1 < len(plan_slides) else None
        is_title_slide = (idx == 1) and (
            (ps and ps.get("role") == "title") or ("title" in slide.slide_layout.name.lower() and "content" not in slide.slide_layout.name.lower())
        )

        visible_texts: List[str] = []
        body_texts_for_notes_cmp: List[str] = []
        shape_boxes: List[Tuple[str, Tuple[float, float, float, float]]] = []
        slide_overflows: List[Dict[str, Any]] = []
        slide_tiny_fonts: List[Dict[str, Any]] = []
        slide_pic_metrics: List[Dict[str, Any]] = []
        slide_placeholder_leaks: List[str] = []
        slide_autofit_shrinks: List[Dict[str, Any]] = []
        slide_raw_math_tokens: List[str] = []
        slide_truncation_defects: List[Dict[str, str]] = []
        out_of_bounds: List[str] = []
        slide_pic_count = 0
        slide_table_count = 0
        body_para_count = 0
        has_eq_card = False

        for sh in slide.shapes:
            l_in = sh.left / emu
            t_in = sh.top / emu
            w_in = sh.width / emu
            h_in = sh.height / emu
            r_in = l_in + w_in
            b_in = t_in + h_in

            is_footer_ph = sh.is_placeholder and sh.placeholder_format.type in (
                PP_PLACEHOLDER.FOOTER,
                PP_PLACEHOLDER.DATE,
                PP_PLACEHOLDER.SLIDE_NUMBER,
            )

            # Check canvas bounds (allow small tolerance 0.15 in)
            if l_in < -0.15 or t_in < -0.15 or r_in > slide_w_in + 0.15 or b_in > slide_h_in + 0.15:
                if w_in < slide_w_in * 0.98:  # ignore full-bleed background shapes
                    out_of_bounds.append(f"{sh.name}: ({l_in:.2f},{t_in:.2f})-({r_in:.2f},{b_in:.2f})")

            # Track content boxes for overlap check (skip decorative thin lines/bars/full backgrounds)
            is_decorative = (w_in < 0.35 or h_in < 0.12 or (w_in > slide_w_in * 0.92 and h_in > slide_h_in * 0.85))
            if not is_decorative and not is_footer_ph:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    shape_boxes.append((sh.name, (l_in, t_in, r_in, b_in), "text"))
                elif sh.shape_type == 13:
                    shape_boxes.append((sh.name, (l_in, t_in, r_in, b_in), "picture"))
                elif sh.has_table:
                    shape_boxes.append((sh.name, (l_in, t_in, r_in, b_in), "table"))

            # Image effective PPI & area check
            if sh.shape_type == 13:
                if not (w_in < 0.7 and h_in < 0.7):
                    slide_pic_count += 1
                pm = _inspect_picture_ppi(sh, w_in, h_in, slide_area_sq_in)
                if pm:
                    slide_pic_metrics.append(pm)
            if sh.has_table:
                slide_table_count += 1

            if sh.has_text_frame:
                raw_txt = sh.text_frame.text.strip()
                if not raw_txt:
                    continue
                visible_texts.append(raw_txt)

                # Residual placeholder / draft leak scan & raw ASCII math lint
                for m_leak in _PLACEHOLDER_LEAK_RE.finditer(raw_txt):
                    slide_placeholder_leaks.append(f"{sh.name}: '{m_leak.group(0)}'")
                if not is_footer_ph:
                    for mt in _find_raw_ascii_math(raw_txt):
                        if mt not in slide_raw_math_tokens:
                            slide_raw_math_tokens.append(mt)
                    # Hard check: detect ellipsis truncation, unbalanced parens/brackets, or dangling half-sentences
                    for td in detect_truncation_defects(raw_txt):
                        td_rec = {"shape": sh.name, **td}
                        slide_truncation_defects.append(td_rec)
                        truncation_errors.append(
                            f"Slide {idx} ({sh.name}): {td['kind']} -> '{td['snippet']}'"
                        )

                # Hidden normAutofit shrink check
                af_scale = _check_shape_norm_autofit(sh)
                if af_scale is not None and af_scale < 85000:
                    slide_autofit_shrinks.append({"shape": sh.name, "font_scale_pct": round(af_scale / 1000.0, 1)})

                is_source_line = (
                    raw_txt.startswith("Source:")
                    or bool(re.match(r"^\d+\s*(?:/\s*\d+)?$", raw_txt))
                    or is_footer_ph
                )
                is_source_caption = (
                    is_source_line
                    or (
                        len(raw_txt) <= 220
                        and (
                            any(k in sh.name.lower() for k in ("citation", "metric", "evidence bar", "source"))
                            or (t_in > slide_h_in * 0.78 and h_in <= 0.86 and len(raw_txt) <= 185)
                        )
                    )
                )
                if not is_source_caption and not is_footer_ph:
                    body_texts_for_notes_cmp.append(raw_txt)

                # Determine font size per paragraph for overflow & tiny font check
                is_title_sh = sh.is_placeholder and sh.placeholder_format.type in (
                    PP_PLACEHOLDER.TITLE,
                    PP_PLACEHOLDER.CENTER_TITLE,
                )
                if is_title_sh and not is_title_slide:
                    al = None
                    if sh.text_frame.paragraphs:
                        al = str(sh.text_frame.paragraphs[0].alignment) if sh.text_frame.paragraphs[0].alignment is not None else "INHERITED"
                    content_title_geoms.append({"slide": idx, "left_in": round(l_in, 2), "top_in": round(t_in, 2), "alignment": al})
                default_pt = 26.0 if is_title_sh else (12.0 if is_source_line else 16.0)
                paras_spec: List[Tuple[str, float, bool]] = []
                min_seen_pt = None

                for p in sh.text_frame.paragraphs:
                    ptxt = p.text.strip()
                    if not ptxt:
                        continue
                    run_pts = [r.font.size.pt for r in p.runs if r.font.size is not None]
                    if not run_pts and p.font.size is not None:
                        run_pts = [p.font.size.pt]
                    p_pt = min(run_pts) if run_pts else default_pt
                    is_bold = any(bool(r.font.bold) for r in p.runs) or bool(p.font.bold) or is_title_sh
                    paras_spec.append((ptxt, p_pt, is_bold))
                    if min_seen_pt is None or p_pt < min_seen_pt:
                        min_seen_pt = p_pt

                if min_seen_pt is not None and not is_footer_ph:
                    # HARD FLOOR: ALL non-master readable text (body, titles, tables, captions, metric strips, equations, Source:) >= 14pt!
                    thresh = 13.8
                    if min_seen_pt < thresh:
                        slide_tiny_fonts.append(
                            {
                                "shape": sh.name,
                                "kind": "source_line" if is_source_line else "readable_text",
                                "min_font_pt": round(min_seen_pt, 1),
                                "threshold_pt": thresh,
                                "text_preview": raw_txt[:60],
                            }
                        )
                if not is_title_sh and not is_footer_ph and not is_source_caption and sh.shape_type != 1:
                    body_para_count += len(paras_spec)
                elif sh.shape_type == 1 and not is_footer_ph:
                    has_eq_card = True

                if not is_footer_ph and paras_spec:
                    if w_in < 0.5 or h_in < 0.15:
                        out_of_bounds.append(f"collapsed_shape:{sh.name}(w={w_in:.2f}in,h={h_in:.2f}in)")
                        errors.append(f"Slide {idx} shape '{sh.name}' has collapsed geometry ({w_in:.2f}in x {h_in:.2f}in).")
                    else:
                        ov, used_pt, avail_pt = estimate_box_overflow(
                            paras_spec, w_in, h_in, line_spacing=1.18 if is_title_sh else 1.22, para_gap_pt=4.0 if is_title_sh else 5.5
                        )
                        if ov and (not is_source_caption or used_pt > avail_pt * 2.0):
                            slide_overflows.append(
                                {
                                    "shape": sh.name,
                                    "estimated_height_pt": used_pt,
                                    "available_height_pt": avail_pt,
                                    "box_in": [round(w_in, 2), round(h_in, 2)],
                                    "text_preview": raw_txt[:80],
                                }
                            )
                            if h_in < 0.90 and used_pt > avail_pt * 2.0:
                                errors.append(
                                    f"Slide {idx} shape '{sh.name}' severely overflows small box ({used_pt:.0f}pt > {avail_pt:.0f}pt in {w_in:.2f}x{h_in:.2f}in) — likely placeholder misrouting."
                                )

            if sh.has_table:
                tbl = sh.table
                min_tbl_pt: Optional[float] = None
                for row in tbl.rows:
                    row_txt = " ".join(c.text.strip() for c in row.cells if c.text.strip())
                    if row_txt:
                        visible_texts.append(row_txt)
                        body_texts_for_notes_cmp.append(row_txt)
                        for m_leak in _PLACEHOLDER_LEAK_RE.finditer(row_txt):
                            slide_placeholder_leaks.append(f"{sh.name}: '{m_leak.group(0)}'")
                        for mt in _find_raw_ascii_math(row_txt):
                            if mt not in slide_raw_math_tokens:
                                slide_raw_math_tokens.append(mt)
                    for cell in row.cells:
                        ct = cell.text.strip()
                        if not ct:
                            continue
                        for td in detect_truncation_defects(ct):
                            slide_truncation_defects.append({"shape": sh.name, **td})
                            truncation_errors.append(f"Slide {idx} ({sh.name} cell): {td['kind']} -> '{td['snippet']}'")
                        for p in cell.text_frame.paragraphs:
                            r_pts = [r.font.size.pt for r in p.runs if r.font.size is not None]
                            if not r_pts and p.font.size is not None:
                                r_pts = [p.font.size.pt]
                            for pt_v in r_pts:
                                if min_tbl_pt is None or pt_v < min_tbl_pt:
                                    min_tbl_pt = pt_v
                if min_tbl_pt is not None and min_tbl_pt < 13.8:
                    slide_tiny_fonts.append(
                        {
                            "shape": sh.name,
                            "kind": "table_cell",
                            "min_font_pt": round(min_tbl_pt, 1),
                            "threshold_pt": 13.8,
                        }
                    )

        # Overlap check between content shapes on this slide (picture-text, text-text, table-text)
        overlaps_here: List[Dict[str, Any]] = []
        for i in range(len(shape_boxes)):
            for j in range(i + 1, len(shape_boxes)):
                n1, r1, k1 = shape_boxes[i]
                n2, r2, k2 = shape_boxes[j]
                area = _rect_overlap_area(r1, r2)
                min_thresh = 0.15 if ("picture" in (k1, k2) or "table" in (k1, k2)) else 0.35
                if area > min_thresh:
                    overlaps_here.append({"shape_a": n1, "kind_a": k1, "shape_b": n2, "kind_b": k2, "overlap_sq_in": round(area, 2)})

        slide_all_text = "\n".join(visible_texts)

        # Evidence presence check
        has_ev = False
        if ps is not None:
            has_ev = bool(ps.get("evidence"))
        else:
            has_ev = bool(source_locator_re.search(slide_all_text))
        if not has_ev and not is_title_slide:
            no_evidence_slide_nums.append(idx)

        # Figure / Table reference grounding check
        mentions = extract_ref_mentions(slide_all_text)
        if ps:
            vis_ref = (ps.get("visual") or {}).get("ref_id")
            if vis_ref:
                cid = normalize_ref_id(vis_ref)
                if cid:
                    mentions.append((vis_ref, cid))
            for ev in ps.get("evidence") or []:
                if ev.get("ref_id"):
                    cid = normalize_ref_id(ev["ref_id"])
                    if cid:
                        mentions.append((ev["ref_id"], cid))

        fig_mismatches: List[Dict[str, str]] = []
        scanned_pages_list = evidence_index.get("scanned_pages") or []
        seen_cids = set()
        for raw_ref, cid in mentions:
            if cid in seen_cids:
                continue
            seen_cids.add(cid)
            if valid_refs and (cid not in valid_refs) and (parent_ref_id(cid) not in valid_refs):
                # If the paper has scanned/image-only pages AND the ref string appears verbatim in native text
                # (e.g., native p. 7 cross-referencing "Fig. 2" which lies on scanned p. 8), do not hard-fail.
                if scanned_pages_list and re.search(rf"\b{re.escape(raw_ref)}\b", full_paper_text, re.IGNORECASE):
                    continue
                fig_mismatches.append({"raw": raw_ref, "canonical_id": cid})
        total_fig_mismatches += len(fig_mismatches)

        # Schematic vs data check
        if ps:
            vis = ps.get("visual") or {}
            v_cid = normalize_ref_id(vis.get("ref_id") or "") if vis.get("ref_id") else None
            if v_cid and (v_cid in schematic_refs or parent_ref_id(v_cid) in schematic_refs):
                if ps.get("role") == "main_result" and not vis.get("is_schematic"):
                    schematic_warnings.append(
                        {
                            "slide": idx,
                            "ref_id": vis.get("ref_id"),
                            "note": "Slide role is main_result but visual caption matches schematic/overview keywords; verify it is not presented as experimental data.",
                        }
                    )

        # Numeric & unit fidelity check (includes table cells!)
        # Exclude slide number text like "3 / 10" and Source line
        check_num_text = "\n".join(body_texts_for_notes_cmp)
        num_claims = extract_numeric_claims(check_num_text)
        unverified_nums: List[Dict[str, str]] = []
        if full_paper_text.strip():
            for nc in num_claims:
                ok, reason = numeric_claim_in_source(nc, full_paper_text)
                if not ok:
                    unverified_nums.append({"raw": nc["raw"], "number": nc["number"], "unit": nc["unit"], "reason": reason})
        total_unverified_nums += len(unverified_nums)

        # Verbatim Unicode unit check (detect ASCII degradation like uM/um/us/+- when source uses μM/μm/μs/±)
        ascii_unit_degradations: List[Dict[str, str]] = []
        if full_paper_text.strip():
            unicode_pairs = [
                (r"(?<![A-Za-z])uM\b", "uM", ("μM", "µM")),
                (r"(?<![A-Za-z])um\b", "um", ("μm", "µm")),
                (r"(?<![A-Za-z])us\b", "us", ("μs", "µs")),
                (r"(?<![A-Za-z])uL\b", "uL", ("μL", "µL")),
                (r"\+\-", "+-", ("±",)),
            ]
            for pat_u, asc_tok, uni_toks in unicode_pairs:
                if any(ut in full_paper_text for ut in uni_toks) and re.search(pat_u, check_num_text):
                    ascii_unit_degradations.append({"found_ascii": asc_tok, "expected_unicode": uni_toks[0]})

        # Proper noun / specialized technical identifier grounding check
        ungrounded_proper_nouns: List[str] = []
        if full_paper_text.strip():
            grounding_corpus = (full_paper_text + "\n" + ((case_profile or {}).get("task_md_excerpt") or "")).lower()
            ent_cands = set(re.findall(r"\b(?:[A-Z][a-z]+[A-Z][A-Za-z0-9\-]*|[A-Z]{2,}[0-9\-]+[A-Za-z0-9\-\.]*)\b", check_num_text))
            ignore_ents = {"PPTX", "PDF", "PNG", "SVG", "OMML", "DPI", "PPI", "CSV", "JSON", "XML", "RGB", "URL", "DOI", "QA", "Q&A"}
            for ent in sorted(ent_cands):
                if ent in ignore_ents or len(ent) < 4:
                    continue
                parts = [p for p in re.split(r"[-/]", ent) if len(p) >= 2]
                if ent.lower() in grounding_corpus or ent.replace("-", " ").lower() in grounding_corpus:
                    continue
                if len(parts) >= 2 and all(p.lower() in grounding_corpus for p in parts):
                    continue
                ungrounded_proper_nouns.append(ent)

        # Slide-order title alignment check against slide_plan.json
        if ps and not is_title_slide:
            plan_title_exp = (ps.get("title") or "").strip()
            slide_title_found = ""
            for sh_t in slide.shapes:
                if sh_t.is_placeholder and sh_t.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) and sh_t.has_text_frame:
                    slide_title_found = sh_t.text_frame.text.strip()
                    break
            def _norm_t_cmp(s: str) -> str:
                return re.sub(r"[_^{}]", "", s.replace("\u00A0", " ")).strip().lower()

            if plan_title_exp and slide_title_found and _norm_t_cmp(plan_title_exp)[:28] != _norm_t_cmp(slide_title_found)[:28]:
                errors.append(
                    f"Slide {idx} order/title mismatch: PPTX has '{slide_title_found[:40]}' vs slide_plan '{plan_title_exp[:40]}'."
                )

        # Speaker notes check
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        overlap_ratio = lexical_overlap_ratio("\n".join(body_texts_for_notes_cmp), notes_txt) if notes_txt else 0.0
        if not notes_txt:
            missing_notes_slide_nums.append(idx)
        elif overlap_ratio > MAX_NOTES_OVERLAP:
            high_overlap_notes_slides.append(idx)

        if slide_overflows or out_of_bounds:
            overflow_slide_nums.append(idx)
        if slide_tiny_fonts:
            tiny_font_slide_nums.append(idx)
        if overlaps_here:
            overlap_shape_slides.append(idx)
        if slide_placeholder_leaks:
            placeholder_leak_slides.append(idx)
        if any(pm["low_ppi_warning"] for pm in slide_pic_metrics):
            low_ppi_slides.append(idx)
        if any(pm["small_area_warning"] for pm in slide_pic_metrics):
            small_image_slides.append(idx)
        if slide_autofit_shrinks:
            autofit_shrink_slides.append(idx)

        # Also check equation XML inside mc:AlternateContent (BOTH <mc:Fallback> <a:t> AND <mc:Choice> OMML <m:t>) with html.unescape()!
        omml_choice_texts: List[str] = []
        eq_fallback_spaced_texts: List[str] = []
        try:
            xml_str = slide._element.xml
            for m_fb in re.finditer(r"<mc:Fallback[^>]*>(.*?)</mc:Fallback>", xml_str, re.DOTALL):
                runs_fb = [html.unescape(r) for r in re.findall(r"<a:t[^>]*>([^<]*)</a:t>", m_fb.group(1))]
                fb_txt = "".join(runs_fb)
                if fb_txt:
                    visible_texts.append(fb_txt)
                    eq_fallback_spaced_texts.append(" ".join(r for r in runs_fb if r.strip()))
                    for mt in _find_raw_ascii_math(fb_txt):
                        if mt not in slide_raw_math_tokens:
                            slide_raw_math_tokens.append(mt)
            for m_ch in re.finditer(r"<mc:Choice[^>]*>(.*?)</mc:Choice>", xml_str, re.DOTALL):
                runs_ch = [html.unescape(r) for r in re.findall(r"<m:t[^>]*>([^<]*)</m:t>", m_ch.group(1))]
                ch_txt = " ".join(r for r in runs_ch if r.strip())
                if ch_txt:
                    omml_choice_texts.append(ch_txt)
        except Exception:
            pass

        # Claim-reference consistency check: every Eq. N / Fig. N / Table N cited in title/claim must appear on this slide!
        slide_claim_ref_gaps: List[str] = []
        if ps and not is_title_slide:
            targets = _extract_claim_ref_targets(ps.get("title") or "", ps.get("claim") or "")
            on_slide_non_title = "\n".join(visible_texts)
            eq_labels_on_slide = " ".join(
                f"{(eq.get('label') or '')} {(eq.get('unicode_fallback') or '')}"
                for eq in (ps.get("equations") or [])
            )
            on_slide_eq_corpus = f"{on_slide_non_title}\n{eq_labels_on_slide}"
            for eq_n in targets["equations"]:
                # Accept "(N)", "Eq. N", OR an explicit range "Eqs. M–K" (M <= N <= K) in equations card, body, or caption
                non_title_body = "\n".join(body_texts_for_notes_cmp) + "\n" + eq_labels_on_slide
                covered_eqs = set(_extract_claim_ref_targets("", non_title_body)["equations"])
                if eq_n not in covered_eqs and not re.search(rf"(?:\({eq_n}\)|\bEq(?:uation)?s?\.?\s*\(?{eq_n}\)?)", non_title_body, re.IGNORECASE):
                    slide_claim_ref_gaps.append(f"Eq. {eq_n} cited in title/claim but not shown on slide {idx}")
            vis_cid = normalize_ref_id((ps.get("visual") or {}).get("ref_id") or "") or ""
            for ft_cid in targets["fig_tables"]:
                if ft_cid == vis_cid or parent_ref_id(ft_cid) == vis_cid:
                    continue
                on_slide_cids = {c for _, c in extract_ref_mentions(on_slide_eq_corpus)}
                if ft_cid not in on_slide_cids and parent_ref_id(ft_cid) not in on_slide_cids:
                    slide_claim_ref_gaps.append(f"{ft_cid} cited in title/claim but missing on slide {idx}")

        if slide_table_count > 0:
            native_table_slide_nums.append(idx)
        if slide_pic_count > 0:
            figure_slide_nums.append(idx)

        # Hard check: declared visual.kind=='figure'/'table' MUST actually render a picture/table in PPTX!
        if ps is not None:
            vis_p = ps.get("visual") or {}
            sid_p = ps.get("slide_id", f"S{idx:02d}")
            wants_fig = (vis_p.get("kind") == "figure") or bool(vis_p.get("fig_id") or ps.get("fig_id"))
            wants_tbl = (vis_p.get("kind") == "table") or bool(vis_p.get("table_data") or vis_p.get("table") or ps.get("table") or ps.get("table_data"))
            if wants_fig and slide_pic_count == 0:
                missing_visual_errors.append(
                    f"Slide {idx} ({sid_p}): declares figure visual ({vis_p.get('ref_id') or vis_p.get('fig_id') or 'unspecified'}) but PPTX has 0 pictures."
                )
            if wants_tbl and slide_table_count == 0:
                missing_visual_errors.append(
                    f"Slide {idx} ({sid_p}): declares table visual ({vis_p.get('ref_id') or 'unspecified'}) but PPTX has 0 tables."
                )

        # Hard check: Content parity between slide_plan.json and rendered PPTX (ZERO silent loss of table rows / right_column_bullets / equations / bullets!)
        slide_all_norm = re.sub(r"[^a-z0-9]", "", html.unescape(slide_all_text + "\n" + "\n".join(visible_texts)).lower())
        slide_eq_norm = _norm_eq_match_key(slide_all_text + "\n" + "\n".join(visible_texts) + "\n" + "\n".join(omml_choice_texts))
        notes_norm = re.sub(r"[^a-z0-9]", "", notes_txt.lower())
        if ps is not None and not is_title_slide:
            sid_p = ps.get("slide_id", f"S{idx:02d}")
            # 0. Table row parity HARD ERROR: slide_plan.table_data.rows MUST ALL render on the PPTX table (no silent truncation!)
            vis_tbl_p = ps.get("visual") or {}
            tdata_p = vis_tbl_p.get("table_data") if vis_tbl_p.get("kind") == "table" else None
            if isinstance(tdata_p, dict) and tdata_p.get("rows"):
                planned_data_rows = len(tdata_p.get("rows") or [])
                has_hdr_p = bool(tdata_p.get("headers"))
                actual_tbl_shapes = [sh_t.table for sh_t in slide.shapes if sh_t.has_table]
                if actual_tbl_shapes:
                    actual_data_rows = max(len(t_s.rows) - (1 if has_hdr_p else 0) for t_s in actual_tbl_shapes)
                    if actual_data_rows < planned_data_rows:
                        content_parity_errors.append(
                            f"Slide {idx} ({sid_p}): table row parity mismatch — slide_plan declares {planned_data_rows} data row(s) but PPTX rendered only {actual_data_rows} (silent row truncation forbidden!)."
                        )
            rcb_list = [b.strip() for b in (ps.get("right_column_bullets") or []) if b and b.strip()]
            dropped_rcb = 0
            for rb in rcb_list:
                rb_key = re.sub(r"[^a-z0-9]", "", rb.lower())[:22]
                if len(rb_key) >= 8 and rb_key not in slide_all_norm:
                    dropped_rcb += 1
            if dropped_rcb > 0:
                content_parity_errors.append(
                    f"Slide {idx} ({sid_p}): {dropped_rcb}/{len(rcb_list)} right_column_bullets silently dropped from PPTX."
                )
            eq_list_p = ps.get("equations") or []
            if eq_list_p:
                missing_eqs = 0
                for eq_p in eq_list_p[:3]:
                    fb_raw = eq_p.get("unicode_fallback") or ""
                    lbl_raw = eq_p.get("label") or ""
                    fb_k = _norm_eq_match_key(fb_raw)[:14]
                    lbl_k = _norm_eq_match_key(lbl_raw)
                    matched_fb = (len(fb_k) >= 3 and fb_k in slide_eq_norm) or (len(lbl_k) >= 3 and lbl_k in slide_eq_norm)
                    if not matched_fb and len(fb_k) >= 3:
                        missing_eqs += 1
                    # Also audit <mc:Choice> OMML text against JSON-mangled control chars (e.g. \rho -> 'ho', \theta -> 'heta')
                    if omml_choice_texts and fb_raw:
                        ch_joined = " ".join(omml_choice_texts)
                        for sym_u, bad_frag in (("ρ", "ho"), ("θ", "heta"), ("τ", "au")):
                            if sym_u in fb_raw and sym_u not in ch_joined and re.search(rf"\({bad_frag}\)|\b{bad_frag}\b", ch_joined):
                                content_parity_errors.append(
                                    f"Slide {idx} ({sid_p}): OMML <mc:Choice> corrupted '{sym_u}' into '{bad_frag}' (unescaped JSON backslash in LaTeX)."
                                )
                                break
                    # Formula symbol-count & critical operator preservation check (e.g. inf/sup/min/max/sum terms never dropped)
                    src_expr = (eq_p.get("latex") or "").strip() or fb_raw
                    src_toks = extract_formula_symbol_tokens(src_expr, strip_label=lbl_raw)
                    if len(src_toks) >= 3:
                        rend_pptx_corpus = "\n".join(visible_texts + eq_fallback_spaced_texts + omml_choice_texts)
                        rend_toks = extract_formula_symbol_tokens(rend_pptx_corpus, strip_label=lbl_raw)
                        rend_pool = list(rend_toks)
                        matched_cnt = 0
                        for st in src_toks:
                            if st in rend_pool:
                                rend_pool.remove(st)
                                matched_cnt += 1
                        crit_ops = {"inf", "sup", "min", "max", "lim", "limsup", "liminf", "∑", "∏", "∫"}
                        dropped_ops = [op for op in crit_ops if op in src_toks and op not in rend_toks]
                        if dropped_ops:
                            formula_fidelity_errors.append(
                                f"Slide {idx} ({sid_p}): formula '{lbl_raw or src_expr[:30]}' dropped operator(s) {dropped_ops} in rendered PPTX."
                            )
                        elif matched_cnt < len(src_toks) - 1 and matched_cnt < int(len(src_toks) * 0.85):
                            formula_fidelity_errors.append(
                                f"Slide {idx} ({sid_p}): formula '{lbl_raw or src_expr[:30]}' lost symbols ({matched_cnt}/{len(src_toks)} matched in PPTX)."
                            )
                if missing_eqs > 0:
                    content_parity_errors.append(
                        f"Slide {idx} ({sid_p}): {missing_eqs}/{len(eq_list_p[:3])} planned equation(s) missing from PPTX."
                    )
            lb_list = [b.strip() for b in (ps.get("bullets") or []) if b and b.strip()]
            silently_lost = 0
            for lb in lb_list:
                lb_key = re.sub(r"[^a-z0-9]", "", lb.lower())[:22]
                if len(lb_key) >= 8 and (lb_key not in slide_all_norm) and (lb_key not in notes_norm):
                    silently_lost += 1
            if silently_lost > 0:
                content_parity_errors.append(
                    f"Slide {idx} ({sid_p}): {silently_lost}/{len(lb_list)} planned bullet(s) missing from both PPTX slide and speaker notes."
                )

        # Hard check: Scientific exponent stripping (e.g. mantissa shown without "×10^E" when paper only reports scientific notation)
        if sci_only_mantissas:
            slide_vis_joined = "\n".join(visible_texts)
            for mant, full_tok in sci_only_mantissas.items():
                for sm_s in re.finditer(rf"(?<![\d.]){re.escape(mant)}(?![\d.])", slide_vis_joined):
                    after_s = slide_vis_joined[sm_s.end() : sm_s.end() + 18]
                    if not re.match(r"^\s*(?:[×x·]\s*10|[eE][+-−]\d|10[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻])", after_s):
                        exponent_stripped_errors.append(
                            f"Slide {idx}: scientific exponent stripped on '{mant}' (source paper reports '{full_tok}')."
                        )
                        break

        # Check stale appendix evidence locators & figure/theorem binding consistency
        slide_binding_issues: List[str] = []
        if ps is not None and not is_title_slide:
            sid_p = ps.get("slide_id", f"S{idx:02d}")
            vis_p = ps.get("visual") or {}
            vis_cid_b = normalize_ref_id(vis_p.get("ref_id") or "") or ""
            slide_body_low = " ".join([ps.get("title") or "", ps.get("claim") or ""] + (ps.get("bullets") or []) + (ps.get("right_column_bullets") or [])).lower()
            for ev_item in ps.get("evidence") or []:
                ev_loc = f"{ev_item.get('ref_id') or ''} {ev_item.get('locator') or ''}"
                for _, ev_cid in extract_ref_mentions(ev_loc):
                    t_meta = tab_by_cid.get(ev_cid)
                    f_meta = fig_by_cid.get(ev_cid)
                    is_app = bool((t_meta and t_meta.get("is_appendix")) or (f_meta and f_meta.get("is_appendix")))
                    if is_app and vis_cid_b and ev_cid != vis_cid_b and parent_ref_id(ev_cid) != vis_cid_b:
                        if ev_cid.replace("_", " ") not in slide_body_low and (t_meta or f_meta).get("display_id", "").lower() not in slide_body_low:
                            stale_locator_errors.append(
                                f"Slide {idx} ({sid_p}): stale appendix locator '{ev_item.get('locator')}' does not match visual '{vis_p.get('ref_id')}' or slide body."
                            )
            if vis_p.get("kind") == "figure" and vis_cid_b in fig_by_cid:
                f_meta = fig_by_cid[vis_cid_b]
                m_texts = [m.get("text", "") if isinstance(m, dict) else str(m) for m in (f_meta.get("in_text_mentions") or [])]
                fig_corpus = f"{f_meta.get('caption') or ''} {' '.join(m_texts)}".lower()
                fig_toks = {w for w in re.findall(r"[a-z]{4,}", fig_corpus) if w not in _STOP_BIND}
                sl_toks = {w for w in re.findall(r"[a-z]{4,}", slide_body_low) if w not in _STOP_BIND}
                if len(fig_toks) >= 5 and len(sl_toks) >= 4 and len(fig_toks & sl_toks) == 0:
                    msg_b = f"Slide {idx} ({sid_p}): bound figure {f_meta.get('display_id')} (p. {f_meta.get('page')}) shares 0 domain keywords with slide claim/bullets — verify figure binding!"
                    slide_binding_issues.append(msg_b)
                    binding_warnings.append(msg_b)
                # Subpanel consistency check: if embedding subpanel='right' while text explicitly cites '-left' (or vice versa)
                emb_sub = (vis_p.get("subpanel") or "").strip().lower()
                if emb_sub in ("left", "right"):
                    opp = "right" if emb_sub == "left" else "left"
                    fnum = str(f_meta.get("number") or "")
                    if fnum and re.search(rf"\bfig(?:ure)?\.?\s*{re.escape(fnum)}\s*[-–]?\s*{opp}\b", slide_body_low):
                        msg_sp = f"Slide {idx} ({sid_p}): embeds {f_meta.get('display_id')}-{emb_sub} but slide text cites {f_meta.get('display_id')}-{opp}."
                        slide_binding_issues.append(msg_sp)
                        binding_warnings.append(msg_sp)
            # Inline Figure/Table page-number consistency check (e.g. '(Fig. 3-right, p. 10)' when Fig. 3 is on p. 8!)
            for pm_ref in re.finditer(r"\b(Fig(?:ure)?\.?|Table|Tab\.?)\s*([SIVX\d]+)(?:\s*[-–]\s*(?:left|right|[a-z]))?\s*,\s*p\.\s*(\d{1,3})\b", " ".join(visible_texts), re.IGNORECASE):
                ref_raw = f"{pm_ref.group(1)} {pm_ref.group(2)}"
                cited_pg = int(pm_ref.group(3))
                rcid = normalize_ref_id(ref_raw)
                meta_r = fig_by_cid.get(rcid) or tab_by_cid.get(rcid) if rcid else None
                if meta_r and meta_r.get("page") and int(meta_r["page"]) != cited_pg:
                    msg_pg = f"Slide {idx} ({sid_p}): cites '{pm_ref.group(0)}' but {meta_r.get('display_id')} is on p. {meta_r['page']} (not p. {cited_pg})."
                    slide_binding_issues.append(msg_pg)
                    binding_warnings.append(msg_pg)
            if full_paper_text.strip():
                for th_m in re.finditer(r"\b(Theorem|Proposition|Lemma|Corollary)\s+([A-Z0-9]+(?:\.\d+)?)\b", " ".join(visible_texts)):
                    th_str = f"{th_m.group(1)} {th_m.group(2)}"
                    if not re.search(rf"\b{re.escape(th_m.group(1))}\s+{re.escape(th_m.group(2))}\b", full_paper_text, re.IGNORECASE):
                        msg_t = f"Slide {idx} ({sid_p}): '{th_str}' not found verbatim in source PDF text."
                        slide_binding_issues.append(msg_t)
                        binding_warnings.append(msg_t)

        # Truncated caption / Source lint
        for vt in visible_texts:
            vts = vt.strip()
            if (vts.startswith("Source:") or re.match(r"^(?:\[Schematic\]\s*)?(?:Fig|Table)", vts, re.I)) and _DANGLING_TRUNC_RE.search(vts):
                if idx not in truncated_caption_slides:
                    truncated_caption_slides.append(idx)

        # Low-bullet (over-evicted / thin slide) check on standard & figure content slides
        visible_bullet_est = max(0, body_para_count - (1 if (ps and (ps.get("claim") or "").strip()) else 0))
        is_full_figure_only = bool(ps and (ps.get("layout_hint") == "figure_focus"))
        if not is_title_slide and slide_table_count == 0 and not is_full_figure_only:
            if visible_bullet_est < 2 and not (has_eq_card and visible_bullet_est >= 1):
                low_bullet_slides.append(idx)

        per_slide.append(
            {
                "slide_number": idx,
                "slide_id": ps.get("slide_id") if ps else f"S{idx:02d}",
                "layout": slide.slide_layout.name,
                "has_evidence": has_ev,
                "picture_count": slide_pic_count,
                "table_count": slide_table_count,
                "visible_bullet_count": visible_bullet_est,
                "figure_ref_mismatches": fig_mismatches,
                "binding_issues": slide_binding_issues,
                "numeric_claims_checked": len(num_claims),
                "unverified_numbers": unverified_nums,
                "ascii_unit_degradations": ascii_unit_degradations,
                "raw_ascii_math_tokens": slide_raw_math_tokens,
                "claim_ref_gaps": slide_claim_ref_gaps,
                "ungrounded_proper_nouns": ungrounded_proper_nouns,
                "overflows": slide_overflows,
                "out_of_bounds": out_of_bounds,
                "tiny_fonts": slide_tiny_fonts,
                "shape_overlaps": overlaps_here,
                "picture_metrics": slide_pic_metrics,
                "placeholder_leaks": slide_placeholder_leaks,
                "truncation_defects": slide_truncation_defects,
                "autofit_shrinks": slide_autofit_shrinks,
                "notes_char_count": len(notes_txt),
                "notes_overlap_ratio": overlap_ratio,
                "_on_slide_text_only": slide_all_text,
                "_all_text_and_notes": slide_all_text + "\n" + notes_txt,
            }
        )

    # Cross-slide content title alignment & position drift audit
    title_alignment_drift = False
    title_drift_details: Dict[str, Any] = {"checked_slides": len(content_title_geoms), "drift_detected": False}
    if len(content_title_geoms) >= 2:
        lefts = [g["left_in"] for g in content_title_geoms]
        tops = [g["top_in"] for g in content_title_geoms]
        aligns = sorted({g["alignment"] for g in content_title_geoms})
        pos_drift = (max(lefts) - min(lefts) > 0.20) or (max(tops) - min(tops) > 0.20)
        align_drift = len(aligns) > 1
        title_alignment_drift = pos_drift or align_drift
        title_drift_details = {
            "checked_slides": len(content_title_geoms),
            "drift_detected": title_alignment_drift,
            "left_range_in": [min(lefts), max(lefts)],
            "top_range_in": [min(tops), max(tops)],
            "alignments": aligns,
        }

    # Integrate rendered PNG pixel audit, render-driven PDF bbox layout audit & exported PDF font/tofu audit
    rendered_pixel_audit = (render_record or {}).get("rendered_pixel_audit") or {}
    rendered_pdf_layout_audit = (render_record or {}).get("rendered_pdf_layout_audit")
    if not rendered_pdf_layout_audit and pptx_path.with_suffix(".pdf").is_file():
        try:
            from render_and_record import _audit_rendered_pdf_layout

            rendered_pdf_layout_audit = _audit_rendered_pdf_layout(pptx_path.with_suffix(".pdf"))
        except Exception:
            rendered_pdf_layout_audit = {}
    rendered_pdf_layout_audit = rendered_pdf_layout_audit or {}

    pdf_font_audit = (render_record or {}).get("pdf_font_and_tofu_audit")
    if not pdf_font_audit and pptx_path.with_suffix(".pdf").is_file():
        pdf_font_audit = _audit_pdf_directly(pptx_path.with_suffix(".pdf"), font_check.get("declared_fonts") or [])
    pdf_font_audit = pdf_font_audit or {}

    # Scan exported PDF page text for raw ASCII math AND post-render formula symbol-count fidelity
    pdf_for_math = Path(render_record["pdf_path"]) if (render_record and render_record.get("pdf_path")) else pptx_path.with_suffix(".pdf")
    if pdf_for_math.is_file():
        try:
            import fitz  # type: ignore

            with fitz.open(str(pdf_for_math)) as doc:
                for p_i, pg in enumerate(doc):
                    if p_i < len(per_slide):
                        ptxt = pg.get_text("text") or ""
                        for mt in _find_raw_ascii_math(ptxt):
                            if mt not in per_slide[p_i]["raw_ascii_math_tokens"]:
                                per_slide[p_i]["raw_ascii_math_tokens"].append(mt)
                        # Compare rendered PDF formula symbols against planned equations[]
                        ps_eqs = (plan_slides[p_i].get("equations") or []) if p_i < len(plan_slides) else []
                        if ps_eqs:
                            pdf_toks = extract_formula_symbol_tokens(ptxt)
                            sid_p = per_slide[p_i].get("slide_id", f"S{p_i + 1:02d}")
                            for eq_p in ps_eqs[:3]:
                                lbl_raw = (eq_p.get("label") or "").strip()
                                cand_exprs = [
                                    s for s in (
                                        (eq_p.get("latex") or "").strip(),
                                        (eq_p.get("unicode_fallback") or "").strip(),
                                    )
                                    if s
                                ]
                                if not cand_exprs:
                                    continue
                                crit_ops = {"inf", "sup", "min", "max", "lim", "limsup", "liminf", "∑", "∏", "∫"}
                                best_ratio = -1.0
                                best_mc = 0
                                best_total = 0
                                best_dropped: List[str] = []
                                best_expr = cand_exprs[0]
                                for expr_c in cand_exprs:
                                    c_toks = extract_formula_symbol_tokens(expr_c, strip_label=lbl_raw)
                                    if len(c_toks) < 3:
                                        continue
                                    pool = list(pdf_toks)
                                    pdf_blob = " ".join(pdf_toks)
                                    mc = 0
                                    for st in c_toks:
                                        if st in pool:
                                            pool.remove(st)
                                            mc += 1
                                        elif st not in crit_ops and st in pdf_blob:
                                            # LibreOffice renders native subscripts/superscripts without '_' (e.g. L_DPO -> LDPO, y_w -> yw)
                                            mc += 1
                                    ratio = mc / max(1, len(c_toks))
                                    dropped = [op for op in crit_ops if op in c_toks and op not in pdf_toks]
                                    if (not dropped and best_dropped) or (bool(dropped) == bool(best_dropped) and ratio > best_ratio):
                                        best_ratio = ratio
                                        best_mc = mc
                                        best_total = len(c_toks)
                                        best_dropped = dropped
                                        best_expr = expr_c
                                if best_total < 3:
                                    continue
                                if best_dropped:
                                    msg_f = f"Slide {p_i + 1} ({sid_p}): formula '{lbl_raw or best_expr[:30]}' dropped operator(s) {best_dropped} in rendered PDF."
                                    if msg_f not in formula_fidelity_errors:
                                        formula_fidelity_errors.append(msg_f)
                                elif best_mc < best_total - 1 and best_mc < int(best_total * 0.80):
                                    msg_f = f"Slide {p_i + 1} ({sid_p}): formula '{lbl_raw or best_expr[:30]}' lost symbols in rendered PDF ({best_mc}/{best_total} matched)."
                                    if msg_f not in formula_fidelity_errors:
                                        formula_fidelity_errors.append(msg_f)
        except Exception:
            pass

    # Compute key_result_coverage BOTH strictly on-slide (visible text+tables) AND across slides+notes
    deck_corpus_on_slide = "\n".join(s.pop("_on_slide_text_only", "") for s in per_slide)
    deck_corpus_all = "\n".join(s.pop("_all_text_and_notes", "") for s in per_slide)
    krc = evidence_index.get("key_results_checklist") or {}
    krc_tables = krc.get("tables") or []
    total_table_nums = 0
    covered_table_nums = 0
    on_slide_covered_table_nums = 0
    per_table_cov: List[Dict[str, Any]] = []
    for kt in krc_tables:
        knums = kt.get("key_numbers") or []
        if not knums:
            continue
        cov_here = [kn for kn in knums if kn in deck_corpus_all or kn.rstrip("%") in deck_corpus_all]
        cov_on_slide = [kn for kn in knums if kn in deck_corpus_on_slide or kn.rstrip("%") in deck_corpus_on_slide]
        total_table_nums += len(knums)
        covered_table_nums += len(cov_here)
        on_slide_covered_table_nums += len(cov_on_slide)
        per_table_cov.append(
            {
                "display_id": kt.get("display_id"),
                "on_slide_covered": len(cov_on_slide),
                "covered": len(cov_here),
                "total": len(knums),
            }
        )
    all_claim_ref_gaps = [g for s in per_slide for g in (s.get("claim_ref_gaps") or [])]
    on_slide_cov_ratio = round(on_slide_covered_table_nums / max(total_table_nums, 1), 3) if total_table_nums else None
    key_result_coverage = {
        "claim_ref_gaps": all_claim_ref_gaps,
        "claim_ref_gaps_count": len(all_claim_ref_gaps),
        "on_slide_table_numbers_covered": on_slide_covered_table_nums,
        "on_slide_table_coverage_ratio": on_slide_cov_ratio,
        "main_table_numbers_covered": covered_table_nums,
        "main_table_numbers_total": total_table_nums,
        "main_table_coverage_ratio": round(covered_table_nums / max(total_table_nums, 1), 3) if total_table_nums else None,
        "per_table": per_table_cov,
    }

    # Compute main result/experiment section coverage from evidence_index['result_sections']
    result_sections = evidence_index.get("result_sections") or []
    core_sections = [rs for rs in result_sections if rs.get("role") == "core_section"]
    deck_low_slide = deck_corpus_on_slide.lower()
    cited_pages_all: set = set()
    for sl_p in plan_slides:
        for ev_p in sl_p.get("evidence") or []:
            if ev_p.get("page"):
                try:
                    cited_pages_all.add(int(ev_p["page"]))
                except Exception:
                    pass
    covered_sections: List[Dict[str, Any]] = []
    uncovered_sections: List[Dict[str, Any]] = []
    for cs in core_sections:
        hdg = cs.get("heading") or ""
        hdg_clean = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", hdg).strip().lower()
        h_toks = [w for w in re.findall(r"[a-z]{4,}", hdg_clean) if w not in _STOP_BIND]
        s_figs = [f.lower() for f in (cs.get("figures") or [])]
        s_tabs = [t.lower() for t in (cs.get("tables") or [])]
        hit_fig_tab = any(ft in deck_low_slide for ft in (s_figs + s_tabs))
        hit_toks = sum(1 for w in h_toks if w in deck_low_slide)
        tok_need = 1 if len(h_toks) <= 2 else 2
        hit_page_and_tok = any(p in cited_pages_all for p in range(int(cs.get("start_page") or 0), int(cs.get("end_page") or 0) + 1)) and (hit_toks >= 1 or not h_toks)
        is_cov = hit_fig_tab or (h_toks and hit_toks >= tok_need) or hit_page_and_tok
        entry_s = {
            "section_id": cs.get("section_id"),
            "heading": hdg,
            "pages": [cs.get("start_page"), cs.get("end_page")],
            "figures": cs.get("figures") or [],
            "tables": cs.get("tables") or [],
            "key_sentence": cs.get("key_sentence") or "",
        }
        if is_cov:
            covered_sections.append(entry_s)
        else:
            uncovered_sections.append(entry_s)
    section_cov_ratio = round(len(covered_sections) / max(len(core_sections), 1), 3) if core_sections else None
    section_coverage = {
        "core_sections_total": len(core_sections),
        "covered_count": len(covered_sections),
        "uncovered_count": len(uncovered_sections),
        "section_coverage_ratio": section_cov_ratio,
        "covered_sections": covered_sections,
        "uncovered_sections": uncovered_sections,
    }

    # Layout diversity & native table presence audit
    content_slide_records = [s for s in per_slide if s["slide_number"] > 1]
    content_layout_kinds = {
        f"{s['layout']}|pic={int(s['picture_count'] > 0)}|tbl={int(s['table_count'] > 0)}"
        for s in content_slide_records
    }
    has_paper_tables = bool(evidence_index.get("tables"))
    layout_diversity = {
        "content_slide_count": len(content_slide_records),
        "unique_content_layouts": len(content_layout_kinds),
        "native_table_slide_count": len(native_table_slide_nums),
        "native_table_slides": native_table_slide_nums,
        "figure_slide_count": len(figure_slide_nums),
        "paper_has_tables": has_paper_tables,
    }

    # Aggregate raw ASCII math, min image PPI, rendered overlaps, tight spacing & rendered <14pt elements
    raw_math_slides = [s["slide_number"] for s in per_slide if s.get("raw_ascii_math_tokens")]
    total_raw_math_tokens = sum(len(s.get("raw_ascii_math_tokens") or []) for s in per_slide)
    all_ppis = [
        pm["effective_ppi"]
        for s in per_slide
        for pm in (s.get("picture_metrics") or [])
        if pm.get("effective_ppi") is not None
    ]
    min_image_ppi = round(min(all_ppis), 1) if all_ppis else None

    rendered_overlap_slides = rendered_pdf_layout_audit.get("overlap_slides") or []
    rendered_overlap_count = int(rendered_pdf_layout_audit.get("total_overlaps") or 0)
    rendered_image_overlap_count = int(rendered_pdf_layout_audit.get("image_overlap_count") or 0)
    rendered_low_contrast_slides = rendered_pdf_layout_audit.get("low_contrast_slides") or []
    rendered_low_contrast_count = int(rendered_pdf_layout_audit.get("total_low_contrast_spans") or 0)
    rendered_tight_spacing_slides = rendered_pdf_layout_audit.get("tight_spacing_slides") or []
    rendered_tight_gaps_count = int(rendered_pdf_layout_audit.get("total_tight_gaps") or 0)
    rendered_oob_slides = rendered_pdf_layout_audit.get("oob_slides") or []
    rendered_sub_font_slides = rendered_pdf_layout_audit.get("sub_threshold_font_slides") or []
    rendered_sub_14pt_elements = int(rendered_pdf_layout_audit.get("total_sub_threshold_elements") or 0)

    # Check unexpected Arial/Calibri or hardcoded Linux fallback (e.g. Carlito) overrides in slide XML when template declares another theme font
    tmpl_fonts = [f.lower() for f in ((template_profile or {}).get("theme_fonts") or []) if f]
    slide_xml_fonts: set = set()
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            for nm in zf.namelist():
                if nm.startswith("ppt/slides/slide") and nm.endswith(".xml"):
                    sx = zf.read(nm).decode("utf-8", errors="ignore")
                    for m_f in re.finditer(r'typeface="([^"]+)"', sx):
                        tf_v = m_f.group(1).strip().lower()
                        if tf_v and not tf_v.startswith("+"):
                            slide_xml_fonts.add(tf_v)
    except Exception:
        pass
    arial_calibri_leaks: List[str] = []
    explicit_fallback_overrides: List[str] = []
    if tmpl_fonts:
        if not any(tf in ("arial", "calibri") for tf in tmpl_fonts):
            for bad_f in ("arial", "calibri"):
                if bad_f in slide_xml_fonts:
                    arial_calibri_leaks.append(bad_f)
        for fb_f in ("carlito", "caladea", "liberation sans", "liberation serif"):
            if fb_f in slide_xml_fonts and fb_f not in tmpl_fonts:
                explicit_fallback_overrides.append(fb_f)

    bottom_ws_slides = rendered_pixel_audit.get("bottom_whitespace_warning_slides") or []
    border_clip_slides = rendered_pixel_audit.get("border_clip_warning_slides") or []
    pdf_tofu_count = int(pdf_font_audit.get("tofu_or_replacement_glyph_count") or 0)
    pdf_unembedded = pdf_font_audit.get("unembedded_fonts") or []

    if missing_visual_errors:
        errors.extend(missing_visual_errors)
    if content_parity_errors:
        errors.extend(content_parity_errors)
    if exponent_stripped_errors:
        errors.extend(exponent_stripped_errors)
    if stale_locator_errors:
        errors.extend(stale_locator_errors)
    if truncation_errors:
        errors.extend(truncation_errors[:12])
    if formula_fidelity_errors:
        errors.extend(formula_fidelity_errors[:8])
    if rendered_low_contrast_slides:
        errors.append(
            f"Render-driven contrast audit detected {rendered_low_contrast_count} low-contrast text span(s) (< 4.5:1 WCAG) on slide(s): {rendered_low_contrast_slides}."
        )
    if binding_warnings:
        warnings.extend(binding_warnings[:6])
    if truncated_caption_slides:
        warnings.append(f"Dangling/truncated caption or Source: abbreviation detected on slides: {truncated_caption_slides}.")
    if uncovered_sections:
        unc_names = [u["heading"] for u in uncovered_sections[:5]]
        warnings.append(f"Uncovered core paper section(s) ({len(uncovered_sections)}/{len(core_sections)}): {unc_names}.")
    if total_fig_mismatches > 0:
        errors.append(f"{total_fig_mismatches} figure/table reference(s) do not exist in evidence_index.json.")
    if no_evidence_slide_nums:
        errors.append(f"Slides missing evidence locators: {no_evidence_slide_nums}.")
    if rendered_overlap_slides:
        errors.append(
            f"Render-driven PDF audit detected {rendered_overlap_count} real text/image/table overlap(s) (>1pt / >16 sq pt) on slide(s): {rendered_overlap_slides}."
        )
    if rendered_tight_spacing_slides:
        warnings.append(
            f"Render-driven PDF audit detected {rendered_tight_gaps_count} tight vertical gap(s) (<4pt) on slide(s): {rendered_tight_spacing_slides}."
        )
    if rendered_oob_slides:
        errors.append(f"Render-driven PDF audit detected out-of-bounds text on slide(s): {rendered_oob_slides}.")
    if overflow_slide_nums:
        warnings.append(f"Predicted text overflow or out-of-bounds shapes on slides: {overflow_slide_nums}.")
    if total_unverified_nums > 0:
        warnings.append(f"{total_unverified_nums} number+unit claim(s) could not be matched verbatim in paper text; verify manually.")
    if tiny_font_slide_nums:
        warnings.append(f"Below-threshold PPTX font sizes (<14pt) detected on slides: {tiny_font_slide_nums}.")
    if rendered_sub_font_slides:
        warnings.append(f"Render-driven PDF audit detected {rendered_sub_14pt_elements} sub-14pt readable element(s) on slide(s): {rendered_sub_font_slides}.")
    if raw_math_slides:
        warnings.append(f"Residual raw ASCII math tokens (_ / ^) detected ({total_raw_math_tokens} tokens) on slides: {raw_math_slides}.")
    if low_bullet_slides:
        warnings.append(f"Thin/over-evicted content slides (<2 visible bullets) detected on slides: {low_bullet_slides}.")
    if on_slide_cov_ratio is not None and on_slide_cov_ratio < 0.80:
        warnings.append(
            f"On-slide main-table key-result coverage is {on_slide_cov_ratio:.1%} (<80% target; slides+notes={key_result_coverage['main_table_coverage_ratio']}); keep primary numbers visible on slides rather than only in notes."
        )
    if has_paper_tables and len(native_table_slide_nums) == 0:
        warnings.append("Paper contains data table(s) but deck rendered 0 native editable tables; consider rendering at least one key result table natively.")
    if len(content_slide_records) >= 4 and len(content_layout_kinds) <= 1:
        warnings.append("All content slides repeat an identical layout/visual structure; vary layouts by content type (figure, native table, two-column, equations).")
    if all_claim_ref_gaps:
        warnings.append(f"Claim-reference consistency gaps ({len(all_claim_ref_gaps)}): {all_claim_ref_gaps[:5]}.")
    if arial_calibri_leaks:
        warnings.append(f"Unexpected generic font leak(s) {arial_calibri_leaks} detected inside non-Arial/Calibri template.")
    if explicit_fallback_overrides:
        warnings.append(f"Explicit host fallback font(s) {explicit_fallback_overrides} hardcoded on slide runs instead of inheriting template theme fonts.")
    if overlap_shape_slides:
        large_ov_slides = [
            s["slide_number"]
            for s in per_slide
            if any(
                o.get("overlap_sq_in", 0) > (0.35 if ("picture" in (o.get("kind_a"), o.get("kind_b")) or "table" in (o.get("kind_a"), o.get("kind_b"))) else 1.0)
                for o in s.get("shape_overlaps") or []
            )
        ]
        if large_ov_slides:
            errors.append(f"Severe shape/image/table collisions detected on slides: {large_ov_slides}.")
        else:
            warnings.append(f"Minor shape bounding-box collisions detected on slides: {overlap_shape_slides}.")
    if placeholder_leak_slides:
        errors.append(f"Residual draft/placeholder tokens (TODO/TBD/DRAFT/Placeholder) detected on slides: {placeholder_leak_slides}.")
    ascii_unit_slides = [s["slide_number"] for s in per_slide if s.get("ascii_unit_degradations")]
    if ascii_unit_slides:
        warnings.append(f"ASCII unit degradation (e.g. uM/um/us instead of paper Unicode μM/μm/μs) on slides: {ascii_unit_slides}.")
    ungrounded_ent_slides = [s["slide_number"] for s in per_slide if s.get("ungrounded_proper_nouns")]
    if ungrounded_ent_slides:
        warnings.append(f"Potentially ungrounded technical proper nouns on slides: {ungrounded_ent_slides}.")
    if low_ppi_slides:
        warnings.append(f"Low effective image resolution (<120 PPI) detected on slides: {low_ppi_slides}.")
    if small_image_slides:
        warnings.append(f"Small figure area (<8% of slide canvas) detected on slides: {small_image_slides}.")
    if autofit_shrink_slides:
        warnings.append(f"Hidden normAutofit text shrink (<85%) detected on slides: {autofit_shrink_slides}.")
    if title_alignment_drift:
        warnings.append(f"Content-slide title position or alignment drift detected across deck: {title_drift_details}.")
    if bottom_ws_slides:
        warnings.append(f"Large bottom-half whitespace (<1.5% ink in y=55%-86%) on rendered slides: {bottom_ws_slides}.")
    if border_clip_slides:
        warnings.append(f"Content touching slide edge border on rendered slides: {border_clip_slides}.")
    if pdf_tofu_count > 0:
        warnings.append(f"Exported PDF contains {pdf_tofu_count} tofu/replacement glyph(s) on pages {pdf_font_audit.get('tofu_pages')}.")
    if pdf_unembedded:
        warnings.append(f"Exported PDF contains unembedded font(s): {pdf_unembedded}.")
    if missing_notes_slide_nums:
        warnings.append(f"Missing speaker notes on slides: {missing_notes_slide_nums}.")
    if high_overlap_notes_slides:
        warnings.append(f"High lexical overlap (>0.55) between slide text and speaker notes on slides: {high_overlap_notes_slides}.")
    if font_check["missing_fonts"]:
        warnings.append(f"Declared fonts not installed on host: {font_check['missing_fonts']}.")
    if template_check.get("template_checked") and not template_check.get("dimensions_preserved"):
        errors.append("Built PPTX dimensions do not match the provided template.")
    if schema_errors:
        errors.extend([f"slide_plan schema: {e}" for e in schema_errors[:10]])

    summary = {
        "passed": len(errors) == 0,
        "slide_count": slide_count,
        "max_slides": max_slides,
        "slide_count_ok": (max_slides is None) or (slide_count <= max_slides),
        "slides_without_evidence": len(no_evidence_slide_nums),
        "figure_ref_mismatches": total_fig_mismatches,
        "unverified_numbers": total_unverified_nums,
        "ascii_unit_degradation_slides": len(ascii_unit_slides),
        "raw_ascii_math_slides": len(raw_math_slides),
        "raw_ascii_math_tokens_total": total_raw_math_tokens,
        "ungrounded_proper_noun_slides": len(ungrounded_ent_slides),
        "overflow_slides": len(overflow_slide_nums),
        "tiny_font_slides": len(tiny_font_slide_nums),
        "rendered_sub_14pt_elements": rendered_sub_14pt_elements,
        "rendered_overlap_count": rendered_overlap_count,
        "rendered_image_overlap_count": rendered_image_overlap_count,
        "rendered_overlap_slides": len(rendered_overlap_slides),
        "rendered_low_contrast_count": rendered_low_contrast_count,
        "rendered_low_contrast_slides": len(rendered_low_contrast_slides),
        "truncation_errors_count": len(truncation_errors),
        "formula_fidelity_errors_count": len(formula_fidelity_errors),
        "rendered_tight_spacing_count": rendered_tight_gaps_count,
        "rendered_tight_spacing_slides": len(rendered_tight_spacing_slides),
        "rendered_oob_slides": len(rendered_oob_slides),
        "missing_visual_errors_count": len(missing_visual_errors),
        "content_parity_errors_count": len(content_parity_errors),
        "exponent_stripped_errors_count": len(exponent_stripped_errors),
        "stale_locator_errors_count": len(stale_locator_errors),
        "binding_warnings_count": len(binding_warnings),
        "truncated_caption_slides": len(truncated_caption_slides),
        "section_coverage_ratio": section_cov_ratio,
        "uncovered_sections_count": len(uncovered_sections),
        "low_bullet_slides": len(low_bullet_slides),
        "native_table_slides": len(native_table_slide_nums),
        "unique_content_layouts": len(content_layout_kinds),
        "shape_overlap_slides": len(overlap_shape_slides),
        "placeholder_leak_slides": len(placeholder_leak_slides),
        "low_ppi_slides": len(low_ppi_slides),
        "min_image_ppi": min_image_ppi,
        "small_image_slides": len(small_image_slides),
        "autofit_shrink_slides": len(autofit_shrink_slides),
        "title_alignment_drift": title_alignment_drift,
        "bottom_whitespace_warning_slides": len(bottom_ws_slides),
        "border_clip_warning_slides": len(border_clip_slides),
        "pdf_tofu_glyphs": pdf_tofu_count,
        "pdf_unembedded_fonts": len(pdf_unembedded),
        "arial_calibri_leaks": arial_calibri_leaks,
        "explicit_fallback_font_overrides": explicit_fallback_overrides,
        "claim_ref_gaps_count": len(all_claim_ref_gaps),
        "on_slide_table_coverage_ratio": on_slide_cov_ratio,
        "main_table_coverage_ratio": key_result_coverage["main_table_coverage_ratio"],
        "missing_notes_slides": len(missing_notes_slide_nums),
        "high_overlap_notes_slides": len(high_overlap_notes_slides),
        "missing_fonts_count": len(font_check["missing_fonts"]),
        "schematic_warnings_count": len(schematic_warnings),
        "hard_error_count": len(errors),
        "warning_count": len(warnings),
    }

    return {
        "checked_at": utc_now_iso(),
        "status": "pass" if len(errors) == 0 else "fail",
        "pptx_path": str(pptx_path),
        "summary": summary,
        "template_preservation": template_check,
        "layout_diversity": layout_diversity,
        "title_alignment_check": title_drift_details,
        "font_check": font_check,
        "rendered_pixel_audit": rendered_pixel_audit,
        "rendered_pdf_layout_audit": rendered_pdf_layout_audit,
        "pdf_font_and_tofu_audit": pdf_font_audit,
        "key_result_coverage": key_result_coverage,
        "section_coverage": section_coverage,
        "content_parity_errors": content_parity_errors,
        "exponent_stripped_errors": exponent_stripped_errors,
        "binding_warnings": binding_warnings,
        "schematic_warnings": schematic_warnings,
        "schema_errors": schema_errors,
        "errors": errors,
        "warnings": warnings,
        "slides": per_slide,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate academic PPTX against evidence_index.json and constraints.")
    parser.add_argument("--pptx", default=None, help="Path to PPTX (default: read from build_report.json)")
    parser.add_argument("--evidence", default=None, help="Path to evidence_index.json")
    parser.add_argument("--plan", default=None, help="Path to slide_plan.json (optional; omit for baseline PPTX audit)")
    parser.add_argument("--no-plan", action="store_true", help="Ignore slide_plan.json even if present in work_dir")
    parser.add_argument("--work-dir", default=None, help="Work directory")
    parser.add_argument("--out", default=None, help="Output report JSON path (default: <work_dir>/validation_report.json)")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero if hard errors exist")
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir)
    work_dir = paths["work_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)

    ev_path = Path(args.evidence) if args.evidence else (work_dir / "evidence_index.json")
    evidence_index = read_json(ev_path) if ev_path.is_file() else {}

    plan = None
    if not args.no_plan:
        plan_path = Path(args.plan) if args.plan else (work_dir / "slide_plan.json")
        if plan_path.is_file():
            plan = read_json(plan_path)

    case_profile = read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else None
    env_caps = read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else None
    template_profile = read_json(work_dir / "template_profile.json") if (work_dir / "template_profile.json").is_file() else None
    render_record = read_json(work_dir / "render_record.json") if (work_dir / "render_record.json").is_file() else None

    pptx_path = Path(args.pptx) if args.pptx else None
    if pptx_path is None and (work_dir / "build_report.json").is_file():
        br = read_json(work_dir / "build_report.json")
        if br.get("output_pptx"):
            pptx_path = Path(br["output_pptx"])

    report = check_deck(pptx_path, evidence_index, plan, case_profile, env_caps, template_profile, render_record=render_record)
    budget_info = emit_budget_heartbeat(work_dir, "step3_check_deck")
    report["budget"] = budget_info
    out_path = Path(args.out) if args.out else (work_dir / "validation_report.json")
    write_json(out_path, report)

    print(
        json.dumps(
            {
                "status": report["status"],
                "summary": report["summary"],
                "errors": report["errors"],
                "warnings": report["warnings"],
                "budget": budget_info,
                "report_path": str(out_path),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    if args.strict and report["summary"]["hard_error_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
