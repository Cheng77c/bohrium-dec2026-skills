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
import io
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    SKILL_ROOT,
    emit_budget_heartbeat,
    estimate_box_overflow,
    extract_numeric_claims,
    extract_ref_mentions,
    get_runtime_paths,
    lexical_overlap_ratio,
    list_installed_fonts,
    normalize_ref_id,
    numeric_claim_in_source,
    parent_ref_id,
    read_json,
    run_cmd,
    utc_now_iso,
    write_json,
)

_PLACEHOLDER_LEAK_RE = re.compile(
    r"(?:\b(?:TODO\s*:|TBD|FIXME)\b|\bDRAFT\b|\(draft\)|lorem\s+ipsum|点击添加|Click\s+to\s+add|\[Placeholder|\[insert)",
)
_RAW_MATH_SKIP_RE = re.compile(
    r"https?://\S+|(?<![A-Za-z0-9])(?:\.{0,2}/|(?:work|output|input|dev|app|scripts|extracted_figures|previews)/)[A-Za-z0-9_./-]+|\b[A-Za-z0-9_.-]+\.(?:png|jpg|jpeg|pdf|pptx|json|csv|py|md|yaml|yml|tex|txt)\b",
    re.IGNORECASE,
)
_RAW_ASCII_MATH_RE = re.compile(
    r"(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱ0-9\)\]][_^]\{[^}\n]{1,24}\})"
    r"|(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱ0-9\)]\^(?:\([^)\n]{1,18}\)|[+-−]?\d+[A-Za-z]?|[+-−]|[A-Za-z]))"
    r"|(?:(?<![A-Za-z0-9_/.])(?:[A-Za-zα-ωΑ-Ωϕϵϑϰϱ]{1,2}|pi|kappa|alpha|beta|gamma|delta|theta|sigma|lambda|omega|KL)_(?:[+-−]?\d+|[A-Za-z0-9α-ωΑ-Ωϕϵϑϰϱ]{1,6})(?![A-Za-z0-9_]))"
)


def _find_raw_ascii_math(text: str) -> List[str]:
    """Detect residual unformatted ASCII math tokens like x_i, k_B, f_{-1}, e^(-E), 10^4, P^D_ex."""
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
                if name.startswith("ppt/theme/"):
                    xml_txt = zf.read(name).decode("utf-8", errors="ignore")
                    # Active Latin/EA/CS theme fonts only (skip unused script fallback table)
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


def _validate_slide_plan_schema(plan: Dict[str, Any]) -> List[str]:
    schema_path = SKILL_ROOT / "schemas" / "slide_plan.schema.json"
    if not schema_path.is_file():
        return []
    try:
        import jsonschema  # type: ignore

        schema = read_json(schema_path)
        validator = jsonschema.Draft202012Validator(schema)
        errs = []
        for e in sorted(validator.iter_errors(plan), key=lambda x: list(x.path)):
            loc = ".".join(str(p) for p in e.path) or "<root>"
            errs.append(f"{loc}: {e.message}")
        return errs[:30]
    except ImportError:
        return []
    except Exception as exc:
        return [f"schema_validation_exception: {exc}"]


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
        "low_ppi_warning": (not is_tiny_logo) and (eff_ppi < 120.0),
        "small_area_warning": (not is_tiny_logo) and (area_ratio < 0.08),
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
    content_title_geoms: List[Dict[str, Any]] = []
    schematic_warnings: List[Dict[str, Any]] = []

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
        out_of_bounds: List[str] = []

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
                    shape_boxes.append((sh.name, (l_in, t_in, r_in, b_in)))
                elif sh.shape_type == 13 or sh.has_table:
                    shape_boxes.append((sh.name, (l_in, t_in, r_in, b_in)))

            # Image effective PPI & area check
            if sh.shape_type == 13:
                pm = _inspect_picture_ppi(sh, w_in, h_in, slide_area_sq_in)
                if pm:
                    slide_pic_metrics.append(pm)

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

                if min_seen_pt is not None:
                    # HARD FLOOR: ALL readable text (body, titles, captions, metric strips, equations) >= 14pt; ONLY Source/footer >= 12pt
                    thresh = 11.8 if is_source_line else 13.8
                    if min_seen_pt < thresh:
                        slide_tiny_fonts.append(
                            {
                                "shape": sh.name,
                                "kind": "source_or_footer" if is_source_line else "readable_text",
                                "min_font_pt": round(min_seen_pt, 1),
                                "threshold_pt": thresh,
                                "text_preview": raw_txt[:60],
                            }
                        )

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
                        if not cell.text.strip():
                            continue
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

        # Overlap check between content shapes on this slide
        overlaps_here: List[Dict[str, Any]] = []
        for i in range(len(shape_boxes)):
            for j in range(i + 1, len(shape_boxes)):
                n1, r1 = shape_boxes[i]
                n2, r2 = shape_boxes[j]
                area = _rect_overlap_area(r1, r2)
                if area > 0.35:  # > 0.35 sq inches genuine collision
                    overlaps_here.append({"shape_a": n1, "shape_b": n2, "overlap_sq_in": round(area, 2)})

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
        elif overlap_ratio > 0.55:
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

        # Also check equation fallback XML inside mc:AlternateContent (python-pptx .text omits mc:Fallback runs!)
        try:
            xml_str = slide._element.xml
            for m_fb in re.finditer(r"<mc:Fallback[^>]*>(.*?)</mc:Fallback>", xml_str, re.DOTALL):
                fb_txt = "".join(re.findall(r"<a:t[^>]*>([^<]*)</a:t>", m_fb.group(1)))
                if fb_txt:
                    visible_texts.append(fb_txt)
                    for mt in _find_raw_ascii_math(fb_txt):
                        if mt not in slide_raw_math_tokens:
                            slide_raw_math_tokens.append(mt)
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

        per_slide.append(
            {
                "slide_number": idx,
                "slide_id": ps.get("slide_id") if ps else f"S{idx:02d}",
                "layout": slide.slide_layout.name,
                "has_evidence": has_ev,
                "figure_ref_mismatches": fig_mismatches,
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
                "autofit_shrinks": slide_autofit_shrinks,
                "notes_char_count": len(notes_txt),
                "notes_overlap_ratio": overlap_ratio,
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
        pdf_font_audit = _audit_pdf_fonts_and_tofu(pptx_path.with_suffix(".pdf"), font_check.get("declared_fonts") or [])
    pdf_font_audit = pdf_font_audit or {}

    # Compute key_result_coverage across slides + speaker notes against evidence_index -> key_results_checklist
    deck_corpus_all = "\n".join(s.pop("_all_text_and_notes", "") for s in per_slide)
    krc = evidence_index.get("key_results_checklist") or {}
    krc_tables = krc.get("tables") or []
    total_table_nums = 0
    covered_table_nums = 0
    per_table_cov: List[Dict[str, Any]] = []
    for kt in krc_tables:
        knums = kt.get("key_numbers") or []
        if not knums:
            continue
        cov_here = [kn for kn in knums if kn in deck_corpus_all or kn.rstrip("%") in deck_corpus_all]
        total_table_nums += len(knums)
        covered_table_nums += len(cov_here)
        per_table_cov.append(
            {
                "display_id": kt.get("display_id"),
                "covered": len(cov_here),
                "total": len(knums),
            }
        )
    all_claim_ref_gaps = [g for s in per_slide for g in (s.get("claim_ref_gaps") or [])]
    key_result_coverage = {
        "claim_ref_gaps": all_claim_ref_gaps,
        "claim_ref_gaps_count": len(all_claim_ref_gaps),
        "main_table_numbers_covered": covered_table_nums,
        "main_table_numbers_total": total_table_nums,
        "main_table_coverage_ratio": round(covered_table_nums / max(total_table_nums, 1), 3) if total_table_nums else None,
        "per_table": per_table_cov,
    }

    # Aggregate raw ASCII math, min image PPI, rendered overlaps & rendered <14pt elements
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
    rendered_oob_slides = rendered_pdf_layout_audit.get("oob_slides") or []
    rendered_sub_font_slides = rendered_pdf_layout_audit.get("sub_threshold_font_slides") or []
    rendered_sub_14pt_elements = int(rendered_pdf_layout_audit.get("total_sub_threshold_elements") or 0)

    # Check unexpected Arial/Calibri font leak inside actual slide XML (ppt/slides/slide*.xml), not untouched template master/theme defaults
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
    if tmpl_fonts and not any(tf in ("arial", "calibri") for tf in tmpl_fonts):
        for bad_f in ("arial", "calibri"):
            if bad_f in slide_xml_fonts:
                arial_calibri_leaks.append(bad_f)

    bottom_ws_slides = rendered_pixel_audit.get("bottom_whitespace_warning_slides") or []
    border_clip_slides = rendered_pixel_audit.get("border_clip_warning_slides") or []
    pdf_tofu_count = int(pdf_font_audit.get("tofu_or_replacement_glyph_count") or 0)
    pdf_unembedded = pdf_font_audit.get("unembedded_fonts") or []

    if total_fig_mismatches > 0:
        errors.append(f"{total_fig_mismatches} figure/table reference(s) do not exist in evidence_index.json.")
    if no_evidence_slide_nums:
        errors.append(f"Slides missing evidence locators: {no_evidence_slide_nums}.")
    if rendered_overlap_slides:
        errors.append(
            f"Render-driven PDF audit detected {rendered_overlap_count} real text/table overlap(s) (>60 sq pt) on slide(s): {rendered_overlap_slides}."
        )
    if rendered_oob_slides:
        errors.append(f"Render-driven PDF audit detected out-of-bounds text on slide(s): {rendered_oob_slides}.")
    if overflow_slide_nums:
        warnings.append(f"Predicted text overflow or out-of-bounds shapes on slides: {overflow_slide_nums}.")
    if total_unverified_nums > 0:
        warnings.append(f"{total_unverified_nums} number+unit claim(s) could not be matched verbatim in paper text; verify manually.")
    if tiny_font_slide_nums:
        warnings.append(f"Below-threshold PPTX font sizes (<14pt readable / <12pt source) detected on slides: {tiny_font_slide_nums}.")
    if rendered_sub_font_slides:
        warnings.append(f"Render-driven PDF audit detected {rendered_sub_14pt_elements} sub-14pt readable element(s) on slide(s): {rendered_sub_font_slides}.")
    if raw_math_slides:
        warnings.append(f"Residual raw ASCII math tokens (_ / ^) detected ({total_raw_math_tokens} tokens) on slides: {raw_math_slides}.")
    if all_claim_ref_gaps:
        warnings.append(f"Claim-reference consistency gaps ({len(all_claim_ref_gaps)}): {all_claim_ref_gaps[:5]}.")
    if arial_calibri_leaks:
        warnings.append(f"Unexpected generic font leak(s) {arial_calibri_leaks} detected inside non-Arial/Calibri template.")
    if overlap_shape_slides:
        large_ov_slides = [
            s["slide_number"]
            for s in per_slide
            if any(o.get("overlap_sq_in", 0) > 1.0 for o in s.get("shape_overlaps") or [])
        ]
        if large_ov_slides:
            errors.append(f"Severe shape collisions (>1.0 sq in) detected on slides: {large_ov_slides}.")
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
        "rendered_overlap_slides": len(rendered_overlap_slides),
        "rendered_oob_slides": len(rendered_oob_slides),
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
        "claim_ref_gaps_count": len(all_claim_ref_gaps),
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
        "title_alignment_check": title_drift_details,
        "font_check": font_check,
        "rendered_pixel_audit": rendered_pixel_audit,
        "rendered_pdf_layout_audit": rendered_pdf_layout_audit,
        "pdf_font_and_tofu_audit": pdf_font_audit,
        "key_result_coverage": key_result_coverage,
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
