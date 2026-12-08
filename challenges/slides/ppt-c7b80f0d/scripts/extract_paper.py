#!/usr/bin/env python3
"""Step 1: Multi-backend research paper PDF extractor & evidence indexer.

Extracts:
  - Page-by-page text with page provenance
  - Section structure (numbered & standard academic headings, EN/ZH)
  - Figure & Table captions with canonical IDs and schematic-vs-data signals
  - Cropped PNG images for detected figures (via PyMuPDF; honest fallback otherwise)
  - Quantitative facts (numbers + units/metrics) with page & context snippets
  - Formula/equation and PDF quality/encryption diagnostics

Writes:
  - <work_dir>/evidence_index.json
  - <work_dir>/paper_digest.md
  - <work_dir>/extracted_figures/*.png
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    emit_budget_heartbeat,
    extract_numeric_claims,
    get_runtime_paths,
    normalize_ref_id,
    read_json,
    run_cmd,
    sha256_file,
    utc_now_iso,
    write_json,
)


_ROMAN_CAP = r"(?:XVIII|XVII|XVI|XIII|XIV|XII|XIX|VIII|VII|III|XI|XV|XX|IX|IV|VI|II|I|V|X)"

_CAPTION_START_RE = re.compile(
    rf"^\s*(?P<prefix>(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?"
    rf"(?:Figures?|Figs?\.?|Tables?|Tabs?\.?|附图|附表|图|表))\s*"
    rf"(?P<num>[SsEeAa]?\d+(?:\.\d+)?[a-zA-Z]?|{_ROMAN_CAP})\s*"
    r"(?P<sep>[:：.\-–—]|\s|$)",
    re.IGNORECASE,
)

_INLINE_PROSE_AFTER_SPACE_RE = re.compile(
    r"^(?:shows?|presents?|illustrates?|compares?|summarizes?|depicts?|demonstrates?|reports?|"
    r"displays?|lists?|gives?|contains?|provides?|is|are|was|were|can|also|and|or|to|in|on|of|for|with|as|from|at|by)\b",
    re.IGNORECASE,
)

_SCHEMATIC_KW = [
    "overview",
    "architecture",
    "pipeline",
    "framework",
    "schematic",
    "diagram",
    "illustration",
    "workflow",
    "system design",
    "concept",
    "conceptual",
    "block diagram",
    "model structure",
    "flowchart",
    "reaction network",
    "stages of",
    "cartoon",
    "示意图",
    "框架",
    "架构",
    "流程",
    "原理图",
]

_DATA_KW = [
    "result",
    "accuracy",
    "performance",
    "curve",
    "comparison",
    "ablation",
    "loss",
    "latency",
    "throughput",
    "benchmark",
    "error",
    "score",
    "distribution",
    "measurement",
    "dataset",
    "evaluation",
    "实验",
    "对比",
    "消融",
    "精度",
    "曲线",
    "性能",
    "结果",
]

_SECTION_HEADING_RE = re.compile(
    r"^(?:(?:\d+(?:\.\d+){0,2}|[IVX]{1,5})\.?\s+)?"
    r"(?:Abstract|Introduction|Background|Related\s+Work|Preliminaries|"
    r"Problem\s+(?:Statement|Formulation|Setup)|Method(?:ology|s)?|Approach|Model\s+Architecture|Architecture|Model|System|"
    r"Why\s+[A-Z][A-Za-z\s\-]{2,40}|Training|Experiments?|Experimental\s+(?:Setup|Results)|Evaluation|Results?(?:\s+and\s+Discussion)?|"
    r"Ablation(?:\s+Stud(?:y|ies))?|Analysis|Discussion|Limitations?|Broader\s+Impact|Ethics|"
    r"Conclusion(?:s)?(?:\s+and\s+Future\s+Work)?|Future\s+Work|References|Appendix|Acknowledgments?|"
    r"摘要|引言|绪论|相关工作|研究方法|方法|模型|实验(?:设置|结果)?|结果与讨论|讨论|局限性?|结论|参考文献)$"
    r"|^(?:\d+(?:\.\d+){0,2}\.?\s+[A-Z][A-Za-z][A-Za-z0-9\s,\-:/()]{2,72})$"
    r"|^(?:[IVX]{1,4}\.\s+[A-Z][A-Za-z][A-Za-z0-9\s,\-:/()]{2,72})$"
    r"|^(?:第?[一二三四五六七八九十\d]+[章节部分、.\s]\s*[\u4e00-\u9fff][A-Za-z0-9\u4e00-\u9fff\s]{1,36})$"
)


_CTRL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _sanitize_pdf_text(s: str) -> str:
    return _CTRL_CHARS_RE.sub("", s or "")


def _clean_text(s: str) -> str:
    # Strip PDF control bytes, fix soft hyphen line breaks & collapse excess whitespace
    s = _sanitize_pdf_text(s)
    s = re.sub(r"-\s*\n\s*", "", s)
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def _is_caption_text(text: str) -> Optional[Dict[str, Any]]:
    t = text.strip()
    if len(t) < 6:
        return None
    m = _CAPTION_START_RE.match(t)
    if not m:
        return None
    sep = m.group("sep")
    rest = t[m.end() :].strip()
    # If separated only by whitespace (no colon/period/dash), reject prose sentences like "Figure 1 shows..."
    if sep in ("", " "):
        if not rest or _INLINE_PROSE_AFTER_SPACE_RE.match(rest):
            return None
        # Also reject if rest starts with lowercase letter (almost always inline reference)
        if rest[0].islower():
            return None
    if len(rest) < 3 and len(t) < 12:
        return None

    prefix_low = m.group("prefix").lower()
    kind = "table" if any(k in prefix_low for k in ["table", "tab", "表"]) else "figure"
    num = m.group("num")
    # Reject lowercase single/multi-letter non-Roman tokens accidentally matched by IGNORECASE
    if num.isalpha() and not num.isupper():
        return None
    canon = normalize_ref_id(f"{'Table' if kind == 'table' else 'Figure'} {num}")
    if not canon:
        return None
    display = f"{'Table' if kind == 'table' else 'Fig.'} {num}"
    if "图" in m.group("prefix"):
        display = f"图{num}"
    elif "表" in m.group("prefix"):
        display = f"表{num}"

    low_all = t.lower()
    schem_hits = [kw for kw in _SCHEMATIC_KW if kw in low_all]
    data_hits = [kw for kw in _DATA_KW if kw in low_all]
    is_schematic = bool(schem_hits) and (len(schem_hits) >= len(data_hits))

    return {
        "kind": kind,
        "canonical_id": canon,
        "display_id": display,
        "raw_prefix": m.group("prefix").strip(),
        "number": num,
        "caption": _clean_text(t)[:700],
        "is_schematic_likely": is_schematic if kind == "figure" else False,
        "schematic_keywords": schem_hits,
        "data_keywords": data_hits,
    }


def _extract_sections_from_pages(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    sections: List[Dict[str, Any]] = []
    seen_titles = set()
    for p in pages:
        page_num = p["page"]
        lines = [ln.strip() for ln in p["text"].splitlines() if ln.strip()]
        for idx, ln in enumerate(lines):
            if len(ln) > 95 or len(ln) < 3:
                continue
            if ln.endswith(".") and not re.match(r"^\d+\.", ln):
                continue
            if _SECTION_HEADING_RE.match(ln):
                # Avoid matching pure uppercase table headers or figure captions
                if _CAPTION_START_RE.match(ln):
                    continue
                norm = re.sub(r"\s+", " ", ln).strip()
                key = (norm.lower(), page_num)
                if key in seen_titles:
                    continue
                seen_titles.add(key)
                snippet = " ".join(lines[idx + 1 : idx + 6])[:420]
                sections.append(
                    {
                        "heading": norm,
                        "page": page_num,
                        "excerpt": snippet,
                    }
                )
    return sections


def _detect_formula_signals(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    signals: List[Dict[str, Any]] = []
    eq_ref_re = re.compile(r"\b(?:Eq(?:uation)?\.?\s*\(?\d+\)?|\(\d{1,2}\)\s*$)", re.MULTILINE)
    garbled_math_re = re.compile(r"[\ufffd\u25a1]|(?:[α-ωΑ-Ω∑∫√≈≠≤≥∞∂∇∈∀∃])")
    for p in pages:
        txt = p["text"]
        eq_hits = len(eq_ref_re.findall(txt))
        math_sym_hits = len(garbled_math_re.findall(txt))
        replacement_chars = txt.count("\ufffd")
        if eq_hits >= 1 or math_sym_hits >= 5 or replacement_chars >= 2:
            signals.append(
                {
                    "page": p["page"],
                    "equation_ref_count": eq_hits,
                    "math_symbol_count": math_sym_hits,
                    "garbled_glyph_count": replacement_chars,
                    "note": "Possible formulas/equations present; verify exact notation before placing on slides."
                    + (" Garbled glyphs detected—formulas may be image/font-encoded." if replacement_chars >= 2 else ""),
                }
            )
    return signals


def _estimate_body_font_size_from_dicts(page_dicts: Dict[int, Dict[str, Any]]) -> float:
    """Estimate document median body prose font size from cached page text dicts."""
    sizes: List[float] = []
    for pno in sorted(page_dicts.keys())[:12]:
        d = page_dicts[pno]
        for blk in d.get("blocks", []):
            if blk.get("type") != 0:
                continue
            b_chars = 0
            b_sizes: List[float] = []
            for ln in blk.get("lines", []):
                for sp in ln.get("spans", []):
                    t = sp.get("text", "").strip()
                    if t:
                        b_chars += len(t)
                        b_sizes.append(float(sp.get("size", 10.0)))
            if b_chars >= 90 and b_sizes:
                sizes.append(sorted(b_sizes)[len(b_sizes) // 2])
    if not sizes:
        return 10.0
    sizes.sort()
    return sizes[len(sizes) // 2]


def _classify_page_text_blocks(
    page: Any,
    body_font_size: float,
    caption_rects: List[Any],
    cached_pdict: Optional[Dict[str, Any]] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Classify page text blocks into (body_text_obstacles, figure_internal_other_text).

    Adapted from allenai/pdffigures2 RegionClassifier text-sieve heuristic:
    vertical text (Y-axis labels), small-font labels, short non-prose annotations,
    and wide-spaced labels are treated as figure-internal text rather than body prose obstacles.
    """
    import fitz  # type: ignore

    pw, ph = page.rect.width, page.rect.height
    body_blocks: List[Dict[str, Any]] = []
    other_blocks: List[Dict[str, Any]] = []

    try:
        pdict = cached_pdict if cached_pdict is not None else page.get_text("dict")
    except Exception:
        return body_blocks, other_blocks

    for blk in pdict.get("blocks", []):
        if blk.get("type") != 0:
            continue
        rect = fitz.Rect(blk["bbox"]) & page.rect
        if rect.width < 2 or rect.height < 2:
            continue
        # Skip header/footer running lines at extreme page margins
        if rect.y1 < ph * 0.035 or rect.y0 > ph * 0.965:
            continue
        # Skip caption blocks themselves
        is_cap = False
        for cr in caption_rects:
            inter = rect & cr
            if not inter.is_empty and (inter.get_area() / max(rect.get_area(), 1.0)) > 0.35:
                is_cap = True
                break
        if is_cap:
            continue

        lines = blk.get("lines", [])
        if not lines:
            continue
        texts: List[str] = []
        span_sizes: List[float] = []
        vertical_lines = 0
        for ln in lines:
            ldir = ln.get("dir", (1.0, 0.0))
            if abs(float(ldir[1])) > 0.65:
                vertical_lines += 1
            lt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
            if lt:
                texts.append(lt)
            for sp in ln.get("spans", []):
                if sp.get("text", "").strip():
                    span_sizes.append(float(sp.get("size", body_font_size)))
        full_t = " ".join(texts).strip()
        if not full_t:
            continue

        # Skip standalone page numbers near top or bottom 12% of page
        if re.fullmatch(r"\d{1,3}", full_t) and (rect.y0 < ph * 0.12 or rect.y1 > ph * 0.88):
            continue

        med_sz = sorted(span_sizes)[len(span_sizes) // 2] if span_sizes else body_font_size
        is_vertical = vertical_lines > 0 and vertical_lines >= len(lines) * 0.5
        n_chars = len(full_t)
        n_lines = len(texts)
        info = {
            "rect": rect,
            "text": full_t,
            "chars": n_chars,
            "lines": n_lines,
            "font_size": med_sz,
            "is_vertical": is_vertical,
        }

        # Check if this looks like real body prose (horizontal, prose-width, body font size,
        # genuinely stacked multi-line height or long sentence, not side-by-side figure titles)
        looks_like_caption = _is_caption_text(full_t) is not None
        stacked_prose_height = rect.height >= med_sz * 1.75
        has_sentence_words = len(re.findall(r"\b[a-z]{3,}\b", full_t)) >= 6
        is_body_prose = (
            not is_vertical
            and not looks_like_caption
            and med_sz >= body_font_size - 0.65
            and rect.width >= pw * 0.30
            and (
                (stacked_prose_height and n_chars >= 55 and has_sentence_words)
                or (n_chars >= 95 and has_sentence_words)
            )
        )
        # Also treat clear section headings (numbered or larger-than-body alphabetic titles) as obstacles
        is_alpha_heading = bool(re.match(r"^[A-Z][A-Za-z]+(?:\s+[A-Za-z\-]+){0,6}$", full_t)) and len(full_t) >= 6
        is_section_hdr = (
            not is_vertical
            and not looks_like_caption
            and rect.x0 < pw * 0.55
            and (
                (med_sz >= body_font_size - 0.3 and _SECTION_HEADING_RE.match(full_t) is not None)
                or (med_sz >= body_font_size + 2.2 and is_alpha_heading and rect.x0 < pw * 0.28)
            )
        )
        if is_body_prose or is_section_hdr:
            body_blocks.append(info)
        else:
            other_blocks.append(info)

    return body_blocks, other_blocks


def _raster_cc_candidates_pil_numpy(
    page: Any,
    body_blocks: List[Dict[str, Any]],
    caption_rects: List[Any],
    dpi: int = 72,
) -> List[Any]:
    """Masked raster connected-component figure region detector using PIL + numpy only (no cv2).

    Adapted conceptually from allenai/pdffigures2 FindGraphicsRaster:
    renders page at 72 DPI grayscale, paints body prose and captions white, dilates
    remaining ink via pure numpy max-pooling, and extracts connected component bboxes.
    """
    import fitz  # type: ignore

    try:
        import numpy as np
    except ImportError:
        return []

    pw, ph = page.rect.width, page.rect.height
    scale = dpi / 72.0
    pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY, alpha=False)
    h, w = pix.height, pix.width
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(h, w).copy()

    # Mask extreme page margins (running headers, page numbers, arXiv vertical stamp on left edge)
    arr[: int(h * 0.035), :] = 255
    arr[int(h * 0.962) :, :] = 255
    arr[:, : int(w * 0.035)] = 255
    arr[:, int(w * 0.975) :] = 255

    # Paint body prose and caption rectangles white
    for b in body_blocks:
        r = b["rect"]
        x0 = max(0, int(r.x0 * scale) - 2)
        y0 = max(0, int(r.y0 * scale) - 2)
        x1 = min(w, int(r.x1 * scale) + 3)
        y1 = min(h, int(r.y1 * scale) + 3)
        arr[y0:y1, x0:x1] = 255

    for cr in caption_rects:
        x0 = max(0, int(cr.x0 * scale) - 2)
        y0 = max(0, int(cr.y0 * scale) - 2)
        x1 = min(w, int(cr.x1 * scale) + 3)
        y1 = min(h, int(cr.y1 * scale) + 3)
        arr[y0:y1, x0:x1] = 255

    # Binary ink mask
    ink = arr < 238
    if not ink.any():
        return []

    # Downsample by 2x (to ~36 dpi, ~300x400 grid) via block max so dilation + BFS is < 5ms
    ds = 2
    dh = (h + ds - 1) // ds
    dw = (w + ds - 1) // ds
    pad_h = dh * ds - h
    pad_w = dw * ds - w
    if pad_h or pad_w:
        ink_p = np.pad(ink, ((0, pad_h), (0, pad_w)), mode="constant", constant_values=False)
    else:
        ink_p = ink
    grid = ink_p.reshape(dh, ds, dw, ds).any(axis=(1, 3))

    # Pure-numpy separable morphological dilation (rx=5, ry=4 cells => ~20pt x 16pt merge radius)
    # Merges nearby TikZ nodes, arrows, axis ticks, and subpanel labels into cohesive graphic regions
    def _dilate_1d(mat: Any, radius: int, axis: int) -> Any:
        out = mat.copy()
        for shift in range(1, radius + 1):
            if axis == 1:
                out[:, shift:] |= mat[:, :-shift]
                out[:, :-shift] |= mat[:, shift:]
            else:
                out[shift:, :] |= mat[:-shift, :]
                out[:-shift, :] |= mat[shift:, :]
        return out

    dil = _dilate_1d(_dilate_1d(grid, 5, axis=1), 4, axis=0)

    # Fast pure-Python BFS connected components on small ~300x400 boolean grid
    visited = np.zeros_like(dil, dtype=bool)
    ys, xs = np.nonzero(dil)
    rects: List[Any] = []
    for sy, sx in zip(ys.tolist(), xs.tolist()):
        if visited[sy, sx]:
            continue
        stack = [(sy, sx)]
        visited[sy, sx] = True
        min_y = max_y = sy
        min_x = max_x = sx
        count = 0
        while stack:
            cy, cx = stack.pop()
            count += 1
            if cy < min_y:
                min_y = cy
            if cy > max_y:
                max_y = cy
            if cx < min_x:
                min_x = cx
            if cx > max_x:
                max_x = cx
            for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
                if 0 <= ny < dh and 0 <= nx < dw and dil[ny, nx] and not visited[ny, nx]:
                    visited[ny, nx] = True
                    stack.append((ny, nx))

        # Recover tight un-dilated ink bounds inside this component
        raw_y0 = max(0, min_y * ds)
        raw_y1 = min(h, (max_y + 1) * ds)
        raw_x0 = max(0, min_x * ds)
        raw_x1 = min(w, (max_x + 1) * ds)
        sub_ink = ink[raw_y0:raw_y1, raw_x0:raw_x1]
        if not sub_ink.any():
            continue
        ry_idx, rx_idx = np.nonzero(sub_ink)
        fx0 = (raw_x0 + int(rx_idx.min())) / scale
        fy0 = (raw_y0 + int(ry_idx.min())) / scale
        fx1 = (raw_x0 + int(rx_idx.max()) + 1) / scale
        fy1 = (raw_y0 + int(ry_idx.max()) + 1) / scale
        r = fitz.Rect(fx0, fy0, fx1, fy1) & page.rect
        # Filter out tiny specks, thin rule lines, or full-page frames
        if r.width >= 40 and r.height >= 28 and not (r.width > pw * 0.94 and r.height > ph * 0.92):
            if not (r.height < 5.0 and r.width > pw * 0.30):
                rects.append(r)

    return rects


def _check_border_ink_ratios(png_path: Path, strip_px: int = 4) -> Tuple[Dict[str, float], bool]:
    """Inspect 4 outer strips (strip_px wide) for dark ink pixels indicating edge clipping."""
    try:
        from PIL import Image
        import numpy as np

        with Image.open(png_path) as im:
            gray = np.asarray(im.convert("L"), dtype=np.uint8)
        h, w = gray.shape
        if h < strip_px * 3 or w < strip_px * 3:
            return {"top": 0.0, "bottom": 0.0, "left": 0.0, "right": 0.0}, False
        ink = gray < 228
        ratios = {
            "top": round(float(ink[:strip_px, :].mean()), 4),
            "bottom": round(float(ink[-strip_px:, :].mean()), 4),
            "left": round(float(ink[:, :strip_px].mean()), 4),
            "right": round(float(ink[:, -strip_px:].mean()), 4),
        }
        warning = max(ratios.values()) > 0.035
        return ratios, warning
    except Exception:
        return {"top": 0.0, "bottom": 0.0, "left": 0.0, "right": 0.0}, False


def _parse_crop_overrides(overrides_raw: Optional[List[str]]) -> Dict[str, Dict[str, Any]]:
    """Parse CLI --crop-override entries: 'fig:1=page:x0,y0,x1,y1' or 'fig:1=page:norm:x0,y0,x1,y1'."""
    parsed: Dict[str, Dict[str, Any]] = {}
    for item in overrides_raw or []:
        if "=" not in item:
            continue
        k, v = item.split("=", 1)
        cid = normalize_ref_id(k.strip()) or k.strip().lower()
        parts = v.strip().split(":")
        try:
            if len(parts) == 2:
                pno = int(parts[0])
                coords = [float(x) for x in parts[1].split(",")]
                norm = False
            elif len(parts) == 3 and parts[1].lower() == "norm":
                pno = int(parts[0])
                coords = [float(x) for x in parts[2].split(",")]
                norm = True
            else:
                continue
            if len(coords) == 4:
                parsed[cid] = {"page": pno, "coords": coords, "normalized": norm}
        except ValueError:
            continue
    return parsed


def _maybe_split_wide_subpanels(png_path: Path, aspect_ratio: float) -> Dict[str, Any]:
    """Detect clean vertical whitespace gutter on wide multi-panel figures (ar >= 1.95) and save left/right subpanels."""
    if aspect_ratio < 1.95 or not png_path.is_file():
        return {}
    try:
        from PIL import Image
        import numpy as np
    except ImportError:
        return {}

    try:
        with Image.open(png_path) as im:
            rgb = im.convert("RGB")
            w, h = rgb.size
            if w < 900 or h < 220:
                return {}
            gray = np.asarray(rgb.convert("L"), dtype=np.uint8)

        # Scan central horizontal zone [38%, 62%] for a bright vertical gutter separating left/right panels
        x_lo = int(w * 0.38)
        x_hi = int(w * 0.62)
        col_ink = (gray < 242).mean(axis=0)
        best_start, best_len = -1, 0
        cur_start, cur_len = -1, 0
        for x in range(x_lo, x_hi):
            if col_ink[x] <= 0.015:
                if cur_start < 0:
                    cur_start = x
                    cur_len = 1
                else:
                    cur_len += 1
                if cur_len > best_len:
                    best_start, best_len = cur_start, cur_len
            else:
                cur_start, cur_len = -1, 0

        if best_len < 6:
            return {}

        split_x = best_start + best_len // 2
        if split_x < 260 or (w - split_x) < 260:
            return {}

        def _trim_and_save(sub_im: Any, out_p: Path) -> Optional[Dict[str, Any]]:
            g = np.asarray(sub_im.convert("L"), dtype=np.uint8)
            ys, xs = np.where(g < 245)
            if xs.size == 0 or ys.size == 0:
                return None
            pad = 12
            bx0 = max(0, int(xs.min()) - pad)
            by0 = max(0, int(ys.min()) - pad)
            bx1 = min(sub_im.width, int(xs.max()) + pad + 1)
            by1 = min(sub_im.height, int(ys.max()) + pad + 1)
            cropped = sub_im.crop((bx0, by0, bx1, by1))
            if cropped.width < 220 or cropped.height < 160:
                return None
            cropped.save(str(out_p))
            return {
                "image_path": str(out_p),
                "width_px": cropped.width,
                "height_px": cropped.height,
                "aspect_ratio": round(cropped.width / max(cropped.height, 1), 3),
            }

        subpanels: Dict[str, Any] = {}
        with Image.open(png_path) as im:
            left_info = _trim_and_save(im.crop((0, 0, split_x, h)), png_path.with_name(f"{png_path.stem}_left{png_path.suffix}"))
            right_info = _trim_and_save(im.crop((split_x, 0, w, h)), png_path.with_name(f"{png_path.stem}_right{png_path.suffix}"))
        if left_info and right_info:
            subpanels["left"] = left_info
            subpanels["right"] = right_info
        return subpanels
    except Exception:
        return {}


def _crop_figures_with_fitz(
    doc: Any,
    figures: List[Dict[str, Any]],
    out_dir: Path,
    dpi: int = 260,
    crop_overrides: Optional[Dict[str, Dict[str, Any]]] = None,
    page_dicts: Optional[Dict[int, Dict[str, Any]]] = None,
    tables: Optional[List[Dict[str, Any]]] = None,
    issues_out: Optional[List[Dict[str, Any]]] = None,
    per_page_timeout_sec: float = 4.0,
) -> None:
    """Caption-anchored figure cropping engine combining:
      1. pdffigures2-style body vs figure-internal text classification
      2. Fast PyMuPDF embedded images + cluster_drawings() (guarded against dense XObjects)
      3. Masked PIL+numpy raster connected-components fallback (borderless/dense vector figures)
      4. Iterative upward/sideways growth absorbing axis titles, subcaptions, and legends
      5. Border-ink clip detection with 1-pass auto-expansion and warning metadata
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    import fitz  # type: ignore

    pdicts = page_dicts or {}
    body_font_size = _estimate_body_font_size_from_dicts(pdicts)
    overrides = crop_overrides or {}

    # Apply explicit --crop-override entries first
    overridden_ids = set()
    for fig in figures:
        cid = fig.get("canonical_id")
        if cid and cid in overrides:
            ov = overrides[cid]
            pno = ov["page"]
            if 1 <= pno <= len(doc):
                page = doc[pno - 1]
                x0, y0, x1, y1 = ov["coords"]
                if ov["normalized"]:
                    pw, ph = page.rect.width, page.rect.height
                    clip = fitz.Rect(x0 / 1000.0 * pw, y0 / 1000.0 * ph, x1 / 1000.0 * pw, y1 / 1000.0 * ph) & page.rect
                else:
                    clip = fitz.Rect(x0, y0, x1, y1) & page.rect
                safe_id = re.sub(r"[^a-zA-Z0-9_-]", "_", cid)
                out_png = out_dir / f"{safe_id}_p{pno}.png"
                pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
                pix.save(str(out_png))
                ratios, warn = _check_border_ink_ratios(out_png)
                fig["page"] = pno
                fig["image_path"] = str(out_png)
                fig["image_width_px"] = pix.width
                fig["image_height_px"] = pix.height
                fig["aspect_ratio"] = round(pix.width / max(pix.height, 1), 3)
                fig["crop_bbox"] = [round(clip.x0, 1), round(clip.y0, 1), round(clip.x1, 1), round(clip.y1, 1)]
                fig["crop_method"] = "manual_override"
                fig["border_ink_ratios"] = ratios
                fig["border_ink_warning"] = warn
                fig["crop_status"] = "cropped"
                overridden_ids.add(cid)

    # Group remaining figures by page
    figs_by_page: Dict[int, List[Dict[str, Any]]] = {}
    for fig in figures:
        if fig.get("canonical_id") in overridden_ids:
            continue
        figs_by_page.setdefault(fig["page"], []).append(fig)

    tabs_by_page: Dict[int, List[Dict[str, Any]]] = {}
    for tab in tables or []:
        if tab.get("page") and tab.get("caption_bbox"):
            tabs_by_page.setdefault(tab["page"], []).append(tab)

    fallback_pages: List[int] = []
    for page_num, page_figs in figs_by_page.items():
        page_t0 = time.monotonic()
        page = doc[page_num - 1]
        pw, ph = page.rect.width, page.rect.height

        # Collect ALL caption rects on this page (both figures AND tables so table captions act as hard obstacles!)
        table_cap_rects = [fitz.Rect(t["caption_bbox"]) for t in tabs_by_page.get(page_num, []) if t.get("caption_bbox")]
        caption_rects = [fitz.Rect(f["caption_bbox"]) for f in page_figs if f.get("caption_bbox")] + table_cap_rects
        body_blocks, other_blocks = _classify_page_text_blocks(
            page, body_font_size, caption_rects, cached_pdict=pdicts.get(page_num)
        )
        # Treat table captions as body obstacles so a figure never absorbs a table caption above it
        for tcr in table_cap_rects:
            body_blocks.append({"rect": tcr, "text": "table_caption", "chars": 80, "lines": 2, "font_size": body_font_size, "is_vertical": False})

        # Estimate page vector complexity before calling cluster_drawings() to prevent O(N^2)/multi-minute stalls
        xobjs = page.get_xobjects()
        xbytes = 0
        for xo in xobjs:
            try:
                xbytes += len(doc.xref_stream(xo[0]) or b"")
            except Exception:
                pass
        cbytes = 0
        for cx in page.get_contents():
            try:
                cbytes += len(doc.xref_stream(cx) or b"")
            except Exception:
                pass
        is_dense_vector_page = (xbytes + cbytes) >= 85_000
        timed_out_page = (time.monotonic() - page_t0) > per_page_timeout_sec

        visual_rects: List[Any] = []
        used_raster_cc = False

        # On dense vector pages or over-budget pages, skip slow vector clustering and go straight to 1-pass masked raster CC
        if not is_dense_vector_page and not timed_out_page:
            # 1. Embedded raster images
            try:
                for img_info in page.get_image_info(xrefs=True):
                    bb = img_info.get("bbox")
                    if not bb:
                        continue
                    r = fitz.Rect(bb) & page.rect
                    if r.width >= 28 and r.height >= 20 and (r.width * r.height) / max(pw * ph, 1.0) < 0.92:
                        visual_rects.append(r)
            except Exception:
                pass

            # 2. Native PyMuPDF C-speed vector clustering (guarded by per-page time budget)
            if (time.monotonic() - page_t0) <= per_page_timeout_sec:
                try:
                    clusters = page.cluster_drawings(x_tolerance=8, y_tolerance=8, final_filter=True)
                    if len(clusters) > 1500:
                        is_dense_vector_page = True
                    else:
                        for cr in clusters:
                            r = fitz.Rect(cr) & page.rect
                            if r.width < 12 and r.height < 12:
                                continue
                            if r.width > pw * 0.94 and r.height > ph * 0.92:
                                continue
                            if r.height < 3.5 and r.width > pw * 0.30:
                                continue
                            if r.y0 < ph * 0.03 or r.y1 > ph * 0.97:
                                continue
                            visual_rects.append(r)
                except Exception:
                    is_dense_vector_page = True
            else:
                timed_out_page = True

        # 3. Masked PIL+numpy raster CC for dense/timed-out vector pages OR as borderless-figure helper
        raster_rects: List[Any] = []
        if is_dense_vector_page or timed_out_page or not visual_rects:
            raster_rects = _raster_cc_candidates_pil_numpy(page, body_blocks, caption_rects, dpi=72)
            used_raster_cc = True
            visual_rects.extend(raster_rects)
            if is_dense_vector_page or timed_out_page:
                fallback_pages.append(page_num)

        # Sort page figures top-to-bottom
        page_figs.sort(key=lambda f: (f.get("caption_bbox", [0, 0, 0, 0])[1], f.get("caption_bbox", [0, 0, 0, 0])[0]))

        for f_idx, fig in enumerate(page_figs):
            cb = fig.get("caption_bbox")
            if not cb:
                fig["crop_status"] = "no_caption_bbox"
                continue
            cap_rect = fitz.Rect(cb)

            # Determine column affinity (full-width vs left column vs right column)
            is_full_width = cap_rect.width > pw * 0.50 or (cap_rect.x0 < pw * 0.42 and cap_rect.x1 > pw * 0.58)
            if is_full_width:
                col_x0, col_x1 = pw * 0.025, pw * 0.975
            elif (cap_rect.x0 + cap_rect.x1) / 2.0 < pw * 0.5:
                col_x0, col_x1 = pw * 0.025, pw * 0.52
            else:
                col_x0, col_x1 = pw * 0.48, pw * 0.975

            # Vertical ceiling above caption: previous figure caption bottom in same column, or page top margin
            y_ceil = ph * 0.035
            for prev in page_figs[:f_idx]:
                pb = prev.get("caption_bbox")
                if pb and pb[3] < cap_rect.y0:
                    prev_r = fitz.Rect(pb)
                    if not (prev_r.x1 < col_x0 + 8 or prev_r.x0 > col_x1 - 8):
                        y_ceil = max(y_ceil, prev_r.y1 + 4)

            def _pick_from_rects(cand_pool: List[Any]) -> Tuple[Optional[Any], str]:
                above_cands: List[Any] = []
                below_cands: List[Any] = []
                for vr in cand_pool:
                    if vr.x1 < col_x0 + 6 or vr.x0 > col_x1 - 6:
                        continue
                    if not is_full_width:
                        overlap_w = min(vr.x1, col_x1) - max(vr.x0, col_x0)
                        if overlap_w < vr.width * 0.45:
                            continue
                    # Ignore tiny slivers as primary anchors
                    if vr.width < 32 or vr.height < 22:
                        continue
                    if vr.y1 <= cap_rect.y0 + 16 and vr.y0 >= y_ceil - 10:
                        above_cands.append(vr)
                    elif vr.y0 >= cap_rect.y1 - 10 and vr.y1 <= ph * 0.965:
                        below_cands.append(vr)

                # Helper: is there a genuine body prose block strictly separating two y-intervals in this column?
                def _has_body_between(y_top: float, y_bot: float) -> bool:
                    for bb in body_blocks:
                        br = bb["rect"]
                        if br.x1 < col_x0 + 12 or br.x0 > col_x1 - 12:
                            continue
                        if not is_full_width:
                            ovw = min(br.x1, col_x1) - max(br.x0, col_x0)
                            if ovw < br.width * 0.4:
                                continue
                        if br.y0 >= y_top - 2 and br.y1 <= y_bot + 2 and br.height >= 12:
                            return True
                    return False

                if above_cands:
                    above_cands.sort(key=lambda r: r.y1, reverse=True)
                    # Filter out candidates blocked from caption by body prose
                    valid_above = [r for r in above_cands if not _has_body_between(r.y1 + 4, cap_rect.y0 - 4)]
                    if valid_above:
                        union_r = fitz.Rect(valid_above[0])
                        for cand in valid_above[1:]:
                            # Merge sibling/upper subpanels if no body prose separates them
                            if union_r.y0 - cand.y1 < ph * 0.22 and not _has_body_between(cand.y1 + 2, union_r.y0 - 2):
                                union_r = union_r | cand
                        return union_r, "above_caption"

                if below_cands:
                    below_cands.sort(key=lambda r: r.y0)
                    valid_below = [r for r in below_cands if not _has_body_between(cap_rect.y1 + 4, r.y0 - 4)]
                    if valid_below and (valid_below[0].y0 - cap_rect.y1) < ph * 0.14:
                        union_r = fitz.Rect(valid_below[0])
                        for cand in valid_below[1:]:
                            if cand.y0 - union_r.y1 < ph * 0.14 and not _has_body_between(union_r.y1 + 2, cand.y0 - 2):
                                union_r = union_r | cand
                        return union_r, "below_caption"
                return None, "none"

            chosen_rect, placement = _pick_from_rects(visual_rects)
            crop_method = "raster_cc" if used_raster_cc else "vector_or_image"

            # If vector/image missed (e.g., borderless TikZ diagram like LoRA Fig. 1), run masked raster CC fallback!
            if chosen_rect is None and not used_raster_cc:
                raster_rects = _raster_cc_candidates_pil_numpy(page, body_blocks, caption_rects, dpi=72)
                used_raster_cc = True
                visual_rects.extend(raster_rects)
                chosen_rect, placement = _pick_from_rects(raster_rects)
                if chosen_rect is not None:
                    crop_method = "raster_cc_fallback"

            # Tight body-prose ceiling above chosen_rect so upward growth never enters body text
            if chosen_rect is not None:
                local_y_ceil = y_ceil
                local_y_floor = cap_rect.y0 - 2 if placement == "above_caption" else ph * 0.96
                if placement == "below_caption":
                    local_y_ceil = cap_rect.y1 + 2
                for bb in body_blocks:
                    br = bb["rect"]
                    if br.x1 < col_x0 + 12 or br.x0 > col_x1 - 12:
                        continue
                    if not is_full_width:
                        ovw = min(br.x1, col_x1) - max(br.x0, col_x0)
                        if ovw < br.width * 0.4:
                            continue
                    if br.y1 <= chosen_rect.y0 + max(8.0, chosen_rect.height * 0.14):
                        local_y_ceil = max(local_y_ceil, br.y1 + 3)
                    elif br.y0 >= chosen_rect.y1 - max(8.0, chosen_rect.height * 0.14):
                        local_y_floor = min(local_y_floor, br.y0 - 3)

                # Iterative growth: absorb axis labels, subplot titles (a)/(b), legends, and small graphic bits
                for _ in range(8):
                    grew = False
                    # Absorb nearby other_text (figure-internal labels/titles)
                    for ob in other_blocks:
                        orect = ob["rect"]
                        if orect.y0 < local_y_ceil - 2 or orect.y1 > local_y_floor + 2:
                            continue
                        if orect.x1 < col_x0 or orect.x0 > col_x1:
                            continue
                        # Check proximity (up to 24pt vertically, 28pt horizontally)
                        exp = fitz.Rect(
                            chosen_rect.x0 - 28,
                            chosen_rect.y0 - 26,
                            chosen_rect.x1 + 28,
                            chosen_rect.y1 + 18,
                        )
                        if exp.intersects(orect):
                            new_r = chosen_rect | orect
                            if new_r != chosen_rect:
                                chosen_rect = new_r
                                grew = True
                    # Absorb nearby smaller visual rects (colorbars, legends, sub-panels)
                    for vr in visual_rects:
                        if vr.y0 < local_y_ceil - 2 or vr.y1 > local_y_floor + 2:
                            continue
                        if vr.x1 < col_x0 or vr.x0 > col_x1:
                            continue
                        exp_v = fitz.Rect(
                            chosen_rect.x0 - 32,
                            chosen_rect.y0 - 32,
                            chosen_rect.x1 + 32,
                            chosen_rect.y1 + 22,
                        )
                        if exp_v.intersects(vr):
                            new_r = chosen_rect | vr
                            if new_r != chosen_rect:
                                chosen_rect = new_r
                                grew = True
                    if not grew:
                        break

                # Clamp to safe bounds
                chosen_rect = fitz.Rect(
                    max(col_x0, chosen_rect.x0),
                    max(local_y_ceil, chosen_rect.y0),
                    min(col_x1, chosen_rect.x1),
                    min(local_y_floor, chosen_rect.y1),
                )

            if chosen_rect is None or chosen_rect.width < 42 or chosen_rect.height < 30:
                fig["crop_status"] = "not_isolated"
                fig["crop_method"] = "none"
                fig["image_path"] = None
                fig["border_ink_warning"] = False
                continue

            # Clean padding clamped away from caption and body obstacles
            pad = 8.0
            clip = fitz.Rect(
                max(page.rect.x0 + 4, chosen_rect.x0 - pad),
                max(local_y_ceil, chosen_rect.y0 - pad),
                min(page.rect.x1 - 4, chosen_rect.x1 + pad),
                min(local_y_floor, chosen_rect.y1 + pad),
            )
            if placement == "above_caption" and clip.y1 > cap_rect.y0 - 1.5 and clip.y0 < cap_rect.y0 - 28:
                clip.y1 = max(clip.y0 + 28, cap_rect.y0 - 2.0)

            safe_id = re.sub(r"[^a-zA-Z0-9_-]", "_", fig["canonical_id"] or f"fig_p{page_num}_{f_idx}")
            out_png = out_dir / f"{safe_id}_p{page_num}.png"
            try:
                pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
                pix.save(str(out_png))
                ratios, warn = _check_border_ink_ratios(out_png)

                # One-pass auto-margin expansion if an edge has dark ink (e.g. clipped axis label or title)
                if warn:
                    exp_clip = fitz.Rect(clip)
                    if ratios["top"] > 0.03:
                        exp_clip.y0 = max(local_y_ceil, clip.y0 - 14.0)
                    if ratios["bottom"] > 0.03:
                        exp_clip.y1 = min(local_y_floor, clip.y1 + 10.0)
                    if ratios["left"] > 0.03:
                        exp_clip.x0 = max(page.rect.x0 + 4, clip.x0 - 14.0)
                    if ratios["right"] > 0.03:
                        exp_clip.x1 = min(page.rect.x1 - 4, clip.x1 + 14.0)
                    if exp_clip != clip:
                        clip = exp_clip
                        pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
                        pix.save(str(out_png))
                        ratios, warn = _check_border_ink_ratios(out_png)

                fig["image_path"] = str(out_png)
                fig["image_width_px"] = pix.width
                fig["image_height_px"] = pix.height
                fig["aspect_ratio"] = round(pix.width / max(pix.height, 1), 3)
                fig["crop_bbox"] = [round(clip.x0, 1), round(clip.y0, 1), round(clip.x1, 1), round(clip.y1, 1)]
                fig["crop_method"] = crop_method
                fig["border_ink_ratios"] = ratios
                fig["border_ink_warning"] = warn
                fig["crop_status"] = "cropped"
                subpanels = _maybe_split_wide_subpanels(out_png, fig["aspect_ratio"])
                if subpanels:
                    fig["subpanels"] = subpanels
            except Exception as exc:
                fig["crop_status"] = f"crop_error: {exc}"
                fig["image_path"] = None
                fig["border_ink_warning"] = False

    if fallback_pages and issues_out is not None:
        issues_out.append(
            {
                "code": "vector_clustering_fallback",
                "severity": "info",
                "pages": sorted(set(fallback_pages)),
                "message": (
                    f"Dense vector drawings or per-page time cap triggered fast masked raster cropping on page(s) "
                    f"{sorted(set(fallback_pages))} to prevent vector-clustering stalls."
                ),
            }
        )


def extract_with_fitz(
    pdf_path: Path,
    fig_dir: Path,
    crop_overrides: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    issues: List[Dict[str, Any]] = []

    if doc.needs_pass:
        if not doc.authenticate(""):
            doc.close()
            return {
                "status": "encrypted_pdf",
                "backend": "fitz",
                "page_count": 0,
                "issues": [
                    {
                        "code": "pdf_encrypted",
                        "severity": "error",
                        "message": f"PDF {pdf_path.name} is password-encrypted and cannot be opened with an empty password.",
                    }
                ],
                "pages": [],
                "figures": [],
                "tables": [],
            }

    pages: List[Dict[str, Any]] = []
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    page_dicts: Dict[int, Dict[str, Any]] = {}
    seen_ids = set()
    metadata = dict(doc.metadata or {})

    for idx in range(len(doc)):
        page = doc[idx]
        pno = idx + 1
        # Single get_text("dict") pass per page avoids repeated expensive XObject parsing
        pdict = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE) or {"blocks": []}
        page_dicts[pno] = pdict
        blocks_text: List[str] = []
        blocks: List[Tuple[float, float, float, float, str, int, int]] = []
        for b_i, blk in enumerate(pdict.get("blocks", [])):
            if blk.get("type") != 0:
                continue
            b_lines = []
            for ln in blk.get("lines", []):
                lt = "".join(sp.get("text", "") for sp in ln.get("spans", []))
                if lt:
                    b_lines.append(lt)
            btxt = _sanitize_pdf_text("\n".join(b_lines))
            if btxt.strip():
                blocks_text.append(btxt)
                bb = blk.get("bbox", (0.0, 0.0, 0.0, 0.0))
                blocks.append((float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3]), btxt, b_i, 0))
        full_text = "\n".join(blocks_text)
        pages.append(
            {
                "page": pno,
                "width_pt": round(page.rect.width, 1),
                "height_pt": round(page.rect.height, 1),
                "char_count": len(full_text.strip()),
                "text": full_text,
            }
        )

        # Scan blocks for Figure / Table captions
        for blk in blocks:
            if blk[6] != 0:  # skip non-text blocks
                continue
            btext = blk[4].strip()
            if not btext:
                continue
            # Also check first line or split inside block if two captions got merged
            cap = _is_caption_text(btext)
            if cap:
                cid = cap["canonical_id"]
                if cid and cid not in seen_ids:
                    seen_ids.add(cid)
                    cap["page"] = pno
                    cap["caption_bbox"] = [round(v, 1) for v in blk[:4]]
                    cap["image_path"] = None
                    cap["crop_status"] = "pending" if cap["kind"] == "figure" else "table_text"
                    if cap["kind"] == "figure":
                        figures.append(cap)
                    else:
                        tables.append(cap)
            else:
                # Check line-by-line within block in case caption follows a short label
                lines = btext.splitlines()
                for li, ln in enumerate(lines):
                    cap2 = _is_caption_text(" ".join(lines[li : li + 5]))
                    if cap2:
                        cid = cap2["canonical_id"]
                        if cid and cid not in seen_ids:
                            seen_ids.add(cid)
                            cap2["page"] = pno
                            cap2["caption_bbox"] = [round(v, 1) for v in blk[:4]]
                            cap2["image_path"] = None
                            cap2["crop_status"] = "pending" if cap2["kind"] == "figure" else "table_text"
                            if cap2["kind"] == "figure":
                                figures.append(cap2)
                            else:
                                tables.append(cap2)
                        break

    # Crop figure regions
    _crop_figures_with_fitz(
        doc,
        figures,
        fig_dir,
        crop_overrides=crop_overrides,
        page_dicts=page_dicts,
        tables=tables,
        issues_out=issues,
    )

    # Detect individual scanned / image-only pages (< 80 extracted chars) and save reference render
    scanned_pages: List[int] = []
    scanned_page_images: Dict[str, str] = {}
    for p in pages:
        if p["char_count"] < 80:
            pno = p["page"]
            scanned_pages.append(pno)
            try:
                fig_dir.mkdir(parents=True, exist_ok=True)
                sp_png = fig_dir / f"scanned_page_{pno}.png"
                doc[pno - 1].get_pixmap(dpi=150, alpha=False).save(str(sp_png))
                scanned_page_images[str(pno)] = str(sp_png)
            except Exception:
                pass
    if scanned_pages:
        issues.append(
            {
                "code": "scanned_page_detected",
                "severity": "warning",
                "pages": scanned_pages,
                "message": (
                    f"Page(s) {scanned_pages} have <80 extractable text characters (likely scanned/image-only). "
                    "Do NOT fabricate formulas, table cells, or figure labels from these pages; record this limit honestly in uncertainty."
                ),
            }
        )

    # Detect true paper title from page 1 largest font spans (using cached pdict)
    p1_largest_title = ""
    try:
        if 1 in page_dicts:
            p1_dict = page_dicts[1]
            span_lines: List[Tuple[float, float, str]] = []
            for blk in p1_dict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    spans = line.get("spans", [])
                    if not spans:
                        continue
                    txt = "".join(sp.get("text", "") for sp in spans).strip()
                    if len(txt) < 4 or re.match(r"^(?:arXiv:|http|www\.|\d+$)", txt, re.I):
                        continue
                    max_sz = max(float(sp.get("size", 0)) for sp in spans)
                    y0 = float(line.get("bbox", [0, 0, 0, 0])[1])
                    if y0 < doc[0].rect.height * 0.48:
                        span_lines.append((max_sz, y0, txt))
            if span_lines:
                top_sz = max(x[0] for x in span_lines)
                title_parts = [t for sz, y, t in sorted(span_lines, key=lambda x: x[1]) if sz >= top_sz - 1.2]
                p1_largest_title = " ".join(title_parts[:3]).strip()
    except Exception:
        pass
    if p1_largest_title:
        metadata["extracted_p1_title"] = p1_largest_title

    # Also render page 1 preview for visual reference if needed
    doc.close()
    return {
        "status": "ok",
        "backend": "fitz",
        "page_count": len(pages),
        "metadata": metadata,
        "issues": issues,
        "pages": pages,
        "figures": figures,
        "tables": tables,
        "scanned_pages": scanned_pages,
        "scanned_page_images": scanned_page_images,
    }


def _extract_captions_from_plain_pages(pages: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    seen = set()
    for p in pages:
        lines = [ln.strip() for ln in p["text"].splitlines()]
        for i, ln in enumerate(lines):
            if not ln:
                continue
            chunk = " ".join(lines[i : min(len(lines), i + 5)])
            cap = _is_caption_text(chunk)
            if cap and cap["canonical_id"] and cap["canonical_id"] not in seen:
                seen.add(cap["canonical_id"])
                cap["page"] = p["page"]
                cap["caption_bbox"] = None
                cap["image_path"] = None
                cap["crop_status"] = "no_fitz_backend" if cap["kind"] == "figure" else "table_text"
                if cap["kind"] == "figure":
                    figures.append(cap)
                else:
                    tables.append(cap)
    return figures, tables


def extract_with_pdfplumber(pdf_path: Path) -> Dict[str, Any]:
    import pdfplumber  # type: ignore

    pages = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for idx, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            pages.append(
                {
                    "page": idx + 1,
                    "width_pt": round(float(page.width), 1),
                    "height_pt": round(float(page.height), 1),
                    "char_count": len(txt.strip()),
                    "text": txt,
                }
            )
    figs, tabs = _extract_captions_from_plain_pages(pages)
    return {
        "status": "ok",
        "backend": "pdfplumber",
        "page_count": len(pages),
        "metadata": {},
        "issues": [{"code": "figure_crop_degraded", "severity": "warning", "message": "PyMuPDF unavailable; extracted text via pdfplumber without cropped figure PNGs."}],
        "pages": pages,
        "figures": figs,
        "tables": tabs,
    }


def extract_with_pypdf(pdf_path: Path) -> Dict[str, Any]:
    from pypdf import PdfReader  # type: ignore

    reader = PdfReader(str(pdf_path))
    if reader.is_encrypted:
        try:
            res = reader.decrypt("")
            if res == 0:
                return {
                    "status": "encrypted_pdf",
                    "backend": "pypdf",
                    "page_count": 0,
                    "issues": [{"code": "pdf_encrypted", "severity": "error", "message": f"PDF {pdf_path.name} is encrypted."}],
                    "pages": [],
                    "figures": [],
                    "tables": [],
                }
        except Exception:
            return {
                "status": "encrypted_pdf",
                "backend": "pypdf",
                "page_count": 0,
                "issues": [{"code": "pdf_encrypted", "severity": "error", "message": f"PDF {pdf_path.name} is encrypted."}],
                "pages": [],
                "figures": [],
                "tables": [],
            }
    pages = []
    for idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        pages.append({"page": idx + 1, "char_count": len(txt.strip()), "text": txt})
    figs, tabs = _extract_captions_from_plain_pages(pages)
    return {
        "status": "ok",
        "backend": "pypdf",
        "page_count": len(pages),
        "metadata": {},
        "issues": [{"code": "figure_crop_degraded", "severity": "warning", "message": "PyMuPDF unavailable; extracted text via pypdf without cropped figure PNGs."}],
        "pages": pages,
        "figures": figs,
        "tables": tabs,
    }


def extract_with_pdftotext(pdf_path: Path) -> Dict[str, Any]:
    bin_path = shutil.which("pdftotext")
    if not bin_path:
        return {
            "status": "no_extractor",
            "backend": "none",
            "page_count": 0,
            "issues": [{"code": "no_pdf_backend", "severity": "error", "message": "No PDF extraction backend available (fitz, pdfplumber, pypdf, pdftotext all missing)."}],
            "pages": [],
            "figures": [],
            "tables": [],
        }
    rc, out, err = run_cmd([bin_path, str(pdf_path), "-"], timeout=60)
    if rc != 0:
        is_enc = "password" in err.lower() or "encrypt" in err.lower()
        return {
            "status": "encrypted_pdf" if is_enc else "extract_error",
            "backend": "pdftotext",
            "page_count": 0,
            "issues": [{"code": "pdf_encrypted" if is_enc else "pdftotext_error", "severity": "error", "message": err.strip() or f"pdftotext exited {rc}"}],
            "pages": [],
            "figures": [],
            "tables": [],
        }
    raw_pages = out.split("\x0c")
    if raw_pages and not raw_pages[-1].strip():
        raw_pages = raw_pages[:-1]
    pages = [{"page": i + 1, "char_count": len(t.strip()), "text": t} for i, t in enumerate(raw_pages)]
    figs, tabs = _extract_captions_from_plain_pages(pages)
    return {
        "status": "ok",
        "backend": "pdftotext",
        "page_count": len(pages),
        "metadata": {},
        "issues": [{"code": "figure_crop_degraded", "severity": "warning", "message": "Extracted text via pdftotext CLI without cropped figure PNGs."}],
        "pages": pages,
        "figures": figs,
        "tables": tabs,
    }


def _guess_title_and_abstract(pages: List[Dict[str, Any]], metadata: Dict[str, Any]) -> Tuple[str, str]:
    extracted_p1 = (metadata.get("extracted_p1_title") or "").strip()
    meta_title = (metadata.get("title") or "").strip()
    p1_text = pages[0]["text"] if pages else ""
    p1_lines = [ln.strip() for ln in p1_text.splitlines() if ln.strip()]

    # Heuristic title from page 1 top lines (skip arXiv header / conference stamp / copyright)
    title_cands = []
    for ln in p1_lines[:12]:
        if re.match(r"^(?:arXiv:|Preprint|Published|Proceedings|Provided proper|Permission|Copyright|ICML|NeurIPS|ICLR|CVPR|ACL|EMNLP|AAAI|Nature|Science|\d+$)", ln, re.I):
            continue
        if len(ln) >= 12 and "@" not in ln:
            title_cands.append(ln)
            if len(title_cands) >= 2:
                break
    guessed_title = extracted_p1 or (" ".join(title_cands[:2]) if title_cands else (meta_title or "Untitled Paper"))
    if not extracted_p1 and meta_title and len(meta_title) >= 12 and not meta_title.lower().startswith("microsoft word"):
        guessed_title = meta_title

    # Abstract
    abstract = ""
    m = re.search(r"(?:^|\n)\s*(?:Abstract|摘要)\s*[:：.\n]\s*(.+?)(?=\n\s*(?:1\.?\s+Introduction|I\.?\s+Introduction|Keywords|Index Terms|引言|1\s+引言)|\Z)", p1_text, re.IGNORECASE | re.DOTALL)
    if m:
        abstract = _clean_text(m.group(1))[:1800]
    else:
        abstract = _clean_text(p1_text[:1500])
    return guessed_title, abstract


def build_paper_digest_md(index: Dict[str, Any]) -> str:
    """Create a compact Markdown digest for low-token LLM slide planning."""
    lines: List[str] = []
    lines.append(f"# Paper Digest: {index.get('title', 'Unknown')}")
    lines.append("")
    lines.append(f"- **Source PDF**: `{index.get('source_pdf')}`")
    lines.append(f"- **Pages**: {index.get('page_count', 0)} | **Backend**: `{index.get('backend')}` | **Status**: `{index.get('status')}`")
    if index.get("issues"):
        lines.append("- **Extraction Issues**:")
        for iss in index["issues"]:
            lines.append(f"  - [{iss.get('severity', 'info')}] `{iss.get('code')}`: {iss.get('message')}")
    lines.append("")
    lines.append("## Abstract / Opening (p. 1)")
    lines.append(index.get("abstract", "(No abstract extracted)"))
    lines.append("")

    lines.append("## Section Outline")
    for sec in index.get("sections", [])[:40]:
        lines.append(f"- **p. {sec['page']}** — `{sec['heading']}`: {sec.get('excerpt', '')[:220]}")
    lines.append("")

    lines.append("## Figures Catalog (Verified IDs)")
    if not index.get("figures"):
        lines.append("- (No figure captions detected)")
    for fig in index.get("figures", []):
        schem_tag = " [SCHEMATIC/OVERVIEW]" if fig.get("is_schematic_likely") else " [DATA/RESULT]"
        if fig.get("image_path"):
            ar_s = f", ar={fig.get('aspect_ratio')}" if fig.get("aspect_ratio") else ""
            warn_s = " [BORDER_INK_WARN]" if fig.get("border_ink_warning") else ""
            img_info = f" | cropped: `{fig['image_path']}` ({fig.get('image_width_px')}x{fig.get('image_height_px')}{ar_s}){warn_s}"
        else:
            img_info = f" | crop: `{fig.get('crop_status')}`"
        lines.append(f"- **{fig['display_id']}** (`{fig['canonical_id']}`, p. {fig['page']}){schem_tag}{img_info}")
        lines.append(f"  - Caption: {fig['caption'][:320]}")
    if index.get("scanned_pages"):
        lines.append("")
        lines.append(f"## Scanned / Image-Only Pages Detected: {index['scanned_pages']}")
        for pno_s, sp_img in (index.get("scanned_page_images") or {}).items():
            lines.append(f"- Page {pno_s}: low/no text layer; reference render saved at `{sp_img}`")
    lines.append("")

    lines.append("## Tables Catalog (Verified IDs)")
    if not index.get("tables"):
        lines.append("- (No table captions detected)")
    for tab in index.get("tables", []):
        lines.append(f"- **{tab['display_id']}** (`{tab['canonical_id']}`, p. {tab['page']})")
        lines.append(f"  - Caption: {tab['caption'][:320]}")
    lines.append("")

    lines.append("## Key Quantitative Facts (Sampled per Page)")
    for nf in index.get("numeric_facts", [])[:60]:
        lines.append(f"- p. {nf['page']}: `{nf['raw']}` — {nf['context'][:140]}")
    lines.append("")

    if index.get("formula_signals"):
        lines.append("## Formula / Math Signals")
        for fs in index["formula_signals"][:15]:
            lines.append(f"- p. {fs['page']}: eq_refs={fs['equation_ref_count']}, math_syms={fs['math_symbol_count']}, garbled={fs['garbled_glyph_count']} — {fs['note']}")
        lines.append("")

    lines.append("## Page Text Summaries (First 1200 chars per non-reference page)")
    for p in index.get("pages", []):
        txt = _clean_text(p.get("text", ""))
        if not txt:
            continue
        # Stop dumping full text once deep into references unless short paper
        if p["page"] > 3 and re.match(r"^(?:References|参考文献)\b", txt[:60], re.IGNORECASE):
            lines.append(f"### Page {p['page']} (References start — truncated)")
            lines.append(txt[:300])
            break
        lines.append(f"### Page {p['page']}")
        lines.append(txt[:1400])
        lines.append("")

    return "\n".join(lines)


def _extract_verbatim_snippets(
    pages: List[Dict[str, Any]],
    tables: List[Dict[str, Any]],
    figures: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Extract verbatim-quotable source snippets (theorems, hypotheses, table previews) & observed Unicode units."""
    snippets: List[Dict[str, Any]] = []
    seen_snip = set()
    stmt_re = re.compile(
        r"(?:^|\n)\s*((?:Theorem|Corollary|Proposition|Lemma|Conjecture|Definition|Hypothesis|Hypotheses)\s+[A-Z0-9][^\n]{0,40}\.?[^\n]*(?:\n[^\n]{1,120}){0,2})",
        re.MULTILINE,
    )
    list_re = re.compile(
        r"(?:^|\n)\s*((?:four|three|five|4|3|5)\s+(?:surface|model|hypothes|mechanism|case|scenario|regime)[^\n]{0,140}(?:\n[^\n]{1,120}){0,2})",
        re.IGNORECASE | re.MULTILINE,
    )
    for p in pages:
        pno = p["page"]
        txt = p.get("text", "")
        if not txt or len(txt) < 80:
            continue
        for kind, rx in (("statement", stmt_re), ("enumeration", list_re)):
            for m in rx.finditer(txt):
                raw = re.sub(r"\s+", " ", m.group(1)).strip()[:240]
                key = (pno, raw[:60].lower())
                if len(raw) >= 24 and key not in seen_snip:
                    seen_snip.add(key)
                    snippets.append({"page": pno, "kind": kind, "quote": raw})
                    if len(snippets) >= 28:
                        break
            if len(snippets) >= 28:
                break

    # Add verbatim table excerpts (text immediately following each table caption on its page)
    page_text_map = {p["page"]: p.get("text", "") for p in pages}
    for tab in tables[:10]:
        pno = tab.get("page")
        ptxt = page_text_map.get(pno, "")
        disp = tab.get("display_id", "Table")
        if not ptxt:
            continue
        cap = (tab.get("caption") or "").strip()
        anchor = cap[:36] if len(cap) >= 12 else disp
        pos = ptxt.find(anchor)
        if pos >= 0:
            excerpt = re.sub(r"\s+", " ", ptxt[pos : pos + 320]).strip()
            snippets.append({"page": pno, "kind": "table_excerpt", "ref_id": tab.get("canonical_id"), "quote": excerpt})

    # Detect exact Unicode scientific units present in source text (for verbatim fidelity checking)
    full_txt = "\n".join(p.get("text", "") for p in pages)
    unicode_unit_candidates = ["μM", "µM", "μm", "µm", "μs", "µs", "μL", "µL", "μg", "µg", "±", "×", "⁻¹", "⁻²", "²", "³", "°C", "Å", "Ω", "≤", "≥", "≈", "→", "·"]
    observed_units = [u for u in unicode_unit_candidates if u in full_txt]
    return snippets[:36], observed_units


def extract_paper(
    pdf_path: Path,
    work_dir: Path,
    forced_backend: Optional[str] = None,
    crop_overrides: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    fig_dir = work_dir / "extracted_figures"
    backends = [forced_backend] if forced_backend else ["fitz", "pdfplumber", "pypdf", "pdftotext"]

    raw: Optional[Dict[str, Any]] = None
    last_err = None
    for b in backends:
        try:
            if b == "fitz":
                raw = extract_with_fitz(pdf_path, fig_dir, crop_overrides=crop_overrides)
                break
            elif b == "pdfplumber":
                raw = extract_with_pdfplumber(pdf_path)
                break
            elif b == "pypdf":
                raw = extract_with_pypdf(pdf_path)
                break
            elif b == "pdftotext":
                raw = extract_with_pdftotext(pdf_path)
                break
        except ImportError as exc:
            last_err = str(exc)
            continue
        except Exception as exc:
            last_err = f"{b}: {exc}"
            continue

    if raw is None:
        raw = {
            "status": "extract_error",
            "backend": "none",
            "page_count": 0,
            "metadata": {},
            "issues": [{"code": "extract_failed", "severity": "error", "message": str(last_err or "Unknown extraction failure")}],
            "pages": [],
            "figures": [],
            "tables": [],
        }

    pages = raw.get("pages", [])
    issues = list(raw.get("issues", []))

    # Detect scanned / low-text PDFs
    if pages:
        avg_chars = sum(p.get("char_count", 0) for p in pages) / len(pages)
        if avg_chars < 60:
            issues.append(
                {
                    "code": "low_text_layer",
                    "severity": "warning",
                    "message": f"Average extracted characters per page is only {avg_chars:.1f}; PDF may be scanned or image-only.",
                }
            )

    sections = _extract_sections_from_pages(pages)
    formula_signals = _detect_formula_signals(pages)
    verbatim_snippets, observed_unicode_units = _extract_verbatim_snippets(
        pages, raw.get("tables", []), raw.get("figures", [])
    )

    # Extract quantitative facts with page context
    numeric_facts: List[Dict[str, Any]] = []
    seen_nf = set()
    for p in pages:
        txt = re.sub(r"\s+", " ", p.get("text", ""))
        for claim in extract_numeric_claims(txt):
            key = (p["page"], claim["raw"].lower())
            if key in seen_nf:
                continue
            seen_nf.add(key)
            pos = txt.lower().find(claim["raw"].lower())
            ctx = txt[max(0, pos - 55) : min(len(txt), pos + len(claim["raw"]) + 75)].strip() if pos >= 0 else ""
            numeric_facts.append(
                {
                    "page": p["page"],
                    "raw": claim["raw"],
                    "number": claim["number"],
                    "unit": claim["unit"],
                    "kind": claim["kind"],
                    "context": ctx,
                }
            )

    title, abstract = _guess_title_and_abstract(pages, raw.get("metadata", {}))

    # Warn if figures couldn't be cropped or triggered border-ink clip warning
    uncropped = [f["display_id"] for f in raw.get("figures", []) if not f.get("image_path")]
    if uncropped:
        issues.append(
            {
                "code": "figures_not_cropped",
                "severity": "warning",
                "message": f"Could not cleanly crop figure image(s): {', '.join(uncropped)}. Cite by caption/page or inspect full page render.",
            }
        )
    edge_warn_figs = [f["display_id"] for f in raw.get("figures", []) if f.get("border_ink_warning")]
    if edge_warn_figs:
        issues.append(
            {
                "code": "figure_border_ink_warning",
                "severity": "warning",
                "message": f"Cropped figure(s) have dark ink touching outer border (>3.5%): {', '.join(edge_warn_figs)}. Inspect PNG or adjust via --crop-override.",
            }
        )

    # Build ranked key_results_checklist (main result tables + key numbers, numbered equations, main data figures)
    page_text_map = {p["page"]: p.get("text", "") for p in pages}
    key_tables_checklist: List[Dict[str, Any]] = []
    num_tok_re = re.compile(r"(?<![A-Za-z0-9_])([+-−]?\d+(?:,\d{3})*(?:\.\d+)?%?)(?![A-Za-z0-9_])")
    for tab in raw.get("tables", [])[:10]:
        pno = tab.get("page")
        ptxt = page_text_map.get(pno, "")
        cap = (tab.get("caption") or "").strip()
        disp = tab.get("display_id", "Table")
        anchor = cap[:36] if len(cap) >= 12 else disp
        pos = ptxt.find(anchor) if ptxt else -1
        window = ptxt[pos : pos + 1400] if pos >= 0 else ptxt[:1200]
        # Filter out pure small integers (row indices / years) to focus on salient quantitative table entries
        nums: List[str] = []
        seen_n = set()
        for m_n in num_tok_re.finditer(window):
            tok = m_n.group(1)
            if tok in seen_n:
                continue
            if re.match(r"^(?:19|20)\d{2}$", tok):
                continue
            if "." in tok or "%" in tok or len(tok.replace(",", "").lstrip("+-−")) >= 3:
                seen_n.add(tok)
                nums.append(tok)
            if len(nums) >= 10:
                break
        key_tables_checklist.append(
            {
                "canonical_id": tab.get("canonical_id"),
                "display_id": disp,
                "page": pno,
                "caption": cap[:180],
                "key_numbers": nums,
            }
        )

    # Numbered equations referenced in text
    eq_refs_found = sorted(
        {
            int(m_eq.group(1))
            for p in pages
            for m_eq in re.finditer(r"\b(?:Eq(?:uation)?s?\.?)\s*\(?(\d{1,2})\)?", p.get("text", ""), re.IGNORECASE)
        }
    )[:20]

    key_results_checklist = {
        "tables": key_tables_checklist,
        "main_data_figures": [
            {"canonical_id": f.get("canonical_id"), "display_id": f.get("display_id"), "page": f.get("page")}
            for f in raw.get("figures", [])
            if not f.get("is_schematic_likely")
        ][:12],
        "referenced_equation_numbers": eq_refs_found,
    }

    index = {
        "extracted_at": utc_now_iso(),
        "source_pdf": str(pdf_path),
        "source_sha256": sha256_file(pdf_path),
        "status": raw.get("status", "ok"),
        "backend": raw.get("backend"),
        "page_count": raw.get("page_count", len(pages)),
        "title": title,
        "abstract": abstract,
        "metadata": raw.get("metadata", {}),
        "sections": sections,
        "figures": raw.get("figures", []),
        "tables": raw.get("tables", []),
        "scanned_pages": raw.get("scanned_pages", []),
        "scanned_page_images": raw.get("scanned_page_images", {}),
        "valid_ref_ids": sorted(
            {item["canonical_id"] for item in (raw.get("figures", []) + raw.get("tables", [])) if item.get("canonical_id")}
        ),
        "key_results_checklist": key_results_checklist,
        "numeric_facts": numeric_facts,
        "verbatim_snippets": verbatim_snippets,
        "observed_unicode_units": observed_unicode_units,
        "formula_signals": formula_signals,
        "issues": issues,
        "pages": pages,
    }
    return index


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract structured paper evidence index and cropped figures from PDF.")
    parser.add_argument("--pdf", default=None, help="Path to paper PDF (default: read from case_profile.json)")
    parser.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    parser.add_argument("--backend", default=None, choices=["fitz", "pdfplumber", "pypdf", "pdftotext"], help="Force a specific PDF backend")
    parser.add_argument(
        "--crop-override",
        action="append",
        default=[],
        help="Override crop bbox for a figure: 'fig:1=page:x0,y0,x1,y1' or 'fig:1=page:norm:x0,y0,x1,y1' (0-1000 coords)",
    )
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir)
    work_dir = paths["work_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)

    pdf_path: Optional[Path] = Path(args.pdf) if args.pdf else None
    if pdf_path is None:
        cp_file = work_dir / "case_profile.json"
        if cp_file.is_file():
            cp = read_json(cp_file)
            if cp.get("primary_paper_pdf"):
                pdf_path = Path(cp["primary_paper_pdf"])

    if pdf_path is None or not pdf_path.is_file():
        err_index = {
            "extracted_at": utc_now_iso(),
            "source_pdf": str(pdf_path) if pdf_path else None,
            "status": "missing_pdf",
            "backend": "none",
            "page_count": 0,
            "sections": [],
            "figures": [],
            "tables": [],
            "valid_ref_ids": [],
            "numeric_facts": [],
            "formula_signals": [],
            "issues": [{"code": "missing_pdf", "severity": "error", "message": f"Paper PDF not found: {pdf_path}"}],
            "pages": [],
        }
        write_json(work_dir / "evidence_index.json", err_index)
        emit_budget_heartbeat(work_dir, "step1_extract_paper")
        print(json.dumps({"status": "missing_pdf", "pdf": str(pdf_path)}, ensure_ascii=False))
        return 1

    overrides = _parse_crop_overrides(args.crop_override)
    index = extract_paper(pdf_path, work_dir, forced_backend=args.backend, crop_overrides=overrides)
    index_path = work_dir / "evidence_index.json"
    write_json(index_path, index)

    digest_md = build_paper_digest_md(index)
    digest_path = work_dir / "paper_digest.md"
    digest_path.write_text(digest_md, encoding="utf-8")

    budget_info = emit_budget_heartbeat(work_dir, "step1_extract_paper")

    summary = {
        "status": index["status"],
        "backend": index["backend"],
        "title": index["title"],
        "page_count": index["page_count"],
        "sections_count": len(index["sections"]),
        "figures_count": len(index["figures"]),
        "cropped_figures_count": sum(1 for f in index["figures"] if f.get("image_path")),
        "border_ink_warnings_count": sum(1 for f in index["figures"] if f.get("border_ink_warning")),
        "tables_count": len(index["tables"]),
        "scanned_pages": index.get("scanned_pages", []),
        "numeric_facts_count": len(index["numeric_facts"]),
        "issues": index["issues"],
        "budget": budget_info,
        "written": [str(index_path), str(digest_path)],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if index["status"] == "ok" else 2


if __name__ == "__main__":
    sys.exit(main())
