#!/usr/bin/env python3
"""Step 4: Render PPTX to PDF and per-slide PNG previews and record provenance.

Uses:
  - soffice/libreoffice --headless (with isolated user profile) for PPTX -> PDF
  - pdftoppm -png -r 150 (or PyMuPDF fallback) for PDF -> PNG

Never fabricates previews when LibreOffice or rasterizers are missing; records
honest render_status and full software/font/file-hash provenance.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    contrast_ratio,
    emit_budget_heartbeat,
    get_runtime_paths,
    load_presentation_rules,
    read_font_cmap_codepoints,
    read_json,
    resolve_host_font_file,
    run_cmd,
    sha256_file,
    utc_now_iso,
    write_json,
)

_RULES = load_presentation_rules()
_TYPO_RULES = _RULES.get("typography_and_layout") or {}
_MIN_BODY_PT_RULE = float(_TYPO_RULES.get("min_body_font_pt", 14.0)) - 0.2
_MIN_SOURCE_PT_RULE = float(_TYPO_RULES.get("min_source_font_pt", 14.0)) - 0.2
_MIN_GAP_PT_RULE = float(_TYPO_RULES.get("min_text_vertical_gap_pt", 4.0))


def _count_pdf_pages(pdf_path: Path) -> Optional[int]:
    try:
        import fitz  # type: ignore

        with fitz.open(str(pdf_path)) as doc:
            return len(doc)
    except Exception:
        pass
    try:
        from pypdf import PdfReader  # type: ignore

        return len(PdfReader(str(pdf_path)).pages)
    except Exception:
        pass
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        rc, out, _ = run_cmd([pdfinfo, str(pdf_path)], timeout=15)
        if rc == 0:
            for ln in out.splitlines():
                if ln.lower().startswith("pages:"):
                    try:
                        return int(ln.split(":", 1)[1].strip())
                    except ValueError:
                        pass
    return None


def _verify_png_integrity(png_path: Path) -> bool:
    """Verify a PNG file is non-empty and completely decodable (not truncated)."""
    if not png_path.is_file() or png_path.stat().st_size < 128:
        return False
    try:
        from PIL import Image

        with Image.open(png_path) as im:
            im.load()
        return True
    except Exception:
        return False


def _group_contiguous_pages(pages: List[int]) -> List[Tuple[int, int]]:
    """Group sorted 1-based page numbers into contiguous (start, end) ranges for minimal pdftoppm calls."""
    if not pages:
        return []
    uniq = sorted({int(p) for p in pages if int(p) >= 1})
    ranges: List[Tuple[int, int]] = []
    s = e = uniq[0]
    for p in uniq[1:]:
        if p == e + 1:
            e = p
        else:
            ranges.append((s, e))
            s = e = p
    ranges.append((s, e))
    return ranges


def _render_pdf_to_pngs(
    pdf_path: Path,
    png_dir: Path,
    dpi: int = 100,
    changed_pages: Optional[List[int]] = None,
    prev_png_dir: Optional[Path] = None,
    total_pages: Optional[int] = None,
) -> Dict[str, Any]:
    png_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = png_dir / ".tmp_render"
    if tmp_dir.exists():
        shutil.rmtree(tmp_dir, ignore_errors=True)
    tmp_dir.mkdir(parents=True, exist_ok=True)

    pdftoppm = shutil.which("pdftoppm")
    pdftoppm_err = "pdftoppm not found"
    rendered_by_page: Dict[int, Path] = {}
    reused_pages: List[int] = []
    rendered_pages: List[int] = []
    backend_used: Optional[str] = None

    # Incremental path: reuse cached PNGs for unchanged slides when prev_png_dir has valid slide_NN.png files
    incremental_pages_to_render: Optional[List[int]] = None
    if changed_pages is not None and prev_png_dir is not None and prev_png_dir.is_dir() and total_pages and total_pages >= 1:
        changed_set = {int(p) for p in changed_pages if 1 <= int(p) <= total_pages}
        reusable: Dict[int, Path] = {}
        need_render: List[int] = []
        for pno in range(1, total_pages + 1):
            cached = prev_png_dir / f"slide_{pno:02d}.png"
            if pno not in changed_set and _verify_png_integrity(cached):
                reusable[pno] = cached
            else:
                need_render.append(pno)
        if reusable:
            incremental_pages_to_render = need_render
            for pno, cpath in reusable.items():
                dst_tmp = tmp_dir / f"reused_{pno:02d}.png"
                shutil.copy2(cpath, dst_tmp)
                rendered_by_page[pno] = dst_tmp
                reused_pages.append(pno)
            if not need_render:
                backend_used = "cached"

    if incremental_pages_to_render is not None:
        if incremental_pages_to_render and pdftoppm:
            ok_inc = True
            for p_start, p_end in _group_contiguous_pages(incremental_pages_to_render):
                prefix = tmp_dir / f"inc_{p_start}_{p_end}"
                rc, out, err = run_cmd(
                    [pdftoppm, "-png", "-r", str(dpi), "-f", str(p_start), "-l", str(p_end), str(pdf_path), str(prefix)],
                    timeout=90,
                )
                if rc != 0:
                    ok_inc = False
                    pdftoppm_err = err.strip() or out.strip()
                    break
                got = sorted(tmp_dir.glob(f"inc_{p_start}_{p_end}-*.png"))
                expected_cnt = p_end - p_start + 1
                if len(got) != expected_cnt or not all(_verify_png_integrity(p) for p in got):
                    ok_inc = False
                    pdftoppm_err = f"pdftoppm incremental range {p_start}-{p_end} missing or corrupted PNG"
                    break
                for offset, fp in enumerate(got):
                    pno = p_start + offset
                    rendered_by_page[pno] = fp
                    rendered_pages.append(pno)
            if ok_inc:
                backend_used = "pdftoppm_incremental"
            else:
                # Fall back to full/fitz render cleanly
                for pno in list(rendered_pages):
                    rendered_by_page.pop(pno, None)
                rendered_pages.clear()
                incremental_pages_to_render = list(range(1, (total_pages or 0) + 1))
                reused_pages.clear()
                rendered_by_page.clear()
        elif incremental_pages_to_render and not pdftoppm:
            # PyMuPDF incremental fallback
            try:
                import fitz  # type: ignore

                with fitz.open(str(pdf_path)) as doc:
                    for pno in incremental_pages_to_render:
                        if 1 <= pno <= len(doc):
                            pix = doc[pno - 1].get_pixmap(dpi=dpi, alpha=False)
                            out_png = tmp_dir / f"slide_{pno:02d}.png"
                            pix.save(str(out_png))
                            if not _verify_png_integrity(out_png):
                                raise RuntimeError(f"Truncated PNG rendered at slide {pno}")
                            rendered_by_page[pno] = out_png
                            rendered_pages.append(pno)
                backend_used = "fitz_incremental"
            except Exception:
                rendered_by_page.clear()
                reused_pages.clear()
                rendered_pages.clear()

    rendered_tmp: List[Path] = []
    if backend_used is not None and total_pages and len(rendered_by_page) == total_pages:
        rendered_tmp = [rendered_by_page[pno] for pno in range(1, total_pages + 1)]
    else:
        reused_pages.clear()
        rendered_pages.clear()
        if pdftoppm:
            prefix = tmp_dir / "slide"
            rc, out, err = run_cmd([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], timeout=90)
            if rc == 0:
                raw_pngs = sorted(tmp_dir.glob("slide-*.png"))
                if raw_pngs and all(_verify_png_integrity(p) for p in raw_pngs):
                    rendered_tmp = raw_pngs
                    rendered_pages = list(range(1, len(raw_pngs) + 1))
                    backend_used = "pdftoppm"
                else:
                    pdftoppm_err = "pdftoppm output missing or failed PNG integrity check"
            else:
                pdftoppm_err = err.strip() or out.strip()

        # Fallback: PyMuPDF
        if not rendered_tmp:
            try:
                import fitz  # type: ignore

                for old in tmp_dir.glob("*.png"):
                    old.unlink()
                with fitz.open(str(pdf_path)) as doc:
                    for idx, page in enumerate(doc, start=1):
                        pix = page.get_pixmap(dpi=dpi, alpha=False)
                        out_png = tmp_dir / f"slide_{idx:02d}.png"
                        pix.save(str(out_png))
                        if not _verify_png_integrity(out_png):
                            raise RuntimeError(f"Truncated PNG rendered at slide {idx}")
                        rendered_tmp.append(out_png)
                        rendered_pages.append(idx)
                backend_used = "fitz"
            except Exception as exc:
                shutil.rmtree(tmp_dir, ignore_errors=True)
                return {
                    "status": "unavailable",
                    "backend": None,
                    "error": f"pdftoppm failed ({pdftoppm_err}); PyMuPDF fallback failed ({exc})",
                    "png_paths": [],
                    "rendered_pages": [],
                    "reused_pages": [],
                }

    # Atomic swap of verified PNGs into png_dir
    for old in list(png_dir.glob("slide_*.png")) + list(png_dir.glob("slide-*.png")):
        try:
            old.unlink()
        except Exception:
            pass
    normalized: List[str] = []
    for idx, src_p in enumerate(rendered_tmp, start=1):
        target = png_dir / f"slide_{idx:02d}.png"
        os.replace(src_p, target)
        normalized.append(str(target))
    shutil.rmtree(tmp_dir, ignore_errors=True)
    return {
        "status": "ok",
        "backend": backend_used,
        "dpi": dpi,
        "png_paths": normalized,
        "rendered_pages": sorted(rendered_pages),
        "reused_pages": sorted(reused_pages),
    }


def _render_single_contact_sheet(
    indexed_paths: List[Tuple[int, Path]],
    out_path: Path,
    cols: int = 3,
    thumb_w: int = 600,
) -> Optional[str]:
    """Render one labeled grid image for the given list of (1-based slide_num, png_path)."""
    if not indexed_paths:
        return None
    from PIL import Image, ImageDraw

    with Image.open(indexed_paths[0][1]) as first_im:
        ar = first_im.width / max(first_im.height, 1)
    thumb_h = max(120, int(round(thumb_w / ar)))
    n = len(indexed_paths)
    eff_cols = min(cols, n)
    rows = math.ceil(n / eff_cols)
    pad = 16
    hdr = 26
    canvas_w = eff_cols * thumb_w + (eff_cols + 1) * pad
    canvas_h = rows * (thumb_h + hdr) + (rows + 1) * pad
    canvas = Image.new("RGB", (canvas_w, canvas_h), (236, 240, 244))
    draw = ImageDraw.Draw(canvas)

    for grid_idx, (slide_num, p) in enumerate(indexed_paths):
        r, c = divmod(grid_idx, eff_cols)
        x0 = pad + c * (thumb_w + pad)
        y0 = pad + r * (thumb_h + hdr + pad)
        draw.text((x0 + 4, y0 + 5), f"Slide {slide_num:02d} ({p.name})", fill=(25, 32, 42))
        draw.rectangle([x0 - 1, y0 + hdr - 1, x0 + thumb_w, y0 + hdr + thumb_h], outline=(160, 170, 182), width=2)
        with Image.open(p) as im:
            im_rgb = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            canvas.paste(im_rgb, (x0, y0 + hdr))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(out_path))
    return str(out_path)


def _build_contact_sheets(
    png_paths: List[str],
    out_path: Path,
    cols: int = 3,
    thumb_w: int = 600,
    max_per_sheet: int = 12,
) -> List[str]:
    """Stitch per-slide PNGs into 1-2 crisp labeled contact sheet grids (contact_sheet.png[, contact_sheet_2.png])."""
    if not png_paths:
        return []
    try:
        indexed_valid = [(idx + 1, Path(p)) for idx, p in enumerate(png_paths) if Path(p).is_file()]
        if not indexed_valid:
            return []
        second_path = out_path.with_name(f"{out_path.stem}_2{out_path.suffix}")
        if len(indexed_valid) <= max_per_sheet:
            p1 = _render_single_contact_sheet(indexed_valid, out_path, cols=cols, thumb_w=thumb_w)
            if second_path.is_file():
                try:
                    second_path.unlink()
                except Exception:
                    pass
            return [p1] if p1 else []

        # Split evenly across exactly 2 sheets so thumbnails remain sharp and total image count stays <= 2
        mid = math.ceil(len(indexed_valid) / 2)
        eff_cols = cols if mid <= max_per_sheet else max(cols, 4)
        p1 = _render_single_contact_sheet(indexed_valid[:mid], out_path, cols=eff_cols, thumb_w=thumb_w)
        p2 = _render_single_contact_sheet(indexed_valid[mid:], second_path, cols=eff_cols, thumb_w=thumb_w)
        return [p for p in (p1, p2) if p]
    except Exception:
        return []


def _build_contact_sheet(png_paths: List[str], out_path: Path, cols: int = 3, thumb_w: int = 600) -> Optional[str]:
    """Stitch per-slide PNGs into a primary labeled contact_sheet.png grid (and optional _2 for >12 slides)."""
    sheets = _build_contact_sheets(png_paths, out_path, cols=cols, thumb_w=thumb_w)
    return sheets[0] if sheets else None


def _sync_contact_sheets_to_work(cs_paths: List[str], work_dir: Path) -> List[str]:
    """Atomically copy generated contact_sheet*.png into work_dir so agents can inspect work/contact_sheet.png directly."""
    copied: List[str] = []
    work_dir.mkdir(parents=True, exist_ok=True)
    for src_s in cs_paths:
        src = Path(src_s)
        if not src.is_file():
            continue
        dst = work_dir / src.name
        tmp = work_dir / f".{src.name}.tmp"
        try:
            shutil.copy2(src, tmp)
            os.replace(str(tmp), str(dst))
            copied.append(str(dst))
        except Exception:
            try:
                if tmp.exists():
                    tmp.unlink()
            except Exception:
                pass
    if len(copied) == 1:
        stale2 = work_dir / "contact_sheet_2.png"
        if stale2.is_file():
            try:
                stale2.unlink()
            except Exception:
                pass
    return copied


def _audit_rendered_pngs(
    png_paths: List[str],
    only_pages: Optional[List[int]] = None,
    prev_audit: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Pixel-level audit of rendered slide PNGs: bottom-half whitespace & outer border clipping."""
    per_slide: List[Dict[str, Any]] = []
    bottom_warn_slides: List[int] = []
    border_warn_slides: List[int] = []
    prev_by_slide: Dict[int, Dict[str, Any]] = {}
    if only_pages is not None and isinstance(prev_audit, dict) and prev_audit.get("available"):
        for ps in prev_audit.get("per_slide") or []:
            sn = ps.get("slide_number")
            if isinstance(sn, int):
                prev_by_slide[sn] = ps
    only_set = set(only_pages) if only_pages is not None else None
    try:
        from PIL import Image
        import numpy as np
    except ImportError:
        return {
            "available": False,
            "per_slide": [],
            "bottom_whitespace_warning_slides": [],
            "border_clip_warning_slides": [],
        }

    for idx, p_str in enumerate(png_paths, start=1):
        if only_set is not None and idx not in only_set and idx in prev_by_slide:
            cached_ps = dict(prev_by_slide[idx])
            per_slide.append(cached_ps)
            if cached_ps.get("bottom_whitespace_warning"):
                bottom_warn_slides.append(idx)
            if cached_ps.get("border_clip_warning"):
                border_warn_slides.append(idx)
            continue
        p = Path(p_str)
        if not p.is_file():
            continue
        try:
            with Image.open(p) as im:
                im_s = im.convert("RGB")
                if im_s.width > 480:
                    new_h = max(120, int(round(im_s.height * (480.0 / im_s.width))))
                    im_s = im_s.resize((480, new_h), Image.Resampling.BILINEAR)
                arr = np.asarray(im_s, dtype=np.int16)
            h, w, _ = arr.shape
            # Estimate content-area background RGB using median of central-content canvas sample
            mid_sample = arr[int(h * 0.18) : int(h * 0.82) : 3, int(w * 0.05) : int(w * 0.95) : 3, :]
            bg_rgb = np.median(mid_sample.reshape(-1, 3), axis=0).astype(np.int16)
            diff = np.abs(arr - bg_rgb).sum(axis=2)
            fg = diff > 36  # foreground pixel mask

            # Bottom-half content band (y in [55%, 86%] excludes bottom footer strip)
            bot_band = fg[int(h * 0.55) : int(h * 0.86), int(w * 0.04) : int(w * 0.96)]
            bot_ink_ratio = float(bot_band.mean()) if bot_band.size else 0.0
            bot_blank_ratio = round(1.0 - bot_ink_ratio, 4)
            bot_warn = (idx > 1) and (bot_ink_ratio < 0.015)
            if bot_warn:
                bottom_warn_slides.append(idx)

            # Edge clipping check on left/right 2px strips inside content y-band [14%, 85%]
            cy0, cy1 = int(h * 0.14), int(h * 0.85)
            edge_w = 2
            left_px = int(fg[cy0:cy1, :edge_w].sum())
            right_px = int(fg[cy0:cy1, -edge_w:].sum())
            band_edge_tot = max(1, (cy1 - cy0) * edge_w)
            left_ratio = round(left_px / band_edge_tot, 4)
            right_ratio = round(right_px / band_edge_tot, 4)
            # Ignore cover slide full-bleed canvas (idx == 1) and decorative full-height left accent bands (> 80%)
            border_warn = (idx > 1) and ((0.04 < left_ratio < 0.80) or (0.04 < right_ratio < 0.80))
            if border_warn:
                border_warn_slides.append(idx)

            per_slide.append(
                {
                    "slide_number": idx,
                    "bottom_half_ink_ratio": round(bot_ink_ratio, 4),
                    "bottom_half_blank_ratio": bot_blank_ratio,
                    "bottom_whitespace_warning": bot_warn,
                    "left_edge_clip_px": left_px,
                    "right_edge_clip_px": right_px,
                    "border_clip_warning": border_warn,
                }
            )
        except Exception:
            continue

    return {
        "available": True,
        "per_slide": per_slide,
        "bottom_whitespace_warning_slides": bottom_warn_slides,
        "border_clip_warning_slides": border_warn_slides,
    }


def _audit_pdf_fonts_and_tofu(pdf_path: Path, pptx_declared_fonts: Optional[List[str]] = None) -> Dict[str, Any]:
    """Audit exported PDF font embedding/substitutions (via pdffonts) and tofu/missing glyphs (via PyMuPDF)."""
    audit: Dict[str, Any] = {
        "pdffonts_available": False,
        "embedded_fonts": [],
        "unembedded_fonts": [],
        "font_substitutions_detected": [],
        "tofu_or_replacement_glyph_count": 0,
        "tofu_pages": [],
        "cjk_chars_in_pdf": 0,
    }

    pdffonts_bin = shutil.which("pdffonts")
    if pdffonts_bin and pdf_path.is_file():
        rc, out, _ = run_cmd([pdffonts_bin, str(pdf_path)], timeout=20)
        if rc == 0 and out.strip():
            audit["pdffonts_available"] = True
            seen_emb = set()
            seen_unemb = set()
            for ln in out.splitlines()[2:]:
                parts = ln.split()
                if len(parts) < 6:
                    continue
                # Format: name type encoding emb sub uni object ID
                # Font name may have subset prefix like ABCDEF+DejaVuSans
                raw_name = parts[0]
                clean_name = raw_name.split("+", 1)[1] if "+" in raw_name else raw_name
                # Find emb/sub/uni flags (yes/no columns)
                yn = [p for p in parts[1:] if p in ("yes", "no")]
                emb = yn[0] if len(yn) >= 1 else "yes"
                if emb == "yes":
                    if clean_name not in seen_emb:
                        seen_emb.add(clean_name)
                        audit["embedded_fonts"].append(clean_name)
                else:
                    if clean_name not in seen_unemb:
                        seen_unemb.add(clean_name)
                        audit["unembedded_fonts"].append(clean_name)

            # Compare declared PPTX fonts against actually embedded PDF fonts
            if pptx_declared_fonts:
                emb_low = " ".join(audit["embedded_fonts"]).lower()
                for decl in pptx_declared_fonts:
                    dl_compact = re.sub(r"[\s\-_]+", "", decl.lower())
                    emb_compact = re.sub(r"[\s\-_]+", "", emb_low)
                    if dl_compact and dl_compact not in emb_compact:
                        audit["font_substitutions_detected"].append(
                            {
                                "declared_in_pptx": decl,
                                "embedded_in_pdf": audit["embedded_fonts"][:8],
                                "note": f"'{decl}' was not embedded verbatim in PDF (LibreOffice substituted an installed font).",
                            }
                        )

    # Generic tofu / missing glyph check via PyMuPDF + real TrueType/OpenType cmap inspection on EVERY font in the PDF
    try:
        import fitz  # type: ignore

        tofu_re = re.compile(r"[\ufffd\u25a1\u25af]")
        cjk_re = re.compile(r"[\u4e00-\u9fff]")
        total_tofu = 0
        total_cjk = 0
        tofu_pages: List[int] = []
        missing_glyph_details: List[Dict[str, Any]] = []
        pdf_font_cmap_cache: Dict[str, Optional[set]] = {}

        def _cmap_for_pdf_font_name(raw_fnt: str) -> Optional[set]:
            if raw_fnt in pdf_font_cmap_cache:
                return pdf_font_cmap_cache[raw_fnt]
            clean = raw_fnt.split("+", 1)[1] if "+" in raw_fnt else raw_fnt
            low = clean.lower()
            is_b = "bold" in low
            is_i = "italic" in low or "oblique" in low
            base = re.sub(r"[-_ ]?(?:bolditalic|boldoblique|bold|italic|oblique|regular|roman|mt|psmt)$", "", clean, flags=re.IGNORECASE).strip()
            # Insert spaces in CamelCase PostScript names (e.g. DejaVuSerif -> DejaVu Serif) for fontconfig lookup
            spaced = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base)
            cmap_res: Optional[set] = None
            for cand in (base, spaced, clean):
                if not cand:
                    continue
                mfam, fpath = resolve_host_font_file(cand, bold=is_b, italic=is_i)
                if mfam and fpath:
                    c_norm = re.sub(r"[^a-z0-9]", "", base.lower())
                    m_norm = re.sub(r"[^a-z0-9]", "", mfam.lower())
                    # Only apply cmap audit when fontconfig matched the same font family (never compare against unrelated fallback)
                    if c_norm and m_norm and (c_norm in m_norm or m_norm in c_norm):
                        cmap_res = read_font_cmap_codepoints(fpath)
                        break
            pdf_font_cmap_cache[raw_fnt] = cmap_res
            return cmap_res

        with fitz.open(str(pdf_path)) as doc:
            for idx, page in enumerate(doc, start=1):
                txt = page.get_text("text") or ""
                hits = len(tofu_re.findall(txt))
                # Generic cmap missing-glyph audit across ALL spans and ALL fonts on the page
                try:
                    pdict = page.get_text("dict") or {}
                    for blk in pdict.get("blocks", []):
                        for ln in blk.get("lines", []):
                            for sp in ln.get("spans", []):
                                fnt = str(sp.get("font") or "")
                                stx = str(sp.get("text") or "")
                                if not fnt or not stx:
                                    continue
                                cmap = _cmap_for_pdf_font_name(fnt)
                                if cmap is None:
                                    continue
                                bad_chars = [ch for ch in stx if not ch.isspace() and ord(ch) >= 0x20 and ord(ch) not in cmap]
                                if bad_chars:
                                    hits += len(bad_chars)
                                    if len(missing_glyph_details) < 12:
                                        missing_glyph_details.append(
                                            {
                                                "page": idx,
                                                "font": fnt,
                                                "missing_chars": "".join(dict.fromkeys(bad_chars))[:12],
                                                "count": len(bad_chars),
                                            }
                                        )
                except Exception:
                    pass
                if hits > 0:
                    total_tofu += hits
                    tofu_pages.append(idx)
                total_cjk += len(cjk_re.findall(txt))
        audit["tofu_or_replacement_glyph_count"] = total_tofu
        audit["tofu_pages"] = tofu_pages
        audit["missing_glyph_details"] = missing_glyph_details
        audit["cjk_chars_in_pdf"] = total_cjk
    except Exception:
        pass

    return audit


def _audit_rendered_pdf_layout(
    pdf_path: Path,
    min_body_pt: float = _MIN_BODY_PT_RULE,
    min_source_pt: float = _MIN_SOURCE_PT_RULE,
    png_paths: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Render-driven PyMuPDF layout & contrast audit on exported PDF: text/image/table overlaps, contrast (<4.5:1), tight gaps (<4pt), OOB, and <14pt spans."""
    empty_res: Dict[str, Any] = {
        "available": False,
        "per_slide": [],
        "overlap_slides": [],
        "total_overlaps": 0,
        "image_overlap_count": 0,
        "low_contrast_slides": [],
        "total_low_contrast_spans": 0,
        "tight_spacing_slides": [],
        "total_tight_gaps": 0,
        "oob_slides": [],
        "sub_threshold_font_slides": [],
        "total_sub_threshold_elements": 0,
    }
    if not pdf_path.is_file():
        return empty_res
    try:
        import fitz  # type: ignore
    except ImportError:
        return empty_res

    per_slide: List[Dict[str, Any]] = []
    overlap_slides: List[int] = []
    low_contrast_slides: List[int] = []
    tight_spacing_slides: List[int] = []
    oob_slides: List[int] = []
    sub_font_slides: List[int] = []
    total_overlaps = 0
    total_image_overlaps = 0
    total_low_contrast = 0
    total_tight_gaps = 0
    total_sub_elements = 0

    try:
        with fitz.open(str(pdf_path)) as doc:
            for p_idx, page in enumerate(doc, start=1):
                pw, ph = float(page.rect.width), float(page.rect.height)
                # Lazy-load PNG pixel array ONLY when a text span misses PDF vector filled_rects
                png_state: Dict[str, Any] = {"loaded": False, "arr": None, "h": 0, "w": 0}
                page_png_path = Path(png_paths[p_idx - 1]) if (png_paths and p_idx - 1 < len(png_paths)) else None

                # 1. Inspect drawings for (a) z-order filled rects (contrast check) and (b) table cells
                filled_rects: List[Tuple[float, float, float, float, Tuple[int, int, int]]] = []
                cell_rects: List[Tuple[float, float, float, float]] = []
                try:
                    for drw in page.get_drawings():
                        r = drw.get("rect")
                        if not r:
                            continue
                        rw, rh = r.width, r.height
                        fill_val = drw.get("fill")
                        if fill_val is not None and isinstance(fill_val, (tuple, list)) and len(fill_val) >= 3 and rw >= 12.0 and rh >= 8.0:
                            f_rgb = (
                                max(0, min(255, int(round(float(fill_val[0]) * 255)))),
                                max(0, min(255, int(round(float(fill_val[1]) * 255)))),
                                max(0, min(255, int(round(float(fill_val[2]) * 255)))),
                            )
                            filled_rects.append((r.x0, r.y0, r.x1, r.y1, f_rgb))
                        if rw < 35.0 or rh < 14.0:
                            continue
                        # Skip full-slide background and top title header banners for table detection
                        if rw > pw * 0.92 and rh > ph * 0.85:
                            continue
                        if r.y1 < ph * 0.20 and rw > pw * 0.85:
                            continue
                        if fill_val is not None or drw.get("color") is not None:
                            if rw < pw * 0.90 and rh < ph * 0.35:
                                cell_rects.append((r.x0, r.y0, r.x1, r.y1))
                except Exception:
                    pass

                # 1b. Extract rendered embedded figure image bboxes (skip full-slide backgrounds, tiny logos, & LibreOffice 1-channel shape shadow masks)
                image_rects: List[Tuple[float, float, float, float]] = []
                try:
                    for im_info in page.get_image_info(xrefs=True) or []:
                        bb = im_info.get("bbox")
                        if not bb or len(bb) < 4:
                            continue
                        ix0, iy0, ix1, iy1 = float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3])
                        iw, ih = ix1 - ix0, iy1 - iy0
                        if iw < 45.0 or ih < 45.0:
                            continue
                        if iw > pw * 0.90 and ih > ph * 0.85:
                            continue
                        # Skip LibreOffice 1-channel grayscale drop-shadow / AutoShape fill masks (banner strips or flat masks)
                        if im_info.get("colorspace") == 1 and (ih < 75.0 or (iw / max(ih, 1.0)) > 6.5):
                            continue
                        # Deduplicate near-identical image rects
                        if not any(abs(ix0 - e[0]) < 2.0 and abs(iy0 - e[1]) < 2.0 and abs(ix1 - e[2]) < 2.0 and abs(iy1 - e[3]) < 2.0 for e in image_rects):
                            image_rects.append((ix0, iy0, ix1, iy1))
                except Exception:
                    pass

                # Cluster touching/adjacent cell rectangles into table bounding boxes (require >= 4 cells)
                table_regions: List[Tuple[float, float, float, float]] = []
                visited = [False] * len(cell_rects)
                for i in range(len(cell_rects)):
                    if visited[i]:
                        continue
                    comp = [cell_rects[i]]
                    visited[i] = True
                    changed = True
                    while changed:
                        changed = False
                        bx0 = min(c[0] for c in comp) - 4.0
                        by0 = min(c[1] for c in comp) - 4.0
                        bx1 = max(c[2] for c in comp) + 4.0
                        by1 = max(c[3] for c in comp) + 4.0
                        for j in range(len(cell_rects)):
                            if visited[j]:
                                continue
                            cx0, cy0, cx1, cy1 = cell_rects[j]
                            if not (cx1 < bx0 or cx0 > bx1 or cy1 < by0 or cy0 > by1):
                                visited[j] = True
                                comp.append(cell_rects[j])
                                changed = True
                    if len(comp) >= 4:
                        tx0 = min(c[0] for c in comp)
                        ty0 = min(c[1] for c in comp)
                        tx1 = max(c[2] for c in comp)
                        ty1 = max(c[3] for c in comp)
                        if (tx1 - tx0) > pw * 0.35 and (ty1 - ty0) > 45.0:
                            table_regions.append((tx0, ty0, tx1, ty1))

                def _estimate_bg_rgb_at(sx0: float, sy0: float, sx1: float, sy1: float, fg_rgb: Tuple[int, int, int]) -> Tuple[int, int, int]:
                    cx_s, cy_s = (sx0 + sx1) / 2.0, (sy0 + sy1) / 2.0
                    bg: Optional[Tuple[int, int, int]] = None
                    for fx0, fy0, fx1, fy1, frgb in filled_rects:
                        if fx0 <= cx_s <= fx1 and fy0 <= cy_s <= fy1:
                            bg = frgb
                    if bg is not None:
                        return bg
                    if not png_state["loaded"] and page_png_path is not None:
                        png_state["loaded"] = True
                        try:
                            from PIL import Image
                            import numpy as np

                            if page_png_path.is_file():
                                with Image.open(page_png_path) as im:
                                    arr = np.asarray(im.convert("RGB"), dtype=np.int16)
                                    png_state["arr"] = arr
                                    png_state["h"], png_state["w"] = arr.shape[:2]
                        except Exception:
                            png_state["arr"] = None
                    png_arr = png_state["arr"]
                    png_h, png_w = png_state["h"], png_state["w"]
                    if png_arr is not None and pw > 1.0 and ph > 1.0:
                        try:
                            import numpy as np

                            px0 = max(0, int(round((sx0 / pw) * png_w)) - 2)
                            py0 = max(0, int(round((sy0 / ph) * png_h)) - 2)
                            px1 = min(png_w, int(round((sx1 / pw) * png_w)) + 2)
                            py1 = min(png_h, int(round((sy1 / ph) * png_h)) + 2)
                            if px1 > px0 and py1 > py0:
                                patch = png_arr[py0:py1, px0:px1, :].reshape(-1, 3)
                                fg_vec = np.array(fg_rgb, dtype=np.int16)
                                dist = np.abs(patch - fg_vec).sum(axis=1)
                                bg_px = patch[dist > 45]
                                if len(bg_px) >= 4:
                                    med = np.median(bg_px, axis=0)
                                    return (int(med[0]), int(med[1]), int(med[2]))
                        except Exception:
                            pass
                    return (255, 255, 255)

                # 2. Extract real rendered text blocks, line bboxes, font sizes, and WCAG contrast
                pdict = page.get_text("dict")
                blocks_info: List[Dict[str, Any]] = []
                oob_here: List[Dict[str, Any]] = []
                sub_fonts_here: List[Dict[str, Any]] = []
                low_contrast_here: List[Dict[str, Any]] = []

                for blk in pdict.get("blocks", []):
                    if blk.get("type") != 0:
                        continue
                    lines = blk.get("lines") or []
                    b_texts: List[str] = []
                    x0, y0, x1, y1 = 1e9, 1e9, -1e9, -1e9
                    line_bboxes: List[Tuple[float, float, float, float, str]] = []

                    # First pass: determine block text & tight bbox
                    for ln in lines:
                        spans = [sp for sp in (ln.get("spans") or []) if (sp.get("text") or "").strip()]
                        if not spans:
                            continue
                        ltxt = "".join(sp.get("text", "") for sp in spans).strip()
                        if not ltxt:
                            continue
                        b_texts.append(ltxt)
                        lx0 = min(sp["bbox"][0] for sp in spans)
                        ly0 = min(sp["bbox"][1] for sp in spans)
                        lx1 = max(sp["bbox"][2] for sp in spans)
                        ly1 = max(sp["bbox"][3] for sp in spans)
                        x0, y0, x1, y1 = min(x0, lx0), min(y0, ly0), max(x1, lx1), max(y1, ly1)
                        line_bboxes.append((lx0, ly0, lx1, ly1, ltxt))

                    if not b_texts or x0 >= x1 or y0 >= y1:
                        continue
                    full_txt = " ".join(b_texts).strip()

                    # Skip static template slide-master footer banners & master slide-number placeholders pinned near the bottom edge
                    is_template_slide_num = bool(re.match(r"^\d+$", full_txt)) and y0 > ph * 0.88 and (y1 - y0) < 26.0
                    is_master_footer = (
                        (y0 > ph * 0.942 and (y1 - y0) < 26.0 and not full_txt.startswith("Source:"))
                        or is_template_slide_num
                    )
                    # Classify Source line / slide number vs readable content (body, table, caption, metric strip, equation)
                    is_source_or_footer = (
                        full_txt.startswith("Source:")
                        or bool(re.match(r"^\d+\s*(?:/\s*\d+)?$", full_txt))
                        or is_master_footer
                    )
                    floor_pt = min_source_pt if is_source_or_footer else min_body_pt

                    # Second pass: inspect span font sizes & WCAG 2.1 text-vs-fill contrast
                    block_min_real_pt: Optional[float] = None
                    block_max_real_pt: float = 0.0
                    block_low_cr_reported = False
                    for ln in lines:
                        spans = [sp for sp in (ln.get("spans") or []) if (sp.get("text") or "").strip()]
                        if not spans:
                            continue
                        line_max_pt = max(float(sp.get("size") or 0.0) for sp in spans)
                        block_max_real_pt = max(block_max_real_pt, line_max_pt)
                        for sp in spans:
                            stxt = (sp.get("text") or "").strip()
                            sz = float(sp.get("size") or 0.0)
                            if sz <= 0.5:
                                continue
                            # Contrast check (skip master footer & 1-char bullets/punctuation)
                            if not is_master_footer and not block_low_cr_reported and len(stxt) >= 2 and "color" in sp:
                                c_int = int(sp.get("color") or 0)
                                fg_rgb = ((c_int >> 16) & 0xFF, (c_int >> 8) & 0xFF, c_int & 0xFF)
                                sbb = sp.get("bbox") or (x0, y0, x1, y1)
                                bg_rgb = _estimate_bg_rgb_at(float(sbb[0]), float(sbb[1]), float(sbb[2]), float(sbb[3]), fg_rgb)
                                cr = contrast_ratio(fg_rgb, bg_rgb)
                                if cr < 4.5:
                                    low_contrast_here.append(
                                        {
                                            "contrast_ratio": cr,
                                            "fg_rgb": list(fg_rgb),
                                            "bg_rgb": list(bg_rgb),
                                            "text_preview": full_txt[:70],
                                            "bbox": [round(float(sbb[0]), 1), round(float(sbb[1]), 1), round(float(sbb[2]), 1), round(float(sbb[3]), 1)],
                                        }
                                    )
                                    block_low_cr_reported = True
                            # Skip legitimate sub/superscript runs scaled ~55-75% by LibreOffice alongside a >=13.5pt sibling
                            if (
                                len(spans) >= 2
                                and line_max_pt >= 13.5
                                and sz < line_max_pt * 0.78
                                and len(stxt) <= 16
                            ):
                                continue
                            if block_min_real_pt is None or sz < block_min_real_pt:
                                block_min_real_pt = sz

                    # Skip standalone wrapped native subscript/superscript fragment blocks (<=6 chars, e.g. '29' or '1→i')
                    is_wrapped_script_frag = (
                        block_min_real_pt is not None
                        and 7.0 <= block_min_real_pt <= 11.8
                        and len(full_txt) <= 6
                        and (x1 - x0) < 42.0
                        and y0 < ph * 0.88
                    )
                    if not is_master_footer and not is_wrapped_script_frag and block_min_real_pt is not None and block_min_real_pt < floor_pt:
                        sub_fonts_here.append(
                            {
                                "min_rendered_pt": round(block_min_real_pt, 1),
                                "floor_pt": floor_pt,
                                "is_source_or_footer": is_source_or_footer,
                                "text_preview": full_txt[:70],
                                "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)],
                            }
                        )

                    # Out-of-bounds check (tolerance 3 pt)
                    if x0 < -3.0 or y0 < -3.0 or x1 > pw + 3.0 or y1 > ph + 3.0:
                        oob_here.append(
                            {
                                "text_preview": full_txt[:70],
                                "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)],
                                "page_size_pt": [round(pw, 1), round(ph, 1)],
                            }
                        )

                    # Check whether block belongs inside one of the detected table regions
                    in_table_idx: Optional[int] = None
                    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
                    for ti, (tx0, ty0, tx1, ty1) in enumerate(table_regions):
                        if (tx0 - 4.0) <= cx <= (tx1 + 4.0) and (ty0 - 4.0) <= cy <= (ty1 + 4.0):
                            in_table_idx = ti
                            break

                    blocks_info.append(
                        {
                            "bbox": (x0, y0, x1, y1),
                            "lines": line_bboxes,
                            "text": full_txt,
                            "in_table_idx": in_table_idx,
                            "is_source_or_footer": is_source_or_footer,
                            "is_master_footer": is_master_footer,
                            "max_pt": round(block_max_real_pt, 1),
                        }
                    )

                # 3. Detect real rendered overlaps: text-text, image-text, image-table, and text/caption-table
                overlaps_here: List[Dict[str, Any]] = []
                tight_gaps_here: List[Dict[str, Any]] = []
                for i in range(len(blocks_info)):
                    bi = blocks_info[i]
                    for j in range(i + 1, len(blocks_info)):
                        bj = blocks_info[j]
                        ax0, ay0, ax1, ay1 = bi["bbox"]
                        bx0, by0, bx1, by1 = bj["bbox"]
                        ix = max(0.0, min(ax1, bx1) - max(ax0, bx0))
                        iy = max(0.0, min(ay1, by1) - max(ay0, by0))
                        if ix > 6.0 and iy > 1.0 and ix * iy > 20.0:
                            # Verify actual line-to-line ink collision (>1.0pt vertical, >6.0pt horizontal, >20 sq pt)
                            max_line_ov = 0.0
                            max_liy = 0.0
                            for lx0a, ly0a, lx1a, ly1a, _ in bi["lines"]:
                                for lx0b, ly0b, lx1b, ly1b, _ in bj["lines"]:
                                    lix = max(0.0, min(lx1a, lx1b) - max(lx0a, lx0b))
                                    liy = max(0.0, min(ly1a, ly1b) - max(ly0a, ly0b))
                                    if liy > 1.0 and lix > 6.0 and (lix * liy) > 20.0:
                                        max_line_ov = max(max_line_ov, lix * liy)
                                        max_liy = max(max_liy, liy)
                            if max_line_ov > 20.0:
                                overlaps_here.append(
                                    {
                                        "kind": "text_text_overlap",
                                        "overlap_sq_pt": round(max_line_ov, 1),
                                        "vertical_overlap_pt": round(max_liy, 1),
                                        "text_a": bi["text"][:60],
                                        "text_b": bj["text"][:60],
                                    }
                                )
                                continue
                        # Tight spacing warning (<4.0pt vertical gap) between distinct layout zones
                        if ix > 12.0 and iy <= 1.0 and not (bi["is_master_footer"] or bj["is_master_footer"]):
                            v_gap = max(by0 - ay1, ay0 - by1)
                            distinct_zones = (
                                (bi["is_source_or_footer"] != bj["is_source_or_footer"])
                                or (bi["in_table_idx"] != bj["in_table_idx"])
                                or (abs(bi["max_pt"] - bj["max_pt"]) >= 4.0)
                            )
                            if distinct_zones and 0.0 <= v_gap < 4.0:
                                tight_gaps_here.append(
                                    {
                                        "kind": "tight_vertical_gap",
                                        "gap_pt": round(v_gap, 1),
                                        "text_a": bi["text"][:60],
                                        "text_b": bj["text"][:60],
                                    }
                                )

                # 3b. Image vs Text overlap check (catches figures covering body bullets, titles, or captions!)
                for img_i, (mx0, my0, mx1, my1) in enumerate(image_rects):
                    for bi in blocks_info:
                        if bi["is_master_footer"]:
                            continue
                        max_ov = 0.0
                        max_iy = 0.0
                        for lx0, ly0, lx1, ly1, _ in bi["lines"]:
                            ox = max(0.0, min(lx1, mx1) - max(lx0, mx0))
                            oy = max(0.0, min(ly1, my1) - max(ly0, my0))
                            if ox > 4.0 and oy > 1.5 and (ox * oy) > 16.0:
                                max_ov = max(max_ov, ox * oy)
                                max_iy = max(max_iy, oy)
                        if max_ov > 16.0:
                            overlaps_here.append(
                                {
                                    "kind": "image_text_overlap",
                                    "image_index": img_i,
                                    "overlap_sq_pt": round(max_ov, 1),
                                    "vertical_overlap_pt": round(max_iy, 1),
                                    "text": bi["text"][:70],
                                    "text_bbox": [round(v, 1) for v in bi["bbox"]],
                                    "image_bbox": [round(mx0, 1), round(my0, 1), round(mx1, 1), round(my1, 1)],
                                }
                            )
                            total_image_overlaps += 1

                    # Image vs Table overlap check
                    for ti, (tx0, ty0, tx1, ty1) in enumerate(table_regions):
                        ox = max(0.0, min(mx1, tx1) - max(mx0, tx0))
                        oy = max(0.0, min(my1, ty1) - max(my0, ty0))
                        if ox > 6.0 and oy > 2.0 and (ox * oy) > 25.0:
                            overlaps_here.append(
                                {
                                    "kind": "image_table_overlap",
                                    "image_index": img_i,
                                    "table_index": ti,
                                    "overlap_sq_pt": round(ox * oy, 1),
                                }
                            )
                            total_image_overlaps += 1

                # 3c. Check non-table text/caption blocks colliding with or crowding LibreOffice-expanded table region boundaries
                for bi in blocks_info:
                    if bi["in_table_idx"] is not None or bi["is_master_footer"]:
                        continue
                    ax0, ay0, ax1, ay1 = bi["bbox"]
                    for ti, (tx0, ty0, tx1, ty1) in enumerate(table_regions):
                        ix = max(0.0, min(ax1, tx1) - max(ax0, tx0))
                        iy = max(0.0, min(ay1, ty1) - max(ay0, ty0))
                        if ix * iy > 16.0 and iy > 1.0 and ix > 8.0:
                            overlaps_here.append(
                                {
                                    "kind": "text_collides_with_table",
                                    "overlap_sq_pt": round(ix * iy, 1),
                                    "vertical_overlap_pt": round(iy, 1),
                                    "table_index": ti,
                                    "text": bi["text"][:70],
                                    "text_bbox": [round(ax0, 1), round(ay0, 1), round(ax1, 1), round(ay1, 1)],
                                    "table_bbox": [round(tx0, 1), round(ty0, 1), round(tx1, 1), round(ty1, 1)],
                                }
                            )
                        elif ix > 12.0 and iy <= 1.0:
                            v_gap = max(ty0 - ay1, ay0 - ty1)
                            if 0.0 <= v_gap < 4.0:
                                tight_gaps_here.append(
                                    {
                                        "kind": "tight_table_gap",
                                        "gap_pt": round(v_gap, 1),
                                        "table_index": ti,
                                        "text": bi["text"][:70],
                                    }
                                )

                if overlaps_here:
                    overlap_slides.append(p_idx)
                    total_overlaps += len(overlaps_here)
                if low_contrast_here:
                    low_contrast_slides.append(p_idx)
                    total_low_contrast += len(low_contrast_here)
                if tight_gaps_here:
                    tight_spacing_slides.append(p_idx)
                    total_tight_gaps += len(tight_gaps_here)
                if oob_here:
                    oob_slides.append(p_idx)
                if sub_fonts_here:
                    sub_font_slides.append(p_idx)
                    total_sub_elements += len(sub_fonts_here)

                per_slide.append(
                    {
                        "slide_number": p_idx,
                        "table_regions_count": len(table_regions),
                        "image_regions_count": len(image_rects),
                        "rendered_overlaps": overlaps_here,
                        "low_contrast_spans": low_contrast_here,
                        "tight_spacing_warnings": tight_gaps_here,
                        "out_of_bounds_blocks": oob_here,
                        "sub_threshold_font_elements": sub_fonts_here,
                    }
                )
    except Exception:
        return empty_res

    return {
        "available": True,
        "per_slide": per_slide,
        "overlap_slides": overlap_slides,
        "total_overlaps": total_overlaps,
        "image_overlap_count": total_image_overlaps,
        "low_contrast_slides": low_contrast_slides,
        "total_low_contrast_spans": total_low_contrast,
        "tight_spacing_slides": tight_spacing_slides,
        "total_tight_gaps": total_tight_gaps,
        "oob_slides": oob_slides,
        "sub_threshold_font_slides": sub_font_slides,
        "total_sub_threshold_elements": total_sub_elements,
    }


def render_and_record(
    pptx_path: Optional[Path],
    work_dir: Path,
    output_dir: Path,
    dpi: int = 100,
    timeout_sec: int = 90,
    lo_profile_dir: Optional[Path] = None,
    changed_pages: Optional[List[int]] = None,
    prev_png_dir: Optional[Path] = None,
    prev_render_record: Optional[Dict[str, Any]] = None,
    skip_pngs: bool = False,
    reuse_pdf_if_visual_unchanged: bool = False,
    env_caps: Optional[Dict[str, Any]] = None,
    build_report: Optional[Dict[str, Any]] = None,
    val_report: Optional[Dict[str, Any]] = None,
    ev_index: Optional[Dict[str, Any]] = None,
    timing_out: Optional[Dict[str, float]] = None,
) -> Dict[str, Any]:
    t_render_start = time.monotonic()
    timings: Dict[str, float] = timing_out if timing_out is not None else {}
    env_caps = env_caps if env_caps is not None else (read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else {})
    build_report = build_report if build_report is not None else (read_json(work_dir / "build_report.json") if (work_dir / "build_report.json").is_file() else {})
    val_report = val_report if val_report is not None else (read_json(work_dir / "validation_report.json") if (work_dir / "validation_report.json").is_file() else {})
    ev_index = ev_index if ev_index is not None else (read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {})

    input_hashes: Dict[str, Any] = {}
    if ev_index.get("source_pdf"):
        sp_p = Path(ev_index["source_pdf"])
        input_hashes["source_pdf"] = {
            "path": str(sp_p),
            "sha256": ev_index.get("source_sha256") or (sha256_file(sp_p) if sp_p.is_file() else None),
        }
    if build_report.get("template_used"):
        tp_p = Path(build_report["template_used"])
        input_hashes["template"] = {
            "path": str(tp_p),
            "sha256": sha256_file(tp_p) if tp_p.is_file() else None,
        }
    if build_report.get("starting_deck_used"):
        sd_p = Path(build_report["starting_deck_used"])
        input_hashes["starting_deck"] = {
            "path": str(sd_p),
            "sha256": sha256_file(sd_p) if sd_p.is_file() else None,
        }

    record: Dict[str, Any] = {
        "rendered_at": utc_now_iso(),
        "input_hashes": input_hashes,
        "pptx_path": str(pptx_path) if pptx_path else None,
        "pptx_sha256": sha256_file(pptx_path) if pptx_path and pptx_path.is_file() else None,
        "render_status": "unavailable",
        "pdf_path": None,
        "pdf_sha256": None,
        "pdf_page_count": None,
        "pptx_slide_count": build_report.get("slide_count"),
        "png_dir": None,
        "png_paths": [],
        "png_sha256s": {},
        "contact_sheet_path": None,
        "contact_sheet_paths": [],
        "contact_sheet_sha256": None,
        "page_count_matches_slides": None,
        "rendered_pixel_audit": None,
        "rendered_pdf_layout_audit": None,
        "pdf_font_and_tofu_audit": None,
        "issues": [],
        "provenance": {
            "python_version": env_caps.get("python_version") or sys.version.split()[0],
            "python_pptx_version": (env_caps.get("python_packages") or {}).get("python_pptx", {}).get("version"),
            "pymupdf_version": (env_caps.get("python_packages") or {}).get("pymupdf", {}).get("version"),
            "soffice_version": (env_caps.get("cli_tools") or {}).get("soffice", {}).get("version"),
            "pdftoppm_version": (env_caps.get("cli_tools") or {}).get("pdftoppm", {}).get("version"),
            "pdffonts_version": (env_caps.get("cli_tools") or {}).get("pdffonts", {}).get("version"),
            "pandoc_version": (env_caps.get("cli_tools") or {}).get("pandoc", {}).get("version"),
            "template_used": build_report.get("template_used"),
            "starting_deck_used": build_report.get("starting_deck_used"),
            "build_mode": build_report.get("mode"),
            "font_mapping": build_report.get("font_mapping"),
            "font_audit": val_report.get("font_check"),
        },
    }

    if not pptx_path or not pptx_path.is_file():
        record["issues"].append("No PPTX file available to render (possibly fallback Markdown/HTML mode).")
        timings["total_render_s"] = round(time.monotonic() - t_render_start, 2)
        return record

    expected_slides = build_report.get("slide_count")
    expected_pdf = output_dir / f"{pptx_path.stem}.pdf"

    # Fast reuse path: when visual content of EVERY slide is unchanged (e.g. only speaker notes / deck_meta arc edited),
    # copy the verified prior PDF, PNGs, contact sheet, and render audits without re-running soffice/pdftoppm!
    if (
        reuse_pdf_if_visual_unchanged
        and changed_pages is not None
        and len(changed_pages) == 0
        and isinstance(prev_render_record, dict)
        and prev_render_record.get("render_status") == "ok"
        and prev_render_record.get("pdf_path")
    ):
        prev_pdf = Path(str(prev_render_record["pdf_path"]))
        prev_pages = prev_render_record.get("pdf_page_count")
        if prev_pdf.is_file() and prev_pdf.stat().st_size > 0 and (expected_slides is None or prev_pages == expected_slides):
            shutil.copy2(prev_pdf, expected_pdf)
            record["pdf_path"] = str(expected_pdf)
            record["pdf_sha256"] = prev_render_record.get("pdf_sha256") or sha256_file(expected_pdf)
            record["pdf_page_count"] = prev_pages
            record["page_count_matches_slides"] = (prev_pages == expected_slides) if expected_slides is not None else True
            record["pdf_font_and_tofu_audit"] = prev_render_record.get("pdf_font_and_tofu_audit")
            record["rendered_pdf_layout_audit"] = prev_render_record.get("rendered_pdf_layout_audit")
            record["rendered_pixel_audit"] = prev_render_record.get("rendered_pixel_audit")
            record["render_status"] = "ok"
            record["reused_full_render"] = True
            if prev_png_dir and prev_png_dir.is_dir():
                png_dir = output_dir / "previews"
                png_dir.mkdir(parents=True, exist_ok=True)
                copied_pngs: List[str] = []
                for idx in range(1, int(prev_pages or 0) + 1):
                    src_p = prev_png_dir / f"slide_{idx:02d}.png"
                    if src_p.is_file():
                        dst_p = png_dir / f"slide_{idx:02d}.png"
                        shutil.copy2(src_p, dst_p)
                        copied_pngs.append(str(dst_p))
                if copied_pngs:
                    record["png_dir"] = str(png_dir)
                    record["png_paths"] = copied_pngs
                    record["png_sha256s"] = dict(prev_render_record.get("png_sha256s") or {})
                    record["png_backend"] = "cached"
                    record["png_dpi"] = prev_render_record.get("png_dpi") or dpi
                reused_cs: List[str] = []
                for cs_name in ("contact_sheet.png", "contact_sheet_2.png"):
                    prev_cs = prev_png_dir / cs_name
                    if prev_cs.is_file():
                        dst_cs = png_dir / cs_name
                        shutil.copy2(prev_cs, dst_cs)
                        reused_cs.append(str(dst_cs))
                if reused_cs:
                    record["contact_sheet_path"] = reused_cs[0]
                    record["contact_sheet_paths"] = reused_cs
                    record["contact_sheet_sha256"] = prev_render_record.get("contact_sheet_sha256") or sha256_file(Path(reused_cs[0]))
                    _sync_contact_sheets_to_work(reused_cs, work_dir)
            timings["soffice_pdf_s"] = 0.0
            timings["pdftoppm_png_s"] = 0.0
            timings["total_render_s"] = round(time.monotonic() - t_render_start, 2)
            return record

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        record["render_status"] = "unavailable"
        record["issues"].append("LibreOffice (soffice) is not installed; cannot render PDF/PNG previews.")
        timings["total_render_s"] = round(time.monotonic() - t_render_start, 2)
        return record

    lo_profile = (lo_profile_dir or (work_dir / "lo_profile")).resolve()
    lo_profile.mkdir(parents=True, exist_ok=True)
    # Anti-hang headless LibreOffice environment (SAL_USE_VCLPLUGIN=svp avoids X11/OpenGL/dbus stalls)
    lo_env = dict(os.environ)
    lo_env["SAL_USE_VCLPLUGIN"] = "svp"
    lo_env["HOME"] = str(lo_profile)
    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        "--norestore",
        f"-env:UserInstallation=file://{lo_profile}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(pptx_path),
    ]
    t_lo0 = time.monotonic()
    rc, out, err = run_cmd(cmd, timeout=timeout_sec, env=lo_env)
    timings["soffice_pdf_s"] = round(time.monotonic() - t_lo0, 2)

    # Clean up any LibreOffice lock or temp leftovers in output_dir
    for junk in list(output_dir.glob(".~lock.*")) + list(output_dir.glob("lu*.tmp")):
        try:
            junk.unlink()
        except Exception:
            pass

    if rc != 0 or not expected_pdf.is_file() or expected_pdf.stat().st_size == 0:
        record["render_status"] = "failed"
        record["issues"].append(f"soffice PDF export failed (rc={rc}): {(err or out).strip()[:400]}")
        timings["total_render_s"] = round(time.monotonic() - t_render_start, 2)
        return record

    pdf_pages = _count_pdf_pages(expected_pdf)
    record["pdf_path"] = str(expected_pdf)
    record["pdf_sha256"] = sha256_file(expected_pdf)
    record["pdf_page_count"] = pdf_pages
    if expected_slides is not None and pdf_pages is not None:
        record["page_count_matches_slides"] = (pdf_pages == expected_slides)
        if pdf_pages != expected_slides:
            record["issues"].append(f"Rendered PDF page count ({pdf_pages}) != PPTX slide count ({expected_slides}).")

    # Audit PDF font embedding, substitutions, and tofu/missing glyphs
    t_fnt0 = time.monotonic()
    declared_fonts = (val_report.get("font_check") or {}).get("declared_fonts")
    if not declared_fonts and (work_dir / "template_profile.json").is_file():
        tp = read_json(work_dir / "template_profile.json")
        declared_fonts = tp.get("theme_fonts") or None
    pdf_audit = _audit_pdf_fonts_and_tofu(expected_pdf, pptx_declared_fonts=declared_fonts)
    record["pdf_font_and_tofu_audit"] = pdf_audit
    timings["pdf_font_tofu_audit_s"] = round(time.monotonic() - t_fnt0, 2)

    # Rasterize PNG previews (supports incremental changed-pages-only pdftoppm AND >=600s budget fast-path skipping optional PNGs)
    png_dir = output_dir / "previews"
    if skip_pngs:
        record["render_status"] = "ok"
        record["optional_steps_skipped"] = ["per_slide_hd_png", "contact_sheet"]
        record["rendered_pixel_audit"] = (prev_render_record or {}).get("rendered_pixel_audit")
        timings["pdftoppm_png_s"] = 0.0
        timings["contact_sheet_s"] = 0.0
        timings["pixel_audit_s"] = 0.0
    else:
        t_png0 = time.monotonic()
        png_res = _render_pdf_to_pngs(
            expected_pdf,
            png_dir,
            dpi=dpi,
            changed_pages=changed_pages,
            prev_png_dir=prev_png_dir,
            total_pages=pdf_pages,
        )
        timings["pdftoppm_png_s"] = round(time.monotonic() - t_png0, 2)
        if png_res["status"] == "ok" and png_res["png_paths"]:
            record["render_status"] = "ok"
            record["png_dir"] = str(png_dir)
            record["png_paths"] = png_res["png_paths"]
            prev_hashes = (prev_render_record or {}).get("png_sha256s") or {}
            reused_set = set(png_res.get("reused_pages") or [])
            png_hashes: Dict[str, Optional[str]] = {}
            for idx_p, p_str in enumerate(png_res["png_paths"], start=1):
                pp = Path(p_str)
                if idx_p in reused_set and pp.name in prev_hashes:
                    png_hashes[pp.name] = prev_hashes[pp.name]
                elif pp.is_file():
                    png_hashes[pp.name] = sha256_file(pp)
            record["png_sha256s"] = png_hashes
            record["png_backend"] = png_res["backend"]
            record["png_dpi"] = dpi
            record["png_rendered_pages"] = png_res.get("rendered_pages", [])
            record["png_reused_pages"] = png_res.get("reused_pages", [])

            t_cs0 = time.monotonic()
            cs_paths = _build_contact_sheets(png_res["png_paths"], png_dir / "contact_sheet.png", cols=3, thumb_w=600)
            cs_path = cs_paths[0] if cs_paths else None
            record["contact_sheet_path"] = cs_path
            record["contact_sheet_paths"] = cs_paths
            record["contact_sheet_sha256"] = sha256_file(Path(cs_path)) if cs_path and Path(cs_path).is_file() else None
            if cs_paths:
                _sync_contact_sheets_to_work(cs_paths, work_dir)
            timings["contact_sheet_s"] = round(time.monotonic() - t_cs0, 2)

            t_px0 = time.monotonic()
            px_audit = _audit_rendered_pngs(
                png_res["png_paths"],
                only_pages=png_res.get("rendered_pages") if reused_set else None,
                prev_audit=(prev_render_record or {}).get("rendered_pixel_audit"),
            )
            record["rendered_pixel_audit"] = px_audit
            timings["pixel_audit_s"] = round(time.monotonic() - t_px0, 2)
        else:
            record["render_status"] = "pdf_only"
            record["issues"].append(f"PDF rendered, but PNG rasterization unavailable: {png_res.get('error')}")

    t_lay0 = time.monotonic()
    min_body_floor = max(13.8, float(build_report.get("min_font_pt_enforced") or 14.0) - 0.2)
    pdf_layout_audit = _audit_rendered_pdf_layout(
        expected_pdf,
        min_body_pt=min_body_floor,
        min_source_pt=13.8,
        png_paths=record.get("png_paths") or None,
    )
    record["rendered_pdf_layout_audit"] = pdf_layout_audit
    timings["pdf_layout_audit_s"] = round(time.monotonic() - t_lay0, 2)
    timings["total_render_s"] = round(time.monotonic() - t_render_start, 2)
    if pdf_layout_audit.get("overlap_slides"):
        record["issues"].append(
            f"Rendered PDF layout audit detected {pdf_layout_audit['total_overlaps']} text/image/table overlap(s) on slide(s) {pdf_layout_audit['overlap_slides']}."
        )
    if pdf_layout_audit.get("low_contrast_slides"):
        record["issues"].append(
            f"Rendered contrast audit detected {pdf_layout_audit['total_low_contrast_spans']} low-contrast span(s) (<4.5:1) on slide(s) {pdf_layout_audit['low_contrast_slides']}."
        )
    if pdf_layout_audit.get("oob_slides"):
        record["issues"].append(
            f"Rendered PDF layout audit detected out-of-bounds text on slide(s) {pdf_layout_audit['oob_slides']}."
        )
    if pdf_audit.get("tofu_or_replacement_glyph_count", 0) > 0:
        record["issues"].append(
            f"Exported PDF contains {pdf_audit['tofu_or_replacement_glyph_count']} tofu/replacement glyph(s) on pages {pdf_audit['tofu_pages']}."
        )
    if pdf_audit.get("unembedded_fonts"):
        record["issues"].append(f"Exported PDF has unembedded font(s): {pdf_audit['unembedded_fonts']}.")

    return record


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF, PNG previews, and contact_sheet.png; record provenance.")
    parser.add_argument("--pptx", default=None, help="Path to PPTX (default: read from build_report.json)")
    parser.add_argument("--work-dir", default=None, help="Work directory")
    parser.add_argument("--output-dir", default=None, help="Output directory")
    parser.add_argument("--dpi", type=int, default=100, help="PNG preview resolution (default: 100)")
    parser.add_argument("--timeout", type=int, default=90, help="LibreOffice export timeout in seconds (default: 90)")
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    pptx_path = Path(args.pptx) if args.pptx else None
    if pptx_path is None and (work_dir / "build_report.json").is_file():
        br = read_json(work_dir / "build_report.json")
        if br.get("output_pptx"):
            pptx_path = Path(br["output_pptx"])

    record = render_and_record(pptx_path, work_dir, output_dir, dpi=args.dpi, timeout_sec=args.timeout)
    budget_info = emit_budget_heartbeat(work_dir, "step4_render_and_record")
    record["budget"] = budget_info
    write_json(work_dir / "render_record.json", record)
    write_json(output_dir / "render_record.json", record)

    px = record.get("rendered_pixel_audit") or {}
    pf = record.get("pdf_font_and_tofu_audit") or {}
    print(
        json.dumps(
            {
                "render_status": record["render_status"],
                "pdf_path": record["pdf_path"],
                "pdf_page_count": record["pdf_page_count"],
                "png_count": len(record["png_paths"]),
                "contact_sheet_path": record["contact_sheet_path"],
                "page_count_matches_slides": record["page_count_matches_slides"],
                "bottom_whitespace_warning_slides": px.get("bottom_whitespace_warning_slides", []),
                "border_clip_warning_slides": px.get("border_clip_warning_slides", []),
                "pdf_tofu_count": pf.get("tofu_or_replacement_glyph_count", 0),
                "pdf_unembedded_fonts": pf.get("unembedded_fonts", []),
                "pdf_font_substitutions_count": len(pf.get("font_substitutions_detected", [])),
                "issues": record["issues"],
                "budget": budget_info,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
