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
    split_sentences_safe,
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


_SUP_MAP = str.maketrans("0123456789+-−()", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁻⁽⁾")
_SUB_MAP = str.maketrans("0123456789+-−()", "₀₁₂₃₄₅₆₇₈₉₊₋₋₍₎")


def _reconstruct_line_with_scripts(spans: List[Dict[str, Any]]) -> str:
    """Reconstruct a PDF line from PyMuPDF spans while preserving scientific exponents (e.g. 2.5 × 10⁻⁴)."""
    if not spans:
        return ""
    valid = [sp for sp in spans if sp.get("text")]
    if not valid:
        return ""
    out_parts: List[str] = []
    prev_sz = 0.0
    prev_cy = 0.0
    prev_h = 0.0
    prev_x1 = -1e9
    prev_txt = ""
    for sp in valid:
        txt = str(sp.get("text") or "")
        sz = float(sp.get("size") or 0.0)
        bb = sp.get("bbox") or (0.0, 0.0, 0.0, 0.0)
        x0, x1 = float(bb[0]), float(bb[2])
        cy = (float(bb[1]) + float(bb[3])) / 2.0
        h = max(1.0, float(bb[3]) - float(bb[1]))
        stripped = txt.strip()
        if (
            out_parts
            and stripped
            and prev_sz > 0.0
            and sz > 0.0
            and sz < prev_sz * 0.86
            and len(stripped) <= 6
            and all(ch in "0123456789+-−()" for ch in stripped)
        ):
            is_sup = cy < (prev_cy - prev_h * 0.14)
            is_sub = cy > (prev_cy + prev_h * 0.14)
            tail = prev_txt.rstrip()
            if is_sup and (
                tail.endswith(("10", "10−", "10-", "10⁻", "10⁺", "e", "e−", "e-", "e⁻"))
                or (tail and (tail[-1].isalpha() or tail[-1] in ")°⁻⁺"))
            ):
                out_parts.append(stripped.translate(_SUP_MAP))
                prev_txt += stripped.translate(_SUP_MAP)
                prev_x1 = max(prev_x1, x1)
                continue
            if is_sub and tail and tail[-1].isalpha() and stripped in ("-1", "−1", "0", "1", "2", "3", "4", "5", "6", "7", "8", "9"):
                out_parts.append(stripped.translate(_SUB_MAP))
                prev_txt += stripped.translate(_SUB_MAP)
                prev_x1 = max(prev_x1, x1)
                continue
        if (
            out_parts
            and stripped
            and prev_x1 > -1e8
            and (x0 - prev_x1) >= 1.5
            and not prev_txt[-1:].isspace()
            and not txt[:1].isspace()
        ):
            out_parts.append(" ")
        out_parts.append(txt)
        if stripped:
            prev_sz, prev_cy, prev_h = sz, cy, h
            prev_x1 = x1
            prev_txt = txt
    raw_line = "".join(out_parts)
    # Normalize spaced/mixed scientific notation like "2.5 × 10 −4" or "10⁻4" -> "2.5 × 10⁻⁴", "10⁻⁴"
    raw_line = re.sub(
        r"(\d+(?:\.\d+)?\s*[×x]\s*10)\s*([+-−]\d{1,2})\b",
        lambda m: f"{m.group(1)}{m.group(2).translate(_SUP_MAP)}",
        raw_line,
    )
    raw_line = re.sub(
        r"(10[⁻⁺][⁰¹²³⁴⁵⁶⁷⁸⁹]*)(\d{1,2})\b",
        lambda m: f"{m.group(1)}{m.group(2).translate(_SUP_MAP)}",
        raw_line,
    )
    return raw_line


def _extract_in_text_mentions(
    pages: List[Dict[str, Any]],
    items: List[Dict[str, Any]],
    max_mentions: int = 3,
) -> None:
    """Attach verbatim in-text sentences referencing each Figure/Table (with page number) for strict binding verification."""
    for item in items:
        num = str(item.get("number") or "").strip()
        kind = item.get("kind") or "figure"
        if not num:
            item["in_text_mentions"] = []
            continue
        if kind == "table":
            pat = re.compile(rf"\b(?:Table|Tab\.?)\s*{re.escape(num)}\b", re.IGNORECASE)
        else:
            pat = re.compile(rf"\b(?:Figure|Fig\.?|Extended\s+Data\s+Fig\.?)\s*{re.escape(num)}(?:[a-z]|\s*\([a-z]\))?\b", re.IGNORECASE)
        cap_head = (item.get("caption") or "")[:40].lower()
        mentions: List[Dict[str, Any]] = []
        seen = set()
        for p in pages:
            pno = p["page"]
            txt = _clean_text(p.get("text", ""))
            if not txt or len(txt) < 80:
                continue
            for sent in split_sentences_safe(txt):
                s = sent.strip()
                if not (30 <= len(s) <= 240):
                    continue
                if cap_head and cap_head[:24] in s.lower():
                    continue
                if pat.search(s):
                    key = s[:48].lower()
                    if key not in seen:
                        seen.add(key)
                        mentions.append({"page": pno, "text": s})
                        if len(mentions) >= max_mentions:
                            break
            if len(mentions) >= max_mentions:
                break
        item["in_text_mentions"] = mentions


def _find_ref_appendix_start_page(pages: List[Dict[str, Any]]) -> int:
    """Find the earliest page (>= 3) containing a standalone References/Bibliography/Appendix heading line."""
    heading_re = re.compile(
        r"^\s*(?:[IVX0-9]+\.?\s+)?(?:References|Bibliography|Appendix(?:\s+[A-Z0-9])?|Supplemental\s+Material|Supplementary\s+Information)\s*[:.]?\s*$",
        re.IGNORECASE,
    )
    for p in pages:
        pno = int(p.get("page") or 0)
        if pno < 3:
            continue
        for ln in (p.get("text") or "").splitlines():
            s = ln.strip()
            if 5 <= len(s) <= 38 and heading_re.match(s):
                return pno
    return len(pages) + 1


def _is_axis_or_prose_line(nxt: str) -> bool:
    """Reject plot axis labels, table cells, equation fragments, or prose sentences using domain-agnostic structural rules."""
    s = nxt.strip()
    if len(s) < 4 or len(s) > 78:
        return True
    if not re.match(r"^[A-Z]", s):
        return True
    if _CAPTION_START_RE.match(s):
        return True
    # Reject lines with parenthesized physical/metric unit suffixes, slash units, percentages, or assignment syntax
    if re.search(r"\([A-Za-zμµ°/%²³⁻¹⁻²·\s]{1,14}\)\s*$|%\s*$|\b[A-Za-z]{1,6}\s*/\s*[A-Za-z]{1,6}\b|^\w+\s*=", s):
        return True
    # Reject high math/operator/chemical-formula density or math-symbol lines
    math_ops = re.findall(r"[=<>±×÷|∑∫∂∇α-ωΑ-Ω₀-₉⁰-⁹]", s)
    if math_ops and (len(math_ops) >= 2 or re.search(r"[=<>±×|α-ωΑ-Ω]", s)):
        return True
    # Reject chemical formula prefixes (e.g. A2, AB3, X₂) or short ALL-CAPS acronym + numeric/table fragments
    if re.match(r"^(?:[A-Z][a-z]?[0-9₀-₉]+|[A-Z]{2,5}\s*\d)", s):
        return True
    # Reject prose sentences starting with discourse connectors or determiner + multi-word lowercase predicate
    words = s.split()
    if re.match(
        r"^(?:Then|Thus|Hence|Therefore|However|Moreover|Furthermore|Here|Note|Where|When|Since|While|Although|Because|Instead|Finally)\b",
        s,
    ):
        return True
    if len(words) >= 4 and re.match(r"^(?:The|This|That|These|Those|An?|It|We|Our|They)\s+[a-z]+\s+[a-z]+", s):
        # Headings are typically short noun phrases or Title Case; prose sentences contain finite verbs or >=6 words
        if len(words) >= 6 or re.search(
            r"\b(?:is|are|was|were|be|been|has|have|had|can|could|may|might|will|would|shows?|gives?|yields?|provides?|indicates?|depends?|increases?|decreases?|remains?|exceeds?)\b",
            s,
        ):
            return True
    if len(re.findall(r"\b[A-Za-z]{4,}\b", s)) == 0:
        return True
    if s.endswith(".") and len(words) > 6:
        return True
    return False


def _extract_split_and_inline_headings(lines: List[str]) -> List[Tuple[int, str]]:
    """Extract section/subsection headings including split 'N.M\\nTitle...' and Roman-numeral 'IV.\\nTITLE'."""
    out: List[Tuple[int, str]] = []
    skip_words = {
        "abstract", "references", "bibliography", "appendix", "acknowledgments", "acknowledgements",
        "supplemental", "supplementary", "ethics", "broader", "reproducibility", "checklist",
    }
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        # Case A: Split Roman numeral heading (e.g., 'IV.' + 'SECTION TITLE' [+ continuation CAPS line])
        if re.match(r"^[IVX]{1,4}\.$", ln) and i + 1 < n:
            nxt = lines[i + 1].strip()
            if not _is_axis_or_prose_line(nxt) and (nxt.isupper() or len(nxt.split()) <= 8):
                full_h = f"{ln} {nxt}"
                if i + 2 < n:
                    nxt2 = lines[i + 2].strip()
                    if nxt.isupper() and nxt2.isupper() and 3 <= len(nxt2) <= 45 and not re.match(r"^[IVX]{1,4}\.$", nxt2):
                        full_h = f"{full_h} {nxt2}"
                out.append((i + 1, re.sub(r"\s+", " ", full_h).strip()))
                i += 2
                continue
        # Case B: Split Arabic section/subsection number ('3' + 'Results', '4.2' + 'Ablation Study')
        m_num = re.match(r"^([1-9]\d?(?:\.[1-9]\d?)?)$", ln)
        if m_num and i + 1 < n:
            top_sec = int(m_num.group(1).split(".")[0])
            nxt = lines[i + 1].strip()
            if 1 <= top_sec <= 15 and not _is_axis_or_prose_line(nxt):
                first_w = re.sub(r"[^a-z]", "", nxt.split()[0].lower()) if nxt.split() else ""
                if first_w not in skip_words and len(re.findall(r"[A-Za-z]{3,}", nxt)) >= 1:
                    out.append((i + 1, f"{m_num.group(1)} {nxt}"))
                    i += 2
                    continue
        # Case C: Single-line numbered/Roman heading ('3.2 Analysis...', 'IV. DISCUSSION')
        m_one = re.match(r"^((?:[1-9]\d?(?:\.[1-9]\d?)?|[IVX]{1,4}\.)\s+[A-Z][^\n]{3,78})$", ln)
        if m_one and not _CAPTION_START_RE.match(ln):
            # Reject numbered list items inside prose/proofs (e.g. '1. We show that...')
            body_part = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?|[IVX]{1,4}\.)\s+", "", ln)
            if not _is_axis_or_prose_line(body_part) and not re.match(r"^\d+\.\s+[A-Z][a-z]+\s+[a-z]+\s+[a-z]+", ln):
                out.append((i, re.sub(r"\s+", " ", ln).strip()))
        i += 1
    return out


def _build_result_sections(
    pages: List[Dict[str, Any]],
    sections: List[Dict[str, Any]],
    figures: List[Dict[str, Any]],
    tables: List[Dict[str, Any]],
    ref_start_page: int,
) -> List[Dict[str, Any]]:
    """Build ordered list of main-body experimental/method/result sections (including split headings & subsections like 6.1–6.4)."""
    skip_head_re = re.compile(
        r"^(?:abstract|references|bibliography|acknowledg|appendix|supplemental|supplementary|ethics|broader impact|impact statement|reproducibility|author contribution|data availability|code availability|funding|conflict|checklist|model|\d+\.?\s*(?:references|appendix|acknowledg))",
        re.IGNORECASE,
    )
    merged_secs: List[Dict[str, Any]] = []
    seen_norm = set()

    def _norm_h(h: str) -> str:
        return re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", h.strip()).lower()

    # First scan pages in reading order for split + single-line numbered/Roman headings (most accurate!)
    for p in pages:
        pno = int(p.get("page") or 0)
        if pno >= ref_start_page or p.get("char_count", 0) < 80:
            continue
        lines = [ln.strip() for ln in (p.get("text") or "").splitlines() if ln.strip()]
        for li, h_str in _extract_split_and_inline_headings(lines):
            if skip_head_re.match(h_str) or skip_head_re.match(_norm_h(h_str)):
                continue
            nk = _norm_h(h_str)[:36]
            if not nk or nk in seen_norm:
                continue
            seen_norm.add(nk)
            merged_secs.append({"heading": h_str, "page": pno, "line_idx": li, "excerpt": " ".join(lines[li + 1 : li + 7])[:420]})

    # Add any unnumbered standard headings (e.g. Introduction, Results, Discussion) not already captured
    for s in sections:
        h = (s.get("heading") or "").strip()
        pno = int(s.get("page") or 0)
        if pno >= ref_start_page or skip_head_re.match(h):
            continue
        # Reject numbered prose list items (e.g. "2. First condition...")
        if re.match(r"^\d+\.\s+[A-Z][a-z]+\s+[a-z]+", h):
            continue
        nk = _norm_h(h)[:36]
        if not nk or nk in seen_norm:
            continue
        seen_norm.add(nk)
        merged_secs.append({"heading": h, "page": pno, "line_idx": 9999, "excerpt": s.get("excerpt") or ""})

    merged_secs.sort(key=lambda x: (int(x["page"]), int(x.get("line_idx", 9999))))

    out: List[Dict[str, Any]] = []
    for i, sec in enumerate(merged_secs):
        p_start = int(sec["page"])
        p_end = int(merged_secs[i + 1]["page"]) if (i + 1 < len(merged_secs)) else max(p_start, ref_start_page - 1)
        sec_figs = [f["display_id"] for f in figures if p_start <= int(f.get("page") or 0) <= p_end and not f.get("is_appendix")]
        sec_tabs = [t["display_id"] for t in tables if p_start <= int(t.get("page") or 0) <= p_end and not t.get("is_appendix")]
        h_low = (sec.get("heading") or "").lower()
        is_intro = any(k in h_low for k in ("introduction", "background", "related work", "preliminar", "notation", "motivation"))
        is_lim = any(k in h_low for k in ("limitation", "conclusion", "discussion", "future", "outlook", "summary", "relation to prior"))
        role_guess = "intro" if is_intro else ("limitation" if is_lim else "core_section")
        exc = _clean_text(sec.get("excerpt") or "")
        sents = [s.strip() for s in split_sentences_safe(exc) if 30 <= len(s.strip()) <= 200]
        key_sent = sents[0] if sents else exc[:170]
        out.append(
            {
                "section_id": f"SEC{i + 1:02d}",
                "heading": sec["heading"],
                "role": role_guess,
                "start_page": p_start,
                "end_page": p_end,
                "figures": sec_figs[:6],
                "tables": sec_tabs[:4],
                "key_sentence": key_sent,
            }
        )
    return out[:22]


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
    dpi: int = 200,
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

    # Group remaining figures by page (skip appendix figures once >=6 main-body figures exist to save render time)
    main_fig_count = sum(1 for f in figures if not f.get("is_appendix"))
    figs_by_page: Dict[int, List[Dict[str, Any]]] = {}
    for fig in figures:
        if fig.get("canonical_id") in overridden_ids:
            continue
        if fig.get("is_appendix") and main_fig_count >= 6:
            fig["crop_status"] = "skipped_appendix"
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
                lt = _reconstruct_line_with_scripts(ln.get("spans", []))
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
                # Guard against inline prose cross-references like "Table III. As a -> 1, ..." mistakenly matching as captions
                is_prose_ref = (
                    cap["kind"] == "table"
                    and bool(re.match(r"^Table\s+[IVX0-9]+\.\s+(?:As|We|In|For|Here|Note|See|If|This|These|The\s+results)\b", btext))
                    and not btext.startswith("TABLE ")
                    and ":" not in btext[:28]
                )
                if not is_prose_ref:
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
                # Check line-by-line within block ONLY when preceding line is short (avoid mid-paragraph cross-refs)
                lines = btext.splitlines()
                for li, ln in enumerate(lines):
                    if li > 0 and len(lines[li - 1].strip()) > 35:
                        continue
                    cap2 = _is_caption_text(" ".join(lines[li : li + 5]))
                    if cap2:
                        is_prose_ref2 = (
                            cap2["kind"] == "table"
                            and bool(re.match(r"^Table\s+[IVX0-9]+\.\s+(?:As|We|In|For|Here|Note|See|If|This|These)\b", ln.strip()))
                            and not ln.strip().startswith("TABLE ")
                        )
                        if is_prose_ref2:
                            continue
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

    # Mark appendix figures BEFORE cropping so appendix figures can be skipped when main-body figures suffice
    ref_start_page = _find_ref_appendix_start_page(pages)
    for f in figures:
        f_disp = f.get("display_id") or ""
        f["is_appendix"] = bool(int(f.get("page") or 0) >= ref_start_page or re.match(r"^(?:Fig\.?|Figure)\s*[SA]\d+", f_disp, re.I))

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

    # Parse structured native tables (headers + key rows, bbox-aligned with exponent reconstruction & self-verification)
    _extract_structured_tables_with_fitz(doc, tables, page_dicts=page_dicts, figures=figures, pages=pages)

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


_SCI_NUM_RE = re.compile(
    r"(?<![A-Za-z0-9_])([+-−]?\d+(?:,\d{3})*(?:\.\d+)?(?:\s*[×x]\s*10(?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+|\^[+-−]?\d+))?%?)(?![A-Za-z0-9_])"
)
_EQUATION_PROOF_ROW_RE = re.compile(
    r"(?:Proof\.|Theorem\s+[A-Z]|Lemma\s+\d|Proposition\s+\d|Corollary\s+\d|\bwe\s+have\b|\bwhere\s+[a-z]\b|\bthus\b|\bsatisfies\b)",
    re.IGNORECASE,
)


def _verify_table_cells_against_page(
    headers: List[str],
    data_rows: List[List[str]],
    page_text: str,
) -> Tuple[bool, float, List[str]]:
    """Self-verify every numeric cell (including scientific exponent) against reconstructed page text."""
    if not page_text.strip():
        return True, 1.0, []
    norm_page = re.sub(r"\s+", "", page_text).replace("−", "-")
    total_num = 0
    matched_num = 0
    unverified: List[str] = []
    for r in data_rows:
        for cell in r:
            for m in _SCI_NUM_RE.finditer(cell):
                tok = m.group(1).strip()
                if len(tok.replace(",", "").lstrip("+-−")) < 1:
                    continue
                total_num += 1
                tok_norm = re.sub(r"\s+", "", tok).replace("−", "-")
                if tok_norm in norm_page or tok_norm.rstrip("%") in norm_page:
                    matched_num += 1
                else:
                    unverified.append(tok)
    if total_num == 0:
        return True, 1.0, []
    ratio = matched_num / total_num
    return (ratio >= 0.80), round(ratio, 3), unverified[:8]


def _clean_table_grid(
    raw_rows: List[List[Any]],
    max_cols: int = 8,
    max_rows: int = 10,
    page_text: str = "",
) -> Optional[Dict[str, Any]]:
    """Clean, validate, and self-verify an extracted table grid into a concise slide-ready native table_data dict."""
    if not raw_rows or len(raw_rows) < 2:
        return None
    norm_rows: List[List[str]] = []
    for r in raw_rows:
        if not r:
            continue
        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in r]
        if not any(cells):
            continue
        row_joined = " ".join(cells)
        # Reject surrounding prose/proof/equation rows scraped into tables
        if _EQUATION_PROOF_ROW_RE.search(row_joined) and len(row_joined) > 38:
            continue
        if len(cells) >= 2 and sum(1 for c in cells if c) == 1 and len(row_joined) > 55:
            continue
        norm_rows.append(cells)
    if len(norm_rows) < 2:
        return None
    n_cols = max(len(r) for r in norm_rows)
    if n_cols < 2 or n_cols > 14:
        return None
    padded = [r + [""] * (n_cols - len(r)) for r in norm_rows]
    keep_col_idxs = [ci for ci in range(n_cols) if any(r[ci] for r in padded)]
    if len(keep_col_idxs) < 2:
        return None
    padded = [[r[ci] for ci in keep_col_idxs] for r in padded]
    n_cols = len(keep_col_idxs)

    headers = list(padded[0])
    data_rows = list(padded[1:])
    # Merge 2-line header when row 0 has empty cells and row 1 is mostly non-numeric labels
    if data_rows:
        r1_num_cells = sum(1 for c in data_rows[0] if re.search(r"\d", c))
        if (sum(1 for h in headers if not h) >= max(1, n_cols // 2)) and r1_num_cells <= 1:
            headers = [f"{a} {b}".strip() for a, b in zip(headers, data_rows[0])]
            data_rows = data_rows[1:]
    if not data_rows:
        return None

    # Require a genuine header row (NOT a numeric data row posing as header!)
    non_empty_hdrs = [h for h in headers if h.strip()]
    if len(non_empty_hdrs) < 2:
        return None
    hdr_pure_num = sum(1 for h in non_empty_hdrs if re.match(r"^[+-−]?\d+(?:\.\d+)?(?:\s*[×x]\s*10[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?%?$", h.strip()))
    if hdr_pure_num / len(non_empty_hdrs) > 0.45:
        return None

    # Validate cell quality: reject prose paragraphs or mid-word-sliced headers
    all_data_cells = [c for r in data_rows for c in r if c]
    if not all_data_cells:
        return None
    avg_len = sum(len(c) for c in all_data_cells) / len(all_data_cells)
    num_ratio = sum(1 for c in all_data_cells if re.search(r"\d", c)) / len(all_data_cells)
    if avg_len > 44.0 or (num_ratio < 0.25 and len(data_rows) < 3):
        return None
    # Reject concatenated multi-number cells like "1.000058211464 1.000000005820083" or glued decimals (column alignment failed!)
    multi_num_cells = sum(1 for c in all_data_cells if len(re.findall(r"\d+\.\d+", c)) >= 2 and not re.search(r"[-–—±/]", c))
    if multi_num_cells >= max(2, len(all_data_cells) // 5):
        return None
    # Reject corrupted/clipped symbol-only header rows or unbalanced punctuation (e.g. ");" from mid-column crop)
    garbage_hdrs = sum(1 for h in headers if h.strip() and (not re.search(r"[A-Za-z0-9α-ωΑ-ΩΔΨ%]", h.strip()) or re.match(r"^[\)\];:,]", h.strip())))
    if garbage_hdrs >= 1:
        return None
    if num_ratio < 0.12 and any(re.match(r"^[a-z]{2,}", r[0]) for r in data_rows[:4] if r and r[0]):
        return None

    # Safe row-group forward-fill on col 0 when col 0 is a sparse group label and col 1 is dense
    if n_cols >= 3 and len(data_rows) >= 3:
        c0_filled = [i for i, r in enumerate(data_rows) if r[0].strip()]
        c0_empty = [i for i, r in enumerate(data_rows) if not r[0].strip()]
        if c0_filled and c0_empty and c0_filled[0] == 0 and all(data_rows[i][1].strip() for i in c0_empty):
            last_g = ""
            for r in data_rows:
                if r[0].strip():
                    last_g = r[0].strip()
                elif last_g:
                    r[0] = last_g

    # Select up to max_cols (always keep col 0 row label + richest columns)
    orig_cols = n_cols
    orig_rows = len(data_rows)
    if n_cols > max_cols:
        col_scores = []
        for ci in range(1, n_cols):
            filled = sum(1 for r in data_rows if r[ci])
            has_num = sum(1 for r in data_rows if re.search(r"\d", r[ci]))
            col_scores.append((has_num * 2 + filled, ci))
        col_scores.sort(key=lambda x: (-x[0], x[1]))
        chosen_cols = [0] + sorted(ci for _, ci in col_scores[: max_cols - 1])
        headers = [headers[ci] for ci in chosen_cols]
        data_rows = [[r[ci] for ci in chosen_cols] for r in data_rows]

    headers = [(h[:34] if h else ("Metric" if i == 0 else f"Col {i+1}")) for i, h in enumerate(headers)]
    # Never truncate decimals inside numeric cells; only trim long descriptive labels cleanly
    clean_data: List[List[str]] = []
    for r in data_rows[:max_rows]:
        row_out = []
        for c in r:
            if len(c) > 44 and not re.search(r"\d", c):
                row_out.append(c[:44].rstrip())
            else:
                row_out.append(c)
        clean_data.append(row_out)
    if not clean_data:
        return None

    # Self-verify numeric cells against reconstructed page text (preserves scientific exponents!)
    ok_ver, ver_ratio, unv = _verify_table_cells_against_page(headers, clean_data, page_text)
    if not ok_ver:
        return None

    return {
        "headers": headers,
        "rows": clean_data,
        "total_rows": orig_rows,
        "total_cols": orig_cols,
        "truncated": (orig_rows > len(clean_data)) or (orig_cols > len(headers)),
        "cell_verification_ratio": ver_ratio,
        "unverified_cells": unv,
    }


def _reconstruct_cell_text_from_clip(page: Any, cell_bbox: Tuple[float, float, float, float]) -> str:
    """Reconstruct exact text (with superscript exponents like ×10⁻⁴) inside a PyMuPDF table cell bbox."""
    import fitz  # type: ignore

    try:
        d = page.get_text("dict", clip=fitz.Rect(cell_bbox), flags=fitz.TEXT_PRESERVE_WHITESPACE) or {}
        lines_out: List[str] = []
        for blk in d.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                lt = _reconstruct_line_with_scripts(ln.get("spans", [])).strip()
                if lt:
                    lines_out.append(lt)
        return _sanitize_pdf_text(" ".join(lines_out)).strip()
    except Exception:
        return ""


def _parse_table_by_bbox_columns(
    page: Any,
    clip_rect: Any,
    h_rules: List[Tuple[float, float, float]],
    page_text: str = "",
) -> Optional[Dict[str, Any]]:
    """Bbox-aligned parser for LaTeX booktabs / borderless tables with span-level exponent reconstruction."""
    import fitz  # type: ignore

    try:
        d = page.get_text("dict", clip=clip_rect, flags=fitz.TEXT_PRESERVE_WHITESPACE) or {}
    except Exception:
        return None

    # Collect visual span-reconstructed segments (x0, y0, x1, y1, text) inside clip_rect
    raw_segs: List[Tuple[float, float, float, float, str]] = []
    for blk in d.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines", []):
            spans = [sp for sp in (ln.get("spans") or []) if (sp.get("text") or "").strip()]
            if not spans:
                continue
            spans.sort(key=lambda sp: sp["bbox"][0])
            # Group spans horizontally into cell-segments whenever horizontal gap >= 4.2pt
            cur_grp: List[Dict[str, Any]] = [spans[0]]
            for sp in spans[1:]:
                gap = float(sp["bbox"][0]) - float(cur_grp[-1]["bbox"][2])
                if gap >= 4.2:
                    txt = _sanitize_pdf_text(_reconstruct_line_with_scripts(cur_grp)).strip()
                    if txt:
                        raw_segs.append((
                            min(float(x["bbox"][0]) for x in cur_grp),
                            min(float(x["bbox"][1]) for x in cur_grp),
                            max(float(x["bbox"][2]) for x in cur_grp),
                            max(float(x["bbox"][3]) for x in cur_grp),
                            txt,
                        ))
                    cur_grp = [sp]
                else:
                    cur_grp.append(sp)
            txt = _sanitize_pdf_text(_reconstruct_line_with_scripts(cur_grp)).strip()
            if txt:
                raw_segs.append((
                    min(float(x["bbox"][0]) for x in cur_grp),
                    min(float(x["bbox"][1]) for x in cur_grp),
                    max(float(x["bbox"][2]) for x in cur_grp),
                    max(float(x["bbox"][3]) for x in cur_grp),
                    txt,
                ))

    if len(raw_segs) < 6:
        return None

    # Group segments into rows by y-center (tol = 3.8pt)
    raw_segs.sort(key=lambda s: ((s[1] + s[3]) / 2.0, s[0]))
    row_groups: List[List[Tuple[float, float, float, float, str]]] = []
    for seg in raw_segs:
        sy = (seg[1] + seg[3]) / 2.0
        if not row_groups or abs(sy - ((row_groups[-1][0][1] + row_groups[-1][0][3]) / 2.0)) > 3.8:
            row_groups.append([seg])
        else:
            row_groups[-1].append(seg)
    if len(row_groups) < 2:
        return None

    # Identify booktabs midrule separating header from data rows (strictly between first row and first pure-numeric data row!)
    row_ys = [sum((s[1] + s[3]) / 2.0 for s in rg) / len(rg) for rg in row_groups]
    first_row_y = row_ys[0]
    last_row_y = row_ys[-1]
    in_clip_rules = sorted([ry for ry, _, _ in h_rules if first_row_y + 2.0 < ry < last_row_y - 2.0])
    midrule_y: Optional[float] = None
    if in_clip_rules:
        # Find the first genuine numeric data row (>=2 purely numeric cells or >=1 scientific/decimal cell)
        pure_num_re = re.compile(r"^[+-−]?\d+(?:\.\d+)?(?:\s*[×x]\s*10[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?%?$")
        first_data_y = None
        for r_i, rg in enumerate(row_groups):
            if r_i == 0:
                continue
            n_pure = sum(1 for s in rg if pure_num_re.match(s[4].strip()))
            if n_pure >= 2 or (n_pure >= 1 and len(rg) >= 2 and not re.search(r"\b(?:Temp|Layer|Model|Source)\b", " ".join(s[4] for s in rg), re.I)):
                first_data_y = row_ys[r_i]
                break
        if first_data_y is not None:
            above_data_rules = [ry for ry in in_clip_rules if ry < first_data_y]
            midrule_y = above_data_rules[-1] if above_data_rules else in_clip_rules[0]
        else:
            midrule_y = in_clip_rules[0]

    # Build column x-intervals STRICTLY from data/body rows (never from spanning super-headers above midrule!)
    data_row_groups = [
        rg for rg in row_groups
        if (midrule_y is not None and (sum((s[1] + s[3]) / 2.0 for s in rg) / len(rg)) >= midrule_y)
        or (midrule_y is None and sum(1 for s in rg if re.search(r"\d", s[4])) >= 1)
    ]
    if len(data_row_groups) < 2:
        data_row_groups = row_groups[1:] if len(row_groups) >= 2 else row_groups

    intervals: List[Tuple[float, float]] = []
    for rg in data_row_groups:
        if len(rg) == 1 and (rg[0][2] - rg[0][0]) > clip_rect.width * 0.48:
            continue
        for x0, _, x1, _, _ in rg:
            # Skip single wide spanning tokens even in multi-token rows
            if (x1 - x0) > clip_rect.width * 0.48:
                continue
            intervals.append((x0, x1))
    if not intervals:
        return None
    intervals.sort()
    col_bins: List[List[float]] = [[intervals[0][0], intervals[0][1]]]
    for x0, x1 in intervals[1:]:
        if x0 <= col_bins[-1][1] + 2.0:
            col_bins[-1][1] = max(col_bins[-1][1], x1)
        else:
            col_bins.append([x0, x1])
    if len(col_bins) < 2 or len(col_bins) > 16:
        return None

    def _assign_col(x0: float, x1: float) -> int:
        xc = (x0 + x1) / 2.0
        best_ci = 0
        best_d = 1e9
        for ci, (bx0, bx1) in enumerate(col_bins):
            if bx0 - 2.5 <= xc <= bx1 + 2.5:
                return ci
            dist = min(abs(xc - bx0), abs(xc - bx1))
            if dist < best_d:
                best_d = dist
                best_ci = ci
        return best_ci

    grid_rows: List[Tuple[float, List[str]]] = []
    for rg in row_groups:
        row_y = sum((s[1] + s[3]) / 2.0 for s in rg) / len(rg)
        # Skip pure spanning group-title rows above midrule when multiple header rows exist
        if midrule_y is not None and row_y < midrule_y and len(rg) == 1 and (rg[0][2] - rg[0][0]) > clip_rect.width * 0.45:
            continue
        row_cells = [""] * len(col_bins)
        for x0, _, x1, _, txt in sorted(rg, key=lambda s: s[0]):
            ci = _assign_col(x0, x1)
            row_cells[ci] = f"{row_cells[ci]} {txt}".strip() if row_cells[ci] else txt
        filled = [c for c in row_cells if c]
        if len(filled) == 1 and len(filled[0]) > 60 and len(grid_rows) >= 2:
            break
        grid_rows.append((row_y, row_cells))

    if len(grid_rows) < 2:
        return None

    # Merge multi-line header rows above midrule_y cleanly
    if midrule_y is not None:
        hdr_parts = [r for ry, r in grid_rows if ry < midrule_y]
        body_parts = [r for ry, r in grid_rows if ry >= midrule_y]
        if hdr_parts and body_parts:
            merged_hdr = [""] * len(col_bins)
            for hp in hdr_parts:
                for ci in range(len(col_bins)):
                    if hp[ci]:
                        merged_hdr[ci] = f"{merged_hdr[ci]} {hp[ci]}".strip() if merged_hdr[ci] else hp[ci]
            aligned = [merged_hdr] + body_parts
        else:
            aligned = [r for _, r in grid_rows]
    else:
        aligned = [r for _, r in grid_rows]

    return _clean_table_grid(aligned, page_text=page_text)


def _extract_structured_tables_with_fitz(
    doc: Any,
    tables: List[Dict[str, Any]],
    page_dicts: Optional[Dict[int, Dict[str, Any]]] = None,
    figures: Optional[List[Dict[str, Any]]] = None,
    pages: Optional[List[Dict[str, Any]]] = None,
) -> None:
    """Populate tab['parsed_table'] & tab['verbatim_table_text'] using PyMuPDF find_tables() + bbox-aligned booktabs parser."""
    import fitz  # type: ignore

    pdicts = page_dicts or {}
    body_font_size = _estimate_body_font_size_from_dicts(pdicts)
    page_text_map = {int(p["page"]): p.get("text", "") for p in (pages or []) if p.get("page")}

    # Determine References / Appendix boundary page via standalone heading lines only
    ref_start_page = _find_ref_appendix_start_page(pages or [])

    for tab in tables:
        pno = int(tab.get("page") or 0)
        disp = tab.get("display_id") or ""
        tab["is_appendix"] = bool((pno >= ref_start_page) or re.match(r"^(?:Table|Tab\.?)\s*[SA]\d+", disp, re.I))

    for tab in tables[:12]:
        pno = int(tab.get("page") or 0)
        cb = tab.get("caption_bbox")
        if not pno or not (1 <= pno <= len(doc)) or not cb:
            continue
        page = doc[pno - 1]
        pw, ph = float(page.rect.width), float(page.rect.height)
        cap_r = fitz.Rect(cb)

        # Respect caption column width tightly so 2-column tables never bleed into adjacent prose columns
        is_narrow_cap = cap_r.width < pw * 0.56
        if is_narrow_cap:
            cx0 = max(12.0, cap_r.x0 - 6.0)
            cx1 = min(pw - 12.0, cap_r.x1 + 8.0)
        else:
            cx0, cx1 = max(12.0, pw * 0.03), min(pw - 12.0, pw * 0.97)
        col_w = cx1 - cx0

        # Collect horizontal rules inside this column (booktabs toprule/midrule/bottomrule give exact table boundaries!)
        h_rules: List[Tuple[float, float, float]] = []
        try:
            for drw in page.get_drawings():
                r = drw.get("rect")
                if not r:
                    continue
                if r.height <= 3.5 and r.width >= max(80.0, col_w * 0.42) and r.x0 >= cx0 - 16.0 and r.x1 <= cx1 + 16.0:
                    h_rules.append((float((r.y0 + r.y1) / 2.0), float(r.x0), float(r.x1)))
        except Exception:
            pass
        h_rules.sort(key=lambda x: x[0])

        # Collect body prose obstacles & other captions in this column to hard-bound the table clip
        other_cap_rects = [
            fitz.Rect(x["caption_bbox"])
            for x in (tables + (figures or []))
            if x is not tab and int(x.get("page") or 0) == pno and x.get("caption_bbox")
        ]
        body_blocks, _ = _classify_page_text_blocks(page, body_font_size, [cap_r] + other_cap_rects, cached_pdict=pdicts.get(pno))
        col_obstacles: List[Any] = []
        for bb in body_blocks:
            br = bb["rect"]
            if br.x1 < cx0 + 10.0 or br.x0 > cx1 - 10.0:
                continue
            if is_narrow_cap and (min(br.x1, cx1) - max(br.x0, cx0)) < br.width * 0.4:
                continue
            col_obstacles.append(br)
        for ocr in other_cap_rects:
            if not (ocr.x1 < cx0 + 10.0 or ocr.x0 > cx1 - 10.0):
                col_obstacles.append(ocr)

        # Also include cropped figure bboxes as hard obstacles so a table NEVER grabs a figure above/below it!
        for fig_o in (figures or []):
            if int(fig_o.get("page") or 0) == pno and fig_o.get("crop_bbox"):
                fb = fitz.Rect(fig_o["crop_bbox"])
                if not (fb.x1 < cx0 + 10.0 or fb.x0 > cx1 - 10.0):
                    col_obstacles.append(fb)

        # Compute tightly bounded below-caption and above-caption clips (prefer booktabs rule span if found!)
        below_y0 = min(ph - 20.0, cap_r.y1 + 1.5)
        below_y1 = min(ph - 18.0, cap_r.y1 + ph * 0.45)
        for obs in col_obstacles:
            if obs.y0 >= below_y0 + 16.0:
                below_y1 = min(below_y1, obs.y0 - 2.0)
        rules_below = [ry for ry, _, _ in h_rules if below_y0 - 4.0 <= ry <= below_y1 + 6.0]
        if len(rules_below) >= 2 and (rules_below[0] - below_y0) <= 36.0:
            below_y0 = max(cap_r.y1 + 1.2, rules_below[0] - 0.5)
            below_y1 = min(below_y1 + 4.0, rules_below[-1] + 3.0)

        above_y1 = max(22.0, cap_r.y0 - 1.5)
        above_y0 = max(18.0, cap_r.y0 - ph * 0.45)
        for obs in col_obstacles:
            if obs.y1 <= above_y1 - 16.0:
                above_y0 = max(above_y0, obs.y1 + 2.0)
        rules_above = [ry for ry, _, _ in h_rules if above_y0 - 6.0 <= ry <= above_y1 + 4.0]
        if len(rules_above) >= 2 and (above_y1 - rules_above[-1]) <= 36.0:
            above_y0 = max(above_y0 - 4.0, rules_above[0] - 3.0)
            above_y1 = min(above_y1 + 2.0, rules_above[-1] + 2.0)

        # Prefer below-caption (standard academic convention), switching to above-caption when booktabs rules sit right above caption and none below
        clips = [
            fitz.Rect(cx0, below_y0, cx1, below_y1),
            fitz.Rect(cx0, above_y0, cx1, above_y1),
        ]
        if len(rules_above) >= 2 and len(rules_below) < 2 and (cap_r.y0 - rules_above[-1]) <= 36.0:
            clips.reverse()

        ptxt = page_text_map.get(pno, "")
        parsed: Optional[Dict[str, Any]] = None
        best_clip_for_verbatim: Optional[Any] = None

        for clip in clips:
            if clip.height < 28.0 or clip.width < 100.0:
                continue
            if best_clip_for_verbatim is None:
                best_clip_for_verbatim = clip
            # 1. Try PyMuPDF native ruled find_tables() with span-level cell exponent reconstruction
            try:
                tf = page.find_tables(clip=clip, vertical_strategy="lines", horizontal_strategy="lines")
                for tbl in getattr(tf, "tables", []) or []:
                    rebuilt_rows: List[List[str]] = []
                    if hasattr(tbl, "rows") and tbl.rows:
                        for row_obj in tbl.rows:
                            rcells = []
                            for cbbox in getattr(row_obj, "cells", []) or []:
                                if cbbox is None:
                                    rcells.append("")
                                else:
                                    rcells.append(_reconstruct_cell_text_from_clip(page, cbbox))
                            rebuilt_rows.append(rcells)
                    else:
                        rebuilt_rows = tbl.extract() or []
                    cand = _clean_table_grid(rebuilt_rows, page_text=ptxt)
                    if cand is not None:
                        parsed = cand
                        best_clip_for_verbatim = clip
                        break
            except Exception:
                pass
            if parsed is not None:
                break

            # 2. Bbox-aligned booktabs / borderless parser with span-level exponent reconstruction
            cand_w = _parse_table_by_bbox_columns(page, clip, h_rules, page_text=ptxt)
            if cand_w is not None:
                parsed = cand_w
                best_clip_for_verbatim = clip
                break

        if parsed is not None:
            tab["parsed_table"] = parsed
            tab["table_parse_uncertain"] = False
        else:
            tab["table_parse_uncertain"] = True

        # Save a concise verbatim exponent-preserving text excerpt strictly from the bounded table clip
        if best_clip_for_verbatim is not None and best_clip_for_verbatim.height >= 24.0:
            try:
                cd = page.get_text("dict", clip=best_clip_for_verbatim, flags=fitz.TEXT_PRESERVE_WHITESPACE) or {}
                v_lines: List[str] = []
                for blk in cd.get("blocks", []):
                    if blk.get("type") != 0:
                        continue
                    for ln in blk.get("lines", []):
                        lt = _sanitize_pdf_text(_reconstruct_line_with_scripts(ln.get("spans", []))).strip()
                        if lt:
                            v_lines.append(lt)
                tab["verbatim_table_text"] = "\n".join(v_lines)[:1200]
            except Exception:
                pass


def _extract_authors_and_venue(
    pages: List[Dict[str, Any]],
    metadata: Dict[str, Any],
    title: str,
) -> Tuple[str, str]:
    """Extract clean author string and venue/date/arXiv identifier from Page 1 + PDF metadata."""
    p1 = pages[0].get("text", "") if pages else ""
    p1_lines = [ln.strip() for ln in p1.splitlines() if ln.strip()]

    # Venue / arXiv / journal / year (scan strictly header lines BEFORE Abstract; case-sensitive to avoid prose matches)
    pre_abs_lines: List[str] = []
    for ln in p1_lines[:22]:
        if re.match(r"^(?:Abstract|摘要|1\.?\s+Introduction|I\.?\s+Introduction)\b", ln, re.I):
            break
        pre_abs_lines.append(ln)
    venue = ""
    head_blob = "\n".join(pre_abs_lines)
    m_arxiv = re.search(r"\barXiv:\s*\d{4}\.\d{4,5}(?:v\d+)?(?:\s*\[[^\]]+\])?(?:\s+\d{1,2}\s+[A-Za-z]+\s+\d{4})?", head_blob)
    if m_arxiv:
        venue = re.sub(r"\s+", " ", m_arxiv.group(0)).strip()
    if not venue:
        m_conf = re.search(
            r"(?:^|\n)\s*((?:NeurIPS|ICML|ICLR|CVPR|ECCV|ICCV|ACL|EMNLP|AAAI|PNAS|J\.\s*Am\.\s*Chem\.\s*Soc\.|Phys\.\s*Rev\.|Published\s+(?:at|in)\s+|Proceedings\s+of\s+|Preprint\b)[^\n]{0,60})",
            head_blob,
        )
        if m_conf:
            venue = re.sub(r"\s+", " ", m_conf.group(1)).strip().rstrip(".,;")
    if not venue:
        m_yr = re.search(r"\b(20[12]\d)\b", head_blob)
        if m_yr:
            venue = m_yr.group(1)

    # Authors: prefer clean PDF metadata author, else lines between title and Abstract on p.1
    authors = (metadata.get("author") or "").strip()
    if authors and (len(authors) < 3 or authors.lower() in ("unknown", "author", "user", "latex")):
        authors = ""
    if not authors:
        title_words = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", title or "")}
        cand_lines: List[str] = []
        started = False
        for ln in p1_lines[:24]:
            if re.match(r"^(?:Abstract|摘要|1\.?\s+Introduction|I\.?\s+Introduction)\b", ln, re.I):
                break
            if re.match(r"^(?:arXiv:|Preprint|Published|Proceedings|Copyright|Permission|http|www\.|DOI:|Keywords|\d+$)", ln, re.I):
                continue
            ln_words = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", ln)}
            if title_words and ln_words and (len(title_words & ln_words) / max(1, len(ln_words))) >= 0.55:
                started = True
                continue
            if started or len(cand_lines) > 0:
                if "@" in ln or re.search(r"\b(?:correspondence|equal contribution|code available)\b", ln, re.I):
                    continue
                if 4 <= len(ln) <= 130:
                    cand_lines.append(ln)
                    if len(cand_lines) >= 2:
                        break
        authors = " | ".join(cand_lines)
    authors = re.sub(r"\s+", " ", authors).strip()[:120].rstrip(" ,;:-—")
    venue = venue[:80].rstrip(" ,;:-—")
    return authors, venue


def _extract_limitation_snippets(
    pages: List[Dict[str, Any]],
    sections: List[Dict[str, Any]],
    ref_start_page: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """Extract verbatim limitation / open-problem / scope sentences from Discussion/Limitations/Conclusion pages (strictly before References)."""
    max_body_page = (ref_start_page - 1) if ref_start_page else len(pages)
    lim_pages: List[int] = []
    for sec in sections:
        if int(sec.get("page") or 0) > max_body_page:
            continue
        h = (sec.get("heading") or "").lower()
        if any(k in h for k in ("limitation", "discussion", "conclusion", "future", "open", "outlook", "caveat", "summary", "scope")):
            if sec["page"] not in lim_pages:
                lim_pages.append(sec["page"])
    # Also inspect last 2 non-reference main-body pages as fallback
    non_ref_pages = [
        p["page"]
        for p in pages
        if p["page"] <= max_body_page
        and p.get("char_count", 0) >= 80
        and not re.match(r"^(?:References|Bibliography|参考文献)\b", (p.get("text") or "").strip()[:40], re.I)
    ]
    for pno in non_ref_pages[-2:]:
        if pno not in lim_pages:
            lim_pages.append(pno)

    lim_re = re.compile(
        r"\b(?:limitation|limitations|caveat|future work|open problem|remain|remains|however|challenge|challenging|assume|assumption|scope|cannot|restricted|only|boundary|trade-?off|bottleneck)\b",
        re.IGNORECASE,
    )
    page_map = {p["page"]: p.get("text", "") for p in pages}
    out: List[Dict[str, Any]] = []
    seen = set()
    for pno in lim_pages:
        txt = _clean_text(page_map.get(pno, ""))
        # Stop at References heading on the same page
        ref_m = re.search(r"\b(?:References|Acknowledgments|Acknowledgements|参考文献)\b", txt)
        if ref_m:
            txt = txt[: ref_m.start()]
        for sent in split_sentences_safe(txt):
            s = sent.strip()
            if 55 <= len(s) <= 210 and lim_re.search(s):
                key = s[:50].lower()
                if key not in seen:
                    seen.add(key)
                    out.append({"page": pno, "text": s})
                    if len(out) >= 6:
                        return out
    return out


def _extract_key_equations(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Extract up to 4 clean numbered display equations from paper text for slide equation cards."""
    eqs: List[Dict[str, Any]] = []
    seen_labels = set()
    eq_num_re = re.compile(r"^\s*(.{10,95}?)\s+\((\d{1,2})\)\s*$")
    math_sig_re = re.compile(r"[=≈≤≥∑∫∂∇α-ωΑ-Ω±×·]")
    for p in pages:
        pno = p["page"]
        txt = p.get("text", "")
        if len(txt) < 80:
            continue
        lines = txt.splitlines()
        for li, ln in enumerate(lines):
            s = re.sub(r"\s+", " ", ln).strip()
            m = eq_num_re.match(s)
            if not m:
                continue
            body, num = m.group(1).strip(), m.group(2)
            label = f"Eq. {num}"
            if label in seen_labels:
                continue
            # Filter out prose lines ending in a parenthetical number like "see Section (2)"
            words = body.split()
            if len(words) > 14 or not re.search(r"[=≤≥≈]", body) or not math_sig_re.search(body):
                continue
            if re.search(r"\b(?:the|that|with|from|which|where|when|this|these|table|figure)\b", body, re.I) and len(words) > 7:
                continue
            # Preserve stacked operator subscript on immediately following line (e.g. inf/sup/min/max/sum limits)
            if re.search(r"\b(?:inf|sup|min|max|lim)\b|[∑∏∫]", body) and li + 1 < len(lines):
                nxt_s = re.sub(r"\s+", " ", lines[li + 1]).strip()
                if 1 <= len(nxt_s) <= 22 and not re.search(r"[.!?]$", nxt_s) and len(nxt_s.split()) <= 4:
                    if re.search(r"[∈=<>≤≥α-ωΑ-Ω]", nxt_s) or len(nxt_s) <= 8:
                        body = re.sub(r"(\b(?:inf|sup|min|max|lim)\b|[∑∏∫])(?!_)", rf"\1_{{{nxt_s}}}", body, count=1)
            seen_labels.add(label)
            eqs.append({"page": pno, "label": label, "unicode_fallback": body, "latex": ""})
            if len(eqs) >= 4:
                return eqs
    return eqs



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
            txt = page.extract_text(x_tolerance=1.5) or ""
            pages.append(
                {
                    "page": idx + 1,
                    "width_pt": round(float(page.width), 1),
                    "height_pt": round(float(page.height), 1),
                    "char_count": len(txt.strip()),
                    "text": txt,
                }
            )
    # If pdfplumber still produces glued words (low space density < 8%), prefer pdftotext when available
    tot_chars = sum(len(p["text"]) for p in pages)
    tot_spaces = sum(p["text"].count(" ") for p in pages)
    if tot_chars > 500 and (tot_spaces / max(tot_chars, 1)) < 0.08 and shutil.which("pdftotext"):
        alt = extract_with_pdftotext(pdf_path)
        if alt.get("status") == "ok" and alt.get("pages"):
            return alt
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
    garbled_formula_pages = [fs["page"] for fs in formula_signals if fs.get("garbled_glyph_count", 0) >= 2]
    if garbled_formula_pages:
        issues.append(
            {
                "code": "garbled_formula_glyphs",
                "severity": "warning",
                "pages": garbled_formula_pages,
                "message": f"Page(s) {garbled_formula_pages} contain >=2 replacement/garbled math glyphs (U+FFFD); verify formulas carefully against PDF before placing on slides.",
            }
        )
    verbatim_snippets, observed_unicode_units = _extract_verbatim_snippets(
        pages, raw.get("tables", []), raw.get("figures", [])
    )
    # Attach in-text verbatim mentions to every figure & table for accurate binding verification
    _extract_in_text_mentions(pages, raw.get("figures", []), max_mentions=3)
    _extract_in_text_mentions(pages, raw.get("tables", []), max_mentions=2)

    # Mark appendix boundary for figures & build main-body result_sections map
    ref_start_page = _find_ref_appendix_start_page(pages)
    for f in raw.get("figures", []):
        f_disp = f.get("display_id") or ""
        f["is_appendix"] = bool(int(f.get("page") or 0) >= ref_start_page or re.match(r"^(?:Fig\.?|Figure)\s*[SA]\d+", f_disp, re.I))
    for t in raw.get("tables", []):
        if "is_appendix" not in t:
            t_disp = t.get("display_id") or ""
            t["is_appendix"] = bool(int(t.get("page") or 0) >= ref_start_page or re.match(r"^(?:Table|Tab\.?)\s*[SA]\d+", t_disp, re.I))
    result_sections = _build_result_sections(pages, sections, raw.get("figures", []), raw.get("tables", []), ref_start_page)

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
    extracted_authors, extracted_venue = _extract_authors_and_venue(pages, raw.get("metadata", {}), title)
    limitation_snippets = _extract_limitation_snippets(pages, sections, ref_start_page=ref_start_page)
    extracted_equations = _extract_key_equations(pages)

    # Warn if main-body figures couldn't be cropped or triggered border-ink clip warning
    uncropped = [
        f["display_id"]
        for f in raw.get("figures", [])
        if not f.get("image_path") and f.get("crop_status") != "skipped_appendix"
    ]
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

    # Build ranked key_results_checklist strictly from MAIN-BODY non-scanned tables (preserving scientific exponents & full parsed cells!)
    page_text_map = {p["page"]: p.get("text", "") for p in pages}
    scanned_set = set(raw.get("scanned_pages") or [])
    key_tables_checklist: List[Dict[str, Any]] = []
    for tab in raw.get("tables", []):
        pno = int(tab.get("page") or 0)
        if tab.get("is_appendix") or pno in scanned_set:
            continue
        cap = (tab.get("caption") or "").strip()
        disp = tab.get("display_id", "Table")
        nums: List[str] = []
        seen_n = set()
        # Prefer structured parsed_table cells (full table coverage, including 2-digit percentages & scientific exponents)
        ptbl = tab.get("parsed_table")
        if ptbl and ptbl.get("rows"):
            for row in ptbl["rows"]:
                for cell in row:
                    for m_n in _SCI_NUM_RE.finditer(str(cell)):
                        tok = re.sub(r"\s+", "", m_n.group(1))
                        if tok in seen_n or re.match(r"^(?:19|20)\d{2}$", tok):
                            continue
                        if "." in tok or "%" in tok or "×10" in tok or len(tok.replace(",", "").lstrip("+-−")) >= 2:
                            seen_n.add(tok)
                            nums.append(tok)
        else:
            # Fallback to bounded verbatim_table_text (preserving ×10⁻⁴!) rather than raw caption window
            window = tab.get("verbatim_table_text") or ""
            if not window:
                ptxt = page_text_map.get(pno, "")
                anchor = cap[:36] if len(cap) >= 12 else disp
                pos = ptxt.find(anchor) if ptxt else -1
                window = ptxt[pos : pos + 1400] if pos >= 0 else ptxt[:1200]
            for m_n in _SCI_NUM_RE.finditer(window):
                tok = re.sub(r"\s+", "", m_n.group(1))
                if tok in seen_n or re.match(r"^(?:19|20)\d{2}$", tok):
                    continue
                if "." in tok or "%" in tok or "×10" in tok or len(tok.replace(",", "").lstrip("+-−")) >= 3:
                    seen_n.add(tok)
                    nums.append(tok)
                if len(nums) >= 24:
                    break
        key_tables_checklist.append(
            {
                "canonical_id": tab.get("canonical_id"),
                "display_id": disp,
                "page": pno,
                "caption": cap[:180],
                "key_numbers": nums,
                "has_parsed_table": bool(ptbl),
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
        "authors": extracted_authors,
        "venue_or_date": extracted_venue,
        "limitation_snippets": limitation_snippets,
        "extracted_equations": extracted_equations,
        "metadata": raw.get("metadata", {}),
        "sections": sections,
        "result_sections": result_sections,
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
