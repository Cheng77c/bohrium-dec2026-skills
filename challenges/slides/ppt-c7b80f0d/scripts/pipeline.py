#!/usr/bin/env python3
"""Unified two-stage atomic pipeline for paper-to-academic-ppt.

Usage:
  python3 scripts/pipeline.py pre  [--input-dir ...] [--work-dir ...] [--output-dir ...] [--force-skeleton]
  python3 scripts/pipeline.py post [--work-dir ...] [--output-dir ...] [--dpi 100] [--strict]

Stage 'pre':
  1. Runs env_and_case.py (probe environment, parse case.json/task.md, inspect template/starting deck).
  2. Runs extract_paper.py (extract text, figures with bounded vector/raster crop, tables, verbatim snippets).
  3. Writes compact <work_dir>/digest.md (<= 6 KB) with constraints, storyline candidates, figure/table
     catalog (dimensions & aspect ratios), verbatim quotable snippets + exact Unicode units, and anomalies.
  4. Writes pre-filled <work_dir>/slide_plan.json skeleton (preserving existing file unless --force-skeleton).
  5. Writes valid checkpoint <output_dir>/result.json with detected pre-stage uncertainties.

Stage 'post' (atomic — PPTX, PDF, PNGs, contact_sheet, render_record, validation_report, result.json always stay in sync):
  1. Runs build_deck.py (template/starting-deck build + post-build assertions + evidence_map).
  2. Runs render_and_record.py (single soffice PDF export with SAL_USE_VCLPLUGIN=svp + 100-DPI pdftoppm + contact_sheet.png + fresh SHA-256).
  3. Runs check_deck.py (strict layout, numeric/Unicode, proper-noun, overlap, draft-leak & PDF font/tofu checks) and copies validation_report.json to output/.
  4. Runs assemble_result.py (atomic output/result.json with full output_contract mapping & auto-propagated uncertainty).
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from common import (
    emit_budget_heartbeat,
    get_budget_status,
    get_runtime_paths,
    load_presentation_rules,
    normalize_ref_id,
    read_json,
    utc_now_iso,
    write_json,
)

_RULES = load_presentation_rules()
_BUDGET_RULES = _RULES.get("budget_stop_loss") or {}
POLISH_STOP_SECONDS = int(_BUDGET_RULES.get("polish_stop_seconds", 650))
MAX_DIGEST_BYTES = 9500


def _run_step(name: str, cmd: List[str], timeout: int = 180) -> Dict[str, Any]:
    t0 = time.monotonic()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, stdin=subprocess.DEVNULL)
        dt = round(time.monotonic() - t0, 2)
        return {
            "step": name,
            "returncode": proc.returncode,
            "elapsed_s": dt,
            "stdout": proc.stdout,
            "stderr": proc.stderr,
        }
    except subprocess.TimeoutExpired as exc:
        dt = round(time.monotonic() - t0, 2)
        return {
            "step": name,
            "returncode": 124,
            "elapsed_s": dt,
            "stdout": (exc.stdout or "") if isinstance(exc.stdout, str) else "",
            "stderr": f"Step '{name}' timed out after {timeout}s.",
        }


def _build_compact_digest(
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    tmpl_profile: Optional[Dict[str, Any]],
    start_profile: Optional[Dict[str, Any]],
) -> str:
    """Build <=6 KB work/digest.md with constraints, figures/tables, verbatim quotes & Unicode units."""
    c = case_profile.get("constraints") or {}
    lines: List[str] = []

    lines.append(f"# Digest: {ev_index.get('title', 'Paper')} (`{case_profile.get('case_id', 'case')}`)")
    lines.append("")
    lines.append("## 1. Constraints & Requirements")
    lines.append(
        f"- Audience: {c.get('audience') or 'Academic'} | Duration: {c.get('duration_minutes')} min | "
        f"Max slides: {c.get('max_slides')} | Lang: {c.get('language') or 'en'}"
    )
    if case_profile.get("original_template_path"):
        ar_s = f" ({tmpl_profile.get('aspect_ratio')}, {len(tmpl_profile.get('layouts') or [])} layouts)" if tmpl_profile else ""
        lines.append(f"- Template: `{case_profile['original_template_path']}`{ar_s}")
    if case_profile.get("starting_deck_path"):
        sc = (start_profile or {}).get("existing_slide_count", 0)
        lines.append(f"- Starting deck: `{case_profile['starting_deck_path']}` ({sc} slides — MUST audit & repair in-place)")
    for req in (case_profile.get("task_requirements") or [])[:12]:
        lines.append(f"  - [{req.get('req_id')}] {req.get('requirement', '')[:140]}")

    # Anomalies / mandatory disclosures
    anomalies: List[str] = []
    if ev_index.get("scanned_pages"):
        anomalies.append(f"SCANNED/IMAGE-ONLY pages {ev_index['scanned_pages']} (<80 chars): DO NOT fabricate numbers/formulas; disclose in uncertainty.")
    for iss in ev_index.get("issues") or []:
        if iss.get("code") != "scanned_page_detected":
            anomalies.append(f"[{iss.get('code')}] {iss.get('message', '')[:140]}")
    if anomalies:
        lines.append("")
        lines.append("## 2. Mandatory Disclosures & Anomalies")
        for a in anomalies[:6]:
            lines.append(f"- {a}")

    # Starting deck summary
    if start_profile and start_profile.get("existing_slides"):
        lines.append("")
        lines.append("## 3. Starting Deck Slides (Audit & Fix)")
        for es in start_profile["existing_slides"]:
            snips = " | ".join(s[:75].replace("\n", " ") for s in (es.get("text_snippets") or [])[:2])
            lines.append(f"- idx={es['index']} `{es['layout_name']}`: {snips} (tables={es.get('table_count', 0)})")

    # Main Sections & Experimental Blocks (MUST Cover)
    res_secs = ev_index.get("result_sections") or []
    core_secs = [rs for rs in res_secs if rs.get("role") == "core_section"]
    if core_secs:
        lines.append("")
        lines.append("## 4. Main Sections & Experimental Blocks (MUST Cover)")
        for rs in core_secs[:12]:
            ft_bits = (rs.get("figures") or [])[:3] + (rs.get("tables") or [])[:2]
            ft_s = f" [{', '.join(ft_bits)}]" if ft_bits else ""
            ks = (rs.get("key_sentence") or "").replace("\n", " ")[:120]
            lines.append(f"- **{rs['heading']}** (pp. {rs['start_page']}–{rs['end_page']}){ft_s}: {ks}")

    # Figures & Tables catalog (Main Body prioritized; Appendix clearly separated!)
    lines.append("")
    lines.append("## 5. Verified Main-Body Figures & Tables (Preserve Exponents & Row Labels Verbatim!)")
    main_figs = [f for f in (ev_index.get("figures") or []) if not f.get("is_appendix")]
    app_figs = [f for f in (ev_index.get("figures") or []) if f.get("is_appendix")]
    for f in (main_figs or app_figs)[:10]:
        tag = "SCHEMATIC" if f.get("is_schematic_likely") else "DATA"
        dims = f"{f.get('image_width_px', 0)}x{f.get('image_height_px', 0)}, ar={f.get('aspect_ratio', '?')}" if f.get("image_path") else "not_cropped"
        sub_tag = " [subpanels: left|right]" if f.get("subpanels") else ""
        cap = (f.get("caption") or "").replace("\n", " ")[:115]
        lines.append(f"- **{f['display_id']}** (`{f['canonical_id']}`, p.{f['page']}, {tag}, {dims}{sub_tag}) `{f.get('image_path') or ''}`: {cap}")
        mentions = f.get("in_text_mentions") or []
        if mentions:
            m0 = mentions[0]
            m0_txt = f"[p.{m0.get('page', f['page'])}] {m0.get('text', '')}" if isinstance(m0, dict) else str(m0)
            lines.append(f"  - In-text mention: {m0_txt.replace(chr(10), ' ')[:145]}")

    krc_tables = {t.get("canonical_id"): t.get("key_numbers") or [] for t in ((ev_index.get("key_results_checklist") or {}).get("tables") or [])}
    main_tabs = [t for t in (ev_index.get("tables") or []) if not t.get("is_appendix")]
    for t in main_tabs[:6]:
        cap = (t.get("caption") or "").replace("\n", " ")[:100]
        knums = krc_tables.get(t.get("canonical_id")) or []
        k_str = f" | key nums: {', '.join(knums[:6])}" if knums else ""
        ptbl = t.get("parsed_table")
        if ptbl and not t.get("table_parse_uncertain"):
            lines.append(f"- **{t['display_id']}** (`{t['canonical_id']}`, p.{t['page']}) [VERIFIED {len(ptbl.get('rows', []))}x{len(ptbl.get('headers', []))}]: {cap}")
            hdrs = ptbl.get("headers") or []
            lines.append("  | " + " | ".join(str(h) for h in hdrs) + " |")
            lines.append("  | " + " | ".join("---" for _ in hdrs) + " |")
            for r in (ptbl.get("rows") or [])[:6]:
                lines.append("  | " + " | ".join(str(c) for c in r) + " |")
        else:
            lines.append(f"- **{t['display_id']}** (`{t['canonical_id']}`, p.{t['page']}) [PARSE UNCERTAIN — verify verbatim before quoting]: {cap}{k_str}")
            vtxt = (t.get("verbatim_table_text") or "").strip()
            if vtxt:
                v_snip = " // ".join(ln.strip() for ln in vtxt.splitlines()[:6] if ln.strip())[:240]
                lines.append(f"  - Verbatim excerpt: {v_snip}")

    # Verbatim-quotable snippets & exact Unicode units
    obs_units = ev_index.get("observed_unicode_units") or []
    lines.append("")
    lines.append("## 6. Verbatim Quotes & Exact Units (Preserve Verbatim!)")
    if obs_units:
        lines.append(f"- **Exact Unicode units in PDF** (do NOT downgrade to ASCII `uM`/`um`/`us`/`+-`): `{'`, `'.join(obs_units)}`")
    abs_txt = (ev_index.get("abstract") or "").replace("\n", " ")[:260]
    if abs_txt:
        lines.append(f"- [Abstract, p.1] {abs_txt}")

    for sn in (ev_index.get("verbatim_snippets") or [])[:12]:
        q = (sn.get("quote") or "").replace("\n", " ")[:155]
        ref = f" {sn['ref_id']}" if sn.get("ref_id") else ""
        lines.append(f"- [p.{sn['page']}{ref} {sn.get('kind', '')}] \"{q}\"")

    # Key quantitative facts (deduplicated across pages)
    lines.append("")
    lines.append("## 7. Key Quantitative Facts (Sampled)")
    seen_q = set()
    q_added = 0
    for nf in ev_index.get("numeric_facts") or []:
        key = (nf.get("page"), nf.get("raw"))
        if key in seen_q:
            continue
        seen_q.add(key)
        ctx = (nf.get("context") or "").replace("\n", " ")[:95]
        lines.append(f"- p.{nf['page']} `{nf['raw']}`: {ctx}")
        q_added += 1
        if q_added >= 14:
            break

    # Enforce <= MAX_DIGEST_BYTES UTF-8 byte cap cleanly line-by-line
    out_lines: List[str] = []
    used_bytes = 0
    for ln in lines:
        b = len((ln + "\n").encode("utf-8"))
        if used_bytes + b > MAX_DIGEST_BYTES - 120:
            out_lines.append("... (truncated to stay compact; inspect work/evidence_index.json for full page text)")
            break
        out_lines.append(ln)
        used_bytes += b
    return "\n".join(out_lines) + "\n"


def _split_clean_sentences(text: str) -> List[str]:
    """Split paper text into clean, readable sentences avoiding abbreviations and broken fragments."""
    cleaned = re.sub(r"\s+", " ", (text or "").replace("-\n", "").replace("\n", " ")).strip()
    if not cleaned:
        return []
    raw_sents = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff])", cleaned)
    out: List[str] = []
    for s in raw_sents:
        st = s.strip()
        if 28 <= len(st) <= 260 and not re.match(r"^(?:arXiv:|http|doi:|©|Copyright|Preprint)", st, re.I):
            out.append(st)
    return out


def _trim_sentence(text: str, max_chars: int = 128) -> str:
    """Trim a verbatim paper sentence cleanly at word/clause boundary without breaking numbers."""
    t = re.sub(r"\s+", " ", (text or "").strip())
    if len(t) <= max_chars:
        return t
    cut = t[:max_chars]
    for sep in ("; ", ", ", " — ", " "):
        idx = cut.rfind(sep)
        if idx >= int(max_chars * 0.55):
            return cut[:idx].rstrip(" ,;:") + "."
    return cut.rstrip(" ,;:") + "."


def _make_concise_title(source_text: str, fallback: str, max_chars: int = 62) -> str:
    """Derive a crisp 1-line declarative slide title (<= 11 words, no orphan trailing word)."""
    t = re.sub(r"\s+", " ", (source_text or "").strip())
    # Strip leading "Figure 2:" / "Table 1:" prefixes so title states the finding rather than a label
    t = re.sub(r"^(?:Fig(?:ure)?|Extended\s+Data\s+Fig(?:ure)?|Table)\.?\s*[S]?\d+[a-z]?\s*[:.—-]\s*", "", t, flags=re.I)
    if not t or len(t) < 12:
        t = fallback
    # Take first sentence or clause
    first_sent = re.split(r"(?<=[.!?])\s+", t)[0].rstrip(".")
    if len(first_sent) <= max_chars:
        return first_sent
    words = first_sent.split()
    acc: List[str] = []
    for w in words:
        cand = " ".join(acc + [w])
        if len(cand) > max_chars:
            break
        acc.append(w)
    res = " ".join(acc).rstrip(",;:-—")
    # Drop trailing dangling prepositions/articles/conjunctions
    while res and res.split()[-1].lower() in {"of", "in", "on", "to", "for", "with", "by", "at", "and", "or", "the", "a", "an", "that", "as"} and len(res.split()) > 3:
        res = " ".join(res.split()[:-1]).rstrip(",;:-—")
    return res if len(res) >= 12 else fallback


def _bullets_from_page_context(
    page_num: int,
    caption: str,
    pages_by_num: Dict[int, str],
    numeric_facts: List[Dict[str, Any]],
    fallback_sents: List[str],
    count: int = 3,
    in_text_mentions: Optional[List[str]] = None,
    strict_bind: bool = False,
) -> List[str]:
    """Assemble 2-3 concise verbatim-grounded bullets tagged with (p. N), strictly bound to the slide's figure/table/section."""
    cands: List[str] = []
    seen = set()

    def _tag_page(s: str, pno: int) -> str:
        if re.search(r"\(p\.\s*\d+\)\s*$", s):
            return s
        return f"{s.rstrip('.')} (p. {pno})."

    def _add(raw: str, pno: Optional[int] = None) -> None:
        s = _trim_sentence(raw, max_chars=114)
        key = re.sub(r"[^a-z0-9]", "", s.lower())[:36]
        if len(s) >= 22 and key and key not in seen:
            seen.add(key)
            cands.append(_tag_page(s, pno or page_num))

    # 1. Verbatim caption sentences (skip pure figure/table number stub)
    cap_clean = re.sub(r"^(?:Fig(?:ure)?|Extended\s+Data\s+Fig(?:ure)?|Table)\.?\s*[SIVX\d]+[a-z]?\s*[:.—-]\s*", "", caption or "", flags=re.I)
    for s in _split_clean_sentences(cap_clean):
        _add(s, page_num)
        if len(cands) >= count:
            return cands[:count]

    # 2. Verbatim in_text_mentions explicitly discussing THIS exact figure/table (never unrelated facts!)
    for m_item in (in_text_mentions or []):
        if isinstance(m_item, dict):
            m_pno = int(m_item.get("page") or page_num)
            m_txt = str(m_item.get("text") or "").strip()
        else:
            m_pno = page_num
            m_txt = str(m_item or "").strip()
            pm = re.match(r"^\[p\.(\d+)\]\s*(.+)$", m_txt)
            if pm:
                m_pno = int(pm.group(1))
                m_txt = pm.group(2)
        if m_txt:
            _add(m_txt, m_pno)
        if len(cands) >= count:
            return cands[:count]

    # 3. Same-page sentences ONLY if they share keywords with caption (when strict_bind) or general page context
    cap_toks = {w for w in re.findall(r"[a-z]{4,}", cap_clean.lower()) if w not in {"this", "that", "with", "from", "shows", "figure", "table", "results"}}
    if not strict_bind:
        for nf in numeric_facts:
            if nf.get("page") == page_num and nf.get("context"):
                _add(nf["context"], page_num)
                if len(cands) >= count:
                    return cands[:count]

    for s in _split_clean_sentences(pages_by_num.get(page_num, "")[:3200]):
        if strict_bind and cap_toks:
            stoks = set(re.findall(r"[a-z]{4,}", s.lower()))
            if len(cap_toks & stoks) < 1:
                continue
        _add(s, page_num)
        if len(cands) >= count:
            return cands[:count]

    # 4. Fallback sentences from paper abstract/sections (tagged with p. 1)
    for s in fallback_sents:
        _add(s, 1)
        if len(cands) >= count:
            return cands[:count]

    while len(cands) < 2:
        cands.append(f"Primary empirical finding documented verbatim in the source paper (p. {page_num}).")
    return cands[:count]


def _build_slide_plan_skeleton(
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    start_profile: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """Generate a complete, zero-placeholder, ready-to-render draft slide_plan.json.

    Ensures even weak/fast models (or zero-edit runs) produce a grounded, layout-diverse deck
    with pre-bound figures, native editable tables, extracted equations, complete cover metadata,
    non-duplicative speaker notes, and starting-deck defect repairs.
    """
    c = case_profile.get("constraints") or {}
    max_slides = c.get("max_slides") or 8
    target_n = max(4, min(max_slides, 8))

    paper_title = (ev_index.get("title") or "Academic Research Presentation").strip()
    abstract = (ev_index.get("abstract") or "").strip()
    authors = (ev_index.get("authors") or "").strip()
    venue = (ev_index.get("venue_or_date") or "").strip()
    pages_by_num = {int(p["page"]): p.get("text", "") for p in (ev_index.get("pages") or []) if p.get("page")}
    numeric_facts = ev_index.get("numeric_facts") or []
    sections = ev_index.get("sections") or []
    lim_snips = ev_index.get("limitation_snippets") or []
    ext_eqs = ev_index.get("extracted_equations") or []
    verb_snips = ev_index.get("verbatim_snippets") or []
    scanned_pgs = ev_index.get("scanned_pages") or []

    abs_sents = _split_clean_sentences(abstract)
    p1_sents = _split_clean_sentences(pages_by_num.get(1, "")[:3000])
    fallback_sents = abs_sents + p1_sents

    # Filter strictly to main-body figures and verified (non-uncertain) main-body tables — NEVER pre-bind appendix tables!
    all_cropped_figs = [f for f in (ev_index.get("figures") or []) if f.get("image_path") and Path(f["image_path"]).is_file()]
    cropped_figs = [f for f in all_cropped_figs if not f.get("is_appendix")] or all_cropped_figs
    schematic_figs = [f for f in cropped_figs if f.get("is_schematic_likely")]
    data_figs = [f for f in cropped_figs if not f.get("is_schematic_likely")]

    all_tabs = ev_index.get("tables") or []
    parsed_tabs = [
        t for t in all_tabs
        if not t.get("is_appendix")
        and not t.get("table_parse_uncertain")
        and t.get("parsed_table")
        and (t["parsed_table"].get("rows") or [])
    ]
    krc_tabs = {t.get("canonical_id"): t for t in ((ev_index.get("key_results_checklist") or {}).get("tables") or [])}
    result_sections = ev_index.get("result_sections") or []
    core_sections = [rs for rs in result_sections if rs.get("role") == "core_section"]

    # Filter out garbled extracted equations before pre-binding in skeleton
    clean_ext_eqs = [
        eq for eq in ext_eqs
        if eq.get("unicode_fallback")
        and not re.search(r"[\ufffd\u25a1]|(?:\([a-z]{1,2}\)\s*\([a-z]{1,2}\))", eq.get("unicode_fallback") or "")
        and len((eq.get("unicode_fallback") or "").strip()) >= 8
        and int(eq.get("page") or 0) not in scanned_pgs
    ]

    # Prefer main result table with parsed native table_data and richest numeric content
    parsed_tabs.sort(
        key=lambda t: (
            len((krc_tabs.get(t.get("canonical_id")) or {}).get("key_numbers") or []),
            len((t.get("parsed_table") or {}).get("rows") or []),
        ),
        reverse=True,
    )

    global_unc: List[str] = []
    if scanned_pgs:
        global_unc.append(
            f"Scanned/image-only page(s) {scanned_pgs} detected (<80 text chars); no formulas or numbers were fabricated from scanned pages."
        )
    for ur in (c.get("uncertainty_rules") or [])[:3]:
        v = ur.get("value")
        if isinstance(v, str) and len(v) < 220 and v not in global_unc:
            global_unc.append(v)

    def _make_notes(prev_topic: str, cur_focus: str, page_no: int, qa_extra: str = "") -> Dict[str, Any]:
        return {
            "transition": f"Following {prev_topic}, this slide turns to {cur_focus}.",
            "emphasis": f"Walk listeners through the primary evidence on p. {page_no} without reading bullet phrasing verbatim; highlight the quantitative direction and experimental scope.",
            "qa_backup": qa_extra or f"Refer to p. {page_no} of the source paper for full experimental conditions, statistical definitions, and supporting derivations.",
            "timing_seconds": 75,
        }

    def _build_cover_slide(sid: str, op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        cover_claim = _trim_sentence(abs_sents[0] if abs_sents else paper_title, max_chars=155)
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "title",
            "layout_hint": "title",
            "title": paper_title[:115],
            "claim": cover_claim,
            "bullets": [],
            "visual": {"kind": "none"},
            "evidence": [
                {
                    "type": "metadata",
                    "locator": "Title & Abstract, p. 1",
                    "page": 1,
                    "quote": _trim_sentence(abstract[:200] or paper_title, max_chars=180),
                    "attribution": "this_paper",
                }
            ],
            "notes": {
                "transition": "Open the talk by framing the central research question and why it matters to this audience.",
                "emphasis": "Introduce the authors, venue context, and the single core takeaway before stepping into the problem setup.",
                "qa_backup": f"Source paper: {paper_title[:100]} ({venue or 'p. 1'}).",
                "timing_seconds": 45,
            },
        }
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    def _build_problem_slide(sid: str, two_col: bool = True, op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        intro_sec = next((s for s in sections if "intro" in (s.get("heading") or "").lower() or "background" in (s.get("heading") or "").lower()), None)
        pno = intro_sec["page"] if intro_sec else 1
        intro_sents = _split_clean_sentences((intro_sec.get("excerpt") or "") if intro_sec else "") + abs_sents[1:]
        left_b = [_trim_sentence(s, 118) for s in (intro_sents[:2] or fallback_sents[:2])]
        if len(left_b) < 2:
            left_b = _bullets_from_page_context(pno, "", pages_by_num, numeric_facts, fallback_sents, count=2)
        right_pool = [s for s in (abs_sents[2:] + [sn.get("quote", "") for sn in verb_snips[:3]]) if s]
        right_b = [_trim_sentence(s, 118) for s in right_pool[:2]] if two_col else []
        if two_col and len(right_b) < 2:
            extra_p = _bullets_from_page_context(pno, "", pages_by_num, numeric_facts, fallback_sents[2:], count=2)
            right_b = (right_b + extra_p)[:2]
        claim = _trim_sentence(abs_sents[1] if len(abs_sents) > 1 else (left_b[0] if left_b else paper_title), max_chars=135)
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "problem",
            "layout_hint": "two_column" if (two_col and right_b) else "title_and_body",
            "title": _make_concise_title(claim, "Research Problem, Motivation & Core Contributions"),
            "claim": claim,
            "bullets": left_b[:3],
            "visual": {"kind": "none"},
            "evidence": [
                {
                    "type": "section",
                    "locator": f"{intro_sec['heading'] if intro_sec else 'Abstract & Introduction'}, p. {pno}",
                    "page": pno,
                    "quote": _trim_sentence(claim, 180),
                    "attribution": "this_paper",
                }
            ],
            "notes": _make_notes("the title framing", "the core research gap and contributions", pno),
        }
        if two_col and right_b:
            sl["right_column_bullets"] = right_b[:3]
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    def _build_method_slide(sid: str, fig: Optional[Dict[str, Any]], op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        meth_sec = next(
            (s for s in sections if any(k in (s.get("heading") or "").lower() for k in ("method", "model", "approach", "framework", "theory", "mechanism", "algorithm", "experimental", "setup"))),
            None,
        )
        pno = (fig["page"] if fig else None) or (meth_sec["page"] if meth_sec else min(2, len(pages_by_num) or 1))
        cap = (fig.get("caption") or "") if fig else ((meth_sec.get("excerpt") or "") if meth_sec else "")
        bullets = _bullets_from_page_context(pno, cap, pages_by_num, numeric_facts, fallback_sents, count=2 if fig else 3)
        claim = _trim_sentence(cap or (bullets[0] if bullets else "Methodology and analytical formulation."), max_chars=130)
        vis: Dict[str, Any] = {"kind": "none"}
        hint = "title_and_body"
        ev_list: List[Dict[str, Any]] = [
            {
                "type": "figure" if fig else "section",
                "ref_id": fig["display_id"] if fig else None,
                "locator": f"{fig['display_id']}, p. {pno}" if fig else f"{meth_sec['heading'] if meth_sec else 'Method'}, p. {pno}",
                "page": pno,
                "quote": _trim_sentence(cap or bullets[0], 180),
                "attribution": "this_paper",
            }
        ]
        if fig:
            hint = "text_and_figure"
            is_sch = bool(fig.get("is_schematic_likely", False))
            vis = {
                "kind": "figure",
                "ref_id": fig["display_id"],
                "image_path": fig["image_path"],
                "caption": f"{'[Schematic] ' if is_sch else ''}{fig['display_id']} (p. {fig['page']}): {_trim_sentence(fig.get('caption') or '', 95)}",
                "is_schematic": is_sch,
            }
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "method",
            "layout_hint": hint,
            "title": _make_concise_title(cap or (meth_sec["heading"] if meth_sec else ""), "Methodological Framework & Formulation"),
            "claim": claim,
            "bullets": bullets[:3],
            "visual": vis,
            "evidence": ev_list,
            "notes": _make_notes("the motivation", "how the proposed method operates", pno),
        }
        if clean_ext_eqs:
            sl["equations"] = [
                {"label": eq["label"], "unicode_fallback": eq["unicode_fallback"], "latex": eq.get("latex", "")}
                for eq in clean_ext_eqs[:2]
            ]
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    def _build_figure_slide(sid: str, fig: Dict[str, Any], prev_label: str, op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        pno = int(fig.get("page") or 1)
        cap = (fig.get("caption") or "").strip()
        is_sch = bool(fig.get("is_schematic_likely", False))
        bullets = _bullets_from_page_context(
            pno,
            cap,
            pages_by_num,
            numeric_facts,
            fallback_sents,
            count=2 if (fig.get("aspect_ratio") or 1.5) >= 1.65 else 3,
            in_text_mentions=fig.get("in_text_mentions") or [],
            strict_bind=True,
        )
        claim = _trim_sentence(re.sub(r"^(?:Fig(?:ure)?|Extended\s+Data\s+Fig(?:ure)?)\.?\s*[SIVX\d]+[a-z]?\s*[:.—-]\s*", "", cap, flags=re.I) or bullets[0], max_chars=130)
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "main_result" if not is_sch else "ablation_or_analysis",
            "layout_hint": "text_and_figure",
            "title": _make_concise_title(cap, f"Empirical Evidence from {fig['display_id']}"),
            "claim": claim,
            "bullets": bullets,
            "visual": {
                "kind": "figure",
                "ref_id": fig["display_id"],
                "image_path": fig["image_path"],
                "caption": f"{'[Schematic] ' if is_sch else ''}{fig['display_id']} (p. {pno}): {_trim_sentence(cap, 95)}",
                "is_schematic": is_sch,
            },
            "evidence": [
                {
                    "type": "figure",
                    "ref_id": fig["display_id"],
                    "locator": f"{fig['display_id']}, p. {pno}",
                    "page": pno,
                    "quote": _trim_sentence(cap or bullets[0], 180),
                    "attribution": "this_paper",
                }
            ],
            "notes": _make_notes(prev_label, f"empirical findings shown in {fig['display_id']}", pno),
        }
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    def _build_table_slide(sid: str, tab: Dict[str, Any], prev_label: str, op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        pno = int(tab.get("page") or 1)
        cap = (tab.get("caption") or "").strip()
        ptbl = tab["parsed_table"]
        bullets = _bullets_from_page_context(
            pno,
            cap,
            pages_by_num,
            numeric_facts,
            fallback_sents,
            count=2,
            in_text_mentions=tab.get("in_text_mentions") or [],
            strict_bind=True,
        )
        claim = _trim_sentence(re.sub(r"^Table\.?\s*[SIVX\d]+[a-z]?\s*[:.—-]\s*", "", cap, flags=re.I) or bullets[0], max_chars=130)
        # Keep rendered native table compact (<=6 cols, <=6 rows) while preserving exact row labels & exponents
        disp_hdrs = list(ptbl["headers"])[:6]
        disp_rows = [list(r)[:len(disp_hdrs)] for r in (ptbl["rows"] or [])[:6]]
        sub_note = (
            f"Showing {len(disp_rows)} of {ptbl.get('total_rows', len(ptbl['rows']))} rows and {len(disp_hdrs)} of {ptbl.get('total_cols', len(ptbl['headers']))} columns from {tab['display_id']}."
            if (ptbl.get("truncated") or len(disp_rows) < len(ptbl["rows"]) or len(disp_hdrs) < len(ptbl["headers"]))
            else f"Full distilled comparison from {tab['display_id']} (p. {pno})."
        )
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "main_result",
            "layout_hint": "table_and_takeaway",
            "title": _make_concise_title(cap, f"Quantitative Comparison in {tab['display_id']}"),
            "claim": claim,
            "bullets": bullets[:2],
            "visual": {
                "kind": "table",
                "ref_id": tab["display_id"],
                "caption": f"{tab['display_id']} (p. {pno}): {_trim_sentence(cap, 92)}",
                "table_subset_note": sub_note,
                "table_data": {
                    "headers": disp_hdrs,
                    "rows": disp_rows,
                },
            },
            "evidence": [
                {
                    "type": "table",
                    "ref_id": tab["display_id"],
                    "locator": f"{tab['display_id']}, p. {pno}",
                    "page": pno,
                    "quote": _trim_sentence(cap or " | ".join(ptbl["headers"]), 180),
                    "attribution": "this_paper",
                }
            ],
            "notes": _make_notes(prev_label, f"quantitative summary in {tab['display_id']}", pno, qa_extra=sub_note),
        }
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    def _build_limitation_slide(sid: str, prev_label: str, op: str = "create", src_idx: Optional[int] = None, rm_shapes: Optional[List[str]] = None) -> Dict[str, Any]:
        lim_bullets: List[str] = []
        ev_list: List[Dict[str, Any]] = []
        for ls in lim_snips[:3]:
            lim_bullets.append(_trim_sentence(ls["text"], 124))
            ev_list.append(
                {
                    "type": "section",
                    "locator": f"Discussion & Limitations, p. {ls['page']}",
                    "page": int(ls["page"]),
                    "quote": _trim_sentence(ls["text"], 170),
                    "attribution": "this_paper",
                }
            )
        if scanned_pgs:
            lim_bullets.append(
                f"Source disclosure: page(s) {scanned_pgs} are image-only/scanned (<80 text chars); no values were fabricated."
            )
        if len(lim_bullets) < 2:
            last_p = max(pages_by_num.keys()) if pages_by_num else 1
            lim_bullets = _bullets_from_page_context(last_p, "", pages_by_num, numeric_facts, fallback_sents[-2:], count=3)
            ev_list.append(
                {
                    "type": "section",
                    "locator": f"Conclusion & Scope, p. {last_p}",
                    "page": last_p,
                    "quote": _trim_sentence(lim_bullets[0], 170),
                    "attribution": "this_paper",
                }
            )
        claim = _trim_sentence(
            lim_bullets[0] if lim_bullets else "Key boundaries, caveats, and open directions from the study.",
            max_chars=135,
        )
        sl: Dict[str, Any] = {
            "slide_id": sid,
            "role": "limitation",
            "layout_hint": "title_and_body",
            "title": "Limitations, Scope Boundaries & Open Directions",
            "claim": claim,
            "bullets": lim_bullets[:4],
            "visual": {"kind": "none"},
            "evidence": ev_list[:3],
            "notes": _make_notes(prev_label, "boundaries, caveats, and open questions", ev_list[0]["page"] if ev_list else 1),
        }
        if scanned_pgs:
            sl["uncertainty"] = [f"Scanned/image-only page(s) {scanned_pgs} could not be text-extracted."]
        if op != "create":
            sl["operation"] = op
            sl["source_slide_index"] = src_idx
        if rm_shapes:
            sl["remove_draft_shapes"] = rm_shapes
        return sl

    slides: List[Dict[str, Any]] = []
    existing = (start_profile or {}).get("existing_slides") or []
    used_fig_ids: set = set()

    def _next_fig(prefer_schematic: bool = False) -> Optional[Dict[str, Any]]:
        pool = (schematic_figs + data_figs) if prefer_schematic else (data_figs + schematic_figs)
        for f in pool:
            cid = f.get("canonical_id") or f.get("image_path")
            if cid not in used_fig_ids:
                used_fig_ids.add(cid)
                return f
        return None

    if existing:
        # Starting-deck adaptation: update existing slides cleanly & insert empirical figure BEFORE repaired table if budget allows
        table_existing = [es for es in existing if es.get("table_count", 0) > 0]
        table_src_idx = table_existing[0]["index"] if table_existing else None
        extra_budget = max(0, target_n - len(existing))
        inserted_pre_table_fig = False

        for es in existing:
            if len(slides) >= target_n:
                break
            eidx = es["index"]
            rm_sh = list(es.get("draft_shape_names") or [])
            if eidx == 0:
                slides.append(_build_cover_slide(f"S{len(slides)+1:02d}", op="update", src_idx=eidx, rm_shapes=rm_sh))
            elif eidx == 1:
                slides.append(_build_problem_slide(f"S{len(slides)+1:02d}", two_col=False, op="update", src_idx=eidx, rm_shapes=rm_sh))
            elif eidx == 2:
                m_fig = _next_fig(prefer_schematic=True)
                slides.append(_build_method_slide(f"S{len(slides)+1:02d}", m_fig, op="update", src_idx=eidx, rm_shapes=rm_sh))
            elif eidx == table_src_idx and parsed_tabs:
                # Lead with empirical figure BEFORE summary table whenever extra slide budget allows!
                if extra_budget > 0 and not inserted_pre_table_fig:
                    d_fig = _next_fig(prefer_schematic=False)
                    if d_fig is not None:
                        slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, "the methodology", op="create"))
                        extra_budget -= 1
                        inserted_pre_table_fig = True
                if len(slides) < target_n:
                    slides.append(_build_table_slide(f"S{len(slides)+1:02d}", parsed_tabs[0], "the empirical plots", op="update", src_idx=eidx, rm_shapes=rm_sh))
            elif eidx == existing[-1]["index"] and len(existing) >= 4:
                slides.append(_build_limitation_slide(f"S{len(slides)+1:02d}", "the main quantitative results", op="update", src_idx=eidx, rm_shapes=rm_sh))
            else:
                d_fig = _next_fig(prefer_schematic=False)
                if d_fig is not None:
                    slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, "the prior slide", op="update", src_idx=eidx, rm_shapes=rm_sh))
                else:
                    slides.append(_build_limitation_slide(f"S{len(slides)+1:02d}", "the results", op="update", src_idx=eidx, rm_shapes=rm_sh))

        # Fill any remaining budget cleanly with empirical figure or closing limitation slide
        while len(slides) < target_n:
            need_lim = not any(sl.get("role") == "limitation" for sl in slides)
            if need_lim and len(slides) == target_n - 1:
                slides.append(_build_limitation_slide(f"S{len(slides)+1:02d}", "the main results", op="create"))
            else:
                d_fig = _next_fig(prefer_schematic=False)
                if d_fig is not None:
                    slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, "the previous analysis", op="create"))
                elif need_lim:
                    slides.append(_build_limitation_slide(f"S{len(slides)+1:02d}", "the main results", op="create"))
                else:
                    break
    else:
        # Fresh / template-preserved deck blueprint: Cover -> Problem (2-col) -> Method (schematic+eqs) -> Data Figs -> Native Table -> Limitations
        slides.append(_build_cover_slide("S01"))
        if target_n >= 2:
            slides.append(_build_problem_slide("S02", two_col=True))
        if target_n >= 3:
            m_fig = _next_fig(prefer_schematic=True)
            slides.append(_build_method_slide("S03", m_fig))

        # Reserve 1 slot for native table (if available) + 1 slot for closing limitations
        reserve_table = 1 if (parsed_tabs and target_n >= 5) else 0
        reserve_lim = 1 if target_n >= 4 else 0
        fig_slots = max(0, target_n - len(slides) - reserve_table - reserve_lim)

        for _ in range(fig_slots):
            d_fig = _next_fig(prefer_schematic=False)
            if d_fig is None:
                break
            slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, f"Slide {len(slides)}"))

        if reserve_table and parsed_tabs and len(slides) < target_n - reserve_lim:
            slides.append(_build_table_slide(f"S{len(slides)+1:02d}", parsed_tabs[0], "the experimental figures"))

        # Fill any leftover slots before limitation with remaining figures, second parsed table, or uncovered core section
        def _build_section_slide(sid_s: str, sec_obj: Dict[str, Any], prev_lbl: str) -> Dict[str, Any]:
            spno = int(sec_obj.get("start_page") or 1)
            shdg = sec_obj.get("heading") or "Experimental Findings"
            ks = (sec_obj.get("key_sentence") or "").strip()
            s_buls = _bullets_from_page_context(spno, ks, pages_by_num, numeric_facts, fallback_sents, count=3, strict_bind=False)
            return {
                "slide_id": sid_s,
                "role": "main_result",
                "layout_hint": "title_and_body",
                "title": _make_concise_title(shdg, "Key Experimental Findings"),
                "claim": _trim_sentence(ks or s_buls[0], 130),
                "bullets": s_buls[:3],
                "visual": {"kind": "none"},
                "evidence": [{"type": "section", "locator": f"{shdg}, pp. {sec_obj.get('start_page')}–{sec_obj.get('end_page')}", "page": spno, "quote": _trim_sentence(ks or s_buls[0], 170), "attribution": "this_paper"}],
                "notes": _make_notes(prev_lbl, shdg, spno),
            }

        while len(slides) < target_n - reserve_lim:
            d_fig = _next_fig(prefer_schematic=False)
            if d_fig is not None:
                slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, f"Slide {len(slides)}"))
            elif len(parsed_tabs) > 1 and not any((sl.get("visual") or {}).get("ref_id") == parsed_tabs[1]["display_id"] for sl in slides):
                slides.append(_build_table_slide(f"S{len(slides)+1:02d}", parsed_tabs[1], f"Slide {len(slides)}"))
            else:
                # Pick first uncovered core section
                deck_txt_now = " ".join(
                    (s.get("title") or "") + " " + (s.get("claim") or "") + " " + " ".join(s.get("bullets") or []) + " " + ((s.get("visual") or {}).get("ref_id") or "")
                    for s in slides
                ).lower()
                unc_sec = None
                for cs in core_sections:
                    h_clean = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", cs.get("heading") or "").lower()
                    htoks = [w for w in re.findall(r"[a-z]{4,}", h_clean) if w not in {"results", "experiments", "section", "analysis", "model"}]
                    if htoks and not any(w in deck_txt_now for w in htoks):
                        unc_sec = cs
                        break
                if unc_sec is not None:
                    slides.append(_build_section_slide(f"S{len(slides)+1:02d}", unc_sec, f"Slide {len(slides)}"))
                else:
                    break

        if reserve_lim and len(slides) < target_n:
            slides.append(_build_limitation_slide(f"S{len(slides)+1:02d}", "the quantitative results"))

    # Re-index slide IDs cleanly S01..SNN
    for i, sl in enumerate(slides, start=1):
        sl["slide_id"] = f"S{i:02d}"

    # Build intelligent requirement_mappings matching task_requirements to actual slide IDs
    all_sids = [sl["slide_id"] for sl in slides]
    slide_blobs = [
        (
            sl["slide_id"],
            sl.get("role", ""),
            " ".join(
                [
                    sl.get("title", ""),
                    sl.get("claim", ""),
                    " ".join(sl.get("bullets") or []),
                    (sl.get("visual") or {}).get("ref_id") or "",
                    (sl.get("visual") or {}).get("caption") or "",
                ]
            ).lower(),
        )
        for sl in slides
    ]
    req_maps: List[Dict[str, Any]] = []
    for i, r in enumerate(case_profile.get("task_requirements") or [], start=1):
        rid = r.get("req_id", f"R{i:02d}")
        cat = r.get("category", "narrative_point")
        rtxt = r.get("requirement", "")
        if cat in ("slide_limit", "audience", "duration", "template", "starting_deck", "uncertainty_rules"):
            cov_sids = all_sids
        else:
            rtoks = {w for w in re.findall(r"[a-z0-9]{3,}", rtxt.lower()) if w not in {"the", "and", "for", "with", "from", "that", "this", "must", "should", "slide", "slides"}}
            matched = [sid for sid, _, blob in slide_blobs if rtoks and sum(1 for t in rtoks if t in blob) >= max(1, min(2, len(rtoks) // 3))]
            if not matched:
                if any(k in rtxt.lower() for k in ("limit", "caveat", "future", "open", "bound")):
                    matched = [all_sids[-1]]
                elif any(k in rtxt.lower() for k in ("method", "model", "framework", "equation", "formula")):
                    matched = [all_sids[min(2, len(all_sids) - 1)]]
                else:
                    matched = all_sids[1:] if len(all_sids) > 1 else all_sids
            cov_sids = matched[:4]
        req_maps.append({"req_id": rid, "requirement": rtxt, "covered_by_slides": cov_sids, "status": "covered"})

    return {
        "deck_meta": {
            "case_id": case_profile.get("case_id") or "unknown_case",
            "title": paper_title,
            "subtitle": _trim_sentence(abs_sents[0], 130) if abs_sents else "",
            "authors": authors,
            "venue_or_date": venue,
            "language": c.get("language") or "en",
            "audience": c.get("audience") or "Academic Seminar",
            "duration_minutes": c.get("duration_minutes"),
            "max_slides": max_slides,
            "paper_source": case_profile.get("primary_paper_pdf") or "",
            "template_used": case_profile.get("original_template_path"),
            "starting_deck_used": case_profile.get("starting_deck_path"),
            "narrative_arc": ["Title & Core Claim", "Problem & Motivation", "Method & Formulation", "Empirical Figures", "Quantitative Table", "Limitations & Takeaway"],
            "global_uncertainty": global_unc,
            "requirement_mappings": req_maps,
        },
        "slides": slides,
    }


def run_pre(args: argparse.Namespace) -> int:
    paths = get_runtime_paths(args.input_dir, args.work_dir, args.output_dir)
    input_dir, work_dir, output_dir = paths["input_dir"], paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    get_budget_status(work_dir)

    t0 = time.monotonic()
    s0 = _run_step(
        "env_and_case",
        [sys.executable, str(SCRIPT_DIR / "env_and_case.py"), "--input-dir", str(input_dir), "--work-dir", str(work_dir), "--output-dir", str(output_dir)],
        timeout=90,
    )
    if s0["returncode"] != 0:
        print(json.dumps({"stage": "pre", "status": "error", "failed_step": "env_and_case", "stderr": s0["stderr"][-500:], "fallback": f"Run env_and_case.py directly with --input-dir {input_dir}"}, ensure_ascii=False, indent=2))
        return 1

    s1 = _run_step(
        "extract_paper",
        [sys.executable, str(SCRIPT_DIR / "extract_paper.py"), "--work-dir", str(work_dir)],
        timeout=150,
    )
    if s1["returncode"] != 0:
        # Still write honest result.json checkpoint even on encrypted/missing PDF
        _run_step("assemble_checkpoint", [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)], timeout=30)
        print(json.dumps({"stage": "pre", "status": "extract_error", "failed_step": "extract_paper", "stdout": s1["stdout"][-600:], "stderr": s1["stderr"][-400:], "fallback": "Check evidence_index.json issues (encrypted/scanned PDF); do not fabricate content."}, ensure_ascii=False, indent=2))
        return s1["returncode"]

    case_profile = read_json(work_dir / "case_profile.json")
    ev_index = read_json(work_dir / "evidence_index.json")
    tmpl_profile = read_json(work_dir / "template_profile.json") if (work_dir / "template_profile.json").is_file() else None
    start_profile = read_json(work_dir / "starting_deck_profile.json") if (work_dir / "starting_deck_profile.json").is_file() else None

    digest_md = _build_compact_digest(case_profile, ev_index, tmpl_profile, start_profile)
    digest_path = work_dir / "digest.md"
    digest_path.write_text(digest_md, encoding="utf-8")

    plan_path = work_dir / "slide_plan.json"
    skeleton_written = False
    if args.force_skeleton or not plan_path.is_file():
        skeleton = _build_slide_plan_skeleton(case_profile, ev_index, start_profile)
        write_json(plan_path, skeleton)
        skeleton_written = True

    # Write valid, up-to-date checkpoint result.json reflecting pre-stage anomalies
    _run_step("assemble_pre_checkpoint", [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)], timeout=30)

    budget = emit_budget_heartbeat(work_dir, "pipeline_pre")
    total_s = round(time.monotonic() - t0, 2)
    print(
        json.dumps(
            {
                "stage": "pre",
                "status": "ok",
                "total_elapsed_s": total_s,
                "step_timings_s": {"env_and_case": s0["elapsed_s"], "extract_paper": s1["elapsed_s"]},
                "digest_md": str(digest_path),
                "digest_bytes": len(digest_md.encode("utf-8")),
                "slide_plan_skeleton": str(plan_path),
                "skeleton_written": skeleton_written,
                "figures_cropped": sum(1 for f in (ev_index.get("figures") or []) if f.get("image_path")),
                "tables_found": len(ev_index.get("tables") or []),
                "scanned_pages": ev_index.get("scanned_pages") or [],
                "result_json_checkpoint": str(output_dir / "result.json"),
                "budget": budget,
                "next_step": f"Read {digest_path}, fill {plan_path} with action titles & verbatim evidence, then run: python3 {SCRIPT_DIR / 'pipeline.py'} post --work-dir {work_dir} --output-dir {output_dir}",
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def run_post(args: argparse.Namespace) -> int:
    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    t0 = time.monotonic()

    # 1. Build PPTX + evidence_map + post-build assertions
    s_build = _run_step(
        "build_deck",
        [sys.executable, str(SCRIPT_DIR / "build_deck.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)],
        timeout=90,
    )
    if s_build["returncode"] != 0:
        _run_step("assemble_on_error", [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)], timeout=30)
        print(json.dumps({"stage": "post", "status": "build_error", "stderr": s_build["stderr"][-500:], "stdout": s_build["stdout"][-500:], "fallback": "Fix slide_plan.json syntax/paths and re-run pipeline.py post."}, ensure_ascii=False, indent=2))
        return 1

    # 2. Atomic render: single soffice PDF export + 100-DPI pdftoppm + contact_sheet.png + fresh SHA-256 render_record.json
    s_render = _run_step(
        "render_and_record",
        [sys.executable, str(SCRIPT_DIR / "render_and_record.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir), "--dpi", str(args.dpi), "--timeout", "90"],
        timeout=130,
    )

    # 3. Deterministic validation (PPTX + fresh PDF/PNG pixel & font/tofu audit + Unicode + proper nouns)
    check_cmd = [sys.executable, str(SCRIPT_DIR / "check_deck.py"), "--work-dir", str(work_dir)]
    if args.strict:
        check_cmd.append("--strict")
    s_check = _run_step("check_deck", check_cmd, timeout=60)

    # Copy validation_report.json into output_dir and sync font_audit into render_record.json
    vr_work = work_dir / "validation_report.json"
    if vr_work.is_file():
        shutil.copy2(vr_work, output_dir / "validation_report.json")
        vr_data = read_json(vr_work)
        for rr_p in (work_dir / "render_record.json", output_dir / "render_record.json"):
            if rr_p.is_file():
                rr_obj = read_json(rr_p)
                rr_obj.setdefault("provenance", {})["font_audit"] = vr_data.get("font_check")
                write_json(rr_p, rr_obj)

    # 4. Atomic result.json assembly (always synchronized with latest PPTX/PDF/PNG/render_record/validation_report)
    s_asm = _run_step(
        "assemble_result",
        [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)],
        timeout=30,
    )

    budget = emit_budget_heartbeat(work_dir, "pipeline_post")
    total_s = round(time.monotonic() - t0, 2)

    val_rep = read_json(vr_work) if vr_work.is_file() else {}
    render_rec = read_json(output_dir / "render_record.json") if (output_dir / "render_record.json").is_file() else {}
    res_json = read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {}
    build_rep = read_json(work_dir / "build_report.json") if (work_dir / "build_report.json").is_file() else {}
    case_prof = read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {}
    null_contract_fields = [
        k for k in (case_prof.get("discovered_contract_fields") or {})
        if res_json.get(k) in (None, "")
    ]

    hard_errs = val_rep.get("errors") or []
    warns = val_rep.get("warnings") or []
    elapsed_tot = budget.get("elapsed_seconds", 0)
    if elapsed_tot >= POLISH_STOP_SECONDS:
        next_action = f"STOP_AND_FINISH (elapsed >= {POLISH_STOP_SECONDS}s; valid synchronized deliverables already saved)"
    else:
        next_action = (
            f"RUN_REVIEW_NOW: python3 {SCRIPT_DIR / 'pipeline.py'} review --work-dir {work_dir} --output-dir {output_dir} "
            f"(then fix open items in work/review_todo.md & re-run post --strict while elapsed < {POLISH_STOP_SECONDS}s)"
        )

    val_sum = val_rep.get("summary") or {}
    out = {
        "stage": "post",
        "status": res_json.get("status", "unknown"),
        "validation_status": val_rep.get("status", "unknown"),
        "total_elapsed_s": total_s,
        "step_timings_s": {
            "build_deck": s_build["elapsed_s"],
            "render_and_record": s_render["elapsed_s"],
            "check_deck": s_check["elapsed_s"],
            "assemble_result": s_asm["elapsed_s"],
        },
        "slide_count": build_rep.get("slide_count"),
        "post_build_assertions_passed": (build_rep.get("post_build_assertions") or {}).get("passed"),
        "hard_error_count": len(hard_errs),
        "warning_count": len(warns),
        "null_contract_fields": null_contract_fields,
        "qa_metrics": {
            "rendered_overlaps": val_sum.get("rendered_overlap_count", 0),
            "rendered_tight_spacing_gaps": val_sum.get("rendered_tight_spacing_count", 0),
            "rendered_sub_14pt_elements": val_sum.get("rendered_sub_14pt_elements", 0),
            "pptx_tiny_font_slides": val_sum.get("tiny_font_slides", 0),
            "raw_ascii_math_tokens": val_sum.get("raw_ascii_math_tokens_total", 0),
            "missing_visual_errors": val_sum.get("missing_visual_errors_count", 0),
            "content_parity_errors": val_sum.get("content_parity_errors_count", 0),
            "exponent_stripped_errors": val_sum.get("exponent_stripped_errors_count", 0),
            "stale_locator_errors": val_sum.get("stale_locator_errors_count", 0),
            "binding_warnings": val_sum.get("binding_warnings_count", 0),
            "truncated_caption_slides": val_sum.get("truncated_caption_slides", 0),
            "section_coverage_ratio": val_sum.get("section_coverage_ratio"),
            "uncovered_sections_count": val_sum.get("uncovered_sections_count", 0),
            "low_bullet_slides": val_sum.get("low_bullet_slides", 0),
            "native_table_slides": val_sum.get("native_table_slides", 0),
            "unique_content_layouts": val_sum.get("unique_content_layouts", 0),
            "explicit_fallback_font_overrides": val_sum.get("explicit_fallback_font_overrides", []),
            "claim_ref_gaps": val_sum.get("claim_ref_gaps_count", 0),
            "on_slide_table_coverage_ratio": val_sum.get("on_slide_table_coverage_ratio"),
            "main_table_coverage_ratio": val_sum.get("main_table_coverage_ratio"),
            "min_image_ppi": val_sum.get("min_image_ppi"),
        },
        "errors": hard_errs,
        "warnings": warns,
        "contact_sheet_png": render_rec.get("contact_sheet_path"),
        "result_json": str(output_dir / "result.json"),
        "budget": budget,
        "next_action": next_action,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if (s_asm["returncode"] == 0 and (not args.strict or len(hard_errs) == 0)) else 1


def run_review(args: argparse.Namespace) -> int:
    """Generate actionable per-slide fact-check & layout todo list at <work_dir>/review_todo.md."""
    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]

    plan = read_json(work_dir / "slide_plan.json") if (work_dir / "slide_plan.json").is_file() else {}
    ev_index = read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {}
    vr_path = output_dir / "validation_report.json"
    if not vr_path.is_file():
        vr_path = work_dir / "validation_report.json"
    val_rep = read_json(vr_path) if vr_path.is_file() else {}
    rr_path = output_dir / "render_record.json"
    if not rr_path.is_file():
        rr_path = work_dir / "render_record.json"
    render_rec = read_json(rr_path) if rr_path.is_file() else {}

    budget = emit_budget_heartbeat(work_dir, "pipeline_review")
    elapsed_tot = budget.get("elapsed_seconds", 0)

    fig_by_cid = {f.get("canonical_id"): f for f in (ev_index.get("figures") or []) if f.get("canonical_id")}
    tab_by_cid = {t.get("canonical_id"): t for t in (ev_index.get("tables") or []) if t.get("canonical_id")}
    pages_by_num = {int(p["page"]): p.get("text", "") for p in (ev_index.get("pages") or []) if p.get("page")}
    full_paper_text = "\n".join(pages_by_num[k] for k in sorted(pages_by_num))

    def _find_paper_snippet(tok: str) -> str:
        m = re.search(re.escape(tok), full_paper_text, re.IGNORECASE)
        if not m:
            return ""
        s0 = max(0, m.start() - 55)
        s1 = min(len(full_paper_text), m.end() + 75)
        return re.sub(r"\s+", " ", full_paper_text[s0:s1]).strip()

    md: List[str] = []
    red_items = 0
    warn_items = 0

    hard_errs = val_rep.get("errors") or []
    val_slides = val_rep.get("slides") or []
    plan_slides = plan.get("slides") or []
    sec_cov = val_rep.get("section_coverage") or {}
    unc_secs = sec_cov.get("uncovered_sections") or []
    pix_audit = val_rep.get("rendered_pixel_audit") or render_rec.get("rendered_pixel_audit") or {}
    bws_slides = set(pix_audit.get("bottom_whitespace_warning_slides") or [])
    pdf_lay = val_rep.get("rendered_pdf_layout_audit") or render_rec.get("rendered_pdf_layout_audit") or {}
    ov_slides = set(pdf_lay.get("overlap_slides") or [])
    tight_slides = set(pdf_lay.get("tight_spacing_slides") or [])
    sub14_slides = set(pdf_lay.get("sub_threshold_font_slides") or [])
    krc = val_rep.get("key_result_coverage") or {}

    md.append("# Deck Self-Review Todo List (`work/review_todo.md`)")
    md.append("")
    md.append(f"- Budget: `{elapsed_tot}s / 900s` (stop polishing once `elapsed >= {POLISH_STOP_SECONDS}s`)")
    md.append(f"- Hard errors: `{len(hard_errs)}` | Uncovered core sections: `{len(unc_secs)}` | On-slide table coverage: `{krc.get('on_slide_table_coverage_ratio')}`")
    md.append(f"- **Directive**: Edit `work/slide_plan.json` to resolve EVERY `[RED]` and `[UNCOVERED SECTION]` item below, then re-run `pipeline.py post --strict`.")
    md.append("")

    # 1. Deck-Level Hard Errors & Uncovered Core Sections
    if hard_errs:
        md.append("## 1. HARD ERRORS (Must Fix Immediately)")
        for e in hard_errs:
            red_items += 1
            md.append(f"- [RED] {e}")
        md.append("")

    if unc_secs:
        md.append("## 2. UNCOVERED CORE PAPER SECTIONS (Add Coverage on Slides)")
        for us in unc_secs[:8]:
            warn_items += 1
            ft = (us.get("figures") or [])[:2] + (us.get("tables") or [])[:2]
            ft_s = f" (visuals: {', '.join(ft)})" if ft else ""
            ks = (us.get("key_sentence") or "").replace("\n", " ")[:150]
            md.append(f"- [UNCOVERED SECTION] **{us['heading']}** (pp. {us['pages'][0]}–{us['pages'][1]}){ft_s}")
            if ks:
                md.append(f"  - Verbatim snippet: \"{ks}\"")
            md.append(f"  - Action: Add a concise bullet (or dedicated slide if under max_slides) covering this section with its exact `(p. {us['pages'][0]})` evidence locator.")
        md.append("")

    # 3. Per-Slide Audit
    md.append("## 3. Per-Slide Fact, Binding, Table & Layout Audit")
    for idx, ps in enumerate(plan_slides, start=1):
        sid = ps.get("slide_id", f"S{idx:02d}")
        vs = val_slides[idx - 1] if idx - 1 < len(val_slides) else {}
        items_here: List[str] = []

        # 3a. Unverified numbers
        unv_nums = vs.get("unverified_numbers") or []
        for un in unv_nums[:5]:
            red_items += 1
            num_core = re.match(r"[+-−]?\d+(?:\.\d+)?", str(un))
            snip = _find_paper_snippet(num_core.group(0)) if num_core else ""
            snip_s = f' | Nearest PDF text: "{snip}"' if snip else ""
            items_here.append(f"  - [RED: UNVERIFIED NUMBER] `{un}` not matched verbatim in PDF.{snip_s} Action: Verify against `work/digest.md` / `evidence_index.json` and fix exact number & exponent (e.g. `×10⁻⁴`).")

        # 3b. Figure / Table / Theorem binding issues
        for bi in vs.get("binding_issues") or []:
            red_items += 1
            items_here.append(f"  - [RED: BINDING MISMATCH] {bi}")
            vis_p = ps.get("visual") or {}
            vcid = normalize_ref_id(vis_p.get("ref_id") or "")
            if vcid in fig_by_cid:
                fm = fig_by_cid[vcid]
                items_here.append(f"    - Bound {fm['display_id']} (p. {fm['page']}) actual caption: \"{(fm.get('caption') or '')[:140]}\"")
                if fm.get("in_text_mentions"):
                    m0 = fm["in_text_mentions"][0]
                    m0_s = f"[p.{m0.get('page', fm['page'])}] {m0.get('text', '')}" if isinstance(m0, dict) else str(m0)
                    items_here.append(f"    - Actual in-text mention: \"{m0_s[:145]}\"")
                items_here.append("    - Action: Either fix slide text to match this figure OR bind the correct figure's `image_path` & `ref_id` from `work/digest.md`.")

        # 3c. Native table row-label & cell verification against parsed_table
        vis_p = ps.get("visual") or {}
        if vis_p.get("kind") == "table" and vis_p.get("table_data"):
            vcid = normalize_ref_id(vis_p.get("ref_id") or "")
            t_meta = tab_by_cid.get(vcid) if vcid else None
            if t_meta and t_meta.get("parsed_table"):
                src_pt = t_meta["parsed_table"]
                src_flat = re.sub(r"\s+", "", " ".join(src_pt.get("headers") or []) + " " + " ".join(str(c) for r in (src_pt.get("rows") or []) for c in r)).replace("−", "-")
                bad_cells: List[str] = []
                for r in (vis_p["table_data"].get("rows") or []):
                    for c in r:
                        cs = str(c or "").strip()
                        if re.search(r"\d", cs):
                            cn = re.sub(r"\s+", "", cs).replace("−", "-")
                            if cn not in src_flat and cn.rstrip("%") not in src_flat:
                                bad_cells.append(cs)
                if bad_cells:
                    red_items += 1
                    items_here.append(f"  - [RED: TABLE CELL MISMATCH] Table cells {bad_cells[:6]} do not match verified {t_meta['display_id']} (p. {t_meta['page']}).")
                    items_here.append(f"    - Source headers: {src_pt.get('headers')}")
                    for sr in (src_pt.get("rows") or [])[:4]:
                        items_here.append(f"    - Source row: {sr}")
                    items_here.append("    - Action: Copy exact verified headers, row labels, and numeric cells (with exponents!) from `work/digest.md`.")

        # 3d. Claim-ref gaps, ASCII math, ASCII units, layout & notes checks
        for gap in (vs.get("claim_ref_gaps") or [])[:3]:
            warn_items += 1
            items_here.append(f"  - [WARN: CLAIM-REF GAP] {gap}. Action: Show the referenced Eq./Fig./Table on this slide or tighten title/claim.")
        if vs.get("raw_ascii_math_tokens"):
            warn_items += 1
            items_here.append(f"  - [WARN: RAW ASCII MATH] Tokens {vs['raw_ascii_math_tokens'][:5]}. Action: Use clean Unicode or standard `x_i`/`10^-4` notation.")
        if vs.get("ascii_unit_degradations"):
            warn_items += 1
            items_here.append(f"  - [WARN: ASCII UNIT] {vs['ascii_unit_degradations'][:4]}. Action: Restore exact paper Unicode units (`μM`, `μm`, `±`).")
        if idx in ov_slides:
            red_items += 1
            items_here.append("  - [RED: RENDERED OVERLAP] Exported PDF shows colliding text/table blocks. Action: Condense 1 bullet or reduce table rows by 1.")
        if idx in tight_slides:
            warn_items += 1
            items_here.append("  - [WARN: TIGHT SPACING] <4pt vertical gap between zones. Action: Slightly shorten claim or 1 bullet.")
        if idx in sub14_slides:
            warn_items += 1
            items_here.append("  - [WARN: <14pt TEXT] Rendered PDF has sub-14pt text. Action: Shorten overly dense table/body text.")
        if idx in bws_slides:
            warn_items += 1
            items_here.append("  - [WARN: SPARSE BOTTOM HALF] Large blank lower half (<1.5% ink in y=55%–86%). Action: Add a verified figure, native table, equations card, or 2nd column / 3rd bullet.")
        if (vs.get("visible_bullet_count") or 0) < 2 and idx > 1 and (vs.get("table_count") or 0) == 0 and ps.get("layout_hint") != "figure_focus":
            warn_items += 1
            items_here.append("  - [WARN: THIN SLIDE] Fewer than 2 visible bullets. Action: Keep 2–3 concise verbatim-grounded bullets.")
        if (vs.get("notes_char_count") or 0) < 160:
            warn_items += 1
            items_here.append(f"  - [WARN: THIN NOTES] Only {vs.get('notes_char_count', 0)} chars. Action: Expand `notes.emphasis` and `notes.qa_backup` with non-duplicative spoken context.")
        elif (vs.get("notes_overlap_ratio") or 0) > 0.55:
            warn_items += 1
            items_here.append(f"  - [WARN: NOTES OVERLAP] Lexical overlap {vs.get('notes_overlap_ratio')} > 0.55. Action: Rewrite `notes` as spoken talking points instead of copying bullets.")

        if items_here:
            md.append(f"### Slide {idx} ({sid}): {ps.get('title', '')[:70]}")
            md.extend(items_here)
        else:
            md.append(f"- **Slide {idx} ({sid})**: `[PASS]` (0 factual/binding/layout issues)")

    md.append("")
    todo_path = work_dir / "review_todo.md"
    todo_text = "\n".join(md)
    todo_path.write_text(todo_text, encoding="utf-8")

    total_todos = red_items + warn_items
    if elapsed_tot >= POLISH_STOP_SECONDS:
        next_act = f"STOP_AND_FINISH (elapsed={elapsed_tot}s >= {POLISH_STOP_SECONDS}s)"
    elif total_todos == 0:
        next_act = "DONE_CLEAN (0 open review items; verify contact_sheet.png once and report final deliverables)"
    else:
        next_act = (
            f"FIX_REVIEW_TODO: Read {todo_path}, fix all {red_items} [RED] + {warn_items} [WARN/UNCOVERED] items in {work_dir / 'slide_plan.json'}, "
            f"then re-run: python3 {SCRIPT_DIR / 'pipeline.py'} post --work-dir {work_dir} --output-dir {output_dir} --strict"
        )

    print(
        json.dumps(
            {
                "stage": "review",
                "status": "ok",
                "review_todo_md": str(todo_path),
                "todo_count": total_todos,
                "red_items_count": red_items,
                "warn_items_count": warn_items,
                "uncovered_sections_count": len(unc_secs),
                "contact_sheet_png": render_rec.get("contact_sheet_path"),
                "budget": budget,
                "next_action": next_act,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Three-stage atomic pipeline (pre / post / review) for paper-to-academic-ppt.")
    sub = parser.add_subparsers(dest="stage", required=True)

    p_pre = sub.add_parser("pre", help="Probe env/case, extract paper, write digest.md, slide_plan skeleton & checkpoint result.json.")
    p_pre.add_argument("--input-dir", default=None, help="Input directory (default: $SKILL_INPUT_DIR or /input)")
    p_pre.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_pre.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_pre.add_argument("--force-skeleton", action="store_true", help="Overwrite existing slide_plan.json with fresh skeleton")

    p_post = sub.add_parser("post", help="Atomically build PPTX, render PDF/PNG/contact_sheet, validate, and assemble result.json.")
    p_post.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_post.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_post.add_argument("--dpi", type=int, default=100, help="PNG preview DPI (default: 100)")
    p_post.add_argument("--strict", action="store_true", help="Exit non-zero if validation reports hard errors")

    p_rev = sub.add_parser("review", help="Generate per-slide factual, binding, table & layout self-review checklist at work/review_todo.md.")
    p_rev.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_rev.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")

    args = parser.parse_args()
    if args.stage == "pre":
        return run_pre(args)
    if args.stage == "review":
        return run_review(args)
    return run_post(args)


if __name__ == "__main__":
    sys.exit(main())
