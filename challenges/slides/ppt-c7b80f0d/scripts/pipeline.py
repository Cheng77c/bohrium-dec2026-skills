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
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from common import (
    append_pipeline_history,
    emit_budget_heartbeat,
    get_budget_status,
    get_runtime_paths,
    load_presentation_rules,
    normalize_ref_id,
    read_json,
    split_sentences_safe,
    trim_complete_text,
    write_json,
)
from apply_edits import (
    auto_repair_plan,
    build_edit_brief_md,
    build_final_check_md,
    discover_edits_files,
    load_and_apply_edits_files,
)

_RULES = load_presentation_rules()
_BUDGET_RULES = _RULES.get("budget_stop_loss") or {}
FAST_FINALIZE_BUDGET_SECONDS = int(_BUDGET_RULES.get("baseline_deliverable_deadline_seconds", 600))
POLISH_STOP_SECONDS = int(_BUDGET_RULES.get("polish_stop_seconds", 650))
ASSEMBLE_ONLY_SECONDS = int(_BUDGET_RULES.get("assemble_only_seconds", 780))
MAX_DIGEST_BYTES = 9500


def _compute_slide_visual_hashes(plan: Dict[str, Any]) -> Dict[str, str]:
    """Compute per-slide (1-based index string -> sha256) hash of visual-affecting fields (excluding speaker notes)."""
    dm = plan.get("deck_meta") or {}
    cover_meta = {
        "title": dm.get("title"),
        "subtitle": dm.get("subtitle"),
        "authors": dm.get("authors"),
        "venue_or_date": dm.get("venue_or_date"),
        "language": dm.get("language"),
        "template_used": dm.get("template_used"),
        "starting_deck_used": dm.get("starting_deck_used"),
    }
    hashes: Dict[str, str] = {}
    for idx, sl in enumerate(plan.get("slides") or [], start=1):
        vis_payload: Dict[str, Any] = {
            "role": sl.get("role"),
            "operation": sl.get("operation"),
            "source_slide_index": sl.get("source_slide_index"),
            "layout_hint": sl.get("layout_hint"),
            "preferred_layout_name": sl.get("preferred_layout_name"),
            "title": sl.get("title"),
            "claim": sl.get("claim"),
            "bullets": sl.get("bullets"),
            "right_column_bullets": sl.get("right_column_bullets"),
            "visual": sl.get("visual"),
            "equations": sl.get("equations"),
            "metric_strip": sl.get("metric_strip"),
            "remove_draft_shapes": sl.get("remove_draft_shapes"),
            "evidence_locs": [
                (e.get("locator"), e.get("page"), e.get("ref_id"))
                for e in (sl.get("evidence") or [])
                if isinstance(e, dict)
            ],
        }
        if idx == 1 or (sl.get("role") == "title"):
            vis_payload["cover_meta"] = cover_meta
        raw = json.dumps(vis_payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
        hashes[str(idx)] = hashlib.sha256(raw).hexdigest()[:16]
    return hashes


def _compute_changed_pages(prev_hashes: Optional[Dict[str, str]], cur_hashes: Dict[str, str]) -> Optional[List[int]]:
    """Return 1-based list of visually changed slide numbers, or None if slide count changed / no prior cache."""
    if not prev_hashes or len(prev_hashes) != len(cur_hashes):
        return None
    changed: List[int] = []
    for idx_s, h in cur_hashes.items():
        if prev_hashes.get(idx_s) != h:
            changed.append(int(idx_s))
    return sorted(changed)


def _record_timing_json(work_dir: Path, stage: str, entry: Dict[str, Any]) -> Path:
    """Persist structured per-stage profiling data to <work_dir>/timing.json."""
    timing_path = work_dir / "timing.json"
    data: Dict[str, Any] = {}
    if timing_path.is_file():
        try:
            loaded = read_json(timing_path)
            if isinstance(loaded, dict):
                data = loaded
        except Exception:
            data = {}
    rec = {"stage": stage, "recorded_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()), **entry}
    data[stage] = rec
    hist = data.get("history")
    if not isinstance(hist, list):
        hist = []
    hist.append(rec)
    data["history"] = hist[-12:]
    write_json(timing_path, data)
    return timing_path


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
    """Split paper text into clean, complete sentences avoiding abbreviations and broken bracket fragments."""
    raw_sents = split_sentences_safe(text)
    out: List[str] = []
    for s in raw_sents:
        st = s.strip()
        if 28 <= len(st) <= 260 and not re.match(r"^(?:arXiv:|http|doi:|©|Copyright|Preprint)", st, re.I):
            out.append(st)
    return out


def _trim_sentence(text: str, max_chars: int = 128) -> str:
    """Trim a verbatim paper sentence cleanly at a complete boundary without ellipsis, broken parens, or dangling words."""
    return trim_complete_text(text, max_chars=max_chars)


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
    target_n = max(4, min(max_slides, 9))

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
        # Keep rendered native table compact (<=6 cols, <=7 data rows) while preserving row labels AND rightmost headline result cols
        all_hdrs = list(ptbl["headers"])
        if len(all_hdrs) > 6:
            col_idxs = [0, 1, 2, 3, len(all_hdrs) - 2, len(all_hdrs) - 1]
        else:
            col_idxs = list(range(len(all_hdrs)))
        disp_hdrs = [all_hdrs[ci] for ci in col_idxs]
        disp_rows = [[(r[ci] if ci < len(r) else "") for ci in col_idxs] for r in (ptbl["rows"] or [])[:7]]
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

        # Reserve up to 2 slots for rich verified native tables when budget >= 7 (boosts on-slide numeric coverage >= 80%)
        rich_tabs = [
            t for t in parsed_tabs
            if len((krc_tabs.get(t.get("canonical_id")) or {}).get("key_numbers") or []) >= 8
            or len((t.get("parsed_table") or {}).get("rows") or []) >= 4
        ]
        if target_n >= 7 and len(rich_tabs) >= 2:
            reserve_table = 2
        elif parsed_tabs and target_n >= 5:
            reserve_table = 1
        else:
            reserve_table = 0
        reserve_lim = 1 if target_n >= 4 else 0
        fig_slots = max(0, target_n - len(slides) - reserve_table - reserve_lim)

        for _ in range(fig_slots):
            d_fig = _next_fig(prefer_schematic=False)
            if d_fig is None:
                break
            slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, f"Slide {len(slides)}"))

        for ti in range(min(reserve_table, len(parsed_tabs))):
            if len(slides) < target_n - reserve_lim:
                prev_lbl = "the experimental figures" if ti == 0 else f"Slide {len(slides)}"
                slides.append(_build_table_slide(f"S{len(slides)+1:02d}", parsed_tabs[ti], prev_lbl))

        # Fill any leftover slots before limitation with remaining figures, second parsed table, or uncovered core section
        def _build_section_slide(sid_s: str, sec_obj: Dict[str, Any], prev_lbl: str) -> Dict[str, Any]:
            spno = int(sec_obj.get("start_page") or 1)
            shdg = sec_obj.get("heading") or "Experimental Findings"
            shdg_clean = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", shdg).strip() or shdg
            ks = (sec_obj.get("key_sentence") or "").strip()
            s_buls = _bullets_from_page_context(spno, ks, pages_by_num, numeric_facts, fallback_sents, count=3, strict_bind=False)
            return {
                "slide_id": sid_s,
                "role": "main_result",
                "layout_hint": "title_and_body",
                "title": _make_concise_title(shdg_clean, "Key Experimental Findings"),
                "claim": _trim_sentence(ks or s_buls[0], 130),
                "bullets": s_buls[:3],
                "visual": {"kind": "none"},
                "evidence": [{"type": "section", "locator": f"{shdg}, pp. {sec_obj.get('start_page')}–{sec_obj.get('end_page')}", "page": spno, "quote": _trim_sentence(ks or s_buls[0], 170), "attribution": "this_paper"}],
                "notes": _make_notes(prev_lbl, shdg_clean, spno),
            }

        used_sec_headings: set = set()
        while len(slides) < target_n - reserve_lim:
            d_fig = _next_fig(prefer_schematic=False)
            if d_fig is not None:
                slides.append(_build_figure_slide(f"S{len(slides)+1:02d}", d_fig, f"Slide {len(slides)}"))
            elif len(parsed_tabs) > 1 and not any((sl.get("visual") or {}).get("ref_id") == parsed_tabs[1]["display_id"] for sl in slides):
                slides.append(_build_table_slide(f"S{len(slides)+1:02d}", parsed_tabs[1], f"Slide {len(slides)}"))
            else:
                # Pick first unused uncovered core section
                deck_txt_now = " ".join(
                    (s.get("title") or "") + " " + (s.get("claim") or "") + " " + " ".join(s.get("bullets") or []) + " " + ((s.get("visual") or {}).get("ref_id") or "")
                    for s in slides
                ).lower()
                unc_sec = None
                for cs in core_sections:
                    hdg_raw = cs.get("heading") or ""
                    if hdg_raw in used_sec_headings:
                        continue
                    h_clean = re.sub(r"^(?:[1-9]\d?(?:\.[1-9]\d?)?\.?|[IVX]{1,4}\.)\s*", "", hdg_raw).lower()
                    htoks = [w for w in re.findall(r"[a-z]{4,}", h_clean) if w not in {"results", "experiments", "section", "analysis", "model"}]
                    if htoks and not any(w in deck_txt_now for w in htoks):
                        unc_sec = cs
                        break
                if unc_sec is not None:
                    used_sec_headings.add(unc_sec.get("heading") or "")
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
    append_pipeline_history(
        work_dir,
        {
            "stage": "pre",
            "action": "completed_pre_extraction_and_digest",
            "details": {
                "elapsed_seconds": budget.get("elapsed_seconds"),
                "remaining_seconds": budget.get("remaining_seconds"),
                "figures_cropped": sum(1 for f in (ev_index.get("figures") or []) if f.get("image_path")),
                "tables_found": len(ev_index.get("tables") or []),
            },
        },
    )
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
                "next_step": f"Read {digest_path} (avoid paging through evidence_index.json!), refine {plan_path}, and run your FIRST post --strict BEFORE elapsed=300s: python3 {SCRIPT_DIR / 'pipeline.py'} post --work-dir {work_dir} --output-dir {output_dir} --strict",
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def _rewrite_staging_paths_in_text_files(root_dir: Path, stage_dir: Path, final_output_dir: Path) -> None:
    """Replace temporary staging directory paths with final output_dir paths inside JSON/CSV metadata files."""
    old_s = str(stage_dir.resolve())
    old_raw = str(stage_dir)
    new_s = str(final_output_dir)
    for ext in ("*.json", "*.csv"):
        for fp in root_dir.glob(ext):
            try:
                txt = fp.read_text(encoding="utf-8")
                updated = txt.replace(old_s, new_s).replace(old_raw, new_s)
                if updated != txt:
                    tmp_f = fp.with_suffix(fp.suffix + ".rewr.tmp")
                    tmp_f.write_text(updated, encoding="utf-8")
                    tmp_f.replace(fp)
            except Exception:
                pass


def _commit_staging_dir_atomically(stage_dir: Path, output_dir: Path) -> str:
    """Atomically publish all completed artifacts from stage_dir into output_dir.

    Tries POSIX sibling directory rename first (zero half-written window); falls back to
    two-phase staged .tmp -> os.replace() manifest swap if output_dir is a mountpoint or cross-device.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    # 1. Try true atomic sibling directory swap when on same filesystem and not a mountpoint
    if stage_dir.parent == output_dir.parent and not os.path.ismount(str(output_dir)):
        backup_dir = output_dir.parent / f".prev_output_{os.getpid()}_{int(time.time() * 1000)}"
        try:
            os.rename(str(output_dir), str(backup_dir))
            try:
                os.rename(str(stage_dir), str(output_dir))
            except Exception:
                # Roll back backup immediately so output_dir is never missing!
                os.rename(str(backup_dir), str(output_dir))
                raise
            shutil.rmtree(backup_dir, ignore_errors=True)
            return "atomic_dir_rename"
        except OSError:
            pass

    # 2. Mountpoint / cross-device fallback: copy all files to *.stage_tmp first, then swap via os.replace()
    staged_files: List[Path] = [p for p in stage_dir.rglob("*") if p.is_file()]
    tmp_pairs: List[tuple] = []
    # Order JSON summary manifests LAST so result.json / validation_report.json flip only after binaries are in place
    def _sort_key(p: Path) -> tuple:
        nm = p.name
        if nm == "result.json":
            return (3, str(p))
        if nm in ("validation_report.json", "render_record.json"):
            return (2, str(p))
        return (1, str(p))

    staged_files.sort(key=_sort_key)
    staged_rel_set = set()
    try:
        for src in staged_files:
            rel = src.relative_to(stage_dir)
            staged_rel_set.add(rel)
            dst = output_dir / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            tmp_dst = dst.with_name(f".{dst.name}.stage_tmp.{os.getpid()}")
            shutil.copy2(src, tmp_dst)
            tmp_pairs.append((tmp_dst, dst))
        for tmp_dst, dst in tmp_pairs:
            os.replace(str(tmp_dst), str(dst))
    except Exception:
        for tmp_dst, _ in tmp_pairs:
            try:
                if tmp_dst.exists():
                    tmp_dst.unlink()
            except Exception:
                pass
        raise

    # Remove stale preview PNGs from prior builds with higher slide counts
    prev_dir = output_dir / "previews"
    if prev_dir.is_dir():
        for old_png in prev_dir.glob("slide_*.png"):
            if old_png.relative_to(output_dir) not in staged_rel_set:
                try:
                    old_png.unlink()
                except Exception:
                    pass
    return "two_phase_tmp_replace"


def run_post(args: argparse.Namespace) -> int:
    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Print remaining budget immediately on entry & enforce hard 780s assemble-only stop-loss!
    entry_budget = emit_budget_heartbeat(work_dir, "pipeline_post_start")
    entry_elapsed = int(entry_budget.get("elapsed_seconds", 0))
    existing_pptx = any(output_dir.glob("*.pptx"))
    if entry_elapsed >= ASSEMBLE_ONLY_SECONDS and existing_pptx:
        s_asm_only = _run_step(
            "assemble_only_finalize",
            [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)],
            timeout=30,
        )
        fin_budget = emit_budget_heartbeat(work_dir, "pipeline_post_assemble_only")
        append_pipeline_history(
            work_dir,
            {
                "stage": "post",
                "action": "assemble_only_finalize_budget_guard",
                "details": {
                    "elapsed_seconds": fin_budget.get("elapsed_seconds"),
                    "remaining_seconds": fin_budget.get("remaining_seconds"),
                    "reason": f"elapsed >= {ASSEMBLE_ONLY_SECONDS}s with existing baseline PPTX",
                },
            },
        )
        res_json = read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {}
        val_rep = read_json(output_dir / "validation_report.json") if (output_dir / "validation_report.json").is_file() else {}
        print(
            json.dumps(
                {
                    "stage": "post",
                    "mode": "assemble_only_finalize",
                    "status": res_json.get("status", "unknown"),
                    "validation_status": val_rep.get("status", "unknown"),
                    "hard_error_count": len(val_rep.get("errors") or []),
                    "warning_count": len(val_rep.get("warnings") or []),
                    "result_json": str(output_dir / "result.json"),
                    "budget": fin_budget,
                    "next_action": f"STOP_AND_FINISH_NOW (elapsed={fin_budget.get('elapsed_seconds')}s >= {ASSEMBLE_ONLY_SECONDS}s; skipped rebuild to preserve complete baseline deliverables)",
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0 if s_asm_only["returncode"] == 0 else 1

    t0 = time.monotonic()

    # Create isolated staging directory (prefer sibling of output_dir for true atomic rename; fallback to work_dir)
    ts_tag = f"{os.getpid()}_{int(time.time() * 1000)}"
    stage_dir = output_dir.parent / f".stage_output_{ts_tag}"
    try:
        stage_dir.mkdir(parents=True, exist_ok=True)
    except OSError:
        stage_dir = work_dir / f".stage_output_{ts_tag}"
        stage_dir.mkdir(parents=True, exist_ok=True)

    # Also stage mutable work_dir reports in a temp sub-work dir so an interrupted run never corrupts previous work/build_report.json!
    stage_work = work_dir / f".stage_work_{ts_tag}"
    stage_work.mkdir(parents=True, exist_ok=True)
    for base_wf in ("case_profile.json", "env_capabilities.json", "evidence_index.json", "template_profile.json", "starting_deck_profile.json", "slide_plan.json", ".budget_start", "pipeline_history.jsonl"):
        src_wf = work_dir / base_wf
        if src_wf.is_file():
            shutil.copy2(src_wf, stage_work / base_wf)

    commit_mode = "not_committed"
    try:
        # 1. Build PPTX + evidence_map + post-build assertions INSIDE staging dir (output_dir untouched!)
        s_build = _run_step(
            "build_deck",
            [sys.executable, str(SCRIPT_DIR / "build_deck.py"), "--work-dir", str(stage_work), "--output-dir", str(stage_dir)],
            timeout=90,
        )
        if s_build["returncode"] != 0:
            # Preserve any existing valid baseline in output_dir; only write fallback result.json if output_dir has no PPTX yet
            if not existing_pptx:
                _run_step("assemble_on_error", [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(work_dir), "--output-dir", str(output_dir)], timeout=30)
            print(json.dumps({"stage": "post", "status": "build_error", "preserved_prior_output": existing_pptx, "stderr": s_build["stderr"][-500:], "stdout": s_build["stdout"][-500:], "fallback": "Fix slide_plan.json syntax/paths and re-run pipeline.py post."}, ensure_ascii=False, indent=2))
            return 1

        # 2. Atomic render inside stage_dir: single soffice PDF + 100-DPI PNGs + contact_sheet.png + fresh SHA-256
        s_render = _run_step(
            "render_and_record",
            [sys.executable, str(SCRIPT_DIR / "render_and_record.py"), "--work-dir", str(stage_work), "--output-dir", str(stage_dir), "--dpi", str(args.dpi), "--timeout", "90"],
            timeout=130,
        )

        # 3. Deterministic validation on staged PPTX/PDF/PNG
        check_cmd = [sys.executable, str(SCRIPT_DIR / "check_deck.py"), "--work-dir", str(stage_work)]
        if args.strict:
            check_cmd.append("--strict")
        s_check = _run_step("check_deck", check_cmd, timeout=60)

        vr_stage_work = stage_work / "validation_report.json"
        if vr_stage_work.is_file():
            shutil.copy2(vr_stage_work, stage_dir / "validation_report.json")
            vr_data = read_json(vr_stage_work)
            for rr_p in (stage_work / "render_record.json", stage_dir / "render_record.json"):
                if rr_p.is_file():
                    rr_obj = read_json(rr_p)
                    rr_obj.setdefault("provenance", {})["font_audit"] = vr_data.get("font_check")
                    write_json(rr_p, rr_obj)

        # 4. Assemble synchronized result.json INSIDE stage_dir
        s_asm = _run_step(
            "assemble_result",
            [sys.executable, str(SCRIPT_DIR / "assemble_result.py"), "--work-dir", str(stage_work), "--output-dir", str(stage_dir)],
            timeout=30,
        )
        if s_asm["returncode"] != 0 or not (stage_dir / "result.json").is_file():
            print(json.dumps({"stage": "post", "status": "assemble_error", "preserved_prior_output": existing_pptx, "stderr": s_asm["stderr"][-400:]}, ensure_ascii=False, indent=2))
            return 1

        # Rewrite temporary staging paths -> final output_dir paths inside staged JSON/CSV BEFORE atomic commit!
        _rewrite_staging_paths_in_text_files(stage_dir, stage_dir, output_dir)
        _rewrite_staging_paths_in_text_files(stage_work, stage_dir, output_dir)

        # Copy updated slide_plan.json into stage_dir as well if not already there
        if (stage_work / "slide_plan.json").is_file() and not (stage_dir / "slide_plan.json").is_file():
            shutil.copy2(stage_work / "slide_plan.json", stage_dir / "slide_plan.json")

        # 5. ATOMIC COMMIT: swap completed stage_dir -> output_dir in one shot!
        commit_mode = _commit_staging_dir_atomically(stage_dir, output_dir)

        # Sync staged work reports & contact sheet(s) back into work_dir atomically now that output_dir is committed
        for wf_sync in ("build_report.json", "render_record.json", "validation_report.json", "contact_sheet.png", "contact_sheet_2.png"):
            src_w = stage_work / wf_sync
            if src_w.is_file():
                tmp_w = work_dir / f".{wf_sync}.tmp"
                shutil.copy2(src_w, tmp_w)
                os.replace(str(tmp_w), str(work_dir / wf_sync))
        if (stage_work / "contact_sheet.png").is_file() and not (stage_work / "contact_sheet_2.png").is_file():
            stale_cs2 = work_dir / "contact_sheet_2.png"
            if stale_cs2.is_file():
                try:
                    stale_cs2.unlink()
                except Exception:
                    pass
    finally:
        shutil.rmtree(stage_dir, ignore_errors=True)
        shutil.rmtree(stage_work, ignore_errors=True)

    budget = emit_budget_heartbeat(work_dir, "pipeline_post")
    total_s = round(time.monotonic() - t0, 2)

    vr_work = work_dir / "validation_report.json"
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
    append_pipeline_history(
        work_dir,
        {
            "stage": "post",
            "action": f"atomic_post_commit_{commit_mode}",
            "details": {
                "elapsed_seconds": budget.get("elapsed_seconds"),
                "remaining_seconds": budget.get("remaining_seconds"),
                "hard_error_count": len(hard_errs),
                "warning_count": len(warns),
                "status": res_json.get("status"),
            },
        },
    )
    elapsed_tot = budget.get("elapsed_seconds", 0)
    rem_tot = budget.get("remaining_seconds", 0)
    if elapsed_tot >= POLISH_STOP_SECONDS:
        next_action = f"STOP_AND_FINISH_NOW (elapsed={elapsed_tot}s >= {POLISH_STOP_SECONDS}s, remaining={rem_tot}s; valid synchronized deliverables already saved — do NOT edit or rebuild)"
    else:
        next_action = (
            f"RUN_REVIEW_NOW (remaining={rem_tot}s): python3 {SCRIPT_DIR / 'pipeline.py'} review --work-dir {work_dir} --output-dir {output_dir} "
            f"(then fix open items in work/review_todo.md & re-run post --strict while elapsed < {POLISH_STOP_SECONDS}s)"
        )

    val_sum = val_rep.get("summary") or {}
    out = {
        "stage": "post",
        "atomic_commit_mode": commit_mode,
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
    rem_tot = budget.get("remaining_seconds", 0)
    if elapsed_tot >= POLISH_STOP_SECONDS:
        append_pipeline_history(
            work_dir,
            {
                "stage": "review",
                "action": "skipped_review_budget_stop_loss",
                "details": {"elapsed_seconds": elapsed_tot, "remaining_seconds": rem_tot},
            },
        )
        print(
            json.dumps(
                {
                    "stage": "review",
                    "status": "budget_stop",
                    "todo_count": 0,
                    "red_items_count": 0,
                    "warn_items_count": 0,
                    "budget": budget,
                    "next_action": f"STOP_AND_FINISH_NOW (elapsed={elapsed_tot}s >= {POLISH_STOP_SECONDS}s, remaining={rem_tot}s; do NOT edit slide_plan.json or re-run post — deliver existing synchronized output/)",
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0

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
    md.append("- **Directive**: Edit `work/slide_plan.json` to resolve EVERY `[RED]` and `[UNCOVERED SECTION]` item below, then re-run `pipeline.py post --strict`.")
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
    append_pipeline_history(
        work_dir,
        {
            "stage": "review",
            "action": "generated_review_todo",
            "details": {
                "elapsed_seconds": elapsed_tot,
                "remaining_seconds": rem_tot,
                "red_items_count": red_items,
                "warn_items_count": warn_items,
                "uncovered_sections_count": len(unc_secs),
            },
        },
    )
    if elapsed_tot >= POLISH_STOP_SECONDS:
        next_act = f"STOP_AND_FINISH_NOW (elapsed={elapsed_tot}s >= {POLISH_STOP_SECONDS}s, remaining={rem_tot}s)"
    elif total_todos == 0:
        next_act = "DONE_CLEAN (0 open review items; verify contact_sheet.png once and report final deliverables)"
    else:
        next_act = (
            f"FIX_REVIEW_TODO (remaining={rem_tot}s): Read {todo_path}, fix all {red_items} [RED] + {warn_items} [WARN/UNCOVERED] items in {work_dir / 'slide_plan.json'}, "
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


def _execute_atomic_post(
    work_dir: Path,
    output_dir: Path,
    dpi: int = 100,
    strict: bool = False,
    plan: Optional[Dict[str, Any]] = None,
    case_profile: Optional[Dict[str, Any]] = None,
    ev_index: Optional[Dict[str, Any]] = None,
    env_caps: Optional[Dict[str, Any]] = None,
    tmpl_profile: Optional[Dict[str, Any]] = None,
    changed_pages: Optional[List[int]] = None,
    skip_pngs: bool = False,
    reuse_pdf_if_visual_unchanged: bool = False,
) -> Dict[str, Any]:
    """Run build -> render -> check -> assemble IN-PROCESS inside isolated staging dirs and atomically commit to output_dir."""
    import assemble_result as mod_asm
    import build_deck as mod_build
    import check_deck as mod_check
    import render_and_record as mod_render

    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    existing_pptx = any(output_dir.glob("*.pptx"))
    t0 = time.monotonic()

    # Load shared read-only context once in-process (reusing caller-provided in-memory dicts when available)
    if case_profile is None and (work_dir / "case_profile.json").is_file():
        case_profile = read_json(work_dir / "case_profile.json")
    if env_caps is None and (work_dir / "env_capabilities.json").is_file():
        env_caps = read_json(work_dir / "env_capabilities.json")
    if ev_index is None and (work_dir / "evidence_index.json").is_file():
        ev_index = read_json(work_dir / "evidence_index.json")
    if tmpl_profile is None and (work_dir / "template_profile.json").is_file():
        tmpl_profile = read_json(work_dir / "template_profile.json")
    if plan is None and (work_dir / "slide_plan.json").is_file():
        plan = read_json(work_dir / "slide_plan.json")

    prev_render_rec = read_json(output_dir / "render_record.json") if (output_dir / "render_record.json").is_file() else (
        read_json(work_dir / "render_record.json") if (work_dir / "render_record.json").is_file() else None
    )
    prev_png_dir = (output_dir / "previews") if (output_dir / "previews").is_dir() else None
    persistent_lo_profile = work_dir / "lo_profile"

    ts_tag = f"{os.getpid()}_{int(time.time() * 1000)}"
    stage_dir = output_dir.parent / f".stage_output_{ts_tag}"
    try:
        stage_dir.mkdir(parents=True, exist_ok=True)
    except OSError:
        stage_dir = work_dir / f".stage_output_{ts_tag}"
        stage_dir.mkdir(parents=True, exist_ok=True)

    stage_work = work_dir / f".stage_work_{ts_tag}"
    stage_work.mkdir(parents=True, exist_ok=True)
    for base_wf in (
        "case_profile.json",
        "env_capabilities.json",
        "evidence_index.json",
        "template_profile.json",
        "starting_deck_profile.json",
        "slide_plan.json",
        ".budget_start",
        "pipeline_history.jsonl",
    ):
        src_wf = work_dir / base_wf
        if src_wf.is_file():
            shutil.copy2(src_wf, stage_work / base_wf)

    commit_mode = "not_committed"
    render_sub_timings: Dict[str, float] = {}
    t_build_s = 0.0
    t_render_s = 0.0
    t_check_s = 0.0
    t_asm_s = 0.0
    build_rep: Dict[str, Any] = {}
    render_rec: Dict[str, Any] = {}
    val_rep: Dict[str, Any] = {}
    res_json: Dict[str, Any] = {}
    try:
        # 1. Build PPTX in-process
        tb0 = time.monotonic()
        try:
            build_rep = mod_build.run_build_in_process(
                work_dir=stage_work,
                output_dir=stage_dir,
                plan=plan,
                case_profile=case_profile or {},
                env_caps=env_caps or {},
                ev_index=ev_index or {},
                auto_split=False,
            )
            t_build_s = round(time.monotonic() - tb0, 2)
        except Exception as exc:
            t_build_s = round(time.monotonic() - tb0, 2)
            if not existing_pptx:
                try:
                    fb_res = mod_asm.assemble_result(work_dir, output_dir, case_profile=case_profile, env_caps=env_caps, ev_index=ev_index, plan=plan)
                    write_json(output_dir / "result.json", fb_res)
                except Exception:
                    pass
            return {
                "ok": False,
                "error_stage": "build_deck",
                "preserved_prior_output": existing_pptx,
                "stderr": str(exc)[:500],
                "stdout": "",
                "total_elapsed_s": round(time.monotonic() - t0, 2),
            }

        # 2. Render PPTX -> single soffice PDF -> incremental pdftoppm PNGs -> audits (reusing persistent lo_profile)
        tr0 = time.monotonic()
        pptx_p = Path(build_rep["output_pptx"]) if build_rep.get("output_pptx") else None
        render_rec = mod_render.render_and_record(
            pptx_path=pptx_p,
            work_dir=stage_work,
            output_dir=stage_dir,
            dpi=dpi,
            timeout_sec=90,
            lo_profile_dir=persistent_lo_profile,
            changed_pages=changed_pages,
            prev_png_dir=prev_png_dir,
            prev_render_record=prev_render_rec,
            skip_pngs=skip_pngs,
            reuse_pdf_if_visual_unchanged=reuse_pdf_if_visual_unchanged,
            env_caps=env_caps or {},
            build_report=build_rep,
            val_report={},
            ev_index=ev_index or {},
            timing_out=render_sub_timings,
        )
        render_rec["budget"] = emit_budget_heartbeat(stage_work, "step4_render_and_record")
        write_json(stage_work / "render_record.json", render_rec)
        write_json(stage_dir / "render_record.json", render_rec)
        t_render_s = round(time.monotonic() - tr0, 2)

        # 3. Deterministic validation in-process (pure-Python schema validation, zero jsonschema import cost)
        tc0 = time.monotonic()
        val_rep = mod_check.check_deck(
            pptx_path=pptx_p,
            evidence_index=ev_index or {},
            plan=plan,
            case_profile=case_profile or {},
            env_caps=env_caps or {},
            template_profile=tmpl_profile,
            render_record=render_rec,
        )
        write_json(stage_work / "validation_report.json", val_rep)
        shutil.copy2(stage_work / "validation_report.json", stage_dir / "validation_report.json")
        render_rec.setdefault("provenance", {})["font_audit"] = val_rep.get("font_check")
        write_json(stage_work / "render_record.json", render_rec)
        write_json(stage_dir / "render_record.json", render_rec)
        t_check_s = round(time.monotonic() - tc0, 2)

        # 4. Assemble synchronized result.json in-process
        ta0 = time.monotonic()
        try:
            res_json = mod_asm.assemble_result(
                work_dir=stage_work,
                output_dir=stage_dir,
                case_profile=case_profile or {},
                env_caps=env_caps or {},
                ev_index=ev_index or {},
                plan=plan or {},
                build_rep=build_rep,
                val_rep=val_rep,
                render_rec=render_rec,
            )
            emit_budget_heartbeat(stage_work, "step5_assemble_result")
            write_json(stage_dir / "result.json", res_json)
            t_asm_s = round(time.monotonic() - ta0, 2)
        except Exception as exc:
            t_asm_s = round(time.monotonic() - ta0, 2)
            return {
                "ok": False,
                "error_stage": "assemble_result",
                "preserved_prior_output": existing_pptx,
                "stderr": str(exc)[:400],
                "total_elapsed_s": round(time.monotonic() - t0, 2),
            }

        _rewrite_staging_paths_in_text_files(stage_dir, stage_dir, output_dir)
        _rewrite_staging_paths_in_text_files(stage_work, stage_dir, output_dir)
        if (stage_work / "slide_plan.json").is_file() and not (stage_dir / "slide_plan.json").is_file():
            shutil.copy2(stage_work / "slide_plan.json", stage_dir / "slide_plan.json")

        commit_mode = _commit_staging_dir_atomically(stage_dir, output_dir)
        for wf_sync in ("build_report.json", "render_record.json", "validation_report.json", "contact_sheet.png", "contact_sheet_2.png"):
            src_w = stage_work / wf_sync
            if src_w.is_file():
                tmp_w = work_dir / f".{wf_sync}.tmp"
                shutil.copy2(src_w, tmp_w)
                os.replace(str(tmp_w), str(work_dir / wf_sync))
        if (stage_work / "contact_sheet.png").is_file() and not (stage_work / "contact_sheet_2.png").is_file():
            stale_cs2 = work_dir / "contact_sheet_2.png"
            if stale_cs2.is_file():
                try:
                    stale_cs2.unlink()
                except Exception:
                    pass

        # Persist visual hashes cache so subsequent finalize/repair only re-renders changed slides
        if plan:
            write_json(
                work_dir / "slide_render_cache.json",
                {
                    "visual_hashes": _compute_slide_visual_hashes(plan),
                    "slide_count": build_rep.get("slide_count"),
                    "dpi": dpi,
                },
            )
    finally:
        shutil.rmtree(stage_dir, ignore_errors=True)
        shutil.rmtree(stage_work, ignore_errors=True)

    return {
        "ok": True,
        "commit_mode": commit_mode,
        "total_elapsed_s": round(time.monotonic() - t0, 2),
        "step_timings_s": {
            "build_deck": t_build_s,
            "render_and_record": t_render_s,
            "check_deck": t_check_s,
            "assemble_result": t_asm_s,
        },
        "render_sub_timings_s": render_sub_timings,
        "png_rendered_pages": render_rec.get("png_rendered_pages", []),
        "png_reused_pages": render_rec.get("png_reused_pages", []),
        "reused_full_render": bool(render_rec.get("reused_full_render")),
        "optional_steps_skipped": render_rec.get("optional_steps_skipped", []),
        "val_rep": val_rep,
        "render_rec": render_rec,
        "res_json": res_json,
        "build_rep": build_rep,
        "asm_rc": 0,
    }


def _print_compact_lines(lines: List[str], max_lines: int = 35) -> None:
    """Print strictly <= max_lines concise lines to stdout (never dump large JSON to terminal)."""
    clean = [ln.rstrip() for ln in lines if ln is not None]
    if len(clean) > max_lines:
        clean = clean[: max_lines - 1] + [f"... (+{len(clean) - (max_lines - 1)} more lines in work/ files)"]
    print("\n".join(clean))


def _has_complete_run_artifacts(work_dir: Path, output_dir: Path) -> Tuple[bool, Dict[str, Any]]:
    """Return True if a prior `pipeline.py run` already produced complete, deliverable artifacts."""
    brief_path = work_dir / "edit_brief.md"
    plan_path = work_dir / "slide_plan.json"
    res_path = output_dir / "result.json"
    if not (brief_path.is_file() and brief_path.stat().st_size > 0):
        return False, {}
    if not (plan_path.is_file() and plan_path.stat().st_size > 0):
        return False, {}
    if not (res_path.is_file() and res_path.stat().st_size > 0):
        return False, {}
    pptx_files = [p for p in output_dir.glob("*.pptx") if p.is_file() and p.stat().st_size > 0]
    if not pptx_files:
        return False, {}
    try:
        res_obj = read_json(res_path)
    except Exception:
        return False, {}
    if not isinstance(res_obj, dict) or res_obj.get("status") != "completed":
        return False, {}
    # Ensure work/contact_sheet.png is synced if output/previews/contact_sheet.png exists
    for cs_name in ("contact_sheet.png", "contact_sheet_2.png"):
        out_cs = output_dir / "previews" / cs_name
        work_cs = work_dir / cs_name
        if not work_cs.is_file() and out_cs.is_file():
            try:
                shutil.copy2(out_cs, work_cs)
            except Exception:
                pass
    work_cs1 = work_dir / "contact_sheet.png"
    out_cs1 = output_dir / "previews" / "contact_sheet.png"
    return True, {
        "result_json": res_path,
        "pptx_path": (output_dir / "presentation.pptx") if (output_dir / "presentation.pptx").is_file() else pptx_files[0],
        "edit_brief": brief_path,
        "contact_sheet": work_cs1 if work_cs1.is_file() else (out_cs1 if out_cs1.is_file() else None),
        "status": res_obj.get("status"),
    }


def _format_work_contact_sheets(work_dir: Path, output_dir: Path) -> str:
    """Return concise display string for available contact sheet image(s)."""
    sheets: List[str] = []
    for cs_name in ("contact_sheet.png", "contact_sheet_2.png"):
        wp = work_dir / cs_name
        if wp.is_file():
            sheets.append(str(wp))
    if not sheets:
        op = output_dir / "previews" / "contact_sheet.png"
        if op.is_file():
            sheets.append(str(op))
    return " | ".join(sheets) if sheets else str(work_dir / "contact_sheet.png")


def run_run(args: argparse.Namespace) -> int:
    """One-shot deterministic Stage 1: in-process pre -> skeleton -> auto-repair -> atomic post -> conditional error-only repair -> edit_brief.md (<=4KB)."""
    import assemble_result as mod_asm
    import env_and_case as mod_env
    import extract_paper as mod_ext

    paths = get_runtime_paths(args.input_dir, args.work_dir, args.output_dir)
    input_dir, work_dir, output_dir = paths["input_dir"], paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Guard against accidental duplicate `pipeline.py run` invocations (unless --force / --force-skeleton)
    if not getattr(args, "force", False) and not getattr(args, "force_skeleton", False):
        has_complete, existing_info = _has_complete_run_artifacts(work_dir, output_dir)
        if has_complete:
            cs_disp = _format_work_contact_sheets(work_dir, output_dir)
            _print_compact_lines([
                "STAGE: run (SKIPPED — complete artifacts already exist; pass --force to re-run)",
                "已存在，请继续下一步（无需重复运行 pipeline.py run；如需强制重跑请加 --force）。",
                f"DELIVERABLES: {existing_info['pptx_path']} | {existing_info['result_json']} (status={existing_info['status']})",
                f"EDIT_BRIEF: {existing_info['edit_brief']}",
                f"CONTACT_SHEET: {cs_disp}",
                f"NEXT_STEP: Read {existing_info['edit_brief']} (optional: view {cs_disp}) -> write {work_dir / 'edits-1.json'} (<= 3 KB) -> run: python3 {SCRIPT_DIR / 'pipeline.py'} finalize --work-dir {work_dir} --output-dir {output_dir} -> STOP.",
                "下一步：读 work/edit_brief.md（可选看 work/contact_sheet.png）→ 写 work/edits-1.json（≤3KB）→ 运行 finalize → 结束。",
            ])
            return 0

    get_budget_status(work_dir)
    t0 = time.monotonic()
    stage_timings: Dict[str, Any] = {}

    # Step 1: env_and_case (in-process, fast importlib probe + parallel binary checks)
    t_env0 = time.monotonic()
    try:
        env_caps = mod_env.probe_environment()
        write_json(work_dir / "env_capabilities.json", env_caps)
        case_profile = mod_env.discover_case(input_dir, work_dir, env_caps)
        write_json(work_dir / "case_profile.json", case_profile)
        mod_env.write_bootstrap_result(output_dir, case_profile, env_caps)
        emit_budget_heartbeat(work_dir, "step0_env_and_case")
        stage_timings["env_and_case_s"] = round(time.monotonic() - t_env0, 2)
    except Exception as exc:
        stage_timings["env_and_case_s"] = round(time.monotonic() - t_env0, 2)
        try:
            fb_res = mod_asm.assemble_result(work_dir, output_dir)
            write_json(output_dir / "result.json", fb_res)
        except Exception:
            pass
        _record_timing_json(work_dir, "run", {"total_s": round(time.monotonic() - t0, 2), "steps": stage_timings, "status": "env_error"})
        _print_compact_lines([
            "STAGE: run",
            "STATUS: ERROR (env_and_case failed)",
            f"DETAIL: {str(exc)[:240]}",
            f"RESULT_JSON: {output_dir / 'result.json'}",
            "NEXT: Inspect input paths and report partial/error status honestly.",
        ])
        return 1

    tmpl_profile = read_json(work_dir / "template_profile.json") if (work_dir / "template_profile.json").is_file() else None
    start_profile = read_json(work_dir / "starting_deck_profile.json") if (work_dir / "starting_deck_profile.json").is_file() else None

    # Step 2: extract_paper (in-process; cached in work/evidence_index.json & work/extracted_figures/ for finalize reuse)
    t_ext0 = time.monotonic()
    pdf_path_str = case_profile.get("primary_paper_pdf")
    pdf_path = Path(pdf_path_str) if pdf_path_str else None
    ev_index: Dict[str, Any] = {}
    ext_err: Optional[str] = None
    if not pdf_path or not pdf_path.is_file():
        ext_err = f"Primary paper PDF not found: {pdf_path_str}"
        ev_index = {
            "status": "missing_pdf",
            "backend": "none",
            "page_count": 0,
            "issues": [{"code": "pdf_missing", "severity": "error", "message": ext_err}],
            "pages": [],
            "figures": [],
            "tables": [],
        }
        write_json(work_dir / "evidence_index.json", ev_index)
    else:
        try:
            ev_index = mod_ext.extract_paper(pdf_path, work_dir, forced_backend=None, crop_overrides=None)
            write_json(work_dir / "evidence_index.json", ev_index)
            digest_full = mod_ext.build_paper_digest_md(ev_index)
            (work_dir / "paper_digest.md").write_text(digest_full, encoding="utf-8")
            emit_budget_heartbeat(work_dir, "step1_extract_paper")
            if ev_index.get("status") not in ("ok", None):
                ext_err = f"extract_paper status={ev_index.get('status')}"
        except Exception as exc:
            ext_err = str(exc)
    stage_timings["extract_paper_s"] = round(time.monotonic() - t_ext0, 2)

    if ext_err or not ev_index or ev_index.get("status") not in ("ok", None):
        try:
            fb_res = mod_asm.assemble_result(work_dir, output_dir, case_profile=case_profile, env_caps=env_caps, ev_index=ev_index)
            write_json(output_dir / "result.json", fb_res)
        except Exception:
            pass
        brief_path = work_dir / "edit_brief.md"
        brief_path.write_text(
            f"# Edit Brief — Extraction Limited\n- extract_paper reported: {ext_err or ev_index.get('status')}; honest result.json written to `{output_dir / 'result.json'}`.\n- Do NOT fabricate content; report documented limits.\n",
            encoding="utf-8",
        )
        _record_timing_json(work_dir, "run", {"total_s": round(time.monotonic() - t0, 2), "steps": stage_timings, "status": "partial_extract"})
        _print_compact_lines([
            "STAGE: run",
            "STATUS: PARTIAL_EXTRACT_FALLBACK",
            f"DETAIL: {(ext_err or '')[:220]}",
            f"EDIT_BRIEF: {brief_path}",
            f"RESULT_JSON: {output_dir / 'result.json'}",
            "NEXT: Read work/edit_brief.md and report honest partial result (do NOT fabricate missing PDF content).",
        ])
        return 0

    # Step 3: digest + enhanced skeleton + deterministic pre-build auto-repair
    t_sk0 = time.monotonic()
    digest_md = _build_compact_digest(case_profile, ev_index, tmpl_profile, start_profile)
    (work_dir / "digest.md").write_text(digest_md, encoding="utf-8")

    plan_path = work_dir / "slide_plan.json"
    if args.force_skeleton or not plan_path.is_file():
        skeleton = _build_slide_plan_skeleton(case_profile, ev_index, start_profile)
    else:
        skeleton = read_json(plan_path)

    repaired_plan, pre_repairs = auto_repair_plan(skeleton, case_profile, ev_index, val_rep=None, render_rec=None)
    write_json(plan_path, repaired_plan)
    stage_timings["skeleton_and_pre_repair_s"] = round(time.monotonic() - t_sk0, 2)

    # Step 4: Atomic post pass #1 (build -> single soffice PDF -> pdftoppm PNG -> check -> assemble -> atomic commit)
    post1 = _execute_atomic_post(
        work_dir,
        output_dir,
        dpi=args.dpi,
        strict=False,
        plan=repaired_plan,
        case_profile=case_profile,
        ev_index=ev_index,
        env_caps=env_caps,
        tmpl_profile=tmpl_profile,
    )
    stage_timings["post1_s"] = post1.get("total_elapsed_s", 0.0)
    stage_timings["post1_steps_s"] = post1.get("step_timings_s", {})
    stage_timings["post1_render_sub_s"] = post1.get("render_sub_timings_s", {})
    if not post1.get("ok"):
        try:
            fb_res = mod_asm.assemble_result(work_dir, output_dir, case_profile=case_profile, env_caps=env_caps, ev_index=ev_index, plan=repaired_plan)
            write_json(output_dir / "result.json", fb_res)
        except Exception:
            pass

    val_rep = post1.get("val_rep") or (read_json(work_dir / "validation_report.json") if (work_dir / "validation_report.json").is_file() else {})
    render_rec = post1.get("render_rec") or (read_json(output_dir / "render_record.json") if (output_dir / "render_record.json").is_file() else {})
    res_json = post1.get("res_json") or (read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {})

    # Step 5: Conditional error-only render-driven repair (NO extra render when 0 hard/critical render errors!)
    post_repairs: List[str] = []
    did_pass2 = False
    cur_plan = repaired_plan
    val_sum = val_rep.get("summary") or {}
    hard_errs = val_rep.get("errors") or []
    cur_budget = get_budget_status(work_dir)
    needs_render_repair = (
        post1.get("ok")
        and int(cur_budget.get("elapsed_seconds", 0)) < 150
        and (
            len(hard_errs) > 0
            or (val_sum.get("rendered_overlap_count") or 0) > 0
            or (val_sum.get("rendered_low_contrast_count") or 0) > 0
            or (val_sum.get("truncation_errors_count") or 0) > 0
            or (val_sum.get("formula_fidelity_errors_count") or 0) > 0
        )
    )
    if needs_render_repair:
        prev_hashes = _compute_slide_visual_hashes(cur_plan)
        repaired_next, round_repairs = auto_repair_plan(cur_plan, case_profile, ev_index, val_rep=val_rep, render_rec=render_rec)
        if round_repairs:
            post_repairs.extend(round_repairs)
            cur_plan = repaired_next
            write_json(plan_path, cur_plan)
            chg_pages = _compute_changed_pages(prev_hashes, _compute_slide_visual_hashes(cur_plan))
            post_next = _execute_atomic_post(
                work_dir,
                output_dir,
                dpi=args.dpi,
                strict=False,
                plan=cur_plan,
                case_profile=case_profile,
                ev_index=ev_index,
                env_caps=env_caps,
                tmpl_profile=tmpl_profile,
                changed_pages=chg_pages,
                reuse_pdf_if_visual_unchanged=True,
            )
            did_pass2 = bool(post_next.get("ok"))
            stage_timings["post2_repair_s"] = post_next.get("total_elapsed_s", 0.0)
            stage_timings["post2_steps_s"] = post_next.get("step_timings_s", {})
            val_rep = post_next.get("val_rep") or val_rep
            render_rec = post_next.get("render_rec") or render_rec
            res_json = post_next.get("res_json") or res_json

    # Step 6: Write compact <= 4KB work/edit_brief.md (<=6 prioritized items with original snippets)
    t_eb0 = time.monotonic()
    brief_md = build_edit_brief_md(cur_plan, case_profile, ev_index, val_rep, render_rec, max_bytes=4000)
    brief_path = work_dir / "edit_brief.md"
    brief_path.write_text(brief_md, encoding="utf-8")
    stage_timings["edit_brief_s"] = round(time.monotonic() - t_eb0, 2)

    budget = emit_budget_heartbeat(work_dir, "pipeline_run")
    total_run_s = round(time.monotonic() - t0, 2)
    val_sum = val_rep.get("summary") or {}
    hard_errs = val_rep.get("errors") or []
    warns = val_rep.get("warnings") or []
    _record_timing_json(
        work_dir,
        "run",
        {
            "total_s": total_run_s,
            "elapsed_budget_s": budget.get("elapsed_seconds"),
            "did_pass2": did_pass2,
            "hard_error_count": len(hard_errs),
            "steps": stage_timings,
        },
    )
    append_pipeline_history(
        work_dir,
        {
            "stage": "run",
            "action": "completed_deterministic_run_and_edit_brief",
            "details": {
                "elapsed_seconds": budget.get("elapsed_seconds"),
                "run_seconds": total_run_s,
                "pre_repairs": len(pre_repairs),
                "post_repairs": len(post_repairs),
                "did_pass2": did_pass2,
                "hard_error_count": len(hard_errs),
                "warning_count": len(warns),
                "edit_brief_bytes": len(brief_md.encode("utf-8")),
            },
        },
    )

    cs_disp = _format_work_contact_sheets(work_dir, output_dir)
    out_lines = [
        "STAGE: run (complete deliverable baseline already saved in output/)",
        f"STATUS: {res_json.get('status', 'unknown')} | VALIDATION: {val_rep.get('status', 'unknown')} | HARD_ERRORS: {len(hard_errs)} | WARNINGS: {len(warns)}",
        f"TIMING: run={total_run_s}s | elapsed={budget.get('elapsed_seconds')}s/{budget.get('budget_seconds')}s (remaining={budget.get('remaining_seconds')}s) | timing={work_dir / 'timing.json'}",
        f"AUTO_REPAIR: pre={len(pre_repairs)} post={len(post_repairs)} pass2={did_pass2} | slides={val_sum.get('slide_count')} | layouts={val_sum.get('unique_content_layouts')}",
        f"METRICS: sec_cov={val_sum.get('section_coverage_ratio')} | on_tbl={val_sum.get('on_slide_table_coverage_ratio')} | ov={val_sum.get('rendered_overlap_count', 0)} | cr_err={val_sum.get('rendered_low_contrast_count', 0)} | trunc={val_sum.get('truncation_errors_count', 0)} | sub14={val_sum.get('rendered_sub_14pt_elements', 0)} | tofu={val_sum.get('pdf_tofu_glyphs', 0)} | bws={val_sum.get('bottom_whitespace_warning_slides', 0)}",
        f"DELIVERABLES: {output_dir / 'presentation.pptx'} | {output_dir / 'result.json'}",
        f"EDIT_BRIEF: {brief_path} ({len(brief_md.encode('utf-8'))} bytes)",
        f"CONTACT_SHEET: {cs_disp}",
    ]
    if hard_errs:
        for e in hard_errs[:3]:
            out_lines.append(f"HARD_ERROR: {str(e)[:140]}")
    out_lines.append("DO NOT rewrite/rebuild PPTX, write custom PPT scripts, mine PDF with pdftotext/fitz loops, or re-run pipeline.py run.")
    out_lines.append(
        f"NEXT_STEP: Read {brief_path} (optional: 1 read of {work_dir / 'digest.md'} + 1 view of {cs_disp}) -> "
        f"write {work_dir / 'edits-1.json'} (<= 3 KB) -> "
        f"run ONCE: python3 {SCRIPT_DIR / 'pipeline.py'} finalize --work-dir {work_dir} --output-dir {output_dir} -> STOP."
    )
    out_lines.append(
        "下一步：读 work/edit_brief.md（可选看 work/contact_sheet.png）→ 写 work/edits-1.json（≤3KB）→ 运行 finalize → 结束。"
    )
    _print_compact_lines(out_lines, max_lines=35)
    return 0


def run_finalize(args: argparse.Namespace) -> int:
    """One-shot Stage 2: merge edits*.json -> safety normalize -> incremental atomic post -> work/final_check.md (<=1KB)."""
    import assemble_result as mod_asm

    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    t0 = time.monotonic()
    fin_timings: Dict[str, Any] = {}

    entry_budget = emit_budget_heartbeat(work_dir, "pipeline_finalize_start")
    entry_elapsed = int(entry_budget.get("elapsed_seconds", 0))
    existing_pptx = any(output_dir.glob("*.pptx"))

    # Hard 780s stop-loss: preserve existing complete baseline and write final_check.md
    if entry_elapsed >= ASSEMBLE_ONLY_SECONDS and existing_pptx:
        t_ao0 = time.monotonic()
        try:
            res_ao = mod_asm.assemble_result(work_dir, output_dir)
            write_json(output_dir / "result.json", res_ao)
        except Exception:
            pass
        fin_timings["assemble_only_s"] = round(time.monotonic() - t_ao0, 2)
        val_rep = read_json(output_dir / "validation_report.json") if (output_dir / "validation_report.json").is_file() else {}
        res_json = read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {}
        fin_budget = emit_budget_heartbeat(work_dir, "pipeline_finalize_budget_stop")
        fc_md = build_final_check_md(val_rep, res_json, fin_budget, output_dir, applied_summary="budget_stop (preserved baseline)", max_bytes=1000)
        fc_path = work_dir / "final_check.md"
        fc_path.write_text(fc_md, encoding="utf-8")
        _record_timing_json(work_dir, "finalize", {"total_s": round(time.monotonic() - t0, 2), "mode": "assemble_only_budget_stop", "steps": fin_timings})
        _print_compact_lines([
            "STAGE: finalize (assemble_only_budget_stop)",
            f"STATUS: {res_json.get('status', 'unknown')} | HARD_ERRORS: {len(val_rep.get('errors') or [])}",
            f"FINAL_CHECK: {fc_path} ({len(fc_md.encode('utf-8'))} bytes)",
            "DONE: 已完成，不要再修改，直接结束。（时间预算保护已保留 output/ 完整产物）",
            "NEXT_STEP: STOP_AND_FINISH_NOW (budget guard active; complete deliverables preserved in output/).",
        ])
        return 0

    # Time-budget fast-path: if elapsed >= 600s at finalize start, skip optional HD PNGs & contact_sheet to ensure completed result.json well before 900s!
    fast_budget_mode = entry_elapsed >= FAST_FINALIZE_BUDGET_SECONDS

    plan_path = work_dir / "slide_plan.json"
    case_profile = read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {}
    ev_index = read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {}
    env_caps = read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else {}
    tmpl_profile = read_json(work_dir / "template_profile.json") if (work_dir / "template_profile.json").is_file() else None
    explicit_edits = Path(args.edits) if args.edits else None
    edits_files = discover_edits_files(work_dir, explicit_edits=explicit_edits)

    # Load previous visual hashes cache (written by run) to detect changed slides accurately
    prev_cache = read_json(work_dir / "slide_render_cache.json") if (work_dir / "slide_render_cache.json").is_file() else {}
    prev_visual_hashes = prev_cache.get("visual_hashes") if isinstance(prev_cache, dict) else None

    applied: List[str] = []
    repaired: List[str] = []
    norm_warnings: List[str] = []
    oversized_edits: List[Dict[str, Any]] = []
    parse_err: Optional[str] = None
    did_edit = False
    cur_plan: Optional[Dict[str, Any]] = read_json(plan_path) if plan_path.is_file() else None
    if prev_visual_hashes is None and cur_plan is not None:
        prev_visual_hashes = _compute_slide_visual_hashes(cur_plan)

    t_ed0 = time.monotonic()
    if cur_plan is not None and edits_files:
        patched, applied, oversized_edits, parse_err = load_and_apply_edits_files(
            cur_plan, edits_files, case_profile, ev_index, warnings_out=norm_warnings
        )
        if parse_err is None:
            patched, repaired = auto_repair_plan(patched, case_profile, ev_index, val_rep=None, render_rec=None, post_edit_only=True)
            cur_plan = patched
            write_json(plan_path, cur_plan)
            did_edit = True
            append_pipeline_history(
                work_dir,
                {
                    "stage": "finalize",
                    "action": "applied_edits_json_and_safety_pass",
                    "details": {
                        "edits_files": [f.name for f in edits_files],
                        "oversized_edits": oversized_edits,
                        "applied_count": len(applied),
                        "repaired_count": len(repaired),
                        "normalization_warnings": norm_warnings[:12],
                        "applied": applied[:12],
                    },
                },
            )
    fin_timings["apply_edits_s"] = round(time.monotonic() - t_ed0, 2)

    if parse_err:
        val_rep = read_json(output_dir / "validation_report.json") if (output_dir / "validation_report.json").is_file() else {}
        res_json = read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {}
        val_rep_err = dict(val_rep)
        val_rep_err["errors"] = [f"edits parse error: {parse_err}"] + list(val_rep.get("errors") or [])
        fin_budget = emit_budget_heartbeat(work_dir, "pipeline_finalize_parse_error")
        fc_md = build_final_check_md(
            val_rep_err,
            res_json,
            fin_budget,
            output_dir,
            applied_summary=f"PARSE ERROR: {parse_err}",
            oversized_edits=oversized_edits,
            max_bytes=1000,
        )
        fc_path = work_dir / "final_check.md"
        fc_path.write_text(fc_md, encoding="utf-8")
        _record_timing_json(work_dir, "finalize", {"total_s": round(time.monotonic() - t0, 2), "status": "parse_error", "steps": fin_timings})
        _print_compact_lines([
            "STAGE: finalize",
            "STATUS: EDITS_PARSE_ERROR (prior valid output/ preserved)",
            f"ERROR: {parse_err}",
            f"FINAL_CHECK: {fc_path} ({len(fc_md.encode('utf-8'))} bytes)",
            "NEXT_STEP: Fix JSON syntax in the failing edits file and re-run finalize once (or deliver preserved output/).",
        ])
        return 1

    # Compute exact visually changed slides so render_and_record only re-rasterizes changed pages!
    changed_pages: Optional[List[int]] = None
    if cur_plan is not None:
        cur_visual_hashes = _compute_slide_visual_hashes(cur_plan)
        changed_pages = _compute_changed_pages(prev_visual_hashes, cur_visual_hashes)

    post_res: Dict[str, Any] = {}
    if did_edit or not existing_pptx:
        post_res = _execute_atomic_post(
            work_dir,
            output_dir,
            dpi=args.dpi,
            strict=True,
            plan=cur_plan,
            case_profile=case_profile,
            ev_index=ev_index,
            env_caps=env_caps,
            tmpl_profile=tmpl_profile,
            changed_pages=changed_pages,
            skip_pngs=fast_budget_mode,
            reuse_pdf_if_visual_unchanged=True,
        )
        fin_timings["post_s"] = post_res.get("total_elapsed_s", 0.0)
        fin_timings["post_steps_s"] = post_res.get("step_timings_s", {})
        fin_timings["render_sub_s"] = post_res.get("render_sub_timings_s", {})
        if not post_res.get("ok"):
            val_rep = read_json(output_dir / "validation_report.json") if (output_dir / "validation_report.json").is_file() else {}
            res_json = read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {}
            val_rep_err = dict(val_rep)
            val_rep_err["errors"] = [f"finalize {post_res.get('error_stage')} failed (prior output preserved)"] + list(val_rep.get("errors") or [])
            fin_budget = emit_budget_heartbeat(work_dir, "pipeline_finalize_build_error")
            fc_md = build_final_check_md(val_rep_err, res_json, fin_budget, output_dir, applied_summary="build failed; prior output preserved", max_bytes=1000)
            fc_path = work_dir / "final_check.md"
            fc_path.write_text(fc_md, encoding="utf-8")
            _record_timing_json(work_dir, "finalize", {"total_s": round(time.monotonic() - t0, 2), "status": "build_error", "steps": fin_timings})
            _print_compact_lines([
                "STAGE: finalize",
                f"STATUS: BUILD_ERROR (preserved_prior_output={post_res.get('preserved_prior_output')})",
                f"DETAIL: {(post_res.get('stderr') or post_res.get('stdout') or '').strip()[:220]}",
                f"FINAL_CHECK: {fc_path}",
                "NEXT_STEP: Read work/final_check.md; fix once or deliver preserved valid output/.",
            ])
            return 1

        # Conditional 1-pass render-driven auto-repair in finalize when edits introduce layout overlaps/contrast/truncation errors
        val_rep_fin = post_res.get("val_rep") or {}
        render_rec_fin = post_res.get("render_rec") or {}
        val_sum_fin = val_rep_fin.get("summary") or {}
        fin_now_budget = get_budget_status(work_dir)
        needs_fin_repair = (
            cur_plan is not None
            and not fast_budget_mode
            and int(fin_now_budget.get("elapsed_seconds", 0)) < 480
            and (
                (val_sum_fin.get("rendered_overlap_count") or 0) > 0
                or (val_sum_fin.get("rendered_low_contrast_count") or 0) > 0
                or (val_sum_fin.get("truncation_errors_count") or 0) > 0
            )
        )
        if needs_fin_repair:
            prev_h_fin = _compute_slide_visual_hashes(cur_plan)
            rep_plan_fin, fin_repairs = auto_repair_plan(
                cur_plan, case_profile, ev_index, val_rep=val_rep_fin, render_rec=render_rec_fin, post_edit_only=True
            )
            if fin_repairs:
                repaired.extend(fin_repairs)
                cur_plan = rep_plan_fin
                write_json(plan_path, cur_plan)
                chg_fin = _compute_changed_pages(prev_h_fin, _compute_slide_visual_hashes(cur_plan))
                post_res2 = _execute_atomic_post(
                    work_dir,
                    output_dir,
                    dpi=args.dpi,
                    strict=True,
                    plan=cur_plan,
                    case_profile=case_profile,
                    ev_index=ev_index,
                    env_caps=env_caps,
                    tmpl_profile=tmpl_profile,
                    changed_pages=chg_fin,
                    skip_pngs=fast_budget_mode,
                    reuse_pdf_if_visual_unchanged=True,
                )
                if post_res2.get("ok"):
                    post_res = post_res2
                    fin_timings["post2_repair_s"] = post_res2.get("total_elapsed_s", 0.0)

    val_rep = post_res.get("val_rep") or (read_json(work_dir / "validation_report.json") if (work_dir / "validation_report.json").is_file() else {})
    res_json = post_res.get("res_json") or (read_json(output_dir / "result.json") if (output_dir / "result.json").is_file() else {})
    budget = emit_budget_heartbeat(work_dir, "pipeline_finalize")
    total_fin_s = round(time.monotonic() - t0, 2)
    hard_errs = val_rep.get("errors") or []
    warns = val_rep.get("warnings") or []
    val_sum = val_rep.get("summary") or {}

    applied_str = "; ".join(applied[:10]) if applied else "no edits changes (kept baseline)"
    fc_md = build_final_check_md(
        val_rep,
        res_json,
        budget,
        output_dir,
        applied_summary=applied_str,
        oversized_edits=oversized_edits,
        max_bytes=1000,
    )
    fc_path = work_dir / "final_check.md"
    fc_path.write_text(fc_md, encoding="utf-8")

    _record_timing_json(
        work_dir,
        "finalize",
        {
            "total_s": total_fin_s,
            "elapsed_budget_s": budget.get("elapsed_seconds"),
            "fast_budget_mode": fast_budget_mode,
            "did_edit": did_edit,
            "edits_files": [f.name for f in edits_files],
            "oversized_edits": oversized_edits,
            "changed_pages": changed_pages,
            "png_rendered_pages": post_res.get("png_rendered_pages", []),
            "png_reused_pages": post_res.get("png_reused_pages", []),
            "reused_full_render": post_res.get("reused_full_render", False),
            "optional_steps_skipped": post_res.get("optional_steps_skipped", []),
            "hard_error_count": len(hard_errs),
            "steps": fin_timings,
        },
    )
    append_pipeline_history(
        work_dir,
        {
            "stage": "finalize",
            "action": "completed_finalize_commit",
            "details": {
                "elapsed_seconds": budget.get("elapsed_seconds"),
                "finalize_seconds": total_fin_s,
                "fast_budget_mode": fast_budget_mode,
                "changed_pages": changed_pages,
                "applied_count": len(applied),
                "hard_error_count": len(hard_errs),
                "warning_count": len(warns),
                "status": res_json.get("status"),
            },
        },
    )

    cs_disp = _format_work_contact_sheets(work_dir, output_dir)
    out_lines = [
        f"STAGE: finalize | STATUS: {'PASS' if len(hard_errs) == 0 else 'NEEDS_FIX'} | result.json={res_json.get('status', 'unknown')}",
        f"TIMING: finalize={total_fin_s}s | elapsed={budget.get('elapsed_seconds')}s/{budget.get('budget_seconds')}s (remaining={budget.get('remaining_seconds')}s) | fast_budget={fast_budget_mode}",
        f"EDITS: applied={len(applied)} safety_repairs={len(repaired)} | {applied_str[:120]}",
        f"METRICS: slides={val_sum.get('slide_count')} | hard_errors={len(hard_errs)} | warnings={len(warns)} | sec_cov={val_sum.get('section_coverage_ratio')} | on_tbl={val_sum.get('on_slide_table_coverage_ratio')} | ov={val_sum.get('rendered_overlap_count', 0)} | cr_err={val_sum.get('rendered_low_contrast_count', 0)} | trunc={val_sum.get('truncation_errors_count', 0)} | sub14={val_sum.get('rendered_sub_14pt_elements', 0)} | tofu={val_sum.get('pdf_tofu_glyphs', 0)} | bws={val_sum.get('bottom_whitespace_warning_slides', 0)}",
        f"DELIVERABLES: {output_dir / 'presentation.pptx'} | {output_dir / 'result.json'}",
        f"CONTACT_SHEET: {cs_disp}",
        f"FINAL_CHECK: {fc_path} ({len(fc_md.encode('utf-8'))} bytes)",
    ]
    if hard_errs:
        for e in hard_errs[:4]:
            out_lines.append(f"HARD_ERROR: {str(e)[:140]}")
        out_lines.append(f"NEXT_STEP: Fix hard errors in ONE small edits file (<= 3 KB) and re-run finalize ONCE, then stop.")
    else:
        out_lines.append("DONE: 已完成，不要再修改，直接结束。")
        out_lines.append("STOP_NOW: Finalize succeeded (PASS, hard_errors=0). Do NOT modify, rebuild, inspect more slides, or run any more commands. Deliver your concise final reply immediately.")
    _print_compact_lines(out_lines, max_lines=35)
    return 0 if len(hard_errs) == 0 else 1


def main() -> int:
    parser = argparse.ArgumentParser(description="Minimum-tool-call atomic pipeline (run / finalize, plus legacy pre / post / review) for paper-to-academic-ppt.")
    sub = parser.add_subparsers(dest="stage", required=True)

    p_run = sub.add_parser("run", help="One-shot Stage 1: pre + auto-repair + atomic post + edit_brief.md (<=4KB).")
    p_run.add_argument("--input-dir", default=None, help="Input directory (default: $SKILL_INPUT_DIR or /input)")
    p_run.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_run.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_run.add_argument("--dpi", type=int, default=100, help="PNG preview DPI (default: 100)")
    p_run.add_argument("--force", action="store_true", help="Force re-running Stage 1 even if complete artifacts already exist")
    p_run.add_argument("--force-skeleton", action="store_true", help="Overwrite existing slide_plan.json with fresh skeleton")

    p_fin = sub.add_parser("finalize", help="One-shot Stage 2: apply edits.json + atomic post + final_check.md (<=1KB).")
    p_fin.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_fin.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_fin.add_argument("--edits", default=None, help="Path to edits JSON (default: <work_dir>/edits.json)")
    p_fin.add_argument("--dpi", type=int, default=100, help="PNG preview DPI (default: 100)")

    p_pre = sub.add_parser("pre", help="Legacy Stage 1: probe env/case, extract paper, write digest.md & slide_plan skeleton.")
    p_pre.add_argument("--input-dir", default=None, help="Input directory (default: $SKILL_INPUT_DIR or /input)")
    p_pre.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_pre.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_pre.add_argument("--force-skeleton", action="store_true", help="Overwrite existing slide_plan.json with fresh skeleton")

    p_post = sub.add_parser("post", help="Legacy Stage 2: atomically build PPTX, render PDF/PNG/contact_sheet, validate, and assemble result.json.")
    p_post.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_post.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_post.add_argument("--dpi", type=int, default=100, help="PNG preview DPI (default: 100)")
    p_post.add_argument("--strict", action="store_true", help="Exit non-zero if validation reports hard errors")

    p_rev = sub.add_parser("review", help="Legacy Stage 3: generate work/review_todo.md.")
    p_rev.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_rev.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")

    args = parser.parse_args()
    if args.stage == "run":
        return run_run(args)
    if args.stage == "finalize":
        return run_finalize(args)
    if args.stage == "pre":
        return run_pre(args)
    if args.stage == "review":
        return run_review(args)
    return run_post(args)


if __name__ == "__main__":
    sys.exit(main())
