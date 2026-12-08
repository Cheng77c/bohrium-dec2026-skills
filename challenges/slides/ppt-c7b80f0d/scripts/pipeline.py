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
    read_json,
    utc_now_iso,
    write_json,
)

MAX_DIGEST_BYTES = 6000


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

    # Figures & Tables catalog
    lines.append("")
    lines.append("## 4. Verified Figures & Tables")
    for f in (ev_index.get("figures") or [])[:12]:
        tag = "SCHEMATIC" if f.get("is_schematic_likely") else "DATA"
        dims = f"{f.get('image_width_px', 0)}x{f.get('image_height_px', 0)}, ar={f.get('aspect_ratio', '?')}" if f.get("image_path") else "not_cropped"
        sub_tag = " [subpanels: left|right]" if f.get("subpanels") else ""
        cap = (f.get("caption") or "").replace("\n", " ")[:74]
        lines.append(f"- **{f['display_id']}** (`{f['canonical_id']}`, p.{f['page']}, {tag}, {dims}{sub_tag}) `{f.get('image_path') or ''}`: {cap}")
    krc_tables = {t.get("canonical_id"): t.get("key_numbers") or [] for t in ((ev_index.get("key_results_checklist") or {}).get("tables") or [])}
    for t in (ev_index.get("tables") or [])[:8]:
        cap = (t.get("caption") or "").replace("\n", " ")[:72]
        knums = krc_tables.get(t.get("canonical_id")) or []
        k_str = f" | key nums: {', '.join(knums[:6])}" if knums else ""
        lines.append(f"- **{t['display_id']}** (`{t['canonical_id']}`, p.{t['page']}): {cap}{k_str}")

    # Verbatim-quotable snippets & exact Unicode units
    obs_units = ev_index.get("observed_unicode_units") or []
    lines.append("")
    lines.append("## 5. Verbatim Quotes & Exact Units (Preserve Verbatim!)")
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
    lines.append("## 6. Key Quantitative Facts (Sampled)")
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
        if q_added >= 18:
            break

    # Enforce <= 6 KB UTF-8 byte cap cleanly line-by-line
    out_lines: List[str] = []
    used_bytes = 0
    for ln in lines:
        b = len((ln + "\n").encode("utf-8"))
        if used_bytes + b > MAX_DIGEST_BYTES - 120:
            out_lines.append("... (truncated to stay <= 6 KB; inspect work/evidence_index.json for full page text)")
            break
        out_lines.append(ln)
        used_bytes += b
    return "\n".join(out_lines) + "\n"


def _build_slide_plan_skeleton(
    case_profile: Dict[str, Any],
    ev_index: Dict[str, Any],
    start_profile: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """Generate a pre-filled schema-valid slide_plan.json skeleton so the model edits claims/bullets cleanly."""
    c = case_profile.get("constraints") or {}
    max_slides = c.get("max_slides") or 8
    target_n = min(max_slides, 9)
    figs = [f for f in (ev_index.get("figures") or []) if f.get("image_path")]
    tabs = ev_index.get("tables") or []

    global_unc: List[str] = []
    if ev_index.get("scanned_pages"):
        global_unc.append(
            f"Scanned/image-only page(s) {ev_index['scanned_pages']} detected (<80 text chars); no formulas or numbers were fabricated from scanned pages."
        )
    for ur in (c.get("uncertainty_rules") or [])[:3]:
        v = ur.get("value")
        if isinstance(v, str) and len(v) < 220:
            global_unc.append(v)

    req_maps = [
        {
            "req_id": r.get("req_id", f"R{i:02d}"),
            "requirement": r.get("requirement", ""),
            "covered_by_slides": ["S01"],
            "status": "covered",
        }
        for i, r in enumerate(case_profile.get("task_requirements") or [], start=1)
    ]

    slides: List[Dict[str, Any]] = []
    existing = (start_profile or {}).get("existing_slides") or []

    if existing:
        for idx, es in enumerate(existing[:target_n]):
            sid = f"S{idx + 1:02d}"
            role = "title" if idx == 0 else ("problem" if idx == 1 else ("method" if idx == 2 else "main_result"))
            hint = "title" if idx == 0 else ("table_and_takeaway" if es.get("table_count", 0) > 0 else "text_and_figure")
            sl_obj: Dict[str, Any] = {
                "slide_id": sid,
                "role": role,
                "operation": "update",
                "source_slide_index": es["index"],
                "layout_hint": hint,
                "title": ev_index.get("title", "Title")[:110] if idx == 0 else f"Action Title for Slide {idx + 1} (Rewrite from digest.md)",
                "claim": "Replace with single declarative claim backed by digest.md.",
                "bullets": ["Replace with concise bullet (<=18 words, exact Unicode units & page cite)."],
                "visual": {"kind": "none"},
                "evidence": [{"type": "section", "locator": "p. 1", "page": 1, "quote": "Replace with verbatim paper snippet.", "attribution": "this_paper"}],
                "notes": {
                    "transition": "Replace with spoken transition.",
                    "emphasis": "Replace with key verbal emphasis (do not repeat bullets).",
                    "qa_backup": "Replace with conditions/Q&A backup.",
                    "timing_seconds": 75,
                },
            }
            if es.get("draft_shape_names"):
                sl_obj["remove_draft_shapes"] = list(es["draft_shape_names"])
            slides.append(sl_obj)
        while len(slides) < target_n:
            idx = len(slides)
            slides.append(
                {
                    "slide_id": f"S{idx + 1:02d}",
                    "role": "limitation" if idx == target_n - 1 else "main_result",
                    "operation": "create",
                    "layout_hint": "text_and_figure",
                    "title": f"Action Title for Slide {idx + 1} (Rewrite from digest.md)",
                    "claim": "Replace with single declarative claim backed by digest.md.",
                    "bullets": ["Replace with concise bullet (<=18 words, exact Unicode units & page cite)."],
                    "visual": {"kind": "none"},
                    "evidence": [{"type": "section", "locator": "p. 1", "page": 1, "quote": "Replace with verbatim paper snippet.", "attribution": "this_paper"}],
                    "notes": {
                        "transition": "Replace with spoken transition.",
                        "emphasis": "Replace with key verbal emphasis.",
                        "qa_backup": "Replace with limitations/Q&A backup.",
                        "timing_seconds": 75,
                    },
                }
            )
    else:
        roles = ["title", "problem", "method"] + ["main_result"] * max(0, target_n - 4) + ["conclusion"]
        roles = roles[:target_n]
        fig_cursor = 0
        for idx, role in enumerate(roles):
            sid = f"S{idx + 1:02d}"
            vis: Dict[str, Any] = {"kind": "none"}
            hint = "title" if role == "title" else "title_and_body"
            if role in ("method", "main_result") and fig_cursor < len(figs):
                f = figs[fig_cursor]
                fig_cursor += 1
                hint = "text_and_figure"
                vis = {
                    "kind": "figure",
                    "ref_id": f["display_id"],
                    "image_path": f["image_path"],
                    "caption": f"{'[Schematic] ' if f.get('is_schematic_likely') else ''}{f['display_id']} (p. {f['page']}): {(f.get('caption') or '')[:120]}",
                    "is_schematic": bool(f.get("is_schematic_likely", False)),
                }
            elif role == "conclusion" and tabs:
                hint = "table_and_takeaway"
            slides.append(
                {
                    "slide_id": sid,
                    "role": role,
                    "layout_hint": hint,
                    "title": ev_index.get("title", "Title")[:110] if idx == 0 else f"Action Title for {sid} ({role})",
                    "claim": "Replace with single declarative takeaway claim backed by digest.md.",
                    "bullets": ["Replace with concise spoken bullet (<=18 words, verbatim Unicode units & page cite)."],
                    "visual": vis,
                    "evidence": [{"type": "section", "locator": "p. 1", "page": 1, "quote": "Replace with verbatim quote from digest.md.", "attribution": "this_paper"}],
                    "notes": {
                        "transition": "Replace with spoken transition.",
                        "emphasis": "Replace with key verbal emphasis (non-duplicative).",
                        "qa_backup": "Replace with method conditions or Q&A backup.",
                        "timing_seconds": 80,
                    },
                }
            )

    return {
        "deck_meta": {
            "case_id": case_profile.get("case_id") or "unknown_case",
            "title": ev_index.get("title") or "Untitled Paper",
            "subtitle": "",
            "authors": "",
            "venue_or_date": "",
            "language": c.get("language") or "en",
            "audience": c.get("audience") or "Academic Seminar",
            "duration_minutes": c.get("duration_minutes"),
            "max_slides": max_slides,
            "paper_source": case_profile.get("primary_paper_pdf") or "",
            "template_used": case_profile.get("original_template_path"),
            "starting_deck_used": case_profile.get("starting_deck_path"),
            "narrative_arc": ["Problem", "Method", "Main Evidence", "Analysis/Boundaries", "Conclusion"],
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

    # Copy validation_report.json into output_dir for full auditability
    vr_work = work_dir / "validation_report.json"
    if vr_work.is_file():
        shutil.copy2(vr_work, output_dir / "validation_report.json")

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

    hard_errs = val_rep.get("errors") or []
    warns = val_rep.get("warnings") or []
    elapsed_tot = budget.get("elapsed_seconds", 0)
    if elapsed_tot >= 600:
        next_action = "SKIP_POLISH_FINISH_NOW (elapsed >= 600s; valid synchronized deliverables already saved)"
    elif not hard_errs and not warns:
        next_action = "INSPECT_CONTACT_SHEET_AND_FINISH (0 errors, 0 warnings)"
    else:
        next_action = "INSPECT_CONTACT_SHEET_AND_FIX_ONCE (at most 1 targeted slide_plan.json fix, then re-run pipeline.py post)"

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
        "qa_metrics": {
            "rendered_overlaps": val_sum.get("rendered_overlap_count", 0),
            "rendered_sub_14pt_elements": val_sum.get("rendered_sub_14pt_elements", 0),
            "pptx_tiny_font_slides": val_sum.get("tiny_font_slides", 0),
            "raw_ascii_math_tokens": val_sum.get("raw_ascii_math_tokens_total", 0),
            "claim_ref_gaps": val_sum.get("claim_ref_gaps_count", 0),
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


def main() -> int:
    parser = argparse.ArgumentParser(description="Two-stage atomic pipeline for paper-to-academic-ppt.")
    sub = parser.add_subparsers(dest="stage", required=True)

    p_pre = sub.add_parser("pre", help="Probe env/case, extract paper, write <=6KB digest.md, slide_plan skeleton & checkpoint result.json.")
    p_pre.add_argument("--input-dir", default=None, help="Input directory (default: $SKILL_INPUT_DIR or /input)")
    p_pre.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_pre.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_pre.add_argument("--force-skeleton", action="store_true", help="Overwrite existing slide_plan.json with fresh skeleton")

    p_post = sub.add_parser("post", help="Atomically build PPTX, render PDF/PNG/contact_sheet, validate, and assemble result.json.")
    p_post.add_argument("--work-dir", default=None, help="Work directory (default: $SKILL_WORK_DIR or /app/work)")
    p_post.add_argument("--output-dir", default=None, help="Output directory (default: $SKILL_OUTPUT_DIR or /app/output)")
    p_post.add_argument("--dpi", type=int, default=100, help="PNG preview DPI (default: 100)")
    p_post.add_argument("--strict", action="store_true", help="Exit non-zero if validation reports hard errors")

    args = parser.parse_args()
    if args.stage == "pre":
        return run_pre(args)
    return run_post(args)


if __name__ == "__main__":
    sys.exit(main())
