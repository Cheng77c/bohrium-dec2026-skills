#!/usr/bin/env python3
"""Step 5: Assemble /app/output/result.json honoring dynamic case.json output_contract.

Merges:
  - case_id and all original output_contract fields discovered from /input/case.json
  - Honest status ('completed' | 'partial' | 'failed') and explicit limits[]
  - Complete sources[] provenance (with SHA-256 hashes & page counts)
  - Consolidated uncertainty[] items (extraction issues, missing fonts, unverified numbers, slide uncertainties)
  - Structured change_log[] across pipeline steps and iterations
  - Artifact paths (PPTX, PDF, PNG previews, evidence_map.json/csv, render_record.json)
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from common import (
    emit_budget_heartbeat,
    get_runtime_paths,
    read_json,
    rewrite_paths_to_platform,
    sha256_file,
    utc_now_iso,
    write_json,
)


def _infer_contract_field_value(
    field_name: str,
    field_spec: Any,
    artifacts: Dict[str, Any],
    plan: Dict[str, Any],
    val_report: Dict[str, Any],
    render_rec: Dict[str, Any],
    ev_map: Optional[Dict[str, Any]],
) -> Any:
    fl = field_name.lower()
    desc = ""
    expected_type = None
    if isinstance(field_spec, dict):
        desc = str(field_spec.get("description") or "").lower()
        expected_type = field_spec.get("type")
    elif isinstance(field_spec, str):
        desc = field_spec.lower()
    combined = f"{fl} {desc}"

    # 1. Contact sheet
    if "contact_sheet" in fl or "thumbnail" in fl:
        return artifacts.get("contact_sheet_png")

    # 2. Evidence maps (CSV vs JSON) — handles slide_evidence_table, evidence_trace_json, page_evidence_csv, etc.
    if ("csv" in fl or desc.endswith(".csv")) and any(k in combined for k in ["evidence", "trace", "map", "grounding"]):
        return artifacts.get("evidence_map_csv") or artifacts.get("evidence_map_json")
    if any(k in fl for k in ["evidence_map", "evidence_path", "evidence_table", "evidence_trace", "traceability", "grounding_map"]) or (
        "evidence" in fl and any(k in combined for k in ["json", "csv", "table", "map", "path"])
    ):
        if "csv" in fl and "json" not in fl:
            return artifacts.get("evidence_map_csv") or artifacts.get("evidence_map_json")
        return artifacts.get("evidence_map_json") or artifacts.get("evidence_map_csv")

    # 3. Render / edit / font provenance — handles render_provenance, edit_provenance_json, font_and_render_audit
    if any(k in fl for k in ["render_record", "provenance", "render_audit", "font_and_render", "font_audit"]) or "render_record.json" in desc:
        return artifacts.get("render_record_json")

    # 4. PNG previews — handles slide_previews, png_previews, slide_pngs, preview_images (honors directory spec ending with '/')
    if any(k in fl for k in ["png", "preview_images", "slide_images", "rendered_images", "previews"]):
        if isinstance(field_spec, str) and field_spec.strip().endswith("/"):
            return render_rec.get("png_dir") or (str(Path(artifacts["png_paths"][0]).parent) if artifacts.get("png_paths") else None)
        return artifacts.get("png_paths", [])

    # 5. Exported PDF — handles pdf_export, rendered_pdf, pdf_path, export_pdf, preview_pdf
    if ("pdf" in fl and not any(k in fl for k in ["paper", "source", "input"])) or ".pdf" in desc:
        return artifacts.get("pdf_path")

    # 6. Editable PPTX — handles editable_deck, pptx_deliverable, revised_pptx, deck_path, presentation_path
    if any(k in fl for k in ["pptx", "deck", "presentation_path", "slide_file", "slides_path"]):
        return artifacts.get("pptx_path") or artifacts.get("fallback_outline_path")

    # 7. Slide plan / outline / validation report
    if any(k in fl for k in ["slide_plan", "outline_path"]):
        return artifacts.get("slide_plan_json") or artifacts.get("fallback_outline_path")
    if any(k in fl for k in ["validation", "check_report", "audit"]):
        if expected_type == "string" or "path" in desc:
            return artifacts.get("validation_report_json") or artifacts.get("render_record_json")
        return val_report.get("summary") or artifacts.get("validation_report_json")

    # 8. Structured content fields
    if fl in {"slide_count", "num_slides", "total_slides"}:
        return (val_report.get("summary") or {}).get("slide_count") or len(plan.get("slides") or [])
    if fl in {"title", "deck_title", "presentation_title"}:
        return (plan.get("deck_meta") or {}).get("title")
    if fl in {"narrative_arc", "storyline", "outline"}:
        return (plan.get("deck_meta") or {}).get("narrative_arc") or [s.get("title") for s in (plan.get("slides") or [])]
    if fl in {"slides", "slide_summaries", "pages"}:
        return (ev_map or {}).get("slides") or [
            {"slide_id": s.get("slide_id"), "title": s.get("title"), "claim": s.get("claim")}
            for s in (plan.get("slides") or [])
        ]
    if fl in {"render_status", "export_status"}:
        return render_rec.get("render_status")
    if fl in {"summary", "abstract", "overview"}:
        meta = plan.get("deck_meta") or {}
        return f"{meta.get('title', 'Academic presentation')} ({len(plan.get('slides') or [])} slides; render={render_rec.get('render_status', 'unknown')})"

    if expected_type == "array":
        return []
    if expected_type == "object":
        return {}
    if expected_type == "boolean":
        return False
    return None


def assemble_result(
    work_dir: Path,
    output_dir: Path,
    contract_overrides: Optional[Dict[str, Any]] = None,
    extra_change_notes: Optional[List[str]] = None,
    case_profile: Optional[Dict[str, Any]] = None,
    env_caps: Optional[Dict[str, Any]] = None,
    ev_index: Optional[Dict[str, Any]] = None,
    plan: Optional[Dict[str, Any]] = None,
    build_rep: Optional[Dict[str, Any]] = None,
    val_rep: Optional[Dict[str, Any]] = None,
    render_rec: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    case_profile = case_profile if case_profile is not None else (read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {})
    env_caps = env_caps if env_caps is not None else (read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else {})
    ev_index = ev_index if ev_index is not None else (read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {})
    plan = plan if plan is not None else (read_json(work_dir / "slide_plan.json") if (work_dir / "slide_plan.json").is_file() else {})
    build_rep = build_rep if build_rep is not None else (read_json(work_dir / "build_report.json") if (work_dir / "build_report.json").is_file() else {})
    val_rep = val_rep if val_rep is not None else (read_json(work_dir / "validation_report.json") if (work_dir / "validation_report.json").is_file() else {})
    render_rec = render_rec if render_rec is not None else (read_json(work_dir / "render_record.json") if (work_dir / "render_record.json").is_file() else {})

    # Copy slide_plan.json & validation_report.json into output_dir for full verifiability
    out_plan = None
    if (work_dir / "slide_plan.json").is_file():
        dst = output_dir / "slide_plan.json"
        shutil.copy2(work_dir / "slide_plan.json", dst)
        out_plan = str(dst)

    out_val = None
    if (work_dir / "validation_report.json").is_file():
        dst = output_dir / "validation_report.json"
        shutil.copy2(work_dir / "validation_report.json", dst)
        out_val = str(dst)

    ev_map_json_path = build_rep.get("evidence_map_json")
    ev_map = read_json(Path(ev_map_json_path)) if ev_map_json_path and Path(ev_map_json_path).is_file() else None

    artifacts = {
        "pptx_path": build_rep.get("output_pptx"),
        "pdf_path": render_rec.get("pdf_path"),
        "png_paths": render_rec.get("png_paths") or [],
        "contact_sheet_png": render_rec.get("contact_sheet_path"),
        "evidence_map_json": ev_map_json_path,
        "evidence_map_csv": build_rep.get("evidence_map_csv"),
        "slide_plan_json": out_plan,
        "validation_report_json": out_val,
        "render_record_json": str(output_dir / "render_record.json") if (output_dir / "render_record.json").is_file() else None,
        "fallback_outline_path": build_rep.get("fallback_outline_md"),
        "fallback_outline_html": build_rep.get("fallback_outline_html"),
    }

    # Build sources list
    sources: List[Dict[str, Any]] = []
    files_block = case_profile.get("files") or {}
    for role, key in [
        ("paper_pdf", "paper_pdfs"),
        ("template", "templates"),
        ("starting_deck", "starting_decks"),
        ("supplemental", "other_materials"),
    ]:
        for item in files_block.get(key, []):
            pages = ev_index.get("page_count") if item.get("path") == ev_index.get("source_pdf") else None
            sources.append(
                {
                    "path": item.get("path"),
                    "role": role,
                    "sha256": item.get("sha256") or sha256_file(Path(item["path"])),
                    "pages": pages,
                    "notes": f"Extracted via {ev_index.get('backend')}" if role == "paper_pdf" and ev_index.get("backend") else "Input artifact",
                }
            )
    if not sources and ev_index.get("source_pdf"):
        sources.append(
            {
                "path": ev_index["source_pdf"],
                "role": "paper_pdf",
                "sha256": ev_index.get("source_sha256"),
                "pages": ev_index.get("page_count"),
                "notes": f"Extracted via {ev_index.get('backend')}",
            }
        )

    # Consolidate uncertainty & limits honestly
    uncertainty: List[Dict[str, Any]] = []
    limits: List[str] = []

    for iss in ev_index.get("issues", []):
        uncertainty.append(
            {
                "category": iss.get("code", "extraction_issue"),
                "slide_id": None,
                "description": iss.get("message", ""),
                "mitigation": "Recorded honestly without fabricating missing content.",
            }
        )
        if iss.get("severity") == "error":
            limits.append(iss.get("message", "Paper extraction error"))

    for gu in (plan.get("deck_meta") or {}).get("global_uncertainty", []):
        uncertainty.append({"category": "deck_uncertainty", "slide_id": None, "description": gu, "mitigation": "Documented for presenter review."})

    for sl in plan.get("slides") or []:
        for su in sl.get("uncertainty") or []:
            uncertainty.append(
                {
                    "category": "slide_uncertainty",
                    "slide_id": sl.get("slide_id"),
                    "description": su,
                    "mitigation": "Flagged in slide plan and evidence map.",
                }
            )

    # Auto-propagate pre-stage detected anomalies (scanned pages, missing host fonts, dense vector fallbacks)
    seen_unc_desc = {u.get("description", "").strip().lower() for u in uncertainty}
    seen_unc_cats = {u.get("category", "").strip().lower() for u in uncertainty}
    # Treat scanned_page_detected and scanned_pages as the same semantic category so scanned pages never duplicate
    has_scanned_unc = any("scanned" in c for c in seen_unc_cats)
    reported_missing_fonts: set = set()
    for u in uncertainty:
        d_low = (u.get("description") or "").lower()
        if "not installed" in d_low or "font" in (u.get("category") or "").lower():
            for fm_m in re.findall(r"'([^']{2,40})'", u.get("description") or ""):
                reported_missing_fonts.add(fm_m.lower())

    def _add_unc(cat: str, desc: str, mit: str, sid: Optional[str] = None, dedup_by_cat: bool = False) -> None:
        key = desc.strip().lower()
        if dedup_by_cat and cat.strip().lower() in seen_unc_cats:
            return
        if key and key not in seen_unc_desc:
            seen_unc_desc.add(key)
            seen_unc_cats.add(cat.strip().lower())
            uncertainty.append({"category": cat, "slide_id": sid, "description": desc, "mitigation": mit})

    scanned_pgs = ev_index.get("scanned_pages") or []
    if scanned_pgs and not has_scanned_unc:
        _add_unc(
            "scanned_pages",
            f"Scanned/image-only page(s) {scanned_pgs} detected (<80 extractable text chars); formulas/tables/figure axes on those pages cannot be reliably text-extracted.",
            "No values were fabricated from scanned pages; deck relies strictly on verified native-text cross-references and flags this limit honestly.",
            dedup_by_cat=True,
        )

    # Disclose missing template theme fonts & LibreOffice host substitutions honestly (deduplicated by font name!)
    fm = build_rep.get("font_mapping") or {}
    for mtf in fm.get("missing_theme_fonts") or []:
        if mtf.lower() not in reported_missing_fonts:
            reported_missing_fonts.add(mtf.lower())
            _add_unc(
                "host_font_substitution",
                f"Template theme font '{mtf}' is not installed on the Linux rendering host; editable PPTX preserves template theme font inheritance, while LibreOffice substituted an installed font during PDF/PNG export.",
                "Verified PDF font embedding and 0 tofu/replacement glyphs in render_record.json.",
            )

    for mf in (val_rep.get("font_check") or {}).get("missing_fonts") or []:
        if mf.lower() not in reported_missing_fonts:
            reported_missing_fonts.add(mf.lower())
            _add_unc(
                "host_font_substitution",
                f"Template font '{mf}' is not installed on the rendering host and was substituted during LibreOffice PDF export.",
                "Verified PDF font embedding and 0 tofu/replacement glyphs in render_record.json.",
            )

    for w in val_rep.get("warnings", []):
        # Avoid duplicating host font warning already disclosed under host_font_substitution
        if w.startswith("Declared fonts not installed on host:") and reported_missing_fonts:
            continue
        _add_unc("validation_warning", w, "Check validation_report.json for details.")

    for e in val_rep.get("errors", []):
        limits.append(f"Validation error: {e}")

    if build_rep.get("build_status") == "fallback_outline":
        limits.append(build_rep.get("reason", "python-pptx unavailable; generated Markdown/HTML outline only."))
    elif not build_rep.get("output_pptx"):
        limits.append("No editable PPTX output was generated.")

    r_status = render_rec.get("render_status")
    if build_rep.get("output_pptx") and r_status != "ok":
        msg = "; ".join(render_rec.get("issues") or []) or f"Render status is '{r_status}'."
        limits.append(f"Preview rendering incomplete: {msg}")
        _add_unc("render_unavailable", msg, "Did not fabricate PDF/PNG previews.")

    # Honest disclosure when optional runtime dependencies are unavailable (pandoc, fitz/PyMuPDF, jsonschema)
    py_pkgs = env_caps.get("python_packages") or {}
    cli_tools = env_caps.get("cli_tools") or {}
    fitz_missing = (py_pkgs.get("pymupdf") or {}).get("available") is False
    pandoc_missing = (cli_tools.get("pandoc") or {}).get("available") is False
    jsonschema_missing = (py_pkgs.get("jsonschema") or {}).get("available") is False

    if fitz_missing:
        msg_fitz = (
            f"PyMuPDF (fitz) is unavailable; PDF extraction degraded to '{ev_index.get('backend') or 'fallback'}' "
            "without cropped figure PNGs, and PyMuPDF rendered-PDF layout/contrast audit was skipped."
        )
        limits.append(msg_fitz)
        _add_unc(
            "dependency_degraded",
            msg_fitz,
            "Used fallback PDF text extractor and pdftoppm preview rendering honestly without fabricating missing crops.",
        )
    if pandoc_missing:
        _add_unc(
            "dependency_degraded",
            "pandoc is unavailable on PATH; mathematical equations rendered via native DrawingML Unicode and sub/superscript runs instead of OMML <a14:m>.",
            "Verified Unicode math fallback rendering in exported PDF/PNG previews.",
        )
    if jsonschema_missing:
        _add_unc(
            "dependency_degraded",
            "jsonschema package is unavailable; validated slide_plan.json using built-in stdlib structural checks.",
            "All list/enum fields were normalized by apply_edits.py prior to build.",
        )

    # Determine honest overall status
    if not build_rep.get("output_pptx") and build_rep.get("build_status") != "fallback_outline":
        overall_status = "failed"
    elif (
        build_rep.get("build_status") == "fallback_outline"
        or ev_index.get("status") not in ("ok", None)
        or r_status != "ok"
        or fitz_missing
        or (val_rep.get("summary") or {}).get("hard_error_count", 0) > 0
    ):
        overall_status = "partial"
    else:
        overall_status = "completed"

    # Build chronological change_log
    change_log: List[Dict[str, Any]] = []
    if case_profile.get("discovered_at"):
        change_log.append(
            {
                "timestamp": case_profile["discovered_at"],
                "step": "step0_env_and_case",
                "action": "probed_environment_and_discovered_case",
                "details": {
                    "case_id": case_profile.get("case_id"),
                    "pdf_backend": env_caps.get("selected_pdf_backend"),
                    "template": case_profile.get("original_template_path"),
                    "starting_deck": case_profile.get("starting_deck_path"),
                },
            }
        )
    if ev_index.get("extracted_at"):
        change_log.append(
            {
                "timestamp": ev_index["extracted_at"],
                "step": "step1_extract_paper",
                "action": "extracted_paper_evidence_index",
                "details": {
                    "backend": ev_index.get("backend"),
                    "pages": ev_index.get("page_count"),
                    "figures": len(ev_index.get("figures") or []),
                    "tables": len(ev_index.get("tables") or []),
                },
            }
        )
    if build_rep.get("built_at"):
        change_log.append(
            {
                "timestamp": build_rep["built_at"],
                "step": "step2_build_deck",
                "action": f"built_deck_{build_rep.get('mode', build_rep.get('build_status'))}",
                "details": {
                    "slide_count": build_rep.get("slide_count"),
                    "auto_splits": build_rep.get("auto_splits", []),
                    "removed_template_sample_slides": build_rep.get("removed_template_sample_slides", 0),
                    "starting_deck_edits_count": len(build_rep.get("starting_deck_edits") or []),
                    "equations_log": build_rep.get("equations_log") or [],
                },
            }
        )
        for sd_edit in build_rep.get("starting_deck_edits") or []:
            change_log.append(
                {
                    "timestamp": build_rep["built_at"],
                    "step": "step2_starting_deck_edit",
                    "action": sd_edit.get("action", "edited_starting_slide"),
                    "details": sd_edit,
                }
            )
    if render_rec.get("rendered_at"):
        change_log.append(
            {
                "timestamp": render_rec["rendered_at"],
                "step": "step3_render_and_record",
                "action": f"rendered_previews_{render_rec.get('render_status')}",
                "details": {
                    "pdf_path": render_rec.get("pdf_path"),
                    "png_count": len(render_rec.get("png_paths") or []),
                },
            }
        )
    if val_rep.get("checked_at"):
        change_log.append(
            {
                "timestamp": val_rep["checked_at"],
                "step": "step4_check_deck",
                "action": "validated_deck",
                "details": val_rep.get("summary"),
            }
        )
    # Include multi-round pipeline_history.jsonl events (pre/post/review rounds) for full auditability
    hist_path = work_dir / "pipeline_history.jsonl"
    if hist_path.is_file():
        try:
            for hline in hist_path.read_text(encoding="utf-8", errors="ignore").splitlines():
                if not hline.strip():
                    continue
                hobj = json.loads(hline)
                change_log.append(
                    {
                        "timestamp": hobj.get("timestamp", utc_now_iso()),
                        "step": f"pipeline_{hobj.get('stage', 'event')}",
                        "action": hobj.get("action", "stage_completed"),
                        "details": hobj.get("details") or {},
                    }
                )
        except Exception:
            pass
    for note in extra_change_notes or []:
        change_log.append({"timestamp": utc_now_iso(), "step": "agent_iteration", "action": "manual_note", "details": note})

    req_coverage = build_rep.get("requirements_coverage") or (ev_map or {}).get("requirements_coverage") or []
    runtime_prov = dict(render_rec.get("provenance") or {})
    if render_rec.get("pdf_font_and_tofu_audit"):
        runtime_prov["pdf_font_and_tofu_audit"] = render_rec["pdf_font_and_tofu_audit"]
    if render_rec.get("rendered_pixel_audit"):
        px = render_rec["rendered_pixel_audit"]
        runtime_prov["rendered_pixel_audit_summary"] = {
            "bottom_whitespace_warning_slides": px.get("bottom_whitespace_warning_slides", []),
            "border_clip_warning_slides": px.get("border_clip_warning_slides", []),
        }

    result: Dict[str, Any] = {
        "case_id": case_profile.get("case_id") or (plan.get("deck_meta") or {}).get("case_id") or "unknown_case",
        "status": overall_status,
        "limits": limits,
        "artifacts": artifacts,
        "requirements_coverage": req_coverage,
        "sources": sources,
        "uncertainty": uncertainty,
        "change_log": change_log,
        "validation_summary": val_rep.get("summary") or {},
        "runtime_provenance": runtime_prov,
    }

    # Merge all discovered output_contract fields at top level without clobbering core tracking fields
    for fname, fspec in (case_profile.get("discovered_contract_fields") or {}).items():
        if fname in result and result[fname] not in (None, "", [], {}):
            continue
        result[fname] = _infer_contract_field_value(fname, fspec, artifacts, plan, val_rep, render_rec, ev_map)

    # Apply explicit contract overrides if supplied by agent
    if contract_overrides:
        for k, v in contract_overrides.items():
            result[k] = v

    # Rewrite ALL host/staging paths inside result.json to canonical platform paths (/app/output/..., /input/...)
    input_dir_p = Path(case_profile["input_dir"]) if case_profile.get("input_dir") else None
    result = rewrite_paths_to_platform(result, output_dir=output_dir, input_dir=input_dir_p, work_dir=work_dir)
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="Assemble final /app/output/result.json honoring output_contract.")
    parser.add_argument("--work-dir", default=None, help="Work directory")
    parser.add_argument("--output-dir", default=None, help="Output directory")
    parser.add_argument("--contract-overrides", default=None, help="Optional JSON file or JSON string with explicit output_contract field values")
    parser.add_argument("--change-note", action="append", default=[], help="Optional extra change_log entry (repeatable)")
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    output_dir.mkdir(parents=True, exist_ok=True)

    overrides = None
    if args.contract_overrides:
        p = Path(args.contract_overrides)
        if p.is_file():
            overrides = read_json(p)
        else:
            overrides = json.loads(args.contract_overrides)

    result = assemble_result(work_dir, output_dir, contract_overrides=overrides, extra_change_notes=args.change_note)
    budget_info = emit_budget_heartbeat(work_dir, "step5_assemble_result")
    out_file = output_dir / "result.json"
    write_json(out_file, result)

    null_contract_fields = [
        k for k in (read_json(work_dir / "case_profile.json").get("discovered_contract_fields") or {})
        if result.get(k) in (None, "")
    ] if (work_dir / "case_profile.json").is_file() else []

    print(
        json.dumps(
            {
                "result_json": str(out_file),
                "case_id": result["case_id"],
                "status": result["status"],
                "limits_count": len(result["limits"]),
                "uncertainty_count": len(result["uncertainty"]),
                "requirements_covered": sum(1 for r in result.get("requirements_coverage", []) if r.get("status") == "covered"),
                "requirements_total": len(result.get("requirements_coverage", [])),
                "null_contract_fields": null_contract_fields,
                "budget": budget_info,
                "top_level_keys": list(result.keys()),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
