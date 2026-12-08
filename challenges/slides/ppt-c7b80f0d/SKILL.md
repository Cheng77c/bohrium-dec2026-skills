---
name: paper-to-academic-ppt
description: Convert a research paper PDF into an evidence-anchored, spoken-ready academic PPTX (preserving institutional/conference templates or repairing starting decks) via a fast two-stage atomic pipeline with visual contact-sheet QA and strict 900s budget stop-loss.
---

# Paper-to-Academic-PPT — One-Screen Execution Checklist

Use this skill whenever the user asks to turn a research paper PDF into an academic presentation PPTX (new deck, template-preserved deck, or starting-deck audit & repair).

**Hard Rule**: NEVER write ad-hoc extraction or PPTX-building Python scripts unless `scripts/pipeline.py` exits non-zero (in which case follow the fallback printed in its error JSON). NEVER overwrite `presentation.pptx` without running `pipeline.py post` so PPTX, PDF, PNGs, SHA-256 hashes, `render_record.json`, and `result.json` stay 100% synchronized.

## 5-Step Workflow (Target: Baseline Ready < 400s, Hard Stop <= 600s)

1. **Run `pre` stage (probe + extract + `<=6 KB` digest + pre-filled `slide_plan.json` skeleton + checkpoint `result.json`)**:
   ```bash
   python3 scripts/pipeline.py pre --input-dir /input --work-dir /app/work --output-dir /app/output
   ```
2. **Read `work/digest.md` (`<= 6 KB`) and fill `work/slide_plan.json`** (only read `work/evidence_index.json` if a specific table/equation detail is missing from `digest.md`):
   - **Action Titles & Narrative Flow**: Every non-cover slide title must be a declarative takeaway/result (`<= 14` words / `<= 24` CJK chars), NOT a label like `"Method"` or `"Results"`. Lead with **main experimental figures BEFORE summary tables**; when slide budget allows, dedicate the closing slide to **Limitations & Open Problems** instead of cramming them under a figure. Every equation/figure/table cited in a slide's title or claim (e.g., `Eqs. 4–7`, `Fig. 2`) MUST appear on that slide.
   - **Verbatim Grounding, Exact Units & Clean Math**: Every factual claim, hypothesis list, theorem/conjecture statement, number, and unit must correspond directly to a verbatim quote in `digest.md` (or `evidence_index.json`). Cover the main result tables' key rows/numbers (on-slide or verbatim in speaker notes). Preserve exact paper Unicode symbols & units (`μM`, `μm`, `μs`, `±`, `°C`, `×`); `build_deck.py` auto-converts inline `_`/`^` scripts (e.g., `x_i`, `e^(-E)`, `10^4`, `f_{-1}` as subscript) into native PowerPoint sub/superscript runs with zero raw `_`/`^` left behind.
   - **Readability (`>= 14pt` Everywhere) & Sub-Panel Cropping**: All body, table, caption, metric-strip, and equation text renders at `>= 14pt` (ONLY `Source:` line is `12pt`); keep captions concise (`<= 110` chars) and tables compact (`<= 5–6` data rows; extra rows auto-move to speaker notes). When a slide focuses on one half of a wide multi-panel figure marked `[subpanels: left|right]` in `digest.md`, set `visual.subpanel: "left"` or `"right"` for larger, sharper `>= 200 PPI` visuals.
   - **Honest Distinctions**: Flag conceptual/pipeline diagrams with `"is_schematic": true` and `"[Schematic]"` caption prefix; distinguish prior-work baselines from this paper's results; NEVER fabricate data from scanned pages (`scanned_pages` in `digest.md`).
   - **Concise Spoken Density**: 1 crisp `claim` + 2–4 bullets (`<= 18` words each; 2 bullets on wide-figure or table slides). Keep non-duplicative `notes` (`transition`, `emphasis`, `qa_backup`; overlap `<= 0.55`).
   - **Starting-Deck Repair**: Keep pre-filled `operation: "update"` + `source_slide_index` + detected `remove_draft_shapes` for draft slides; eliminate ALL `TBD`/`TODO`/`DRAFT`/`[Placeholder` strings and any figure/table reference absent from `evidence_index.json`.
   - **Equations & Requirements**: Put key equations in `equations[]` (`latex` + `unicode_fallback` + `label`) and map all `task_requirements` in `deck_meta.requirement_mappings`.
3. **Run `post` stage (atomic build → 100-DPI render + `contact_sheet.png` → strict check → `result.json`)**:
   ```bash
   python3 scripts/pipeline.py post --work-dir /app/work --output-dir /app/output
   ```
4. **One-Shot Visual QA & Budget Stop-Loss**:
   - Watch `[BUDGET elapsed=Xs/900s]` in stderr/stdout.
   - **If `elapsed >= 600s`**: **SKIP polish and go straight to Step 5** — `pipeline.py post` has already saved synchronized, valid deliverables and `result.json`.
   - **If `elapsed < 600s`**: Inspect **`output/previews/contact_sheet.png` in 1 single image call** (do NOT open individual `slide_01..09.png` unless one slide is unreadable) and check `post` JSON (`errors`, `warnings`). If any defect exists (overflow, overlap, draft leak, ASCII unit degradation, missing quote), fix `work/slide_plan.json` **at most ONCE** and re-run `python3 scripts/pipeline.py post`.
5. **Finish & Report**: Confirm `output/result.json` has `status: "completed"` (or honest `"partial"` with `limits`), `null_contract_fields: []`, and `hard_error_count == 0`, then report concise paths and verification metrics.

## On-Demand Reference (Read Only If Needed)

- Detailed layout geometry, OMML equation handling, starting-deck run-level edit rules, crop overrides (`--crop-override`), and failure fallback matrix: [references/workflow_and_qa.md](references/workflow_and_qa.md)
- Plan & contract JSON schemas: [schemas/slide_plan.schema.json](schemas/slide_plan.schema.json), [schemas/result_contract.schema.json](schemas/result_contract.schema.json)
- Presentation rules & open-source attributions: [rules/presentation_rules.yaml](rules/presentation_rules.yaml), [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)
