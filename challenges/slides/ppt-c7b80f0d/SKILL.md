---
name: paper-to-academic-ppt
description: Convert a research paper PDF into an evidence-anchored, spoken-ready academic PPTX (preserving institutional/conference templates or repairing starting decks) via a three-stage atomic pipeline (pre / post / review) with per-slide factual verification, contact-sheet visual QA, and 900s budget stop-loss.
---

# Paper-to-Academic-PPT — Execution Checklist

Use this skill whenever the user asks to turn a research paper PDF into an academic presentation PPTX (new deck, template-preserved deck, or starting-deck audit & repair).

**Hard Rule**: NEVER write ad-hoc extraction or PPTX-building Python scripts unless `scripts/pipeline.py` exits non-zero (in which case follow the fallback printed in its error JSON). NEVER overwrite `presentation.pptx` without running `pipeline.py post` so PPTX, PDF, PNGs, SHA-256 hashes, `render_record.json`, and `result.json` stay 100% synchronized. You can invoke `python3 <skill_dir>/scripts/pipeline.py` from any working directory.

## Mandatory 5-Step Loop (Use Budget Up to 650s — Do NOT Stop Early!)

1. **Run `pre` stage (probe + extract + `digest.md` with verbatim tables & main sections + ready-to-render `slide_plan.json` + checkpoint `result.json`)**:
   ```bash
   python3 scripts/pipeline.py pre --input-dir /input --work-dir /app/work --output-dir /app/output
   ```
2. **Read `work/digest.md` completely and refine `work/slide_plan.json`** (consult `work/evidence_index.json` only if a specific equation/table/page detail is missing from `digest.md`):
   - **Preserve Verified Visuals & Exact Tables**: KEEP valid pre-bound `visual.image_path` and verified `visual.table_data` (do NOT replace `image_path` with an invented `fig_id` or move tables to a top-level `table` key). Copy table headers, **exact original row labels**, and numeric cells verbatim from `work/digest.md` — **NEVER strip scientific exponents (`×10⁻⁴`, `×10⁻⁶`)**, **NEVER scramble rows/columns**, and **NEVER invent merged rows or unlabelled derived values without an explicit formula**. If a table is marked `[PARSE UNCERTAIN]`, verify every cell against its verbatim excerpt or `evidence_index.json` before quoting.
   - **Cover ALL Main Sections & Experimental Blocks**: Check Section 4 (`Main Sections & Experimental Blocks`) in `work/digest.md` and ensure EVERY core experimental/result section is represented by at least one dedicated slide or explicit evidence-anchored bullet.
   - **Exact Figure / Theorem / Page Binding**: Check each figure's `caption` and `In-text mention` in `work/digest.md` before binding it to a slide — NEVER attach a figure from one experiment to another experiment's text, NEVER misattribute a Theorem/Proposition letter, and remove any stale appendix locator from `evidence[]` when changing a slide's visual.
   - **Action Titles, Diverse Layouts & Narrative Flow**: Every non-cover slide title must be a crisp 1-line declarative takeaway (`<= 12` words / `<= 22` CJK chars), NOT a section label (`"Method"`, `"Results"`). Vary layouts by content type (figure-led + 2–3 bullets, **at least one native editable main-result table**, two-column comparison, method + equations card, closing limitations/takeaway). Lead with **empirical figures BEFORE summary tables**. Every Eq./Fig./Table cited in a title or claim MUST appear on that slide.
   - **Verbatim Units, Clean Math & `>= 14pt` Everywhere**: Cover `>= 80%` of main-table key numbers **visibly on slides**. Preserve exact Unicode units (`μM`, `μm`, `μs`, `±`, `°C`, `×`); `build_deck.py` auto-converts inline `_`/`^` scripts into native sub/superscripts and renders Greek/math equations with a Greek-complete fallback font. ALL non-master readable text enforces `>= 14pt` while preserving template theme fonts. Keep captions concise (`<= 110` chars) and tables compact (`<= 6` cols, `<= 6` rows). Use `visual.subpanel: "left"` or `"right"` when focusing on one half of a `[subpanels: left|right]` wide figure.
   - **Honest Distinctions, Complete Cover & Spoken Notes**: Cover slide includes title, authors/affiliations, venue/date, and 1-sentence core claim. Flag conceptual diagrams with `"is_schematic": true` + `"[Schematic]"` prefix; distinguish prior-work baselines from this paper's results; NEVER fabricate data from `scanned_pages`. Keep `>= 2` bullets per standard/figure slide (`<= 18` words each) and non-duplicative `notes` (`transition`, `emphasis`, `qa_backup`; `>= 180` chars; lexical overlap `<= 0.55`).
   - **Starting-Deck Repair**: Keep pre-filled `operation: "update"` + `source_slide_index` + `remove_draft_shapes`; eliminate ALL `TBD`/`TODO`/`DRAFT`/`[Placeholder` strings and invalid figure/table refs. Map all `task_requirements` in `deck_meta.requirement_mappings`.
3. **Run `post --strict` (atomic build → 100-DPI render + `contact_sheet.png` → strict validation → `result.json`)**:
   ```bash
   python3 scripts/pipeline.py post --work-dir /app/work --output-dir /app/output --strict
   ```
4. **MANDATORY Self-Review & Fix Loop (Up to 2 Rounds While `elapsed < 650s`)**:
   - Watch `[BUDGET elapsed=Xs/900s]`. **If `elapsed >= 650s`**: STOP polishing immediately and go to Step 5 (valid synchronized deliverables are already saved).
   - **If `elapsed < 650s`**: Run the automated per-slide factual & layout reviewer:
     ```bash
     python3 scripts/pipeline.py review --work-dir /app/work --output-dir /app/output
     ```
   - Read **`work/review_todo.md`** completely AND inspect **`output/previews/contact_sheet.png`** (1 image call).
   - **Do NOT stop early at 100–250s while `work/review_todo.md` still has open `[RED]`, `[UNCOVERED SECTION]`, `[MISMATCH]`, `[TABLE CELL MISMATCH]`, `[SPARSE BOTTOM HALF]`, or `[WARN]` items!** Edit `work/slide_plan.json` to fix EVERY open item (checking exact numbers, scientific exponents, figure/theorem bindings, row labels, missing experiment sections, blank bottom halves, truncated captions, and notes), then re-run `python3 scripts/pipeline.py post --strict`.
   - Repeat `review` → fix → `post --strict` for a **2nd round** if any `[RED]` or `[UNCOVERED SECTION]` item remains and `elapsed < 650s`.
5. **Finish & Report**: Confirm `pipeline.py post` reports `null_contract_fields: []` and `hard_error_count == 0`, and `output/result.json` has `status: "completed"` (or honest `"partial"` with `limits`) and `validation_summary.hard_error_count == 0`, then report concise paths and verification metrics.

## On-Demand Reference (Read Only If Needed)

- Detailed layout geometry, OMML equation handling, starting-deck run-level edit rules, crop overrides (`--crop-override`), and failure fallback matrix: [references/workflow_and_qa.md](references/workflow_and_qa.md)
- Plan & contract JSON schemas: [schemas/slide_plan.schema.json](schemas/slide_plan.schema.json), [schemas/result_contract.schema.json](schemas/result_contract.schema.json)
- Presentation rules & open-source attributions: [rules/presentation_rules.yaml](rules/presentation_rules.yaml), [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)
