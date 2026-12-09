---
name: paper-to-academic-ppt
description: Convert a research paper PDF into an evidence-anchored, spoken-ready academic PPTX (preserving templates or repairing starting decks) via a fast two-command atomic pipeline (run -> small edits-1.json -> finalize) using only shell commands and file read/write.
---

# Paper-to-Academic-PPT — Fast 6-Tool-Call Atomic Workflow

**PLATFORM BUDGETS**: **64 model requests / 900s / 16,384 output tokens per response (including reasoning)**.
- **Keep reasoning short & writes tiny (<= 3 KB per response)**: **NEVER write more than 3 KB in a single response, and emit AT MOST ONE `write_file` call per turn** (NEVER call multiple `write_file` tools in parallel in one turn!). Keep thinking concise — apply the `<= 6` numbered items in `work/edit_brief.md` directly without redesigning the deck.
- **Patch ONLY listed items**: Do NOT edit unlisted slides, and do NOT rewrite baseline `notes`, `bullets`, `visual`, or `evidence` unless a numbered item in `work/edit_brief.md` explicitly names that field (baseline `notes >= 180` chars, `bullets`, `visual`, `table_data`, and `evidence` are already verified).
- **Multi-file edits supported (sequentially, 1 file per turn)**: Usually ONE `work/edits-1.json` (`<= 2.5 KB`) covers all `<= 6` items. If splitting across files (`work/edits-1.json`, `work/edits-2.json`, …), write one `<= 3 KB` file per turn; `apply_edits.py` and `pipeline.py finalize` merge them in filename order. (Any edits file `> 6 KB` is still applied but flagged in `work/final_check.md`.)
- **Basic tools only, ZERO exploration**: Use ONLY shell commands and direct file read/write. Do NOT list directories, search files, or inspect `work/` JSONs/scripts/logs.

## Fixed Workflow (Max 6 Tool Calls)

1. *(Skip if already in context)* **Read `SKILL.md`** — 0–1 read.
2. **Run Stage 1 (`pipeline.py run`)** — 1 shell command (fast in-process env probe, paper/figure/table extraction & caching, skeleton + deterministic auto-repair, single `soffice` PDF + `pdftoppm` PNG render, contrast/overlap/truncation/formula QA, atomic `output/` publish, `work/timing.json`, and self-contained `work/edit_brief.md <= 4 KB`):
   ```bash
   python3 <skill_dir>/scripts/pipeline.py run --input-dir <INPUT_DIR> --work-dir <WORK_DIR> --output-dir <OUTPUT_DIR>
   ```
   *(Substitute exact paths from the task prompt.)*
3. **Read `<WORK_DIR>/edit_brief.md`** — 1 file read (`<= 4 KB`).
   - `edit_brief.md` contains **everything** needed to judge edits: all slide summaries and **at most 6 prioritized edit items** with exact `slide_id`, target fields, original text snippets, and verified paper numbers. **Do NOT open any other file.**
4. **Write ONE small `<WORK_DIR>/edits-1.json` (`<= 3 KB`, 1 `write_file` per turn)** — 1 file write (only if needed, write a second `<= 3 KB` `edits-2.json` in a *separate* turn; never write multiple files in parallel in one turn).
   - **Patch-only merge**: `finalize` merges by `slide_id` (`S01..SNN`). **Patch ONLY the `<= 6` numbered items and their named fields in `edit_brief.md`** — omit unchanged fields and unlisted slides (`notes`, `visual`, `table_data`, `bullets`, `evidence`, `operation`, `source_slide_index` are auto-preserved from the verified baseline). Use `append_bullets: [...]` to add a bullet without rewriting existing bullets.
   - **No truncation**: Write complete, concise sentences (never end with `…`/`...`, never leave unclosed parentheses/brackets). Preserve exact paper numbers, exponents (`×10⁻⁴`), Unicode units (`μM`, `±`, `°C`), and `(p. N)` locators.
   - **Editable field types**:
     - `deck_meta` (`object`): `title` (`string`), `subtitle` (`string`), `authors` (`string`), `venue_or_date` (`string`), `audience` (`string`), `language` (`"en" | "zh" | "bilingual" | "other"`), `narrative_arc` (**`string[]`**), `global_uncertainty` (**`string[]`**).
     - `slides` (**`object[]`**, each with `"slide_id": "S02"`):
       - `title`: `string` (`<= 12` words / `<= 22` CJK chars, declarative action claim)
       - `claim`: `string` (1 concise grounded sentence)
       - `append_bullets`: **`string[]`** (safely appends 1–2 bullets while preserving existing baseline bullets)
       - `bullets` / `right_column_bullets` / `uncertainty`: **`string[]`** (`2–4` crisp items; omit `bullets` when baseline numbers already suffice)
       - `metric_strip`: `string` (1 complete quantitative takeaway line)
       - `visual_caption`: `string` (concise caption; preserve `[Schematic]` on conceptual figures; omit `visual` unless fixing a flagged visual error)
       - `layout_hint`: `"title" | "section" | "title_and_body" | "text_and_figure" | "two_column" | "table_and_takeaway" | "figure_focus" | "conclusion" | "auto"`
       - `role`: `"title" | "problem" | "background" | "contribution" | "method" | "architecture" | "experiment_setup" | "main_result" | "ablation_or_analysis" | "case_study" | "limitation" | "conclusion" | "appendix" | "custom"`
       - `equations`: **`object[]`** (`[{"label": "Eq. 1", "latex": "\\\\rho = ...", "unicode_fallback": "ρ = ..."}]`; double-escape LaTeX backslashes; keep all operators such as `inf`/`sup`)
       - `evidence`: **`object[]`** (`[{"type": "figure|table|section|equation|text|metadata|template_or_deck", "locator": "Table 1, p. 4", "page": 4, "attribution": "this_paper|prior_work|baseline|shared_benchmark|uncertain"}]`)
       - `notes`: `object` (`{"transition": "...", "emphasis": "...", "qa_backup": "...", "timing_seconds": 75}`, `>= 180` chars non-duplicative spoken notes)
   - **Minimal `edits-1.json` example (`<= 3 KB`)**:
     ```json
     {
       "deck_meta": {
         "subtitle": "Concise one-line thesis grounded in paper abstract"
       },
       "slides": [
         {
           "slide_id": "S02",
           "title": "Action Title Stating Core Quantitative Finding",
           "claim": "One complete evidence-grounded takeaway sentence.",
           "append_bullets": ["Uncovered section finding with exact metric (p. 14)."]
         }
       ]
     }
     ```
5. **Run Stage 2 (`pipeline.py finalize`)** — 1 shell command (merges `edits*.json` in filename order, rebuilds & incrementally re-renders only changed slides, validates & publishes `output/` atomically, updates `work/timing.json`, and writes `work/final_check.md <= 1 KB`):
   ```bash
   python3 <skill_dir>/scripts/pipeline.py finalize --work-dir <WORK_DIR> --output-dir <OUTPUT_DIR>
   ```
6. **Read `<WORK_DIR>/final_check.md`** — 1 file read (`<= 1 KB`):
   - If `STATUS: PASS` (`hard_errors: 0`): **STOP IMMEDIATELY** and write your concise final reply (deliverable paths `/app/output/presentation.pptx`, `/app/output/presentation.pdf`, `/app/output/result.json` + metrics from `final_check.md`).
   - If `STATUS: NEEDS_FIX` (`hard_errors > 0`) AND `elapsed < 600s`: write ONE small `work/edits-9.json` (`<= 3 KB`) fixing ONLY the listed hard error(s) and run `pipeline.py finalize` ONCE more, then finish. Never run more than 1 repair cycle.

## Strict Guards

- **DO NOT** read `scripts/*.py`, `rules/*`, `schemas/*`, `references/*`, `work/digest.md`, `work/paper_digest.md`, `work/slide_plan.json`, `work/evidence_index.json`, `work/validation_report.json`, `output/result.json`, or raw PDFs/PNGs unless a script exits non-zero with an unrecoverable error.
- **DO NOT** fabricate missing data from scanned/encrypted PDFs or missing optional dependencies — report documented limits honestly.
- **Automatic Time Budget**: If `finalize` starts at `elapsed >= 600s`, optional steps (per-slide HD PNGs, contact sheet, secondary repair) are skipped automatically to guarantee a `completed` `result.json` before 900s; at `elapsed >= 780s`, the already-complete `output/` from `run` is preserved atomically.
