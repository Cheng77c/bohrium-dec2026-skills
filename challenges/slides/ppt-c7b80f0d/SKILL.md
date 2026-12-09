---
name: paper-to-academic-ppt
description: Convert a research paper PDF into an evidence-anchored, spoken-ready academic PPTX via a strict two-command atomic pipeline (run -> small edits-1.json -> finalize -> stop).
---

# Paper-to-Academic-PPT — Hard Rules & Fixed Pipeline

## HARD RULES (NEVER VIOLATE)

1. **Tool budget: target <= 12 tool calls, HARD CAP <= 20 tool calls total.** Run `pipeline.py run` **ONCE ONLY** (unless it exits non-zero). Run `pipeline.py finalize` **ONCE ONLY** (unless it reports `hard_errors > 0`).
2. **NEVER rewrite or rebuild the deck, NEVER write custom PPT/`python-pptx` scripts, and NEVER manually edit `output/result.json`.** `pipeline.py run` ALREADY builds the valid, template-preserving `output/presentation.pptx`, `output/presentation.pdf`, and `completed` `output/result.json`.
3. **ZERO PDF/PPTX shell mining.** NEVER run `pdftotext`, `fitz`, `sed`, `grep`, or `python3` to inspect `/input/*.pdf`, `output/*.pptx`, `output/result.json`, or `scripts/*.py`. If you need extra paper numbers/figures/tables beyond `work/edit_brief.md`, do **AT MOST ONE** `read` of `work/digest.md` (already extracted & verified).
4. **Modify ONLY via small `work/edits-1.json` (<= 3 KB) + `pipeline.py finalize`.** If splitting edits into `edits-1.json` + `edits-2.json` (<= 3 KB each, max 1 write per turn), write BOTH files BEFORE running `finalize` ONCE. Unlisted slides and unchanged fields (`notes`, `bullets`, `visual`, `table_data`, `evidence`) are preserved automatically.
5. **Max 3 image views (`read_image`) total.** `run` and `finalize` output `work/contact_sheet.png` (all slides in 1–2 overview images). Inspect `work/contact_sheet.png` at most once — NEVER browse individual `slide_NN.png` files.
6. **NEVER write > 3 KB in a single response or file.** Keep reasoning brief — exceeding the 16,384-token per-response cap aborts the entire run with zero output.
7. **STOP IMMEDIATELY once `finalize` prints `STATUS: PASS` (`hard_errors=0`).** Do NOT call any more tools (no extra edits, no `result.json` checks, no extra `finalize`, no extra images).

## Fixed 4-Step Workflow (5–8 Tool Calls Total)

### Step 1 — Run Stage 1 ONCE (1 bash call)
```bash
python3 <skill_dir>/scripts/pipeline.py run --input-dir <INPUT_DIR> --work-dir <WORK_DIR> --output-dir <OUTPUT_DIR>
```
Produces complete `output/presentation.pptx`, `output/presentation.pdf`, `output/result.json` (`status: completed`), `work/contact_sheet.png`, `work/digest.md`, and `work/edit_brief.md` (<= 4 KB). *(Calling `run` again without `--force` exits immediately.)*

### Step 2 — Read `<WORK_DIR>/edit_brief.md` (1 read; optional: 1 read of `<WORK_DIR>/digest.md`, 1 `read_image` of `<WORK_DIR>/contact_sheet.png`)
- Do NOT open `slide_plan.json`, `evidence_index.json`, `scripts/*.py`, or run shell loops on `/input/*.pdf`.

### Step 3 — Write `<WORK_DIR>/edits-1.json` (<= 3 KB, 1 write call)
- Patch ONLY slides/fields you want to improve (omit unchanged fields and untouched slides). If needed, write a second `<= 3 KB` `work/edits-2.json` in the next turn BEFORE running `finalize`.
- Write complete sentences (no `...`, no unclosed parentheses); preserve exact numbers, exponents (`×10⁻⁴`), Unicode units (`μM`, `±`, `°C`), and `(p. N)` locators.
- Supported patch keys:
  - `deck_meta`: `title`, `subtitle`, `authors`, `venue_or_date`, `narrative_arc` (`string[]`), `global_uncertainty` (`string[]`)
  - `slides[]` (`"slide_id": "S02"`): `title` (`<=12` words), `claim`, `append_bullets` (`string[]`), `bullets` / `right_column_bullets` (`string[]`), `metric_strip`, `visual_caption`, `visual` (`{"kind":"figure","ref_id":"Fig. 5"}` auto-resolves cropped image & clears old table data; `{"kind":"table","ref_id":"Table 2"}` binds verified table), `equations` (`[{"label":"Eq. 1","latex":"...","unicode_fallback":"..."}]`), `notes` (`{"transition","emphasis","qa_backup","timing_seconds"}`)

```json
{
  "deck_meta": { "subtitle": "Concise one-line thesis grounded in paper abstract" },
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

### Step 4 — Run Stage 2 (`finalize`) ONCE and STOP (1 bash call)
```bash
python3 <skill_dir>/scripts/pipeline.py finalize --work-dir <WORK_DIR> --output-dir <OUTPUT_DIR>
```
- **If `STATUS: PASS` (`hard_errors=0`)**: **STOP IMMEDIATELY** — call ZERO more tools and reply with `/app/output/presentation.pptx`, `/app/output/presentation.pdf`, `/app/output/result.json`, and the metrics printed by `finalize`.
- **Only if `STATUS: NEEDS_FIX` (`hard_errors > 0`)**: write ONE `<= 3 KB` `work/edits-9.json` fixing ONLY the listed hard error(s), run `finalize` ONCE more, and STOP. Never fabricate missing data from scanned/encrypted PDFs.
