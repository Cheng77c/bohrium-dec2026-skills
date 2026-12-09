# `paper-to-academic-ppt` Skill — Usage, Limits & Maintenance

Evidence-anchored academic presentation builder & starting-deck auditor/repairer for research paper PDFs, engineered for the fast two-command atomic workflow (`run` → small `edits-1.json` → `finalize`) using only shell commands and direct file read/write under 64-request / 900s / 16384-token-per-response platform budgets.

## Quickstart (Two-Command Atomic Flow)

```bash
# Stage 1: One-shot deterministic run — probes env/case, extracts paper/figures/tables,
#          builds skeleton, auto-repairs coverage/contrast/overlap/truncation/tables/notes,
#          atomically builds + renders + validates + publishes complete output/,
#          and writes <= 4 KB work/edit_brief.md.
python3 scripts/pipeline.py run \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output

# (Agent reads ONLY /app/work/edit_brief.md (<= 4 KB, <= 6 prioritized items) and writes
#  small <= 3 KB /app/work/edits-1.json (optionally split into edits-2.json, ...) patching only listed items.)

# Stage 2: One-shot finalize — merges edits*.json in filename order with forgiving normalization
#          (protecting verified figures/tables/starting-deck ops), incrementally re-renders only
#          changed slides, validates + publishes output/ atomically, and writes <= 1 KB work/final_check.md.
python3 scripts/pipeline.py finalize \
  --work-dir /app/work \
  --output-dir /app/output
```

## Runtime Dependencies & Honest Degradation

- **Core**: Python `>= 3.10`, `python-pptx`, `Pillow`, `numpy`, `lxml`.
- **PDF extraction**: `PyMuPDF` (`fitz`, primary — enables 200-DPI figure cropping, multi-panel splitting, bbox table parsing, and rendered-PDF layout/contrast auditing); degrades automatically to `pdfplumber` → `pypdf` → `pdftotext` when `fitz` is absent, recording honest `status: "partial"` and explicit degradation limits in `/app/output/result.json`.
- **Rendering & QA**: LibreOffice (`soffice` with `SAL_USE_VCLPLUGIN=svp`), Poppler (`pdftoppm`, `pdffonts`, `pdfinfo`), `pandoc` (optional — enables native PowerPoint OMML `<a14:m>` equations; when absent, degrades cleanly to DrawingML Unicode + native sub/superscript runs with disclosure in `uncertainty`).
- **Schema validation**: `jsonschema` (optional — validates `slide_plan.json` against Draft 2020-12 schema; when absent, degrades cleanly to built-in stdlib structural checks).
- **Zero `cv2` requirement**: All raster figure cropping and pixel audits use pure `Pillow` + `numpy`.

## Known Limits & Quality Guarantees

- **Contrast & readability (`>= 4.5:1` WCAG)**: All self-drawn shapes, metric strips, captions, and textboxes explicitly set high-contrast text colors against their fill/background; post-render PDF/PNG contrast audit fails hard on `< 4.5:1` text.
- **No silent truncation**: Complete-sentence trimming prevents trailing `…`/`...`, unbalanced brackets/parentheses, and dangling half-sentences; validator marks any truncation defect as a hard error.
- **Overlap & formula fidelity**: Post-render audit checks image-text, image-table, text-text, and table-caption overlaps (`> 1 pt` / `> 16 sq pt`) and verifies rendered formula symbol counts & critical operators (`inf`/`sup`/`min`/`max`/`∑`/`∫`).
- **Generic cmap glyph fallback**: Uses TrueType/OpenType `cmap` inspection (no hardcoded font special-cases) to route only uncovered glyphs to installed fallback fonts while keeping covered prose on template theme fonts.
- **Platform paths**: `/app/output/result.json` always normalizes artifact paths to canonical `/app/output/...` and `/input/...` paths.
- **Scanned / encrypted PDFs**: Pages with `< 80` extractable characters are flagged in `scanned_pages` and propagated to `result.json -> uncertainty` without fabricating content; encrypted PDFs degrade honestly.

## Package Structure

- `SKILL.md` — Fixed 6-step `run → edits.json → finalize` execution protocol with exact field types and minimal example.
- `references/workflow_and_qa.md` — Detailed layout, QA, crop override, and fallback reference.
- `schemas/` & `rules/` — `slide_plan.schema.json`, `result_contract.schema.json`, and `presentation_rules.yaml`.
- `scripts/pipeline.py` — Unified `run` / `finalize` orchestrator with staging-dir atomic commit and budget stop-loss.
- `scripts/apply_edits.py` — Forgiving `edits.json` patcher, schema normalizer, deterministic auto-repair engine, and compact `edit_brief.md` (`<= 4 KB`) / `final_check.md` (`<= 1 KB`) generators.
- `scripts/env_and_case.py`, `extract_paper.py`, `build_deck.py`, `render_and_record.py`, `check_deck.py`, `assemble_result.py`, `common.py` — Core modular stages.
- `examples/minimal_example.md` — Illustrative `run → edits.json → finalize` example.
- `THIRD_PARTY_NOTICES.md` — Open-source inspirations and license notices.
