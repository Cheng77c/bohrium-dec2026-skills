# `paper-to-academic-ppt` Skill — Usage, Limits & Maintenance

Evidence-anchored academic presentation builder & starting-deck auditor/repairer for research paper PDFs.

## Quickstart

```bash
# Stage 1: Probe environment/case, extract PDF figures, exponent-preserving tables,
#          and main result sections; write <=9.5 KB work/digest.md, zero-error
#          work/slide_plan.json skeleton, and checkpoint output/result.json.
python3 scripts/pipeline.py pre \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output

# (Read /app/work/digest.md and refine /app/work/slide_plan.json with action titles,
#  complete main-section coverage, verbatim verified tables/exponents, and notes.)

# Stage 2: Atomically build PPTX, render PDF + 100-DPI PNGs + contact_sheet.png,
#          run strict validation, copy validation_report.json to output/,
#          and assemble synchronized output/result.json.
python3 scripts/pipeline.py post \
  --work-dir /app/work \
  --output-dir /app/output \
  --dpi 100 \
  --strict

# Stage 3: Generate actionable per-slide factual, binding, table & layout checklist
#          at /app/work/review_todo.md; fix open items in slide_plan.json and re-run
#          `pipeline.py post --strict` (up to 2 rounds while elapsed < 650s).
python3 scripts/pipeline.py review \
  --work-dir /app/work \
  --output-dir /app/output
```

## Runtime Dependencies

- **Required**: Python `>= 3.10`, `python-pptx`, `Pillow`, `numpy`, `lxml`.
- **Recommended PDF extraction**: `PyMuPDF` (`fitz`, primary — enables 260-DPI vector/raster figure cropping, automatic `left`/`right` multi-panel splitting, key-results checklist extraction, and scanned-page detection); falls back automatically to `pdfplumber` → `pypdf` → `pdftotext`.
- **Recommended rendering & audit**: LibreOffice (`soffice`, invoked with `SAL_USE_VCLPLUGIN=svp`), Poppler (`pdftoppm`, `pdffonts`), `pandoc` (optional — enables native PowerPoint OMML `<a14:m>` equations with math-formatted `<mc:Fallback>`). Render-driven PyMuPDF layout QA checks real rendered PDF text/table overlaps (`>1.0 pt`), tight spacing (`<4.0 pt`), out-of-bounds text, and unified `>= 14pt` readable font floors (including `Source:` provenance lines).
- **Zero `cv2` requirement**: All raster figure cropping and pixel audits use pure `Pillow` + `numpy`.

## Known Limits & Honest Degradation

- **Scanned / image-only pages**: Pages with `<80` extractable characters are flagged in `scanned_pages` and auto-propagated into `result.json -> uncertainty`. No OCR is fabricated.
- **Encrypted PDFs**: Password-locked PDFs exit non-zero with `status: "encrypted_pdf"` without inventing claims.
- **Single primary visual per slide**: Each slide supports one primary figure or table plus an optional equation band (`equations[]`) and bottom citation/metric strip (`metric_strip`).
- **Missing host fonts**: Template fonts unavailable on Linux are recorded in `validation_report.json`, `render_record.json`, and `result.json -> uncertainty`; PDF font embedding and tofu/replacement glyphs (`U+FFFD`/`□`) are audited automatically.

## Package Structure & Maintenance

- `SKILL.md` — One-screen 5-step execution checklist for agents.
- `references/workflow_and_qa.md` — On-demand layout, QA, crop override (`--crop-override`), and fallback reference.
- `schemas/` & `rules/` — JSON schemas (`slide_plan.schema.json`, `result_contract.schema.json`) and `presentation_rules.yaml`.
- `scripts/pipeline.py` — Unified `pre` / `post` / `review` orchestrator wrapping `env_and_case.py`, `extract_paper.py`, `build_deck.py`, `render_and_record.py`, `check_deck.py`, and `assemble_result.py`.
- `examples/minimal_example.md` — Illustrative minimal input/output example.
- `THIRD_PARTY_NOTICES.md` — Open-source inspirations and license notices.

When modifying scripts, keep all JSON writes atomic (`common.write_json`), never introduce host-specific paths, case-specific literals, or binary files into `submission/`, and re-verify with the contest package checker plus timed local-disk runs across 16:9, 4:3 minimal, starting-deck, and unseen cross-domain arXiv papers.
