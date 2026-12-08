# Workflow, Layout, QA & Fallback Reference (On-Demand)

Read this file only when troubleshooting a failure, customizing figure crops, or reviewing detailed design/QA rules.

## 1. Two-Stage Atomic Pipeline (`scripts/pipeline.py`)

- `pre` runs `env_and_case.py` + `extract_paper.py`, builds `work/digest.md` (`<= 6 KB`), pre-fills `work/slide_plan.json` (if missing or `--force-skeleton`), and writes an honest checkpoint `output/result.json`.
- `post` atomically runs:
  1. `build_deck.py` — builds `output/presentation.pptx`, exports `evidence_map.json/csv`, reorders `prs.slides._sldIdLst` to match `slide_plan.json`, and runs post-build assertions (body area `>= 3.5 sq in`, bounds, zero draft leaks, zero `>1.0 sq in` overlaps, 1-to-1 slide order).
  2. `render_and_record.py --dpi 100` — exports PDF once via headless `soffice` (`SAL_USE_VCLPLUGIN=svp`, isolated `HOME`, `--timeout 90`, lock cleanup), runs a **render-driven PyMuPDF PDF layout audit** (real text-block & LibreOffice-expanded table-region overlap detection, out-of-bounds, and sub-14pt span detection), renders 100-DPI PNGs into a temp dir with Pillow `.load()` integrity verification before atomic swap into `output/previews/`, builds 3-column `contact_sheet.png`, and runs `int16` pixel blank/border audit + `pdffonts`/`PyMuPDF` font/tofu audit.
  3. `check_deck.py` — integrates the rendered PDF layout audit (escalating real rendered overlaps `>60 sq pt` & OOB to hard errors), verifies schema, evidence locators, figure/table refs, numeric+unit matching (including table cells), verbatim Unicode units, **raw ASCII math lint (`_`/`^`)**, **claim-reference consistency & main-table key-result coverage**, proper-noun grounding, slide order, `>= 14pt` readable font floor (including tables, captions, metric strips, equations), template font fidelity (no Arial/Calibri leaks), effective PPI, title alignment drift, and notes overlap (`<=0.55`).
  4. `assemble_result.py` — atomically writes `output/result.json` mapping all custom `output_contract` keys, auto-propagating `pre`-stage anomalies (`scanned_pages`, missing host fonts) into `uncertainty`, and logging `"original_issue -> resolution"` starting-deck repairs in `change_log`.

## 2. Layout & Typography Rules

- **Placeholder Disambiguation**: `build_deck.py` matches `(idx, type)` against layout placeholders and checks area/position so `DATE`/`FOOTER`/`SLIDE_NUMBER` or narrow bottom strips (`Evidence Citation Bar`, `Metric Highlight Strip`) are NEVER used for main body bullets.
- **Aspect-Ratio Routing**:
  - Wide figures (`ar >= 1.65`) → full-width top-bottom layout (260-DPI crops fill the width cleanly at `>= 200 PPI`; keep bullets to 2 crisp items). Multi-panel wide figures (`ar >= 1.95`) also auto-generate `_left`/`_right` subpanels usable via `visual.subpanel: "left" | "right"`.
  - Narrow/square figures (`ar < 1.65`) → dynamic left-right layout (figure gets 57–62% width).
- **Title Uniformity & Dark Headers**: Content-slide title geometry/alignment is locked across the deck; newly created slides in `starting_deck_adapt` mode inherit existing content-slide title run color (e.g., white `#FFFFFF` on dark header bands).
- **Equations & Inline Math**: `build_deck.py` converts inline `_`/`^` scripts into native DrawingML `<a:rPr baseline="-25000"/"30000"/>` sub/superscript runs across titles, bullets, tables, captions, and equation fallbacks (preserving subscript `-1` as subscript rather than superscript inverse `⁻¹`), and inserts non-breaking spaces in compound units. When `pandoc` is available, `equations[]` wraps native PowerPoint `<a14:m>` in `<mc:AlternateContent>` with a math-formatted `<mc:Fallback>` for LibreOffice.
- **Readable Floors & Font Fidelity**: ALL readable text — body, tables, captions, metric/highlight strips, and equation cards — enforces `>= 14pt` (tables optimize column widths and move excess rows verbatim to speaker notes rather than shrinking `< 14pt`). ONLY the `Source:` provenance line uses `12pt`. New/updated shapes resolve explicitly to the template's installed font (zero `Arial`/`Calibri` leaks).

## 3. Manual Crop Override & Individual Script Fallbacks

Only use individual scripts if `pipeline.py` reports a specific error:
- **Crop adjustment**: `python3 scripts/extract_paper.py --work-dir /app/work --crop-override "fig:1=3:norm:50,80,950,520"` then re-run `pipeline.py post`.
- **Encrypted / Scanned PDF**: Do NOT fabricate missing content; `pipeline.py pre` records `encrypted_pdf` / `scanned_page_detected` automatically into `result.json`.
- **Missing `python-pptx`**: `build_deck.py` degrades honestly to `output/presentation_outline.md` + `presentation_preview.html` and sets `result.json -> status: "partial"`.
- **Missing `soffice`**: `render_and_record.py` records `render_status: "unavailable"` honestly without fabricating previews.
