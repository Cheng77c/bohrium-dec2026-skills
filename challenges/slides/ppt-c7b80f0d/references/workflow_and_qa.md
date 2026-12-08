# Workflow, Layout, QA & Fallback Reference (On-Demand)

Read this file only when troubleshooting a failure, customizing figure crops, or reviewing detailed design/QA rules.

## 1. Three-Stage Atomic Pipeline (`scripts/pipeline.py`)

- `pre` runs `env_and_case.py` + `extract_paper.py` (bbox-aligned booktabs table parser with span-level scientific exponent reconstruction `×10⁻⁴`, `in_text_mentions`, `result_sections`, author/venue parsing, limitation snippets, and numbered equations), builds `work/digest.md` (`<= 9.5 KB`, including `Main Sections & Experimental Blocks` and verbatim verified Markdown tables), pre-fills a zero-error, main-body-only `work/slide_plan.json`, and writes an honest checkpoint `output/result.json`.
- `post` atomically runs:
  1. `build_deck.py` — loads `rules/presentation_rules.yaml`, builds `output/presentation.pptx` with zero silent content loss (dynamic 2-column split on single-body-placeholder templates, standalone `metric_strip` fallback, Greek-complete `DejaVu Serif/Sans` `<mc:Fallback>` for equations, abbreviation-safe `_concise_caption`, whole-token `Source:` budgeting), exports `evidence_map.json/csv`, reorders `prs.slides._sldIdLst` to match `slide_plan.json`, and runs post-build assertions.
  2. `render_and_record.py --dpi 100` — exports PDF once via headless `soffice` (`SAL_USE_VCLPLUGIN=svp`, isolated `HOME`, `--timeout 90`, lock cleanup), runs a **render-driven PyMuPDF PDF layout audit** (`>1.0pt` overlaps, `<4.0pt` tight gaps, table collisions, OOB, `<14pt` spans excluding short subscript fragments, and Greek-in-GentiumBookBasic-Bold tofu detection), renders 100-DPI PNGs with Pillow `.load()` verification, builds 3-column `contact_sheet.png`, and records full SHA-256 hashes.
  3. `check_deck.py` — enforces hard errors on **content parity (`right_column_bullets`/`equations`/`bullets`)**, **stripped scientific exponents (`×10⁻⁴`)**, **stale appendix locators**, missing visuals, and real rendered overlaps; reports **figure/theorem binding checks**, **main section coverage (`section_coverage_ratio`)**, truncated caption/Source lint, on-slide table coverage, raw ASCII math, and unified `>= 14pt` compliance.
  4. `assemble_result.py` — atomically writes `output/result.json` with deduplicated `scanned_pages` & `host_font_substitution` uncertainty entries and full `output_contract` mapping.
- `review` reads `slide_plan.json`, `evidence_index.json`, `validation_report.json`, and `render_record.json` to emit **`work/review_todo.md`** — an actionable per-slide fact-check, exponent, figure/table/theorem binding, uncovered-section, and layout todo list with verbatim paper snippets so models can fix every defect in up to 2 rounds while `elapsed < 650s`.

## 2. Layout & Typography Rules

- **Placeholder Disambiguation**: `build_deck.py` matches `(idx, type)` against layout placeholders and checks area/position so `DATE`/`FOOTER`/`SLIDE_NUMBER` or narrow bottom strips (`Evidence Citation Bar`, `Metric Highlight Strip`) are NEVER used for main body bullets.
- **Aspect-Ratio Routing**:
  - Wide figures (`ar >= 1.65`) → full-width top-bottom layout (260-DPI crops fill the width cleanly at `>= 200 PPI`; keep bullets to 2 crisp items). Multi-panel wide figures (`ar >= 1.95`) also auto-generate `_left`/`_right` subpanels usable via `visual.subpanel: "left" | "right"`.
  - Narrow/square figures (`ar < 1.65`) → dynamic left-right layout (figure gets 57–62% width).
- **Title Uniformity & Dark Headers**: Content-slide title geometry/alignment is locked across the deck; newly created slides in `starting_deck_adapt` mode inherit existing content-slide title run color (e.g., white `#FFFFFF` on dark header bands).
- **Equations & Inline Math**: `build_deck.py` converts inline `_`/`^` scripts into native DrawingML `<a:rPr baseline="-25000"/"30000"/>` sub/superscript runs across titles, bullets, tables, captions, and equation fallbacks (preserving subscript `-1` as subscript rather than superscript inverse `⁻¹`), and inserts non-breaking spaces in compound units. When `pandoc` is available, `equations[]` wraps native PowerPoint `<a14:m>` in `<mc:AlternateContent>` with a math-formatted `<mc:Fallback>` for LibreOffice.
- **Readable Floors & Theme Font Preservation**: ALL non-master readable text — body, tables, captions, metric/highlight strips, equation cards, and `Source:` provenance lines — enforces `>= 14pt` (with `>= 0.14 in` clearance above `Source:` and orphan-word title wrap protection). Placeholder runs inherit template theme fonts (`None` -> `+mj-lt`/`+mn-lt`), and standalone shapes/tables/captions use DrawingML `"+mn-lt"` so PowerPoint retains native template fonts (`Avenir Next`, `Calibri`, `DejaVu Serif/Sans`, etc.) without hardcoding host fallback fonts like `'Carlito'`. Missing host fonts and LibreOffice substitutions are disclosed honestly in `render_record.json` and `result.json -> uncertainty`.

## 3. Manual Crop Override & Individual Script Fallbacks

Only use individual scripts if `pipeline.py` reports a specific error:
- **Crop adjustment**: `python3 scripts/extract_paper.py --work-dir /app/work --crop-override "fig:1=3:norm:50,80,950,520"` then re-run `pipeline.py post`.
- **Encrypted / Scanned PDF**: Do NOT fabricate missing content; `pipeline.py pre` records `encrypted_pdf` / `scanned_page_detected` automatically into `result.json`.
- **Missing `python-pptx`**: `build_deck.py` degrades honestly to `output/deck_outline.md` + `output/deck_outline.html` and sets `result.json -> status: "partial"`.
- **Missing `soffice`**: `render_and_record.py` records `render_status: "unavailable"` honestly without fabricating previews.
