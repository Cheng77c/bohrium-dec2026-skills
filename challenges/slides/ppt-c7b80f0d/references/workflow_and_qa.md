# Workflow, Layout, QA & Fallback Reference (On-Demand)

Read this file only when troubleshooting a failure, customizing figure crops, or reviewing detailed design/QA rules.

## 1. Two-Command Atomic Pipeline (`scripts/pipeline.py`)

- **`run`** executes the complete deterministic Stage 1 in one command:
  1. `env_and_case.py` — probes Python packages, CLI binaries, installed fonts, `case.json`/`task.md` constraints, templates (`.pptx`/`.potx`), and starting decks.
  2. `extract_paper.py` — extracts page text, domain-agnostic section/subsection headings (`result_sections`), figure crops (200-DPI vector/raster + wide multi-panel splitting), bbox-aligned booktabs tables with span-level scientific exponent reconstruction, in-text mentions, limitation snippets, and numbered equations (preserving stacked operator subscripts), cached under `work/` for reuse in `finalize`.
  3. Builds `work/digest.md`, generates a zero-placeholder `work/slide_plan.json` skeleton, runs deterministic `auto_repair_plan()`, and executes an in-process staging-directory build → single `soffice` PDF + `pdftoppm` PNG render → check → assemble commit into `output/`, writing per-stage durations to `work/timing.json`.
  4. If hard/critical render errors remain (overlaps, low contrast, truncation, formula loss) and `elapsed < 150s`, runs at most 1 fast deterministic render-repair pass (no extra render when 0 errors).
  5. Writes compact, self-contained `work/edit_brief.md` (`<= 4 KB`) with all slide summaries and at most 6 prioritized edit items with original text snippets.
- **Small Editorial Patch (`work/edits-1.json`, `<= 3 KB` per file; optionally split into `edits-2.json`, …)**:
  - The model patches ONLY the listed items/fields (use `append_bullets` to add a bullet without rewriting existing ones). Unmentioned fields (`visual`, `table_data`, `evidence`, `operation`) are preserved automatically.
- **`finalize`** executes the complete Stage 2 in one command:
  1. `apply_edits.py` discovers and merges `edits.json` and `edits-*.json` in filename order, warns in `final_check.md` if any file exceeds 6 KB (while still applying it), parses forgivingly, coerces list/scalar/enum fields safely, and runs `normalize_slide_plan()` + `auto_repair_plan()`.
  2. Rebuilds PPTX in-process, reuses cached PDF/PNGs for unchanged slides (incremental `pdftoppm` on changed slides only; skips optional HD PNGs if `elapsed >= 600s`), runs `check_deck.py --strict`, and writes `/app/output/result.json` + `work/timing.json`.
  3. Writes compact `work/final_check.md` (`<= 1 KB`) with `STATUS: PASS | NEEDS_FIX` and key metrics.

## 2. Layout, Contrast, Typography & Formula QA Rules

- **WCAG Contrast Enforcement (`>= 4.5:1`)**:
  - Every self-drawn shape, standalone `metric_strip` card, textbox, caption, and `Source:` bar explicitly computes contrasting foreground color against its actual fill/background RGB.
  - Post-render `render_and_record.py` inspects rendered PDF span colors against z-order PDF fills (cross-checked with rendered PNG pixels) and `check_deck.py` treats any `< 4.5:1` span as a **hard error**.
- **No Silent Truncation**:
  - Complete-sentence trimming (`trim_complete_text`) never appends `…`/`...`, never splits inside parentheses/brackets, and never ends on dangling function words or cut abbreviations. Standalone `metric_strip` and captions expand vertically to 1–2 lines instead of silently chopping text.
  - `check_deck.py` treats trailing ellipsis truncation, unbalanced brackets/parentheses, and dangling half-sentences as **hard errors**.
- **Full Overlap Audit & Auto-Rearrangement**:
  - `render_and_record.py` audits rendered PDF coordinates for **image-text**, **image-table**, **text-text**, and **table-caption/text** collisions (`> 1 pt` / `> 16 sq pt`), plus out-of-bounds text and `< 14 pt` elements.
  - Any overlap is a **hard error** in `check_deck.py` and triggers automatic bullet/caption rearrangement in `auto_repair_plan()`.
- **Formula Fidelity & Generic Cmap Glyph Fallback**:
  - `build_deck.py` converts standard LaTeX math operators (`\inf`, `\sup`, `\min`, `\max`, `\lim`, `\sum`, `\prod`, `\int`, fractions, wrappers) without dropping terms, compiles native PowerPoint OMML `<a14:m>` when `pandoc` is available, and builds `<mc:Fallback>` using real TrueType/OpenType `cmap` inspection (zero hardcoded font special-cases) to route ONLY uncovered glyphs to the installed fallback font chain.
  - `check_deck.py` compares rendered PPTX and PDF formula symbol tokens against the source equation, flagging dropped critical operators (`inf`/`sup`/`min`/`max`/`∑`/`∫`) or symbol loss as a **hard error**.
- **Placeholder Disambiguation & Aspect-Ratio Routing**:
  - Wide figures (`ar >= 1.65`) use top-bottom layout with LibreOffice-safe top-text height margins; narrow/square figures use dynamic left-right layout. `DATE`/`FOOTER`/`SLIDE_NUMBER` and narrow citation bars are never misused for main body bullets.

## 3. Manual Crop Override & Missing-Dependency Degradation

- **Crop adjustment**: `python3 scripts/extract_paper.py --work-dir /app/work --crop-override "fig:1=3:norm:50,80,950,520"` then re-run `pipeline.py finalize`.
- **Missing `pandoc`**: Equations degrade cleanly to DrawingML Unicode + native sub/superscript runs; disclosed in `result.json -> uncertainty`.
- **Missing `fitz` (PyMuPDF)**: Extraction falls back to `pdfplumber` → `pypdf` → `pdftotext`, PNG rasterization uses `pdftoppm`, and `result.json` honestly records `status: "partial"` with explicit degradation limits.
- **Missing `jsonschema`**: `check_deck.py` uses built-in stdlib structural checks and discloses the fallback in `result.json -> uncertainty`.
- **Missing `python-pptx` / `soffice`**: Degrades honestly to Markdown/HTML outline (`status: "partial"`) or `render_status: "unavailable"` without fabricating previews.
