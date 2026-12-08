# Third-Party Notices & Open-Source Attributions

This Skill (`paper-to-academic-ppt`) is original implementation code written specifically for evidence-anchored research-paper-to-academic-PPT conversion. Several engineering techniques and quality-assurance heuristics were inspired by or conceptually adapted from the following open-source projects under permissive licenses:

## 1. Open-Source Projects Referenced / Adapted Conceptually

### 1.1 `allenai/pdffigures2`
- **Repository**: https://github.com/allenai/pdffigures2
- **License**: Apache License 2.0
- **Usage in this Skill**: Conceptual adaptation in `scripts/extract_paper.py` of the text-classifier sieve (separating body prose obstacles from figure-internal text such as vertical axis labels, smaller-font annotations, and subpanel headers), caption-anchored iterative upward region growth, and masked raster connected-component fallback for borderless or dense vector plots. No Scala source files were copied; all Python (`PyMuPDF` + `Pillow`/`NumPy`) code was written from scratch.

### 1.2 `anthropics/skills` (`skills/pptx/`)
- **Repository**: https://github.com/anthropics/skills
- **License**: Apache License 2.0 (`skills/pptx/LICENSE.txt`)
- **Usage in this Skill**:
  - `SAL_USE_VCLPLUGIN=svp` headless LibreOffice anti-hang environment configuration and labeled thumbnail grid (`contact_sheet.png`) visual-QA workflow in `scripts/render_and_record.py`.
  - Cross-slide title alignment consistency and run-level text editing principles (modifying existing `run.text` to preserve original slide formatting rather than clearing text frames) in `scripts/build_deck.py`.
  - Concise progressive-disclosure `SKILL.md` authoring conventions (keeping `SKILL.md` focused and placing extended reference tables one level deep in `references/`).

### 1.3 `deathcats4/scholar-ppt-cn`
- **Repository**: https://github.com/deathcats4/scholar-ppt-cn
- **License**: MIT License
- **Usage in this Skill**: Conceptual adaptation of image aspect-ratio-driven layout selection (wide figures arranged top-bottom vs. square/tall figures arranged left-right with enlarged visual share) in `scripts/build_deck.py`, and static PPTX QA heuristics (image effective PPI threshold `< 120`, small figure area ratio `< 8%`, `<a:normAutofit fontScale>` shrink detection, and residual placeholder token regex) in `scripts/check_deck.py`.

### 1.4 `QuZhan51496/paper2anything`
- **Repository**: https://github.com/QuZhan51496/paper2anything
- **License**: Apache License 2.0
- **Usage in this Skill**: Rendered slide bottom-half whitespace audit concept in `scripts/render_and_record.py`.

### 1.5 `HKUDS/Paper2Slides`
- **Repository**: https://github.com/HKUDS/Paper2Slides
- **License**: MIT License
- **Usage in this Skill**: Optional figure focus (`visual.focus`) and table distillation note (`visual.table_subset_note`) metadata fields in `schemas/slide_plan.schema.json`.

---

## 2. Runtime Dependencies Invoked via Public APIs / CLIs (Not Vendored)

This package contains UTF-8 text files only and does not vendor third-party binaries or library source code. At runtime, scripts probe and invoke preinstalled tools when available:

- **Python Standard Library** (PSF License)
- **python-pptx** (MIT License) — PPTX construction and inspection
- **PyMuPDF (`fitz`)** (AGPL-3.0 / Commercial) — PDF text extraction, `cluster_drawings()`, and rasterization via public Python API
- **Pillow (`PIL`)** (MIT-CMU License) — image sizing, border-ink inspection, and contact-sheet composition
- **NumPy** (BSD-3-Clause License) — masked raster connected-components fallback and rendered pixel audits
- **lxml** (BSD-3-Clause License) — OOXML `<a:buNone/>`, `<a:normAutofit>`, and `<mc:AlternateContent>` math XML handling
- **jsonschema** (MIT License) — optional `slide_plan.json` Draft 2020-12 schema validation
- **LibreOffice (`soffice`)** (MPL-2.0) — headless PPTX-to-PDF rendering
- **Poppler (`pdftoppm`, `pdffonts`, `pdfinfo`, `pdftotext`)** (GPL) — PDF rasterization and PDF font-embedding audit
- **Pandoc** (GPL-2.0+) — optional LaTeX-to-OMML (`<a14:m>`) conversion with automatic Unicode fallback when absent
