# Minimal Example (Illustrative Only)

> **Notice**: All file paths, paper details, and JSON outputs below are **minimal illustrative examples** demonstrating the two-stage `pipeline.py` interface — NOT real evaluation logs or scores.

## 1. Example Input Layout

```text
/input/
  case.json
  task.md
  sample_paper.pdf
  seminar_template.pptx
```

Example `/input/case.json`:
```json
{
  "case_id": "example-ml-talk-01",
  "paper": "sample_paper.pdf",
  "template": "seminar_template.pptx",
  "constraints": {
    "max_slides": 6,
    "duration_minutes": 8,
    "audience": "ML Research Seminar",
    "language": "en"
  },
  "output_contract": {
    "editable_deck": "/app/output/presentation.pptx",
    "rendered_pdf": "/app/output/presentation.pdf",
    "slide_previews": "/app/output/previews/",
    "slide_evidence_table": "/app/output/evidence_map.json",
    "render_provenance": "/app/output/render_record.json"
  }
}
```

## 2. Two-Stage Command Flow

```bash
# Stage 1: Probe env/case, extract PDF figures & verbatim quotes, write <=6KB digest.md + slide_plan.json skeleton + checkpoint result.json
python3 scripts/pipeline.py pre --input-dir /input --work-dir /app/work --output-dir /app/output

# (Agent reads /app/work/digest.md and fills /app/work/slide_plan.json with action titles, verbatim evidence & notes)

# Stage 2: Atomically build PPTX, render PDF/100-DPI PNG/contact_sheet.png, validate, and assemble final result.json
python3 scripts/pipeline.py post --work-dir /app/work --output-dir /app/output
```

## 3. Example `slide_plan.json` Entry (Illustrative)

```json
{
  "slide_id": "S03",
  "role": "main_result",
  "layout_hint": "text_and_figure",
  "title": "Method X Cuts Latency by 2.4× While Preserving 92.4% Accuracy",
  "claim": "Structured pruning matches full-model accuracy at less than half the inference latency.",
  "bullets": [
    "Benchmark A (Table 1, p. 5): 92.4% vs 92.1% prior baseline at 18.2 ms latency",
    "Hardware setup: single GPU, batch size 1, FP16 precision (Sec. 4.1, p. 4)"
  ],
  "equations": [
    {
      "label": "Eq. 2, p. 3",
      "latex": "\\mathcal{L} = \\mathcal{L}_{\\mathrm{task}} + \\lambda \\|\\mathbf{W}\\|_1",
      "unicode_fallback": "L = L_task + λ ‖W‖₁"
    }
  ],
  "visual": {
    "kind": "figure",
    "ref_id": "Fig. 2",
    "image_path": "/app/work/extracted_figures/fig_2_p5.png",
    "caption": "Fig. 2 (p. 5): Accuracy vs latency Pareto curve across pruning ratios.",
    "is_schematic": false
  },
  "evidence": [
    {
      "type": "figure",
      "ref_id": "Fig. 2",
      "locator": "Sec. 4.2, Fig. 2 & Table 1, p. 5",
      "page": 5,
      "quote": "Method X attains 92.4% accuracy at 18.2 ms (2.4× speedup over baseline).",
      "attribution": "this_paper"
    }
  ],
  "notes": {
    "transition": "Having derived the sparsity objective, let us inspect the accuracy-latency frontier.",
    "emphasis": "Stress that speedup is measured end-to-end on real hardware rather than theoretical FLOPs.",
    "qa_backup": "Baseline uses identical backbone and FP16 runtime; batch-16 scaling is reported in Appendix B.",
    "timing_seconds": 80
  }
}
```

## 4. Example `pipeline.py post` Output Summary (Illustrative)

```json
{
  "stage": "post",
  "status": "completed",
  "validation_status": "pass",
  "total_elapsed_s": 24.5,
  "slide_count": 6,
  "post_build_assertions_passed": true,
  "hard_error_count": 0,
  "warning_count": 0,
  "contact_sheet_png": "/app/output/previews/contact_sheet.png",
  "result_json": "/app/output/result.json",
  "next_action": "INSPECT_CONTACT_SHEET_AND_FINISH (0 errors, 0 warnings)"
}
```
