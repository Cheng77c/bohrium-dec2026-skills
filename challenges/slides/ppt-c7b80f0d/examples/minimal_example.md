# Minimal Example (Illustrative Only)

> **Notice**: All file paths, paper details, and outputs below are **minimal illustrative examples** demonstrating the `run → edits.json → finalize` interface — NOT real evaluation logs or scores.

## 1. Example Input Layout

```text
/input/
  case.json
  task.md
  sample_paper.pdf
  seminar_template.pptx
```

## 2. Two-Command Flow (Shell Commands + Direct File Read/Write Only)

```bash
# Step 1: One-shot deterministic run (extract + auto-repair + build + render + validate + edit_brief.md <= 4 KB)
python3 scripts/pipeline.py run --input-dir /input --work-dir /app/work --output-dir /app/output

# Step 2: Read ONLY /app/work/edit_brief.md (<= 4 KB, <= 6 prioritized edit items)
# Step 3: Write small /app/work/edits-1.json (<= 3 KB; optionally split into edits-2.json <= 3 KB)

# Step 4: One-shot finalize (merges edits*.json in order + incremental render + final_check.md <= 1 KB)
python3 scripts/pipeline.py finalize --work-dir /app/work --output-dir /app/output

# Step 5: Read ONLY /app/work/final_check.md (<= 1 KB) -> STATUS: PASS -> Done
```

## 3. Example `work/edits.json` (Compact Patch with Exact Types)

```json
{
  "deck_meta": {
    "subtitle": "Structured pruning matches full-model accuracy at 2.4× lower GPU latency",
    "narrative_arc": ["Problem", "Pruning Method", "Empirical Trade-off", "Limitations"],
    "global_uncertainty": []
  },
  "slides": [
    {
      "slide_id": "S03",
      "title": "Method X Cuts Latency by 2.4× While Preserving 92.4% Accuracy",
      "claim": "Structured pruning matches full-model accuracy at less than half the inference latency.",
      "bullets": [
        "Benchmark A (Table 1, p. 5): 92.4% vs 92.1% prior baseline at 18.2 ms latency.",
        "Hardware setup: single GPU, batch size 1, FP16 precision (Sec. 4.1, p. 4)."
      ],
      "equations": [
        {
          "label": "Eq. 2, p. 3",
          "latex": "\\mathcal{L} = \\inf_{W} \\mathcal{L}_{\\mathrm{task}}(W) + \\lambda \\|W\\|_1",
          "unicode_fallback": "L = inf_W L_task(W) + λ ‖W‖₁"
        }
      ],
      "visual_caption": "Fig. 2 (p. 5): Accuracy vs latency Pareto curve across pruning ratios.",
      "evidence": [
        {
          "type": "figure",
          "ref_id": "Fig. 2",
          "locator": "Fig. 2, p. 5",
          "page": 5,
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
  ]
}
```

## 4. Example Compact `pipeline.py finalize` Output (<= 35 Lines)

```text
STAGE: finalize | STATUS: PASS | result.json=completed
TIMING: finalize=21.4s | elapsed=74s/900s (remaining=826s)
EDITS: applied=5 safety_repairs=0 | deck_meta.subtitle; S02(title,claim); S03(title,claim,bullets,notes)
METRICS: slides=6 | hard_errors=0 | warnings=0 | sec_cov=1.0 | on_tbl=0.92 | ov=0 | cr_err=0 | trunc=0 | sub14=0 | tofu=0 | bws=0
DELIVERABLES: /app/output/presentation.pptx | /app/output/result.json
FINAL_CHECK: /app/work/final_check.md (448 bytes)
NEXT_STEP: Read /app/work/final_check.md (PASS) and finish immediately — do NOT run any more commands.
```
