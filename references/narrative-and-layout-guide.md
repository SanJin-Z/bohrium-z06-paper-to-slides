# Narrative Restructuring, Plan Schema & Visual QA Guide

## 1. Narrative Restructuring Principles (Paper -> Talk)

A research paper is a nonlinear archival document; an academic talk is a linear, time-bounded persuasion arc. Never copy paper headings and paragraphs onto slides sequentially.

1. **Slide Titles as Assertive Claims**: Write what the slide *proves*, not what section it came from.
   - Weak: `"4.2 Ablation Study"`
   - Strong: `"Removing cross-attention drops F1 by 6.4 points on long documents"`
2. **Evidence-Anchored Visuals**: Pair every major claim with the exact figure, cropped subpanel, or native comparison table from the paper.
   - Always tag `evidence_type` as `"experimental_data"`, `"method_schematic"`, `"qualitative_example"`, or `"theoretical_derivation"`.
   - Always tag `attribution` as `"this_paper"` or `"prior_work"` so baseline results are never misrepresented as the authors' contribution.
3. **Density Guardrails**:
   - Aim for <= 5 bullets per slide, <= 12-18 words (or <= 40 CJK chars) per bullet, using `**Lead-in**: concise evidence` phrasing.
   - Keep body font >= 14 pt whenever box space permits (hard floor 12 pt for dense tables/notes; captions 9.5 pt).
4. **Complementary Speaker Notes**:
   - Slide shows *claim + anchor figure/table*.
   - Notes carry *spoken opening, step-by-step explanation of axes/controls, conditions/limitations, transition to next slide, and Q&A backup evidence*.

---

## 2. Full `deck_plan.json` Schema

```json
{
  "case_id": "synthetic-example-01",
  "mode": "create",
  "audience": "Machine learning researchers (12 min conference talk)",
  "goal": "Present core architecture, speed-accuracy trade-off, and failure bounds",
  "duration_minutes": 12,
  "slide_count": 6,
  "title_font_size": 26,
  "body_font_size": 16,
  "max_bullets_per_slide": 5,
  "max_bullet_characters": 150,
  "footer": "Venue / Author Year",
  "slides": [
    {
      "layout": 0,
      "role": "cover",
      "title": "Short Source-Faithful Talk Title",
      "subtitle": "Authors, Affiliation, Venue",
      "time_seconds": 30,
      "notes": {
        "spoken_opening": "Hook introducing the problem setting.",
        "transition": "Move to why existing methods struggle."
      }
    },
    {
      "layout": 1,
      "role": "results",
      "title": "Method A improves accuracy by +4.2% at half the compute cost",
      "claim": "Full verifiable claim statement for audit",
      "metrics": [
        {"value": "+4.2%", "label": "Macro-F1 gain", "unit_or_context": "vs. Baseline X"},
        {"value": "0.48x", "label": "Inference latency", "unit_or_context": "Table 2"}
      ],
      "bullets": [
        {"bold_prefix": "Primary benchmark:", "text": "Outperforms Baseline X on 4 of 5 splits (Table 2)."},
        "**Variance bound**: Mean ± SD = 88.4 ± 0.3% across 5 random seeds."
      ],
      "figures": [
        {
          "path": "/app/work/extracted_figures/fig2.png",
          "source_ref": "Fig. 2 (p. 5)",
          "caption": "Latency vs. F1 Pareto curve across sequence lengths 512-8192",
          "evidence_type": "experimental_data",
          "attribution": "this_paper",
          "crop_allowed": false
        }
      ],
      "evidence": [
        {
          "file": "paper.pdf",
          "locator": "p. 5, Section 4.1, paragraph 2",
          "figure_or_table": "Fig. 2 & Table 2",
          "evidence_type": "experimental_data",
          "attribution": "this_paper"
        }
      ],
      "time_seconds": 120,
      "notes": {
        "spoken_opening": "Walk through the Pareto frontier from left to right.",
        "key_emphasis": "Highlight that gains widen above 4k tokens.",
        "limitations_and_conditions": "Evaluated on single A100 GPU with FP16.",
        "transition": "Next, inspect which component drives this gain.",
        "qa_backup": "If asked about 16k tokens, refer to Appendix Table A3."
      },
      "uncertainties": []
    }
  ],
  "uncertainties": [],
  "change_log": [
    {"version": 1, "summary": "Initial structured plan mapped to template safe zones"}
  ]
}
```

### Supported Special Slide Primitives
- **`columns`**: List of 1-2 column dicts (`{"heading": "...", "bullets": [...], "figure": {...}}`) for side-by-side comparisons, problem-vs-approach, or strengths-vs-limitations slides.
- **`table`**: Native PowerPoint table (`{"headers": [...], "rows": [[...]], "highlight_rows": [0], "col_widths": [...], "caption": "Table 1 (...)", "source_ref": "Table 1"}`).
- **`callout`**: Full-width highlighted takeaway bar placed cleanly at the bottom of the safe zone.
- **`mode: "edit"`**: When modifying an existing starting deck (`--template <starting_deck.pptx>`), set `"mode": "edit"` and give each slide entry its zero-based `"index"`.

---

## 3. Visual Inspection Checklist (`contact_sheet.png` & `slide-XX.png`)

Before finalizing `result.json`, inspect every rendered page for:
1. **Zero overlap**: Title, body text, metric cards, figures, captions, callouts, and template footers have visible breathing room.
2. **Zero text clipping or overflow**: Last bullet or table row is fully visible inside its frame.
3. **Zero ghost boxes**: No `"Click to add text"` / `"单击此处添加文本"` remnants.
4. **Legible, undistorted figures**: Axis ticks, legends, and units remain crisp; aspect ratio matches source; schematic vs data badges are accurate.
5. **CJK & symbol integrity**: Chinese characters, `±`, `μm`, `×`, `≤`, and math symbols render cleanly without tofu boxes (`□`).
