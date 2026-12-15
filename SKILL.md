---
name: paper-to-academic-slides
description: "Transform research papers (PDF/text) into evidence-backed, template-faithful, editable academic PPTX presentations with mined source figures/tables, page-level provenance, non-redundant speaker notes, rendered PDF/PNG previews, 8-dimension layout/citation auditing, and contract-complete result.json delivery. Use for 论文转学术PPT, 学术汇报, paper-to-slides, journal club, conference talks, and slide evidence verification."
---

# Paper to Academic Slides

Restructure continuous academic prose into an assertive, claim-driven talk where **every slide advances one core argument**, **every claim and figure traces back to exact paper locations**, **template masters/layouts/fonts stay intact**, and **editable PPTX + rendered previews pass automated geometry, citation, and contract audits**.

> Runtime defaults: `SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"`. Never infer paper facts from filenames or abstracts alone—always read `/input/case.json`, `/input/task.md`, and extracted source text/figures under `/input`.

## 6-Phase Execution Workflow

### Phase 1 — Mine Paper & Inspect Template (~60s)
```bash
mkdir -p /app/work /app/output
python3 "$SKILL_DIR/scripts/paper_miner.py" mine --input /input --work /app/work --dpi 200
python3 "$SKILL_DIR/scripts/template_inspector.py" inspect --template /input/<template.pptx> --out /app/work/template_report.json
python3 "$SKILL_DIR/scripts/contract_finalizer.py" scaffold --case /input/case.json --out /app/work/result_scaffold.json
```
Read `/app/work/paper_digest.md`, `/app/work/input_profile.json`, `/app/work/template_report.json`, and `/app/work/result_scaffold.json`.
- Record exact constraints: `case_id`, `slide_count` / `max_slides`, `duration_minutes`, `audience`, `language`, `output_contract` fields, and `mode` (`create` vs `edit` if a starting deck is provided).
- If no `.pptx` template exists under `/input`, omit `--template` in Phase 4 and log `template_missing` honestly in `uncertainties`.

### Phase 2 — Verify & Refine Extracted Visual Assets
Inspect `/app/work/figures_manifest.json` and view `/app/work/page_grids/` + `/app/work/extracted_figures/`.
- If an auto-cropped figure clips a label, includes extra prose, or misses a multi-panel figure/table/equation, re-crop cleanly using normalized `[0..1]` coordinates from the page grid:
```bash
python3 "$SKILL_DIR/scripts/paper_miner.py" crop \
  --pdf /input/<paper.pdf> --page <N> --bbox <x0,y0,x1,y1> --normalized --trim \
  --dpi 250 --out /app/work/extracted_figures/<name>.png
```
- Classify every candidate visual honestly: `experimental_data` vs `method_schematic` vs `prior_work_baseline`. **Never label a method schematic as experimental data or prior work as the authors' own result.**

### Phase 3 — Architect Narrative & Author `/app/work/deck_plan.json`
Consult [presets/academic_talk_profiles.json](presets/academic_talk_profiles.json) and [references/narrative-and-layout-guide.md](references/narrative-and-layout-guide.md).
- **Restructure, don't slice**: Replace generic section titles ("Introduction", "Results") with assertive **1-sentence slide claims** (e.g., *"Sparse routing cuts latency 2.4x while matching dense accuracy"*).
- **Map to real template layouts**: Use `role_recommendations` and `safe_zone` from `template_report.json`. Never invent a theme when a template is given.
- **Keep slides scannable**: Max 4–5 concise bullets (`**Bold lead-in**: detail`), native PPTX `table` for key comparisons (highlight winning rows subtly), `metrics` cards for headline numbers, and `callout` for bottom-line takeaways.
- **Attach mandatory slide provenance**: Every non-cover/non-divider slide MUST include `evidence[]` (`file`, `locator`, `figure_or_table`, `evidence_type`, `attribution`).
- **Write non-redundant speaker notes**: Use structured `notes` (`spoken_opening`, `claim_elaboration`, `key_emphasis`, `limitations_and_conditions`, `transition`, `qa_backup`, `time_cue`). Never copy-paste visible bullets into notes.
- **Respect time & slide budgets**: Sum of `time_seconds` must fit `duration_minutes * 60` while keeping realistic pacing.

### Phase 4 — Build, Render & Audit (Early Valid Checkpoint)
```bash
python3 "$SKILL_DIR/scripts/deck_builder.py" build \
  --plan /app/work/deck_plan.json \
  --template /input/<template.pptx> \
  --source-root /input \
  --out /app/output
python3 "$SKILL_DIR/scripts/slide_auditor.py" full \
  --plan /app/work/deck_plan.json \
  --deck /app/output/deck.pptx \
  --source-root /input \
  --paper-index /app/work/paper_index.json \
  --out /app/output
```
Target completing your first valid build + audit checkpoint before **50% of budget (<=450s / <=32 requests)**.
- Fix every error in `/app/output/audit_report.json` (out-of-bounds, overlapping shapes, text overflow, missing evidence, nonexistent `Fig. N` citation, copy-paste speaker notes, time overrun).
- Verify every warning for ungrounded numbers against `numbers_index.json` and the actual PDF text.

### Phase 5 — Mandatory Visual Inspection & Precision Polish
Open `/app/output/contact_sheet.png` and individual `/app/output/slides_png/slide-XX.png` renders (when LibreOffice rendering succeeded). Check for:
- Clipped or cramped titles, overlapping captions/footers, ghost placeholders, distorted/tiny figures, or unreadable tables;
- Visual consistency with template master colors, typography, and margins.
Update `/app/work/deck_plan.json` (adding an entry to `change_log`), re-run `deck_builder.py build` and `slide_auditor.py full` so `render_report.json` matches the final `deck.pptx` SHA-256.

### Phase 6 — Finalize Contract `/app/output/result.json`
Write `/app/work/result_draft.json` including `case_id`, domain outputs, and an honest `visual_inspection` record (`performed` with observed notes if PNGs were viewed, or `not_performed` with exact reason if LibreOffice/viewer was unavailable), then run:
```bash
python3 "$SKILL_DIR/scripts/contract_finalizer.py" finalize \
  --case /input/case.json \
  --draft /app/work/result_draft.json \
  --out /app/output
```
Confirm exit code `0`, `contract_audit.json` has zero errors, and zero `<REQUIRED:...>` / `TODO` / `PENDING` placeholders remain.

## Exception Handling Rules
- **Encrypted / password-locked PDF**: `paper_miner.py` flags `status: "encrypted"`; report honestly in `result.json` with `status: "partial"` and exact `reason`—never fabricate paper content.
- **Scanned PDF / image-only equations**: `paper_miner.py` triggers `tesseract` automatically if installed; otherwise inspect `page_grids/` visually or crop equation regions as PNGs and log `ocr_unavailable` uncertainty.
- **Missing fonts**: `deck_builder.py` checks `fc-list` and applies safe CJK/Latin fallbacks only when a font is missing, recording every substitution in `change_log.json`.
- **Missing LibreOffice renderer**: `slide_auditor.py render` marks `render_report.json` as `partial` honestly; never fabricate PDF/PNG previews.
- **Page-count / template conflict**: If `slide_count` is fixed tightly, move secondary ablations/proofs into `notes.qa_backup` rather than overflowing slides or violating slide count.

## Minimal Synthetic Example
Synthetic fixtures under `examples/minimal_example/` demonstrate the input/plan schema only (not formal benchmark outputs):
```bash
python3 scripts/deck_builder.py build --plan examples/minimal_example/deck_plan.json --source-root examples/minimal_example --out /tmp/z06-demo
python3 scripts/slide_auditor.py audit --plan examples/minimal_example/deck_plan.json --deck /tmp/z06-demo/deck.pptx --source-root examples/minimal_example --out /tmp/z06-demo/audit_report.json
```

## Limits
- Requires Python 3.9+, `python-pptx`, `Pillow`, and `PyMuPDF` (`fitz`; falls back to `pdftotext` for text-only mining). Full PDF/PNG slide preview rendering requires `libreoffice`/`soffice` (`pymupdf` or `pdftoppm` for PDF→PNG). Zero network access required.
