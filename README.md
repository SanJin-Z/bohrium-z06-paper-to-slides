# Paper to Academic Slides (`ppt-c7b80f0d`)

An evidence-grounded, template-faithful Harbor Skill for transforming research papers into editable, verifiable academic PPTX presentations.

## Components

- `SKILL.md` — 6-phase agent workflow covering paper mining, figure/table extraction, claim-driven talk design, editable PPTX assembly, 8-dimension auditing + rendering, and contract finalization.
- `scripts/common_utils.py` — Pure stdlib helpers for safe path resolution, SHA-256 hashing, CJK/Latin font discovery, CJK-aware text wrapping height estimation, numeric token indexing, and OOXML theme parsing.
- `scripts/paper_miner.py` — Mines PDFs (`PyMuPDF` with `pdftotext` and `tesseract` OCR fallbacks), detects encrypted/scanned PDFs, indexes sections, captions, in-text figure/table citations, and numbers, auto-extracts figure/table crops, renders normalized coordinate page grids, and supports precision `crop`.
- `scripts/template_inspector.py` — Inspects PPTX dimensions, OOXML theme colors/fonts, masters, layouts, safe content zones, role recommendations, and local font compatibility.
- `scripts/deck_builder.py` — Builds (`create`) or surgically updates (`edit`) editable PPTX decks preserving masters/themes/footers, stripping unused placeholders, placing non-overlapping text/columns/figures/native tables/metric cards/callouts, and writing non-redundant speaker notes + `evidence_map.json` + `change_log.json` + `speaker_notes.md`.
- `scripts/slide_auditor.py` — Renders PDF/PNG previews + `contact_sheet.png` via LibreOffice/PyMuPDF (recording `partial` honestly if missing) and runs 8 automated audits (contract, geometry/overlap, CJK/Latin overflow, picture aspect ratio, figure/number grounding against `paper_index.json`, note non-duplication, fonts, and render hash consistency).
- `scripts/contract_finalizer.py` — Scaffolds and finalizes `/app/output/result.json` strictly against `/input/case.json`'s `output_contract`.
- `presets/academic_talk_profiles.json` — Pacing and slide-budget profiles (`lightning_5min`, `conference_12min`, `journal_club_15min`, `seminar_20min`, `executive_non_specialist_10min`).
- `references/narrative-and-layout-guide.md` — Narrative restructuring guide, full `deck_plan.json` schema, and visual QA checklist.
- `examples/minimal_example/` — Synthetic paper excerpt and minimal `deck_plan.json` fixture.
- `selftest/test_pipeline.py` — End-to-end automated verification suite.

## Quick Self-Test

```bash
PYTHONDONTWRITEBYTECODE=1 python3 selftest/test_pipeline.py
```
