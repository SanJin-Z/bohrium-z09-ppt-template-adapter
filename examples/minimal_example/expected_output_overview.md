# Synthetic Minimal Example Overview

> **Note:** `sample_case.json` and `sample_plan.json` are synthetic software examples demonstrating the CLI interface and schema—they are **not** official benchmark cases or pre-generated answers.

## Example Invocation

```bash
python3 scripts/ppt_adapter.py init --case examples/minimal_example/sample_case.json --work /tmp/demo_work --out /tmp/demo_out
python3 scripts/ppt_adapter.py build --plan examples/minimal_example/sample_plan.json --template /tmp/my_template.pptx --source-root examples/minimal_example --work /tmp/demo_work --out /tmp/demo_out
python3 scripts/ppt_adapter.py finalize --case examples/minimal_example/sample_case.json --work /tmp/demo_work --out /tmp/demo_out
```

## Expected Output Structure (`/tmp/demo_out/`)

- `deck.pptx` — Editable multi-master PowerPoint deck with native styled table, unified footers/slide numbers, and speaker notes.
- `template-mapping.json` — Slide-to-`(master_index, local_layout_index)` mapping audit.
- `evidence-map.json` — Page-level claims, locators, and uncertainties.
- `change-log.json` — Template SHA-256, output SHA-256, and per-slide adaptation log.
- `audit-report.json` — 6-gate verification report (`template_inheritance`, `layout_geometry`, `batch_consistency`, `evidence_and_notes`, `export_parity`, `six_element_coverage`).
- `rendered/` — `deck.pdf`, `slide-01.png`..`slide-NN.png`, `review_contact_sheet.png`, and `render-report.json` (or honest `partial` status if LibreOffice is absent).
- `result.json` — Contract-validated Harbor output referencing relative artifact paths.
